"""
app.py
------
Graduate School Recommendation Letter Request System.

Students select their graduating class and gender, enter their details,
and the matching Word template is filled in and emailed to the lecturer.
"""
import datetime
import re
import smtplib
import tempfile
from email.message import EmailMessage
from pathlib import Path

import streamlit as st

from letters import (
    ENFORCE_CWA_CLASS_MATCH,
    GENDERS,
    GRADUATING_CLASSES,
    build_context,
    cwa_band_text,
    cwa_matches_class,
    get_template_path,
    parse_cwa,
    render_letter,
    safe_filename,
)

DOCX_SUBTYPE = "vnd.openxmlformats-officedocument.wordprocessingml.document"

FIELD_LABELS = {
    "full_name": "Full Name",
    "university": "University Applying To",
    "phone": "Phone Number",
    "project_topic": "Final Year Project Topic",
    "cwa": "Cumulative Weighted Average (CWA)",
    "year": "Year Lecturer Began Teaching You",
}


# =====================================================================
# VALIDATION
# =====================================================================
def validate_details(raw: dict, grad_class: str):
    """Return (errors, cleaned_details)."""
    # Trim and collapse repeated whitespace in every field
    details = {k: " ".join((v or "").split()) for k, v in raw.items()}
    errors = []

    missing = [label for key, label in FIELD_LABELS.items() if not details.get(key)]
    if missing:
        return [f"Please fill in: {', '.join(missing)}."], details

    if len(details["full_name"]) < 3:
        errors.append("Please enter your full name.")

    cwa = parse_cwa(details["cwa"])
    if cwa is None:
        errors.append("CWA must be a number between 0 and 100 (e.g., 72.45).")
    elif ENFORCE_CWA_CLASS_MATCH and not cwa_matches_class(cwa, grad_class):
        errors.append(
            f"A CWA of {cwa:.2f} does not match **{grad_class}** "
            f"({cwa_band_text(grad_class)}). Please check your class or CWA."
        )
    details["cwa"] = cwa

    current_year = datetime.date.today().year
    year = details["year"]
    if not (re.fullmatch(r"\d{4}", year) and 1990 <= int(year) <= current_year):
        errors.append(f"Year must be a 4-digit year between 1990 and {current_year}.")

    if not re.fullmatch(r"\+?\d[\d\s\-()]{6,19}", details["phone"]):
        errors.append("Please enter a valid phone number (e.g., +233 24 123 4567).")

    return errors, details


# =====================================================================
# EMAIL
# =====================================================================
def send_request_email(details, grad_class, gender, template_name, attachment_path):
    """Email the generated letter to the lecturer via Gmail SMTP. Raises on failure."""
    sender = st.secrets["SMTP_EMAIL"]
    password = st.secrets["SMTP_PASS"]
    recipient = st.secrets.get("RECIPIENT_EMAIL", sender)  # defaults to yourself

    msg = EmailMessage()
    msg["From"] = sender
    msg["To"] = recipient
    msg["Subject"] = (
        f"Recommendation Letter Request: {details['full_name']} - "
        f"{grad_class} ({details['university']})"
    )
    msg.set_content(
        f"""Dear Dr. Kwegyir,

A new recommendation letter request has been submitted.

Student Details:
----------------
Name:               {details['full_name']}
Gender:             {gender}
Graduating Class:   {grad_class}
CWA:                {details['cwa']:.2f}
University:         {details['university']}
Project Topic:      {details['project_topic']}
Taught Since:       {details['year']}
Phone:              {details['phone']}

Template used: {template_name}

The generated Word document is attached.

Kind regards,
Automated Recommendation Letter System
"""
    )

    attachment_path = Path(attachment_path)
    msg.add_attachment(
        attachment_path.read_bytes(),
        maintype="application",
        subtype=DOCX_SUBTYPE,
        filename=attachment_path.name,
    )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=30) as smtp:
        smtp.login(sender, password)
        smtp.send_message(msg)


# =====================================================================
# PAGE SETUP
# =====================================================================
st.set_page_config(
    page_title="Graduate Recommendation Letter Request",
    page_icon="🎓",
    layout="wide",
)

st.markdown(
    """
    <style>
    #MainMenu {visibility: hidden;}
    header {visibility: hidden;}
    footer {visibility: hidden;}
    [data-testid="stToolbar"] {visibility: hidden !important;}
    [data-testid="stDecoration"] {display: none !important;}
    [data-testid="stStatusWidget"] {display: none !important;}
    [data-testid="stHeaderActionButtons"] {display: none !important;}
    </style>
    """,
    unsafe_allow_html=True,
)

st.title("Graduate School Recommendation Letter Request Submission Form")
st.markdown(
    "Please complete this form accurately. Start by selecting your "
    "**graduating class** and **gender**, then fill in your details."
)

# =====================================================================
# STEP 1: CLASS & GENDER
# =====================================================================
st.subheader("1️⃣ Graduating Class & Gender")
col_a, col_b = st.columns(2)
with col_a:
    grad_class = st.selectbox(
        "Graduating Class",
        options=list(GRADUATING_CLASSES),
        index=None,
        placeholder="Select your graduating class",
    )
with col_b:
    gender = st.selectbox(
        "Gender",
        options=list(GENDERS),
        index=None,
        placeholder="Select your gender",
    )

if not grad_class or not gender:
    st.info("👆 Select your graduating class and gender to continue.")
    st.stop()

template_path = get_template_path(grad_class, gender)
if not template_path.exists():
    st.error(
        "❌ The recommendation letter for this selection is not available at the "
        "moment. Please contact Dr. Kwegyir."
    )
    st.stop()

# =====================================================================
# STEP 2: STUDENT DETAILS
# =====================================================================
st.subheader("2️⃣ Student Details")

with st.form("recommendation_form"):
    col1, col2 = st.columns(2)
    with col1:
        full_name = st.text_input("Full Name of Student", placeholder="e.g., Jane Doe")
        university = st.text_input("University Applying To", placeholder="e.g., Stanford University")
        phone = st.text_input("Phone Number", placeholder="e.g., +233 24 123 4567")
    with col2:
        project_topic = st.text_input("Final Year Project Topic", placeholder="e.g., AI in Renewable Energy")
        cwa = st.text_input(
            "Cumulative Weighted Average (CWA)",
            placeholder="e.g., 72.45",
            help=f"{grad_class} requires a {cwa_band_text(grad_class)}.",
        )
        year = st.text_input("Year Lecturer Began Teaching You", placeholder="e.g., 2021")

    confirmed = st.checkbox("I confirm that the information provided above is accurate.")
    submitted = st.form_submit_button("Submit Request", type="primary")

# =====================================================================
# PROCESSING
# =====================================================================
if submitted:
    raw = {
        "full_name": full_name,
        "university": university,
        "phone": phone,
        "project_topic": project_topic,
        "cwa": cwa,
        "year": year,
    }
    errors, details = validate_details(raw, grad_class)
    if not confirmed:
        errors.append("Please tick the confirmation box before submitting.")

    if errors:
        for err in errors:
            st.warning(f"⚠️ {err}")
        st.stop()

    # Prevent accidental duplicate emails (same student, class and university)
    submission_key = (
        details["full_name"].lower(),
        details["university"].lower(),
        grad_class,
        gender,
    )
    if st.session_state.get("last_submission") == submission_key:
        st.info(
            "ℹ️ This request has already been sent. To request a letter for another "
            "university, change the university name and submit again."
        )
        st.stop()

    with st.spinner("⏳ Generating and sending your letter request..."):
        try:
            context = build_context(details, grad_class, gender)
            filename = safe_filename(
                details["full_name"],
                GRADUATING_CLASSES[grad_class]["slug"],
                details["university"],
            )
            # Temporary folder is deleted automatically after sending
            with tempfile.TemporaryDirectory() as tmp_dir:
                letter_path = render_letter(template_path, context, Path(tmp_dir) / filename)
                send_request_email(details, grad_class, gender, template_path.name, letter_path)
        except smtplib.SMTPAuthenticationError:
            st.error("❌ The request could not be sent (email login failed). Please notify Dr. Kwegyir.")
        except Exception as exc:
            st.error(f"❌ Something went wrong while processing your request: {exc}")
        else:
            st.session_state["last_submission"] = submission_key
            st.success("✅ Your recommendation letter request has been sent successfully to Dr. Kwegyir.")
            st.markdown(
                f"""
**Submission summary**
- **Name:** {details['full_name']}
- **Graduating Class:** {grad_class}
- **CWA:** {details['cwa']:.2f}
- **University:** {details['university']}
"""
            )
