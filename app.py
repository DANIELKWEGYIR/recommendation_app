"""
app.py
------
Graduate School Recommendation Letter Request System (step-by-step version).

The student moves through three screens:
  1. "select"  - choose Graduating Class and Gender
  2. "details" - enter details; any error (e.g. CWA does not match the class)
                 keeps the student on this screen with a notification
  3. "success" - green circle confirmation; the details form is no longer shown
"""
import datetime
import html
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

STEP_LABELS = ["Class & Gender", "Your Details", "Submitted"]
STEP_NUMBER = {"select": 1, "details": 2, "success": 3}

CUSTOM_CSS = """
<style>
/* ---------- Hide Streamlit default UI elements ---------- */
#MainMenu {visibility: hidden;}
header {visibility: hidden;}
footer {visibility: hidden;}
[data-testid="stToolbar"] {visibility: hidden !important;}
[data-testid="stDecoration"] {display: none !important;}
[data-testid="stStatusWidget"] {display: none !important;}
[data-testid="stHeaderActionButtons"] {display: none !important;}
/* ---------- Progress indicator ---------- */
.rl-stepper {display: flex; margin: 0.25rem 0 1.75rem 0;}
.rl-step {flex: 1; position: relative; text-align: center; font-size: 0.85rem; color: #9e9e9e;}
.rl-dot {width: 34px; height: 34px; line-height: 30px; margin: 0 auto 0.4rem auto;
         border-radius: 50%; border: 2px solid #cfcfcf; font-weight: 700;}
.rl-step:not(:last-child)::after {content: ""; position: absolute; top: 17px; height: 2px;
         left: calc(50% + 24px); right: calc(-50% + 24px); background: #cfcfcf;}
.rl-step.active {color: #1565c0; font-weight: 600;}
.rl-step.active .rl-dot {border-color: #1565c0; color: #1565c0;}
.rl-step.done {color: #2e7d32;}
.rl-step.done .rl-dot {background: #2e7d32; border-color: #2e7d32; color: #ffffff;}
.rl-step.done:not(:last-child)::after {background: #2e7d32;}
/* ---------- Success screen ---------- */
.rl-success {text-align: center; padding: 1.5rem 1rem 1rem 1rem;}
.rl-circle {width: 140px; height: 140px; border-radius: 50%; background: #2e7d32;
            margin: 0 auto 1.5rem auto; display: flex; align-items: center; justify-content: center;
            box-shadow: 0 0 0 12px rgba(46, 125, 50, 0.15); animation: rl-pop 0.5s ease-out;}
.rl-check {width: 36px; height: 68px; margin-top: -14px; border: solid #ffffff;
           border-width: 0 11px 11px 0; transform: rotate(45deg);
           animation: rl-fade 0.4s ease-in 0.35s both;}
.rl-success-title {color: #2e7d32; font-size: 1.9rem; font-weight: 700; margin-bottom: 0.5rem;}
.rl-success-text {font-size: 1.05rem;}
@keyframes rl-pop {0% {transform: scale(0); opacity: 0;} 80% {transform: scale(1.08); opacity: 1;} 100% {transform: scale(1);}}
@keyframes rl-fade {from {opacity: 0;} to {opacity: 1;}}
</style>
"""


# =====================================================================
# VALIDATION
# =====================================================================
def validate_details(raw: dict, grad_class: str):
    """Return (errors, cleaned_details)."""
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
            f"({cwa_band_text(grad_class)}). Please check your CWA, or go back "
            f"and change your graduating class."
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
    recipient = st.secrets.get("RECIPIENT_EMAIL", sender)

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
# SCREEN NAVIGATION (session state)
# =====================================================================
def init_state():
    defaults = {
        "step": "select",        # "select" -> "details" -> "success"
        "grad_class": None,
        "gender": None,
        "draft": {},             # what the student typed (kept when going back)
        "summary": None,         # shown on the success screen
        "sent_requests": set(),  # blocks accidental duplicate submissions
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


def go_to(step: str):
    """Switch to another screen immediately."""
    st.session_state.step = step
    st.rerun()


def reset_all():
    """Start over (duplicate-submission history is kept)."""
    for key in ("step", "grad_class", "gender", "draft", "summary"):
        st.session_state.pop(key, None)
    init_state()


def index_of(options, value):
    return options.index(value) if value in options else None


# =====================================================================
# UI PIECES
# =====================================================================
def render_stepper(current: int):
    """Progress indicator: 1 Class & Gender -> 2 Your Details -> 3 Submitted."""
    finished = current == len(STEP_LABELS)
    parts = []
    for i, label in enumerate(STEP_LABELS, start=1):
        if i < current or finished:
            css, mark = "done", "✓"
        elif i == current:
            css, mark = "active", str(i)
        else:
            css, mark = "", str(i)
        parts.append(
            f'<div class="rl-step {css}"><div class="rl-dot">{mark}</div>'
            f'<div>{label}</div></div>'
        )
    st.markdown(f'<div class="rl-stepper">{"".join(parts)}</div>', unsafe_allow_html=True)


# ---------------------------------------------------------------------
# SCREEN 1: Class & Gender
# ---------------------------------------------------------------------
def render_select_screen():
    st.markdown(
        "Please complete this form accurately. Start by selecting your "
        "**graduating class** and **gender**."
    )
    st.subheader("Step 1: Graduating Class & Gender")

    class_options = list(GRADUATING_CLASSES)
    gender_options = list(GENDERS)

    with st.form("select_form"):
        grad_class = st.selectbox(
            "Graduating Class",
            options=class_options,
            index=index_of(class_options, st.session_state.grad_class),
            placeholder="Select your graduating class",
        )
        gender = st.selectbox(
            "Gender",
            options=gender_options,
            index=index_of(gender_options, st.session_state.gender),
            placeholder="Select your gender",
        )
        proceed = st.form_submit_button("Continue →", type="primary")

    if not proceed:
        return

    if not grad_class or not gender:
        st.warning("⚠️ Please select both your graduating class and gender.")
        return

    if not get_template_path(grad_class, gender).exists():
        st.error(
            "❌ The recommendation letter for this selection is not available at "
            "the moment. Please contact Dr. Kwegyir."
        )
        return

    st.session_state.grad_class = grad_class
    st.session_state.gender = gender
    go_to("details")


# ---------------------------------------------------------------------
# SCREEN 2: Student Details
# ---------------------------------------------------------------------
def render_details_screen():
    grad_class = st.session_state.grad_class
    gender = st.session_state.gender
    draft = st.session_state.draft

    st.subheader("Step 2: Student Details")
    st.info(
        f"**Graduating Class:** {grad_class} &nbsp;|&nbsp; **Gender:** {gender}  \n"
        f"This class requires a {cwa_band_text(grad_class)}."
    )

    # Errors and progress messages appear here, ABOVE the form
    message_area = st.container()

    with st.form("details_form"):
        col1, col2 = st.columns(2)
        with col1:
            full_name = st.text_input(
                "Full Name of Student",
                value=draft.get("full_name", ""),
                placeholder="e.g., Jane Doe",
            )
            university = st.text_input(
                "University Applying To",
                value=draft.get("university", ""),
                placeholder="e.g., Stanford University",
            )
            phone = st.text_input(
                "Phone Number",
                value=draft.get("phone", ""),
                placeholder="e.g., +233 24 123 4567",
            )
        with col2:
            project_topic = st.text_input(
                "Final Year Project Topic",
                value=draft.get("project_topic", ""),
                placeholder="e.g., AI in Renewable Energy",
            )
            cwa = st.text_input(
                "Cumulative Weighted Average (CWA)",
                value=draft.get("cwa", ""),
                placeholder="e.g., 72.45",
                help=f"{grad_class} requires a {cwa_band_text(grad_class)}.",
            )
            year = st.text_input(
                "Year Lecturer Began Teaching You",
                value=draft.get("year", ""),
                placeholder="e.g., 2021",
            )

        confirmed = st.checkbox("I confirm that the information provided above is accurate.")

        btn_back, btn_submit = st.columns(2)
        with btn_back:
            back = st.form_submit_button("← Change Class / Gender")
        with btn_submit:
            submitted = st.form_submit_button("Submit Request", type="primary")

    raw = {
        "full_name": full_name,
        "university": university,
        "phone": phone,
        "project_topic": project_topic,
        "cwa": cwa,
        "year": year,
    }

    # ---- Back to Step 1 (keep what was typed) ----
    if back:
        st.session_state.draft = raw
        go_to("select")

    if not submitted:
        return

    # ---- Validate: any error keeps the student on this screen ----
    errors, details = validate_details(raw, grad_class)
    if not confirmed:
        errors.append("Please tick the confirmation box before submitting.")

    if errors:
        with message_area:
            st.error(
                "**Your request has NOT been submitted. Please correct the following:**\n\n"
                + "\n".join(f"- {err}" for err in errors)
            )
        st.toast("Please correct the errors shown above the form.", icon="⚠️")
        return

    # ---- Block accidental duplicates ----
    request_key = (
        details["full_name"].lower(),
        details["university"].lower(),
        grad_class,
        gender,
    )
    if request_key in st.session_state.sent_requests:
        with message_area:
            st.info(
                "ℹ️ You have already submitted a request for this university. "
                "To request another letter, enter a different university."
            )
        return

    # ---- Generate letter and send email ----
    template_path = get_template_path(grad_class, gender)
    try:
        with message_area, st.spinner("⏳ Generating and sending your letter request..."):
            context = build_context(details, grad_class, gender)
            filename = safe_filename(
                details["full_name"],
                GRADUATING_CLASSES[grad_class]["slug"],
                details["university"],
            )
            with tempfile.TemporaryDirectory() as tmp_dir:
                letter_path = render_letter(template_path, context, Path(tmp_dir) / filename)
                send_request_email(details, grad_class, gender, template_path.name, letter_path)
    except smtplib.SMTPAuthenticationError:
        with message_area:
            st.error("❌ The request could not be sent (email login failed). Please notify Dr. Kwegyir.")
        return
    except Exception as exc:
        with message_area:
            st.error(f"❌ Something went wrong while sending your request: {exc}")
        return

    # ---- Success: move to the green circle screen ----
    st.session_state.sent_requests.add(request_key)
    st.session_state.draft = raw
    st.session_state.summary = {
        "name": details["full_name"],
        "grad_class": grad_class,
        "cwa": f"{details['cwa']:.2f}",
        "university": details["university"],
        "submitted_at": datetime.datetime.now(datetime.timezone.utc).strftime(
            "%B %d, %Y at %H:%M GMT"
        ),
    }
    go_to("success")


# ---------------------------------------------------------------------
# SCREEN 3: Success (green circle; no form shown)
# ---------------------------------------------------------------------
def render_success_screen():
    s = st.session_state.summary
    if not s:
        reset_all()
        st.rerun()

    st.markdown(
        '<div class="rl-success">'
        '<div class="rl-circle"><div class="rl-check"></div></div>'
        '<div class="rl-success-title">Request Submitted Successfully!</div>'
        f'<div class="rl-success-text">Thank you, <b>{html.escape(s["name"])}</b>. '
        "Your recommendation letter request has been sent to Dr. Kwegyir.</div>"
        "</div>",
        unsafe_allow_html=True,
    )

    with st.container(border=True):
        st.markdown("**Submission summary**")
        st.markdown(
            f"- **Name:** {s['name']}\n"
            f"- **Graduating Class:** {s['grad_class']}\n"
            f"- **CWA:** {s['cwa']}\n"
            f"- **University:** {s['university']}\n"
            f"- **Submitted:** {s['submitted_at']}"
        )

    st.caption("You may now close this page, or use the options below.")

    col1, col2 = st.columns(2)
    with col1:
        if st.button("📄 Request for another university"):
            st.session_state.draft["university"] = ""  # keep other details
            go_to("details")
    with col2:
        if st.button("🔄 Start a new request"):
            reset_all()
            st.rerun()


# =====================================================================
# MAIN
# =====================================================================
st.set_page_config(
    page_title="Graduate Recommendation Letter Request",
    page_icon="🎓",
    layout="centered",
)
st.markdown(CUSTOM_CSS, unsafe_allow_html=True)
init_state()

st.title("Graduate School Recommendation Letter Request")

step = st.session_state.step
if step == "details" and not (st.session_state.grad_class and st.session_state.gender):
    step = st.session_state.step = "select"

render_stepper(STEP_NUMBER[step])

if step == "select":
    render_select_screen()
elif step == "details":
    render_details_screen()
else:
    render_success_screen()
