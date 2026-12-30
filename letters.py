"""
letters.py
----------
Shared configuration and letter-generation logic used by app.py and
manage_templates.py.

Edit the CONFIGURATION section to change the graduating classes, CWA bands,
wording inserted into the letters, or template locations. The web form
updates automatically.
"""
import datetime
import re
from pathlib import Path

from docxtpl import DocxTemplate

# =====================================================================
# CONFIGURATION
# =====================================================================
BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE_DIR / "templates"

# Dictionary key = label shown to students in the dropdown.
#   slug        -> used in the template file name: templates/<slug>_<Gender>.docx
#   letter_text -> what replaces {{ Graduating_Class }} inside the letter
#   min_cwa     -> lowest CWA for this class (inclusive)
#   max_cwa     -> upper limit (exclusive); None = no upper limit
# NOTE: Confirm these CWA bands against the official KNUST regulations.
GRADUATING_CLASSES = {
    "First Class": {
        "slug": "First_Class",
        "letter_text": "First Class Honours",
        "min_cwa": 70.0,
        "max_cwa": None,
    },
    "Second Class (Upper Division)": {
        "slug": "Second_Class_Upper",
        "letter_text": "Second Class Honours (Upper Division)",
        "min_cwa": 60.0,
        "max_cwa": 70.0,
    },
    "Second Class (Lower Division)": {
        "slug": "Second_Class_Lower",
        "letter_text": "Second Class Honours (Lower Division)",
        "min_cwa": 50.0,
        "max_cwa": 60.0,
    },
    "Pass": {
        "slug": "Pass",
        "letter_text": "a Pass",
        "min_cwa": 40.0,
        "max_cwa": 50.0,
    },
}

# Dictionary key = label shown to students AND used in the template file name.
GENDERS = {
    "Male":   {"title": "Mr.",   "he_she": "he",  "him_her": "him", "his_her": "his"},
    "Female": {"title": "Miss.", "he_she": "she", "him_her": "her", "his_her": "her"},
}

# Reject submissions where the CWA does not fall within the selected class band.
ENFORCE_CWA_CLASS_MATCH = True

# Every placeholder you may use inside a template.
AVAILABLE_PLACEHOLDERS = {
    "Name": "Student's full name, e.g. Jane Doe",
    "Name_Upper": "Student's full name in capitals, e.g. JANE DOE",
    "University_Applying_To": "University the student is applying to",
    "Project_Topic": "Final year project topic",
    "Graduating_Class": "Class wording from letter_text, e.g. First Class Honours",
    "CWA": "CWA to 2 decimal places, e.g. 72.45",
    "Year": "Year you began teaching the student",
    "Date": "Today's date, e.g. March 5, 2025",
    # Optional extras (not required, since you use separate gendered templates)
    "Title": "Mr. / Miss.",
    "Title_Upper": "MR. / MISS.",
    "he_she": "he / she",
    "He_She": "He / She",
    "him_her": "him / her",
    "his_her": "his / her",
    "His_Her": "His / Her",
}


# =====================================================================
# HELPERS
# =====================================================================
def get_template_path(grad_class: str, gender: str) -> Path:
    """Return the template path for a class/gender combination."""
    slug = GRADUATING_CLASSES[grad_class]["slug"]
    return TEMPLATE_DIR / f"{slug}_{gender}.docx"


def parse_cwa(raw: str):
    """Convert user input such as '72.45' or '72.45%' to a float (0-100), else None."""
    cleaned = raw.replace("%", "").strip()
    try:
        value = float(cleaned)
    except ValueError:
        return None
    return value if 0 <= value <= 100 else None


def cwa_matches_class(cwa: float, grad_class: str) -> bool:
    band = GRADUATING_CLASSES[grad_class]
    lo, hi = band["min_cwa"], band["max_cwa"]
    return cwa >= lo and (hi is None or cwa < hi)


def cwa_band_text(grad_class: str) -> str:
    """Human-readable CWA range, e.g. 'CWA of 60 – 69.99'."""
    band = GRADUATING_CLASSES[grad_class]
    lo, hi = band["min_cwa"], band["max_cwa"]
    if hi is None:
        return f"CWA of {lo:g} and above"
    return f"CWA of {lo:g} – {hi - 0.01:.2f}"


def today_long() -> str:
    """Date like 'March 5, 2025' (no leading zero on the day)."""
    d = datetime.date.today()
    return f"{d:%B} {d.day}, {d.year}"


def build_context(details: dict, grad_class: str, gender: str) -> dict:
    """Build the placeholder dictionary used to fill a template."""
    cls = GRADUATING_CLASSES[grad_class]
    g = GENDERS[gender]
    name = details["full_name"]
    return {
        "Name": name,
        "Name_Upper": name.upper(),
        "University_Applying_To": details["university"],
        "Project_Topic": details["project_topic"],
        "Graduating_Class": cls["letter_text"],
        "CWA": f"{details['cwa']:.2f}",
        "Year": details["year"],
        "Date": today_long(),
        "Title": g["title"],
        "Title_Upper": g["title"].upper(),
        "he_she": g["he_she"],
        "He_She": g["he_she"].capitalize(),
        "him_her": g["him_her"],
        "his_her": g["his_her"],
        "His_Her": g["his_her"].capitalize(),
    }


def render_letter(template_path: Path, context: dict, output_path: Path) -> Path:
    """Fill a template and save it to output_path."""
    doc = DocxTemplate(str(template_path))
    # autoescape=True stops characters like '&' (e.g. "Texas A&M") from corrupting the .docx
    doc.render(context, autoescape=True)
    doc.save(str(output_path))
    return Path(output_path)


def safe_filename(*parts: str) -> str:
    """Join parts into a safe .docx filename, e.g. Jane_Doe_First_Class_MIT.docx"""
    cleaned = [re.sub(r"[^A-Za-z0-9]+", "_", p).strip("_") for p in parts]
    return "_".join(p for p in cleaned if p) + ".docx"
