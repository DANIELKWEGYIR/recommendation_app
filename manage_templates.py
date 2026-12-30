"""
manage_templates.py
-------------------
Helper for managing the letter templates. Run locally:

    python manage_templates.py seed      # create templates/ and copy Male.docx / Female.docx
                                         # into all 8 class/gender slots (as starting drafts)
    python manage_templates.py check     # confirm all templates exist and use valid placeholders
    python manage_templates.py preview   # render every template with sample data into previews/
"""
import argparse
import shutil
import sys

from docxtpl import DocxTemplate

from letters import (
    AVAILABLE_PLACEHOLDERS,
    BASE_DIR,
    GENDERS,
    GRADUATING_CLASSES,
    TEMPLATE_DIR,
    build_context,
    get_template_path,
    render_letter,
)


def all_combinations():
    for grad_class in GRADUATING_CLASSES:
        for gender in GENDERS:
            yield grad_class, gender


def seed():
    TEMPLATE_DIR.mkdir(exist_ok=True)
    for grad_class, gender in all_combinations():
        source = BASE_DIR / f"{gender}.docx"
        dest = get_template_path(grad_class, gender)
        if dest.exists():
            print(f"  skip     {dest.name} (already exists)")
        elif not source.exists():
            print(f"  MISSING  source {source.name}; cannot create {dest.name}")
        else:
            shutil.copy(source, dest)
            print(f"  created  {dest.name}  (copy of {source.name})")
    print("\nNow open each file in templates/ and edit the wording for that class.")


def check() -> bool:
    known = set(AVAILABLE_PLACEHOLDERS)
    all_ok = True
    for grad_class, gender in all_combinations():
        path = get_template_path(grad_class, gender)
        if not path.exists():
            print(f"  MISSING  {path.name}")
            all_ok = False
            continue
        try:
            used = DocxTemplate(str(path)).get_undeclared_template_variables()
        except Exception as exc:
            print(f"  ERROR    {path.name}: {exc}")
            all_ok = False
            continue
        unknown = used - known
        if unknown:
            print(f"  WARNING  {path.name}: unknown placeholder(s) {sorted(unknown)}")
            all_ok = False
        else:
            print(f"  OK       {path.name}  uses {sorted(used)}")
    print("\n✅ All templates are ready." if all_ok else "\n⚠️ Please fix the issues above.")
    return all_ok


def preview():
    out_dir = BASE_DIR / "previews"
    out_dir.mkdir(exist_ok=True)
    for grad_class, gender in all_combinations():
        path = get_template_path(grad_class, gender)
        if not path.exists():
            print(f"  skip     {path.name} (missing)")
            continue
        details = {
            "full_name": "Jane Doe" if gender == "Female" else "John Doe",
            "university": "Texas A&M University",  # contains '&' to test escaping
            "project_topic": "AI in Renewable Energy",
            "cwa": GRADUATING_CLASSES[grad_class]["min_cwa"] + 2.5,
            "year": "2021",
        }
        out = out_dir / f"PREVIEW_{path.name}"
        render_letter(path, build_context(details, grad_class, gender), out)
        print(f"  rendered {out.name}")
    print(f"\nOpen the files in {out_dir} to review them.")


def main():
    parser = argparse.ArgumentParser(description="Manage recommendation letter templates.")
    parser.add_argument("command", choices=["seed", "check", "preview"])
    args = parser.parse_args()

    if args.command == "seed":
        seed()
    elif args.command == "check":
        sys.exit(0 if check() else 1)
    else:
        preview()


if __name__ == "__main__":
    main()
