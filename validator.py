from pptx import Presentation
import re
import os

def generate_report(ppt_path):
    prs = Presentation(ppt_path)
    print("File loaded successfully ✅")

if __name__ == "__main__":
    ppt_file = r"C:\Users\ayboukil\Desktop\1.Template.pptx"
    print("EXISTS:", os.path.exists(ppt_file))
    generate_report(ppt_file)


# =========================
# 1. Vérifier champs vides
# =========================
def check_empty_fields(ppt_path):
    prs = Presentation(ppt_path)
    errors = []

    patterns_empty = [
        r"\.{3,}",   # ....
        r"XXXX",
        r"………"
    ]

    for i, slide in enumerate(prs.slides):
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text.strip()

                if text == "":
                    errors.append(f"Slide {i+1}: Empty field detected")

                for pattern in patterns_empty:
                    if re.search(pattern, text):
                        errors.append(
                            f"Slide {i+1}: Placeholder not filled → {text[:50]}"
                        )
    return errors


# =========================
# 2. Vérifier sections
# =========================
def check_required_sections(ppt_path):
    prs = Presentation(ppt_path)

    required_sections = [
        "TABLE OF CONTENT",
        "REFERENCES",
        "GOAL OF STUDY",
        "LEGEND",
        "CONCLUSION",
        "REVIEW",
        "COMPARISON"
    ]

    found_sections = set()

    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text.upper()

                for section in required_sections:
                    if section in text:
                        found_sections.add(section)

    missing = [s for s in required_sections if s not in found_sections]
    return missing


# =========================
# 3. Vérifier images
# =========================
def check_images(ppt_path):
    prs = Presentation(ppt_path)
    errors = []

    for i, slide in enumerate(prs.slides):
        image_found = False

        for shape in slide.shapes:
            if shape.shape_type == 13:  # Image
                image_found = True

        if not image_found:
            errors.append(f"Slide {i+1}: No image found")

    return errors


# =========================
# 4. Champs critiques
# =========================
def check_critical_fields(ppt_path):
    prs = Presentation(ppt_path)
    errors = []

    keywords = [
        "IDM NUMBER",
        "TASK ID",
        "EQUIPMENT NAME",
        "EQUIPMENT TAG",
        "AUTHOR",
        "REVIEWER",
        "DATE"
    ]

    for i, slide in enumerate(prs.slides):
        slide_text = ""

        for shape in slide.shapes:
            if shape.has_text_frame:
                slide_text += shape.text.upper()

        for key in keywords:
            if key in slide_text:
                if "..." in slide_text or "…" in slide_text:
                    errors.append(f"Slide {i+1}: {key} not filled")

    return errors


# =========================
# 5. Rapport final
# =========================
def generate_report(ppt_path):
    report = []

    report += check_empty_fields(ppt_path)
    report += check_images(ppt_path)

    missing_sections = check_required_sections(ppt_path)
    for sec in missing_sections:
        report.append(f"Missing section: {sec}")

    report += check_critical_fields(ppt_path)

    print("\n=== VALIDATION REPORT ===\n")

    if not report:
        print("✅ Template is FULLY complete")
    else:
        for r in report:
            print("❌", r)


# =========================
# UTILISATION
# =========================
if __name__ == "__main__":
    ppt_file = r"C:\Users\ayboukil\Desktop\1.Template.pptx"
    generate_report(ppt_file)