import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor

# --- Mapping CSV columns to placeholders ---
FIELD_MAP = {
    "Student Full Name": "NAME",
    "Phone": "PHONE",
    "Email": "EMAIL",
    "Location": "LOCATION",
    "School": "SCHOOL",
    "Summary": "SUMMARY",
    "Skill 1": "SKILL1",
    "Skill 2": "SKILL2",
    "Skill 3": "SKILL3",
    "Skill 4": "SKILL4",
    "Skill 5": "SKILL5",
    "Skill 6": "SKILL6",
    # Add more CSV mappings as needed
}

# --- All placeholders in template ---
ALL_PLACEHOLDERS = [
    "NAME", "PHONE", "EMAIL", "LOCATION", "SUMMARY",
    "SCHOOL", "LOCATION", "DEGREE", "DURATION", "COURSES",
    "SKILL1", "SKILL2", "SKILL3", "SKILL4", "SKILL5", "SKILL6",
    "POSITION1", "DURATION1", "COMPANY1", "LOCATION1", "POINT1", "POINT2",
    "POSITION2", "DURATION2", "COMPANY2", "LOCATION2", "POINT3", "POINT4",
    "PROJECT1", "PROPOINT1", "PROPOINT2", "PROJECT2", "PROPOINT3", "PROPOINT4",
    "ACHIEVEMENT1", "ACHPOINT1", "ACHIEVEMENT2", "ACHPOINT2",
    "REF1NAME", "REF1ORG", "REF2NAME", "REF2ORG", "REF1TITLE", "REF2TITLE",
    "REF1REL", "REF2REL", "REF1CONT", "REF2CONT"
]

# --- Dummy values for missing placeholders ---
DUMMY_VALUES = {
    "NAME": "FirstName LastName",
    "PHONE": "(123) 456-7890",
    "EMAIL": "f.lastname@example.com",
    "LOCATION": "City, State",
    "SUMMARY": "Motivated student with strong leadership and academic skills seeking opportunities to contribute and grow. Thoughtful and dedicated with a passion for learning. Eager to apply skills in real-world settings. Committed to excellence and continuous improvement.",
    "SCHOOL": "High School XYZ",
    "LOCATION": "City, State",
    "DEGREE": "High School Diploma",
    "DURATION": "20XX - Present",
    "COURSES": "Course 1, Course 2, Course 3, Course 4",
    "SKILL1": "Skill 1",
    "SKILL2": "Skill 2",
    "SKILL3": "Skill 3",
    "SKILL4": "Skill 4",
    "SKILL5": "Skill 5",
    "SKILL6": "Skill 6",
    "POSITION1": "Position Title1",
    "DURATION1": "Month 20XX - Present",
    "COMPANY1": "Company/Organization 1",
    "LOCATION1": "City, State",
    "POINT1": "Responsibility or achievement 1",
    "POINT2": "Responsibility or achievement 2",
    "POSITION2": "Position Title 2",
    "DURATION2": "Month 20XX - Month 20XX",
    "COMPANY2": "Company/Organization 2",
    "LOCATION2": "City, State",
    "POINT3": "Responsibility or achievement 3",
    "POINT4": "Responsibility or achievement 4",
    "PROJECT1": "Extracurricular Title 1",
    "PROPOINT1": "Responsibility or achievement 1",
    "PROPOINT2": "Responsibility or achievement 2",
    "PROJECT2": "Extracurricular Title 2",
    "PROPOINT3": "Responsibility or achievement 3",
    "PROPOINT4": "Responsibility or achievement 4",
    "ACHIEVEMENT1": "Achievement Title 1",
    "ACHPOINT1": "Description of Achievement 1",
    "ACHIEVEMENT2": "Achievement Title 2",
    "ACHPOINT2": "Description of Achievement 2",
    "REF1NAME": "FirstName LastName",
    "REF1ORG": "Company/Organization 1",
    "REF2NAME": "FirstName LastName",
    "REF2ORG": "Company/Organization 2",
    "REF1TITLE": "Reference 1 Title",
    "REF2TITLE": "Reference 2 Title",
    "REF1REL": "Reference 1 Relationship",
    "REF2REL": "Reference 2 Relationship",
    "REF1CONT": "ref1@example.com",
    "REF2CONT": "ref2@example.com"
}
# --- Helper to set run font ---
def set_run_font(run, font_name="Cambria", font_size=None):
    run.font.name = font_name
    if font_size:
        run.font.size = Pt(font_size)

# --- Set font for entire document ---
def set_font_for_document(doc, font_name="Cambria", font_size=None):
    # Paragraphs in main document
    for p in doc.paragraphs:
        for run in p.runs:
            set_run_font(run, font_name, font_size)

    # Tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        set_run_font(run, font_name, font_size)

    # Headers and footers
    for section in doc.sections:
        for p in section.header.paragraphs:
            for run in p.runs:
                set_run_font(run, font_name, font_size)
        for p in section.footer.paragraphs:
            for run in p.runs:
                set_run_font(run, font_name, font_size)

# --- Placeholder formatting rules ---
PLACEHOLDER_FORMATS = {
    # Main details formatting
    "NAME": {"bold": True, "font_size": 24},

    # Education formatting
    "SCHOOL": {"bold": True},
    "LOCATION": {"bold": True},
    "DEGREE": {"italic": True},
    "DURATION": {"italic": True},

    # Experience formatting
    "POSITION1": {"bold": True},
    "DURATION1": {"bold": True},
    "POSITION2": {"bold": True},
    "DURATION2": {"bold": True},
    "COMPANY1": {"italic": True},
    "COMPANY2": {"italic": True},
    "LOCATION1": {"italic": True},
    "LOCATION2": {"italic": True},

    # Projects and achievements formatting
    "PROJECT1": {"bold": True},
    "PROJECT2": {"bold": True},
    "ACHIEVEMENT1": {"bold": True},
    "ACHIEVEMENT2": {"bold": True},

    # References formatting
    "REF1NAME": {"bold": True},
    "REF2NAME": {"bold": True},
    "REF1ORG": {"bold": True},
    "REF2ORG": {"bold": True},
    "REF1TITLE": {"italic": True},
    "REF2TITLE": {"italic": True},
    "REF1REL": {"italic": True},
    "REF2REL": {"italic": True},
    "REF1CONT": {"italic": True},
    "REF2CONT": {"italic": True},
}

# --- Replace placeholder in a paragraph, preserve formatting ---
def replace_placeholder_in_paragraph(paragraph, placeholder, value, formatting_map=None):
    full_text = ''.join(run.text for run in paragraph.runs)
    if placeholder in full_text:
        new_text = full_text.replace(placeholder, str(value))
        # Clear all runs
        for run in paragraph.runs:
            run.text = ""
        # Add new run with replaced text
        new_run = paragraph.add_run(new_text)
        # Apply formatting if defined
        if formatting_map and placeholder.strip('<>') in formatting_map:
            fmt = formatting_map[placeholder.strip('<>')]
            font = new_run.font
            if "bold" in fmt:
                font.bold = fmt["bold"]
            if "italic" in fmt:
                font.italic = fmt["italic"]
            if "underline" in fmt:
                font.underline = fmt["underline"]
            if "font_size" in fmt:
                from docx.shared import Pt
                font.size = Pt(fmt["font_size"])
            if "color" in fmt:
                from docx.shared import RGBColor
                font.color.rgb = fmt["color"]

# --- Fill DOCX template ---
def fill_template_with_dummy(template_path, output_path, data):
    doc = Document(template_path)

    # Combine CSV data with dummy values
    combined_data = {}
    for ph in ALL_PLACEHOLDERS:
        val = data.get(ph, "")
        if val is None or str(val).strip() == "" or str(val).lower() == "nan":
            combined_data[ph] = DUMMY_VALUES.get(ph, f"[{ph}]")
        else:
            combined_data[ph] = str(val)

    # Detect placeholder clashes
    reverse_map = {}
    for k, v in FIELD_MAP.items():
        if v in reverse_map:
            print(f"⚠️ Warning: Placeholder '{v}' is mapped from multiple CSV fields: '{reverse_map[v]}' and '{k}'")
        else:
            reverse_map[v] = k

    # Replace in paragraphs
    for p in doc.paragraphs:
        for key, value in combined_data.items():
            replace_placeholder_in_paragraph(p, f"<<{key}>>", value, formatting_map=PLACEHOLDER_FORMATS)

    # Replace in tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for key, value in combined_data.items():
                        replace_placeholder_in_paragraph(p, f"<<{key}>>", value, formatting_map=PLACEHOLDER_FORMATS)

    # Replace in headers and footers
    for section in doc.sections:
        header = section.header
        for p in header.paragraphs:
            for key, value in combined_data.items():
                replace_placeholder_in_paragraph(p, f"<<{key}>>", value, formatting_map=PLACEHOLDER_FORMATS)
        footer = section.footer
        for p in footer.paragraphs:
            for key, value in combined_data.items():
                replace_placeholder_in_paragraph(p, f"<<{key}>>", value, formatting_map=PLACEHOLDER_FORMATS)

    set_font_for_document(doc, font_name="Cambria")
    doc.save(output_path)
    print(f"DOCX Resume saved → {output_path}")

# --- Main ---
def create_resume_docx():
    df = pd.read_csv("./utils/students.csv")
    # row = df.iloc[1] # For testing on a single .csv row, comment out next line and Shift+tab to fix indent
    
    for index, row in df.iterrows():
        # Map CSV columns to placeholders
        clean = {}
        for orig, placeholder in FIELD_MAP.items():
            value = row[orig] if orig in row else ""
            clean[placeholder] = str(value) if pd.notna(value) else ""

        student_name = clean.get("NAME", "student")
        output_filename = f"./resumes/{student_name} - Resume.docx"

        fill_template_with_dummy("./utils/template.docx", output_filename, clean)
        print(f"Saved → {output_filename}")
        # fill_template_with_dummy("./utils/template.docx", "./resumes/resume.docx", clean)
