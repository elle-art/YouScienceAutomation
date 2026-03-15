import pandas as pd
from docx import Document
from docx.shared import Pt, Inches

BASE_DIR = "utils/aptitude_results/Individual Student Reports - YouScience"

# --- Mapping CSV columns to placeholders ---
FIELD_MAP = {
    "Student Full Name": "FULLNAME",
    "Grade": "GRADE",
    "YS Test Term": "TERM",
    "Interpersonal Style": "NAME1",
    "Timeframe Orientation": "NAME2",
    "Work Approach": "NAME3",
    "Vocabulary": "NAME4",
    "Visual Comparison Speed": "NAME5",
    "Inductive Reasoning": "NAME6",
    "Sequential Reasoning": "NAME7",
    "Spatial Visualization": "NAME8",
    "Idea Generation": "NAME9",
    "Numerical Reasoning": "NAME0"
    # Add more CSV mappings as needed
}

# --- All placeholders in template ---
ALL_PLACEHOLDERS = ["FULLNAME", "GRADE", "TERM", "FNAME", "APTITUDEGRAPHIMG", "1PAGERIMG", "CTETABLEIMG"]

for i in range(10):
    ALL_PLACEHOLDERS.append(f"NAME{i}")
    ALL_PLACEHOLDERS.append(f"DESCRIPTION{i}")
    ALL_PLACEHOLDERS.append(f"INSIGHT{i}")

# --- Dummy values for missing placeholders ---
DUMMY_VALUES = {
    "FULLNAME": "FirstName LastName",
    "GRADE": "XXth", 
    "TERM": "Term 20XX", 
    "DESCRIPTION1": "Description", 
    "INSIGHT1": "Insight", 
    "FNAME": "Firstname",
}

for i in range(10):
    DUMMY_VALUES[f"NAME{i}"] = 'Name'
    DUMMY_VALUES[f"DESCRIPTION{i}"] = 'Description'
    DUMMY_VALUES[f"INSIGHT{i}"] = 'Insight'

# --- Helper to set run font ---
def set_run_font(run, font_name="Helvetica", font_size=None):
    run.font.name = font_name
    if font_size:
        run.font.size = Pt(font_size)

# --- Set font for entire document ---
def set_font_for_document(doc, font_name="Helvetica", font_size=None):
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


# --- Helper to replace text with images ---
def replace_placeholder_with_image(paragraph, placeholder, image_path, width=None):
    full_text = ''.join(run.text for run in paragraph.runs)

    if placeholder in full_text:
        # Clear paragraph
        for run in paragraph.runs:
            run.text = ""

        # Insert image
        run = paragraph.add_run()
        if width:
            run.add_picture(image_path, width=Inches(width))
        else:
            run.add_picture(image_path)

# --- Placeholder formatting rules ---
PLACEHOLDER_FORMATS = {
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
            if "font_size" in fmt:
                font.size = Pt(fmt["font_size"])

def first_last_initial(full_name: str) -> str:
    parts = full_name.split()
    if not parts:
        return ""
    first = parts[0]
    last_initial = parts[-1][0]  # last word's first letter
    return first, f"{first} {last_initial}"

# --- Fill DOCX template ---
def fill_template(template_path, output_path, data, student_name):
    doc = Document(template_path)
    fname, fname_linitial = first_last_initial(student_name)
    
    IMAGE_PLACEHOLDERS = {
        "<<APTITUDEGRAPHIMG>>": f"{BASE_DIR}/{fname_linitial}/apt_graph.png",
        "<<1PAGERIMG>>": f"{BASE_DIR}/{fname_linitial}/{fname}_Aptitude_Reports/one_pager.png",
        "<<CTETABLEIMG>>": f"{BASE_DIR}/{fname_linitial}/cte_table.png"
    }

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
            # Replace images
        for ph, img_path in IMAGE_PLACEHOLDERS.items():
            replace_placeholder_with_image(p, ph, img_path, width=6)
        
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

    set_font_for_document(doc, font_name="Helvetica")
    doc.save(output_path)
    print(f"DOCX Summary saved → {output_path}")

# --- Main ---
def create_summary_docx():
    df = pd.read_csv("./utils/students.csv")
    ys_df = pd.read_csv("./utils/dictionary.csv")
    row = df.iloc[1] # For testing on a single .csv row, comment out next line and Shift+tab to fix indent
    
    for index, row in df.iterrows():
        # Map CSV columns to placeholders
        if pd.notna(row["Personal Approach"]) and row["Personal Approach"] != "": # filters for students with YS data
            clean = {}
            for orig, placeholder in FIELD_MAP.items():
                value = row[orig] if orig in row else ""
                clean[placeholder] = str(value) if pd.notna(value) else ""
                
            if clean.get("FULLNAME"):
                clean["FNAME"] = clean.get("FULLNAME", "").split()[0]
                
            for i in range(10):
                if clean.get(f"NAME{i}"):
                    description = ys_df.loc[ys_df["Assignment Title"] == clean.get(f"NAME{i}", ""), "Assignment Description"]
                    if not description.empty:
                        clean[f"DESCRIPTION{i}"] = description.iloc[0]
                        
                    insight = ys_df.loc[ys_df["Assignment Title"] == clean.get(f"NAME{i}", ""), "Insight"]
                    if not insight.empty:
                        clean[f"INSIGHT{i}"] = insight.iloc[0]

            student_name = clean.get("FULLNAME", "student")

            output_filename = f"./summaries/{student_name} - YouScience Summary and Resources.docx"

            fill_template("./utils/summary_template.docx", output_filename, clean, student_name)
            print(f"Saved → {output_filename}")
