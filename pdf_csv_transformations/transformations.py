import pandas as pd
from datetime import datetime

CURRENT_YEAR = datetime.now().year

# File paths
STUDENTS_CSV_PATH = "./utils/students.csv"
OUTPUT_CSV_PATH = "./utils/students.csv"

# Column names. Change to the column names on students.csv
HS_START_YEAR_COL = "HS Start Year"
HS_GRAD_YEAR_COL = "HS Graduation Year"
DURATION_COL = "Duration"
TOP_WORDS = "Top Words"
SKILL1 = "Skill 1"
SKILL2 = "Skill 2"
SKILL3 = "Skill 3"
SKILL4 = "Skill 4"
SKILL5 = "Skill 5"
SKILL6 = "Skill 6"


def read_students_csv(path):
    """Reads students.csv and preserves blanks as empty strings."""
    return pd.read_csv(path, dtype=str, keep_default_na=False)

def normalize_year_columns(df):
    """Trims whitespace and returns normalized year strings plus missing masks."""
    start_str = df[HS_START_YEAR_COL].astype(str).str.strip()
    grad_str = df[HS_GRAD_YEAR_COL].astype(str).str.strip()

    start_missing = start_str.eq("")
    grad_missing = grad_str.eq("")

    return start_str, grad_str, start_missing, grad_missing

def convert_to_int(year_series):
    """Converts a year string series to nullable integers."""
    return pd.to_numeric(year_series, errors="coerce").astype("Int64")

def add_duration_column(df):
    """Creates the Duration column."""

    start_str, grad_str, start_missing, grad_missing = normalize_year_columns(df)

    start_int = convert_to_int(start_str)
    grad_int = convert_to_int(grad_str)

    df[DURATION_COL] = ""  # default blank

    mask_start_ok = ~start_missing & start_int.notna()

    # Present if graduation year is blank or in the future
    mask_present = mask_start_ok & (grad_missing | (grad_int >= CURRENT_YEAR))
    df.loc[mask_present, DURATION_COL] = (
        start_int.loc[mask_present].astype(str) + " - Present"
    )

    # Otherwise start - grad
    mask_past = mask_start_ok & grad_int.notna() & (grad_int < CURRENT_YEAR)
    df.loc[mask_past, DURATION_COL] = (
        start_int.loc[mask_past].astype(str) + " - " + grad_int.loc[mask_past].astype(str)
    )

    return df

def separate_skills(df):
    skills_df = df[TOP_WORDS].str.split(',', expand=True)
    skills_df = skills_df.apply(lambda col: col.str.strip())

    df[SKILL1] = skills_df[0]
    df[SKILL2] = skills_df[1]
    df[SKILL3] = skills_df[2]
    df[SKILL4] = skills_df[3]
    df[SKILL5] = skills_df[4]
    df[SKILL6] = skills_df[5]

    return df

def transform_csv():
    """Script to transform students.csv file and add necessary columns."""
    
    df = read_students_csv(STUDENTS_CSV_PATH)
    df = add_duration_column(df)
    df = separate_skills(df)

    df.to_csv(OUTPUT_CSV_PATH, index=False)

    print(f"File successfully exported to: {OUTPUT_CSV_PATH}")
