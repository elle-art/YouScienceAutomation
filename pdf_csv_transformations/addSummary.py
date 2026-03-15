import pandas as pd

# File paths
INPUT_CSV_PATH = "./utils/students.csv"
OUTPUT_CSV_PATH = "./utils/students.csv"

# Column names. Change to the column names on students.csv
INTERPERSONAL_STYLE_COL = "Interpersonal Style"
INDUCTIVE_REASONING_COL = "Inductive Reasoning"
TIMEFRAME_ORIENTATION_COL = "Timeframe Orientation"
SUMMARY_COL = "Summary" #Output column name

# -----------------------
# Mapping dictionaries
# -----------------------

# Adjective1 (Interpersonal Style)
ADJ1_MAP = {
    "Blended Energizer": "Adaptable",
    "Extrovert": "Collaborative",
    "Introvert": "Reflective"
}

# Adjective2 (Inductive Reasoning)
ADJ2_MAP = {
    "Investigator": "curious",
    "Diagnostic Problem Solver": "insightful",
    "Fact Checker": "analytical"
}

# Adjective3 (Timeframe Orientation)
ADJ3_MAP = {
    "Present Focuser": "Action-oriented and dedicated",
    "Future Focuser": "Goal-oriented and dedicated",
    "Balanced Focuser": "Steady and adaptable"
}

# Adjective4 (Inductive Reasoning - closing sentence)
ADJ4_MAP = {
    "Investigator": "Committed to continuous learning and thoughtful problem-solving.",
    "Diagnostic Problem Solver": "Driven to improve solutions and think critically about challenges.",
    "Fact Checker": "Dedicated to careful analysis and well-informed decision-making."
}


def read_students_csv(path):
    """Reads the transformed students CSV."""
    return pd.read_csv(path)


def create_summary_column(df):
    """Creates the summary column based on aptitude mappings."""

    adjective1 = df[INTERPERSONAL_STYLE_COL].map(ADJ1_MAP)
    adjective2 = df[INDUCTIVE_REASONING_COL].map(ADJ2_MAP)
    adjective3 = df[TIMEFRAME_ORIENTATION_COL].map(ADJ3_MAP)
    adjective4 = df[INDUCTIVE_REASONING_COL].map(ADJ4_MAP)

    df[SUMMARY_COL] = (
        adjective1 + " and " +
        adjective2 +
        " student seeking opportunities to contribute and grow. " +
        adjective3 +
        " with a passion for learning. Eager to apply skills in real-world settings. " +
        adjective4
    )

    return df


def add_summaries_to_csv():
    """Script to create student summaries based on aptitude results."""
    
    df = read_students_csv(INPUT_CSV_PATH)

    df = create_summary_column(df)

    df.to_csv(OUTPUT_CSV_PATH, index=False)

    print(f"File successfully exported to: {OUTPUT_CSV_PATH}")
