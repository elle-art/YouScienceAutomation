# Resume Automation
Small utility to read YouScience data from a PDF to a CSV and generate DOCX from the results via predefined DOCX templates.

Authors: Aditi Rao, Maria Villalobos, Danielle Stewart
## Overview

`createResumeDocx.py` and `createSummaryDocx.py` reads student records from `./utils/students.csv`, fills placeholders in a DOCX template located at `./utils/`, and writes generated documents to `./resumes/` and `./summaries/`.

Placeholders in the template use the format `<<PLACEHOLDER>>` and are mapped from CSV columns via the `FIELD_MAP` in `createResume.py`.

## Prerequisites

- Python 3.8+ (tested with 3.10/3.11)
- Install dependencies:
        pip install -r requirements.txt
- Poppler Path (Need for createSummaryDocx.py -> getGraphsfromPDF.py)
        1. Install from here: https://github.com/oschwartz10612/poppler-windows/releases
        2. Edit line 17 in YSAutomationHandler.py POPPLER_PATH = [your install path]
- Download students.csv and Individual Student Reports - YouScience from Google Drive

## Usage
Run the script:
        python YSAutomationHandler.py

To customize:
- Update `./utils/template.docx` with placeholders like `<<NAME>>`, `<<EMAIL>>`, etc.
- Update `FIELD_MAP` in `createResume.py` and `createSummaryDocx.py to map CSV column names to placeholders.
- Edit `DUMMY_VALUES` in `createResume.py` to control fallback values for missing fields.
- Edit `addAptitudesfromPDF.py` to grab different values from a student's Aptitude_Results.pdf
- Comment out functions in main() of `YSAutomationHandler.py` to get the results you need (i.e. only needing to populate the csv 
    or the resumes but not the summaries)
- Fill `.\utils\aptitude_results\Individual Student Reports - YouScience` with only the student folders you need for generation

## Project layout
- [YSAutomationHandler.py] - main script
- [createResumeDocx.py] – resume generation script
- [createSummaryDocx.py] – summary generation script
- [requirements.txt] – Python dependencies
---
- [resumes/] – output folder for generated resumes
- [summaries/] - output folder for generated summaries
---
- [utils/students.csv] – input CSV, holds student data
- [utils/dictionary.csv] - holds definitions of YS aptitudes
- [utils/template.docx] – DOCX template for resume generation
- [utils/summary_template.docx] – DOCX template for summary generation
- [`utils/aptitude_results/Individual Student Reports - YouScience`] - Holds student folders with reports, can be downloaded 
    directly from Google Drive. 
---
- [pdf_csv_transformations/addAptitudesfromPDF.py] - reads info from PDF into CSV
- [pdf_csv_transformations/addSummary.py] - generates summaries based on CSV data, and adds them back to CSV
- [pdf_csv_transformations/getIMGfromPDF.py] - rasters PDF to PNGs and crops images 
- [pdf_csv_transformations/transformations.py] - transforms CSV columns and rows to support Docx generation


## Notes
- Generated resumes are saved as `./resumes/<StudentName>_Resume.docx` (spaces removed from name).
- The current code does not handle first names with spaces. You can alter the code or modify the folder names if a student name does not match the conventional "FirstName LastName" format.
- If you edit the template in Microsoft Word, there might be formatting issues when you open in Google Docs. For best results, edit/create templates in Google Docs and export as a .docx.

## License
No license specified. Use and modify freely for personal/internal use.
