"""_summary_
"""
import os
from pdf_csv_transformations.getIMGfromPDF import get_student_graphs, get_student_1pager
from pdf_csv_transformations.addAptitudesfromPDF import add_aptitudes_to_CSV
from pdf_csv_transformations.transformations import transform_csv
from pdf_csv_transformations.addSummary import add_summaries_to_csv
from createResumeDocx import create_resume_docx
from createSummaryDocx import create_summary_docx

BASE_DIR = "./utils/aptitude_results/Individual Student Reports - YouScience/"
CSV_PATH = "./utils/students.csv"

# Poppler Path
# Need for createSummaryDocx.py -> getGraphsfromPDF.py 
# Install from here: https://github.com/oschwartz10612/poppler-windows/releases
POPPLER_PATH = r"C:\poppler\poppler-25.12.0\Library\bin" # change to your install path

def iter_pdfs(base_dir: str, filename: str):
    """
    Generator function to iterate through PDFs
    """
    for root, dirs, files in os.walk(base_dir):
        for file in files:
            if filename in file.lower():
                yield root, os.path.join(root, file)

def create_student_imgs():
    """
    Extracts images from all student's YouScience Summary Report PDF. Results are added to their folder and used to create their summary and resources document.
    """
    # Where student folder is '{BASE_DIR}/Fname L/' and pdf_path is '{BASE_DIR}/Fname L/Fname Lname - Student Summary Report.pdf'
    print("TASK: Extracting aptitude graphs, CTE tables, and one pagers....................................")
    for student_folder, pdf_path in iter_pdfs(BASE_DIR, "student summary report"):
        print("Processing:", pdf_path)
        get_student_graphs(pdf_path, POPPLER_PATH, student_folder)
        
    for student_folder, pdf_path in iter_pdfs(BASE_DIR, "one_page_summary"):
        print("Processing:", pdf_path)
        get_student_1pager(pdf_path, POPPLER_PATH, student_folder)
                    
    print("COMPLETE: Added images to student folders")

def add_all_results_data_to_CSV():
    """
    Adds results from all student's YouScience Aptitude Results/Summary. The data is added to students.csv
    """
    # Where student folder is '{BASE_DIR}/Fname L/' and pdf_path is '{BASE_DIR}/Fname L/Fname Lname - Student Summary Report.pdf'
    print("TASK: Extracting student personal approach, core drivers, and amplifiers data....................................")
    for root, pdf_path in iter_pdfs(BASE_DIR, "aptitude_summary"):
        print("Processing:", pdf_path)
        add_aptitudes_to_CSV(CSV_PATH, pdf_path)                    
    for root, pdf_path in iter_pdfs(BASE_DIR, "aptitude_results"):
        print("Processing:", pdf_path)
        add_aptitudes_to_CSV(CSV_PATH, pdf_path)  
    print("COMPLETE: Added YouScience results data to students.csv")
        
    print("TASK: Creating student summaries....................................")
    add_summaries_to_csv()
    print("COMPLETE: Added student summaries to students.csv")

    print("TASK: Cleaning data....................................")
    transform_csv() # required for Resume docx                 
    print("COMPLETE: Added YouScience results data to students.csv , creates, and added summaries to students.csv, and transformed file for automation")
    
def main():
    # Transform students.csv
    add_all_results_data_to_CSV() # required for Resume and Summary docx

    # Create YouScience Summary and Resources docx
    create_student_imgs() # required for Summary docx
    
    # These iterate through students.csv. To edit which student's files are generated, modify the loop in these files.
    create_resume_docx()
    create_summary_docx()

main()
