"""
Reads results from {student}_Aptitude_Results.pdf and adds their aptitude information to students.csv

Input files:
- [{student}_Aptitude_Results.pdf] : Included in student's YouScience reports .zip file (instructions in Drive on getting these files)

Output files: 
- students.csv : Code will overwrite ./utils/students.csv current contents. Adding data needed for createSummaryDocx.py and createResumeDocx.py.
"""
import pandas as pd
import PyPDF2 

# Constants - accurate as of March 2026, will need to change if YouScience report format changes
PERSONAL_APPROACH_PG_NUMS = [5,7,9,11]
CORE_DRIVERS_PG_NUMS = [14,16,18,20,22,24]
AMPLIFIERS_PG_NUMS = [27,29,31,33,35]

def get_student_name(reader: PyPDF2.PdfReader) -> str:
    """Extracts the student's name from the first page of the PDF.

    Args:
        reader (PyPDF2.PdfReader): reader for PDF files

    Returns:
        str: Returns student's name in "Fname Lname" format
    """
    text = ''
    page = reader.pages[0] # Read first page
    text += page.extract_text()
    name = text.split("Profile\n", 1)[1].split("RESULTS", 1)[0] # Splices student name from text

    return name

def get_result_values(reader: PyPDF2.PdfReader, set: set) -> str | tuple[str, tuple[str, str] | tuple[str, str]]:
    """Reads PDF pages and extracts students aptitude results.

    Args:
        reader (PyPDF2.PdfReader): Reader of PDFs
        set (set): set of page numbers to be parsed

    Returns:
        str | tuple[str, tuple[str, str]] | tuple[str, str]: returns the results
    """
    (interpersonal_style,
    timeframe_orientation,
    work_approach,
    vocabulary,
    visual_comp_speed,
    inductive_reasoning,
    sequential_reasoning,
    spatial_visualization,
    idea_generation,
    numerical_reasoning) = [''] * 10

    results = ''
    
    for num in set:
        text = ''
        if num < (len(reader.pages) - 5): # 5 additional pages are given after results
            page = reader.pages[num]
            text += page.extract_text()

            # Split text into lines and create a DataFrame
            lines = text.split('\n')
            df = pd.DataFrame(lines, columns=['Text'])

            # Filter rows containing a specific keyword
            page_results_df = df[df['Text'].str.contains('- YOU')].to_string(header=False, index=False)
            cleaned = page_results_df.replace(" - YOU", "").strip()
            
            results += cleaned + ', '
            # Collect specific results needed for resume generation
            match num:
                case 5:
                    interpersonal_style = cleaned
                case 7:
                    timeframe_orientation = cleaned
                case 9:
                    work_approach = cleaned
                case 11:
                    vocabulary = cleaned
                case 14:
                    visual_comp_speed = cleaned
                case 16:
                    inductive_reasoning = cleaned
                case 18:
                    sequential_reasoning = cleaned
                case 20:
                    spatial_visualization = cleaned
                case 22:
                    idea_generation = cleaned
                case 24:
                    numerical_reasoning = cleaned
            
            personal_approach_values = (interpersonal_style, timeframe_orientation, work_approach, vocabulary)
            core_drivers_values = (visual_comp_speed, inductive_reasoning, sequential_reasoning, spatial_visualization, idea_generation, numerical_reasoning)
        
    if set == PERSONAL_APPROACH_PG_NUMS:
        return personal_approach_values
    if set == CORE_DRIVERS_PG_NUMS:
        return core_drivers_values
    else:
        return results

def add_aptitudes_to_CSV(csv_path: str, pdf_file: str) -> None:
    """Uses helper functions to read a YouScience Results PDF and add the data to a .csv 

    Args:
        csv_path (str): CSV file location
        pdf_file (str): Results PDF file location
    """
    # Open the PDF file
    pdf_reader = PyPDF2.PdfReader(pdf_file)

    # Extract text from PDF
    personal_approach_values = ()
    core_drivers_values = ()
    amplifiers_values = ''

    name = get_student_name(pdf_reader)
    personal_approach_values = get_result_values(pdf_reader, PERSONAL_APPROACH_PG_NUMS)
    core_drivers_values = get_result_values(pdf_reader, CORE_DRIVERS_PG_NUMS)
    if len(pdf_reader.pages) > 32:
        amplifiers_values = get_result_values(pdf_reader, AMPLIFIERS_PG_NUMS)

    interpersonal_style, timeframe_orientation, work_approach, vocabulary = personal_approach_values
    visual_comp_speed, inductive_reasoning, sequential_reasoning, spatial_visualization, idea_generation, numerical_reasoning =core_drivers_values

    
    # Read students.csv
    csv_df = pd.read_csv(csv_path)
    
    # Replaces null values in students.csv
    for col in ['Personal Approach', 'Core Drivers', 'Amplifiers', 'Interpersonal Style', 'Inductive Reasoning', 'Timeframe Orientation']:
        csv_df[col] = csv_df[col].astype('string')
        
    # Add test results to students.csv
    csv_df.loc[csv_df['Student Full Name'] == name, 'Personal Approach'] = ", ".join(personal_approach_values)
    csv_df.loc[csv_df['Student Full Name'] == name, 'Core Drivers'] = ", ".join(core_drivers_values)
    csv_df.loc[csv_df['Student Full Name'] == name, 'Amplifiers'] = amplifiers_values
    
    csv_df.loc[csv_df['Student Full Name'] == name, 'Interpersonal Style'] = interpersonal_style
    csv_df.loc[csv_df['Student Full Name'] == name, 'Timeframe Orientation'] = timeframe_orientation
    csv_df.loc[csv_df['Student Full Name'] == name, 'Work Approach'] = work_approach
    csv_df.loc[csv_df['Student Full Name'] == name, 'Vocabulary'] = vocabulary

    csv_df.loc[csv_df['Student Full Name'] == name, 'Visual Comparison Speed'] = visual_comp_speed
    csv_df.loc[csv_df['Student Full Name'] == name, 'Inductive Reasoning'] = inductive_reasoning
    csv_df.loc[csv_df['Student Full Name'] == name, 'Sequential Reasoning'] = sequential_reasoning
    csv_df.loc[csv_df['Student Full Name'] == name, 'Spatial Visualization'] = spatial_visualization
    csv_df.loc[csv_df['Student Full Name'] == name, 'Idea Generation'] = idea_generation
    csv_df.loc[csv_df['Student Full Name'] == name, 'Numerical Reasoning'] = numerical_reasoning

    # Save the updated CSV
    csv_df.to_csv(csv_path, index=False)
    