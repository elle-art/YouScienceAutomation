import os
from pdf2image import convert_from_path
from PIL import Image

def get_student_graphs(pdf_path: str, poppler_path: str, output_dir: str) -> None:
    """Crops and extracts aptitude graph and CTE table from a student's YouScience Summary Report.
    NOTE: Cropping is accurate as of March 2026. If YouScience changes formatting coordinate values will need to be adjusted.

    Args:
        pdf_path (str): Path of file to be read
        poppler_path (str): Install location of poppler
        output_dir (str): Path of output directory, images will be saved here
    """
    pages = convert_from_path(
        pdf_path,
        dpi=300,
        poppler_path=poppler_path,  # adjust to your install
    )

    # Save the first page as a PNG
    pages[1].save("page1.png", "PNG")
    pages[2].save("page2.png", "PNG")

    img1 = Image.open("page1.png")
    img2 = Image.open("page2.png")

    # Cropping coordinates
    # NOTE: Cropping is accurate as of March 2026. If YouScience changes formatting coordinate values will need to be adjusted.
    # Tuple format: (left, upper, right, lower)
    apt_graph_coordinates = (130, 850, 3050, 1800)
    cte_table_coordinates = (130, 200, 3200, 700)
    
    # Gets aptitude graph
    apt_graph = img1.crop(apt_graph_coordinates)
    apt_graph.save(f"{output_dir}/apt_graph.png")

    # Gets CTE table
    cte_table = img2.crop(cte_table_coordinates)
    cte_table.save(f"{output_dir}/cte_table.png")

    # Delete temporary PNGs
    os.remove("page1.png")
    os.remove("page2.png")

def get_student_1pager(pdf_path: str, poppler_path: str, output_dir: str) -> None:
    """Crops and extracts screenshot from a student's YouScience One Page Summary.
    NOTE: Cropping is accurate as of March 2026. If YouScience changes formatting coordinate values will need to be adjusted.

    Args:
        pdf_path (str): Path of file to be read
        poppler_path (str): Install location of poppler
        output_dir (str): Path of output directory, images will be saved here
    """
    pages = convert_from_path(
        pdf_path,
        dpi=300,
        poppler_path=poppler_path  # adjust to your install
    )

    # Save the first page as a PNG
    pages[0].save("page.png", "PNG")

    img = Image.open("page.png")

    # Cropping coordinates
    # NOTE: Cropping is accurate as of March 2026. If YouScience changes formatting coordinate values will need to be adjusted.
    # Tuple format: (left, upper, right, lower)
    one_pager_coordinates = (110, 800, 2400, 2850)
    
    # Gets student one page summary
    one_pager = img.crop(one_pager_coordinates)
    one_pager.save(f"{output_dir}/one_pager.png")

    # Delete temporary PNGs
    os.remove("page.png")

