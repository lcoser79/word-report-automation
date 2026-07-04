"""
================================================================================
AUTOMATED REPORT GENERATION SCRIPT
================================================================================
DESCRIPTION:
This script automates the process of extracting project data from a standardized
Excel spreadsheet and injecting it directly into a Word document template. 
It enforces strict directory layout rules and handles data formatting 
automatically (such as localized Brazilian Real currency and standard date formats).

WORKFLOW:
1. Validates that exactly one Excel (.xlsx) and one Word (.docx) file exist 
   inside the target input directory, ignoring hidden temporary system files.
2. Extracts raw project metrics from cells B1 through B6 in the sheet 'dados_projeto'.
3. Translates dates and currency values into human-readable regional formats.
4. Scans the Word template for plain text placeholders wrapped in curly braces 
   (e.g., {clienteNome}) and replaces them dynamically with the formatted data.
5. Saves a new version of the file inside the output directory, prefixed with a
   highly accurate current timestamp string.

PREREQUISITES:
Ensure you have the required external handling libraries installed via pip:
    $ pip install openpyxl python-docx
================================================================================
"""

import os
import glob
from datetime import datetime
import openpyxl
from docx import Document

# ==========================================
# CONFIGURATION & PATH SETUP
# ==========================================
# We define relative directory paths based on the script's root folder execution.
# os.path.join handles directory slashes correctly regardless of OS (Windows vs Mac/Linux).
INPUT_DIR = os.path.join(".", "01_input_files")
OUTPUT_DIR = os.path.join(".", "02_output_files")

def validate_and_get_files():
    """
    Validates the input directory conditions.
    Scans for files and ensures exactly 1 Excel file and 1 Word file exist.
    If conditions aren't met, it halts execution to prevent processing errors.
    """
    # Safety Check: Verify the input directory actually exists before looking inside it
    if not os.path.exists(INPUT_DIR):
        raise FileNotFoundError(f"The input directory '{INPUT_DIR}' does not exist.")
        
    # Grab lists of all Excel (.xlsx) and Word (.docx) files in the directory
    excel_files = glob.glob(os.path.join(INPUT_DIR, "*.xlsx"))
    word_files = glob.glob(os.path.join(INPUT_DIR, "*.docx"))
    
    # CRITICAL CLEANUP: When Microsoft Office files are open, Windows creates invisible 
    # temporary owner files starting with "~$". We filter these out so they don't crash our script.
    excel_files = [f for f in excel_files if not os.path.basename(f).startswith("~$")]
    word_files = [f for f in word_files if not os.path.basename(f).startswith("~$")]

    # STRICT RULE CHECK: Halt the script immediately if file counts do not match the requirement
    if len(excel_files) != 1 or len(word_files) != 1:
        print("[ERROR] Automation halted.")
        print(f"Required: Exactly 1 Excel file and 1 Word file in '{INPUT_DIR}'.")
        print(f"Found: {len(excel_files)} Excel file(s) and {len(word_files)} Word file(s).")
        exit(1) # Exit status 1 signals an execution failure to the system
        
    # Return the exact paths of the two files as a tuple
    return excel_files[0], word_files[0]

def format_currency_brl(value):
    """
    Takes a numerical string or float from Excel and converts it into
    the standard Brazilian Real currency format (e.g., R$ 1.500,00).
    """
    try:
        # Step 1: Force the extracted cell value into a decimal float type
        float_val = float(value)
        # Step 2: Format to 2 decimal places using US standards first (e.g., 1,500.00)
        formatted = f"R$ {float_val:,.2f}"
        # Step 3: Swap commas and periods to transition to Brazilian notation (1.500,00)
        # 'X' is used as a temporary placeholder during the swap process
        return formatted.replace(",", "X").replace(".", ",").replace("X", ".")
    except (ValueError, TypeError):
        # Fallback: If cell is empty or contains unparseable text, return it as a raw string
        return str(value)

def format_date(value):
    """
    Takes a date value from Excel (which could be a native datetime object 
    or a raw string) and reformats it strictly into DD/MM/YYYY text format.
    """
    # Case A: openpyxl has already parsed the cell natively as a Python datetime object
    if isinstance(value, datetime):
        return value.strftime("%d/%m/%Y")
        
    # Case B: The date is sitting in the cell as raw text string (e.g., "2026-07-04 00:00:00")
    try:
        # Strip away any lingering timestamp parts by splitting at the space, then parse it
        dt = datetime.strptime(str(value).split()[0], "%Y-%m-%d")
        return dt.strftime("%d/%m/%Y")
    except ValueError:
        # Fallback: If it's a completely customized text date, leave it untouched
        return str(value)

def extract_excel_data(excel_path):
    """
    Opens the chosen Excel spreadsheet, navigates to the required sheet, 
    and reads target cells mapping them directly to our dataset variables.
    """
    print(f"[INFO] Reading Excel file: {os.path.basename(excel_path)}")
    
    # data_only=True ensures we read calculated values/strings, not raw formulas (e.g., =SUM(...))
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    
    # Safety Check: Ensure the required sheet name exists inside the workbook
    sheet_name = "dados_projeto"
    if sheet_name not in wb.sheetnames:
        print(f"[ERROR] Sheet '{sheet_name}' not found in the Excel file.")
        exit(1)
        
    ws = wb[sheet_name]
    
    # Create the key-value map. The values are automatically processed by our formatting helpers.
    data = {
        "clienteNome": str(ws["B1"].value or "").strip(),
        "projetoNome": str(ws["B2"].value or "").strip(),
        "projetoInicio": format_date(ws["B3"].value),
        "projetoTermino": format_date(ws["B4"].value),
        "projetoNumeroFuncionarios": int(ws["B5"].value or 0),
        "projetoPrecoFinal": format_currency_brl(ws["B6"].value)
    }
    
    wb.close() # Always close the workbook to free up system memory
    return data

def generate_word_report(template_path, data):
    """
    Opens the Word template, runs a text replacement loop targeting {keys},
    saves the modified file with a timestamp prefix, and safely terminates.
    """
    print(f"[INFO] Processing Word template: {os.path.basename(template_path)}")
    doc = Document(template_path)
    
    # INNER HELPER FUNCTION: Replaces text strings inside structural elements.
    # Why this way? MS Word frequently cuts strings like '{clienteNome}' into hidden XML "runs" 
    # internally (e.g., '{' and 'clienteNome' and '}'). Checking text at the paragraph level 
    # completely bypasses this fragmentation bug.
    def replace_in_paragraph(paragraph):
        for key, val in data.items():
            placeholder = f"{{{key}}}" # Builds the literal string target: e.g. "{clienteNome}"
            if placeholder in paragraph.text:
                # Overwrite paragraph text, replacing placeholders with formatted variables
                paragraph.text = paragraph.text.replace(placeholder, str(val))

    # Step 1: Scan and replace variables embedded in standard body paragraphs
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph)
                
    # Step 2: Scan and replace variables placed inside document tables or matrices
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                # Tables contain cells, which contain internal paragraphs
                for paragraph in cell.paragraphs:
                    replace_in_paragraph(paragraph)

    # Step 3: Output Setup. Generate the exact timestamp prefix string required
    os.makedirs(OUTPUT_DIR, exist_ok=True) # Dynamically generates output folder if missing
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S") # Generates YYYY-MM-DD_HH-MM-SS
    
    # Blend the prefix and filename together
    template_filename = os.path.basename(template_path)
    output_filename = f"{timestamp}_{template_filename}"
    output_path = os.path.join(OUTPUT_DIR, output_filename)
    
    # Step 4: Write all changes down to the new file path
    doc.save(output_path)
    print(f"[SUCCESS] Report successfully generated at: {output_path}")

def main():
    """
    Main Orchestrator pipeline logic.
    Executes tasks in logical chronological order.
    """
    # 1. Run validation rules on directory contents
    excel_path, word_path = validate_and_get_files()
    
    # 2. Open spreadsheet and collect variables
    project_data = extract_excel_data(excel_path)
    
    # 3. Apply variables onto a fresh timestamped Word copy
    generate_word_report(word_path, project_data)

# Ensures the code runs ONLY when executed directly (python report_automation.py)
# and prevents it from running automatically if imported as a module elsewhere.
if __name__ == "__main__":
    main()