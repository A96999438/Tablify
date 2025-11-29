

'''
import os
import re
import warnings
import camelot
import pdfplumber
from openpyxl import Workbook

# Suppress warnings
warnings.filterwarnings("ignore")

# ---------- CONFIGURATION ----------
PDF_FOLDER = os.path.join(os.getcwd(), "pdfs")  # Folder containing PDFs
OUTPUT_FILE = os.path.join(os.getcwd(), "extracted_parts_list.xlsx")

PARTS_LIST_KEYWORDS = ["parts list", "part list", "parts lists"]  # Case-insensitive partial matches
COLUMN_KEYWORDS_QTY = ["quality", "quantity", "qty", "quality quant"]
COLUMN_KEYWORDS_DEVICE = ["device tag", "function"]

MIN_QUANTITY_FILL_RATIO = 0.5
# -----------------------------------

def extract_reference_number(filename, pdf_text=""):
    """Extract reference number from filename or PDF text."""
    match = re.search(r"(5000\d+)", filename)
    if match:
        return match.group(1)

    match = re.search(r"(5000\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    match = re.search(r"Ref\.?\s*No\.?\s*[:\-]?\s*(\S+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    match = re.search(r"(SO-\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    return "UNKNOWN"

def normalize_row(row):
    """Normalize row for comparison (lowercase, strip spaces)."""
    return [str(cell).strip().lower() for cell in row]

def contains_keyword_in_header(header_row, keywords):
    """Check if any keyword exists in header row."""
    for idx, cell in enumerate(header_row):
        if any(kw in str(cell).lower() for kw in keywords):
            return True, idx
    return False, None

def quantity_column_filled_ratio(table_data, qty_col_index):
    """Check ratio of filled Quantity cells."""
    if qty_col_index is None:
        return 0
    filled_count = 0
    total_rows = 0
    for row in table_data[1:]:
        if qty_col_index < len(row):
            cell_value = str(row[qty_col_index]).strip()
            if cell_value:
                filled_count += 1
        total_rows += 1
    return filled_count / total_rows if total_rows > 0 else 0

def clean_table_data(table_data):
    """Remove unwanted rows from table and strip trailing empty columns."""
    cleaned = []
    for row in table_data:
        row = [str(cell).strip() for cell in row]
        while row and not row[-1]:  # remove trailing empty cells
            row.pop()
        row_text = " ".join(row).strip()
        if not row_text:
            continue
        if re.fullmatch(r"(?:[A-Z],?\s*)+", row_text) or re.fullmatch(r"(?:\d+,?\s*)+", row_text):
            continue
        if "abb" in row_text.lower() and len(row_text) < 50:
            continue
        if re.search(r"©\s*Copyright.*ABB.*All rights reserved", row_text, re.IGNORECASE):
            continue
        cleaned.append(row)
    return cleaned

def extract_with_pdfplumber(page):
    """Fallback extraction using pdfplumber if Camelot fails."""
    table = page.extract_table()
    if not table:
        return []
    return clean_table_data(table)

def extract_parts_list_tables_merged(pdf_path, filename):
    """Extract and merge all Parts List tables from a PDF into one, with Reference No."""
    merged_table = []
    header_row_normalized = None
    title_added = False
    reference_no = "UNKNOWN"

    try:
        with pdfplumber.open(pdf_path) as pdf:
            # extract ref number once
            first_page_text = (pdf.pages[0].extract_text() or "")
            reference_no = extract_reference_number(filename, first_page_text)

            for page_number, page in enumerate(pdf.pages, start=1):
                page_text = (page.extract_text() or "").lower()
                if not any(kw in page_text for kw in PARTS_LIST_KEYWORDS) and not merged_table:
                    continue  # Skip until first Parts List found

                # Try Camelot first
                tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='lattice')
                if tables.n == 0:
                    tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='stream')

                if tables.n == 0:
                    # If Camelot failed → use pdfplumber fallback
                    cleaned_data = extract_with_pdfplumber(page)
                    if not cleaned_data:
                        continue
                    tables_data = [cleaned_data]
                else:
                    tables_data = [clean_table_data(t.data) for t in tables]

                for cleaned_data in tables_data:
                    if not cleaned_data:
                        continue

                    has_qty, qty_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_QTY)
                    has_dev, dev_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_DEVICE)

                    if not (has_qty and has_dev):
                        continue

                    ratio = quantity_column_filled_ratio(cleaned_data, qty_index)
                    if ratio < MIN_QUANTITY_FILL_RATIO:
                        continue

                    if header_row_normalized is None:
                        header_row_normalized = normalize_row(cleaned_data[0])

                    filtered_rows = []
                    for i, row in enumerate(cleaned_data):
                        if i == 0:  # skip header row (we'll handle manually once)
                            continue
                        if normalize_row(row) == header_row_normalized:
                            continue

                        qty_val = str(row[qty_index]).strip() if qty_index < len(row) else ""
                        dev_val = str(row[dev_index]).strip() if dev_index < len(row) else ""
                        if not qty_val and not dev_val:
                            break
                        filtered_rows.append([reference_no] + row)

                    if not title_added and filtered_rows:
                        merged_table.append(["Parts List"])
                        merged_table.append(["Reference No."] + cleaned_data[0])
                        merged_table.extend(filtered_rows)
                        title_added = True
                    else:
                        merged_table.extend(filtered_rows)

    except Exception:
        pass

    return merged_table

def save_tables_to_excel(all_pdf_tables, output_file):
    """Save one merged table per PDF into Excel."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Parts List Tables"

    for pdf_name, table_data in all_pdf_tables:
        if table_data:
            ws.append([f"{pdf_name}"])
            for row in table_data:
                ws.append(row)
            ws.append([])   # first blank row
            ws.append([])   # second blank row

    wb.save(output_file)

if __name__ == "__main__":
    if not os.path.exists(PDF_FOLDER):
        print(f"[ERROR] Folder '{PDF_FOLDER}' not found. Create it and put your PDFs inside.")
        exit(1)

    all_pdf_tables = []
    for filename in os.listdir(PDF_FOLDER):
        if filename.lower().endswith(".pdf"):
            pdf_path = os.path.join(PDF_FOLDER, filename)
            print(f"[INFO] Processing {filename}...")
            table_data = extract_parts_list_tables_merged(pdf_path, filename)
            if table_data:
                all_pdf_tables.append((filename, table_data))
                print(f"[SUCCESS] Extracted from {filename}")
            else:
                print(f"[INFO] No valid Parts List tables in {filename}.")

    if all_pdf_tables:
        save_tables_to_excel(all_pdf_tables, OUTPUT_FILE)
        print(f"[SUCCESS] All tables saved to {OUTPUT_FILE}")
    else:
        print("[INFO] No tables extracted from any PDFs.")

        
        '''




'''

#without gui

import os
import re
import warnings
import camelot
import pdfplumber
from openpyxl import Workbook

# Suppress warnings
warnings.filterwarnings("ignore")

# ---------- CONFIGURATION ----------
OUTPUT_FILE = os.path.join(os.getcwd(), "extracted_parts_list.xlsx")

PARTS_LIST_KEYWORDS = ["parts list", "part list", "parts lists"]  # Case-insensitive partial matches
COLUMN_KEYWORDS_QTY = ["quality", "quantity", "qty", "quality quant"]
COLUMN_KEYWORDS_DEVICE = ["device tag", "function"]

MIN_QUANTITY_FILL_RATIO = 0.5
# -----------------------------------

def extract_reference_number(filename, pdf_text=""):
    """Extract reference number from filename or PDF text."""
    match = re.search(r"(5000\d+)", filename)
    if match:
        return match.group(1)

    match = re.search(r"(5000\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    match = re.search(r"Ref\.?\s*No\.?\s*[:\-]?\s*(\S+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    match = re.search(r"(SO-\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    return "UNKNOWN"

def normalize_row(row):
    """Normalize row for comparison (lowercase, strip spaces)."""
    return [str(cell).strip().lower() for cell in row]

def contains_keyword_in_header(header_row, keywords):
    """Check if any keyword exists in header row."""
    for idx, cell in enumerate(header_row):
        if any(kw in str(cell).lower() for kw in keywords):
            return True, idx
    return False, None

def quantity_column_filled_ratio(table_data, qty_col_index):
    """Check ratio of filled Quantity cells."""
    if qty_col_index is None:
        return 0
    filled_count = 0
    total_rows = 0
    for row in table_data[1:]:
        if qty_col_index < len(row):
            cell_value = str(row[qty_col_index]).strip()
            if cell_value:
                filled_count += 1
        total_rows += 1
    return filled_count / total_rows if total_rows > 0 else 0

def clean_table_data(table_data):
    """Remove unwanted rows from table and strip trailing empty columns."""
    cleaned = []
    for row in table_data:
        row = [str(cell).strip() for cell in row]
        while row and not row[-1]:  # remove trailing empty cells
            row.pop()
        row_text = " ".join(row).strip()
        if not row_text:
            continue
        if re.fullmatch(r"(?:[A-Z],?\s*)+", row_text) or re.fullmatch(r"(?:\d+,?\s*)+", row_text):
            continue
        if "abb" in row_text.lower() and len(row_text) < 50:
            continue
        if re.search(r"©\s*Copyright.*ABB.*All rights reserved", row_text, re.IGNORECASE):
            continue
        cleaned.append(row)
    return cleaned

def extract_with_pdfplumber(page):
    """Fallback extraction using pdfplumber if Camelot fails."""
    table = page.extract_table()
    if not table:
        return []
    return clean_table_data(table)

def extract_parts_list_tables_merged(pdf_path, filename):
    """Extract and merge all Parts List tables from a PDF into one, with Reference No."""
    merged_table = []
    header_row_normalized = None
    title_added = False
    reference_no = "UNKNOWN"

    try:
        with pdfplumber.open(pdf_path) as pdf:
            # extract ref number once
            first_page_text = (pdf.pages[0].extract_text() or "")
            reference_no = extract_reference_number(filename, first_page_text)

            for page_number, page in enumerate(pdf.pages, start=1):
                page_text = (page.extract_text() or "").lower()
                if not any(kw in page_text for kw in PARTS_LIST_KEYWORDS) and not merged_table:
                    continue  # Skip until first Parts List found

                # Try Camelot first
                tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='lattice')
                if tables.n == 0:
                    tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='stream')

                if tables.n == 0:
                    # If Camelot failed → use pdfplumber fallback
                    cleaned_data = extract_with_pdfplumber(page)
                    if not cleaned_data:
                        continue
                    tables_data = [cleaned_data]
                else:
                    tables_data = [clean_table_data(t.data) for t in tables]

                for cleaned_data in tables_data:
                    if not cleaned_data:
                        continue

                    has_qty, qty_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_QTY)
                    has_dev, dev_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_DEVICE)

                    if not (has_qty and has_dev):
                        continue

                    ratio = quantity_column_filled_ratio(cleaned_data, qty_index)
                    if ratio < MIN_QUANTITY_FILL_RATIO:
                        continue

                    if header_row_normalized is None:
                        header_row_normalized = normalize_row(cleaned_data[0])

                    filtered_rows = []
                    for i, row in enumerate(cleaned_data):
                        if i == 0:  # skip header row (we'll handle manually once)
                            continue
                        if normalize_row(row) == header_row_normalized:
                            continue

                        qty_val = str(row[qty_index]).strip() if qty_index < len(row) else ""
                        dev_val = str(row[dev_index]).strip() if dev_index < len(row) else ""
                        if not qty_val and not dev_val:
                            break
                        filtered_rows.append([reference_no] + row)

                    if not title_added and filtered_rows:
                        merged_table.append(["Parts List"])
                        merged_table.append(["Reference No."] + cleaned_data[0])
                        merged_table.extend(filtered_rows)
                        title_added = True
                    else:
                        merged_table.extend(filtered_rows)

    except Exception:
        pass

    return merged_table

def save_tables_to_excel(all_pdf_tables, output_file):
    """Save one merged table per PDF into Excel."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Parts List Tables"

    for pdf_name, table_data in all_pdf_tables:
        if table_data:
            ws.append([f"{pdf_name}"])
            for row in table_data:
                ws.append(row)
            ws.append([])   # first blank row
            ws.append([])   # second blank row

    wb.save(output_file)

if __name__ == "__main__":
    # Ask user for the folder path instead of fixed "pdfs"
    PDF_FOLDER = input("Enter the full path of the folder containing PDFs: ").strip()

    if not os.path.exists(PDF_FOLDER):
        print(f"[ERROR] Folder '{PDF_FOLDER}' not found.")
        exit(1)

    all_pdf_tables = []
    for filename in os.listdir(PDF_FOLDER):
        if filename.lower().endswith(".pdf"):
            pdf_path = os.path.join(PDF_FOLDER, filename)
            print(f"[INFO] Processing {filename}...")
            table_data = extract_parts_list_tables_merged(pdf_path, filename)
            if table_data:
                all_pdf_tables.append((filename, table_data))
                print(f"[SUCCESS] Extracted from {filename}")
            else:
                print(f"[INFO] No valid Parts List tables in {filename}.")

    if all_pdf_tables:
        save_tables_to_excel(all_pdf_tables, OUTPUT_FILE)
        print(f"[SUCCESS] All tables saved to {OUTPUT_FILE}")
    else:
        print("[INFO] No tables extracted from any PDFs.")

        
        '''





'''


#with starting gui


import os
import re
import warnings
import camelot
import pdfplumber
from openpyxl import Workbook
from pdf_folder_gui import select_pdf_folder  # Import the GUI function

# Suppress warnings
warnings.filterwarnings("ignore")

# ---------- CONFIGURATION ----------
OUTPUT_FILE = os.path.join(os.getcwd(), "extracted_parts_list.xlsx")

PARTS_LIST_KEYWORDS = ["parts list", "part list", "parts lists"]  # Case-insensitive partial matches
COLUMN_KEYWORDS_QTY = ["quality", "quantity", "qty", "quality quant"]
COLUMN_KEYWORDS_DEVICE = ["device tag", "function"]

MIN_QUANTITY_FILL_RATIO = 0.5
# -----------------------------------

def extract_reference_number(filename, pdf_text=""):
    """Extract reference number from filename or PDF text."""
    match = re.search(r"(5000\d+)", filename)
    if match:
        return match.group(1)

    match = re.search(r"(5000\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    match = re.search(r"Ref\.?\s*No\.?\s*[:\-]?\s*(\S+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    match = re.search(r"(SO-\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)

    return "UNKNOWN"

def normalize_row(row):
    """Normalize row for comparison (lowercase, strip spaces)."""
    return [str(cell).strip().lower() for cell in row]

def contains_keyword_in_header(header_row, keywords):
    """Check if any keyword exists in header row."""
    for idx, cell in enumerate(header_row):
        if any(kw in str(cell).lower() for kw in keywords):
            return True, idx
    return False, None

def quantity_column_filled_ratio(table_data, qty_col_index):
    """Check ratio of filled Quantity cells."""
    if qty_col_index is None:
        return 0
    filled_count = 0
    total_rows = 0
    for row in table_data[1:]:
        if qty_col_index < len(row):
            cell_value = str(row[qty_col_index]).strip()
            if cell_value:
                filled_count += 1
        total_rows += 1
    return filled_count / total_rows if total_rows > 0 else 0

def clean_table_data(table_data):
    """Remove unwanted rows from table and strip trailing empty columns."""
    cleaned = []
    for row in table_data:
        row = [str(cell).strip() for cell in row]
        while row and not row[-1]:  # remove trailing empty cells
            row.pop()
        row_text = " ".join(row).strip()
        if not row_text:
            continue
        if re.fullmatch(r"(?:[A-Z],?\s*)+", row_text) or re.fullmatch(r"(?:\d+,?\s*)+", row_text):
            continue
        if "abb" in row_text.lower() and len(row_text) < 50:
            continue
        if re.search(r"©\s*Copyright.*ABB.*All rights reserved", row_text, re.IGNORECASE):
            continue
        cleaned.append(row)
    return cleaned

def extract_with_pdfplumber(page):
    """Fallback extraction using pdfplumber if Camelot fails."""
    table = page.extract_table()
    if not table:
        return []
    return clean_table_data(table)

def extract_parts_list_tables_merged(pdf_path, filename):
    """Extract and merge all Parts List tables from a PDF into one, with Reference No."""
    merged_table = []
    header_row_normalized = None
    title_added = False
    reference_no = "UNKNOWN"

    try:
        with pdfplumber.open(pdf_path) as pdf:
            # extract ref number once
            first_page_text = (pdf.pages[0].extract_text() or "")
            reference_no = extract_reference_number(filename, first_page_text)

            for page_number, page in enumerate(pdf.pages, start=1):
                page_text = (page.extract_text() or "").lower()
                if not any(kw in page_text for kw in PARTS_LIST_KEYWORDS) and not merged_table:
                    continue  # Skip until first Parts List found

                # Try Camelot first
                tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='lattice')
                if tables.n == 0:
                    tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='stream')

                if tables.n == 0:
                    # If Camelot failed → use pdfplumber fallback
                    cleaned_data = extract_with_pdfplumber(page)
                    if not cleaned_data:
                        continue
                    tables_data = [cleaned_data]
                else:
                    tables_data = [clean_table_data(t.data) for t in tables]

                for cleaned_data in tables_data:
                    if not cleaned_data:
                        continue

                    has_qty, qty_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_QTY)
                    has_dev, dev_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_DEVICE)

                    if not (has_qty and has_dev):
                        continue

                    ratio = quantity_column_filled_ratio(cleaned_data, qty_index)
                    if ratio < MIN_QUANTITY_FILL_RATIO:
                        continue

                    if header_row_normalized is None:
                        header_row_normalized = normalize_row(cleaned_data[0])

                    filtered_rows = []
                    for i, row in enumerate(cleaned_data):
                        if i == 0:  # skip header row (we'll handle manually once)
                            continue
                        if normalize_row(row) == header_row_normalized:
                            continue

                        qty_val = str(row[qty_index]).strip() if qty_index < len(row) else ""
                        dev_val = str(row[dev_index]).strip() if dev_index < len(row) else ""
                        if not qty_val and not dev_val:
                            break
                        filtered_rows.append([reference_no] + row)

                    if not title_added and filtered_rows:
                        merged_table.append(["Parts List"])
                        merged_table.append(["Reference No."] + cleaned_data[0])
                        merged_table.extend(filtered_rows)
                        title_added = True
                    else:
                        merged_table.extend(filtered_rows)

    except Exception:
        pass

    return merged_table

def save_tables_to_excel(all_pdf_tables, output_file):
    """Save one merged table per PDF into Excel."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Parts List Tables"

    for pdf_name, table_data in all_pdf_tables:
        if table_data:
            ws.append([f"{pdf_name}"])
            for row in table_data:
                ws.append(row)
            ws.append([])   # first blank row
            ws.append([])   # second blank row

    wb.save(output_file)

if __name__ == "__main__":
    # Ask user for the folder path via GUI
    PDF_FOLDER = select_pdf_folder()
    if not PDF_FOLDER:
        print("[ERROR] No folder selected. Exiting...")
        exit(1)

    all_pdf_tables = []
    for filename in os.listdir(PDF_FOLDER):
        if filename.lower().endswith(".pdf"):
            pdf_path = os.path.join(PDF_FOLDER, filename)
            print(f"[INFO] Processing {filename}...")
            table_data = extract_parts_list_tables_merged(pdf_path, filename)
            if table_data:
                all_pdf_tables.append((filename, table_data))
                print(f"[SUCCESS] Extracted from {filename}")
            else:
                print(f"[INFO] No valid Parts List tables in {filename}.")

    if all_pdf_tables:
        save_tables_to_excel(all_pdf_tables, OUTPUT_FILE)
        print(f"[SUCCESS] All tables saved to {OUTPUT_FILE}")
    else:
        print("[INFO] No tables extracted from any PDFs.")

'''




'''

#English Working Code


import os
import re
import warnings
import camelot
import pdfplumber
from openpyxl import Workbook
from pdf_folder_gui import select_pdf_folder
import tkinter as tk

# Suppress warnings
warnings.filterwarnings("ignore")

# ---------- CONFIGURATION ----------
downloads_folder = os.path.join(os.path.expanduser("~"), "Downloads")
os.makedirs(downloads_folder, exist_ok=True)
OUTPUT_FILE = os.path.join(downloads_folder, "extracted_parts_list.xlsx")

PARTS_LIST_KEYWORDS = ["parts list", "part list", "parts lists"]
COLUMN_KEYWORDS_QTY = ["quality", "quantity", "qty", "quality quant"]
COLUMN_KEYWORDS_DEVICE = ["device tag", "function"]
MIN_QUANTITY_FILL_RATIO = 0.5
# -----------------------------------

def extract_reference_number(filename, pdf_text=""):
    match = re.search(r"(5000\d+)", filename)
    if match:
        return match.group(1)
    match = re.search(r"(5000\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)
    match = re.search(r"Ref\.?\s*No\.?\s*[:\-]?\s*(\S+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)
    match = re.search(r"(SO-\d+)", pdf_text, re.IGNORECASE)
    if match:
        return match.group(1)
    return "UNKNOWN"

def normalize_row(row):
    return [str(cell).strip().lower() for cell in row]

def contains_keyword_in_header(header_row, keywords):
    for idx, cell in enumerate(header_row):
        if any(kw in str(cell).lower() for kw in keywords):
            return True, idx
    return False, None

def quantity_column_filled_ratio(table_data, qty_col_index):
    if qty_col_index is None:
        return 0
    filled_count = 0
    total_rows = 0
    for row in table_data[1:]:
        if qty_col_index < len(row):
            cell_value = str(row[qty_col_index]).strip()
            if cell_value:
                filled_count += 1
        total_rows += 1
    return filled_count / total_rows if total_rows > 0 else 0

def clean_table_data(table_data):
    cleaned = []
    for row in table_data:
        row = [str(cell).strip() for cell in row]
        while row and not row[-1]:
            row.pop()
        row_text = " ".join(row).strip()
        if not row_text:
            continue
        if re.fullmatch(r"(?:[A-Z],?\s*)+", row_text) or re.fullmatch(r"(?:\d+,?\s*)+", row_text):
            continue
        if "abb" in row_text.lower() and len(row_text) < 50:
            continue
        if re.search(r"©\s*Copyright.*ABB.*All rights reserved", row_text, re.IGNORECASE):
            continue
        cleaned.append(row)
    return cleaned

def extract_with_pdfplumber(page):
    table = page.extract_table()
    if not table:
        return []
    return clean_table_data(table)

def extract_parts_list_tables_merged(pdf_path, filename):
    merged_table = []
    header_row_normalized = None
    title_added = False
    reference_no = "UNKNOWN"

    try:
        with pdfplumber.open(pdf_path) as pdf:
            first_page_text = (pdf.pages[0].extract_text() or "")
            reference_no = extract_reference_number(filename, first_page_text)

            for page_number, page in enumerate(pdf.pages, start=1):
                page_text = (page.extract_text() or "").lower()
                if not any(kw in page_text for kw in PARTS_LIST_KEYWORDS) and not merged_table:
                    continue

                tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='lattice')
                if tables.n == 0:
                    tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='stream')

                if tables.n == 0:
                    cleaned_data = extract_with_pdfplumber(page)
                    if not cleaned_data:
                        continue
                    tables_data = [cleaned_data]
                else:
                    tables_data = [clean_table_data(t.data) for t in tables]

                for cleaned_data in tables_data:
                    if not cleaned_data:
                        continue
                    has_qty, qty_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_QTY)
                    has_dev, dev_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_DEVICE)
                    if not (has_qty and has_dev):
                        continue
                    ratio = quantity_column_filled_ratio(cleaned_data, qty_index)
                    if ratio < MIN_QUANTITY_FILL_RATIO:
                        continue
                    if header_row_normalized is None:
                        header_row_normalized = normalize_row(cleaned_data[0])
                    filtered_rows = []
                    for i, row in enumerate(cleaned_data):
                        if i == 0:
                            continue
                        if normalize_row(row) == header_row_normalized:
                            continue
                        qty_val = str(row[qty_index]).strip() if qty_index < len(row) else ""
                        dev_val = str(row[dev_index]).strip() if dev_index < len(row) else ""
                        if not qty_val and not dev_val:
                            break
                        filtered_rows.append([reference_no] + row)
                    if not title_added and filtered_rows:
                        merged_table.append(["Parts List"])
                        merged_table.append(["Reference No."] + cleaned_data[0])
                        merged_table.extend(filtered_rows)
                        title_added = True
                    else:
                        merged_table.extend(filtered_rows)
    except Exception:
        pass
    return merged_table

def save_tables_to_excel(all_pdf_tables, output_file):
    wb = Workbook()
    ws = wb.active
    ws.title = "Parts List Tables"
    for pdf_name, table_data in all_pdf_tables:
        if table_data:
            ws.append([f"{pdf_name}"])
            for row in table_data:
                ws.append(row)
            ws.append([])
            ws.append([])
    wb.save(output_file)

# ---------------- GUI Callback ----------------
def start_extraction(pdf_folder, log_box):
    all_pdf_tables = []
    for filename in os.listdir(pdf_folder):
        if filename.lower().endswith(".pdf"):
            pdf_path = os.path.join(pdf_folder, filename)
            log_box.insert(tk.END, f"[INFO] Processing {filename}...\n")
            log_box.see(tk.END)
            table_data = extract_parts_list_tables_merged(pdf_path, filename)
            if table_data:
                all_pdf_tables.append((filename, table_data))
                log_box.insert(tk.END, f"[SUCCESS] Extracted from {filename}\n")
            else:
                log_box.insert(tk.END, f"[INFO] No valid Parts List tables in {filename}.\n")
            log_box.see(tk.END)

    if all_pdf_tables:
        save_tables_to_excel(all_pdf_tables, OUTPUT_FILE)
        log_box.insert(tk.END, f"\n[SUCCESS] All tables saved to {OUTPUT_FILE}\n")
    else:
        log_box.insert(tk.END, "\n[INFO] No tables extracted from any PDFs.\n")
    log_box.see(tk.END)

# ---------------- Main ----------------
if __name__ == "__main__":
    select_pdf_folder(start_extraction)


'''


import os
import re
import warnings
import camelot
import pdfplumber
from openpyxl import Workbook
from pdf_folder_gui import select_pdf_folder
import tkinter as tk

# Suppress warnings
warnings.filterwarnings("ignore")

# ---------- CONFIGURATION ----------
downloads_folder = os.path.join(os.path.expanduser("~"), "Downloads")
os.makedirs(downloads_folder, exist_ok=True)
OUTPUT_FILE = os.path.join(downloads_folder, "extracted_parts_list.xlsx")

# Keywords for detecting BOMs
PARTS_LIST_KEYWORDS = [
    "parts list", "part list", "bom",
    "lista de materiais", "lista materiais",
    "lista de peças", "lista peças"
]

# Column header synonyms (English + Portuguese)
COLUMN_KEYWORDS_QTY = ["quantity", "qty", "quantidade", "qtd", "qtd."]
COLUMN_KEYWORDS_DEVICE = ["device tag", "function", "função", "funcao", "identificação", "identificacao"]
COLUMN_KEYWORDS_CODE = ["code", "part no", "part number", "código", "codigo", "ref", "referência", "referencia"]
COLUMN_KEYWORDS_DESC = ["description", "material description", "descrição", "descricao", "material"]
COLUMN_KEYWORDS_MANUF = ["manufacturer", "fabricante"]

MIN_QUANTITY_FILL_RATIO = 0.2   # relaxed a bit
# -----------------------------------

def extract_reference_number(filename, pdf_text=""):
    for pattern in [r"(5000\d+)", r"Ref\.?\s*No\.?\s*[:\-]?\s*(\S+)", r"(SO-\d+)"]:
        m = re.search(pattern, filename, re.IGNORECASE) or re.search(pattern, pdf_text, re.IGNORECASE)
        if m: 
            return m.group(1)
    return "UNKNOWN"

def normalize_row(row):
    return [str(cell).strip().lower() for cell in row]

def contains_keyword_in_header(header_row, keywords):
    for idx, cell in enumerate(header_row):
        if any(kw in str(cell).lower() for kw in keywords):
            return True, idx
    return False, None

def quantity_column_filled_ratio(table_data, qty_col_index):
    if qty_col_index is None:
        return 0
    filled_count, total_rows = 0, 0
    for row in table_data[1:]:
        if qty_col_index < len(row):
            if str(row[qty_col_index]).strip():
                filled_count += 1
        total_rows += 1
    return filled_count / total_rows if total_rows > 0 else 0

def clean_table_data(table_data):
    cleaned = []
    for row in table_data:
        row = [str(cell).strip() for cell in row]
        row_text = " ".join(row).strip()
        if not row_text:
            continue
        if re.fullmatch(r"(?:[A-Z],?\s*)+", row_text, re.IGNORECASE) or re.fullmatch(r"(?:\d+,?\s*)+", row_text):
            continue
        if "abb" in row_text.lower() and len(row_text) < 50:
            continue
        if re.search(r"©\s*copyright.*abb.*all rights reserved", row_text, re.IGNORECASE):
            continue
        cleaned.append(row)
    return cleaned

def extract_with_pdfplumber(page):
    table = page.extract_table()
    if not table:
        return []
    return clean_table_data(table)

def extract_parts_list_tables_merged(pdf_path, filename):
    merged_table = []
    header_row_normalized = None
    title_added = False
    reference_no = "UNKNOWN"

    try:
        with pdfplumber.open(pdf_path) as pdf:
            first_page_text = (pdf.pages[0].extract_text() or "")
            reference_no = extract_reference_number(filename, first_page_text)

            for page_number, page in enumerate(pdf.pages, start=1):
                page_text = (page.extract_text() or "").lower()

                # Try Camelot first
                tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='lattice')
                if tables.n == 0:
                    tables = camelot.read_pdf(pdf_path, pages=str(page_number), flavor='stream')

                tables_data = []
                if tables.n > 0:
                    tables_data = [clean_table_data(t.data) for t in tables]
                else:
                    # fallback to pdfplumber
                    cleaned_data = extract_with_pdfplumber(page)
                    if cleaned_data:
                        tables_data = [cleaned_data]

                for cleaned_data in tables_data:
                    if not cleaned_data:
                        continue

                    # Look for header matches
                    has_qty, qty_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_QTY)
                    has_code, code_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_CODE)
                    has_desc, desc_index = contains_keyword_in_header(cleaned_data[0], COLUMN_KEYWORDS_DESC)

                    if not (has_qty and (has_code or has_desc)):
                        continue

                    ratio = quantity_column_filled_ratio(cleaned_data, qty_index)
                    if ratio < MIN_QUANTITY_FILL_RATIO:
                        continue

                    if header_row_normalized is None:
                        header_row_normalized = normalize_row(cleaned_data[0])

                    filtered_rows = []
                    for i, row in enumerate(cleaned_data):
                        if i == 0:
                            continue
                        if normalize_row(row) == header_row_normalized:
                            continue
                        vals = [str(v).strip() for v in row]
                        if not any(vals):
                            continue
                        filtered_rows.append([reference_no] + vals)

                    if not title_added and filtered_rows:
                        merged_table.append(["Parts List"])
                        merged_table.append(["Reference No."] + cleaned_data[0])
                        merged_table.extend(filtered_rows)
                        title_added = True
                    else:
                        merged_table.extend(filtered_rows)

    except Exception as e:
        print(f"Error processing {filename}: {e}")
    return merged_table

def save_tables_to_excel(all_pdf_tables, output_file):
    wb = Workbook()
    ws = wb.active
    ws.title = "Parts List Tables"
    for pdf_name, table_data in all_pdf_tables:
        if table_data:
            ws.append([f"{pdf_name}"])
            for row in table_data:
                ws.append(row)
            ws.append([])
            ws.append([])
    wb.save(output_file)

# ---------------- GUI Callback ----------------
def start_extraction(pdf_folder, log_box):
    all_pdf_tables = []
    for filename in os.listdir(pdf_folder):
        if filename.lower().endswith(".pdf"):
            pdf_path = os.path.join(pdf_folder, filename)
            log_box.insert(tk.END, f"[INFO] Processing {filename}...\n")
            log_box.see(tk.END)
            table_data = extract_parts_list_tables_merged(pdf_path, filename)
            if table_data:
                all_pdf_tables.append((filename, table_data))
                log_box.insert(tk.END, f"[SUCCESS] Extracted {len(table_data)} rows from {filename}\n")
            else:
                log_box.insert(tk.END, f"[INFO] No valid Parts List tables in {filename}.\n")
            log_box.see(tk.END)

    if all_pdf_tables:
        save_tables_to_excel(all_pdf_tables, OUTPUT_FILE)
        log_box.insert(tk.END, f"\n[SUCCESS] All tables saved to {OUTPUT_FILE}\n")
    else:
        log_box.insert(tk.END, "\n[INFO] No tables extracted from any PDFs.\n")
    log_box.see(tk.END)

# ---------------- Main ----------------
if __name__ == "__main__":
    select_pdf_folder(start_extraction)
