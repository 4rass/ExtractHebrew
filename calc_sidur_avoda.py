# Author: Lior Asras
    """
    This Python script processes a PDF file containing work schedules, extracts relevant data, reverses
    Hebrew words for proper display in Excel, and saves the results in an Excel file with BiDi
    (Bidirectional) support.
    
    :param text: The `text` parameter in the `reverse_hebrew_words` function is a string that represents
    the text to be processed. This function is responsible for finding and reversing only the Hebrew
    words within the input string, while leaving numbers, symbols, and English text unchanged. The
    function uses regular expressions to identify
    :type text: str
    :return: The script processes a PDF file containing work schedules, extracts relevant data, reverses
    Hebrew words for proper display in Excel, and saves the results in an Excel file. The script defines
    a function `reverse_hebrew_words` that reverses only the Hebrew words within a string, leaving
    numbers, symbols, and English text in place. The script then processes the PDF file, extracts
    tables, reverses Hebrew
    """
# Date: 2025-01-01
# Description: This script processes a PDF file containing work schedules, extracts relevant data,
# reverses Hebrew words for proper display in Excel, and saves the results in an Excel file.

import pdfplumber
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from bidi.algorithm import get_display
import pandas as pd
import re
import unicodedata

# --- Paths ---
pdf_path = Path("/Users/liorasras/Desktop/dev/Python/Scripts/סידור אחוד דרום + צפון  יום שלישי 22.04.2025 .pdf")
excel_path = Path("/Users/liorasras/Desktop/dev/Python/Scripts/Railways/Railway_Schedule_Output.xlsx")

# --- Column Headers ---
COLUMN_HEADERS = ["שעת התחלה", "שעת סיום", "תחנת מוצא", "משימה", "#", "מירס", "שם עובד"]

# --- Workbook Setup ---
wb = Workbook()
wb.remove(wb.active)

font = Font(name="Arial", size=15)
align = Alignment(horizontal="right", vertical="center", wrap_text=True)
left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

def reverse_hebrew_words(text: str) -> str:
    """
    Finds and reverses only the Hebrew words within a string,
    leaving numbers, symbols, and English text in place.
    Example: "קדב - 123" -> "בדק - 123"
    """
    if not isinstance(text, str):
        return text

    # Normalize the string to handle different Unicode representations (e.g., with diacritics).
    # This ensures that characters are in a consistent form before matching.
    text = unicodedata.normalize('NFC', text)

    # This pattern finds sequences of one or more Hebrew characters.
    hebrew_word_pattern = r'[\u0590-\u05FF]+'

    def reverse_match(match):
        return match.group(0)[::-1]

    return re.sub(hebrew_word_pattern, reverse_match, text)

# --- PDF Processing ---
with pdfplumber.open(pdf_path) as pdf:
    for page_num, page in enumerate(pdf.pages, 1):
        rows = []
        tables = page.extract_tables({
            "vertical_strategy": "lines",
            "horizontal_strategy": "lines",
            "intersection_tolerance": 5,
        })

        for table in tables:
            for row in table:
                if not row or not any(str(cell).strip() for cell in row if cell):
                    continue
                clean = [
                    reverse_hebrew_words(get_display(str(cell).strip())) if isinstance(cell, str) else ""
                    for cell in row
                ]
                rows.append(clean)

        if not rows:
            continue

        df = pd.DataFrame(rows)

        # --- Sheet Creation ---
        sheet_name = f"עמוד {page_num}"
        ws = wb.create_sheet(title=sheet_name)
        ws.sheet_view.rightToLeft = True

        for row in df.itertuples(index=False, name=None):
            # Insert rows with reversed column order for Excel RTL display
            visual_row = [
                get_display(str(cell)) if isinstance(cell, str) and df.columns[idx] != "משימה" else cell
                for idx, cell in enumerate(row)
            ]
            ws.append(visual_row[::-1])

        # --- Style Application ---
        for row in ws.iter_rows():
            for col_idx, cell in enumerate(row):
                col_name_idx = len(row) - col_idx - 1  # Since we reversed columns
                if col_name_idx < len(df.columns):
                    col_name = df.columns[col_name_idx]
                    if col_name == "משימה":
                        cell.alignment = left_align
                    else:
                         cell.alignment = align
                else:
                    cell.alignment = align
                cell.font = font
                
                

        # --- Auto column width ---
        for i, col in enumerate(ws.columns, 1):
            max_len = max((len(str(cell.value)) for cell in col if cell.value), default=0)
            ws.column_dimensions[get_column_letter(i)].width = max_len + 2

# --- Save Workbook ---
wb.save(excel_path)
print(f"✅ Excel exported with BiDi support: {excel_path}")
