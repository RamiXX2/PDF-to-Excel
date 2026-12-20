import os
import pandas as pd
import pdfplumber
import arabic_reshaper
from bidi.algorithm import get_display
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

INPUT_DIR = r"C:\ID_Files\input"
OUTPUT_DIR = r"C:\ID_Files\output"
os.makedirs(OUTPUT_DIR, exist_ok=True)

def fix_arabic(text):
    if not text:
        return ""
    try:
        reshaped = arabic_reshaper.reshape(text)
        return get_display(reshaped)
    except Exception:
        return text

def is_date(text):
    return any(char.isdigit() for char in text) and '/' in text

def extract_clean_table(pdf_path):
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            lines = {}
            for char in page.chars:
                y = round(char['top'], 1)
                lines.setdefault(y, []).append(char)

            sorted_lines = sorted(lines.items())
            buffer_row = []
            for y, line_chars in sorted_lines:
                line_chars = sorted(line_chars, key=lambda c: c['x0'])
                line_text = ''.join(c['text'] for c in line_chars).strip()
                if not line_text or len(line_text) < 5:
                    continue

                # Split line into columns based on x gaps
                columns = []
                buffer = ''
                last_x = line_chars[0]['x0']
                for c in line_chars:
                    if c['x0'] - last_x > 20:
                        columns.append(fix_arabic(buffer.strip()))
                        buffer = c['text']
                    else:
                        buffer += c['text']
                    last_x = c['x0']
                columns.append(fix_arabic(buffer.strip()))

                # Detect start of a new row by presence of a date
                if is_date(columns[0]):
                    if buffer_row:
                        rows.append(buffer_row)
                    buffer_row = columns
                else:
                    # Continuation of previous row
                    buffer_row += columns

            if buffer_row:
                rows.append(buffer_row)

    # Normalize column count
    max_cols = max(len(r) for r in rows)
    for r in rows:
        while len(r) < max_cols:
            r.append("")
    return pd.DataFrame(rows)

def autofit_columns(excel_path):
    wb = load_workbook(excel_path)
    for sheet in wb.worksheets:
        for col in sheet.columns:
            max_length = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            sheet.column_dimensions[col_letter].width = max_length + 2
    wb.save(excel_path)

def main():
    for filename in os.listdir(INPUT_DIR):
        if not filename.lower().endswith(".pdf"):
            continue
        pdf_path = os.path.join(INPUT_DIR, filename)
        out_path = os.path.join(OUTPUT_DIR, os.path.splitext(filename)[0] + ".xlsx")

        df = extract_clean_table(pdf_path)

        # Optional: assign headers if column count matches expected
        expected_headers = ["Date", "Due Date", "Voucher Type", "Voucher No", "As For", "Particulars", "Debit", "Credit", "Balance"]
        if df.shape[1] == len(expected_headers):
            df.columns = expected_headers
        else:
            df.columns = [f"Column_{i+1}" for i in range(df.shape[1])]

        df.to_excel(out_path, index=False)
        autofit_columns(out_path)
        print(f"✅ Saved: {out_path}")

if __name__ == "__main__":
    main()