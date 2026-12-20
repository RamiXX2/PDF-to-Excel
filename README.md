# PDF-to-Excel
PDF to Excel
PDF to Excel Table Extractor
A Python script that extracts table-like text from PDF files and saves each PDF as an Excel (.xlsx) file. It groups PDF text by line, splits lines into columns based on horizontal spacing, joins continued rows, and applies basic right-to-left formatting for Arabic text.

Features
Processes every PDF in an input folder.
Creates one Excel workbook for each PDF.
Attempts to group text into rows based on date values.
Applies Arabic text reshaping and bidirectional display.
Sets Excel column widths based on their contents.
Uses expected accounting headers when the extracted table has nine columns.
Requirements
Python 3.9 or later
The packages listed in requirements.txt:
text


pandas
pdfplumber
arabic-reshaper
python-bidi
openpyxl
Install them with:

bash


pip install -r requirements.txt
Configure the folders
The script currently uses these Windows folders:

python


INPUT_DIR = r"C:\ID_Files\input"
OUTPUT_DIR = r"C:\ID_Files\output"
Create the input folder and place your PDFs in it. Change these paths in the script if you want to use different folders. The output folder is created automatically if it does not exist.

Run
From a terminal in the project directory, run:

bash


python pdf_to_excel.py
Replace pdf_to_excel.py with the name you gave the Python script. Converted Excel files are saved in the output folder using the same base filename as each PDF.

Output columns
If the extracted table has exactly nine columns, the script uses these headers:

Date, Due Date, Voucher Type, Voucher No, As For, Particulars, Debit, Credit, Balance

If the extracted table has a different number of columns, the script labels them Column_1, Column_2, and so on.

Limitations
The extraction relies on text and character positions in the PDF. Results may need checking, especially for scanned PDFs, complex layouts, or tables without consistent spacing.
The script identifies the start of a new row by looking for a slash (/) and at least one digit in the first extracted column. You may need to adjust is_date() for your PDF’s date format.
Scanned PDFs may require OCR before this script can extract their contents.
Arabic text formatting is attempted, but the result can vary depending on how the PDF stores its text.
Suggested project structure
text


your-project/
├── pdf_to_excel.py
├── requirements.txt
├── README.md
├── input/
└── output/
``)
