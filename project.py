import os
from openpyxl import load_workbook
from docx import Document
from docx2pdf import convert
import tkinter as tk
from tkinter import filedialog

root = tk.Tk()
root.withdraw()

excel_file = filedialog.askopenfilename(
    title="Select Excel file",
    filetypes=[("Excel Files", "*.xlsx")]
)
if not excel_file:
    raise Exception("No Excel file selected. Exiting.")

word_template = filedialog.askopenfilename(
    title="Select Word template",
    filetypes=[("Word Files", "*.docx")]
)
if not word_template:
    raise Exception("No Word template selected. Exiting.")

folder = os.path.dirname(excel_file)

wb = load_workbook(excel_file)
sheet = wb.active
headers = [str(cell.value) for cell in sheet[1]]

records = []
for row in sheet.iter_rows(min_row=2, values_only=True):
    record = {headers[i]: str(row[i]) if row[i] is not None else "" for i in range(len(headers))}
    records.append(record)

count = 0
for record in records:
    doc = Document(word_template)

    for para in doc.paragraphs:
        for key, value in record.items():
            placeholder = f"({key})"
            if placeholder in para.text:
                para.text = para.text.replace(placeholder, value)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for key, value in record.items():
                    placeholder = f"({key})"
                    if placeholder in cell.text:
                        cell.text = cell.text.replace(placeholder, value)

    temp_word = os.path.join(folder, f"temp_{count}.docx")
    doc.save(temp_word)

    new_pdf = os.path.join(folder, f"{count}_filled.pdf")
    convert(temp_word, new_pdf)

    os.remove(temp_word)
    count += 1