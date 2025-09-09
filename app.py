import pandas as pd
from docx import Document
import os
from urllib.parse import unquote

# --- Step 1: Load Excel ---
excel_file = "Books Mark.xlsx"  # should be in the same folder as app.py
if not os.path.isfile(excel_file):
    raise FileNotFoundError(f"Excel file not found: {excel_file}")

df = pd.read_excel(excel_file)
df.columns = df.columns.str.strip().str.replace('\xa0','').str.replace('\n','')

# --- Columns ---
book_col = 'Book Name'
author_col = 'Author'
link_col = 'Content Access'

# --- Step 2: Ask user for keyword ---
keyword = input("Enter the content name / keyword you want to search: ").strip().lower()

# --- Step 3: Search setup ---
results = []

for index, row in df.iterrows():
    book_name = str(row[book_col])
    author_name = str(row[author_col])
    hyperlink = str(row[link_col]).strip()

    # --- Use relative path ---
    file_path = unquote(hyperlink).strip()

    if not os.path.isfile(file_path):
        print(f"[MISSING] File not found: {file_path}")
        continue

    try:
        doc = Document(file_path)

        # --- Search in paragraphs ---
        for i, para in enumerate(doc.paragraphs, start=1):
            if keyword in para.text.lower():
                print(f"[PARAGRAPH FOUND] Book: {book_name}, Author: {author_name}")
                print(f"Paragraph {i}, Page: {para._element.getparent().xpath('count(ancestor::w:sectPr)') + 1}")
                print(f"Text: {para.text.strip()}\n")
#the fund
        # --- Search in tables ---
        for t_index, table in enumerate(doc.tables, start=1):
            for r_index, row_table in enumerate(table.rows, start=1):
                for c_index, cell in enumerate(row_table.cells, start=1):
                    if keyword in cell.text.lower():
                        print(f"[TABLE FOUND] Book: {book_name}, Author: {author_name}")
                        print(f"Table {t_index}, Row {r_index}, Column {c_index}, Page: {cell._element.getparent().xpath('count(ancestor::w:sectPr)') + 1}")
                        print(f"Text: {cell.text.strip()}\n")

    except Exception as e:
        print(f"Error reading file {file_path}: {e}")

print("Search completed.")
