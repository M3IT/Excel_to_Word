import os
import pandas as pd
from docx import Document
from docx.shared import Pt

DATA_FOLDER = "data"
REPORTS_FOLDER = "Reports"

# Ensure Reports folder exists
os.makedirs(REPORTS_FOLDER, exist_ok=True)

def add_transposed_table(doc, df, title=None):
    """Add a title and a transposed table to the Word document."""
    if title:
        heading = doc.add_heading(title, level=1)
        heading.runs[0].font.size = Pt(16)

    df_t = df.transpose()

    table = doc.add_table(rows=df_t.shape[0] + 1, cols=df_t.shape[1])
    table.style = "Table Grid"

    # Header row
    for j, col in enumerate(df_t.columns):
        table.cell(0, j).text = str(col)

    # Data rows
    for i in range(df_t.shape[0]):
        for j in range(df_t.shape[1]):
            table.cell(i + 1, j).text = str(df_t.iloc[i, j])

    doc.add_page_break()

def add_two_column_table(doc, df, title=None):
    """Add a title and a 2-column table (header | value) to the Word document."""
    if title:
        heading = doc.add_heading(title, level=1)
        heading.runs[0].font.size = Pt(16)

    # Convert the dataframe into a header/value list
    # If multiple rows exist, concatenate values with line breaks
    rows = []
    for col in df.columns:
        value = "\n".join(df[col].astype(str).tolist())
        rows.append((col, value))

    # Create table
    table = doc.add_table(rows=len(rows), cols=2)
    table.style = "Table Grid"

    for i, (header, value) in enumerate(rows):
        table.cell(i, 0).text = str(header)
        table.cell(i, 1).text = str(value)

    doc.add_page_break()


for folder_path, subfolders, files in os.walk(DATA_FOLDER):
    for filename in files:
        if filename.lower().endswith((".xlsx", ".xls")):
            file_path = os.path.join(folder_path, filename)
            print(f"Processing: {file_path}")

            # Load Excel file
            xls = pd.ExcelFile(file_path)

            # Create Word document
            doc = Document()

            # --- FRONT PAGE (addresses sheet) ---
            if "addresses" in xls.sheet_names:
                df_addr = pd.read_excel(xls, sheet_name="addresses")
                add_two_column_table(doc, df_addr, title="Front Page – Addresses")
            else:
                doc.add_heading("Front Page – No 'addresses' sheet found", level=1)
                doc.add_page_break()

            # --- OTHER SHEETS ---
            for sheet in xls.sheet_names:
                if sheet == "addresses":
                    continue
                df = pd.read_excel(xls, sheet_name=sheet)
                add_two_column_table(doc, df, title=f"Inspection Number: {sheet}")

            # Save report
            report_name = os.path.splitext(filename)[0] + ".docx"
            report_path = os.path.join(REPORTS_FOLDER, report_name)
            doc.save(report_path)

            print(f"Saved report: {report_path}")
