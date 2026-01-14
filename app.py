import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font
from zipfile import ZipFile
import tempfile
import os

st.set_page_config(page_title="Invoice Generator", layout="wide")

st.title("🧾 Invoice Generator (Excel → ZIP)")
st.write("Upload raw data file and invoice template. The app will generate invoices and return a ZIP file.")

# =============================
# FILE UPLOADS
# =============================
raw_file = st.file_uploader("📥 Upload Raw Excel File", type=["xlsx"])
template_file = st.file_uploader("📥 Upload Invoice Template", type=["xlsx"])

if raw_file and template_file:
    if st.button("🚀 Generate Invoices"):
        with st.spinner("Processing invoices..."):
            # Temporary working directory
            with tempfile.TemporaryDirectory() as tmpdir:

                raw_path = os.path.join(tmpdir, "raw.xlsx")
                template_path = os.path.join(tmpdir, "template.xlsx")
                output_dir = os.path.join(tmpdir, "invoices")
                zip_path = os.path.join(tmpdir, "Invoices.zip")

                os.makedirs(output_dir, exist_ok=True)

                # Save uploaded files
                with open(raw_path, "wb") as f:
                    f.write(raw_file.read())

                with open(template_path, "wb") as f:
                    f.write(template_file.read())

                # =============================
                # READ RAW DATA
                # =============================
                df = pd.read_excel(raw_path)
                df.columns = df.columns.str.strip()

                group_cols = ["File Name", "INV NO:", "Grn No", "Grn Date"]
                groups = df.groupby(group_cols)

                generated_files = []

                # =============================
                # PROCESS EACH GRN
                # =============================
                for (file_name, inv_no, grn_no, grn_date), group in groups:
                    wb = load_workbook(template_path)
                    ws = wb.active

                    # Header
                    ws["B09"] = grn_date
                    ws["B15"] = inv_no
                    ws["B16"] = grn_no

                    start_row = 22
                    current_row = start_row
                    sno = 1
                    total_vat = 0
                    total_price = 0

                    # Item rows
                    for _, row in group.iterrows():
                        ws[f"A{current_row}"] = sno
                        ws[f"B{current_row}"] = row["Product Code"]
                        ws[f"C{current_row}"] = row["Product Name"]
                        ws[f"D{current_row}"] = row["Barcode"]
                        ws[f"E{current_row}"] = row["Exp Date"]
                        ws[f"F{current_row}"] = row["Batch No."]
                        ws[f"G{current_row}"] = row["P.Qty"]
                        ws[f"H{current_row}"] = row["B.Qty"]
                        ws[f"I{current_row}"] = row["Vat Amount"]
                        ws[f"J{current_row}"] = row["Net Amount"]

                        total_vat += row["Vat Amount"]
                        total_price += row["Net Amount"]

                        sno += 1
                        current_row += 1

                    # Total row
                    ws[f"H{current_row}"] = "TOTAL"
                    ws[f"H{current_row}"].font = Font(bold=True)
                    ws[f"I{current_row}"] = total_vat
                    ws[f"J{current_row}"] = total_price

                    output_path = os.path.join(output_dir, f"{file_name}.xlsx")
                    wb.save(output_path)
                    generated_files.append(output_path)

                # =============================
                # ZIP FILE
                # =============================
                with ZipFile(zip_path, "w") as zipf:
                    for file in generated_files:
                        zipf.write(file, arcname=os.path.basename(file))

                # Download
                with open(zip_path, "rb") as f:
                    st.success("✅ Invoices generated successfully!")
                    st.download_button(
                        label="📦 Download ZIP",
                        data=f,
                        file_name="Invoices.zip",
                        mime="application/zip"
                    )
