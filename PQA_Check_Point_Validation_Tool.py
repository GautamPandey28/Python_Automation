# -*- coding: utf-8 -*-
"""
Created on Sun Dec  7 01:32:26 2025

@author: gautkuma
"""

import os
import re
import pandas as pd
import tkinter as tk
from tkinter import filedialog, messagebox
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

# -------------------------------------
# Extract Revision
def extract_revision(content):
    match = re.search(r"Revision:\s*([0-9.]+)", content, re.IGNORECASE)
    return match.group(1) if match else "N/A"

# Extract SAS Version
def extract_sas_version(content):
    patterns = [
        r"SASVersion\s*=\s*([0-9.]+)",
        r"<SASVersion>\s*([0-9.]+)\s*</SASVersion>",
        r'"SASVersion"\s*:\s*"([0-9.]+)"',
        r'sasVersion\s*=\s*"([0-9.]+)"'
    ]
    for pattern in patterns:
        match = re.search(pattern, content, re.IGNORECASE)
        if match:
            return match.group(1)
    return "N/A"

# Extract Signature Type
def extract_signature_type(content):
    patterns = [
        r"SignatureType\s*=\s*([A-Za-z]+)",
        r"<SignatureType>\s*([A-Za-z]+)\s*</SignatureType>",
        r'"SignatureType"\s*:\s*"([A-Za-z]+)"'
    ]
    for pattern in patterns:
        match = re.search(pattern, content, re.IGNORECASE)
        if match:
            return match.group(1)
    return "N/A"

# Extract License Fields
def extract_licenses(content):
    batch = mega_license = subscription_license = subscription_license_detail = "N/A"
    license_matches = re.findall(r"<License>(.*?)</License>", content, re.IGNORECASE)

    for lic in license_matches:
        parts = [p.strip() for p in lic.split(",") if p.strip()]
        if not parts:
            continue

        batch = parts[0]

        for p in parts[1:]:
            if ":" in p:
                subscription_license_detail = p
                subscription_license = p.split(":", 1)[0]
            elif re.match(r"^C8706S", p, re.IGNORECASE):
                if subscription_license == "N/A":
                    subscription_license = p
            elif re.match(r"^C8706", p, re.IGNORECASE) and p != batch:
                if mega_license == "N/A":
                    mega_license = p

        break

    return batch, mega_license, subscription_license, subscription_license_detail


# 🟢 Corrected Source extraction (supports parentheses & spaces)
source_pattern = re.compile(
    r"<Source>.*?/([^/\\]+?)\.kssc", re.IGNORECASE | re.DOTALL
)

name_pattern = re.compile(r"<Name>(.*?)</Name>", re.IGNORECASE)

revision2_pattern = re.compile(r"(Revision[:\s]*[0-9.]+)", re.IGNORECASE)
protocol_pattern = re.compile(r"(R[0-9]+\s+[A-Za-z]+\s+[0-9]{4})", re.IGNORECASE)
date_pattern = re.compile(r"(Date[:\s]*[0-9/]+\s+[0-9:]+)", re.IGNORECASE)


# Process All KSSC Files
def process_files(folder):
    license_data = []
    name_compare_data = []
    version_data = []

    for root, _, files in os.walk(folder):
        for file in files:
            if file.lower().endswith(".kssc"):
                fpath = os.path.join(root, file)
                with open(fpath, "r", errors="ignore") as f:
                    content = f.read()

                # License Info
                batch, mega, sub, sub_det = extract_licenses(content)
                license_data.append({
                    "File Name": file,
                    "Revision": extract_revision(content),
                    "SASVersion": extract_sas_version(content),
                    "SignatureType": extract_signature_type(content),
                    "Batch": batch,
                    "MegaLicense": mega,
                    "SubscriptionLicense": sub,
                    "SubscriptionLicenseDetail": sub_det,
                })

                # Script Name & Script Element
                s_match = source_pattern.search(content)

                if s_match:
                    script_name = s_match.group(1).strip().strip("# ").replace("  ", " ")
                else:
                    script_name = os.path.splitext(file)[0]  # always fallback safely

                nmatches = name_pattern.findall(content)
                script_element = nmatches[0].strip() if nmatches else ""

                difference = "No" if script_name == script_element else "Yes"

                name_compare_data.append({
                    "Script Name": script_name,
                    "Script Element": script_element,
                    "Difference": difference
                })

                # Version Details
                rev = revision2_pattern.search(content)
                proto = protocol_pattern.search(content)
                date = date_pattern.search(content)

                version_data.append([
                    file,
                    rev.group(1) if rev else "N/A",
                    proto.group(1) if proto else "N/A",
                    date.group(1) if date else "N/A"
                ])

    return license_data, name_compare_data, version_data


# Auto Formatting + Red Highlight
def auto_format(filepath):
    wb = load_workbook(filepath)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    red_fill = PatternFill(start_color="FF6666", end_color="FF6666", fill_type="solid")
    bold_font = Font(bold=True)

    for ws in wb.worksheets:
        # Format headers + Autofit columns
        for column_cells in ws.columns:
            max_length = 0
            col = get_column_letter(column_cells[0].column)

            for cell in column_cells:
                if cell.row == 1:
                    cell.fill = yellow_fill
                    cell.font = bold_font
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))

            ws.column_dimensions[col].width = max_length + 5

        # Highlight only Diff = Yes rows
        if ws.title == "Name_Comparison":
            for row in range(2, ws.max_row + 1):
                if ws[f"C{row}"].value == "Yes":
                    for col in range(1, 4):
                        ws.cell(row=row, column=col).fill = red_fill

    wb.save(filepath)


# Export to Excel
def export_to_excel(license_data, name_data, version_data, outfile):
    with pd.ExcelWriter(outfile, engine='openpyxl') as writer:
        pd.DataFrame(license_data).to_excel(writer, sheet_name="License_Info", index=False)
        pd.DataFrame(name_data).to_excel(writer, sheet_name="Name_Comparison", index=False)
        pd.DataFrame(version_data,
                     columns=["Name", "Revision", "Protocol Version", "Last Updated"]) \
            .to_excel(writer, sheet_name="Revision_Details", index=False)

    auto_format(outfile)
    messagebox.showinfo("Success", f"Excel Generated:\n{outfile}")


# GUI Setup
root = tk.Tk()
root.title("Keysight PQA Check Point Tool @Gautam")
root.geometry("750x220")

folder_var = tk.StringVar()
file_var = tk.StringVar()


def select_folder():
    folder = filedialog.askdirectory()
    if folder:
        folder_var.set(folder)


def save_file():
    outfile = filedialog.asksaveasfilename(defaultextension=".xlsx",
                                           filetypes=[("Excel File", "*.xlsx")])
    if outfile:
        file_var.set(outfile)


def run():
    folder = folder_var.get()
    outfile = file_var.get()
    if not folder:
        messagebox.showerror("Error", "Select KSSC folder first!")
        return
    if not outfile:
        messagebox.showerror("Error", "Select Output Excel file!")
        return

    license_data, name_data, version_data = process_files(folder)
    export_to_excel(license_data, name_data, version_data, outfile)


# UI Layout
tk.Label(root, text="Select KSSC Folder:").grid(row=0, column=0, padx=10, pady=10, sticky="w")
tk.Entry(root, textvariable=folder_var, width=80).grid(row=0, column=1, padx=10)
tk.Button(root, text="Browse", command=select_folder).grid(row=0, column=2, padx=10)

tk.Label(root, text="Save Output Excel:").grid(row=1, column=0, padx=10, pady=10, sticky="w")
tk.Entry(root, textvariable=file_var, width=80).grid(row=1, column=1, padx=10)
tk.Button(root, text="Browse", command=save_file).grid(row=1, column=2, padx=10)

tk.Button(root, text="Generate Excel Report", command=run,
          bg="Orange", fg="white", width=30).grid(row=3, column=1, pady=25)

root.mainloop()