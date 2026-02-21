# 📦 LabelBot — Automated Label Generation System #
### 🚀 Overview ###

LabelBot is a fully automated Windows-based label generation system that:
Reads structured product data from Excel
Generates 8-label layout per page using MS Word Mail Merge
Inserts dynamic EAN barcodes (Code128)
Exports both Word and PDF outputs
Names files based on EAN numbers
Runs fully unattended
Designed for non-technical users via executable distribution.

### 🎯 Features ###

✅ Excel → Word Mail Merge Automation
✅ Dynamic Barcode Generation (Code128)
✅ Automatic PDF Export
✅ EAN-based Output File Naming
✅ Manufacturing Date Formatting
✅ 8 Labels per Page (4x2 Layout)
✅ Fully Automated (No Manual Clicks Required)
✅ Console-Based Execution
✅ Production Ready Packaging

### 🏗 System Architecture ###

Excel Input
    ↓
Data Validation (excel_reader.py)
    ↓
Word Mail Merge Automation (word_com_filler.py)
    ↓
Barcode Generation (barcode_generator.py)
    ↓
DOCX + PDF Output
📁 Project Structure
label-bot/
│
├── src/
│   ├── main.py
│   ├── excel_reader.py
│   ├── word_com_filler.py
│   ├── barcode_generator.py
│
├── template/
│   └── Zepto.docx
│
├── requirements.txt
├── README.md
├── .gitignore
📋 Excel Requirements

### Required Columns: ###

Part_Number
Net_Quantity
Origin
MRP
EAN_No
Qty
Manufactured_By
Optional Columns:
Color

### Date format: ###
Manufacturing_Date must be formatted as dd-mm-yyyy

### 🖥 Requirements ###

Windows OS
Microsoft Word Installed
Python 3.9+

### Install dependencies: ###

pip install -r requirements.txt
▶️ Running the Project
python src/main.py

Then enter:

Excel file name:
Sheet name:

Output will be generated in:

output/docx/
output/pdf/

### 🏷 Barcode Details ###

Type: Code128
DPI: 300

Scan Tested
Production Safe Dimensions

### 📦 EXE Distribution ###

To build executable:

pyinstaller --clean --onefile src/main.py

The generated EXE can be distributed to non-technical users.

### 🔒 Production Notes ###

No GUI dependencies
Fully unattended execution
Word alerts suppressed
Sheet selection automated via SQLStatement
Safe filename sanitization
Error-handled row validation

### 📌 Future Improvements ###

GUI Version
Installer Package (.msi)
Progress Bar
Logging System
Automatic Sheet Detection
Cross-Platform Version (without Word dependency)

### 👨‍💻 Author ###

Developed as an automated production-grade label generation system using:
Python
Pandas
Win32 COM Automation
MS Word Mail Merge
Barcode Automation
