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

<img width="281" height="410" alt="image" src="https://github.com/user-attachments/assets/23c8e35b-e93a-449b-8506-8f847ebe8461" />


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

### Screenshots ###

#### --Terminal Run-- ####

<img width="533" height="212" alt="image" src="https://github.com/user-attachments/assets/2c2887cc-d57d-4b45-a52b-a672c9c45334" />

#### --PDF output generated-- ####

<img width="537" height="757" alt="image" src="https://github.com/user-attachments/assets/497f72cc-6b4c-4b6c-9300-56347ceac8e9" />

#### --Word output generated-- ####

<img width="471" height="623" alt="image" src="https://github.com/user-attachments/assets/37da9871-4d3d-41ac-a35e-f2da2ace5c44" />
