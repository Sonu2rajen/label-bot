print("Checking core imports...")

import pandas
import openpyxl
print("✔ Excel libraries OK")

from docx import Document
from docx.shared import Inches
print("✔ python-docx OK")

import barcode
from barcode.writer import ImageWriter
print("✔ barcode libraries OK")

from PIL import Image
print("✔ Pillow OK")

import win32com.client
print("✔ MS Word COM automation OK")

print("\nALL CHECKS PASSED ✅")
