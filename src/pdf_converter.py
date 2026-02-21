import win32com.client
from pathlib import Path


def convert_docx_to_pdf(docx_path, pdf_path):
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False

    doc = word.Documents.Open(str(Path(docx_path).absolute()))
    doc.SaveAs(str(Path(pdf_path).absolute()), FileFormat=17)
    doc.Close()

    word.Quit()
