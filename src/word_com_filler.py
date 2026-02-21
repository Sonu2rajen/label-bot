import win32com.client
from pathlib import Path
from datetime import datetime
from barcode_generator import generate_barcode


def generate_all_labels(
    template_path,
    excel_path,
    records,
    out_docx_dir,
    out_pdf_dir
):
    out_docx_dir = Path(out_docx_dir)
    out_pdf_dir = Path(out_pdf_dir)
    out_docx_dir.mkdir(parents=True, exist_ok=True)
    out_pdf_dir.mkdir(parents=True, exist_ok=True)

    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    try:
        # 🔥 OPEN TEMPLATE ONLY ONCE
        doc = word.Documents.Open(str(Path(template_path).resolve()))

        # 🔥 ATTACH EXCEL ONLY ONCE
        doc.MailMerge.OpenDataSource(
            Name=str(Path(excel_path).resolve()),
            ConfirmConversions=False,
            ReadOnly=True,
            LinkToSource=False,
            AddToRecentFiles=False,
            SQLStatement="SELECT * FROM [Sheet1$]"
        )

        for idx, record in enumerate(records, start=1):

            ean_value = record["EAN_No"].strip()

            # Clean filename safety
            ean_safe = "".join(c for c in ean_value if c.isdigit())

            base_docx = out_docx_dir / f"{ean_safe}.docx"
            base_pdf = out_pdf_dir / f"{ean_safe}.pdf"

            counter = 1
            out_docx = base_docx
            out_pdf = base_pdf

            while out_docx.exists() or out_pdf.exists():
                out_docx = out_docx_dir / f"{ean_safe}_{counter}.docx"
                out_pdf = out_pdf_dir / f"{ean_safe}_{counter}.pdf"
                counter += 1

            # 🔑 Lock to ONE record
            doc.MailMerge.DataSource.FirstRecord = idx
            doc.MailMerge.DataSource.LastRecord = idx

            # Execute merge
            doc.MailMerge.Execute(False)
            merged = word.ActiveDocument

            barcode_value = record["EAN_No"]
            barcode_img = generate_barcode(barcode_value, "output/resources")
            barcode_img = str(Path(barcode_img).resolve())

            # Replace BARCODE
            find_barcode = merged.Content.Find
            find_barcode.Text = "<<BARCODE>>"
            find_barcode.Wrap = 1

            while find_barcode.Execute():
                rng = find_barcode.Parent
                rng.Text = ""
                pic = rng.InlineShapes.AddPicture(
                    FileName=barcode_img,
                    LinkToFile=False,
                    SaveWithDocument=True
                )
                pic.LockAspectRatio = True
                pic.Width = 130

            # Replace EAN
            find_ean = merged.Content.Find
            find_ean.Text = "<<EAN>>"
            find_ean.Wrap = 1

            while find_ean.Execute():
                ean_range = find_ean.Parent
                ean_range.Text = barcode_value
                ean_range.ParagraphFormat.Alignment = 1
                ean_range.ParagraphFormat.SpaceAfter = 1

            merged.SaveAs(str(out_docx.resolve()))
            merged.SaveAs(str(out_pdf.resolve()), FileFormat=17)

            merged.Close(False)

            print(f"✔ Generated labels for row {idx}")

        doc.Close(False)

    finally:
        word.Quit()
