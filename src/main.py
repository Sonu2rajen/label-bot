import sys
from pathlib import Path
import traceback
from excel_reader import read_excel
from word_com_filler import generate_all_labels


def get_base_path():
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent.parent


def main():
    BASE_DIR = get_base_path()

    print("=== LABEL BOT ===")
    print()

    excel_name = input("Enter Excel file name (example: Swiggy.xlsx): ").strip()
    sheet_name = input("Enter Sheet name (example: Sheet1): ").strip()

    excel_path = BASE_DIR / excel_name
    template_path = BASE_DIR / "template" / "Swiggy.docx"

    if not excel_path.exists():
        print("❌ Excel file not found in folder.")
        input("Press Enter to exit...")
        return

    if not template_path.exists():
        print("❌ Template file not found.")
        input("Press Enter to exit...")
        return

    try:
        records = read_excel(excel_path, sheet_name)

        generate_all_labels(
            template_path=template_path,
            excel_path=excel_path,
            records=records,
            out_docx_dir=BASE_DIR / "output" / "docx",
            out_pdf_dir=BASE_DIR / "output" / "pdf"
        )

        print()
        print("✅ Labels Generated Successfully!")
        input("Press Enter to exit...")

    except Exception as e:
        print("❌ FULL ERROR:")
        traceback.print_exc()
        input("Press Enter to exit...")


if __name__ == "__main__":
    main()
