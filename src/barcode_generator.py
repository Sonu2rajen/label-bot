print("USING NEW BARCODE GENERATOR")

from barcode import Code128
from barcode.writer import ImageWriter
from pathlib import Path


def generate_barcode(value: str, output_dir: str):
    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    barcode = Code128(str(value), writer=ImageWriter())

    file_path = barcode.save(
        str(output_dir / str(value)),
        options={
            "write_text": False,
            "module_width": 0.28,
            "module_height": 10.5,
            "quiet_zone": 6.5,
            "dpi": 300
        }
    )

    return file_path
