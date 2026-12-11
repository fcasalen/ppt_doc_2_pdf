import subprocess
from pathlib import Path


def convert_with_libreoffice(input_path: Path, output_path: Path) -> bool:
    """
    Convert a PowerPoint (.pptx or ppt) file to PDF format, with the same name as input
    but with .pdf extension in the same directory, unless output_folder and/or
    output_filename are provided.

    Requires LibreOffice to be installed (Windows, Linux, or macOS).

    Args:
        input_path (Path): Path to the input PPTX file.
        output_path (Path): Path to the output PDF file.

    Returns:
        bool: True if conversion was successful, False otherwise.
    """
    command = [
        "soffice",
        "--headless",
        "--convert-to",
        "pdf",
        "--outdir",
        str(output_path.parent),
        str(input_path),
    ]
    try:
        subprocess.run(command, capture_output=True, text=True, check=True, timeout=300)
        return True
    except Exception as e:
        print(f"❌ LibreOffice Conversion failed: {e}")
        return False
