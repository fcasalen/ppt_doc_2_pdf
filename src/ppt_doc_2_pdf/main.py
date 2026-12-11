import platform
import shutil
import subprocess
import warnings
from dataclasses import dataclass
from pathlib import Path

from . import office_libre, office_ms

if platform.system() == "Windows":
    import winreg
else:

    class winreg:  # noqa: N801
        HKEY_CLASSES_ROOT = None

        @staticmethod
        def OpenKey(_root, subkey):  # noqa: N802
            pass


@dataclass
class Converters:
    powerpoint: bool
    word: bool
    libre: bool


def get_output_path(
    output_folder: Path, input_path: Path, output_filename: str = None
) -> Path:
    if output_folder is not None:
        output_folder.mkdir(parents=True, exist_ok=True)
    else:
        output_folder = input_path.parent
    if output_filename is None:
        output_filename = input_path.stem
    return output_folder / f"{output_filename}.pdf"


def get_available_converters(timeout_check: int = 30) -> Converters:
    status = Converters(powerpoint=False, word=False, libre=False)
    if shutil.which("soffice"):
        try:
            subprocess.run(
                ["soffice", "--version"],
                check=True,
                capture_output=True,
                timeout=timeout_check,
            )
            status.libre = True
        except Exception as e:
            warnings.warn(f"❌ LibreOffice was found but version check failed: {e}")
            pass
    if platform.system() == "Windows":
        try:
            with winreg.OpenKey(
                winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CurVer"
            ):
                status.powerpoint = True
        except FileNotFoundError:
            pass
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CurVer"):
                status.word = True
        except FileNotFoundError:
            pass
    return status


def convert(
    input_path: Path | str,
    output_folder: Path = None,
    output_filename: str = None,
    timeout_check: int = 30,
) -> bool:
    """Convert pptx/ppt or docx/doc files to pdf files using either PowerPoint/Word
    (Windows) or LibreOffice (Linux/Mac - Default). So it needs one of these
    applications installed.

    The resulting PDF will have the same name as the input file but with a .pdf
    extension in the same directory, unless output_folder and/or output_filename
    are provided.

    Args:
        input_path (Path | str): Path to the input PPTX/PPT or DOCX/DOC file.
        output_folder (Path, optional): Folder to save the output PDF file.
            Defaults to None.
        output_filename (str, optional): Name of the output PDF file.
            Defaults to None.
        timeout_check (int, optional): Timeout for checking LibreOffice version.
            Defaults to 30.

    Raises:
        AssertionError: If the input file does not exist or has an unsupported format.
        EnvironmentError: If the required application for conversion is not available
            on the system.

    Returns:
        bool: True if conversion was successful, False otherwise.
    """
    converters = get_available_converters(timeout_check=timeout_check)
    if isinstance(input_path, str):
        input_path = Path(input_path)
    assert input_path.exists(), f"Input file {input_path} does not exist."
    assert input_path.suffix.lower() in [".pptx", ".ppt", ".docx", ".doc"], (
        f"Unsupported file format {input_path.suffix}. Only PPTX, PPT, DOCX, "
        "and DOC are supported."
    )
    output_path = get_output_path(output_folder, input_path, output_filename)
    if converters.libre:
        return office_libre.convert_with_libreoffice(input_path, output_path)
    if input_path.suffix.lower() in [".pptx", ".ppt"] and not converters.powerpoint:
        raise EnvironmentError("Microsoft PowerPoint is not available on this system.")
    if input_path.suffix.lower() in [".docx", ".doc"] and not converters.word:
        raise EnvironmentError("Microsoft Word is not available on this system.")
    return office_ms.convert_with_office(input_path, output_path)
