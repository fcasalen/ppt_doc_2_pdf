import shutil
import subprocess
import warnings
from pathlib import Path
from unittest.mock import patch

import pytest

from src.ppt_doc_2_pdf.office_libre import convert_with_libreoffice


@pytest.mark.parametrize(
    "input_file",
    [
        "test_conversion.doc",
        "test_conversion.docx",
        "test_conversion.ppt",
        "test_conversion.pptx",
    ],
)
def test_convert_successful(tmp_path: Path, mocks_folder: Path, input_file: str):
    """Test that convert_with_libreoffice calls subprocess.run with the correct command
    and parameters when the conversion is successful, and returns True.

    If LibreOffice is not actually installed, it will mock the subprocess.run to
    simulate a successful conversion and issue a warning. If LibreOffice is installed,
    it will run the actual conversion command, which may fail if the input file is not
    a valid presentation, but we are mainly interested in verifying that the function
    behaves correctly when subprocess.run is mocked to succeed.

    Args:
        tmp_path (Path): Temporary path for creating test files.
        mocks_folder (Path): Path to the folder containing mock files.
    """
    input_path = shutil.copy2(mocks_folder / input_file, tmp_path / input_file)
    output_path = input_path.with_suffix(".pdf")
    assert output_path.exists() is False
    if shutil.which("soffice"):
        result = convert_with_libreoffice(input_path, output_path=output_path)
        assert output_path.exists()
    else:
        with patch("subprocess.run") as mock_run:
            result = convert_with_libreoffice(input_path, output_path=output_path)
            mock_run.assert_called_once_with(
                [
                    "soffice",
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(output_path.parent),
                    str(input_path),
                ],
                capture_output=True,
                text=True,
                check=True,
                timeout=300,
            )
            assert output_path.exists() is False
            warnings.warn(
                "LibreOffice is not installed, but subprocess.run was called correctly."
            )
    assert result is True


def test_convert_fails(tmp_path: Path):
    input_path = tmp_path / "test.pptx"
    input_path.touch()
    output_path = input_path.with_suffix(".pdf")
    with patch("subprocess.run") as mock_run:
        mock_run.side_effect = subprocess.CalledProcessError(1, "soffice")
        result = convert_with_libreoffice(input_path, output_path=output_path)
        assert result is False
