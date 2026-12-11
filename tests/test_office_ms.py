import platform
import shutil
from pathlib import Path
from unittest.mock import Mock, patch

import pytest

from src.ppt_doc_2_pdf.office_ms import convert_with_office

if platform.system() == "Windows":
    import winreg
else:

    class winreg:  # noqa: N801
        HKEY_CLASSES_ROOT = None

        @staticmethod
        def OpenKey(_root, subkey):  # noqa: N802
            pass


@pytest.mark.parametrize(
    "input_file",
    [
        "test_conversion.doc",
        "test_conversion.docx",
        "test_conversion.ppt",
        "test_conversion.pptx",
    ],
)
class TestConvertWithOffice:
    def test_convert_successful(
        self, tmp_path: Path, mocks_folder: Path, input_file: str
    ):
        """Test that convert_with_office calls the appropriate Microsoft Office
        application to convert the input file to PDF format, and returns True when
        the conversion is successful.

        If Microsoft Office is not actually installed, it will mock it to simulate a
        successful conversion. If Microsoft Office is installed, it will actually
        attempt to convert.

        Args:
            tmp_path (Path): Temporary path for creating test files.
            mocks_folder (Path): Path to the folder containing mock files.
            input_file (str): Name of the input file to be tested.
        """
        input_path = shutil.copy2(mocks_folder / input_file, tmp_path / input_file)
        output_path = input_path.with_suffix(".pdf")
        has_powerpoint = False
        has_word = False
        if platform.system() == "Windows":
            try:
                with winreg.OpenKey(
                    winreg.HKEY_CLASSES_ROOT, r"PowerPoint.Application\CurVer"
                ):
                    has_powerpoint = True
            except FileNotFoundError:
                pass
            try:
                with winreg.OpenKey(
                    winreg.HKEY_CLASSES_ROOT, r"Word.Application\CurVer"
                ):
                    has_word = True
            except FileNotFoundError:
                pass
        if (has_powerpoint and input_path.suffix.lower() in [".pptx", ".ppt"]) or (
            has_word and input_path.suffix.lower() in [".docx", ".doc"]
        ):
            result = convert_with_office(input_path, output_path=output_path)
            assert output_path.exists()
        else:
            with patch(
                "src.ppt_doc_2_pdf.office_ms.comtypes.client.CreateObject"
            ) as mock_create_object:
                mock_object = Mock()
                mock_create_object.return_value = mock_object
                mock_presentations = mock_object.Presentations
                mock_presentations.Open.return_value = Mock()
                mock_documents = mock_object.Documents
                mock_documents.Open.return_value = Mock()
                result = convert_with_office(input_path, output_path=output_path)
                assert output_path.exists() is False
                assert mock_create_object.call_count == 1
                assert (
                    mock_presentations.Open.call_count == 1
                    or mock_documents.Open.call_count == 1
                )
        assert result is True

    def test_convert_fails(self, tmp_path: Path, mocks_folder: Path, input_file: str):
        input_path = shutil.copy2(mocks_folder / input_file, tmp_path / input_file)
        output_path = input_path.with_suffix(".pdf")
        with patch(
            "src.ppt_doc_2_pdf.office_ms.comtypes.client.CreateObject"
        ) as mock_create_object:
            mock_object = Mock()
            mock_create_object.return_value = mock_object
            mock_presentations = mock_object.Presentations
            mock_presentations.Open.side_effect = Exception(
                "PowerPoint failed to open file"
            )
            mock_documents = mock_object.Documents
            mock_documents.Open.side_effect = Exception("Word failed to open file")
            result = convert_with_office(input_path, output_path=output_path)
            assert result is False
