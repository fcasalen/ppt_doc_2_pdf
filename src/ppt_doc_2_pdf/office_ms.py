import platform
from pathlib import Path

if platform.system() == "Windows":
    import comtypes.client
else:

    class DummyClient:
        @staticmethod
        def CreateObject(prog_id):  # noqa: N802
            return None

    class comtypes:  # noqa: N801
        client = DummyClient()


def convert_with_office(input_path: Path | str, output_path: Path) -> bool:
    """Convert a PowerPoint (.pptx or ppt) or Word (.docx or .doc) file to PDF format.
    Requires Microsoft PowerPoint or Word to be installed on Windows.

    Args:
        input_path (Path | str): Path to the input PowerPoint or Word file.
        output_path (Path): Path to the output PDF file.

    Returns:
        bool: True if conversion was successful, False otherwise.
    """
    if input_path.suffix.lower() in [".pptx", ".ppt"]:
        powerpoint = None
        try:
            powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
            powerpoint.WindowState = 2
            slides = powerpoint.Presentations.Open(str(input_path), WithWindow=False)
            slides.SaveAs(str(output_path), 32)
            slides.Close()
            return True
        except Exception as e:
            print(f"Error during PowerPoint to PDF conversion: {e}")
            return False
        finally:
            if powerpoint is not None:
                powerpoint.Quit()
    else:
        word_app = None
        try:
            word_app = comtypes.client.CreateObject("Word.Application")
            word_app.WindowState = 2
            doc = word_app.Documents.Open(str(input_path))
            doc.ExportAsFixedFormat(str(output_path), 17)
            doc.Close()
            return True
        except Exception as e:
            print(f"Error during Word to PDF conversion: {e}")
            return False
        finally:
            if word_app is not None:
                word_app.Quit()
