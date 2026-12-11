import subprocess
from pathlib import Path

import pytest

from src.ppt_doc_2_pdf import main


class _DummyRegistryKey:
    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc, tb):
        return False


class TestGetOutputPath:
    def test_default_values(self, tmp_path: Path):
        input_path = tmp_path / "sample.pptx"
        input_path.touch()
        output_path = main.get_output_path(output_folder=None, input_path=input_path)
        assert output_path == tmp_path / "sample.pdf"


class TestGetAvailableConverters:
    def test_none_available(self, monkeypatch: pytest.MonkeyPatch):
        monkeypatch.setattr(main.shutil, "which", lambda _: None)
        monkeypatch.setattr(main.platform, "system", lambda: "Windows")
        monkeypatch.setattr(
            main.winreg,
            "OpenKey",
            lambda _root, subkey: (_ for _ in ()).throw(FileNotFoundError),
        )
        result = main.get_available_converters(timeout_check=7)
        assert result == main.Converters(powerpoint=False, word=False, libre=False)

    def test_all_available(self, monkeypatch: pytest.MonkeyPatch):
        monkeypatch.setattr(
            main.shutil, "which", lambda _: "C:/Program Files/LibreOffice/soffice.exe"
        )
        run_calls = []

        def _fake_run(*args, **kwargs):
            run_calls.append((args, kwargs))
            return subprocess.CompletedProcess(args=args[0], returncode=0)

        monkeypatch.setattr(main.subprocess, "run", _fake_run)
        monkeypatch.setattr(main.platform, "system", lambda: "Windows")

        def _fake_open_key(_root, subkey):
            if subkey in (r"PowerPoint.Application\CurVer", r"Word.Application\CurVer"):
                return _DummyRegistryKey()
            raise FileNotFoundError(subkey)

        monkeypatch.setattr(main.winreg, "OpenKey", _fake_open_key)
        result = main.get_available_converters(timeout_check=7)
        assert result == main.Converters(powerpoint=True, word=True, libre=True)
        assert len(run_calls) == 1
        args, kwargs = run_calls[0]
        assert args[0] == ["soffice", "--version"]
        assert kwargs["check"] is True
        assert kwargs["capture_output"] is True
        assert kwargs["timeout"] == 7

    def test_libre_check_failure_warns(self, monkeypatch: pytest.MonkeyPatch):
        monkeypatch.setattr(main.shutil, "which", lambda _: "soffice")
        monkeypatch.setattr(main.platform, "system", lambda: "Linux")

        def _raise_run(*_args, **_kwargs):
            raise subprocess.TimeoutExpired(cmd="soffice --version", timeout=1)

        monkeypatch.setattr(main.subprocess, "run", _raise_run)
        with pytest.warns(
            UserWarning, match="LibreOffice was found but version check failed"
        ):
            result = main.get_available_converters(timeout_check=1)
        assert result == main.Converters(powerpoint=False, word=False, libre=False)


class TestConvert:
    @pytest.mark.parametrize("suffix", [".ppt", ".pptx", ".doc", ".docx"])
    def test_prefers_libre_when_available(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, suffix: str
    ):
        input_path = tmp_path / f"input{suffix}"
        input_path.touch()
        monkeypatch.setattr(
            main,
            "get_available_converters",
            lambda timeout_check=30: main.Converters(
                powerpoint=False, word=False, libre=True
            ),
        )
        libre_calls = []

        def _fake_libre(inp, out):
            libre_calls.append((inp, out))
            return True

        monkeypatch.setattr(main.office_libre, "convert_with_libreoffice", _fake_libre)
        monkeypatch.setattr(
            main.office_ms,
            "convert_with_office",
            lambda *_args, **_kwargs: pytest.fail(
                "MS Office converter should not be called when LibreOffice is available"
            ),
        )

        result = main.convert(input_path=input_path)
        assert result is True
        assert len(libre_calls) == 1
        assert libre_calls[0][0] == input_path
        assert libre_calls[0][1] == input_path.with_suffix(".pdf")

    def test_raises_when_powerpoint_missing(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        input_path = tmp_path / "deck.pptx"
        input_path.touch()
        monkeypatch.setattr(
            main,
            "get_available_converters",
            lambda timeout_check=30: main.Converters(
                powerpoint=False, word=True, libre=False
            ),
        )
        with pytest.raises(
            EnvironmentError, match="Microsoft PowerPoint is not available"
        ):
            main.convert(input_path=input_path)

    def test_raises_when_word_missing(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        input_path = tmp_path / "document.docx"
        input_path.touch()
        monkeypatch.setattr(
            main,
            "get_available_converters",
            lambda timeout_check=30: main.Converters(
                powerpoint=True, word=False, libre=False
            ),
        )
        with pytest.raises(EnvironmentError, match="Microsoft Word is not available"):
            main.convert(input_path=input_path)

    @pytest.mark.parametrize(
        ("filename", "converters"),
        [
            ("deck.ppt", main.Converters(powerpoint=True, word=False, libre=False)),
            ("report.doc", main.Converters(powerpoint=False, word=True, libre=False)),
        ],
    )
    def test_uses_ms_converter_when_libre_unavailable(
        self,
        tmp_path: Path,
        monkeypatch: pytest.MonkeyPatch,
        filename: str,
        converters: main.Converters,
    ):
        input_path = tmp_path / filename
        input_path.touch()
        monkeypatch.setattr(
            main, "get_available_converters", lambda timeout_check=30: converters
        )
        ms_calls = []

        def _fake_ms(inp, out):
            ms_calls.append((inp, out))
            return True

        monkeypatch.setattr(main.office_ms, "convert_with_office", _fake_ms)
        output_folder = tmp_path / "pdfs"
        result = main.convert(
            input_path=str(input_path),
            output_folder=output_folder,
            output_filename="custom_name",
        )
        assert result is True
        assert len(ms_calls) == 1
        assert ms_calls[0][0] == input_path
        assert ms_calls[0][1] == output_folder / "custom_name.pdf"

    def test_raises_on_missing_file(self, tmp_path: Path):
        missing_file = tmp_path / "missing.pptx"
        with pytest.raises(AssertionError, match="does not exist"):
            main.convert(input_path=missing_file)

    def test_raises_on_unsupported_suffix(self, tmp_path: Path):
        input_path = tmp_path / "notes.txt"
        input_path.touch()
        with pytest.raises(AssertionError, match="Unsupported file format"):
            main.convert(input_path=input_path)
