"""OCR of the Source A scans: where the files end up, and what a failed scan and a repeated file name do."""
import subprocess
from types import SimpleNamespace

import pytest

import src.data.ocr as ocr


@pytest.fixture
def folder(tmp_path, monkeypatch):
    """Three scans, one without an extension; a stand-in for ocrmypdf that fails on names with 'bad'."""
    monkeypatch.setenv("source_a_path", str(tmp_path))
    for name in ["scan_1.pdf", "scan_2", "scan_bad.pdf"]:
        (tmp_path / name).write_text(name)
    (tmp_path / "isin_corrections.csv").write_text("file,isin\n")

    def fake_run(command, **options):
        source, target = command[-2:]
        if "bad" in source:
            return SimpleNamespace(returncode=2, stderr="InputFileError: not a PDF")
        with open(target, "w") as file:
            file.write("searchable")
        return SimpleNamespace(returncode=0, stderr="")
    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr(ocr.shutil, "which", lambda name, path=None: name)
    return tmp_path


def names(folder):
    return sorted(path.name for path in folder.iterdir() if path.is_file())


def test_scans_become_searchable_and_a_failed_one_stays(folder, capsys):
    with pytest.raises(ValueError, match="1 of 3 scans"):
        ocr.make_scans_searchable()
    assert names(folder / "01_processed_text_extractable") == ["OCR_scan_1.pdf", "OCR_scan_2.pdf"]
    assert names(folder / "original_files_archive") == ["scan_1.pdf", "scan_2.pdf"]
    assert [path.name for path in ocr.scans_waiting()] == ["scan_bad.pdf"]
    assert "InputFileError" in capsys.readouterr().out


def test_a_new_scan_never_replaces_another_one_with_the_same_name(folder):
    (folder / "scan_bad.pdf").unlink()
    ocr.make_scans_searchable()
    (folder / "scan_1.pdf").write_text("another statement")
    with pytest.raises(ValueError):
        ocr.make_scans_searchable()
    assert (folder / "original_files_archive" / "scan_1.pdf").read_text() == "scan_1.pdf"
    (folder / "scan_1.pdf").write_text("scan_1.pdf")            # the same scan again: OCR is repeated
    ocr.make_scans_searchable()
    assert ocr.scans_waiting() == []


def test_missing_ocrmypdf_is_named(folder, monkeypatch):
    monkeypatch.setattr(ocr.shutil, "which", lambda name, path=None: None)
    with pytest.raises(FileNotFoundError, match="ocrmypdf was not found"):
        ocr.make_scans_searchable()
