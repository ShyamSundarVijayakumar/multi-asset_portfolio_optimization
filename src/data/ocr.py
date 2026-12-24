"""Makes Source A scans searchable, so that notebook 01 can read them (notebook 00). The folder is source_a_path in
the .env file; the searchable PDFs go to its subfolder 01_processed_text_extractable as OCR_<name>.pdf and the
originals move to original_files_archive."""
import filecmp
import os
import shutil
import subprocess

from src.config import PROJECT_ROOT

# German and English text (the statements have both); a plain PDF is enough, as only its text layer is read
OCR_COMMAND = ["ocrmypdf", "-l", "deu+eng", "--force-ocr", "--deskew", "--output-type", "pdf",
               "--tesseract-oem", "1", "--tesseract-pagesegmode", "6"]


def scans_folder():
    """The folder new scans are put in; None if the .env file does not name it."""
    name = os.getenv("source_a_path")
    return PROJECT_ROOT / name if name else None


def scans_waiting():
    """The scans without a searchable PDF yet: the PDFs and files without an extension in the scans folder."""
    folder = scans_folder()
    if folder is None or not folder.is_dir():
        return []
    return sorted(path for path in folder.iterdir() if path.is_file() and not path.name.startswith(".")
                  and path.suffix.lower() in (".pdf", ""))


def make_scans_searchable():
    """Runs OCR on every waiting scan. A scan that fails stays where it is and the others go on; at the end the
    failed ones raise an error, so that notebook 01 does not run without them."""
    folder = scans_folder()
    if folder is None or not folder.is_dir():
        raise FileNotFoundError("The folder source_a_path of the .env file is not set or does not exist.")
    scans = scans_waiting()
    if not scans:
        print("No scans are waiting for OCR.")
        return
    # ocrmypdf may be installed in the project's virtual environment instead of the one Jupyter runs in
    search = os.pathsep.join([str(PROJECT_ROOT / ".venv" / "Scripts"), os.environ.get("PATH", "")])
    program = shutil.which(OCR_COMMAND[0], path=search)
    if program is None:
        raise FileNotFoundError("ocrmypdf was not found, neither in .venv nor on the PATH.")
    searchable, archive = folder / "01_processed_text_extractable", folder / "original_files_archive"
    searchable.mkdir(exist_ok=True)
    archive.mkdir(exist_ok=True)
    failed = []
    for number, scan in enumerate(scans, 1):
        name = scan.name if scan.suffix else f"{scan.name}.pdf"
        print(f"[{number}/{len(scans)}] {name}")
        if (archive / name).exists() and not filecmp.cmp(scan, archive / name, shallow=False):
            print("    Failed: the archive has a different scan with this name; rename the new one")
            failed.append(name)
            continue
        result = subprocess.run([program, *OCR_COMMAND[1:], str(scan), str(searchable / f"OCR_{scan.stem}.pdf")],
                                capture_output=True, text=True, encoding="utf-8", errors="replace",
                                env={**os.environ, "PATH": search})
        if result.returncode == 0:
            scan.replace(archive / name)
            print("    Searchable; the original is in the archive")
        else:
            print("    Failed:\n" + "\n".join(f"    {line}" for line in result.stderr.strip().splitlines()[-8:]))
            failed.append(name)
    if failed:
        raise ValueError(f"{len(failed)} of {len(scans)} scans could not be made searchable (listed above).")
