"""Rebuild everything: check the data, build the workbook, draw charts, write tables, run tests.

    python run_all.py

The workbook is written without stored results. Excel fills them in when the file
is opened and saved. If LibreOffice is installed, this script does that step.
"""
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent


def step(script: str):
    print(f"\n{script}")
    subprocess.run([sys.executable, str(ROOT / "src" / script)], check=True)


def recalculate(book: Path) -> bool:
    office = shutil.which("soffice") or shutil.which("libreoffice")
    windows = Path(r"C:\Program Files\LibreOffice\program\soffice.exe")
    if office is None and windows.exists():
        office = str(windows)
    if office is None:
        return False
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([office, "--headless", "--convert-to", "xlsx", "--outdir", tmp, str(book)], check=True, capture_output=True)
        shutil.copy(Path(tmp) / book.name, book)
    return True


if __name__ == "__main__":
    step("validate.py")
    step("build_workbook.py")
    ok = recalculate(ROOT / "model" / "intuit_model.xlsx")
    if not ok:
        print("LibreOffice not found. Open model/intuit_model.xlsx in Excel, save it, then run: python -m pytest")
    step("charts.py")
    step("tables.py")
    step("scorecard.py")
    if ok:
        subprocess.run([sys.executable, "-m", "pytest", "-q", str(ROOT)], check=True)
