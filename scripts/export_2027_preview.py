"""Publish the undrafted 2027 class as a PREVIEW (data/2027.json) from the weekly 2027 prospect sheet.

marker_sheet_2027.xlsx is written by openpyxl, so its formula cells have no cached values. Excel opens it,
calculates, and saves a CALCULATED COPY (the sheet itself is never touched); the normal exporter then reads
that copy with --preview: Round/Overall are projected from the big board and every record gets projected=true.

  python export_2027_preview.py      writes data/2027.json (commit + push separately)
"""
import os, pathlib, subprocess, sys, tempfile
import win32com.client as w32

SRC = pathlib.Path(r"C:\Users\hayes\Documents\Fantasy Database\marker-system\output\prospects\marker_sheet_2027.xlsx")
HERE = pathlib.Path(__file__).resolve().parent


def main():
    out = pathlib.Path(tempfile.gettempdir()) / "marker_sheet_2027.calc.xlsx"
    if out.exists():
        out.unlink()
    xl = w32.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(str(SRC), UpdateLinks=0, ReadOnly=True)
        wb.SaveCopyAs(str(out))
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()
    # SaveCopyAs keeps the calculated values Excel produced on open
    r = subprocess.run([sys.executable, str(HERE / "export_from_workbook.py"), "--workbook", str(out),
                        "--year", "2027", "--preview"])
    out.unlink(missing_ok=True)
    return r.returncode


if __name__ == "__main__":
    sys.exit(main())
