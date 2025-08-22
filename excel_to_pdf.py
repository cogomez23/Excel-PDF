import os
import sys
import argparse
from pathlib import Path

try:
    import win32com.client  # type: ignore
    import pythoncom  # type: ignore
except ImportError as exc:
    sys.stderr.write(
        "Missing dependency 'pywin32'. Install with: pip install pywin32\n"
    )
    raise


SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".xlsm"}


def is_excel_file(file_path: Path) -> bool:
    if file_path.name.startswith("~$"):
        return False
    return file_path.suffix.lower() in SUPPORTED_EXTENSIONS


def find_files(root: Path, recursive: bool) -> list[Path]:
    files: list[Path] = []
    if recursive:
        for dirpath, _dirnames, filenames in os.walk(root):
            for filename in filenames:
                candidate = Path(dirpath) / filename
                if is_excel_file(candidate):
                    files.append(candidate)
    else:
        for child in root.iterdir():
            if child.is_file() and is_excel_file(child):
                files.append(child)
    return files


def ensure_excel_app(visible: bool = False):
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = visible
    excel.DisplayAlerts = False
    return excel


def get_last_used_row(worksheet) -> int:
    used = worksheet.UsedRange
    # If the sheet is empty, default to row 1
    try:
        first_row = int(used.Row)
        rows_count = int(used.Rows.Count)
        last_row = max(1, first_row + rows_count - 1)
    except Exception:
        last_row = 1
    return last_row


def set_print_area_a_to_ac(worksheet) -> str:
    last_row = get_last_used_row(worksheet)
    print_area = f"$A$1:$AC${last_row}"
    ps = worksheet.PageSetup
    # Configure to fit width on one page and as many pages tall as needed
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = False  # allow as many pages tall as needed
    ps.PrintArea = print_area
    return print_area


def export_first_sheet_to_pdf(excel_app, workbook_path: Path) -> Path:
    pdf_path = workbook_path.with_suffix(".pdf")
    wb = None
    try:
        wb = excel_app.Workbooks.Open(
            str(workbook_path),
            UpdateLinks=False,
            ReadOnly=True,
        )
        ws = wb.Worksheets(1)  # first sheet
        set_print_area_a_to_ac(ws)
        # Export using the sheet's print area
        # 0 = xlTypePDF
        ws.ExportAsFixedFormat(
            Type=0,
            Filename=str(pdf_path),
            Quality=0,  # xlQualityStandard
            IncludeDocProperties=True,
            IgnorePrintAreas=False,
            OpenAfterPublish=False,
        )
        return pdf_path
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)


def convert_all(root: Path, recursive: bool) -> None:
    pythoncom.CoInitialize()
    excel = None
    try:
        excel = ensure_excel_app(visible=False)
        files = find_files(root, recursive=recursive)
        if not files:
            print(f"No Excel files found in: {root}")
            return
        total = len(files)
        print(f"Found {total} Excel file(s). Converting to PDF...\n")
        success = 0
        for idx, file_path in enumerate(files, start=1):
            try:
                rel = file_path.relative_to(root)
            except ValueError:
                rel = file_path.name
            print(f"[{idx}/{total}] {rel}")
            try:
                pdf = export_first_sheet_to_pdf(excel, file_path)
                print(f"  -> Saved: {pdf}")
                success += 1
            except Exception as exc:
                print(f"  !! Failed: {exc}")
        print(f"\nDone. {success}/{total} converted.")
    finally:
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Convert all Excel files to PDF using the first sheet (columns A:AC). "
            "PDFs are saved alongside the source files."
        )
    )
    parser.add_argument(
        "path",
        nargs="?",
        default=r"C:\Users\cgomez\Desktop\Billease\Aston Reports",
        help="Folder containing Excel files (default: the Aston Reports folder)",
    )
    parser.add_argument(
        "--no-recursive",
        action="store_true",
        help="Do not search subfolders; only the top-level folder",
    )
    args = parser.parse_args()

    root = Path(args.path)
    if not root.exists() or not root.is_dir():
        print(f"Folder not found or not a directory: {root}")
        sys.exit(1)

    recursive = not args.no_recursive
    convert_all(root, recursive=recursive)


if __name__ == "__main__":
    main()
