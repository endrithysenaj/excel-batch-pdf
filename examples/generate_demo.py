"""Generate fictional example workbooks; never overwrite existing files."""
import argparse
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.page import PageMargins


def populate(sheet, report_id: str, label: str, lookup_sheet: str):
    rows = [
        ("Report ID", report_id),
        ("Status", "In preparation"),
        ("Worksheet", label),
        ("Reviewer", "Original note"),
        ("Internal reference", f"={lookup_sheet}!B1"),
        ("Description", f"Fictional {label} example"),
    ]
    for index, (key, value) in enumerate(rows, 1):
        sheet.cell(index, 1, key)
        sheet.cell(index, 2, value)
    thin = Side(style="thin", color="D9E2EC")
    for row in sheet.iter_rows(min_row=1, max_row=6, min_col=1, max_col=2):
        for cell in row:
            cell.font = Font(name="Liberation Sans", size=12)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            cell.border = Border(bottom=thin)
    for cell in sheet["A1":"A6"]:
        cell[0].font = Font(name="Liberation Sans", size=12, bold=True, color="FFFFFF")
        cell[0].fill = PatternFill("solid", fgColor="245075")
    sheet["B2"].fill = PatternFill("solid", fgColor="EAF2F8")
    sheet["B4"].fill = PatternFill("solid", fgColor="EAF2F8")
    sheet.column_dimensions["A"].width = 25
    sheet.column_dimensions["B"].width = 46
    for row in range(1, 7):
        sheet.row_dimensions[row].height = 30
    sheet.print_area = "A1:B6"
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 1
    sheet.page_margins = PageMargins(left=.4, right=.4, top=.5, bottom=.5, header=.3, footer=.3)


def generate_reports(root: Path):
    examples = [
        ("Region North/Client A/report.xlsx", [
            ("January", "QC-1001", "JANUARY UNIQUE"),
            ("February", "QC-1002", "FEBRUARY UNIQUE"),
        ]),
        ("Region South/Client B/report.xlsx", [
            ("March", "QC-2001", "MARCH UNIQUE"),
        ]),
    ]
    if any((root / relative).exists() or (root / relative).is_symlink() for relative, _ in examples):
        raise FileExistsError("Demo files already exist; choose a new input directory.")
    for relative, items in examples:
        book = Workbook()
        book.remove(book.active)
        for name, identifier, label in items:
            sheet = book.create_sheet(name)
            populate(sheet, identifier, label, "Lookup")
        lookup = book.create_sheet("Lookup")
        lookup["A1"] = "HIDDEN LOOKUP MARKER"
        lookup["B1"] = "Reference OK"
        lookup.print_area = "A1:B2"  # Must not add a page to the visible worksheet PDF.
        lookup.sheet_state = "hidden"
        book.active = 0
        path = root / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        book.save(path)
        book.close()
        print(path.relative_to(root))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=Path("input"), help="New demo input directory")
    args = parser.parse_args()
    if args.output.exists() and (not args.output.is_dir() or any(p.name != ".gitkeep" for p in args.output.iterdir())):
        parser.error("Choose a new/empty demo input directory; no files were written.")
    generate_reports(args.output)
