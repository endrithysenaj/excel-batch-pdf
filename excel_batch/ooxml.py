"""Targeted edits to Excel's OOXML package.

Use openpyxl for inspection, not serialization. Rewriting only the affected XML
parts keeps unrelated drawings, charts, styles, workbook features, and print
settings as they were in the input. LibreOffice is used only for PDF rendering.
"""
from __future__ import annotations

import copy
from difflib import SequenceMatcher
import posixpath
import shutil
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET
from openpyxl.utils.cell import (
    column_index_from_string,
    coordinate_from_string,
    get_column_letter,
    range_boundaries,
)

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML = "http://www.w3.org/XML/1998/namespace"


def q(name: str) -> str:
    return f"{{{MAIN}}}{name}"


class PackageError(ValueError):
    """An unsupported or malformed Excel package."""


def parse_xml(data: bytes):
    return ET.fromstring(
        data,
        parser=ET.XMLParser(resolve_entities=False, no_network=True),
    )


def xml_bytes(root) -> bytes:
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def resolve_part(base: str, target: str) -> str:
    if target.startswith("/"):
        path = posixpath.normpath(target.lstrip("/"))
    else:
        path = posixpath.normpath(posixpath.join(posixpath.dirname(base), target))
    if path in ("", ".") or path.startswith("../") or path == ".." or "\\" in path:
        raise PackageError(f"Invalid workbook part path: {target!r}")
    return path


def relationship_part(part: str) -> str:
    return posixpath.join(
        posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels"
    )


def relationship_records(z: ZipFile, part: str):
    root = parse_xml(z.read(part))
    return {
        child.get("Id"): child
        for child in root
        if ET.QName(child).localname == "Relationship"
        and child.get("TargetMode") != "External"
    }


class ExcelPackage:
    def __init__(self, archive: ZipFile):
        self.z = archive
        names = archive.namelist()
        if len(set(names)) != len(names):
            raise PackageError("Excel package contains duplicate ZIP members.")
        if any(n.lower().startswith("_xmlsignatures/") for n in names):
            raise PackageError("Digitally signed workbooks are not modified; editing would invalidate the signature.")

        root_rels = relationship_records(archive, "_rels/.rels")
        doc_rel = next(
            (r for r in root_rels.values() if r.get("Type", "").endswith("/officeDocument")),
            None,
        )
        if doc_rel is None:
            raise PackageError("Could not locate the Excel workbook part.")
        self.workbook_part = resolve_part("", doc_rel.get("Target", ""))
        self.workbook = parse_xml(archive.read(self.workbook_part))
        if self.workbook.tag != q("workbook"):
            raise PackageError("Unsupported Excel XML format; save as standard .xlsx first.")
        self.rels = relationship_records(archive, relationship_part(self.workbook_part))
        self.sheets = self.workbook.find(q("sheets"))
        if self.sheets is None:
            raise PackageError("Workbook has no sheets.")
        self.worksheet_parts = {}
        self.sheet_nodes = {}
        for idx, node in enumerate(self.sheets):
            name = node.get("name")
            if not name or name in self.sheet_nodes:
                raise PackageError("Invalid or duplicate sheet name.")
            self.sheet_nodes[name] = (idx, node)
            rel = self.rels.get(node.get(f"{{{REL}}}id"))
            if rel is not None and rel.get("Type", "").endswith("/worksheet"):
                self.worksheet_parts[name] = resolve_part(
                    self.workbook_part, rel.get("Target", "")
                )

        shared_rel = next(
            (r for r in self.rels.values() if r.get("Type", "").endswith("/sharedStrings")),
            None,
        )
        self.shared_part = (
            resolve_part(self.workbook_part, shared_rel.get("Target", ""))
            if shared_rel is not None else None
        )
        self.shared = None
        self.shared_refs_removed = 0

    def shared_item(self, index: int):
        if self.shared_part is None:
            raise PackageError("Missing shared strings table.")
        if self.shared is None:
            self.shared = parse_xml(self.z.read(self.shared_part))
        items = self.shared.findall(q("si"))
        if not 0 <= index < len(items):
            raise PackageError("Invalid shared string index.")
        return items[index]

    def request_recalculation(self):
        calc = self.workbook.find(q("calcPr"))
        if calc is None:
            calc = ET.Element(q("calcPr"))
            # The element must precede these later workbook elements.
            later = {q(n) for n in (
                "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
                "smartTagTypes", "webPublishing", "fileRecoveryPr",
                "webPublishObjects", "extLst",
            )}
            for i, child in enumerate(self.workbook):
                if child.tag in later:
                    self.workbook.insert(i, calc)
                    break
            else:
                self.workbook.append(calc)
        calc.set("fullCalcOnLoad", "1")
        calc.set("forceFullCalc", "1")

    def select_for_pdf(self, name: str):
        if name not in self.worksheet_parts:
            raise PackageError(f"Not a worksheet: {name!r}")
        index = self.sheet_nodes[name][0]
        for sheet_name, (_, sheet) in self.sheet_nodes.items():
            sheet.set("state", "visible" if sheet_name == name else "hidden")
        views = self.workbook.find(q("bookViews"))
        if views is not None:
            for view in views.findall(q("workbookView")):
                view.set("activeTab", str(index))
                view.set("firstSheet", str(index))
        # A hidden sheet can still be exported by Calc if it has a print area.
        # Remove the print areas/titles of other sheets ONLY in the PDF copy.
        # Keep cell data and all other defined names for cross-sheet formulas.
        names = self.workbook.find(q("definedNames"))
        if names is not None:
            for node in list(names):
                if node.get("name") in ("_xlnm.Print_Area", "_xlnm.Print_Titles"):
                    if node.get("localSheetId") != str(index):
                        names.remove(node)
        self.request_recalculation()


def write_package(source: ZipFile, destination: Path, replacements: dict[str, bytes]):
    """Copy all nonedited members' bytes without reserializing their XML."""
    with ZipFile(destination, "w", allowZip64=True) as dest:
        dest.comment = source.comment
        for info in source.infolist():
            original = info.filename
            new_info = copy.copy(info)
            if original in replacements:
                dest.writestr(new_info, replacements[original])
            elif info.is_dir():
                dest.writestr(new_info, b"")
            else:
                with source.open(info, "r") as src, dest.open(
                    new_info, "w", force_zip64=info.file_size >= 2**31
                ) as dst:
                    shutil.copyfileobj(src, dst, length=1024 * 1024)


def make_row(sheet_data, row_number: int):
    for i, node in enumerate(sheet_data):
        if node.tag != q("row"):
            continue
        r = node.get("r")
        if r is None:
            raise PackageError("Worksheet uses implicit row references; resave in Excel.")
        existing = int(r)
        if existing == row_number:
            return node
        if existing > row_number:
            row = ET.Element(q("row"), r=str(row_number))
            sheet_data.insert(i, row)
            return row
    return ET.SubElement(sheet_data, q("row"), r=str(row_number))


def make_cell(row, address: str, column: int):
    for i, cell in enumerate(row):
        if cell.tag != q("c"):
            new_cell = ET.Element(q("c"), r=address)
            row.insert(i, new_cell)
            row.attrib.pop("spans", None)
            return new_cell
        r = cell.get("r")
        if not r:
            raise PackageError("Worksheet uses implicit cell references; resave in Excel.")
        col_letter, _ = coordinate_from_string(r)
        existing_col = column_index_from_string(col_letter)
        if r.upper() == address:
            return cell
        if existing_col > column:
            new_cell = ET.Element(q("c"), r=address)
            row.insert(i, new_cell)
            row.attrib.pop("spans", None)
            return new_cell
    row.attrib.pop("spans", None)
    return ET.SubElement(row, q("c"), r=address)


def put_text(text_node, value: str):
    text_node.set(f"{{{XML}}}space", "preserve")
    text_node.text = value


def substitution_opcodes(text: str, old: str, new: str):
    """Exact non-overlapping match spans for a literal substring replacement."""
    if not old:
        raise PackageError("Empty substring replacement is unsupported.")
    start = position = 0
    while (match := text.find(old, start)) != -1:
        gap = match - start
        if gap:
            yield "equal", start, match, position, position + gap
            position += gap
        end = match + len(old)
        if new:
            yield "replace", match, end, position, position + len(new)
            position += len(new)
        start = end
    if start < len(text):
        yield "equal", start, len(text), position, position + len(text) - start


def replace_rich_runs(inline, runs, replacement: str, substitution: tuple[str, str] | None = None):
    """Keep original run fonts for equal spans and map changed text to nearby runs.

    An arbitrarily longer/shorter replacement has no unique mapping of styles.
    Preserve unchanged characters' runs exactly; distribute replacements over
    the corresponding old run span. Insertions at a run boundary inherit the
    following run, except at the end of the text, where the last run is used.
    Only the replacement characters are written, never stale old text.
    """
    old_parts = []
    style_indices = []
    for index, run in enumerate(runs):
        node = run.find(q("t"))
        part = (node.text or "") if node is not None else ""
        old_parts.append(part)
        style_indices.extend([index] * len(part))
    old = "".join(old_parts)
    if not replacement:
        put_text(ET.SubElement(inline, q("t")), replacement)
        return
    mapped = [0] * len(replacement)
    if old:
        if substitution is None:
            opcodes = SequenceMatcher(None, old, replacement, autojunk=len(old) > 2048).get_opcodes()
        else:
            # Substitutions have unambiguous original match locations, so
            # repeated equal substrings cannot confuse the style alignment.
            if old.replace(*substitution) != replacement:
                raise PackageError("Planned substring replacement does not match the source rich text.")
            opcodes = substitution_opcodes(old, *substitution)
        for operation, start, end, new_start, new_end in opcodes:
            if operation == "equal":
                mapped[new_start:new_end] = style_indices[start:end]
            elif operation == "replace":
                span = end - start
                length = new_end - new_start
                for position in range(length):
                    source = start + min(span - 1, position * span // length)
                    mapped[new_start + position] = style_indices[source]
            elif operation == "insert":
                # Inserting at a boundary starts/extends the following run.
                # E.g. a newly introduced JANUARY in the date value should
                # inherit the date's style rather than the preceding bold
                # "VALID DATE : " label. When inserting at the end there is
                # no following run, so retain the last character's style.
                style = style_indices[min(start, len(style_indices) - 1)]
                mapped[new_start:new_end] = [style] * (new_end - new_start)
    start = 0
    for end in range(1, len(replacement) + 1):
        if end != len(replacement) and mapped[end] == mapped[start]:
            continue
        original = runs[mapped[start]]
        run = ET.SubElement(inline, q("r"))
        properties = original.find(q("rPr"))
        if properties is not None:
            run.append(copy.deepcopy(properties))
        put_text(ET.SubElement(run, q("t")), replacement[start:end])
        start = end


def apply_edit(package: ExcelPackage, sheet, edit):
    address = edit.address
    col_letter, row_number = coordinate_from_string(address)
    column = column_index_from_string(col_letter)
    data = sheet.find(q("sheetData"))
    if data is None:
        raise PackageError("Worksheet has no sheetData.")
    row = make_row(data, row_number)
    cell = make_cell(row, address, column)
    if cell.find(q("f")) is not None:
        raise PackageError(f"{address} is a formula cell; refusing to replace it with text.")

    # Preserve existing font and character styles as far as possible for both
    # appending and full replacement. No worksheet style is reassigned.
    existing = None
    if cell.get("t") == "s":
        v = cell.find(q("v"))
        if v is None or v.text is None:
            raise PackageError(f"Missing shared string index at {address}.")
        existing = package.shared_item(int(v.text))
        package.shared_refs_removed += 1
    elif cell.get("t") == "inlineStr":
        existing = cell.find(q("is"))

    inline = ET.Element(q("is"))
    runs = existing.findall(q("r")) if existing is not None else []
    if runs and edit.operation in ("append", "prepend"):
        for child in existing:
            inline.append(copy.deepcopy(child))
        run = inline.findall(q("r"))[-1 if edit.operation == "append" else 0]
        text = run.find(q("t"))
        if text is None:
            text = ET.SubElement(run, q("t"))
        value = text.text or ""
        put_text(text, value + edit.append if edit.operation == "append" else edit.prepend + value)
    elif runs and edit.operation in ("replace", "substitute"):
        replace_rich_runs(inline, runs, edit.after, edit.substitution)
    else:
        put_text(ET.SubElement(inline, q("t")), edit.after)

    for child in list(cell):
        if child.tag in (q("v"), q("is")):
            cell.remove(child)
    cell.set("t", "inlineStr")  # even strings beginning with "=" remain literal text
    cell.insert(0, inline)
    # Used range matters when an edited cell did not previously exist.
    dimension = sheet.find(q("dimension"))
    if dimension is not None and dimension.get("ref"):
        c1, r1, c2, r2 = range_boundaries(dimension.get("ref"))
        if all(x is not None for x in (c1, r1, c2, r2)):
            start = f"{get_column_letter(min(c1, column))}{min(r1, row_number)}"
            end = f"{get_column_letter(max(c2, column))}{max(r2, row_number)}"
            dimension.set("ref", start if start == end else f"{start}:{end}")


def validate_package(source: Path, sheet_names: list[str]):
    with ZipFile(source) as z:
        package = ExcelPackage(z)
        for name in sheet_names:
            if name not in package.worksheet_parts:
                raise PackageError(f"Cannot locate worksheet {name!r} in the Excel package.")


def write_edited_workbook(source: Path, destination: Path, sheets):
    with ZipFile(source) as z:
        package = ExcelPackage(z)
        replacements = {}
        for plan in sheets:
            if not plan.edits:
                continue
            part = package.worksheet_parts[plan.name]
            root = parse_xml(z.read(part))
            for edit in plan.edits:
                apply_edit(package, root, edit)
            replacements[part] = xml_bytes(root)
        if package.shared_refs_removed and package.shared is not None:
            # Entries remain available to other cells. The count is optional and
            # no longer accurate after converting references to inline strings.
            if "count" in package.shared.attrib:
                package.shared.attrib.pop("count")
                replacements[package.shared_part] = xml_bytes(package.shared)
        package.request_recalculation()
        replacements[package.workbook_part] = xml_bytes(package.workbook)
        write_package(z, destination, replacements)


def write_pdf_workbook(source: Path, destination: Path, sheet_name: str):
    with ZipFile(source) as z:
        package = ExcelPackage(z)
        package.select_for_pdf(sheet_name)
        write_package(
            z,
            destination,
            {package.workbook_part: xml_bytes(package.workbook)},
        )
