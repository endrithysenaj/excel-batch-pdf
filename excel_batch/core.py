"""Configuration, preflight planning, and safe batch execution."""
from __future__ import annotations

import hashlib
import json
import math
import os
import re
import shutil
import stat
import tempfile
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText
from openpyxl.utils.cell import get_column_letter

from .ooxml import validate_package, write_edited_workbook, write_pdf_workbook
from .pdf import convert_pdf
from .settings import (
    BatchError, CellUpdate, Config, FileSelection, NamingCell,
    WorkbookSheetNaming, check_xml_text, load_config, normalize_cell,
    normalize_search_text, render_template,
)
from .fonts import FontFace, FontCheckError, MAX_FONT_EXAMPLES, collect_fonts, inspect_fonts

SUPPORTED = {".xlsx", ".xlsm"}
UNSUPPORTED = {".xls", ".xlsb", ".xlt", ".xltx", ".xltm", ".ods"}
MANIFEST_NAME = "_excel_batch_manifest.json"
INVALID_FILENAME = re.compile(r'[<>:"/\\|?*\x00-\x1f\x7f]')
RESERVED_FILENAME = re.compile(r"^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]|CONIN\$|CONOUT\$)(\.|$)", re.I)
PDF_BATCH_SIZE = 12


@dataclass(frozen=True)
class CellEdit:
    address: str
    before: str
    after: str
    append: str
    requested_address: str | None = None
    merged_range: str | None = None
    operation: str = "append"
    find_text: str | None = None
    matched_address: str | None = None
    search_target: str | None = None
    prepend: str = ""
    search_offset: tuple[int, int] | None = None
    substitution: tuple[str, str] | None = None


@dataclass
class SheetPlan:
    name: str
    edits: tuple[CellEdit, ...]
    pdf_relative: Path | None


@dataclass
class WorkbookPlan:
    source: Path
    relative: Path
    digest: str
    sheets: list[SheetPlan]
    notices: list[str]
    fonts: tuple[FontFace, ...] = ()
    font_examples: dict[FontFace, list[str]] = field(default_factory=dict)


@dataclass
class BatchPlan:
    books: list[WorkbookPlan]
    notices: list[str]


def is_within(path: Path, parent: Path) -> bool:
    return path == parent or parent in path.parents


def validate_paths(input_path: Path, output_path: Path) -> tuple[Path, Path]:
    source, output = input_path.expanduser().resolve(), output_path.expanduser().resolve()
    if not source.is_dir():
        raise BatchError(f"Input folder does not exist: {source}")
    if is_within(output, source) or is_within(source, output):
        raise BatchError("Input and output must be separate, non-overlapping directory trees.")
    if output.exists():
        if not output.is_dir():
            raise BatchError(f"Output is not a directory: {output}")
        if source.samefile(output):
            raise BatchError("Input and output resolve to the same directory (possibly through a bind mount).")
    writable = output
    while not writable.exists() and writable != writable.parent:
        writable = writable.parent
    if not writable.is_dir() or not os.access(writable, os.W_OK | os.X_OK):
        identity = f" (UID {os.getuid()}, GID {os.getgid()})" if os.name == "posix" else ""
        raise BatchError(f"Output folder/parent is not writable by the batch user{identity}: {writable}. "
                         "Create an empty output folder owned by your user and check Docker BATCH_UID/BATCH_GID.")
    if output.exists():
        if any(output.iterdir()):
            raise BatchError(f"Output folder is not empty: {output}\nChoose a new folder; existing files will never be overwritten.")
    return source, output


def is_link(path: Path) -> bool:
    return path.is_symlink() or (hasattr(path, "is_junction") and path.is_junction())


def scan_input(
    source: Path, output: Path | None = None, selection: FileSelection = FileSelection(),
) -> tuple[list[Path], list[str]]:
    files, notices, unsupported = [], [], []
    # Docker bind mounts can give overlapping host directories different paths
    # inside the container. Detect an existing output directory if encountered.
    output_stat = output.stat() if output is not None and output.exists() else None

    def walk_error(exc):
        raise BatchError(f"Could not read input directory: {exc}")

    for root, dirs, filenames in os.walk(source, followlinks=False, onerror=walk_error):
        parent = Path(root)
        if output_stat is not None and os.path.samestat(parent.stat(), output_stat):
            raise BatchError("Output directory is inside the input tree (possibly through a bind mount).")
        for dirname in list(dirs):
            candidate = parent / dirname
            if is_link(candidate):
                notices.append(f"Skipped linked directory {candidate.relative_to(source).as_posix()}")
                dirs.remove(dirname)
        dirs.sort(key=str.casefold)
        # Still check existing output aliases inside the tree, even for a
        # non-recursive job. If there is no output to compare, prune the walk.
        if not selection.recursive:
            if output_stat is None:
                dirs.clear()
            if parent != source:
                continue
        for name in sorted(filenames, key=str.casefold):
            path = parent / name
            suffix = path.suffix.lower()
            if suffix not in SUPPORTED | UNSUPPORTED or name.startswith(("~$", ".~lock.")):
                continue
            relative = path.relative_to(source).as_posix()
            if not selection.patterns.matches(relative):
                continue
            if is_link(path):
                notices.append(f"Skipped linked workbook {path.relative_to(source).as_posix()}")
                continue
            if not path.is_file():
                continue
            if suffix in UNSUPPORTED:
                if selection.unsupported == "skip":
                    notices.append(f"Skipped unsupported workbook {relative}")
                else:
                    unsupported.append(relative)
            else:
                files.append(path)
    if unsupported:
        raise BatchError(
            "Unsupported Excel/Spreadsheet file(s); this version processes .xlsx and .xlsm. "
            "Save copies in .xlsx format first:\n  " + "\n  ".join(unsupported)
        )
    if not files:
        raise BatchError(f"No .xlsx or .xlsm files matching the selection found in {source}; check file_selection.")
    files.sort(key=lambda p: (p.relative_to(source).as_posix().casefold(), p.as_posix()))
    return files, notices


def digest(path: Path) -> str:
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def format_value(value, number_format: str = "") -> str:
    """Use the stored value; preserve simple zero-padded numeric identifiers."""
    if value is None:
        return ""
    if isinstance(value, (str, CellRichText)):
        return str(value)
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, datetime):
        return value.date().isoformat() if value.time() == time(0) else value.isoformat(sep=" ")
    if isinstance(value, (date, time)):
        return value.isoformat()
    if isinstance(value, timedelta):
        return str(value)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not math.isfinite(value):
            raise BatchError("Non-finite number is not supported in text or filenames.")
        if value >= 0 and int(value) == value and re.fullmatch(r"0+", number_format or ""):
            return str(int(value)).zfill(len(number_format))
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)
    raise BatchError(f"Unsupported cell value type: {type(value).__name__}.")


def merged_ranges_at(sheet, cell):
    return [
        rng for rng in sheet.merged_cells.ranges
        if rng.min_row <= cell.row <= rng.max_row and rng.min_col <= cell.column <= rng.max_col
    ]


def locate_update_targets(sheet, update: CellUpdate) -> list[tuple[str, str | None]]:
    if update.find is None:
        if update.address is None:
            raise BatchError(f"{sheet.title}: missing cell address or find rule.")
        return [(normalize_cell(update.address), None)]

    if (
        update.address is not None or update.match not in ("exact", "starts_with", "contains")
        or update.target not in ("same", "right", "left", "above", "below", "offset")
        or update.occurrence not in ("one", "all")
        or (update.target == "offset") != (update.offset is not None)
    ):
        raise BatchError(f"{sheet.title}: invalid find rule {update.find!r}.")
    needle = normalize_search_text(update.find)
    if not needle:
        raise BatchError(f"{sheet.title}: find text must not be empty.")
    matches = []
    # Sparse cells only; do not materialize a large empty rectangular grid.
    for cell in sheet._cells.values():
        if isinstance(cell, MergedCell) or cell.data_type in ("f", "e") or not isinstance(cell.value, (str, CellRichText)):
            continue
        text = normalize_search_text(str(cell.value))
        if (
            (update.match == "exact" and text == needle)
            or (update.match == "starts_with" and text.startswith(needle))
            or (update.match == "contains" and needle in text)
        ):
            matches.append(cell)
    matches.sort(key=lambda cell: (cell.row, cell.column))
    label = f"{sheet.title}: find {update.find!r} ({update.match})"
    if not matches:
        if not update.required:
            return []
        expected = "exactly one" if update.occurrence == "one" else "at least one"
        raise BatchError(f"{label} found no matching text cell; expected {expected}.")
    if update.occurrence == "one" and len(matches) != 1:
        locations = ", ".join(cell.coordinate for cell in matches[:20])
        if len(matches) > 20:
            locations += ", ..."
        raise BatchError(f"{label} matched {len(matches)} cells ({locations}); expected exactly one.")
    targets = []
    for matched in matches:
        row, column = matched.row, matched.column
        if update.target == "offset":
            row_offset, col_offset = update.offset
            row, column = row + row_offset, column + col_offset
        elif update.target != "same":
            # Adjacent targets start beyond the full merged label, if present.
            ranges = merged_ranges_at(sheet, matched)
            if len(ranges) > 1:
                raise BatchError(f"{label}: label at {matched.coordinate} has ambiguous overlapping merged ranges.")
            if update.target == "right":
                column = (ranges[0].max_col if ranges else column) + 1
            elif update.target == "left":
                column = (ranges[0].min_col if ranges else column) - 1
            elif update.target == "above":
                row = (ranges[0].min_row if ranges else row) - 1
            elif update.target == "below":
                row = (ranges[0].max_row if ranges else row) + 1
        if not (1 <= row <= 1048576 and 1 <= column <= 16384):
            raise BatchError(f"{label}: target {update.target} at {matched.coordinate} is outside the Excel grid.")
        targets.append((f"{get_column_letter(column)}{row}", matched.coordinate))
    return targets


def read_edit(
    sheet, update: CellUpdate, target_address: str, matched_address: str | None,
    resolve_merged: bool, context: dict[str, str], notices: list[str],
) -> CellEdit | None:
    loc = f"{sheet.title}!{target_address}"
    if matched_address is not None:
        loc += f" (find {update.find!r} at {matched_address})"
    cell = sheet[target_address]
    requested_address = None
    merged_range = None
    if isinstance(cell, MergedCell):
        containing_ranges = merged_ranges_at(sheet, cell)
        if len(containing_ranges) != 1:
            raise BatchError(f"{loc}: merged cell; could not identify one unambiguous merged range.")
        rng = containing_ranges[0]
        anchor = sheet.cell(row=rng.min_row, column=rng.min_col)
        if isinstance(anchor, MergedCell):
            raise BatchError(f"{loc}: merged range {rng.coord} has an invalid or overlapping top-left cell.")
        if not resolve_merged:
            raise BatchError(
                f"{loc}: merged cell; specify the merged area's top-left cell {anchor.coordinate} "
                f"(range {rng.coord}), or enable resolve_merged_cells."
            )
        requested_address = target_address
        merged_range = rng.coord
        cell = anchor
        loc = f"{loc} -> {cell.coordinate} (merged {merged_range})"
    if cell.data_type == "f":
        raise BatchError(f"{loc}: formula cell; refusing to replace a formula with text.")
    if cell.data_type == "e":
        raise BatchError(f"{loc}: Excel error value; correct the input first.")
    if sheet.protection.sheet and cell.protection.locked:
        raise BatchError(f"{loc}: locked cell on a protected worksheet; no change made.")
    before = format_value(cell.value, cell.number_format)
    actions = [
        (name, getattr(update, name)) for name in ("append", "replace", "prepend", "substitute")
        if getattr(update, name) is not None
    ]
    if len(actions) != 1:
        raise BatchError(f"{loc}: specify exactly one text operation.")
    operation, action = actions[0]

    def expand(text: str) -> str:
        if not isinstance(text, str):
            raise BatchError(f"{loc}: update must be text.")
        return render_template(text, {**context, "sheet": sheet.title, "value": before}, loc) if update.expand_variables else text

    append_text, prepend_text, substitution = "", "", None
    if operation == "substitute":
        if cell.value is not None and not isinstance(cell.value, (str, CellRichText)):
            raise BatchError(f"{loc}: substitute requires a text cell; use replace to write literal text.")
        if not action.old or action.old not in before:
            if not update.required:
                notices.append(f"{loc}: optional substitution skipped; old text was not found.")
                return None
            raise BatchError(f"{loc}: substitution old text was not found.")
        new = expand(action.new)
        after = before.replace(action.old, new)
        substitution = (action.old, new)
    else:
        text = expand(action)
        if operation == "replace":
            after = text
        elif not text:
            raise BatchError(f"{loc}: {operation} must not expand to empty text.")
        elif operation == "append":
            append_text, after = text, before + text
        else:
            prepend_text, after = text, text + before
    check_xml_text(after, loc)
    return CellEdit(
        cell.coordinate, before, after, append_text, requested_address, merged_range, operation,
        update.find, matched_address, update.target if matched_address is not None else None,
        prepend_text, update.offset, substitution,
    )


def plan_sheet_edits(
    sheet, config: Config, context: dict[str, str] | None = None, notices: list[str] | None = None,
) -> tuple[CellEdit, ...]:
    edits = []
    by_address = {}
    context = dict(config.variables) if context is None else context
    notices = [] if notices is None else notices
    for update in config.updates:
        if not update.sheets.matches(sheet.title):
            continue
        targets = locate_update_targets(sheet, update)
        if not targets:
            notices.append(f"{sheet.title}: optional find {update.find!r} not found; skipped.")
        for address, match in targets:
            edit = read_edit(sheet, update, address, match, config.resolve_merged_cells, context, notices)
            if edit is None:
                continue
            previous = by_address.get(edit.address)
            if previous is not None:
                first = previous.requested_address or previous.address
                second = edit.requested_address or edit.address
                raise BatchError(
                    f"{sheet.title}: configured update targets {first} and {second} resolve to the same cell "
                    f"{edit.address}; refusing two updates to one cell."
                )
            by_address[edit.address] = edit
            edits.append(edit)
    return tuple(edits)


def sanitize_pdf_filename(raw: str) -> str:
    raw = unicodedata.normalize("NFC", raw)
    if raw.lower().endswith(".pdf"):
        raw = raw[:-4]
    stem = INVALID_FILENAME.sub("_", raw).strip(" .")
    if not stem:
        raise BatchError("PDF filename is empty after sanitization.")
    if RESERVED_FILENAME.match(stem):
        stem = "_" + stem
    filename = stem + ".pdf"
    if len(filename.encode("utf-8")) > 240 or len(filename.encode("utf-16-le")) // 2 > 240:
        raise BatchError(f"PDF filename is too long: {filename[:100]!r}. Shorten the naming text or template.")
    return filename


def safe_pdf_filename(template: str, value: str, sheet: str, workbook: str) -> str:
    if not value.strip():
        raise BatchError("PDF filename source cell is blank.")
    return sanitize_pdf_filename(render_template(
        template, {"value": value.strip(), "sheet": sheet, "workbook": workbook}, "pdf_filename.template"
    ))


def sheet_label_without_parentheses(title: str) -> str:
    """Remove all parenthetical groups, including nested groups, and tidy spaces."""
    depth = 0
    result = []
    for character in title:
        if character == "(":
            depth += 1
        elif character == ")":
            if depth == 0:
                raise BatchError(f"Unbalanced parentheses in worksheet name {title!r}.")
            depth -= 1
        elif depth == 0:
            result.append(character)
    if depth:
        raise BatchError(f"Unbalanced parentheses in worksheet name {title!r}.")
    label = " ".join("".join(result).split())
    if not label:
        raise BatchError(f"Worksheet name {title!r} is empty after removing parenthetical text.")
    return label


def fold_worksheet_text(text: str) -> str:
    return unicodedata.normalize("NFC", text).casefold()


def matches_tag_keyword(title: str, keyword: str) -> bool:
    # Explicit parenthesized markers match literally, including Report(West).
    # Bare keywords keep their older whole-word matching behavior.
    if keyword.startswith("(") and keyword.endswith(")"):
        return keyword in title
    return bool(re.search(rf"(?<!\w){re.escape(keyword)}(?!\w)", title))


def workbook_sheet_pdf_filename(
    workbook: str, title: str, naming: WorkbookSheetNaming
) -> tuple[str, str | None]:
    """Insert the cleaned worksheet name and append a tag to the workbook stem."""
    markers = (naming.insert_after,) if isinstance(naming.insert_after, str) else naming.insert_after
    for candidate in markers:
        prefix, marker, suffix = workbook.partition(candidate)
        if marker and suffix.strip():
            break
    else:
        raise BatchError(
            f"Workbook name {workbook!r} must contain one of the configured markers "
            f"({', '.join(repr(marker) for marker in markers)}) followed by its remaining name."
        )
    label = sheet_label_without_parentheses(title)
    base = f"{prefix}{marker}{label}{naming.sheet_separator}{suffix}"
    # Match the ORIGINAL title; parenthetical classification is not lost when
    # building the visible label. Word boundaries avoid matching West inside Western.
    normalized_title = fold_worksheet_text(title)
    matches = {
        tag for keyword, tag in naming.tag_by_keyword
        if matches_tag_keyword(normalized_title, keyword)
    }
    if len(matches) > 1:
        raise BatchError(f"Conflicting PDF location tags for worksheet {title!r}: {', '.join(sorted(matches))}.")
    notice = None
    if matches:
        base += f" ({next(iter(matches))})"
    elif naming.tag_by_keyword:
        notice = f"Worksheet {title!r} matches no PDF tag keyword; its filename has no location tag."
    return sanitize_pdf_filename(base), notice


def sheet_skip_reason(sheet, config: Config) -> str | None:
    title = fold_worksheet_text(sheet.title)
    if config.included_sheet_markers and not any(
        fold_worksheet_text(marker) in title for marker in config.included_sheet_markers
    ):
        return f"Skipped unmatched worksheet {sheet.title!r}: no included marker."
    if not config.sheet_selection.matches(sheet.title):
        return f"Skipped unmatched worksheet {sheet.title!r}: sheet_selection."
    if not config.include_hidden and sheet.sheet_state != "visible":
        return f"Skipped hidden worksheet {sheet.title!r}"
    return None


def output_parent(relative: Path, config: Config) -> Path:
    if config.output_layout == "mirror":
        return relative.parent
    if config.output_layout == "flat":
        return Path()
    if config.output_layout == "by_workbook":
        return relative.parent / relative.stem
    raise BatchError(f"Invalid output_layout: {config.output_layout!r}.")


def workbook_output(relative: Path, config: Config) -> Path:
    return output_parent(relative, config) / relative.name


def plan_workbook(source: Path, root: Path, config: Config) -> WorkbookPlan:
    before_hash = digest(source)
    relative = source.relative_to(root)
    book = load_workbook(source, read_only=False, data_only=False, rich_text=True, keep_links=False)
    cached_book = None
    try:
        selected, notices = [], []
        for sheet in book.worksheets:
            reason = sheet_skip_reason(sheet, config)
            if reason:
                notices.append(reason)
            else:
                selected.append(sheet)
        if book.chartsheets:
            notices.extend(f"Skipped chart-only sheet {sheet.title!r}" for sheet in book.chartsheets)
        if not selected:
            if not (config.included_sheet_markers or config.sheet_selection.active):
                raise BatchError("No eligible worksheets; check sheet_selection, included_sheet_markers and include_hidden_sheets.")
            if digest(source) != before_hash:
                raise BatchError("Source changed during inspection. Close Excel and rerun.")
            return WorkbookPlan(source, relative, before_hash, [], notices)
        validate_package(source, [sheet.title for sheet in selected])
        all_worksheets = {sheet.title: sheet for sheet in book.worksheets}
        context = {**dict(config.variables), "workbook": source.stem, "relative_dir": relative.parent.as_posix()}
        edits = {
            sheet.title: plan_sheet_edits(sheet, config, context, notices)
            for sheet in selected
        }
        if not config.export_pdfs and not any(edits.values()):
            notices.append("No applicable cell updates in this Excel-only job.")
            if digest(source) != before_hash:
                raise BatchError("Source changed during inspection. Close Excel and rerun.")
            return WorkbookPlan(source, relative, before_hash, [], notices)
        font_examples = {}
        fonts = (
            collect_fonts(book, selected, edits, font_examples)
            if config.export_pdfs and config.font_check != "off" else ()
        )
        for sheet_name, sheet_edits in edits.items():
            for edit in sheet_edits:
                if edit.requested_address is not None:
                    notices.append(
                        f"{sheet_name}!{edit.requested_address}: merged range {edit.merged_range}; "
                        f"updating its top-left cell {edit.address}."
                    )
        plans = []
        warned = set()

        def naming_value(named: NamingCell, current_sheet: str) -> str:
            nonlocal cached_book
            name_sheet = named.sheet or current_sheet
            if name_sheet not in all_worksheets:
                raise BatchError(f"Naming worksheet {name_sheet!r} does not exist or is not a worksheet.")
            loc = f"{name_sheet}!{named.address}"
            cell = all_worksheets[name_sheet][named.address]
            if isinstance(cell, MergedCell):
                raise BatchError(f"{loc}: naming cell is not the top-left cell of its merged area.")
            updated = next(
                (edit.after for edit in edits.get(name_sheet, ()) if edit.address == named.address),
                None,
            )
            if updated is not None:
                value = updated
            elif cell.data_type == "f":
                if not config.use_cached_formula_names:
                    raise BatchError(
                        f"{loc}: naming cell contains a formula. Use a literal identifier cell "
                        "or set use_cached_formula_names to true after checking the saved formula value."
                    )
                if cached_book is None:
                    cached_book = load_workbook(source, read_only=True, data_only=True, keep_links=False)
                cached = cached_book[name_sheet][named.address]
                if cached.value is None or getattr(cached, "data_type", None) == "e":
                    raise BatchError(f"{loc}: formula has no usable saved value; recalculate/save in Excel or select a literal cell.")
                value = format_value(cached.value, cell.number_format)
                if loc not in warned:
                    notices.append(
                        f"{loc}: using saved formula result for the filename, not a result recalculated after edits."
                    )
                    warned.add(loc)
            elif cell.data_type == "e":
                raise BatchError(f"{loc}: naming cell contains an Excel error.")
            else:
                value = format_value(cell.value, cell.number_format)
            if not value.strip():
                raise BatchError(f"{loc}: PDF filename source cell is blank.")
            return value.strip()

        for sheet in selected:
            if not config.export_pdfs:
                plans.append(SheetPlan(sheet.title, edits[sheet.title], None))
                continue
            try:
                if config.workbook_sheet_naming is not None:
                    filename, notice = workbook_sheet_pdf_filename(
                        source.stem, sheet.title, config.workbook_sheet_naming
                    )
                    if notice:
                        notices.append(notice)
                else:
                    values = {**context, "sheet": sheet.title}
                    if config.name_mode == "cell":
                        values["value"] = naming_value(NamingCell(config.name_address, config.name_sheet), sheet.title)
                    else:
                        for alias, named in config.name_fields:
                            values[alias] = naming_value(named, sheet.title)
                    filename = sanitize_pdf_filename(render_template(
                        config.name_template, values, "pdf_filename.template"
                    ))
            except BatchError as exc:
                raise BatchError(f"{sheet.title!r}: {exc}") from exc
            plans.append(SheetPlan(sheet.title, edits[sheet.title], output_parent(relative, config) / filename))
    finally:
        if cached_book is not None:
            cached_book.close()
        book.close()
    if digest(source) != before_hash:
        raise BatchError("Source changed during inspection. Close Excel and rerun.")
    return WorkbookPlan(source, relative, before_hash, plans, notices, fonts, font_examples)


def inspect_workbooks(source: Path, config: Config) -> dict:
    """Read an inventory without planning edits, resolving fonts or invoking Calc."""
    source = source.expanduser().resolve()
    if not source.is_dir():
        raise BatchError(f"Input folder does not exist: {source}")
    paths, notices = scan_input(source, selection=config.file_selection)
    records = []
    for path in paths:
        try:
            book = load_workbook(path, read_only=True, data_only=False, keep_links=False)
            try:
                sheets = []
                for sheet in book.worksheets:
                    reason = sheet_skip_reason(sheet, config)
                    sheets.append({
                        "name": sheet.title, "state": sheet.sheet_state,
                        "selected": reason is None, "reason": reason,
                    })
                sheets.extend({
                    "name": sheet.title, "state": "chart", "selected": False,
                    "reason": "Chart-only sheets are unsupported.",
                } for sheet in book.chartsheets)
                records.append({"path": path.relative_to(source).as_posix(), "worksheets": sheets})
            finally:
                book.close()
        except Exception as exc:
            raise BatchError(f"{path.relative_to(source)}: {exc}") from exc
    return {"workbooks": records, "notices": notices}


def path_key(path: Path) -> tuple[str, ...]:
    return tuple(unicodedata.normalize("NFC", part).casefold() for part in path.parts)


def check_collisions(books: list[WorkbookPlan], config: Config):
    files: dict[tuple[str, ...], tuple[Path, str]] = {}
    directories: dict[tuple[str, ...], Path] = {}
    conflicts = []

    def reserve(path: Path, owner: str):
        key = path_key(path)
        if key in files:
            other_path, other_owner = files[key]
            conflicts.append(f"{path.as_posix()} ({owner}) conflicts with {other_path.as_posix()} ({other_owner})")
        elif key in directories:
            conflicts.append(f"{path.as_posix()} ({owner}) conflicts with a directory.")
        else:
            files[key] = (path, owner)
        for parent in path.parents:
            if not parent.parts:
                continue
            parent_key = path_key(parent)
            if parent_key in files:
                conflicts.append(f"Directory {parent.as_posix()} conflicts with an output file.")
            previous = directories.get(parent_key)
            if previous is not None and previous != parent:
                conflicts.append(f"Directories {previous.as_posix()} and {parent.as_posix()} conflict on Windows.")
            directories[parent_key] = parent

    reserve(Path(MANIFEST_NAME), "batch manifest")
    for book in books:
        if config.save_workbooks:
            reserve(workbook_output(book.relative, config), f"workbook {book.relative.as_posix()}")
        for sheet in book.sheets:
            if sheet.pdf_relative is not None:
                reserve(sheet.pdf_relative, f"{book.relative.as_posix()} / {sheet.name}")
    if conflicts:
        guidance = (
            "Check the cleaned worksheet names and PDF location tags for duplicates."
            if config.workbook_sheet_naming is not None
            else "Add {sheet} and/or {workbook} to pdf_filename.template, or correct duplicate source identifiers."
        )
        raise BatchError(
            f"Output filename collision(s); nothing was written. {guidance}\n  "
            + "\n  ".join(conflicts)
        )


def build_plan(source: Path, config: Config, output: Path | None = None) -> BatchPlan:
    files, notices = scan_input(source, output, config.file_selection)
    books, errors = [], []
    for path in files:
        try:
            book = plan_workbook(path, source, config)
            if book.sheets:
                books.append(book)
            else:
                notices.append(f"Skipped workbook {book.relative.as_posix()!r}: no eligible worksheets matched the selection or no applicable Excel-only updates.")
                notices.extend(f"{book.relative.as_posix()}: {notice}" for notice in book.notices)
        except Exception as exc:
            errors.append(f"{path.relative_to(source).as_posix()}: {exc}")
    if errors:
        raise BatchError("Preflight failed; nothing was written:\n  " + "\n  ".join(errors))
    check_collisions(books, config)
    if books and config.export_pdfs and config.font_check != "off":
        faces = {face for book in books for face in book.fonts}
        if faces:
            try:
                matches = inspect_fonts(faces)
            except FontCheckError as exc:
                if config.font_check == "strict":
                    raise BatchError(f"Font preflight failed; nothing was written: {exc}") from exc
                notices.append(f"Font check warning: {exc}")
            else:
                # Show bounded examples of the workbook declarations behind a
                # missing-font warning. A declaration may be outside the print
                # area; it is not proof the font appears in the exported PDF.
                examples: dict[FontFace, list[str]] = {}
                for book in books:
                    for face, locations in book.font_examples.items():
                        sample = examples.setdefault(face, [])
                        sample.extend(f"{book.relative.as_posix()} / {loc}"
                                      for loc in locations[:MAX_FONT_EXAMPLES - len(sample)])
                messages, failures = [], []
                for match in matches:
                    message = match.describe()
                    if not match.ok:
                        found = examples.get(match.requested, [])
                        if found:
                            message += "; declared at (examples): " + " | ".join(found)
                        failures.append(message)
                    messages.append(message)
                if failures and config.font_check == "strict":
                    raise BatchError("Font preflight failed; nothing was written. Install/mount the requested fonts "
                                     "or set font_check to warn to allow substitutions:\n  "
                                     + "\n  ".join(failures))
                notices.extend(messages)
    return BatchPlan(books, notices)


def counts(plan: BatchPlan) -> tuple[int, int, int]:
    return (
        len(plan.books),
        sum(sheet.pdf_relative is not None for book in plan.books for sheet in book.sheets),
        sum(len(sheet.edits) for book in plan.books for sheet in book.sheets),
    )


def shortened(value: str, limit: int = 120) -> str:
    return repr(value if len(value) <= limit else value[:limit] + "…")


def show_plan(
    plan: BatchPlan, config: Config, source: Path, output: Path, dry_run: bool, redact_values: bool = False,
):
    n_books, n_sheets, n_edits = counts(plan)
    print(f"Input : {source}")
    print(f"Output: {output}")
    print(f"Plan  : {n_books} workbook(s), {n_sheets} PDF(s), {n_edits} cell update(s)")
    for notice in plan.notices:
        print(f"  NOTE: {notice}")
    for book in plan.books:
        print(f"  {book.relative.as_posix()}")
        for notice in book.notices:
            print(f"    NOTE: {notice}")
        if dry_run:
            copy_path = workbook_output(book.relative, config).as_posix() if config.save_workbooks else "no"
            print(f"    Modified Excel copy: {copy_path}")
            for sheet in book.sheets:
                target = sheet.pdf_relative.as_posix() if sheet.pdf_relative is not None else "(Excel updates only)"
                print(f"    [{sheet.name}] -> {target}")
                for edit in sheet.edits:
                    address = (
                        f"{edit.requested_address} -> {edit.address} (merged {edit.merged_range})"
                        if edit.requested_address is not None else edit.address
                    )
                    if edit.matched_address is not None:
                        address = f"find {edit.find_text!r} at {edit.matched_address} -> {address}"
                    mode = f" [{edit.operation}]"
                    if redact_values:
                        print(f"      {address}{mode}: (values hidden)")
                    else:
                        print(f"      {address}{mode}: {shortened(edit.before)} -> {shortened(edit.after)}")
    if dry_run:
        print("DRY RUN: No files or output folders were created. No source files were modified.")


def write_manifest(results: Path, plan: BatchPlan, config: Config):
    books, sheets, edits = counts(plan)
    manifest = {
        "manifest_version": 2,
        "created_utc": datetime.now(timezone.utc).isoformat(),
        "output_layout": config.output_layout,
        "counts": {
            "input_workbooks": books, "modified_workbooks": books if config.save_workbooks else 0,
            "pdfs": sheets, "cell_updates": edits,
        },
        "notices": plan.notices,
        "workbooks": [
            {
                "source": book.relative.as_posix(),
                "source_sha256": book.digest,
                "modified_workbook": workbook_output(book.relative, config).as_posix() if config.save_workbooks else None,
                "notices": book.notices,
                "worksheets": [
                    {
                        "sheet": sheet.name,
                        "updated_cells": [edit.address for edit in sheet.edits],
                        "cell_operations": [
                            {
                                "cell": edit.address,
                                "operation": edit.operation,
                                **({"find": edit.find_text, "matched_cell": edit.matched_address, "target": edit.search_target}
                                   if edit.matched_address is not None else {}),
                                **({"offset": {"rows": edit.search_offset[0], "columns": edit.search_offset[1]}}
                                   if edit.search_offset is not None else {}),
                            }
                            for edit in sheet.edits
                        ],
                        "merged_cell_redirects": [
                            {"requested": edit.requested_address, "updated": edit.address, "range": edit.merged_range}
                            for edit in sheet.edits if edit.requested_address is not None
                        ],
                        "pdf": sheet.pdf_relative.as_posix() if sheet.pdf_relative is not None else None,
                    } for sheet in book.sheets
                ],
            } for book in plan.books
        ],
    }
    (results / MANIFEST_NAME).write_text(
        json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )


def publish(results: Path, output: Path, staging: Path):
    # Refuse unexpected user files that appeared while conversion was running.
    if any(child != staging for child in output.iterdir()):
        raise BatchError("Output directory changed during the run. No results were published.")
    # LibreOffice opens only temporary workbook copies. Refuse to publish
    # lock sidecars (or links) and ensure newly created files are owner-writable.
    for item in results.rglob("*"):
        if item.is_symlink() or item.name.startswith((".~lock.", "~$")):
            raise BatchError(f"Unexpected lock file or link in staged output: {item.name}")
        if os.name == "posix":
            mode = stat.S_IMODE(item.stat().st_mode) | stat.S_IRUSR | stat.S_IWUSR
            if item.is_dir():
                mode |= stat.S_IXUSR
            item.chmod(mode)
    moved = []
    try:
        for child in sorted(results.iterdir()):
            dest = output / child.name
            if dest.exists() or dest.is_symlink():
                raise BatchError(f"Refusing to overwrite {dest}")
            child.rename(dest)
            moved.append((dest, child))
    except BaseException:
        for dest, original in reversed(moved):
            if dest.exists() and not original.exists():
                dest.rename(original)
        raise


def execute_batch(plan: BatchPlan, config: Config, output: Path, soffice: str | None = None):
    if not plan.books:
        return
    if config.export_pdfs and soffice is None:
        raise BatchError("A LibreOffice executable is required for PDF exports.")
    output.mkdir(parents=True, exist_ok=True)
    if any(output.iterdir()):
        raise BatchError("Output is no longer empty. Choose another output directory.")
    with tempfile.TemporaryDirectory(prefix=".excel-batch-", dir=output) as tmp:
        staging = Path(tmp)
        results = staging / "results"
        results.mkdir()
        # This isolated LO profile is never shared with the user's desktop Excel/Calc.
        profile = staging / "lo-profile"
        for index, book in enumerate(plan.books, 1):
            print(f"Processing {index}/{len(plan.books)}: {book.relative.as_posix()}", flush=True)
            if digest(book.source) != book.digest:
                raise BatchError(f"Source changed after planning: {book.relative.as_posix()}. Rerun the batch.")
            with tempfile.TemporaryDirectory(prefix="book-", dir=staging) as workspace:
                work = Path(workspace)
                modified = (
                    results / workbook_output(book.relative, config) if config.save_workbooks
                    else work / f"modified{book.source.suffix.lower()}"
                )
                modified.parent.mkdir(parents=True, exist_ok=True)
                if any(sheet.edits for sheet in book.sheets):
                    write_edited_workbook(book.source, modified, book.sheets)
                else:
                    # Conversion-only: preserve a requested workbook copy byte for byte.
                    shutil.copyfile(book.source, modified)
                if digest(book.source) != book.digest:
                    raise BatchError(f"Source changed while processing: {book.relative.as_posix()}. Rerun the batch.")
                pdf_sheets = [sheet for sheet in book.sheets if sheet.pdf_relative is not None]
                for start in range(0, len(pdf_sheets), PDF_BATCH_SIZE):
                    chunk = pdf_sheets[start:start + PDF_BATCH_SIZE]
                    with tempfile.TemporaryDirectory(prefix="pdf-", dir=work) as batch_workspace:
                        batch_path = Path(batch_workspace)
                        temporary_books = []
                        for offset, sheet in enumerate(chunk, start + 1):
                            temporary_book = batch_path / f"sheet-{offset:05}{book.source.suffix.lower()}"
                            write_pdf_workbook(modified, temporary_book, sheet.name)
                            temporary_books.append(temporary_book)
                        print(f"  Exporting {len(chunk)} worksheet(s)...", flush=True)
                        pdfs = convert_pdf(
                            soffice, temporary_books, batch_path / "rendered", profile, config.pdf_timeout,
                            config.pdf_export,
                        )
                        for sheet, pdf in zip(chunk, pdfs, strict=True):
                            target = results / sheet.pdf_relative
                            target.parent.mkdir(parents=True, exist_ok=True)
                            shutil.move(pdf, target)
                            print(f"  PDF: {sheet.pdf_relative.as_posix()}", flush=True)
        write_manifest(results, plan, config)
        publish(results, output, staging)
