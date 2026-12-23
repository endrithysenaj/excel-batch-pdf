"""Validated configuration and safe, portable matching/template helpers."""
from __future__ import annotations

import fnmatch
import json
import re
import string
import unicodedata
from dataclasses import dataclass
from pathlib import Path

from openpyxl.utils.cell import column_index_from_string

from .pdf import PdfExportOptions

CELL_RE = re.compile(r"\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})")
MAX_CELL_TEXT = 32767
FIELD_RE = re.compile(r"[A-Za-z_][A-Za-z_0-9]*")
CONTEXT_FIELDS = frozenset({"workbook", "sheet", "relative_dir"})
RESERVED_FIELDS = CONTEXT_FIELDS | {"value"}


class BatchError(ValueError):
    """A configuration, input, or safety violation."""


@dataclass(frozen=True)
class PatternSelection:
    include: tuple[str, ...] = ()
    exclude: tuple[str, ...] = ()
    case_sensitive: bool = False

    @property
    def active(self) -> bool:
        return bool(self.include or self.exclude)

    def matches(self, name: str) -> bool:
        def normalize(value: str) -> str:
            value = unicodedata.normalize("NFC", value)
            return value if self.case_sensitive else value.casefold()

        text = normalize(name)

        def any_match(patterns: tuple[str, ...]) -> bool:
            return any(fnmatch.fnmatchcase(text, normalize(pattern)) for pattern in patterns)

        return (not self.include or any_match(self.include)) and not any_match(self.exclude)


@dataclass(frozen=True)
class FileSelection:
    patterns: PatternSelection = PatternSelection()
    recursive: bool = True
    unsupported: str = "error"


@dataclass(frozen=True)
class Substitution:
    old: str
    new: str


@dataclass(frozen=True)
class CellUpdate:
    address: str | None = None
    append: str | None = None
    replace: str | None = None
    find: str | None = None
    match: str = "exact"
    target: str = "same"
    prepend: str | None = None
    substitute: Substitution | None = None
    sheets: PatternSelection = PatternSelection()
    required: bool = True
    occurrence: str = "one"
    offset: tuple[int, int] | None = None
    expand_variables: bool = False


@dataclass(frozen=True)
class WorkbookSheetNaming:
    insert_after: str | tuple[str, ...]
    sheet_separator: str
    tag_by_keyword: tuple[tuple[str, str], ...]


@dataclass(frozen=True)
class NamingCell:
    address: str
    sheet: str | None = None


@dataclass(frozen=True)
class Config:
    # The first fields preserve the public/module API used by earlier versions.
    updates: tuple[CellUpdate, ...]
    name_address: str
    name_template: str
    name_sheet: str | None = None
    include_hidden: bool = False
    save_workbooks: bool = True
    use_cached_formula_names: bool = False
    pdf_timeout: int = 180
    included_sheet_markers: tuple[str, ...] = ()
    workbook_sheet_naming: WorkbookSheetNaming | None = None
    resolve_merged_cells: bool = False
    font_check: str = "warn"
    pdf_export: PdfExportOptions | None = None
    export_pdfs: bool = True
    output_layout: str = "mirror"
    file_selection: FileSelection = FileSelection()
    sheet_selection: PatternSelection = PatternSelection()
    variables: tuple[tuple[str, str], ...] = ()
    name_mode: str = "cell"
    name_fields: tuple[tuple[str, NamingCell], ...] = ()


def normalize_cell(value) -> str:
    if not isinstance(value, str):
        raise BatchError("Cell addresses must be strings, such as B2.")
    match = CELL_RE.fullmatch(value.strip().upper())
    if not match:
        raise BatchError(f"Invalid cell address {value!r}; specify one cell, not a range.")
    column, row = match.groups()
    if column_index_from_string(column) > 16384 or int(row) > 1048576:
        raise BatchError(f"Cell {value!r} is outside the Excel worksheet.")
    return f"{column}{int(row)}"


def normalize_search_text(value: str) -> str:
    # Match labels regardless of case, extra spaces/newlines, NBSP, or
    # spacing around a colon. Never normalize the actual replacement text.
    normalized = " ".join(unicodedata.normalize("NFC", value).split()).casefold()
    return re.sub(r"\s*:\s*", ":", normalized)


def check_xml_text(value: str, label: str):
    if any(
        not (c in (9, 10, 13) or 0x20 <= c <= 0xD7FF or 0xE000 <= c <= 0xFFFD or 0x10000 <= c <= 0x10FFFF)
        for c in map(ord, value)
    ):
        raise BatchError(f"{label} contains a character that Excel XML cannot store.")
    # Excel's maximum string length is 32,767 characters; count UTF-16
    # code units conservatively for characters outside the BMP.
    if len(value.encode("utf-16-le")) // 2 > MAX_CELL_TEXT:
        raise BatchError(f"{label} would exceed Excel's 32,767-character cell limit.")


def check_keys(obj, allowed: set[str], label: str):
    if not isinstance(obj, dict):
        raise BatchError(f"{label} must be a JSON object.")
    unknown = set(obj) - allowed
    if unknown:
        raise BatchError(f"Unknown {label} setting(s): {', '.join(sorted(unknown))}")


def get_bool(obj: dict, key: str, default: bool) -> bool:
    value = obj.get(key, default)
    if not isinstance(value, bool):
        raise BatchError(f"{key} must be true or false.")
    return value


def load_workbook_sheet_naming(pdf: dict) -> WorkbookSheetNaming:
    check_keys(pdf, {"mode", "insert_after", "sheet_separator", "tag_by_keyword"}, "pdf_filename")
    raw_markers = pdf.get("insert_after", "(%)_")
    markers = [raw_markers] if isinstance(raw_markers, str) else raw_markers
    if not isinstance(markers, list) or not markers or any(
        not isinstance(marker, str) or not marker.strip() for marker in markers
    ):
        raise BatchError("pdf_filename.insert_after must be a non-empty literal marker or a non-empty list of markers.")
    if len(set(markers)) != len(markers):
        raise BatchError("pdf_filename.insert_after contains duplicate markers.")
    separator = pdf.get("sheet_separator", " _")
    if not isinstance(separator, str):
        raise BatchError("pdf_filename.sheet_separator must be a string.")
    raw_tags = pdf.get("tag_by_keyword", {})
    if not isinstance(raw_tags, dict):
        raise BatchError("pdf_filename.tag_by_keyword must be a JSON object mapping keywords to tags.")
    tags = []
    seen = set()
    for keyword, tag in raw_tags.items():
        if not isinstance(keyword, str) or not keyword.strip():
            raise BatchError("Every PDF tag keyword must be a non-empty string.")
        normalized = unicodedata.normalize("NFC", keyword.strip()).casefold()
        if normalized in seen:
            raise BatchError(f"Duplicate case-insensitive PDF tag keyword: {keyword!r}.")
        seen.add(normalized)
        if not isinstance(tag, str) or not tag.strip() or "(" in tag or ")" in tag:
            raise BatchError(f"PDF tag for {keyword!r} must be non-empty text without parentheses.")
        tags.append((normalized, tag.strip()))
    return WorkbookSheetNaming(tuple(markers), separator, tuple(tags))


def template_fields(
    template: str, allowed: set[str] | frozenset[str], label: str,
    *, allow_empty: bool = False,
) -> set[str]:
    """Allow only simple named fields; never evaluate attributes, indexes or code."""
    if not isinstance(template, str) or (not allow_empty and not template.strip()):
        raise BatchError(f"{label} must be a {'string' if allow_empty else 'non-empty string'}.")
    found = set()
    try:
        for _, name, spec, conversion in string.Formatter().parse(template):
            if name is not None:
                if name not in allowed or spec or conversion:
                    raise BatchError(
                        f"{label}: invalid field {name!r}; allowed fields: "
                        f"{', '.join(sorted(allowed))}. Formatting options and expressions are not supported."
                    )
                found.add(name)
    except BatchError:
        raise
    except ValueError as exc:
        raise BatchError(f"{label}: invalid template: {exc}") from exc
    return found


def render_template(template: str, values: dict[str, str], label: str) -> str:
    template_fields(template, set(values), label, allow_empty=True)
    return template.format_map(values)


def verify_template(template: str, extra_fields: set[str] | None = None):
    """Legacy cell-based filename templates must include the identifier."""
    fields = template_fields(template, RESERVED_FIELDS | (extra_fields or set()), "pdf_filename.template")
    if "value" not in fields:
        raise BatchError("PDF filename template must contain {value} (the configured cell value).")


def parse_patterns(raw: dict, label: str) -> PatternSelection:
    check_keys(raw, {"include", "exclude", "case_sensitive"}, label)
    items = {}
    for key in ("include", "exclude"):
        values = raw.get(key, [])
        if not isinstance(values, list) or any(not isinstance(v, str) or not v.strip() for v in values):
            raise BatchError(f"{label}.{key} must be a list of non-empty glob patterns.")
        items[key] = tuple(values)
    return PatternSelection(items["include"], items["exclude"], get_bool(raw, "case_sensitive", False))


def parse_file_selection(raw: dict) -> FileSelection:
    check_keys(raw, {"include", "exclude", "case_sensitive", "recursive", "unsupported"}, "file_selection")
    patterns = parse_patterns(
        {key: val for key, val in raw.items() if key in {"include", "exclude", "case_sensitive"}},
        "file_selection",
    )
    unsupported = raw.get("unsupported", "error")
    if unsupported not in ("error", "skip"):
        raise BatchError("file_selection.unsupported must be error or skip.")
    return FileSelection(patterns, get_bool(raw, "recursive", True), unsupported)


def parse_variables(raw: dict, overrides: dict[str, str] | None) -> tuple[tuple[str, str], ...]:
    if not isinstance(raw, dict):
        raise BatchError("variables must be a JSON object mapping names to strings.")
    values = {**raw, **(overrides or {})}
    for name, value in values.items():
        if not isinstance(name, str) or not FIELD_RE.fullmatch(name) or name in RESERVED_FIELDS:
            raise BatchError(f"Invalid or reserved variable name: {name!r}.")
        if not isinstance(value, str):
            raise BatchError(f"Variable {name!r} must be a string.")
        check_xml_text(value, f"Variable {name!r}")
    return tuple(sorted(values.items()))


def parse_update(entry: dict, variable_names: set[str]) -> CellUpdate:
    check_keys(entry, {
        "cell", "find", "match", "target", "offset", "occurrence", "required",
        "append", "replace", "prepend", "substitute", "sheets", "expand_variables",
    }, "cell_updates entry")
    if ("cell" in entry) == ("find" in entry):
        raise BatchError("Each cell_updates entry must specify exactly one locator: cell or find.")
    address, find, match, target, occurrence, offset = None, None, "exact", "same", "one", None
    if "cell" in entry:
        address = normalize_cell(entry["cell"])
        if {"match", "target", "offset", "occurrence"} & entry.keys():
            raise BatchError(f"Cell {address}: match, target, offset and occurrence apply only to find rules.")
        label = f"cell {address}"
    else:
        find = entry["find"]
        if not isinstance(find, str) or not normalize_search_text(find):
            raise BatchError("cell_updates.find must be a non-empty search string.")
        label = f"search {find!r}"
        match = entry.get("match", "exact")
        if match not in ("exact", "starts_with", "contains"):
            raise BatchError(f"{label}: match must be exact, starts_with, or contains.")
        occurrence = entry.get("occurrence", "one")
        if occurrence not in ("one", "all"):
            raise BatchError(f"{label}: occurrence must be one or all.")
        if "offset" in entry:
            if "target" in entry:
                raise BatchError(f"{label}: specify target or offset, not both.")
            raw_offset = entry["offset"]
            check_keys(raw_offset, {"rows", "columns"}, f"{label}.offset")
            rows, columns = raw_offset.get("rows", 0), raw_offset.get("columns", 0)
            if (
                type(rows) is not int or type(columns) is not int
                or not -1048575 <= rows <= 1048575 or not -16383 <= columns <= 16383
            ):
                raise BatchError(f"{label}: offset rows/columns must be signed integers within Excel's grid.")
            offset = (rows, columns)
            target = "offset"
        else:
            target = entry.get("target", "same")
            if target not in ("same", "right", "left", "above", "below"):
                raise BatchError(f"{label}: target must be same, right, left, above, or below.")
    operations = {"append", "replace", "prepend", "substitute"} & entry.keys()
    if len(operations) != 1:
        raise BatchError(f"{label} must specify exactly one of append, replace, prepend, or substitute.")
    operation = next(iter(operations))
    expand = get_bool(entry, "expand_variables", False)
    action = entry[operation]
    if operation == "substitute":
        check_keys(action, {"old", "new"}, f"{label}.substitute")
        old, new = action.get("old"), action.get("new")
        if not isinstance(old, str) or not old or not isinstance(new, str):
            raise BatchError(f"{label}.substitute needs a non-empty old string and a new string (which may be empty).")
        check_xml_text(old, f"{label}.substitute.old")
        check_xml_text(new, f"{label}.substitute.new")
        if expand:
            template_fields(new, RESERVED_FIELDS | variable_names, f"{label}.substitute.new", allow_empty=True)
        action = Substitution(old, new)
    else:
        if not isinstance(action, str) or (operation != "replace" and not action):
            raise BatchError(f"{label}.{operation} must be a {'string' if operation == 'replace' else 'non-empty string'}.")
        check_xml_text(action, f"{label}.{operation}")
        if expand:
            template_fields(action, RESERVED_FIELDS | variable_names, f"{label}.{operation}", allow_empty=True)
    return CellUpdate(
        address=address, find=find, match=match, target=target, occurrence=occurrence, offset=offset,
        sheets=parse_patterns(entry.get("sheets", {}), f"{label}.sheets"),
        required=get_bool(entry, "required", True), expand_variables=expand, **{operation: action},
    )


def parse_naming_cell(raw, label: str) -> NamingCell:
    if isinstance(raw, str):
        return NamingCell(normalize_cell(raw))
    check_keys(raw, {"cell", "sheet"}, label)
    address = normalize_cell(raw.get("cell"))
    sheet = raw.get("sheet")
    if sheet is not None and (not isinstance(sheet, str) or not sheet.strip()):
        raise BatchError(f"{label}.sheet must be null or a non-empty worksheet name.")
    return NamingCell(address, sheet)


def unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise BatchError(f"Duplicate JSON key: {key!r}.")
        result[key] = value
    return result


def load_config(path: Path, overrides: dict[str, str] | None = None) -> Config:
    try:
        raw = json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=unique_object)
    except (OSError, ValueError) as exc:
        raise BatchError(f"Cannot read config {path}: {exc}") from exc
    return parse_config(raw, overrides)


def parse_config(raw: dict, overrides: dict[str, str] | None = None) -> Config:
    if isinstance(raw, dict) and "excluded_sheets" in raw:
        raise BatchError("excluded_sheets was removed; use sheet_selection.exclude or included_sheet_markers instead.")
    check_keys(raw, {
        "$schema", "cell_updates", "pdf_filename", "include_hidden_sheets",
        "save_modified_workbooks", "export_pdfs", "use_cached_formula_names",
        "pdf_timeout_seconds", "included_sheet_markers", "resolve_merged_cells",
        "font_check", "pdf_export", "sheet_selection", "file_selection", "variables",
        "output_layout",
    }, "config")
    if "$schema" in raw and (not isinstance(raw["$schema"], str) or not raw["$schema"].strip()):
        raise BatchError("$schema must be a non-empty string.")
    export_pdfs = get_bool(raw, "export_pdfs", True)
    save_workbooks = get_bool(raw, "save_modified_workbooks", True)
    if not export_pdfs and not save_workbooks:
        raise BatchError("Enable at least one output: export_pdfs or save_modified_workbooks.")
    variables = parse_variables(raw.get("variables", {}), overrides)
    variable_names = {name for name, _ in variables}
    raw_updates = raw.get("cell_updates", [])
    if not isinstance(raw_updates, list):
        raise BatchError("cell_updates must be a list (empty is allowed for conversion-only jobs).")
    if not export_pdfs and not raw_updates:
        raise BatchError("Excel-only jobs need at least one cell update.")
    updates = []
    seen = set()
    for entry in raw_updates:
        update = parse_update(entry, variable_names)
        if update.address is not None:
            identity = (update.address, update.sheets)
            if identity in seen:
                raise BatchError(f"Duplicate cell update for {update.address} with the same worksheet filter.")
            seen.add(identity)
        updates.append(update)

    pdf = raw.get("pdf_filename", {"mode": "template", "template": "{workbook}_{sheet}.pdf"})
    if not isinstance(pdf, dict):
        raise BatchError("pdf_filename must be a JSON object.")
    mode = pdf.get("mode", "cell" if "cell" in pdf else "template")
    sheet_naming = None
    name_address, template, name_sheet = "", "", None
    name_fields = []
    if mode == "cell":
        check_keys(pdf, {"mode", "cell", "template", "sheet"}, "pdf_filename")
        named = parse_naming_cell({key: pdf[key] for key in ("cell", "sheet") if key in pdf}, "pdf_filename")
        name_address, name_sheet = named.address, named.sheet
        template = pdf.get("template")
        verify_template(template, variable_names)
    elif mode == "workbook_sheet":
        sheet_naming = load_workbook_sheet_naming(pdf)
    elif mode == "template":
        check_keys(pdf, {"mode", "template", "fields"}, "pdf_filename")
        raw_fields = pdf.get("fields", {})
        if not isinstance(raw_fields, dict):
            raise BatchError("pdf_filename.fields must map field names to cell addresses or cell/sheet objects.")
        for name, cell in raw_fields.items():
            if not FIELD_RE.fullmatch(name) or name in RESERVED_FIELDS or name in variable_names:
                raise BatchError(f"Invalid, duplicate, or reserved filename field: {name!r}.")
            name_fields.append((name, parse_naming_cell(cell, f"pdf_filename.fields.{name}")))
        template = pdf.get("template", "{workbook}_{sheet}.pdf")
        used = template_fields(template, CONTEXT_FIELDS | variable_names | set(raw_fields), "pdf_filename.template")
        # Catch unused field declarations, which often indicate misspelled placeholders.
        unused = set(raw_fields) - used
        if unused:
            raise BatchError("Unused filename field(s): " + ", ".join(sorted(unused)))
    else:
        raise BatchError("pdf_filename.mode must be cell, template, or workbook_sheet.")

    timeout = raw.get("pdf_timeout_seconds", 180)
    if type(timeout) is not int or not 1 <= timeout <= 3600:
        raise BatchError("pdf_timeout_seconds must be an integer between 1 and 3600.")
    font_check = raw.get("font_check", "warn")
    if font_check not in ("off", "warn", "strict"):
        raise BatchError("font_check must be off, warn, or strict.")
    pdf_export = None
    if "pdf_export" in raw:
        options = raw["pdf_export"]
        check_keys(options, {"lossless_images", "embed_standard_fonts", "export_form_fields"}, "pdf_export")
        pdf_export = PdfExportOptions(
            get_bool(options, "lossless_images", True),
            get_bool(options, "embed_standard_fonts", True),
            get_bool(options, "export_form_fields", False),
        )
    markers = raw.get("included_sheet_markers", [])
    if not isinstance(markers, list) or ("included_sheet_markers" in raw and not markers) or any(
        not isinstance(marker, str) or not marker.strip() for marker in markers
    ):
        raise BatchError("included_sheet_markers must be a non-empty list of non-empty literal markers, or be omitted.")
    included_markers = tuple(marker.strip() for marker in markers)
    if len({unicodedata.normalize("NFC", marker).casefold() for marker in included_markers}) != len(included_markers):
        raise BatchError("included_sheet_markers contains duplicate case-insensitive markers.")
    layout = raw.get("output_layout", "mirror")
    if layout not in ("mirror", "flat", "by_workbook"):
        raise BatchError("output_layout must be mirror, flat, or by_workbook.")
    return Config(
        tuple(updates), name_address, template, name_sheet,
        get_bool(raw, "include_hidden_sheets", False), save_workbooks,
        get_bool(raw, "use_cached_formula_names", False), timeout,
        included_sheet_markers=included_markers, workbook_sheet_naming=sheet_naming,
        resolve_merged_cells=get_bool(raw, "resolve_merged_cells", False),
        font_check=font_check, pdf_export=pdf_export, export_pdfs=export_pdfs,
        output_layout=layout, file_selection=parse_file_selection(raw.get("file_selection", {})),
        sheet_selection=parse_patterns(raw.get("sheet_selection", {}), "sheet_selection"),
        variables=variables, name_mode=mode, name_fields=tuple(name_fields),
    )


DEFAULT_CONFIG = {
    "$schema": "./schema/config.schema.json",
    "cell_updates": [],
    "export_pdfs": True,
    "save_modified_workbooks": False,
    "pdf_filename": {"mode": "template", "template": "{workbook}_{sheet}.pdf"},
    "include_hidden_sheets": False,
    "output_layout": "mirror",
    "font_check": "warn",
}
