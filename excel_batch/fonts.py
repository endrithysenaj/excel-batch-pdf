"""Conservative font preflight for the Linux/Fontconfig renderer.

The workbook keeps its original font declarations. This checks that Fontconfig
can resolve the Latin cell/rich-text/header/footer faces to the requested family
and basic bold/italic style, rather than silently substituting another family.
It is not a proof that every glyph or drawing will render identically.
"""
from __future__ import annotations

import re
import shutil
import subprocess
import unicodedata
from dataclasses import dataclass
from pathlib import Path

from lxml import etree as ET
from openpyxl.cell.cell import MergedCell
from openpyxl.cell.rich_text import CellRichText, TextBlock

DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
# Some families have an intrinsically italic design, even when the spreadsheet
# has not requested italic formatting. Keep this list narrow: the absence of
# an upright face on this machine alone is NOT evidence that a family has none.
# Microsoft documents Lucida Handwriting Italic (Lhandw.ttf) as its sole face:
# https://learn.microsoft.com/en-us/typography/font-list/lucida-handwriting
NATIVE_ITALIC_FAMILIES = frozenset({"lucida handwriting"})
MAX_FONT_EXAMPLES = 3


class FontCheckError(RuntimeError):
    pass


@dataclass(frozen=True, order=True)
class FontFace:
    family: str
    bold: bool = False
    italic: bool = False

    @property
    def label(self) -> str:
        style = " ".join(s for flag, s in [(self.bold, "bold"), (self.italic, "italic")] if flag) or "regular"
        return f"{self.family} ({style})"


@dataclass(frozen=True)
class FontMatch:
    requested: FontFace
    family: str
    style: str
    path: str
    problems: tuple[str, ...]
    notes: tuple[str, ...] = ()

    @property
    def ok(self) -> bool:
        return not self.problems

    def describe(self) -> str:
        status = "OK" if self.ok else "SUBSTITUTION / UNVERIFIED FACE"
        details = self.problems + self.notes
        reason = "; " + "; ".join(details) if details else ""
        return f"Font {status}: {self.requested.label} -> {self.family} / {self.style} ({self.path}){reason}"


def _theme_families(book) -> dict[str, str]:
    if not book.loaded_theme:
        return {}
    try:
        root = ET.fromstring(book.loaded_theme, parser=ET.XMLParser(resolve_entities=False, no_network=True))
    except (ET.XMLSyntaxError, TypeError):
        return {}
    ns = {"a": DRAWING_NS}
    result = {}
    for scheme in ("major", "minor"):
        latin = root.find(f".//a:fontScheme/a:{scheme}Font/a:latin", ns)
        if latin is not None and latin.get("typeface"):
            result[scheme] = latin.get("typeface")
    return result


def _face(font, theme: dict[str, str], base: FontFace | None = None) -> FontFace | None:
    scheme = getattr(font, "scheme", None)
    # InlineFont inherits descriptors from Font whose name may be an
    # openpyxl descriptor object rather than a populated string.
    family = next((candidate for candidate in (
        theme.get(scheme), getattr(font, "rFont", None), getattr(font, "name", None)
    ) if isinstance(candidate, str) and candidate.strip()), None)
    if not family and base is not None:
        family = base.family
    if not family:
        return None
    # Leading @ denotes a vertical Windows face rather than a different family.
    family = family.strip().lstrip("@").strip()
    if not family:
        return None
    bold = getattr(font, "b", None)
    italic = getattr(font, "i", None)
    return FontFace(
        family,
        bool(bold) if bold is not None else bool(base and base.bold),
        bool(italic) if italic is not None else bool(base and base.italic),
    )


def collect_fonts(
    book, selected, edits: dict, examples: dict[FontFace, list[str]] | None = None,
) -> tuple[FontFace, ...]:
    theme = _theme_families(book)
    requests: set[FontFace] = set()

    def record(face: FontFace | None, location: str) -> None:
        if face is None:
            return
        requests.add(face)
        if examples is not None:
            locations = examples.setdefault(face, [])
            if len(locations) < MAX_FONT_EXAMPLES and location not in locations:
                locations.append(location)

    for sheet in selected:
        edited = {edit.address: edit for edit in edits[sheet.title]}
        # Only materialized cells, including formerly empty edited targets.
        for cell in sheet._cells.values():
            if isinstance(cell, MergedCell) or (cell.value is None and cell.coordinate not in edited):
                continue
            location = f"{sheet.title!r}!{cell.coordinate}"
            base = _face(cell.font, theme)
            record(base, location)
            # Full replacement of rich text preserves its run formatting.
            if isinstance(cell.value, CellRichText):
                for part in cell.value:
                    if isinstance(part, TextBlock):
                        face = _face(part.font, theme, base)
                        record(face, location + " (rich text)")
        # Explicit row/column font styles can be inherited in Calc.
        for kind, dimensions in (("row", sheet.row_dimensions), ("column", sheet.column_dimensions)):
            for dimension in dimensions.values():
                if dimension.has_style:
                    record(_face(dimension.font, theme), f"{sheet.title!r} ({kind} {dimension.index} style)")
        for name in ("oddHeader", "evenHeader", "firstHeader", "oddFooter", "evenFooter", "firstFooter"):
            header = getattr(sheet, name, None)
            if header is None:
                continue
            for position in ("left", "center", "right"):
                part = getattr(header, position)
                if part.text and isinstance(part.font, str) and part.font:
                    family, _, style = part.font.partition(",")
                    if family and family != "-":
                        record(FontFace(family.strip(), "bold" in style.casefold(), "italic" in style.casefold() or "oblique" in style.casefold()),
                               f"{sheet.title!r} ({name} {position})")
    return tuple(sorted(requests))


def _fold(value: str) -> str:
    return unicodedata.normalize("NFC", value).strip().casefold()


def _number(value: str) -> float | None:
    match = re.match(r"^\s*(\d+(?:\.\d+)?)", value)
    return float(match.group(1)) if match else None


def resolve_font(face: FontFace, executable: str) -> FontMatch:
    # Escape Fontconfig pattern separators; shell=False also ensures family
    # names cannot become commands or extra arguments.
    family = re.sub(r"([\\,:=\-])", r"\\\1", face.family)
    pattern = f":family={family}:weight={'bold' if face.bold else 'regular'}:slant={'italic' if face.italic else 'roman'}"
    try:
        process = subprocess.run(
            [executable, "-f", "%{family}\t%{style}\t%{weight}\t%{slant}\t%{file}\n", pattern],
            capture_output=True, encoding="utf-8", errors="replace", check=False, timeout=15,
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise FontCheckError(f"Unable to inspect font {face.label}: {exc}") from exc
    if process.returncode or not process.stdout.strip():
        raise FontCheckError(f"Fontconfig could not resolve {face.label}: {process.stderr.strip()}")
    fields = process.stdout.splitlines()[0].split("\t")
    if len(fields) != 5 or not fields[0] or not fields[4]:
        raise FontCheckError(f"Unexpected Fontconfig response for {face.label}.")
    selected_family, style, weight_text, slant_text, path = fields
    problems, notes = [], []
    same_family = _fold(face.family) in {_fold(name) for name in selected_family.split(",")}
    if not same_family:
        problems.append("requested font family is not the resolved family")
    weight = _number(weight_text)
    slant = _number(slant_text)
    if weight is None or slant is None:
        problems.append("basic bold/italic face could not be verified")
    else:
        if (weight >= 180) != face.bold:
            problems.append("bold/regular face differs")
        if (slant != 0) != face.italic:
            if same_family and not face.italic and slant == 100 and _fold(face.family) in NATIVE_ITALIC_FAMILIES:
                notes.append("accepted the family's native italic design")
            else:
                problems.append("italic/upright face differs")
    return FontMatch(face, selected_family, style, path, tuple(problems), tuple(notes))


def inspect_fonts(faces) -> list[FontMatch]:
    executable = shutil.which("fc-match")
    if not executable:
        raise FontCheckError(
            "Fontconfig (fc-match) is not available. The Docker/Linux font check is unavailable "
            "on native Windows; use the desktop LibreOffice fonts or set font_check to warn/off."
        )
    # A read-only bind mount may have arrived after the image's font cache
    # was built. Refresh this directory into the current user's cache only.
    mounted = Path("/usr/local/share/fonts/excel-batch")
    cache = shutil.which("fc-cache")
    if cache and mounted.is_dir() and any(mounted.iterdir()):
        try:
            result = subprocess.run([cache, "-f", str(mounted)], capture_output=True,
                                    encoding="utf-8", errors="replace", timeout=120, check=False)
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise FontCheckError(f"Could not refresh the mounted fonts: {exc}") from exc
        if result.returncode:
            raise FontCheckError(f"Could not refresh the mounted fonts: {result.stderr.strip()}")
    return [resolve_font(face, executable) for face in sorted(set(faces))]
