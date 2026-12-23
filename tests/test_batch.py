from __future__ import annotations

import contextlib
import io
import json
import os
import shutil
import subprocess
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font
from pypdf import PdfReader, PdfWriter
from pypdf.generic import ArrayObject, DictionaryObject, NameObject

from examples.generate_demo import generate_reports

from excel_batch.__main__ import main
from excel_batch.core import (
    BatchError, CellUpdate, Config, build_plan, check_collisions, counts, digest,
    execute_batch, load_config, normalize_cell, safe_pdf_filename, validate_paths,
    workbook_sheet_pdf_filename,
)
from excel_batch.ooxml import (
    q, parse_xml, xml_bytes, write_edited_workbook, write_package, write_pdf_workbook,
)
from excel_batch.pdf import ConversionError, PdfExportOptions, find_soffice, pdf_filter, validate_pdf
from excel_batch.fonts import FontFace, FontMatch, collect_fonts, inspect_fonts, resolve_font

PROJECT = Path(__file__).resolve().parents[1]
CONFIG = load_config(PROJECT / "tests" / "fixtures" / "legacy-cell.json")
TAGGED_CONFIG = load_config(PROJECT / "tests" / "fixtures" / "tagged-marker.json")
DATE_CONFIG = load_config(PROJECT / "tests" / "fixtures" / "tagged-dates.json")
VALID_DATE_TEXT = "VALID DATE : JANUARY  01, 2030  TO DECEMBER 31, 2030"
DATE_TEXT = "2030-JAN-01"
OLD_VALID_DATE = "VALID DATE : JANUARY 01, 2029 TO DECEMBER 31, 2029"
TAGGED_STEM = "A101_Export Project Summary (%)_Sample Project_2030"
TAGGED_EXPECTED = {
    "Client Alpha (East)": "A101_Export Project Summary (%)_Client Alpha _Sample Project_2030 (Site-East).pdf",
    "Client Beta  (West)": "A101_Export Project Summary (%)_Client Beta _Sample Project_2030 (Site-West).pdf",
    "Sample (East Partner)": "A101_Export Project Summary (%)_Sample _Sample Project_2030 (Site-East).pdf",
}
UNMATCHED_TITLES = ("Change Log", "Lookup Lists", "Client Gamma", "Brand East Partner")
NO_PERCENT_STEM = "B202_Export Project Summary_Demo Project_2030"
NO_PERCENT_PDF = "B202_Export Project Summary_Client Gamma _Demo Project_2030.pdf"
NO_PERCENT_PARTNER_PDF = "B202_Export Project Summary_Client Gamma _Demo Project_2030 (Site-East).pdf"
SECOND_STEM = "C303_Export Project Summary (%)_Example Project_2030"
SECOND_PDF = "C303_Export Project Summary (%)_Client Delta _Example Project_2030 (Site-East).pdf"


class BatchTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.source = self.root / "input"
        self.source.mkdir()
        self.output = self.root / "output"

    def tearDown(self):
        self.tmp.cleanup()

    def make_book(self, relative="a/b/sheet.xlsx", sheet_count=1, ids=None) -> Path:
        path = self.source / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        book = Workbook()
        for i in range(sheet_count):
            sheet = book.active if i == 0 else book.create_sheet()
            sheet.title = f"Sheet {i + 1}"
            sheet["B1"] = ids[i] if ids else f"ID-{i+1:03}"
            sheet["B2"] = "Existing"
            sheet["B4"] = "Another value"
            sheet["C6"] = "Keep me"
            sheet.print_area = "A1:C6"
        book.save(path)
        return path

    def test_config_and_filename_safety(self):
        self.assertEqual(normalize_cell(" $b$2 "), "B2")
        for invalid in ["B0", "XFE1", "A1048577", "A1:B2", "Sheet1!B2", ""]:
            with self.subTest(invalid=invalid):
                with self.assertRaises(BatchError):
                    normalize_cell(invalid)
        self.assertEqual(safe_pdf_filename("Report_{value}.pdf", "../R:123/45?*", "s", "b"), "Report_.._R_123_45__.pdf")
        self.assertEqual(safe_pdf_filename("{value}", "CON", "s", "b"), "_CON.pdf")
        self.assertEqual(safe_pdf_filename("{workbook}_{value}_{sheet}", "A001", "Two", "File"), "File_A001_Two.pdf")
        with self.assertRaises(BatchError):
            safe_pdf_filename("{value}", "  ", "s", "b")

    def test_font_check_warns_or_blocks_substitution(self):
        path = self.make_book()
        book = load_workbook(path)
        book.active["A1"] = "< / > / ="
        book.active["A1"].font = Font(name="Requested Test Font", bold=True)
        for coordinate in ("A2", "A3", "A4", "A5"):
            book.active[coordinate] = "Another example"
            book.active[coordinate].font = Font(name="Requested Test Font", bold=True)
        book.save(path)
        book.close()
        def fake_matches(faces):
            matches = []
            for face in faces:
                mismatch = face.family == "Requested Test Font"
                matches.append(FontMatch(face, "Fallback Font" if mismatch else face.family,
                    "Bold" if face.bold else "Regular", "/tmp/test-font.ttf",
                    ("requested font family is not the resolved family",) if mismatch else ()))
            return matches
        with patch("excel_batch.core.inspect_fonts", side_effect=fake_matches):
            plan = build_plan(self.source, replace(CONFIG, font_check="warn"))
            self.assertIn(FontFace("Requested Test Font", True, False), plan.books[0].fonts)
            notice = next(n for n in plan.notices if "Requested Test Font (bold) -> Fallback Font" in n)
            self.assertIn("a/b/sheet.xlsx / 'Sheet 1'!A1", notice)
            self.assertEqual(notice.count("a/b/sheet.xlsx / 'Sheet 1'!"), 3)
            with self.assertRaisesRegex(BatchError, "Font preflight failed") as error:
                build_plan(self.source, replace(CONFIG, font_check="strict"))
            self.assertIn("a/b/sheet.xlsx / 'Sheet 1'!A1", str(error.exception))
            self.assertIn("font_check to warn", str(error.exception))
        self.assertFalse(self.output.exists())

    def test_native_lucida_handwriting_italic_is_not_a_substitution(self):
        face = FontFace("Lucida Handwriting")
        def match(request, family, weight=80, slant=100):
            response = subprocess.CompletedProcess(
                [], 0, f"{family}\tItalic,kursiv\t{weight}\t{slant}\t/tmp/LHANDW.TTF\n", "",
            )
            with patch("excel_batch.fonts.subprocess.run", return_value=response):
                return resolve_font(request, "fc-match")
        result = match(face, "Lucida Handwriting")
        self.assertTrue(result.ok)
        self.assertIn("native italic design", result.describe())
        self.assertTrue(match(FontFace("lucida handwriting", italic=True), "Lucida Handwriting").ok)
        self.assertFalse(match(face, "Substitute Font").ok)
        self.assertFalse(match(FontFace("Lucida Handwriting", bold=True), "Lucida Handwriting").ok)
        # An arbitrary family may be only partially installed. Do not
        # excuse its missing upright (or explicitly requested italic) face.
        self.assertFalse(match(FontFace("Other Font"), "Other Font").ok)
        self.assertFalse(match(FontFace("Other Font", italic=True), "Other Font", slant=0).ok)

    def test_font_examples_identify_rich_text_dimension_and_header_sources(self):
        book = Workbook()
        try:
            sheet = book.active
            sheet.title = "Selected (West)"
            sheet["A1"] = CellRichText(["Normal", TextBlock(InlineFont(rFont="Run Font"), "Rich")])
            sheet.row_dimensions[3].font = Font(name="Row Font")
            sheet.column_dimensions["D"].font = Font(name="Column Font")
            sheet.oddHeader.left.text = "A header"
            sheet.oddHeader.left.font = "Header Font,Bold"
            other = book.create_sheet("Not selected")
            other["A1"] = "Excluded"
            other["A1"].font = Font(name="Excluded Font")
            examples = {}
            faces = collect_fonts(book, [sheet], {sheet.title: ()}, examples)
            self.assertEqual(examples[FontFace("Run Font")], ["'Selected (West)'!A1 (rich text)"])
            self.assertEqual(examples[FontFace("Row Font")], ["'Selected (West)' (row 3 style)"])
            self.assertEqual(examples[FontFace("Column Font")], ["'Selected (West)' (column D style)"])
            self.assertEqual(examples[FontFace("Header Font", bold=True)], ["'Selected (West)' (oddHeader left)"])
            self.assertNotIn(FontFace("Excluded Font"), faces)
        finally:
            book.close()

    def test_fontconfig_detects_a_missing_family(self):
        if not shutil.which("fc-match"):
            self.skipTest("Fontconfig is not available")
        requested = FontFace("Excel Batch Nonexistent Test Family 94817", True, True)
        result = inspect_fonts([requested])[0]
        self.assertFalse(result.ok)
        self.assertIn("requested font family is not the resolved family", result.problems)

    def test_pdf_fidelity_filter_and_read_only_validation(self):
        options = PdfExportOptions()
        self.assertEqual(pdf_filter(None), "pdf:calc_pdf_Export")
        properties = json.loads(pdf_filter(options).split(":", 2)[2])
        self.assertEqual({key: value["value"] for key, value in properties.items()}, {
            "UseLosslessCompression": "true", "ReduceImageResolution": "false",
            "EmbedStandardFonts": "true", "ExportFormFields": "false", "SinglePageSheets": "false",
        })
        self.assertNotIn("PageRange", properties)
        path = self.root / "static.pdf"
        writer = PdfWriter()
        writer.add_blank_page(width=612, height=792)
        writer.write(path)
        original = digest(path)
        validate_pdf(path, options)
        self.assertEqual(digest(path), original)
        with patch("excel_batch.pdf.shutil.which", return_value="/usr/bin/qpdf"), \
             patch("excel_batch.pdf.subprocess.run", return_value=subprocess.CompletedProcess([], 3, "", "warning: test")) as checker:
            with self.assertRaisesRegex(ConversionError, "PDF integrity check reported errors or warnings"):
                validate_pdf(path, options)
            self.assertEqual(checker.call_args.args[0], ["/usr/bin/qpdf", "--check", str(path.resolve())])
        self.assertEqual(digest(path), original)
        # A static-report export must not publish an interactive form.
        forms_pdf = self.root / "form.pdf"
        writer = PdfWriter()
        writer.add_blank_page(width=612, height=792)
        writer._root_object[NameObject("/AcroForm")] = writer._add_object(DictionaryObject({
            NameObject("/Fields"): ArrayObject([DictionaryObject()]),
        }))
        writer.write(forms_pdf)
        with self.assertRaisesRegex(ConversionError, "interactive form fields"):
            validate_pdf(forms_pdf, options)

    def test_output_permissions_and_lock_sidecars(self):
        if os.name != "posix" or os.getuid() == 0:
            self.skipTest("Requires a non-root POSIX user")
        self.output.mkdir(mode=0o555)
        try:
            with self.assertRaisesRegex(BatchError, "not writable by the batch user"):
                validate_paths(self.source, self.output)
        finally:
            self.output.chmod(0o755)
        from excel_batch.core import publish
        staging = self.output / ".staging"
        results = staging / "results"
        results.mkdir(parents=True)
        lock = results / ".~lock.test.xlsx#"
        lock.write_text("test lock")
        with self.assertRaisesRegex(BatchError, "Unexpected lock file"):
            publish(results, self.output, staging)
        lock.unlink()
        file = results / "test.pdf"
        file.write_text("test bytes")
        file.chmod(0o444)
        publish(results, self.output, staging)
        self.assertEqual((self.output / "test.pdf").stat().st_uid, os.getuid())
        self.assertTrue(os.access(self.output / "test.pdf", os.W_OK))

    def test_pdf_isolation_preserves_style_theme_glyphs_and_print_settings(self):
        path = self.make_book(sheet_count=2)
        book = load_workbook(path)
        sheet = book.worksheets[0]
        sheet["A1"] = "< / > / ="
        sheet["A1"].font = Font(name="Arial Narrow", bold=True, size=11)
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
        sheet.page_setup.scale = 85
        sheet.page_margins.left = 0.25
        sheet.page_margins.right = 0.35
        sheet.print_area = "A1:C6"
        sheet.print_title_rows = "1:2"
        sheet.column_dimensions["A"].width = 24
        sheet.row_dimensions[1].height = 22
        sheet.oddHeader.center.text = "Reference header"
        sheet.oddHeader.center.font = "Arial Narrow,Bold"
        book.save(path)
        book.close()
        plan = build_plan(self.source, replace(CONFIG, font_check="off"))
        edited = self.root / "edited.xlsx"
        masked = self.root / "masked.xlsx"
        write_edited_workbook(path, edited, plan.books[0].sheets)
        write_pdf_workbook(edited, masked, "Sheet 1")
        member = "xl/worksheets/sheet1.xml"
        with ZipFile(path) as old, ZipFile(edited) as new, ZipFile(masked) as pdf_copy:
            for part in ("xl/styles.xml", "xl/theme/theme1.xml"):
                self.assertEqual(old.read(part), new.read(part), part)
                self.assertEqual(new.read(part), pdf_copy.read(part), part)
            self.assertEqual(new.read(member), pdf_copy.read(member))
            original_sheet = parse_xml(old.read(member))
            edited_sheet = parse_xml(new.read(member))
            for tag in ("cols", "pageSetup", "pageMargins", "headerFooter", "sheetFormatPr"):
                self.assertEqual(ET.tostring(original_sheet.find(q(tag)), method="c14n", exclusive=True),
                                 ET.tostring(edited_sheet.find(q(tag)), method="c14n", exclusive=True), tag)
            first = original_sheet.find(f".//{q('c')}[@r='A1']")
            second = edited_sheet.find(f".//{q('c')}[@r='A1']")
            self.assertEqual(ET.tostring(first, method="c14n", exclusive=True),
                             ET.tostring(second, method="c14n", exclusive=True))
        masked_workbook = load_workbook(masked)
        self.assertEqual(masked_workbook["Sheet 1"]["A1"].value, "< / > / =")
        self.assertEqual(str(masked_workbook["Sheet 1"].print_area), "'Sheet 1'!$A$1:$C$6")
        self.assertIn("$1:$2", str(masked_workbook["Sheet 1"].print_title_rows))
        masked_workbook.close()

    def test_replacement_keeps_date_rich_text_run_fonts(self):
        path = self.make_book()
        book = load_workbook(path, rich_text=True)
        sheet = book.active
        sheet["B2"] = CellRichText(
            TextBlock(InlineFont(rFont="Arial", b=True), "VALID DATE : "),
            TextBlock(InlineFont(rFont="Arial Narrow", i=True), "JANUARY 01, 2029 TO DECEMBER 31, 2029"),
        )
        book.save(path)
        book.close()
        config = replace(CONFIG, font_check="off", updates=(CellUpdate(find="VALID DATE :", match="starts_with", replace=VALID_DATE_TEXT),))
        plan = build_plan(self.source, config)
        edited = self.root / "edited.xlsx"
        write_edited_workbook(path, edited, plan.books[0].sheets)
        result = load_workbook(edited, rich_text=True)
        value = result.active["B2"].value
        self.assertEqual(str(value), VALID_DATE_TEXT)
        self.assertTrue(value[0].font.b)
        self.assertEqual(value[0].font.rFont, "Arial")
        self.assertTrue(value[-1].font.i)
        self.assertEqual(value[-1].font.rFont, "Arial Narrow")
        result.close()

    def test_inserted_month_inherits_date_style_not_bold_label(self):
        path = self.make_book()
        book = load_workbook(path, rich_text=True)
        label = "VALID DATE : "
        old_body = "01, 2029 TO DECEMBER 31, 2029"
        new_body = VALID_DATE_TEXT[len(label):]
        label_font = InlineFont(rFont="Liberation Sans", b=True, sz=11, color="FF123456")
        body_font = InlineFont(rFont="Liberation Sans", b=False, sz=10, color="FF345678")
        book.active["B2"] = CellRichText(TextBlock(label_font, label), TextBlock(body_font, old_body))
        book.save(path)
        book.close()
        original_hash = digest(path)
        config = replace(CONFIG, font_check="off", updates=(
            CellUpdate(find="VALID DATE :", match="starts_with", replace=VALID_DATE_TEXT),
        ))
        plan = build_plan(self.source, config)
        edited = self.root / "edited.xlsx"
        write_edited_workbook(path, edited, plan.books[0].sheets)
        result = load_workbook(edited, rich_text=True)
        try:
            value = result.active["B2"].value
            self.assertEqual(str(value), VALID_DATE_TEXT)
            self.assertEqual(len(value), 2)
            self.assertEqual(str(value[0]), label)
            self.assertEqual(value[0].font, label_font)
            self.assertEqual(str(value[1]), new_body)
            self.assertEqual(value[1].font, body_font)
        finally:
            result.close()
        self.assertEqual(digest(path), original_hash)

    def test_cell_update_locator_and_operation_validation(self):
        raw = json.loads((PROJECT / "tests" / "fixtures" / "legacy-cell.json").read_text(encoding="utf-8"))
        path = self.root / "config.json"
        invalid = [
            {"cell": "B2", "find": "DATE :", "replace": "x"},
            {"replace": "x"},
            {"cell": "B2", "match": "exact", "replace": "x"},
            {"find": "  ", "replace": "x"},
            {"find": "DATE :", "match": "regex", "replace": "x"},
            {"find": "DATE :", "target": "sideways", "replace": "x"},
            {"cell": "B2", "append": "x", "replace": "y"},
            {"find": "DATE :"},
            {"cell": "B2", "replace": 42},
            {"cell": "B2", "append": ""},
        ]
        for entry in invalid:
            with self.subTest(entry=entry):
                raw["cell_updates"] = [entry]
                path.write_text(json.dumps(raw), encoding="utf-8")
                with self.assertRaises(BatchError):
                    load_config(path)
        raw["cell_updates"] = [
            {"cell": "B2", "replace": ""},
            {"find": "DATE :", "target": "right", "append": " suffix"},
        ]
        path.write_text(json.dumps(raw), encoding="utf-8")
        config = load_config(path)
        self.assertEqual(config.updates[0].replace, "")
        self.assertEqual(config.updates[1].append, " suffix")
        self.assertEqual(config.updates[1].match, "exact")
        self.assertEqual(config.updates[1].target, "right")

    def test_replace_rich_text_literal_and_append_together(self):
        path = self.make_book()
        book = load_workbook(path, rich_text=True)
        sheet = book.active
        sheet["B2"] = CellRichText("Old ", TextBlock(InlineFont(b=True), "text"))
        sheet["B2"].font = Font(name="Arial", size=15, italic=True)
        sheet["C6"] = "Remove this"
        sheet["D7"] = "LABEL: "
        book.save(path)
        book.close()
        original = digest(path)
        config = replace(CONFIG, updates=(
            CellUpdate("B2", replace="=new literal"),
            CellUpdate("B4", " - Appended"),
            CellUpdate("C6", replace=""),
            CellUpdate(find="LABEL:", match="exact", append="added"),
        ))
        plan = build_plan(self.source, config)
        self.assertEqual([edit.operation for edit in plan.books[0].sheets[0].edits], ["replace", "append", "replace", "append"])
        destination = self.root / "edited.xlsx"
        write_edited_workbook(path, destination, plan.books[0].sheets)
        edited = load_workbook(destination, rich_text=True)
        self.assertEqual(str(edited.active["B2"].value), "=new literal")
        self.assertEqual(edited.active["B2"].data_type, "s")
        self.assertEqual(edited.active["B2"].font.size, 15)
        self.assertTrue(edited.active["B2"].font.i)
        self.assertEqual(edited.active["B4"].value, "Another value - Appended")
        self.assertIn(edited.active["C6"].value, (None, ""))
        self.assertEqual(edited.active["D7"].value, "LABEL: added")
        edited.close()
        self.assertEqual(digest(path), original)

    def test_search_exact_missing_ambiguous_and_duplicate_destination(self):
        path = self.make_book()
        book = load_workbook(path)
        sheet = book.active
        sheet["B10"] = OLD_VALID_DATE
        book.save(path)
        book.close()
        config = replace(CONFIG, updates=DATE_CONFIG.updates)
        # 'DATE :' must never match the longer 'VALID DATE :' label.
        with self.assertRaisesRegex(BatchError, r"find 'DATE :' \(exact\) found no matching"):
            build_plan(self.source, config)
        book = load_workbook(path)
        sheet = book.active
        sheet["A12"] = "DATE :"
        sheet["A14"] = "  date\u00a0: "
        book.save(path)
        book.close()
        with self.assertRaisesRegex(BatchError, r"matched 2 cells \(A12, A14\)"):
            build_plan(self.source, config)
        book = load_workbook(path)
        book.active["A14"] = None
        book.save(path)
        book.close()
        valid = build_plan(self.source, config).books[0].sheets[0].edits
        self.assertEqual([edit.address for edit in valid], ["B10", "B12"])
        self.assertEqual([edit.after for edit in valid], [VALID_DATE_TEXT, DATE_TEXT])
        duplicate = replace(config, updates=(*config.updates, CellUpdate("B12", replace="wrong")))
        with self.assertRaisesRegex(BatchError, "resolve to the same cell B12"):
            build_plan(self.source, duplicate)
        self.assertFalse(self.output.exists())

    def test_real_libreoffice_dynamic_date_rules_across_workbooks(self):
        try:
            soffice = find_soffice()
        except ConversionError as exc:
            self.skipTest(str(exc))
        # Two layouts: a normal label and a merged label/value whose actual
        # anchor is on the row above. Both have the same search rules.
        cases = [
            (f"2030/Region A/Reports/{NO_PERCENT_STEM}.xlsx", "Client A (East Partner)", "B12", "B12:D12", "A14", None, "B14", None, "A11:D15"),
            (f"2030/Region B/Reports/{SECOND_STEM}.xlsx", "Client B (West)", "B50", "B50:E50", "C54", "C54:E54", "F53", "F53:G54", "A49:G56"),
        ]
        originals = {}
        for relative, title, valid_cell, valid_range, date_label, label_range, value_cell, value_range, area in cases:
            source = self.source / relative
            source.parent.mkdir(parents=True, exist_ok=True)
            book = Workbook()
            sheet = book.active
            sheet.title = title
            sheet[valid_cell] = OLD_VALID_DATE
            sheet[valid_cell].font = Font(name="Arial", size=12, bold=True)
            sheet.merge_cells(valid_range)
            sheet[date_label] = " date\u00a0: "
            if label_range:
                sheet.merge_cells(label_range)
            sheet[value_cell] = "2029-JAN-01"
            if value_range:
                sheet.merge_cells(value_range)
            for column in "ABCDEFG":
                sheet.column_dimensions[column].width = 24
            sheet.print_area = area
            sheet.page_setup.orientation = "landscape"
            sheet.sheet_properties.pageSetUpPr.fitToPage = True
            sheet.page_setup.fitToWidth = 1
            sheet.page_setup.fitToHeight = 1
            # An unmarked tab has the same labels but must remain untouched.
            skipped = book.create_sheet("Change Log")
            skipped["A1"] = OLD_VALID_DATE
            skipped["A2"] = "DATE :"
            skipped["B2"] = "2029-JAN-01"
            skipped.print_area = "A1:B2"
            book.save(source)
            book.close()
            originals[source] = digest(source)
        stdout = io.StringIO()
        with contextlib.redirect_stdout(stdout):
            status = main(["--input", str(self.source), "--output", str(self.output),
                           "--config", str(PROJECT / "tests" / "fixtures" / "tagged-dates.json"), "--dry-run"])
        self.assertEqual(status, 0)
        self.assertIn("find 'VALID DATE :' at B12 -> B12 [replace]", stdout.getvalue())
        self.assertIn("find 'DATE :' at C54 -> F54 -> F53 (merged F53:G54) [replace]", stdout.getvalue())
        self.assertFalse(self.output.exists())
        plan = build_plan(self.source, DATE_CONFIG)
        self.assertEqual(counts(plan), (2, 2, 4))
        execute_batch(plan, DATE_CONFIG, self.output, soffice)
        for relative, title, valid_cell, valid_range, date_label, label_range, value_cell, value_range, _ in cases:
            modified = load_workbook(self.output / relative)
            sheet = modified[title]
            self.assertEqual(sheet[valid_cell].value, VALID_DATE_TEXT)
            self.assertTrue(sheet[valid_cell].font.bold)
            self.assertEqual(sheet[value_cell].value, DATE_TEXT)
            self.assertEqual(sheet[date_label].value, " date\u00a0: ")
            self.assertIn(valid_range, sheet.merged_cells)
            if label_range:
                self.assertIn(label_range, sheet.merged_cells)
            if value_range:
                self.assertIn(value_range, sheet.merged_cells)
            self.assertEqual(modified["Change Log"]["A1"].value, OLD_VALID_DATE)
            self.assertEqual(modified["Change Log"]["B2"].value, "2029-JAN-01")
            modified.close()
        for pdf in self.output.rglob("*.pdf"):
            with pdf.open("rb") as handle:
                reader = PdfReader(handle)
                content = " ".join(" ".join(page.extract_text() or "" for page in reader.pages).split())
            self.assertIn(" ".join(VALID_DATE_TEXT.split()), content)
            self.assertIn(DATE_TEXT, content)
            self.assertNotIn("2029-JAN-01", content)
        self.assertEqual(len(list(self.output.rglob("*.pdf"))), 2)
        manifest = json.loads((self.output / "_excel_batch_manifest.json").read_text(encoding="utf-8"))
        second = next(book for book in manifest["workbooks"] if SECOND_STEM in book["source"])
        self.assertEqual(second["worksheets"][0]["cell_operations"], [
            {"cell": "B50", "operation": "replace", "find": "VALID DATE :", "matched_cell": "B50", "target": "same"},
            {"cell": "F53", "operation": "replace", "find": "DATE :", "matched_cell": "C54", "target": "right"},
        ])
        self.assertEqual(originals, {path: digest(path) for path in originals})

    def test_workbook_sheet_naming_exact_examples(self):
        self.assertIsNone(CONFIG.workbook_sheet_naming)  # old settings still work
        naming = TAGGED_CONFIG.workbook_sheet_naming
        self.assertIsNotNone(naming)
        for title, expected in TAGGED_EXPECTED.items():
            with self.subTest(title=title):
                filename, notice = workbook_sheet_pdf_filename(TAGGED_STEM, title, naming)
                self.assertEqual(filename, expected)
                self.assertIsNone(notice)
        filename, notice = workbook_sheet_pdf_filename(TAGGED_STEM, "Brand  (a (b)) (eAST)", naming)
        self.assertIn("(%)_Brand _Sample Project_2030 (Site-East).pdf", filename)
        self.assertIsNone(notice)
        # Only the marker identifies the location, not a word in the brand label.
        filename, notice = workbook_sheet_pdf_filename(TAGGED_STEM, "West Foods(East Partner)", naming)
        self.assertTrue(filename.endswith(" (Site-East).pdf"))
        self.assertIsNone(notice)

    def test_workbook_sheet_naming_validation(self):
        naming = TAGGED_CONFIG.workbook_sheet_naming
        filename, notice = workbook_sheet_pdf_filename(TAGGED_STEM, "SHIPPING (other)", naming)
        self.assertEqual(filename, "A101_Export Project Summary (%)_SHIPPING _Sample Project_2030.pdf")
        self.assertIn("matches no PDF tag keyword", notice)
        for title, message in [("Brand (West) (East)", "Conflicting"), ("(West)", "empty"), ("Brand (West", "Unbalanced")]:
            with self.subTest(title=title):
                with self.assertRaisesRegex(BatchError, message):
                    workbook_sheet_pdf_filename(TAGGED_STEM, title, naming)
        with self.assertRaisesRegex(BatchError, "must contain"):
            workbook_sheet_pdf_filename("Workbook without marker", "Brand (West)", naming)
        raw = json.loads((PROJECT / "tests" / "fixtures" / "tagged-marker.json").read_text(encoding="utf-8"))
        raw["pdf_filename"]["tag_by_keyword"] = {"West": "Site-West", "west": "Site-East"}
        config_path = self.root / "config.json"
        config_path.write_text(json.dumps(raw), encoding="utf-8")
        with self.assertRaisesRegex(BatchError, "Duplicate case-insensitive"):
            load_config(config_path)

    def test_workbook_sheet_multiple_insertion_markers(self):
        config = TAGGED_CONFIG
        naming = config.workbook_sheet_naming
        filename, notice = workbook_sheet_pdf_filename(NO_PERCENT_STEM, "Client Gamma", naming)
        self.assertEqual(filename, NO_PERCENT_PDF)
        self.assertIn("matches no PDF tag keyword", notice)
        self.assertEqual(workbook_sheet_pdf_filename(SECOND_STEM, "Client Delta (EAST)", naming)[0], SECOND_PDF)
        raw = json.loads((PROJECT / "tests" / "fixtures" / "tagged-marker.json").read_text(encoding="utf-8"))
        path = self.root / "config.json"
        raw["pdf_filename"]["insert_after"] = "(%)_"  # backwards-compatible single marker
        path.write_text(json.dumps(raw), encoding="utf-8")
        single = load_config(path).workbook_sheet_naming
        self.assertEqual(workbook_sheet_pdf_filename(SECOND_STEM, "Client Delta (EAST)", single)[0], SECOND_PDF)
        with self.assertRaisesRegex(BatchError, "must contain"):
            workbook_sheet_pdf_filename(NO_PERCENT_STEM, "Client Gamma", single)
        for invalid in ([], ["(%)_", ""], ["(%)_", "(%)_"], [42], None):
            with self.subTest(invalid=invalid):
                raw["pdf_filename"]["insert_after"] = invalid
                path.write_text(json.dumps(raw), encoding="utf-8")
                with self.assertRaisesRegex(BatchError, "insert_after"):
                    load_config(path)

    def test_merged_cell_redirect_and_duplicate_safety(self):
        path = self.make_book()
        book = load_workbook(path)
        sheet = book.active
        sheet["B54"] = "Merged value"
        sheet["B54"].font = Font(name="Arial", size=15, bold=True)
        sheet.merge_cells("B54:D54")
        sheet["C55"] = "Second value"
        book.save(path)
        book.close()
        config = replace(CONFIG, updates=(CellUpdate("C54", " - Updated"), CellUpdate("C55", " / Reviewed")))
        with self.assertRaisesRegex(BatchError, r"merged cell.*B54"):
            build_plan(self.source, config)
        enabled = replace(config, resolve_merged_cells=True)
        original = digest(path)
        plan = build_plan(self.source, enabled)
        edit = plan.books[0].sheets[0].edits[0]
        self.assertEqual((edit.requested_address, edit.address, edit.merged_range), ("C54", "B54", "B54:D54"))
        self.assertEqual(edit.before, "Merged value")
        self.assertEqual(edit.after, "Merged value - Updated")
        dest = self.root / "modified.xlsx"
        write_edited_workbook(path, dest, plan.books[0].sheets)
        edited = load_workbook(dest)
        self.assertEqual(edited.active["B54"].value, "Merged value - Updated")
        self.assertEqual(edited.active["B54"].font.size, 15)
        self.assertTrue(edited.active["B54"].font.bold)
        self.assertIn("B54:D54", edited.active.merged_cells)
        self.assertIsNone(edited.active["C54"].value)
        self.assertEqual(edited.active["C55"].value, "Second value / Reviewed")
        edited.close()
        self.assertEqual(digest(path), original)
        duplicate = replace(enabled, updates=(CellUpdate("C54", " A"), CellUpdate("D54", " B")))
        with self.assertRaisesRegex(BatchError, "resolve to the same cell B54"):
            build_plan(self.source, duplicate)
        book = load_workbook(path)
        book.active["B54"] = "=1+2"
        book.save(path)
        book.close()
        with self.assertRaisesRegex(BatchError, "formula cell"):
            build_plan(self.source, enabled)

    def test_data_validation_extension_warning_preserves_xml(self):
        path = self.make_book()
        member = "xl/worksheets/sheet1.xml"
        x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
        xm = "http://schemas.microsoft.com/office/excel/2006/main"
        temporary = self.root / "with-extension.xlsx"
        with ZipFile(path) as source:
            sheet = parse_xml(source.read(member))
            extensions = ET.SubElement(sheet, q("extLst"))
            extension = ET.SubElement(extensions, q("ext"),
                uri="{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}", nsmap={"x14": x14, "xm": xm})
            validations = ET.SubElement(extension, f"{{{x14}}}dataValidations", count="1")
            validation = ET.SubElement(validations, f"{{{x14}}}dataValidation", type="list", allowBlank="1")
            formula = ET.SubElement(validation, f"{{{x14}}}formula1")
            ET.SubElement(formula, f"{{{xm}}}f").text = '"A,B"'
            ET.SubElement(validation, f"{{{xm}}}sqref").text = "D2"
            write_package(source, temporary, {member: xml_bytes(sheet)})
        shutil.move(temporary, path)
        original = digest(path)
        with self.assertWarnsRegex(UserWarning, "Data Validation extension is not supported"):
            plan = build_plan(self.source, CONFIG)
        dest = self.root / "edited.xlsx"
        write_edited_workbook(path, dest, plan.books[0].sheets)
        with ZipFile(path) as old, ZipFile(dest) as new:
            before = parse_xml(old.read(member)).find(q("extLst"))
            after = parse_xml(new.read(member)).find(q("extLst"))
            self.assertIsNotNone(after)
            self.assertEqual(ET.tostring(before, method="c14n", exclusive=True), ET.tostring(after, method="c14n", exclusive=True))
        self.assertEqual(digest(path), original)

    def test_real_libreoffice_reported_workbook_variants(self):
        try:
            soffice = find_soffice()
        except ConversionError as exc:
            self.skipTest(str(exc))
        cases = [
            (f"2030/Region A/Reports/B202 Demo Project/{NO_PERCENT_STEM}.xlsx", "Client Gamma (East Partner)", False, NO_PERCENT_PARTNER_PDF),
            (f"2030/Region B/Reports/C303 Example Project/{SECOND_STEM}.xlsx", "Client Delta (EAST)", True, SECOND_PDF),
        ]
        originals = {}
        for relative, title, merged, _ in cases:
            path = self.source / relative
            path.parent.mkdir(parents=True, exist_ok=True)
            book = Workbook()
            sheet = book.active
            sheet.title = title
            if merged:
                sheet["B54"] = "First value"
                sheet.merge_cells("B54:D54")
            else:
                sheet["C54"] = "First value"
            sheet["C55"] = "Second value"
            for column in ("A", "B", "C", "D"):
                sheet.column_dimensions[column].width = 22
            sheet.print_area = "A53:D56"
            book.save(path)
            book.close()
            originals[path] = digest(path)
        # This workbook has no matching tabs and lacks either filename marker.
        # The inclusion filter should skip it before any filename/cell validation.
        skipped = self.make_book(relative="2030/Region A/Reports/unmatched.xlsx")
        book = load_workbook(skipped)
        book.active.title = "Client Gamma"
        book.active["C54"] = "=1+2"
        book.save(skipped)
        book.close()
        originals[skipped] = digest(skipped)
        raw = json.loads((PROJECT / "tests" / "fixtures" / "tagged-marker.json").read_text(encoding="utf-8"))
        raw["cell_updates"] = [{"cell": "C54", "append": " - Updated"}, {"cell": "C55", "append": " / Reviewed"}]
        config_path = self.root / "config.json"
        config_path.write_text(json.dumps(raw), encoding="utf-8")
        stdout = io.StringIO()
        with contextlib.redirect_stdout(stdout):
            status = main(["--input", str(self.source), "--output", str(self.output), "--config", str(config_path), "--dry-run"])
        self.assertEqual(status, 0)
        self.assertIn("C54 -> B54 (merged B54:D54)", stdout.getvalue())
        self.assertIn(NO_PERCENT_PARTNER_PDF, stdout.getvalue())
        self.assertIn(SECOND_PDF, stdout.getvalue())
        self.assertIn("Skipped workbook '2030/Region A/Reports/unmatched.xlsx'", stdout.getvalue())
        self.assertFalse(self.output.exists())
        config = load_config(config_path)
        plan = build_plan(self.source, config)
        execute_batch(plan, config, self.output, soffice)
        self.assertEqual({p.name for p in self.output.rglob("*.pdf")}, {NO_PERCENT_PARTNER_PDF, SECOND_PDF})
        self.assertFalse((self.output / skipped.relative_to(self.source)).exists())
        for relative, title, merged, filename in cases:
            pdf = self.output / Path(relative).parent / filename
            with pdf.open("rb") as handle:
                reader = PdfReader(handle)
                content = "\n".join(page.extract_text() or "" for page in reader.pages)
            self.assertIn("First value - Updated", content)
            edited = load_workbook(self.output / relative)
            sheet = edited[title]
            self.assertEqual(sheet["B54" if merged else "C54"].value, "First value - Updated")
            self.assertEqual(sheet["C55"].value, "Second value / Reviewed")
            if merged:
                self.assertIn("B54:D54", sheet.merged_cells)
            edited.close()
        manifest = json.loads((self.output / "_excel_batch_manifest.json").read_text(encoding="utf-8"))
        second = next(book for book in manifest["workbooks"] if SECOND_STEM in book["source"])
        self.assertEqual(second["worksheets"][0]["merged_cell_redirects"], [
            {"requested": "C54", "updated": "B54", "range": "B54:D54"},
        ])
        self.assertEqual(originals, {path: digest(path) for path in originals})

    def test_workbook_sheet_naming_collision(self):
        path = self.make_book(relative=f"nested/{TAGGED_STEM}.xlsx", sheet_count=2)
        for first, second in [("Brand (West)", "Brand (West) (extra)"),
                              ("Brand (East)", "Brand (East Partner)")]:
            with self.subTest(first=first, second=second):
                book = load_workbook(path)
                book.worksheets[0].title = first
                book.worksheets[1].title = second
                book.save(path)
                book.close()
                with self.assertRaisesRegex(BatchError, "collision"):
                    build_plan(self.source, TAGGED_CONFIG)

    def test_real_libreoffice_workbook_sheet_filenames(self):
        try:
            soffice = find_soffice()
        except ConversionError as exc:
            self.skipTest(str(exc))
        path = self.make_book(relative=f"Reports/Client/{TAGGED_STEM}.xlsx",
                              sheet_count=len(TAGGED_EXPECTED) + len(UNMATCHED_TITLES))
        book = load_workbook(path)
        for i, title in enumerate(TAGGED_EXPECTED):
            sheet = book.worksheets[i]
            sheet.title = title
            sheet["B1"] = None  # this naming mode must not read a cell identifier
            sheet["A1"] = f"BRAND MARKER {i+1}"
            sheet.column_dimensions["A"].width = 30
            sheet.column_dimensions["B"].width = 35
        for i, title in enumerate(UNMATCHED_TITLES, len(TAGGED_EXPECTED)):
            sheet = book.worksheets[i]
            sheet.title = title
            sheet["A1"] = "EXCLUDED MARKER"
            sheet["B2"] = "=1+2"
            sheet["B4"] = "Do not edit"
            sheet.column_dimensions["A"].width = 30
        book.save(path)
        book.close()
        original = digest(path)
        plan = build_plan(self.source, TAGGED_CONFIG)
        self.assertEqual(counts(plan), (1, len(TAGGED_EXPECTED), 2 * len(TAGGED_EXPECTED)))
        self.assertEqual([sheet.pdf_relative.name for sheet in plan.books[0].sheets], list(TAGGED_EXPECTED.values()))
        execute_batch(plan, TAGGED_CONFIG, self.output, soffice)
        self.assertEqual({p.name for p in self.output.rglob("*.pdf")}, set(TAGGED_EXPECTED.values()))
        for index, filename in enumerate(TAGGED_EXPECTED.values(), 1):
            pdf = self.output / "Reports" / "Client" / filename
            with pdf.open("rb") as handle:
                reader = PdfReader(handle)
                self.assertEqual(len(reader.pages), 1)
                content = "\n".join(page.extract_text() or "" for page in reader.pages)
            self.assertIn(f"BRAND MARKER {index}", content)
            self.assertNotIn("EXCLUDED MARKER", content)
        self.assertEqual(digest(path), original)
        edited = load_workbook(self.output / path.relative_to(self.source))
        for name in TAGGED_EXPECTED:
            self.assertEqual(edited[name]["B2"].value, "Existing - Updated")
            self.assertEqual(edited[name]["B4"].value, "Another value / Reviewed")
        for name in UNMATCHED_TITLES:
            self.assertEqual(edited[name]["B2"].value, "=1+2")
            self.assertEqual(edited[name]["B4"].value, "Do not edit")
        edited.close()

    def test_preview_recursion_no_writes_and_temp_locks_ignored(self):
        generate_reports(self.source)
        lock = self.source / "~$temp.xlsx"
        lock.write_text("Not an Excel file")
        original = {p: digest(p) for p in self.source.rglob("*.xlsx")}
        stdout = io.StringIO()
        with contextlib.redirect_stdout(stdout):
            status = main([
                "--input", str(self.source), "--output", str(self.output),
                "--config", str(PROJECT / "tests" / "fixtures" / "legacy-cell.json"), "--dry-run",
            ])
        self.assertEqual(status, 0)
        self.assertIn("2 workbook(s), 3 PDF(s), 6 cell update(s)", stdout.getvalue())
        self.assertIn("Report_QC-1001.pdf", stdout.getvalue())
        self.assertIn("Skipped hidden worksheet", stdout.getvalue())
        self.assertFalse(self.output.exists())
        self.assertEqual(original, {p: digest(p) for p in original})

    def test_collision_from_duplicate_or_sanitized_names(self):
        self.make_book(sheet_count=2, ids=["A/B", "A:B"])
        with self.assertRaisesRegex(BatchError, "collision"):
            build_plan(self.source, CONFIG)
        config = Config(CONFIG.updates, "B1", "Report_{value}_{sheet}.pdf")
        self.assertEqual(counts(build_plan(self.source, config)), (1, 2, 4))
        self.assertFalse(self.output.exists())

    def test_collision_across_workbooks_in_same_folder(self):
        self.make_book("group/a.xlsx")
        self.make_book("group/b.xlsx")
        with self.assertRaisesRegex(BatchError, "collision"):
            build_plan(self.source, CONFIG)

    def test_included_sheet_markers_config(self):
        self.assertEqual(CONFIG.included_sheet_markers, ())
        self.assertEqual(TAGGED_CONFIG.included_sheet_markers, ("(East)", "(East Partner)", "(West)"))
        raw = json.loads((PROJECT / "tests" / "fixtures" / "legacy-cell.json").read_text(encoding="utf-8"))
        path = self.root / "config.json"
        path.write_text(json.dumps(raw), encoding="utf-8")
        self.assertEqual(load_config(path).included_sheet_markers, ())
        for invalid in (None, "(East)", [], [""], [2], ["(East)", "(EAST)"]):
            with self.subTest(invalid=invalid):
                raw["included_sheet_markers"] = invalid
                path.write_text(json.dumps(raw), encoding="utf-8")
                with self.assertRaisesRegex(BatchError, "included_sheet_markers"):
                    load_config(path)
        raw["included_sheet_markers"] = ["(West)"]
        raw["excluded_sheets"] = ["Client Gamma"]
        path.write_text(json.dumps(raw), encoding="utf-8")
        with self.assertRaisesRegex(BatchError, "excluded_sheets was removed"):
            load_config(path)

    def test_included_sheet_markers_case_exact_and_hidden(self):
        matching = ["Client Alpha (East)", "Example (EAST PARTNER)", "Client Beta(West)"]
        unmatched = [*UNMATCHED_TITLES, "Brand (East products)", "Brand (WestP)"]
        path = self.make_book(sheet_count=len(matching) + len(unmatched))
        book = load_workbook(path)
        for sheet, title in zip(book.worksheets, matching + unmatched, strict=True):
            sheet.title = title
        for sheet in book.worksheets[len(matching):]:
            sheet["B1"] = None  # would fail filename validation if selected
            sheet["B2"] = "=1+2"  # would fail append validation if selected
        book[matching[1]].sheet_state = "hidden"
        book.save(path)
        book.close()
        config = replace(CONFIG, included_sheet_markers=TAGGED_CONFIG.included_sheet_markers)
        plan = build_plan(self.source, config)
        self.assertEqual([sheet.name for sheet in plan.books[0].sheets], [matching[0], matching[2]])
        self.assertEqual(counts(plan), (1, 2, 4))
        self.assertIn(f"Skipped hidden worksheet {matching[1]!r}", plan.books[0].notices)
        enabled = replace(config, include_hidden=True)
        plan = build_plan(self.source, enabled)
        self.assertEqual([sheet.name for sheet in plan.books[0].sheets], matching)
        self.assertEqual(counts(plan), (1, 3, 6))
        for name in unmatched:
            self.assertIn(f"Skipped unmatched worksheet {name!r}: no included marker.", plan.books[0].notices)
        edited_path = self.root / "edited.xlsx"
        write_edited_workbook(path, edited_path, plan.books[0].sheets)
        edited = load_workbook(edited_path)
        for name in unmatched:
            self.assertIsNone(edited[name]["B1"].value)
            self.assertEqual(edited[name]["B2"].value, "=1+2")
            self.assertEqual(edited[name]["B4"].value, "Another value")
        self.assertEqual(edited[matching[1]].sheet_state, "hidden")
        for name in matching:
            self.assertEqual(edited[name]["B2"].value, "Existing - Updated")
        edited.close()

    def test_no_matching_worksheet_is_noop(self):
        path = self.make_book(relative="workbook_without_marker.xlsx")
        book = load_workbook(path)
        book.active.title = "Client Gamma"
        book.active["B2"] = "=1+2"
        book.save(path)
        book.close()
        original = digest(path)
        plan = build_plan(self.source, TAGGED_CONFIG)
        self.assertEqual(counts(plan), (0, 0, 0))
        self.assertIn("Skipped workbook 'workbook_without_marker.xlsx'", "\n".join(plan.notices))
        execute_batch(plan, TAGGED_CONFIG, self.output, "unused-soffice")
        stdout = io.StringIO()
        with patch("excel_batch.__main__.find_soffice", side_effect=AssertionError("Should not launch LibreOffice")):
            with contextlib.redirect_stdout(stdout):
                status = main(["--input", str(self.source), "--output", str(self.output),
                               "--config", str(PROJECT / "tests" / "fixtures" / "tagged-marker.json")])
        self.assertEqual(status, 0)
        self.assertIn("nothing was written", stdout.getvalue())
        self.assertFalse(self.output.exists())
        self.assertEqual(digest(path), original)

    def test_fixed_naming_sheet_and_updated_identifier(self):
        self.make_book(sheet_count=2)
        fixed = Config(CONFIG.updates, "B1", "Report_{value}_{sheet}.pdf", name_sheet="Sheet 1")
        book = build_plan(self.source, fixed).books[0]
        self.assertEqual([s.pdf_relative.name for s in book.sheets], [
            "Report_ID-001_Sheet 1.pdf", "Report_ID-001_Sheet 2.pdf",
        ])
        updated = Config(CONFIG.updates, "B2", "Report_{value}_{sheet}.pdf")
        book = build_plan(self.source, updated).books[0]
        self.assertEqual(book.sheets[0].pdf_relative.name, "Report_Existing - Updated_Sheet 1.pdf")

    def test_blank_identifier_formula_target_and_merged_cell(self):
        path = self.make_book()
        book = load_workbook(path)
        book.active["B1"] = None
        book.save(path)
        book.close()
        with self.assertRaisesRegex(BatchError, "blank"):
            build_plan(self.source, CONFIG)
        book = load_workbook(path)
        book.active["B1"] = "ID"
        book.active["B2"] = '=CONCATENATE("a","b")'
        book.save(path)
        book.close()
        with self.assertRaisesRegex(BatchError, "formula cell"):
            build_plan(self.source, CONFIG)
        book = load_workbook(path)
        book.active["A2"] = "anchor"
        book.active.merge_cells("A2:B2")
        book.save(path)
        book.close()
        with self.assertRaisesRegex(BatchError, "merged cell"):
            build_plan(self.source, CONFIG)

    def test_protected_cell_and_unsupported_extension(self):
        path = self.make_book()
        book = load_workbook(path)
        book.active.protection.sheet = True
        book.save(path)
        book.close()
        with self.assertRaisesRegex(BatchError, "locked cell"):
            build_plan(self.source, CONFIG)
        (self.source / "old.xls").write_bytes(b"old")
        with self.assertRaisesRegex(BatchError, "Unsupported"):
            build_plan(self.source, CONFIG)

    def test_output_guards(self):
        self.make_book()
        for output in (self.source, self.source / "output", self.root):
            with self.assertRaisesRegex(BatchError, "non-overlapping"):
                validate_paths(self.source, output)
        self.output.mkdir()
        (self.output / "keep.txt").write_text("existing")
        with self.assertRaisesRegex(BatchError, "not empty"):
            validate_paths(self.source, self.output)
        self.assertEqual((self.output / "keep.txt").read_text(), "existing")

    def test_targeted_edits_preserve_format_drawing_and_other_members(self):
        path = self.make_book(sheet_count=2)
        book = load_workbook(path, rich_text=True)
        s1, s2 = book.worksheets
        s1["B2"] = CellRichText("Prefix ", TextBlock(InlineFont(b=True), "bold"))
        s1["B2"].font = Font(name="Arial", size=15, italic=True)
        s1["B4"] = 42
        s1["B1"] = 12
        s1["B1"].number_format = "00000"
        s1["C6"] = "=B4"
        s1["D1"] = 4
        s1["D2"] = 7
        chart = BarChart()
        chart.add_data(Reference(s1, min_col=4, min_row=1, max_row=2))
        s1.add_chart(chart, "E1")
        s2.sheet_state = "hidden"
        book.save(path)
        book.close()
        original = digest(path)

        plan = build_plan(self.source, CONFIG)
        self.assertEqual(plan.books[0].sheets[0].pdf_relative.name, "Report_00012.pdf")
        dest = self.root / "edited.xlsx"
        write_edited_workbook(path, dest, plan.books[0].sheets)
        edited = load_workbook(dest, rich_text=True)
        first, second = edited.worksheets
        self.assertEqual(str(first["B2"].value), "Prefix bold - Updated")
        self.assertTrue(first["B2"].value[-1].font.b)
        self.assertEqual(first["B2"].font.size, 15)
        self.assertEqual(first["B4"].value, "42 / Reviewed")
        self.assertEqual(first["C6"].value, "=B4")
        self.assertEqual(second["B2"].value, "Existing")
        self.assertEqual(second.sheet_state, "hidden")
        self.assertEqual(str(first.print_area), "'Sheet 1'!$A$1:$C$6")
        self.assertEqual(len(first._charts), 1)
        edited.close()
        with ZipFile(path) as original_zip, ZipFile(dest) as edited_zip:
            self.assertEqual(set(original_zip.namelist()), set(edited_zip.namelist()))
            for member in original_zip.namelist():
                if member not in {"xl/workbook.xml", "xl/worksheets/sheet1.xml"}:
                    self.assertEqual(original_zip.read(member), edited_zip.read(member), member)
        self.assertEqual(digest(path), original)

    def test_shared_string_and_missing_cell_creation(self):
        original = self.make_book()
        # Produce a standard shared-string cell, as Microsoft Excel commonly does.
        with ZipFile(original) as src:
            part = "xl/worksheets/sheet1.xml"
            sheet = parse_xml(src.read(part))
            cell = sheet.find(f".//{q('c')}[@r='B2']")
            for child in list(cell):
                cell.remove(child)
            cell.set("t", "s")
            ET.SubElement(cell, q("v")).text = "0"
            rels = parse_xml(src.read("xl/_rels/workbook.xml.rels"))
            rel_ns = ET.QName(rels).namespace
            ET.SubElement(rels, f"{{{rel_ns}}}Relationship", Id="rIdShared",
                Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
                Target="sharedStrings.xml")
            ct = parse_xml(src.read("[Content_Types].xml"))
            ct_ns = ET.QName(ct).namespace
            ET.SubElement(ct, f"{{{ct_ns}}}Override", PartName="/xl/sharedStrings.xml",
                ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml")
            sst = ET.Element(q("sst"), nsmap={None: "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}, count="1", uniqueCount="1")
            item = ET.SubElement(sst, q("si"))
            ET.SubElement(item, q("t")).text = "Shared string"
            target = self.source / "shared.xlsx"
            write_package(src, target, {
                part: xml_bytes(sheet), "xl/_rels/workbook.xml.rels": xml_bytes(rels),
                "[Content_Types].xml": xml_bytes(ct),
            })
        with ZipFile(target, "a") as z:
            z.writestr("xl/sharedStrings.xml", xml_bytes(sst))
        original.unlink()
        config = Config((CellUpdate("B2", " + Text"), CellUpdate("Z20", "=literal")), "B1", "Report_{value}")
        planned = build_plan(self.source, config).books[0]
        destination = self.root / "edited.xlsx"
        write_edited_workbook(planned.source, destination, planned.sheets)
        book = load_workbook(destination, rich_text=True)
        self.assertEqual(book.active["B2"].value, "Shared string + Text")
        self.assertEqual(book.active["Z20"].value, "=literal")
        self.assertEqual(book.active["Z20"].data_type, "s")
        book.close()

    def test_formula_name_explicit_cached_value_policy(self):
        source = self.make_book()
        book = load_workbook(source)
        book.active["B1"] = "=1+2"
        book.save(source)
        book.close()
        with self.assertRaisesRegex(BatchError, "contains a formula"):
            build_plan(self.source, CONFIG)
        config = Config(CONFIG.updates, "B1", "Report_{value}", use_cached_formula_names=True)
        with self.assertRaisesRegex(BatchError, "no usable saved value"):
            build_plan(self.source, config)
        updated = self.root / "cached.xlsx"
        with ZipFile(source) as z:
            part = "xl/worksheets/sheet1.xml"
            root = parse_xml(z.read(part))
            value = root.find(f".//{q('c')}[@r='B1']/{q('v')}")
            value.text = "3"
            write_package(z, updated, {part: xml_bytes(root)})
        shutil.move(updated, source)
        plan = build_plan(self.source, config)
        self.assertEqual(plan.books[0].sheets[0].pdf_relative.name, "Report_3.pdf")
        self.assertTrue(any("saved formula result" in n for n in plan.books[0].notices))

    def test_include_hidden_and_isolation_keep_target_print_area(self):
        path = self.make_book(sheet_count=2)
        book = load_workbook(path)
        book.worksheets[0]["D1"] = "Secret"
        book.worksheets[1].sheet_state = "hidden"
        book.save(path)
        book.close()
        config = Config(CONFIG.updates, "B1", "Report_{value}", include_hidden=True)
        plan = build_plan(self.source, config)
        self.assertEqual(counts(plan), (1, 2, 4))
        temp = self.root / "sheet.xlsx"
        write_pdf_workbook(path, temp, "Sheet 2")
        isolated = load_workbook(temp)
        self.assertEqual(isolated.worksheets[0].sheet_state, "hidden")
        self.assertEqual(isolated.worksheets[0].print_area, "")
        self.assertEqual(isolated.worksheets[0]["D1"].value, "Secret")
        self.assertEqual(isolated.worksheets[1].sheet_state, "visible")
        self.assertEqual(str(isolated.worksheets[1].print_area), "'Sheet 2'!$A$1:$C$6")
        isolated.close()

    def test_failed_conversion_publishes_no_partial_output(self):
        path = self.make_book()
        original = digest(path)
        plan = build_plan(self.source, CONFIG)
        with patch("excel_batch.core.convert_pdf", side_effect=ConversionError("simulated renderer error")):
            with self.assertRaisesRegex(ConversionError, "simulated"):
                execute_batch(plan, CONFIG, self.output, "fake-soffice")
        self.assertTrue(self.output.is_dir())
        self.assertEqual(list(self.output.iterdir()), [])
        self.assertEqual(digest(path), original)

    def test_pdf_only_mode(self):
        path = self.make_book()
        config = Config(CONFIG.updates, "B1", "Report_{value}.pdf", save_workbooks=False)
        plan = build_plan(self.source, config)

        def mock_renderer(soffice, inputs, pdf_dir, profile, timeout, options=None):
            pdf_dir.mkdir()
            generated = []
            for workbook in inputs:
                output = pdf_dir / f"{workbook.stem}.pdf"
                writer = PdfWriter()
                writer.add_blank_page(width=612, height=792)
                writer.write(output)
                generated.append(output)
            return generated

        with patch("excel_batch.core.convert_pdf", side_effect=mock_renderer):
            execute_batch(plan, config, self.output, "fake-soffice")
        self.assertEqual(list(self.output.rglob("*.xlsx")), [])
        self.assertTrue((self.output / "a/b/Report_ID-001.pdf").is_file())
        manifest = json.loads((self.output / "_excel_batch_manifest.json").read_text())
        self.assertEqual(manifest["counts"]["modified_workbooks"], 0)
        self.assertTrue(path.is_file())

    def test_real_libreoffice_end_to_end(self):
        try:
            soffice = find_soffice()
        except ConversionError as exc:
            self.skipTest(str(exc))
        generate_reports(self.source)
        config = replace(CONFIG, included_sheet_markers=("January", "February", "March"))
        # Visible excluded worksheets with their own print areas must not
        # be edited or appear as PDFs. They also lack usable naming cells.
        for source in self.source.rglob("*.xlsx"):
            book = load_workbook(source)
            for index, name in enumerate(UNMATCHED_TITLES[:2], 1):
                excluded = book.create_sheet(name)
                excluded["A1"] = f"EXCLUDED MARKER {index}"
                excluded["B2"] = "=1+2"
                excluded["B4"] = "Do not edit"
                excluded.print_area = "A1:B4"
                excluded.column_dimensions["A"].width = 30
            book.save(source)
            book.close()
        originals = {p: digest(p) for p in self.source.rglob("*.xlsx")}
        plan = build_plan(self.source, config)
        execute_batch(plan, config, self.output, soffice)
        manifest = json.loads((self.output / "_excel_batch_manifest.json").read_text(encoding="utf-8"))
        self.assertEqual(manifest["counts"], {
            "input_workbooks": 2, "modified_workbooks": 2, "pdfs": 3, "cell_updates": 6,
        })
        expected = [
            ("Region North/Client A", "QC-1001", "JANUARY UNIQUE"),
            ("Region North/Client A", "QC-1002", "FEBRUARY UNIQUE"),
            ("Region South/Client B", "QC-2001", "MARCH UNIQUE"),
        ]
        all_labels = {label for _, _, label in expected}
        for folder, ident, label in expected:
            pdf = self.output / folder / f"Report_{ident}.pdf"
            with pdf.open("rb") as f:
                reader = PdfReader(f)
                self.assertEqual(len(reader.pages), 1)
                content = "\n".join(page.extract_text() or "" for page in reader.pages)
            self.assertIn(label, content)
            self.assertIn("Reference OK", content)  # Formula references the hidden sheet.
            self.assertIn("Updated", content)
            self.assertIn("Reviewed", content)
            self.assertNotIn("HIDDEN LOOKUP MARKER", content)
            self.assertNotIn("EXCLUDED MARKER", content)
            for other in all_labels - {label}:
                self.assertNotIn(other, content)
        self.assertEqual(originals, {p: digest(p) for p in originals})
        for source in originals:
            modified = load_workbook(self.output / source.relative_to(self.source))
            for sheet in modified.worksheets:
                if sheet.title in UNMATCHED_TITLES[:2]:
                    self.assertEqual(sheet["B2"].value, "=1+2")
                    self.assertEqual(sheet["B4"].value, "Do not edit")
                    self.assertEqual(sheet.sheet_state, "visible")
                    self.assertIsNone(sheet["B1"].value)
                elif sheet.sheet_state == "visible":
                    self.assertEqual(sheet["B2"].value, "In preparation - Updated")
                    self.assertEqual(sheet["B4"].value, "Original note / Reviewed")
                else:
                    self.assertEqual(sheet["A1"].value, "HIDDEN LOOKUP MARKER")
            modified.close()

    def test_real_libreoffice_multi_page_sheet(self):
        try:
            soffice = find_soffice()
        except ConversionError as exc:
            self.skipTest(str(exc))
        path = self.make_book()
        book = load_workbook(path)
        sheet = book.active
        sheet["A1"] = "FIRST PAGE MARKER"
        sheet["A90"] = "LAST PAGE MARKER"
        sheet.column_dimensions["A"].width = 30
        sheet.column_dimensions["B"].width = 32
        for row in range(1, 91):
            sheet.row_dimensions[row].height = 24
        sheet.print_area = "A1:C90"
        book.save(path)
        book.close()
        plan = build_plan(self.source, CONFIG)
        execute_batch(plan, CONFIG, self.output, soffice)
        pdfs = list(self.output.rglob("*.pdf"))
        self.assertEqual(len(pdfs), 1)
        with pdfs[0].open("rb") as f:
            reader = PdfReader(f)
            self.assertGreater(len(reader.pages), 1)
            text = "\n".join(page.extract_text() or "" for page in reader.pages)
        self.assertIn("FIRST PAGE MARKER", text)
        self.assertIn("LAST PAGE MARKER", text)


if __name__ == "__main__":
    unittest.main()
