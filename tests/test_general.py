"""Regression coverage for reusable v1.1 configuration and workflows."""
from __future__ import annotations

import contextlib
import io
import json
import tempfile
import unittest
from dataclasses import replace
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font
from pypdf import PdfReader, PdfWriter

from examples.generate_demo import generate_reports
from excel_batch.__main__ import main
from excel_batch.core import (
    BatchError, build_plan, counts, digest, execute_batch, inspect_workbooks,
    scan_input, workbook_output,
)
from excel_batch.pdf import ConversionError, find_soffice
from excel_batch.settings import load_config, parse_config

ROOT = Path(__file__).resolve().parents[1]


def mock_renderer(soffice, inputs, pdf_dir, profile, timeout, options=None):
    pdf_dir.mkdir()
    rendered = []
    for workbook in inputs:
        output = pdf_dir / f"{workbook.stem}.pdf"
        writer = PdfWriter()
        writer.add_blank_page(width=612, height=792)
        writer.write(output)
        rendered.append(output)
    return rendered


class GenericTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.input = self.root / "input"
        self.input.mkdir()
        self.output = self.root / "output"
        self.config = self.root / "config.json"

    def tearDown(self):
        self.tmp.cleanup()

    def make_book(self, relative="nested/report.xlsx", titles=("Invoice A",), edit=None):
        path = self.input / relative
        path.parent.mkdir(parents=True, exist_ok=True)
        book = Workbook()
        for index, title in enumerate(titles):
            sheet = book.active if index == 0 else book.create_sheet()
            sheet.title = title
            sheet["A1"] = "Reference"
            sheet["B1"] = f"R{index+1:03}"
            sheet["A2"] = "Status"
            sheet["B2"] = "Draft"
            sheet["A3"] = "Reviewer"
            sheet["B3"] = "Original"
            sheet.print_area = "A1:B3"
            sheet.column_dimensions["A"].width = 15
            sheet.column_dimensions["B"].width = 45
            for row in sheet.iter_rows(min_row=1, max_row=3, min_col=1, max_col=2):
                for cell in row:
                    cell.font = Font(name="Liberation Sans", size=11)
        if edit:
            edit(book)
        book.save(path)
        book.close()
        return path

    def write_config(self, raw):
        self.config.write_text(json.dumps(raw), encoding="utf-8")
        return self.config

    def test_conversion_only_templates_without_updates(self):
        path = self.make_book(titles=("Invoice A", "Invoice B"))
        original = digest(path)
        config = parse_config({"save_modified_workbooks": False, "font_check": "off"})
        plan = build_plan(self.input, config)
        self.assertEqual(counts(plan), (1, 2, 0))
        self.assertEqual(
            [s.pdf_relative.as_posix() for s in plan.books[0].sheets],
            ["nested/report_Invoice A.pdf", "nested/report_Invoice B.pdf"],
        )
        with patch("excel_batch.core.convert_pdf", side_effect=mock_renderer):
            execute_batch(plan, config, self.output, "mock")
        self.assertEqual(len(list(self.output.rglob("*.pdf"))), 2)
        self.assertEqual(list(self.output.rglob("*.xlsx")), [])
        self.assertEqual(digest(path), original)

    def test_conversion_with_saved_copy_is_byte_identical(self):
        path = self.make_book()
        config = parse_config({"font_check": "off"})
        plan = build_plan(self.input, config)
        with (
            patch("excel_batch.core.convert_pdf", side_effect=mock_renderer),
            patch("excel_batch.core.write_edited_workbook", side_effect=AssertionError("No edits")),
        ):
            execute_batch(plan, config, self.output, "mock")
        self.assertEqual(digest(path), digest(self.output / "nested/report.xlsx"))

    def test_excel_only_no_renderer_or_font_audit(self):
        path = self.make_book()
        original = digest(path)
        self.write_config({
            "export_pdfs": False, "save_modified_workbooks": True,
            "font_check": "strict",
            # Retaining a valid legacy naming rule does not require reading its cell.
            "pdf_filename": {"cell": "Z99", "template": "{value}.pdf"},
            "cell_updates": [{"find": "Status", "target": "right", "replace": "Approved"}],
        })
        with (
            patch("excel_batch.__main__.find_soffice", side_effect=AssertionError("Renderer not needed")),
            patch("excel_batch.core.inspect_fonts", side_effect=AssertionError("Fontconfig not needed")),
        ):
            self.assertEqual(main(["--input", str(self.input), "--output", str(self.output),
                                   "--config", str(self.config)]), 0)
        result = load_workbook(self.output / "nested/report.xlsx")
        try:
            self.assertEqual(result.active["B2"].value, "Approved")
        finally:
            result.close()
        self.assertEqual(digest(path), original)
        manifest = json.loads((self.output / "_excel_batch_manifest.json").read_text())
        self.assertEqual(manifest["counts"]["pdfs"], 0)
        self.assertIsNone(manifest["workbooks"][0]["worksheets"][0]["pdf"])
        self.assertFalse(list(self.output.rglob("*.pdf")))

    def test_excel_only_optional_missing_jobs_are_noop(self):
        self.make_book()
        config = parse_config({
            "export_pdfs": False,
            "cell_updates": [{"find": "Not present", "replace": "x", "required": False}],
        })
        plan = build_plan(self.input, config)
        self.assertEqual(counts(plan), (0, 0, 0))
        self.assertIn("optional find", " ".join(plan.notices))
        execute_batch(plan, config, self.output)
        self.assertFalse(self.output.exists())

    def test_file_filters_recursion_unsupported_and_case(self):
        self.make_book("Report.XLSX")
        self.make_book("Nested/extra.xlsx")
        self.make_book("Archive/old.xlsx")
        (self.input / "legacy.xls").write_bytes(b"unsupported")
        config = parse_config({
            "file_selection": {"include": ["*"], "exclude": ["archive/*"], "unsupported": "skip"},
        })
        files, notes = scan_input(self.input, selection=config.file_selection)
        self.assertEqual({p.relative_to(self.input).as_posix() for p in files}, {"Report.XLSX", "Nested/extra.xlsx"})
        self.assertIn("Skipped unsupported workbook legacy.xls", notes)
        strict = replace(config.file_selection, unsupported="error")
        with self.assertRaisesRegex(BatchError, "Unsupported"):
            scan_input(self.input, selection=strict)
        flat = replace(config.file_selection, recursive=False)
        self.assertEqual([p.name for p in scan_input(self.input, selection=flat)[0]], ["Report.XLSX"])
        sensitive = parse_config({"file_selection": {"include": ["*.XLSX"], "case_sensitive": True}})
        self.assertEqual([p.name for p in scan_input(self.input, selection=sensitive.file_selection)[0]], ["Report.XLSX"])

    def test_sheet_globs_and_legacy_markers_combine(self):
        def customize(book):
            book["Invoice Secret (East)"].sheet_state = "hidden"
        self.make_book(titles=("Invoice A (East)", "Invoice B (West)", "Invoice Template (East)",
                               "Invoice Secret (East)", "Summary (East)"), edit=customize)
        config = parse_config({
            "included_sheet_markers": ["(East)"],
            "sheet_selection": {"include": ["invoice*"], "exclude": ["*template*"]},
            "font_check": "off",
        })
        self.assertEqual([s.name for s in build_plan(self.input, config).books[0].sheets], ["Invoice A (East)"])
        self.assertEqual(
            [s.name for s in build_plan(self.input, replace(config, include_hidden=True)).books[0].sheets],
            ["Invoice A (East)", "Invoice Secret (East)"],
        )
        self.assertEqual(counts(build_plan(self.input, replace(
            config, sheet_selection=replace(config.sheet_selection, include=("Not present",))
        ))), (0, 0, 0))

    def test_rule_filters_allow_disjoint_same_cells_not_overlap(self):
        self.make_book(titles=("Invoice A", "Summary"))
        raw = {
            "export_pdfs": False,
            "cell_updates": [
                {"cell": "B2", "replace": "Approved", "sheets": {"include": ["Invoice*"]}},
                {"cell": "B2", "replace": "Published", "sheets": {"include": ["Summary"]}},
            ],
        }
        p = build_plan(self.input, parse_config(raw))
        self.assertEqual([s.edits[0].after for s in p.books[0].sheets], ["Approved", "Published"])
        raw["cell_updates"][1]["sheets"]["include"] = ["*"]
        with self.assertRaisesRegex(BatchError, "same cell"):
            build_plan(self.input, parse_config(raw))

    def test_all_occurrences_and_optional_does_not_ignore_ambiguity(self):
        def customize(book):
            book["Invoice A"]["A4"] = "Status"
            book["Invoice A"]["B4"] = "Pending"
            book["Summary"]["A2"] = "Not a label"
        path = self.make_book(titles=("Invoice A", "Summary"), edit=customize)
        rule = {"find": "Status", "target": "right", "replace": "Approved", "occurrence": "all", "required": False}
        raw = {"export_pdfs": False, "cell_updates": [rule]}
        plan = build_plan(self.input, parse_config(raw))
        self.assertEqual([e.address for e in plan.books[0].sheets[0].edits], ["B2", "B4"])
        self.assertEqual(plan.books[0].sheets[1].edits, ())
        self.assertIn("optional find", " ".join(plan.books[0].notices))
        rule["occurrence"] = "one"
        with self.assertRaisesRegex(BatchError, "matched 2 cells"):
            build_plan(self.input, parse_config(raw))

    def test_merged_label_directional_targets_and_offset(self):
        def customize(book):
            sheet = book.active
            sheet["B6"] = "Special label"
            sheet.merge_cells("B6:D7")
        self.make_book(edit=customize)
        config = parse_config({"export_pdfs": False, "cell_updates": [
            {"find": "Special label", "target": "right", "replace": "R"},
            {"find": "Special label", "target": "left", "replace": "L"},
            {"find": "Special label", "target": "above", "replace": "A"},
            {"find": "Special label", "target": "below", "replace": "B"},
            {"find": "Special label", "offset": {"rows": 3, "columns": 2}, "replace": "O"},
        ]})
        plan = build_plan(self.input, config)
        self.assertEqual([e.address for e in plan.books[0].sheets[0].edits], ["E6", "A6", "B5", "B8", "D9"])
        bad = parse_config({"export_pdfs": False, "cell_updates": [
            {"find": "Reference", "target": "left", "replace": "x", "required": False},
        ]})
        with self.assertRaisesRegex(BatchError, "outside the Excel grid"):
            build_plan(self.input, bad)

    def test_substitute_and_prepend_preserve_rich_runs(self):
        bold = InlineFont(rFont="Liberation Sans", b=True)
        regular = InlineFont(rFont="Liberation Sans", b=False)
        def customize(book):
            book.active["B2"] = CellRichText(TextBlock(bold, "OLD OLD"), TextBlock(regular, " OLD text"))
            book.active["B3"] = CellRichText(TextBlock(bold, "Label: "), TextBlock(regular, "Body"))
        self.make_book(edit=customize)
        config = parse_config({
            "export_pdfs": False, "cell_updates": [
                {"cell": "B2", "substitute": {"old": "OLD", "new": "NEW LONG"}},
                {"cell": "B3", "prepend": "Prefix "},
            ],
        })
        plan = build_plan(self.input, config)
        execute_batch(plan, config, self.output)
        book = load_workbook(self.output / "nested/report.xlsx", rich_text=True)
        try:
            value = book.active["B2"].value
            self.assertEqual(str(value), "NEW LONG NEW LONG NEW LONG text")
            self.assertEqual(str(value[0]), "NEW LONG NEW LONG")
            self.assertEqual(value[0].font, bold)
            self.assertEqual(str(value[1]), " NEW LONG text")
            self.assertEqual(value[1].font, regular)
            prefix = book.active["B3"].value
            self.assertEqual(str(prefix[0]), "Prefix Label: ")
            self.assertEqual(prefix[0].font, bold)
            self.assertEqual(str(prefix[1]), "Body")
        finally:
            book.close()

    def test_literal_substitution_missing_and_duplicate_targets(self):
        self.make_book()
        raw = {"export_pdfs": False, "cell_updates": [
            {"cell": "B2", "substitute": {"old": "Absent", "new": "x"}},
        ]}
        with self.assertRaisesRegex(BatchError, "old text was not found"):
            build_plan(self.input, parse_config(raw))
        raw["cell_updates"][0]["required"] = False
        self.assertEqual(counts(build_plan(self.input, parse_config(raw))), (0, 0, 0))
        raw["cell_updates"] = [
            {"cell": "B2", "replace": "x"},
            {"find": "Status", "target": "right", "replace": "y"},
        ]
        with self.assertRaisesRegex(BatchError, "same cell"):
            build_plan(self.input, parse_config(raw))

    def test_variables_and_multicell_naming_after_edits(self):
        def customize(book):
            meta = book.create_sheet("Metadata")
            meta["A1"] = "Team/One"
            meta.sheet_state = "hidden"
        self.make_book(edit=customize)
        config = parse_config({
            "variables": {"period": "2030-01"},
            "cell_updates": [
                {"cell": "B1", "replace": "{value}-{period}", "expand_variables": True},
                {"cell": "B2", "replace": "{sheet}/{workbook}/{relative_dir}", "expand_variables": True},
                {"cell": "B3", "replace": "{left literally unchanged}"},
            ],
            "pdf_filename": {
                "mode": "template", "template": "{code}_{team}_{sheet}.pdf",
                "fields": {"code": "B1", "team": {"cell": "A1", "sheet": "Metadata"}},
            },
            "font_check": "off", "output_layout": "by_workbook",
        }, {"period": "2031-02"})
        plan = build_plan(self.input, config)
        sheet = plan.books[0].sheets[0]
        self.assertEqual([e.after for e in sheet.edits],
                         ["R001-2031-02", "Invoice A/report/nested", "{left literally unchanged}"])
        self.assertEqual(sheet.pdf_relative.as_posix(), "nested/report/R001-2031-02_Team_One_Invoice A.pdf")
        self.assertEqual(workbook_output(plan.books[0].relative, config).as_posix(), "nested/report/report.xlsx")

    def test_layout_flat_collisions_and_by_workbook_mirroring(self):
        self.make_book("a/report.xlsx")
        self.make_book("b/report.xlsx")
        config = parse_config({"font_check": "off", "output_layout": "flat"})
        with self.assertRaisesRegex(BatchError, "collision"):
            build_plan(self.input, config)
        safe = replace(config, output_layout="by_workbook")
        p = build_plan(self.input, safe)
        self.assertEqual({s.pdf_relative.as_posix() for b in p.books for s in b.sheets},
                         {"a/report/report_Invoice A.pdf", "b/report/report_Invoice A.pdf"})
        with patch("excel_batch.core.convert_pdf", side_effect=mock_renderer):
            execute_batch(p, safe, self.output, "mock")
        self.assertTrue((self.output / "a/report/report.xlsx").is_file())
        self.assertTrue((self.output / "b/report/report_Invoice A.pdf").is_file())

    def test_config_rejects_unsafe_or_invalid_rules(self):
        invalid = [
            {"export_pdfs": False, "save_modified_workbooks": False},
            {"export_pdfs": False, "cell_updates": []},
            {"cell_updates": [{"find": "x", "offset": {"rows": True}, "replace": "x"}]},
            {"cell_updates": [{"find": "x", "offset": {"rows": 1}, "target": "same", "replace": "x"}]},
            {"cell_updates": [{"cell": "A1", "replace": "{value.__class__}", "expand_variables": True}]},
            {"pdf_filename": {"mode": "template", "template": "{missing}"}},
            {"pdf_filename": {"mode": "template", "template": "{sheet!r}"}},
            {"pdf_filename": {"mode": "template", "template": "{value}", "fields": {"value": "A1"}}},
            {"variables": {"sheet": "reserved"}},
            {"variables": {"x": 123}},
            {"file_selection": {"recursive": 1}},
            {"sheet_selection": {"exclude": "Lookup"}},
            {"cell_updates": [{"cell": "A1", "substitute": {"old": "", "new": "x"}}]},
            {"cell_updates": [{"cell": "A1", "prepend": ""}]},
            {"unknown": True},
        ]
        for raw in invalid:
            with self.subTest(raw=raw), self.assertRaises(BatchError):
                parse_config(raw)
        self.config.write_text('{"export_pdfs": true, "export_pdfs": false}')
        with self.assertRaisesRegex(BatchError, "Duplicate JSON key"):
            load_config(self.config)

    def test_cli_initialization_validation_inspection_and_redaction(self):
        self.make_book()
        stdout, stderr = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            self.assertEqual(main(["--config", str(self.config), "--init-config"]), 0)
            before = self.config.read_bytes()
            self.assertEqual(main(["--config", str(self.config), "--init-config"]), 2)
            self.assertEqual(self.config.read_bytes(), before)
            self.assertEqual(main(["--config", str(self.config), "--validate-config"]), 0)
        self.write_config({"cell_updates": [{"find": "Absent required label", "replace": "x"}]})
        with (
            patch("excel_batch.__main__.build_plan", side_effect=AssertionError("No planning")),
            patch("excel_batch.__main__.find_soffice", side_effect=AssertionError("No renderer")),
            contextlib.redirect_stdout(stdout := io.StringIO()),
        ):
            self.assertEqual(main(["--config", str(self.config), "--input", str(self.input), "--inspect", "--json"]), 0)
        inventory = json.loads(stdout.getvalue())
        self.assertEqual(inventory["workbooks"][0]["worksheets"][0]["name"], "Invoice A")
        self.assertTrue(inventory["workbooks"][0]["worksheets"][0]["selected"])
        self.write_config({
            "export_pdfs": False, "cell_updates": [{"cell": "B2", "replace": "{status}", "expand_variables": True}],
        })
        with contextlib.redirect_stdout(stdout := io.StringIO()):
            self.assertEqual(main(["--config", str(self.config), "--input", str(self.input), "--output", str(self.output),
                                   "--dry-run", "--redact-values", "--var", "status=private-value"]), 0)
        self.assertIn("values hidden", stdout.getvalue())
        self.assertNotIn("private-value", stdout.getvalue())
        self.assertFalse(self.output.exists())

    def test_repository_examples_and_schema(self):
        files = [ROOT / "config.example.json", *sorted((ROOT / "examples/configs").glob("*.json"))]
        for file in files:
            load_config(file)
        try:
            import jsonschema
        except ImportError:
            self.skipTest("Install optional development dependencies to check the JSON schema")
        schema = json.loads((ROOT / "schema/config.schema.json").read_text())
        jsonschema.Draft202012Validator.check_schema(schema)
        validator = jsonschema.Draft202012Validator(schema)
        for file in files + sorted((ROOT / "tests/fixtures").glob("*.json")):
            with self.subTest(file=file.name):
                validator.validate(json.loads(file.read_text(encoding="utf-8")))

    def test_real_libreoffice_generic_reporting(self):
        try:
            soffice = find_soffice()
        except ConversionError as exc:
            self.skipTest(str(exc))
        generate_reports(self.input)
        hashes = {p: digest(p) for p in self.input.rglob("*.xlsx")}
        config = load_config(ROOT / "examples/configs/batch-reporting.json",
                             {"period": "2031-Q2", "reviewer": "Example Reviewer"})
        plan = build_plan(self.input, config)
        self.assertEqual(counts(plan), (2, 3, 6))
        execute_batch(plan, config, self.output, soffice)
        pdf = self.output / "Region North/Client A/report/QC-1001_January_2031-Q2.pdf"
        self.assertTrue(pdf.is_file())
        text = "\n".join(page.extract_text() or "" for page in PdfReader(pdf).pages)
        self.assertIn("Approved - 2031-Q2", text)
        self.assertIn("Example Reviewer", text)
        self.assertNotIn("HIDDEN LOOKUP MARKER", text)
        self.assertEqual(hashes, {p: digest(p) for p in hashes})
