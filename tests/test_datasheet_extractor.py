import io
import logging
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from datasheet_extractor import (
    Issue,
    build_parser,
    extract_pdf,
    log_quality_issues,
    write_outputs,
)


PROJECT_DIR = Path(__file__).resolve().parents[1]
SAMPLE_PDF = PROJECT_DIR / "data" / "MAX14821.pdf"


class Max14821ExtractionTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        logger = logging.getLogger("datasheet_extractor_test")
        logger.handlers.clear()
        logger.addHandler(logging.NullHandler())
        cls.result = extract_pdf(SAMPLE_PDF, logger)

    def dc_item(self, parameter: str, condition_fragment: str | None = None):
        matches = [
            item
            for item in self.result["dc_electrical_characteristics"]["items"]
            if item["parameter"] == parameter
            and (
                condition_fragment is None
                or condition_fragment in (item["conditions"] or "")
            )
        ]
        self.assertEqual(
            len(matches),
            1,
            f"Expected one DC item for {parameter!r}, got {len(matches)}",
        )
        return matches[0]

    def absolute_item(self, parameter: str):
        matches = [
            item
            for item in self.result["absolute_maximum_ratings"]["items"]
            if item["parameter"] == parameter
        ]
        self.assertEqual(
            len(matches),
            1,
            f"Expected one absolute rating for {parameter!r}, got {len(matches)}",
        )
        return matches[0]

    def test_sections_and_counts(self):
        self.assertEqual(self.result["quality"]["errors"], [])
        self.assertEqual(
            self.result["absolute_maximum_ratings"]["pages"], [3]
        )
        self.assertEqual(
            self.result["dc_electrical_characteristics"]["pages"], [4, 5, 6]
        )
        self.assertEqual(
            self.result["quality"]["absolute_rating_count"], 19
        )
        self.assertEqual(
            self.result["quality"]["dc_characteristic_count"], 53
        )

    def test_absolute_vcc_range(self):
        item = self.absolute_item("VCC")
        self.assertEqual(item["limits"]["minimum"]["value"], -40)
        self.assertEqual(item["limits"]["maximum"]["value"], 40)
        self.assertEqual(item["unit"]["symbol"], "V")

    def test_absolute_relative_limit_is_machine_readable(self):
        item = self.absolute_item("V5")
        self.assertEqual(item["limits"]["minimum"]["value"], -0.3)
        self.assertEqual(
            item["limits"]["maximum"]["expression"],
            "min((VLDOIN + 0.3), +6)",
        )
        self.assertEqual(
            item["limits"]["maximum"]["referenced_symbols"], ["VLDOIN"]
        )

    def test_dc_min_typ_max_assignment(self):
        item = self.dc_item("VCC Undervoltage-Lockout Threshold")
        self.assertEqual(item["limits"]["minimum"]["value"], 6)
        self.assertEqual(item["limits"]["typical"]["value"], 7.4)
        self.assertEqual(item["limits"]["maximum"]["value"], 9)

    def test_subscripted_relative_values(self):
        item = self.dc_item("C/Q Driver Output-Voltage High")
        self.assertEqual(item["limits"]["minimum"]["expression"], "VCC - 3")
        self.assertEqual(item["limits"]["typical"]["expression"], "VCC - 1.3")
        self.assertIsNone(item["limits"]["maximum"])

    def test_merged_rows_do_not_leak_values(self):
        first = self.dc_item("V5 Load Regulation", "ILOAD < 10mA")
        second = self.dc_item("V5 Load Regulation", "ILOAD < 30mA")
        self.assertEqual(first["limits"]["typical"]["value"], 0.8)
        self.assertEqual(second["limits"]["typical"]["value"], 0.8)
        self.assertEqual(first["limits"]["typical"]["raw"], "0.8")

    def test_continuation_page_keeps_category(self):
        item = self.dc_item("DO Driver Output-Voltage High")
        self.assertEqual(item["category"], "24V INTERFACE")
        self.assertIn("9V ≤ VCC ≤ 36V", item["conditions"])

    def test_xlsx_cli_options(self):
        parser = build_parser()
        self.assertEqual(parser.parse_args([]).output_format, "json")
        self.assertEqual(
            parser.parse_args(["--format", "xlsx"]).output_format, "xlsx"
        )
        self.assertEqual(parser.parse_args(["--xlsx"]).output_format, "both")

    def test_xlsx_workbook_structure_and_numeric_cells(self):
        logger = logging.getLogger("xlsx_export_test")
        logger.handlers.clear()
        logger.addHandler(logging.NullHandler())
        with tempfile.TemporaryDirectory() as directory:
            pdf_path = Path(directory) / "sample.pdf"
            outputs = write_outputs(pdf_path, self.result, "xlsx", logger)
            self.assertEqual(
                outputs, [pdf_path.with_suffix(".xlsx").resolve()]
            )
            with ZipFile(outputs[0]) as archive:
                names = set(archive.namelist())
                self.assertIn("xl/workbook.xml", names)
                self.assertIn("xl/worksheets/sheet2.xml", names)
                workbook = archive.read("xl/workbook.xml").decode("utf-8")
                absolute = archive.read(
                    "xl/worksheets/sheet2.xml"
                ).decode("utf-8")
                shared_strings = archive.read(
                    "xl/sharedStrings.xml"
                ).decode("utf-8")
                self.assertIn('name="Absolute Maximum"', workbook)
                self.assertIn('<v>-40</v>', absolute)
                self.assertIn(
                    "min((VLDOIN + 0.3), +6)", shared_strings
                )

    def test_quality_warning_is_logged_with_debug_context(self):
        stream = io.StringIO()
        logger = logging.getLogger("quality_issue_log_test")
        logger.handlers.clear()
        logger.setLevel(logging.DEBUG)
        handler = logging.StreamHandler(stream)
        logger.addHandler(handler)

        log_quality_issues(
            [
                Issue(
                    code="glyph_repair",
                    message="Extracted Q50mA was interpreted as ±50mA.",
                    page=3,
                    section="absolute_maximum_ratings",
                )
            ],
            [],
            logger,
        )

        output = stream.getvalue()
        self.assertIn("Quality warning", output)
        self.assertIn("code=glyph_repair", output)
        self.assertIn("section=absolute_maximum_ratings", output)
        self.assertIn("page=3", output)
        self.assertIn("Q50mA was interpreted as ±50mA", output)


if __name__ == "__main__":
    unittest.main()
