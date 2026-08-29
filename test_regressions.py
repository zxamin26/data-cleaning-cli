import csv
import tempfile
import time
import unittest
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

from cleaner import clean_file, detect_types, inspect_file
from extractor import extract_to_table


class RegressionTests(unittest.TestCase):
    def test_date_column_no_string_dtype_crash_and_normalizes(self):
        with tempfile.TemporaryDirectory() as td:
            src, out = Path(td) / "dates.csv", Path(td) / "cleaned.csv"
            with src.open("w", newline="", encoding="utf-8") as f:
                csv.writer(f).writerows(
                    [
                        ["DOB"],
                        ["31/12/1962"],
                        ["1963-01-02"],
                        ["01-03-1964"],
                    ]
                )
            summary = clean_file(src, out)
            values = pd.read_csv(out)["dob"].tolist()
            self.assertEqual(values, ["1962-12-31", "1963-01-02", "1964-01-03"])
            self.assertEqual(summary["date_columns"], ["dob"])

    def test_full_xlsx_row_deletion_keeps_values_aligned(self):
        with tempfile.TemporaryDirectory() as td:
            src, out = Path(td) / "source.xlsx", Path(td) / "cleaned.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["Name", "Value"])
            ws.append(["First", 1])
            ws.append(["Duplicate", 2])
            ws.append(["Duplicate", 2])
            ws.append(["Last", 3])
            wb.save(src)

            summary = clean_file(src, out)
            ws = load_workbook(out, data_only=False).active
            self.assertEqual(summary["duplicates_removed"], 1)
            self.assertEqual(
                [ws.cell(r, 1).value for r in range(2, 5)],
                ["First", "Duplicate", "Last"],
            )
            self.assertEqual(
                [ws.cell(r, 2).value for r in range(2, 5)],
                [1, 2, 3],
            )

    def test_selected_columns_protect_unselected_values_and_styles(self):
        with tempfile.TemporaryDirectory() as td:
            src, out = Path(td) / "source.xlsx", Path(td) / "cleaned.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["Name", "Phone", "Amount"])
            ws.append(["  Ada  ", "+1 555 123 4567", 12.5])
            ws[1][2].fill = PatternFill("solid", fgColor="1F4E78")
            ws[1][2].font = Font(bold=True, color="FFFFFF")
            ws.column_dimensions["C"].width = 21
            wb.save(src)

            summary = clean_file(src, out, selected_columns=["Name"])
            ws = load_workbook(out, data_only=False).active
            self.assertEqual(ws["A2"].value, "Ada")
            self.assertEqual(ws["B2"].value, "+1 555 123 4567")
            self.assertEqual(ws["C2"].value, 12.5)
            self.assertEqual(ws.column_dimensions["C"].width, 21)
            self.assertTrue(ws["C1"].font.bold)
            self.assertEqual(summary["protected_columns"], 2)

    def test_inspect_detects_named_phone_and_date_columns(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "inspect.csv"
            with src.open("w", newline="", encoding="utf-8") as f:
                csv.writer(f).writerows(
                    [
                        ["Phone Number", "DOB"],
                        ["+91 9876543210", "31/12/1990"],
                        ["12", "01/01/1991"],
                    ]
                )
            info = inspect_file(src)
            self.assertEqual(info["schema"]["Phone Number"]["type"], "phone")
            self.assertEqual(info["schema"]["DOB"]["type"], "date")

    def test_large_selected_clean_finishes_reasonably(self):
        with tempfile.TemporaryDirectory() as td:
            src, out = Path(td) / "large.xlsx", Path(td) / "cleaned.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append([f"Col {i}" for i in range(80)])
            for row in range(1001):
                ws.append([f" value {row} " if i == 5 else row + i for i in range(80)])
            wb.save(src)

            started = time.perf_counter()
            clean_file(src, out, selected_columns=["Col 5"])
            elapsed = time.perf_counter() - started
            self.assertLess(elapsed, 10.0)

    def test_extractor_preserves_three_columns_when_ocr_merges_a_row(self):
        from PIL import Image, ImageDraw, ImageFont

        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            image = td / "table.png"
            output = td / "extracted.csv"
            font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 34)
            img = Image.new("RGB", (1000, 250), "white")
            draw = ImageDraw.Draw(img)
            for i, line in enumerate(
                [
                    "Name      Age      City",
                    "Alice     21       Srinagar",
                    "Bob       34       Delhi",
                    "Charlie   29       Jammu",
                ]
            ):
                draw.text((30, 20 + i * 55), line, fill="black", font=font)
            img.save(image)

            summary = extract_to_table(str(image), str(output))
            frame = pd.read_csv(output)
            self.assertEqual(summary["columns_detected"], 3)
            self.assertEqual(frame.iloc[-1].tolist(), ["Charlie", 29, "Jammu"])


if __name__ == "__main__":
    unittest.main()
