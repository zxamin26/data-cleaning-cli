"""
Regression test suite for cleaner.py.

Run directly:      python tests/test_cleaner.py
Run with pytest:    pytest tests/test_cleaner.py

Every test function builds its own fixtures in a temporary directory, so
this suite has no dependency on files left over from manual testing and
can be re-run safely at any time (e.g. after future changes to cleaner.py).

These tests exist specifically to catch the kind of regression AGENTS.md
warns about: broken formatting preservation, unselected columns silently
being altered, exact/near duplicates behaving unexpectedly, formulas being
treated as data, etc. If you touch cleaner.py, run this file before
shipping.
"""

import os
import sys
import tempfile
import shutil

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import cleaner as cl


# ---------------------------------------------------------------------------
# Fixture builders
# ---------------------------------------------------------------------------

def _build_formatted_workbook(path):
    """A realistic formatted XLSX: colored/bold header, borders, currency
    format, a text-formatted ID column (leading zeros), a formula cell,
    a deliberately-narrow column and a deliberately-wide one, mixed
    whitespace/unicode issues, one exact duplicate row, and missing values.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Customers"

    headers = ["Customer ID", "Full Name", "E-mail Address", "Phone Number",
               "Signup Date", "Revenue", "Notes"]

    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col, name in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=name)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = border

    rows = [
        ["000123", "  John Smith  ", "john@example.com", "+1 (555) 123-4567", "2023-01-15", 1200.50, "VIP"],
        ["000124", "Jane O\u2019Brien", "jane@example.com", "555-234-5678", "2023-02-20", 950.00, ""],
        ["000125", "Bob Jones", "bob[at]example.com", "12345", "2023-03-15", 15000.00, "outlier"],
        ["000123", "  John Smith  ", "john@example.com", "+1 (555) 123-4567", "2023-01-15", 1200.50, "VIP"],
        ["000126", "Alice White", "alice@example.com", "555-345-6789", "2023-05-11", None, "missing revenue"],
    ]
    for r, row in enumerate(rows, 2):
        for c, value in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.border = border
            if headers[c - 1] == "Revenue":
                cell.number_format = "$#,##0.00"
            if headers[c - 1] == "Customer ID":
                cell.number_format = "@"

    ws.cell(row=7, column=6, value="=SUM(F2:F6)")  # formula, isolated row
    ws.column_dimensions["B"].width = 8    # too narrow -> should expand
    ws.column_dimensions["G"].width = 45   # already generous -> should NOT shrink

    wb.save(path)


def _build_multisheet_workbook(path):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Data"
    ws1.append(["name", "value"])
    ws1.append(["  Alice  ", 10])
    ws1.append(["Bob", 20])
    ws2 = wb.create_sheet("Notes")
    ws2.append(["do not touch this sheet"])
    wb.save(path)


# ---------------------------------------------------------------------------
# Tests
# ---------------------------------------------------------------------------

def test_xlsx_formatting_preserved():
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "fixture.xlsx")
        out = os.path.join(tmp, "cleaned.xlsx")
        _build_formatted_workbook(src)

        summary = cl.clean_file(src, out, normalize_missing=True, remove_duplicates=True)
        wb = load_workbook(out)
        ws = wb.active

        assert ws.cell(1, 2).font.bold is True, "header lost bold styling"
        assert ws.cell(1, 2).fill.start_color.rgb in ("004472C4", "FF4472C4"), "header fill lost"
        assert "0.00" in (ws.cell(2, 6).number_format or ""), "revenue number format lost"
        assert ws.cell(2, 1).number_format == "@", "customer_id lost text format (leading-zero risk)"
        assert ws.column_dimensions["B"].width > 8, "narrow column was not expanded"
        assert ws.column_dimensions["G"].width >= 45, "wide column was incorrectly shrunk"
        assert ws.freeze_panes == "A2", "header freeze pane missing"
        assert summary["duplicates_removed"] == 1, "exact duplicate not removed"

        formula_found = any(
            isinstance(ws.cell(r, 6).value, str) and ws.cell(r, 6).value.startswith("=")
            for r in range(1, ws.max_row + 1)
        )
        assert formula_found, "formula cell was not preserved"


def test_formula_not_flagged_as_type_mismatch():
    """Regression test for a real bug caught during development: a formula
    cell's text was being scanned and flagged as a numeric type mismatch."""
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "fixture.xlsx")
        out = os.path.join(tmp, "cleaned.xlsx")
        _build_formatted_workbook(src)
        summary = cl.clean_file(src, out, normalize_missing=True, remove_duplicates=True)
        examples = summary.get("type_mismatch_examples", {}).get("revenue", [])
        assert not any(str(v).startswith("=") for v in examples), \
            "formula text leaked into type-mismatch diagnostics"


def test_selected_columns_are_protected():
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "fixture.xlsx")
        out = os.path.join(tmp, "cleaned.xlsx")
        _build_formatted_workbook(src)

        summary = cl.clean_file(src, out, selected_columns=["Full Name"])
        wb = load_workbook(out)
        ws = wb.active

        assert summary["protected_columns"] == 6
        assert ws.cell(2, 4).value == "+1 (555) 123-4567", "unselected column was altered"


def test_dry_run_writes_nothing():
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "fixture.xlsx")
        out = os.path.join(tmp, "would_be_output.xlsx")
        _build_formatted_workbook(src)

        summary = cl.clean_file(src, out, normalize_missing=True, dry_run=True)
        assert summary["dry_run"] is True
        assert not os.path.exists(out), "dry_run wrote a file to disk"
        assert "PREVIEW MODE" in cl.format_summary(summary)


def test_sheet_selection_leaves_other_sheets_untouched():
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "multi.xlsx")
        out = os.path.join(tmp, "multi_cleaned.xlsx")
        _build_multisheet_workbook(src)

        summary = cl.clean_file(src, out, sheet_name="Data")
        assert summary["sheet_processed"] == "Data"
        assert "Notes" in summary["workbook_sheets"]

        wb = load_workbook(out)
        assert wb["Notes"]["A1"].value == "do not touch this sheet"

        try:
            cl.clean_file(src, out, sheet_name="DoesNotExist")
            assert False, "expected ValueError for unknown sheet name"
        except ValueError:
            pass


def test_unicode_normalization():
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "fixture.xlsx")
        out = os.path.join(tmp, "cleaned.xlsx")
        _build_formatted_workbook(src)
        summary = cl.clean_file(src, out)
        assert summary["unicode_normalized"] > 0, "smart apostrophe in 'O\u2019Brien' was not normalized"


def test_csv_encoding_fallback():
    with tempfile.TemporaryDirectory() as tmp:
        path = os.path.join(tmp, "latin1.csv")
        with open(path, "wb") as f:
            f.write("name,city\n".encode("utf-8"))
            f.write("Jos\u00e9,S\u00e3o Paulo\n".encode("latin-1"))
        df = cl.read_file(path)
        assert df.iloc[0]["name"] == "Jos\u00e9"


def test_resolve_suggests_close_match():
    df = pd.DataFrame({"customer_email": [1], "phone_number": [2]})
    try:
        cl.resolve(df, ["custmer_email"])
        assert False, "expected ValueError"
    except ValueError as e:
        assert "did you mean" in str(e)


def test_type_mismatch_flagging():
    df = pd.DataFrame({
        "units_sold": ["10", "20", "abc", "30", "40", "50", "60", "70", "80", "90"],
        "customer_id": ["001", "002", "003", "004", "005", "006", "007", "008", "009", "010"],
    })
    mismatches, examples = cl._type_mismatches(df, list(df.columns))
    assert "units_sold" in mismatches
    assert "customer_id" not in mismatches, "ID-like column should be excluded from type checks"


def test_correlation_matrix():
    df = pd.DataFrame({"a": [1, 2, 3, 4, 5], "b": [2, 4, 6, 8, 10]})
    corr = cl.correlation_matrix(df)
    assert abs(corr.loc["a", "b"] - 1.0) < 1e-6

    try:
        cl.correlation_matrix(pd.DataFrame({"a": [1, 2, 3], "c": ["x", "y", "z"]}))
        assert False, "expected ValueError for <2 numeric columns"
    except ValueError:
        pass


def test_group_aggregate():
    df = pd.DataFrame({"region": ["N", "N", "S"], "sales": [10, 20, 30]})
    grouped = cl.group_aggregate(df, ["region"], "sales", "sum")
    assert int(grouped.loc[grouped["region"] == "N", "sales_sum"].iloc[0]) == 30


def test_join_referential_integrity():
    with tempfile.TemporaryDirectory() as tmp:
        left_path = os.path.join(tmp, "left.csv")
        right_path = os.path.join(tmp, "right.csv")
        out_path = os.path.join(tmp, "joined.csv")
        pd.DataFrame({"id": [1, 2, 3, 4]}).to_csv(left_path, index=False)
        pd.DataFrame({"id": [1, 2, 2, 5]}).to_csv(right_path, index=False)

        result = cl.join_files(left_path, right_path, out_path, "id", how="left")
        assert len(result) == 4
        integrity = result[3]
        assert integrity["cardinality"] == "one_to_many"
        assert integrity["left_unmatched_keys"] >= 1
        assert "cardinality" in cl.format_join_summary(result)


def test_consolidate_categories_and_apply():
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "companies.csv")
        out = os.path.join(tmp, "companies_out.csv")
        pd.DataFrame({
            "company": ["USA Corp", "U.S.A. Corp", "United States Corp", "Other Inc"]
        }).to_csv(src, index=False)

        proposal = cl.consolidate_categories(src, None, "company", threshold=55)
        assert proposal["clusters"], "expected at least one cluster of similar names"

        result = cl.apply_category_mapping(src, out, "company", proposal["mapping"])
        assert result["unique_after"] < result["unique_before"]


def test_find_near_duplicates_is_diagnostic_only():
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "fixture.xlsx")
        _build_formatted_workbook(src)
        original_bytes = open(src, "rb").read()

        result = cl.find_near_duplicates(src, columns=["Full Name"], threshold=70)
        assert "groups_found" in result
        assert open(src, "rb").read() == original_bytes, \
            "find_near_duplicates must never modify the source file"


def test_discord_bot_call_pattern_still_works():
    """discord_bot.py calls clean_file(input_path, output_path) with only
    two positional arguments. This must keep working exactly as-is."""
    with tempfile.TemporaryDirectory() as tmp:
        src = os.path.join(tmp, "fixture.xlsx")
        out = os.path.join(tmp, "cleaned.xlsx")
        _build_formatted_workbook(src)
        summary = cl.clean_file(src, out)
        assert summary["dry_run"] is False
        assert os.path.exists(out)


# ---------------------------------------------------------------------------
# Standalone runner (so this also works without pytest installed)
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    tests = [(name, fn) for name, fn in list(globals().items())
             if name.startswith("test_") and callable(fn)]

    failures = []
    for name, fn in tests:
        try:
            fn()
            print(f"[PASS] {name}")
        except AssertionError as e:
            failures.append(name)
            print(f"[FAIL] {name}: {e}")
        except Exception as e:
            failures.append(name)
            print(f"[ERROR] {name}: {type(e).__name__}: {e}")

    print()
    if failures:
        print(f"{len(failures)} of {len(tests)} test(s) failed:")
        for name in failures:
            print(" -", name)
        sys.exit(1)
    else:
        print(f"All {len(tests)} tests passed.")
