"""Core data-cleaning, validation, transformation, and XLSX-preservation engine."""

from __future__ import annotations

import os
import re
import unicodedata
from datetime import date, datetime
from time import perf_counter

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries

try:
    from rapidfuzz import fuzz as _rf_fuzz

    def _similarity(a, b):
        return _rf_fuzz.ratio(a, b)
except ImportError:  # pragma: no cover - exercised only when rapidfuzz is absent
    import difflib

    def _similarity(a, b):
        return difflib.SequenceMatcher(None, a, b).ratio() * 100

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
PHONE_RE = re.compile(r"^[\d\s\-\+\(\)\.]+$")
MISSING_TOKENS = {"", "na", "n/a", "null", "none", "nil", "-", "--", "unknown"}
DATE_NAMES = ("date", "dob", "birth", "created", "updated")
DATE_FORMATS = {
    "DMY": "%d-%m-%Y",
    "MDY": "%m-%d-%Y",
    "YMD": "%Y-%m-%d",
}

EXCEL_DATE_FORMATS = {
    "DMY": "dd-mm-yyyy",
    "MDY": "mm-dd-yyyy",
    "YMD": "yyyy-mm-dd",
}

# Typographic characters that NFKC normalization does not canonicalize on its
# own (smart quotes/dashes are distinct code points, not compatibility forms
# of ASCII ones). Applied before NFKC so width/ligature forms are also caught.
TYPOGRAPHIC_MAP = str.maketrans(
    {
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2013": "-",
        "\u2014": "-",
        "\u2026": "...",
        "\u00a0": " ",
        "\u200b": "",
        "\ufeff": "",
    }
)

NUMERIC_LIKE_RE = re.compile(r"^[+-]?(\d+(\.\d+)?|\d{1,3}(,\d{3})+(\.\d+)?)$")
ID_NAME_HINTS = ("id", "zip", "postal", "code", "sku", "account", "invoice")

CSV_ENCODINGS = ("utf-8", "utf-8-sig", "cp1252", "latin-1")


def _read_csv_with_fallback(path):
    last_error = None
    for encoding in CSV_ENCODINGS:
        try:
            return pd.read_csv(path, encoding=encoding)
        except (UnicodeDecodeError, UnicodeError) as exc:
            last_error = exc
            continue
    raise ValueError(
        f"Could not read {path} with any common encoding "
        f"({', '.join(CSV_ENCODINGS)}). Original error: {last_error}"
    )


def read_file(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return _read_csv_with_fallback(path)
    if ext in (".xlsx", ".xls"):
        try:
            return pd.read_excel(path)
        except ImportError as exc:
            if ext == ".xls":
                raise ValueError(
                    "Reading .xls files requires the 'xlrd' package. "
                    "Run: python -m pip install xlrd"
                ) from exc
            raise
    raise ValueError(f"Unsupported file type: {ext}")


def write_file(df, path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        df.to_csv(path, index=False)
    elif ext in (".xlsx", ".xls"):
        df.to_excel(path, index=False)
    else:
        raise ValueError("Output must be .csv or .xlsx")


def resolve(df, cols):
    lookup = {str(c).strip().lower(): c for c in df.columns}
    out = []
    for value in cols:
        key = str(value).strip().lower()
        if key not in lookup:
            suggestion, best_score = None, 0
            for candidate_key, candidate_col in lookup.items():
                score = _similarity(key, candidate_key)
                if score > best_score:
                    best_score, suggestion = score, candidate_col
            if suggestion is not None and best_score >= 60:
                raise ValueError(f'Column not found: "{value}" (did you mean "{suggestion}"?)')
            raise ValueError(f"Column not found: {value}")
        if lookup[key] not in out:
            out.append(lookup[key])
    return out


def std_name(column):
    column = re.sub(r"\s+", "_", str(column).strip())
    return re.sub(r"[^\w]", "", column).lower() or "unnamed_column"


def standardize_headers(df, selected=None):
    selected = list(df.columns) if selected is None else selected
    used = {str(c) for c in df.columns if c not in selected}
    rename, changes = {}, []

    for old in selected:
        base = std_name(old)
        new = base
        count = 2
        while new in used:
            new = f"{base}_{count}"
            count += 1
        used.add(new)
        rename[old] = new
        if str(old) != new:
            changes.append(f'"{old}" -> "{new}"')

    return df.rename(columns=rename), changes, [rename.get(c, c) for c in selected]


def _normalize_typography(value):
    """Fix common copy-paste/export artifacts: smart quotes, en/em dashes,
    non-breaking spaces, zero-width characters, and full-width/ligature forms
    (via NFKC). This is cosmetic normalization, not a full mojibake repair —
    it will not fix double-encoded UTF-8/Latin-1 text."""
    if not isinstance(value, str) or not value:
        return value
    text = value.translate(TYPOGRAPHIC_MAP)
    return unicodedata.normalize("NFKC", text)


def _type_mismatches(df, columns):
    """Flag columns that are mostly one shape (numeric-looking) but contain a
    minority of values that don't fit — diagnostic only, nothing is changed.
    Columns whose name suggests an identifier (id/zip/sku/account/...) are
    skipped, since those are legitimately non-numeric even when digit-heavy."""
    mismatches, examples = {}, {}
    for column in columns:
        if column not in df or pd.api.types.is_numeric_dtype(df[column]):
            continue
        if any(hint in str(column).lower() for hint in ID_NAME_HINTS):
            continue

        values = df[column].dropna().astype(str)
        values = values[values.str.strip() != ""]
        # Formula text (e.g. "=SUM(F2:F10)") is not a data-entry error and
        # must never be flagged/cleaned as if it were ordinary user data.
        values = values[~values.str.startswith("=")]
        if len(values) < 5:
            continue

        numeric_mask = values.str.match(NUMERIC_LIKE_RE)
        numeric_ratio = numeric_mask.mean()
        if 0.85 <= numeric_ratio < 1.0:
            bad_mask = ~numeric_mask
            bad = int(bad_mask.sum())
            if bad:
                mismatches[column] = bad
                examples[column] = values[bad_mask].head(3).tolist()

    return mismatches, examples


def detect_types(df):
    result = {}
    for column in df.columns:
        values = df[column].dropna()
        if not len(values):
            result[column] = "empty"
        elif pd.api.types.is_numeric_dtype(values):
            result[column] = "number"
        else:
            text = values.astype(str)
            if text.str.match(EMAIL_RE).mean() > 0.7:
                result[column] = "email"
            elif text.str.match(r"^\d{1,4}[/\-.]\d{1,2}[/\-.]\d{1,4}$").mean() > 0.7:
                result[column] = "date"
            else:
                name = str(column).lower()
                phone_like = text.str.match(r"^\+?[\d\s\-\(\)\.]{7,}$").mean()
                named_date = any(token in name for token in DATE_NAMES)
                named_phone = any(token in name for token in ("phone", "mobile", "tel", "contact"))
                if named_phone and phone_like >= 0.5:
                    result[column] = "phone"
                elif phone_like > 0.7:
                    result[column] = "phone"
                else:
                    result[column] = "text"
    return result


def inspect_file(path):
    """Return a compact schema/missing-data inspection used by external clients too."""
    df = read_file(path)
    types = detect_types(df)
    return {
        "rows": len(df),
        "columns": len(df.columns),
        "schema": {
            str(column): {
                "type": types[column],
                "missing": int(df[column].isna().sum()),
            }
            for column in df.columns
        },
    }


def _summary(df, selected):
    return {
        "rows_before": len(df),
        "cols_before": len(df.columns),
        "selected_columns": selected,
        "empty_rows_removed": 0,
        "empty_columns_removed": 0,
        "duplicates_removed": 0,
        "columns_renamed": [],
        "whitespace_cleaned": 0,
        "unicode_normalized": 0,
        "unicode_by_column": {},
        "missing_tokens_normalized": 0,
        "date_columns": [],
        "missing": {},
        "missing_percent": {},
        "invalid_emails": {},
        "invalid_phones": {},
        "phone_examples": {},
        "email_examples": {},
        "outliers": {},
        "type_mismatches": {},
        "type_mismatch_examples": {},
        "whitespace_by_column": {},
        "protected_columns": 0,
        "dry_run": False,
    }


def _clean_dates(df, columns, excel_dates=False, date_format="YMD" ):
    changed = []
    for column in columns:
        if column not in df:
            continue
        series = df[column]
        if not (
            series.dtype == "object"
            or pd.api.types.is_string_dtype(series)
            or pd.api.types.is_datetime64_any_dtype(series)
        ):
            continue

        strings = series.dropna().astype(str)
        if not len(strings):
            continue

        looks = strings.str.match(r"^\d{1,4}[/\-.]\d{1,2}[/\-.]\d{1,4}$").mean()
        named = any(token in str(column).lower() for token in DATE_NAMES)
        if looks <= 0.6 and not (named and looks > 0.3):
            continue

        parsed = pd.to_datetime(strings, errors="coerce", format="mixed")
        if parsed.notna().sum() / len(strings) <= 0.7:
            continue

        if excel_dates:
            converted = pd.Series(index=df.index, dtype="object")
            for index, value in parsed.items():
                if not pd.isna(value):
                    converted.at[index] = value.to_pydatetime()
        else:
            converted = pd.Series(pd.NA, index=df.index, dtype="string")
            converted.loc[parsed.index] = parsed.dt.strftime(DATE_FORMATS[date_format])

        # Assign the full column in one operation. This avoids mixing Python
        # datetime objects into a pandas StringDtype column.
        df[column] = converted
        changed.append(column)

    return changed


def _quality(summary):
    rows = max(summary["rows_after"], 1)
    missing = sum(summary["missing"].values())
    invalid = sum(summary["invalid_emails"].values()) + sum(summary["invalid_phones"].values())
    outliers = sum(summary["outliers"].values())
    return max(
        0,
        round(
            100
            - min(35, missing / rows * 35)
            - min(25, invalid / rows * 25)
            - min(15, outliers / rows * 15)
        ),
    )


def _clean_dataframe(
    df,
    selected_columns=None,
    normalize_missing=False,
    excel_dates=False,
    total_columns=None,
    timings=None,
    remove_duplicates=False,
    date_format="YMD"
):
    timings = timings if timings is not None else {}
    summary = _summary(df, selected_columns)

    if selected_columns is None:
        stage = perf_counter()
        old = len(df)
        df = df.dropna(how="all")
        summary["empty_rows_removed"] = old - len(df)

        old = len(df.columns)
        df = df.dropna(axis=1, how="all")
        summary["empty_columns_removed"] = old - len(df.columns)

        df, summary["columns_renamed"], active = standardize_headers(df)
        timings["scope_and_empty_cleanup"] = perf_counter() - stage

        stage = perf_counter()
        if remove_duplicates:
            old = len(df)
            df = df.drop_duplicates()
            summary["duplicates_removed"] = old - len(df)
        else:
            summary["duplicates_removed"] = 0
        timings["duplicate_detection"] = perf_counter() - stage
    else:
        stage = perf_counter()
        active = resolve(df, selected_columns)
        summary["protected_columns"] = (
            total_columns if total_columns is not None else len(df.columns)
        ) - len(active)
        df, summary["columns_renamed"], active = standardize_headers(df, active)
        timings["scope_and_empty_cleanup"] = perf_counter() - stage
        timings["duplicate_detection"] = 0.0

    stage = perf_counter()
    for column in active:
        if df[column].dtype == "object" or pd.api.types.is_string_dtype(df[column]):
            before = df[column].astype("string")
            df[column] = df[column].map(
                lambda value: value.strip() if isinstance(value, str) else value
            )
            changed = int((before != df[column].astype("string")).fillna(False).sum())
            summary["whitespace_cleaned"] += changed
            if changed:
                summary["whitespace_by_column"][column] = changed
    timings["whitespace_cleaning"] = perf_counter() - stage

    stage = perf_counter()
    for column in active:
        if df[column].dtype == "object" or pd.api.types.is_string_dtype(df[column]):
            before = df[column].astype("string")
            df[column] = df[column].map(
                lambda value: _normalize_typography(value) if isinstance(value, str) else value
            )
            changed = int((before != df[column].astype("string")).fillna(False).sum())
            summary["unicode_normalized"] += changed
            if changed:
                summary["unicode_by_column"][column] = changed
    timings["unicode_normalization"] = perf_counter() - stage

    stage = perf_counter()
    if normalize_missing:
        for column in active:
            if df[column].dtype == "object" or pd.api.types.is_string_dtype(df[column]):
                before_missing = int(df[column].isna().sum())
                df[column] = df[column].map(
                    lambda value: (
                        pd.NA
                        if isinstance(value, str)
                        and value.strip().lower() in MISSING_TOKENS
                        else value
                    )
                )
                summary["missing_tokens_normalized"] += int(
                    df[column].isna().sum() - before_missing
                )
    timings["missing_value_normalization"] = perf_counter() - stage

    stage = perf_counter()
    summary["date_columns"] = _clean_dates(df, active, excel_dates,date_format)
    timings["date_normalization"] = perf_counter() - stage

    stage = perf_counter()
    missing = df[active].isna().sum()
    missing = missing[missing > 0]
    summary["missing"] = missing.astype(int).to_dict()
    summary["missing_percent"] = {
        column: round(count / max(len(df), 1) * 100, 1)
        for column, count in summary["missing"].items()
    }
    timings["missing_value_reporting"] = perf_counter() - stage

    stage = perf_counter()
    for column in active:
        values = df[column].dropna().astype(str)

        if len(values) and (
            "email" in str(column).lower()
            or values.str.contains("@", regex=False).mean() > 0.5
        ):
            bad_mask = ~values.map(lambda value: bool(EMAIL_RE.match(value)))
            bad = int(bad_mask.sum())
            if bad:
                summary["invalid_emails"][column] = bad
                summary["email_examples"][column] = values[bad_mask].head(3).tolist()

        if len(values) and any(
            token in str(column).lower()
            for token in ("phone", "mobile", "tel", "contact")
        ):
            def bad_phone(value):
                digits = sum(char.isdigit() for char in value)
                return not bool(PHONE_RE.match(value)) or not 7 <= digits <= 15

            bad_mask = values.map(bad_phone)
            bad = int(bad_mask.sum())
            if bad:
                summary["invalid_phones"][column] = bad
                summary["phone_examples"][column] = values[bad_mask].head(3).tolist()

        if pd.api.types.is_numeric_dtype(df[column]) and df[column].dropna().size >= 5:
            values = df[column].dropna()
            q1, q3 = values.quantile(0.25), values.quantile(0.75)
            iqr = q3 - q1
            if iqr:
                count = int(
                    ((values < q1 - 1.5 * iqr) | (values > q3 + 1.5 * iqr)).sum()
                )
                if count:
                    summary["outliers"][column] = count

    timings["validation_and_outliers"] = perf_counter() - stage

    stage = perf_counter()
    summary["type_mismatches"], summary["type_mismatch_examples"] = _type_mismatches(df, active)
    timings["type_mismatch_scan"] = perf_counter() - stage

    stage = perf_counter()
    summary["rows_after"], summary["cols_after"] = df.shape
    summary["detected_types"], summary["quality_score"] = detect_types(df[active]), _quality(summary)
    timings["quality_scoring"] = perf_counter() - stage

    return df, summary


def _worksheet_headers(ws, max_column):
    return [
        ws.cell(1, column).value
        if ws.cell(1, column).value is not None
        else f"unnamed_{column}"
        for column in range(1, max_column + 1)
    ]


def _worksheet_dataframe(ws, max_row, max_column):
    """Read an XLSX worksheet without ws[row] scans."""
    headers = _worksheet_headers(ws, max_column)
    data = [
        [ws.cell(row=row, column=column).value for column in range(1, max_column + 1)]
        for row in range(2, max_row + 1)
    ]
    return pd.DataFrame(data, columns=headers)


def _selected_worksheet_dataframe(ws, selected_columns, max_row, max_column):
    headers = _worksheet_headers(ws, max_column)
    header_frame = pd.DataFrame(columns=headers)
    active = resolve(header_frame, selected_columns)
    positions = {header: index + 1 for index, header in enumerate(headers)}
    data = {
        header: [
            ws.cell(row=row, column=positions[header]).value
            for row in range(2, max_row + 1)
        ]
        for header in active
    }
    return pd.DataFrame(data), headers, positions


def _formula_rows(ws, max_row, max_column):
    """Return original zero-based row indices containing formulas."""
    formula_indices = set()
    for row in range(2, max_row + 1):
        for column in range(1, max_column + 1):
            value = ws.cell(row=row, column=column).value
            if isinstance(value, str) and value.startswith("="):
                formula_indices.add(row - 2)
                break
    return formula_indices


def _delete_removed(
    ws,
    original,
    cleaned,
    selected_columns,
    original_max_row,
    original_max_column,
    formula_indices,
):
    if selected_columns is not None:
        return formula_indices

    keep_indices = set(cleaned.index) | formula_indices

    for row in range(original_max_row, 1, -1):
        original_index = row - 2
        if original_index not in keep_indices and original_index not in formula_indices:
            ws.delete_rows(row)

    for column in range(original_max_column, 0, -1):
        # Preserve columns that contain formulas even if their pandas data appears empty.
        if column > len(original.columns):
            continue
        if not original.iloc[:, column - 1].notna().any():
            ws.delete_cols(column)

    return formula_indices


def _current_row_for_original_index(original_index, row_map):
    return row_map.get(original_index)


def _write_back(
    ws,
    original,
    cleaned,
    positions=None,
    original_max_row=None,
    retained_indices=None,
    date_format="YMD",
):
    """Write only changed values while retaining the original Cell/style."""
    old_to_new = dict(zip(original.columns, cleaned.columns))

    if positions is None:
        positions = {
            ws.cell(1, column).value: column
            for column in range(1, ws.max_column + 1)
        }

    if retained_indices is None:
        retained_indices = list(cleaned.index)

    row_map = {
        original_index: offset + 2
        for offset, original_index in enumerate(retained_indices)
    }

    for old, new in old_to_new.items():
        column = positions.get(old)
        if not column:
            continue

        header_cell = ws._cells.get((1, column))
        if header_cell is None:
            header_cell = ws.cell(1, column)
        if header_cell.value != new:
            header_cell.value = new

        old_values = original[old].reindex(cleaned.index).to_numpy(dtype=object)
        new_values = cleaned[new].to_numpy(dtype=object)

        # Compare in Python over the already-materialized arrays. Openpyxl is
        # touched only for cells that actually changed.
        for offset, (old_value, new_value) in enumerate(
            zip(old_values, new_values)
        ):
            old_missing = pd.isna(old_value)
            new_missing = pd.isna(new_value)

            if old_missing and new_missing:
                continue

            equal = False
            if not old_missing and not new_missing:
                try:
                    equal = bool(old_value == new_value)
                except (TypeError, ValueError):
                    equal = False

            if equal:
                continue

            original_index = cleaned.index[offset]
            row = row_map.get(original_index)
            if row is None:
                continue

            if pd.isna(new_value):
                new_value = None

            # Existing Cell objects contain the original style. Reuse them.
            cell = ws._cells.get((row, column))
            if cell is None:
                cell = ws.cell(row=row, column=column)

            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue

            # Faster internal binding than the public .value setter; it still
            # assigns the correct Excel data type without touching style.
            cell._bind_value(new_value)

            if (
                isinstance(new_value, (datetime, date))
                and any(token in str(new).lower() for token in DATE_NAMES)
            ):
                cell.number_format = EXCEL_DATE_FORMATS[date_format]



def _adjust_widths(ws, columns=None, max_row=None, max_column=None):
    max_row = max_row if max_row is not None else ws.max_row
    max_column = max_column if max_column is not None else ws.max_column

    if max_row < 1 or max_column < 1:
        return []

    cols_to_check = list(columns) if columns is not None else list(range(1, max_column + 1))
    col_letters = {col: get_column_letter(col) for col in cols_to_check}

    # Pre-filter hidden columns
    visible_cols = {}
    for col, letter in col_letters.items():
        dim = ws.column_dimensions[letter]
        if not dim.hidden:
            visible_cols[col] = (letter, dim, dim.width or 13.0)

    if not visible_cols:
        return []

    # Sample top 50 rows instead of 500 for massive speed boost
    sample_max_row = min(max_row, 50)
    longest_widths = {col: 10 for col in visible_cols}

    # Fast contiguous pass over cell values
    for row in ws.iter_rows(min_row=1, max_row=sample_max_row, min_col=1, max_col=max_column):
        for col_idx, cell in enumerate(row, start=1):
            if col_idx in visible_cols and cell.value is not None:
                val_str = str(cell.value)
                val_len = max(len(line) for line in val_str.split('\n')) if '\n' in val_str else len(val_str)
                if val_len > longest_widths[col_idx]:
                    longest_widths[col_idx] = val_len

    expanded = []
    for col, (letter, dimension, original_width) in visible_cols.items():
        longest = longest_widths[col]
        proposed_width = min(max(longest + 2, 12), 60)
        if proposed_width > original_width:
            dimension.width = proposed_width
            expanded.append(letter)

    return expanded
        # --- REPLACEMENT END ---


def _refresh_structures(ws, data_range_changed=False):
    if ws.max_row < 1 or ws.max_column < 1:
        return

    data_ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    if data_range_changed:
        if ws.auto_filter.ref:
            ws.auto_filter.ref = data_ref
        for table in ws.tables.values():
            min_column, min_row, _, _ = range_boundaries(table.ref)
            if min_column == 1 and min_row == 1:
                table.ref = data_ref


def _ensure_freeze_pane(ws):
    if ws.freeze_panes is None and ws.max_row > 1:
        ws.freeze_panes = "A2"


def _clean_xlsx(input_path, output_path, selected_columns, normalize_missing, remove_duplicates=False, date_format="YMD", dry_run=False, sheet_name=None):
    timings = {}
    started = perf_counter()

    stage = perf_counter()
    workbook = load_workbook(input_path, data_only=False)
    timings["load_workbook"] = perf_counter() - stage

    stage = perf_counter()
    if sheet_name is not None:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"Sheet not found: {sheet_name}. Available sheets: {', '.join(workbook.sheetnames)}"
            )
        ws = workbook[sheet_name]
    else:
        ws = workbook.active
    sheet_names = workbook.sheetnames
    original_max_row = ws.max_row
    original_max_column = ws.max_column
    timings["sheet_discovery"] = perf_counter() - stage

    formula_indices = _formula_rows(ws, original_max_row, original_max_column) if selected_columns is None else set()

    if selected_columns is not None:
        stage = perf_counter()
        original, headers, positions = _selected_worksheet_dataframe(
            ws, selected_columns, original_max_row, original_max_column
        )
        timings["dataframe_creation"] = perf_counter() - stage

        stage = perf_counter()
        cleaned, summary = _clean_dataframe(
            original.copy(),
            selected_columns,
            normalize_missing,
            excel_dates=True,
            total_columns=len(headers),
            timings=timings,
            remove_duplicates=False,
            date_format=date_format,
        )
        timings["clean_selected_columns"] = perf_counter() - stage

        stage = perf_counter()
        _write_back(
            ws,
            original,
            cleaned,
            positions,
            original_max_row=original_max_row,
            retained_indices=list(range(len(original))),
            date_format=date_format,
        )
        timings["write_values_back"] = perf_counter() - stage

        stage = perf_counter()
        summary["widths_expanded"] = _adjust_widths(
            ws,
            [positions[column] for column in original.columns],
            max_row=original_max_row,
            max_column=original_max_column,
        )
        timings["column_width_handling"] = perf_counter() - stage
        summary["processed_columns"] = list(original.columns)
    else:
        stage = perf_counter()
        original = _worksheet_dataframe(ws, original_max_row, original_max_column)
        timings["dataframe_creation"] = perf_counter() - stage

        stage = perf_counter()
        cleaned, summary = _clean_dataframe(
            original.copy(), None, normalize_missing, excel_dates=True, timings=timings,
            remove_duplicates=remove_duplicates,date_format=date_format,
        )
        timings["clean_selected_columns"] = perf_counter() - stage

        stage = perf_counter()
        _delete_removed(
            ws,
            original,
            cleaned,
            None,
            original_max_row,
            original_max_column,
            formula_indices,
        )
        kept_indices = sorted(set(cleaned.index) | formula_indices)
        _write_back(
            ws,
            original,
            cleaned,
            original_max_row=original_max_row,
            retained_indices=kept_indices,
            date_format=date_format,
        )
        timings["write_values_back"] = perf_counter() - stage

        stage = perf_counter()
        summary["widths_expanded"] = _adjust_widths(ws)
        timings["column_width_handling"] = perf_counter() - stage
        summary["processed_columns"] = list(cleaned.columns)

    stage = perf_counter()
    _refresh_structures(ws, data_range_changed=selected_columns is None)
    timings["table_filter_preservation"] = perf_counter() - stage

    stage = perf_counter()
    _ensure_freeze_pane(ws)
    timings["freeze_pane_handling"] = perf_counter() - stage

    timings["style_preservation"] = 0.0
    timings["workbook_reconstruction"] = 0.0

    if not dry_run:
        stage = perf_counter()
        workbook.save(output_path)
        timings["save_workbook"] = perf_counter() - stage

        stage = perf_counter()
        check = load_workbook(output_path, data_only=False, read_only=True)
        valid = ws.title in check.sheetnames

        if valid:
            check_ws = check[ws.title]
            if selected_columns is None:
                expected_headers = list(cleaned.columns)
                actual_headers = [
                    check_ws.cell(1, column).value
                    for column in range(1, len(expected_headers) + 1)
                ]
                valid = actual_headers == expected_headers
            else:
                valid = all(
                    check_ws.cell(1, positions[old]).value == new
                    for old, new in zip(original.columns, cleaned.columns)
                )

        check.close()

        if not valid:
            raise ValueError("Validation failed: cleaned workbook could not be verified.")

        timings["reopen_validate"] = perf_counter() - stage
    else:
        timings["save_workbook"] = 0.0
        timings["reopen_validate"] = 0.0

    timings["total"] = perf_counter() - started

    summary.update(
        {
            "workbook_preserved": True,
            "sheet_processed": ws.title,
            "processed_sheets": [ws.title],
            "workbook_sheets": sheet_names,
            "output_format": "xlsx",
            "timings": timings,
            "dry_run": dry_run,
        }
    )
    return summary


def clean_file(input_path, output_path, selected_columns=None, normalize_missing=False, remove_duplicates=False,date_format="YMD", dry_run=False, sheet_name=None):
    if os.path.splitext(input_path)[1].lower() == ".xlsx":
        return _clean_xlsx(input_path, output_path, selected_columns, normalize_missing, remove_duplicates,date_format=date_format, dry_run=dry_run, sheet_name=sheet_name)

    cleaned, summary = _clean_dataframe(
        read_file(input_path), selected_columns, normalize_missing,
        remove_duplicates=remove_duplicates,date_format=date_format,
    )
    if not dry_run:
        write_file(cleaned, output_path)
    summary.update(
        {
            "workbook_preserved": False,
            "output_format": os.path.splitext(input_path)[1].lstrip("."),
            "dry_run": dry_run,
        }
    )
    return summary


def format_summary(summary):
    lines = []
    if summary.get("dry_run"):
        lines.append("PREVIEW MODE — no file was written. Re-run in save mode to apply these changes.")
        lines.append("")

    lines += [
        "Here's what I cleaned up:",
        f"- Scope: {'selected columns only' if summary['selected_columns'] is not None else 'entire dataset'}",
    ]

    if summary.get("protected_columns"):
        lines.append(f"- Protected: {summary['protected_columns']} unselected columns")
    if summary.get("sheet_processed"):
        lines.append(f"- Worksheet processed: {summary['sheet_processed']}")
    if summary.get("workbook_sheets") and len(summary["workbook_sheets"]) > 1:
        other_sheets = [s for s in summary["workbook_sheets"] if s != summary.get("sheet_processed")]
        if other_sheets:
            lines.append("- Other sheets preserved untouched: " + ", ".join(other_sheets))
    if summary.get("processed_columns"):
        lines.append("- Columns processed: " + ", ".join(map(str, summary["processed_columns"])))

    lines += [
        f"- Rows: {summary['rows_before']} -> {summary['rows_after']}",
        f"- Columns: {summary['cols_before']} -> {summary['cols_after']}",
    ]

    if summary["empty_rows_removed"]:
        lines.append(f"- Removed {summary['empty_rows_removed']} empty rows")
    if summary["empty_columns_removed"]:
        lines.append(f"- Removed {summary['empty_columns_removed']} empty columns")
    if summary["duplicates_removed"]:
        lines.append(f"- Removed {summary['duplicates_removed']} exact duplicate rows")
    if summary["columns_renamed"]:
        lines.append("- Column names standardized:\n  - " + "\n  - ".join(summary["columns_renamed"]))
    if summary["whitespace_cleaned"]:
        lines.append(
            "- Whitespace removed:\n  - "
            + "\n  - ".join(
                f"{column}: {count} cells"
                for column, count in summary["whitespace_by_column"].items()
            )
        )
    if summary.get("unicode_normalized"):
        lines.append(
            "- Typographic characters normalized (smart quotes, dashes, non-breaking spaces, etc.):\n  - "
            + "\n  - ".join(
                f"{column}: {count} cells"
                for column, count in summary["unicode_by_column"].items()
            )
        )
    if summary["date_columns"]:
        lines.append("- Standardized dates in: " + ", ".join(summary["date_columns"]))

    missing = ", ".join(
        f"{column} ({count}, {summary['missing_percent'][column]}%)"
        for column, count in summary["missing"].items()
    )
    lines.append("- Missing values: " + (missing or "none"))

    if summary["invalid_emails"]:
        lines.append(
            "- Possibly invalid emails:\n  - "
            + "\n  - ".join(
                f"{column}: {count} values; examples: {', '.join(map(str, summary['email_examples'][column]))}"
                for column, count in summary["invalid_emails"].items()
            )
        )
    if summary["invalid_phones"]:
        lines.append(
            "- Possibly invalid phone numbers:\n  - "
            + "\n  - ".join(
                f"{column}: {count} values; examples: {', '.join(map(str, summary['phone_examples'][column]))}"
                for column, count in summary["invalid_phones"].items()
            )
        )
    if summary["outliers"]:
        lines.append(
            "- Statistical outliers: "
            + ", ".join(f"{column} ({count})" for column, count in summary["outliers"].items())
        )
    if summary.get("type_mismatches"):
        lines.append(
            "- Possible type mismatches (column is mostly numeric-looking, these values aren't):\n  - "
            + "\n  - ".join(
                f"{column}: {count} values; examples: {', '.join(map(str, summary['type_mismatch_examples'][column]))}"
                for column, count in summary["type_mismatches"].items()
            )
        )

    if summary.get("workbook_preserved"):
        lines.append(
            "- Excel presentation preserved: styles, formats, widths, filters/tables, and freeze panes where applicable"
        )
    if summary.get("widths_expanded"):
        lines.append(
            "- Expanded columns only (never shrunk): " + ", ".join(summary["widths_expanded"])
        )

    if summary.get("timings"):
        labels = [
            ("Load workbook", "load_workbook"),
            ("Sheet discovery", "sheet_discovery"),
            ("Read dataframe", "dataframe_creation"),
            ("Clean selected cols", "clean_selected_columns"),
            ("Duplicate detection", "duplicate_detection"),
            ("Whitespace cleaning", "whitespace_cleaning"),
            ("Unicode normalization", "unicode_normalization"),
            ("Missing normalization", "missing_value_normalization"),
            ("Missing value report", "missing_value_reporting"),
            ("Date normalization", "date_normalization"),
            ("Validation / outliers", "validation_and_outliers"),
            ("Type mismatch scan", "type_mismatch_scan"),
            ("Quality scoring", "quality_scoring"),
            ("Workbook reconstruction", "workbook_reconstruction"),
            ("Write values back", "write_values_back"),
            ("Preserve styles", "style_preservation"),
            ("Restore widths", "column_width_handling"),
            ("Tables / filters", "table_filter_preservation"),
            ("Freeze panes", "freeze_pane_handling"),
            ("Save workbook", "save_workbook"),
            ("Validate output", "reopen_validate"),
        ]
        lines.append(
            "- Performance breakdown:\n  "
            + "\n  ".join(
                f"{label:.<24} {summary['timings'].get(key, 0.0):.2f}s"
                for label, key in labels
            )
            + f"\n  {'TOTAL':.<24} {summary['timings']['total']:.2f}s"
        )

    lines.append(f"- Data quality score: {summary['quality_score']}/100")
    return "\n".join(lines)


def format_merge_summary(summary):
    before, after, duplicates, columns = summary
    return (
        f"Merged {before} rows into {after} rows; removed {duplicates} exact duplicates. "
        f"Columns: {', '.join(map(str, columns))}"
    )


def find_replace(input_path, output_path, column, old, new):
    df = read_file(input_path)
    resolved = resolve(df, [column])[0]
    count = int(df[resolved].astype("string").eq(str(old)).sum())
    df[resolved] = df[resolved].replace(old, new)
    write_file(df, output_path)
    return count


def split_column(input_path, output_path, column, separator=",", new_names=None):
    df = read_file(input_path)
    resolved = resolve(df, [column])[0]
    pieces = df[resolved].astype("string").str.split(separator, expand=True)
    pieces.columns = (
        new_names
        if new_names
        else [f"{resolved}_{index + 1}" for index in range(pieces.shape[1])]
    )
    write_file(pd.concat([df.drop(columns=resolved), pieces], axis=1), output_path)
    return list(pieces.columns)


def combine_columns(input_path, output_path, columns, new_name, separator=" "):
    df = read_file(input_path)
    resolved = resolve(df, columns)
    df[new_name] = df[resolved].fillna("").astype(str).apply(
        lambda row: separator.join(value.strip() for value in row if value.strip()),
        axis=1,
    )
    write_file(df, output_path)
    return new_name


def convert_file(input_path, output_path):
    df = read_file(input_path)
    write_file(df, output_path)
    return len(df), len(df.columns)


def merge_files(paths, output_path):
    if len(paths) < 2:
        raise ValueError("Need at least 2 files.")

    frames = []
    for path in paths:
        frame = read_file(path).dropna(how="all").dropna(axis=1, how="all")
        frame, _, _ = standardize_headers(frame)
        frames.append(frame)

    output = pd.concat(frames, ignore_index=True, sort=False)
    before = len(output)
    output = output.drop_duplicates()
    write_file(output, output_path)

    return before, len(output), before - len(output), list(output.columns)


def _join_integrity(left_df, right_df, left_key, right_key):
    left_keys = left_df[left_key].dropna()
    right_keys = right_df[right_key].dropna()
    right_key_set = set(right_keys)
    left_key_set = set(left_keys)

    if left_keys.is_unique and right_keys.is_unique:
        cardinality = "one_to_one"
    elif left_keys.is_unique:
        cardinality = "one_to_many"
    elif right_keys.is_unique:
        cardinality = "many_to_one"
    else:
        cardinality = "many_to_many"

    return {
        "cardinality": cardinality,
        "left_unmatched_keys": int((~left_keys.isin(right_key_set)).sum()),
        "right_unmatched_keys": int((~right_keys.isin(left_key_set)).sum()),
        "left_key_nulls": int(left_df[left_key].isna().sum()),
        "right_key_nulls": int(right_df[right_key].isna().sum()),
    }


def join_files(left, right, output, key, how="left"):
    left_df, right_df = read_file(left), read_file(right)
    left_key = resolve(left_df, [key])[0]
    right_key = resolve(right_df, [key])[0]

    integrity = _join_integrity(left_df, right_df, left_key, right_key)

    output_df = left_df.merge(
        right_df,
        left_on=left_key,
        right_on=right_key,
        how=how,
        suffixes=("", "_right"),
    )
    write_file(output_df, output)
    return len(left_df), len(right_df), len(output_df), integrity


def format_join_summary(result):
    left_count, right_count, output_count, integrity = result
    lines = [f"{left_count} left rows + {right_count} right rows \u2192 {output_count} output rows."]
    lines.append(f"- Key cardinality: {integrity['cardinality'].replace('_', '-')}")
    if integrity["left_unmatched_keys"]:
        lines.append(f"- Left rows with no match in right: {integrity['left_unmatched_keys']}")
    if integrity["right_unmatched_keys"]:
        lines.append(f"- Right rows with no match in left: {integrity['right_unmatched_keys']}")
    if integrity["left_key_nulls"]:
        lines.append(f"- Left key column has {integrity['left_key_nulls']} missing values")
    if integrity["right_key_nulls"]:
        lines.append(f"- Right key column has {integrity['right_key_nulls']} missing values")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Non-visual analysis: descriptive stats, correlation, groupby aggregation.
# These are read-only — they never write to the input file.
# ---------------------------------------------------------------------------

def describe_dataset(df, columns=None):
    columns = list(df.columns) if not columns else resolve(df, columns)
    result = {}
    for column in columns:
        series = df[column].dropna()
        if pd.api.types.is_numeric_dtype(df[column]):
            result[column] = {
                "type": "numeric",
                "count": int(series.count()),
                "mean": round(float(series.mean()), 4) if len(series) else None,
                "median": round(float(series.median()), 4) if len(series) else None,
                "std": round(float(series.std()), 4) if len(series) > 1 else None,
                "min": float(series.min()) if len(series) else None,
                "max": float(series.max()) if len(series) else None,
                "skew": round(float(series.skew()), 4) if len(series) > 2 else None,
            }
        else:
            counts = series.astype(str).value_counts()
            result[column] = {
                "type": "categorical",
                "count": int(series.count()),
                "unique": int(series.nunique()),
                "top": counts.index[0] if len(counts) else None,
                "freq": int(counts.iloc[0]) if len(counts) else None,
            }
    return result


def correlation_matrix(df, columns=None, method="pearson"):
    numeric_df = df.select_dtypes(include="number")
    if columns:
        resolved = [c for c in resolve(df, columns) if c in numeric_df.columns]
        numeric_df = numeric_df[resolved]
    if numeric_df.shape[1] < 2:
        raise ValueError("Need at least 2 numeric columns to compute correlations.")
    return numeric_df.corr(method=method)


AGG_FUNCS = {"sum", "mean", "median", "min", "max", "count", "std"}


def group_aggregate(df, group_columns, agg_column, agg_func="sum"):
    if agg_func not in AGG_FUNCS:
        raise ValueError(f"Unsupported aggregation '{agg_func}'. Choose from: {sorted(AGG_FUNCS)}")
    group_cols = resolve(df, group_columns)
    agg_col = resolve(df, [agg_column])[0]
    grouped = df.groupby(group_cols, dropna=False)[agg_col].agg(agg_func).reset_index()
    return grouped.rename(columns={agg_col: f"{agg_col}_{agg_func}"})


# ---------------------------------------------------------------------------
# Fuzzy matching: near-duplicate row detection and category consolidation.
# Both are diagnostic-first — they propose, never silently apply. Uses
# rapidfuzz if installed, otherwise falls back to the stdlib difflib
# (slower, still correct) so this works without extra dependencies.
# O(n^2) by nature of pairwise comparison, hence the row/unique-value caps.
# ---------------------------------------------------------------------------

def find_near_duplicates(input_path, columns=None, threshold=90, max_rows=5000):
    df = read_file(input_path)
    if len(df) > max_rows:
        raise ValueError(
            f"{len(df)} rows exceeds the fuzzy-duplicate safety limit of {max_rows} "
            "(this check compares every row against every other row, so it gets slow "
            "fast). Filter the file first, or pass a higher max_rows if you accept the wait."
        )

    active = resolve(df, columns) if columns else list(df.columns)
    signatures = (
        df[active]
        .fillna("")
        .astype(str)
        .apply(lambda row: " ".join(v.strip().lower() for v in row), axis=1)
        .tolist()
    )

    groups = []
    assigned = set()
    for i in range(len(signatures)):
        if i in assigned or not signatures[i]:
            continue
        group = [i]
        for j in range(i + 1, len(signatures)):
            if j in assigned or not signatures[j]:
                continue
            score = _similarity(signatures[i], signatures[j])
            if threshold <= score < 100:  # exact matches belong to remove_duplicates, not here
                group.append(j)
                assigned.add(j)
        if len(group) > 1:
            assigned.update(group)
            groups.append({"rows": group, "example": df.iloc[group[0]][active].to_dict()})

    return {
        "groups_found": len(groups),
        "rows_involved": sum(len(g["rows"]) for g in groups),
        "groups": groups,
    }


def consolidate_categories(input_path, output_path, column, threshold=85, max_unique=2000):
    df = read_file(input_path)
    resolved = resolve(df, [column])[0]
    values = df[resolved].dropna().astype(str).map(str.strip)
    uniques = [v for v in values.unique().tolist() if v]

    if len(uniques) > max_unique:
        raise ValueError(
            f"{len(uniques)} unique values exceeds the safety limit of {max_unique} "
            "for fuzzy consolidation (compares every unique value against every other)."
        )

    # Longer strings are preferred as the canonical form (more likely to be
    # the complete/unabbreviated spelling), which is a reasonable default but
    # not always correct — the caller should review before applying.
    ordered = sorted(uniques, key=len, reverse=True)
    canonical_for = {}
    clusters = []

    for value in ordered:
        if value in canonical_for:
            continue
        cluster_variants = []
        canonical_for[value] = value
        for other in ordered:
            if other in canonical_for:
                continue
            if _similarity(value.lower(), other.lower()) >= threshold:
                cluster_variants.append(other)
                canonical_for[other] = value
        if cluster_variants:
            clusters.append({"canonical": value, "variants": cluster_variants})

    return {
        "column": resolved,
        "unique_values": len(uniques),
        "clusters_found": len(clusters),
        "clusters": clusters,
        "mapping": canonical_for,
    }


def apply_category_mapping(input_path, output_path, column, mapping):
    """Applies a caller-approved value mapping (e.g. from consolidate_categories,
    after user review). Note: like find_replace/split_column/combine_columns,
    this uses the standard read/write path and does NOT go through the
    XLSX-presentation-preserving pipeline that clean_file uses."""
    df = read_file(input_path)
    resolved = resolve(df, [column])[0]
    before_unique = int(df[resolved].nunique(dropna=True))
    df[resolved] = df[resolved].map(
        lambda v: mapping.get(str(v).strip(), v) if pd.notna(v) else v
    )
    after_unique = int(df[resolved].nunique(dropna=True))
    write_file(df, output_path)
    return {"column": resolved, "unique_before": before_unique, "unique_after": after_unique}
