"""
extractor.py — OCR-based text extraction: takes a photo/scan of a document
and produces a CSV/Excel file from the text found in it.

Strategy:
    1. Run Tesseract OCR on the image.
    2. Try to detect a tabular structure (columns separated by consistent
       whitespace gaps) — if lines split cleanly into the same number of
       columns, treat it as a real table.
    3. If no consistent table structure is found, fall back to one row per
       line of text (still gives the client something usable in a spreadsheet,
       rather than failing outright).

Limitations, honestly:
    - Handwriting recognition is unreliable — this is built for printed/typed
      text (receipts, printed forms, screenshots of tables, etc.)
    - Complex multi-column layouts (e.g. side-by-side tables) will not be
      separated correctly — OCR reads left-to-right, top-to-bottom as one stream
    - Image quality matters a lot: blurry or low-contrast photos produce
      noticeably worse results
"""

import re
import pandas as pd
from PIL import Image
import pytesseract
from pytesseract import Output


def _extract_raw_text(image_path: str) -> str:
    img = Image.open(image_path)
    img = img.convert("L")
    text = pytesseract.image_to_string(img, config="--psm 6")
    return text


def _extract_words_with_positions(image_path: str) -> list[dict]:
    """
    Returns word-level OCR data with pixel positions (including width, needed
    to compute gaps between words — not just their start positions).
    """
    img = Image.open(image_path).convert("L")
    data = pytesseract.image_to_data(img, config="--psm 6", output_type=Output.DICT)
    words = []
    for i in range(len(data["text"])):
        text = data["text"][i].strip()
        if not text:
            continue
        words.append(
            {
                "text": text,
                "left": data["left"][i],
                "width": data["width"][i],
                "line_num": data["line_num"][i],
                "block_num": data["block_num"][i],
            }
        )
    return words


def _split_line_into_cells(line_words: list[dict], gap_ratio_threshold: float = 2.2) -> list[dict]:
    """
    Splits one line's words into cells by comparing each gap to the average
    character width of the two words on either side of it. A normal space
    within a multi-word cell (e.g. 'John Smith') is roughly 1-1.5x a
    character's width; a real column gap is consistently several times
    wider. This ratio is resolution- and font-size-independent, unlike a
    fixed pixel threshold (which breaks differently on every image) or a
    threshold learned from the gap distribution alone (which breaks when
    row types — e.g. a single-word-per-column header vs multi-word data
    rows — have systematically different gap sizes for unrelated reasons).
    """
    line_words = sorted(line_words, key=lambda w: w["left"])
    if len(line_words) == 1:
        return [{"text": line_words[0]["text"], "left": line_words[0]["left"]}]

    cells = [{"text": line_words[0]["text"], "left": line_words[0]["left"]}]
    for i in range(len(line_words) - 1):
        cur, nxt = line_words[i], line_words[i + 1]
        gap = nxt["left"] - (cur["left"] + cur["width"])
        cur_char_w = cur["width"] / max(len(cur["text"]), 1)
        nxt_char_w = nxt["width"] / max(len(nxt["text"]), 1)
        avg_char_w = max((cur_char_w + nxt_char_w) / 2, 1)
        is_break = (gap / avg_char_w) > gap_ratio_threshold

        if is_break:
            cells.append({"text": nxt["text"], "left": nxt["left"]})
        else:
            cells[-1]["text"] += f" {nxt['text']}"
    return cells


def _cluster_columns(words: list[dict], anchor_gap_threshold: int = 35) -> list[list[str]] | None:
    """Detect table columns using word positions, preferring header anchors."""
    if not words:
        return None

    lines = {}
    for w in words:
        key = (w["block_num"], w["line_num"])
        lines.setdefault(key, []).append(w)

    if len(lines) < 2:
        return None

    ordered_keys = sorted(lines.keys())
    line_cells = {
        key: _split_line_into_cells(lines[key]) for key in ordered_keys
    }

    # If the first line looks like a textual header with multiple cells,
    # use its cell starts as stable column anchors. This is more robust than
    # clustering all row starts together: OCR can merge a short value such as
    # "Charlie 29" into one cell even though the individual words clearly
    # belong to separate columns.
    first_key = ordered_keys[0]
    first_cells = line_cells[first_key]
    first_words = lines[first_key]
    first_is_text_header = not all(
        re.fullmatch(r"[\d.,%$£€+-]+", w["text"]) for w in first_words if w["text"]
    )

    if len(first_cells) >= 2 and first_is_text_header:
        column_anchors = [cell["left"] for cell in first_cells]
        rows = []
        for key in ordered_keys:
            row = [""] * len(column_anchors)
            for word in sorted(lines[key], key=lambda item: item["left"]):
                col = min(
                    range(len(column_anchors)),
                    key=lambda i: abs(column_anchors[i] - word["left"]),
                )
                row[col] = f"{row[col]} {word['text']}".strip() if row[col] else word["text"]
            rows.append(row)
        return rows

    all_lefts = sorted(c["left"] for cells in line_cells.values() for c in cells)
    clusters = [[all_lefts[0]]]
    for x in all_lefts[1:]:
        if x - clusters[-1][-1] <= anchor_gap_threshold:
            clusters[-1].append(x)
        else:
            clusters.append([x])

    column_anchors = [sum(c) / len(c) for c in clusters]
    if len(column_anchors) < 2:
        return None

    rows = []
    for key in ordered_keys:
        row = [""] * len(column_anchors)
        for cell in line_cells[key]:
            col = min(
                range(len(column_anchors)),
                key=lambda i: abs(column_anchors[i] - cell["left"]),
            )
            row[col] = f"{row[col]} {cell['text']}".strip() if row[col] else cell["text"]
        rows.append(row)

    return rows


def _try_tabular_split(lines: list[str]) -> list[list[str]] | None:
    """
    Fallback text-based split (used only if position-based clustering isn't
    available for some reason). Splits on runs of 2+ spaces or a tab.
    """
    split_lines = []
    for line in lines:
        parts = re.split(r"\t|\s{2,}", line.strip())
        parts = [p.strip() for p in parts if p.strip()]
        if parts:
            split_lines.append(parts)

    if not split_lines:
        return None

    col_counts = [len(p) for p in split_lines]
    most_common_count = max(set(col_counts), key=col_counts.count)

    consistent_ratio = col_counts.count(most_common_count) / len(col_counts)
    if most_common_count < 2 or consistent_ratio < 0.6:
        return None

    return [p for p in split_lines if len(p) == most_common_count]


def extract_to_table(image_path: str, output_path: str) -> dict:
    """
    OCRs the image and writes a CSV or Excel file (based on output_path's
    extension). Returns a summary dict describing what was found.
    """
    words = _extract_words_with_positions(image_path)
    raw_text = _extract_raw_text(image_path)
    lines = [l for l in raw_text.split("\n") if l.strip()]

    summary = {"lines_found": len(lines), "mode": None}

    table = _cluster_columns(words)
    if not table:
        # fall back to the cruder text-spacing heuristic if position data
        # was somehow unavailable or too sparse to cluster
        table = _try_tabular_split(lines)

    if not lines and not words:
        summary["mode"] = "empty"
        df = pd.DataFrame({"text": []})
    elif table:
        summary["mode"] = "table"
        n_cols = len(table[0])
        header_guess = table[0]
        looks_like_header = not any(
            cell.replace(".", "", 1).replace(",", "").isdigit()
            for cell in header_guess
        )
        if looks_like_header and len(table) > 1:
            df = pd.DataFrame(table[1:], columns=header_guess)
        else:
            df = pd.DataFrame(
                table, columns=[f"column_{i+1}" for i in range(n_cols)]
            )
        summary["columns_detected"] = n_cols
    else:
        summary["mode"] = "raw_lines"
        df = pd.DataFrame({"text": lines})

    ext = output_path.rsplit(".", 1)[-1].lower()
    if ext == "csv":
        df.to_csv(output_path, index=False)
    else:
        df.to_excel(output_path, index=False)

    summary["rows_written"] = len(df)
    return summary


def format_extract_summary(summary: dict) -> str:
    if summary["mode"] == "empty":
        return "I couldn't find any readable text in that image."
    if summary["mode"] == "table":
        return (
            f"Found what looks like a table — {summary['rows_written']} rows, "
            f"{summary['columns_detected']} columns. Double check it against "
            "the original, OCR isn't perfect."
        )
    return (
        f"Couldn't detect a clean table structure, so I extracted "
        f"{summary['rows_written']} lines of text as one column instead. "
        "You can split it into columns yourself if needed."
    )
