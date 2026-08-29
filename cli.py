"""
Data Clean Bot — terminal interface.

This file intentionally changes only presentation/interaction:
- red Claude-Code-inspired visual language
- boxed command area
- lazy imports for a much faster startup
- animated "crafting" status words while work is running

The underlying cleaning/data behavior is delegated to cleaner.py exactly as before.
"""

from __future__ import annotations

import shlex
import threading
import time
import unicodedata
from pathlib import Path

from rich import box
from rich.console import Console, Group
from rich.panel import Panel
from rich.prompt import Confirm, Prompt
from rich.progress import Progress, SpinnerColumn, TextColumn, TimeElapsedColumn
from rich.table import Table
from rich.text import Text

C = Console()

RED = "red"
DIM = "dim"
ACCENT = "bold red"

# Presentation-only vocabulary: deliberately a little "Claude Code-ish".
CRAFT_WORDS = (
    "ingesting",
    "indexing",
    "honing",
    "distilling",
    "reconciling",
    "normalizing",
    "stitching",
    "polishing",
    "verifying",
    "crystallizing",
    "finishing",
)


def banner() -> None:
    C.clear()

    title = Text()
    title.append("DATA ", style="bold white")
    title.append("CLEAN", style="bold red")
    title.append(" BOT", style="bold white")

    subtitle = Text(
        "local data operations  •  workbook preservation  •  forensic cleanup",
        style="dim",
    )

    C.print(
        Panel.fit(
            Group(title, subtitle),
            border_style="red",
            box=box.DOUBLE,
            padding=(1, 5),
        )
    )
    C.print()


def command_box() -> str:
    """
    Draw the command area as a red terminal panel.
    The input itself is placed immediately beneath the framed header so the
    interaction visually reads as one boxed command area without adding any
    dependency such as prompt_toolkit.
    """
    C.print(
        Panel(
            "[bold white]Enter a command[/bold white]  "
            "[dim]• type [bold red]help[/bold red] for commands "
            "• [bold red]exit[/bold red] to quit[/dim]",
            title="[bold red]COMMAND[/bold red]",
            title_align="left",
            border_style="red",
            box=box.ROUNDED,
            padding=(0, 1),
        )
    )
    return C.input("[bold red]╰─❯ [/bold red]")


def load_cleaner():
    # Lazy import: this keeps startup snappy. The old CLI imported pandas,
    # openpyxl, and cleaner.py before showing the interface.
    from cleaner import (
        clean_file,
        combine_columns,
        convert_file,
        detect_types,
        find_replace,
        format_summary,
        format_join_summary,
        join_files,
        merge_files,
        split_column,
        describe_dataset,
        correlation_matrix,
        group_aggregate,
        find_near_duplicates,
        consolidate_categories,
        apply_category_mapping,
    )

    return {
        "clean_file": clean_file,
        "combine_columns": combine_columns,
        "convert_file": convert_file,
        "detect_types": detect_types,
        "find_replace": find_replace,
        "format_summary": format_summary,
        "format_join_summary": format_join_summary,
        "join_files": join_files,
        "merge_files": merge_files,
        "split_column": split_column,
        "describe_dataset": describe_dataset,
        "correlation_matrix": correlation_matrix,
        "group_aggregate": group_aggregate,
        "find_near_duplicates": find_near_duplicates,
        "consolidate_categories": consolidate_categories,
        "apply_category_mapping": apply_category_mapping,
    }


CSV_ENCODINGS = ("utf-8", "utf-8-sig", "cp1252", "latin-1")


def _read_csv_columns(path: str) -> list:
    import pandas as pd

    last_error = None
    for encoding in CSV_ENCODINGS:
        try:
            return list(pd.read_csv(path, nrows=0, encoding=encoding).columns)
        except (UnicodeDecodeError, UnicodeError) as exc:
            last_error = exc
            continue
    raise ValueError(
        f"Could not read {path} with any common encoding "
        f"({', '.join(CSV_ENCODINGS)}). Original error: {last_error}"
    )


def get_columns(path: str, sheet_name: str | None = None) -> list:
    # Lazy imports keep the interface launch fast while preserving behavior.
    import pandas as pd
    from openpyxl import load_workbook

    suffix = Path(path).suffix.lower()

    if suffix == ".csv":
        return _read_csv_columns(path)

    if suffix == ".xlsx":
        wb = load_workbook(path, read_only=True, data_only=False)
        ws = wb[sheet_name] if sheet_name else wb.active
        try:
            return [
                cell.value if cell.value is not None else f"unnamed_{cell.column}"
                for cell in next(ws.iter_rows(min_row=1, max_row=1))
            ]
        finally:
            wb.close()

    return list(pd.read_excel(path, nrows=0).columns)


def resolve_output_conflict(path: str) -> str | None:
    """
    If `path` already exists, ask how to proceed (matches the existing
    red/rounded prompt style used throughout the CLI). Returns the path to
    actually write to, or None if the user cancels.
    """
    if not Path(path).exists():
        return path

    choice = Prompt.ask(
        f"[bold red]Output already exists[/bold red] [dim]({path})[/dim] — "
        "overwrite, rename, or cancel?",
        choices=["overwrite", "rename", "cancel"],
        default="rename",
    )

    if choice == "cancel":
        return None
    if choice == "overwrite":
        return path

    target = Path(path)
    counter = 2
    candidate = target.with_name(f"{target.stem}_{counter}{target.suffix}")
    while candidate.exists():
        counter += 1
        candidate = target.with_name(f"{target.stem}_{counter}{target.suffix}")
    return str(candidate)


def _sanitize_for_pdf(text: str) -> str:
    """fpdf2's built-in fonts (Helvetica, etc.) only support Latin-1
    encoding — anything outside that range (em-dashes, smart quotes,
    accented letters) raises UnicodeEncodeError and crashes the export.
    This converts common typographic characters to plain ASCII equivalents,
    strips accents from letters ('e' with an accent -> plain 'e'), and as a
    last resort drops anything still unencodable so PDF export never
    crashes on real client data. Trade-off: accented characters are
    transliterated, not rendered faithfully — true Unicode support would
    require bundling a TTF font instead of fpdf2's core fonts."""
    typographic_map = str.maketrans(
        {
            "\u2018": "'",
            "\u2019": "'",
            "\u201c": '"',
            "\u201d": '"',
            "\u2013": "-",
            "\u2014": "-",
            "\u2026": "...",
            "\u00a0": " ",
        }
    )
    text = text.translate(typographic_map)
    # Strip remaining diacritics: e.g. an accented 'e' -> plain 'e', 'n' with
    # a tilde -> plain 'n'.
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    # Final safety net: silently drop anything still outside Latin-1 rather
    # than let fpdf2 raise UnicodeEncodeError.
    return text.encode("latin-1", errors="ignore").decode("latin-1")


def _write_pdf_report(path: str, title: str, body_text: str) -> None:
    """Writes a plain-text report as a simple one-column PDF. Raises
    ImportError if the optional 'fpdf2' package isn't installed, so callers
    can fall back to the Markdown report instead."""
    from fpdf import FPDF  # optional dependency (requirements.txt)

    title = _sanitize_for_pdf(title)
    body_text = _sanitize_for_pdf(body_text)

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Helvetica", "B", 14)
    pdf.multi_cell(0, 10, title)
    pdf.ln(2)
    pdf.set_font("Helvetica", size=10)
    for line in body_text.split("\n"):
        pdf.multi_cell(0, 6, line)
    pdf.output(path)


def framed_message(
    title: str,
    body: str,
    border_style: str = RED,
    title_style: str = ACCENT,
) -> None:
    C.print(
        Panel(
            body,
            title=f"[{title_style}]{title}[/]",
            title_align="left",
            border_style=border_style,
            box=box.ROUNDED,
            padding=(1, 2),
        )
    )


def run(msg, fn, *args):
    """
    Run the existing operation unchanged, but make the progress presentation
    feel much more alive.

    No data-processing behavior is changed here.
    """
    descriptions = [msg]
    descriptions.extend(
        f"{word}…" for word in CRAFT_WORDS
    )

    stop = threading.Event()

    try:
        with Progress(
            SpinnerColumn(style="red"),
            TextColumn("[bold red]{task.description}[/bold red]"),
            TimeElapsedColumn(),
            console=C,
            transient=True,
        ) as progress:
            task = progress.add_task(descriptions[0], total=None)

            def animate():
                index = 0
                while not stop.wait(1.05):
                    index = (index + 1) % len(descriptions)
                    progress.update(task, description=descriptions[index])

            thread = threading.Thread(target=animate, daemon=True)
            thread.start()

            started = time.perf_counter()
            result = fn(*args)
            elapsed = time.perf_counter() - started

            stop.set()
            thread.join(timeout=0.2)
            progress.update(task, description=f"done in {elapsed:.2f}s")
            return result

    except Exception as exc:
        stop.set()
        framed_message(
            "FAILED",
            f"[bold]{type(exc).__name__}[/bold]\n{exc}",
            border_style="red",
        )
        return None


def clean_command(args):
    if len(args) != 1:
        framed_message(
            "USAGE",
            'clean "C:\\path\\to\\file.xlsx"',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    path = str(Path(args[0]).expanduser().resolve())

    if not Path(path).exists():
        framed_message("FAILED", f"File not found:\n{path}", border_style="red")
        return

    sheet_name = None
    if Path(path).suffix.lower() == ".xlsx":
        from openpyxl import load_workbook as _peek_workbook

        peek = _peek_workbook(path, read_only=True)
        sheet_names = peek.sheetnames
        active_name = peek.active.title
        peek.close()

        if len(sheet_names) > 1:
            sheet_name = Prompt.ask(
                "[bold red]Sheet[/bold red] "
                "[dim](this workbook has multiple sheets — others stay untouched)[/dim]",
                choices=sheet_names,
                default=active_name,
            )

    columns = get_columns(path, sheet_name)

    table = Table(
        title=f"{len(columns)} columns detected",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
    )
    table.add_column("#", style="bold red", justify="right")
    table.add_column("Column", style="white")

    for index, column in enumerate(columns, 1):
        table.add_row(str(index), str(column))

    C.print(table)

    mode = Prompt.ask(
        "[bold red]Scope[/bold red]",
        choices=["all", "selected"],
        default="all",
    )

    selected = None

    if mode == "selected":
        raw = Prompt.ask(
            "[bold red]Columns[/bold red]",
            default="",
        )

        selected = []
        for item in raw.split(","):
            item = item.strip().strip('"').strip("'")
            if not item:
                continue

            if item.isdigit():
                index = int(item)
                if not 1 <= index <= len(columns):
                    framed_message(
                        "FAILED",
                        f"Column number out of range: {index}",
                        border_style="red",
                    )
                    return
                selected.append(columns[index - 1])
            else:
                matches = [
                    col for col in columns if str(col).lower() == item.lower()
                ]
                if not matches:
                    import difflib
                    close = difflib.get_close_matches(
                        item, [str(c) for c in columns], n=1, cutoff=0.5
                    )
                    hint = f' (did you mean "{close[0]}"?)' if close else ""
                    framed_message(
                        "FAILED",
                        f"Column not found: {item}{hint}",
                        border_style="red",
                    )
                    return
                selected.append(matches[0])

        if not selected:
            framed_message(
                "FAILED",
                "No columns were selected.",
                border_style="red",
            )
            return

    normalize_missing = Confirm.ask(
        "[bold red]Normalize N/A / NULL / - tokens?[/bold red]",
        default=False,
    )

    remove_duplicates = Confirm.ask(
        "[bold red]Delete exact duplicate rows?[/bold red]",
        default=False,
    )

    date_format = Prompt.ask(
    "[bold red]What should be the date format?[/bold red] "
    "[dim](DMY = DD-MM-YYYY, MDY = MM-DD-YYYY, YMD = YYYY-MM-DD)[/dim]",
    choices=["DMY", "MDY", "YMD"],
    default="YMD",
).upper()

    run_mode = Prompt.ask(
        "[bold red]Mode[/bold red] [dim](preview shows what would change, without saving)[/dim]",
        choices=["save", "preview"],
        default="save",
    )
    dry_run = run_mode == "preview"

    output = str(
        Path(path).with_name(f"cleaned_{Path(path).name}")
    )

    if not dry_run:
        resolved_output = resolve_output_conflict(output)
        if resolved_output is None:
            framed_message(
                "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
            )
            return
        output = resolved_output

    if Path(path).suffix.lower() == ".xlsx":
        worksheet_line = sheet_name if sheet_name else "Active worksheet"
    else:
        worksheet_line = "N/A (CSV file)"

    framed_message(
        "PLAN",
        "[bold]Scope[/bold]      "
        + ("Entire dataset" if selected is None else "Selected columns only")
        + "\n"
        + "[bold]Worksheet[/bold]  " + worksheet_line + "\n"
        + "[bold]Mode[/bold]       "
        + ("Preview only — nothing will be written" if dry_run else "Save changes")
        + "\n"
        + "[bold]Output[/bold]     "
        + output,
        border_style="red",
    )

    if not Confirm.ask("[bold red]Proceed?[/bold red]", default=True):
        framed_message(
            "ABORTED",
            "No changes were made.",
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    C.print(
        "[dim]Processing locally. Your source file remains untouched.[/dim]"
    )

    funcs = load_cleaner()
    summary = run(
         "preparing",
            funcs["clean_file"],
            path,
            output,
            selected,
            normalize_missing,
            remove_duplicates,
            date_format,
            dry_run,
            sheet_name,
    )
   

    
    if summary:
        if dry_run:
            framed_message(
                "PREVIEW",
                funcs["format_summary"](summary)
                + "\n\n[dim]No file was written. Re-run and choose Mode = save to apply.[/dim]",
                border_style="yellow",
                title_style="bold yellow",
            )
        else:
            framed_message(
                "SUCCEEDED",
                funcs["format_summary"](summary)
                + f"\n\n[bold white]Saved[/bold white]  {output}",
                border_style="green",
                title_style="bold green",
            )

            if Confirm.ask(
                "[bold red]Save a summary report file alongside the output?[/bold red]",
                default=False,
            ):
                report_format = Prompt.ask(
                    "[bold red]Report format[/bold red]",
                    choices=["md", "pdf"],
                    default="md",
                )
                report_body = funcs["format_summary"](summary)
                report_path = None
                pdf_unavailable = False

                if report_format == "pdf":
                    pdf_path = resolve_output_conflict(
                        str(Path(output).with_suffix("")) + "_report.pdf"
                    )
                    if pdf_path is None:
                        framed_message(
                            "ABORTED", "No report was saved.",
                            border_style="yellow", title_style="bold yellow",
                        )
                    else:
                        try:
                            _write_pdf_report(
                                pdf_path, "Data Clean Bot - Cleaning Report", report_body
                            )
                            report_path = pdf_path
                        except ImportError:
                            pdf_unavailable = True
                            framed_message(
                                "PDF UNAVAILABLE",
                                "The 'fpdf2' package isn't installed, so I'll save a "
                                "Markdown report instead.\n\n[dim]Run: pip install fpdf2[/dim]",
                                border_style="yellow",
                                title_style="bold yellow",
                            )

                if report_format == "md" or pdf_unavailable:
                    md_path = resolve_output_conflict(
                        str(Path(output).with_suffix("")) + "_report.md"
                    )
                    if md_path is None:
                        framed_message(
                            "ABORTED", "No report was saved.",
                            border_style="yellow", title_style="bold yellow",
                        )
                    else:
                        try:
                            Path(md_path).write_text(report_body, encoding="utf-8")
                            report_path = md_path
                        except Exception as exc:
                            framed_message(
                                "REPORT FAILED",
                                f"{type(exc).__name__}: {exc}",
                                border_style="red",
                            )

                if report_path:
                    framed_message(
                        "REPORT SAVED",
                        report_path,
                        border_style="green",
                        title_style="bold green",
                    )


def help_command():
    table = Table(
        title="COMMAND CENTER",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
        header_style="bold white",
    )
    table.add_column("Command", style="bold red", no_wrap=True)
    table.add_column("Purpose")
    table.add_column("Example", style="dim")

    rows = [
        ("clean", "Clean + quality score", 'clean "customers.xlsx"'),
        ("inspect", "Inspect schema/types/missing", 'inspect "customers.xlsx"'),
        ("merge", "Merge + deduplicate", 'merge "a.xlsx" "b.xlsx" "merged.xlsx"'),
        ("join", "Join datasets", 'join "a.xlsx" "b.xlsx" ID "joined.xlsx"'),
        ("replace", "Find + replace", 'replace "a.xlsx" Name Bob Alice'),
        ("split", "Split one column", 'split "a.xlsx" Name ","'),
        ("combine", "Combine columns", 'combine "a.xlsx" First,Last Name " "'),
        ("convert", "CSV ↔ Excel", 'convert "a.csv" "a.xlsx"'),
        ("stats", "Descriptive statistics", 'stats "customers.xlsx"'),
        ("correlate", "Correlation matrix", 'correlate "customers.xlsx"'),
        ("groupby", "Group + aggregate", 'groupby "a.xlsx" Region Sales sum'),
        ("dedupe-check", "Flag near-duplicate rows (diagnostic)", 'dedupe-check "a.xlsx" 90'),
        ("consolidate", "Merge similar category values", 'consolidate "a.xlsx" Country 85'),
        ("batch-clean", "Clean multiple files at once", 'batch-clean "a.xlsx" "b.csv"'),
        ("help", "Show commands", "help"),
        ("clear", "Clear terminal", "clear"),
        ("exit", "Quit", "exit"),
    ]

    for row in rows:
        table.add_row(*row)

    C.print(table)


def inspect_command(args):
    if len(args) != 1:
        framed_message(
            "USAGE",
            'inspect "C:\\path\\to\\file.xlsx"',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    path = args[0]
    funcs = load_cleaner()
    df = _load_dataframe(path)

    detected = funcs["detect_types"](df)

    table = Table(
        title=f"INSPECT • {len(df)} rows × {len(df.columns)} columns",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
    )
    table.add_column("Column", style="white")
    table.add_column("Type", style="bold red")
    table.add_column("Missing", justify="right")

    for column in df.columns:
        table.add_row(
            str(column),
            str(detected[column]),
            str(int(df[column].isna().sum())),
        )

    C.print(table)


def batch_clean_command(args):
    if len(args) < 2:
        framed_message(
            "USAGE",
            'batch-clean "a.xlsx" "b.csv" "c.xlsx" ...\n'
            '[dim]Applies the same settings to the entire dataset of each file. '
            'For per-file column selection, run "clean" on that file individually.[/dim]',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    paths = []
    for raw_path in args:
        resolved = str(Path(raw_path).expanduser().resolve())
        if not Path(resolved).exists():
            framed_message("FAILED", f"File not found:\n{resolved}", border_style="red")
            return
        paths.append(resolved)

    normalize_missing = Confirm.ask(
        "[bold red]Normalize N/A / NULL / - tokens?[/bold red] [dim](applied to every file)[/dim]",
        default=False,
    )
    remove_duplicates = Confirm.ask(
        "[bold red]Delete exact duplicate rows?[/bold red] [dim](applied to every file)[/dim]",
        default=False,
    )
    date_format = Prompt.ask(
        "[bold red]What should be the date format?[/bold red] "
        "[dim](DMY = DD-MM-YYYY, MDY = MM-DD-YYYY, YMD = YYYY-MM-DD)[/dim]",
        choices=["DMY", "MDY", "YMD"],
        default="YMD",
    ).upper()

    framed_message(
        "PLAN",
        f"[bold]Files[/bold]      {len(paths)}\n"
        "[bold]Scope[/bold]      Entire dataset (every file)\n"
        f"[bold]Missing tokens[/bold]  {'Normalize' if normalize_missing else 'Leave as-is'}\n"
        f"[bold]Duplicates[/bold]      {'Delete exact matches' if remove_duplicates else 'Keep'}\n"
        f"[bold]Date format[/bold]     {date_format}",
        border_style="red",
    )

    if not Confirm.ask("[bold red]Proceed with all files?[/bold red]", default=True):
        framed_message(
            "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
        )
        return

    funcs = load_cleaner()
    results = []

    for input_path in paths:
        default_output = str(Path(input_path).with_name(f"cleaned_{Path(input_path).name}"))
        output = resolve_output_conflict(default_output)
        if output is None:
            results.append((Path(input_path).name, "skipped", "cancelled by user"))
            continue

        summary = run(
            f"preparing {Path(input_path).name}",
            funcs["clean_file"],
            input_path,
            output,
            None,
            normalize_missing,
            remove_duplicates,
            date_format,
        )

        if summary is None:
            results.append((Path(input_path).name, "failed", "see error above"))
        else:
            results.append(
                (
                    Path(input_path).name,
                    "done",
                    f"quality {summary['quality_score']}/100 → {Path(output).name}",
                )
            )

    table = Table(
        title="BATCH CLEAN RESULTS",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
    )
    table.add_column("File", style="white")
    table.add_column("Status", style="bold red")
    table.add_column("Detail", style="dim")

    for name, status, detail in results:
        table.add_row(name, status, detail)

    C.print(table)

    done_count = sum(1 for _, status, _ in results if status == "done")
    framed_message(
        "BATCH COMPLETE",
        f"{done_count} of {len(results)} file(s) cleaned successfully.",
        border_style="green" if done_count == len(results) else "yellow",
        title_style="bold green" if done_count == len(results) else "bold yellow",
    )


def _load_dataframe(path):
    suffix = Path(path).suffix.lower()
    if suffix == ".csv":
        from cleaner import read_file
        return read_file(path)
    import pandas as pd
    return pd.read_excel(path)


def stats_command(args):
    if len(args) != 1:
        framed_message(
            "USAGE",
            'stats "C:\\path\\to\\file.xlsx"',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    path = args[0]
    funcs = load_cleaner()
    df = _load_dataframe(path)

    described = run("preparing", funcs["describe_dataset"], df, None)
    if described is None:
        return

    table = Table(
        title="DESCRIPTIVE STATISTICS",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
    )
    table.add_column("Column", style="white")
    table.add_column("Type", style="bold red")
    table.add_column("Count", justify="right")
    table.add_column("Mean / Top", justify="right")
    table.add_column("Median / Freq", justify="right")
    table.add_column("Std", justify="right")
    table.add_column("Min", justify="right")
    table.add_column("Max", justify="right")

    for column, stat in described.items():
        if stat["type"] == "numeric":
            table.add_row(
                str(column), "number", str(stat["count"]),
                str(stat["mean"]), str(stat["median"]), str(stat["std"]),
                str(stat["min"]), str(stat["max"]),
            )
        else:
            table.add_row(
                str(column), "text", str(stat["count"]),
                str(stat["top"]), str(stat["freq"]), "-", "-", "-",
            )

    C.print(table)


def correlate_command(args):
    if len(args) != 1:
        framed_message(
            "USAGE",
            'correlate "C:\\path\\to\\file.xlsx"',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    path = args[0]
    funcs = load_cleaner()
    df = _load_dataframe(path)

    matrix = run("preparing", funcs["correlation_matrix"], df, None, "pearson")
    if matrix is None:
        return

    table = Table(
        title="CORRELATION MATRIX (pearson)",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
    )
    table.add_column("", style="bold red")
    for column in matrix.columns:
        table.add_column(str(column), justify="right")
    for row_name, row in matrix.iterrows():
        table.add_row(str(row_name), *[f"{value:.2f}" for value in row])

    C.print(table)

    if Confirm.ask("[bold red]Export this matrix to CSV?[/bold red]", default=False):
        output = resolve_output_conflict(
            str(Path(path).with_name(f"correlation_{Path(path).stem}.csv"))
        )
        if output is None:
            framed_message(
                "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
            )
        else:
            matrix.to_csv(output)
            framed_message("SAVED", output, border_style="green", title_style="bold green")


def groupby_command(args):
    if len(args) < 4:
        framed_message(
            "USAGE",
            'groupby "a.xlsx" group_col agg_col agg_func ["output.csv"]\n'
            '[dim]agg_func: sum, mean, median, min, max, count, std '
            '(group_col accepts comma-separated columns)[/dim]',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    path, group_col, agg_col, agg_func = args[0], args[1], args[2], args[3]
    output = args[4] if len(args) > 4 else str(
        Path(path).with_name(f"grouped_{Path(path).stem}.csv")
    )

    funcs = load_cleaner()
    df = _load_dataframe(path)

    result = run(
        "preparing", funcs["group_aggregate"], df, group_col.split(","), agg_col, agg_func
    )
    if result is None:
        return

    output = resolve_output_conflict(output)
    if output is None:
        framed_message(
            "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
        )
        return

    if Path(output).suffix.lower() == ".csv":
        result.to_csv(output, index=False)
    else:
        result.to_excel(output, index=False)

    framed_message(
        "SUCCEEDED",
        f"Grouped by [bold]{group_col}[/bold], aggregated [bold]{agg_col}[/bold] ({agg_func}).\n"
        f"{len(result)} group(s) produced.\n\nSaved  {output}",
        border_style="green",
        title_style="bold green",
    )


def dedupe_check_command(args):
    if len(args) < 1:
        framed_message(
            "USAGE",
            'dedupe-check "a.xlsx" [threshold] [col1,col2,...]\n'
            '[dim]threshold default 90 (0-100). Diagnostic only — flags rows, '
            'never deletes anything. Datasets over 5000 rows are rejected '
            '(this check compares every row to every other row).[/dim]',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    path = args[0]
    threshold = int(args[1]) if len(args) > 1 else 90
    columns = args[2].split(",") if len(args) > 2 else None

    funcs = load_cleaner()
    result = run("scanning", funcs["find_near_duplicates"], path, columns, threshold)
    if result is None:
        return

    if not result["groups"]:
        framed_message(
            "RESULT",
            "No near-duplicate groups found above that similarity threshold.",
            border_style="green",
            title_style="bold green",
        )
        return

    table = Table(
        title=f"{result['groups_found']} near-duplicate group(s) found",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
    )
    table.add_column("Group", style="bold red")
    table.add_column("Rows (0-indexed)", style="white")
    table.add_column("Example", style="dim")

    for index, group in enumerate(result["groups"], 1):
        table.add_row(str(index), ", ".join(map(str, group["rows"])), str(group["example"]))

    C.print(table)
    framed_message(
        "NOTE",
        "These rows are flagged as similar, not deleted. Review them yourself before "
        "removing anything — this check never modifies your file.",
        border_style="yellow",
        title_style="bold yellow",
    )


def consolidate_command(args):
    if len(args) < 2:
        framed_message(
            "USAGE",
            'consolidate "a.xlsx" column_name [threshold]\n'
            '[dim]threshold default 85 (0-100). Proposes merges and asks before '
            'applying anything.[/dim]',
            border_style="yellow",
            title_style="bold yellow",
        )
        return

    path, column = args[0], args[1]
    threshold = int(args[2]) if len(args) > 2 else 85

    funcs = load_cleaner()
    proposal = run(
        "scanning", funcs["consolidate_categories"], path, None, column, threshold
    )
    if proposal is None:
        return

    if not proposal["clusters"]:
        framed_message(
            "RESULT",
            "No similar-looking values found above that threshold.",
            border_style="green",
            title_style="bold green",
        )
        return

    table = Table(
        title=f"{proposal['clusters_found']} proposed merge(s) in '{proposal['column']}'",
        title_style="bold red",
        box=box.ROUNDED,
        border_style="red",
    )
    table.add_column("Canonical value (kept)", style="bold red")
    table.add_column("Merged variants", style="white")

    for cluster in proposal["clusters"]:
        table.add_row(cluster["canonical"], ", ".join(cluster["variants"]))

    C.print(table)

    if not Confirm.ask("[bold red]Apply these merges?[/bold red]", default=False):
        framed_message(
            "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
        )
        return

    output = resolve_output_conflict(
        str(Path(path).with_name(f"consolidated_{Path(path).name}"))
    )
    if output is None:
        framed_message(
            "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
        )
        return

    result = run(
        "preparing", funcs["apply_category_mapping"], path, output, column, proposal["mapping"]
    )
    if result is not None:
        framed_message(
            "SUCCEEDED",
            f"Unique values in '{result['column']}': "
            f"{result['unique_before']} → {result['unique_after']}.\n\n"
            "[dim]Note: this uses the standard data path (like replace/split/combine) "
            "and does not preserve Excel formatting the way 'clean' does.[/dim]\n\n"
            f"Saved  {output}",
            border_style="green",
            title_style="bold green",
        )


def main():
    banner()
    C.print(
        Panel(
            "[bold white]Ready.[/bold white] "
            "[dim]Everything runs locally.[/dim]",
            border_style="red",
            box=box.ROUNDED,
        )
    )
    C.print()

    while True:
        try:
            raw = command_box().strip()
        except (KeyboardInterrupt, EOFError):
            C.print()
            framed_message(
                "GOODBYE",
                "Session closed.",
                border_style="red",
            )
            return

        if not raw:
            continue

        try:
            parts = [
                value.strip('"').strip("'")
                for value in shlex.split(raw, posix=False)
            ]
        except Exception as exc:
            framed_message(
                "INPUT ERROR",
                str(exc),
                border_style="red",
            )
            continue

        command = parts[0].lower()
        args = parts[1:]

        if command in ("exit", "quit"):
            framed_message(
                "GOODBYE",
                "Session closed.",
                border_style="red",
            )
            return

        if command == "help":
            help_command()
        elif command == "clear":
            banner()
        elif command == "clean":
            clean_command(args)
        elif command == "inspect":
            inspect_command(args)
        elif command == "replace" and len(args) >= 4:
            funcs = load_cleaner()
            path = str(Path(args[0]).resolve())
            output = resolve_output_conflict(
                str(Path(path).with_name(f"replaced_{Path(path).name}"))
            )
            if output is None:
                framed_message(
                    "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
                )
            else:
                result = run(
                    "preparing",
                    funcs["find_replace"],
                    path,
                    output,
                    args[1],
                    args[2],
                    args[3],
                )
                if result is not None:
                    framed_message(
                        "SUCCEEDED",
                        f"Replaced [bold]{result}[/bold] value(s).\n\nSaved  {output}",
                        border_style="green",
                        title_style="bold green",
                    )
        elif command == "split" and len(args) >= 3:
            funcs = load_cleaner()
            path = str(Path(args[0]).resolve())
            output = resolve_output_conflict(
                str(Path(path).with_name(f"split_{Path(path).name}"))
            )
            if output is None:
                framed_message(
                    "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
                )
            else:
                result = run(
                    "preparing",
                    funcs["split_column"],
                    path,
                    output,
                    args[1],
                    args[2],
                )
                if result is not None:
                    framed_message(
                        "SUCCEEDED",
                        f"Created columns: {', '.join(map(str, result))}\n\nSaved  {output}",
                        border_style="green",
                        title_style="bold green",
                    )
        elif command == "combine" and len(args) >= 4:
            funcs = load_cleaner()
            path = str(Path(args[0]).resolve())
            output = resolve_output_conflict(
                str(Path(path).with_name(f"combined_{Path(path).name}"))
            )
            if output is None:
                framed_message(
                    "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
                )
            else:
                result = run(
                    "preparing",
                    funcs["combine_columns"],
                    path,
                    output,
                    args[1].split(","),
                    args[2],
                    args[3],
                )
                if result is not None:
                    framed_message(
                        "SUCCEEDED",
                        f"Created: {result}\n\nSaved  {output}",
                        border_style="green",
                        title_style="bold green",
                    )
        elif command == "convert" and len(args) == 2:
            funcs = load_cleaner()
            output = resolve_output_conflict(args[1])
            if output is None:
                framed_message(
                    "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
                )
            else:
                result = run(
                    "preparing",
                    funcs["convert_file"],
                    args[0],
                    output,
                )
                if result is not None:
                    framed_message(
                        "SUCCEEDED",
                        f"Converted {result[0]} rows × {result[1]} columns.\n\nSaved  {output}",
                        border_style="green",
                        title_style="bold green",
                    )
        elif command == "merge" and len(args) >= 3:
            funcs = load_cleaner()
            output = resolve_output_conflict(args[-1])
            if output is None:
                framed_message(
                    "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
                )
            else:
                result = run(
                    "preparing",
                    funcs["merge_files"],
                    args[:-1],
                    output,
                )
                if result is not None:
                    framed_message(
                        "SUCCEEDED",
                        f"Merged {result[0]} → {result[1]} rows.\n"
                        f"Exact duplicates removed: {result[2]}\n\n"
                        f"Saved  {output}",
                        border_style="green",
                        title_style="bold green",
                    )
        elif command == "join" and len(args) >= 4:
            funcs = load_cleaner()
            output = resolve_output_conflict(args[3])
            if output is None:
                framed_message(
                    "ABORTED", "No changes were made.", border_style="yellow", title_style="bold yellow"
                )
            else:
                result = run(
                    "preparing",
                    funcs["join_files"],
                    args[0],
                    args[1],
                    output,
                    args[2],
                    args[4] if len(args) > 4 else "left",
                )
                if result is not None:
                    framed_message(
                        "SUCCEEDED",
                        funcs["format_join_summary"](result) + f"\n\nSaved  {output}",
                        border_style="green",
                        title_style="bold green",
                    )
        elif command == "stats" and len(args) == 1:
            stats_command(args)
        elif command == "correlate" and len(args) == 1:
            correlate_command(args)
        elif command == "groupby" and len(args) >= 4:
            groupby_command(args)
        elif command == "dedupe-check" and len(args) >= 1:
            dedupe_check_command(args)
        elif command == "consolidate" and len(args) >= 2:
            consolidate_command(args)
        elif command == "batch-clean" and len(args) >= 2:
            batch_clean_command(args)
        else:
            framed_message(
                "UNKNOWN COMMAND",
                f"'{command}' is not recognized.\n\nType [bold red]help[/bold red] to see the command center.",
                border_style="yellow",
                title_style="bold yellow",
            )


if __name__ == "__main__":
    main()
