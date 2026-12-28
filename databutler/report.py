"""Excel report writer.

Builds a polished .xlsx workbook with:
  * Summary       - what was fixed, answers, column profile, insights, changes
  * Cleaned Data  - the auto-cleaned table (plus other cleaned sheets)
  * Working Data  - the table after your organising commands (when changed)
  * one sheet per table/chart result, with native Excel charts
"""

from __future__ import annotations

import math
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import xlsxwriter

from .clean import CleanReport, CleanedSheet, _build_insights, column_kind, fmt_date, fmt_num, profile_column
from .ingest import safe_sheet_name

EXCEL_SHEET_MAX_ROWS = 1_048_576
EXCEL_SHEET_MAX_COLS = 16_384
MAX_DATA_ROWS = 1_048_500       # header + margin
RESULT_MAX_ROWS = 100_000
CELL_TEXT_LIMIT = 32_000
ILLEGAL_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
CELL_REF = re.compile(r"^[A-Za-z]{1,3}[0-9]+$")


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------

def _excel_str(s: Any) -> str:
    t = str(s)
    t = ILLEGAL_CHARS.sub("", t)
    if len(t) > CELL_TEXT_LIMIT:
        t = t[: CELL_TEXT_LIMIT - 3] + "..."
    return t


def _looks_like_formula(text: str) -> bool:
    return text.startswith("=") and not CELL_REF.match(text) and len(text) > 1


class SheetNamer:
    """Hands out unique, Excel-legal worksheet names (max 31 chars)."""

    def __init__(self) -> None:
        self.used: set[str] = set()

    def reserve(self, name: str) -> str:
        cand = safe_sheet_name(name, "Sheet")
        self.used.add(cand.casefold())
        return cand

    def make(self, desired: str, fallback: str = "Sheet") -> str:
        base = safe_sheet_name(desired, fallback).strip() or fallback
        cand = base
        i = 2
        while cand.casefold() in self.used:
            suffix = f" ({i})"
            cand = base[: 31 - len(suffix)].rstrip() + suffix
            i += 1
        self.used.add(cand.casefold())
        return cand


class Formats:
    """Lazily created xlsxwriter formats."""

    def __init__(self, wb: xlsxwriter.Workbook) -> None:
        self.wb = wb
        self.cache: dict[str, Any] = {}

    def __getitem__(self, key: str):
        if key in self.cache:
            return self.cache[key]
        f = self._build(key)
        self.cache[key] = f
        return f

    def _build(self, key: str):
        wb = self.wb
        if key == "title":
            return wb.add_format({"bold": True, "font_size": 20, "font_color": "#1F3864", "font_name": "Calibri"})
        if key == "subtitle":
            return wb.add_format({"font_size": 10, "font_color": "#595959"})
        if key == "section":
            return wb.add_format({
                "bold": True, "font_size": 12, "font_color": "#FFFFFF", "bg_color": "#1F4E79",
                "valign": "vcenter", "indent": 1,
            })
        if key == "header":
            return wb.add_format({
                "bold": True, "font_color": "#FFFFFF", "bg_color": "#2F5597", "border": 1,
                "border_color": "#8EA9DB", "text_wrap": True, "valign": "vcenter", "align": "left",
            })
        if key == "header_num":
            return wb.add_format({
                "bold": True, "font_color": "#FFFFFF", "bg_color": "#2F5597", "border": 1,
                "border_color": "#8EA9DB", "text_wrap": True, "valign": "vcenter", "align": "right",
            })
        if key == "label":
            return wb.add_format({"bold": True, "font_color": "#1F3864", "valign": "top", "border": 1, "border_color": "#D9E2F3", "bg_color": "#EEF3FA"})
        if key == "value":
            return wb.add_format({"valign": "top", "border": 1, "border_color": "#D9E2F3"})
        if key == "wrap":
            return wb.add_format({"text_wrap": True, "valign": "top"})
        if key == "wrap_border":
            return wb.add_format({"text_wrap": True, "valign": "top", "border": 1, "border_color": "#D9E2F3"})
        if key == "note":
            return wb.add_format({"italic": True, "font_color": "#7F6000", "bg_color": "#FFF2CC", "text_wrap": True, "valign": "top"})
        if key == "bold":
            return wb.add_format({"bold": True})
        if key == "green":
            return wb.add_format({"bold": True, "font_color": "#006100", "bg_color": "#C6EFCE", "border": 1, "border_color": "#A9D08E", "text_wrap": True, "valign": "vcenter"})
        if key == "num_int":
            return wb.add_format({"num_format": "#,##0"})
        if key == "num_2":
            return wb.add_format({"num_format": "#,##0.00"})
        if key == "num_small":
            return wb.add_format({"num_format": "0.00##"})
        if key == "date":
            return wb.add_format({"num_format": "yyyy-mm-dd"})
        if key == "datetime":
            return wb.add_format({"num_format": "yyyy-mm-dd hh:mm"})
        return wb.add_format({})


def _num_format_key(series: pd.Series) -> str:
    v = pd.to_numeric(series, errors="coerce").dropna()
    if v.empty:
        return "num_2"
    arr = v.to_numpy(dtype=float)
    arr = arr[np.isfinite(arr)]
    if arr.size == 0:
        return "num_2"
    if np.all(np.mod(arr, 1) == 0):
        return "num_int"
    if float(np.max(np.abs(arr))) < 1:
        return "num_small"
    return "num_2"


def _column_kinds(df: pd.DataFrame) -> list[str]:
    kinds: list[str] = []
    for c in df.columns:
        s = df[c]
        if pd.api.types.is_bool_dtype(s):
            kinds.append("bool")
        elif pd.api.types.is_datetime64_any_dtype(s):
            vals = s.dropna()
            date_only = len(vals) == 0 or bool((vals == vals.dt.normalize()).all())
            kinds.append("date" if date_only else "datetime")
        elif pd.api.types.is_numeric_dtype(s):
            kinds.append("number")
        else:
            sample = s.dropna().head(60)
            if len(sample) and sample.map(lambda v: isinstance(v, (pd.Timestamp, datetime, date))).all():
                kinds.append("date")
            else:
                kinds.append("text")
    return kinds


def _display_width(v: Any) -> int:
    if v is None:
        return 0
    if isinstance(v, (pd.Timestamp, datetime, date)):
        return 10
    if isinstance(v, (float, np.floating)):
        if math.isnan(float(v)):
            return 0
        return len(f"{v:,.2f}")
    s = str(v)
    return min(len(s), 60)


def _write_df(
    ws,
    fmts: Formats,
    df: pd.DataFrame,
    start_row: int = 0,
    start_col: int = 0,
    *,
    max_rows: int = RESULT_MAX_ROWS,
    freeze: bool = True,
    autofilter: bool = True,
    set_widths: bool = True,
) -> tuple[int, int]:
    """Write a DataFrame as a clean table. Returns (rows written, cols written)."""
    n_cols = min(len(df.columns), max(1, EXCEL_SHEET_MAX_COLS - start_col))
    n_total = len(df)
    n_rows = min(n_total, max_rows, EXCEL_SHEET_MAX_ROWS - start_row - 2)
    cols = list(df.columns)[:n_cols]
    kinds = _column_kinds(df)
    num_fmts = [_num_format_key(df[c]) if kinds[j] == "number" else None for j, c in enumerate(cols)]

    widths: list[int] = []
    for j, c in enumerate(cols):
        name = str(c)
        ws.write_string(start_row, start_col + j, _excel_str(name), fmts["header"])
        widths.append(min(max(len(name) + 2, 10), 40))

    if n_rows > 0:
        sub = df.iloc[:n_rows, :n_cols]
        width_samples = [0] * n_cols
        sample_n = min(n_rows, 250)
        if set_widths:
            for j in range(n_cols):
                col_sample = sub.iloc[:sample_n, j]
                kind = kinds[j]
                if kind == "text":
                    m = int(col_sample.map(_display_width).max()) if len(col_sample) else 0
                elif kind == "number":
                    m = 12
                else:
                    m = 12
                widths[j] = min(max(widths[j], m + 2), 46)
            for j, w in enumerate(widths):
                ws.set_column(start_col + j, start_col + j, w)

        rows_iter = sub.itertuples(index=False, name=None)
        for i, row in enumerate(rows_iter):
            r = start_row + 1 + i
            for j in range(n_cols):
                v = row[j]
                kind = kinds[j]
                if kind == "number":
                    if v is None:
                        continue
                    try:
                        fv = float(v)
                    except (TypeError, ValueError):
                        continue
                    if math.isnan(fv) or math.isinf(fv):
                        continue
                    if num_fmts[j] == "num_int" and fv == int(fv) and abs(fv) < 1e15:
                        ws.write_number(r, start_col + j, int(fv), fmts["num_int"])
                    else:
                        ws.write_number(r, start_col + j, fv, fmts[num_fmts[j]])
                elif kind in ("date", "datetime"):
                    if v is None or (isinstance(v, float) and math.isnan(v)):
                        continue
                    try:
                        ts = pd.Timestamp(v)
                    except Exception:
                        continue
                    if pd.isna(ts):
                        continue
                    if ts.tzinfo is not None:
                        ts = ts.tz_localize(None)
                    ws.write_datetime(r, start_col + j, ts.to_pydatetime(), fmts["date" if kind == "date" else "datetime"])
                elif kind == "bool":
                    if v is None or pd.isna(v):
                        continue
                    ws.write_string(r, start_col + j, "Yes" if bool(v) else "No")
                else:
                    if v is None or (isinstance(v, float) and math.isnan(v)):
                        continue
                    try:
                        if v is pd.NA or v is pd.NaT:
                            continue
                    except Exception:
                        pass
                    s = _excel_str(v)
                    if s == "":
                        continue
                    if _looks_like_formula(s):
                        ws.write_string(r, start_col + j, s)
                    else:
                        ws.write_string(r, start_col + j, s)
    else:
        if set_widths:
            for j, w in enumerate(widths):
                ws.set_column(start_col + j, start_col + j, w)

    if freeze and start_row == 0:
        ws.freeze_panes(1, start_col)
    if autofilter and n_rows > 0 and start_col == 0:
        ws.autofilter(start_row, 0, start_row + n_rows, start_col + n_cols - 1)
    return n_rows, n_cols


def _col_index(df: pd.DataFrame, name: str) -> int:
    names = [str(c) for c in df.columns]
    return names.index(str(name))


# ---------------------------------------------------------------------------
# Native Excel charts
# ---------------------------------------------------------------------------

_CHART_TYPE_MAP = {
    "column": "column", "bar": "bar", "line": "line", "pie": "pie", "doughnut": "doughnut",
    "area": "area", "scatter": "scatter",
}


def _add_chart(wb, ws, fmts, sheet_name: str, df: pd.DataFrame, n_rows: int, chart: dict[str, Any],
               anchor_row: int, anchor_col: int) -> None:
    ctype = _CHART_TYPE_MAP.get(chart.get("type", "column"), "column")
    effective_type = ctype
    if ctype == "doughnut":
        effective_type = "doughnut"
    ch = wb.add_chart({"type": effective_type})
    n = max(0, min(n_rows, len(df)))
    if n == 0:
        return
    x_name = chart.get("x") or str(df.columns[0])
    series = [s for s in chart.get("series", []) if s in [str(c) for c in df.columns]]
    if not series:
        series = [str(c) for c in df.columns[1:2]]
    title = str(chart.get("title", ""))[:140]
    ch.set_title({"name": title, "name_font": {"size": 12, "bold": True}})
    axis_font = {"size": 9}

    if ctype == "scatter":
        x_idx = _col_index(df, x_name)
        for sname in series[:1]:
            y_idx = _col_index(df, sname)
            ser = {
                "name": [sheet_name, 0, y_idx],
                "categories": [sheet_name, 1, x_idx, n, x_idx],
                "values": [sheet_name, 1, y_idx, n, y_idx],
                "marker": {"type": "circle", "size": 5},
            }
            ch.add_series(ser)
        ch.set_x_axis({"name": str(x_name)[:60], "name_font": axis_font, "num_font": axis_font})
        ch.set_y_axis({"name": str(series[0])[:60], "name_font": axis_font, "num_font": axis_font})
        ch.set_legend({"none": True})
    else:
        x_idx = _col_index(df, x_name)
        multi = len(series) > 1
        for sname in series:
            y_idx = _col_index(df, sname)
            ser: dict[str, Any] = {
                "name": [sheet_name, 0, y_idx],
                "categories": [sheet_name, 1, x_idx, n, x_idx],
                "values": [sheet_name, 1, y_idx, n, y_idx],
            }
            if ctype in {"pie", "doughnut"}:
                ser["data_labels"] = {"percentage": True, "leader_lines": True, "num_font": {"size": 9}}
            elif n <= 20:
                ser["data_labels"] = {"value": True, "num_font": {"size": 8}}
            if ctype == "line":
                ser["marker"] = {"type": "circle", "size": 5}
            ch.add_series(ser)
        if ctype in {"pie", "doughnut"}:
            ch.set_legend({"position": "right", "font": {"size": 9}})
        else:
            legend = {"position": "bottom", "font": {"size": 9}} if (multi or ctype == "line") else {"none": True}
            ch.set_legend(legend)
            y_title = str(series[0]) if not multi else ""
            ch.set_y_axis({"name": y_title[:60], "name_font": axis_font, "num_font": axis_font})
            ch.set_x_axis({"num_font": axis_font, "name_font": axis_font})
            if ctype in {"column", "bar"} and n <= 8:
                pass
    ch.set_size({"width": 740, "height": 400})
    try:
        ch.set_style(10)
    except Exception:
        pass
    ws.insert_chart(anchor_row, anchor_col, ch, {"x_offset": 12, "y_offset": 6})


# ---------------------------------------------------------------------------
# Summary sheet helpers
# ---------------------------------------------------------------------------

def _merged_text(ws, fmts, r: int, text: str, *, last_col: int = 6, fmt_key: str = "wrap", chars_per_line: int = 150) -> int:
    """Write wrapped text merged across columns A..last_col. Returns next free row."""
    txt = _excel_str(text)
    lines = 0
    for para in txt.split("\n"):
        lines += max(1, math.ceil(len(para) / chars_per_line))
    if last_col > 0:
        ws.merge_range(r, 0, r, last_col, txt, fmts[fmt_key])
    else:
        ws.write_string(r, 0, txt, fmts[fmt_key])
    ws.set_row(r, max(15, min(lines, 40) * 15))
    return r + 1


def _section(ws, fmts, r: int, title: str, last_col: int = 6) -> int:
    if last_col > 0:
        ws.merge_range(r, 0, r, last_col, title, fmts["section"])
    else:
        ws.write_string(r, 0, title, fmts["section"])
    ws.set_row(r, 22)
    return r + 1


def _table(ws, fmts, r: int, headers: list[str], rows: list[list[Any]], widths: list[int], *, wrap_cols: set[int] | None = None,
           num_cols: set[int] | None = None) -> int:
    wrap_cols = wrap_cols or set()
    num_cols = num_cols or set()
    for j, h in enumerate(headers):
        ws.write_string(r, j, h, fmts["header_num"] if j in num_cols else fmts["header"])
    ws.set_row(r, 20)
    r += 1
    for row in rows:
        n_lines = 1
        for j, v in enumerate(row):
            if j in num_cols and isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
                ws.write_number(r, j, float(v), fmts["num_int"])
                continue
            txt = _excel_str("" if v is None else v)
            fmt = fmts["wrap_border"] if j in wrap_cols else fmts["value"]
            # write as string always so text that starts with '=' is not treated as a formula
            ws.write_string(r, j, txt, fmt)
            if j in wrap_cols:
                w = widths[j] if j < len(widths) else 40
                n_lines = max(n_lines, math.ceil(len(txt) / max(w - 2, 8)) or 1)
        if n_lines > 1:
            ws.set_row(r, min(n_lines, 12) * 14.5)
        r += 1
    return r


def _short(text: str, limit: int = 220) -> str:
    t = re.sub(r"\s+", " ", str(text)).strip()
    return t if len(t) <= limit else t[: limit - 1] + "…"


# ---------------------------------------------------------------------------
# Main writer
# ---------------------------------------------------------------------------

def write_report(
    target: str | Path | Any,
    *,
    source: str | Path,
    cleaned_sheets: list[CleanedSheet],
    active_name: str,
    working_df: pd.DataFrame,
    modified: bool,
    results: list[Any],
    sheet_names: list[str] | None = None,
    cleaned_total_rows: int | None = None,
    working_total_rows: int | None = None,
    cleaned_export_path: str | Path | None = None,
    working_export_path: str | Path | None = None,
) -> None:
    """Write the complete DataButler workbook to a path or file-like object."""
    source = Path(source)
    wb = xlsxwriter.Workbook(target, {"nan_inf_to_errors": False, "strings_to_urls": False, "strings_to_formulas": False, "strings_to_numbers": False})
    try:
        _build_workbook(
            wb, source=source, cleaned_sheets=cleaned_sheets, active_name=active_name, working_df=working_df,
            modified=modified, results=results, cleaned_total_rows=cleaned_total_rows, working_total_rows=working_total_rows,
            cleaned_export_path=cleaned_export_path, working_export_path=working_export_path,
        )
    finally:
        wb.close()


def _build_workbook(wb, *, source: Path, cleaned_sheets: list[CleanedSheet], active_name: str, working_df: pd.DataFrame,
                    modified: bool, results: list[Any], cleaned_total_rows: int | None = None,
                    working_total_rows: int | None = None, cleaned_export_path: str | Path | None = None,
                    working_export_path: str | Path | None = None) -> None:
    fmts = Formats(wb)
    namer = SheetNamer()
    summary_name = namer.reserve("Summary")

    active = next((s for s in cleaned_sheets if s.name == active_name), cleaned_sheets[0])
    rep = active.report

    # ---------------- plan result sheets (so Summary can point to them) ----------
    answer_rows = results
    result_sheet_map: dict[int, tuple[str, int, bool]] = {}   # id(result) -> (sheet_name, rows_written, truncated)
    result_sheets: list[tuple[Any, str]] = []
    for res in results:
        if res.kind in {"table", "chart"} and res.df is not None:
            base = re.sub(r"\s*\[where .*?\]\s*$", "", res.title).strip() or "Result"
            sname = namer.make(base, "Result")
            result_sheets.append((res, sname))

    # reserve cleaned data sheet names up front
    cleaned_active_name = namer.reserve("Cleaned Data")
    other_cleaned: list[tuple[CleanedSheet, str]] = []
    for s in cleaned_sheets:
        if s is active:
            continue
        other_cleaned.append((s, namer.make(f"Clean - {s.name}", "Clean")))
    working_name = namer.reserve("Working Data") if modified else None

    # =========================================================== Summary ======
    ws = wb.add_worksheet(summary_name)
    widths = [34, 17, 12, 11, 10, 56, 44]
    for j, w in enumerate(widths):
        ws.set_column(j, j, w)
    ws.hide_gridlines(2)

    r = 0
    ws.merge_range(r, 0, r, 6, "DataButler Report", fmts["title"])
    ws.set_row(r, 30)
    r += 1
    ws.merge_range(r, 0, r, 6, f"Source: {source.name}   |   {source}", fmts["subtitle"])
    r += 1
    ws.merge_range(r, 0, r, 6, f"Generated: {datetime.now():%Y-%m-%d %H:%M}   |   Active sheet: {active.name}   |   Cleaned & analysed automatically", fmts["subtitle"])
    r += 2

    # ---- 1. cleanup summary
    r = _section(ws, fmts, r, "1. Cleanup summary")
    r = _merged_text(ws, fmts, r, rep.headline())
    r += 1
    total_after = rep.rows_after
    pct_missing = (rep.missing_after / (rep.rows_after * rep.cols_after) * 100) if rep.rows_after and rep.cols_after else 0
    pairs: list[tuple[str, str]] = [
        ("Rows: before -> after cleaning", f"{rep.rows_before:,}  ->  {rep.rows_after:,}"),
        ("Columns: before -> after cleaning", f"{rep.cols_before:,}  ->  {rep.cols_after:,}"),
    ]
    if rep.header_row is not None:
        pairs.append(("Header row found automatically", f"row {rep.header_row + 1}"))
    if rep.duplicates_removed:
        pairs.append(("Duplicate rows removed", f"{rep.duplicates_removed:,}"))
    if rep.empty_rows_removed:
        pairs.append(("Empty rows removed", f"{rep.empty_rows_removed:,}"))
    if rep.empty_cols_removed:
        pairs.append(("Empty columns removed", f"{rep.empty_cols_removed:,}"))
    if rep.get("junk_rows_removed"):
        pairs.append(("Total / footnote rows removed", f"{rep.get('junk_rows_removed'):,}"))
    if rep.get("text_fixed") or rep.get("sentinel_fixed"):
        pairs.append(("Text cells cleaned / placeholders blanked", f"{rep.get('text_fixed'):,} / {rep.get('sentinel_fixed'):,}"))
    if rep.get("number_cells"):
        pairs.append(("Numbers stored as text -> real numbers", f"{rep.get('number_cells'):,} values in {rep.get('number_cols', 0)} column(s)"))
    if rep.get("date_cells"):
        pairs.append(("Dates standardised", f"{rep.get('date_cells'):,} values in {rep.get('date_cols', 0)} column(s)"))
    if rep.get("category_cells"):
        pairs.append(("Inconsistent spellings merged", f"{rep.get('category_cells'):,} cells"))
    if rep.get("bool_cells"):
        pairs.append(("Yes/No values converted to booleans", f"{rep.get('bool_cells'):,}"))
    if rep.get("bad_dropped"):
        pairs.append(("Invalid values left blank", f"{rep.get('bad_dropped'):,}"))
    if rep.get("filled"):
        pairs.append(("Missing cells filled", f"{rep.get('filled'):,}"))
    pairs.append(("Missing cells after cleaning", f"{rep.missing_after:,}  ({pct_missing:.1f}% of all cells)"))
    if cleaned_export_path:
        pairs.append(("Full cleaned data saved to", f"{cleaned_export_path}"))
    if modified:
        n_work_rows = working_total_rows if working_total_rows is not None else len(working_df)
        pairs.append(("Rows x columns after your changes", f"{n_work_rows:,} x {working_df.shape[1]:,}"))
        if working_export_path:
            pairs.append(("Full working data saved to", f"{working_export_path}"))
    ws.write_string(r, 0, "Check", fmts["header"])
    ws.merge_range(r, 1, r, 3, "Result", fmts["header"])
    ws.set_row(r, 20)
    r += 1
    for label, value in pairs:
        ws.write_string(r, 0, label, fmts["label"])
        ws.merge_range(r, 1, r, 3, value, fmts["value"])
        r += 1
    r += 1

    # ---- 2. answers & results (tables, charts, numbers; text actions go to the command log)
    heading_no = 2
    shown = [res for res in answer_rows if res.kind in {"table", "chart", "scalar"}]
    if shown:
        r = _section(ws, fmts, r, f"{heading_no}. Answers & results")
        heading_no += 1
        hdr = ["Result", "Command", "Outcome"]
        ws.write_string(r, 0, hdr[0], fmts["header"])
        ws.merge_range(r, 1, r, 2, hdr[1], fmts["header"])
        ws.merge_range(r, 3, r, 6, hdr[2], fmts["header"])
        ws.set_row(r, 20)
        r += 1
        for res in shown:
            outcome: str
            if res.kind == "scalar":
                outcome = res.message or fmt_num(res.value)
            elif res.kind in {"table", "chart"} and res.df is not None:
                sname = next((nm for rr, nm in result_sheets if rr is res), None)
                bits = [f"{len(res.df):,} row(s) x {res.df.shape[1]} column(s)"]
                if sname:
                    bits.append(f"see sheet '{sname}'" + (" with chart" if res.chart else ""))
                if res.message:
                    bits.append(res.message)
                outcome = " - ".join(bits)
            else:
                outcome = res.message
            cmd_txt = res.command or ""
            ws.write_string(r, 0, _short(res.title, 120), fmts["wrap_border"])
            ws.merge_range(r, 1, r, 2, _short(cmd_txt, 120), fmts["wrap_border"])
            ws.merge_range(r, 3, r, 6, _excel_str(outcome), fmts["wrap_border"])
            lines = max(
                1,
                math.ceil(len(_excel_str(outcome)) / 150),
                math.ceil(len(_short(cmd_txt, 120)) / 34),
                math.ceil(len(_short(res.title, 120)) / 30),
            )
            ws.set_row(r, min(max(lines, 1), 12) * 14.5 + 2)
            r += 1
        r += 1

    # ---- 3. column profile (live working data)
    section_no = heading_no
    r = _section(ws, fmts, r, f"{section_no}. Column profile" + (" (after your changes)" if modified else ""))
    profiles = [profile_column(working_df[c], str(c)) for c in working_df.columns]
    fixes_map: dict[str, list[str]] = {}
    if not modified:
        fixes_map = {p.name: p.fixes for p in rep.columns}
    prof_rows: list[list[Any]] = []
    for p in profiles:
        prof_rows.append([
            p.name, p.type_label, p.count, p.missing, p.unique, p.detail(),
            "; ".join(fixes_map.get(p.name, [])) or "-",
        ])
    r = _table(ws, fmts, r, ["Column", "Detected type", "Non-empty", "Missing", "Unique", "Summary", "Fixes applied"],
               prof_rows, widths, wrap_cols={5, 6}, num_cols={2, 3, 4})
    r += 1
    section_no += 1

    # ---- 4. auto insights
    insights = _build_insights(working_df, profiles, rep if not modified else CleanReport())  # type: ignore[arg-type]
    if insights:
        r = _section(ws, fmts, r, f"{section_no}. Auto insights")
        for line in insights:
            r = _merged_text(ws, fmts, r, "- " + line, fmt_key="wrap")
        r += 1
        section_no += 1

    # ---- 5. changes log
    r = _section(ws, fmts, r, f"{section_no}. What was fixed (change log)")
    changes = list(rep.changes)
    if changes:
        for line in changes:
            r = _merged_text(ws, fmts, r, "- " + line, fmt_key="wrap")
    else:
        r = _merged_text(ws, fmts, r, "Nothing needed fixing.")
    r += 1
    section_no += 1

    # ---- 6. other sheets
    if other_cleaned:
        r = _section(ws, fmts, r, f"{section_no}. Other sheets cleaned")
        for s, _nm in other_cleaned:
            r = _merged_text(ws, fmts, r, f"- Sheet '{s.name}': {s.report.rows_before:,} -> {s.report.rows_after:,} rows. {s.report.headline()}")
        r += 1
        section_no += 1

    # ---- 7. command log (text results like "removed 14 duplicates")
    log_lines: list[str] = []
    for res in results:
        if res.kind == "text":
            first = (res.message or "").split("\n")[0]
            log_lines.append(f"- {res.command}: {_short(first, 260)}" if res.command else f"- {_short(first, 260)}")
        elif res.kind == "save":
            log_lines.append(f"- {res.command}: {res.message}")
    if log_lines:
        r = _section(ws, fmts, r, f"{section_no}. Command log")
        for line in log_lines:
            r = _merged_text(ws, fmts, r, line, fmt_key="wrap")
        r += 1

    # =========================================================== Data sheets =
    def write_data_sheet(sheet_name: str, df: pd.DataFrame, *, autofilter: bool = True,
                         total_rows: int | None = None, export_path: str | Path | None = None) -> None:
        ws_d = wb.add_worksheet(sheet_name)
        n_rows, n_cols = _write_df(ws_d, fmts, df, max_rows=MAX_DATA_ROWS, autofilter=autofilter)
        total = total_rows if total_rows is not None else len(df)
        if total > n_rows:
            if export_path:
                where = f" The complete data ({total:,} rows) is saved in: {export_path}"
            elif len(df) > n_rows:
                where = " Use 'save as name.csv' to export the complete working table."
            else:
                where = ""
            note = f"Preview only: showing the first {n_rows:,} of {total:,} rows.{where}"
            ws_d.merge_range(n_rows + 2, 0, n_rows + 2, max(1, min(n_cols, 10) - 1), note, fmts["note"])
            ws_d.set_row(n_rows + 2, 45)
        elif total_rows is not None and export_path and total > len(df):
            note = f"Preview only: showing the first {len(df):,} of {total:,} rows. The complete data is saved in: {export_path}"
            ws_d.merge_range(len(df) + 2, 0, len(df) + 2, max(1, min(n_cols, 10) - 1), note, fmts["note"])
            ws_d.set_row(len(df) + 2, 30)

    write_data_sheet(cleaned_active_name, active.df, total_rows=cleaned_total_rows, export_path=cleaned_export_path)
    for s, nm in other_cleaned:
        write_data_sheet(nm, s.df)
    if modified and working_name:
        write_data_sheet(working_name, working_df, total_rows=working_total_rows, export_path=working_export_path)

    # =========================================================== Result sheets
    for res, sname in result_sheets:
        ws_r = wb.add_worksheet(sname)
        df_res = res.df
        n_rows, n_cols = _write_df(ws_r, fmts, df_res, max_rows=RESULT_MAX_ROWS, autofilter=len(df_res) <= RESULT_MAX_ROWS)
        if res.chart:
            if n_cols <= 9:
                anchor_row, anchor_col = 1, n_cols + 1
            else:
                anchor_row, anchor_col = min(n_rows, MAX_DATA_ROWS) + 3, 0
            _add_chart(wb, ws_r, fmts, sname, df_res, n_rows, res.chart, anchor_row, anchor_col)
        if len(df_res) > n_rows:
            note = f"Showing the first {n_rows:,} of {len(df_res):,} rows."
            ws_r.merge_range(n_rows + 2, 0, n_rows + 2, max(1, min(n_cols, 8) - 1), note, fmts["note"])
    # write the "note" for truncated results is handled above


def write_clean_report(
    target: str | Path | Any,
    *,
    source: str | Path,
    cleaned_sheets: list[CleanedSheet],
    active_name: str | None = None,
) -> None:
    """Convenience: workbook with Summary + cleaned sheets only."""
    active = next((s for s in cleaned_sheets if s.name == active_name), None) or max(
        cleaned_sheets, key=lambda s: s.df.shape[0] * s.df.shape[1]
    )
    write_report(
        target, source=source, cleaned_sheets=cleaned_sheets, active_name=active.name,
        working_df=active.df, modified=False, results=[],
    )
