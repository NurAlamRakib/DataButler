"""Forgiving file readers.

Every reader returns one or more ``SheetData`` objects: a DataFrame that has
already had its real header row detected and applied, but whose values are
otherwise untouched (cleaning happens later in :mod:`databutler.clean`).
"""

from __future__ import annotations

import csv
import io
import json
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

EXCEL_EXTS = {".xlsx", ".xlsm", ".xltx", ".xltm"}
LEGACY_EXCEL_EXTS = {".xls"}
CSV_EXTS = {".csv", ".tsv", ".txt"}
SUPPORTED_EXTS = EXCEL_EXTS | LEGACY_EXCEL_EXTS | CSV_EXTS | {".json", ".jsonl", ".parquet"}

INVALID_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


class IngestError(Exception):
    """Raised when a file cannot be read."""


@dataclass
class SheetData:
    """A raw table extracted from a file, with headers already applied."""

    name: str
    df: pd.DataFrame
    header_row: int | None = None      # 0-based row in the original sheet where headers were found
    header_label: str = ""             # human readable location, e.g. "row 4"
    notes: list[str] = field(default_factory=list)
    raw_rows: int = 0
    raw_cols: int = 0
    source: str = ""


def safe_sheet_name(name: str, fallback: str = "Sheet") -> str:
    """Return a string that is a legal Excel worksheet name."""
    s = INVALID_SHEET_CHARS.sub(" ", str(name or "")).strip().strip("'")
    s = re.sub(r"\s+", " ", s)
    if not s:
        s = fallback
    return s[:31]


def _is_empty(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    try:
        if v is pd.NA or v is pd.NaT:
            return True
    except Exception:  # pragma: no cover - very old pandas
        pass
    if isinstance(v, str) and not v.strip():
        return True
    return False


_NUM_STR = re.compile(r"^[\s$€£¥₹৳(+-]*\d[\d,.\s]*\)?%?\s*$")
_DATE_STR = re.compile(r"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}([ T]\d{1,2}:\d{2}(:\d{2})?)?$")


def _looks_numeric_or_date_str(s: str) -> bool:
    s = s.strip()
    if not s:
        return True
    if _NUM_STR.match(s):
        return True
    if _DATE_STR.match(s):
        return True
    return False


def _dedupe_names(names: list[str]) -> list[str]:
    """Make column names unique in a case-insensitive way."""
    seen: set[str] = set()
    counts: dict[str, int] = {}
    out: list[str] = []
    for raw in names:
        base = re.sub(r"\s+", " ", str(raw)).strip() or "Column"
        base = base[:200]
        key = base.casefold()
        if key not in seen:
            seen.add(key)
            counts[key] = 1
            out.append(base)
            continue
        n = counts.get(key, 1)
        while True:
            n += 1
            cand = f"{base} ({n})"
            if cand.casefold() not in seen:
                break
        counts[key] = n
        seen.add(cand.casefold())
        out.append(cand)
    return out


def _header_cell_name(v: Any, idx: int) -> str:
    if _is_empty(v):
        return f"Column {idx + 1}"
    s = str(v)
    s = (
        s.replace("\u00a0", " ")
        .replace("\u200b", "")
        .replace("\ufeff", "")
        .replace("\r", " ")
        .replace("\n", " ")
    )
    s = re.sub(r"\s+", " ", s).strip()
    if not s or s.lower().startswith("unnamed:"):
        return f"Column {idx + 1}"
    return s


def _row_score(values: list[Any]) -> float:
    vals = [v for v in values if not _is_empty(v)]
    n = len(vals)
    if n == 0:
        return -1e9
    strs = [v for v in vals if isinstance(v, str)]
    texty = [v for v in strs if not _looks_numeric_or_date_str(v)]
    non_texty = n - len(texty)
    keys = {str(v).strip().casefold() for v in vals}
    uniq = len(keys)
    long_cells = sum(1 for v in strs if len(v) > 100)
    # Repeated identical strings (e.g. a merged title row) should not win.
    repeat_penalty = 0.0
    if n >= 3 and uniq <= max(1, n // 3):
        repeat_penalty = 6.0
    return n * 2.0 + uniq * 2.0 + len(texty) * 0.8 - non_texty * 1.3 - long_cells * 3.0 - repeat_penalty


def _frame_from_rows(raw: pd.DataFrame, name: str, row_offset: int = 0, source: str = "") -> SheetData:
    """Detect the header row of a header-less raw frame and build a table."""
    notes: list[str] = []
    raw = raw.copy()
    raw.columns = list(range(raw.shape[1]))

    # Whitespace-only strings count as empty for structure detection.
    def _blank(v: Any) -> bool:
        return isinstance(v, str) and not v.strip()

    if raw.shape[1] and raw.shape[0]:
        for c in raw.columns:
            col = raw[c]
            if col.dtype == object:
                mask = col.map(_blank)
                if mask.any():
                    raw.loc[mask, c] = np.nan
    raw = raw.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if raw.shape[0] == 0 or raw.shape[1] == 0:
        return SheetData(name=name, df=pd.DataFrame(), header_row=None, notes=["Sheet is empty"], source=source)

    original_index = list(raw.index)
    n_cols = raw.shape[1]
    scan = min(30, raw.shape[0])
    values = raw.iloc[:scan].to_numpy(dtype=object)

    best_pos = None
    best_score = -1e18
    if n_cols == 1:
        # Single-column table: first non-empty row is the header.
        best_pos = 0
    else:
        for i in range(scan):
            row_vals = list(values[i])
            n_filled = sum(1 for v in row_vals if not _is_empty(v))
            if n_filled < 2:
                continue
            score = _row_score(row_vals)
            # Earlier rows win ties (headers come before data).
            if score > best_score + 1e-9:
                best_score = score
                best_pos = i
        if best_pos is None:
            # Only single-cell-ish rows: fall back to first row.
            best_pos = 0

    header_vals = list(raw.iloc[best_pos])
    names = _dedupe_names([_header_cell_name(v, j) for j, v in enumerate(header_vals)])

    data = raw.iloc[best_pos + 1 :].copy()
    data.columns = names
    data = data.reset_index(drop=True)

    # Drop rows that are empty or that repeat the header (common in exports).
    header_key = [str(x).strip().casefold() for x in names]
    keep_mask: list[bool] = []
    drop_header_repeats = 0
    for row in data.itertuples(index=False, name=None):
        if all(_is_empty(v) for v in row):
            keep_mask.append(False)
            continue
        if n_cols >= 2 and [str(v).strip().casefold() if not _is_empty(v) else "" for v in row] == header_key:
            keep_mask.append(False)
            drop_header_repeats += 1
            continue
        keep_mask.append(True)
    data = data.loc[keep_mask].reset_index(drop=True)

    # Drop columns whose data is entirely empty.
    empty_cols = [c for c in data.columns if data[c].map(_is_empty).all()]
    if empty_cols:
        data = data.drop(columns=empty_cols)
        notes.append(f"Ignored {len(empty_cols)} empty column(s).")
    if drop_header_repeats:
        notes.append(f"Ignored {drop_header_repeats} repeated header row(s).")

    header_orig_row = (original_index[best_pos] + row_offset) if best_pos < len(original_index) else None
    label = f"row {header_orig_row + 1}" if header_orig_row is not None else ""
    return SheetData(
        name=name,
        df=data,
        header_row=header_orig_row,
        header_label=label,
        notes=notes,
        raw_rows=data.shape[0],
        raw_cols=data.shape[1],
        source=source,
    )


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

def _fill_merged_cells(ws) -> int:
    """Copy each merged range's top-left value into every cell of the range."""
    try:
        ranges = list(ws.merged_cells.ranges)
    except Exception:
        return 0
    count = 0
    for rng in ranges:
        try:
            top_left = ws.cell(rng.min_row, rng.min_col).value
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    if r == rng.min_row and c == rng.min_col:
                        continue
                    ws.cell(r, c).value = top_left
            count += 1
        except Exception:
            continue
    return count


def _read_excel_modern(path: Path, sheet: str | None) -> list[SheetData]:
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=True, read_only=False)
    out: list[SheetData] = []
    try:
        names = wb.sheetnames
        if sheet:
            match = [n for n in names if n == sheet] or [n for n in names if n.casefold() == sheet.casefold()]
            if not match:
                raise IngestError(f"Sheet '{sheet}' not found. Sheets: {', '.join(names)}")
            names = [match[0]]
        for ws in [wb[n] for n in names]:
            merged = _fill_merged_cells(ws)
            rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
            if not rows:
                out.append(SheetData(name=ws.title, df=pd.DataFrame(), notes=["Sheet is empty"], source=str(path)))
                continue
            # Trim trailing empty rows cheaply before building the frame.
            raw = pd.DataFrame(rows, dtype=object)
            sd = _frame_from_rows(raw, ws.title, source=str(path))
            if merged:
                sd.notes.append(f"Filled {merged} merged cell range(s).")
            out.append(sd)
    finally:
        wb.close()
    return out


def _read_excel_legacy(path: Path, sheet: str | None) -> list[SheetData]:
    try:
        sheets = pd.read_excel(path, sheet_name=None, header=None, engine="xlrd")
    except Exception as exc:  # pragma: no cover
        raise IngestError(f"Could not read legacy Excel file: {exc}") from exc
    out: list[SheetData] = []
    for nm, raw in sheets.items():
        if sheet and nm.casefold() != sheet.casefold():
            continue
        out.append(_frame_from_rows(raw, nm, source=str(path)))
    if not out:
        raise IngestError(f"Sheet '{sheet}' not found.")
    return out


# ---------------------------------------------------------------------------
# CSV / TSV
# ---------------------------------------------------------------------------

def _decode_head(path: Path, max_bytes: int = 262144) -> tuple[str, str]:
    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
        try:
            with open(path, "r", encoding=enc, newline="") as fh:
                return fh.read(max_bytes), enc
        except UnicodeDecodeError:
            continue
    return "", "latin-1"


def _csv_rows(sample: str, delim: str, max_rows: int = 80) -> list[list[str]]:
    rows: list[list[str]] = []
    try:
        reader = csv.reader(io.StringIO(sample, newline=""), delimiter=delim)
        for i, row in enumerate(reader):
            if i >= max_rows:
                break
            rows.append(row)
    except csv.Error:
        pass
    return rows


def _modal_width(rows: list[list[str]]) -> tuple[int, float]:
    widths = [len(r) for r in rows if any(str(c).strip() for c in r)]
    if not widths:
        return 0, 0.0
    counts: dict[int, int] = {}
    for w in widths:
        counts[w] = counts.get(w, 0) + 1
    width, count = max(counts.items(), key=lambda kv: (kv[1], kv[0]))
    return width, count / len(widths)


def sniff_csv(path: Path) -> tuple[str, str, int]:
    """Return (encoding, delimiter, header_row_index) for a delimited text file."""
    sample, enc = _decode_head(path)
    candidates = [",", ";", "\t", "|"]
    if path.suffix.lower() == ".tsv":
        candidates = ["\t", ";", ",", "|"]
    best = (",", 2, 0.0)  # delim, modal width, consistency
    for delim in candidates:
        rows = _csv_rows(sample, delim)
        width, consistency = _modal_width(rows)
        if width >= 2:
            score = consistency * (width - 1)
            if score > best[2] + 1e-9:
                best = (delim, width, score)
    delim = best[0]
    rows = _csv_rows(sample, delim, max_rows=120)
    width, _ = _modal_width(rows)
    if width < 2:
        width, _ = _modal_width(rows)

    header_idx = 0
    if width >= 2:
        header_idx = None
        for i, row in enumerate(rows):
            if len(row) != width:
                continue
            cells = [str(c).strip() for c in row]
            non_empty = [c for c in cells if c]
            if len(non_empty) < max(2, width // 2):
                continue
            texty = sum(1 for c in non_empty if not _looks_numeric_or_date_str(c))
            if texty >= 0.5 * len(non_empty):
                header_idx = i
                break
        if header_idx is None:
            for i, row in enumerate(rows):
                if len(row) == width and any(str(c).strip() for c in row):
                    header_idx = i
                    break
        if header_idx is None:
            header_idx = 0
    else:
        for i, row in enumerate(rows):
            if any(str(c).strip() for c in row):
                header_idx = i
                break
    return enc, delim, header_idx


def read_csv_table(path: Path, nrows: int | None = None) -> tuple[pd.DataFrame, int, str, str]:
    """Read a delimited file as raw strings (no type guessing yet).

    Returns (raw df, header row index, delimiter, encoding).
    """
    enc, delim, header_idx = sniff_csv(path)
    try:
        df = pd.read_csv(
            path,
            sep=delim,
            skiprows=header_idx,
            dtype=str,
            keep_default_na=False,
            na_filter=False,
            encoding=enc,
            encoding_errors="replace",
            skipinitialspace=True,
            engine="c",
            on_bad_lines="warn",
            nrows=nrows,
        )
    except Exception:
        df = pd.read_csv(
            path,
            sep=delim,
            skiprows=header_idx,
            dtype=str,
            keep_default_na=False,
            na_filter=False,
            encoding=enc,
            encoding_errors="replace",
            skipinitialspace=True,
            engine="python",
            on_bad_lines="warn",
            nrows=nrows,
        )
    return df, header_idx, delim, enc


def _read_csv(path: Path, nrows: int | None = None) -> list[SheetData]:
    df, header_idx, delim, enc = read_csv_table(path, nrows=nrows)
    # Use the detected header row explicitly so whitespace / blank names are handled by us.
    # (pandas already used it; unnamed blank columns become "Unnamed: N" and are renamed later.)
    name = safe_sheet_name(path.stem, "Data")
    return [
        SheetData(
            name=name,
            df=df.reset_index(drop=True),
            header_row=header_idx,
            header_label=f"row {header_idx + 1}",
            raw_rows=df.shape[0],
            raw_cols=df.shape[1],
            source=str(path),
            notes=[f"Delimiter '{'TAB' if delim == chr(9) else delim}', encoding {enc}."],
        )
    ]


# ---------------------------------------------------------------------------
# JSON / Parquet
# ---------------------------------------------------------------------------

def _read_json(path: Path) -> list[SheetData]:
    try:
        if path.suffix.lower() == ".jsonl":
            df = pd.read_json(path, lines=True)
        else:
            df = pd.read_json(path)
    except Exception:
        with open(path, "r", encoding="utf-8-sig") as fh:
            obj = json.load(fh)
        if isinstance(obj, dict):
            # {"data": [...]} or {sheet: [...]}
            dict_vals = {k: v for k, v in obj.items() if isinstance(v, list)}
            if len(dict_vals) == 1:
                df = pd.DataFrame(next(iter(dict_vals.values())))
            elif dict_vals:
                out = []
                for k, v in dict_vals.items():
                    out.append(SheetData(name=safe_sheet_name(k, "Data"), df=pd.DataFrame(v), source=str(path)))
                return out
            else:
                df = pd.DataFrame([obj])
        elif isinstance(obj, list):
            df = pd.DataFrame(obj)
        else:
            raise IngestError("Unsupported JSON structure.")
    name = safe_sheet_name(path.stem, "Data")
    return [SheetData(name=name, df=df, raw_rows=df.shape[0], raw_cols=df.shape[1], source=str(path))]


def _read_parquet(path: Path) -> list[SheetData]:
    df = pd.read_parquet(path)
    name = safe_sheet_name(path.stem, "Data")
    return [SheetData(name=name, df=df, raw_rows=df.shape[0], raw_cols=df.shape[1], source=str(path))]


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def read_file(path: str | Path, sheet: str | None = None) -> list[SheetData]:
    """Read any supported file and return its sheet(s) with headers detected."""
    p = Path(path)
    if not p.exists():
        raise IngestError(f"File not found: {p}")
    ext = p.suffix.lower()
    if ext not in SUPPORTED_EXTS:
        raise IngestError(
            f"Unsupported file type '{ext}'. Supported: {', '.join(sorted(SUPPORTED_EXTS))}"
        )
    try:
        if ext in EXCEL_EXTS:
            sheets = _read_excel_modern(p, sheet)
        elif ext in LEGACY_EXCEL_EXTS:
            sheets = _read_excel_legacy(p, sheet)
        elif ext in CSV_EXTS:
            sheets = _read_csv(p)
        elif ext in {".json", ".jsonl"}:
            sheets = _read_json(p)
        elif ext == ".parquet":
            sheets = _read_parquet(p)
        else:  # pragma: no cover
            raise IngestError(f"Unsupported file type '{ext}'.")
    except IngestError:
        raise
    except Exception as exc:
        raise IngestError(f"Could not read {p.name}: {exc}") from exc
    if not sheets:
        raise IngestError(f"No readable sheets found in {p.name}.")
    return sheets
