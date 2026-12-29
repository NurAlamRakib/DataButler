"""Big-file support: chunked CSV cleaning + DuckDB-powered commands.

CSV files above the size threshold (env ``DATABUTLER_BIG_MB``, default 80 MB)
are cleaned in chunks so they never have to fit in memory, written to a
cleaned CSV next to the report, and then analysed with SQL through DuckDB.
"""

from __future__ import annotations

import os
import re
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import duckdb
import numpy as np
import pandas as pd

from .analyze import (
    AGG_LABEL, AmbiguousColumn, AnalysisError, ColumnNotFound, DATE_PARTS, PART_LABEL, _COND_RE, _OP_DISPLAY,
    _cond_op, _parse_value_list, _split_condition_text, agg_column_name, date_columns, resolve_column,
)
from .clean import (
    CleanReport, CleanedSheet, SENTINELS, YES_VALUES, NO_VALUES, _TOTAL_LABEL, _NOTE_WORDS, _build_insights,
    _clean_column_names, _detect_dayfirst, _make_unique, clean_text, column_kind, convert_series, fmt_num,
    make_naive_datetime, parse_number, profile_column,
)
from .ingest import IngestError, safe_sheet_name, sniff_csv

BIG_CHUNK_ROWS = 250_000
BIG_SAMPLE_ROWS = 20_000
BIG_PREVIEW_ROWS = 50_000
BIG_PREVIEW_LIMIT = 5_000
DEFAULT_BIG_MB = 80.0


def big_threshold_bytes() -> int:
    raw = os.environ.get("DATABUTLER_BIG_MB", "")
    try:
        mb = float(raw) if raw.strip() else DEFAULT_BIG_MB
    except ValueError:
        mb = DEFAULT_BIG_MB
    return max(1, int(mb * 1024 * 1024))


# ---------------------------------------------------------------------------
# SQL helpers
# ---------------------------------------------------------------------------

def qi(name: Any) -> str:
    """Quote an SQL identifier."""
    return '"' + str(name).replace('"', '""') + '"'


def ql(value: Any) -> str:
    """Quote an SQL string literal."""
    return "'" + str(value).replace("'", "''") + "'"


def _num_lit(x: float) -> str:
    return repr(float(x))


def _fetch_one(con: duckdb.DuckDBPyConnection, sql: str):
    """Run a query, fully drain the result and return the first row.

    DuckDB connections refuse other work (e.g. ``register``) while a previous result
    handle is still open, so every one-row lookup goes through this helper.
    """
    cur = con.execute(sql)
    rows = cur.fetchall()
    try:
        cur.fetchall()
    except Exception:
        pass
    return rows[0] if rows else None


# ---------------------------------------------------------------------------
# Chunked CSV cleaning
# ---------------------------------------------------------------------------

@dataclass
class ColPlan:
    src_pos: int
    final_name: str
    kind: str
    dayfirst: bool = True
    key_map: dict[str, str] | None = None
    variant_map: dict[str, str] | None = None
    has_variants: bool = True
    bool_map: dict[str, bool] | None = None
    sample_fixes: list[str] = field(default_factory=list)


@dataclass
class BigCleanResult:
    sheet: CleanedSheet
    cleaned_csv: Path
    con: duckdb.DuckDBPyConnection


_DIRTY_TEXT = re.compile(r"[\u00a0\u2007\u202f\u3000\u200b-\u200d\u2060\ufeff\u00ad\t\r\n]|^\s|\s$|\s{2,}")
_SAFE_ASCII = re.compile(r"^[\x21-\x7e](?:[\x20-\x7e]*[\x21-\x7e])?$")


def _norm_cells(s: pd.Series) -> tuple[pd.Series, int, int]:
    """Trim text, remove invisibles and map placeholder values to None."""
    vals = s.tolist()
    out: list[Any] = [None] * len(vals)
    n_text = n_sent = 0
    dirty_search = _DIRTY_TEXT.search
    safe_match = _SAFE_ASCII.match
    clean = clean_text
    for i, v in enumerate(vals):
        if isinstance(v, str):
            if safe_match(v) or not dirty_search(v):
                t = v
            else:
                t = clean(v)
                if t != v:
                    n_text += 1
            if t == "" or t.casefold() in SENTINELS:
                out[i] = None
                n_sent += 1
            else:
                out[i] = t
        else:
            out[i] = v
    return pd.Series(out, index=s.index, dtype=object), n_text, n_sent


def _to_num(v: Any) -> float:
    if v is None:
        return np.nan
    r = parse_number(v)
    return np.nan if r is None else r


def _infer_big_plan(sample: pd.DataFrame) -> tuple[list[ColPlan], list[tuple[str, str]], list[str]]:
    raw_cols = list(sample.columns)
    names, renamed = _clean_column_names([str(c) for c in raw_cols])
    plans: list[ColPlan] = []
    dropped: list[str] = []
    for j, name in enumerate(names):
        raw_name = str(raw_cols[j])
        s, _nt, _ns = _norm_cells(sample.iloc[:, j].astype(object))
        if s.isna().all():
            if re.fullmatch(r"(?i)unnamed:?\s*\d*", raw_name.strip()) or raw_name.strip() == "":
                dropped.append(name)
                continue
            cp = ColPlan(src_pos=j, final_name=name, kind="text", key_map={})
            plans.append(cp)
            continue
        out, kind, fixes, _delta = convert_series(s, name)
        cp = ColPlan(src_pos=j, final_name=name, kind=kind, sample_fixes=fixes)
        if kind in ("date", "datetime"):
            cp.dayfirst = _detect_dayfirst([v for v in s.dropna().tolist() if isinstance(v, str)])
        elif kind == "boolean":
            cp.bool_map = {**{k: True for k in YES_VALUES}, **{k: False for k in NO_VALUES}}
        elif kind == "text":
            vals = s.dropna()
            outs = out.loc[vals.index]
            km: dict[str, str] = {}
            vm: dict[str, str] = {}
            for rv, ov in zip(vals.tolist(), outs.tolist()):
                if isinstance(rv, str) and isinstance(ov, str):
                    km.setdefault(rv.casefold(), ov)
                    if rv != ov:
                        vm[rv] = ov
            cp.key_map = km
            cp.variant_map = vm
            cp.has_variants = bool(vm)
        plans.append(cp)
    return plans, renamed, dropped


def _tail_junk_indices(chunk: pd.DataFrame, plans: list[ColPlan]) -> list[int]:
    """Positions of footer rows (grand totals / footnotes) in the last rows of a chunk."""
    n_tail = min(50, len(chunk))
    if n_tail == 0 or len(plans) < 2:
        return []
    tail = chunk.iloc[-n_tail:].reset_index(drop=True)
    norm = pd.DataFrame({i: _norm_cells(tail.iloc[:, p.src_pos].astype(object))[0] for i, p in enumerate(plans)})
    n_cols = len(plans)
    max_cells = max(3, n_cols // 3 + 1)
    base = len(chunk) - n_tail
    out: list[int] = []
    for i in range(n_tail):
        row = norm.iloc[i]
        nn = row.notna()
        k = int(nn.sum())
        if k == 0:
            continue
        pos = base + i
        labels = [str(v).strip() for v in row.tolist() if isinstance(v, str)]
        if pos >= len(chunk) * 0.5 and k <= max_cells and any(_TOTAL_LABEL.match(lbl) for lbl in labels):
            out.append(pos)
            continue
        if k == 1 and pos >= len(chunk) * 0.6:
            val = str(row[nn].iloc[0])
            low = val.casefold()
            if len(low.split()) >= 4 or ":" in low or low.startswith(_NOTE_WORDS):
                out.append(pos)
    return out


def _process_big_chunk(chunk: pd.DataFrame, plans: list[ColPlan], *, is_last: bool) -> tuple[pd.DataFrame, dict[str, int]]:
    res: dict[str, int] = defaultdict(int)
    res["rows_read"] = int(len(chunk))
    if is_last and len(chunk):
        drop = _tail_junk_indices(chunk, plans)
        if drop:
            res["junk_rows_removed"] += len(drop)
            chunk = chunk.drop(index=chunk.index[drop]).reset_index(drop=True)
    cols: dict[str, pd.Series] = {}
    for p in plans:
        s_raw = chunk.iloc[:, p.src_pos].astype(object)
        s, nt, ns = _norm_cells(s_raw)
        res["text_fixed"] += nt
        res["sentinel_fixed"] += ns
        if p.kind == "number":
            vals = [_to_num(v) for v in s.tolist()]
            ser = pd.to_numeric(pd.Series(vals, index=s.index, dtype="float64"), errors="coerce").astype("float64")
            res["number_cells"] += int(ser.notna().sum())
            res["bad_dropped"] += int((s.notna() & ser.isna()).sum())
        elif p.kind in ("date", "datetime"):
            try:
                ser = pd.to_datetime(s, errors="coerce", format="mixed", dayfirst=p.dayfirst)
            except Exception:
                ser = pd.to_datetime(s, errors="coerce", dayfirst=p.dayfirst)
            ser, _had_tz = make_naive_datetime(ser)   # timezone-aware timestamps -> naive UTC
            if p.kind == "date":
                ser = ser.dt.normalize()
            res["date_cells"] += int(ser.notna().sum())
            res["bad_dropped"] += int((s.notna() & ser.isna()).sum())
        elif p.kind == "boolean":
            mp = p.bool_map or {}
            ser = s.map(lambda v: mp.get(v.casefold()) if isinstance(v, str) else None).astype("boolean")
            res["bool_cells"] += int(ser.notna().sum())
        else:
            if p.has_variants:
                km = p.key_map or {}
                vm = p.variant_map or {}
                ser = s.map(lambda v: (vm.get(v) or km.get(v.casefold(), v)) if isinstance(v, str) else v)
                before = s.fillna("\x00")
                res["category_cells"] += int((ser.fillna("\x00") != before).sum())
            else:
                ser = s
        cols[p.final_name] = ser.reset_index(drop=True)
    df = pd.DataFrame(cols)
    empty = df.isna().all(axis=1)
    if empty.any():
        res["empty_rows_removed"] += int(empty.sum())
        df = df.loc[~empty].reset_index(drop=True)
    return df, dict(res)


def clean_big_csv(path: str | Path, output_dir: str | Path, *, chunk_rows: int | None = None,
                  sample_rows: int | None = None) -> BigCleanResult:
    """Clean a large CSV in chunks, save ``<stem>_cleaned.csv`` and return a cached DuckDB table."""
    chunk_rows = int(chunk_rows or BIG_CHUNK_ROWS)
    sample_rows = int(sample_rows or BIG_SAMPLE_ROWS)
    path = Path(path).expanduser().resolve()
    output_dir = Path(output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    size_mb = path.stat().st_size / (1024 * 1024)
    enc, delim, header_idx = sniff_csv(path)
    kwargs = dict(
        sep=delim, skiprows=header_idx, dtype=str, keep_default_na=False, na_filter=False,
        encoding=enc, encoding_errors="replace", skipinitialspace=True, engine="c", on_bad_lines="warn",
    )
    try:
        sample = pd.read_csv(path, nrows=sample_rows, **kwargs)
    except Exception:
        kwargs["engine"] = "python"
        sample = pd.read_csv(path, nrows=sample_rows, **kwargs)
    if sample.shape[1] == 0:
        raise IngestError("The CSV file appears to be empty.")

    plans, renamed, dropped_cols = _infer_big_plan(sample)
    if not plans:
        raise IngestError("No usable columns were found in the CSV file.")
    n_src_cols = sample.shape[1]

    counters: dict[str, int] = defaultdict(int)
    rows_in_parts = 0
    chunks_written = 0
    cleaned_csv = output_dir / f"{path.stem}_cleaned.csv"
    con = duckdb.connect()

    def _emit(raw_chunk: pd.DataFrame, is_last: bool) -> None:
        """Clean one chunk and append it straight into the DuckDB table (no pyarrow needed)."""
        nonlocal rows_in_parts, chunks_written
        df, c = _process_big_chunk(raw_chunk, plans, is_last=is_last)
        for k, v in c.items():
            counters[k] += int(v)
        if len(df):
            con.register("__part_df", df)
            try:
                if chunks_written == 0:
                    con.execute("CREATE TABLE cleaned_big AS SELECT * FROM __part_df")
                else:
                    con.execute("INSERT INTO cleaned_big SELECT * FROM __part_df")
            finally:
                con.unregister("__part_df")
            chunks_written += 1
            rows_in_parts += len(df)

    reader = pd.read_csv(path, chunksize=chunk_rows, **kwargs)
    prev: pd.DataFrame | None = None
    for chunk in reader:
        if prev is not None:
            _emit(prev, is_last=False)
        prev = chunk
    if prev is not None:
        _emit(prev, is_last=True)
    if chunks_written == 0:
        raise IngestError("No data rows were found in the CSV file.")

    # global de-duplication across chunks, then write the cleaned CSV next to the report
    con.execute("CREATE TABLE cleaned_big_dedup AS SELECT DISTINCT * FROM cleaned_big")
    con.execute("DROP TABLE cleaned_big")
    con.execute("ALTER TABLE cleaned_big_dedup RENAME TO cleaned_big")
    rows_after = int(_fetch_one(con, "SELECT COUNT(*) FROM cleaned_big")[0])
    duplicates_removed = max(rows_in_parts - rows_after, 0)
    csv_sql = str(cleaned_csv).replace("'", "''")
    con.execute(f"COPY cleaned_big TO '{csv_sql}' (HEADER, DELIMITER ',')")
    preview_df = con.execute(f"SELECT * FROM cleaned_big LIMIT {BIG_PREVIEW_ROWS}").df()

    cols = list(preview_df.columns)
    n_cols = len(cols)
    if n_cols:
        count_expr = " + ".join(f"COUNT({qi(c)})" for c in cols)
        non_null = int(_fetch_one(con, f"SELECT {count_expr} FROM cleaned_big")[0])
        missing_after = rows_after * n_cols - non_null
    else:
        missing_after = 0

    # ---------------- report ----------------
    kind_labels = {"number": "Number", "date": "Date", "datetime": "Date & time", "boolean": "Yes/No", "text": "Text"}
    profiles = []
    for p in plans:
        if p.final_name not in preview_df.columns:
            continue
        prof = profile_column(preview_df[p.final_name], p.final_name)
        prof.fixes = []
        if prof.kind == "number":
            prof.fixes = ["Converted text values to numbers"]
        elif prof.kind in ("date", "datetime"):
            prof.fixes = ["Standardised dates to one consistent format"]
        elif prof.kind == "boolean":
            prof.fixes = ["Converted yes/no values to booleans"]
        elif prof.kind == "text" and counters.get("category_cells"):
            prof.fixes = ["Merged inconsistent spellings"]
        profiles.append(prof)

    counters_out = dict(counters)
    counters_out["number_cols"] = sum(1 for p in plans if p.kind == "number")
    counters_out["date_cols"] = sum(1 for p in plans if p.kind in ("date", "datetime"))
    rep = CleanReport(
        sheet=safe_sheet_name(path.stem, "Data"),
        rows_before=counters.get("rows_read", 0),
        cols_before=n_src_cols,
        rows_after=rows_after,
        cols_after=n_cols,
        duplicates_removed=duplicates_removed,
        empty_rows_removed=counters.get("empty_rows_removed", 0),
        empty_cols_removed=len(dropped_cols),
        missing_after=missing_after,
        missing_before_fill=missing_after,
        header_row=header_idx,
        renamed_columns=renamed,
        columns=profiles,
        counters=counters_out,
    )
    rep.rows_before = counters.get("rows_read", 0)

    changes = [
        f"Large-file mode: {size_mb:,.1f} MB CSV cleaned in chunks of {chunk_rows:,} rows (header at row {header_idx + 1})",
        f"Cleaned copy saved as CSV: {cleaned_csv}",
    ]
    if renamed:
        changes.append("Cleaned column names: " + "; ".join(f"'{a}' -> '{b}'" for a, b in renamed[:8]))
    if dropped_cols:
        changes.append(f"Removed {len(dropped_cols)} empty trailing column(s)")
    n_text = counters.get("text_fixed", 0) + counters.get("sentinel_fixed", 0)
    if n_text:
        changes.append(
            f"Trimmed / cleaned {counters.get('text_fixed', 0):,} text cell(s); treated {counters.get('sentinel_fixed', 0):,} placeholder value(s) as missing"
        )
    if counters.get("empty_rows_removed"):
        changes.append(f"Removed {counters['empty_rows_removed']:,} empty row(s)")
    if counters.get("junk_rows_removed"):
        changes.append(f"Removed {counters['junk_rows_removed']:,} total/footnote row(s) at the end of the file")
    if counters.get("number_cells"):
        changes.append(f"Converted {counters['number_cells']:,} value(s) stored as text to numbers ({counters_out['number_cols']} column(s))")
    if counters.get("date_cells"):
        changes.append(f"Standardised {counters['date_cells']:,} date value(s) ({counters_out['date_cols']} column(s))")
    if counters.get("category_cells"):
        changes.append(f"Merged {counters['category_cells']:,} inconsistent spelling(s) into consistent category names")
    if counters.get("bool_cells"):
        changes.append(f"Converted {counters['bool_cells']:,} yes/no value(s) to booleans")
    if counters.get("bad_dropped"):
        changes.append(f"Blanked {counters['bad_dropped']:,} invalid value(s) that could not be parsed")
    if duplicates_removed:
        changes.append(f"Removed {duplicates_removed:,} exact duplicate row(s)")
    changes.append(
        f"Column statistics and insights below are based on the first {min(rows_after, BIG_PREVIEW_ROWS):,} cleaned rows "
        f"(the full cleaned data has {rows_after:,} rows)."
    )
    rep.changes = changes
    insights = _build_insights(preview_df, profiles, rep)
    if rows_after > BIG_PREVIEW_ROWS:
        insights.append(f"Note: statistics above are estimated from the first {BIG_PREVIEW_ROWS:,} of {rows_after:,} rows")
    rep.insights = insights
    # fix the wording of insights that mention the preview
    rep.changes.insert(1, f"Rows: {rep.rows_before:,} read -> {rep.rows_after:,} after cleaning")

    sheet = CleanedSheet(name=rep.sheet, df=preview_df, report=rep, raw=None)
    return BigCleanResult(sheet=sheet, cleaned_csv=cleaned_csv, con=con)


# ---------------------------------------------------------------------------
# SQL generation
# ---------------------------------------------------------------------------

def _check_big_numeric(schema: pd.DataFrame, col: str, agg: str) -> None:
    if agg in {"sum", "mean", "median", "std"} and column_kind(schema[col]) != "number":
        numeric = [c for c in schema.columns if column_kind(schema[c]) == "number"]
        raise AnalysisError(
            f"Column '{col}' is {column_kind(schema[col])}, so I can't calculate {AGG_LABEL.get(agg, agg).lower()} for it. "
            f"Numeric columns: {', '.join(numeric) if numeric else 'none'}"
        )


def _clean_cond_text(text: str) -> str:
    return re.sub(r"^(?:where|with|that have|having|filter(?: by)?|only|for which)\s+", "", text.strip(), flags=re.I).strip()


def _date_part_sql(schema: pd.DataFrame, phrase: str) -> tuple[str, str] | None:
    """Resolve a date-part condition phrase to (column label, DuckDB SQL text expression)."""
    t = re.sub(r"\s+", " ", str(phrase).strip().strip("'\"")).strip()
    if not t:
        return None
    low = t.casefold()
    part: str | None = None
    dc: str | None = None
    if low in DATE_PARTS:
        dcols = date_columns(schema)
        if not dcols:
            return None
        part, dc = DATE_PARTS[low], dcols[0]
    else:
        for part_key in sorted(DATE_PARTS, key=len, reverse=True):
            m = re.fullmatch(rf"{re.escape(part_key)}\s+(?:of|from)\s+(.+)", t, flags=re.I)
            if m:
                dc = resolve_column(schema, m.group(1))
                if column_kind(schema[dc]) not in ("date", "datetime"):
                    raise AnalysisError(f"'{dc}' is not a date column, so it has no {part_key}.")
                part = DATE_PARTS[part_key]
                break
            m = re.fullmatch(rf"(.+?)\s+(?:by\s+)?{re.escape(part_key)}", t, flags=re.I)
            if m:
                try:
                    candidate = resolve_column(schema, m.group(1))
                except AnalysisError:
                    continue
                if column_kind(schema[candidate]) not in ("date", "datetime"):
                    continue
                dc, part = candidate, DATE_PARTS[part_key]
                break
    if part is None or dc is None:
        return None
    q = qi(dc)
    if part == "year":
        expr = f"strftime({q}, '%Y')"
    elif part == "month":
        expr = f"strftime({q}, '%Y-%m')"
    elif part == "quarter":
        expr = f"(strftime({q}, '%Y') || '-Q' || CAST(quarter({q}) AS VARCHAR))"
    elif part == "week":
        expr = f"strftime({q}, '%G-W%V')"
    elif part == "day":
        expr = f"strftime({q}, '%Y-%m-%d')"
    elif part == "weekday":
        expr = _WEEKDAY_SQL.format(q=q)
    elif part == "month_name":
        expr = _MONTHNAME_SQL.format(q=q)
    else:
        return None
    return f"{PART_LABEL[part]} ({dc})", expr


def cond_sql(schema: pd.DataFrame, text: str) -> tuple[str, list[str]]:
    """Translate a natural-language filter into a SQL WHERE expression."""
    text = _clean_cond_text(text)
    if not text:
        raise AnalysisError("No filter condition was given.")
    parts = _split_condition_text(text)
    clauses: list[str] = []
    descs: list[str] = []
    for part in parts:
        m = _COND_RE.match(part.strip())
        if not m:
            raise AnalysisError(f"I couldn't understand the condition '{part}'. Try: region = Dhaka and sales > 1000")
        col_phrase = m.group("col").strip()
        op_raw = _cond_op(m)
        op = op_raw
        val = m.group("val").strip()
        # date parts are checked before fuzzy column matching; an exact column name still wins
        exact = [str(c) for c in schema.columns if str(c).casefold() == col_phrase.casefold()]
        part = None if len(exact) == 1 else _date_part_sql(schema, col_phrase)
        if part is not None:
            col, q = part        # q is a SQL text expression for the date part
            kind = "text"
        else:
            col = resolve_column(schema, col_phrase)
            kind = column_kind(schema[col])
            q = qi(col)
        shown_op = _OP_DISPLAY.get(op, op)

        if op in {"is empty", "is null", "is not empty", "is not null"}:
            is_empty = op in {"is empty", "is null"}
            if kind == "text":
                expr = f"({q} IS NULL OR TRIM(CAST({q} AS VARCHAR)) = '')"
            else:
                expr = f"({q} IS NULL)"
            clauses.append(expr if is_empty else f"NOT {expr}")
            descs.append(f"{col} {'is empty' if is_empty else 'is not empty'}")
            continue

        if val == "" and op not in {"=", "=="}:
            raise AnalysisError(f"Missing value after '{op_raw}' in '{part}'.")
        if len(val) >= 2 and val[0] == val[-1] and val[0] in "'\"":
            val = val[1:-1]

        if kind == "number":
            if op in {"in", "not in"}:
                nums = [parse_number(x) for x in _parse_value_list(val)]
                if any(n is None for n in nums):
                    raise AnalysisError(f"'{val}' contains something that is not a number.")
                clauses.append(f"{q} {'NOT IN' if op == 'not in' else 'IN'} ({', '.join(_num_lit(n) for n in nums)})")
                descs.append(f"{col} {shown_op} ({', '.join(fmt_num(n) for n in nums)})")
                continue
            if op in {"contains", "not contains", "doesn't contain", "does not contain", "starts with", "ends with"}:
                tq = f"CAST({q} AS VARCHAR)"
                lit = ql(val.casefold())
                if op == "contains":
                    clauses.append(f"contains(lower({tq}), {lit})")
                elif op == "starts with":
                    clauses.append(f"starts_with(lower({tq}), {lit})")
                elif op == "ends with":
                    clauses.append(f"ends_with(lower({tq}), {lit})")
                else:
                    clauses.append(f"({q} IS NOT NULL AND NOT contains(lower({tq}), {lit}))")
                descs.append(f"{col} {shown_op} {val}")
                continue
            num = parse_number(val)
            if num is None:
                raise AnalysisError(f"'{val}' is not a number (column '{col}' is numeric).")
            sql_op = {"=": "=", "==": "=", "is": "=", "!=": "<>", "<>": "<>", "is not": "<>", ">": ">", ">=": ">=", "<": "<", "<=": "<="}.get(op)
            if sql_op is None:
                raise AnalysisError(f"Operator '{op_raw}' does not work on numeric column '{col}'.")
            clauses.append(f"{q} {sql_op} {_num_lit(num)}")
            descs.append(f"{col} {shown_op} {fmt_num(num)}")
            continue

        if kind in ("date", "datetime"):
            if op in {"contains", "not contains", "doesn't contain", "does not contain", "starts with", "ends with"}:
                tq = f"strftime({q}, '%Y-%m-%d %H:%M:%S')"
                lit = ql(val.casefold())
                if op == "contains":
                    clauses.append(f"contains({tq}, {lit})")
                elif op == "starts with":
                    clauses.append(f"starts_with({tq}, {lit})")
                elif op == "ends with":
                    clauses.append(f"ends_with({tq}, {lit})")
                else:
                    clauses.append(f"({q} IS NOT NULL AND NOT contains({tq}, {lit}))")
                descs.append(f"{col} {shown_op} {val}")
                continue
            if op in {"in", "not in"}:
                ts = [pd.to_datetime(x, dayfirst=True, errors="coerce") for x in _parse_value_list(val)]
                if any(pd.isna(t) for t in ts):
                    raise AnalysisError(f"'{val}' contains something that is not a date.")
                lits = ", ".join(f"DATE '{t:%Y-%m-%d}'" for t in ts)
                clauses.append(f"CAST({q} AS DATE) {'NOT IN' if op == 'not in' else 'IN'} ({lits})")
                descs.append(f"{col} {shown_op} ({', '.join(t.strftime('%Y-%m-%d') for t in ts)})")
                continue
            ts = pd.to_datetime(val, dayfirst=True, errors="coerce")
            if pd.isna(ts):
                raise AnalysisError(f"'{val}' is not a recognisable date for column '{col}'.")
            date_only = kind == "date" or (ts == ts.normalize())
            col_expr = f"CAST({q} AS DATE)" if date_only else q
            lit = f"DATE '{ts:%Y-%m-%d}'" if date_only else f"TIMESTAMP '{ts:%Y-%m-%d %H:%M:%S}'"
            sql_op = {"=": "=", "==": "=", "is": "=", "!=": "<>", "<>": "<>", "is not": "<>", ">": ">", ">=": ">=", "<": "<", "<=": "<="}.get(op)
            if sql_op is None:
                raise AnalysisError(f"Operator '{op_raw}' does not work on date column '{col}'.")
            clauses.append(f"{col_expr} {sql_op} {lit}")
            descs.append(f"{col} {shown_op} {ts:%Y-%m-%d}")
            continue

        if kind == "boolean":
            low = val.casefold()
            if low in {"true", "yes", "y", "1"}:
                b = True
            elif low in {"false", "no", "n", "0"}:
                b = False
            else:
                raise AnalysisError(f"'{val}' is not yes/no (column '{col}' is a yes/no column).")
            if op in {"=", "==", "is"}:
                clauses.append(f"{q} = {'TRUE' if b else 'FALSE'}")
                descs.append(f"{col} = {'Yes' if b else 'No'}")
            elif op in {"!=", "<>", "is not"}:
                clauses.append(f"({q} IS NOT NULL AND {q} <> {'TRUE' if b else 'FALSE'})")
                descs.append(f"{col} = {'No' if b else 'Yes'}")
            else:
                raise AnalysisError(f"Operator '{op_raw}' does not work on yes/no column '{col}'.")
            continue

        # text
        low_expr = f"lower({q})"
        non_empty = f"{q} IS NOT NULL"
        v = val.casefold()
        if op in {"in", "not in"}:
            raw_items = _parse_value_list(val)
            lits = ", ".join(ql(x.casefold()) for x in raw_items)
            core = f"{low_expr} IN ({lits})"
            clauses.append(f"({core})" if op == "in" else f"({non_empty} AND NOT {core})")
            descs.append(f"{col} {shown_op} ({', '.join(raw_items)})")
        elif op in {"=", "==", "is"}:
            clauses.append(f"({low_expr} = {ql(v)} AND TRIM(CAST({q} AS VARCHAR)) <> '')")
            descs.append(f"{col} {shown_op} {val}")
        elif op in {"!=", "<>", "is not"}:
            clauses.append(f"({low_expr} <> {ql(v)} AND TRIM(CAST({q} AS VARCHAR)) <> '')")
            descs.append(f"{col} {shown_op} {val}")
        elif op == "contains":
            clauses.append(f"contains({low_expr}, {ql(v)})")
            descs.append(f"{col} {shown_op} {val}")
        elif op in {"not contains", "doesn't contain", "does not contain"}:
            clauses.append(f"({non_empty} AND NOT contains({low_expr}, {ql(v)}))")
            descs.append(f"{col} {shown_op} {val}")
        elif op == "starts with":
            clauses.append(f"starts_with({low_expr}, {ql(v)})")
            descs.append(f"{col} {shown_op} {val}")
        elif op == "ends with":
            clauses.append(f"ends_with({low_expr}, {ql(v)})")
            descs.append(f"{col} {shown_op} {val}")
        elif op in {">", ">=", "<", "<="}:
            clauses.append(f"({low_expr} {op} {ql(v)} AND TRIM(CAST({q} AS VARCHAR)) <> '')")
            descs.append(f"{col} {shown_op} {val}")
        else:
            raise AnalysisError(f"Operator '{op_raw}' does not work on text values.")
    return " AND ".join(clauses), descs


_PART_FROM_LABEL = {"Year": "year", "Month": "month", "Quarter": "quarter", "Week": "week", "Weekday": "weekday", "Day": "day", "Month Name": "month_name"}
_MONTH_NAMES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
_WEEKDAY_SQL = "CASE isodow({q}) WHEN 1 THEN 'Mon' WHEN 2 THEN 'Tue' WHEN 3 THEN 'Wed' WHEN 4 THEN 'Thu' WHEN 5 THEN 'Fri' WHEN 6 THEN 'Sat' WHEN 7 THEN 'Sun' END"
_MONTHNAME_SQL = "CASE month({q}) " + " ".join(f"WHEN {i + 1} THEN '{m}'" for i, m in enumerate(_MONTH_NAMES)) + " END"


def _temporal_sql(schema: pd.DataFrame, name: str, is_temporal: bool) -> tuple[str, str]:
    """Return (select_expression, order_expression) for a group term."""
    if not is_temporal:
        return qi(name), qi(name)
    m = re.match(r"^(Month Name|Weekday|Quarter|Month|Year|Week|Day)(?: \((.+)\))?$", str(name))
    if not m:
        raise AnalysisError(f"Unsupported grouping '{name}' for large files.")
    label, dc = m.group(1), m.group(2)
    if dc is None:
        dcols = date_columns(schema)
        if not dcols:
            raise AnalysisError(f"'{name}' needs a date column, but this table has no date column.")
        dc = dcols[0]
    q = qi(dc)
    part = _PART_FROM_LABEL[label]
    if part == "year":
        e = f"strftime({q}, '%Y')"
    elif part == "month":
        e = f"strftime({q}, '%Y-%m')"
    elif part == "quarter":
        e = f"(strftime({q}, '%Y') || '-Q' || CAST(quarter({q}) AS VARCHAR))"
    elif part == "week":
        e = f"strftime({q}, '%G-W%V')"
    elif part == "weekday":
        e = _WEEKDAY_SQL.format(q=q)
        return e, f"isodow({q})"
    elif part == "day":
        e = f"strftime({q}, '%Y-%m-%d')"
    else:
        e = _MONTHNAME_SQL.format(q=q)
        return e, f"month({q})"
    return e, e


def _agg_sql(agg: str, col_sql: str) -> str:
    return {
        "sum": f"SUM({col_sql})", "mean": f"AVG({col_sql})", "median": f"MEDIAN({col_sql})",
        "max": f"MAX({col_sql})", "min": f"MIN({col_sql})", "count": f"COUNT({col_sql})",
        "std": f"STDDEV_SAMP({col_sql})", "nunique": f"COUNT(DISTINCT {col_sql})",
    }[agg]


def _fill_constant_sql(kind: str, raw: str) -> tuple[str | None, str]:
    """Return (sql_literal, display) for a constant fill value; None if it cannot be parsed."""
    if kind == "number":
        num = parse_number(raw)
        if num is None:
            return None, ""
        return _num_lit(num), fmt_num(num)
    if kind in ("date", "datetime"):
        try:
            ts = pd.to_datetime(raw, dayfirst=True)
        except Exception:
            return None, ""
        if pd.isna(ts):
            return None, ""
        if kind == "date":
            return f"DATE '{ts:%Y-%m-%d}'", ts.strftime("%Y-%m-%d")
        return f"TIMESTAMP '{ts:%Y-%m-%d %H:%M:%S}'", ts.strftime("%Y-%m-%d %H:%M")
    if kind == "boolean":
        low = raw.casefold()
        if low in {"yes", "true", "y", "1"}:
            return "TRUE", "Yes"
        if low in {"no", "false", "n", "0"}:
            return "FALSE", "No"
        return None, ""
    return ql(raw), raw


# ---------------------------------------------------------------------------
# DuckDB engine
# ---------------------------------------------------------------------------

class BigEngine:
    """Runs parsed commands against the working view inside DuckDB."""

    def __init__(self, con: duckdb.DuckDBPyConnection, schema: pd.DataFrame, table: str = "cleaned_big"):
        self.con = con
        self.schema = schema
        self.base_table = table
        self.current = "v0"
        self._n = 0
        self.con.execute(f"CREATE OR REPLACE VIEW v0 AS SELECT * FROM {qi(table)}")

    # ------------------------------------------------------------ utilities
    def count(self, view: str | None = None) -> int:
        return int(_fetch_one(self.con, f"SELECT COUNT(*) FROM {view or self.current}")[0])

    def query(self, sql: str) -> pd.DataFrame:
        return self.con.execute(sql).df()

    def new_view(self, select_sql: str) -> str:
        self._n += 1
        name = f"v{self._n}"
        self.con.execute(f"CREATE OR REPLACE VIEW {name} AS {select_sql}")
        return name

    def _cur(self) -> str:
        return self.current

    # ------------------------------------------------------------ read-only
    def aggregate(self, values: list[str], agg: str, groups: list[tuple[str, Any, bool]], *, filter_text: str | None = None,
                  limit: int | None = None, sort_dir: str | None = None) -> tuple[pd.DataFrame, str | None]:
        schema = self.schema
        for v in values:
            _check_big_numeric(schema, v, agg)
        where = ""
        filter_desc = None
        if filter_text:
            wsql, descs = cond_sql(schema, filter_text)
            where = f" WHERE {wsql}"
            filter_desc = " and ".join(descs)
        cur = self._cur()
        if not groups:
            rows = []
            if not values:
                n = int(_fetch_one(self.con, f"SELECT COUNT(*) FROM {cur}{where}")[0])
                rows.append({"Metric": "Row count", "Value": float(n)})
            else:
                for v in values:
                    val = _fetch_one(self.con, f"SELECT {_agg_sql(agg, qi(v))} FROM {cur}{where}")[0]
                    rows.append({"Metric": agg_column_name(agg, v), "Value": None if val is None else float(val)})
            return pd.DataFrame(rows), filter_desc

        raw_group_names = [g[0] for g in groups]
        group_exprs: list[str] = []
        order_exprs: list[str] = []
        for gname, _series, is_t in groups:
            e, o = _temporal_sql(schema, gname, is_t)
            group_exprs.append(e)
            order_exprs.append(o)
        aliases: list[str] = []
        if values:
            for v in values:
                aliases.append(agg_column_name(agg, v))
        else:
            aliases = ["Count"]
        out_names = _make_unique(raw_group_names + aliases)
        g_out = out_names[: len(groups)]
        v_out = out_names[len(groups):]
        sel = [f"{e} AS {qi(nm)}" for e, nm in zip(group_exprs, g_out)]
        if values:
            for v, al in zip(values, v_out):
                sel.append(f"{_agg_sql(agg, qi(v))} AS {qi(al)}")
        else:
            sel.append(f"COUNT(*) AS {qi(v_out[0])}")
        sql = f"SELECT {', '.join(sel)} FROM {cur}{where} GROUP BY {', '.join(group_exprs)}"
        any_temporal = any(is_t for *_, is_t in groups)
        first_val = v_out[0]
        tie = "".join(f", {qi(nm)} ASC NULLS LAST" for nm in g_out)
        if sort_dir in ("asc", "ascending"):
            sql += f" ORDER BY {qi(first_val)} ASC NULLS LAST{tie}"
        elif sort_dir in ("desc", "descending"):
            sql += f" ORDER BY {qi(first_val)} DESC NULLS LAST{tie}"
        elif any_temporal:
            parts = []
            for (gname, _s, is_t), nm, oe in zip(groups, g_out, order_exprs):
                parts.append(f"{oe} ASC NULLS LAST")
            sql += " ORDER BY " + ", ".join(parts)
        else:
            sql += f" ORDER BY {qi(first_val)} DESC NULLS LAST, " + ", ".join(f"{qi(nm)} ASC NULLS LAST" for nm in g_out)
        if limit:
            sql += f" LIMIT {int(limit)}"
        df = self.query(sql)
        for nm in g_out:
            df[nm] = df[nm].map(lambda v: "(blank)" if (v is None or (isinstance(v, float) and np.isnan(v))) else v)
        return df, filter_desc

    def all_columns_agg(self, agg: str) -> pd.DataFrame:
        """Aggregate every column (numeric columns; count covers all columns) inside DuckDB."""
        cols = [str(c) for c in self.schema.columns]
        use = cols if agg == "count" else [c for c in cols if column_kind(self.schema[c]) == "number"]
        if not use:
            return pd.DataFrame({"Column": [], "Value": []})
        fn = {"sum": "SUM", "mean": "AVG", "median": "MEDIAN", "max": "MAX", "min": "MIN",
              "std": "STDDEV_SAMP", "count": "COUNT"}.get(agg, "SUM")
        exprs = ", ".join(f"{fn}({qi(c)}) AS c{i}" for i, c in enumerate(use))
        df = self.query(f"SELECT {exprs} FROM {self._cur()}")
        vals = df.iloc[0].tolist() if len(df) else [None] * len(use)
        clean_vals: list[float] = []
        for v in vals:
            try:
                clean_vals.append(np.nan if v is None or pd.isna(v) else float(v))
            except (TypeError, ValueError):
                clean_vals.append(np.nan)
        return pd.DataFrame({"Column": use, "Value": clean_vals})

    def all_rows_agg(self, agg: str) -> float | None:
        """One overall number across all numeric values in all rows."""
        if agg == "count":
            return float(self.count())
        nums = [str(c) for c in self.schema.columns if column_kind(self.schema[c]) == "number"]
        if not nums:
            return None
        cur = self._cur()
        if agg == "sum":
            expr = " + ".join(f"COALESCE(SUM({qi(c)}), 0)" for c in nums)
            v = self.query(f"SELECT {expr} AS v FROM {cur}").iloc[0, 0]
            return float(v or 0)
        if agg == "mean":
            total_expr = " + ".join(f"COALESCE(SUM({qi(c)}), 0)" for c in nums)
            cnt_expr = " + ".join(f"COUNT({qi(c)})" for c in nums)
            row = self.query(f"SELECT ({total_expr}) AS s, ({cnt_expr}) AS n FROM {cur}")
            s, n = row.iloc[0, 0], row.iloc[0, 1]
            return float(s) / float(n) if n else None
        if agg in {"max", "min", "median", "std"}:
            sub = " UNION ALL ".join(f"SELECT {qi(c)} AS x FROM {cur}" for c in nums)
            fn = {"max": "MAX", "min": "MIN", "median": "MEDIAN", "std": "STDDEV_SAMP"}[agg]
            v = self.query(f"SELECT {fn}(x) AS v FROM ({sub}) t").iloc[0, 0]
            return float(v) if v is not None and not pd.isna(v) else None
        return None

    def preview(self, n: int, which: str = "head") -> tuple[pd.DataFrame, int]:
        cur = self._cur()
        total = self.count()
        if which == "tail":
            offset = max(total - n, 0)
            df = self.query(f"SELECT * FROM {cur} LIMIT {int(n)} OFFSET {int(offset)}")
        else:
            df = self.query(f"SELECT * FROM {cur} LIMIT {int(n)}")
        return df, total

    def top_rows(self, n: int, col: str, direction: str) -> pd.DataFrame:
        d = "DESC" if direction == "desc" else "ASC"
        return self.query(f"SELECT * FROM {self._cur()} ORDER BY {qi(col)} {d} NULLS LAST LIMIT {int(n)}")

    def histogram(self, col: str, bins: int = 10) -> pd.DataFrame:
        cur = self._cur()
        q = qi(col)
        stats = _fetch_one(self.con, f"SELECT MIN({q}), MAX({q}), COUNT(DISTINCT {q}) FROM {cur} WHERE {q} IS NOT NULL")
        mn, mx, nd = stats
        if mn is None or mx is None:
            raise AnalysisError(f"Column '{col}' has no numeric values to plot.")
        mn, mx = float(mn), float(mx)
        if mn == mx:
            return pd.DataFrame({"Range": [f"{fmt_num(mn)}"], "Count": [self.count()]})
        nb = int(max(2, min(bins, int(nd) if nd else bins)))
        width = (mx - mn) / nb
        sql = (
            f"SELECT LEAST(CAST(FLOOR(({q} - {_num_lit(mn)}) / {_num_lit(width)}) AS INTEGER), {nb - 1}) AS b, COUNT(*) AS n "
            f"FROM {cur} WHERE {q} IS NOT NULL GROUP BY 1 ORDER BY 1"
        )
        raw = self.query(sql).set_index("b")["n"].to_dict()
        rows = []
        for i in range(nb):
            lo, hi = mn + i * width, mn + (i + 1) * width
            rows.append({"Range": f"{fmt_num(lo)} - {fmt_num(hi)}", "Count": int(raw.get(i, 0))})
        return pd.DataFrame(rows)

    def scatter(self, x: str, y: str, limit: int = 20000) -> pd.DataFrame:
        cur = self._cur()
        return self.query(f"SELECT {qi(x)}, {qi(y)} FROM {cur} WHERE {qi(x)} IS NOT NULL AND {qi(y)} IS NOT NULL LIMIT {int(limit)}")

    def summary(self) -> tuple[pd.DataFrame, list[str]]:
        s = self.query(f"SUMMARIZE {self._cur()}")
        rows = []
        insights: list[str] = []
        type_map = {"VARCHAR": "Text", "DOUBLE": "Number", "BIGINT": "Number", "INTEGER": "Number", "HUGEINT": "Number",
                    "FLOAT": "Number", "DECIMAL": "Number", "DATE": "Date", "TIMESTAMP": "Date & time", "TIMESTAMP_NS": "Date & time",
                    "BOOLEAN": "Yes/No", "TIMESTAMP WITH TIME ZONE": "Date & time"}
        for r in s.itertuples(index=False):
            d = r._asdict()
            name = str(d.get("column_name"))
            sql_type = str(d.get("column_type"))
            count = int(d.get("count") or 0)
            null_pct = float(d.get("null_percentage") or 0.0)
            missing = int(round(count * null_pct / 100.0))
            non_empty = count - missing
            uniq = min(int(d.get("approx_unique") or 0), max(non_empty, 0))
            label = type_map.get(sql_type, sql_type.title())
            mn, mx = d.get("min"), d.get("max")
            if label == "Number":
                avg = d.get("avg")
                detail = f"min {fmt_num(mn)} | median {fmt_num(d.get('q50'))} | mean {fmt_num(avg)} | max {fmt_num(mx)}"
                insights.append(f"{name}: numeric, {non_empty:,} values - min {fmt_num(mn)}, median {fmt_num(d.get('q50'))}, mean {fmt_num(avg)}, max {fmt_num(mx)}")
            elif label in ("Date", "Date & time"):
                detail = f"{str(mn)[:16]} to {str(mx)[:16]}"
                insights.append(f"{name}: {label.lower()}, {non_empty:,} values from {str(mn)[:10]} to {str(mx)[:10]}")
            elif label == "Yes/No":
                detail = f"{non_empty:,} values"
                insights.append(f"{name}: yes/no column with {non_empty:,} values")
            else:
                detail = f"about {uniq:,} unique values (e.g. {str(mn)[:30]})"
                insights.append(f"{name}: text, about {uniq:,} unique values out of {non_empty:,}")
            if missing:
                insights.append(f"{name}: {missing:,} missing value(s) ({null_pct:.1f}% of column)")
            rows.append({"Column": name, "Type": label, "Non-empty": non_empty, "Missing": missing, "Unique": uniq, "Summary": detail})
        return pd.DataFrame(rows), insights

    # ------------------------------------------------------------ mutations
    def filter(self, cond: str) -> dict[str, Any]:
        where, descs = cond_sql(self.schema, cond)
        desc = " and ".join(descs)
        before = self.count()
        view = self.new_view(f"SELECT * FROM {self._cur()} WHERE {where}")
        after = self.count(view)
        preview = self.query(f"SELECT * FROM {view} LIMIT {BIG_PREVIEW_LIMIT}")
        return {"view": view, "before": before, "after": after, "desc": desc, "df": preview}

    def sort(self, terms: list[list[Any]]) -> tuple[str, str]:
        bits = []
        for col, direction in terms:
            if direction is None:
                direction = "desc" if column_kind(self.schema[col]) == "number" else "asc"
            bits.append(f"{qi(col)} {'DESC' if direction == 'desc' else 'ASC'} NULLS LAST")
        view = self.new_view(f"SELECT * FROM {self._cur()} ORDER BY {', '.join(bits)}")
        return view, ", ".join(f"{c} {'descending' if d == 'desc' else 'ascending'}" for c, d in terms)

    def dedupe(self, cols: list[str] | None) -> tuple[str | None, int, int]:
        before = self.count()
        if cols:
            sel = f"SELECT DISTINCT ON ({', '.join(qi(c) for c in cols)}) * FROM {self._cur()}"
        else:
            sel = f"SELECT DISTINCT * FROM {self._cur()}"
        view = self.new_view(sel)
        after = self.count(view)
        return (view, before, after) if after != before else (None, before, after)

    def refresh_schema(self, view: str | None = None) -> pd.DataFrame:
        """Reload the column names/types by sampling the current view."""
        v = view or self.current
        try:
            self.schema = self.query(f"SELECT * FROM {v} LIMIT 2000")
        except Exception:
            self.schema = self.query(f"SELECT * FROM {v} LIMIT 0")
        return self.schema

    def set_current(self, view: str) -> None:
        self.current = view
        self.refresh_schema()

    def drop_cols(self, cols: list[str]) -> tuple[str, str]:
        cur = self._cur()
        all_cols = [str(c) for c in self.schema.columns]
        missing = [c for c in cols if c not in all_cols]
        if missing:
            raise AnalysisError(f"Column(s) not found: {', '.join(missing)}")
        remaining = [c for c in all_cols if c not in cols]
        if not remaining:
            raise AnalysisError("You can't drop every column - use 'keep columns ...' to choose what to keep instead.")
        if len(remaining) <= 3:
            sel = f"SELECT {', '.join(qi(c) for c in remaining)} FROM {cur}"
        else:
            sel = f"SELECT * EXCLUDE ({', '.join(qi(c) for c in cols)}) FROM {cur}"
        return self.new_view(sel), ", ".join(remaining)

    def keep_cols(self, cols: list[str]) -> str:
        view = self.new_view(f"SELECT {', '.join(qi(c) for c in cols)} FROM {self._cur()}")
        return view

    def rename(self, old: str, new: str) -> str:
        existing = [str(c) for c in self.schema.columns]
        if new in existing and new != old:
            raise AnalysisError(f"A column called '{new}' already exists. Pick a different name.")
        if old not in existing:
            raise AnalysisError(f"Column '{old}' was not found.")
        sel = ", ".join(f"{qi(c)} AS {qi(new) if c == old else qi(c)}" for c in existing)
        return self.new_view(f"SELECT {sel} FROM {self._cur()}")

    def fill(self, cols: list[str] | None, how: str) -> tuple[str | None, list[str]]:
        cur = self._cur()
        schema = self.schema
        targets = cols or list(schema.columns)
        missing_cols = [c for c in targets if c not in schema.columns]
        if missing_cols:
            raise AnalysisError(f"Column(s) not found: {', '.join(missing_cols)}")
        how_raw = (how or "").strip()
        how_low = how_raw.casefold()
        messages: list[str] = []
        if how_low == "keep":
            return None, []
        if how_low in {"drop", "drop rows", "remove"}:
            cond = " AND ".join(f"{qi(c)} IS NOT NULL" for c in targets)
            before = self.count()
            view = self.new_view(f"SELECT * FROM {cur} WHERE {cond}")
            after = self.count(view)
            return (view if after != before else None), [f"Dropped {before - after:,} row(s) with missing values in {', '.join(targets)}"]
        missing_counts = {}
        for c in targets:
            q = qi(c)
            missing_counts[c] = int(_fetch_one(self.con, f"SELECT COUNT(*) - COUNT({q}) FROM {cur}")[0])
        replace_items: list[str] = []
        for c in targets:
            n_miss = missing_counts[c]
            if n_miss == 0:
                continue
            kind = column_kind(schema[c])
            q = qi(c)
            strategy = how_low
            if strategy == "auto":
                strategy = "median" if kind == "number" else "mode"
            if strategy in {"mean", "median", "zero"} and kind != "number":
                messages.append(f"Skipped '{c}': '{how_low}' only applies to numeric columns")
                continue
            if strategy == "mean":
                expr, disp = f"(SELECT AVG({q}) FROM {cur})", "the mean"
            elif strategy == "median":
                expr, disp = f"(SELECT MEDIAN({q}) FROM {cur})", "the median"
            elif strategy == "zero":
                expr, disp = "0", "0"
            elif strategy == "mode":
                expr, disp = f"(SELECT mode({q}) FROM {cur})", "the most frequent value"
            else:
                lit, shown = _fill_constant_sql(kind, how_raw)
                if lit is None:
                    messages.append(f"Skipped '{c}': '{how_raw}' cannot be used for a {kind} column")
                    continue
                expr, disp = lit, f"'{shown}'"
            replace_items.append(f"COALESCE({q}, {expr}) AS {q}")
            messages.append(f"Filled {n_miss:,} missing value(s) in '{c}' with {disp}")
        if not replace_items:
            return None, messages or ["Nothing was missing - no values were filled."]
        view = self.new_view(f"SELECT * REPLACE ({', '.join(replace_items)}) FROM {cur}")
        return view, messages

    def dropna(self, cols: list[str] | None) -> tuple[str | None, int, str]:
        schema = self.schema
        targets = cols or list(schema.columns)
        cond = " AND ".join(f"{qi(c)} IS NOT NULL" for c in targets)
        before = self.count()
        view = self.new_view(f"SELECT * FROM {self._cur()} WHERE {cond}")
        after = self.count(view)
        return (view if after != before else None), before - after, ", ".join(targets) if cols else "any column"

    def replace(self, old: str, new: str | None, cols: list[str] | None) -> tuple[str | None, str]:
        cur = self._cur()
        schema = self.schema
        targets = cols or [c for c in schema.columns if column_kind(schema[c]) == "text"]
        old_num = parse_number(old)
        new_num = parse_number(new) if new not in (None, "") else None
        items: list[str] = []
        details: list[str] = []
        total = 0
        for c in targets:
            if c not in schema.columns:
                continue
            kind = column_kind(schema[c])
            q = qi(c)
            if kind == "number" and old_num is not None:
                n = int(_fetch_one(self.con, f"SELECT COUNT(*) FROM {cur} WHERE {q} = {_num_lit(old_num)}")[0])
                if n:
                    repl = "NULL" if new_num is None else _num_lit(new_num)
                    items.append(f"CASE WHEN {q} = {_num_lit(old_num)} THEN {repl} ELSE {q} END AS {q}")
                    total += n
                    details.append(f"{c}: {n:,}")
                continue
            if kind != "text":
                continue
            new_s = new or ""
            expr = f"CASE WHEN {q} IS NULL THEN NULL ELSE NULLIF(TRIM(replace({q}, {ql(old)}, {ql(new_s)})), '') END"
            cond = f"{q} IS NOT NULL AND TRIM(replace({q}, {ql(old)}, {ql(new_s)})) IS DISTINCT FROM TRIM({q})"
            n = int(_fetch_one(self.con, f"SELECT COUNT(*) FROM {cur} WHERE {cond}")[0])
            if n:
                items.append(f"{expr} AS {q}")
                total += n
                details.append(f"{c}: {n:,}")
        if total == 0:
            scope = f" in {', '.join(targets)}" if cols else " in the text columns"
            return None, f"No occurrences of '{old}' found{scope}."
        view = self.new_view(f"SELECT * REPLACE ({', '.join(items)}) FROM {cur}")
        shown_new = f"'{new}'" if new not in (None, "") else "blank"
        return view, f"Replaced '{old}' with {shown_new} in {total:,} cell(s) ({'; '.join(details)})."

    def split(self, col: str, delim: str, names: list[str]) -> str:
        cur = self._cur()
        existing = [str(c) for c in self.query(f"SELECT * FROM {cur} LIMIT 0").columns]
        clash = [n for n in names if n in existing]
        if clash:
            raise AnalysisError(f"Column(s) already exist: {', '.join(clash)}. Choose new names for the split columns.")
        q = qi(col)
        d = ql(delim)
        exprs = []
        k = len(names)
        for i, nm in enumerate(names):
            if i < k - 1:
                part = f"list_extract(string_split({q}, {d}), {i + 1})"
            else:
                part = f"array_to_string(list_slice(string_split({q}, {d}), {k}, 1000000), {d})"
            exprs.append(f"NULLIF(TRIM({part}), '') AS {qi(nm)}")
        return self.new_view(f"SELECT *, {', '.join(exprs)} FROM {cur}")

    def merge(self, sources: list[str], new: str, sep: str) -> str:
        cur = self._cur()
        existing = [str(c) for c in self.query(f"SELECT * FROM {cur} LIMIT 0").columns]
        if new in existing:
            raise AnalysisError(f"A column called '{new}' already exists. Pick a different name.")
        expr = f"NULLIF(concat_ws({ql(sep)}, {', '.join(f'CAST({qi(c)} AS VARCHAR)' for c in sources)}), '')"
        return self.new_view(f"SELECT *, {expr} AS {qi(new)} FROM {cur}")

    def add_column(self, name: str, left: tuple[str, Any], op: str, right: tuple[str, Any]) -> str:
        cur = self._cur()
        existing = [str(c) for c in self.query(f"SELECT * FROM {cur} LIMIT 0").columns]
        if name in existing:
            raise AnalysisError(f"A column called '{name}' already exists. Pick a different name.")

        def side(spec: tuple[str, Any]) -> str:
            kind, v = spec
            if kind == "num":
                return _num_lit(v)
            if column_kind(self.schema[v]) != "number":
                raise AnalysisError(f"Column '{v}' is not numeric, so I can't use it in a calculation.")
            return qi(v)

        a, b = side(left), side(right)
        if op == "+":
            expr = f"({a} + {b})"
        elif op == "-":
            expr = f"({a} - {b})"
        elif op == "*":
            expr = f"({a} * {b})"
        else:
            expr = f"({a} / NULLIF({b}, 0))"
        return self.new_view(f"SELECT *, {expr} AS {qi(name)} FROM {cur}")

    def convert(self, col: str, to: str) -> tuple[str, str]:
        cur = self._cur()
        q = qi(col)
        before = _fetch_one(self.con, f"SELECT COUNT({q}) FROM {cur}")[0] or 0
        if to == "number":
            expr = f"TRY_CAST(NULLIF(TRIM(regexp_replace(CAST({q} AS VARCHAR), '[^0-9eE+\\-.]', '', 'g')), '') AS DOUBLE)"
            new_view = self.new_view(f"SELECT * REPLACE ({expr} AS {q}) FROM {cur}")
            good = int(_fetch_one(self.con, f"SELECT COUNT({q}) FROM {new_view}")[0] or 0)
            bad = int(before) - good
            if good == 0:
                raise AnalysisError(f"None of the values in '{col}' could be read as numbers.")
            msg = f"Converted '{col}' to numbers: {good:,} value(s) converted" + (f", {bad:,} value(s) left blank." if bad else ".")
        elif to in ("date", "datetime"):
            expr = f"TRY_CAST({q} AS TIMESTAMP)" if to == "datetime" else f"TRY_CAST(TRY_CAST({q} AS TIMESTAMP) AS DATE)"
            new_view = self.new_view(f"SELECT * REPLACE ({expr} AS {q}) FROM {cur}")
            good = int(_fetch_one(self.con, f"SELECT COUNT({q}) FROM {new_view}")[0] or 0)
            bad = int(before) - good
            if good == 0:
                raise AnalysisError(f"None of the values in '{col}' could be read as dates (ISO format YYYY-MM-DD is understood best).")
            msg = f"Converted '{col}' to dates: {good:,} value(s) converted" + (f", {bad:,} unreadable value(s) left blank." if bad else ".")
        elif to == "text":
            new_view = self.new_view(f"SELECT * REPLACE (CAST({q} AS VARCHAR) AS {q}) FROM {cur}")
            msg = f"Converted '{col}' to text."
        elif to == "boolean":
            expr = (
                f"CASE WHEN lower(trim(CAST({q} AS VARCHAR))) IN ('yes','true','y','1') THEN TRUE "
                f"WHEN lower(trim(CAST({q} AS VARCHAR))) IN ('no','false','n','0') THEN FALSE ELSE NULL END"
            )
            new_view = self.new_view(f"SELECT * REPLACE ({expr} AS {q}) FROM {cur}")
            msg = f"Converted '{col}' to yes/no booleans."
        else:
            raise AnalysisError(f"I can't convert to '{to}'. Use number, date, text or boolean.")
        return new_view, msg

    def pivot(self, value: str, agg: str, row_term: tuple[str, Any, bool], col_term: tuple[str, Any, bool]) -> pd.DataFrame:
        _check_big_numeric(self.schema, value, agg)
        rname, _, r_t = row_term
        cname, _, c_t = col_term
        if rname == cname:
            raise AnalysisError("Pivot needs two different grouping terms (rows and columns).")
        rexpr, _ = _temporal_sql(self.schema, rname, r_t)
        cexpr, _ = _temporal_sql(self.schema, cname, c_t)
        cur = self._cur()
        # DuckDB's PIVOT drops NULL values in the ON column; map them to '(blank)' first (like the pandas path)
        inner = (
            f"SELECT {rexpr} AS {qi(rname)}, COALESCE(CAST({cexpr} AS VARCHAR), '(blank)') AS {qi(cname)}, "
            f"{qi(value)} AS {qi('__val')} FROM {cur}"
        )
        sql = f"PIVOT ({inner}) ON {qi(cname)} USING {_agg_sql(agg, qi('__val'))} GROUP BY {qi(rname)}"
        df = self.query(sql)
        if df.shape[1] > 1:
            df.columns = [str(df.columns[0])] + [f"{value} - {c}" for c in df.columns[1:]]
        if rname in df.columns:
            df[rname] = df[rname].map(lambda v: "(blank)" if (v is None or (isinstance(v, float) and np.isnan(v))) else v)
        return df

    # ------------------------------------------------------------ lookups & calculated columns
    def join(self, right_df: pd.DataFrame, keys: list[str], add_cols: list[str], how: str,
             key_modes: list[str]) -> tuple[str, int, int]:
        """LEFT / INNER / FULL join with another (already cleaned) table."""
        from .analyze import normalize_join_key

        cur = self._cur()
        n = getattr(self, "_lookup_seq", 0) + 1
        self._lookup_seq = n
        rname = f"lookup_{n}"
        right = right_df.copy().reset_index(drop=True)
        key_cols: list[str] = []
        for i, k in enumerate(keys):
            tmp = f"__key_{i}"
            right[tmp] = normalize_join_key(right[k], key_modes[i]).astype(object).to_numpy()
            key_cols.append(tmp)
        dup_keys = int(right.duplicated(subset=key_cols, keep="first").sum())
        right = right.drop_duplicates(subset=key_cols, keep="first").reset_index(drop=True)
        keep = key_cols + list(dict.fromkeys(list(add_cols) + (list(keys) if how == "outer" else [])))
        tbl = right[keep]
        self.con.register(rname, tbl)
        self._lookups = getattr(self, "_lookups", [])
        self._lookups.append(tbl)
        on_parts = []
        for i, k in enumerate(keys):
            if key_modes[i] == "num":
                lexpr = f"CAST(l.{qi(k)} AS DOUBLE)"
            else:
                lexpr = f"lower(trim(CAST(l.{qi(k)} AS VARCHAR)))"
            on_parts.append(f"{lexpr} = r.{qi(key_cols[i])}")
        on_sql = " AND ".join(on_parts)
        matched = int(_fetch_one(self.con, f"SELECT COUNT(*) FROM {cur} l WHERE EXISTS (SELECT 1 FROM {rname} r WHERE {on_sql})")[0])
        if how == "inner":
            sel = "l.*" + ("" if not add_cols else ", " + ", ".join(f"r.{qi(c)}" for c in add_cols))
            sql = f"SELECT {sel} FROM {cur} l INNER JOIN {rname} r ON {on_sql}"
        elif how == "outer":
            parts = []
            for c in [str(c) for c in self.schema.columns]:
                if c in keys:
                    parts.append(f"COALESCE(l.{qi(c)}, r.{qi(c)}) AS {qi(c)}")
                else:
                    parts.append(f"l.{qi(c)}")
            parts += [f"r.{qi(c)}" for c in add_cols]
            sql = f"SELECT {', '.join(parts)} FROM {cur} l FULL OUTER JOIN {rname} r ON {on_sql}"
        else:
            sel = "l.*" + ("" if not add_cols else ", " + ", ".join(f"r.{qi(c)}" for c in add_cols))
            sql = f"SELECT {sel} FROM {cur} l LEFT JOIN {rname} r ON {on_sql}"
        return self.new_view(sql), matched, dup_keys

    def add_case(self, name: str, cond_text: str, then_spec: tuple[str, Any], else_spec: tuple[str, Any] | None) -> tuple[str, int]:
        where, _descs = cond_sql(self.schema, cond_text)

        def lit(spec: tuple[str, Any] | None) -> str:
            if spec is None:
                return "NULL"
            kind, v = spec
            if kind == "num":
                return _num_lit(v)
            return ql(v)

        matched = int(_fetch_one(self.con, f"SELECT COUNT(*) FROM {self._cur()} WHERE {where}")[0])
        expr = f"CASE WHEN {where} THEN {lit(then_spec)} ELSE {lit(else_spec)} END"
        return self.new_view(f"SELECT *, {expr} AS {qi(name)} FROM {self._cur()}"), matched

    def add_date_diff(self, name: str, start: str, end: str) -> str:
        expr = f"(epoch(CAST({qi(end)} AS TIMESTAMP) - CAST({qi(start)} AS TIMESTAMP)) / 86400.0)"
        return self.new_view(f"SELECT *, {expr} AS {qi(name)} FROM {self._cur()}")

    def add_share(self, name: str, value: str, groups: list[tuple[str, Any, bool]]) -> str:
        qv = qi(value)
        if groups:
            part = ", ".join(_temporal_sql(self.schema, g[0], g[2])[0] for g in groups)
            win = f"SUM(CAST({qv} AS DOUBLE)) OVER (PARTITION BY {part})"
        else:
            win = f"SUM(CAST({qv} AS DOUBLE)) OVER ()"
        expr = f"(CAST({qv} AS DOUBLE) * 100.0 / NULLIF({win}, 0))"
        return self.new_view(f"SELECT *, {expr} AS {qi(name)} FROM {self._cur()}")

    def add_running(self, name: str, value: str, order_col: str) -> str:
        expr = (
            f"SUM(CAST({qi(value)} AS DOUBLE)) OVER (ORDER BY {qi(order_col)} ASC NULLS LAST "
            f"ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)"
        )
        return self.new_view(f"SELECT *, {expr} AS {qi(name)} FROM {self._cur()}")

    def add_round(self, name: str, col: str, decimals: int) -> str:
        return self.new_view(f"SELECT *, ROUND(CAST({qi(col)} AS DOUBLE), {int(decimals)}) AS {qi(name)} FROM {self._cur()}")

    def add_rank(self, name: str, col: str, direction: str) -> str:
        d = "ASC" if direction == "asc" else "DESC"
        q = qi(col)
        expr = f"CASE WHEN {q} IS NULL THEN NULL ELSE RANK() OVER (ORDER BY {q} {d} NULLS LAST) END"
        return self.new_view(f"SELECT *, {expr} AS {qi(name)} FROM {self._cur()}")

    def round_col(self, col: str, decimals: int) -> str:
        q = qi(col)
        return self.new_view(f"SELECT * REPLACE (ROUND(CAST({q} AS DOUBLE), {int(decimals)}) AS {q}) FROM {self._cur()}")

    def correlation(self, x: str, y: str, filter_text: str | None = None) -> tuple[float | None, int, str | None]:
        where = ""
        fdesc = None
        if filter_text:
            w, descs = cond_sql(self.schema, filter_text)
            where = f" WHERE {w}"
            fdesc = " and ".join(descs)
        qx, qy = qi(x), qi(y)
        row = _fetch_one(
            self.con,
            f"SELECT corr(CAST({qy} AS DOUBLE), CAST({qx} AS DOUBLE)), "
            f"COUNT(*) FILTER (WHERE {qx} IS NOT NULL AND {qy} IS NOT NULL) FROM {self._cur()}{where}",
        )
        return row[0], int(row[1] or 0), fdesc

    def fuzzy_groups(self, columns: list[str] | None, threshold: float):
        """Value counts per text column (SQL) clustered with the shared fuzzy matcher."""
        from . import fuzzy as fz

        schema = self.schema
        cur = self._cur()
        targets = list(columns) if columns else [str(c) for c in schema.columns if column_kind(schema[c]) == "text"]
        groups: list = []
        notes: list[str] = []
        for c in targets:
            if column_kind(schema[c]) != "text":
                notes.append(f"'{c}' is {column_kind(schema[c])}, not text - skipped")
                continue
            q = qi(c)
            rows = self.query(
                f"SELECT CAST({q} AS VARCHAR) AS v, COUNT(*) AS n FROM {cur} WHERE {q} IS NOT NULL "
                f"GROUP BY 1 ORDER BY n DESC LIMIT {fz.MAX_FUZZY_VALUES + 1}"
            )
            if len(rows) > fz.MAX_FUZZY_VALUES:
                notes.append(f"'{c}' has more than {fz.MAX_FUZZY_VALUES:,} distinct values - skipped")
                continue
            counts = {str(v): int(n) for v, n in zip(rows["v"], rows["n"])}
            groups.extend(fz._cluster_counts(c, counts, threshold))
        return groups, notes

    def apply_fuzzy_groups(self, groups) -> tuple[str, list[str]]:
        """Rewrite fuzzy variants to their canonical spelling with a CASE expression."""
        cur = self._cur()
        by_col: dict[str, list[tuple[str, str, int]]] = {}
        changes: list[str] = []
        for g in groups:
            for variant, n in g.variants:
                by_col.setdefault(g.column, []).append((variant, g.canonical, int(n)))
        items: list[str] = []
        for c, maps in by_col.items():
            q = qi(c)
            cases = " ".join(f"WHEN {q} = {ql(variant)} THEN {ql(canon)}" for variant, canon, _ in maps)
            items.append(f"CASE {cases} ELSE {q} END AS {q}")
            for variant, canon, n in maps:
                changes.append(f"{c}: '{variant}' -> '{canon}' ({n} row(s))")
        view = self.new_view(f"SELECT * REPLACE ({', '.join(items)}) FROM {cur}")
        return view, changes
