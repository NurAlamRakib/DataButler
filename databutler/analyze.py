"""Analysis primitives: column resolution, filters, aggregations, pivots, charts.

Everything here works on a pandas DataFrame and raises :class:`AnalysisError`
with a human-friendly message when a request cannot be fulfilled.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from typing import Any, Iterable

import numpy as np
import pandas as pd

from .clean import column_kind, fmt_num, parse_number, _make_unique


class AnalysisError(Exception):
    """A request that cannot be answered from the data (bad column, bad value...)."""


class ColumnNotFound(AnalysisError):
    pass


class AmbiguousColumn(AnalysisError):
    def __init__(self, phrase: str, candidates: list[str]):
        self.phrase = phrase
        self.candidates = candidates
        super().__init__(
            f"'{phrase}' is ambiguous - it could mean: {', '.join(candidates)}. Please type the full column name."
        )


# ---------------------------------------------------------------------------
# Column resolution
# ---------------------------------------------------------------------------

def norm_key(s: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(s).lower())


def _tokens(s: str) -> list[str]:
    return [t for t in re.split(r"[^a-z0-9]+", str(s).lower()) if t]


def _word_forms(w: str) -> set[str]:
    forms = {w}
    if len(w) > 3 and w.endswith("ies"):
        forms.add(w[:-3] + "y")
    if len(w) > 3 and w.endswith("es"):
        forms.add(w[:-2])
    if len(w) > 3 and w.endswith("s"):
        forms.add(w[:-1])
    if len(w) > 3 and w.endswith("y"):
        forms.add(w[:-1] + "ies")
    if len(w) > 2 and not w.endswith("s"):
        forms.add(w + "s")
        if w.endswith("y"):
            forms.add(w[:-1] + "ies")
    return forms


def _token_sets(col: str) -> list[set[str]]:
    toks = _tokens(col)
    return [{f for f in _word_forms(t)} for t in toks]


def resolve_column(df: pd.DataFrame, phrase: str) -> str:
    """Find the column the user means, tolerating case, spacing, plural and partial names."""
    cols = [str(c) for c in df.columns]
    p = str(phrase).strip().strip("'\"`").strip()
    p = re.sub(r"^(?:the|column)\s+", "", p, flags=re.I).strip()
    if not p:
        raise ColumnNotFound("No column name was given.")
    if p in cols:
        return p
    low = p.casefold()
    ci = [c for c in cols if c.casefold() == low]
    if len(ci) == 1:
        return ci[0]
    nk = norm_key(p)
    if not nk:
        raise ColumnNotFound(f"Could not find a column called '{phrase}'.")
    exact = [c for c in cols if norm_key(c) == nk]
    if len(exact) == 1:
        return exact[0]

    # singular / plural insensitive match
    p_forms = {nk}
    toks = _tokens(p)
    if toks:
        for combo in _combos(toks):
            p_forms.add(norm_key(combo))
    variants = [c for c in cols if norm_key(c) in p_forms]
    if len(variants) == 1:
        return variants[0]
    if len(variants) > 1:
        # prefer the one with fewest extra tokens
        variants.sort(key=lambda c: (len(_tokens(c)), len(c)))
        if len(_tokens(variants[0])) == len(toks):
            return variants[0]
        raise AmbiguousColumn(phrase, variants)

    # every user token appears in the column (allowing plural forms)
    if toks:
        token_hits: list[str] = []
        phrase_forms = [_word_forms(t) for t in toks]
        for c in cols:
            ctoks = _tokens(c)
            if all(any(pf & _word_forms(ct) for ct in ctoks) for pf in phrase_forms):
                token_hits.append(c)
        if len(token_hits) == 1:
            return token_hits[0]
        if len(token_hits) > 1:
            token_hits.sort(key=lambda c: (len(_tokens(c)), len(c)))
            raise AmbiguousColumn(phrase, token_hits)

    # substring match (handles "salesusd" -> "Total Sales (USD)")
    if len(nk) >= 3:
        subs = [c for c in cols if nk in norm_key(c) or (len(norm_key(c)) >= 3 and norm_key(c) in nk)]
        if len(subs) == 1:
            return subs[0]
        if len(subs) > 1:
            # e.g. "totalamount" -> only "Total Amount" contains the complete phrase
            containing = [c for c in subs if nk in norm_key(c)]
            if len(containing) == 1:
                return containing[0]
            subs.sort(key=lambda c: (len(norm_key(c)), len(c)))
            raise AmbiguousColumn(phrase, subs)

    raise ColumnNotFound(
        f"I couldn't find a column matching '{phrase}'. Available columns: {', '.join(cols)}"
    )


def _combos(toks: list[str]) -> Iterable[list[str]]:
    """Yield singular/plural combinations for a short token list (max 3 tokens varied at once)."""
    forms = [sorted(_word_forms(t)) for t in toks]
    # limit explosion: only vary tokens that actually have multiple forms
    varying = [i for i, f in enumerate(forms) if len(f) > 1][:3]
    if not varying:
        yield list(toks)
        return
    def rec(idx: int, cur: list[str]) -> Iterable[list[str]]:
        if idx == len(varying):
            yield list(cur)
            return
        i = varying[idx]
        for f in forms[i]:
            cur[i] = f
            yield from rec(idx + 1, cur)
    yield from rec(0, list(toks))


# ---------------------------------------------------------------------------
# Date parts
# ---------------------------------------------------------------------------

DATE_PARTS: dict[str, str] = {
    "year": "year", "month": "month", "quarter": "quarter", "week": "week",
    "weekday": "weekday", "day of week": "weekday", "day": "day", "dayname": "weekday",
    "month name": "month_name",
}
PART_LABEL = {"year": "Year", "month": "Month", "quarter": "Quarter", "week": "Week", "weekday": "Weekday", "day": "Day", "month_name": "Month Name"}
_WEEKDAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def date_part_series(s: pd.Series, part: str) -> pd.Series:
    """Derive a period column (month, quarter, weekday...) from a datetime column."""
    d = pd.to_datetime(s, errors="coerce")
    if part == "year":
        return d.dt.year.astype("Int64").astype(str).replace({"<NA>": np.nan})
    if part == "month":
        return d.dt.strftime("%Y-%m")
    if part == "quarter":
        return d.dt.year.astype(str) + "-Q" + d.dt.quarter.astype(str)
    if part == "week":
        iso = d.dt.isocalendar()
        return iso["year"].astype(str) + "-W" + iso["week"].astype(str).str.zfill(2)
    if part == "weekday":
        return d.dt.dayofweek.map(lambda i: _WEEKDAYS[int(i)] if pd.notna(i) else np.nan)
    if part == "day":
        return d.dt.strftime("%Y-%m-%d")
    if part == "month_name":
        return d.dt.month.map(lambda i: _MONTHS[int(i) - 1] if pd.notna(i) else np.nan)
    raise AnalysisError(f"Unknown date part '{part}'.")


def date_columns(df: pd.DataFrame) -> list[str]:
    return [c for c in df.columns if column_kind(df[c]) in ("date", "datetime")]


_PART_LABEL_RE = re.compile(r"^(Month Name|Weekday|Quarter|Month|Year|Week|Day)(?: \((.+)\))?$")


def materialize_groups(df: pd.DataFrame, groups: list[tuple[str, Any, bool]]) -> list[tuple[str, pd.Series, bool]]:
    """Rebuild group series against ``df`` (needed after a filter changed the rows).

    ``groups`` comes from the parser as (name, series, is_temporal); the series in
    it were computed on the unfiltered table, so temporal ones are recomputed here
    and plain columns are simply taken from ``df``.
    """
    out: list[tuple[str, pd.Series, bool]] = []
    for name, _series, is_t in groups:
        if not is_t:
            out.append((name, df[name], False))
            continue
        m = _PART_LABEL_RE.match(str(name))
        if not m:
            raise AnalysisError(f"Unsupported grouping '{name}'.")
        label, dc = m.group(1), m.group(2)
        if dc is None:
            dcols = date_columns(df)
            if not dcols:
                raise AnalysisError(f"'{name}' needs a date column, but this table has no date column.")
            dc = dcols[0]
        part = {"Year": "year", "Month": "month", "Quarter": "quarter", "Week": "week", "Weekday": "weekday", "Day": "day", "Month Name": "month_name"}[label]
        out.append((name, date_part_series(df[dc], part), True))
    return out


def parse_group_term(df: pd.DataFrame, term: str) -> tuple[str, pd.Series, bool]:
    """Turn a "by ..." term into (output name, series, is_temporal_part)."""
    t = re.sub(r"^(?:the\s+)", "", term.strip().strip("'\""), flags=re.I).strip()
    t = re.sub(r"\s+", " ", t)
    low = t.casefold()

    # 1) a real column with exactly this name wins (e.g. a "Month" text column)
    exact = [str(c) for c in df.columns if str(c).casefold() == low]
    if len(exact) == 1:
        return exact[0], df[exact[0]], False

    # 2) "month", "year", "weekday" ... auto-pick the first date column
    if low in DATE_PARTS:
        part = DATE_PARTS[low]
        dcols = date_columns(df)
        if not dcols:
            raise AnalysisError(f"'{t}' needs a date column, but this table has no date column.")
        dc = dcols[0]
        name = PART_LABEL[part] if len(dcols) == 1 else f"{PART_LABEL[part]} ({dc})"
        return name, date_part_series(df[dc], part), True

    # 3) "<date column> month" / "month of <date column>" / "<date column> by month"
    for part_key in sorted(DATE_PARTS, key=len, reverse=True):
        part = DATE_PARTS[part_key]
        m = re.fullmatch(rf"{re.escape(part_key)}\s+(?:of|from)\s+(.+)", t, flags=re.I)
        if m:
            dc = resolve_column(df, m.group(1))
            _require_date(df[dc], dc)
            return f"{PART_LABEL[part]} ({dc})", date_part_series(df[dc], part), True
        m = re.fullmatch(rf"(.+?)\s+(?:by\s+)?{re.escape(part_key)}", t, flags=re.I)
        if m:
            try:
                dc = resolve_column(df, m.group(1))
            except AnalysisError:
                continue
            if column_kind(df[dc]) not in ("date", "datetime"):
                continue
            return f"{PART_LABEL[part]} ({dc})", date_part_series(df[dc], part), True

    # 4) a normal column (tolerant matching)
    try:
        col = resolve_column(df, t)
        return col, df[col], False
    except AmbiguousColumn:
        raise
    except ColumnNotFound:
        pass

    raise ColumnNotFound(f"I couldn't find a column or date part called '{term}'. Available columns: {', '.join(df.columns)}")


def _require_date(s: pd.Series, name: str) -> None:
    if column_kind(s) not in ("date", "datetime"):
        raise AnalysisError(f"'{name}' is not a date column, so I can't group by its month/year.")


# ---------------------------------------------------------------------------
# Aggregation
# ---------------------------------------------------------------------------

AGG_LABEL = {"sum": "Total", "mean": "Average", "median": "Median", "max": "Max", "min": "Min", "count": "Count", "std": "Std Dev", "nunique": "Unique"}
NUMERIC_AGGS = {"sum", "mean", "median", "std"}


def agg_column_name(agg: str, col: str | None) -> str:
    if col is None:
        return "Count"
    if agg == "sum":
        return str(col) if str(col).casefold().startswith("total ") else f"Total {col}"
    if agg == "mean":
        return f"Average {col}"
    if agg == "count":
        return f"Count of {col}"
    return f"{AGG_LABEL.get(agg, agg.title())} of {col}"


def _check_numeric_for_agg(df: pd.DataFrame, col: str, agg: str) -> None:
    if agg in NUMERIC_AGGS and column_kind(df[col]) != "number":
        numeric_cols = [c for c in df.columns if column_kind(df[c]) == "number"]
        raise AnalysisError(
            f"Column '{col}' is {column_kind(df[col])}, so I can't calculate {AGG_LABEL.get(agg, agg).lower()} for it. "
            f"Numeric columns: {', '.join(numeric_cols) if numeric_cols else 'none'}"
        )


def aggregate(
    df: pd.DataFrame,
    value_cols: list[str] | None,
    agg: str,
    groups: list[tuple[str, pd.Series, bool]] | None = None,
    *,
    limit: int | None = None,
    sort_dir: str | None = None,
) -> pd.DataFrame:
    """Group and aggregate. ``groups`` is a list of (name, series, is_date_part)."""
    value_cols = list(value_cols or [])
    for v in value_cols:
        _check_numeric_for_agg(df, v, agg)

    if not groups:
        return scalar_table(df, value_cols, agg)

    group_names = _make_unique([name for name, _, _ in groups])
    group_df = pd.DataFrame(
        {name: pd.Series(series).reset_index(drop=True) for (_, series, _), name in zip(groups, group_names)}
    )
    if value_cols:
        val_df = pd.DataFrame({f"__v{i}": df[v].reset_index(drop=True) for i, v in enumerate(value_cols)})
        tmp = pd.concat([group_df, val_df], axis=1)
    else:
        tmp = group_df

    gb = tmp.groupby(group_names, dropna=False, observed=True, sort=False)
    if not value_cols:
        out = gb.size().reset_index(name="Count")
    else:
        agg_map = {f"__v{i}": agg for i in range(len(value_cols))}
        out = gb.agg(agg_map).reset_index()
        rename = {f"__v{i}": agg_column_name(agg, v) for i, v in enumerate(value_cols)}
        out = out.rename(columns=rename)
    # make value column names unique against group names
    all_names = _make_unique([str(c) for c in out.columns])
    out.columns = all_names

    any_temporal = any(is_t for _, _, is_t in groups)
    weekday_groups = {name for name, _, is_t in groups if is_t and name.startswith("Weekday")}
    value_out_names = list(out.columns[len(group_names):])

    # Sorting (done before blank labels are applied so NaN sorts last naturally)
    if sort_dir in ("asc", "ascending"):
        if value_out_names:
            out = out.sort_values([value_out_names[0]], ascending=[True], kind="mergesort", na_position="last")
    elif sort_dir in ("desc", "descending"):
        if value_out_names:
            out = out.sort_values([value_out_names[0]], ascending=[False], kind="mergesort", na_position="last")
    elif any_temporal:
        for gn in group_names:
            if gn in weekday_groups:
                out[gn] = pd.Categorical(out[gn], categories=_WEEKDAYS, ordered=True)
        out = out.sort_values(group_names, ascending=[True] * len(group_names), kind="mergesort", na_position="last")
    elif value_out_names:
        out = out.sort_values([value_out_names[0]] + group_names, ascending=[False] + [True] * len(group_names), kind="mergesort", na_position="last")

    # nice labels for blank groups
    for gn in group_names:
        out[gn] = out[gn].astype(object).map(
            lambda v: "(blank)" if (isinstance(v, float) and np.isnan(v)) or v is None or v is pd.NA or v is pd.NaT else v
        )
    out = out.reset_index(drop=True)
    if limit is not None and limit > 0:
        out = out.head(limit).reset_index(drop=True)
    return out


def scalar_value(df: pd.DataFrame, col: str | None, agg: str) -> float | None:
    if col is None:
        if agg == "count":
            return float(len(df))
        raise AnalysisError("Tell me which column to use, e.g. 'total sales' or 'average price'.")
    _check_numeric_for_agg(df, col, agg)
    s = df[col]
    if agg == "count":
        return float(s.notna().sum())
    s = pd.to_numeric(s, errors="coerce").dropna()
    if s.empty:
        return None
    if agg == "sum":
        return float(s.sum())
    if agg == "mean":
        return float(s.mean())
    if agg == "median":
        return float(s.median())
    if agg == "max":
        return float(s.max())
    if agg == "min":
        return float(s.min())
    if agg == "std":
        return float(s.std(ddof=1)) if len(s) > 1 else 0.0
    if agg == "nunique":
        return float(df[col].nunique())
    raise AnalysisError(f"Unknown aggregation '{agg}'.")


def scalar_table(df: pd.DataFrame, value_cols: list[str] | None, agg: str) -> pd.DataFrame:
    """Return a 2-column (Metric, Value) table for one or more scalar aggregates."""
    rows: list[dict[str, Any]] = []
    if not value_cols:
        rows.append({"Metric": "Row count", "Value": float(len(df))})
    else:
        for v in value_cols:
            rows.append({"Metric": agg_column_name(agg, v), "Value": scalar_value(df, v, agg)})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Filters
# ---------------------------------------------------------------------------

_OP_DISPLAY = {
    "=": "=", "==": "=", "is": "=", "!=": "!=", "<>": "!=", "is not": "!=", ">": ">", ">=": ">=", "<": "<", "<=": "<=",
    "contains": "contains", "not contains": "does not contain", "doesn't contain": "does not contain",
    "does not contain": "does not contain", "starts with": "starts with", "ends with": "ends with", "in": "in",
    "not in": "not in", "is empty": "is empty", "is null": "is empty", "is not empty": "is not empty", "is not null": "is not empty",
}
# Word operators must be real, whitespace-separated words - otherwise ordinary text such as
# "summary overview, column types and auto insights" matches "in" inside "insights" (or "is"
# inside "list") and gets mistaken for a filter condition. Symbol operators may touch the column
# (sales>1000) or have spaces around them (sales > 1000).
_COND_WORD_OPS = (
    r"is not empty|is not null|is empty|is null|does not contain|doesn't contain|not contains|"
    r"starts with|ends with|not in|in|contains|is not|is"
)
_COND_SYM_OPS = r">=|<=|!=|<>|==|=|>|<"
_COND_RE = re.compile(
    rf"^(?P<col>.+?)(?:\s+(?P<op_w>{_COND_WORD_OPS})(?=\s|$)|(?:\s*(?P<op_s>{_COND_SYM_OPS})))\s*(?P<val>.*)$",
    re.I,
)
_COND_SPLIT = re.compile(r"\s+and\s+", re.I)


def _cond_op(m: re.Match) -> str:
    """Return the normalised operator of a ``_COND_RE`` match (word or symbol form)."""
    gd = m.groupdict()
    return (gd.get("op_w") or gd.get("op_s") or "").strip().casefold()


def _date_part_for_condition(df: pd.DataFrame, phrase: str) -> tuple[str, pd.Series] | None:
    """Resolve a date-part phrase used on the left of a filter, e.g. ``year``, ``month = 3``.

    Accepts a bare part (``year``, ``month``, ``weekday`` ... - uses the first date column),
    ``year of Order Date``, or ``Order Date year``.  Returns ``(label, text series)`` or None.
    """
    t = re.sub(r"\s+", " ", str(phrase).strip().strip("'\"")).strip()
    if not t:
        return None
    low = t.casefold()
    part: str | None = None
    dc: str | None = None
    if low in DATE_PARTS:
        dcols = date_columns(df)
        if not dcols:
            return None
        part, dc = DATE_PARTS[low], dcols[0]
    else:
        for part_key in sorted(DATE_PARTS, key=len, reverse=True):
            m = re.fullmatch(rf"{re.escape(part_key)}\s+(?:of|from)\s+(.+)", t, flags=re.I)
            if m:
                dc = resolve_column(df, m.group(1))
                _require_date(df[dc], dc)
                part = DATE_PARTS[part_key]
                break
            m = re.fullmatch(rf"(.+?)\s+(?:by\s+)?{re.escape(part_key)}", t, flags=re.I)
            if m:
                try:
                    candidate = resolve_column(df, m.group(1))
                except AnalysisError:
                    continue
                if column_kind(df[candidate]) not in ("date", "datetime"):
                    continue
                dc, part = candidate, DATE_PARTS[part_key]
                break
    if part is None or dc is None:
        return None
    return f"{PART_LABEL[part]} ({dc})", date_part_series(df[dc], part)


def _split_condition_text(text: str) -> list[str]:
    parts = [p.strip() for p in _COND_SPLIT.split(text.strip()) if p.strip()]
    if len(parts) <= 1:
        return parts
    merged: list[str] = []
    carry = ""
    for p in parts:
        candidate = (carry + " and " + p) if carry else p
        if _COND_RE.match(p) and not carry:
            merged.append(p)
        elif _COND_RE.match(candidate):
            merged.append(candidate)
            carry = ""
        else:
            # this fragment has no operator - glue it to the previous condition's value
            if merged and not _COND_RE.match(p):
                merged[-1] = merged[-1] + " and " + p
            else:
                carry = candidate
    if carry:
        if merged:
            merged[-1] = merged[-1] + " and " + carry
        else:
            merged.append(carry)
    return merged


def _parse_value_list(val: str) -> list[str]:
    v = val.strip()
    v = re.sub(r"^[\[(]\s*", "", v)
    v = re.sub(r"\s*[\])]$", "", v)
    items = re.split(r"\s*(?:,|\||;)\s*", v)
    return [i.strip().strip("'\"") for i in items if i.strip().strip("'\"") != ""]


def _parse_one_condition(df: pd.DataFrame, text: str) -> tuple[pd.Series, str]:
    m = _COND_RE.match(text.strip())
    if not m:
        raise AnalysisError(
            f"I couldn't understand the condition '{text}'. Try something like: region = Dhaka and sales > 1000"
        )
    col_phrase = m.group("col").strip()
    op_raw = _cond_op(m)
    val = m.group("val").strip()
    # A date part ("year", "month of Order Date", "Order Date month") is checked before fuzzy
    # column matching (which would otherwise "helpfully" turn "month of Order Date" into Order Date),
    # but a real column with exactly that name still wins.
    exact = [str(c) for c in df.columns if str(c).casefold() == col_phrase.casefold()]
    part_col = None if len(exact) == 1 else _date_part_for_condition(df, col_phrase)
    if part_col is not None:
        col, s = part_col
        kind = "text"
    else:
        col = resolve_column(df, col_phrase)
        s = df[col]
        kind = column_kind(s)
    op = op_raw
    desc = f"{col} {_OP_DISPLAY.get(op, op)}"
    empty_ops = {"is empty", "is null", "is not empty", "is not null"}

    if op in empty_ops:
        is_empty = op in {"is empty", "is null"}
        if kind == "text":
            mask = s.isna() | (s.astype(str).str.strip() == "")
        else:
            mask = s.isna()
        return (mask if is_empty else ~mask), f"{col} {'is empty' if is_empty else 'is not empty'}"

    if val == "" and op not in {"=", "=="}:
        raise AnalysisError(f"Missing value after '{op_raw}' in '{text}'.")
    if (val.startswith("'") and val.endswith("'") and len(val) >= 2) or (val.startswith('"') and val.endswith('"')):
        val = val[1:-1]

    casefold_ops = {"contains", "not contains", "doesn't contain", "does not contain", "starts with", "ends with", "in", "not in"}

    if kind == "number":
        if op in casefold_ops:
            text_s = s.map(lambda v: "" if pd.isna(v) else (str(int(v)) if isinstance(v, (int, np.integer)) else str(v)))
            return _text_mask(text_s, op, val, col)
        if op in {"in", "not in"}:
            nums = [parse_number(x) for x in _parse_value_list(val)]
            if any(n is None for n in nums):
                raise AnalysisError(f"'{val}' contains something that is not a number.")
            mask = s.isin(nums)
            return (~mask if op == "not in" else mask) & s.notna(), f"{col} {_OP_DISPLAY[op]} ({', '.join(fmt_num(n) for n in nums)})"
        num = parse_number(val)
        if num is None:
            raise AnalysisError(f"'{val}' is not a number. Column '{col}' is numeric ({desc} {val}).")
        desc = f"{col} {_OP_DISPLAY[op]} {fmt_num(num)}"
        if op in {"=", "==", "is"}:
            mask = s == num
        elif op in {"!=", "<>", "is not"}:
            mask = (s != num) & s.notna()
        elif op == ">":
            mask = s > num
        elif op == ">=":
            mask = s >= num
        elif op == "<":
            mask = s < num
        elif op == "<=":
            mask = s <= num
        else:
            raise AnalysisError(f"Operator '{op_raw}' does not work on numeric column '{col}'.")
        return mask.fillna(False).astype(bool), desc

    if kind in ("date", "datetime"):
        if op in {"contains", "starts with", "ends with", "not contains", "doesn't contain", "does not contain"}:
            text_s = s.dt.strftime("%Y-%m-%d %H:%M:%S").fillna("")
            return _text_mask(text_s, op, val, col)
        if op in {"in", "not in"}:
            ts = [pd.to_datetime(x, dayfirst=True, errors="coerce") for x in _parse_value_list(val)]
            if any(pd.isna(t) for t in ts):
                raise AnalysisError(f"'{val}' contains something that is not a date.")
            mask = s.dt.normalize().isin([t.normalize() for t in ts])
            return (~mask if op == "not in" else mask) & s.notna(), f"{col} {_OP_DISPLAY[op]} ({', '.join(t.strftime('%Y-%m-%d') for t in ts)})"
        ts = pd.to_datetime(val, dayfirst=True, errors="coerce")
        if pd.isna(ts):
            raise AnalysisError(f"'{val}' is not a recognisable date for column '{col}'.")
        d = s.dt.normalize() if kind == "date" else s
        if kind == "datetime" and ts == ts.normalize():
            d = s
        desc = f"{col} {_OP_DISPLAY[op]} {ts.strftime('%Y-%m-%d')}"
        if op in {"=", "==", "is"}:
            mask = (d == ts) if kind == "datetime" else (s.dt.normalize() == ts.normalize())
        elif op in {"!=", "<>", "is not"}:
            mask = (s.dt.normalize() != ts.normalize()) & s.notna()
        elif op == ">":
            mask = s > ts
        elif op == ">=":
            mask = s >= ts
        elif op == "<":
            mask = s < ts
        elif op == "<=":
            mask = s <= ts
        else:
            raise AnalysisError(f"Operator '{op_raw}' does not work on date column '{col}'.")
        return mask.fillna(False).astype(bool), desc

    if kind == "boolean":
        low = val.casefold()
        if low in {"true", "yes", "y", "1"}:
            b = True
        elif low in {"false", "no", "n", "0"}:
            b = False
        else:
            raise AnalysisError(f"'{val}' is not yes/no. Column '{col}' is a yes/no column.")
        mask = s == b
        desc = f"{col} = {'Yes' if b else 'No'}"
        if op in {"!=", "<>", "is not"}:
            return (s.notna() & ~mask).fillna(False), f"{col} = {'No' if b else 'Yes'}"
        if op not in {"=", "==", "is"}:
            raise AnalysisError(f"Operator '{op_raw}' does not work on yes/no column '{col}'.")
        return mask.fillna(False).astype(bool), desc

    # text
    text_s = s.map(lambda v: "" if pd.isna(v) else str(v))
    return _text_mask(text_s, op, val, col)


def _text_mask(text_s: pd.Series, op: str, val: str, col: str) -> tuple[pd.Series, str]:
    low = text_s.str.casefold()
    v = val.casefold()
    shown_op = _OP_DISPLAY.get(op, op)
    if op in {"in", "not in"}:
        raw_items = _parse_value_list(val)
        items = {x.casefold() for x in raw_items}
        mask = low.isin(items) & text_s.ne("")
        if op == "not in":
            mask = ~mask & text_s.ne("")
        return mask.fillna(False).astype(bool), f"{col} {shown_op} ({', '.join(raw_items)})"
    desc = f"{col} {shown_op} {val}"
    if op in {"=", "==", "is"}:
        mask = (low == v) & text_s.ne("")
    elif op in {"!=", "<>", "is not"}:
        mask = (low != v) & text_s.ne("")
    elif op == "contains":
        mask = low.str.contains(re.escape(v), regex=True, na=False)
    elif op in {"not contains", "doesn't contain", "does not contain"}:
        mask = ~low.str.contains(re.escape(v), regex=True, na=False) & text_s.ne("")
    elif op == "starts with":
        mask = low.str.startswith(v, na=False)
    elif op == "ends with":
        mask = low.str.endswith(v, na=False)
    elif op in {">", ">=", "<", "<="}:
        # lexicographic comparison for text
        if op == ">":
            mask = low > v
        elif op == ">=":
            mask = low >= v
        elif op == "<":
            mask = low < v
        else:
            mask = low <= v
        mask = mask & text_s.ne("")
    else:
        raise AnalysisError(f"Operator '{op}' does not work on text values. Use =, contains, starts with, ends with or in.")
    return mask.fillna(False).astype(bool), desc


def parse_conditions(df: pd.DataFrame, text: str) -> tuple[pd.Series, list[str]]:
    """Parse 'a = 1 and b contains x' into a boolean mask and descriptions."""
    text = text.strip()
    text = re.sub(r"^(?:where|with|that have|having|filter(?: by)?|only|for which)\s+", "", text, flags=re.I).strip()
    if not text:
        raise AnalysisError("No filter condition was given.")
    parts = _split_condition_text(text)
    mask = pd.Series(True, index=df.index)
    descs: list[str] = []
    for part in parts:
        m, d = _parse_one_condition(df, part)
        mask &= m.reindex(df.index, fill_value=False)
        descs.append(d)
    return mask.astype(bool), descs


def apply_filter(df: pd.DataFrame, text: str) -> tuple[pd.DataFrame, list[str], pd.Series]:
    mask, descs = parse_conditions(df, text)
    return df.loc[mask].reset_index(drop=True), descs, mask


# ---------------------------------------------------------------------------
# Pivot / histogram / sorting
# ---------------------------------------------------------------------------

def pivot_summary(df: pd.DataFrame, value_col: str, agg: str, row_col: str, col_col: str) -> pd.DataFrame:
    _check_numeric_for_agg(df, value_col, agg)
    if row_col == col_col:
        raise AnalysisError("Pivot needs two different columns (one for rows, one for columns).")
    n_unique = df[col_col].nunique(dropna=False)
    if n_unique > 200:
        raise AnalysisError(
            f"'{col_col}' has {n_unique} different values - that would create {n_unique} columns. "
            f"Pick a column with fewer values for the pivot columns."
        )
    fill = 0 if agg in {"sum", "count"} else None
    out = pd.pivot_table(
        df, index=row_col, columns=col_col, values=value_col, aggfunc=agg, fill_value=fill,
        dropna=False, observed=True,
    )
    out = out.reset_index()

    def _label(c: Any) -> str:
        if c is None or c is pd.NA or c is pd.NaT or (isinstance(c, float) and np.isnan(c)):
            return "(blank)"
        return str(c)

    labels: list[str] = []
    for c in out.columns:
        lab = _label(c)
        if lab == str(row_col):
            labels.append(str(row_col))
        else:
            labels.append(f"{value_col} - {lab}")
    out.columns = _make_unique(labels)
    first = out.columns[0]
    out[first] = out[first].map(lambda v: "(blank)" if (isinstance(v, float) and np.isnan(v)) or v is None or v is pd.NA or v is pd.NaT else v)
    return out


def histogram(df: pd.DataFrame, col: str, bins: int = 10) -> pd.DataFrame:
    s = pd.to_numeric(df[col], errors="coerce").dropna()
    if s.empty:
        raise AnalysisError(f"Column '{col}' has no numeric values to plot.")
    n_unique = s.nunique()
    n_bins = int(max(1, min(bins, n_unique))) if n_unique > 1 else 1
    counts, edges = np.histogram(s.to_numpy(), bins=n_bins)
    labels = [f"{fmt_num(edges[i])} - {fmt_num(edges[i + 1])}" for i in range(len(counts))]
    return pd.DataFrame({"Range": labels, "Count": counts.astype(int)})


def sort_values(df: pd.DataFrame, specs: list[tuple[str, str]]) -> pd.DataFrame:
    """Sort by [(column, 'asc'|'desc'), ...]."""
    cols = [c for c, _ in specs]
    asc = [d == "asc" for _, d in specs]
    return df.sort_values(cols, ascending=asc, kind="mergesort", na_position="last").reset_index(drop=True)


def make_chart(
    table: pd.DataFrame,
    chart_type: str,
    *,
    title: str,
    x: str | None = None,
    series: list[str] | None = None,
) -> dict[str, Any]:
    """Build a chart description for a result table (first column = categories)."""
    if table is None or table.empty:
        raise AnalysisError("There is nothing to chart - the result is empty.")
    cols = [str(c) for c in table.columns]
    if chart_type == "scatter":
        xcol = x or cols[0]
        ycols = [c for c in cols if c != xcol]
        if not ycols:
            raise AnalysisError("Scatter needs two numeric columns: '<y> vs <x>'.")
        return {"type": "scatter", "title": title, "x": xcol, "series": [ycols[0]], "x_title": xcol, "y_title": ycols[0]}
    if len(cols) < 2:
        raise AnalysisError("To make a chart I need at least two columns (a category and a number).")
    xcol = x or cols[0]
    ser = series or [c for c in cols if c != xcol]
    if chart_type in {"pie", "doughnut"}:
        if len(ser) > 1:
            ser = ser[:1]
    return {"type": chart_type, "title": title, "x": xcol, "series": ser, "x_title": xcol, "y_title": ser[0] if ser else ""}


def pie_reduce(table: pd.DataFrame, x: str, y: str, max_slices: int = 8) -> pd.DataFrame:
    """Keep the top slices and combine the rest into 'Other' so a pie stays readable."""
    if len(table) <= max_slices + 1:
        return table
    head = table.sort_values(y, ascending=False, kind="mergesort").head(max_slices)
    rest = table.sort_values(y, ascending=False, kind="mergesort").iloc[max_slices:]
    other = {x: "Other", y: rest[y].sum()}
    extra = pd.DataFrame([other])
    return pd.concat([head, extra], ignore_index=True)


# ---------------------------------------------------------------------------
# Time intelligence: growth, running totals, shares, forecasts
# ---------------------------------------------------------------------------

_GROUP_PART = {"Year": "year", "Month": "month", "Quarter": "quarter", "Week": "week", "Day": "day"}


def period_of_group(group_name: str) -> str | None:
    """'Month (Order Date)' -> 'month'. Returns None for non-period or unsupported groups."""
    m = _PART_LABEL_RE.match(str(group_name))
    if not m:
        return None
    return _GROUP_PART.get(m.group(1))


def _period_keys_to_ts(keys: pd.Series, part: str) -> pd.Series:
    """Convert period labels (2024-01, 2024-Q1, 2024-W05, 2024-01-05, 2024) to timestamps."""

    def conv(k: Any) -> Any:
        if k is None:
            return pd.NaT
        s = str(k).strip()
        try:
            if part == "month":
                return pd.Timestamp(s + "-01") if re.fullmatch(r"\d{4}-\d{2}", s) else pd.NaT
            if part == "quarter":
                m = re.fullmatch(r"(\d{4})-Q([1-4])", s)
                if not m:
                    return pd.NaT
                return pd.Timestamp(year=int(m.group(1)), month=3 * (int(m.group(2)) - 1) + 1, day=1)
            if part == "year":
                return pd.Timestamp(year=int(s), month=1, day=1) if re.fullmatch(r"\d{4}", s) else pd.NaT
            if part == "day":
                return pd.Timestamp(s)
            if part == "week":
                m = re.fullmatch(r"(\d{4})-W(\d{1,2})", s)
                if not m:
                    return pd.NaT
                return pd.Timestamp(date.fromisocalendar(int(m.group(1)), int(m.group(2)), 1))
        except Exception:
            return pd.NaT
        return pd.NaT

    return keys.map(conv)


def _ts_to_period(ts: pd.Timestamp, part: str) -> str:
    if part == "month":
        return ts.strftime("%Y-%m")
    if part == "quarter":
        return f"{ts.year}-Q{(ts.month - 1) // 3 + 1}"
    if part == "year":
        return f"{ts.year:04d}"
    if part == "day":
        return ts.strftime("%Y-%m-%d")
    if part == "week":
        iso = ts.isocalendar()
        return f"{int(iso[0]):04d}-W{int(iso[1]):02d}"
    raise AnalysisError(f"Unsupported period '{part}'.")


def _add_periods(ts: pd.Timestamp, part: str, k: int) -> pd.Timestamp:
    if part == "month":
        return ts + pd.DateOffset(months=k)
    if part == "quarter":
        return ts + pd.DateOffset(months=3 * k)
    if part == "year":
        return ts + pd.DateOffset(years=k)
    if part == "week":
        return ts + pd.Timedelta(weeks=k)
    if part == "day":
        return ts + pd.Timedelta(days=k)
    raise AnalysisError(f"Unsupported period '{part}'.")


def _previous_period(ts: pd.Timestamp, part: str, mode: str) -> pd.Timestamp:
    if mode == "yoy":
        return ts - (pd.Timedelta(weeks=52) if part == "week" else pd.DateOffset(years=1))
    return _add_periods(ts, part, -1)


def growth_table(table: pd.DataFrame, part: str, mode: str = "pop") -> pd.DataFrame:
    """Add ``Previous`` and ``Growth (%)`` columns to a period-by-period summary table.

    ``mode='pop'`` compares each period with the previous one (month-over-month for months);
    ``mode='yoy'`` compares with the same period one year earlier.
    """
    if table is None or len(table) < 2:
        raise AnalysisError("Growth needs at least two periods of data.")
    gcol, vcol = table.columns[0], table.columns[1]
    ts = _period_keys_to_ts(table[gcol], part)
    vals = pd.to_numeric(table[vcol], errors="coerce").astype("float64")
    lookup: dict[Any, float] = {}
    for t, v in zip(ts, vals):
        if pd.notna(t) and pd.notna(v):
            lookup[pd.Timestamp(t)] = float(v)
    prev: list[float] = []
    for t in ts:
        if pd.isna(t):
            prev.append(np.nan)
            continue
        pv = lookup.get(pd.Timestamp(_previous_period(pd.Timestamp(t), part, mode)))
        prev.append(np.nan if pv is None else float(pv))
    prev_s = pd.Series(prev, dtype="float64", index=table.index)
    with np.errstate(divide="ignore", invalid="ignore"):
        g = np.where(prev_s.notna() & (prev_s != 0), (vals.to_numpy(dtype=float) / prev_s.to_numpy(dtype=float) - 1.0) * 100.0, np.nan)
    out = table.copy()
    out["Previous"] = prev_s.to_numpy()
    out["Growth (%)"] = np.round(g, 2)
    return out


def running_total_table(table: pd.DataFrame) -> pd.DataFrame:
    """Add a ``Running Total`` column (cumulative sum in the table's row order)."""
    if table is None or len(table) == 0:
        raise AnalysisError("There is no data to accumulate.")
    out = table.copy()
    vcol = out.columns[1]
    out["Running Total"] = pd.to_numeric(out[vcol], errors="coerce").cumsum()
    return out


def share_of_table(table: pd.DataFrame) -> pd.DataFrame:
    """Add a ``Share (%)`` column to a (group, value) summary table."""
    if table is None or len(table) == 0:
        raise AnalysisError("There is no data to calculate shares for.")
    out = table.copy()
    vcol = out.columns[1]
    vals = pd.to_numeric(out[vcol], errors="coerce").astype("float64")
    total = float(vals.sum())
    out["Share (%)"] = np.round(vals / total * 100.0, 2) if total else np.nan
    return out


def forecast_table(table: pd.DataFrame, part: str, horizon: int = 3) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Linear-trend forecast of a period summary table.

    Returns (table with group column + Actual + Forecast, info dict). Historical rows carry
    the fitted trend line, future rows carry the forecast.
    """
    if table is None or len(table) < 2:
        raise AnalysisError("Forecast needs at least two periods of data.")
    horizon = int(horizon)
    if not 1 <= horizon <= 60:
        raise AnalysisError("Forecast horizon must be between 1 and 60 periods.")
    gcol, vcol = table.columns[0], table.columns[1]
    frame = pd.DataFrame({
        "label": table[gcol].astype(object),
        "ts": _period_keys_to_ts(table[gcol], part).to_numpy(),
        "val": pd.to_numeric(table[vcol], errors="coerce").to_numpy(dtype="float64"),
    })
    frame = frame[frame["ts"].notna() & frame["val"].notna()].sort_values("ts", kind="mergesort").reset_index(drop=True)
    n = len(frame)
    if n < 2:
        raise AnalysisError("Forecast needs at least two periods with readable dates and values.")
    x = np.arange(n, dtype=float)
    y = frame["val"].to_numpy(dtype=float)
    if np.allclose(y, y[0]):
        slope, intercept = 0.0, float(y[0])
    else:
        slope, intercept = np.polyfit(x, y, 1)
    fitted = intercept + slope * x
    ss_res = float(np.sum((y - fitted) ** 2))
    ss_tot = float(np.sum((y - y.mean()) ** 2))
    r2 = 1.0 - ss_res / ss_tot if ss_tot > 0 else 1.0
    rows: list[dict[str, Any]] = []
    for i in range(n):
        rows.append({gcol: str(frame["label"].iloc[i]), "Actual": float(y[i]), "Forecast": float(fitted[i])})
    last_ts = pd.Timestamp(frame["ts"].iloc[-1])
    future: list[tuple[str, float]] = []
    for k in range(1, horizon + 1):
        label = _ts_to_period(_add_periods(last_ts, part, k), part)
        pred = float(intercept + slope * (n - 1 + k))
        rows.append({gcol: label, "Actual": np.nan, "Forecast": pred})
        future.append((label, pred))
    info = {
        "slope": float(slope), "intercept": float(intercept), "r2": float(r2), "n": n, "horizon": horizon,
        "future": future, "part": part, "last_label": str(frame["label"].iloc[-1]),
    }
    return pd.DataFrame(rows), info


def multi_group_chart_table(table: pd.DataFrame, group_names: list[str], value_col: str | None = None
                            ) -> tuple[pd.DataFrame, list[str], str]:
    """Reshape a flat multi-column group-by result into a wide chart table.

    Rows become the first group, columns become the combinations of the remaining groups
    (e.g. Region x Product), values become the first numeric (or ``value_col``) column.
    Returns (wide table, series column names, value column used).
    """
    if table is None or table.empty:
        raise AnalysisError("There is nothing to chart - the result is empty.")
    groups = [g for g in group_names if g in table.columns]
    if len(groups) < 2:
        raise AnalysisError("This chart needs at least two grouping columns.")
    first, rest = groups[0], groups[1:]
    numeric = [c for c in table.columns if c not in groups]
    if not numeric:
        raise AnalysisError("No numeric value column to chart.")
    vcol = value_col if value_col in numeric else numeric[0]
    if len(rest) == 1:
        combo = table[rest[0]].astype(str)
    else:
        combo = table[rest].astype(str).agg(" / ".join, axis=1)
    tmp = pd.DataFrame({
        first: table[first].to_numpy(),
        "__series": combo.to_numpy(),
        "__val": pd.to_numeric(table[vcol], errors="coerce").to_numpy(),
    })
    wide = tmp.pivot_table(index=first, columns="__series", values="__val", aggfunc="sum", fill_value=0)
    wide = wide.reset_index()
    wide.columns = _make_unique([str(c) for c in wide.columns])
    series = [c for c in wide.columns if c != first]
    if not series:
        raise AnalysisError("Nothing to chart for these groups.")
    wide = wide.sort_values(first, kind="mergesort").reset_index(drop=True)
    return wide, series, str(vcol)


def normalize_join_key(s: pd.Series, mode: str | None = None) -> pd.Series:
    """Normalise a join key for matching: numeric when both sides are numbers, else trimmed case-folded text."""
    if mode is None:
        is_num = bool(pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s))
    else:
        is_num = mode == "num"
    if is_num:
        return pd.to_numeric(s, errors="coerce").astype("float64")
    if pd.api.types.is_datetime64_any_dtype(s):
        return s.dt.strftime("%Y-%m-%d").astype("string")
    return s.astype("string").str.strip().str.casefold()


def correlation_label(r: float) -> str:
    """Plain-English description of a Pearson correlation coefficient."""
    a = abs(float(r))
    if a < 0.1:
        return "no real relationship"
    strength = "weak" if a < 0.3 else ("moderate" if a < 0.5 else ("strong" if a < 0.7 else "very strong"))
    direction = "positive" if r > 0 else "negative"
    return f"{strength} {direction} relationship"
