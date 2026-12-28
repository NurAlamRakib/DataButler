"""Suggest ready-to-run commands from the actual columns of a dataframe.

The web UI shows these as one-click buttons.  They are kept in a pure module (no
Streamlit) so they can be unit-tested: every suggestion must execute successfully
on the dataframe it was generated from.
"""

from __future__ import annotations

import pandas as pd


def _numeric_cols(df: pd.DataFrame) -> list[str]:
    ranked: list[tuple[float, str]] = []
    for c in df.columns:
        if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c]):
            s = pd.to_numeric(df[c], errors="coerce").dropna()
            if len(s) and s.nunique() > 1:
                # prefer columns with large values/ranges as the main measure
                ranked.append((float(s.max() - s.min()), str(c)))
    ranked.sort(reverse=True)
    return [c for _, c in ranked]


def _date_cols(df: pd.DataFrame) -> list[str]:
    return [str(c) for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])]


def _category_cols(df: pd.DataFrame, num_cols: list[str], date_cols: list[str]) -> list[str]:
    cats: list[tuple[int, str]] = []
    for c in df.columns:
        name = str(c)
        if name in num_cols or name in date_cols or pd.api.types.is_bool_dtype(df[c]):
            continue
        try:
            nun = int(df[c].nunique(dropna=True))
        except Exception:
            continue
        if 1 < nun <= 40:
            cats.append((nun, name))
    cats.sort()
    return [c for _, c in cats]


def growth_period(df: pd.DataFrame) -> str | None:
    """Return the coarsest date period with at least two periods of data (month, week or day)."""
    for c in _date_cols(df):
        s = pd.to_datetime(df[c], errors="coerce").dropna()
        if s.empty:
            continue
        for part, freq in (("month", "M"), ("week", "W"), ("day", "D")):
            try:
                if s.dt.to_period(freq).nunique() >= 2:
                    return part
            except Exception:
                continue
    return None


def suggestions(df: pd.DataFrame) -> list[str]:
    """Commands worth trying on this dataframe, most useful first."""
    num_cols = _numeric_cols(df)
    dates = _date_cols(df)
    cats = _category_cols(df, num_cols, dates)
    out: list[str] = ["summary"]
    if num_cols and cats:
        n = num_cols[0]
        c_group = cats[0]           # lowest-cardinality category (e.g. Region / Status)
        c_top = cats[-1]            # highest-cardinality category (e.g. Customer / Product)
        lead = "" if n.casefold().startswith(("total", "sales", "revenue", "amount")) else "total "
        out.append(f"{lead}{n} by {c_group}")
        if dates:
            out.append(f"chart {lead}{n} by month")
            period = growth_period(df)
            if period:
                out.append(f"growth of {lead}{n} by {period}")
        else:
            out.append(f"chart {lead}{n} by {c_group}")
        out.append(f"top 5 {c_top} by {n}")
    elif num_cols:
        out.append(f"average {num_cols[0]}")
        if dates:
            out.append(f"chart {num_cols[0]} by month")
            period = growth_period(df)
            if period:
                out.append(f"growth of {num_cols[0]} by {period}")
    out.append("remove duplicates")
    seen: list[str] = []
    for s in out:
        if s not in seen:
            seen.append(s)
    return seen[:6]
