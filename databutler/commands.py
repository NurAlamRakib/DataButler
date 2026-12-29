"""Natural-language command engine.

A command is parsed into a :class:`Step` and executed against the working
DataFrame held by a :class:`DataSession`.  The parser understands everyday
phrasings such as::

    total sales by region
    average price per category where year = 2024
    chart bar of total sales by month
    top 5 customers by revenue
    remove duplicates
    fill missing in Sales with median
    rename Order Date to Date
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from . import analyze as an
from . import fuzzy as fz
from .analyze import (
    AGG_LABEL, AmbiguousColumn, AnalysisError, ColumnNotFound, _COND_RE, agg_column_name, aggregate, apply_filter,
    correlation_label, date_part_series, forecast_table, growth_table, histogram, make_chart, normalize_join_key,
    parse_conditions, parse_group_term, period_of_group, pie_reduce, pivot_summary, resolve_column,
    running_total_table, scalar_table, share_of_table, sort_values,
)
from .clean import (
    CleanError, CleanReport, CleanedSheet, _build_insights, _parse_date_strings, clean_file, column_kind,
    fill_missing_values, fmt_num, parse_number, pick_active_sheet, profile_column,
)


class CommandError(Exception):
    """Any user-facing error raised while parsing or executing a command."""


class ParseError(CommandError):
    """The command text could not be understood."""


# ---------------------------------------------------------------------------
# Data structures
# ---------------------------------------------------------------------------

@dataclass
class Step:
    action: str
    args: dict[str, Any] = field(default_factory=dict)
    raw: str = ""
    chart: str | None = None


@dataclass
class CommandResult:
    title: str
    kind: str = "text"              # table | chart | scalar | text | summary | save
    df: pd.DataFrame | None = None
    value: Any = None
    message: str = ""
    chart: dict[str, Any] | None = None
    command: str = ""
    chart_series: list[str] | None = None     # which columns 'chart it' should plot
    chart_hint: dict[str, Any] | None = None  # e.g. {"type": "multi_group", "groups": [...]}


# Help is defined once as data: the CLI/chat cheat sheet (COMMAND_HELP) is generated from it, the
# web UI renders it with universal icons, and pasted help lines (command + description) are
# recognised by parse_command (HELP_ALIASES), so copying a line from the help never errors.
HELP_SECTIONS: tuple[tuple[str, str, tuple[tuple[str, str], ...]], ...] = (
    ("🔎", "LOOK AT THE DATA", (
        ("summary", "overview, column types and auto insights"),
        ("show columns", "list columns with their detected types"),
        ("show", "preview the first rows"),
    )),
    ("📊", "ASK QUESTIONS", (
        ("total sales by region", "sum of a numeric column per group"),
        ("average price per category", "mean / median / max / min / count / std"),
        ("sales by month", "automatic date grouping (year, quarter, month, week)"),
        ("total sales where region = Dhaka and year = 2024", ""),
        ("top 5 customers by sales", "top / bottom N groups"),
        ("top 10 rows by sales", "preview the biggest rows"),
        ("how many rows", "row count"),
        ("how many columns", "column count (also: 'column count', 'how many columns are there')"),
        ("sum of all columns", "totals of every numeric column + grand total (typos like 'sum of all colum' work)"),
        ("sum of all rows", "grand total of all numbers (also: 'sum of raw', 'total of everything')"),
        ("sum of best sell", "best seller: top product / category by total (also: 'best selling product')"),
    )),
    ("📈", "CHARTS (saved into the Excel report)", (
        ("chart total sales by region", ""),
        ("chart bar of total sales by region", ""),
        ("plot line of sales by month", ""),
        ("pie chart of sales by region", ""),
        ("chart total sales by region and product", "grouped bars (one series per product)"),
        ("chart pivot total sales by region and product", ""),
        ("histogram of unit price", ""),
        ("scatter sales vs profit", ""),
        ("chart it", "chart the previous result (understands pivots & multi-column group-bys; multi-series charts)"),
    )),
    ("🧹", "DATA QUALITY: FUZZY / NEAR DUPLICATES", (
        ("find fuzzy values", "suggested spelling merges for categories (typos)"),
        ("find fuzzy values in City, Region at 90%", ""),
        ("merge fuzzy values", 'apply those merges (optionally "in City")'),
        ("find near duplicates", "row pairs that match on most columns"),
        ("remove near duplicates", "drop them, keeping the most complete row per group"),
    )),
    ("⏱", "TIME & STATISTICS", (
        ("growth of total sales by month", 'month-over-month growth % (add "yoy" for year-over-year)'),
        ("running total of sales by month", "cumulative total over time"),
        ("share of sales by region", "each group's share of the total (%)"),
        ("forecast sales by month for next 3 months", "linear trend forecast"),
        ("correlation units and sales", "Pearson correlation between two numeric columns"),
    )),
    ("🔗", "LOOK UP / JOIN ANOTHER FILE OR SHEET", (
        ("join with product_costs.xlsx on Product ID", ""),
        ("join with prices.csv sheet Sheet1 on Product ID", ""),
        ("join with Customers on Customer ID", "(another sheet of the same workbook)"),
        ("lookup Category, Unit Cost from product_costs.csv by Product ID", ""),
    )),
    ("🛠", "ORGANISE / FIX", (
        ("remove duplicates", "remove duplicates on Customer ID"),
        ("drop rows with missing values", ""),
        ("fill missing in Sales with 0 | median | mean | mode", ""),
        ("drop columns Notes, Payment Status", ""),
        ("keep columns Region, Sales", ""),
        ('rename "Order Date" to Date', ""),
        ('replace "Dhaka " with "Dhaka" in Region', ""),
        ('split "Full Name" by space into First, Last', ""),
        ('merge First and Last into "Full Name" with space', ""),
        ("add column Profit = Sales - Cost", ""),
        ("multiply Units by Unit Price as Revenue", "Excel-style math: add, subtract, multiply or divide columns / numbers"),
        ("subtract Cost from Sales as Gross", ""),
        ("add column Segment = if Sales > 50000 then High else Low", ""),
        ("add column Days = days between Order Date and Delivery Date", ""),
        ("add column Share = percentage of Sales by Region", ""),
        ("add column Cumulative = running total of Sales by Order Date", ""),
        ("add column Rounded = round Sales to 0", ""),
        ("add column Sales Rank = rank by Sales", ""),
        ("rank by Sales", 'adds a Rank column (descending; "asc" for lowest first)'),
        ("round Sales to 2", "rounds a column in place"),
        ("convert Sales to number", ""),
        ("sort by sales desc", ""),
        ("arrange it by date", "sort by date, oldest first (say 'newest first' for the opposite)"),
        ("filter region = Dhaka and sales > 1000", ""),
        ("pivot total sales by region and month", ""),
    )),
    ("💾", "OTHER", (
        ("save as result.xlsx", "save the workbook (Summary + data + results + charts)"),
        ("export to result.csv", "export the current working table only"),
        ("undo", "undo the last change"),
        ("clear results", "forget previous answers"),
        ("help", "show this list"),
    )),
)


def _build_command_help() -> str:
    lines = ["Things you can type (plain English, no special syntax needed):", ""]
    for _icon, title, items in HELP_SECTIONS:
        lines.append(f"  {title}")
        for cmd, desc in items:
            if desc:
                pad = 28 if len(cmd) < 28 else len(cmd) + 2
                lines.append(f"    {cmd:<{pad}}{desc}")
            else:
                lines.append(f"    {cmd}")
        lines.append("")
    return "\n".join(lines).rstrip() + "\n"


COMMAND_HELP = _build_command_help()


def _norm_help(text: str) -> str:
    return re.sub(r"\s+", " ", str(text)).strip().casefold()


# Full help lines copied from the cheat sheet / web UI (command + its description) -> command.
HELP_ALIASES: dict[str, str] = {}
for _icon, _title, _items in HELP_SECTIONS:
    for _cmd, _desc in _items:
        if _desc and "|" not in _cmd:
            HELP_ALIASES.setdefault(_norm_help(f"{_cmd} {_desc}"), _cmd)
del _icon, _title, _items, _cmd, _desc


# ---------------------------------------------------------------------------
# Text helpers
# ---------------------------------------------------------------------------

def _prep_text(text: str) -> str:
    t = str(text).replace("\u00a0", " ").strip()
    t = re.sub(r"\s+", " ", t)
    t = re.sub(r"[?!.]+$", "", t).strip()
    return t


_POLITE = re.compile(
    r"^(?:(?:please|pls|kindly|now|ok|okay|hey|hi|hello)\b[\s,]*|"
    r"(?:can|could|would|will)\s+you(?:\s+please)?\b[\s,]*|"
    r"help\s+me(?:\s+to)?\b[\s,]*|"
    r"i(?:'d| would)\s+like\s+to\b[\s,]*|"
    r"i\s+(?:want|need)\s+to\b[\s,]*|"
    r"(?:do|perform|run)\s+(?:the\s+)?[\s,]*|"
    r"let(?:'s| us)\b[\s,]*)",
    re.I,
)

# Common misspellings people type (only applied outside quoted text and never to a real column name).
_COMMON_TYPOS: dict[str, str] = {
    "colum": "column", "coulm": "column", "coloum": "column", "coloumn": "column", "cloumn": "column",
    "colunm": "column", "colomn": "column", "colm": "column", "colmun": "column", "coulmn": "column",
    "culm": "column", "colume": "column", "columne": "column",
    "summ": "sum", "sume": "sum", "averge": "average", "avrage": "average", "avarage": "average",
    "avergae": "average", "avearge": "average", "averagee": "average", "totl": "total", "totall": "total",
    "medain": "median", "meadian": "median", "maximun": "maximum", "minimun": "minimum",
    "highst": "highest", "higest": "highest", "highset": "highest", "lowst": "lowest", "lowset": "lowest",
    "bigest": "biggest", "smalest": "smallest", "bestt": "best",
    "arange": "arrange", "arrnge": "arrange", "arrnage": "arrange", "arrang": "arrange",
    "fitler": "filter", "filtr": "filter", "chrat": "chart", "cahrt": "chart", "shwo": "show",
    "remvoe": "remove", "delet": "delete", "forcast": "forecast", "gropu": "group", "gorup": "group",
    "helo": "help", "hellp": "help", "hlep": "help", "sumary": "summary", "summry": "summary",
    "amout": "amount", "amunt": "amount", "reigon": "region", "regon": "region", "custmer": "customer",
    "prodcut": "product", "procut": "product", "quanity": "quantity", "quantiy": "quantity",
    "totl": "total", "tota": "total", "revenuee": "revenue", "saels": "sales", "slaes": "sales",
    "sels": "sales", "avrage": "average",
}
_TYPO_TOKEN = re.compile(r"[A-Za-z]+")


def _fix_common_typos(text: str, df: pd.DataFrame) -> str:
    """Fix common misspellings in command words, outside quotes and never touching real column names."""
    real_cols = {str(c).casefold() for c in df.columns}

    def fix_segment(seg: str) -> str:
        def repl(m: re.Match) -> str:
            w = m.group(0)
            low = w.casefold()
            if low in real_cols:
                return w
            fixed = _COMMON_TYPOS.get(low)
            if fixed is None and low.endswith("s") and low[:-1] in _COMMON_TYPOS:
                base = _COMMON_TYPOS[low[:-1]]
                fixed = base if base.endswith("s") else base + "s"
            # never change the casing of an already-valid word (e.g. a column called "Sales")
            if fixed is None or fixed.casefold() == low.casefold():
                return w
            return fixed

        return _TYPO_TOKEN.sub(repl, seg)

    parts = re.split(r"(\"[^\"]*\"|'[^']*')", text)
    return "".join(part if i % 2 else fix_segment(part) for i, part in enumerate(parts))


def _strip_polite(t: str) -> str:
    prev = None
    while prev != t:
        prev = t
        t = _POLITE.sub("", t).strip()
    return t


_Q_PREFIX = re.compile(
    r"^(?:(?:show|give|tell|get|find|fetch|list|display|return)\s+(?:me\s+)?|"
    r"what(?:'s| is| are| was| were)\s+|"
    r"how\s+much\s+(?:is|are|was|were)\s+|"
    r"calculate\s+|compute\s+|do\s+you\s+know\s+|i\s+want\s+to\s+see\s+|"
    r"a\s+|an\s+|the\s+)",
    re.I,
)


def _strip_question(t: str) -> str:
    prev = None
    while prev != t:
        prev = t
        t = _Q_PREFIX.sub("", t).strip()
    return t


def _strip_quotes(s: str) -> str:
    s = str(s).strip()
    if len(s) >= 2 and s[0] == s[-1] and s[0] in "'\"`":
        return s[1:-1]
    return s


def _split_and_list(phrase: str) -> list[str]:
    parts = re.split(r"\s*(?:,|&|\band\b)\s*", phrase.strip(), flags=re.I)
    return [p.strip() for p in parts if p.strip()]


def split_steps(text: str) -> list[str]:
    """Split a multi-step instruction on ';' or newlines."""
    parts = re.split(r"\s*(?:;|\r?\n)\s*", str(text))
    return [p.strip() for p in parts if p and p.strip()]


# ---------------------------------------------------------------------------
# Column / term resolution used by the parser
# ---------------------------------------------------------------------------

def _has_list_separator(phrase: str) -> bool:
    return bool(re.search(r",|&|\band\b", phrase, flags=re.I))


def _resolve_column_list(df: pd.DataFrame, phrase: str) -> list[str]:
    """Resolve a single column or a list like 'Region, Product' / 'First and Last'."""
    p = phrase.strip()
    if _has_list_separator(p):
        parts = _split_and_list(p)
        if len(parts) > 1:
            try:
                cols: list[str] = []
                for part in parts:
                    c = resolve_column(df, part)
                    if c not in cols:
                        cols.append(c)
                return cols
            except (AmbiguousColumn, ColumnNotFound) as split_err:
                # not a list after all - maybe one column literally contains "and"/"&"/","
                try:
                    return [resolve_column(df, p)]
                except (AmbiguousColumn, ColumnNotFound):
                    raise split_err
    return [resolve_column(df, p)]


def _resolve_value_cols(df: pd.DataFrame, phrase: str) -> list[str]:
    p = re.sub(r"^(?:the\s+)", "", phrase.strip(), flags=re.I)
    if _has_list_separator(p):
        parts = _split_and_list(p)
        if len(parts) > 1:
            try:
                cols: list[str] = []
                for part in parts:
                    for c in _resolve_value_cols(df, part):
                        if c not in cols:
                            cols.append(c)
                return cols
            except (AmbiguousColumn, ColumnNotFound) as split_err:
                try:
                    return [resolve_column(df, p)]
                except (AmbiguousColumn, ColumnNotFound):
                    raise split_err
    return [resolve_column(df, p)]


def _resolve_group_terms(df: pd.DataFrame, phrase: str) -> list[tuple[str, pd.Series, bool]]:
    p = phrase.strip()
    if _has_list_separator(p):
        parts = _split_and_list(p)
        if len(parts) > 1:
            try:
                return [parse_group_term(df, part) for part in parts]
            except (AmbiguousColumn, ColumnNotFound) as split_err:
                try:
                    return [parse_group_term(df, p)]
                except (AmbiguousColumn, ColumnNotFound):
                    raise split_err
    return [parse_group_term(df, p)]


# ---------------------------------------------------------------------------
# Aggregation word mapping
# ---------------------------------------------------------------------------

AGG_WORD = (
    r"(?:total|sum|average|avg|mean|median|maximum|max|highest|largest|minimum|min|lowest|smallest|"
    r"count|number of|no\.? of|std(?:\.? ?dev(?:iation)?)?)"
)
GROUP_SEP = r"(?:by|per|for each|for every|grouped by|group by|across)"

RE_AGG_VALS_GROUPS = re.compile(rf"^(?P<agg>{AGG_WORD})\s+(?:of\s+)?(?P<vals>.+?)\s+{GROUP_SEP}\s+(?P<groups>.+)$", re.I)
RE_AGG_GROUPS = re.compile(rf"^(?P<agg>{AGG_WORD})\s+{GROUP_SEP}\s+(?P<groups>.+)$", re.I)
RE_VALS_GROUPS = re.compile(rf"^(?P<vals>.+?)\s+{GROUP_SEP}\s+(?P<groups>.+)$", re.I)
RE_AGG_VALS = re.compile(rf"^(?P<agg>{AGG_WORD})\s+(?:of\s+)?(?P<vals>.+)$", re.I)


def _agg_from_word(word: str) -> str:
    w = word.casefold().strip()
    if w in {"total", "sum"}:
        return "sum"
    if w in {"average", "avg", "mean"}:
        return "mean"
    if w == "median":
        return "median"
    if w in {"maximum", "max", "highest", "largest"}:
        return "max"
    if w in {"minimum", "min", "lowest", "smallest"}:
        return "min"
    if w.startswith("count") or w.startswith("number of") or w.startswith("no"):
        return "count"
    if w.startswith("std"):
        return "std"
    raise ParseError(f"I don't know the aggregation '{word}'.")


def _agg_title(agg: str, values: list[str], group_names: list[str], *, limit: int | None = None,
               sort_dir: str | None = None, top_label: str | None = None) -> str:
    g = " and ".join(group_names)
    vals = ", ".join(values)
    word = {"sum": "Total", "mean": "Average", "median": "Median", "max": "Max", "min": "Min", "std": "Std Dev", "count": "Count"}.get(agg, agg.title())
    if top_label and limit:
        prefix = "Top" if top_label == "top" else "Bottom"
        return f"{prefix} {limit} {g} by {vals or word}"
    if not vals:
        return f"Row Count by {g}"
    if agg == "sum":
        base = f"{vals} by {g}" if vals.casefold().startswith("total ") else f"Total {vals} by {g}"
    elif agg == "count":
        base = f"Count of {vals} by {g}"
    else:
        base = f"{word} {vals} by {g}"
    return base


def _make_agg_step(
    df: pd.DataFrame,
    vals_phrase: str | None,
    agg_word: str | None,
    groups_phrase: str | None,
    filter_text: str | None,
    *,
    limit: int | None = None,
    sort_dir: str | None = None,
    top_label: str | None = None,
) -> Step:
    agg = _agg_from_word(agg_word) if agg_word else None
    values: list[str] = []
    if vals_phrase and vals_phrase.strip():
        values = _resolve_value_cols(df, vals_phrase)
    groups: list[tuple[str, pd.Series, bool]] = []
    if groups_phrase and groups_phrase.strip():
        groups = _resolve_group_terms(df, groups_phrase)
    if agg is None:
        if values and all(column_kind(df[v]) == "number" for v in values):
            agg = "sum"
        else:
            agg = "count"
    if not values and agg in {"sum", "mean", "median", "max", "min", "std"}:
        raise ParseError(f"{agg_word or agg} of what? Add a column name, e.g. '{agg_word or agg} sales by region'.")
    if not groups and not values and agg != "count":
        raise ParseError("Tell me what to calculate, e.g. 'total sales' or 'average price by category'.")
    return Step(
        "aggregate",
        {"values": values, "agg": agg, "groups": groups, "filter": filter_text, "limit": limit,
         "sort_dir": sort_dir, "top_label": top_label},
    )


def _group_phrase_clean(p: str) -> str:
    p = p.strip()
    p = re.sub(r"^(?:the\s+)", "", p, flags=re.I)
    return p.strip()


# ---------------------------------------------------------------------------
# Delimiters, separators, fill strategies
# ---------------------------------------------------------------------------

_DELIM_WORDS = {
    "space": " ", "spaces": " ", "whitespace": " ", "comma": ",", "dash": "-", "hyphen": "-", "underscore": "_",
    "dot": ".", "period": ".", "slash": "/", "semicolon": ";", "pipe": "|", "tab": "\t", "colon": ":",
    "equals": "=", "plus": "+",
}
_SEP_WORDS = {
    "space": " ", "dash": "-", "hyphen": "-", "comma": ", ", "comma and space": ", ", "slash": "/",
    "underscore": "_", "pipe": " | ", "nothing": "", "none": "", "empty": "", "no separator": "",
}


def _parse_delim(raw: str) -> str:
    s = _strip_quotes(raw.strip())
    low = s.casefold()
    if low in _DELIM_WORDS:
        return _DELIM_WORDS[low]
    if s == "":
        raise ParseError("The delimiter is empty.")
    return s


def _parse_sep(raw: str | None) -> str:
    if raw is None or raw.strip() == "":
        return " "
    s = _strip_quotes(raw.strip())
    return _SEP_WORDS.get(s.casefold(), s)


def _normalize_fill_how(raw: str) -> str:
    h = _strip_quotes(raw.strip())
    low = re.sub(r"^(?:the\s+)", "", h.casefold()).strip()
    mapping = {
        "mean": "mean", "average": "mean", "avg": "mean", "median": "median", "mode": "mode",
        "most frequent": "mode", "most common": "mode", "zero": "zero", "0": "zero", "auto": "auto",
        "automatic": "auto", "drop": "drop", "remove": "drop", "drop rows": "drop",
    }
    return mapping.get(low, h)


# ---------------------------------------------------------------------------
# Helpers for measures, literals, computed columns
# ---------------------------------------------------------------------------

def _parse_literal(raw: str) -> tuple[str, Any]:
    """A value written by the user: ('num', float) or ('text', str)."""
    s = _strip_quotes(str(raw).strip())
    num = parse_number(s)
    if num is not None:
        return ("num", float(num))
    return ("text", s)


def _lit_display(spec: tuple[str, Any] | None) -> str:
    if spec is None:
        return "(blank)"
    kind, v = spec
    if kind == "num":
        return fmt_num(v)
    return str(v)


def _parse_measure(df: pd.DataFrame, phrase: str) -> tuple[str, str]:
    """Resolve a measure phrase ('total sales', 'average price', 'amount') to (column, agg).

    The aggregation defaults to sum; a leading aggregation word ('average price') is honoured.
    """
    p = phrase.strip().strip("'\"")
    p = re.sub(r"^(?:the\s+)", "", p, flags=re.I).strip()
    try:
        cols = _resolve_value_cols(df, p)
    except AmbiguousColumn:
        raise
    except ColumnNotFound:
        m = RE_AGG_VALS.match(p)
        if not m:
            raise
        agg = _agg_from_word(m.group("agg"))
        cols = _resolve_value_cols(df, m.group("vals"))
    else:
        agg = "sum"
    if len(cols) != 1:
        raise ParseError(f"'{phrase}' matches more than one column - this command works on a single numeric column.")
    return cols[0], agg


def _resolve_period_group(df: pd.DataFrame, group_phrase: str) -> tuple[str, pd.Series, bool, str]:
    """Resolve 'month' / 'Order Date month' and return (name, series, True, part)."""
    groups = _resolve_group_terms(df, group_phrase)
    if len(groups) != 1:
        raise ParseError("Use exactly one time period here, e.g. 'by month' or 'by Order Date month'.")
    name, series, is_t = groups[0]
    part = period_of_group(name) if is_t else None
    if not part:
        raise ParseError(
            f"'{name}' is not a time period. Use month, quarter, year, week or day - e.g. 'by month'."
        )
    return name, series, True, part


def _parse_add_expression(df: pd.DataFrame, name: str, expr: str, raw: str) -> Step:
    """Parse the right-hand side of 'add column Name = ...'."""
    e = expr.strip()

    m = _RE_ADD_IF.match(e)
    if m:
        cond = m.group("cond").strip()
        try:
            parse_conditions(df, cond)   # validate now so the error points at the condition
        except AnalysisError as exc:
            raise ParseError(str(exc)) from exc
        then_spec = _parse_literal(m.group("then"))
        else_raw = m.group("else")
        else_spec = _parse_literal(else_raw) if else_raw is not None else None
        return Step("add_if", {"name": name, "cond": cond, "then": then_spec, "else": else_spec}, raw=raw)

    m = _RE_DAYS_BETWEEN.match(e)
    if m:
        a = resolve_column(df, m.group("a"))
        b = resolve_column(df, m.group("b"))
        for c in (a, b):
            if column_kind(df[c]) not in ("date", "datetime"):
                raise ParseError(f"'{c}' is not a date column, so I can't calculate days between.")
        return Step("add_date_diff", {"name": name, "start": a, "end": b}, raw=raw)

    m = _RE_ADD_SHARE.match(e)
    if m:
        value, _agg = _parse_measure(df, m.group("val"))
        grp_phrase = m.group("grp")
        groups = _resolve_group_terms(df, grp_phrase) if grp_phrase else []
        return Step("add_share", {"name": name, "value": value, "groups": groups}, raw=raw)

    m = _RE_ADD_RUNNING.match(e)
    if m:
        value, _agg = _parse_measure(df, m.group("val"))
        order_col = resolve_column(df, m.group("order"))
        return Step("add_running", {"name": name, "value": value, "order_col": order_col}, raw=raw)

    m = _RE_ROUND_EXPR.match(e)
    if m:
        col = resolve_column(df, m.group("col"))
        return Step("add_round", {"name": name, "col": col, "decimals": int(m.group("n")) if m.group("n") is not None else 0}, raw=raw)

    m = _RE_RANK_EXPR.match(e)
    if m:
        col = resolve_column(df, m.group("col"))
        d = (m.group("dir") or "desc").casefold()
        return Step("add_rank", {"name": name, "col": col, "dir": "asc" if d.startswith("asc") else "desc"}, raw=raw)

    # plain arithmetic: <operand> <op> <operand>
    me = re.match(r"^(?P<l>.+?)\s+(?P<op>[+\-*/])\s+(?P<r>.+)$", e) or re.match(r"^(?P<l>[^+\-*/]+?)(?P<op>[+\-*/])(?P<r>.+)$", e)
    if not me:
        raise ParseError(
            "Calculation syntax: 'add column Profit = Sales - Cost' (supports + - * /), or 'add column Segment = if Sales > 50000 then High else Low', "
            "'add column Days = days between Start Date and End Date', 'add column Share = percentage of Sales by Region', "
            "'add column Cumulative = running total of Sales by Order Date', 'add column Rounded = round Sales to 2', 'add column Rank = rank by Sales'."
        )

    def operand(o: str) -> tuple[str, Any]:
        o = o.strip().strip("()")
        num = parse_number(o)
        if num is not None:
            return ("num", num)
        return ("col", resolve_column(df, o))

    return Step("add_column", {"name": name, "left": operand(me.group("l")), "op": me.group("op"),
                               "right": operand(me.group("r")), "expr_text": e}, raw=raw)


# ---------------------------------------------------------------------------
# Parser
# ---------------------------------------------------------------------------

CHART_TYPES = r"(?:bar|column|line|pie|doughnut|donut|area|scatter|histogram)"
_RE_CHART_FIRST = re.compile(
    rf"^(?:chart|plot|graph|draw)\s+(?:(?:me|us|a|an|the)\s+)?(?:(?P<type>{CHART_TYPES})\s*)?"
    rf"(?:(?:chart|graph|plot)s?\s+)?(?P<rest>.*)$",
    re.I,
)
_RE_CHART_TYPE_FIRST = re.compile(rf"^(?P<type>{CHART_TYPES})\s+(?:chart|graph|plot)\b\s*(?P<rest>.*)$", re.I)
_RE_HIST = re.compile(r"^histogram\s+(?:of|for)\s+(?P<col>.+)$", re.I)

_META_HELP = {"help", "?", "commands", "what can you do", "what can i type", "examples"}
_META_HELLO = {"hi", "hello", "hey", "hi there", "hello there", "good morning", "good afternoon", "good evening", "yo"}
_META_THANKS = {"thanks", "thank you", "thankyou", "thank you so much", "thanks a lot", "great thanks"}
_META_UNDO = {"undo", "revert", "go back", "rollback"}
_META_COLUMNS = {"columns", "list columns", "show columns", "what columns", "what columns do i have", "fields", "column names"}
_RE_SUMMARY = re.compile(
    r"^(?:(?:a|the)\s+)?(?:data\s+)?(?:summary|summarize|summarise|overview|profile|describe|insights|analyze|analyse)"
    r"(?:\s+(?:of\s+)?(?:the\s+)?(?:data|table|dataset|file|everything|sheet))?$",
    re.I,
)
_META_PREVIEW = {"show", "show data", "show the data", "show me the data", "view", "preview", "data", "show table", "show the table", "table", "show everything"}
_RE_CLEAR = re.compile(r"^(?:clear|reset|delete|remove)\s+(?:all\s+)?(?:results?|answers?|findings?)$", re.I)
_RE_SAVE = re.compile(
    r"^(?:save|export|write)(?:\s+(?:it|this|everything|the\s+(?:result|report|file|workbook|data|output)))?"
    r"(?:\s+(?:as|to|into))?\s*(?P<path>.*)$",
    re.I,
)
_RE_HEAD_N = re.compile(r"^(?:(?:show|preview|display)\s+(?:me\s+|us\s+)?)?(?:the\s+)?(?:first|top)\s+(?P<n>\d+)\s+(?:rows?|records?|entries?)$", re.I)
_RE_TAIL_N = re.compile(r"^(?:(?:show|preview|display)\s+(?:me\s+|us\s+)?)?(?:the\s+)?(?:last|final)\s+(?P<n>\d+)\s+(?:rows?|records?|entries?)$", re.I)
_RE_HEADTAIL = re.compile(r"^(?P<w>head|tail)(?:\s+(?P<n>\d+))?$", re.I)
_RE_SHOW_N = re.compile(r"^(?:show|view|preview|display)\s+(?:me\s+|us\s+)?(?:the\s+)?(?P<n>\d+)\s+(?:rows?|records?|entries?)$", re.I)
_RE_CHART_REWRITE = re.compile(
    r"^(?:make|create|build|show|give\s+me|give|display|draw|plot)\s+(?:me\s+|us\s+)?(?:a\s+|an\s+|the\s+)?"
    r"(?:(?P<type>bar|column|line|pie|doughnut|donut|area)\s+)?(?:chart|graph|plot)\s+(?:of|for|showing|on)?\s*(?P<rest>.+)$",
    re.I,
)
_RE_VISUALIZE = re.compile(r"^(?:visuali[sz]e|visualise|visualize|chart\s+me|show\s+me\s+a\s+chart\s+of)\s+(?P<rest>.+)$", re.I)


def _rewrite_chart_request(text: str) -> str:
    """'make a line chart of sales by month' / 'visualize sales by month' -> 'chart line sales by month'."""
    m = _RE_CHART_REWRITE.match(text)
    if m:
        ctype = (m.group("type") or "").strip()
        return f"chart {ctype + ' ' if ctype else ''}{m.group('rest').strip()}"
    m = _RE_VISUALIZE.match(text)
    if m:
        return f"chart {m.group('rest').strip()}"
    return text

_RE_DROP_COLS = re.compile(
    r"^(?:drop|remove|delete)\s+(?:(?:the\s+)?(?:columns?|cols?|fields?)\s+(?P<a>.+)|(?P<b>.+?)\s+(?:columns?|cols?|fields?))$",
    re.I,
)
_RE_KEEP_COLS = re.compile(r"^(?:keep|select|use)\s+(?:only\s+)?(?:the\s+)?(?:columns?|cols?|fields?)\s+(?P<a>.+)$", re.I)
_RE_KEEP_ONLY = re.compile(r"^(?:keep|select|use)\s+only\s+(?P<b>.+)$", re.I)
_RE_DROPNA = re.compile(
    r"^(?:drop|remove|delete)\s+(?:all\s+)?(?:the\s+)?"
    r"(?:(?:rows?|records?)\s+(?:with|having|containing|that\s+have)\s+|(?:rows?\s+|records?\s+)?)"
    r"(?:missing|nulls?|nans?|nas?|empty|blanks?)(?:\s+(?:values?|cells?|data|rows?|records?))?"
    r"(?:\s+(?:in|from|on|for)\s+(?P<cols>.+))?$",
    re.I,
)
_RE_DROPNA2 = re.compile(r"^dropna(?:\s+(?:in|on|from|for)\s+(?P<cols>.+))?$", re.I)
_RE_DEDUPE = re.compile(
    r"^(?:(?:remove|drop|delete)\s+(?:the\s+)?(?:all\s+)?(?:duplicate|duplicate\s+rows?|duplicates|dupes?|repeated\s+rows?|repeated)"
    r"(?:\s+(?:rows?|records?))?|dedupe|deduplicate)"
    r"(?:\s+(?:on|by|in|based\s+on|using)\s+(?P<cols>.+))?$",
    re.I,
)
_RE_RENAME = re.compile(r"^rename\s+(?:the\s+)?(?:column\s+)?(?P<old>.+?)\s+(?:to|as|->|into)\s+(?P<new>.+)$", re.I)
_RE_FILL_WITH = re.compile(
    r"^fill\s+(?:(?:in|the)\s+)?(?:missing|empty|blank|null|na)(?:\s+(?:values?|cells?|entries?|data))?"
    r"(?:\s+(?:in|for|of|on)\s+(?P<cols>.+?))?\s+with\s+(?P<how>.+)$",
    re.I,
)
_RE_FILL_PLAIN = re.compile(
    r"^fill\s+(?:(?:in|the)\s+)?(?:missing|empty|blank|null|na)(?:\s+(?:values?|cells?|entries?|data))?"
    r"(?:\s+(?:in|for|of|on)\s+(?P<cols>.+))?$",
    re.I,
)
_RE_REPLACE = re.compile(
    r"^(?:find\s+and\s+replace|find\s*&\s*replace|replace)\s+(?:all\s+)?(?P<old>.+?)\s+with\s+(?P<new>.+?)"
    r"(?:\s+in\s+(?:the\s+)?(?:column\s+)?(?P<col>.+))?$",
    re.I,
)
_RE_SPLIT = re.compile(r"^split\s+(?:the\s+)?(?:column\s+)?(?P<col>.+?)\s+by\s+(?P<delim>.+?)\s+into\s+(?P<names>.+)$", re.I)
_RE_MERGE = re.compile(
    r"^(?:merge|combine|join|concatenate)\s+(?:columns?\s+)?(?P<src>.+?)\s+into\s+(?:column\s+)?(?P<new>.+?)"
    r"(?:\s+(?:with|using)\s+(?:a\s+)?(?:(?:separator|sep)\s+)?(?P<sep>.+))?$",
    re.I,
)
_RE_ADD_COL = re.compile(
    r"^(?:add|create)\s+(?:a\s+)?(?:new\s+)?column\s+(?:called\s+|named\s+)?"
    r"(?P<name>\"[^\"]+\"|'[^']+'|.+?)\s*(?:=|as)\s*(?P<expr>.+)$",
    re.I,
)
_RE_CONVERT = re.compile(
    r"^convert\s+(?:the\s+)?(?:column\s+)?(?P<col>.+?)\s+(?:to|into)\s+(?P<kind>number|numeric|date|datetime|text|string|boolean|yes/no)$",
    re.I,
)

# --- plain-English Excel-style math: multiply A by B, subtract B from A ... --
_RE_MATH_VERB = re.compile(
    r"^(?P<verb>multiply|times|add|plus|subtract|minus|deduct|divide)\s+(?:of\s+)?(?P<first>.+?)\s+"
    r"(?P<link>by|and|with|from|into|to)\s+(?P<second>.+?)"
    r"(?:\s+(?:as|named|called)\s+(?P<name>.+))?$",
    re.I,
)
_RE_MATH_INFIX = re.compile(
    r"^(?P<a>.+?)\s+(?P<word>plus|minus|times|multiplied\s+by|divided\s+by|added\s+to|subtracted\s+from)\s+"
    r"(?P<b>.+?)(?:\s+(?:as|named|called)\s+(?P<name>.+))?$",
    re.I,
)
_RE_MATH_SYMBOL = re.compile(
    r"^(?P<a>.+?)\s*(?P<op>[+\-*/×÷−])\s*(?P<b>.+?)(?:\s+(?:as|named|called)\s+(?P<name>.+))?$",
    re.I,
)
_RE_PIVOT = re.compile(
    r"^(?:make\s+|create\s+|build\s+|show\s+)?(?:a\s+|me\s+)?pivot(?:\s+table)?\s*[:\-]?\s*(?:(?:of|for)\s+)?"
    r"(?:(?P<agg>total|sum|average|avg|mean|count|max|max|min|median)\s+(?:of\s+)?)?"
    r"(?P<val>.+?)\s+by\s+(?P<rows>.+?)\s+(?:and|across|with|,)\s+(?P<cols>.+)$",
    re.I,
)
_RE_SORT = re.compile(
    r"^(?:sort|order|arrange|organize|organise)\b"
    r"(?:\s+(?:the\s+)?(?:rows?|data|table|values?|records?|everything|file|it|them|this|that))?"
    r"(?:\s+by)?\s+(?P<rest>.+)$",
    re.I,
)

_SORT_DESC_WORDS = (
    r"desc|descending|decreasing|reverse|newest\s+first|latest\s+first|recent\s+first|"
    r"newest\s+to\s+oldest|latest\s+to\s+oldest|z\s+to\s+a|highest\s+first|high\s+to\s+low|"
    r"largest\s+first|biggest\s+first|big\s+to\s+small"
)
_SORT_ASC_WORDS = (
    r"asc|ascending|increasing|oldest\s+first|earliest\s+first|oldest\s+to\s+newest|"
    r"earliest\s+to\s+latest|a\s+to\s+z|lowest\s+first|low\s+to\s+high|smallest\s+first|"
    r"small\s+to\s+big|chronological|chronologically"
)


def _split_sort_piece(piece: str) -> tuple[str | None, str | None]:
    """'sales desc' -> ('sales', 'desc'); 'newest first' -> (None, 'desc'); 'region' -> ('region', None)."""
    p = piece.strip()
    for words, direction in ((_SORT_DESC_WORDS, "desc"), (_SORT_ASC_WORDS, "asc")):
        m = re.match(rf"^(?P<col>.+?)\s+(?:{words})$", p, re.I)
        if m:
            return m.group("col").strip(), direction
        if re.fullmatch(words, p, re.I):
            return None, direction
    return p, None


def _resolve_sort_column(df: pd.DataFrame, phrase: str) -> str:
    """Resolve a sort column; words like 'date'/'time' mean the first date column when none is named that."""
    p = phrase.strip()
    try:
        return resolve_column(df, p)
    except (ColumnNotFound, AmbiguousColumn):
        if p.casefold() in {"date", "dates", "datetime", "date time", "time", "timestamp", "day"}:
            dcols = [str(c) for c in df.columns if column_kind(df[c]) in ("date", "datetime")]
            if dcols:
                return dcols[0]
            raise AnalysisError(
                "This table has no date column to sort by. Sort by one of: " + ", ".join(map(str, df.columns))
            ) from None
        raise


def _parse_sort_step(t: str, df: pd.DataFrame, raw: str) -> Step | None:
    m = _RE_SORT.match(t)
    if not m:
        return None
    rest = m.group("rest").strip().rstrip(".")
    terms: list[list[Any]] = []
    dcols = [str(c) for c in df.columns if column_kind(df[c]) in ("date", "datetime")]
    # 'sort descending by date' / 'arrange newest first by date' -> direction stated before 'by <column>'
    lead_dir: str | None = None
    for words, direction in ((_SORT_DESC_WORDS, "desc"), (_SORT_ASC_WORDS, "asc")):
        ml = re.match(rf"^(?:{words})\s+by\s+(?P<rest2>.+)$", rest, re.I)
        if ml:
            lead_dir, rest = direction, ml.group("rest2").strip()
            break
    for piece in rest.split(","):
        piece = piece.strip()
        if not piece:
            continue
        col_phrase, direction = _split_sort_piece(piece)
        if direction is None:
            direction = lead_dir
        if col_phrase is None or not col_phrase.strip():
            if not dcols:
                raise ParseError("Tell me which column to sort by, e.g. 'arrange by date' or 'sort by sales desc'.")
            col = dcols[0]
        else:
            col = _resolve_sort_column(df, col_phrase)
        terms.append([col, direction])
    if not terms:
        raise ParseError("Sort syntax: 'arrange by date', 'sort by sales desc' or 'sort by region, sales desc'.")
    return Step("sort", {"terms": terms}, raw=raw)
_RE_TOP_ROWS = re.compile(
    r"^(?P<w>top|first|highest|bottom|last|lowest)\s+(?P<n>\d+)\s+(?:rows?|records?|entries?)\s+by\s+(?P<col>.+?)"
    r"(?:\s+(?P<dir>asc|ascending|desc|descending))?$",
    re.I,
)
_RE_FILTER = re.compile(
    r"^(?:filter|where|only|keep\s+rows|show\s+rows|find\s+rows|display\s+rows|rows)"
    r"(?:\s+(?:where|with|having|that\s+have|rows\s+where|rows\s+with))?\s+(?P<cond>.+)$",
    re.I,
)
_RE_TOP_GROUP = re.compile(
    r"^(?P<w>top|bottom|best|worst|highest|lowest)\s+(?P<n>\d+)\s+(?P<group>.+?)\s+by\s+(?P<val>.+)$",
    re.I,
)
_RE_WHICH = re.compile(
    r"^which\s+(?P<group>.+?)\s+(?:has|have|had|gets|got|gives|gives\s+the|shows|records)\s+(?:the\s+)?(?P<sup>highest|largest|most|maximum|max|lowest|smallest|least|minimum|min)\s+(?P<val>.+)$",
    re.I,
)
_RE_COUNT_ROWS = re.compile(
    r"^(?:how\s+many\s+(?:rows?|records?|entries?)(?:\s+(?:are\s+there|do\s+(?:we|i)\s+have|in\s+(?:the\s+)?(?:data|table|file|dataset)))?|"
    r"(?:row|record)\s+count|count\s+(?:the\s+)?(?:rows?|records?|entries?))$",
    re.I,
)
_RE_COUNT_COLS = re.compile(
    r"^(?:how\s+many\s+(?:columns?|cols?|fields?)"
    r"(?:\s+(?:are\s+there|do\s+(?:we|i|you)\s+have|does\s+(?:the\s+|this\s+|my\s+)?(?:data|table|file|dataset|sheet|workbook|it)\s+have|"
    r"(?:we|i|you|it|the\s+(?:data|table|file|dataset|sheet))\s+have|have|"
    r"in\s+(?:the\s+|this\s+|my\s+)?(?:data|table|file|dataset|sheet|workbook)))?|"
    r"(?:number|count|total)\s+of\s+(?:columns?|cols?|fields?)|"
    r"(?:column|columns|col|cols|field|fields)\s+count|"
    r"count\s+(?:the\s+|all\s+|my\s+)?(?:columns?|cols?|fields?))$",
    re.I,
)

# Common misspellings / synonyms people type for column and row questions.
_COUNT_COL_WORDS = (
    "columns", "column", "cols", "col", "fields", "field", "colums", "colum", "coloum", "coloumn",
    "cloumn", "colunm", "culm", "culms", "culomn", "colmn", "colmns", "feild", "feilds",
)
_COUNT_ROW_WORDS = (
    "rows", "row", "records", "record", "entries", "entry", "recods", "recrods", "entrie",
)
_COUNT_STOPWORDS = {
    "the", "a", "an", "this", "that", "my", "your", "our", "it", "there", "are", "is", "do", "does",
    "we", "i", "you", "have", "has", "in", "of", "on", "for", "to", "and", "data", "table", "file",
    "dataset", "sheet", "workbook", "set", "total", "number", "count", "many", "how",
    # ordinary words that must NOT be fuzzy-matched into column/row words
    "cells", "words", "values", "people", "items", "lines", "chars", "things", "pages",
}


def _fuzzy_count_kind(text: str) -> str | None:
    """Typo-tolerant 'how many columns/rows ...' detector (e.g. 'how many culm have?')."""
    low = re.sub(r"[^a-z0-9\s]+", " ", str(text).casefold())
    words = [w for w in low.split() if w]
    joined = " ".join(words)
    rest: list[str] | None = None
    if joined.startswith("how many "):
        rest = words[2:]
    elif joined.startswith("total number of "):
        rest = words[3:]
    elif joined.startswith("number of "):
        rest = words[2:]
    elif joined.startswith("count "):
        rest = words[1:]
    if not rest:
        return None
    target = next((w for w in rest if w not in _COUNT_STOPWORDS), None)
    if target is None:
        return None
    if target in _COUNT_COL_WORDS:
        return "columns"
    if target in _COUNT_ROW_WORDS:
        return "rows"
    best_kind, best_ratio = None, 0.0
    for kind, vocab in (("columns", _COUNT_COL_WORDS[:6]), ("rows", _COUNT_ROW_WORDS[:6])):
        for v in vocab:
            ratio = SequenceMatcher(None, target, v).ratio()
            if ratio > best_ratio:
                best_kind, best_ratio = kind, ratio
    return best_kind if best_ratio >= 0.72 else None


def _count_rows_step(raw: str) -> Step:
    return Step("aggregate", {"values": [], "agg": "count", "groups": [], "filter": None, "limit": None, "sort_dir": None, "top_label": None}, raw=raw)


def _parse_count_question(text: str, raw: str) -> Step | None:
    """'how many columns', 'column count', 'how many culm have?' -> count step; None if not a count question."""
    if _RE_COUNT_COLS.match(text):
        return Step("count_columns", {}, raw=raw)
    if _RE_COUNT_ROWS.match(text):
        return _count_rows_step(raw)
    kind = _fuzzy_count_kind(text)
    if kind == "columns":
        return Step("count_columns", {}, raw=raw)
    if kind == "rows":
        return _count_rows_step(raw)
    return None
_RE_WHERE_SPLIT = re.compile(r"\s+where\s+(?P<cond>.+)$", re.I)
_RE_COND_FALLBACK = re.compile(r"^.+(?:=|==|!=|<>|>=|<=|>|<|\bis\b|\bcontains\b|\bin\b)\s*\S+.*$", re.I)

# --- lookups / joins -------------------------------------------------------
_RE_JOIN = re.compile(
    r"^(?:(?P<how>left|inner|outer|full)\s+)?(?:join|merge|combine)\s+(?:with|to|in)?\s*(?P<src>.+?)"
    r"(?:\s+(?:sheet|tab)\s+(?P<sheet>.+?))?\s+(?:on|by|using)\s+(?P<key>.+)$",
    re.I,
)
_RE_LOOKUP = re.compile(
    r"^(?:lookup|vlookup|xlookup)\s+(?P<cols>.+?)\s+from\s+(?P<src>.+?)"
    r"(?:\s+(?:sheet|tab)\s+(?P<sheet>.+?))?\s+(?:on|by|using|matching)\s+(?P<key>.+)$",
    re.I,
)

# --- computed columns (right-hand side of 'add column X = ...') -------------
_RE_ADD_IF = re.compile(r"^if\s+(?P<cond>.+?)\s+then\s+(?P<then>.+?)(?:\s+else\s+(?P<else>.+))?$", re.I)
_RE_DAYS_BETWEEN = re.compile(
    r"^(?:date\s+)?(?:difference|days?)\s+(?:in\s+days\s+)?(?:between|from)\s+(?P<a>.+?)\s+(?:and|to|until)\s+(?P<b>.+)$",
    re.I,
)
_RE_ADD_SHARE = re.compile(r"^(?:percentage|percent|share)\s+of\s+(?P<val>.+?)(?:\s+by\s+(?P<grp>.+))?$", re.I)
_RE_ADD_RUNNING = re.compile(
    r"^(?:running|cumulative)\s+(?:total|sum)\s+of\s+(?P<val>.+?)\s+(?:by|over|ordered\s+by)\s+(?P<order>.+)$", re.I
)
_RE_ROUND_EXPR = re.compile(
    r"^round\s+(?P<col>.+?)(?:\s+to\s+(?P<n>\d+)\s*(?:decimals?|dp|decimal\s+places?|places?)?)?$", re.I
)
_RE_RANK_EXPR = re.compile(r"^rank\s+(?:of\s+|by\s+)?(?P<col>.+?)(?:\s+(?P<dir>asc|ascending|desc|descending))?$", re.I)

# --- standalone analysis / mutation commands --------------------------------
_RE_ROUND = re.compile(
    r"^round\s+(?:the\s+)?(?:column\s+)?(?P<col>.+?)(?:\s+to\s+(?P<n>\d+)\s*(?:decimals?|dp|decimal\s+places?|places?)?)?$", re.I
)
_RE_RANK = re.compile(r"^(?:add\s+)?rank(?:\s+(?:by|rows?\s+by))?\s+(?P<col>.+?)(?:\s+(?P<dir>asc|ascending|desc|descending))?$", re.I)
_RE_CORRELATION = re.compile(
    r"^(?:correlation|correlate|corr|pearson(?:\s+correlation)?)\s*(?:between\s+|of\s+)?(?P<a>.+?)\s+(?:and|with|vs\.?|versus)\s+(?P<b>.+)$",
    re.I,
)
_RE_GROWTH_LEAD = re.compile(
    r"^(?P<mode>yoy|year[\s-]over[\s-]year|yearly|mom|month[\s-]over[\s-]month|qoq|quarter[\s-]over[\s-]quarter)\s+"
    r"growth\s+(?:of\s+)?(?P<val>.+?)\s+by\s+(?P<grp>.+)$",
    re.I,
)
_RE_GROWTH_TRAIL = re.compile(
    r"^growth\s+(?:of\s+)?(?P<val>.+?)\s+by\s+(?P<grp>.+?)(?:\s+(?P<mode>yoy|year[\s-]over[\s-]year|yearly|mom|month[\s-]over[\s-]month))?$",
    re.I,
)
_RE_GROWTH_FREQ = re.compile(
    r"^(?P<freq>monthly|yearly|quarterly|weekly|daily)\s+growth\s+of\s+(?P<val>.+?)(?:\s+(?:by|using)\s+(?P<datecol>.+))?$",
    re.I,
)
_RE_RUNNING_TOTAL = re.compile(r"^(?:running|cumulative)\s+(?:total|sum)\s+of\s+(?P<val>.+?)\s+by\s+(?P<grp>.+)$", re.I)
_RE_SHARE_STANDALONE = re.compile(r"^(?:share|percentage|percent)\s+of\s+(?P<val>.+?)\s+by\s+(?P<grp>.+)$", re.I)
_RE_FORECAST = re.compile(
    r"^forecast\s+(?:of\s+)?(?P<val>.+?)(?:\s+by\s+(?P<grp>.+?))?"
    r"(?:\s+for\s+(?:the\s+)?next\s+(?P<n>\d+)\s+(?P<unit>months?|quarters?|weeks?|years?|days?|periods?))?$",
    re.I,
)

# --- fuzzy value matching & near-duplicate rows -----------------------------
_RE_FUZZY_VALUES = re.compile(
    r"^(?:(?P<verb>find|show|check|list|suggest|detect|merge|fix|apply|auto[\s-]?correct)\s+)?"
    r"(?:fuzzy|near[\s-]duplicate|similar)\s+(?:(?:category|text)\s+)?(?:values?|categor(?:y|ies)|labels?|texts?)"
    r"(?:\s+(?:in|for|on)\s+(?P<cols>.+?))?"
    r"(?:\s+(?:at|with|threshold|above)\s+(?P<th>\d+(?:\.\d+)?)\s*%?)?$",
    re.I,
)
_RE_NEAR_DUP = re.compile(
    r"^(?:(?P<verb>find|show|check|list|detect|remove|drop|delete|merge|fix)\s+)?"
    r"(?:near|almost|approximate)[\s-]+duplicates?(?:\s+rows?)?"
    r"(?:\s+(?:at|with|threshold|above)\s+(?P<th>\d+(?:\.\d+)?)\s*%?)?$",
    re.I,
)


def _parse_threshold(raw: str | None, default: float) -> float:
    if raw is None or str(raw).strip() == "":
        return default
    try:
        val = float(raw)
    except ValueError as exc:
        raise ParseError(f"'{raw}' is not a valid similarity threshold.") from exc
    if val > 1.0:
        val = val / 100.0
    if not 0.5 <= val <= 1.0:
        raise ParseError("The similarity threshold must be between 50% and 100% (e.g. 'at 90%').")
    return val


def _strip_chart_rest(rest: str) -> str:
    r = rest.strip()
    r = re.sub(r"^(?:of|for|showing|on)\s+", "", r, flags=re.I).strip()
    return r


_RE_SCATTER_BARE = re.compile(r"^scatter\s+(?P<rest>.+?)\s+(?:vs\.?|versus|against)\s+(?P<x>.+)$", re.I)


def _parse_chart_prefix(t: str) -> tuple[str | None, str] | None:
    """If the text starts with a chart request, return (chart_type|'auto', remaining_text)."""
    m = _RE_SCATTER_BARE.match(t)
    if m:
        return "scatter", f"{m.group('rest')} vs {m.group('x')}"
    m = _RE_CHART_FIRST.match(t)
    if m:
        ctype = (m.group("type") or "auto").casefold()
        rest = _strip_chart_rest(m.group("rest") or "")
        return ctype, rest
    m = _RE_CHART_TYPE_FIRST.match(t)
    if m:
        ctype = (m.group("type") or "auto").casefold()
        rest = _strip_chart_rest(m.group("rest") or "")
        return ctype, rest
    m = _RE_HIST.match(t)
    if m:
        return "histogram", m.group("col").strip()
    return None


_ALL_AGG_WORD = (
    r"sum|sums|total|totals|average|averages|mean|means|avg|median|medians|maximum|maximums|max|highest|"
    r"largest|biggest|minimum|minimums|min|lowest|smallest|std(?:\.? ?dev(?:iation)?)?|count|counts|number\s+of"
)
_RE_ALL_TARGET = re.compile(
    r"^(?:(?:what(?:'s|s| is| are)\s+)?(?:the\s+)?)?(?P<agg>" + _ALL_AGG_WORD + r")\s+(?:of\s+)?"
    r"(?:(?P<scope>all|every|each|the)\s+)?(?:(?:numeric(?:al)?|number)\s+)?"
    r"(?P<what>columns?|cols?|fields?|variables?|rows?|records?|entries?|numbers?|values?|data|everything|raws?)(?:\s+data)?"
    r"(?:\s+(?:in|of|from)\s+(?:the\s+|my\s+|this\s+)?(?:data|table|file|sheet|dataset))?$",
    re.I,
)
_RE_ALL_TARGET2 = re.compile(
    r"^(?:(?:what(?:'s| is| are)\s+)?(?:the\s+)?)?(?P<what>column|row)\s+"
    r"(?P<agg>sums?|totals?|averages?|means?|medians?|maximums?|max|minimums?|min|counts?|std(?:\.? ?dev(?:iation)?)?)"
    r"(?:\s+(?:of|for)\s+(?:(?:all|every|each|the)\s+)?(?:numeric(?:al)?\s+)?(?:columns?|rows?|data))?$",
    re.I,
)


def _normalize_all_agg(word: str) -> str:
    w = re.sub(r"\s+", " ", word.strip().casefold())
    if w in {"sum", "sums", "total", "totals"}:
        return "sum"
    if w in {"average", "averages", "mean", "means", "avg"}:
        return "mean"
    if w in {"median", "medians"}:
        return "median"
    if w in {"maximum", "maximums", "max", "highest", "largest", "biggest"}:
        return "max"
    if w in {"minimum", "minimums", "min", "lowest", "smallest"}:
        return "min"
    if w.startswith("std"):
        return "std"
    if w.startswith("count") or w.startswith("number"):
        return "count"
    return _agg_from_word(w)


def _parse_all_agg_step(t: str, df: pd.DataFrame, raw: str) -> Step | None:
    """'sum of all columns', 'sum of all rows' / 'sum of raw', 'total of everything', 'column totals'."""
    m = _RE_ALL_TARGET.match(t) or _RE_ALL_TARGET2.match(t)
    if not m:
        return None
    what = m.group("what").casefold()
    agg = _normalize_all_agg(m.group("agg"))
    mode = "columns" if what.startswith(("column", "col", "field", "variable")) else "rows"
    return Step("all_columns_agg" if mode == "columns" else "all_rows_agg", {"agg": agg}, raw=raw)


_SELL_WORD = re.compile(r"\bsell(?:s|ing|er|ers)?\b", re.I)
_SELL_SUPER = re.compile(r"\b(best|top|highest|most|worst|least|lowest)\b", re.I)
_SELL_GROUP_PRIORITY = (
    "product", "item", "sku", "goods", "model", "plan", "title", "brand", "category", "segment", "type", "name",
)
_SELL_MEASURE_PRIORITY = (
    "total", "amount", "sales", "revenue", "profit", "income", "turnover", "value", "gmv", "price",
    "units", "qty", "quantity", "score",
)


def _mention_tokens(name: str) -> list[str]:
    return [t for t in re.findall(r"[a-z0-9]+", str(name).casefold()) if len(t) >= 3]


def _mentions_column(name: str, low: str) -> bool:
    nm = str(name).casefold()
    if len(nm) >= 3 and re.search(rf"(?<!\w){re.escape(nm)}(?!\w)", low):
        return True
    toks = _mention_tokens(name)
    if not toks:
        return False
    return all(re.search(rf"(?<!\w){re.escape(t)}s?(?!\w)", low) for t in toks)


def _infer_group_column(df: pd.DataFrame) -> str | None:
    cols = [str(c) for c in df.columns]
    if not cols:
        return None
    text_cols = [c for c in cols if column_kind(df[c]) in ("text", "boolean")]
    for key in _SELL_GROUP_PRIORITY:
        for c in text_cols:
            if key in c.casefold():
                return c
    ranked: list[tuple[int, str]] = []
    for c in text_cols:
        try:
            nun = int(df[c].nunique(dropna=True))
        except Exception:
            continue
        if 2 <= nun <= 100:
            ranked.append((nun, c))
    if ranked:
        ranked.sort()
        return ranked[0][1]
    if text_cols:
        return text_cols[0]
    non_date = [c for c in cols if column_kind(df[c]) not in ("date", "datetime")]
    return non_date[0] if non_date else None


def _infer_measure_column(df: pd.DataFrame) -> str | None:
    nums = [str(c) for c in df.columns if column_kind(df[c]) == "number"]
    if not nums:
        return None
    for key in _SELL_MEASURE_PRIORITY:
        for c in nums:
            if key in c.casefold():
                return c
    best: tuple[float, str] | None = None
    for c in nums:
        try:
            mag = float(pd.to_numeric(df[c], errors="coerce").abs().sum(skipna=True))
        except Exception:
            mag = 0.0
        if best is None or mag > best[0]:
            best = (mag, c)
    return best[1] if best else nums[0]


def _parse_best_seller_step(t: str, df: pd.DataFrame, raw: str) -> Step | None:
    """'sum of best sell', 'best selling product', 'which customer buys/sells the most' -> top 1 group by total."""
    low = t.casefold()
    if not (_SELL_WORD.search(low) and _SELL_SUPER.search(low)):
        return None
    if df is None or len(df.columns) == 0:
        return None
    # if the whole measure phrase is literally a column name (e.g. 'sum of best seller'), let normal parsing do it
    mcol = re.match(r"^(?:sum|total|average|mean|count|max|min)\s+(?:of\s+)?(.+)$", t, re.I)
    if mcol:
        try:
            resolve_column(df, mcol.group(1))
            return None
        except AnalysisError:
            pass

    text_cols = [str(c) for c in df.columns if column_kind(df[c]) in ("text", "boolean")]
    mentioned_groups = [c for c in text_cols if _mentions_column(c, low)]
    mentioned_groups.sort(key=lambda c: len(c), reverse=True)
    group = mentioned_groups[0] if mentioned_groups else _infer_group_column(df)
    if group is None:
        return None

    measure: str | None = None
    by_match = re.search(r"\bby\s+(?:the\s+)?(.+?)(?:\s+(?:as|in|for|of)\b.*)?$", t, re.I)
    if by_match:
        try:
            cand = resolve_column(df, by_match.group(1).strip())
            if column_kind(df[cand]) == "number" and cand != group:
                measure = cand
        except AnalysisError:
            measure = None
    if measure is None:
        measure = _infer_measure_column(df)

    worst = bool(re.search(r"\b(worst|least|lowest)\b", low))
    sort_dir = "asc" if worst else "desc"
    top_label = "bottom" if worst else "top"
    gname, gseries, g_temporal = parse_group_term(df, group)
    args: dict[str, Any] = {
        "values": [measure] if measure else [], "agg": "sum" if measure else "count",
        "groups": [(gname, gseries, g_temporal)], "filter": None, "limit": 1,
        "sort_dir": sort_dir, "top_label": top_label,
    }
    return Step("aggregate", args, raw=raw)


def _math_operand(df: pd.DataFrame, text: str) -> tuple[str, Any]:
    """Resolve one side of a plain-English math command to ('col', column) or ('num', value)."""
    s = text.strip().strip('"').strip("'")
    for c in df.columns:
        if str(c).casefold() == s.casefold():
            return ("col", str(c))
    num = parse_number(s)
    if num is not None:
        return ("num", float(num))
    # Never fuzzy-match a whole sentence/question as a column: that is how "2024-03" in a
    # filter could otherwise be read as "Sales - 3".
    if re.search(r"[=<>]|\b(?:where|and|or|filter|sort|arrange|group|by|chart|show|how|many|rows?|columns?)\b", s, re.I):
        raise ColumnNotFound(f"I couldn't find a column matching '{s}'.")
    return ("col", resolve_column(df, s))


def _math_new_name(df: pd.DataFrame, base: str, explicit: str | None) -> str:
    if explicit and explicit.strip():
        return _strip_quotes(explicit.strip())
    base = (base.strip() or "Calculation")[:80]
    used = {str(c).casefold() for c in df.columns}
    if base.casefold() not in used:
        return base
    i = 2
    while f"{base} ({i})".casefold() in used:
        i += 1
    return f"{base} ({i})"


def _parse_math_command(t: str, df: pd.DataFrame, raw: str) -> Step | None:
    """'multiply Units by Price as Revenue', 'Sales minus Cost', 'Sales * 1.1' -> add_column step.

    Only plain calculations are accepted here; if the words do not resolve to real columns or
    numbers the function returns None so the normal parser can handle the text (or give its
    usual helpful error).
    """
    def label(spec: tuple[str, Any]) -> str:
        kind, v = spec
        if kind == "num":
            return str(int(v)) if float(v).is_integer() else f"{float(v):.10g}"
        return str(v)

    def make(left: tuple[str, Any], op: str, right: tuple[str, Any], name: str | None) -> Step:
        ltxt, rtxt = label(left), label(right)
        expr_text = f"{ltxt} {op} {rtxt}"
        col_name = _math_new_name(df, expr_text, name)
        return Step("add_column", {"name": col_name, "left": left, "op": op, "right": right, "expr_text": expr_text}, raw=raw)

    m = _RE_MATH_VERB.match(t)
    if m:
        verb = m.group("verb").casefold()
        link = m.group("link").casefold()
        try:
            first = _math_operand(df, m.group("first"))
            second = _math_operand(df, m.group("second"))
        except (AnalysisError, CommandError):
            return None
        op = {"multiply": "*", "times": "*", "add": "+", "plus": "+", "subtract": "-", "minus": "-", "deduct": "-", "divide": "/"}[verb]
        if verb in {"subtract", "minus", "deduct"} and link == "from":
            left, right = second, first              # subtract Cost from Sales -> Sales - Cost
        elif verb in {"add", "plus"} and link == "to":
            left, right = second, first              # add 10 to Sales -> Sales + 10
        else:
            left, right = first, second
        return make(left, op, right, m.group("name"))

    m = _RE_MATH_INFIX.match(t)
    if m:
        try:
            a = _math_operand(df, m.group("a"))
            b = _math_operand(df, m.group("b"))
        except (AnalysisError, CommandError):
            return None
        w = re.sub(r"\s+", " ", m.group("word").casefold())
        if w in {"plus", "added to"}:
            left, right, op = (b, a, "+") if w == "added to" else (a, b, "+")
        elif w == "minus":
            left, right, op = a, b, "-"
        elif w in {"times", "multiplied by"}:
            left, right, op = a, b, "*"
        elif w == "divided by":
            left, right, op = a, b, "/"
        else:  # subtracted from: A subtracted from B -> B - A
            left, right, op = b, a, "-"
        return make(left, op, right, m.group("name"))

    m = _RE_MATH_SYMBOL.match(t)
    if m:
        try:
            a = _math_operand(df, m.group("a"))
            b = _math_operand(df, m.group("b"))
        except (AnalysisError, CommandError):
            return None
        op = {"+": "+", "-": "-", "−": "-", "*": "*", "×": "*", "/": "/", "÷": "/"}[m.group("op")]
        return make(a, op, b, m.group("name"))
    return None


def parse_command(text: str, df: pd.DataFrame) -> Step:
    """Parse one command (no ';') into a Step."""
    raw = str(text)
    t = _prep_text(raw)
    if t.casefold() in _META_HELLO:
        return Step("greeting", {"kind": "hello"}, raw=raw)
    if t.casefold() in _META_THANKS:
        return Step("greeting", {"kind": "thanks"}, raw=raw)
    t = _strip_polite(t)
    if not t:
        raise ParseError("Please type a command. Type 'help' to see examples.")
    # A whole help line pasted back (e.g. "summary overview, column types and auto insights")
    # means the command at the start of that line - never a filter condition.
    alias = HELP_ALIASES.get(_norm_help(t))
    if alias is not None and alias.casefold() != t.casefold():
        t = alias
        raw = alias
    t = _fix_common_typos(t, df)
    low = t.casefold()
    rewritten = _rewrite_chart_request(t)
    if rewritten != t:
        t = rewritten
        low = t.casefold()

    # ---------------- meta commands -----------------------------------------
    if low in _META_HELP:
        return Step("help", {}, raw=raw)
    if low in _META_UNDO:
        return Step("undo", {}, raw=raw)
    if low in _META_COLUMNS:
        return Step("columns", {}, raw=raw)
    if _RE_SUMMARY.match(_strip_question(t)) or _RE_SUMMARY.match(t):
        return Step("summary", {}, raw=raw)
    counted = _parse_count_question(t, raw)
    if counted is not None:
        return counted
    if low in _META_PREVIEW:
        return Step("preview", {"n": 20, "which": "head"}, raw=raw)
    if _RE_CLEAR.match(t):
        return Step("clear", {}, raw=raw)
    m = _RE_HEAD_N.match(t)
    if m:
        return Step("preview", {"n": int(m.group("n")), "which": "head"}, raw=raw)
    m = _RE_TAIL_N.match(t)
    if m:
        return Step("preview", {"n": int(m.group("n")), "which": "tail"}, raw=raw)
    m = _RE_HEADTAIL.match(t)
    if m:
        return Step("preview", {"n": int(m.group("n")) if m.group("n") else 10, "which": m.group("w").casefold()}, raw=raw)
    m = _RE_SHOW_N.match(t)
    if m:
        return Step("preview", {"n": int(m.group("n")), "which": "head"}, raw=raw)
    m = _RE_SAVE.match(t)
    if m:
        return Step("save", {"path": _strip_quotes(m.group("path") or "") or None}, raw=raw)

    # ---------------- chart requests ----------------------------------------
    parsed_chart = _parse_chart_prefix(t)
    want_chart: str | None = None
    if parsed_chart is not None:
        ctype, rest = parsed_chart
        want_chart = ctype or "auto"
        rest_low = rest.casefold().strip()
        if rest_low in {"", "it", "that", "this", "them", "the result", "result", "above", "the above", "previous", "the previous", "previous result"}:
            return Step("chart_last", {"chart": want_chart}, raw=raw)
        if ctype == "histogram":
            return Step("histogram", {"col": resolve_column(df, rest), "bins": 10}, raw=raw, chart="column")
        if ctype == "scatter":
            msc = re.match(r"^(?P<y>.+?)\s+(?:vs\.?|versus|against)\s+(?P<x>.+)$", rest, re.I)
            if not msc:
                raise ParseError("Scatter syntax: 'scatter <y column> vs <x column>', e.g. 'scatter Sales vs Profit'.")
            return Step("scatter", {"y": resolve_column(df, msc.group("y")), "x": resolve_column(df, msc.group("x"))}, raw=raw, chart="scatter")
        t = rest
        low = t.casefold()
        if not t:
            raise ParseError("What should I chart? Try 'chart total sales by region'.")

    step = _parse_core(t, df, raw)
    if want_chart is not None:
        if step.action in {"aggregate", "scalar", "growth", "running_total", "share", "forecast", "pivot"}:
            step.chart = want_chart
        elif step.action == "histogram":
            step.chart = step.chart or "column"
        else:
            raise ParseError("Charts work on totals/averages, e.g. 'chart total sales by region'.")
    return step


def _parse_core(t: str, df: pd.DataFrame, raw: str) -> Step:
    # ---------------- column structure changes ------------------------------
    m = _RE_DROP_COLS.match(t)
    if m:
        phrase = m.group("a") or m.group("b")
        cols = _resolve_column_list(df, phrase)
        return Step("drop_cols", {"columns": cols}, raw=raw)
    m = _RE_KEEP_COLS.match(t) or _RE_KEEP_ONLY.match(t)
    if m:
        phrase = m.groupdict().get("a") or m.groupdict().get("b")
        cols = _resolve_column_list(df, phrase)
        return Step("keep_cols", {"columns": cols}, raw=raw)
    m = _RE_DROPNA.match(t) or _RE_DROPNA2.match(t)
    if m:
        cols_phrase = m.group("cols")
        cols = _resolve_column_list(df, cols_phrase) if cols_phrase else None
        return Step("dropna", {"columns": cols}, raw=raw)
    # ---------------- fuzzy value matching & near-duplicate rows ----------------
    m = _RE_FUZZY_VALUES.match(t)
    if m:
        gd = m.groupdict()
        apply_merge = (gd.get("verb") or "find").casefold() in {"merge", "fix", "apply", "autocorrect", "auto-correct", "auto correct"}
        cols_phrase = gd.get("cols")
        cols = _resolve_column_list(df, cols_phrase) if cols_phrase and cols_phrase.strip() else None
        th = _parse_threshold(gd.get("th"), fz.DEFAULT_VALUE_THRESHOLD)
        return Step("fuzzy_values", {"columns": cols, "threshold": th, "apply": apply_merge}, raw=raw)
    m = _RE_NEAR_DUP.match(t)
    if m:
        gd = m.groupdict()
        verb = (gd.get("verb") or "find").casefold()
        remove_rows = verb in {"remove", "drop", "delete", "merge", "fix"}
        th = _parse_threshold(gd.get("th"), fz.DEFAULT_ROW_THRESHOLD)
        return Step("near_dups", {"threshold": th, "remove": remove_rows}, raw=raw)

    m = _RE_DEDUPE.match(t)
    if m:
        cols_phrase = m.group("cols")
        cols = _resolve_column_list(df, cols_phrase) if cols_phrase else None
        return Step("dedupe", {"columns": cols}, raw=raw)
    m = _RE_RENAME.match(t)
    if m:
        old = resolve_column(df, m.group("old"))
        new = _strip_quotes(m.group("new").strip())
        if not new:
            raise ParseError("The new column name is empty.")
        return Step("rename", {"old": old, "new": new}, raw=raw)

    # ---------------- missing values ----------------------------------------
    m = _RE_FILL_WITH.match(t)
    if m:
        cols_phrase = m.group("cols")
        cols = _resolve_column_list(df, cols_phrase) if cols_phrase and cols_phrase.strip() else None
        return Step("fill", {"columns": cols, "how": _normalize_fill_how(m.group("how"))}, raw=raw)
    m = _RE_FILL_PLAIN.match(t)
    if m:
        cols_phrase = m.group("cols")
        cols = _resolve_column_list(df, cols_phrase) if cols_phrase and cols_phrase.strip() else None
        return Step("fill", {"columns": cols, "how": "auto"}, raw=raw)

    # ---------------- replace ------------------------------------------------
    m = _RE_REPLACE.match(t)
    if m:
        old = _strip_quotes(m.group("old").strip())
        new = _strip_quotes(m.group("new").strip())
        col_phrase = m.group("col")
        cols = _resolve_column_list(df, col_phrase) if col_phrase and col_phrase.strip() else None
        if old.casefold() in {"missing", "empty", "blank", "null", "na", "n/a", "nan"}:
            return Step("fill", {"columns": cols, "how": "auto" if new.casefold() in {"auto", "default"} else new}, raw=raw)
        if new.casefold() in {"nothing", "empty", "blank", "remove"}:
            new = ""
        return Step("replace", {"old": old, "new": new, "columns": cols}, raw=raw)

    # ---------------- split / merge / add / convert ---------------------------
    # ---------------- join / lookup another file or sheet ----------------------
    m = _RE_LOOKUP.match(t) or _RE_JOIN.match(t)
    if m:
        gd = m.groupdict()
        src = _strip_quotes(gd["src"].strip())
        sheet_name = _strip_quotes(gd["sheet"].strip()) if gd.get("sheet") else None
        keys = _resolve_column_list(df, gd["key"])
        # lookup columns come from the OTHER table, so resolve them only at execution time
        cols = _split_and_list(_strip_quotes(gd["cols"].strip())) if gd.get("cols") else None
        how = (gd.get("how") or "left").casefold()
        if how == "full":
            how = "outer"
        return Step("join", {"source": src, "sheet": sheet_name, "keys": keys, "columns": cols, "how": how}, raw=raw)

    m = _RE_SPLIT.match(t)
    if m:
        col = resolve_column(df, m.group("col"))
        delim = _parse_delim(m.group("delim"))
        names_phrase = m.group("names").strip()
        if "," in names_phrase:
            names = [n.strip() for n in names_phrase.split(",") if n.strip()]
        else:
            names = [n.strip() for n in re.split(r"\s+and\s+", names_phrase, flags=re.I) if n.strip()]
        names = [_strip_quotes(n) for n in names]
        if len(names) < 2:
            raise ParseError("Name at least two new columns, e.g. 'split \"Full Name\" by space into First, Last'.")
        return Step("split", {"col": col, "delim": delim, "names": names}, raw=raw)
    m = _RE_MERGE.match(t)
    if m:
        sources = _resolve_column_list(df, m.group("src"))
        if len(sources) < 2:
            raise ParseError("Merging needs at least two columns, e.g. 'merge First and Last into Full Name'.")
        new = _strip_quotes(m.group("new").strip())
        if not new:
            raise ParseError("Give the new column a name.")
        return Step("merge", {"sources": sources, "new": new, "sep": _parse_sep(m.group("sep"))}, raw=raw)
    m = _RE_ADD_COL.match(t)
    if m:
        name = _strip_quotes(m.group("name").strip())
        if not name:
            raise ParseError("Give the new column a name.")
        return _parse_add_expression(df, name, m.group("expr").strip(), raw)
    m = _RE_CONVERT.match(t)
    if m:
        col = resolve_column(df, m.group("col"))
        kind = m.group("kind").casefold()
        kind = {"numeric": "number", "string": "text", "yes/no": "boolean"}.get(kind, kind)
        return Step("convert", {"col": col, "to": kind}, raw=raw)
    math_step = _parse_math_command(t, df, raw)
    if math_step is not None:
        return math_step

    # ---------------- round / rank the working table ---------------------------
    m = _RE_ROUND.match(t)
    if m:
        col = resolve_column(df, m.group("col"))
        return Step("round", {"col": col, "decimals": int(m.group("n")) if m.group("n") is not None else 0}, raw=raw)
    m = _RE_RANK.match(t)
    if m:
        col = resolve_column(df, m.group("col"))
        d = (m.group("dir") or "desc").casefold()
        return Step("rank", {"col": col, "dir": "asc" if d.startswith("asc") else "desc"}, raw=raw)

    # ---------------- pivot ---------------------------------------------------
    m = _RE_PIVOT.match(t)
    if m:
        agg_word = m.group("agg")
        agg = _agg_from_word(agg_word) if agg_word else "sum"
        value = resolve_column(df, m.group("val"))
        rows_term = parse_group_term(df, m.group("rows").strip())
        cols_term = parse_group_term(df, m.group("cols").strip())
        if rows_term[0] == cols_term[0]:
            raise ParseError("Pivot needs two different grouping terms (rows and columns).")
        return Step("pivot", {"value": value, "agg": agg, "row": rows_term, "col": cols_term}, raw=raw)

    # ---------------- sort / top rows -----------------------------------------
    sort_step = _parse_sort_step(t, df, raw)
    if sort_step is not None:
        return sort_step
    m = _RE_TOP_ROWS.match(t)
    if m:
        col = resolve_column(df, m.group("col"))
        w = m.group("w").casefold()
        direction = "asc" if w in {"bottom", "last", "lowest"} else "desc"
        if m.group("dir"):
            direction = "asc" if m.group("dir").casefold().startswith("asc") else "desc"
        return Step("top_rows", {"n": int(m.group("n")), "col": col, "dir": direction}, raw=raw)

    # ---------------- filter (mutates the working table) ----------------------
    m = _RE_FILTER.match(t)
    if m and not re.match(r"^only\s+columns?\b", t, re.I):
        cond = m.group("cond").strip()
        return Step("filter", {"condition": cond}, raw=raw)

    # ---------------- aggregation / questions ---------------------------------
    all_step = _parse_all_agg_step(t, df, raw)
    if all_step is not None:
        return all_step
    best_step = _parse_best_seller_step(t, df, raw)
    if best_step is not None:
        return best_step
    if _RE_COUNT_ROWS.match(t):
        return Step("aggregate", {"values": [], "agg": "count", "groups": [], "filter": None, "limit": None, "sort_dir": None, "top_label": None}, raw=raw)

    q = _strip_question(t)
    filter_text: str | None = None
    mw = _RE_WHERE_SPLIT.search(q)
    if mw:
        filter_text = mw.group("cond").strip()
        q = q[: mw.start()].strip()

    # ---------------- time intelligence & statistics ---------------------------
    mc = _RE_CORRELATION.match(q)
    if mc:
        x = resolve_column(df, mc.group("a"))
        y = resolve_column(df, mc.group("b"))
        return Step("correlation", {"x": x, "y": y, "filter": filter_text}, raw=raw)

    mg = _RE_GROWTH_LEAD.match(q) or _RE_GROWTH_TRAIL.match(q) or _RE_GROWTH_FREQ.match(q)
    if mg:
        gd = mg.groupdict()
        value, agg = _parse_measure(df, gd["val"])
        if gd.get("freq"):
            freq_map = {"monthly": "month", "yearly": "year", "quarterly": "quarter", "weekly": "week", "daily": "day"}
            part_from_freq = freq_map[gd["freq"].casefold()]
            datecol = gd.get("datecol")
            grp_phrase = f"{datecol.strip()} {part_from_freq}" if datecol and datecol.strip() else part_from_freq
            gname, gseries, _, gpart = _resolve_period_group(df, grp_phrase)
        else:
            gname, gseries, _, gpart = _resolve_period_group(df, gd["grp"])
        mw_mode = (gd.get("mode") or "").casefold()
        mode = "yoy" if mw_mode.startswith(("yoy", "year")) else "pop"
        return Step("growth", {"values": [value], "agg": agg, "groups": [(gname, gseries, True)], "part": gpart,
                               "mode": mode, "filter": filter_text}, raw=raw)

    mr = _RE_RUNNING_TOTAL.match(q)
    if mr:
        value, agg = _parse_measure(df, mr.group("val"))
        gname, gseries, _, gpart = _resolve_period_group(df, mr.group("grp"))
        return Step("running_total", {"values": [value], "agg": agg, "groups": [(gname, gseries, True)], "part": gpart,
                                      "filter": filter_text}, raw=raw)

    ms = _RE_SHARE_STANDALONE.match(q)
    if ms:
        value, agg = _parse_measure(df, ms.group("val"))
        groups = _resolve_group_terms(df, ms.group("grp"))
        return Step("share", {"values": [value], "agg": agg, "groups": groups, "filter": filter_text}, raw=raw)

    mf = _RE_FORECAST.match(q)
    if mf:
        value, agg = _parse_measure(df, mf.group("val"))
        unit = (mf.group("unit") or "").casefold().rstrip("s")
        unit_part = {"month": "month", "quarter": "quarter", "week": "week", "year": "year", "day": "day", "period": None}.get(unit)
        if mf.group("grp"):
            gname, gseries, _, gpart = _resolve_period_group(df, mf.group("grp"))
            if unit_part and unit_part != gpart:
                raise ParseError(
                    f"The grouping '{gpart}' and the horizon unit '{mf.group('unit')}' don't match. "
                    f"Try 'forecast ... by {gpart} for next N {gpart}s'."
                )
        else:
            gname, gseries, _, gpart = _resolve_period_group(df, unit_part or "month")
        horizon = int(mf.group("n")) if mf.group("n") else 3
        return Step("forecast", {"values": [value], "agg": agg, "groups": [(gname, gseries, True)], "part": gpart,
                                 "horizon": horizon, "filter": filter_text}, raw=raw)

    # "which region has the highest total amount?" -> groups ranked by the value, top row
    mw_ = _RE_WHICH.match(q)
    if mw_:
        val_phrase = mw_.group("val").strip()
        sup = mw_.group("sup").casefold()
        ascending = sup in {"lowest", "smallest", "least", "minimum", "min"}
        direction = "asc" if ascending else "desc"
        group_phrase = _group_phrase_clean(mw_.group("group"))
        agg_word: str | None = None
        try:
            _resolve_value_cols(df, val_phrase)
        except AmbiguousColumn:
            raise
        except ColumnNotFound:
            mv_ = RE_AGG_VALS.match(val_phrase)
            if mv_:
                agg_word = mv_.group("agg")
                val_phrase = mv_.group("vals")
            elif sup in {"most", "least"}:
                # "which region has the most orders" -> row count per group
                return _make_agg_step(df, None, "count", group_phrase, filter_text, limit=1, sort_dir=direction)
            else:
                _resolve_value_cols(df, val_phrase)  # raises the helpful error
        return _make_agg_step(df, val_phrase, agg_word, group_phrase, filter_text, limit=1, sort_dir=direction)

    # top / bottom N <group> by <value>
    mt = _RE_TOP_GROUP.match(q)
    if mt:
        w = mt.group("w").casefold()
        direction = "asc" if w in {"bottom", "worst", "lowest"} else "desc"
        top_label = "top" if direction == "desc" else "bottom"
        val_phrase = mt.group("val").strip()
        agg_word = None
        mv = RE_AGG_VALS.match(val_phrase)
        if mv:
            # "top 5 products by average price" -> agg=mean, value=price
            try:
                _resolve_value_cols(df, val_phrase)
            except AmbiguousColumn:
                raise
            except ColumnNotFound:
                agg_word = mv.group("agg")
                val_phrase = mv.group("vals")
        return _make_agg_step(
            df, val_phrase, agg_word, _group_phrase_clean(mt.group("group")), filter_text,
            limit=int(mt.group("n")), sort_dir=direction, top_label=top_label,
        )

    m = RE_AGG_VALS_GROUPS.match(q)
    if m:
        return _make_agg_step(df, m.group("vals"), m.group("agg"), _group_phrase_clean(m.group("groups")), filter_text)
    m = RE_AGG_GROUPS.match(q)
    if m:
        return _make_agg_step(df, None, m.group("agg"), _group_phrase_clean(m.group("groups")), filter_text)
    m = RE_VALS_GROUPS.match(q)
    if m:
        return _make_agg_step(df, m.group("vals"), None, _group_phrase_clean(m.group("groups")), filter_text)
    m = RE_AGG_VALS.match(q)
    if m:
        vals = m.group("vals").strip()
        if m.group("agg").casefold() == "count" and vals.casefold() in {"rows", "records", "entries", "items", "all", "everything", "the rows"}:
            vals = ""
        return _make_agg_step(df, vals or None, m.group("agg"), None, filter_text)

    # a bare condition such as "region = Dhaka" - only when the left side really is a column,
    # otherwise ordinary sentences would be misread as filters and fail with a column error
    mc = _COND_RE.match(t)
    if mc and filter_text is None:
        try:
            resolve_column(df, mc.group("col").strip())
        except (ColumnNotFound, AmbiguousColumn):
            pass
        else:
            return Step("filter", {"condition": t}, raw=raw)

    raise ParseError(
        f"I didn't understand '{raw.strip()}'. Type 'help' to see what I can do, "
        "for example: 'total sales by region', 'remove duplicates' or 'chart sales by month'."
    )


# ---------------------------------------------------------------------------
# Session: holds data + executes steps
# ---------------------------------------------------------------------------

def _chart_kind(requested: str | None, *, temporal: bool = False, nrows: int = 0) -> str:
    req = (requested or "auto").casefold()
    if req == "bar":
        return "column"
    if req == "donut":
        return "doughnut"
    if req == "auto":
        if temporal:
            return "line"
        return "pie" if 0 < nrows <= 6 else "column"
    return req


def _is_na(v: Any) -> bool:
    if v is None or v is pd.NA or v is pd.NaT:
        return True
    try:
        return bool(pd.isna(v))
    except Exception:
        return False


def describe_dataframe(df: pd.DataFrame) -> tuple[pd.DataFrame, list[str]]:
    """Build a profile table + insight lines for the current working data."""
    profiles = [profile_column(df[c], str(c)) for c in df.columns]
    insights = _build_insights(df, profiles, None)  # type: ignore[arg-type]
    rows = []
    for p in profiles:
        rows.append({
            "Column": p.name,
            "Type": p.type_label,
            "Non-empty": p.count,
            "Missing": p.missing,
            "Unique": p.unique,
            "Summary": p.detail(),
        })
    return pd.DataFrame(rows), insights


class DataSession:
    """Cleaned data + working table + command history for one file."""

    MAX_PREVIEW_SHEET_ROWS = 5000

    def __init__(self, path: str | Path, *, sheet: str | None = None, fill_missing: str = "keep",
                 output_dir: str | Path | None = None, relative_base: str | Path | None = None,
                 force_big: bool = False):
        from .ingest import CSV_EXTS

        self.path = Path(path).expanduser().resolve()
        self.output_dir = Path(output_dir).expanduser().resolve() if output_dir else self.path.parent
        self.relative_base = Path(relative_base).expanduser().resolve() if relative_base else Path.cwd()
        self.modified = False
        self.results: list[CommandResult] = []
        self._undo: list[tuple[Any, int, bool, str]] = []
        self.saved_paths: list[Path] = []
        self.big = False
        self.engine = None
        self.big_cleaned_csv: Path | None = None
        self.big_data_csv: Path | None = None

        is_big = False
        if self.path.suffix.lower() in CSV_EXTS and not sheet:
            try:
                from .bigdata import big_threshold_bytes
                is_big = self.path.stat().st_size > big_threshold_bytes()
            except OSError:
                is_big = False
        if force_big or is_big:
            from .bigdata import BigEngine, clean_big_csv

            res = clean_big_csv(self.path, self.output_dir)
            self.big = True
            self.sheets: list[CleanedSheet] = [res.sheet]
            self.active: CleanedSheet = res.sheet
            self.active_name = self.active.name
            self.big_cleaned_csv = res.cleaned_csv
            self.engine = BigEngine(res.con, res.sheet.df.head(2000).copy())
            self.df: pd.DataFrame = self.engine.schema.copy()
        else:
            self.sheets = clean_file(self.path, sheet=sheet, fill_missing=fill_missing)
            self.active = pick_active_sheet(self.sheets)
            self.active_name = self.active.name
            self.df = self.active.df.copy()
        self.sheet_names = [s.name for s in self.sheets]

    # ------------------------------------------------------------------ info
    @property
    def report_path(self) -> Path:
        return self.output_dir / f"{self.path.stem}_report.xlsx"

    def default_output(self, suffix: str = "_report.xlsx") -> Path:
        return self.output_dir / f"{self.path.stem}{suffix}"

    # --------------------------------------------------------------- execute
    def execute(self, text: str, *, record: bool = True) -> list[CommandResult]:
        """Run one or more ';'-separated commands. Raises CommandError on failure."""
        steps = split_steps(text)
        if not steps:
            raise CommandError("Please type a command. Type 'help' to see examples.")
        out: list[CommandResult] = []
        for part in steps:
            try:
                step = parse_command(part, self.df)
            except (AnalysisError, ParseError) as exc:
                raise ParseError(str(exc)) from exc
            try:
                res = self._run_big(step) if self.big else self._run(step)
            except CommandError:
                raise
            except (AnalysisError, CleanError) as exc:
                raise CommandError(f"{exc}") from exc
            except Exception as exc:  # defensive: never crash the UI on a weird command
                raise CommandError(f"Something went wrong while running '{part}': {exc}") from exc
            if res is None:
                continue
            res.command = part
            out.append(res)
            if record:
                self.results.append(res)
        return out

    def _snapshot(self, label: str) -> None:
        self._undo.append((self.df.copy(deep=True), len(self.results), self.modified, label))
        if len(self._undo) > 12:
            self._undo.pop(0)

    def _set_df(self, new_df: pd.DataFrame) -> None:
        self.df = new_df.reset_index(drop=True)
        self.modified = True

    def _run(self, step: Step) -> CommandResult | None:
        action = step.action
        if action == "aggregate":
            return self._exec_aggregate(step)
        if action == "scalar":
            return self._exec_scalar(step)
        if action == "chart_last":
            return self._exec_chart_last(step)
        if action == "preview":
            n = max(1, min(int(step.args.get("n", 20)), self.MAX_PREVIEW_SHEET_ROWS))
            which = step.args.get("which", "head")
            table = self.df.head(n) if which == "head" else self.df.tail(n)
            title = f"First {n} rows" if which == "head" else f"Last {n} rows"
            return CommandResult(title=title, kind="table", df=table.reset_index(drop=True),
                                 message=f"Showing {len(table):,} of {len(self.df):,} rows")
        if action == "top_rows":
            a = step.args
            col = a["col"]
            table = sort_values(self.df, [(col, a["dir"])]).head(a["n"])
            title = f"Top {a['n']} rows by {col}" if a["dir"] == "desc" else f"Bottom {a['n']} rows by {col}"
            return CommandResult(title=title, kind="table", df=table.reset_index(drop=True),
                                 message=f"Sorted all {len(self.df):,} rows by {col} ({'highest' if a['dir'] == 'desc' else 'lowest'} first)")
        if action == "histogram":
            col = step.args["col"]
            if column_kind(self.df[col]) != "number":
                raise CommandError(f"Column '{col}' is not numeric - a histogram needs a numeric column.")
            table = histogram(self.df, col, bins=step.args.get("bins", 10))
            title = f"Distribution of {col}"
            chart = make_chart(table, "column", title=title, x="Range", series=["Count"])
            return CommandResult(title=title, kind="chart", df=table, chart=chart,
                                 message=f"Histogram of '{col}' ({len(table)} bins)")
        if action == "scatter":
            a = step.args
            x, y = a["x"], a["y"]
            for c in (x, y):
                if column_kind(self.df[c]) != "number":
                    raise CommandError(f"Column '{c}' is not numeric - a scatter chart needs two numeric columns.")
            table = self.df[[x, y]].dropna().head(20000).reset_index(drop=True)
            if table.empty:
                raise CommandError("No rows with both values - nothing to plot.")
            title = f"{y} vs {x}"
            chart = make_chart(table, "scatter", title=title, x=x, series=[y])
            return CommandResult(title=title, kind="chart", df=table, chart=chart,
                                 message=f"Scatter plot of {y} against {x} ({len(table):,} rows)")
        if action == "filter":
            return self._exec_filter(step)
        if action == "sort":
            return self._exec_sort(step)
        if action == "dedupe":
            return self._exec_dedupe(step)
        if action == "drop_cols":
            return self._exec_drop_cols(step)
        if action == "keep_cols":
            return self._exec_keep_cols(step)
        if action == "rename":
            return self._exec_rename(step)
        if action == "fill":
            return self._exec_fill(step)
        if action == "dropna":
            return self._exec_dropna(step)
        if action == "replace":
            return self._exec_replace(step)
        if action == "split":
            return self._exec_split(step)
        if action == "merge":
            return self._exec_merge(step)
        if action == "add_column":
            return self._exec_add_column(step)
        if action == "convert":
            return self._exec_convert(step)
        if action == "join":
            return self._exec_join(step)
        if action == "add_if":
            return self._exec_add_if(step)
        if action == "add_date_diff":
            return self._exec_add_date_diff(step)
        if action == "add_share":
            return self._exec_add_share(step)
        if action == "add_running":
            return self._exec_add_running(step)
        if action == "add_round":
            return self._exec_add_round(step)
        if action == "add_rank":
            return self._exec_add_rank(step)
        if action == "round":
            return self._exec_round(step)
        if action == "rank":
            return self._exec_rank(step)
        if action == "growth":
            return self._exec_growth(step)
        if action == "running_total":
            return self._exec_running_total(step)
        if action == "share":
            return self._exec_share(step)
        if action == "correlation":
            return self._exec_correlation(step)
        if action == "forecast":
            return self._exec_forecast(step)
        if action == "fuzzy_values":
            return self._exec_fuzzy_values(step)
        if action == "near_dups":
            return self._exec_near_dups(step)
        if action == "pivot":
            return self._exec_pivot(step)
        if action == "all_columns_agg":
            return self._exec_all_columns_agg(step)
        if action == "all_rows_agg":
            return self._exec_all_rows_agg(step)
        if action == "summary":
            table, insights = describe_dataframe(self.df)
            msg = "\n".join(insights) if insights else "No columns to summarise."
            return CommandResult(title="Data summary", kind="summary", df=table, message=msg)
        if action == "greeting":
            if step.args.get("kind") == "thanks":
                msg = "You're welcome! Upload another file or type 'help' whenever you need me."
            else:
                msg = ("Hi! Upload an Excel/CSV file in the sidebar (or click 'Load demo file'), then tell me what you want "
                       "- or open the '🧭 Point & click' panel and choose from the dropdowns.")
            return CommandResult(title="Hello", kind="text", message=msg)
        if action == "columns":
            lines = [f"{i + 1}. {c}  ({_kind_label(self.df[c])})" for i, c in enumerate(self.df.columns)]
            return CommandResult(title="Columns", kind="text",
                                 message=f"{len(self.df.columns)} columns, {len(self.df):,} rows:\n" + "\n".join(lines))
        if action == "count_columns":
            n_cols = len(self.df.columns)
            n_rows = self.engine.count() if self.big and self.engine is not None else len(self.df)
            msg = f"There are {n_cols} columns and {n_rows:,} rows. Type 'show columns' to list them."
            return CommandResult(title="Column count", kind="scalar", value=float(n_cols), message=msg,
                                 df=pd.DataFrame({"Metric": ["Column count"], "Value": [n_cols]}))
        if action == "undo":
            return self._exec_undo()
        if action == "clear":
            self.results.clear()
            return CommandResult(title="Results cleared", kind="text", message="Previous answers were removed from the report list.")
        if action == "help":
            return CommandResult(title="Help", kind="text", message=COMMAND_HELP)
        if action == "save":
            return self._exec_save(step)
        raise CommandError(f"Unknown action '{action}'.")

    # ---------------------------------------------------------- chart helpers
    def _with_chart(self, table: pd.DataFrame, title: str, chart_req: str | None, *,
                    temporal: bool = False, group_name: str | None = None,
                    series: list[str] | None = None) -> tuple[pd.DataFrame, dict[str, Any]]:
        """Attach a chart to a result table.

        Auto mode prevents misleading charts: several numeric series are never squeezed
        into an automatic pie chart, and stacked "other" columns are never plotted by accident.
        """
        if table is None or len(table) == 0:
            raise CommandError("There is nothing to chart - the result is empty.")
        xcol = group_name if group_name and group_name in table.columns else str(table.columns[0])
        numeric_cols = [c for c in table.columns if c != xcol and pd.api.types.is_numeric_dtype(table[c])]
        ser = [c for c in (series or numeric_cols) if c in table.columns]
        if not ser:
            raise CommandError("To make a chart I need a numeric column to plot next to a category column.")
        ctype = _chart_kind(chart_req, temporal=temporal, nrows=len(table))
        req = (chart_req or "auto").casefold()
        if ctype in {"pie", "doughnut"}:
            if len(ser) > 1:
                if req == "auto":
                    ctype = "column"
                else:
                    raise CommandError("Pie charts show one numeric series at a time - use a bar, column or line chart for several series.")
            else:
                table = pie_reduce(table, xcol, ser[0])
        elif req == "auto" and not temporal and len(ser) > 1:
            ctype = "column"
        chart = make_chart(table, ctype, title=title, x=xcol, series=ser)
        return table, chart

    # ---------------------------------------------------------------- execs
    def _exec_aggregate(self, step: Step) -> CommandResult:
        a = step.args
        view = self.df
        filter_desc = None
        if a.get("filter"):
            view, descs, _ = apply_filter(self.df, a["filter"])
            filter_desc = " and ".join(descs)
        values, agg, groups = a["values"], a["agg"], a["groups"]
        if not groups:
            # a single overall number (or a few metrics) rather than a grouped table
            table = scalar_table(view, values, agg)
            suffix = f" [where {filter_desc}]" if filter_desc else ""
            if len(table) == 1:
                val = table["Value"].iloc[0]
                metric = str(table["Metric"].iloc[0])
                shown = "no values" if _is_na(val) else fmt_num(val)
                msg = f"{metric}: {shown}" + (f"  (where {filter_desc})" if filter_desc else "")
                if step.chart:
                    raise CommandError("A single number can't be charted - add 'by <column>' to compare groups, e.g. 'chart total sales by region'.")
                return CommandResult(title=metric, kind="scalar", value=None if _is_na(val) else float(val), message=msg, df=table)
            title = "Key metrics" + suffix
            chart = None
            if step.chart:
                table, chart = self._with_chart(table, title, step.chart)
            msg = f"Computed {len(table)} metrics" + (f", filtered by: {filter_desc}" if filter_desc else "")
            return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart, message=msg)
        groups_view = an.materialize_groups(view, groups)
        table = aggregate(view, values, agg, groups_view, limit=a.get("limit"), sort_dir=a.get("sort_dir"))
        gnames = [g[0] for g in groups]
        title = _agg_title(agg, values, gnames, limit=a.get("limit"), sort_dir=a.get("sort_dir"), top_label=a.get("top_label"))
        if filter_desc:
            title += f" [where {filter_desc}]"
        if table.empty:
            raise CommandError(
                "No rows match - the result is empty." + (f" (filter: {filter_desc})" if filter_desc else "")
            )
        msg = f"{len(table):,} row(s) from {len(view):,} data row(s)"
        if filter_desc:
            msg += f", filtered by: {filter_desc}"
        temporal = any(is_t for *_, is_t in groups)
        chart = None
        chart_hint = None
        if step.chart:
            if len(gnames) >= 2:
                # multi-column group-by: pivot for the chart (Region x Product -> grouped bars)
                try:
                    wide, ser, vcol = an.multi_group_chart_table(table, gnames)
                except AnalysisError as exc:
                    raise CommandError(str(exc)) from exc
                msg += f"; chart shows '{vcol}' by {gnames[0]} with one series per {' + '.join(gnames[1:])}"
                table, chart = self._with_chart(wide, title, step.chart, temporal=temporal, group_name=gnames[0], series=ser)
            else:
                table, chart = self._with_chart(table, title, step.chart, temporal=temporal, group_name=gnames[0] if gnames else None)
        elif len(gnames) >= 2:
            chart_hint = {"type": "multi_group", "groups": list(gnames), "temporal": temporal}
        return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart, message=msg,
                             chart_hint=chart_hint)

    def _exec_all_columns_agg(self, step: Step) -> CommandResult:
        """Sum / average / ... of every column (numeric columns; count also covers text columns)."""
        agg = step.args.get("agg", "sum")
        label = AGG_LABEL.get(agg, agg.title())
        if agg == "count":
            cols = [str(c) for c in self.df.columns]
        else:
            cols = [str(c) for c in self.df.columns if column_kind(self.df[c]) == "number"]
        if not cols:
            return CommandResult(title=f"All columns: {label}", kind="text",
                                 message="This table has no numeric columns to calculate.")
        vals: list[Any] = []
        for c in cols:
            if agg == "count":
                vals.append(int(self.df[c].notna().sum()))
                continue
            s = pd.to_numeric(self.df[c], errors="coerce")
            if agg == "sum":
                vals.append(float(s.sum(skipna=True)))
            elif agg == "mean":
                vals.append(float(s.mean()))
            elif agg == "median":
                vals.append(float(s.median()))
            elif agg == "max":
                vals.append(float(s.max()))
            elif agg == "min":
                vals.append(float(s.min()))
            elif agg == "std":
                vals.append(float(s.std()))
            else:
                vals.append(None)
        table = pd.DataFrame({"Column": cols, label: vals})
        title = f"Each column: {label}"
        if agg == "sum":
            grand = float(np.nansum(pd.to_numeric(table[label], errors="coerce").to_numpy(dtype=float)))
            msg = f"Total of each numeric column ({len(cols)} columns). Grand total of all numeric values: {fmt_num(grand)}."
        else:
            msg = f"{label} of each {'column' if agg == 'count' else 'numeric column'} ({len(cols)} columns), across {len(self.df):,} rows."
        return CommandResult(title=title, kind="table", df=table, message=msg)

    def _exec_all_rows_agg(self, step: Step) -> CommandResult:
        """One overall number across all numeric values in all rows (grand total, overall average ...)."""
        agg = step.args.get("agg", "sum")
        if agg == "count":
            n = len(self.df)
            return CommandResult(title="Row count", kind="scalar", value=float(n), message=f"Row count: {n:,}",
                                 df=pd.DataFrame({"Metric": ["Row count"], "Value": [n]}))
        nums = [str(c) for c in self.df.columns if column_kind(self.df[c]) == "number"]
        if not nums:
            return CommandResult(title="All rows", kind="text", message="This table has no numeric columns to calculate.")
        arr = self.df[nums].apply(pd.to_numeric, errors="coerce").to_numpy(dtype=float)
        flat = pd.Series(arr.ravel()).dropna()
        if flat.empty:
            return CommandResult(title="All rows", kind="text", message="There are no numeric values to calculate.")
        if agg == "sum":
            val, title = float(flat.sum()), "Grand Total"
            msg = f"Total of all numeric values ({len(nums)} numeric columns, {len(self.df):,} rows)."
        elif agg == "mean":
            val, title = float(flat.mean()), "Overall Average"
            msg = f"Average of all numeric values ({len(nums)} numeric columns, {len(self.df):,} rows)."
        elif agg == "median":
            val, title = float(flat.median()), "Overall Median"
            msg = f"Median of all numeric values ({len(nums)} numeric columns, {len(self.df):,} rows)."
        elif agg == "max":
            val, title = float(flat.max()), "Overall Max"
            msg = f"Highest numeric value in the table."
        elif agg == "min":
            val, title = float(flat.min()), "Overall Min"
            msg = f"Lowest numeric value in the table."
        elif agg == "std":
            val, title = float(flat.std()), "Overall Std Dev"
            msg = f"Standard deviation of all numeric values ({len(nums)} numeric columns, {len(self.df):,} rows)."
        else:
            val, title = None, agg.title()
            msg = "Nothing to calculate."
        return CommandResult(title=title, kind="scalar", value=val, message=msg,
                             df=pd.DataFrame({"Metric": [title], "Value": [val]}))

    def _exec_scalar(self, step: Step) -> CommandResult:
        a = step.args
        view = self.df
        filter_desc = None
        if a.get("filter"):
            view, descs, _ = apply_filter(self.df, a["filter"])
            filter_desc = " and ".join(descs)
        values, agg = a["values"], a["agg"]
        table = scalar_table(view, values, agg)
        if step.chart:
            if len(table) < 2:
                raise CommandError("A single number can't be charted - add 'by <column>' to compare groups, e.g. 'chart total sales by region'.")
            title = "Key metrics" + (f" [where {filter_desc}]" if filter_desc else "")
            table, chart = self._with_chart(table, title, step.chart)
            return CommandResult(title=title, kind="chart", df=table, chart=chart, message="")
        if len(table) == 1:
            val = table["Value"].iloc[0]
            metric = str(table["Metric"].iloc[0])
            shown = "no values" if _is_na(val) else fmt_num(val)
            msg = f"{metric}: {shown}"
            if filter_desc:
                msg += f"  (where {filter_desc})"
            return CommandResult(title=metric, kind="scalar", value=None if _is_na(val) else float(val), message=msg, df=table)
        title = "Key metrics" + (f" [where {filter_desc}]" if filter_desc else "")
        msg = f"Computed {len(table)} metrics" + (f", filtered by: {filter_desc}" if filter_desc else "")
        return CommandResult(title=title, kind="table", df=table, message=msg)

    def _exec_chart_last(self, step: Step) -> CommandResult:
        prev = None
        for r in reversed(self.results):
            if r.kind in {"table", "chart", "scalar"} and r.df is not None and r.df.shape[1] >= 2 and r.df.shape[0] >= 1:
                prev = r
                break
        if prev is None:
            raise CommandError("There is no previous result to chart yet. Ask a question first, e.g. 'total sales by region'.")
        table = prev.df.copy()
        title = prev.title
        first_col = str(table.columns[0])
        temporal = bool(pd.api.types.is_datetime64_any_dtype(table[first_col]) or first_col.casefold() in {"month", "year", "quarter", "week", "day"})
        group_name = first_col
        series = getattr(prev, "chart_series", None)
        hint = getattr(prev, "chart_hint", None)
        note = ""
        if hint and hint.get("type") == "multi_group":
            try:
                wide, ser, vcol = an.multi_group_chart_table(table, hint["groups"])
            except AnalysisError as exc:
                raise CommandError(str(exc)) from exc
            table = wide
            series = ser
            group_name = str(table.columns[0])
            temporal = bool(hint.get("temporal", False))
            note = f" (pivoted: {hint['groups'][0]} x {' + '.join(hint['groups'][1:])}, values: {vcol})"
        table, chart = self._with_chart(table, title, step.chart, temporal=temporal, group_name=group_name, series=series)
        return CommandResult(title=f"{title} (chart)", kind="chart", df=table, chart=chart,
                             message=f"Chart built from previous result: {prev.title}{note}",
                             chart_series=series)

    def _exec_filter(self, step: Step) -> CommandResult:
        cond = step.args["condition"]
        before = len(self.df)
        new_df, descs, _ = apply_filter(self.df, cond)
        desc = " and ".join(descs)
        if new_df.empty:
            # still narrow the working table; tell the user clearly
            self._snapshot(f"filter: {desc}")
            self._set_df(new_df)
            return CommandResult(title=f"Filtered: {desc}", kind="table", df=new_df,
                                 message=f"Kept 0 of {before:,} rows (where {desc}). The working table is now empty - use 'undo' to go back.")
        self._snapshot(f"filter: {desc}")
        self._set_df(new_df)
        preview = new_df.head(self.MAX_PREVIEW_SHEET_ROWS)
        msg = f"Kept {len(new_df):,} of {before:,} rows where {desc}."
        if len(new_df) > len(preview):
            msg += f" Showing first {len(preview):,} rows."
        return CommandResult(title=f"Filtered: {desc}", kind="table", df=preview.reset_index(drop=True), message=msg)

    def _exec_sort(self, step: Step) -> CommandResult:
        terms: list[list[Any]] = []
        desc_bits: list[str] = []
        for col, direction in step.args["terms"]:
            if direction is None:
                direction = "desc" if column_kind(self.df[col]) == "number" else "asc"
            terms.append([col, direction])
            desc_bits.append(f"{col} {'descending' if direction == 'desc' else 'ascending'}")
        self._snapshot("sort")
        self._set_df(sort_values(self.df, [(c, d) for c, d in terms]))
        preview = self.df.head(50)
        label = ", ".join(desc_bits)
        return CommandResult(title=f"Sorted by {label}", kind="table", df=preview.reset_index(drop=True),
                             message=f"Sorted {len(self.df):,} rows by {label}. Showing first {len(preview)} rows in the sheet.")

    def _exec_dedupe(self, step: Step) -> CommandResult:
        cols = step.args.get("columns")
        new_df = self.df.drop_duplicates(subset=cols, keep="first").reset_index(drop=True)
        removed = len(self.df) - len(new_df)
        if removed == 0:
            return CommandResult(title="Remove duplicates", kind="text", message="No duplicate rows found - nothing removed.")
        self._snapshot("dedupe")
        self._set_df(new_df)
        basis = f" based on {', '.join(cols)}" if cols else ""
        return CommandResult(title="Remove duplicates", kind="text",
                             message=f"Removed {removed:,} duplicate row(s){basis}. {len(self.df):,} rows left.")

    def _exec_drop_cols(self, step: Step) -> CommandResult:
        cols = step.args["columns"]
        if len(cols) >= len(self.df.columns):
            raise CommandError("You can't drop every column - use 'keep columns ...' to choose what to keep instead.")
        self._snapshot("drop columns")
        self._set_df(self.df.drop(columns=cols))
        return CommandResult(title="Drop columns", kind="text",
                             message=f"Dropped {len(cols)} column(s): {', '.join(cols)}. Remaining: {', '.join(map(str, self.df.columns))}")

    def _exec_keep_cols(self, step: Step) -> CommandResult:
        cols = step.args["columns"]
        self._snapshot("keep columns")
        self._set_df(self.df[cols])
        return CommandResult(title="Keep columns", kind="text",
                             message=f"Kept {len(cols)} column(s): {', '.join(cols)}")

    def _exec_rename(self, step: Step) -> CommandResult:
        old, new = step.args["old"], step.args["new"]
        if new == old:
            return CommandResult(title="Rename column", kind="text", message=f"Column is already called '{old}'.")
        if new in self.df.columns:
            raise CommandError(f"A column called '{new}' already exists. Pick a different name.")
        self._snapshot("rename")
        self._set_df(self.df.rename(columns={old: new}))
        return CommandResult(title="Rename column", kind="text", message=f"Renamed '{old}' to '{new}'.")

    def _exec_fill(self, step: Step) -> CommandResult:
        cols = step.args.get("columns")
        how = step.args.get("how", "auto")
        try:
            new_df, changes = fill_missing_values(self.df, how, cols)
        except CleanError as exc:
            raise CommandError(str(exc)) from exc
        changed = any(("Filled" in c) or ("Dropped" in c) for c in changes)
        if changed:
            self._snapshot("fill missing")
            self._set_df(new_df)
        msg = "\n".join(changes) if changes else "Nothing was missing - no values were filled."
        return CommandResult(title="Fill missing values", kind="text", message=msg)

    def _exec_dropna(self, step: Step) -> CommandResult:
        cols = step.args.get("columns")
        before = len(self.df)
        new_df = self.df.dropna(subset=cols, how="any").reset_index(drop=True) if cols else self.df.dropna(how="any").reset_index(drop=True)
        removed = before - len(new_df)
        scope = f" in {', '.join(cols)}" if cols else " in any column"
        if removed == 0:
            return CommandResult(title="Drop rows with missing values", kind="text", message=f"No rows had missing values{scope}.")
        self._snapshot("drop missing rows")
        self._set_df(new_df)
        return CommandResult(title="Drop rows with missing values", kind="text",
                             message=f"Dropped {removed:,} row(s) with missing values{scope}. {len(self.df):,} rows left.")

    def _exec_replace(self, step: Step) -> CommandResult:
        old, new = step.args["old"], step.args["new"]
        cols = step.args.get("columns")
        if not old:
            raise CommandError("Tell me what text to replace, e.g. 'replace \"Ltd\" with \"Limited\" in Customer'.")
        targets = cols or [str(c) for c in self.df.columns if column_kind(self.df[c]) == "text"]
        work = self.df.copy()
        details: list[str] = []
        total = 0
        old_num = parse_number(old)
        new_num = parse_number(new) if new not in (None, "") else None
        for c in targets:
            s = work[c]
            kind = column_kind(s)
            if kind == "number":
                if old_num is None:
                    continue
                mask = s == old_num
                n = int(mask.sum())
                if n:
                    work.loc[mask, c] = np.nan if new_num is None else new_num
                    total += n
                    details.append(f"{c}: {n}")
                continue
            if kind != "text":
                continue
            text = s.astype("string")
            mask_nonnull = s.notna()
            replaced = text.str.replace(old, new, regex=False)
            replaced = replaced.str.strip().replace({"": pd.NA})
            changed = (replaced.fillna("") != text.fillna("")).to_numpy() & mask_nonnull.to_numpy()
            n = int(changed.sum())
            if n:
                out = s.astype(object).copy()
                out.loc[mask_nonnull] = replaced[mask_nonnull].astype(object).to_numpy()
                work[c] = out
                total += n
                details.append(f"{c}: {n}")
        if total == 0:
            scope = f" in {', '.join(targets)}" if cols else " in the text columns"
            return CommandResult(title="Replace values", kind="text", message=f"No occurrences of '{old}' found{scope}.")
        self._snapshot("replace")
        self._set_df(work)
        shown_new = f"'{new}'" if new not in (None, "") else "blank"
        return CommandResult(title="Replace values", kind="text",
                             message=f"Replaced '{old}' with {shown_new} in {total:,} cell(s) ({'; '.join(details)}).")

    def _exec_split(self, step: Step) -> CommandResult:
        col, delim, names = step.args["col"], step.args["delim"], step.args["names"]
        if column_kind(self.df[col]) != "text":
            raise CommandError(f"Column '{col}' is not a text column - split only works on text.")
        existing = set(map(str, self.df.columns))
        clash = [n for n in names if n in existing]
        if clash:
            raise CommandError(f"Column(s) already exist: {', '.join(clash)}. Choose new names for the split columns.")
        parts = self.df[col].astype("string").str.split(delim, n=len(names) - 1, expand=True)
        if parts.shape[1] < len(names):
            for i in range(parts.shape[1], len(names)):
                parts[i] = pd.NA
        work = self.df.copy()
        pos = list(work.columns).index(col)
        inserted: list[str] = []
        for i, nm in enumerate(names):
            vals = parts[i].map(lambda v: v.strip() if isinstance(v, str) else v)
            vals = vals.map(lambda v: np.nan if (v is pd.NA or v is None or (isinstance(v, str) and v == "")) else v)
            work.insert(pos + 1 + i, nm, vals.astype(object))
            inserted.append(nm)
        self._snapshot("split column")
        self._set_df(work)
        return CommandResult(title="Split column", kind="text",
                             message=f"Split '{col}' by '{delim if delim != ' ' else 'space'}' into: {', '.join(inserted)}.")

    def _exec_merge(self, step: Step) -> CommandResult:
        sources, new, sep = step.args["sources"], step.args["new"], step.args["sep"]
        if new in self.df.columns:
            raise CommandError(f"A column called '{new}' already exists. Pick a different name.")
        vals = self.df[sources].astype(object)
        def join_row(row) -> Any:
            pieces = [str(v) for v in row if not _is_na(v) and str(v).strip() != ""]
            return sep.join(pieces) if pieces else np.nan
        combined = vals.apply(join_row, axis=1)
        work = self.df.copy()
        work[new] = combined
        self._snapshot("merge columns")
        self._set_df(work)
        return CommandResult(title="Merge columns", kind="text",
                             message=f"Created column '{new}' by merging {', '.join(sources)} with separator '{sep if sep else '(none)'}'.")

    def _exec_add_column(self, step: Step) -> CommandResult:
        a = step.args
        name = a["name"]
        if name in self.df.columns:
            raise CommandError(f"A column called '{name}' already exists. Pick a different name.")
        def side(spec: tuple[str, Any]) -> float | pd.Series:
            kind, v = spec
            if kind == "num":
                return float(v)
            if column_kind(self.df[v]) != "number":
                raise CommandError(f"Column '{v}' is not numeric, so I can't use it in a calculation.")
            return self.df[v].astype(float)
        left, right = side(a["left"]), side(a["right"])
        op = a["op"]
        if op == "+":
            res = left + right
        elif op == "-":
            res = left - right
        elif op == "*":
            res = left * right
        else:
            res = left / right
        if isinstance(res, pd.Series):
            res = res.replace([np.inf, -np.inf], np.nan)
        work = self.df.copy()
        work[name] = res
        self._snapshot("add column")
        self._set_df(work)
        return CommandResult(title="Add calculated column", kind="text",
                             message=f"Added column '{name}' = {a['expr_text']}.")

    def _exec_convert(self, step: Step) -> CommandResult:
        col, to = step.args["col"], step.args["to"]
        s = self.df[col]
        work = self.df.copy()
        if to == "number":
            parsed = s.map(lambda v: np.nan if _is_na(v) else (parse_number(v) if parse_number(v) is not None else np.nan))
            new_s = pd.to_numeric(parsed, errors="coerce").astype("float64")
            bad = int((s.notna() & new_s.isna()).sum())
            good = int(new_s.notna().sum())
            if good == 0:
                raise CommandError(f"None of the values in '{col}' could be read as numbers.")
            msg = f"Converted '{col}' to numbers: {good:,} value(s) converted" + (f", {bad:,} value(s) left blank." if bad else ".")
        elif to in {"date", "datetime"}:
            if pd.api.types.is_datetime64_any_dtype(s):
                new_s = s if to == "datetime" else s.dt.normalize()
                msg = f"'{col}' is already a date column."
            else:
                strs = pd.Series([v if isinstance(v, str) else None for v in s.tolist()], index=s.index, dtype=object)
                parsed, _ = _parse_date_strings(strs)
                good = int(parsed.notna().sum())
                if good == 0:
                    raise CommandError(f"None of the values in '{col}' could be read as dates.")
                bad = int((s.notna() & parsed.isna()).sum())
                new_s = parsed if to == "datetime" else parsed.dt.normalize()
                msg = f"Converted '{col}' to dates: {good:,} value(s) converted" + (f", {bad:,} unreadable value(s) left blank." if bad else ".")
        elif to == "text":
            new_s = s.map(lambda v: None if _is_na(v) else (str(int(v)) if isinstance(v, (int, np.integer)) and not isinstance(v, bool) else str(v))).astype(object)
            msg = f"Converted '{col}' to text."
        elif to == "boolean":
            mapping = {"yes": True, "true": True, "y": True, "1": True, "no": False, "false": False, "n": False, "0": False}
            new_s = s.map(lambda v: mapping.get(str(v).strip().casefold()) if not _is_na(v) else pd.NA).astype("boolean")
            msg = f"Converted '{col}' to yes/no booleans."
        else:
            raise CommandError(f"I can't convert to '{to}'. Use number, date, text or boolean.")
        work[col] = new_s
        self._snapshot("convert column")
        self._set_df(work)
        return CommandResult(title="Convert column type", kind="text", message=msg)

    # ---------------------------------------------------------- lookups / joins
    def _resolve_lookup_source(self, source: str, sheet: str | None) -> tuple[Path, str | None]:
        src = _strip_quotes(str(source).strip())
        p = Path(src).expanduser()
        suffix_try = [""] if p.suffix else ["", ".xlsx", ".csv", ".tsv", ".xls", ".json", ".parquet"]
        bases = [p] if p.is_absolute() else [self.relative_base / p, self.path.parent / p, self.output_dir / p]
        for b in bases:
            for suf in suffix_try:
                cand = b if suf == "" else b.with_name(b.name + suf)
                if cand.exists() and cand.is_file():
                    return cand.resolve(), sheet
        if sheet is None:
            for nm in self.sheet_names:
                if nm.casefold() == src.casefold():
                    return self.path, nm
        dirs: list[str] = []
        for b in bases:
            d = str(b.parent)
            if d not in dirs:
                dirs.append(d)
        raise CommandError(
            f"I couldn't find the lookup file or sheet '{src}'. Looked in: {', '.join(dirs)}. "
            f"Put the file next to your data file (or type its full path), or use the name of another sheet in this workbook."
        )

    def _exec_join(self, step: Step) -> CommandResult:
        a = step.args
        src_path, sheet_name = self._resolve_lookup_source(a["source"], a.get("sheet"))
        try:
            right_sheets = clean_file(src_path, sheet=sheet_name)
        except Exception as exc:
            raise CommandError(f"Could not read lookup source '{src_path.name}': {exc}") from exc
        right_sheet = pick_active_sheet(right_sheets)
        right = right_sheet.df
        left = self.df

        key_pairs: list[tuple[str, str]] = []
        for k in a["keys"]:
            try:
                rk = resolve_column(right, k)
            except AnalysisError as exc:
                raise CommandError(
                    f"Key column '{k}' was not found in '{src_path.name}' (sheet '{right_sheet.name}'). "
                    f"Available columns: {', '.join(map(str, right.columns))}"
                ) from exc
            key_pairs.append((k, rk))
        rkey_names = {rk for _, rk in key_pairs}
        if a.get("columns") is not None:
            right_cols: list[str] = []
            for c in a["columns"]:
                try:
                    rc = resolve_column(right, c)
                except AnalysisError as exc:
                    raise CommandError(
                        f"Column '{c}' was not found in '{src_path.name}' (sheet '{right_sheet.name}'). "
                        f"Available columns: {', '.join(map(str, right.columns))}"
                    ) from exc
                if rc not in right_cols:
                    right_cols.append(rc)
        else:
            right_cols = [str(c) for c in right.columns if str(c) not in rkey_names]
        existing = set(map(str, left.columns))
        add_cols = [c for c in right_cols if c not in existing]
        skipped = [c for c in right_cols if c in existing]
        source_label = f"'{src_path.name}' (sheet '{right_sheet.name}')"
        if not add_cols:
            msg = f"Nothing new to add from {source_label}: " + (
                f"column(s) {', '.join(skipped)} already exist." if skipped else "it has no other columns."
            )
            return CommandResult(title="Join with another table", kind="text", message=msg)

        work = left.copy().reset_index(drop=True)
        left_keys = [k for k, _ in key_pairs]
        rsmall = right[[rk for _, rk in key_pairs] + add_cols].copy()
        rsmall.columns = left_keys + add_cols
        rt = [f"__r_{i}" for i in range(len(left_keys))]
        lt = [f"__l_{i}" for i in range(len(left_keys))]
        for i, k in enumerate(left_keys):
            mode = "num" if (column_kind(work[k]) == "number" and column_kind(rsmall[k]) == "number") else "text"
            work[lt[i]] = normalize_join_key(work[k], mode).astype(object).to_numpy()
            rsmall[rt[i]] = normalize_join_key(rsmall[k], mode).astype(object).to_numpy()
        dup_keys = int(rsmall.duplicated(subset=rt, keep="first").sum())
        rsmall = rsmall.drop_duplicates(subset=rt, keep="first")
        probed = work[lt].merge(rsmall[rt].drop_duplicates(), left_on=lt, right_on=rt, how="inner")
        matched = int(len(probed))

        right_merge = rsmall[rt + add_cols].copy()
        how = a["how"]
        if how == "outer":
            for i, k in enumerate(left_keys):
                right_merge[f"__rk_{i}"] = rsmall[k].to_numpy()
        merged = work.merge(right_merge, left_on=lt, right_on=rt, how=how)
        if how == "outer":
            for i, k in enumerate(left_keys):
                merged[k] = merged[k].where(merged[k].notna(), merged[f"__rk_{i}"])
            merged = merged.drop(columns=[f"__rk_{i}" for i in range(len(left_keys))])
        merged = merged.drop(columns=lt + rt)

        self._snapshot("join")
        self._set_df(merged)
        msg = f"Joined with {source_label} on {', '.join(left_keys)}: added {', '.join(add_cols)}. Matched {matched:,} of {len(left):,} row(s)"
        if matched < len(left):
            msg += f"; {len(left) - matched:,} row(s) had no match"
        if skipped:
            msg += f". Skipped column(s) that already exist: {', '.join(skipped)}"
        if dup_keys:
            msg += f". {dup_keys:,} duplicate key row(s) in the lookup table - first match used"
        msg += "."
        if how == "inner" and len(merged) != len(left):
            msg += f" Inner join kept {len(merged):,} row(s)."
        return CommandResult(title="Join with another table", kind="text", message=msg)

    # ---------------------------------------------------------- computed columns
    def _exec_add_if(self, step: Step) -> CommandResult:
        a = step.args
        name = a["name"]
        if name in self.df.columns:
            raise CommandError(f"A column called '{name}' already exists. Pick a different name.")
        mask, _descs = parse_conditions(self.df, a["cond"])
        then_spec = a["then"]
        else_spec = a.get("else")
        is_num = then_spec[0] == "num" and (else_spec is None or else_spec[0] == "num")
        if is_num:
            out = pd.Series(np.nan, index=self.df.index, dtype="float64")
            out.loc[mask] = float(then_spec[1])
            if else_spec is not None:
                out.loc[~mask] = float(else_spec[1])
        else:
            def as_text(spec: tuple[str, Any] | None) -> Any:
                if spec is None:
                    return np.nan
                kind, v = spec
                if kind == "text":
                    return v
                return str(int(v)) if float(v).is_integer() else str(v)

            out = pd.Series(np.nan, index=self.df.index, dtype=object)
            out.loc[mask] = as_text(then_spec)
            if else_spec is not None:
                out.loc[~mask] = as_text(else_spec)
        work = self.df.copy()
        work[name] = out
        self._snapshot("add column")
        self._set_df(work)
        n_rows = len(self.df)
        matched = int(mask.sum())
        msg = (
            f"Added column '{name}' = IF {a['cond']} THEN {_lit_display(then_spec)} ELSE {_lit_display(else_spec) if else_spec is not None else '(blank)'}. "
            f"{matched:,} of {n_rows:,} row(s) matched the condition."
        )
        return CommandResult(title="Add conditional column", kind="text", message=msg)

    def _exec_add_date_diff(self, step: Step) -> CommandResult:
        a = step.args
        name, start, end = a["name"], a["start"], a["end"]
        if name in self.df.columns:
            raise CommandError(f"A column called '{name}' already exists. Pick a different name.")
        for c in (start, end):
            if column_kind(self.df[c]) not in ("date", "datetime"):
                raise CommandError(f"'{c}' is not a date column, so I can't calculate days between.")
        diff = pd.to_datetime(self.df[end]) - pd.to_datetime(self.df[start])
        days = diff.dt.total_seconds() / 86400.0
        work = self.df.copy()
        work[name] = days
        self._snapshot("add column")
        self._set_df(work)
        valid = days.dropna()
        extra = f" (range {fmt_num(float(valid.min()))} to {fmt_num(float(valid.max()))} days)" if len(valid) else ""
        msg = f"Added column '{name}' = days from {start} to {end}{extra}."
        return CommandResult(title="Add date difference column", kind="text", message=msg)

    def _exec_add_share(self, step: Step) -> CommandResult:
        a = step.args
        name, value, groups = a["name"], a["value"], a["groups"]
        if name in self.df.columns:
            raise CommandError(f"A column called '{name}' already exists. Pick a different name.")
        if column_kind(self.df[value]) != "number":
            raise CommandError(f"Column '{value}' is not numeric, so I can't calculate its share.")
        vals = pd.to_numeric(self.df[value], errors="coerce").astype(float)
        if groups:
            gv = an.materialize_groups(self.df, groups)
            keydf = pd.DataFrame({f"__g{i}": g[1].reset_index(drop=True) for i, g in enumerate(gv)})
            keydf["__v"] = vals.reset_index(drop=True)
            gsum = keydf.groupby(list(keydf.columns[:-1]), dropna=False, observed=True)["__v"].transform("sum")
            share = keydf["__v"] / gsum.replace(0, np.nan) * 100.0
        else:
            total = float(vals.sum())
            share = vals.reset_index(drop=True) / (total if total != 0 else np.nan) * 100.0
        work = self.df.copy()
        work[name] = share.to_numpy()
        self._snapshot("add column")
        self._set_df(work)
        scope = f"within each {' and '.join(g[0] for g in groups)}" if groups else "of the grand total"
        msg = f"Added column '{name}' = share of {value} ({scope}), in %."
        return CommandResult(title="Add share column", kind="text", message=msg)

    def _exec_add_running(self, step: Step) -> CommandResult:
        a = step.args
        name, value, order_col = a["name"], a["value"], a["order_col"]
        if name in self.df.columns:
            raise CommandError(f"A column called '{name}' already exists. Pick a different name.")
        if column_kind(self.df[value]) != "number":
            raise CommandError(f"Column '{value}' is not numeric, so I can't calculate a running total for it.")
        order_idx = self.df[order_col].sort_values(kind="mergesort", na_position="last").index
        cum = pd.to_numeric(self.df.loc[order_idx, value], errors="coerce").cumsum()
        out = pd.Series(np.nan, index=self.df.index, dtype="float64")
        out.loc[order_idx] = cum.to_numpy()
        work = self.df.copy()
        work[name] = out
        self._snapshot("add column")
        self._set_df(work)
        last = out.dropna()
        extra = f"; final running total: {fmt_num(float(last.iloc[-1]))}" if len(last) else ""
        msg = f"Added column '{name}' = running total of {value}, ordered by {order_col}{extra}."
        return CommandResult(title="Add running total column", kind="text", message=msg)

    def _exec_add_round(self, step: Step) -> CommandResult:
        a = step.args
        name, col, dec = a["name"], a["col"], int(a["decimals"])
        if name in self.df.columns:
            raise CommandError(f"A column called '{name}' already exists. Pick a different name.")
        if column_kind(self.df[col]) != "number":
            raise CommandError(f"Column '{col}' is not numeric, so I can't round it.")
        work = self.df.copy()
        work[name] = pd.to_numeric(self.df[col], errors="coerce").round(dec)
        self._snapshot("add column")
        self._set_df(work)
        return CommandResult(title="Add rounded column", kind="text", message=f"Added column '{name}' = round({col}, {dec}).")

    def _default_rank_name(self) -> str:
        name = "Rank"
        i = 2
        existing = set(map(str, self.df.columns))
        while name in existing:
            name = f"Rank ({i})"
            i += 1
        return name

    def _exec_add_rank(self, step: Step) -> CommandResult:
        a = step.args
        name, col, direction = a["name"], a["col"], a["dir"]
        if name in self.df.columns:
            raise CommandError(f"A column called '{name}' already exists. Pick a different name.")
        if column_kind(self.df[col]) != "number":
            raise CommandError(f"Column '{col}' is not numeric, so I can't rank by it.")
        rank = pd.to_numeric(self.df[col], errors="coerce").rank(method="min", ascending=(direction == "asc")).astype("Int64")
        work = self.df.copy()
        work[name] = rank
        self._snapshot("add column")
        self._set_df(work)
        order = "lowest first" if direction == "asc" else "highest first"
        return CommandResult(title="Add rank column", kind="text", message=f"Added column '{name}' = rank by {col} ({order}).")

    def _exec_round(self, step: Step) -> CommandResult:
        a = step.args
        col, dec = a["col"], int(a["decimals"])
        if column_kind(self.df[col]) != "number":
            raise CommandError(f"Column '{col}' is not numeric, so I can't round it.")
        work = self.df.copy()
        work[col] = pd.to_numeric(self.df[col], errors="coerce").round(dec)
        self._snapshot("round column")
        self._set_df(work)
        return CommandResult(title="Round column", kind="text", message=f"Rounded '{col}' to {dec} decimal place(s).")

    def _exec_rank(self, step: Step) -> CommandResult:
        a = step.args
        col, direction = a["col"], a["dir"]
        if column_kind(self.df[col]) != "number":
            raise CommandError(f"Column '{col}' is not numeric, so I can't rank by it.")
        name = self._default_rank_name()
        rank = pd.to_numeric(self.df[col], errors="coerce").rank(method="min", ascending=(direction == "asc")).astype("Int64")
        work = self.df.copy()
        work[name] = rank
        self._snapshot("rank")
        self._set_df(work)
        order = "lowest first" if direction == "asc" else "highest first"
        return CommandResult(title="Rank rows", kind="text",
                             message=f"Added column '{name}' = rank by {col} ({order}). Highest rank value: {int(rank.max()) if rank.notna().any() else 0}.")

    # ---------------------------------------------------------- analytics helpers
    def _filtered_view(self, filter_text: str | None) -> tuple[pd.DataFrame, str | None]:
        if not filter_text:
            return self.df, None
        view, descs, _ = apply_filter(self.df, filter_text)
        return view, " and ".join(descs)

    def _exec_growth(self, step: Step) -> CommandResult:
        a = step.args
        view, fdesc = self._filtered_view(a.get("filter"))
        groups = an.materialize_groups(view, a["groups"])
        table = aggregate(view, a["values"], a["agg"], groups)
        if table.empty:
            raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
        try:
            out = growth_table(table, a["part"], a["mode"])
        except AnalysisError as exc:
            raise CommandError(str(exc)) from exc
        gname = a["groups"][0][0]
        label = "YoY Growth" if a["mode"] == "yoy" else "Growth"
        title = f"{label}: {a['values'][0]} by {gname}"
        if fdesc:
            title += f" [where {fdesc}]"
        gvals = pd.to_numeric(out["Growth (%)"], errors="coerce").dropna()
        if len(gvals):
            msg = f"{len(out)} period(s); latest growth: {float(gvals.iloc[-1]):+.2f}%"
        else:
            msg = f"{len(out)} period(s); no comparable previous period found"
            if a["mode"] == "yoy":
                msg += " (year-over-year needs the same period in the previous year)"
        if fdesc:
            msg += f"; filtered by: {fdesc}"
        chart = None
        if step.chart:
            out, chart = self._with_chart(out, title, step.chart, temporal=True, group_name=gname, series=["Growth (%)"])
        return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Growth (%)"])

    def _exec_running_total(self, step: Step) -> CommandResult:
        a = step.args
        view, fdesc = self._filtered_view(a.get("filter"))
        groups = an.materialize_groups(view, a["groups"])
        table = aggregate(view, a["values"], a["agg"], groups)
        if table.empty:
            raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
        try:
            out = running_total_table(table)
        except AnalysisError as exc:
            raise CommandError(str(exc)) from exc
        gname = a["groups"][0][0]
        title = f"Running Total of {table.columns[1]} by {gname}"
        if fdesc:
            title += f" [where {fdesc}]"
        last = pd.to_numeric(out["Running Total"], errors="coerce").dropna()
        msg = f"{len(out)} period(s); final running total: {fmt_num(float(last.iloc[-1])) if len(last) else 'n/a'}"
        if fdesc:
            msg += f"; filtered by: {fdesc}"
        chart = None
        if step.chart:
            out, chart = self._with_chart(out, title, step.chart, temporal=True, group_name=gname, series=["Running Total"])
        return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Running Total"])

    def _exec_share(self, step: Step) -> CommandResult:
        a = step.args
        view, fdesc = self._filtered_view(a.get("filter"))
        groups = an.materialize_groups(view, a["groups"])
        table = aggregate(view, a["values"], a["agg"], groups)
        if table.empty:
            raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
        try:
            out = share_of_table(table)
        except AnalysisError as exc:
            raise CommandError(str(exc)) from exc
        gnames = [g[0] for g in a["groups"]]
        title = f"Share of {table.columns[1]} by {' and '.join(gnames)}"
        if fdesc:
            title += f" [where {fdesc}]"
        top = out.iloc[0]
        msg = f"{len(out)} group(s); largest share: {', '.join(str(top[g]) for g in gnames)} ({float(top['Share (%)']):.2f}%)"
        if fdesc:
            msg += f"; filtered by: {fdesc}"
        chart = None
        if step.chart:
            out, chart = self._with_chart(out, title, step.chart, group_name=gnames[0], series=["Share (%)"])
        return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Share (%)"])

    def _correlation_result(self, x: str, y: str, r: float, n: int, fdesc: str | None) -> CommandResult:
        title = f"Correlation: {y} vs {x}"
        msg = f"Correlation between {x} and {y}: {r:+.3f} (n = {n:,}) - {correlation_label(r)}"
        if fdesc:
            msg += f"  (where {fdesc})"
        table = pd.DataFrame({"Metric": [f"Correlation ({x} vs {y})"], "Value": [round(float(r), 4)]})
        return CommandResult(title=title, kind="scalar", value=round(float(r), 4), message=msg, df=table)

    def _exec_correlation(self, step: Step) -> CommandResult:
        a = step.args
        view, fdesc = self._filtered_view(a.get("filter"))
        x, y = a["x"], a["y"]
        for c in (x, y):
            if column_kind(self.df[c]) != "number":
                raise CommandError(f"Column '{c}' is not numeric - correlation needs two numeric columns.")
        pair = pd.DataFrame({"x": pd.to_numeric(view[x], errors="coerce"), "y": pd.to_numeric(view[y], errors="coerce")}).dropna()
        if len(pair) < 3:
            raise CommandError("Correlation needs at least 3 rows where both columns have values.")
        r = float(pair["x"].corr(pair["y"]))
        if pd.isna(r):
            raise CommandError(f"Can't compute correlation: '{x}' or '{y}' has no variation.")
        return self._correlation_result(x, y, r, len(pair), fdesc)

    def _exec_forecast(self, step: Step) -> CommandResult:
        a = step.args
        view, fdesc = self._filtered_view(a.get("filter"))
        groups = an.materialize_groups(view, a["groups"])
        table = aggregate(view, a["values"], a["agg"], groups)
        if table.empty:
            raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
        try:
            out, info = forecast_table(table, a["part"], a["horizon"])
        except AnalysisError as exc:
            raise CommandError(str(exc)) from exc
        gname = a["groups"][0][0]
        part = a["part"]
        title = f"Forecast: {table.columns[1]} by {gname} (next {a['horizon']} {part}s)"
        if fdesc:
            title += f" [where {fdesc}]"
        fut = "; ".join(f"{lab}: {fmt_num(val)}" for lab, val in info["future"])
        msg = f"Linear trend forecast ({info['n']} periods, R² = {info['r2']:.2f}) -> next {a['horizon']}: {fut}"
        if fdesc:
            msg += f"; filtered by: {fdesc}"
        chart = None
        if step.chart:
            out, chart = self._with_chart(out, title, step.chart, temporal=True, group_name=gname, series=["Actual", "Forecast"])
        return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Actual", "Forecast"])

    def _exec_pivot(self, step: Step) -> CommandResult:
        a = step.args
        value, agg = a["value"], a["agg"]
        rname, rseries, _ = a["row"]
        cname, cseries, _ = a["col"]
        tmp = pd.DataFrame({rname: rseries.to_numpy(), cname: cseries.to_numpy(), "__val": self.df[value].to_numpy()})
        try:
            table = pivot_summary(tmp, "__val", agg, rname, cname)
        except AnalysisError as exc:
            raise CommandError(str(exc)) from exc
        table.columns = [str(c).replace("__val", value) for c in table.columns]
        title = f"Pivot: {agg_column_name(agg, value)} by {rname} and {cname}"
        msg = f"Pivot table with {len(table):,} row(s) and {max(0, len(table.columns) - 1)} value column(s)"
        chart = None
        if step.chart:
            table, chart = self._with_chart(table, title, step.chart, group_name=str(table.columns[0]))
            msg += "; chart shows every pivot column as its own series"
        return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart, message=msg)

    # ---------------------------------------------------------- fuzzy / near duplicates
    @staticmethod
    def _threshold_pct(threshold: float) -> str:
        return f"{threshold * 100:.0f}%"

    def _fuzzy_result(self, groups, notes, *, apply: bool, before_rows: int, changes: list[str] | None = None) -> CommandResult:
        threshold_note = ""
        if not groups:
            extra = (" " + " ".join(notes)) if notes else ""
            if apply:
                return CommandResult(title="Merge fuzzy values", kind="text",
                                     message="No fuzzy value duplicates found - nothing changed." + extra, chart_series=None)
            return CommandResult(title="Fuzzy value suggestions", kind="text",
                                 message="No fuzzy value duplicates found." + extra)
        table = fz.fuzzy_value_table(groups)
        if apply:
            n_variants = int(len(table))
            n_cols = int(table["Column"].nunique()) if not table.empty else 0
            msg = (f"Merged {n_variants} value variant(s) into {len(groups)} group(s) across {n_cols} column(s), "
                   f"affecting {sum(g.rows_affected for g in groups)} row(s): " + "; ".join((changes or [])[:8]))
            if changes and len(changes) > 8:
                msg += f" ... (+{len(changes) - 8} more)"
            return CommandResult(title="Merge fuzzy values", kind="text", message=msg)
        table = table.head(300).reset_index(drop=True)
        msg = (f"{len(groups)} suggested merge(s) in {int(table['Column'].nunique())} column(s), affecting "
               f"{sum(g.rows_affected for g in groups)} row(s). Review the pairs, then run 'merge fuzzy values' to apply them.")
        if notes:
            msg += " " + " ".join(notes)
        return CommandResult(title="Fuzzy value suggestions", kind="table", df=table, message=msg)

    def _exec_fuzzy_values(self, step: Step) -> CommandResult:
        a = step.args
        cols, threshold, apply_merge = a.get("columns"), float(a["threshold"]), bool(a.get("apply"))
        if apply_merge:
            work, changes, groups = fz.apply_fuzzy_values(self.df, cols, threshold)
            if not groups or not changes:
                return self._fuzzy_result(groups, [], apply=True, before_rows=len(self.df))
            self._snapshot("merge fuzzy values")
            self._set_df(work)
            return self._fuzzy_result(groups, [], apply=True, before_rows=len(self.df), changes=changes)
        groups, notes = fz.fuzzy_value_groups(self.df, cols, threshold)
        return self._fuzzy_result(groups, notes, apply=False, before_rows=len(self.df))

    def _exec_near_dups(self, step: Step) -> CommandResult:
        a = step.args
        threshold = float(a["threshold"])
        pct = self._threshold_pct(threshold)
        if a.get("remove"):
            res = fz.remove_near_duplicates(self.df, threshold)
            if res.kept_count == 0:
                extra = " Only the first 1,500 rows were checked." if res.truncated else ""
                return CommandResult(title="Remove near duplicates", kind="text",
                                     message=f"No near-duplicate rows found at >= {pct} match - nothing removed.{extra}")
            self._snapshot("remove near duplicates")
            self._set_df(res.df)
            shown = res.removed_rows.head(200).reset_index(drop=True)
            msg = (f"Removed {res.kept_count:,} near-duplicate row(s) at >= {pct} match, keeping the most complete row of each group. "
                   f"{len(res.df):,} rows left. Groups: " + "; ".join(res.groups))
            if res.truncated:
                msg += " (only the first 1,500 rows were checked)"
            return CommandResult(title="Removed near-duplicate rows", kind="table", df=shown, message=msg)
        res = fz.find_near_duplicates(self.df, threshold)
        if res.pairs.empty:
            extra = " Only the first 1,500 rows were checked." if res.truncated else ""
            return CommandResult(title="Near-duplicate rows", kind="text",
                                 message=f"No near-duplicate rows found at >= {pct} match ({res.rows_checked:,} row(s) checked).{extra}")
        msg = (f"{res.total_pairs:,} similar row pair(s) at >= {pct} match among {res.rows_checked:,} checked row(s). "
               f"Row A / Row B are 1-based data-row numbers in the current table; 'Differs in' lists the columns that differ.")
        if res.total_pairs > len(res.pairs):
            msg += f" Showing the best {len(res.pairs)} pair(s)."
        if res.truncated:
            msg += " Only the first 1,500 rows were checked."
        return CommandResult(title=f"Near-duplicate rows (match >= {pct})", kind="table", df=res.pairs, message=msg)

    def _exec_undo(self) -> CommandResult:
        if not self._undo:
            return CommandResult(title="Undo", kind="text", message="Nothing to undo.")
        saved, n_results, modified, label = self._undo.pop()
        if self.big:
            self.engine.set_current(saved)
            self.df = self.engine.schema.copy()
            rows = self.engine.count()
        else:
            self.df = saved
            rows = len(self.df)
        self.modified = modified
        if n_results <= len(self.results):
            del self.results[n_results:]
        return CommandResult(title="Undo", kind="text", message=f"Undid: {label}. Back to {rows:,} rows x {len(self.df.columns)} columns.")

    def _exec_save(self, step: Step) -> CommandResult:
        raw_path = step.args.get("path")
        if raw_path:
            p = Path(raw_path).expanduser()
            if not p.is_absolute():
                p = self.relative_base / p
        else:
            p = self.default_output("_report.xlsx")
        p = p.resolve()
        p.parent.mkdir(parents=True, exist_ok=True)
        extra = ""
        try:
            if p.suffix.lower() == ".csv":
                if self.big:
                    self._export_current_csv(p)
                else:
                    self.df.to_csv(p, index=False, encoding="utf-8-sig")
            else:
                if p.suffix.lower() != ".xlsx":
                    p = p.with_suffix(".xlsx")
                self.save_report(p)
                if self.big and self.modified and self.big_data_csv is not None:
                    extra = f"  (full working data: {self.big_data_csv})"
        except PermissionError as exc:
            raise CommandError(f"Could not save to {p} - is the file open in Excel? Close it and try again.") from exc
        except OSError as exc:
            raise CommandError(f"Could not save to {p}: {exc}") from exc
        self.saved_paths.append(p)
        return CommandResult(title="Save", kind="save", message=f"Saved: {p}{extra}")

    # ------------------------------------------------------------------ save
    def _export_current_csv(self, target: Path) -> None:
        """Write the full current working view to CSV (big-file mode)."""
        if not self.big:
            self.df.to_csv(target, index=False, encoding="utf-8-sig")
            return
        from .bigdata import qi

        target.parent.mkdir(parents=True, exist_ok=True)
        # rename the current view to a safe name so we can copy it
        self.engine._n += 1
        snapshot = f"v{self.engine._n}"
        self.engine.con.execute(f"CREATE OR REPLACE VIEW {snapshot} AS SELECT * FROM {self.engine.current}")
        path_sql = str(target).replace("'", "''")
        self.engine.con.execute(f"COPY (SELECT * FROM {snapshot}) TO '{path_sql}' (HEADER, DELIMITER ',')")

    def _report_kwargs(self) -> dict[str, Any]:
        """Common arguments for write_report, including big-file preview details."""
        if not self.big:
            return dict(
                source=self.path, cleaned_sheets=self.sheets, active_name=self.active_name,
                working_df=self.df, modified=self.modified, results=[r for r in self.results],
                sheet_names=self.sheet_names,
            )
        from .bigdata import BIG_PREVIEW_ROWS

        total = self.engine.count()
        working_df = self.engine.query(f"SELECT * FROM {self.engine.current} LIMIT {BIG_PREVIEW_ROWS}") if self.modified else self.active.df
        return dict(
            source=self.path, cleaned_sheets=self.sheets, active_name=self.active_name,
            working_df=working_df, modified=self.modified, results=[r for r in self.results],
            sheet_names=self.sheet_names, cleaned_total_rows=total,
            working_total_rows=total if self.modified else None,
            cleaned_export_path=str(self.big_cleaned_csv) if self.big_cleaned_csv else None,
        )

    def save_report(self, path: str | Path | None = None) -> Path:
        """Write the full Excel report (Summary + cleaned data + working data + results)."""
        from .report import write_report

        target = Path(path) if path else self.default_output("_report.xlsx")
        target = Path(target)
        kwargs = self._report_kwargs()
        if self.big and self.modified:
            data_csv = target.with_name(target.stem + "_data.csv")
            self._export_current_csv(data_csv)
            self.big_data_csv = data_csv
            kwargs["working_export_path"] = str(data_csv)
        else:
            self.big_data_csv = None
        write_report(target, **kwargs)
        return target

    def report_bytes(self) -> bytes:
        """Build the report in memory (used by the web UI)."""
        import io
        from .report import write_report

        buf = io.BytesIO()
        write_report(buf, **self._report_kwargs())
        return buf.getvalue()

    # ------------------------------------------------------------------ big mode
    def _big_snapshot(self, label: str) -> None:
        self._undo.append((self.engine.current, len(self.results), self.modified, label))
        if len(self._undo) > 12:
            self._undo.pop(0)

    def _big_after(self) -> None:
        self.modified = True
        self.df = self.engine.schema.copy()

    def _run_big(self, step: Step) -> CommandResult | None:
        """Execute a parsed step against the DuckDB-backed working view."""
        action = step.action
        eng = self.engine
        if action in {"help", "columns", "count_columns", "clear", "chart_last", "save", "undo", "greeting"}:
            return self._run(step)

        if action == "aggregate":
            a = step.args
            values, agg, groups = a["values"], a["agg"], a["groups"]
            if not groups:
                table, fdesc = eng.aggregate(values, agg, [], filter_text=a.get("filter"))
                suffix = f" [where {fdesc}]" if fdesc else ""
                if len(table) == 1:
                    if step.chart:
                        raise CommandError("A single number can't be charted - add 'by <column>' to compare groups, e.g. 'chart total sales by region'.")
                    val = table["Value"].iloc[0]
                    metric = str(table["Metric"].iloc[0])
                    shown = "no values" if _is_na(val) else fmt_num(val)
                    msg = f"{metric}: {shown}" + (f"  (where {fdesc})" if fdesc else "")
                    return CommandResult(title=metric, kind="scalar", value=None if _is_na(val) else float(val), message=msg, df=table)
                title = "Key metrics" + suffix
                chart = None
                if step.chart:
                    table, chart = self._with_chart(table, title, step.chart)
                return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart,
                                     message=f"Computed {len(table)} metrics")
            table, fdesc = eng.aggregate(values, agg, groups, filter_text=a.get("filter"), limit=a.get("limit"), sort_dir=a.get("sort_dir"))
            gnames = [g[0] for g in groups]
            title = _agg_title(agg, values, gnames, limit=a.get("limit"), sort_dir=a.get("sort_dir"), top_label=a.get("top_label"))
            if fdesc:
                title += f" [where {fdesc}]"
            if table.empty:
                raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
            msg = f"{len(table):,} row(s) from {eng.count():,} data row(s)" + (f", filtered by: {fdesc}" if fdesc else "")
            temporal = any(is_t for *_, is_t in groups)
            chart = None
            chart_hint = None
            if step.chart:
                if len(gnames) >= 2:
                    try:
                        wide, ser, vcol = an.multi_group_chart_table(table, gnames)
                    except AnalysisError as exc:
                        raise CommandError(str(exc)) from exc
                    msg += f"; chart shows '{vcol}' by {gnames[0]} with one series per {' + '.join(gnames[1:])}"
                    table, chart = self._with_chart(wide, title, step.chart, temporal=temporal, group_name=gnames[0], series=ser)
                else:
                    table, chart = self._with_chart(table, title, step.chart, temporal=temporal, group_name=gnames[0] if gnames else None)
            elif len(gnames) >= 2:
                chart_hint = {"type": "multi_group", "groups": list(gnames), "temporal": temporal}
            return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart, message=msg,
                                 chart_hint=chart_hint)

        if action == "scalar":
            a = step.args
            table, fdesc = eng.aggregate(a["values"], a["agg"], [], filter_text=a.get("filter"))
            if len(table) == 1:
                val = table["Value"].iloc[0]
                metric = str(table["Metric"].iloc[0])
                shown = "no values" if _is_na(val) else fmt_num(val)
                msg = f"{metric}: {shown}" + (f"  (where {fdesc})" if fdesc else "")
                return CommandResult(title=metric, kind="scalar", value=None if _is_na(val) else float(val), message=msg, df=table)
            title = "Key metrics"
            return CommandResult(title=title, kind="table", df=table, message=f"Computed {len(table)} metrics")

        if action == "preview":
            n = max(1, min(int(step.args.get("n", 20)), self.MAX_PREVIEW_SHEET_ROWS))
            which = step.args.get("which", "head")
            table, total = eng.preview(n, which)
            title = f"First {n} rows" if which == "head" else f"Last {n} rows"
            return CommandResult(title=title, kind="table", df=table.reset_index(drop=True), message=f"Showing {len(table):,} of {total:,} rows")

        if action == "top_rows":
            a = step.args
            table = eng.top_rows(a["n"], a["col"], a["dir"])
            title = f"Top {a['n']} rows by {a['col']}" if a["dir"] == "desc" else f"Bottom {a['n']} rows by {a['col']}"
            return CommandResult(title=title, kind="table", df=table.reset_index(drop=True),
                                 message=f"Sorted all {eng.count():,} rows by {a['col']} ({'highest' if a['dir'] == 'desc' else 'lowest'} first)")

        if action == "histogram":
            col = step.args["col"]
            if column_kind(self.df[col]) != "number":
                raise CommandError(f"Column '{col}' is not numeric - a histogram needs a numeric column.")
            table = eng.histogram(col, bins=step.args.get("bins", 10))
            title = f"Distribution of {col}"
            chart = make_chart(table, "column", title=title, x="Range", series=["Count"])
            return CommandResult(title=title, kind="chart", df=table, chart=chart, message=f"Histogram of '{col}' ({len(table)} bins)")

        if action == "scatter":
            a = step.args
            x, y = a["x"], a["y"]
            for c in (x, y):
                if column_kind(self.df[c]) != "number":
                    raise CommandError(f"Column '{c}' is not numeric - a scatter chart needs two numeric columns.")
            table = eng.scatter(x, y, limit=20000)
            if table.empty:
                raise CommandError("No rows with both values - nothing to plot.")
            title = f"{y} vs {x}"
            chart = make_chart(table, "scatter", title=title, x=x, series=[y])
            return CommandResult(title=title, kind="chart", df=table, chart=chart, message=f"Scatter plot of {y} against {x} ({len(table):,} rows)")

        if action == "filter":
            out = eng.filter(step.args["condition"])
            self._big_snapshot(f"filter: {out['desc']}")
            eng.set_current(out["view"])
            self._big_after()
            preview = out["df"].reset_index(drop=True)
            after, before, desc = out["after"], out["before"], out["desc"]
            if after == 0:
                msg = f"Kept 0 of {before:,} rows (where {desc}). The working table is now empty - use 'undo' to go back."
            else:
                msg = f"Kept {after:,} of {before:,} rows where {desc}."
                if after > len(preview):
                    msg += f" Showing first {len(preview):,} rows."
            return CommandResult(title=f"Filtered: {desc}", kind="table", df=preview, message=msg)

        if action == "sort":
            terms = step.args["terms"]
            view, label = eng.sort(terms)
            self._big_snapshot("sort")
            eng.set_current(view)
            self._big_after()
            preview = eng.query(f"SELECT * FROM {eng.current} LIMIT 50").reset_index(drop=True)
            return CommandResult(title=f"Sorted by {label}", kind="table", df=preview,
                                 message=f"Sorted {eng.count():,} rows by {label}. Showing first {len(preview)} rows in the sheet.")

        if action == "dedupe":
            cols = step.args.get("columns")
            view, before, after = eng.dedupe(cols)
            if view is None:
                return CommandResult(title="Remove duplicates", kind="text", message="No duplicate rows found - nothing removed.")
            self._big_snapshot("dedupe")
            eng.set_current(view)
            self._big_after()
            basis = f" based on {', '.join(cols)}" if cols else ""
            return CommandResult(title="Remove duplicates", kind="text",
                                 message=f"Removed {before - after:,} duplicate row(s){basis}. {after:,} rows left.")

        if action == "drop_cols":
            cols = step.args["columns"]
            view, remaining = eng.drop_cols(cols)
            self._big_snapshot("drop columns")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Drop columns", kind="text",
                                 message=f"Dropped {len(cols)} column(s): {', '.join(cols)}. Remaining: {remaining}")

        if action == "keep_cols":
            cols = step.args["columns"]
            view = eng.keep_cols(cols)
            self._big_snapshot("keep columns")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Keep columns", kind="text", message=f"Kept {len(cols)} column(s): {', '.join(cols)}")

        if action == "rename":
            old, new = step.args["old"], step.args["new"]
            if new == old:
                return CommandResult(title="Rename column", kind="text", message=f"Column is already called '{old}'.")
            view = eng.rename(old, new)
            self._big_snapshot("rename")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Rename column", kind="text", message=f"Renamed '{old}' to '{new}'.")

        if action == "fill":
            view, messages = eng.fill(step.args.get("columns"), step.args.get("how", "auto"))
            if view is not None:
                self._big_snapshot("fill missing")
                eng.set_current(view)
                self._big_after()
            msg = "\n".join(messages) if messages else "Nothing was missing - no values were filled."
            return CommandResult(title="Fill missing values", kind="text", message=msg)

        if action == "dropna":
            view, removed, scope = eng.dropna(step.args.get("columns"))
            if view is None:
                return CommandResult(title="Drop rows with missing values", kind="text", message=f"No rows had missing values in {scope}.")
            self._big_snapshot("drop missing rows")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Drop rows with missing values", kind="text",
                                 message=f"Dropped {removed:,} row(s) with missing values in {scope}. {eng.count():,} rows left.")

        if action == "replace":
            old, new = step.args["old"], step.args["new"]
            if not old:
                raise CommandError("Tell me what text to replace, e.g. 'replace \"Ltd\" with \"Limited\" in Customer'.")
            view, msg = eng.replace(old, new, step.args.get("columns"))
            if view is not None:
                self._big_snapshot("replace")
                eng.set_current(view)
                self._big_after()
            return CommandResult(title="Replace values", kind="text", message=msg)

        if action == "split":
            a = step.args
            view = eng.split(a["col"], a["delim"], a["names"])
            self._big_snapshot("split column")
            eng.set_current(view)
            self._big_after()
            d = a["delim"] if a["delim"] != " " else "space"
            return CommandResult(title="Split column", kind="text", message=f"Split '{a['col']}' by '{d}' into: {', '.join(a['names'])}.")

        if action == "merge":
            a = step.args
            view = eng.merge(a["sources"], a["new"], a["sep"])
            self._big_snapshot("merge columns")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Merge columns", kind="text",
                                 message=f"Created column '{a['new']}' by merging {', '.join(a['sources'])} with separator '{a['sep'] if a['sep'] else '(none)'}'.")

        if action == "add_column":
            a = step.args
            view = eng.add_column(a["name"], a["left"], a["op"], a["right"])
            self._big_snapshot("add column")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Add calculated column", kind="text", message=f"Added column '{a['name']}' = {a['expr_text']}.")

        if action == "convert":
            a = step.args
            view, msg = eng.convert(a["col"], a["to"])
            self._big_snapshot("convert column")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Convert column type", kind="text", message=msg)

        if action == "join":
            a = step.args
            src_path, sheet_name = self._resolve_lookup_source(a["source"], a.get("sheet"))
            try:
                right_sheets = clean_file(src_path, sheet=sheet_name)
            except Exception as exc:
                raise CommandError(f"Could not read lookup source '{src_path.name}': {exc}") from exc
            right_sheet = pick_active_sheet(right_sheets)
            right = right_sheet.df
            key_pairs: list[tuple[str, str]] = []
            for k in a["keys"]:
                try:
                    rk = resolve_column(right, k)
                except AnalysisError as exc:
                    raise CommandError(
                        f"Key column '{k}' was not found in '{src_path.name}' (sheet '{right_sheet.name}'). "
                        f"Available columns: {', '.join(map(str, right.columns))}"
                    ) from exc
                key_pairs.append((k, rk))
            rkey_names = {rk for _, rk in key_pairs}
            if a.get("columns") is not None:
                right_cols: list[str] = []
                for c in a["columns"]:
                    try:
                        rc = resolve_column(right, c)
                    except AnalysisError as exc:
                        raise CommandError(
                            f"Column '{c}' was not found in '{src_path.name}' (sheet '{right_sheet.name}'). "
                            f"Available columns: {', '.join(map(str, right.columns))}"
                        ) from exc
                    if rc not in right_cols:
                        right_cols.append(rc)
            else:
                right_cols = [str(c) for c in right.columns if str(c) not in rkey_names]
            existing = set(map(str, self.df.columns))
            add_cols = [c for c in right_cols if c not in existing]
            skipped = [c for c in right_cols if c in existing]
            source_label = f"'{src_path.name}' (sheet '{right_sheet.name}')"
            if not add_cols:
                msg = f"Nothing new to add from {source_label}: " + (
                    f"column(s) {', '.join(skipped)} already exist." if skipped else "it has no other columns."
                )
                return CommandResult(title="Join with another table", kind="text", message=msg)
            right_prep = right[[rk for _, rk in key_pairs] + add_cols].copy()
            right_prep.columns = [k for k, _ in key_pairs] + add_cols
            key_modes = []
            for k in a["keys"]:
                both_num = column_kind(self.df[k]) == "number" and column_kind(right_prep[k]) == "number"
                key_modes.append("num" if both_num else "text")
            total_left = eng.count()
            view, matched, dup_keys = eng.join(right_prep, a["keys"], add_cols, a["how"], key_modes)
            self._big_snapshot("join")
            eng.set_current(view)
            self._big_after()
            new_rows = eng.count()
            msg = f"Joined with {source_label} on {', '.join(a['keys'])}: added {', '.join(add_cols)}. Matched {matched:,} of {total_left:,} row(s)"
            if matched < total_left:
                msg += f"; {total_left - matched:,} row(s) had no match"
            if skipped:
                msg += f". Skipped column(s) that already exist: {', '.join(skipped)}"
            if dup_keys:
                msg += f". {dup_keys:,} duplicate key row(s) in the lookup table - first match used"
            msg += "."
            if a["how"] == "inner" and new_rows != total_left:
                msg += f" Inner join kept {new_rows:,} row(s)."
            return CommandResult(title="Join with another table", kind="text", message=msg)

        if action == "add_if":
            a = step.args
            view, matched = eng.add_case(a["name"], a["cond"], a["then"], a.get("else"))
            self._big_snapshot("add column")
            eng.set_current(view)
            self._big_after()
            msg = (
                f"Added column '{a['name']}' = IF {a['cond']} THEN {_lit_display(a['then'])} ELSE {_lit_display(a.get('else')) if a.get('else') is not None else '(blank)'}. "
                f"{matched:,} of {eng.count():,} row(s) matched the condition."
            )
            return CommandResult(title="Add conditional column", kind="text", message=msg)

        if action == "add_date_diff":
            a = step.args
            view = eng.add_date_diff(a["name"], a["start"], a["end"])
            self._big_snapshot("add column")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Add date difference column", kind="text",
                                 message=f"Added column '{a['name']}' = days from {a['start']} to {a['end']}.")

        if action == "add_share":
            a = step.args
            view = eng.add_share(a["name"], a["value"], a["groups"])
            self._big_snapshot("add column")
            eng.set_current(view)
            self._big_after()
            scope = f"within each {' and '.join(g[0] for g in a['groups'])}" if a["groups"] else "of the grand total"
            return CommandResult(title="Add share column", kind="text",
                                 message=f"Added column '{a['name']}' = share of {a['value']} ({scope}), in %.")

        if action == "add_running":
            a = step.args
            view = eng.add_running(a["name"], a["value"], a["order_col"])
            self._big_snapshot("add column")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Add running total column", kind="text",
                                 message=f"Added column '{a['name']}' = running total of {a['value']}, ordered by {a['order_col']}.")

        if action == "add_round":
            a = step.args
            view = eng.add_round(a["name"], a["col"], int(a["decimals"]))
            self._big_snapshot("add column")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Add rounded column", kind="text",
                                 message=f"Added column '{a['name']}' = round({a['col']}, {int(a['decimals'])}).")

        if action == "add_rank":
            a = step.args
            view = eng.add_rank(a["name"], a["col"], a["dir"])
            self._big_snapshot("add column")
            eng.set_current(view)
            self._big_after()
            order = "lowest first" if a["dir"] == "asc" else "highest first"
            return CommandResult(title="Add rank column", kind="text",
                                 message=f"Added column '{a['name']}' = rank by {a['col']} ({order}).")

        if action == "round":
            a = step.args
            view = eng.round_col(a["col"], int(a["decimals"]))
            self._big_snapshot("round column")
            eng.set_current(view)
            self._big_after()
            return CommandResult(title="Round column", kind="text",
                                 message=f"Rounded '{a['col']}' to {int(a['decimals'])} decimal place(s).")

        if action == "rank":
            a = step.args
            existing = set(map(str, self.df.columns))
            name = "Rank"
            i = 2
            while name in existing:
                name = f"Rank ({i})"
                i += 1
            view = eng.add_rank(name, a["col"], a["dir"])
            self._big_snapshot("rank")
            eng.set_current(view)
            self._big_after()
            order = "lowest first" if a["dir"] == "asc" else "highest first"
            return CommandResult(title="Rank rows", kind="text",
                                 message=f"Added column '{name}' = rank by {a['col']} ({order}).")

        if action == "growth":
            a = step.args
            table, fdesc = eng.aggregate(a["values"], a["agg"], a["groups"], filter_text=a.get("filter"))
            if table.empty:
                raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
            try:
                out = growth_table(table, a["part"], a["mode"])
            except AnalysisError as exc:
                raise CommandError(str(exc)) from exc
            gname = a["groups"][0][0]
            label = "YoY Growth" if a["mode"] == "yoy" else "Growth"
            title = f"{label}: {a['values'][0]} by {gname}"
            if fdesc:
                title += f" [where {fdesc}]"
            gvals = pd.to_numeric(out["Growth (%)"], errors="coerce").dropna()
            if len(gvals):
                msg = f"{len(out)} period(s); latest growth: {float(gvals.iloc[-1]):+.2f}%"
            else:
                msg = f"{len(out)} period(s); no comparable previous period found"
                if a["mode"] == "yoy":
                    msg += " (year-over-year needs the same period in the previous year)"
            if fdesc:
                msg += f"; filtered by: {fdesc}"
            chart = None
            if step.chart:
                out, chart = self._with_chart(out, title, step.chart, temporal=True, group_name=gname, series=["Growth (%)"])
            return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Growth (%)"])

        if action == "running_total":
            a = step.args
            table, fdesc = eng.aggregate(a["values"], a["agg"], a["groups"], filter_text=a.get("filter"))
            if table.empty:
                raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
            try:
                out = running_total_table(table)
            except AnalysisError as exc:
                raise CommandError(str(exc)) from exc
            gname = a["groups"][0][0]
            title = f"Running Total of {table.columns[1]} by {gname}"
            if fdesc:
                title += f" [where {fdesc}]"
            last = pd.to_numeric(out["Running Total"], errors="coerce").dropna()
            msg = f"{len(out)} period(s); final running total: {fmt_num(float(last.iloc[-1])) if len(last) else 'n/a'}"
            if fdesc:
                msg += f"; filtered by: {fdesc}"
            chart = None
            if step.chart:
                out, chart = self._with_chart(out, title, step.chart, temporal=True, group_name=gname, series=["Running Total"])
            return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Running Total"])

        if action == "share":
            a = step.args
            table, fdesc = eng.aggregate(a["values"], a["agg"], a["groups"], filter_text=a.get("filter"))
            if table.empty:
                raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
            try:
                out = share_of_table(table)
            except AnalysisError as exc:
                raise CommandError(str(exc)) from exc
            gnames = [g[0] for g in a["groups"]]
            title = f"Share of {table.columns[1]} by {' and '.join(gnames)}"
            if fdesc:
                title += f" [where {fdesc}]"
            top = out.iloc[0]
            msg = f"{len(out)} group(s); largest share: {', '.join(str(top[g]) for g in gnames)} ({float(top['Share (%)']):.2f}%)"
            if fdesc:
                msg += f"; filtered by: {fdesc}"
            chart = None
            if step.chart:
                out, chart = self._with_chart(out, title, step.chart, group_name=gnames[0], series=["Share (%)"])
            return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Share (%)"])

        if action == "correlation":
            a = step.args
            x, y = a["x"], a["y"]
            for c in (x, y):
                if column_kind(self.df[c]) != "number":
                    raise CommandError(f"Column '{c}' is not numeric - correlation needs two numeric columns.")
            r, n, fdesc = eng.correlation(x, y, a.get("filter"))
            if n < 3:
                raise CommandError("Correlation needs at least 3 rows where both columns have values.")
            if r is None or (isinstance(r, float) and (np.isnan(r) or np.isinf(r))):
                raise CommandError(f"Can't compute correlation: '{x}' or '{y}' has no variation.")
            return self._correlation_result(x, y, float(r), n, fdesc)

        if action == "forecast":
            a = step.args
            table, fdesc = eng.aggregate(a["values"], a["agg"], a["groups"], filter_text=a.get("filter"))
            if table.empty:
                raise CommandError("No rows match - the result is empty." + (f" (filter: {fdesc})" if fdesc else ""))
            try:
                out, info = forecast_table(table, a["part"], a["horizon"])
            except AnalysisError as exc:
                raise CommandError(str(exc)) from exc
            gname = a["groups"][0][0]
            part = a["part"]
            title = f"Forecast: {table.columns[1]} by {gname} (next {a['horizon']} {part}s)"
            if fdesc:
                title += f" [where {fdesc}]"
            fut = "; ".join(f"{lab}: {fmt_num(val)}" for lab, val in info["future"])
            msg = f"Linear trend forecast ({info['n']} periods, R² = {info['r2']:.2f}) -> next {a['horizon']}: {fut}"
            if fdesc:
                msg += f"; filtered by: {fdesc}"
            chart = None
            if step.chart:
                out, chart = self._with_chart(out, title, step.chart, temporal=True, group_name=gname, series=["Actual", "Forecast"])
            return CommandResult(title=title, kind="chart" if chart else "table", df=out, chart=chart, message=msg, chart_series=["Actual", "Forecast"])

        if action == "fuzzy_values":
            a = step.args
            cols = [str(c) for c in a["columns"]] if a.get("columns") else None
            if cols:
                for c in cols:
                    if column_kind(self.df[c]) != "text":
                        raise CommandError(f"'{c}' is not a text column - fuzzy value matching only works on text/category columns.")
            groups, notes = eng.fuzzy_groups(cols, float(a["threshold"]))
            if a.get("apply"):
                if not groups:
                    return self._fuzzy_result(groups, notes, apply=True, before_rows=eng.count())
                view, changes = eng.apply_fuzzy_groups(groups)
                self._big_snapshot("merge fuzzy values")
                eng.set_current(view)
                self._big_after()
                return self._fuzzy_result(groups, notes, apply=True, before_rows=eng.count(), changes=changes)
            return self._fuzzy_result(groups, notes, apply=False, before_rows=eng.count())

        if action == "near_dups":
            raise CommandError(
                "Near-duplicate row detection compares every pair of rows (up to 1,500 rows), so it is not available in big-file mode. "
                "Use it on a normal-size table, or filter/export a sample first. (Fuzzy value suggestions work in big-file mode.)"
            )

        if action == "pivot":
            a = step.args
            table = eng.pivot(a["value"], a["agg"], a["row"], a["col"])
            title = f"Pivot: {agg_column_name(a['agg'], a['value'])} by {a['row'][0]} and {a['col'][0]}"
            msg = f"Pivot table with {len(table):,} row(s) and {max(0, len(table.columns) - 1)} value column(s)"
            chart = None
            if step.chart:
                table, chart = self._with_chart(table, title, step.chart, group_name=str(table.columns[0]))
                msg += "; chart shows every pivot column as its own series"
            return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart, message=msg)

        if action == "all_columns_agg":
            agg = step.args.get("agg", "sum")
            label = AGG_LABEL.get(agg, agg.title())
            table = eng.all_columns_agg(agg)
            if table.empty:
                return CommandResult(title=f"All columns: {label}", kind="text",
                                     message="This table has no numeric columns to calculate.")
            table = table.rename(columns={"Value": label})
            if agg == "sum":
                grand = float(np.nansum(pd.to_numeric(table[label], errors="coerce").to_numpy(dtype=float)))
                msg = f"Total of each numeric column ({len(table)} columns). Grand total of all numeric values: {fmt_num(grand)}."
            else:
                msg = f"{label} of each {'column' if agg == 'count' else 'numeric column'} ({len(table)} columns), across {eng.count():,} rows."
            return CommandResult(title=f"Each column: {label}", kind="table", df=table, message=msg)

        if action == "all_rows_agg":
            agg = step.args.get("agg", "sum")
            if agg == "count":
                n = eng.count()
                return CommandResult(title="Row count", kind="scalar", value=float(n), message=f"Row count: {n:,}",
                                     df=pd.DataFrame({"Metric": ["Row count"], "Value": [n]}))
            val = eng.all_rows_agg(agg)
            if val is None:
                return CommandResult(title="All rows", kind="text", message="This table has no numeric columns to calculate.")
            nums = [str(c) for c in eng.schema.columns if column_kind(eng.schema[c]) == "number"]
            title = {"sum": "Grand Total", "mean": "Overall Average", "median": "Overall Median",
                     "max": "Overall Max", "min": "Overall Min", "std": "Overall Std Dev"}.get(agg, agg.title())
            if agg == "sum":
                msg = f"Total of all numeric values ({len(nums)} numeric columns, {eng.count():,} rows)."
            elif agg == "mean":
                msg = f"Average of all numeric values ({len(nums)} numeric columns, {eng.count():,} rows)."
            elif agg == "median":
                msg = f"Median of all numeric values ({len(nums)} numeric columns, {eng.count():,} rows)."
            elif agg == "max":
                msg = f"Highest numeric value in the table."
            elif agg == "min":
                msg = f"Lowest numeric value in the table."
            else:
                msg = f"Standard deviation of all numeric values ({len(nums)} numeric columns, {eng.count():,} rows)."
            return CommandResult(title=title, kind="scalar", value=val, message=msg,
                                 df=pd.DataFrame({"Metric": [title], "Value": [val]}))

        if action == "summary":
            table, insights = eng.summary()
            return CommandResult(title="Data summary", kind="summary", df=table,
                                 message="\n".join(insights) if insights else "No columns to summarise.")

        return self._run(step)


def _kind_label(s: pd.Series) -> str:
    return {"number": "number", "date": "date", "datetime": "date & time", "boolean": "yes/no", "text": "text"}.get(column_kind(s), "text")
