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
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from . import analyze as an
from .analyze import (
    AGG_LABEL, AmbiguousColumn, AnalysisError, ColumnNotFound, _COND_RE, agg_column_name, aggregate, apply_filter,
    date_part_series, histogram, make_chart, parse_group_term, pie_reduce, pivot_summary, resolve_column,
    scalar_table, sort_values,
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


COMMAND_HELP = """\
Things you can type (plain English, no special syntax needed):

  LOOK AT THE DATA
    summary                      overview, column types and auto insights
    show columns                 list columns with their detected types
    show                         preview the first rows

  ASK QUESTIONS
    total sales by region        sum of a numeric column per group
    average price per category   mean / median / max / min / count / std
    sales by month               automatic date grouping (year, quarter, month, week)
    total sales where region = Dhaka and year = 2024
    top 5 customers by sales     top / bottom N groups
    top 10 rows by sales         preview the biggest rows
    how many rows                row count

  CHARTS (saved into the Excel report)
    chart total sales by region
    chart bar of total sales by region
    plot line of sales by month
    pie chart of sales by region
    histogram of unit price
    scatter sales vs profit
    chart it                     chart the previous result

  ORGANISE / FIX
    remove duplicates            remove duplicates on Customer ID
    drop rows with missing values
    fill missing in Sales with 0 | median | mean | mode
    drop columns Notes, Payment Status
    keep columns Region, Sales
    rename "Order Date" to Date
    replace "Dhaka " with "Dhaka" in Region
    split "Full Name" by space into First, Last
    merge First and Last into "Full Name" with space
    add column Profit = Sales - Cost
    convert Sales to number
    sort by sales desc
    filter region = Dhaka and sales > 1000
    pivot total sales by region and month

  OTHER
    save as result.xlsx          save the workbook (Summary + data + results + charts)
    export to result.csv         export the current working table only
    undo                         undo the last change
    clear results                forget previous answers
    help                         show this list
"""


# ---------------------------------------------------------------------------
# Text helpers
# ---------------------------------------------------------------------------

def _prep_text(text: str) -> str:
    t = str(text).replace("\u00a0", " ").strip()
    t = re.sub(r"\s+", " ", t)
    if t.endswith("?"):
        t = t[:-1].strip()
    if t.endswith(".") and not t.endswith(".."):
        t = t[:-1].strip()
    return t


_POLITE = re.compile(
    r"^(?:(?:please|pls|kindly|now|ok|okay|hey|hi|hello)\b[\s,]*|"
    r"(?:can|could|would|will)\s+you(?:\s+please)?\b[\s,]*|"
    r"help\s+me(?:\s+to)?\b[\s,]*|"
    r"i(?:'d| would)\s+like\s+to\b[\s,]*|"
    r"i\s+(?:want|need)\s+to\b[\s,]*|"
    r"let(?:'s| us)\b[\s,]*)",
    re.I,
)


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

def _resolve_column_list(df: pd.DataFrame, phrase: str) -> list[str]:
    p = phrase.strip()
    if "," not in p:
        try:
            return [resolve_column(df, p)]
        except AmbiguousColumn:
            pass
        except ColumnNotFound:
            pass
    parts = _split_and_list(p)
    cols: list[str] = []
    for part in parts:
        c = resolve_column(df, part)
        if c not in cols:
            cols.append(c)
    if not cols:
        raise ColumnNotFound(f"No columns found in '{phrase}'.")
    return cols


def _resolve_value_cols(df: pd.DataFrame, phrase: str) -> list[str]:
    p = re.sub(r"^(?:the\s+)", "", phrase.strip(), flags=re.I)
    if "," not in p:
        try:
            return [resolve_column(df, p)]
        except AmbiguousColumn:
            parts = _split_and_list(p)
            if len(parts) == 1:
                raise
        except ColumnNotFound:
            parts = _split_and_list(p)
            if len(parts) == 1:
                raise
    else:
        parts = _split_and_list(p)
    cols: list[str] = []
    for part in parts:
        c = resolve_column(df, part)
        if c not in cols:
            cols.append(c)
    return cols


def _resolve_group_terms(df: pd.DataFrame, phrase: str) -> list[tuple[str, pd.Series, bool]]:
    p = phrase.strip()
    try:
        return [parse_group_term(df, p)]
    except AmbiguousColumn:
        pass
    except ColumnNotFound:
        pass
    parts = _split_and_list(p)
    if len(parts) <= 1:
        return [parse_group_term(df, p)]
    return [parse_group_term(df, part) for part in parts]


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
_RE_HEAD_N = re.compile(r"^(?:show\s+|preview\s+|display\s+)?(?:the\s+)?(?:first|top)\s+(?P<n>\d+)\s+(?:rows?|records?|entries?)$", re.I)
_RE_TAIL_N = re.compile(r"^(?:show\s+|preview\s+|display\s+)?(?:the\s+)?(?:last|final)\s+(?P<n>\d+)\s+(?:rows?|records?|entries?)$", re.I)
_RE_HEADTAIL = re.compile(r"^(?P<w>head|tail)(?:\s+(?P<n>\d+))?$", re.I)
_RE_SHOW_N = re.compile(r"^(?:show|view|preview|display)\s+(?:me\s+)?(?:the\s+)?(?P<n>\d+)\s+(?:rows?|records?|entries?)$", re.I)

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
    r"^(?:add|create)\s+(?:a\s+)?(?:new\s+)?column\s+(?:called\s+|named\s+)?(?P<name>.+?)\s*(?:=|as)\s*(?P<expr>.+)$",
    re.I,
)
_RE_CONVERT = re.compile(
    r"^convert\s+(?:the\s+)?(?:column\s+)?(?P<col>.+?)\s+(?:to|into)\s+(?P<kind>number|numeric|date|datetime|text|string|boolean|yes/no)$",
    re.I,
)
_RE_PIVOT = re.compile(
    r"^(?:make\s+|create\s+|build\s+|show\s+)?(?:a\s+|me\s+)?pivot(?:\s+table)?\s*[:\-]?\s*(?:(?:of|for)\s+)?"
    r"(?:(?P<agg>total|sum|average|avg|mean|count|max|max|min|median)\s+(?:of\s+)?)?"
    r"(?P<val>.+?)\s+by\s+(?P<rows>.+?)\s+(?:and|across|with|,)\s+(?P<cols>.+)$",
    re.I,
)
_RE_SORT = re.compile(
    r"^(?:sort|order)(?:\s+(?:the\s+)?(?:rows?|data|table|values?|records?|everything))?(?:\s+by)?\s+(?P<rest>.+)$",
    re.I,
)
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
_RE_WHERE_SPLIT = re.compile(r"\s+where\s+(?P<cond>.+)$", re.I)
_RE_COND_FALLBACK = re.compile(r"^.+(?:=|==|!=|<>|>=|<=|>|<|\bis\b|\bcontains\b|\bin\b)\s*\S+.*$", re.I)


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


def parse_command(text: str, df: pd.DataFrame) -> Step:
    """Parse one command (no ';') into a Step."""
    raw = str(text)
    t = _prep_text(raw)
    t = _strip_polite(t)
    if not t:
        raise ParseError("Please type a command. Type 'help' to see examples.")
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
        if step.action == "aggregate":
            step.chart = want_chart
        elif step.action == "scalar":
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
        expr = m.group("expr").strip()
        me = re.match(r"^(?P<l>.+?)\s+(?P<op>[+\-*/])\s+(?P<r>.+)$", expr) or re.match(r"^(?P<l>[^+\-*/]+?)(?P<op>[+\-*/])(?P<r>.+)$", expr)
        if not me:
            raise ParseError("Calculation syntax: 'add column Profit = Sales - Cost' (supports + - * /).")
        def operand(o: str) -> tuple[str, Any]:
            o = o.strip().strip("()")
            num = parse_number(o)
            if num is not None:
                return ("num", num)
            return ("col", resolve_column(df, o))
        return Step("add_column", {"name": name, "left": operand(me.group("l")), "op": me.group("op"), "right": operand(me.group("r")),
                                   "expr_text": expr}, raw=raw)
    m = _RE_CONVERT.match(t)
    if m:
        col = resolve_column(df, m.group("col"))
        kind = m.group("kind").casefold()
        kind = {"numeric": "number", "string": "text", "yes/no": "boolean"}.get(kind, kind)
        return Step("convert", {"col": col, "to": kind}, raw=raw)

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
    m = _RE_SORT.match(t)
    if m:
        rest = m.group("rest").strip().rstrip(".")
        terms: list[list[Any]] = []
        for piece in rest.split(","):
            piece = piece.strip()
            if not piece:
                continue
            mt = re.match(r"^(?P<col>.+?)(?:\s+(?P<dir>asc|ascending|desc|descending))?$", piece, re.I)
            if not mt:
                continue
            col = resolve_column(df, mt.group("col"))
            d = mt.group("dir")
            direction = None
            if d:
                direction = "asc" if d.casefold().startswith("asc") else "desc"
            terms.append([col, direction])
        if not terms:
            raise ParseError("Sort syntax: 'sort by sales desc' or 'sort by region, sales desc'.")
        return Step("sort", {"terms": terms}, raw=raw)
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
    if _RE_COUNT_ROWS.match(t):
        return Step("aggregate", {"values": [], "agg": "count", "groups": [], "filter": None, "limit": None, "sort_dir": None, "top_label": None}, raw=raw)

    q = _strip_question(t)
    filter_text: str | None = None
    mw = _RE_WHERE_SPLIT.search(q)
    if mw:
        filter_text = mw.group("cond").strip()
        q = q[: mw.start()].strip()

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

    # a bare condition such as "region = Dhaka"
    if _COND_RE.match(t) and filter_text is None:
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
        if action == "pivot":
            return self._exec_pivot(step)
        if action == "summary":
            table, insights = describe_dataframe(self.df)
            msg = "\n".join(insights) if insights else "No columns to summarise."
            return CommandResult(title="Data summary", kind="summary", df=table, message=msg)
        if action == "columns":
            lines = [f"{i + 1}. {c}  ({_kind_label(self.df[c])})" for i, c in enumerate(self.df.columns)]
            return CommandResult(title="Columns", kind="text",
                                 message=f"{len(self.df.columns)} columns, {len(self.df):,} rows:\n" + "\n".join(lines))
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
                    temporal: bool = False, group_name: str | None = None) -> tuple[pd.DataFrame, dict[str, Any]]:
        ctype = _chart_kind(chart_req, temporal=temporal, nrows=len(table))
        if ctype in {"pie", "doughnut"}:
            if len(table.columns) < 2:
                raise CommandError("Pie charts need a category column and a numeric column.")
            xcol = group_name if group_name and group_name in table.columns else str(table.columns[0])
            ycols = [c for c in table.columns if c != xcol]
            if not ycols:
                raise CommandError("Pie charts need a numeric column to show.")
            table = pie_reduce(table, xcol, ycols[0])
        chart = make_chart(table, ctype, title=title)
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
        chart = None
        if step.chart:
            temporal = any(is_t for *_, is_t in groups)
            table, chart = self._with_chart(table, title, step.chart, temporal=temporal, group_name=gnames[0] if gnames else None)
        return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart, message=msg)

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
        first_col = table.columns[0]
        temporal = pd.api.types.is_datetime64_any_dtype(table[first_col]) or str(first_col).casefold() in {"month", "year", "quarter", "week", "day"}
        table, chart = self._with_chart(table, title, step.chart, temporal=temporal, group_name=str(first_col))
        return CommandResult(title=f"{title} (chart)", kind="chart", df=table, chart=chart,
                             message=f"Chart built from previous result: {prev.title}")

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
        return CommandResult(title=title, kind="table", df=table,
                             message=f"Pivot table with {len(table):,} row(s) and {max(0, len(table.columns) - 1)} value column(s)")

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
        if action in {"help", "columns", "clear", "chart_last", "save", "undo"}:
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
            chart = None
            if step.chart:
                temporal = any(is_t for *_, is_t in groups)
                table, chart = self._with_chart(table, title, step.chart, temporal=temporal, group_name=gnames[0] if gnames else None)
            return CommandResult(title=title, kind="chart" if chart else "table", df=table, chart=chart, message=msg)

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

        if action == "pivot":
            a = step.args
            table = eng.pivot(a["value"], a["agg"], a["row"], a["col"])
            title = f"Pivot: {agg_column_name(a['agg'], a['value'])} by {a['row'][0]} and {a['col'][0]}"
            return CommandResult(title=title, kind="table", df=table,
                                 message=f"Pivot table with {len(table):,} row(s) and {max(0, len(table.columns) - 1)} value column(s)")

        if action == "summary":
            table, insights = eng.summary()
            return CommandResult(title="Data summary", kind="summary", df=table,
                                 message="\n".join(insights) if insights else "No columns to summarise.")

        return self._run(step)


def _kind_label(s: pd.Series) -> str:
    return {"number": "number", "date": "date", "datetime": "date & time", "boolean": "yes/no", "text": "text"}.get(column_kind(s), "text")
