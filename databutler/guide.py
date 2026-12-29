"""Command builders for the web UI's point-and-click ("no typing") system.

Every function returns a normal plain-English DataButler command.  Keeping the
builders pure makes them easy to test: the test-suite executes the generated
commands against real data (normal + big-file mode).
"""

from __future__ import annotations

from typing import Any, Iterable, Sequence

AGG_WORD: dict[str, str] = {
    "sum": "total", "mean": "average", "median": "median", "max": "max", "min": "min",
    "count": "count", "std": "std",
}
AGG_CHOICES: tuple[tuple[str, str], ...] = (
    ("sum", "➕ Total (sum)"),
    ("mean", "➗ Average (mean)"),
    ("median", "📊 Median (middle value)"),
    ("max", "⬆ Max (highest)"),
    ("min", "⬇ Min (lowest)"),
    ("count", "🔢 Count (how many)"),
    ("std", "📈 Standard deviation"),
)
PERIOD_CHOICES: tuple[tuple[str, str], ...] = (
    ("month", "📅 Month"),
    ("week", "📅 Week"),
    ("day", "📅 Day"),
    ("quarter", "📅 Quarter"),
    ("year", "📅 Year"),
)
CHART_TYPES: tuple[tuple[str, str], ...] = (
    ("auto", "✨ Auto (best chart)"),
    ("bar", "▬ Bar (horizontal)"),
    ("column", "▮ Column (vertical)"),
    ("line", "📈 Line"),
    ("pie", "🥧 Pie"),
    ("doughnut", "🍩 Doughnut"),
    ("area", "🏔 Area"),
)
FILTER_OPS: tuple[tuple[str, str], ...] = (
    ("=", "= equals"),
    ("!=", "≠ not equal"),
    (">", "> greater than"),
    (">=", "≥ at least"),
    ("<", "< less than"),
    ("<=", "≤ at most"),
    ("contains", "contains text"),
    ("not contains", "does not contain"),
    ("starts with", "starts with"),
    ("ends with", "ends with"),
    ("in", "is one of (comma separated)"),
    ("not in", "is not one of (comma separated)"),
    ("is empty", "is empty / blank"),
    ("is not empty", "is not empty"),
)
EMPTY_OPS = {"is empty", "is not empty"}
FILL_MODES: tuple[tuple[str, str], ...] = (
    ("auto", "✨ Auto (best guess)"),
    ("0", "0️⃣ Fill with 0"),
    ("mean", "➗ Mean (average)"),
    ("median", "📊 Median"),
    ("mode", "👥 Mode (most common)"),
)
MATH_OPS: tuple[tuple[str, str], ...] = (
    ("+", "➕ Add (A + B)"),
    ("-", "➖ Subtract (A − B)"),
    ("*", "✖ Multiply (A × B)"),
    ("/", "➗ Divide (A ÷ B)"),
)
JOIN_HOWS: tuple[tuple[str, str], ...] = (
    ("left", "Left join (keep all my rows)"),
    ("inner", "Inner join (only matching rows)"),
    ("outer", "Outer join (keep everything)"),
)
SPLIT_DELIMS: tuple[tuple[str, str], ...] = (
    ("space", "Space"),
    ("comma", "Comma (,)"),
    ("dash", "Dash (-)"),
    ("underscore", "Underscore (_)"),
    ("slash", "Slash (/)"),
    ("semicolon", "Semicolon (;)"),
    ("pipe", "Pipe (|)"),
)
MERGE_SEPS: tuple[tuple[str, str], ...] = (
    ("space", "Space"),
    ("comma", "Comma + space (, )"),
    ("dash", "Dash (-)"),
    ("underscore", "Underscore (_)"),
    ("slash", "Slash (/)"),
    ("pipe", "Pipe ( | )"),
    ("nothing", "Nothing (join directly)"),
)
CONVERT_KINDS: tuple[tuple[str, str], ...] = (
    ("number", "🔢 Number"),
    ("date", "📅 Date"),
    ("text", "🔤 Text"),
    ("boolean", "✅ Yes/No"),
)


def q(name: str) -> str:
    """Quote a column name so spaces, commas and brackets are safe in a command."""
    return '"' + str(name).replace('"', "") + '"'


def _qval(value: str) -> str:
    return '"' + str(value).replace('"', "'") + '"'


def _num(value: float) -> str:
    f = float(value)
    if f.is_integer():
        return str(int(f))
    return f"{f:.10g}"


# ---------------------------------------------------------------------------
# Look
# ---------------------------------------------------------------------------

def summary() -> str:
    return "summary"


def columns_list() -> str:
    return "show columns"


def count_rows() -> str:
    return "how many rows"


def count_columns() -> str:
    return "how many columns"


def preview(n: int, tail: bool = False) -> str:
    n = max(1, min(int(n), 1000))
    return f"last {n} rows" if tail else f"first {n} rows"


def undo() -> str:
    return "undo"


def clear_results() -> str:
    return "clear results"


# ---------------------------------------------------------------------------
# Calculate / compare
# ---------------------------------------------------------------------------

def aggregate(agg: str, measure: str | None, groups: Sequence[str] = (), where: str | None = None) -> str:
    """Total/average/... of a column by one or more group tokens (quoted columns or period words)."""
    word = AGG_WORD.get(agg, "total")
    if measure and (agg != "count" or measure):
        cmd = f"{word} {q(measure)}"
    else:
        cmd = word
    if groups:
        cmd += " by " + ", ".join(groups)
    if where:
        cmd += f" where {where}"
    return cmd


def pivot(agg: str, measure: str, row: str, col: str) -> str:
    word = AGG_WORD.get(agg, "total")
    return f"pivot {word} {q(measure)} by {row} and {col}"


def correlation(a: str, b: str) -> str:
    return f"correlation {q(a)} and {q(b)}"


def all_columns(agg: str = "sum") -> str:
    return f"{AGG_WORD.get(agg, 'sum')} of all columns"


def all_rows(agg: str = "sum") -> str:
    return f"{AGG_WORD.get(agg, 'sum')} of all rows"


def best_seller(group: str | None = None, measure: str | None = None) -> str:
    cmd = "best selling"
    if group:
        cmd += f" {q(group)}"
    if measure:
        cmd += f" by {q(measure)}"
    return cmd


# ---------------------------------------------------------------------------
# Charts
# ---------------------------------------------------------------------------

def chart(chart_type: str, agg: str, measure: str, group: str) -> str:
    word = AGG_WORD.get(agg, "total")
    body = f"{word} {q(measure)} by {group}"
    if not chart_type or chart_type == "auto":
        return f"chart {body}"
    return f"chart {chart_type} of {body}"


def scatter(y_col: str, x_col: str) -> str:
    return f"scatter {q(y_col)} vs {q(x_col)}"


def histogram(col: str) -> str:
    return f"histogram of {q(col)}"


# ---------------------------------------------------------------------------
# Sort / top
# ---------------------------------------------------------------------------

def sort(column: str, direction: str = "asc") -> str:
    return f"sort by {q(column)} {'desc' if direction == 'desc' else 'asc'}"


def top_rows(n: int, column: str, direction: str = "desc") -> str:
    n = max(1, min(int(n), 1000))
    word = "top" if direction != "asc" else "bottom"
    return f"{word} {n} rows by {q(column)}"


def top_groups(n: int, group: str, measure: str, agg: str = "sum", direction: str = "desc") -> str:
    n = max(1, min(int(n), 100))
    word = "top" if direction != "asc" else "bottom"
    return f"{word} {n} {group} by {AGG_WORD.get(agg, 'total')} {q(measure)}"


# ---------------------------------------------------------------------------
# Filter / missing
# ---------------------------------------------------------------------------

def filter_rows(col: str, op: str, value: str = "") -> str:
    if op in EMPTY_OPS:
        return f"filter {col} {op}"
    val = str(value).strip()
    if op in {"in", "not in"}:
        # comma separated list -> [A, B, C]
        items = [p.strip() for p in val.split(",") if p.strip()]
        return f"filter {col} {op} [{', '.join(items)}]"
    return f"filter {col} {op} {_qval(val)}"


def drop_missing(cols: Sequence[str] = ()) -> str:
    if cols:
        return "drop rows with missing values in " + ", ".join(q(c) for c in cols)
    return "drop rows with missing values"


# ---------------------------------------------------------------------------
# Time & statistics
# ---------------------------------------------------------------------------

def growth(measure: str, period: str, yoy: bool = False) -> str:
    return f"{'yoy ' if yoy else ''}growth of total {q(measure)} by {period}"


def running_total(measure: str, period: str) -> str:
    return f"running total of {q(measure)} by {period}"


def share(measure: str, group: str) -> str:
    return f"share of {q(measure)} by {group}"


def forecast(measure: str, period: str, n: int = 3) -> str:
    n = max(1, min(int(n), 60))
    unit = {"month": "months", "quarter": "quarters", "week": "weeks", "day": "days", "year": "years"}.get(period, "months")
    return f"forecast {q(measure)} by {period} for next {n} {unit}"


# ---------------------------------------------------------------------------
# Math column (Excel-like)
# ---------------------------------------------------------------------------

def operand_expr(kind: str, value: Any) -> str:
    return _num(value) if kind == "num" else q(str(value))


def _operand_label(kind: str, value: Any) -> str:
    return _num(value) if kind == "num" else str(value)


def unique_name(base: str, existing: Iterable[str]) -> str:
    base = (base or "Calculated").strip()[:80] or "Calculated"
    used = {str(c).casefold() for c in existing}
    if base.casefold() not in used:
        return base
    for i in range(2, 1000):
        cand = f"{base} ({i})"
        if cand.casefold() not in used:
            return cand
    return f"{base} (copy)"


def auto_math_name(left: tuple[str, Any], op: str, right: tuple[str, Any]) -> str:
    return f"{_operand_label(*left)} {op} {_operand_label(*right)}"


def math_column(
    name: str | None,
    left: tuple[str, Any],
    op: str,
    right: tuple[str, Any],
    existing: Sequence[str] = (),
) -> str:
    """Build 'add column Name = A op B'.  Operands are ('col', name) or ('num', value)."""
    if op not in {"+", "-", "*", "/"}:
        raise ValueError(f"Unsupported math operation: {op}")
    col_name = (name or "").strip()
    if not col_name:
        col_name = unique_name(auto_math_name(left, op, right), existing)
    expr = f"{operand_expr(*left)} {op} {operand_expr(*right)}"
    return f"add column {q(col_name)} = {expr}"


def condition_expr(col: str, op: str, value: str = "") -> str:
    if op in EMPTY_OPS:
        return f"{q(col)} {op}"
    return f"{q(col)} {op} {_qval(value)}"


def if_column(name: str, col: str, op: str, value: str, then_value: str, else_value: str,
              existing: Sequence[str] = ()) -> str:
    col_name = (name or "").strip() or unique_name(f"If {col} {op} {value}", existing)
    then_lit = _qval(then_value)
    else_lit = _qval(else_value) if else_value != "" else '""'
    return f"add column {q(col_name)} = if {condition_expr(col, op, value)} then {then_lit} else {else_lit}"


def days_between(name: str, start: str, end: str, existing: Sequence[str] = ()) -> str:
    col_name = (name or "").strip() or unique_name(f"Days {start} to {end}", existing)
    return f"add column {q(col_name)} = days between {q(start)} and {q(end)}"


# ---------------------------------------------------------------------------
# Clean / fix
# ---------------------------------------------------------------------------

def dedupe(cols: Sequence[str] = ()) -> str:
    if cols:
        return "remove duplicates on " + ", ".join(q(c) for c in cols)
    return "remove duplicates"


def fill_missing(cols: Sequence[str] = (), how: str = "auto") -> str:
    how = how or "auto"
    if cols:
        return f"fill missing in {', '.join(q(c) for c in cols)} with {how}"
    return f"fill missing with {how}"


def replace_values(old: str, new: str, col: str | None = None) -> str:
    new_val = new if new != "" else "nothing"
    cmd = f"replace {_qval(old)} with {_qval(new_val)}"
    if col:
        cmd += f" in {q(col)}"
    return cmd


def round_column(col: str, decimals: int = 0) -> str:
    return f"round {q(col)} to {max(0, min(int(decimals), 10))}"


def convert_column(col: str, kind: str) -> str:
    return f"convert {q(col)} to {kind}"


def fuzzy_values(cols: Sequence[str] = (), apply: bool = False) -> str:
    verb = "merge" if apply else "find"
    cmd = f"{verb} fuzzy values"
    if cols:
        cmd += " in " + ", ".join(q(c) for c in cols)
    return cmd


def near_duplicates(remove: bool = False) -> str:
    return "remove near duplicates" if remove else "find near duplicates"


# ---------------------------------------------------------------------------
# Columns / organise
# ---------------------------------------------------------------------------

def rename_column(old: str, new: str) -> str:
    return f"rename {q(old)} to {q(new.strip())}"


def keep_columns(cols: Sequence[str]) -> str:
    return "keep columns " + ", ".join(q(c) for c in cols)


def drop_columns(cols: Sequence[str]) -> str:
    return "drop columns " + ", ".join(q(c) for c in cols)


def split_column(col: str, delim: str, new_names: Sequence[str], custom: str | None = None) -> str:
    d = q(custom) if delim == "custom" and custom else delim
    return f"split {q(col)} by {d} into {', '.join(str(n).strip() for n in new_names if str(n).strip())}"


def merge_columns(cols: Sequence[str], sep: str = "space", new_name: str = "", custom: str | None = None) -> str:
    s = q(custom) if sep == "custom" and custom else sep
    name = (new_name or "").strip() or "Merged"
    return f"merge {', '.join(q(c) for c in cols)} into {q(name)} with {s}"


def rank_column(col: str, direction: str = "desc") -> str:
    return f"rank by {q(col)} {'asc' if direction == 'asc' else 'desc'}"


# ---------------------------------------------------------------------------
# Join
# ---------------------------------------------------------------------------

def join_file(file_name: str, key: str, how: str = "left") -> str:
    how = (how or "left").lower()
    prefix = "" if how == "left" else f"{how} "
    return f"{prefix}join with {file_name} on {q(key)}"
