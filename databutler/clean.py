"""Automatic data cleaning.

The pipeline is deliberately conservative: it fixes things that are clearly
wrong (padding, sentinel values, numbers/dates stored as text, inconsistent
category spelling, duplicate rows) and *reports* everything it did instead of
silently changing numbers.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from typing import Any

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Constants / small helpers
# ---------------------------------------------------------------------------

SENTINELS = {
    "", "na", "n/a", "n.a.", "n.a", "nan", "null", "none", "nil", "-", "--", "---",
    "—", "–", "?", "??", "#n/a", "#ref!", "#value!", "#div/0!", "#num!", "#name?",
    "#null!", "#spill!", "#calc!", "<na>", "nat", "error", "err", "missing",
    "not available", "not applicable", "no data",
}

INVISIBLE = dict.fromkeys(map(ord, "\u200b\u200c\u200d\u2060\ufeff\u00ad"), None)
SPACE_CHARS = {"\u00a0": " ", "\u2007": " ", "\u202f": " ", "\u3000": " ", "\t": " "}
_WS = re.compile(r"\s+")

_CURRENCY_WORDS = r"(?:USD|BDT|EUR|GBP|INR|CAD|AUD|SGD|JPY|CNY|TK\.?|TAKA|RS\.?|US\$)"
_CURRENCY_SYMBOLS = "$€£¥₹৳₨₩₪₫฿₺₽¢"
_NUMBER_RE = re.compile(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?")
_YEAR4 = re.compile(r"(?:19|20)\d{2}")
_DATE_HINT = re.compile(r"[/\-.]|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec", re.I)

YES_VALUES = {"yes", "true", "y"}
NO_VALUES = {"no", "false", "n"}


class CleanError(Exception):
    """Raised when a cleaning operation cannot be completed."""


def clean_text(value: str) -> str:
    """Normalise whitespace and invisible characters inside a text cell."""
    s = value.translate(INVISIBLE)
    for bad, good in SPACE_CHARS.items():
        s = s.replace(bad, good)
    return _WS.sub(" ", s).strip()


def fmt_num(x: Any) -> str:
    """Compact, human friendly number formatting for reports."""
    if x is None:
        return ""
    try:
        if pd.isna(x):
            return ""
    except Exception:
        pass
    try:
        v = float(x)
    except (TypeError, ValueError):
        return str(x)
    if math.isinf(v):
        return "inf" if v > 0 else "-inf"
    if v == int(v) and abs(v) < 1e15:
        return f"{int(v):,}"
    if abs(v) >= 1000:
        return f"{v:,.2f}".rstrip("0").rstrip(".")
    if abs(v) >= 1:
        return f"{v:,.3f}".rstrip("0").rstrip(".")
    return f"{v:.4g}"


def fmt_date(v: Any, date_only: bool = True) -> str:
    """Format a date/datetime for reports (empty string for missing)."""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    try:
        ts = pd.Timestamp(v)
    except Exception:
        return str(v)
    if date_only or (ts.hour == 0 and ts.minute == 0 and ts.second == 0):
        return ts.strftime("%Y-%m-%d")
    return ts.strftime("%Y-%m-%d %H:%M")


def parse_number(v: Any) -> float | None:
    """Parse numbers written in messy ways ('$1,234.50', '(500)', '12%', '৳ 1 200')."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, np.integer)):
        return float(v)
    if isinstance(v, (float, np.floating)):
        return None if math.isnan(v) or math.isinf(v) else float(v)
    if isinstance(v, Decimal):
        return float(v)
    if not isinstance(v, str):
        return None
    s = v.strip().replace("\u2212", "-")
    if not s or len(s) > 40:
        return None
    # fast path: a plain number written with digits only ("1234.5", "-20")
    if "_" not in s and s[0] not in "($€£¥₹৳" and not s.endswith("%"):
        try:
            quick = float(s)
        except ValueError:
            quick = None
        if quick is not None:
            if math.isnan(quick) or math.isinf(quick):
                return None
            return quick
    # quick rejections for obvious non-numbers (dates, times, multi-dot codes)
    if "/" in s or ":" in s:
        return None
    if len(s) >= 10 and s[4] == "-" and s[7] == "-":
        return None
    if s.count(".") > 1 and "," not in s:
        return None
    if s.startswith("'"):
        s = s[1:].strip()
    negative = False
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1].strip()
    percent = False
    if s.endswith("%"):
        percent = True
        s = s[:-1].strip()
    s = re.sub(rf"^(?:{_CURRENCY_WORDS})\s*", "", s, flags=re.I)
    s = re.sub(rf"\s*(?:{_CURRENCY_WORDS})$", "", s, flags=re.I)
    s = s.strip().strip(_CURRENCY_SYMBOLS + " ")
    if s.startswith("+"):
        s = s[1:].strip()
    elif s.startswith("-"):
        negative = not negative
        s = s[1:].strip()
    if s.startswith("(") and s.endswith(")"):
        negative = True
        s = s[1:-1].strip()
    if s.endswith("-") and len(s) > 1:
        negative = True
        s = s[:-1].strip()
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        if re.fullmatch(r"\d{1,3}(?:,\d{2,3})+", s) or re.fullmatch(r"\d{1,3}(?:,\d{3})+", s):
            s = s.replace(",", "")
        elif re.fullmatch(r"\d+,\d{1,2}", s):
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")
    s = s.replace(" ", "").replace("_", "")
    if not _NUMBER_RE.fullmatch(s):
        return None
    try:
        num = float(s)
    except ValueError:
        return None
    if negative:
        num = -abs(num)
    if percent:
        num = num / 100.0
    return num


def _looks_like_identifier(str_values: list[str]) -> bool:
    """True for values that look numeric but should stay text (ZIPs, phone numbers, codes)."""
    raw = [str(s).strip().lstrip("'").strip() for s in str_values]
    raw = [r for r in raw if r]
    if not raw:
        return False
    if all(re.fullmatch(r"\d+", r) for r in raw):
        has_leading_zero = any(len(r) > 1 and r.startswith("0") for r in raw)
        if has_leading_zero and len({len(r) for r in raw}) <= 2:
            return True
        if max(len(r) for r in raw) >= 12:
            return True
        return False
    # phone numbers: local (01...) and international (+880...) numbers mixed together
    phone_like = [bool(re.fullmatch(r"\+?\d[\d\s\-()]{6,}", r)) for r in raw]
    if all(phone_like):
        has_local = any(r.startswith("0") and len(r) >= 9 for r in raw)
        has_intl = any(r.startswith("+") for r in raw)
        digit_lengths = {len(re.sub(r"\D", "", r)) for r in raw}
        if (has_local or has_intl) and len(digit_lengths) <= 3:
            return True
    return False


def _detect_dayfirst(date_strings: list[str]) -> bool:
    """Decide how ambiguous numeric dates like 01/05/2024 should be read."""
    saw_dayfirst = saw_monthfirst = False
    for s in date_strings:
        m = re.match(r"^\s*(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})", s)
        if not m:
            continue
        a, b = int(m.group(1)), int(m.group(2))
        if a > 12 and b <= 12:
            saw_dayfirst = True
        elif b > 12 and a <= 12:
            saw_monthfirst = True
    if saw_dayfirst and not saw_monthfirst:
        return True
    if saw_monthfirst and not saw_dayfirst:
        return False
    return True  # default: day-first (BD / UK style)


def make_naive_datetime(parsed: pd.Series) -> tuple[pd.Series, bool]:
    """Normalise parsed datetimes to tz-naive ``datetime64[ns]`` (UTC when timezone info exists).

    Excel cannot store timezones, so timestamps like ``2026-12-06 13:12:40+00:00`` are
    converted to UTC and written as plain datetimes. Returns (series, had_timezone).
    """
    had_tz = False
    if isinstance(parsed.dtype, pd.DatetimeTZDtype):
        had_tz = True
        parsed = parsed.dt.tz_convert("UTC").dt.tz_localize(None)
    elif parsed.dtype == object:
        nn = parsed.dropna()
        has_tz = False
        if len(nn):
            has_tz = bool(nn.map(lambda v: isinstance(v, (pd.Timestamp, datetime)) and v.tzinfo is not None).any())
        if has_tz:
            had_tz = True
            parsed = pd.to_datetime(parsed, errors="coerce", utc=True)
            parsed = parsed.dt.tz_convert("UTC").dt.tz_localize(None)
        else:
            parsed = pd.to_datetime(parsed, errors="coerce")
    try:
        parsed = parsed.astype("datetime64[ns]")
    except Exception:
        parsed = pd.to_datetime(parsed, errors="coerce")
        if isinstance(parsed.dtype, pd.DatetimeTZDtype):
            parsed = parsed.dt.tz_convert("UTC").dt.tz_localize(None)
    return parsed, had_tz


_TZ_SUFFIX = re.compile(r"(?:Z|[+-]\d{2}:?\d{2})$")


def _parse_date_strings(values: pd.Series) -> tuple[pd.Series, bool]:
    """Parse a string series to tz-naive datetime; returns (parsed, dayfirst_used)."""
    raw = [v for v in values.tolist() if isinstance(v, str)]
    dayfirst = _detect_dayfirst(raw)
    has_tz = any(_TZ_SUFFIX.search(v.strip()) for v in raw)
    try:
        if has_tz:
            # utc=True makes mixed offsets (+00:00, +05:00, Z, naive) parse cleanly in one step
            parsed = pd.to_datetime(values, errors="coerce", dayfirst=dayfirst, format="mixed", utc=True)
        else:
            parsed = pd.to_datetime(values, errors="coerce", dayfirst=dayfirst, format="mixed")
    except Exception:
        parsed = pd.to_datetime(values, errors="coerce", dayfirst=dayfirst)
    parsed, _had_tz = make_naive_datetime(parsed)
    return parsed, dayfirst


# ---------------------------------------------------------------------------
# Report structures
# ---------------------------------------------------------------------------

@dataclass
class ColumnProfile:
    name: str
    kind: str
    original_dtype: str
    count: int = 0
    missing: int = 0
    unique: int = 0
    stats: dict[str, Any] = field(default_factory=dict)
    top_values: list[tuple[str, int]] = field(default_factory=list)
    outliers: int = 0
    fixes: list[str] = field(default_factory=list)

    def detail(self) -> str:
        """One-line human readable summary used in the Excel report."""
        k = self.kind
        if k == "number":
            st = self.stats
            base = (
                f"min {fmt_num(st.get('min'))} | median {fmt_num(st.get('median'))} | "
                f"mean {fmt_num(st.get('mean'))} | max {fmt_num(st.get('max'))}"
            )
            if self.outliers:
                base += f" | {self.outliers} outlier(s)"
            return base
        if k in ("date", "datetime"):
            return f"{fmt_date(self.stats.get('min'), date_only=k == 'date')} to {fmt_date(self.stats.get('max'), date_only=k == 'date')}"
        if k == "boolean":
            return f"{self.stats.get('true', 0)} true / {self.stats.get('false', 0)} false"
        if k == "text":
            tops = ", ".join(f"{v} ({c})" for v, c in self.top_values[:4])
            more = f", +{self.unique - len(self.top_values[:4])} more" if self.unique > len(self.top_values[:4]) else ""
            return f"top: {tops}{more}" if tops else ""
        return ""

    @property
    def type_label(self) -> str:
        return {"number": "Number", "date": "Date", "datetime": "Date & time", "boolean": "Yes/No", "text": "Text"}.get(
            self.kind, self.kind.title()
        )


@dataclass
class CleanReport:
    sheet: str = "Data"
    rows_before: int = 0
    cols_before: int = 0
    rows_after: int = 0
    cols_after: int = 0
    duplicates_removed: int = 0
    empty_rows_removed: int = 0
    empty_cols_removed: int = 0
    missing_after: int = 0
    header_row: int | None = None
    renamed_columns: list[tuple[str, str]] = field(default_factory=list)
    changes: list[str] = field(default_factory=list)
    columns: list[ColumnProfile] = field(default_factory=list)
    insights: list[str] = field(default_factory=list)
    counters: dict[str, int] = field(default_factory=dict)
    sheet_notes: list[str] = field(default_factory=list)
    missing_before_fill: int = 0

    def bump(self, key: str, amount: int = 0) -> None:
        if amount:
            self.counters[key] = self.counters.get(key, 0) + amount

    def get(self, key: str, default: int = 0) -> int:
        return self.counters.get(key, default)

    @property
    def cells_fixed(self) -> int:
        return self.get("text_fixed") + self.get("sentinel_fixed") + self.get("number_cells") + self.get("date_cells") + self.get("category_cells") + self.get("bool_cells")

    def headline(self) -> str:
        """Short description of what was fixed."""
        bits: list[str] = []
        if self.renamed_columns:
            bits.append(f"cleaned {len(self.renamed_columns)} column name(s)")
        n = self.get("text_fixed") + self.get("sentinel_fixed")
        if n:
            bits.append(f"fixed {n:,} text cell(s)")
        if self.get("number_cells"):
            bits.append(f"converted {self.get('number_cells'):,} value(s) stored as text to numbers ({self.get('number_cols', 0)} column(s))")
        if self.get("date_cells"):
            bits.append(f"standardised {self.get('date_cells'):,} date value(s) ({self.get('date_cols', 0)} column(s))")
        if self.get("category_cells"):
            bits.append(f"merged {self.get('category_cells'):,} inconsistent spelling(s)")
        if self.get("bool_cells"):
            bits.append(f"converted {self.get('bool_cells'):,} yes/no value(s) to booleans")
        if self.get("bad_dropped"):
            bits.append(f"blanked {self.get('bad_dropped'):,} invalid value(s)")
        if self.empty_rows_removed:
            bits.append(f"removed {self.empty_rows_removed:,} empty row(s)")
        if self.empty_cols_removed:
            bits.append(f"removed {self.empty_cols_removed:,} empty column(s)")
        if self.duplicates_removed:
            bits.append(f"removed {self.duplicates_removed:,} duplicate row(s)")
        if self.get("junk_rows_removed"):
            bits.append(f"removed {self.get('junk_rows_removed'):,} total/note row(s)")
        if self.get("filled"):
            bits.append(f"filled {self.get('filled'):,} missing cell(s)")
        if not bits:
            return "Data already looks clean - no structural fixes were needed."
        return "; ".join(bits) + "."


# ---------------------------------------------------------------------------
# Column names
# ---------------------------------------------------------------------------

def _make_unique(names: list[str]) -> list[str]:
    seen: set[str] = set()
    counts: dict[str, int] = {}
    out: list[str] = []
    for nm in names:
        key = nm.casefold()
        if key not in seen:
            seen.add(key)
            counts[key] = 1
            out.append(nm)
            continue
        n = counts.get(key, 1)
        while True:
            n += 1
            cand = f"{nm} ({n})"
            if cand.casefold() not in seen:
                break
        counts[key] = n
        seen.add(cand.casefold())
        out.append(cand)
    return out


def _clean_column_names(columns: list[Any]) -> tuple[list[str], list[tuple[str, str]]]:
    cleaned: list[str] = []
    renamed: list[tuple[str, str]] = []
    for i, c in enumerate(columns):
        orig = str(c)
        s = clean_text(orig).replace("\n", " ")
        s = re.sub(r"\s+", " ", s).strip()
        if (not s) or re.fullmatch(r"(?i)unnamed:?\s*\d*", s):
            s = f"Column {i + 1}"
        s = s[:150]
        cleaned.append(s)
        if s != orig and not re.fullmatch(r"(?i)unnamed:?\s*\d*", orig.strip()):
            renamed.append((orig, s))
    unique = _make_unique(cleaned)
    final_renamed: list[tuple[str, str]] = []
    for i, (orig, new) in enumerate(zip(columns, unique)):
        if str(orig) != new:
            if not re.fullmatch(r"(?i)unnamed:?\s*\d*", str(orig).strip()):
                final_renamed.append((str(orig), new))
    return unique, final_renamed


# ---------------------------------------------------------------------------
# Per-column conversion
# ---------------------------------------------------------------------------

def _case_quality(s: str) -> int:
    """Score how 'nicely cased' a variant is: Title Case > mixed case > lower/UPPER."""
    if not isinstance(s, str) or not s:
        return 0
    if s.isupper():
        return 0
    if s.istitle():
        return 2
    if any(ch.isupper() for ch in s):
        return 1
    return 0


def _is_missing_scalar(v: Any) -> bool:
    if v is None or v is pd.NA or v is pd.NaT:
        return True
    if isinstance(v, float) and math.isnan(v):
        return True
    if isinstance(v, (np.floating,)) and np.isnan(v):
        return True
    return False


def convert_series(s: pd.Series, name: str) -> tuple[pd.Series, str, list[str], dict[str, Any]]:
    """Infer the real type of a column and convert it.

    Returns (converted series, kind, fix messages, counter deltas).
    """
    fixes: list[str] = []
    delta: dict[str, Any] = {}
    non_null = s.dropna()
    n = len(non_null)
    if n == 0:
        return s, "text", fixes, delta

    # --- already typed values coming from Excel / parquet / JSON -----------
    if pd.api.types.is_datetime64_any_dtype(s):
        vals = s.dropna()
        is_date_only = bool(((vals == vals.dt.normalize()).all()))
        out = s.dt.normalize() if is_date_only else s
        return out, ("date" if is_date_only else "datetime"), fixes, delta

    if pd.api.types.is_bool_dtype(s):
        return s.astype("boolean"), "boolean", fixes, delta

    if pd.api.types.is_numeric_dtype(s):
        return s, "number", fixes, delta

    # --- object columns -----------------------------------------------------
    kinds = non_null.map(lambda v: type(v).__name__)
    frac_datetime = kinds.isin({"datetime", "date", "Timestamp"}).mean()
    frac_bool = kinds.isin({"bool", "bool_"}).mean()
    frac_num = kinds.isin({"int", "float", "Decimal", "int64", "float64", "int32", "float32"}).mean()

    if frac_datetime == 1.0:
        out = pd.to_datetime(s, errors="coerce")
        out, had_tz = make_naive_datetime(out)
        if had_tz:
            fixes.append("Converted timezone-aware timestamps to UTC and removed the timezone (Excel has no timezones)")
        vals = out.dropna()
        is_date_only = bool(len(vals) == 0 or (vals == vals.dt.normalize()).all())
        out = out.dt.normalize() if is_date_only else out
        return out, ("date" if is_date_only else "datetime"), fixes, delta

    if frac_bool == 1.0:
        return s.astype("boolean"), "boolean", fixes, delta

    if frac_num == 1.0:
        return pd.to_numeric(s, errors="coerce").astype("float64"), "number", fixes, delta

    all_str = kinds.isin({"str"}).mean() == 1.0

    # 1) yes/no / true/false strings
    if all_str:
        low = non_null.str.strip().str.casefold()
        if low.isin(YES_VALUES | NO_VALUES).all():
            mapping = {**{k: True for k in YES_VALUES}, **{k: False for k in NO_VALUES}}
            out = s.map(lambda v: mapping.get(v.strip().casefold()) if isinstance(v, str) else v)
            out = out.astype("boolean")
            delta["bool_cells"] = n
            fixes.append(f"Converted {n} yes/no values to booleans")
            return out, "boolean", fixes, delta

    # 2) numbers (including currency, %, parenthesised negatives)
    str_vals = [str(v) for v in non_null.tolist() if isinstance(v, str)]
    if str_vals and all_str and _looks_like_identifier(str_vals):
        fixes.append("Kept as text (values look like IDs / codes / phone numbers)")
        return s, "text", fixes, delta

    parsed = non_null.map(parse_number)
    good = int(parsed.notna().sum())
    bad = n - good
    has_percent = any(isinstance(v, str) and v.strip().endswith("%") for v in non_null.tolist())
    if good > 0 and (bad == 0 or (bad / n <= 0.02 and good >= 20)):
        out = pd.Series(np.nan, index=s.index, dtype="float64")
        out.loc[non_null.index] = pd.to_numeric(non_null.map(parse_number), errors="coerce").to_numpy(dtype="float64")
        out = out.astype("float64")
        delta["number_cells"] = good
        delta["number_cols"] = 1
        if bad:
            delta["bad_dropped"] = bad
            fixes.append(f"Converted {good} values to numbers; {bad} non-numeric value(s) left blank")
        else:
            fixes.append(f"Converted {n} value(s) to numbers" + (" (percentages -> decimals)" if has_percent else ""))
        if has_percent:
            fixes.append("Percentages were converted to decimals (50% -> 0.5)")
        return out, "number", fixes, delta

    # 3) dates (strings and native date cells can be mixed in one column)
    if all_str or frac_datetime + (kinds.isin({"str"}).sum() / n) >= 0.95:
        def _as_date_text(v: Any) -> Any:
            if isinstance(v, str):
                return v
            if isinstance(v, (pd.Timestamp, datetime, date)):
                ts = pd.Timestamp(v)
                if ts.hour == 0 and ts.minute == 0 and ts.second == 0:
                    return ts.strftime("%Y-%m-%d")
                return ts.strftime("%Y-%m-%d %H:%M:%S")
            return None

        strs = non_null.map(_as_date_text)
        hint_ratio = strs.map(lambda v: bool(v and _YEAR4.search(v) and _DATE_HINT.search(v))).mean()
        if hint_ratio >= 0.8:
            raw_strs = strs.dropna().astype(str)
            has_tz_hint = bool(raw_strs.str.contains(r"(?:Z|[+-]\d{2}:?\d{2})$", regex=True).any())
            parsed_dt, dayfirst = _parse_date_strings(strs)
            total = len(parsed_dt)
            good_dt = int(parsed_dt.notna().sum())
            if good_dt >= 1 and good_dt / total >= 0.8:
                out = pd.Series(pd.NaT, index=s.index, dtype="datetime64[ns]")
                out.loc[parsed_dt.index] = parsed_dt
                vals = out.dropna()
                is_date_only = bool(len(vals) == 0 or (vals == vals.dt.normalize()).all())
                out = out.dt.normalize() if is_date_only else out
                delta["date_cells"] = good_dt
                delta["date_cols"] = 1
                if has_tz_hint:
                    fixes.append("Converted timezone-aware timestamps to UTC and removed the timezone (Excel has no timezones)")
                if total - good_dt:
                    delta["bad_dropped"] = total - good_dt
                    fixes.append(f"Standardised {good_dt} date value(s) to one consistent format; {total - good_dt} unreadable value(s) left blank")
                else:
                    fixes.append(f"Standardised {n} date value(s) to one consistent format")
                return out, ("date" if is_date_only else "datetime"), fixes, delta

    # 4) boolean strings with mixed case handled above; anything else = text
    if all_str:
        vals = s.dropna()
        keys = vals.map(lambda x: x.casefold())
        if keys.nunique() < vals.nunique():
            tmp = pd.DataFrame({"raw": vals.to_numpy(), "key": keys.to_numpy()})
            grp = tmp.groupby(["key", "raw"]).size().reset_index(name="n")
            grp["case_q"] = grp["raw"].map(_case_quality)
            grp = grp.sort_values(["key", "case_q", "n", "raw"], ascending=[True, False, False, True])
            chosen = grp.drop_duplicates("key").set_index("key")["raw"]
            mapped = keys.map(chosen)
            changed = mapped.to_numpy() != vals.to_numpy()
            n_changed = int(changed.sum())
            if n_changed:
                out = s.copy()
                out.loc[vals.index] = mapped.to_numpy()
                s = out
                delta["category_cells"] = n_changed
                fixes.append(f"Merged {n_changed} spelling variant(s) into consistent category names")
    return s, "text", fixes, delta


# ---------------------------------------------------------------------------
# Fill missing
# ---------------------------------------------------------------------------

def fill_missing_values(df: pd.DataFrame, how: str, columns: list[str] | None = None) -> tuple[pd.DataFrame, list[str]]:
    """Fill missing values. ``how`` is mean/median/mode/zero/auto/drop or a constant."""
    df = df.copy()
    changes: list[str] = []
    how_raw = (how or "").strip()
    how_low = how_raw.casefold()
    targets = list(columns) if columns else list(df.columns)
    missing_cols = [c for c in targets if c not in df.columns]
    if missing_cols:
        raise CleanError(f"Column(s) not found: {', '.join(missing_cols)}")
    if not targets:
        return df, ["No columns to fill."]

    if how_low in {"drop", "drop rows", "remove"}:
        before = len(df)
        df = df.dropna(subset=targets, how="any").reset_index(drop=True)
        changes.append(f"Dropped {before - len(df)} row(s) with missing values in {', '.join(targets)}")
        return df, changes

    if how_low == "keep":
        return df, []

    from .analyze import resolve_column  # local import to avoid a cycle

    for col in targets:
        s = df[col]
        n_missing = int(s.isna().sum())
        if n_missing == 0:
            continue
        kind = column_kind(s)
        strategy = how_low
        if strategy == "auto":
            strategy = "median" if kind == "number" else "mode"
        if strategy in {"mean", "median", "zero"} and kind != "number":
            changes.append(f"Skipped '{col}': '{how_low}' only applies to numeric columns")
            continue
        fill_val: Any
        if strategy == "mean":
            fill_val = s.mean()
        elif strategy == "median":
            fill_val = s.median()
        elif strategy == "zero":
            fill_val = 0
        elif strategy == "mode":
            modes = s.dropna().mode()
            if modes.empty:
                changes.append(f"Skipped '{col}': no value available to fill with")
                continue
            fill_val = modes.iloc[0]
        else:
            # constant value, parsed according to the column type
            fill_val = how_raw.strip().strip("'\"")
            if kind == "number":
                parsed = parse_number(fill_val)
                if parsed is None:
                    changes.append(f"Skipped '{col}': '{fill_val}' is not a number")
                    continue
                fill_val = parsed
            elif kind in {"date", "datetime"}:
                try:
                    fill_val = pd.to_datetime(fill_val, dayfirst=True)
                except Exception:
                    changes.append(f"Skipped '{col}': '{fill_val}' is not a valid date")
                    continue

        if kind == "number":
            filled = s.fillna(fill_val).astype("float64")
            # keep integers tidy when possible
            if np.allclose(filled.dropna() % 1, 0):
                df[col] = filled
            else:
                df[col] = filled
        elif kind in {"date", "datetime"}:
            df[col] = s.fillna(pd.Timestamp(fill_val))
        elif kind == "boolean":
            df[col] = s.fillna(bool(fill_val)).astype("boolean")
        else:
            df[col] = s.fillna(str(fill_val))
        if strategy in {"mean", "median", "mode", "zero"}:
            label = {"mean": "the mean", "median": "the median", "mode": "the most frequent value", "zero": "0"}[strategy]
            extra = f" ({fmt_num(fill_val) if kind == 'number' else fill_val})"
        else:
            label = f"'{fill_val}'"
            extra = ""
        changes.append(f"Filled {n_missing} missing value(s) in '{col}' with {label}{extra}")
    return df, changes


# ---------------------------------------------------------------------------
# Profiling
# ---------------------------------------------------------------------------

def column_kind(s: pd.Series) -> str:
    if pd.api.types.is_bool_dtype(s):
        return "boolean"
    if pd.api.types.is_datetime64_any_dtype(s):
        vals = s.dropna()
        if len(vals) == 0 or bool((vals == vals.dt.normalize()).all()):
            return "date"
        return "datetime"
    if pd.api.types.is_numeric_dtype(s):
        return "number"
    return "text"


def profile_column(s: pd.Series, name: str, original_dtype: str = "") -> ColumnProfile:
    kind = column_kind(s)
    non_null = s.dropna()
    prof = ColumnProfile(
        name=name,
        kind=kind,
        original_dtype=original_dtype or str(s.dtype),
        count=int(len(non_null)),
        missing=int(s.isna().sum()),
        unique=int(non_null.nunique()),
    )
    if kind == "number":
        v = pd.to_numeric(non_null, errors="coerce").dropna().astype(float)
        if len(v):
            q1, med, q3 = v.quantile(0.25), v.median(), v.quantile(0.75)
            iqr = q3 - q1
            if iqr > 0:
                prof.outliers = int(((v < q1 - 1.5 * iqr) | (v > q3 + 1.5 * iqr)).sum())
            prof.stats = {
                "min": float(v.min()), "q1": float(q1), "median": float(med), "q3": float(q3),
                "max": float(v.max()), "mean": float(v.mean()), "std": float(v.std(ddof=1)) if len(v) > 1 else 0.0,
                "sum": float(v.sum()),
            }
    elif kind in ("date", "datetime"):
        v = non_null.dropna()
        if len(v):
            prof.stats = {"min": v.min(), "max": v.max(), "date_only": kind == "date"}
    elif kind == "boolean":
        prof.stats = {"true": int((non_null == True).sum()), "false": int((non_null == False).sum())}  # noqa: E712
    else:
        vc = non_null.astype(str).value_counts().head(5)
        prof.top_values = [(str(k), int(v)) for k, v in vc.items()]
    return prof


def _build_insights(df: pd.DataFrame, profiles: list[ColumnProfile], rep: CleanReport) -> list[str]:
    insights: list[str] = []
    for p in profiles:
        if p.kind == "number" and p.count:
            st = p.stats
            line = (
                f"{p.name}: numeric, {p.count:,} values - min {fmt_num(st['min'])}, median {fmt_num(st['median'])}, "
                f"mean {fmt_num(st['mean'])}, max {fmt_num(st['max'])}"
            )
            if p.outliers:
                line += f", {p.outliers} high/low outlier(s) (IQR rule - reported, not removed)"
            insights.append(line)
        elif p.kind in ("date", "datetime") and p.count:
            date_only = p.kind == "date"
            insights.append(
                f"{p.name}: {p.type_label.lower()}, {p.count:,} values from {fmt_date(p.stats['min'], date_only)} to {fmt_date(p.stats['max'], date_only)}"
            )
        elif p.kind == "text" and p.count:
            if 1 < p.unique <= 15:
                tops = ", ".join(f"{v} ({c})" for v, c in p.top_values[:4])
                insights.append(f"{p.name}: text category, {p.unique} unique values, top: {tops}")
            elif p.unique == 1:
                insights.append(f"{p.name}: text, only one value ('{p.top_values[0][0] if p.top_values else ''}')")
            else:
                insights.append(f"{p.name}: text, {p.unique:,} unique values out of {p.count:,}")
        elif p.kind == "boolean" and p.count:
            insights.append(f"{p.name}: yes/no, {p.stats['true']:,} true and {p.stats['false']:,} false")
        if p.missing:
            share = p.missing / max(1, p.count + p.missing) * 100
            insights.append(f"{p.name}: {p.missing:,} missing value(s) ({share:.1f}% of column)")
    return insights


_TOTAL_LABEL = re.compile(r"^(?:grand\s+|sub\s*)?totals?\s*:?$|^sum\s*:?$|^subtotal\s*:?$", re.I)
_NOTE_WORDS = ("source", "note", "prepared", "generated", "report", "comment", "remark", "disclaimer", "confidential")


def _drop_summary_rows(work: pd.DataFrame) -> tuple[pd.DataFrame, int, int]:
    """Detect and drop 'Total' rows and footnote rows at the bottom of a table."""
    n_rows, n_cols = work.shape
    if n_cols < 2 or n_rows == 0:
        return work, 0, 0
    drop_idx: list[Any] = []
    n_total = n_note = 0
    max_cells = max(3, n_cols // 3 + 1)
    for pos in range(n_rows):
        row = work.iloc[pos]
        nn = row.notna()
        k = int(nn.sum())
        if k == 0 or k > max_cells:
            continue
        labels = [v.strip() for v in row.tolist() if isinstance(v, str)]
        if pos >= n_rows * 0.5 and any(_TOTAL_LABEL.match(lbl) for lbl in labels):
            idx = work.index[pos]
            drop_idx.append(idx)
            n_total += 1
            continue
        if k == 1 and pos >= n_rows * 0.6:
            val = row[nn].iloc[0]
            if isinstance(val, str):
                low = val.casefold()
                words = len(low.split())
                if words >= 4 or ":" in low or low.startswith(_NOTE_WORDS):
                    drop_idx.append(work.index[pos])
                    n_note += 1
    if not drop_idx:
        return work, 0, 0
    return work.drop(index=drop_idx).reset_index(drop=True), n_total, n_note


# ---------------------------------------------------------------------------
# Main entry points
# ---------------------------------------------------------------------------

def clean_dataframe(
    df: pd.DataFrame,
    *,
    sheet_name: str = "Data",
    header_row: int | None = None,
    fill_missing: str = "keep",
    sheet_notes: list[str] | None = None,
) -> tuple[pd.DataFrame, CleanReport]:
    """Run the automatic cleaning pipeline on a raw table."""
    rows_before, cols_before = df.shape
    rep = CleanReport(
        sheet=sheet_name,
        rows_before=int(rows_before),
        cols_before=int(cols_before),
        header_row=header_row,
        sheet_notes=list(sheet_notes or []),
    )
    work = df.copy()
    work.columns = [str(c) for c in work.columns]

    # 1) column names
    names, renamed = _clean_column_names(list(work.columns))
    work.columns = names
    rep.renamed_columns = renamed
    if renamed:
        rep.changes.append(f"Cleaned {len(renamed)} column name(s): " + "; ".join(f"'{a}' -> '{b}'" for a, b in renamed[:8]) + (" ..." if len(renamed) > 8 else ""))

    # 2) text normalisation + sentinel -> missing
    text_fixed = 0
    sentinel_fixed = 0
    for col in work.columns:
        s = work[col]
        if s.dtype != object:
            continue
        new_vals: list[Any] = []
        changed = 0
        sentinels = 0
        for v in s.tolist():
            if isinstance(v, str):
                t = clean_text(v)
                if t != v:
                    changed += 1
                if t == "" or t.casefold() in SENTINELS:
                    new_vals.append(np.nan)
                    sentinels += 1
                else:
                    new_vals.append(t)
            else:
                new_vals.append(v)
        if changed or sentinels:
            work[col] = pd.Series(new_vals, index=s.index, dtype=object)
        text_fixed += changed
        sentinel_fixed += sentinels
    if text_fixed:
        rep.bump("text_fixed", text_fixed)
        rep.changes.append(f"Trimmed / cleaned whitespace and invisible characters in {text_fixed:,} text cell(s)")
    if sentinel_fixed:
        rep.bump("sentinel_fixed", sentinel_fixed)
        rep.changes.append(f"Treated {sentinel_fixed:,} placeholder value(s) (N/A, blank, '-', 'null', ...) as missing")

    # drop columns that are completely empty
    empty_cols = [c for c in work.columns if work[c].isna().all()]
    if empty_cols:
        work = work.drop(columns=empty_cols)
        rep.empty_cols_removed = len(empty_cols)
        rep.changes.append(f"Removed {len(empty_cols)} empty column(s): {', '.join(map(str, empty_cols))}")

    # drop "Grand Total" style summary rows and footnote rows at the bottom
    work, junk_total, junk_note = _drop_summary_rows(work)
    if junk_total or junk_note:
        rep.bump("junk_rows_removed", junk_total + junk_note)
        parts = []
        if junk_total:
            parts.append(f"{junk_total} total/subtotal row(s)")
        if junk_note:
            parts.append(f"{junk_note} footnote row(s)")
        rep.changes.append("Removed " + " and ".join(parts) + " from the bottom of the table")

    # drop rows that are completely empty
    mask_empty_rows = work.isna().all(axis=1)
    if mask_empty_rows.any():
        rep.empty_rows_removed = int(mask_empty_rows.sum())
        work = work.loc[~mask_empty_rows].reset_index(drop=True)
        rep.changes.append(f"Removed {rep.empty_rows_removed:,} empty row(s)")

    # 3) type inference / conversion
    converted_cols: list[pd.Series] = []
    profiles: list[ColumnProfile] = []
    for col in work.columns:
        s = work[col]
        orig_dtype = str(s.dtype)
        out, kind, fixes, delta = convert_series(s, col)
        converted_cols.append(pd.Series(out, index=work.index, name=col))
        for k, v in delta.items():
            rep.bump(k, int(v))
        prof = ColumnProfile(name=col, kind=kind, original_dtype=orig_dtype, fixes=fixes)
        profiles.append(prof)
        for f in fixes:
            rep.changes.append(f"'{col}': {f}")
    work = pd.concat(converted_cols, axis=1) if converted_cols else work

    # 4) duplicate rows (after normalisation, so 'Dhaka'/'dhaka' duplicates are caught)
    dup_mask = work.duplicated(keep="first")
    if dup_mask.any():
        rep.duplicates_removed = int(dup_mask.sum())
        work = work.loc[~dup_mask].reset_index(drop=True)
        rep.changes.append(f"Removed {rep.duplicates_removed:,} exact duplicate row(s)")

    # 5) optional missing-value fill
    rep.missing_before_fill = int(work.isna().sum().sum())
    if fill_missing and fill_missing.casefold() != "keep":
        work, fill_changes = fill_missing_values(work, fill_missing)
        filled = rep.missing_before_fill - int(work.isna().sum().sum())
        rep.bump("filled", filled)
        rep.changes.extend(fill_changes)

    # 6) final profiles and insights
    final_profiles: list[ColumnProfile] = []
    fixes_by_name = {p.name: p.fixes for p in profiles}
    for col in work.columns:
        p = profile_column(work[col], col)
        p.fixes = fixes_by_name.get(col, [])
        final_profiles.append(p)
    rep.columns = final_profiles
    rep.rows_after = int(work.shape[0])
    rep.cols_after = int(work.shape[1])
    rep.missing_after = int(work.isna().sum().sum())
    rep.insights = _build_insights(work, final_profiles, rep)
    return work.reset_index(drop=True), rep


def clean_table(sheet, *, fill_missing: str = "keep") -> tuple[pd.DataFrame, CleanReport]:
    """Clean a :class:`databutler.ingest.SheetData` object."""
    df = sheet.df
    cleaned, rep = clean_dataframe(
        df,
        sheet_name=sheet.name,
        header_row=sheet.header_row,
        fill_missing=fill_missing,
        sheet_notes=sheet.notes,
    )
    if sheet.header_row is not None:
        rep.changes.insert(0, f"Header row detected automatically at {sheet.header_label or ('row ' + str(sheet.header_row + 1))}")
    return cleaned, rep


@dataclass
class CleanedSheet:
    """One cleaned table plus the report describing what was fixed."""

    name: str
    df: pd.DataFrame
    report: CleanReport
    raw: Any = None


def clean_file(path: str | Path, *, sheet: str | None = None, fill_missing: str = "keep") -> list[CleanedSheet]:
    """Read a file (Excel/CSV/JSON/Parquet) and auto-clean every sheet."""
    from .ingest import read_file

    sheets = read_file(path, sheet=sheet)
    out: list[CleanedSheet] = []
    for sd in sheets:
        cleaned, rep = clean_table(sd, fill_missing=fill_missing)
        out.append(CleanedSheet(name=sd.name, df=cleaned, report=rep, raw=sd))
    return out


def pick_active_sheet(sheets: list[CleanedSheet]) -> CleanedSheet:
    """Choose the main data sheet: the one with the most cells."""
    if not sheets:
        raise CleanError("The file contains no sheets.")
    return max(sheets, key=lambda s: (s.df.shape[0] * s.df.shape[1], s.df.shape[0]))
