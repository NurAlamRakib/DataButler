"""Fuzzy helpers: near-duplicate category values and near-duplicate rows.

Everything here is *advisory by default*: suggestions are only applied when the
user explicitly runs a ``merge ...`` / ``remove ...`` command, so clean data is
never changed behind the user's back.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from typing import Any

import numpy as np
import pandas as pd

from .clean import column_kind

DEFAULT_VALUE_THRESHOLD = 0.85
DEFAULT_ROW_THRESHOLD = 0.80
MAX_FUZZY_VALUES = 1500
MAX_NEAR_DUP_ROWS = 1500
MAX_PAIR_ROWS = 200


def _norm(s: Any) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(s).casefold()).strip()


def _compact(s: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(s).casefold())


def _digits(s: Any) -> str:
    return "".join(ch for ch in str(s) if ch.isdigit())


def similarity(a: Any, b: Any) -> float:
    """Similarity between two category labels in [0, 1].

    Ignores case/punctuation/spacing, tolerates small typos and word reordering,
    and refuses to match values whose digits differ ("Zone 1" vs "Zone 2").
    """
    ca, cb = _compact(a), _compact(b)
    if not ca or not cb:
        return 0.0
    if ca == cb:
        return 1.0
    if _digits(a) != _digits(b):
        return 0.0
    ta, tb = _norm(a).split(), _norm(b).split()
    if len(ta) > 1 and sorted(ta) == sorted(tb):
        return 1.0   # same words, different order ("Plan Premium" == "Premium Plan")
    return SequenceMatcher(None, ca, cb, autojunk=False).ratio()


@dataclass
class FuzzyGroup:
    """One suggested merge: a canonical value plus its less common variants."""

    column: str
    canonical: str
    canonical_rows: int
    variants: list[tuple[str, int]] = field(default_factory=list)
    similarities: list[float] = field(default_factory=list)

    @property
    def rows_affected(self) -> int:
        return int(sum(n for _, n in self.variants))

    @property
    def best_similarity(self) -> float:
        return max(self.similarities) if self.similarities else 0.0


def _cluster_counts(column: str, counts: dict[str, int], threshold: float) -> list[FuzzyGroup]:
    """Cluster value->row-count pairs into fuzzy groups (most frequent value becomes canonical)."""
    items = [(v, int(n)) for v, n in counts.items() if isinstance(v, str) and len(_compact(v)) >= 4]
    if len(items) < 2:
        return []
    items.sort(key=lambda kv: (-kv[1], kv[0].casefold(), kv[0]))
    values = [v for v, _ in items]
    comp = [_compact(v) for v in values]
    digs = [_digits(v) for v in values]
    first = [c[:1] for c in comp]
    last = [c[-1:] for c in comp]
    lens = [len(c) for c in comp]
    tokens = [frozenset(_norm(v).split()) for v in values]

    parent = list(range(len(items)))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(i: int, j: int) -> None:
        ri, rj = find(i), find(j)
        if ri != rj:
            # keep the more frequent (lower index) value as root
            if ri < rj:
                parent[rj] = ri
            else:
                parent[ri] = rj

    n = len(items)
    for i in range(n):
        ci, li, di = comp[i], lens[i], digs[i]
        for j in range(i + 1, n):
            cj, lj = comp[j], lens[j]
            if di != digs[j]:
                continue
            if ci == cj or (len(tokens[i]) > 1 and tokens[i] == tokens[j]):
                union(i, j)   # same letters, or the same words in another order
                continue
            maxl, minl = (li, lj) if li >= lj else (lj, li)
            if minl < 4 or (minl / maxl) < 0.6:
                continue
            # cheap blocking: same first/last compact char, shared token, or containment
            if not (first[i] == first[j] or last[i] == last[j] or (tokens[i] & tokens[j]) or ci in cj or cj in ci):
                continue
            sm = SequenceMatcher(None, ci, cj, autojunk=False)
            if sm.real_quick_ratio() < threshold or sm.quick_ratio() < threshold:
                continue
            r = sm.ratio()
            if r >= threshold:
                union(i, j)

    clusters: dict[int, list[int]] = {}
    for i in range(n):
        clusters.setdefault(find(i), []).append(i)
    groups: list[FuzzyGroup] = []
    for root, members in clusters.items():
        if len(members) < 2:
            continue
        members.sort()
        canon_i = members[0]  # most frequent, tie -> alphabetical
        canon = values[canon_i]
        variants: list[tuple[str, int]] = []
        sims: list[float] = []
        for m in members[1:]:
            variants.append((values[m], items[m][1]))
            sims.append(round(similarity(canon, values[m]), 3))
        groups.append(FuzzyGroup(column=column, canonical=canon, canonical_rows=items[canon_i][1], variants=variants, similarities=sims))
    groups.sort(key=lambda g: (-g.rows_affected, g.column, g.canonical.casefold()))
    return groups


def fuzzy_value_groups(df: pd.DataFrame, columns: list[str] | None = None, threshold: float = DEFAULT_VALUE_THRESHOLD,
                       max_unique: int = MAX_FUZZY_VALUES) -> tuple[list[FuzzyGroup], list[str]]:
    """Find category values in text columns that look like misspellings of each other."""
    notes: list[str] = []
    groups: list[FuzzyGroup] = []
    targets = list(columns) if columns else [str(c) for c in df.columns if column_kind(df[c]) == "text"]
    for col in targets:
        if col not in df.columns:
            notes.append(f"column '{col}' not found")
            continue
        if column_kind(df[col]) != "text":
            notes.append(f"'{col}' is {column_kind(df[col])}, not text - skipped")
            continue
        vc = df[col].dropna().astype(str).value_counts()
        if len(vc) > max_unique:
            notes.append(f"'{col}' has {len(vc):,} distinct values (limit {max_unique:,}) - skipped")
            continue
        counts = {str(k): int(v) for k, v in vc.items()}
        groups.extend(_cluster_counts(col, counts, threshold))
    return groups, notes


def fuzzy_value_table(groups: list[FuzzyGroup]) -> pd.DataFrame:
    """One row per suggested replacement: Column | Value | Rows | Suggested | Similarity (%)."""
    rows: list[dict[str, Any]] = []
    for g in groups:
        for (variant, n), sim in zip(g.variants, g.similarities):
            rows.append({"Column": g.column, "Value": variant, "Rows": int(n), "Suggested": g.canonical, "Similarity (%)": round(float(sim) * 100, 1)})
    out = pd.DataFrame(rows, columns=["Column", "Value", "Rows", "Suggested", "Similarity (%)"])
    if not out.empty:
        out = out.sort_values(["Column", "Rows", "Similarity (%)"], ascending=[True, False, False], kind="mergesort").reset_index(drop=True)
    return out


def apply_fuzzy_values(df: pd.DataFrame, columns: list[str] | None = None, threshold: float = DEFAULT_VALUE_THRESHOLD
                       ) -> tuple[pd.DataFrame, list[str], list[FuzzyGroup]]:
    """Replace fuzzy value variants with their group's canonical spelling."""
    groups, notes = fuzzy_value_groups(df, columns, threshold)
    work = df.copy()
    changes: list[str] = []
    for g in groups:
        s = work[g.column]
        mapping = {variant: g.canonical for variant, _ in g.variants}
        mask = s.isin(mapping.keys())
        if mask.any():
            work.loc[mask, g.column] = s.loc[mask].map(mapping)
        for variant, n in g.variants:
            changes.append(f"{g.column}: '{variant}' -> '{g.canonical}' ({n} row(s))")
    return work, changes, groups


# ---------------------------------------------------------------------------
# Near-duplicate rows
# ---------------------------------------------------------------------------

@dataclass
class NearDupResult:
    pairs: pd.DataFrame            # Row A | Row B | Match (%) | Differs in
    rows_checked: int
    truncated: bool
    total_pairs: int
    total_rows: int


def _row_norm_columns(df: pd.DataFrame) -> list[tuple[str, np.ndarray]]:
    """Normalised comparable values per column (None for missing)."""
    out: list[tuple[str, np.ndarray]] = []
    for c in df.columns:
        s = df[c]
        if s.isna().all():
            continue
        if pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s):
            vals = pd.to_numeric(s, errors="coerce").to_numpy(dtype=float)
            norm = np.array([None if np.isnan(v) else round(float(v), 6) for v in vals], dtype=object)
        elif pd.api.types.is_bool_dtype(s):
            norm = np.array([None if pd.isna(v) else ("yes" if bool(v) else "no") for v in s], dtype=object)
        elif pd.api.types.is_datetime64_any_dtype(s):
            norm = np.array([None if pd.isna(v) else pd.Timestamp(v).isoformat() for v in s], dtype=object)
        else:
            norm = np.array([None if pd.isna(v) else (_norm(v) or str(v).casefold()) for v in s], dtype=object)
        out.append((str(c), norm))
    return out


def _pair_core(df: pd.DataFrame, threshold: float, max_rows: int):
    n = min(len(df), max_rows)
    sub = df.iloc[:n].reset_index(drop=True)
    norm_cols = _row_norm_columns(sub)
    if n < 2 or len(norm_cols) < 2:
        return sub, norm_cols, np.array([], dtype=int), np.array([], dtype=int), np.array([], dtype=float), False
    eq = np.zeros((n, n), dtype=np.int16)
    comp = np.zeros((n, n), dtype=np.int16)
    for _c, vals in norm_cols:
        # encode to integer codes instead of per-pair Python compares
        codes = pd.factorize(pd.Series(vals, dtype=object), use_na_sentinel=True)[0]
        valid = codes >= 0
        same_mat = (codes[:, None] == codes[None, :]) & (valid[:, None] & valid[None, :])
        comp_mat = valid[:, None] & valid[None, :]
        eq += same_mat.astype(np.int16)
        comp += comp_mat.astype(np.int16)
    n_cols = len(norm_cols)
    min_comparables = max(2, (n_cols + 1) // 2)
    ok = comp >= min_comparables
    with np.errstate(invalid="ignore", divide="ignore"):
        ratio = np.where(ok & (comp > 0), eq.astype(np.float64) / np.maximum(comp, 1), 0.0)
    ratio = np.triu(ratio, k=1)
    ii, jj = np.where(ratio >= threshold)
    rr = ratio[ii, jj]
    order = np.lexsort((jj, ii, -rr))
    return sub, norm_cols, ii[order], jj[order], rr[order], len(df) > n


def _diff_text(norm_cols: list[tuple[str, np.ndarray]], i: int, j: int) -> str:
    diffs = [c for c, vals in norm_cols if vals[i] != vals[j]]
    if not diffs:
        return "(exact duplicate)"
    return ", ".join(diffs)


def find_near_duplicates(df: pd.DataFrame, threshold: float = DEFAULT_ROW_THRESHOLD, max_rows: int = MAX_NEAR_DUP_ROWS,
                         max_output: int = MAX_PAIR_ROWS) -> NearDupResult:
    """Find pairs of rows that agree on most of their filled columns."""
    sub, norm_cols, ii, jj, rr, truncated_rows = _pair_core(df, threshold, max_rows)
    rows: list[dict[str, Any]] = []
    for i, j, r in zip(ii[:max_output], jj[:max_output], rr[:max_output]):
        rows.append({"Row A": int(i) + 1, "Row B": int(j) + 1, "Match (%)": round(float(r) * 100, 1), "Differs in": _diff_text(norm_cols, int(i), int(j))})
    pairs = pd.DataFrame(rows, columns=["Row A", "Row B", "Match (%)", "Differs in"])
    return NearDupResult(pairs=pairs, rows_checked=int(min(len(df), max_rows)), truncated=bool(truncated_rows or len(ii) > max_output), total_pairs=int(len(ii)), total_rows=int(len(df)))


@dataclass
class NearDupRemoval:
    df: pd.DataFrame
    removed_rows: pd.DataFrame       # original rows that were dropped (with original 1-based row number)
    kept_count: int
    groups: list[str]                 # human-readable "rows 3, 9 -> kept row 3"
    rows_checked: int
    truncated: bool


def remove_near_duplicates(df: pd.DataFrame, threshold: float = DEFAULT_ROW_THRESHOLD, max_rows: int = MAX_NEAR_DUP_ROWS) -> NearDupRemoval:
    """Drop near-duplicate rows, keeping the most complete row of each group (ties -> earliest)."""
    sub, norm_cols, ii, jj, rr, truncated_rows = _pair_core(df, threshold, max_rows)
    n = len(sub)
    parent = list(range(n))

    def find(i: int) -> int:
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    for a, b in zip(ii.tolist(), jj.tolist()):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[max(ra, rb)] = min(ra, rb)

    clusters: dict[int, list[int]] = {}
    for idx in range(n):
        clusters.setdefault(find(idx), []).append(idx)

    non_null = sub.notna().sum(axis=1).to_numpy()
    drop_positions: list[int] = []
    groups: list[str] = []
    for members in clusters.values():
        if len(members) < 2:
            continue
        # keep the most complete row; earliest wins ties
        keep_pos = sorted(members, key=lambda k: (-int(non_null[k]), k))[0]
        dropped = [k for k in members if k != keep_pos]
        drop_positions.extend(dropped)
        if len(groups) < 25:
            groups.append("rows " + ", ".join(str(k + 1) for k in sorted(dropped + [keep_pos])) + f" -> kept row {keep_pos + 1}")
    drop_positions = sorted(set(drop_positions))
    if not drop_positions:
        return NearDupRemoval(df=df.copy(), removed_rows=df.iloc[0:0].copy(), kept_count=0, groups=[], rows_checked=int(n), truncated=bool(truncated_rows))
    removed = df.iloc[drop_positions].copy().reset_index(drop=True)
    removed.insert(0, "Row", [int(k) + 1 for k in drop_positions])
    keep_mask = np.ones(len(df), dtype=bool)
    keep_mask[drop_positions] = False
    new_df = df.iloc[keep_mask].reset_index(drop=True)
    return NearDupRemoval(df=new_df, removed_rows=removed, kept_count=len(drop_positions), groups=groups, rows_checked=int(n), truncated=bool(truncated_rows))
