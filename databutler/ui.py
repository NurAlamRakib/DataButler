"""Streamlit web app for DataButler.

Run with:  databutler ui      (or:  streamlit run databutler/ui.py)
"""

from __future__ import annotations

import hashlib
import re
import tempfile
import uuid
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
import streamlit as st  # noqa: E402

from databutler import guide as gd  # noqa: E402
from databutler.clean import fmt_num  # noqa: E402
from databutler.commands import HELP_SECTIONS, CommandError, CommandResult, DataSession, describe_dataframe  # noqa: E402
from databutler.ingest import IngestError  # noqa: E402
from databutler.llm import LLMConfig, LLMError, execute_with_ai  # noqa: E402
from databutler.suggest import suggestions as _suggest_commands  # noqa: E402

st.set_page_config(page_title="DataButler - one command data cleaner", page_icon=":bar_chart:", layout="wide")

UPLOAD_TYPES = ["xlsx", "xlsm", "xls", "csv", "tsv", "txt", "json", "jsonl", "parquet"]
DEMO_PATH = Path(__file__).resolve().parent.parent / "examples" / "sample_messy_sales.xlsx"

APP_CSS = """
<style>
    .block-container {padding-top: 2.2rem; padding-bottom: 6rem; max-width: 1250px;}
    section[data-testid="stSidebar"] {min-width: 310px;}
    .db-hero {font-size: 2.6rem; font-weight: 800; color: #1F3864; margin-bottom: 0.1rem;}
    .db-sub {font-size: 1.1rem; color: #555; margin-bottom: 1.2rem;}
    div[data-testid="stMetric"] {background: #F4F8FD; border: 1px solid #DCE7F5; border-radius: 10px; padding: 10px 14px;}
    /* phone-friendly layout: cards and suggestion buttons wrap instead of squeezing */
    @media (max-width: 700px) {
        .block-container {padding-top: 1rem; padding-left: 0.8rem; padding-right: 0.8rem;}
        .db-hero {font-size: 2rem;}
        .db-sub {font-size: 1rem;}
        div[data-testid="stHorizontalBlock"] {flex-wrap: wrap !important; gap: 0.5rem !important;}
        div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] {min-width: 45% !important; flex: 1 1 45% !important; width: auto !important;}
        div[data-testid="stMetric"] {padding: 8px 10px;}
    }
</style>
"""


# ---------------------------------------------------------------------------
# State helpers
# ---------------------------------------------------------------------------

def _init_state() -> None:
    st.session_state.setdefault("messages", [])
    st.session_state.setdefault("session", None)
    st.session_state.setdefault("serial", 0)
    st.session_state.setdefault("file_ident", None)
    st.session_state.setdefault("display_name", None)
    st.session_state.setdefault("report_cache", None)
    st.session_state.setdefault("extra_files", [])
    st.session_state.setdefault("ai_enabled", None)
    st.session_state.setdefault("load_error", None)


def _load_session(path: Path, *, ident: str, display_name: str, sheet: str | None = None) -> None:
    with st.spinner("Reading and cleaning your file ..."):
        session = DataSession(path, sheet=sheet, output_dir=path.parent, relative_base=path.parent)
    st.session_state.session = session
    st.session_state.file_ident = ident
    st.session_state.display_name = display_name
    st.session_state.load_error = None
    st.session_state.messages = []
    st.session_state.report_cache = None
    # other data files sitting next to the main file can be joined with: "join with <name> on <key>"
    try:
        extras = [
            p.name for p in sorted(path.parent.iterdir())
            if p.is_file() and p.resolve() != path.resolve() and p.suffix.lower().lstrip(".") in UPLOAD_TYPES
        ]
    except Exception:
        extras = []
    st.session_state.extra_files = extras
    st.session_state.serial = int(st.session_state.get("serial", 0)) + 1


def _not_understood_messages(text: str, session: DataSession) -> list[dict]:
    """A friendly, useful reply when a message cannot be matched exactly: summary + suggestions."""
    try:
        sugs = _suggest_commands(session.df)
    except Exception:
        sugs = []
    note = ("🤔 I couldn't match that exact wording, so here is a quick summary of your data instead.\n\n"
            "**Try one of these** (click **🧭 Point & click** below to build any command with dropdowns):\n"
            + "\n".join(f"- `{s}`" for s in sugs))
    msgs: list[dict] = [{"role": "assistant", "result": CommandResult(title="Let me help", kind="text", message=note)}]
    try:
        res = session.execute("summary", record=False)
        msgs.extend({"role": "assistant", "result": r} for r in res)
    except Exception:
        pass
    return msgs


def _handle_command(text: str) -> None:
    text = (text or "").strip()
    if not text:
        return
    session: DataSession = st.session_state.session
    st.session_state.messages.append({"role": "user", "text": text})
    results = None
    try:
        results = session.execute(text)   # deterministic engine first - it stays the source of truth
    except CommandError as first_exc:
        cfg = LLMConfig.from_env()
        ai_on = bool(st.session_state.get("ai_enabled")) and cfg.configured
        if not ai_on:
            # never leave the user at a dead-end red error: give a summary + working suggestions
            st.session_state.messages.extend(_not_understood_messages(text, session))
        else:
            try:
                results, commands, explanation = execute_with_ai(session, text, cfg)
                plan = "AI translated your question into: " + "; ".join(commands) + (f"  ({explanation})" if explanation else "")
                st.session_state.messages.append({"role": "assistant", "plan": plan})
            except (LLMError, CommandError):
                st.session_state.messages.extend(_not_understood_messages(text, session))
                results = None
    except Exception:
        # never crash the page because of a weird command - show a useful result instead
        st.session_state.messages.extend(_not_understood_messages(text, session))
        results = None
    if results:
        for res in results:
            st.session_state.messages.append({"role": "assistant", "result": res})
    st.session_state.report_cache = None


def _report_bytes(session: DataSession) -> bytes:
    stamp = (
        id(session), len(st.session_state.messages), bool(session.modified), len(session.results),
        len(session.df), len(session.df.columns),
    )
    cache = st.session_state.get("report_cache")
    if cache and cache[0] == stamp:
        return cache[1]
    data = session.report_bytes()
    st.session_state.report_cache = (stamp, data)
    return data


# ---------------------------------------------------------------------------
# Rendering
# ---------------------------------------------------------------------------

def _render_chart(df: pd.DataFrame, chart: dict) -> None:
    ctype = chart.get("type", "column")
    x = chart.get("x") or str(df.columns[0])
    series = [s for s in chart.get("series", []) if s in df.columns] or [str(c) for c in df.columns[1:2]]
    y = series[0] if len(series) == 1 else series
    try:
        if ctype == "scatter":
            st.scatter_chart(df, x=x, y=series[0], height=340)
        elif ctype in {"pie", "doughnut"}:
            d = df[[x, series[0]]].dropna()
            fig, ax = plt.subplots(figsize=(6.4, 3.5), dpi=130)
            vals = pd.to_numeric(d[series[0]], errors="coerce").fillna(0).to_numpy()
            wedges, _texts, autotexts = ax.pie(
                vals, labels=None, autopct="%1.1f%%", startangle=90, pctdistance=0.78,
                wedgeprops=({"width": 0.42, "edgecolor": "white"} if ctype == "doughnut" else {"edgecolor": "white"}),
                colors=plt.get_cmap("tab20").colors[: len(vals)],
            )
            for t in autotexts:
                t.set_fontsize(8)
                t.set_color("white")
                t.set_fontweight("bold")
            ax.axis("equal")
            ax.legend([str(v) for v in d[x]], loc="center left", bbox_to_anchor=(1.0, 0.5), frameon=False, fontsize=8)
            ax.set_title(str(chart.get("title", ""))[:90], fontsize=10, fontweight="bold")
            st.pyplot(fig, clear_figure=True)
        elif ctype == "line":
            st.line_chart(df, x=x, y=y, height=320)
        elif ctype == "area":
            st.area_chart(df, x=x, y=y, height=320)
        elif ctype == "bar":
            st.bar_chart(df, x=x, y=y, horizontal=True, height=340)
        else:
            st.bar_chart(df, x=x, y=y, height=340)
    except Exception as exc:  # charts are a convenience; the table below is the source of truth
        st.caption(f"(Chart preview not available: {exc})")


def _render_result(res) -> None:
    if res.kind == "scalar":
        val = "no values" if res.value is None else fmt_num(res.value)
        st.metric(res.title, val)
        if res.message and res.message != f"{res.title}: {val}":
            st.caption(res.message)
        return
    if res.kind in {"table", "chart"} and res.df is not None:
        if res.chart:
            _render_chart(res.df, res.chart)
        st.markdown(f"**{res.title}**")
        st.dataframe(res.df, hide_index=True)
        bits = [res.message] if res.message else []
        if res.chart:
            bits.append(f"Chart type: {res.chart.get('type')} - also saved as a native Excel chart in the report.")
        if bits:
            st.caption("  ".join(bits))
        return
    if res.kind == "summary":
        st.markdown("**Data summary**")
        lines = [ln for ln in (res.message or "").split("\n") if ln.strip()]
        if lines:
            st.markdown("\n".join(f"- {ln}" for ln in lines))
        if res.df is not None:
            st.dataframe(res.df, hide_index=True)
        return
    if res.kind == "save":
        st.success(res.message)
        return
    text = res.message or ""
    if "\n" in text:
        st.markdown(text.replace("\n", "  \n"))
    else:
        st.markdown(text)


def _render_message(msg: dict) -> None:
    if "text" in msg:
        st.markdown(msg["text"])
    elif "plan" in msg:
        st.info(msg["plan"])
    elif "error" in msg:
        st.error(f"Error: {msg['error']}")
        st.caption("Type 'help' to see examples of what you can ask.")
    elif "result" in msg:
        _render_result(msg["result"])


def _suggestion_label(cmd: str) -> str:
    """Universal icon + the command itself, so people learn the words as they click."""
    low = cmd.casefold()
    if low == "summary":
        icon = "🔎"
    elif low.startswith(("chart ", "plot ", "pie ", "histogram", "scatter")):
        icon = "📈"
    elif low.startswith(("growth", "running", "share", "forecast", "correlation")):
        icon = "⏱"
    elif low.startswith(("remove", "drop", "fill", "find", "merge", "replace")):
        icon = "🧹"
    elif low.startswith("top "):
        icon = "🏆"
    else:
        icon = "🔢"
    return f"{icon} {cmd}"


def _column_roles(df: pd.DataFrame) -> tuple[list[str], list[str], list[str]]:
    numeric = [
        str(c) for c in df.columns
        if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c])
    ]
    dates = [str(c) for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])]
    others = [str(c) for c in df.columns if str(c) not in numeric and str(c) not in dates]
    return numeric, dates, others


# Point & click menu: (icon + category label, category id, ((action id, action label), ...))
_GUIDE_MENU: tuple[tuple[str, str, tuple[tuple[str, str], ...]], ...] = (
    ("🔎 Look & understand", "look", (
        ("summary", "Summary — clean report, column types & auto insights"),
        ("columns", "List all columns with their types"),
        ("count_rows", "How many rows?"),
        ("count_cols", "How many columns?"),
        ("preview", "Show first / last rows"),
        ("undo", "↩ Undo the last change"),
        ("clear", "Clear previous answers"),
    )),
    ("🔢 Calculate & compare", "calc", (
        ("aggregate", "Total / average / count … by group (or overall)"),
        ("all_cols", "Sum / average … of every column (all column totals)"),
        ("all_rows", "Grand total / average of all rows (all numbers together)"),
        ("best_seller", "Best seller — top product / category by total"),
        ("pivot", "Pivot table — rows × columns"),
        ("correlation", "Correlation between two number columns"),
    )),
    ("📈 Charts", "chart", (
        ("chart", "Chart a total / average by group or month"),
        ("scatter", "Scatter plot — two number columns"),
        ("histogram", "Histogram — distribution of one number"),
    )),
    ("🏆 Sort & top", "top", (
        ("sort", "Sort / arrange rows"),
        ("top_rows", "Top / bottom N rows"),
        ("top_groups", "Top / bottom N groups (customers, products …)"),
    )),
    ("🔎 Filter & missing rows", "filter", (
        ("filter", "Keep rows that match a condition"),
        ("dropna", "Drop rows with missing values"),
    )),
    ("⏱ Time & growth", "time", (
        ("growth", "Growth % (month over month / year over year)"),
        ("running", "Running total over time"),
        ("share", "Share of total (%)"),
        ("forecast", "Forecast the next periods"),
    )),
    ("🧮 Math column (like Excel)", "math", (
        ("math", "Add / subtract / multiply / divide two values → new column"),
        ("ifcol", "IF condition then A else B → new column"),
        ("days", "Days between two dates → new column"),
    )),
    ("🧹 Clean & fix", "clean", (
        ("dedupe", "Remove duplicate rows"),
        ("fill", "Fill missing values"),
        ("replace", "Find & replace values"),
        ("round", "Round a column"),
        ("convert", "Convert a column's type (number / date / text / yes-no)"),
        ("fuzzy", "Find / merge similar spellings (typos)"),
        ("neardup", "Find / remove near-duplicate rows"),
    )),
    ("🛠 Columns & text", "cols", (
        ("rename", "Rename a column"),
        ("keep", "Keep only some columns"),
        ("dropcols", "Drop columns"),
        ("split", "Split one column into several"),
        ("mergecol", "Merge columns into one"),
        ("rank", "Rank rows by a number"),
    )),
    ("🔗 Join another file", "join", (
        ("join", "Join another uploaded file (XLOOKUP style)"),
    )),
)

_ALL_GUIDE_ACTIONS: dict[str, str] = {
    action: label for _cat, _cid, acts in _GUIDE_MENU for action, label in acts
}


def _guided_builder(session: DataSession, *, expanded: bool = True) -> None:
    """Point-and-click command builder covering every DataButler feature (no typing needed)."""
    df = session.df
    serial = st.session_state.serial
    numeric, dates, others = _column_roles(df)
    all_cols = [str(c) for c in df.columns]
    numeric_opts = numeric or all_cols
    period_labels = [label for _, label in gd.PERIOD_CHOICES]
    period_map = {label: part for part, label in gd.PERIOD_CHOICES}

    group_opts: list[tuple[str, str]] = [(name, gd.q(name)) for name in all_cols]
    if dates:
        for part, label in gd.PERIOD_CHOICES:
            group_opts.append((f"{label} (from a date column)", part))
    group_labels = [lab for lab, _ in group_opts]
    group_tokens = dict(group_opts)

    def key(name: str) -> str:
        return f"guide_{name}_{serial}"

    def operand(side: str, default_idx: int) -> tuple[str, Any]:
        choices = list(numeric_opts) + ["🔢 Type a number instead…"]
        sel = st.selectbox(f"{side} value", choices, index=min(default_idx, len(choices) - 1), key=key(f"math_{side}_col"))
        if sel == "🔢 Type a number instead…":
            num = st.number_input(f"{side} number", value=1.0, step=1.0, key=key(f"math_{side}_num"))
            return ("num", float(num))
        return ("col", sel)

    with st.expander("🧭 Point & click — no typing needed (every feature)", expanded=expanded):
        st.caption("Choose a category, choose an action, pick your columns from the lists and press **▶ Run**. "
                   "DataButler writes the command for you and shows it in the chat.")
        cat_labels = [lab for lab, _, _ in _GUIDE_MENU]
        cat_label = st.selectbox("What do you want to do?", cat_labels, key=f"guide_goal_{serial}")
        cat_id, actions = next((cid, acts) for lab, cid, acts in _GUIDE_MENU if lab == cat_label)
        act_labels = [lab for _, lab in actions]
        act_label = st.selectbox("Choose an action", act_labels, key=key(f"action_{cat_id}"))
        action = next(aid for aid, lab in actions if lab == act_label)

        cmd: str | None = None
        ready = True
        hint: str | None = None

        def need_hint(msg: str) -> None:
            nonlocal ready, hint
            ready = False
            hint = msg

        # -------------------------------- look ----------------------------------
        if action == "summary":
            cmd = gd.summary()
        elif action == "columns":
            cmd = gd.columns_list()
        elif action == "count_rows":
            cmd = gd.count_rows()
        elif action == "count_cols":
            cmd = gd.count_columns()
        elif action == "undo":
            cmd = gd.undo()
        elif action == "clear":
            cmd = gd.clear_results()
        elif action == "preview":
            c1, c2 = st.columns(2)
            which = c1.selectbox("Which rows?", ["First rows (top)", "Last rows (bottom)"], key=key("preview_which"))
            n = c2.number_input("How many rows?", min_value=1, max_value=1000, value=10, step=1, key=key("preview_n"))
            cmd = gd.preview(int(n), tail=which.startswith("Last"))

        # ------------------------------ calculate --------------------------------
        elif action == "aggregate":
            c1, c2 = st.columns(2)
            agg_labels = [lab for _, lab in gd.AGG_CHOICES]
            agg_label = c1.selectbox("What to calculate", agg_labels, key=key("agg"))
            agg = next(aid for aid, lab in gd.AGG_CHOICES if lab == agg_label)
            if agg == "count":
                measure_choices = ["— all rows —"] + all_cols
            else:
                measure_choices = numeric_opts
            measure_label = c2.selectbox("Which column?", measure_choices, key=key("measure"))
            measure = None if measure_label == "— all rows —" else measure_label
            groups = st.multiselect("Group by (optional — pick one or more; leave empty for one overall number)",
                                    group_labels, key=key("groups"))
            if agg == "count" and measure is None and not groups:
                cmd = gd.count_rows()
            else:
                cmd = gd.aggregate(agg, measure, [group_tokens[x] for x in groups])
        elif action in {"all_cols", "all_rows"}:
            agg_labels = [lab for _, lab in gd.AGG_CHOICES]
            agg_label = st.selectbox("What to calculate?", agg_labels, key=key("allagg"))
            agg = next(aid for aid, lab in gd.AGG_CHOICES if lab == agg_label)
            cmd = gd.all_columns(agg) if action == "all_cols" else gd.all_rows(agg)
        elif action == "best_seller":
            c1, c2 = st.columns(2)
            text_cols = [c for c in all_cols if c in others]
            g_choices = ["✨ Auto-detect (Product, Category, …)"] + text_cols
            m_choices = ["✨ Auto-detect (best number)"] + numeric_opts
            g_label = c1.selectbox("Best seller in which group?", g_choices, key=key("best_group"))
            m_label = c2.selectbox("Ranked by which number?", m_choices, key=key("best_measure"))
            g_sel = None if g_label.startswith("✨") else g_label
            m_sel = None if m_label.startswith("✨") else m_label
            cmd = gd.best_seller(g_sel, m_sel)
        elif action == "pivot":
            c1, c2 = st.columns(2)
            measure = c1.selectbox("Which number column to summarize?", numeric_opts, key=key("pivot_measure"))
            agg_labels = [lab for _, lab in gd.AGG_CHOICES]
            agg_label = c2.selectbox("What to calculate", agg_labels, key=key("pivot_agg"))
            agg = next(aid for aid, lab in gd.AGG_CHOICES if lab == agg_label)
            row_label = c1.selectbox("Rows (down the side)", group_labels, key=key("pivot_row"))
            col_label = c2.selectbox("Columns (across the top)", group_labels,
                                     index=min(1, len(group_labels) - 1), key=key("pivot_col"))
            if row_label == col_label:
                need_hint("Pick two different fields for rows and columns.")
            else:
                cmd = gd.pivot(agg, measure, group_tokens[row_label], group_tokens[col_label])
        elif action == "correlation":
            c1, c2 = st.columns(2)
            a = c1.selectbox("First number column", numeric_opts, key=key("corr_a"))
            b = c2.selectbox("Second number column", numeric_opts, index=min(1, len(numeric_opts) - 1), key=key("corr_b"))
            if a == b:
                need_hint("Pick two different number columns.")
            else:
                cmd = gd.correlation(a, b)

        # -------------------------------- charts --------------------------------
        elif action == "chart":
            c1, c2 = st.columns(2)
            type_labels = [lab for _, lab in gd.CHART_TYPES]
            type_label = c1.selectbox("Chart type", type_labels, key=key("chart_type"))
            ctype = next(tid for tid, lab in gd.CHART_TYPES if lab == type_label)
            agg_labels = [lab for _, lab in gd.AGG_CHOICES]
            agg_label = c2.selectbox("What to calculate", agg_labels, key=key("chart_agg"))
            agg = next(aid for aid, lab in gd.AGG_CHOICES if lab == agg_label)
            measure = c1.selectbox("Which number column?", numeric_opts, key=key("chart_measure"))
            g_label = c2.selectbox("By which group?", group_labels, key=key("chart_group"))
            cmd = gd.chart(ctype, agg, measure, group_tokens[g_label])
        elif action == "scatter":
            c1, c2 = st.columns(2)
            y = c1.selectbox("Y — vertical (up/down)", numeric_opts, key=key("scatter_y"))
            x = c2.selectbox("X — horizontal (left/right)", numeric_opts, index=min(1, len(numeric_opts) - 1), key=key("scatter_x"))
            if x == y:
                need_hint("Pick two different number columns.")
            else:
                cmd = gd.scatter(y, x)
        elif action == "histogram":
            col = st.selectbox("Which number column?", numeric_opts, key=key("hist_col"))
            cmd = gd.histogram(col)

        # ------------------------------ sort / top -------------------------------
        elif action == "sort":
            c1, c2 = st.columns(2)
            col = c1.selectbox("Sort by column", all_cols, key=key("sort_col"))
            dir_label = c2.selectbox("Order", ["Ascending — oldest / A→Z / smallest first", "Descending — newest / Z→A / biggest first"],
                                     key=key("sort_dir"))
            cmd = gd.sort(col, "desc" if dir_label.startswith("Descending") else "asc")
        elif action == "top_rows":
            c1, c2, c3 = st.columns(3)
            n = c1.number_input("How many rows?", min_value=1, max_value=1000, value=5, step=1, key=key("topr_n"))
            col = c2.selectbox("By which column?", all_cols, key=key("topr_col"))
            which = c3.selectbox("Show", ["Top / biggest first", "Bottom / smallest first"], key=key("topr_dir"))
            cmd = gd.top_rows(int(n), col, "asc" if which.startswith("Bottom") else "desc")
        elif action == "top_groups":
            c1, c2 = st.columns(2)
            n = c1.number_input("How many groups?", min_value=1, max_value=100, value=5, step=1, key=key("topg_n"))
            which = c2.selectbox("Show", ["Top / biggest first", "Bottom / smallest first"], key=key("topg_dir"))
            agg_labels = [lab for _, lab in gd.AGG_CHOICES]
            agg_label = c1.selectbox("Ranked by", agg_labels, key=key("topg_agg"))
            agg = next(aid for aid, lab in gd.AGG_CHOICES if lab == agg_label)
            measure = c2.selectbox("Which number column?", numeric_opts, key=key("topg_measure"))
            g_label = c1.selectbox("Which group?", group_labels, key=key("topg_group"))
            cmd = gd.top_groups(int(n), group_tokens[g_label], measure, agg, "asc" if which.startswith("Bottom") else "desc")

        # -------------------------------- filter --------------------------------
        elif action == "filter":
            f_opts: list[tuple[str, str]] = [(name, gd.q(name)) for name in all_cols]
            if dates:
                for part, label in gd.PERIOD_CHOICES:
                    f_opts.append((f"{label} (date part)", part))
            f_labels = [lab for lab, _ in f_opts]
            f_tokens = dict(f_opts)
            c1, c2 = st.columns(2)
            col_label = c1.selectbox("Column", f_labels, key=key("fcol"))
            op_labels = [lab for _, lab in gd.FILTER_OPS]
            op_label = c2.selectbox("Condition", op_labels, key=key("fop"))
            op = next(oid for oid, lab in gd.FILTER_OPS if lab == op_label)
            val = ""
            if op not in gd.EMPTY_OPS:
                placeholder = "e.g. Dhaka, or Dhaka, Sylhet" if op in {"in", "not in"} else "e.g. Dhaka or 1000 or 2024-03"
                val = st.text_input("Value", placeholder=placeholder, key=key("fval"))
                if not val.strip():
                    need_hint("Type a value to compare with (or choose an 'is empty' condition).")
            if ready:
                cmd = gd.filter_rows(f_tokens[col_label], op, val)
        elif action == "dropna":
            cols = st.multiselect("Columns (leave empty = check all columns)", all_cols, key=key("dropna_cols"))
            cmd = gd.drop_missing(cols)

        # ------------------------------- time -----------------------------------
        elif action in {"growth", "running", "forecast"}:
            c1, c2 = st.columns(2)
            measure = c1.selectbox("Which number column?", numeric_opts, key=key(f"{action}_measure"))
            period_label = c2.selectbox("Time period from your date column", period_labels, key=key(f"{action}_period"))
            period = period_map[period_label]
            if not dates:
                need_hint("This file has no date column, so growth / running total / forecast cannot be calculated.")
            elif action == "growth":
                mode = st.selectbox("Compare each period with",
                                    ["Previous period (month over month / week over week …)",
                                     "Same period last year (year over year)"], key=key("growth_mode"))
                if ready:
                    cmd = gd.growth(measure, period, yoy=mode.startswith("Same period"))
            elif action == "running":
                cmd = gd.running_total(measure, period)
            else:
                n = st.number_input("How many future periods?", min_value=1, max_value=60, value=3, step=1, key=key("forecast_n"))
                cmd = gd.forecast(measure, period, int(n))
        elif action == "share":
            c1, c2 = st.columns(2)
            measure = c1.selectbox("Which number column?", numeric_opts, key=key("share_measure"))
            g_label = c2.selectbox("Share within which group?", group_labels, key=key("share_group"))
            cmd = gd.share(measure, group_tokens[g_label])

        # -------------------------------- math ----------------------------------
        elif action == "math":
            c1, c2 = st.columns(2)
            op_labels = [lab for _, lab in gd.MATH_OPS]
            op_label = c1.selectbox("Operation", op_labels, key=key("math_op"))
            op = next(oid for oid, lab in gd.MATH_OPS if lab == op_label)
            left = operand("First", 0)
            right = operand("Second", min(1, len(numeric_opts) - 1))
            auto_name = gd.unique_name(gd.auto_math_name(left, op, right), all_cols)
            name = st.text_input("New column name (optional — leave empty to use the suggestion)",
                                 placeholder=f"e.g. {auto_name}", key=key("math_name"))
            clean_name = name.strip()
            if clean_name and clean_name.casefold() in {c.casefold() for c in all_cols}:
                need_hint(f"A column called '{clean_name}' already exists — pick another name or leave it empty.")
            elif ready:
                cmd = gd.math_column(clean_name or None, left, op, right, existing=all_cols)
        elif action == "ifcol":
            c1, c2 = st.columns(2)
            col = c1.selectbox("Check column", all_cols, key=key("if_col"))
            op_labels = [lab for _, lab in gd.FILTER_OPS]
            op_label = c2.selectbox("Condition", op_labels, key=key("if_op"))
            op = next(oid for oid, lab in gd.FILTER_OPS if lab == op_label)
            val = ""
            if op not in gd.EMPTY_OPS:
                val = c2.text_input("Compare with", placeholder="e.g. 50000 or Dhaka", key=key("if_val"))
                if not val.strip():
                    need_hint("Type the value to compare with.")
            c3, c4 = st.columns(2)
            then_val = c3.text_input("Then (true) value", placeholder="e.g. High or Yes", key=key("if_then"))
            else_val = c4.text_input("Else (false) value", placeholder="e.g. Low or No", key=key("if_else"))
            if ready and (not then_val.strip() or not else_val.strip()):
                need_hint("Type what to put when the condition is true and when it is false.")
            if ready:
                auto_name = gd.unique_name(f"If {col} {op} {val}".strip(), all_cols)
                name = st.text_input("New column name (optional)", placeholder=f"e.g. {auto_name}", key=key("if_name"))
                clean_name = name.strip()
                if clean_name and clean_name.casefold() in {c.casefold() for c in all_cols}:
                    need_hint(f"A column called '{clean_name}' already exists — pick another name or leave it empty.")
                else:
                    cmd = gd.if_column(clean_name or None, col, op, val, then_val.strip(), else_val.strip(), existing=all_cols)
        elif action == "days":
            if len(dates) < 2:
                need_hint("This needs two date columns in your file.")
            else:
                c1, c2 = st.columns(2)
                start = c1.selectbox("Start date column", dates, key=key("days_start"))
                end = c2.selectbox("End date column", dates, index=min(1, len(dates) - 1), key=key("days_end"))
                if start == end:
                    need_hint("Pick two different date columns.")
                else:
                    auto_name = gd.unique_name(f"Days {start} to {end}", all_cols)
                    name = st.text_input("New column name (optional)", placeholder=f"e.g. {auto_name}", key=key("days_name"))
                    clean_name = name.strip()
                    if clean_name and clean_name.casefold() in {c.casefold() for c in all_cols}:
                        need_hint(f"A column called '{clean_name}' already exists — pick another name or leave it empty.")
                    else:
                        cmd = gd.days_between(clean_name or None, start, end, existing=all_cols)

        # ------------------------------- clean ----------------------------------
        elif action == "dedupe":
            cols = st.multiselect("Columns to check (leave empty = whole row)", all_cols, key=key("dedupe_cols"))
            cmd = gd.dedupe(cols)
        elif action == "fill":
            c1, c2 = st.columns([2, 1.4])
            cols = c1.multiselect("Which columns? (leave empty = all columns)", all_cols, key=key("fill_cols"))
            how_labels = [lab for _, lab in gd.FILL_MODES]
            how_label = c2.selectbox("Fill with", how_labels, key=key("fill_how"))
            how = next(hid for hid, lab in gd.FILL_MODES if lab == how_label)
            cmd = gd.fill_missing(cols, how)
        elif action == "replace":
            c1, c2, c3 = st.columns([1.4, 1.4, 1.2])
            old = c1.text_input("Find this text", placeholder="e.g. Dhaka ", key=key("rep_old"))
            new = c2.text_input("Replace with (empty = blank)", placeholder="e.g. Dhaka", key=key("rep_new"))
            target = c3.selectbox("In column", ["— all columns —"] + all_cols, key=key("rep_col"))
            if not old.strip():
                need_hint("Type the text you want to find and replace.")
            else:
                cmd = gd.replace_values(old, new, None if target.startswith("—") else target)
        elif action == "round":
            c1, c2 = st.columns(2)
            col = c1.selectbox("Which number column?", numeric_opts, key=key("round_col"))
            decimals = c2.number_input("Decimals (0 = whole number)", min_value=0, max_value=6, value=0, step=1, key=key("round_n"))
            cmd = gd.round_column(col, int(decimals))
        elif action == "convert":
            c1, c2 = st.columns(2)
            col = c1.selectbox("Which column?", all_cols, key=key("conv_col"))
            kinds_labels = [lab for _, lab in gd.CONVERT_KINDS]
            kind_label = c2.selectbox("Convert to", kinds_labels, key=key("conv_kind"))
            kind = next(kid for kid, lab in gd.CONVERT_KINDS if lab == kind_label)
            cmd = gd.convert_column(col, kind)
        elif action == "fuzzy":
            c1, c2 = st.columns(2)
            mode = c1.selectbox("What should happen?",
                                ["Show suggestions only (find fuzzy values)", "Apply / merge the suggested spellings"],
                                key=key("fuzzy_mode"))
            cols = c2.multiselect("Columns (leave empty = auto)", all_cols, key=key("fuzzy_cols"))
            cmd = gd.fuzzy_values(cols, apply=mode.startswith("Apply"))
        elif action == "neardup":
            mode = st.selectbox("What should happen?",
                                ["Find near-duplicate rows (show pairs)", "Remove near-duplicate rows (keep the most complete)"],
                                key=key("neardup_mode"))
            cmd = gd.near_duplicates(remove=mode.startswith("Remove"))

        # ------------------------------- columns --------------------------------
        elif action == "rename":
            c1, c2 = st.columns(2)
            old = c1.selectbox("Which column?", all_cols, key=key("ren_old"))
            new = c2.text_input("New name", key=key("ren_new"))
            if not new.strip():
                need_hint("Type the new column name.")
            elif new.strip().casefold() in {c.casefold() for c in all_cols}:
                need_hint(f"'{new.strip()}' already exists — choose a different name.")
            else:
                cmd = gd.rename_column(old, new)
        elif action == "keep":
            cols = st.multiselect("Columns to keep", all_cols, key=key("keep_cols"))
            if not cols:
                need_hint("Pick at least one column to keep.")
            else:
                cmd = gd.keep_columns(cols)
        elif action == "dropcols":
            cols = st.multiselect("Columns to drop", all_cols, key=key("drop_cols"))
            if not cols:
                need_hint("Pick at least one column to drop.")
            elif len(cols) >= len(all_cols):
                need_hint("Keep at least one column.")
            else:
                cmd = gd.drop_columns(cols)
        elif action == "split":
            c1, c2 = st.columns(2)
            col = c1.selectbox("Column to split", all_cols, key=key("split_col"))
            d_labels = [lab for _, lab in gd.SPLIT_DELIMS] + ["Other (type it)"]
            d_label = c2.selectbox("Separated by", d_labels, key=key("split_delim"))
            delim = next(did for did, lab in gd.SPLIT_DELIMS if lab == d_label) if d_label != "Other (type it)" else "custom"
            custom = None
            if delim == "custom":
                custom = st.text_input("Separator (e.g. ; or /)", max_chars=8, key=key("split_custom"))
                if not custom:
                    need_hint("Type the separator character.")
            names = st.text_input("New column names (comma separated)", placeholder="e.g. First, Last", key=key("split_names"))
            name_list = [n.strip() for n in names.replace(";", ",").split(",") if n.strip()]
            if ready and len(name_list) < 2:
                need_hint("Type at least two new column names separated by a comma.")
            elif ready:
                cmd = gd.split_column(col, delim, name_list, custom)
        elif action == "mergecol":
            cols = st.multiselect("Columns to merge (in order)", all_cols, key=key("merge_cols"))
            c1, c2 = st.columns(2)
            s_labels = [lab for _, lab in gd.MERGE_SEPS] + ["Other (type it)"]
            s_label = c1.selectbox("Join with", s_labels, key=key("merge_sep"))
            sep = next(sid for sid, lab in gd.MERGE_SEPS if lab == s_label) if s_label != "Other (type it)" else "custom"
            custom = None
            if sep == "custom":
                custom = c2.text_input("Separator text", max_chars=8, key=key("merge_custom"))
                if not custom:
                    need_hint("Type the separator text.")
            new_name = c2.text_input("New column name", placeholder="e.g. Full Name", key=key("merge_name"))
            if len(cols) < 2:
                need_hint("Pick at least two columns to merge.")
            elif not new_name.strip():
                need_hint("Type a name for the new merged column.")
            elif new_name.strip().casefold() in {c.casefold() for c in all_cols}:
                need_hint(f"'{new_name.strip()}' already exists — choose a different name.")
            elif ready:
                cmd = gd.merge_columns(cols, sep, new_name, custom)
        elif action == "rank":
            c1, c2 = st.columns(2)
            col = c1.selectbox("Rank by which column?", numeric_opts, key=key("rank_col"))
            dir_label = c2.selectbox("Best rank =", ["Biggest / newest number → 1", "Smallest / oldest number → 1"], key=key("rank_dir"))
            cmd = gd.rank_column(col, "asc" if dir_label.startswith("Smallest") else "desc")

        # -------------------------------- join ----------------------------------
        elif action == "join":
            extras = [
                n for n in (st.session_state.get("extra_files") or [])
                if n != (st.session_state.get("display_name") or "")
            ]
            if session.big:
                need_hint("Joining is not available in big-file mode. Use a normal-size file.")
            elif not extras:
                need_hint("Upload the second file together with your main file in the sidebar ('Upload your file(s)'), "
                          "then come back here — it will appear in the list to join.")
            else:
                c1, c2 = st.columns(2)
                file = c1.selectbox("File with extra columns", extras, key=key("join_file"))
                kcol = c2.selectbox("Match rows using column", all_cols, key=key("join_key"))
                how_labels = [lab for _, lab in gd.JOIN_HOWS]
                how_label = st.selectbox("Join type", how_labels, key=key("join_how"))
                how = next(hid for hid, lab in gd.JOIN_HOWS if lab == how_label)
                if not session.big:
                    cmd = gd.join_file(file, kcol, how)

        if cmd:
            st.caption(f"Command: `{cmd}`")
        if hint:
            st.caption("ℹ️ " + hint)
        if st.button("▶ Run", key=f"guide_run_{serial}", type="primary", width="stretch", disabled=not (ready and cmd)):
            _handle_command(cmd or "")
            st.rerun()


def _render_help() -> None:
    """Visual cheat sheet with universal icons; the command is in its own code block so copying is safe."""
    st.caption("Type a command in the chat box below. Copy only the `code` part, replace example words "
               "with your own column names. Icons show the kind of task.")
    for icon, title, items in HELP_SECTIONS:
        st.markdown(f"**{icon} {title}**")
        for cmd, desc in items:
            line = f"- `{cmd}`"
            if desc:
                line += f"  \n  {desc}"
            st.markdown(line)


# ---------------------------------------------------------------------------
# Sidebar
# ---------------------------------------------------------------------------

def _sidebar() -> None:
    with st.sidebar:
        st.markdown("## DataButler")
        st.caption("One command to clean messy data and answer questions.")
        uploaded = st.file_uploader(
            "Upload your file(s)", type=UPLOAD_TYPES, accept_multiple_files=True, key=f"uploader_{st.session_state.serial}",
            help="Excel (.xlsx/.xls), CSV/TSV, JSON or Parquet. The first file is the main table; add more files here if you "
                 "want to join them (e.g. 'join with prices.csv on Product ID'). Multi-sheet workbooks are cleaned sheet by sheet.",
        )
        if uploaded:
            files = uploaded if isinstance(uploaded, list) else [uploaded]
            files = [f for f in files if f is not None]
            h = hashlib.sha1()
            for f in files:
                h.update(f.name.encode("utf-8", "replace"))
                h.update(f.getvalue())
            ident = h.hexdigest()
            if files and st.session_state.get("file_ident") != ident:
                folder = Path(tempfile.gettempdir()) / "databutler_ui" / uuid.uuid4().hex[:8]
                folder.mkdir(parents=True, exist_ok=True)
                main_path: Path | None = None
                for f in files:
                    safe = re.sub(r"[^\w.\-]+", "_", Path(f.name).name) or "upload.csv"
                    target = folder / safe
                    k = 2
                    while target.exists():
                        target = folder / f"{Path(safe).stem}_{k}{Path(safe).suffix}"
                        k += 1
                    target.write_bytes(f.getvalue())
                    if main_path is None:
                        main_path = target
                try:
                    _load_session(main_path, ident=ident, display_name=files[0].name)
                except (IngestError, Exception) as exc:
                    # A failed upload must not leave the previous file on screen: clear everything and show the error.
                    st.session_state.session = None
                    st.session_state.file_ident = ident
                    st.session_state.display_name = files[0].name
                    st.session_state.messages = []
                    st.session_state.report_cache = None
                    st.session_state.extra_files = []
                    st.session_state.load_error = f"Could not read '{files[0].name}': {exc}"
                    st.session_state.serial = int(st.session_state.get("serial", 0)) + 1
                    st.rerun()

        if st.session_state.get("load_error"):
            st.error(st.session_state.load_error)

        if st.button("Load demo file (messy sales workbook)", key="btn_demo", width="stretch"):
            if DEMO_PATH.exists():
                _load_session(DEMO_PATH, ident="demo", display_name=DEMO_PATH.name)
                st.rerun()
            else:
                st.error("Demo file not found. Run:  python examples/make_sample.py")

        session: DataSession | None = st.session_state.get("session")
        if session is not None:
            extra = [n for n in (st.session_state.get("extra_files") or []) if n not in {"sample_messy_sales.xlsx"}]
            if extra and session.big is False:
                st.caption("Also available to join: " + ", ".join(extra[:4]) + "   (e.g. `join with " + extra[0] + " on <column>`)")
            if len(session.sheet_names) > 1:
                opts = session.sheet_names
                idx = opts.index(session.active_name) if session.active_name in opts else 0
                choice = st.selectbox("Sheet to analyse", opts, index=idx, key=f"sheetpick_{st.session_state.serial}")
                if choice != session.active_name:
                    base_ident = st.session_state.file_ident or "file"
                    try:
                        _load_session(session.path, ident=f"{base_ident}:{choice}", display_name=st.session_state.display_name or session.path.name, sheet=choice)
                        st.rerun()
                    except Exception as exc:
                        st.error(f"Could not load sheet '{choice}': {exc}")
            st.divider()
            try:
                data = _report_bytes(session)
                st.download_button(
                    "Download Excel report", data=data, file_name=f"{Path(st.session_state.display_name or session.path.name).stem}_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="btn_download", width="stretch",
                    help="Summary + cleaned data + working data + every answer and chart you generated.",
                )
            except Exception as exc:
                st.warning(f"Report could not be built yet: {exc}")
            if st.button("Start over (clear this file)", key="btn_reset", width="stretch"):
                for k in ("session", "file_ident", "display_name", "report_cache", "extra_files", "load_error"):
                    st.session_state[k] = None
                st.session_state.extra_files = []
                st.session_state.messages = []
                st.session_state.serial = int(st.session_state.get("serial", 0)) + 1
                st.rerun()
        with st.expander("AI assist (optional LLM)"):
            ai_cfg = LLMConfig.from_env()
            if ai_cfg.configured:
                if st.session_state.get("ai_enabled") is None:
                    st.session_state.ai_enabled = True
                st.checkbox(
                    "Translate free-form questions with an LLM", key="ai_enabled",
                    help="If the built-in parser does not understand a question, the configured LLM turns it into regular DataButler commands. The deterministic engine validates and executes them.",
                )
                st.caption(f"Using {ai_cfg.describe()}")
            else:
                st.session_state.ai_enabled = False
                st.caption(
                    "Not configured. Set DATABUTLER_LLM_API_KEY (OpenAI / Gemini / Groq / OpenRouter) or "
                    "DATABUTLER_LLM_BASE_URL (e.g. http://localhost:11434/v1 for Ollama) and restart the app "
                    "to let an LLM translate free-form questions into commands."
                )
        with st.expander("❓ What can I type? (examples)"):
            _render_help()


# ---------------------------------------------------------------------------
# Main area
# ---------------------------------------------------------------------------

def _welcome() -> None:
    if st.session_state.get("load_error"):
        st.error(st.session_state["load_error"])
        st.info(
            "The file could not be opened, so nothing was loaded. Check that it is a real Excel/CSV/TSV/JSON file "
            "(for CSV: comma, semicolon or tab separated with a header row) and upload it again - or click **Load demo file** to test the app."
        )
    st.markdown('<div class="db-hero">DataButler</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="db-sub">Upload a messy Excel / CSV file. I clean it automatically - headers, dates, numbers, '
        'duplicates, spelling - then you just type what you want in plain English.</div>',
        unsafe_allow_html=True,
    )
    c1, c2, c3 = st.columns(3)
    c1.markdown("**1. Upload**\n\nExcel, CSV or TSV. Multiple sheets and big files are fine. Add lookup files to join them.")
    c2.markdown("**2. Type a command**\n\n`total amount by region`  \n`chart total amount by month`  \n`growth of total amount by month`  \n`join with product_costs.csv on Product ID`")
    c3.markdown("**3. Download the report**\n\nOne Excel workbook: summary, cleaned data, working data, answers and native charts.")
    st.info("Use the sidebar to upload your file(s), or click **Load demo file** to try a deliberately messy sales workbook. "
            "On a phone, open this page in your browser and choose **Add to Home screen** to use it like an app.")


def _cleaning_card(session: DataSession, display_name: str) -> None:
    rep = session.active.report
    cols = st.columns(5)
    removed = max(rep.rows_before - rep.rows_after, 0)
    cols[0].metric("Rows", f"{rep.rows_after:,}", help=f"{rep.rows_before:,} before cleaning")
    cols[1].metric("Columns", f"{rep.cols_after:,}", help=f"{rep.cols_before} before cleaning")
    cols[2].metric("Cells fixed", f"{rep.cells_fixed:,}")
    cols[3].metric("Duplicates removed", f"{rep.duplicates_removed:,}")
    cols[4].metric("Missing cells", f"{rep.missing_after:,}", help="Left blank - nothing was invented")
    with st.expander(f"Cleaning report & column profile  -  {rep.headline()}", expanded=False):
        live_profile, insights = describe_dataframe(session.df)
        fixes = {p.name: p.fixes for p in rep.columns}
        orig_names = {p.name for p in rep.columns}
        if "Fixes" not in live_profile.columns:
            live_profile["Fixes"] = [
                "; ".join(fixes.get(str(c), [])) or ("added by you" if str(c) not in orig_names else "-")
                for c in live_profile["Column"]
            ]
        st.dataframe(live_profile, hide_index=True)
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("**What I fixed**")
            for line in rep.changes[:40]:
                st.markdown(f"- {line}")
            if len(rep.changes) > 40:
                st.caption(f"... and {len(rep.changes) - 40} more lines (see the Excel report)")
        with c2:
            st.markdown("**Auto insights**")
            for line in insights:
                st.markdown(f"- {line}")
            others = [s for s in session.sheets if s.name != session.active_name]
            if others:
                st.markdown("**Other sheets cleaned**")
                for s in others:
                    st.markdown(f"- {s.name}: {s.report.rows_before:,} -> {s.report.rows_after:,} rows. {s.report.headline()}")


def _chat(session: DataSession) -> None:
    empty = not st.session_state.messages
    if empty:
        st.markdown("##### 👉 Try one of these (one click)")
        sugs = _suggest_commands(session.df)
        cols = st.columns(3)
        for i, sug in enumerate(sugs):
            if cols[i % 3].button(_suggestion_label(sug), key=f"sug_{i}_{st.session_state.serial}", width="stretch", help=f"Runs: {sug}"):
                _handle_command(sug)
                st.rerun()
    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]):
            _render_message(msg)
    # Always available: expanded before the first answer, collapsed (one click) during the chat
    _guided_builder(session, expanded=empty)
    prompt = st.chat_input("Type what you want in plain English, e.g. total amount by region  -  or 'help'")
    if prompt:
        _handle_command(prompt)
        st.rerun()


def main() -> None:
    _init_state()
    st.markdown(APP_CSS, unsafe_allow_html=True)
    _sidebar()
    session: DataSession | None = st.session_state.get("session")
    if session is None:
        _welcome()
        return
    display_name = st.session_state.display_name or session.path.name
    st.markdown(f"### {display_name}")
    st.caption(
        f"Working on sheet **{session.active_name}**  |  {len(session.df):,} rows x {session.df.shape[1]} columns"
        + ("  |  modified by your commands" if session.modified else "")
        + (f"  |  {len(session.sheets)} sheets cleaned" if len(session.sheets) > 1 else "")
    )
    _cleaning_card(session, display_name)
    st.divider()
    _chat(session)


if __name__ == "__main__":
    main()
