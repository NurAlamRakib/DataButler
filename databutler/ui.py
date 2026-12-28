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

from databutler.clean import fmt_num  # noqa: E402
from databutler.commands import HELP_SECTIONS, CommandError, DataSession, describe_dataframe  # noqa: E402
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
            st.session_state.messages.append({"role": "assistant", "error": str(first_exc)})
        else:
            try:
                results, commands, explanation = execute_with_ai(session, text, cfg)
                plan = "AI translated your question into: " + "; ".join(commands) + (f"  ({explanation})" if explanation else "")
                st.session_state.messages.append({"role": "assistant", "plan": plan})
            except (LLMError, CommandError) as exc:
                st.session_state.messages.append({"role": "assistant", "error": f"{first_exc}  |  AI assist: {exc}"})
                results = None
    except Exception as exc:  # never crash the page because of a weird command
        st.session_state.messages.append({"role": "assistant", "error": f"Something went wrong: {exc}"})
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


def _quote_col(name: str) -> str:
    """Column name -> a safely quoted token for a command."""
    return '"' + str(name).replace('"', "") + '"'


def _column_roles(df: pd.DataFrame) -> tuple[list[str], list[str], list[str]]:
    numeric = [
        str(c) for c in df.columns
        if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c])
    ]
    dates = [str(c) for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])]
    others = [str(c) for c in df.columns if str(c) not in numeric and str(c) not in dates]
    return numeric, dates, others


_GUIDE_GOALS: tuple[tuple[str, str], ...] = (
    ("🔎 Summary - clean report, column types & insights", "summary"),
    ("🔢 Total of a number by group (e.g. total sales by region)", "total"),
    ("📈 Chart of a total by group or month", "chart"),
    ("🏆 Top N by total (biggest customers, products ...)", "top"),
    ("🔎 Filter rows - keep rows that match a condition", "filter"),
    ("🧽 Fill missing values in a column", "fill"),
    ("🧹 Remove duplicate rows", "dedupe"),
)


def _guided_builder(session: DataSession) -> None:
    """Point-and-click command builder: pick options from lists, DataButler writes the command."""
    df = session.df
    serial = st.session_state.serial
    numeric, dates, others = _column_roles(df)
    all_cols = [str(c) for c in df.columns]
    measure_opts = numeric or all_cols
    group_opts: list[tuple[str, str]] = [(name, _quote_col(name)) for name in others]
    if dates:
        for part, label in (("month", "Month"), ("week", "Week"), ("day", "Day"), ("quarter", "Quarter"), ("year", "Year")):
            group_opts.append((f"📅 {label} (from a date column)", part))
    if not group_opts:
        group_opts = [(c, _quote_col(c)) for c in all_cols]

    with st.expander("🧭 Point & click - no typing needed", expanded=not st.session_state.messages):
        st.caption("Pick what you want and choose your columns from the lists, then press **Run**. "
                   "The command is written for you and shown in the chat.")
        labels = [label for label, _ in _GUIDE_GOALS]
        goal_label = st.selectbox("What do you want to do?", labels, key=f"guide_goal_{serial}")
        goal = dict(_GUIDE_GOALS)[goal_label]
        cmd: str | None = None
        ready = True

        if goal in {"summary", "dedupe"}:
            cmd = "summary" if goal == "summary" else "remove duplicates"

        elif goal in {"total", "chart", "top"}:
            c1, c2 = st.columns(2)
            if goal == "top":
                n = c1.number_input("How many?", min_value=1, max_value=50, value=5, step=1, key=f"guide_n_{serial}")
                g_label = c2.selectbox(
                    "Which group?", [label for label, _ in group_opts], key=f"guide_group_{serial}",
                )
                g_expr = dict(group_opts)[g_label]
                m_label = c1.selectbox("Which number?", measure_opts, key=f"guide_measure_{serial}")
                cmd = f"top {int(n)} {g_expr} by {_quote_col(m_label)}"
            else:
                m_label = c1.selectbox("Which number?", measure_opts, key=f"guide_measure_{serial}")
                g_label = c2.selectbox(
                    "Group by", [label for label, _ in group_opts], key=f"guide_group_{serial}",
                )
                g_expr = dict(group_opts)[g_label]
                prefix = "chart total" if goal == "chart" else "total"
                cmd = f"{prefix} {_quote_col(m_label)} by {g_expr}"

        elif goal == "filter":
            c1, c2, c3 = st.columns([2, 1.2, 1.8])
            col = c1.selectbox("Column", all_cols, key=f"guide_fcol_{serial}")
            op = c2.selectbox(
                "Condition", ["=", "contains", ">", ">=", "<", "<=", "!="], key=f"guide_fop_{serial}",
            )
            val = c3.text_input("Value", placeholder="e.g. Dhaka or 1000", key=f"guide_fval_{serial}")
            if val.strip():
                cmd = f'filter {_quote_col(col)} {op} "{val.strip().replace(chr(34), "")}"'
            else:
                ready = False
                st.caption("Type a value in the box above (for example a region name or a number).")

        elif goal == "fill":
            c1, c2 = st.columns(2)
            col = c1.selectbox("Which column has missing values?", all_cols, key=f"guide_fillcol_{serial}")
            method = c2.selectbox(
                "Fill with", ["auto", "0", "mean", "median", "mode"], key=f"guide_fillhow_{serial}",
                format_func=lambda m: {
                    "auto": "Auto (best guess for the column)",
                    "0": "0 (zero)",
                    "mean": "Mean (average)",
                    "median": "Median (middle value)",
                    "mode": "Mode (most common value)",
                }.get(m, m),
            )
            cmd = f"fill missing in {_quote_col(col)} with {method}"

        if cmd:
            st.caption(f"Command: `{cmd}`")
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
    if not st.session_state.messages:
        st.markdown("##### 👉 Try one of these (one click)")
        sugs = _suggest_commands(session.df)
        cols = st.columns(3)
        for i, sug in enumerate(sugs):
            if cols[i % 3].button(_suggestion_label(sug), key=f"sug_{i}_{st.session_state.serial}", width="stretch", help=f"Runs: {sug}"):
                _handle_command(sug)
                st.rerun()
        _guided_builder(session)
    for msg in st.session_state.messages:
        with st.chat_message(msg["role"]):
            _render_message(msg)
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
