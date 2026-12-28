"""Command line interface for DataButler.

    databutler clean <file>                     auto-clean and write an Excel report
    databutler ask   <file> "<command>"         clean + answer one question (or several, ';' separated)
    databutler run   <file> "<step1>; <step2>"  same as ask, for multi-step instructions
    databutler chat  <file>                     type commands one by one, like a chat
    databutler watch [folder]                   drop a file in a folder -> automatic Excel report
    databutler ui                               open the point-and-click web app
    databutler commands                         print the command cheat sheet

Add ``--ai`` to ask/run/chat to let a configured LLM translate free-form questions
into the regular commands (the deterministic engine still executes them).
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

import pandas as pd

from . import __version__
from .commands import COMMAND_HELP, CommandError, DataSession
from .clean import fmt_date, fmt_num
from .ingest import IngestError
from .report import write_report


# ---------------------------------------------------------------------------
# Terminal rendering (rich)
# ---------------------------------------------------------------------------

def _make_console():
    try:
        from rich.console import Console
        return Console()
    except Exception:  # pragma: no cover
        return None


def _plain(v: Any) -> str:
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except Exception:
        pass
    if isinstance(v, bool):
        return "Yes" if v else "No"
    if isinstance(v, (pd.Timestamp,)):
        return fmt_date(v, date_only=(v.hour == 0 and v.minute == 0 and v.second == 0))
    if isinstance(v, float):
        return fmt_num(v)
    if isinstance(v, int):
        return f"{v:,}"
    return str(v)


def print_result(console, res, *, max_rows: int = 15) -> None:
    """Pretty-print one CommandResult to the terminal."""
    if console is None:
        print(res.message)
        if res.df is not None:
            print(res.df.head(max_rows).to_string(index=False))
        return
    from rich.panel import Panel
    from rich.table import Table
    from rich.text import Text

    esc = lambda s: Text(str(s))
    if res.kind == "scalar":
        console.print(Panel(Text(res.message, style="bold green"), title="Answer", border_style="green"))
        return
    if res.kind in {"table", "chart"} and res.df is not None:
        table = Table(title=Text(res.title), header_style="bold cyan", title_style="bold", show_lines=False)
        num_cols: set[str] = set()
        for col in res.df.columns:
            is_num = pd.api.types.is_numeric_dtype(res.df[col]) and not pd.api.types.is_bool_dtype(res.df[col])
            if is_num:
                num_cols.add(str(col))
            table.add_column(Text(str(col)), justify="right" if is_num else "left", no_wrap=False, max_width=48)
        for row in res.df.head(max_rows).itertuples(index=False, name=None):
            table.add_row(*[Text(_plain(v)) for v in row])
        console.print(table)
        if len(res.df) > max_rows:
            console.print(Text(f"... showing {max_rows} of {len(res.df):,} rows. Everything is in the Excel report.", style="dim"))
        if res.chart:
            ser = ", ".join(res.chart.get("series", [])) or "values"
            console.print(Text(f"Chart: {res.chart['type']} chart of {ser} by {res.chart.get('x', '')}  (native Excel chart saved in the report)", style="dim"))
        if res.message:
            console.print(Text(res.message, style="dim"))
        return
    if res.kind == "summary":
        if res.df is not None:
            table = Table(title=Text("Column profile"), header_style="bold cyan", title_style="bold")
            for col in ["Column", "Type", "Non-empty", "Missing", "Unique", "Summary"]:
                table.add_column(Text(col), justify="right" if col in {"Non-empty", "Missing", "Unique"} else "left", max_width=60)
            for row in res.df[["Column", "Type", "Non-empty", "Missing", "Unique", "Summary"]].itertuples(index=False, name=None):
                table.add_row(*[Text(_plain(v)) for v in row])
            console.print(table)
        for line in (res.message or "").split("\n"):
            console.print(Text("- " + line))
        return
    console.print(Text(res.message or ""))


def _print_clean_overview(console, session: DataSession) -> None:
    rep = session.active.report
    if console is None:
        print(f"Cleaned '{session.path.name}' -> sheet '{session.active.name}': {rep.headline()}")
        return
    from rich.panel import Panel
    from rich.table import Table
    from rich.text import Text

    console.print(Panel(
        Text(f"{rep.rows_before:,} rows x {rep.cols_before} cols  ->  {rep.rows_after:,} rows x {rep.cols_after} cols\n{rep.headline()}",
             style="bold"),
        title=f"Auto-cleaned: {session.path.name}  [{session.active.name}]",
        border_style="cyan",
    ))
    table = Table(header_style="bold cyan", title="Column profile", title_style="bold")
    for col in ["Column", "Type", "Non-empty", "Missing", "Unique", "Summary"]:
        table.add_column(Text(col), justify="right" if col in {"Non-empty", "Missing", "Unique"} else "left", max_width=58)
    for p in rep.columns:
        table.add_row(Text(p.name), Text(p.type_label), Text(f"{p.count:,}"), Text(f"{p.missing:,}"), Text(f"{p.unique:,}"), Text(p.detail()))
    console.print(table)


# ---------------------------------------------------------------------------
# Commands
# ---------------------------------------------------------------------------

def cmd_clean(args) -> int:
    console = _make_console()
    src = Path(args.file).expanduser().resolve()
    out = Path(args.out).expanduser().resolve() if args.out else src.with_name(src.stem + "_cleaned.xlsx")
    out.parent.mkdir(parents=True, exist_ok=True)
    try:
        session = DataSession(src, sheet=args.sheet, fill_missing=args.fill, output_dir=out.parent)
    except (IngestError, Exception) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    if getattr(args, "fuzzy", False):
        if session.big:
            if console is not None:
                from rich.text import Text
                console.print(Text("Note: --fuzzy is skipped in big-file mode (run 'merge fuzzy values' per query instead).", style="yellow"))
        else:
            from . import fuzzy as fz
            n_changes = 0
            for s in session.sheets:
                new_df, changes, _groups = fz.apply_fuzzy_values(s.df)
                if changes:
                    s.df = new_df
                    s.report.changes.append(
                        "Fuzzy value merges: " + "; ".join(changes[:10]) + (f" ... (+{len(changes) - 10} more)" if len(changes) > 10 else "")
                    )
                    n_changes += len(changes)
            session.df = session.active.df.copy()
            if console is not None:
                from rich.text import Text
                console.print(Text(f"Fuzzy value merges applied: {n_changes} variant(s) replaced across {len(session.sheets)} sheet(s).", style="cyan"))
    sheets = session.sheets
    active = session.active
    try:
        if out.suffix.lower() == ".csv":
            session._export_current_csv(out)
        else:
            if out.suffix.lower() != ".xlsx":
                out = out.with_suffix(".xlsx")
            write_report(out, **session._report_kwargs())
    except PermissionError:
        print(f"Error: could not write {out} - is it open in Excel? Close it and try again.", file=sys.stderr)
        return 1
    except Exception as exc:
        print(f"Error: could not write {out}: {exc}", file=sys.stderr)
        return 1
    if console is None:
        for s in sheets:
            print(f"[{s.name}] {s.report.rows_before} -> {s.report.rows_after} rows. {s.report.headline()}")
        print(f"Saved: {out}")
    else:
        from rich.panel import Panel
        from rich.text import Text
        console.print(Panel(Text("DataButler - one command, clean data", style="bold"), subtitle=f"v{__version__}", border_style="cyan"))
        for s in sheets:
            r = s.report
            console.print(Text(f"Sheet '{s.name}': {r.rows_before:,} rows x {r.cols_before} -> {r.rows_after:,} rows x {r.cols_after}", style="bold"))
            console.print(Text("  " + r.headline()))
        console.print()
        for p in active.report.columns:
            console.print(Text(f"  {p.name:<24} {p.type_label:<10} {p.detail()}", style=""))
        console.print()
        if session.big and session.big_cleaned_csv:
            console.print(Text(f"Full cleaned data ({active.report.rows_after:,} rows) saved as CSV: {session.big_cleaned_csv}", style="bold green"))
        console.print(Text(f"Saved cleaned workbook: {out}", style="bold green"))
        if not args.no_hints:
            numeric = [p.name for p in active.report.columns if p.kind == "number"]
            cats = [p.name for p in active.report.columns if p.kind == "text"]
            example = f"total {numeric[0]} by {cats[0]}" if numeric and cats else "summary"
            console.print(Text("Next: ask a question in one line, e.g.", style="dim"))
            console.print(Text(f'  databutler ask "{src.name}" "{example}"', style="dim"))
            console.print(Text(f'  databutler chat "{src.name}"    (type commands one by one)', style="dim"))
    return 0


def _ai_enabled(args) -> bool:
    """True if --ai was passed or DATABUTLER_AI=1 is set."""
    from .llm import ai_default_enabled
    return bool(getattr(args, "ai", False)) or ai_default_enabled()


def _ask_with_ai(session: DataSession, text: str, use_ai: bool):
    """Run a command deterministically; if that fails and AI is enabled, let the LLM translate it first.

    Returns (results, ai_info) where ai_info is None for normal execution or (commands, explanation).
    Raises CommandError with a combined message if both paths fail.
    """
    try:
        return session.execute(text), None
    except CommandError as exc:
        if not use_ai:
            raise
        from .llm import LLMConfig, LLMError, execute_with_ai

        cfg = LLMConfig.from_env()
        if not cfg.configured:
            raise CommandError(
                f"{exc}  |  AI assist is on but no LLM is configured. Set DATABUTLER_LLM_API_KEY "
                f"(or OPENAI_API_KEY / GEMINI_API_KEY / GROQ_API_KEY) or DATABUTLER_LLM_BASE_URL=http://localhost:11434/v1 for a local model."
            ) from exc
        try:
            results, commands, explanation = execute_with_ai(session, text, cfg)
        except LLMError as llm_exc:
            raise CommandError(f"{exc}  |  AI assist: {llm_exc}") from llm_exc
        return results, (commands, explanation)


def _print_ai_note(console, ai_info) -> None:
    if not ai_info:
        return
    commands, explanation = ai_info
    note = "AI translated your question into: " + "; ".join(commands) + (f"  ({explanation})" if explanation else "")
    if console is not None:
        from rich.text import Text
        console.print(Text(note, style="italic cyan"))
    else:
        print(note)


def _run_commands(session: DataSession, command: str, console, *, max_rows: int = 15, use_ai: bool = False) -> int:
    try:
        results, ai_info = _ask_with_ai(session, command, use_ai)
    except CommandError as exc:
        if console is not None:
            from rich.text import Text
            console.print(Text(f"Error: {exc}", style="bold red"))
        else:
            print(f"Error: {exc}", file=sys.stderr)
        return 1
    _print_ai_note(console, ai_info)
    for res in results:
        print_result(console, res, max_rows=max_rows)
    return 0


def cmd_ask(args) -> int:
    console = _make_console()
    src = Path(args.file).expanduser().resolve()
    out = Path(args.out).expanduser().resolve() if args.out else src.with_name(src.stem + "_report.xlsx")
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    try:
        session = DataSession(src, sheet=args.sheet, fill_missing=args.fill, output_dir=out.parent)
    except (IngestError, Exception) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    if not args.quiet:
        _print_clean_overview(console, session)
        if console is not None:
            from rich.text import Text
            console.print(Text(f"\n> {args.command}\n", style="bold yellow"))
    code = _run_commands(session, args.command, console, max_rows=args.rows, use_ai=_ai_enabled(args))
    try:
        out.parent.mkdir(parents=True, exist_ok=True)
        session.save_report(out)
    except PermissionError:
        print(f"Error: could not write {out} - is it open in Excel? Close it and try again.", file=sys.stderr)
        return 1
    if console is not None:
        from rich.text import Text
        console.print(Text(f"\nReport saved: {out}", style="bold green"))
        console.print(Text("Open it in Excel to see the cleaned data, results and native charts.", style="dim"))
    else:
        print(f"Report saved: {out}")
    return code


def cmd_chat(args) -> int:
    console = _make_console()
    src = Path(args.file).expanduser().resolve()
    out = Path(args.out).expanduser().resolve() if args.out else src.with_name(src.stem + "_report.xlsx")
    try:
        session = DataSession(src, sheet=args.sheet, fill_missing=args.fill, output_dir=out.parent)
    except (IngestError, Exception) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    _print_clean_overview(console, session)
    use_ai = _ai_enabled(args)
    ai_banner = ""
    if use_ai:
        from .llm import LLMConfig
        cfg = LLMConfig.from_env()
        ai_banner = f" AI assist ON ({cfg.describe()})." if cfg.configured else " AI assist is ON but no LLM is configured (set DATABUTLER_LLM_API_KEY or DATABUTLER_LLM_BASE_URL)."
    if console is not None:
        from rich.text import Text
        console.print(Text("Chat mode. Type a command (e.g. 'total sales by region'), or any question if AI assist is on. 'help' for the list, 'save' to write Excel, 'quit' to exit." + ai_banner, style="bold"))
    else:
        print("Chat mode. Type a command, 'help', 'save', or 'quit'." + ai_banner)
    exit_code = 0
    while True:
        try:
            line = input("\ndata> ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            break
        if not line:
            continue
        if line.casefold() in {"quit", "exit", "q", "bye"}:
            break
        try:
            results, ai_info = _ask_with_ai(session, line, use_ai)
        except CommandError as exc:
            if console is not None:
                from rich.text import Text
                console.print(Text(f"Error: {exc}", style="bold red"))
            else:
                print(f"Error: {exc}", file=sys.stderr)
            continue
        _print_ai_note(console, ai_info)
        for res in results:
            print_result(console, res, max_rows=args.rows)
        for res in results:
            if res.kind == "save":
                exit_code = 0
    # auto-save at exit if anything useful was produced
    if session.results or session.modified or session.saved_paths:
        try:
            out.parent.mkdir(parents=True, exist_ok=True)
            session.save_report(out)
            msg = f"Report saved: {out}"
            if console is not None:
                from rich.text import Text
                console.print(Text(msg, style="bold green"))
            else:
                print(msg)
        except OSError as exc:
            print(f"Could not save report: {exc}", file=sys.stderr)
    return exit_code


def cmd_watch(args) -> int:
    """Watch a folder: every data file dropped in becomes a cleaned Excel report."""
    from .watch import DEFAULT_INBOX_NAME, watch_folder

    inbox = Path(args.folder).expanduser().resolve() if args.folder else Path.cwd() / DEFAULT_INBOX_NAME
    out = Path(args.out).expanduser().resolve() if args.out else None
    archive = Path(args.archive).expanduser().resolve() if args.archive else None

    def emit(msg: str) -> None:
        print(msg, flush=True)

    try:
        watch_folder(
            inbox, out, archive, interval=args.every, once=args.once, move_processed=not args.keep,
            auto_charts=not args.no_auto_charts, printer=emit,
        )
    except KeyboardInterrupt:
        print("\nStopped watching.")
    return 0


def cmd_ui(args) -> int:
    ui_path = Path(__file__).with_name("ui.py")
    try:
        import streamlit  # noqa: F401
    except Exception:
        print("The web UI needs Streamlit. Install it with:  pip install streamlit", file=sys.stderr)
        return 1
    # Streamlit asks for an email address on its very first run unless a credentials file exists.
    # Create an empty one so the app starts straight away (no email is sent).
    try:
        cred = Path.home() / ".streamlit" / "credentials.toml"
        if not cred.exists():
            cred.parent.mkdir(parents=True, exist_ok=True)
            cred.write_text('[general]\nemail = ""\n', encoding="utf-8")
    except Exception:
        pass
    import subprocess
    cmd = [sys.executable, "-m", "streamlit", "run", str(ui_path), "--server.port", str(args.port), "--browser.gatherUsageStats", "false"]
    print("Starting the DataButler web app ... (Ctrl+C to stop)")
    try:
        return subprocess.call(cmd)
    except KeyboardInterrupt:
        return 0


def cmd_commands(args) -> int:
    print(COMMAND_HELP)
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="databutler",
        description="One command to clean messy spreadsheets and answer questions about them.",
    )
    p.add_argument("--version", action="version", version=f"DataButler {__version__}")
    sub = p.add_subparsers(dest="cmd", required=True)

    def add_common(sp):
        sp.add_argument("file", help="Excel (.xlsx/.xls), CSV/TSV, JSON or Parquet file")
        sp.add_argument("--sheet", "-s", default=None, help="Only use this worksheet (default: all sheets)")
        sp.add_argument("--fill", default="keep", help="Missing-value strategy before analysis: keep (default), auto, median, mean, mode, zero, drop")

    c = sub.add_parser("clean", help="Auto-clean a file and write an Excel report")
    add_common(c)
    c.add_argument("-o", "--out", default=None, help="Output .xlsx (default: <file>_cleaned.xlsx next to the input)")
    c.add_argument("--no-hints", action="store_true", help="Hide the 'next step' hints")
    c.add_argument("--fuzzy", action="store_true", help="Also merge near-duplicate category spellings (fuzzy values) while cleaning")
    c.set_defaults(func=cmd_clean)

    ai_help = "If the built-in parser fails, let a configured LLM translate the free-form question into commands (also on by default with DATABUTLER_AI=1)"

    a = sub.add_parser("ask", help="Clean a file, answer a question, save the Excel report")
    add_common(a)
    a.add_argument("command", help="Question or instruction, e.g. \"total sales by region\"")
    a.add_argument("-o", "--out", default=None, help="Output report .xlsx (default: <file>_report.xlsx)")
    a.add_argument("--quiet", "-q", action="store_true", help="Skip the cleaning overview")
    a.add_argument("--rows", type=int, default=15, help="Rows shown on screen per table (default 15)")
    a.add_argument("--ai", action="store_true", help=ai_help)
    a.set_defaults(func=cmd_ask)

    r = sub.add_parser("run", help="Run several commands in sequence (separate with ';')")
    add_common(r)
    r.add_argument("command", help="e.g. \"remove duplicates; fill missing in Sales with median; total sales by region; chart it\"")
    r.add_argument("-o", "--out", default=None, help="Output report .xlsx")
    r.add_argument("--quiet", "-q", action="store_true")
    r.add_argument("--rows", type=int, default=15)
    r.add_argument("--ai", action="store_true", help=ai_help)
    r.set_defaults(func=cmd_ask)

    ch = sub.add_parser("chat", help="Interactive mode: type commands one by one")
    add_common(ch)
    ch.add_argument("-o", "--out", default=None, help="Report path used when saving / exiting")
    ch.add_argument("--rows", type=int, default=15)
    ch.add_argument("--ai", action="store_true", help=ai_help)
    ch.set_defaults(func=cmd_chat)

    w = sub.add_parser("watch", help="Watch a folder: every data file dropped in is cleaned and turned into an Excel report")
    w.add_argument("folder", nargs="?", default=None, help="Inbox folder (default: ./DataButler_Inbox)")
    w.add_argument("--out", default=None, help="Where reports are written (default: <inbox>/_reports)")
    w.add_argument("--archive", default=None, help="Where processed input files are moved (default: <inbox>/_processed)")
    w.add_argument("--every", type=float, default=60, help="Seconds between checks (default: 60)")
    w.add_argument("--once", action="store_true", help="Process the files present now and exit (for Task Scheduler / cron)")
    w.add_argument("--keep", action="store_true", help="Leave processed input files in the inbox instead of moving them")
    w.add_argument("--no-auto-charts", action="store_true", help="Skip the default automatic totals/trend/top charts in reports")
    w.set_defaults(func=cmd_watch)

    u = sub.add_parser("ui", help="Open the web app (drag a file, type commands, download the report)")
    u.add_argument("--port", type=int, default=8501)
    u.set_defaults(func=cmd_ui)

    cm = sub.add_parser("commands", help="Print the command cheat sheet")
    cm.set_defaults(func=cmd_commands)
    return p


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args) or 0)


if __name__ == "__main__":
    raise SystemExit(main())
