"""Drop-a-file-in-this-folder automation.

Any supported data file placed in the inbox folder is cleaned, analysed with a
few sensible default charts, saved as an Excel report and moved to _processed
(or _failed with an error log). Run it once or keep watching on a schedule.
"""

from __future__ import annotations

import shutil
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable

import pandas as pd

from .commands import CommandError, DataSession
from .ingest import SUPPORTED_EXTS

DEFAULT_INBOX_NAME = "DataButler_Inbox"


@dataclass
class ProcessedFile:
    source: Path
    status: str = "ok"               # ok | error
    report: Path | None = None
    archived_to: Path | None = None
    message: str = ""
    analyses: list[str] = field(default_factory=list)


def _is_candidate(p: Path) -> bool:
    if not p.is_file():
        return False
    if p.suffix.lower() not in SUPPORTED_EXTS:
        return False
    name = p.name
    if name.startswith(("~$", ".", "_")):
        return False
    if name.lower().endswith("_report.xlsx") or name.lower().endswith("_cleaned.csv"):
        return False
    return True


def default_analyses(df: pd.DataFrame, max_results: int = 4) -> list[str]:
    """Pick a few commands that produce a useful automatic report for this table."""
    nums: list[tuple[float, str]] = []
    for c in df.columns:
        if pd.api.types.is_numeric_dtype(df[c]) and not pd.api.types.is_bool_dtype(df[c]):
            s = pd.to_numeric(df[c], errors="coerce").dropna()
            if len(s) and s.nunique() > 1:
                nums.append((float(s.max() - s.min()), str(c)))
    nums.sort(reverse=True)
    num_cols = [c for _, c in nums]
    dates = [str(c) for c in df.columns if pd.api.types.is_datetime64_any_dtype(df[c])]
    cats: list[tuple[int, str]] = []
    for c in df.columns:
        name = str(c)
        if name in num_cols or name in dates or pd.api.types.is_bool_dtype(df[c]):
            continue
        try:
            nun = int(df[c].nunique(dropna=True))
        except Exception:
            continue
        if 1 < nun <= 30:
            cats.append((nun, name))
    cats.sort()
    cat_cols = [c for _, c in cats]

    cmds: list[str] = []
    if num_cols and cat_cols:
        n = num_cols[0]
        lead = "" if n.casefold().startswith(("total", "sales", "revenue", "amount")) else "total "
        cmds.append(f"chart {lead}{n} by {cat_cols[0]}")
        if dates:
            cmds.append(f"chart {lead}{n} by month")
        top_cat = cat_cols[-1]
        if top_cat != cat_cols[0] and len(cat_cols) > 1:
            cmds.append(f"top 5 {top_cat} by {n}")
        if dates:
            cmds.append(f"growth of {lead}{n} by month")
    elif num_cols:
        cmds.append(f"average {num_cols[0]}")
        if dates:
            cmds.append(f"chart {num_cols[0]} by month")
            cmds.append(f"growth of {num_cols[0]} by month")
    elif cat_cols:
        cmds.append(f"count by {cat_cols[0]}")
    return cmds[:max_results]


def auto_analyse(session: DataSession, max_results: int = 4) -> list[str]:
    """Run the default analyses on a session (errors on one command are skipped silently)."""
    done: list[str] = []
    for cmd in default_analyses(session.df, max_results=max_results):
        try:
            session.execute(cmd)
            done.append(cmd)
        except CommandError:
            continue
    return done


def _unique_target(directory: Path, name: str) -> Path:
    target = directory / name
    if not target.exists():
        return target
    p = Path(name)
    return directory / f"{p.stem}_{datetime.now():%Y%m%d_%H%M%S}{p.suffix}"


def process_inbox(inbox: str | Path, out_dir: str | Path | None = None, archive_dir: str | Path | None = None,
                  failed_dir: str | Path | None = None, *, move_processed: bool = True, auto_charts: bool = True,
                  max_results: int = 4) -> list[ProcessedFile]:
    """Process every supported data file currently sitting directly inside ``inbox``."""
    inbox_p = Path(inbox).expanduser().resolve()
    inbox_p.mkdir(parents=True, exist_ok=True)
    out_p = Path(out_dir).expanduser().resolve() if out_dir else inbox_p / "_reports"
    archive_p = Path(archive_dir).expanduser().resolve() if archive_dir else inbox_p / "_processed"
    failed_p = Path(failed_dir).expanduser().resolve() if failed_dir else inbox_p / "_failed"
    out_p.mkdir(parents=True, exist_ok=True)

    results: list[ProcessedFile] = []
    # sorted for deterministic order; only files directly in the inbox (subfolders are ignored)
    for src in sorted(p for p in inbox_p.iterdir() if _is_candidate(p)):
        report_path: Path | None = None
        archived: Path | None = None
        try:
            session = DataSession(src, output_dir=out_p, relative_base=inbox_p)
            if session.df.empty or session.df.shape[1] == 0:
                raise ValueError("No data table found in this file (0 rows / columns after cleaning).")
            analyses = auto_analyse(session, max_results=max_results) if auto_charts else []
            report_path = out_p / f"{src.stem}_report.xlsx"
            if report_path.exists():
                report_path = out_p / f"{src.stem}_{datetime.now():%Y%m%d_%H%M%S}_report.xlsx"
            session.save_report(report_path)
            if move_processed:
                archive_p.mkdir(parents=True, exist_ok=True)
                target = _unique_target(archive_p, src.name)
                shutil.move(str(src), str(target))
                archived = target
            rows = len(session.df)
            results.append(ProcessedFile(
                source=src, status="ok", report=report_path, archived_to=archived, analyses=analyses,
                message=f"cleaned {rows:,} row(s) x {session.df.shape[1]} column(s); {len(analyses)} automatic analysis step(s)",
            ))
        except Exception as exc:  # keep the watcher alive whatever happens to one file
            msg = f"{type(exc).__name__}: {exc}"
            failed_to: Path | None = None
            try:
                failed_p.mkdir(parents=True, exist_ok=True)
                if src.exists() and move_processed:
                    failed_to = _unique_target(failed_p, src.name)
                    shutil.move(str(src), str(failed_to))
                err_file = failed_p / f"{src.stem}_ERROR.txt"
                err_file.write_text(
                    f"{datetime.now():%Y-%m-%d %H:%M:%S}\nFile: {src}\n{msg}\n", encoding="utf-8",
                )
            except Exception:
                pass
            results.append(ProcessedFile(source=src, status="error", report=report_path, archived_to=failed_to, message=msg))
    return results


def watch_folder(inbox: str | Path, out_dir: str | Path | None = None, archive_dir: str | Path | None = None,
                 failed_dir: str | Path | None = None, *, interval: float = 60.0, once: bool = False,
                 move_processed: bool = True, auto_charts: bool = True, max_results: int = 4,
                 printer: Callable[[str], None] | None = None, stop_event: object | None = None) -> list[ProcessedFile]:
    """Process the inbox now and then keep checking every ``interval`` seconds until interrupted."""
    emit = printer or (lambda msg: print(msg, flush=True))
    inbox_p = Path(inbox).expanduser().resolve()
    inbox_p.mkdir(parents=True, exist_ok=True)
    out_p = Path(out_dir).expanduser().resolve() if out_dir else inbox_p / "_reports"
    emit(f"DataButler watch: {inbox_p}")
    emit(f"  reports -> {out_p}")
    emit(f"  processed files -> {archive_dir if archive_dir else inbox_p / '_processed'}   (Ctrl+C to stop)")
    all_done: list[ProcessedFile] = []
    while True:
        processed = process_inbox(inbox_p, out_p, archive_dir, failed_dir, move_processed=move_processed,
                                  auto_charts=auto_charts, max_results=max_results)
        for r in processed:
            if r.status == "ok":
                emit(f"[OK] {r.source.name}: {r.message} -> {r.report}")
            else:
                emit(f"[FAILED] {r.source.name}: {r.message}")
        all_done.extend(processed)
        if once:
            if not processed:
                emit("No new files found.")
            break
        if stop_event is not None and getattr(stop_event, "is_set", lambda: False)():
            break
        try:
            time.sleep(max(1.0, float(interval)))
        except KeyboardInterrupt:
            emit("Stopped watching.")
            break
    return all_done
