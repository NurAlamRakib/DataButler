"""Optional LLM front-end.

The LLM is only a *translator*: it turns a free-form question into ordinary
DataButler commands, which are validated by the normal parser and executed by
the deterministic engine. Nothing is executed that a user could not have typed.

Configuration (environment variables):
  DATABUTLER_LLM_API_KEY   API key (falls back to OPENAI_API_KEY, GEMINI_API_KEY,
                           GOOGLE_API_KEY, GROQ_API_KEY, OPENROUTER_API_KEY, MISTRAL_API_KEY)
  DATABUTLER_LLM_MODEL     model name (sensible defaults per provider)
  DATABUTLER_LLM_BASE_URL  OpenAI-compatible endpoint; e.g. http://localhost:11434/v1 for Ollama
                           (required for local models, which need no API key)
  DATABUTLER_AI=1          equivalent of always passing --ai on the command line
"""

from __future__ import annotations

import json
import os
import re
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass
from typing import Any, Callable

import pandas as pd

from .clean import column_kind, fmt_date, fmt_num


class LLMError(Exception):
    """Raised when the LLM is not configured, unreachable or returns something unusable."""


_ENV_KEYS = ("DATABUTLER_LLM_API_KEY", "OPENAI_API_KEY", "GEMINI_API_KEY", "GOOGLE_API_KEY", "GROQ_API_KEY", "OPENROUTER_API_KEY", "MISTRAL_API_KEY")
_ENV_BASE = ("DATABUTLER_LLM_BASE_URL", "OPENAI_BASE_URL")
_PROVIDER_BASES = {
    "GEMINI_API_KEY": ("https://generativelanguage.googleapis.com/v1beta/openai", "gemini-2.0-flash"),
    "GOOGLE_API_KEY": ("https://generativelanguage.googleapis.com/v1beta/openai", "gemini-2.0-flash"),
    "GROQ_API_KEY": ("https://api.groq.com/openai/v1", "llama-3.3-70b-versatile"),
    "OPENROUTER_API_KEY": ("https://openrouter.ai/api/v1", "openai/gpt-4o-mini"),
    "MISTRAL_API_KEY": ("https://api.mistral.ai/v1", "mistral-small-latest"),
}


def _first_env(names: tuple[str, ...]) -> tuple[str, str]:
    for n in names:
        v = (os.environ.get(n) or "").strip()
        if v:
            return v, n
    return "", ""


def _is_local_url(url: str) -> bool:
    try:
        host = (urllib.parse.urlparse(url).hostname or "").lower()
    except Exception:
        return False
    return host in {"localhost", "127.0.0.1", "0.0.0.0", "::1", "host.docker.internal"}


@dataclass
class LLMConfig:
    api_key: str | None = None
    base_url: str = "https://api.openai.com/v1"
    model: str = "gpt-4o-mini"
    timeout: float = 60.0
    source: str = ""

    @property
    def is_local(self) -> bool:
        return _is_local_url(self.base_url)

    @property
    def configured(self) -> bool:
        if not self.base_url or not self.model:
            return False
        return bool(self.api_key) or self.is_local

    @classmethod
    def from_env(cls) -> "LLMConfig":
        key, key_env = _first_env(_ENV_KEYS)
        base_raw, base_env = _first_env(_ENV_BASE)
        if base_raw:
            base = base_raw.rstrip("/")
            source = base_env
        elif key_env in _PROVIDER_BASES:
            base, _default_model = _PROVIDER_BASES[key_env]
            source = key_env
        else:
            base = "https://api.openai.com/v1"
            source = key_env
        local = _is_local_url(base)
        if not key and not local:
            return cls(api_key=None, base_url=base, model="", source="")
        if key_env in _PROVIDER_BASES and not base_raw:
            default_model = _PROVIDER_BASES[key_env][1]
        elif local:
            default_model = "llama3.1"
        else:
            default_model = "gpt-4o-mini"
        model = (os.environ.get("DATABUTLER_LLM_MODEL") or "").strip() or default_model
        return cls(api_key=key or None, base_url=base, model=model, source=source or ("local" if local else "env"))

    def describe(self) -> str:
        where = "local" if self.is_local else "cloud"
        return f"{self.model} @ {self.base_url} ({where})"

    def chat(self, messages: list[dict[str, str]]) -> str:
        """Send a chat-completions request (OpenAI-compatible) and return the reply text."""
        if not self.configured:
            raise LLMError(
                "No LLM is configured. Set DATABUTLER_LLM_API_KEY (or OPENAI_API_KEY / GEMINI_API_KEY / GROQ_API_KEY), "
                "or DATABUTLER_LLM_BASE_URL=http://localhost:11434/v1 for a local Ollama model."
            )
        url = self.base_url.rstrip("/")
        if not url.endswith("/chat/completions"):
            url += "/chat/completions"
        payload = {"model": self.model, "messages": messages, "temperature": 0}
        headers = {"Content-Type": "application/json", "User-Agent": "DataButler-LLM"}
        if self.api_key:
            headers["Authorization"] = f"Bearer {self.api_key}"
        req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST")
        try:
            with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                data = json.loads(resp.read().decode("utf-8", "replace"))
        except urllib.error.HTTPError as exc:
            detail = ""
            try:
                detail = exc.read().decode("utf-8", "replace")[:240]
            except Exception:
                pass
            raise LLMError(f"LLM request failed (HTTP {exc.code}): {detail or exc.reason}") from exc
        except Exception as exc:
            raise LLMError(f"Could not reach the LLM at {self.base_url}: {exc}") from exc
        try:
            content = data["choices"][0]["message"]["content"]
        except Exception as exc:
            raise LLMError(f"The LLM returned an unexpected response: {str(data)[:200]}") from exc
        if isinstance(content, list):  # some providers return content parts
            content = "".join(str(part.get("text", "")) if isinstance(part, dict) else str(part) for part in content)
        return str(content or "")


# ---------------------------------------------------------------------------
# Prompt building
# ---------------------------------------------------------------------------

_SYSTEM_PROMPT = """You translate a business user's question about one data table into DataButler commands.

Rules:
- Use ONLY the columns listed in the schema (copy their names exactly as written).
- Output ONLY a JSON object, no markdown fences, in this shape:
  {"commands": ["command 1", "command 2"], "explanation": "one short sentence"}
- Each item in "commands" is one command. Usually one command is enough; at most 4, executed in order.
- Use only the supported syntax below. Never invent new syntax. Do not change data unless the user asks for it.
- Values: plain numbers without currency/commas; dates as YYYY-MM-DD; text values without quotes are fine.
- Never output save/export/help commands.

SUPPORTED COMMANDS (examples in <...> are placeholders):
Questions & aggregations:
  total|sum|average|avg|mean|median|max|min|count|std of <value> by <group1>[, <group2>] [where <cond>]
  <value> by <group>                      (defaults to total for numbers, count otherwise)
  top N <group> by <value> | bottom N <group> by <value>
  which <group> has the highest|lowest|most|least <value>
  count by <group> | how many rows
  pivot <value> by <row> and <col>
  <value> by month | year | quarter | week | weekday | day     (uses the date column)
  summary | show columns | show N rows
  Filter clause (append to any question above): where <col> <op> <value> [and <col> <op> <value> ...]
  <op> is one of: =  !=  >  >=  <  <=  contains  not contains  starts with  ends with  in A, B  not in A, B  is empty  is not empty
Time & statistics:
  growth of <value> by month|quarter|year|week|day [yoy]
  running total of <value> by month|quarter|year|week|day
  share of <value> by <group>
  forecast <value> by month|quarter|year for next N months|quarters|years
  correlation <numeric col A> and <numeric col B> [where <cond>]
Charts (prefix any aggregate/question above; or append "chart it" to chart the previous result):
  chart [bar|line|pie|area] ...   |   histogram of <col>   |   scatter <y> vs <x>
Columns & data quality (only when the user asks for changes):
  add column <Name> = <colA> +|-|*|/ <colB or number>
  add column <Name> = if <col> <op> <value> then <value1> else <value2>
  add column <Name> = days between <dateColA> and <dateColB>
  add column <Name> = percentage of <col> by <group>
  add column <Name> = running total of <col> by <dateCol>
  add column <Name> = round <col> to N
  add column <Name> = rank by <col> [asc]
  rank by <col> [asc] | round <col> to N
  fill missing [in <col>] with mean|median|mode|0|<value>
  drop rows with missing values [in <col>] | drop columns A, B | keep columns A, B
  rename <old> to <new> | replace <old> with <new> [in <col>]
  remove duplicates [on <col>] | sort by <col> [asc|desc] | filter <cond>
  convert <col> to number|date|text
  join with <file.xlsx or file.csv> on <key column> | lookup <colA>, <colB> from <file> by <key column>
  find fuzzy values | merge fuzzy values | find near duplicates | remove near duplicates

Return at most 4 commands and make sure each one follows the syntax above exactly."""


def schema_summary(df: pd.DataFrame, max_cols: int = 40) -> str:
    """Compact description of the table (columns, types, ranges, example values) for the prompt."""
    lines = [f"Table: {len(df):,} rows x {len(df.columns)} columns"]
    for c in list(df.columns)[:max_cols]:
        s = df[c]
        kind = column_kind(s)
        non_null = s.dropna()
        missing = int(s.isna().sum())
        if kind == "number":
            v = pd.to_numeric(non_null, errors="coerce").dropna()
            detail = f"min {fmt_num(v.min())}, max {fmt_num(v.max())}, mean {fmt_num(v.mean())}" if len(v) else "no values"
        elif kind in ("date", "datetime"):
            detail = f"from {fmt_date(non_null.min(), kind == 'date')} to {fmt_date(non_null.max(), kind == 'date')}" if len(non_null) else "no values"
        elif kind == "boolean":
            detail = f"{int((non_null == True).sum())} true / {int((non_null == False).sum())} false"  # noqa: E712
        else:
            if len(non_null):
                vc = non_null.astype(str).value_counts().head(8)
                detail = f"{non_null.nunique()} unique; e.g. " + ", ".join(f"'{k}' ({n})" for k, n in vc.items())
            else:
                detail = "no values"
        lines.append(f'- "{c}" ({kind}): {detail}' + (f"; {missing} missing" if missing else ""))
    if len(df.columns) > max_cols:
        lines.append(f"... and {len(df.columns) - max_cols} more columns")
    return "\n".join(lines)


def build_messages(question: str, df: pd.DataFrame) -> list[dict[str, str]]:
    user = f"Schema:\n{schema_summary(df)}\n\nQuestion: {question.strip()}"
    return [{"role": "system", "content": _SYSTEM_PROMPT}, {"role": "user", "content": user}]


# ---------------------------------------------------------------------------
# Parsing the model's answer / validation / execution
# ---------------------------------------------------------------------------

def parse_llm_plan(text: str) -> tuple[list[str], str]:
    """Extract (commands, explanation) from the model's reply (JSON preferred, lenient fallback)."""
    raw = (text or "").strip()
    if not raw:
        raise LLMError("The LLM returned an empty answer.")
    cleaned = raw
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```[a-zA-Z0-9_-]*\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned).strip()

    obj: Any = None
    try:
        obj = json.loads(cleaned)
    except Exception:
        for pattern in (r"\{.*\}", r"\[.*\]"):
            m = re.search(pattern, cleaned, re.S)
            if m:
                try:
                    obj = json.loads(m.group(0))
                    break
                except Exception:
                    continue
    commands: list[str] = []
    explanation = ""
    if isinstance(obj, dict):
        cmds = obj.get("commands", obj.get("command", obj.get("steps", [])))
        if isinstance(cmds, str):
            cmds = [cmds]
        if isinstance(cmds, list):
            for c in cmds:
                if isinstance(c, str):
                    commands.extend(p.strip() for p in c.split(";") if p.strip())
        explanation = str(obj.get("explanation") or obj.get("reason") or "").strip()
    elif isinstance(obj, list):
        for c in obj:
            if isinstance(c, str):
                commands.extend(p.strip() for p in c.split(";") if p.strip())
    if not commands:
        # last resort: treat non-empty lines as commands (strip bullets / numbering / backticks)
        lines = []
        for ln in raw.splitlines():
            ln = re.sub(r"^\s*(?:[-*•]|\d+[.)])\s*", "", ln).strip().strip("`")
            if not ln or ln.startswith("{") or ln.startswith("["):
                continue
            if ln.endswith(":") or re.match(r"^(?:commands?|steps?|explanation|reason|answer)\s*:", ln, re.I):
                continue
            lines.append(ln)
        commands = lines
    commands = [c.strip() for c in commands if c and c.strip()]
    if not commands:
        raise LLMError("The LLM did not return any commands.")
    return commands[:6], explanation


def translate_to_commands(question: str, df: pd.DataFrame, config: LLMConfig | None = None, *,
                          chat_fn: Callable[[list[dict[str, str]]], str] | None = None, max_repair: int = 1
                          ) -> tuple[list[str], str]:
    """Ask the LLM for commands and validate every command with the deterministic parser.

    If a proposed command does not parse, the model gets one chance to repair it (``max_repair``).
    Returns (validated commands, explanation).
    """
    cfg = config or LLMConfig.from_env()
    if chat_fn is None:
        if not cfg.configured:
            raise LLMError(
                "No LLM is configured. Set DATABUTLER_LLM_API_KEY (or OPENAI_API_KEY / GEMINI_API_KEY / GROQ_API_KEY), "
                "or DATABUTLER_LLM_BASE_URL=http://localhost:11434/v1 for a local Ollama model."
            )
        chat_fn = cfg.chat

    from .commands import parse_command, ParseError  # local import avoids a circular import

    messages = build_messages(question, df)
    last_error: LLMError | None = None
    for attempt in range(max(0, int(max_repair)) + 1):
        reply = chat_fn(messages)
        try:
            commands, explanation = parse_llm_plan(reply)
        except LLMError as exc:
            last_error = exc
            if attempt >= max_repair:
                break
            messages.append({"role": "assistant", "content": reply})
            messages.append({"role": "user", "content": "That reply could not be read. Return ONLY the JSON object {\"commands\": [...], \"explanation\": \"...\"} using the supported syntax."})
            continue
        errors: list[str] = []
        for cmd in commands:
            try:
                parse_command(cmd, df)
            except ParseError as exc:
                errors.append(f"- `{cmd}` -> {exc}")
            except Exception as exc:  # AnalysisError (e.g. unknown column)
                errors.append(f"- `{cmd}` -> {exc}")
        if not errors:
            return commands, explanation
        last_error = LLMError("The LLM proposed a command that does not fit this table: " + " | ".join(e[:200] for e in errors[:2]))
        if attempt >= max_repair:
            break
        messages.append({"role": "assistant", "content": reply})
        messages.append({
            "role": "user",
            "content": "These commands failed validation:\n" + "\n".join(errors)
            + "\nFix them using only the columns and command syntax from the instructions. Return the corrected JSON object only.",
        })
    raise last_error or LLMError("The LLM could not produce a valid command.")


def execute_with_ai(session: Any, question: str, config: LLMConfig | None = None, *,
                    chat_fn: Callable[[list[dict[str, str]]], str] | None = None
                    ) -> tuple[list[Any], list[str], str]:
    """Translate a free-form question with the LLM and execute the resulting commands.

    Returns (results, commands, explanation). Raises LLMError or CommandError.
    """
    cfg = config or LLMConfig.from_env()
    commands, explanation = translate_to_commands(question, session.df, cfg, chat_fn=chat_fn)
    plan = "; ".join(commands)
    try:
        results = session.execute(plan)
    except Exception as exc:
        raise LLMError(f"AI translated the question to '{plan}' but that failed: {exc}") from exc
    return results, commands, explanation


def ai_default_enabled() -> bool:
    """True when DATABUTLER_AI=1/true/on/yes is set in the environment."""
    return (os.environ.get("DATABUTLER_AI") or "").strip().casefold() in {"1", "true", "yes", "on"}
