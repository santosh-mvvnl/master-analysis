r"""
Conversational Multi-Turn SQL Agent (Antigravity-style Chat -> Draft DuckDB SQL).

Supports 3 selectable LLM brains (default: **Google Gemini / `GEMINI_API_KEY`**):
  1. `gemini`:            Google Gemini (`GEMINI_API_KEY` — Default)
  2. `openai_compatible`: OpenAI / Groq / OpenRouter (`OPENAI_API_KEY` / `NL_LLM_API_KEY` + `NL_LLM_BASE_URL`)
  3. `ollama`:            Local Ollama (`http://localhost:11434/v1` — 100% free & offline)

Gracefully falls back to a schema-aware offline conversational agent when no API key
or Ollama server is reachable — and clearly reports which brain answered.

Privacy & Rule #4 guarantees:
  - Sends ONLY schema column names, dataset period label, and small non-PII format samples.
  - Explicitly blocks PII columns (`NAME`, `FATHER_NAME`, `ADDRESS`, `MOBILE_NO`, `ACCT_ID`, etc.).
  - Never executes SQL automatically without explicit user submission (`Run Final SQL` / `run`).
"""

from __future__ import annotations

import copy
import json
import logging
import re
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

import duckdb

from config import CONFIG, AppConfig
from duckdb_pivot_engine import escape_sql_literal, filter_nonempty_files, quote_ident, validate_custom_predicate
from master_schema import NUMERIC_COLUMNS, make_value_label
from nl_query_builder import (
    NLQuerySpec,
    _build_lookup,
    _find_all_fields_in_order,
    _match_field,
    _parse_agg_token,
    _parse_criteria_clause,
    format_editable_sql,
    parse_nl_deterministic,
    parse_sql_to_pivot_spec,
)

logger = logging.getLogger(__name__)

# UI dropdown order (Gemini default, with OpenAI and Ollama selectable)
BRAIN_OPTIONS: List[Tuple[str, str]] = [
    ("gemini", "Google Gemini (GEMINI_API_KEY — Default)"),
    ("openai_compatible", "OpenAI / Compatible (OPENAI_API_KEY)"),
    ("ollama", "Local Ollama (Free & Offline)"),
]
BRAIN_LABEL_MAP: Dict[str, str] = dict(BRAIN_OPTIONS)

# PII columns strictly excluded from any LLM sample context
_PII_BLOCKLIST = {
    "NAME", "FATHER_NAME", "ADDRESS", "MOBILE_NO", "LANDLINE_NO",
    "ACCT_ID", "KNO", "SCNO", "SERIAL_NBR", "METER_BADGE_NO", "LAT", "LON",
    "MTR_NO_RECORDED", "EMAIL", "PAN", "AADHAAR",
}

_FLAG_UPPER_COLS = {"OPR_FLG", "INF_BILL", "HEALTHY_CONSUMER", "SAUBHAGYA_FLAG", "PTW_SCHEME_REGD"}
_MONTH_ABBR_MAP = {
    "january": "JAN", "february": "FEB", "march": "MAR", "april": "APR",
    "may": "MAY", "june": "JUN", "july": "JUL", "august": "AUG",
    "september": "SEP", "october": "OCT", "november": "NOV", "december": "DEC",
    "jan": "JAN", "feb": "FEB", "mar": "MAR", "apr": "APR", "jun": "JUN",
    "jul": "JUL", "aug": "AUG", "sep": "SEP", "sept": "SEP", "oct": "OCT",
    "nov": "NOV", "dec": "DEC",
}


@dataclass
class AgentTurnResult:
    """Result returned by `run_agent_turn()` for one user chat message."""

    reply: str
    draft_sql: str
    spec: NLQuerySpec
    action: str = "chat"  # "chat" | "run" | "reset"
    provider_used: str = "offline-agent"
    clarifications: List[str] = field(default_factory=list)


@dataclass
class AgentSessionState:
    """Mutable multi-turn chat state shared between UI and agent."""

    messages: List[Dict[str, str]] = field(default_factory=list)
    spec: Optional[NLQuerySpec] = None
    draft_sql: str = ""
    pending_suggestions: List[Dict[str, Any]] = field(default_factory=list)
    last_provider: str = "offline-agent"


def derive_period_pattern(period_label: str) -> str:
    """Converts `'November 2026'` -> `'NOV-2026'`, `'October 2026'` -> `'OCT-2026'`, else `''`."""
    raw = str(period_label or "").strip().lower()
    m = re.search(r"\b([a-z]+)\s+(\d{4})\b", raw)
    if m and m.group(1) in _MONTH_ABBR_MAP:
        return f"{_MONTH_ABBR_MAP[m.group(1)]}-{m.group(2)}"
    m2 = re.search(r"\b(0[1-9]|1[0-2])(\d{4})\b", raw)
    if m2:
        abbrs = ["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"]
        return f"{abbrs[int(m2.group(1)) - 1]}-{m2.group(2)}"
    return ""


def sample_column_formats(
    con: duckdb.DuckDBPyConnection,
    file_list: Sequence[str],
    user_text: str,
    available_fields: Sequence[str],
    config: AppConfig = CONFIG,
    max_cols: int = 5,
    max_vals: int = 10,
) -> Dict[str, List[str]]:
    """
    PII-safe DuckDB pre-flight sampler: samples up to `max_vals` authentic distinct
    values from the first non-empty file for non-PII columns mentioned in `user_text`.
    Gives the LLM the exact real format (e.g. `LAST_BILL_DATE -> '05-NOV-2026'`).
    """
    if not file_list or not user_text:
        return {}
    nonempty, _ = filter_nonempty_files(file_list[:5])
    if not nonempty:
        return {}

    lookup = _build_lookup(available_fields, config.nl_column_synonyms)
    mentioned = _find_all_fields_in_order(user_text, lookup)
    # Also ensure common billing-flag columns are inspected when user mentions them indirectly
    low = user_text.lower()
    if "bill" in low and "LAST_BILL_DATE" in available_fields and "LAST_BILL_DATE" not in mentioned:
        mentioned.append("LAST_BILL_DATE")
    if "opr" in low and "OPR_FLG" in available_fields and "OPR_FLG" not in mentioned:
        mentioned.append("OPR_FLG")
    if "cycle" in low and "BILL_CYC_CD" in available_fields and "BILL_CYC_CD" not in mentioned:
        mentioned.append("BILL_CYC_CD")

    safe_cols = [c for c in mentioned if c.upper() not in _PII_BLOCKLIST and c.upper() not in {"DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME", "LOAD_KW", "ARREAR_BUCKET"}][:max_cols]
    if not safe_cols:
        return {}

    fp = nonempty[0].replace("\\", "/")
    read_fn = f"read_parquet([{escape_sql_literal(fp)}])" if fp.lower().endswith(".parquet") else f"read_csv_auto([{escape_sql_literal(fp)}], all_varchar=true, quote='\"', escape='\"')"
    samples: Dict[str, List[str]] = {}
    for col in safe_cols:
        try:
            q_col = quote_ident(col)
            rows = con.execute(
                f"SELECT DISTINCT CAST({q_col} AS VARCHAR) FROM {read_fn} WHERE NULLIF(TRIM(CAST({q_col} AS VARCHAR)), '') IS NOT NULL LIMIT {int(max_vals)}"
            ).fetchall()
            vals = [str(r[0]).strip() for r in rows if r and r[0] is not None]
            if vals:
                samples[col] = vals
        except Exception:
            continue
    return samples


def _extract_json_block(text: str) -> Optional[Dict[str, Any]]:
    raw = str(text or "").strip()
    m = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", raw, re.DOTALL | re.IGNORECASE)
    if m:
        raw = m.group(1).strip()
    else:
        s, e = raw.find("{"), raw.rfind("}")
        if s >= 0 and e > s:
            raw = raw[s : e + 1]
    try:
        obj = json.loads(raw)
        return obj if isinstance(obj, dict) else None
    except Exception:
        return None


def _llm_system_prompt(
    available_fields: Sequence[str],
    period_label: str = "",
    column_samples: Optional[Dict[str, List[str]]] = None,
) -> str:
    cols_str = ", ".join(available_fields)
    period_pat = derive_period_pattern(period_label)
    sample_block = ""
    if column_samples:
        lines = [f"  - {c}: {vals}" for c, vals in column_samples.items()]
        sample_block = "\nAuthentic sample formats/values from the selected dataset (non-PII):\n" + "\n".join(lines) + "\n"
    period_block = f"\nActive dataset period: {period_label}" + (f" (date token: '{period_pat}')" if period_pat else "") + "\n"
    return (
        "You are an expert DuckDB SQL Analytics Agent embedded in a UPPCL utility billing dashboard. "
        "Work just like an expert analyst: inspect formats carefully, ask concise clarifying questions when ambiguous, "
        "and produce exact, clean read-only DuckDB SQL against the view `master_data`.\n"
        f"Available columns in `master_data`: {cols_str}\n"
        f"{period_block}{sample_block}"
        "Rules:\n"
        "1. NEVER invent column names or synthetic data. Use only columns listed above.\n"
        "2. All CSV columns in `master_data` are VARCHAR — wrap numeric aggregations/comparisons in TRY_CAST(\"COL\" AS DOUBLE).\n"
        "3. Trim & uppercase text code/flag comparisons safely: e.g. UPPER(TRIM(\"OPR_FLG\")) = 'Y', UPPER(TRIM(\"BILL_CYC_CD\")) IN ('MRI', 'HV').\n"
        "4. `LOAD_KW` is the pre-derived MRI-standard converted kW load; `LOAD` is raw load with `LOAD_UNIT`.\n"
        "5. For billing-flag requests based on `LAST_BILL_DATE` (format DD-MON-YYYY like '05-NOV-2026'), check the active dataset month token "
        f"(e.g. `LIKE '%{period_pat or 'NOV-2026'}'`) and use `SUM(CASE WHEN ... THEN 1 ELSE 0 END)` for conditional counts.\n"
        "6. Output strictly ONE JSON object with keys: "
        '{"reply": "<concise conversational reply & any clarifying questions>", "sql": "<valid read-only DuckDB SELECT SQL or empty string>", "ready_to_run": true|false}.\n'
        "7. Never include a trailing semicolon in `sql`, and never emit DDL/DML statements."
    )


def _gemini_model_candidates(primary_model: str, config: AppConfig = CONFIG) -> List[str]:
    """Builds deduplicated fallback order starting with `primary_model` (default: `gemini-flash-latest`)."""
    cands: List[str] = []
    for mdl in (primary_model, config.gemini_model, *config.gemini_fallback_models):
        m = str(mdl or "").strip()
        if m and m not in cands:
            cands.append(m)
    return cands or ["gemini-flash-latest"]


def _call_gemini(
    messages: Sequence[Dict[str, str]],
    system_text: str,
    api_key: str,
    model: str,
) -> Optional[Dict[str, Any]]:
    contents = []
    for m in messages[-14:]:
        role = "user" if m.get("role") == "user" else "model"
        contents.append({"role": role, "parts": [{"text": str(m.get("content", ""))}]})
    payload = {
        "system_instruction": {"parts": [{"text": system_text}]},
        "contents": contents,
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"},
    }
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent?key={api_key}"
    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    parts = data.get("candidates", [{}])[0].get("content", {}).get("parts", [])
    text = "".join(str(p.get("text", "")) for p in parts)
    return _extract_json_block(text)


def _call_gemini_with_fallback(
    messages: Sequence[Dict[str, str]],
    system_text: str,
    api_key: str,
    primary_model: str,
    config: AppConfig = CONFIG,
) -> Tuple[Optional[Dict[str, Any]], str]:
    """
    Calls Gemini starting with `primary_model` (`gemini-flash-latest` by default).
    On HTTP 404 (deprecated/missing model) or 429 (free-tier rate limit), retries
    with configured free-tier fallback aliases before raising the last error.
    """
    candidates = _gemini_model_candidates(primary_model, config=config)
    last_exc: Optional[Exception] = None
    for idx, mdl in enumerate(candidates):
        try:
            res = _call_gemini(messages, system_text, api_key, mdl)
            if res is not None:
                return res, mdl
        except urllib.error.HTTPError as exc:
            last_exc = exc
            if exc.code in (404, 429, 503) and idx + 1 < len(candidates):
                logger.warning("Gemini model '%s' returned HTTP %s; trying fallback '%s'.", mdl, exc.code, candidates[idx + 1])
                continue
            raise
        except Exception as exc:
            last_exc = exc
            raise
    if last_exc is not None:
        raise last_exc
    return None, candidates[0]


def _call_openai_compat(
    messages: Sequence[Dict[str, str]],
    system_text: str,
    api_key: str,
    base_url: str,
    model: str,
) -> Optional[Dict[str, Any]]:
    msgs = [{"role": "system", "content": system_text}]
    for m in messages[-14:]:
        role = "user" if m.get("role") == "user" else "assistant"
        msgs.append({"role": role, "content": str(m.get("content", ""))})
    payload = {"model": model, "messages": msgs, "temperature": 0.1}
    url = base_url.rstrip("/") + "/chat/completions"
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    text = data.get("choices", [{}])[0].get("message", {}).get("content", "")
    return _extract_json_block(text)


def resolve_brain_status(
    config: AppConfig = CONFIG,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> Tuple[str, bool, str]:
    """Returns `(provider_id, is_live_ready, display_badge_label)`."""
    prov = (runtime_provider or config.nl_llm_provider or "gemini").lower().strip()
    if prov == "openai":
        prov = "openai_compatible"
    if prov == "openai_compatible":
        key = runtime_api_key.strip() or config.nl_llm_api_key
        mdl = runtime_model.strip() or config.nl_llm_model
        return ("openai_compatible", bool(key), f"Live OpenAI ({mdl})" if key else "OpenAI API key missing — Offline Fallback")
    if prov == "gemini":
        key = runtime_api_key.strip() or config.gemini_api_key
        mdl = runtime_model.strip() or config.gemini_model
        return ("gemini", bool(key), f"Live Gemini ({mdl})" if key else "Gemini key missing — Offline Fallback")
    if prov == "ollama":
        mdl = runtime_model.strip() or config.ollama_model
        return ("ollama", True, f"Local Ollama ({mdl})")
    return ("offline", False, "Offline Schema-Aware Agent")


def test_llm_connection(
    provider: str,
    api_key: str = "",
    base_url: str = "",
    model: str = "",
    config: AppConfig = CONFIG,
) -> Tuple[bool, str]:
    """Quick connectivity ping for the sidebar 'Test Connection' button."""
    prov = (provider or config.nl_llm_provider or "gemini").lower().strip()
    if prov == "openai":
        prov = "openai_compatible"
    ping_msgs = [{"role": "user", "content": 'Respond with JSON: {"reply":"ok","sql":"","ready_to_run":false}'}]
    sys_txt = 'Return strictly JSON: {"reply":"ok","sql":"","ready_to_run":false}.'
    try:
        if prov == "gemini":
            key = api_key.strip() or config.gemini_api_key
            if not key:
                return False, "Enter a GEMINI_API_KEY first (or set the GEMINI_API_KEY environment variable)."
            mdl = model.strip() or config.gemini_model
            res, used_mdl = _call_gemini_with_fallback(ping_msgs, sys_txt, key, mdl, config=config)
            return (True, f"Connected to Google Gemini (`{used_mdl}`).") if res else (False, "Gemini responded with unexpected format.")
        if prov == "ollama":
            url = base_url.strip() or config.ollama_base_url
            mdl = model.strip() or config.ollama_model
            res = _call_openai_compat(ping_msgs, sys_txt, "", url, mdl)
            return (True, f"Connected to Local Ollama (`{mdl}` at `{url}`).") if res else (False, "Ollama responded with unexpected format.")
        if prov == "openai_compatible":
            key = api_key.strip() or config.nl_llm_api_key
            url = base_url.strip() or config.nl_llm_base_url
            mdl = model.strip() or config.nl_llm_model
            if not key and "localhost" not in url and "127.0.0.1" not in url:
                return False, "Enter an OPENAI_API_KEY / NL_LLM_API_KEY first."
            res = _call_openai_compat(ping_msgs, sys_txt, key, url, mdl)
            return (True, f"Connected to `{mdl}` at `{url}`.") if res else (False, "Endpoint responded with unexpected format.")
        return False, f"Unknown provider: {prov}"
    except Exception as exc:
        return False, f"Connection failed: {exc}"


def _try_llm_turn(
    state: AgentSessionState,
    available_fields: Sequence[str],
    config: AppConfig,
    period_label: str = "",
    column_samples: Optional[Dict[str, List[str]]] = None,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> Tuple[Optional[AgentTurnResult], str]:
    prov = (runtime_provider or config.nl_llm_provider or "gemini").lower().strip()
    if prov == "openai":
        prov = "openai_compatible"
    sys_txt = _llm_system_prompt(available_fields, period_label=period_label, column_samples=column_samples)

    try:
        parsed_obj = None
        used = ""
        if prov == "gemini":
            key = runtime_api_key.strip() or config.gemini_api_key
            if not key:
                return None, "No `GEMINI_API_KEY` set (open sidebar **SQL Agent Brain** to paste your key)."
            mdl = runtime_model.strip() or config.gemini_model
            parsed_obj, used_mdl = _call_gemini_with_fallback(state.messages, sys_txt, key, mdl, config=config)
            used = f"llm:gemini:{used_mdl}"
        elif prov == "ollama":
            url = runtime_base_url.strip() or config.ollama_base_url
            mdl = runtime_model.strip() or config.ollama_model
            parsed_obj = _call_openai_compat(state.messages, sys_txt, "", url, mdl)
            used = f"llm:ollama:{mdl}"
        elif prov == "openai_compatible":
            key = runtime_api_key.strip() or config.nl_llm_api_key
            url = runtime_base_url.strip() or config.nl_llm_base_url
            if not key and "localhost" not in url and "127.0.0.1" not in url:
                return None, "No `OPENAI_API_KEY` / `NL_LLM_API_KEY` set (open sidebar **SQL Agent Brain** to paste your key)."
            mdl = runtime_model.strip() or config.nl_llm_model
            parsed_obj = _call_openai_compat(state.messages, sys_txt, key, url, mdl)
            used = f"llm:openai_compatible:{mdl}"
        else:
            return None, ""

        if not parsed_obj:
            return None, "LLM did not return valid JSON; fell back to offline agent."

        reply = str(parsed_obj.get("reply") or "").strip()
        sql_cand = str(parsed_obj.get("sql") or "").strip().rstrip(";").strip()
        if sql_cand:
            ok_s, err_s = validate_custom_predicate(sql_cand)
            if not ok_s or not re.match(r"^(?:SELECT|WITH)\b", sql_cand, re.IGNORECASE):
                logger.warning("LLM returned unsafe/non-SELECT SQL (%s); ignoring SQL.", err_s)
                sql_cand = state.draft_sql
        else:
            sql_cand = state.draft_sql

        spec = parse_sql_to_pivot_spec(sql_cand, available_fields) if sql_cand else (state.spec or NLQuerySpec(raw_prompt=""))
        spec.parser_used = used
        if not reply:
            reply = "I updated the Draft DuckDB SQL below. Review it and click **Run Final SQL** when ready."
        return (
            AgentTurnResult(reply=reply, draft_sql=sql_cand, spec=spec, action="chat", provider_used=used),
            "",
        )
    except (urllib.error.URLError, TimeoutError, Exception) as exc:
        logger.warning("LLM agent call failed (%s); falling back to offline agent.", exc)
        return None, f"LLM call failed (`{exc}`); used offline fallback."


def _build_offline_billed_flag_sql(
    msg: str,
    available_fields: Sequence[str],
    period_label: str,
    config: AppConfig,
) -> Optional[AgentTurnResult]:
    """
    Offline smart template for prompts asking for a derived `BILLED_Flag` (or similar flag)
    based on `LAST_BILL_DATE` with DISCOM/group counts of total & billed consumers.
    """
    low = msg.lower()
    if "last bill date" not in low and "last_bill_date" not in low:
        return None
    if not any(k in low for k in ("billed_flag", "billed flag", "billed consumer", "unbilled")):
        return None
    if "LAST_BILL_DATE" not in {f.upper() for f in available_fields}:
        return None

    m_flag = re.search(r"\bas\s+([A-Za-z_][A-Za-z0-9_]*)", msg, re.IGNORECASE)
    flag_name = m_flag.group(1) if m_flag else "BILLED_Flag"

    period_pat = derive_period_pattern(period_label) or "NOV-2026"
    # Extract grouping field(s) strictly from the clause right before "-wise"
    m_grp = re.search(
        r"\b(?:generate|show|give|get|display|create)\s+([A-Za-z0-9_]+(?:\s*(?:,|and)\s*[A-Za-z0-9_]+)?)[-\s]+wise\b",
        msg,
        re.IGNORECASE,
    )
    if not m_grp:
        m_grp = re.search(r"([A-Za-z0-9_]+(?:\s*(?:,|and)\s*[A-Za-z0-9_]+)?)[-\s]+wise\b", msg, re.IGNORECASE)
    lookup = _build_lookup(available_fields, config.nl_column_synonyms)
    rows = _find_all_fields_in_order(m_grp.group(1), lookup) if m_grp else []
    if not rows:
        rows = ["DISCOM"] if "DISCOM" in available_fields else [available_fields[0]]

    # Parse criteria clauses after period OR `where`
    parsed_base = parse_nl_deterministic(msg, available_fields, config=config)
    where_lines: List[str] = []
    norm_filters: List[Dict[str, Any]] = []
    for f in parsed_base.filters:
        col_u = f["field"].upper()
        if col_u == "LAST_BILL_DATE":
            continue
        fop = str(f["op"]).upper()
        qf = quote_ident(f["field"])
        fval = f["value"]
        if col_u in {"OPR_FLG", "INF_BILL", "BILL_CYC_CD", "HEALTHY_CONSUMER"}:
            fval = [str(v).upper() for v in fval] if isinstance(fval, list) else str(fval).upper()
        norm_filters.append({"field": f["field"], "op": fop, "value": fval})
        if fop in {"IN", "NOT IN"}:
            vals = fval if isinstance(fval, list) else [fval]
            lits = ", ".join(escape_sql_literal(v) for v in vals)
            where_lines.append(f"UPPER(TRIM({qf})) {fop} ({lits})")
        elif fop in {"=", "!="}:
            where_lines.append(f"UPPER(TRIM({qf})) {fop} {escape_sql_literal(fval)}")
        elif fop in {">=", "<=", ">", "<"}:
            where_lines.append(f"TRY_CAST({qf} AS DOUBLE) {fop} {float(fval):g}")
        elif fop == "LIKE":
            where_lines.append(f"{qf} ILIKE {escape_sql_literal('%' + str(fval) + '%')}")

    grp_sel = ",\n    ".join(quote_ident(r) for r in rows)
    grp_by = ", ".join(quote_ident(r) for r in rows)
    where_sql = ("\nWHERE " + "\n  AND ".join(where_lines)) if where_lines else ""
    cond_billed = f"UPPER(TRIM(COALESCE(\"LAST_BILL_DATE\", ''))) LIKE '%{period_pat}'"

    if "flag" in low and re.search(r"\bcolumn\s+(?:inserted\s+)?as\b", low) and "billed consumer" not in low:
        sql = (
            f"SELECT\n"
            f"    {grp_sel},\n"
            f"    CASE WHEN {cond_billed} THEN 'BILLED' ELSE 'UNBILLED' END AS {quote_ident(flag_name)},\n"
            f'    COUNT(*) AS "Total_Consumers"\n'
            f"FROM master_data{where_sql}\n"
            f"GROUP BY {grp_by}, {quote_ident(flag_name)}\n"
            f"ORDER BY 1, 2"
        )
    else:
        sql = (
            f"SELECT\n"
            f"    {grp_sel},\n"
            f'    COUNT(*) AS "Total_Consumers",\n'
            f"    SUM(CASE WHEN {cond_billed} THEN 1 ELSE 0 END) AS \"Billed_Consumers\",\n"
            f"    SUM(CASE WHEN NOT ({cond_billed}) THEN 1 ELSE 0 END) AS \"Unbilled_Consumers\"\n"
            f"FROM master_data{where_sql}\n"
            f"GROUP BY {grp_by}\n"
            f"ORDER BY 1"
        )

    spec = parse_sql_to_pivot_spec(sql, available_fields)
    spec.row_fields = rows
    spec.filters = norm_filters
    spec.parser_used = "offline-agent-smart"
    clarifs = [
        f"I assumed **BILLED** means `LAST_BILL_DATE` in **`{period_pat}`** (matching your dataset period). Confirm or tell me if you want a different month or simply non-blank `LAST_BILL_DATE`."
    ]
    reply = (
        f"I built a DuckDB SQL summary with **`{flag_name}`** logic based on `LAST_BILL_DATE` (`{period_pat}`):\n\n"
        f"- **Grouping:** {', '.join(f'`{r}`' for r in rows)}\n"
        f"- **Metrics:** `Total_Consumers`, `Billed_Consumers`, `Unbilled_Consumers`\n"
        f"- **Filters:** " + ("; ".join(f"`{f['field']} {f['op']} {f['value']}`" for f in spec.filters) if spec.filters else "None") + "\n\n"
        f"**Quick check:**\n- {clarifs[0]}\n\n"
        "Review the **Draft DuckDB SQL** below and click **Run Final SQL** when ready."
    )
    return AgentTurnResult(reply=reply, draft_sql=sql, spec=spec, provider_used="offline-agent-smart", clarifications=clarifs)


def _analyze_clarifications(
    spec: NLQuerySpec,
    raw_user_text: str,
    available_fields: Sequence[str],
    pending_out: List[Dict[str, Any]],
) -> List[str]:
    questions: List[str] = []
    pending_out.clear()
    if "LOAD_KW" in available_fields and re.search(r"\bload\b", raw_user_text, re.IGNORECASE) and not re.search(r"\bload[_\s]?kw\b", raw_user_text, re.IGNORECASE):
        if any(f["field"].upper() == "LOAD" for f in spec.filters):
            questions.append(
                "You mentioned **`load`** — I used raw **`LOAD`**, or would you prefer MRI-standard converted **`LOAD_KW`**? Say **`use LOAD_KW`** to switch."
            )
            pending_out.append({"type": "switch_load_kw"})
    for f in spec.filters:
        fu = f["field"].upper()
        if fu in _FLAG_UPPER_COLS and isinstance(f.get("value"), str) and f["value"].islower() and f["value"] in {"y", "n"}:
            up_val = f["value"].upper()
            questions.append(
                f"Portal values for **`{fu}`** are typically uppercase **`'{up_val}'`**. Say **`uppercase flags`** to update."
            )
            pending_out.append({"type": "upper_flag", "field": fu, "value": up_val})
    for w in spec.warnings:
        questions.append(w)
    return questions


def _format_summary_bullets(spec: NLQuerySpec) -> str:
    rows = ", ".join(f"`{r}`" for r in spec.row_fields) or "`(none)`"
    cols = f"`{spec.col_field}`" if spec.col_field else "None"
    vals = ", ".join(f"`{v['label']}`" for v in spec.value_fields) or "`(none)`"
    flts = "; ".join(f"`{f['field']} {f['op']} {f['value']}`" for f in spec.filters) if spec.filters else "None"
    lim = f" | **Limit:** Top {spec.limit}" if spec.limit else ""
    return f"**Rows:** {rows} | **Columns:** {cols} | **Values:** {vals} | **Filters:** {flts}{lim}"


def _build_offline_range_bucket_sql(
    user_text: str,
    base_spec: Optional[NLQuerySpec],
    available_fields: Sequence[str],
    config: AppConfig,
) -> Optional[AgentTurnResult]:
    """
    Generalized offline parser for user-defined numeric range bucket requests such as:
      "instead of load use load_kw and make a field with load_range having
       0 to 4KW, 5 to 9KW, 10 to 50KW, 51 to 74KW and 75KW&above"

    Builds a safe DuckDB `CASE WHEN ... END AS "<ALIAS>"` SQL query preserving the
    user's exact bucket labels and mapping NULL / out-of-range values to `'-'` (Rule #4).
    """
    m_field = re.search(
        r"\b(?:make|create|add|insert|define|build)\s+(?:a\s+|an\s+|new\s+)?(?:derived\s+|custom\s+)?(?:field|column|col)\s+(?:named|called|as|with)?\s*([A-Za-z][A-Za-z0-9_]*)\s+(?:having|with|as|ranges?|buckets?|slabs?|of)\s+(.+)$",
        user_text.strip(),
        re.IGNORECASE,
    )
    if not m_field:
        return None

    alias_raw = m_field.group(1).strip().upper()
    buckets_raw = m_field.group(2).strip().rstrip(".")

    # Split bucket items by comma, semicolon, or conjunction "and" (preserving "75KW&above" / "75 and above")
    norm_split = re.sub(r"\s+\band\b\s+(?=\d)", ", ", buckets_raw, flags=re.IGNORECASE)
    chunks = [c.strip(" ,;") for c in re.split(r"[,;]+", norm_split) if c.strip(" ,;")]

    parsed_buckets: List[Tuple[str, Optional[float], Optional[float], str]] = []
    # Each tuple: (kind: 'range'|'above'|'below', low, high, exact_label)
    range_re = re.compile(
        r"^\s*(-?\d+(?:\.\d+)?)\s*(?:kw|kva|bhp|rs|inr|units?|kwh|kvah)?\s*(?:to|-|–|—)\s*(-?\d+(?:\.\d+)?)\s*(?:kw|kva|bhp|rs|inr|units?|kwh|kvah)?\s*$",
        re.IGNORECASE,
    )
    above_re = re.compile(
        r"^\s*(?:>=|>|above|over|more\s+than)?\s*(-?\d+(?:\.\d+)?)\s*(?:kw|kva|bhp|rs|inr|units?|kwh|kvah)?\s*(?:\+|&\s*above|and\s*above|&\s*more|and\s*more|or\s*above|or\s*more|above|upwards?|onwards?)\s*$",
        re.IGNORECASE,
    )
    above_prefix_re = re.compile(
        r"^\s*(?:>=|>|above|over|more\s+than)\s*(-?\d+(?:\.\d+)?)\s*(?:kw|kva|bhp|rs|inr|units?|kwh|kvah)?\s*$",
        re.IGNORECASE,
    )
    below_re = re.compile(
        r"^\s*(?:<=|<|below|under|up\s*to|less\s+than)\s*(-?\d+(?:\.\d+)?)\s*(?:kw|kva|bhp|rs|inr|units?|kwh|kvah)?\s*$",
        re.IGNORECASE,
    )

    for ch in chunks:
        mr = range_re.match(ch)
        if mr:
            lo, hi = float(mr.group(1)), float(mr.group(2))
            if lo > hi:
                lo, hi = hi, lo
            parsed_buckets.append(("range", lo, hi, ch))
            continue
        ma = above_re.match(ch) or above_prefix_re.match(ch)
        if ma:
            parsed_buckets.append(("above", float(ma.group(1)), None, ch))
            continue
        mb = below_re.match(ch)
        if mb:
            parsed_buckets.append(("below", None, float(mb.group(1)), ch))
            continue

    if len(parsed_buckets) < 2:
        return None

    # Determine source numeric column (honors explicit "use load_kw" / prefix match / base filter)
    low_all = user_text.lower()
    upper_avail = {c.upper(): c for c in available_fields}
    src_col = ""
    if re.search(r"\b(?:use\s+load[_\s]?kw|switch\s+to\s+load[_\s]?kw|converted\s+load|load[_\s]kw)\b", low_all) and "LOAD_KW" in upper_avail:
        src_col = upper_avail["LOAD_KW"]
    else:
        base_stem = re.sub(r"_(RANGE|BUCKET|BAND|SLAB|GROUP|CATEGORY|CLASS)$", "", alias_raw)
        if base_stem == "LOAD" and "LOAD_KW" in upper_avail and ("load_kw" in low_all or (base_spec and any(f["field"].upper() == "LOAD_KW" for f in base_spec.filters))):
            src_col = upper_avail["LOAD_KW"]
        elif base_stem in upper_avail:
            src_col = upper_avail[base_stem]
        else:
            lookup = _build_lookup(available_fields, config.nl_column_synonyms)
            hits = _find_all_fields_in_order(user_text, lookup)
            num_hits = [h for h in hits if h.upper() in NUMERIC_COLUMNS or h.upper() in {"LOAD", "LOAD_KW"}]
            src_col = num_hits[-1] if num_hits else ("LOAD_KW" if "LOAD_KW" in upper_avail else "LOAD")

    col_expr = f"TRY_CAST({quote_ident(src_col)} AS DOUBLE)"
    when_lines: List[str] = [f"        WHEN {col_expr} IS NULL THEN {escape_sql_literal(config.missing_value_label)}"]
    # Guard negative values if lowest explicit bound starts at 0
    lows = [b[1] for b in parsed_buckets if b[1] is not None]
    if lows and min(lows) >= 0:
        when_lines.append(f"        WHEN {col_expr} < 0 THEN {escape_sql_literal(config.missing_value_label)}")

    for idx, (kind, lo, hi, lbl) in enumerate(parsed_buckets):
        lbl_sql = escape_sql_literal(lbl)
        if kind == "below" and hi is not None:
            when_lines.append(f"        WHEN {col_expr} <= {hi:g} THEN {lbl_sql}")
        elif kind == "above" and lo is not None:
            when_lines.append(f"        WHEN {col_expr} >= {lo:g} THEN {lbl_sql}")
        elif kind == "range" and lo is not None and hi is not None:
            # Close integer-adjacent decimal gaps cleanly (e.g. 0..4 followed by 5..9 -> `< 5`)
            next_lo = parsed_buckets[idx + 1][1] if (idx + 1 < len(parsed_buckets)) else None
            if next_lo is not None and next_lo > hi and (next_lo - hi) <= 1.0:
                when_lines.append(f"        WHEN {col_expr} >= {lo:g} AND {col_expr} < {next_lo:g} THEN {lbl_sql}")
            else:
                when_lines.append(f"        WHEN {col_expr} >= {lo:g} AND {col_expr} <= {hi:g} THEN {lbl_sql}")
    when_lines.append(f"        ELSE {escape_sql_literal(config.missing_value_label)}")

    case_expr = "CASE\n" + "\n".join(when_lines) + f"\n    END AS {quote_ident(alias_raw)}"

    spec = copy.deepcopy(base_spec) if base_spec is not None else parse_nl_deterministic(user_text, available_fields, config=config)
    switch_notes: List[str] = []
    if re.search(r"\b(?:use\s+load[_\s]?kw|switch\s+to\s+load[_\s]?kw|converted\s+load)\b", low_all):
        switched = False
        for f in spec.filters:
            if f["field"].upper() == "LOAD":
                f["field"] = "LOAD_KW"
                switched = True
        if switched:
            switch_notes.append("Switched `LOAD` → **`LOAD_KW`**.")

    # Drop a conflicting lower-bound filter on the same column if user requested a bucket starting below it (e.g. 0 to 4KW vs >= 5)
    dropped_filters: List[str] = []
    if lows:
        min_bucket_lo = min(lows)
        kept_filters: List[Dict[str, Any]] = []
        for f in spec.filters:
            if (
                f["field"].upper() == src_col.upper()
                and str(f.get("op", "")).upper() in {">=", ">"}
                and isinstance(f.get("value"), (int, float))
                and float(f["value"]) > min_bucket_lo
            ):
                dropped_filters.append(f"`{f['field']} {f['op']} {float(f['value']):g}`")
                continue
            kept_filters.append(f)
        spec.filters = kept_filters

    # Build SELECT, WHERE, GROUP BY
    row_dims = list(spec.row_fields) if spec.row_fields else ([upper_avail["DISCOM"]] if "DISCOM" in upper_avail else [])
    if spec.col_field and spec.col_field not in row_dims:
        row_dims.append(spec.col_field)
    if not spec.value_fields:
        fb = upper_avail.get("ACCT_ID") or available_fields[0]
        spec.value_fields = [{"field": fb, "agg": "COUNT (Records)", "label": make_value_label(fb, "COUNT (Records)")}]

    sel_parts = [quote_ident(d) for d in row_dims] + [case_expr]
    for v in spec.value_fields:
        fn, ag = v["field"], v["agg"].upper()
        al = quote_ident(v.get("alias") or re.sub(r"[^A-Za-z0-9_]+", "_", v["label"]).strip("_"))
        if "DISTINCT" in ag:
            sel_parts.append(f"COUNT(DISTINCT NULLIF(TRIM(CAST({quote_ident(fn)} AS VARCHAR)), '')) AS {al}")
        elif "COUNT" in ag:
            sel_parts.append(f"COUNT(*) AS {al}")
        elif "AVG" in ag or "MEAN" in ag:
            sel_parts.append(f"AVG(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")
        elif "MIN" in ag:
            sel_parts.append(f"MIN(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")
        elif "MAX" in ag:
            sel_parts.append(f"MAX(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")
        else:
            sel_parts.append(f"SUM(TRY_CAST({quote_ident(fn)} AS DOUBLE)) AS {al}")

    where_lines: List[str] = []
    for f in spec.filters:
        qf, fop, fval = quote_ident(f["field"]), str(f["op"]).upper(), f["value"]
        if fop in {">=", "<=", ">", "<"}:
            where_lines.append(f"TRY_CAST({qf} AS DOUBLE) {fop} {float(fval):g}")
        elif fop == "LIKE":
            where_lines.append(f"{qf} ILIKE {escape_sql_literal('%' + str(fval) + '%')}")
        elif fop in {"IN", "NOT IN"}:
            items = ", ".join(escape_sql_literal(x) for x in (fval if isinstance(fval, list) else [fval]))
            where_lines.append(f"{qf} {fop} ({items})")
        elif fop in {"IS NULL", "IS NOT NULL"}:
            where_lines.append(f"NULLIF(TRIM(CAST({qf} AS VARCHAR)), '') {fop}")
        else:
            where_lines.append(f"{qf} {fop} {escape_sql_literal(fval)}")

    group_cols = [quote_ident(d) for d in row_dims] + [quote_ident(alias_raw)]
    sql = (
        "SELECT\n    "
        + ",\n    ".join(sel_parts)
        + "\nFROM master_data"
        + (("\nWHERE " + "\n  AND ".join(where_lines)) if where_lines else "")
        + f"\nGROUP BY {', '.join(group_cols)}\nORDER BY {', '.join(str(i + 1) for i in range(len(group_cols)))}"
    )

    msg_parts = switch_notes + [
        f"Created derived range field **`{alias_raw}`** from **`{src_col}`** with {len(parsed_buckets)} bucket(s): "
        + ", ".join(f"`{b[3]}`" for b in parsed_buckets)
        + " (NULL / negative values → `'-'`)."
    ]
    if dropped_filters:
        msg_parts.append(
            f"Removed conflicting filter {', '.join(dropped_filters)} so lower buckets (like `{parsed_buckets[0][3]}`) are not excluded. "
            f"Reply if you want it re-applied."
        )
    msg_parts.append("Review the **Draft SQL** below and click **Run Final SQL** when ready.")
    spec.parser_used = "offline-range-bucket"
    return AgentTurnResult(
        reply="\n\n".join(msg_parts),
        draft_sql=sql,
        spec=spec,
        action="chat",
        provider_used="offline-agent",
    )


def _apply_offline_refinement(
    user_text: str,
    spec: NLQuerySpec,
    pending: List[Dict[str, Any]],
    available_fields: Sequence[str],
    config: AppConfig,
) -> Tuple[bool, str, List[str]]:
    low = user_text.strip().lower()
    lookup = _build_lookup(available_fields, config.nl_column_synonyms)
    notes: List[str] = []
    warnings: List[str] = []
    changed = False

    if re.search(r"\b(?:use\s+load[_\s]?kw|switch\s+to\s+load[_\s]?kw|converted\s+load)\b", low):
        switched_load = False
        for f in spec.filters:
            if f["field"].upper() == "LOAD":
                f["field"] = "LOAD_KW"
                switched_load = True
                changed = True
        if switched_load:
            notes.append("Switched filter from raw `LOAD` to MRI-standard **`LOAD_KW`**.")
            # Return immediately only if there are no additional refinement clauses in the same message
            if not re.search(r"\b(?:make|create|add|split|group|filter|where|top|limit|also|show|include)\b", low):
                return True, " ".join(notes), []

    if re.search(r"\b(?:uppercase\s+flags?|use\s+uppercase|fix\s+case)\b", low):
        for f in spec.filters:
            if f["field"].upper() in _FLAG_UPPER_COLS and isinstance(f.get("value"), str):
                f["value"] = f["value"].upper()
                changed = True
        if changed:
            return True, "Updated flag filter values to **uppercase** (`Y`/`N`).", []

    if low in {"yes", "y", "ok", "okay", "fix", "apply", "sure"} and pending:
        applied_msgs = []
        for item in pending:
            if item["type"] == "switch_load_kw":
                for f in spec.filters:
                    if f["field"].upper() == "LOAD":
                        f["field"] = "LOAD_KW"
                applied_msgs.append("switched `LOAD` → `LOAD_KW`")
            elif item["type"] == "upper_flag":
                for f in spec.filters:
                    if f["field"].upper() == item["field"]:
                        f["value"] = item["value"]
                applied_msgs.append(f"uppercased `{item['field']}` → `'{item['value']}'`")
        if applied_msgs:
            pending.clear()
            return True, "Applied suggestion(s): " + ", ".join(applied_msgs) + ".", []

    if re.search(r"\b(?:clear|remove|drop)\s+all\s+filters?\b", low):
        spec.filters = []
        return True, "Cleared all filters.", []
    if re.search(r"\b(?:remove|clear|drop)\s+(?:top|limit)\b", low):
        spec.limit = None
        return True, "Removed row limit.", []
    if re.search(r"\b(?:remove|clear|drop)\s+(?:column|cross[-\s]?tab)\b", low):
        spec.col_field = None
        return True, "Removed column cross-tab.", []

    m_rm = re.match(r"^(?:remove|drop|delete|without)\s+(?:filter\s+(?:on\s+)?)?(.+)$", user_text.strip(), re.IGNORECASE)
    if m_rm:
        target = _match_field(m_rm.group(1), lookup)
        if target:
            before_f, before_v = len(spec.filters), len(spec.value_fields)
            spec.filters = [f for f in spec.filters if f["field"].upper() != target.upper()]
            spec.value_fields = [v for v in spec.value_fields if v["field"].upper() != target.upper()]
            if not spec.value_fields:
                fb = "ACCT_ID" if "ACCT_ID" in available_fields else available_fields[0]
                spec.value_fields = [{"field": fb, "agg": "COUNT (Records)", "label": make_value_label(fb, "COUNT (Records)")}]
            if len(spec.filters) != before_f or len(spec.value_fields) != before_v:
                return True, f"Removed `{target}` from the query.", []

    m_top = re.match(r"^(?:show\s+|give\s+)?(?:top|first|limit)\s+(\d+)(?:\s+rows?)?$", user_text.strip(), re.IGNORECASE)
    if m_top:
        spec.limit = max(1, int(m_top.group(1)))
        return True, f"Set result limit to **Top {spec.limit}** rows.", []

    m_grp = re.match(r"^(?:group\s+by|instead\s+(?:group\s+)?by|change\s+rows?\s+to|rows?\s*[:=]?)\s+(.+)$", user_text.strip(), re.IGNORECASE)
    if m_grp:
        new_rows = _find_all_fields_in_order(m_grp.group(1), lookup)
        if new_rows:
            spec.row_fields = new_rows
            if spec.col_field in spec.row_fields:
                spec.col_field = None
            return True, f"Updated row grouping to {', '.join(f'`{r}`' for r in new_rows)}.", []

    m_col = re.match(r"^(?:also\s+)?(?:split\s+(?:columns?\s+)?by|cross[-\s]?tab\s+by|columns?\s*[:=]?|across|vs\.?)\s+(.+)$", user_text.strip(), re.IGNORECASE)
    if m_col:
        c_hit = _match_field(m_col.group(1), lookup)
        if c_hit:
            if c_hit in spec.row_fields and len(spec.row_fields) > 1:
                spec.row_fields = [r for r in spec.row_fields if r != c_hit]
            spec.col_field = c_hit
            return True, f"Added column cross-tab on **`{c_hit}`**.", []

    m_add_m = re.match(r"^(?:also\s+)?(?:add|include|show|plus)\s+(?:metric\s+|value\s+)?(.+)$", user_text.strip(), re.IGNORECASE)
    if m_add_m and not re.search(r"\b(?:filter|where|only|>=|<=|!=|=|>|<|\bis\b|\bin\b|contains)\b", m_add_m.group(1), re.IGNORECASE):
        added: List[str] = []
        agg_re = re.compile(r"\b(distinct\s+count|unique\s+count|count\s+distinct|distinct|unique|count|total|sum|average|avg|mean|min|max)\b(?:\s+of)?\s*(.*)$", re.IGNORECASE)
        for chunk in re.split(r"\s*(?:,|\band\b|&|\+)\s*", m_add_m.group(1).strip(), flags=re.IGNORECASE):
            part = chunk.strip(" ,.;:")
            if not part:
                continue
            m_a = agg_re.search(part)
            if m_a:
                agg_fn = _parse_agg_token(m_a.group(1))
                f_col = _match_field(m_a.group(2).strip(), lookup)
                if not f_col and "COUNT" in agg_fn:
                    f_col = "ACCT_ID" if "ACCT_ID" in available_fields else available_fields[0]
            else:
                f_col = _match_field(part, lookup)
                agg_fn = ("SUM" if f_col in NUMERIC_COLUMNS else "COUNT (Records)") if f_col else ""
            if f_col and agg_fn:
                if agg_fn in {"SUM", "AVERAGE (Mean)"} and f_col not in NUMERIC_COLUMNS:
                    agg_fn = "COUNT (Records)"
                lbl = make_value_label(f_col, agg_fn)
                if not any(v["field"] == f_col and v["agg"] == agg_fn for v in spec.value_fields):
                    spec.value_fields.append({"field": f_col, "agg": agg_fn, "label": lbl})
                    added.append(lbl)
        if added:
            return True, "Added metric(s): " + ", ".join(f"**`{a}`**" for a in added) + ".", []

    m_flt = re.match(r"^(?:only|filter(?:\s+by)?|add\s+filter|where|and|with)\s+(.+)$", user_text.strip(), re.IGNORECASE)
    if m_flt:
        new_flts = _parse_criteria_clause(m_flt.group(1), lookup, available_fields, notes, warnings)
        if new_flts:
            for nf in new_flts:
                spec.filters = [f for f in spec.filters if not (f["field"].upper() == nf["field"].upper() and f["op"] == nf["op"])]
                spec.filters.append(nf)
            return True, "Updated filter(s).", warnings

    if re.search(r"(>=|<=|!=|<>|=|>|<|\bcontains\b|\blike\b|\bis\b|\bin\b|\bmust\s+be\b|\bshould\s+be\b)", user_text, re.IGNORECASE):
        if not re.search(r"\bwise\b|\bgroup\s+by\b|\bcount\b|\bsum\b", user_text, re.IGNORECASE):
            new_flts = _parse_criteria_clause(user_text, lookup, available_fields, notes, warnings)
            if new_flts:
                for nf in new_flts:
                    spec.filters = [f for f in spec.filters if not (f["field"].upper() == nf["field"].upper() and f["op"] == nf["op"])]
                    spec.filters.append(nf)
                return True, "Added filter condition(s).", warnings
    return False, "", []


def run_agent_turn(
    state: AgentSessionState,
    user_message: str,
    available_fields: Sequence[str],
    config: AppConfig = CONFIG,
    period_label: str = "",
    column_samples: Optional[Dict[str, List[str]]] = None,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> AgentTurnResult:
    """Processes one user message using the selected LLM brain (Gemini default) or smart offline fallback."""
    msg = str(user_message or "").strip()
    if not msg:
        return AgentTurnResult(
            reply="Please describe what summary you want.",
            draft_sql=state.draft_sql,
            spec=state.spec or NLQuerySpec(raw_prompt=""),
            provider_used=state.last_provider,
        )

    state.messages.append({"role": "user", "content": msg})
    low = msg.lower()

    if low in {"reset", "start over", "new chat", "clear"}:
        state.messages = []
        state.spec = None
        state.draft_sql = ""
        state.pending_suggestions = []
        return AgentTurnResult(
            reply="Started a fresh query session. What would you like to analyze?",
            draft_sql="",
            spec=NLQuerySpec(raw_prompt=""),
            action="reset",
            provider_used="offline-agent",
        )

    if low in {"run", "execute", "go", "submit", "run sql", "run it", "proceed"}:
        if state.draft_sql:
            reply = "Executing your final DuckDB SQL query now..."
            state.messages.append({"role": "assistant", "content": reply})
            return AgentTurnResult(
                reply=reply,
                draft_sql=state.draft_sql,
                spec=state.spec or parse_sql_to_pivot_spec(state.draft_sql, available_fields),
                action="run",
                provider_used=state.last_provider,
            )
        reply = "I don't have a draft SQL query yet. Tell me what you want to summarize first."
        state.messages.append({"role": "assistant", "content": reply})
        return AgentTurnResult(reply=reply, draft_sql="", spec=NLQuerySpec(raw_prompt=""), provider_used="offline-agent")

    # 1. Try selected live LLM brain (default: Gemini)
    llm_res, fallback_note = _try_llm_turn(
        state=state,
        available_fields=available_fields,
        config=config,
        period_label=period_label,
        column_samples=column_samples,
        runtime_provider=runtime_provider,
        runtime_api_key=runtime_api_key,
        runtime_base_url=runtime_base_url,
        runtime_model=runtime_model,
    )
    if llm_res is not None:
        state.spec = llm_res.spec
        state.draft_sql = llm_res.draft_sql
        state.last_provider = llm_res.provider_used
        state.messages.append({"role": "assistant", "content": llm_res.reply})
        return llm_res

    # 2. Smart offline derived BILLED_Flag handler
    smart_billed = _build_offline_billed_flag_sql(msg, available_fields, period_label, config)
    if smart_billed is not None:
        if fallback_note:
            smart_billed.reply = f"*(Offline mode — {fallback_note})*\n\n" + smart_billed.reply
        state.spec = smart_billed.spec
        state.draft_sql = smart_billed.draft_sql
        state.last_provider = smart_billed.provider_used
        state.messages.append({"role": "assistant", "content": smart_billed.reply})
        return smart_billed

    # 2b. Smart offline custom numeric range-bucket handler (e.g. LOAD_RANGE)
    smart_range = _build_offline_range_bucket_sql(msg, state.spec, available_fields, config)
    if smart_range is not None:
        if fallback_note:
            smart_range.reply = f"*(Offline mode — {fallback_note})*\n\n" + smart_range.reply
        state.spec = smart_range.spec
        state.draft_sql = smart_range.draft_sql
        state.last_provider = smart_range.provider_used
        state.messages.append({"role": "assistant", "content": smart_range.reply})
        return smart_range

    # 3. Offline conversational refinement
    if state.spec is not None and state.spec.row_fields:
        candidate_spec = copy.deepcopy(state.spec)
        handled, prefix, ref_warns = _apply_offline_refinement(
            msg, candidate_spec, state.pending_suggestions, available_fields, config
        )
        if handled:
            candidate_spec.warnings = ref_warns
            new_sql = format_editable_sql(candidate_spec, table_name="master_data")
            clarifs = _analyze_clarifications(candidate_spec, msg, available_fields, state.pending_suggestions)
            state.spec = candidate_spec
            state.draft_sql = new_sql
            state.last_provider = "offline-agent"
            parts = ([f"*(Offline mode — {fallback_note})*"] if fallback_note else []) + [prefix, _format_summary_bullets(candidate_spec)]
            if clarifs:
                parts.append("**Please confirm:**\n" + "\n".join(f"- {q}" for q in clarifs))
            else:
                parts.append("Review the **Draft SQL** below — reply with any changes, or click **Run Final SQL**.")
            reply = "\n\n".join(parts)
            state.messages.append({"role": "assistant", "content": reply})
            return AgentTurnResult(reply=reply, draft_sql=new_sql, spec=candidate_spec, provider_used="offline-agent", clarifications=clarifs)

    # 4. Fresh deterministic parse
    new_spec = parse_nl_deterministic(msg, available_fields, config=config)
    new_sql = format_editable_sql(new_spec, table_name="master_data")
    clarifs = _analyze_clarifications(new_spec, msg, available_fields, state.pending_suggestions)
    state.spec = new_spec
    state.draft_sql = new_sql
    state.last_provider = "offline-agent"
    parts = ([f"*(Offline mode — {fallback_note})*"] if fallback_note else []) + [
        "I prepared a draft DuckDB SQL query based on your request:",
        _format_summary_bullets(new_spec),
    ]
    if clarifs:
        parts.append("**Quick check before running:**\n" + "\n".join(f"- {q}" for q in clarifs))
    parts.append("Keep chatting to refine it, edit the SQL directly, or click **Run Final SQL**.")
    reply = "\n\n".join(parts)
    state.messages.append({"role": "assistant", "content": reply})
    return AgentTurnResult(reply=reply, draft_sql=new_sql, spec=new_spec, provider_used="offline-agent", clarifications=clarifs)


def repair_sql_after_error(
    state: AgentSessionState,
    failed_sql: str,
    duckdb_error: str,
    available_fields: Sequence[str],
    config: AppConfig = CONFIG,
    period_label: str = "",
    column_samples: Optional[Dict[str, List[str]]] = None,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> AgentTurnResult:
    """Feeds a DuckDB execution error back to the selected Agent brain for automatic SQL diagnosis & repair."""
    diag_prompt = (
        "The DuckDB SQL query failed when executed. Please diagnose the error and return a fixed read-only SELECT query.\n"
        f"Failed SQL:\n{failed_sql}\n\n"
        f"DuckDB Error:\n{duckdb_error}"
    )
    return run_agent_turn(
        state=state,
        user_message=diag_prompt,
        available_fields=available_fields,
        config=config,
        period_label=period_label,
        column_samples=column_samples,
        runtime_provider=runtime_provider,
        runtime_api_key=runtime_api_key,
        runtime_base_url=runtime_base_url,
        runtime_model=runtime_model,
    )


# ----------------- SINGLE-AGENT WORKFLOW INTENT & SUMMARY HELPERS -----------------
_MONTH_NAMES_ORDERED = (
    ("january", "01", "January"), ("february", "02", "February"), ("march", "03", "March"),
    ("april", "04", "April"), ("may", "05", "May"), ("june", "06", "June"),
    ("july", "07", "July"), ("august", "08", "August"), ("september", "09", "September"),
    ("october", "10", "October"), ("november", "11", "November"), ("december", "12", "December"),
    ("jan", "01", "January"), ("feb", "02", "February"), ("mar", "03", "March"),
    ("apr", "04", "April"), ("jun", "06", "June"), ("jul", "07", "July"),
    ("aug", "08", "August"), ("sep", "09", "September"), ("sept", "09", "September"),
    ("oct", "10", "October"), ("nov", "11", "November"), ("dec", "12", "December"),
)
_KNOWN_DISCOM_CANON = {
    "DVVNL": "DVVNL", "KESCO": "KESCO", "MVVNL": "MVVNL",
    "PUVVNL": "PuVVNL", "PUVNL": "PuVVNL", "PVVNL": "PVVNL",
}


def _call_active_brain_json(
    system_text: str,
    user_text: str,
    config: AppConfig = CONFIG,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> Tuple[Optional[Dict[str, Any]], str]:
    """Single guarded entry point invoking Gemini (default), OpenAI, or Ollama with zero PII."""
    prov = (runtime_provider or config.nl_llm_provider or "gemini").lower().strip()
    if prov == "openai":
        prov = "openai_compatible"
    msgs = [{"role": "user", "content": user_text}]
    try:
        if prov == "openai_compatible":
            key = runtime_api_key.strip() or config.nl_llm_api_key
            url = runtime_base_url.strip() or config.nl_llm_base_url
            if not key and "localhost" not in url and "127.0.0.1" not in url:
                return None, "offline"
            mdl = runtime_model.strip() or config.nl_llm_model
            return _call_openai_compat(msgs, system_text, key, url, mdl), f"llm:openai_compatible:{mdl}"
        if prov == "gemini":
            key = runtime_api_key.strip() or config.gemini_api_key
            if not key:
                return None, "offline"
            mdl = runtime_model.strip() or config.gemini_model
            parsed_obj, used_mdl = _call_gemini_with_fallback(msgs, system_text, key, mdl, config=config)
            return parsed_obj, f"llm:gemini:{used_mdl}"
        if prov == "ollama":
            url = runtime_base_url.strip() or config.ollama_base_url
            mdl = runtime_model.strip() or config.ollama_model
            return _call_openai_compat(msgs, system_text, "", url, mdl), f"llm:ollama:{mdl}"
    except Exception as exc:
        logger.warning("Single AI Agent call failed (%s); using deterministic fallback.", exc)
    return None, "offline"


def _extract_periods_deterministic(text: str) -> List[Tuple[str, str, str]]:
    """Extracts ordered `(label, mmyyyy, token)` tuples like `('November 2026', '112026', 'NOV-2026')`."""
    low = str(text or "").lower()
    # Build regex matching "october and november 2026" or "november 2026"
    month_pat = "|".join(sorted({m[0] for m in _MONTH_NAMES_ORDERED}, key=len, reverse=True))
    lookup = {m[0]: (m[1], m[2]) for m in _MONTH_NAMES_ORDERED}
    found: List[Tuple[str, str, str]] = []

    pair_re = re.compile(rf"\b({month_pat})\s+(?:and|vs|versus|to|with)\s+({month_pat})\s+(\d{{4}})\b")
    mp = pair_re.search(low)
    if mp:
        for grp_idx in (1, 2):
            mm, full_name = lookup[mp.group(grp_idx)]
            yr = mp.group(3)
            found.append((f"{full_name} {yr}", f"{mm}{yr}", f"{full_name[:3].upper()}-{yr}"))
        return found

    single_re = re.compile(rf"\b({month_pat})\s+(\d{{4}})\b")
    for m in single_re.finditer(low):
        mm, full_name = lookup[m.group(1)]
        yr = m.group(2)
        tup = (f"{full_name} {yr}", f"{mm}{yr}", f"{full_name[:3].upper()}-{yr}")
        if tup not in found:
            found.append(tup)
    if not found:
        for m2 in re.finditer(r"\b(0[1-9]|1[0-2])(\d{4})\b", low):
            mm, yr = m2.group(1), m2.group(2)
            full_name = [x[2] for x in _MONTH_NAMES_ORDERED if x[1] == mm][0]
            tup = (f"{full_name} {yr}", f"{mm}{yr}", f"{full_name[:3].upper()}-{yr}")
            if tup not in found:
                found.append(tup)
    return found


def extract_task_intent(
    user_prompt: str,
    config: AppConfig = CONFIG,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> Any:
    """
    Single AI Agent entry point extracting structured `ParsedTaskIntent`.
    Always falls back cleanly to deterministic parsing when offline or key missing.
    """
    from models.task_models import ParsedTaskIntent, TaskIntent

    raw = str(user_prompt or "").strip()
    low = raw.lower()

    # Deterministic baseline (always computed first so period tokens are guaranteed valid)
    periods = _extract_periods_deterministic(raw)
    discoms = [
        canon for tok, canon in _KNOWN_DISCOM_CANON.items()
        if re.search(rf"\b{tok.lower()}\b", low)
    ]
    discoms = list(dict.fromkeys(discoms))

    intent_val = TaskIntent.FULL_REPORT
    if any(k in low for k in ("compare", "mom", "month over month", "month-over-month", "versus", " vs ")):
        intent_val = TaskIntent.MOM_COMPARISON
    elif any(k in low for k in ("decline", "declining", "drop", "fallen", "decrease")):
        intent_val = TaskIntent.DIVISION_DECLINE
    elif "discom" in low and ("consumer" in low or "statistic" in low) and "report" not in low:
        intent_val = TaskIntent.DISCOM_STATS
    elif any(k in low for k in ("select ", "where ", "group by ", "top ")):
        intent_val = TaskIntent.AD_HOC_SQL

    billing_lbl = periods[-1][0] if periods else ""
    month_hint = periods[-1][1] if periods else ""
    period_tok = periods[-1][2] if periods else ""
    comp_lbl = periods[0][0] if len(periods) >= 2 else ""
    comp_hint = periods[0][1] if len(periods) >= 2 else ""
    clarifs: List[str] = []
    if not billing_lbl:
        clarifs.append("Billing month/year was not stated explicitly; it will be derived from the selected source folder name.")

    provider_used = "offline-intent"
    if raw and (runtime_provider or "").lower().strip() != "offline":
        sys_txt = (
            "You classify UPPCL monthly billing analysis requests. Output strictly ONE JSON object:\n"
            '{"intent":"full_report|mom_comparison|discom_stats|division_decline|ad_hoc_sql",'
            '"billing_period_label":"Month YYYY or empty",'
            '"comparison_period_label":"Month YYYY or empty",'
            '"discom_filter":["DVVNL","KESCO","MVVNL","PuVVNL","PVVNL"],'
            '"clarifications":["short question if ambiguous"]}\n'
            "Never invent consumer numbers, emails, or missing periods."
        )
        obj, used = _call_active_brain_json(
            sys_txt, raw, config=config,
            runtime_provider=runtime_provider, runtime_api_key=runtime_api_key,
            runtime_base_url=runtime_base_url, runtime_model=runtime_model,
        )
        if obj:
            provider_used = used
            try:
                cand_intent = str(obj.get("intent") or "").strip().lower()
                if cand_intent in {e.value for e in TaskIntent}:
                    intent_val = TaskIntent(cand_intent)
            except Exception:
                pass
            if not billing_lbl and obj.get("billing_period_label"):
                llm_p = _extract_periods_deterministic(str(obj["billing_period_label"]))
                if llm_p:
                    billing_lbl, month_hint, period_tok = llm_p[0]
            if not comp_lbl and obj.get("comparison_period_label"):
                llm_c = _extract_periods_deterministic(str(obj["comparison_period_label"]))
                if llm_c:
                    comp_lbl, comp_hint = llm_c[0][0], llm_c[0][1]
            llm_clar = [str(c).strip() for c in (obj.get("clarifications") or []) if str(c).strip()]
            if llm_clar:
                clarifs = llm_clar

    return ParsedTaskIntent(
        raw_prompt=raw,
        intent=intent_val,
        billing_period_label=billing_lbl,
        period_token=period_tok,
        month_folder_hint=month_hint,
        comparison_period_label=comp_lbl,
        comparison_month_hint=comp_hint,
        discom_filter=discoms,
        clarifications=clarifs,
        provider_used=provider_used,
    )


def draft_executive_summary(
    analytics_kpis: Dict[str, Any],
    discom_summary: Sequence[Dict[str, Any]],
    period_label: str,
    missing_discoms: Sequence[str] = (),
    warnings: Sequence[str] = (),
    config: AppConfig = CONFIG,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> Tuple[List[str], str, str]:
    """
    Drafts strictly factual executive observations and email body prose from
    PRE-COMPUTED aggregated KPIs ONLY (zero PII, zero invented figures).
    Returns `(observations_list, email_body_text, provider_used)`.
    """
    tot_c = analytics_kpis.get("Total Distinct Consumers", "-")
    elig_c = analytics_kpis.get("Eligible Consumers", "-")
    billed_c = analytics_kpis.get("Billed Consumers", "-")
    unbilled_c = analytics_kpis.get("Unbilled Consumers", "-")
    bill_pct = analytics_kpis.get("Billing %", "-")
    units = analytics_kpis.get("Total Units Sold", "-")
    assess = analytics_kpis.get("Total CURRENT_ASSESSMENT (INR)", "-")
    outst = analytics_kpis.get("Total Outstanding (INR)", "-")
    coll_eff = analytics_kpis.get("Collection Efficiency (%)", "-")

    obs: List[str] = [
        f"Total distinct consumers: {tot_c}; Eligible: {elig_c}; Billed: {billed_c}; Unbilled: {unbilled_c} (Billing %: {bill_pct}).",
        f"Total units sold: {units}; Total CURRENT_ASSESSMENT: {assess}; Total Outstanding: {outst}; Collection Efficiency: {coll_eff}%.",
    ]
    if missing_discoms:
        obs.append(f"Missing DISCOM coverage in source data: {', '.join(missing_discoms)}.")
    if warnings:
        obs.append(f"Data quality/processing warnings noted: {len(warnings)} item(s) documented in the Data Quality sheet.")

    def _det_body() -> str:
        lines = [
            "Dear Team,",
            "",
            f"Please find attached the UPPCL Billing Performance Report for {period_label or 'the selected period'}.",
            "",
            "Key Verified Highlights (from DuckDB master data):",
            *[f"- {line}" for line in obs],
            "",
            "Detailed DISCOM-wise, Division-wise, Supply Type, Energy, Revenue, and Data Quality sheets are included in the attached workbook(s).",
            "",
            "Regards,",
            "UPPCL Billing Analytics System",
        ]
        return "\n".join(lines)

    body = _det_body()
    used_prov = "deterministic-template"

    if (runtime_provider or "").lower().strip() != "offline":
        payload = {
            "period": period_label,
            "kpis": analytics_kpis,
            "discom_count": len(discom_summary),
            "missing_discoms": list(missing_discoms),
            "warning_count": len(warnings),
        }
        sys_txt = (
            "You draft concise, strictly factual UPPCL executive billing summaries using ONLY the provided JSON metrics. "
            "Never invent, alter, or estimate any number, recipient, or conclusion. Output strictly ONE JSON object: "
            '{"observations":["bullet 1","bullet 2"],"email_body":"plain text email body"}.'
        )
        obj, used = _call_active_brain_json(
            sys_txt, json.dumps(payload, default=str), config=config,
            runtime_provider=runtime_provider, runtime_api_key=runtime_api_key,
            runtime_base_url=runtime_base_url, runtime_model=runtime_model,
        )
        if obj and isinstance(obj.get("observations"), list) and obj.get("email_body"):
            clean_obs = [str(x).strip() for x in obj["observations"] if str(x).strip()]
            if clean_obs:
                obs = clean_obs
                body = str(obj["email_body"]).strip()
                used_prov = used

    return obs, body, used_prov
