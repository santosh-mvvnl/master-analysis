r"""
Conversational Multi-Turn SQL Agent (Antigravity-style Chat -> Draft DuckDB SQL).

Works out-of-the-box offline using a schema-aware conversational slot-filling and
refinement engine. Optionally upgrades to a live LLM when `GEMINI_API_KEY` or
`NL_LLM_API_KEY` (OpenAI-compatible / local Ollama) is configured — sending ONLY
schema column names and conversation text, NEVER raw consumer records (Rule #4).

Never executes SQL automatically without explicit user submission (`action="run"`
or clicking "Run Final SQL").
"""

from __future__ import annotations

import copy
import difflib
import json
import logging
import re
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

from config import CONFIG, AppConfig
from duckdb_pivot_engine import validate_custom_predicate
from master_schema import DISCOMS, NUMERIC_COLUMNS, make_value_label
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

_DISCOM_CANON = {d.upper(): d for d in DISCOMS}
_DISCOM_CANON["PUVNL"] = "PuVVNL"

_FLAG_UPPER_COLS = {"OPR_FLG", "INF_BILL", "HEALTHY_CONSUMER", "SAUBHAGYA_FLAG", "PTW_SCHEME_REGD"}


@dataclass
class AgentTurnResult:
    """Result returned by `SQLChatAgent.respond()` for one user chat message."""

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


def _llm_system_prompt(available_fields: Sequence[str]) -> str:
    cols_str = ", ".join(available_fields)
    return (
        "You are an expert DuckDB SQL Analytics Agent helping a UPPCL utility billing user "
        "build a single read-only SQL query against the view `master_data`.\n"
        f"Available columns in `master_data`: {cols_str}\n"
        "Rules:\n"
        "1. NEVER invent column names or data. Use only columns listed above.\n"
        "2. All CSV columns in `master_data` are VARCHAR — wrap numeric aggregations/comparisons in TRY_CAST(\"COL\" AS DOUBLE).\n"
        "3. `LOAD_KW` is the pre-derived MRI-standard converted kW load; `LOAD` is raw load with `LOAD_UNIT`.\n"
        "4. Flag columns like `OPR_FLG`, `INF_BILL` usually hold uppercase `'Y'` or `'N'`.\n"
        "5. Ask concise clarifying questions whenever a request is ambiguous, has typos, or omits grouping/metrics.\n"
        "6. Output strictly a single JSON object with keys: "
        '{"reply": "<concise conversational reply>", "sql": "<valid read-only DuckDB SELECT SQL or empty string>", "ready_to_run": true|false}.\n'
        "7. Never include semicolons at the end of `sql`, and never emit DDL/DML statements."
    )


def _call_gemini(
    messages: Sequence[Dict[str, str]],
    available_fields: Sequence[str],
    api_key: str,
    model: str,
) -> Optional[Dict[str, Any]]:
    contents = []
    for m in messages[-12:]:
        role = "user" if m.get("role") == "user" else "model"
        contents.append({"role": role, "parts": [{"text": str(m.get("content", ""))}]})
    payload = {
        "system_instruction": {"parts": [{"text": _llm_system_prompt(available_fields)}]},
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
    with urllib.request.urlopen(req, timeout=25) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    parts = data.get("candidates", [{}])[0].get("content", {}).get("parts", [])
    text = "".join(str(p.get("text", "")) for p in parts)
    return _extract_json_block(text)


def _call_openai_compat(
    messages: Sequence[Dict[str, str]],
    available_fields: Sequence[str],
    api_key: str,
    base_url: str,
    model: str,
) -> Optional[Dict[str, Any]]:
    msgs = [{"role": "system", "content": _llm_system_prompt(available_fields)}]
    for m in messages[-12:]:
        role = "user" if m.get("role") == "user" else "assistant"
        msgs.append({"role": role, "content": str(m.get("content", ""))})
    payload = {"model": model, "messages": msgs, "temperature": 0.1}
    url = base_url.rstrip("/") + "/chat/completions"
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST")
    with urllib.request.urlopen(req, timeout=25) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    text = data.get("choices", [{}])[0].get("message", {}).get("content", "")
    return _extract_json_block(text)


def _try_llm_turn(
    state: AgentSessionState,
    available_fields: Sequence[str],
    config: AppConfig,
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> Optional[AgentTurnResult]:
    prov = (runtime_provider or config.nl_llm_provider or "auto").lower().strip()
    if prov == "offline":
        return None

    gem_key = runtime_api_key if prov == "gemini" and runtime_api_key else config.gemini_api_key
    oai_key = runtime_api_key if prov == "openai_compatible" and runtime_api_key else config.nl_llm_api_key
    oai_url = runtime_base_url or config.nl_llm_base_url
    oai_model = runtime_model or config.nl_llm_model
    gem_model = runtime_model if prov == "gemini" and runtime_model else config.gemini_model

    chosen = ""
    if prov == "gemini" and gem_key:
        chosen = "gemini"
    elif prov == "openai_compatible" and (oai_key or "localhost" in oai_url or "127.0.0.1" in oai_url):
        chosen = "openai_compatible"
    elif prov == "auto":
        if gem_key:
            chosen = "gemini"
        elif oai_key:
            chosen = "openai_compatible"
    if not chosen:
        return None

    try:
        parsed_obj = (
            _call_gemini(state.messages, available_fields, gem_key, gem_model)
            if chosen == "gemini"
            else _call_openai_compat(state.messages, available_fields, oai_key, oai_url, oai_model)
        )
        if not parsed_obj:
            return None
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
        spec.parser_used = f"llm:{chosen}"
        if not reply:
            reply = "I updated the draft SQL query below. Review it and click **Run Final SQL** when ready."
        return AgentTurnResult(
            reply=reply,
            draft_sql=sql_cand,
            spec=spec,
            action="chat",
            provider_used=f"llm:{chosen}",
        )
    except (urllib.error.URLError, TimeoutError, Exception) as exc:
        logger.warning("LLM agent call failed (%s); falling back to offline conversational agent.", exc)
        return None


def _analyze_clarifications(
    spec: NLQuerySpec,
    raw_user_text: str,
    available_fields: Sequence[str],
    pending_out: List[Dict[str, Any]],
) -> List[str]:
    """Finds genuine ambiguities or common pitfalls and returns clear conversational questions."""
    questions: List[str] = []
    pending_out.clear()

    # 1. Raw LOAD vs derived LOAD_KW check
    if "LOAD_KW" in available_fields and re.search(r"\bload\b", raw_user_text, re.IGNORECASE) and not re.search(r"\bload[_\s]?kw\b", raw_user_text, re.IGNORECASE):
        if any(f["field"].upper() == "LOAD" for f in spec.filters):
            questions.append(
                "You mentioned **`load`** — I used raw **`LOAD`**, or would you prefer MRI-standard converted **`LOAD_KW`** (kW/kVA/BHP → kW)? Say **`use LOAD_KW`** to switch."
            )
            pending_out.append({"type": "switch_load_kw"})

    # 2. Lowercase flag values (OPR_FLG = 'y' -> 'Y')
    for f in spec.filters:
        fu = f["field"].upper()
        if fu in _FLAG_UPPER_COLS and isinstance(f.get("value"), str) and f["value"].islower() and f["value"] in {"y", "n"}:
            up_val = f["value"].upper()
            questions.append(
                f"Portal values for **`{fu}`** are typically uppercase **`'{up_val}'`**. Say **`uppercase flags`** (or enable Case-insensitive filters) to ensure matches."
            )
            pending_out.append({"type": "upper_flag", "field": fu, "value": up_val})

    # 3. Warnings surfaced by parser (fuzzy auto-matches / skipped phrases)
    for w in spec.warnings:
        questions.append(w)

    return questions


def _format_summary_bullets(spec: NLQuerySpec) -> str:
    rows = ", ".join(f"`{r}`" for r in spec.row_fields) or "`(none)`"
    cols = f"`{spec.col_field}`" if spec.col_field else "None"
    vals = ", ".join(f"`{v['label']}`" for v in spec.value_fields) or "`(none)`"
    if spec.filters:
        flts = "; ".join(f"`{f['field']} {f['op']} {f['value']}`" for f in spec.filters)
    else:
        flts = "None"
    lim = f" | **Limit:** Top {spec.limit}" if spec.limit else ""
    return f"**Rows:** {rows} | **Columns:** {cols} | **Values:** {vals} | **Filters:** {flts}{lim}"


def _apply_offline_refinement(
    user_text: str,
    spec: NLQuerySpec,
    pending: List[Dict[str, Any]],
    available_fields: Sequence[str],
    config: AppConfig,
) -> Tuple[bool, str, List[str]]:
    """
    Applies a conversational follow-up edit to the existing `spec`.
    Returns `(handled, message_prefix, extra_questions)`.
    """
    low = user_text.strip().lower()
    lookup = _build_lookup(available_fields, config.nl_column_synonyms)
    notes: List[str] = []
    warnings: List[str] = []
    changed = False

    # 1. Accept pending clarification ("use LOAD_KW" / "uppercase flags" / "yes")
    if re.search(r"\b(?:use\s+load[_\s]?kw|switch\s+to\s+load[_\s]?kw|converted\s+load)\b", low):
        for f in spec.filters:
            if f["field"].upper() == "LOAD":
                f["field"] = "LOAD_KW"
                changed = True
        if changed:
            return True, "Switched filter from raw `LOAD` to MRI-standard **`LOAD_KW`**.", []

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

    # 2. Clear / remove filters or limit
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
            before_f = len(spec.filters)
            before_v = len(spec.value_fields)
            spec.filters = [f for f in spec.filters if f["field"].upper() != target.upper()]
            spec.value_fields = [v for v in spec.value_fields if v["field"].upper() != target.upper()]
            if not spec.value_fields:
                fallback = "ACCT_ID" if "ACCT_ID" in available_fields else available_fields[0]
                spec.value_fields = [{"field": fallback, "agg": "COUNT (Records)", "label": make_value_label(fallback, "COUNT (Records)")}]
            if len(spec.filters) != before_f or len(spec.value_fields) != before_v:
                return True, f"Removed `{target}` from the query.", []

    # 3. Top N / Limit N
    m_top = re.match(r"^(?:show\s+|give\s+)?(?:top|first|limit)\s+(\d+)(?:\s+rows?)?$", user_text.strip(), re.IGNORECASE)
    if m_top:
        spec.limit = max(1, int(m_top.group(1)))
        return True, f"Set result limit to **Top {spec.limit}** rows.", []

    # 4. Change grouping / rows ("group by division", "instead by circle, supply type")
    m_grp = re.match(
        r"^(?:group\s+by|instead\s+(?:group\s+)?by|change\s+rows?\s+to|rows?\s*[:=]?)\s+(.+)$",
        user_text.strip(),
        re.IGNORECASE,
    )
    if m_grp:
        new_rows = _find_all_fields_in_order(m_grp.group(1), lookup)
        if new_rows:
            spec.row_fields = new_rows
            if spec.col_field in spec.row_fields:
                spec.col_field = None
            return True, f"Updated row grouping to {', '.join(f'`{r}`' for r in new_rows)}.", []

    # 5. Add / set column cross-tab ("split by CON_STATUS", "across LOAD_UNIT")
    m_col = re.match(
        r"^(?:also\s+)?(?:split\s+(?:columns?\s+)?by|cross[-\s]?tab\s+by|columns?\s*[:=]?|across|vs\.?)\s+(.+)$",
        user_text.strip(),
        re.IGNORECASE,
    )
    if m_col:
        c_hit = _match_field(m_col.group(1), lookup)
        if c_hit:
            if c_hit in spec.row_fields and len(spec.row_fields) > 1:
                spec.row_fields = [r for r in spec.row_fields if r != c_hit]
            spec.col_field = c_hit
            return True, f"Added column cross-tab on **`{c_hit}`**.", []

    # 6. Add metric(s) ("add total outstanding", "also show average load kw")
    m_add_m = re.match(
        r"^(?:also\s+)?(?:add|include|show|plus)\s+(?:metric\s+|value\s+)?(.+)$",
        user_text.strip(),
        re.IGNORECASE,
    )
    if m_add_m and not re.search(r"\b(?:filter|where|only|>=|<=|!=|=|>|<|\bis\b|\bin\b|contains)\b", m_add_m.group(1), re.IGNORECASE):
        body = m_add_m.group(1).strip()
        added: List[str] = []
        agg_re = re.compile(
            r"\b(distinct\s+count|unique\s+count|count\s+distinct|distinct|unique|count|total|sum|average|avg|mean|min|max)\b(?:\s+of)?\s*(.*)$",
            re.IGNORECASE,
        )
        for chunk in re.split(r"\s*(?:,|\band\b|&|\+)\s*", body, flags=re.IGNORECASE):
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

    # 7. Add/replace filter ("filter OPR_FLG = Y", "only KESCO", "where load kw >= 10")
    m_flt = re.match(
        r"^(?:only|filter(?:\s+by)?|add\s+filter|where|and|with)\s+(.+)$",
        user_text.strip(),
        re.IGNORECASE,
    )
    if m_flt:
        new_flts = _parse_criteria_clause(m_flt.group(1), lookup, available_fields, notes, warnings)
        if new_flts:
            for nf in new_flts:
                spec.filters = [f for f in spec.filters if not (f["field"].upper() == nf["field"].upper() and f["op"] == nf["op"])]
                spec.filters.append(nf)
            return True, "Updated filter(s).", warnings

    # Bare single condition (e.g. "OPR_FLG = Y" or "KESCO")
    if re.search(r"(>=|<=|!=|<>|=|>|<|\bcontains\b|\blike\b|\bis\b|\bin\b)", user_text, re.IGNORECASE):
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
    runtime_provider: str = "",
    runtime_api_key: str = "",
    runtime_base_url: str = "",
    runtime_model: str = "",
) -> AgentTurnResult:
    """
    Processes one user chat message, updates `state`, and returns an `AgentTurnResult`.
    Never runs DuckDB queries — only updates `draft_sql` or signals `action="run"` / `"reset"`.
    """
    msg = str(user_message or "").strip()
    if not msg:
        return AgentTurnResult(
            reply="Please describe what summary you want (for example: *DISCOM wise count of consumers and total outstanding where load kw >= 5 and OPR_FLG is Y*).",
            draft_sql=state.draft_sql,
            spec=state.spec or NLQuerySpec(raw_prompt=""),
            provider_used=state.last_provider,
        )

    state.messages.append({"role": "user", "content": msg})
    low = msg.lower()

    # Explicit reset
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

    # Explicit run confirmation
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

    # Optional LLM turn (schema-only; falls back cleanly to offline agent)
    llm_res = _try_llm_turn(
        state=state,
        available_fields=available_fields,
        config=config,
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

    # Offline conversational slot-filling & multi-turn refinement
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
            parts = [prefix, _format_summary_bullets(candidate_spec)]
            if clarifs:
                parts.append("**Please confirm:**\n" + "\n".join(f"- {q}" for q in clarifs))
            else:
                parts.append("Review the **Draft SQL** below — reply with any changes (e.g. *add total outstanding*, *top 10*, *group by division*), or click **Run Final SQL**.")
            reply = "\n\n".join(parts)
            state.messages.append({"role": "assistant", "content": reply})
            return AgentTurnResult(
                reply=reply,
                draft_sql=new_sql,
                spec=candidate_spec,
                provider_used="offline-agent",
                clarifications=clarifs,
            )

    # Fresh full natural-language query parse
    new_spec = parse_nl_deterministic(msg, available_fields, config=config)
    new_sql = format_editable_sql(new_spec, table_name="master_data")
    clarifs = _analyze_clarifications(new_spec, msg, available_fields, state.pending_suggestions)
    state.spec = new_spec
    state.draft_sql = new_sql
    state.last_provider = "offline-agent"

    parts = [
        "I prepared a draft DuckDB SQL query based on your request:",
        _format_summary_bullets(new_spec),
    ]
    if clarifs:
        parts.append("**Quick check before running:**\n" + "\n".join(f"- {q}" for q in clarifs))
    parts.append(
        "You can keep chatting to refine it (e.g. *add total billed amount*, *filter only KESCO*, *group by division*, *split by CON_STATUS*, *top 15*), "
        "edit the SQL directly, or click **Run Final SQL**."
    )
    reply = "\n\n".join(parts)
    state.messages.append({"role": "assistant", "content": reply})
    return AgentTurnResult(
        reply=reply,
        draft_sql=new_sql,
        spec=new_spec,
        provider_used="offline-agent",
        clarifications=clarifs,
    )
