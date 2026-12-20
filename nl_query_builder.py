r"""
Natural Language -> Pivot Specification & Parameterized DuckDB SQL Builder.

Works offline out-of-the-box using a deterministic, schema-aware parser backed
by `CONFIG.nl_column_synonyms` (Rule #9). Optionally supports any OpenAI-compatible
chat-completions endpoint when `NL_LLM_API_KEY` is configured — sending only
schema metadata (column names), NEVER raw consumer records.

All emitted filters are parameterized and validated against the active dataset's
discovered columns (Rules #4, #6, #9, #14).
"""

from __future__ import annotations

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

logger = logging.getLogger(__name__)

# Example prompts surfaced cleanly in the UI
EXAMPLE_NL_PROMPTS: List[str] = [
    "DISCOM and SUPPLY_TYPE wise count of consumers, total billed amount and total outstanding where load >= 5 and OPR_FLG is Y and billing cycle is MRI or HV",
    "Division wise consumer count, sum of paid amount and average load for KESCO where connection status is In Service",
    "Circle wise distinct account count and total arrears > 50000 vs LOAD_UNIT",
    "Top 15 divisions by total outstanding where billing cycle in MRI, HV and inf bill = N",
    "Billing cycle wise count of records and total consumption vs METER_STATUS",
]

_KNOWN_DISCOM_MAP = {d.upper(): d for d in DISCOMS}
_KNOWN_DISCOM_MAP["PUVNL"] = "PuVVNL"

_ALLOWED_OPS = {"=", "!=", "IN", "NOT IN", ">=", "<=", ">", "<", "LIKE", "IS NULL", "IS NOT NULL"}
_ALLOWED_AGGS = {
    "SUM",
    "COUNT (Records)",
    "COUNT DISTINCT (Unique Values)",
    "AVERAGE (Mean)",
    "MIN",
    "MAX",
}


@dataclass
class NLQuerySpec:
    """Structured query specification extracted from a natural-language request."""

    raw_prompt: str
    row_fields: List[str] = field(default_factory=list)
    col_field: Optional[str] = None
    value_fields: List[Dict[str, str]] = field(default_factory=list)
    filters: List[Dict[str, Any]] = field(default_factory=list)
    custom_predicate: str = ""
    limit: Optional[int] = None
    parser_used: str = "offline-deterministic"
    notes: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)


def _build_lookup(available_fields: Sequence[str], synonyms: Dict[str, str]) -> List[Tuple[str, str]]:
    """
    Returns `(phrase_lower, canonical_col)` sorted longest-first so multi-word phrases
    like "total billed amount" match before "billed" or "load unit" before "load".
    """
    avail_upper = {f.upper(): f for f in available_fields}
    pairs: Dict[str, str] = {}

    for col in available_fields:
        pairs[col.lower()] = col
        pairs[col.lower().replace("_", " ")] = col

    for phrase, target in synonyms.items():
        if target.upper() in avail_upper:
            pairs[phrase.lower().strip()] = avail_upper[target.upper()]

    return sorted(pairs.items(), key=lambda item: (-len(item[0]), item[0]))


def _match_field(phrase: str, lookup: Sequence[Tuple[str, str]]) -> Optional[str]:
    clean = re.sub(r"\s+", " ", phrase.strip(" ,.;:()\"'")).lower()
    if not clean:
        return None
    for key, col in lookup:
        if clean == key:
            return col
    for key, col in lookup:
        if re.search(rf"\b{re.escape(key)}\b", clean):
            return col
    return None


def _find_all_fields_in_order(text: str, lookup: Sequence[Tuple[str, str]]) -> List[str]:
    """Finds all non-overlapping column matches left-to-right."""
    lower = text.lower()
    occupied: List[Tuple[int, int]] = []
    hits: List[Tuple[int, str]] = []

    for phrase, col in lookup:
        for m in re.finditer(rf"(?<![a-z0-9_]){re.escape(phrase)}(?![a-z0-9_])", lower):
            s, e = m.span()
            if any(not (e <= os_ or s >= oe) for os_, oe in occupied):
                continue
            occupied.append((s, e))
            hits.append((s, col))

    hits.sort(key=lambda item: item[0])
    ordered: List[str] = []
    for _pos, col in hits:
        if col not in ordered:
            ordered.append(col)
    return ordered


def _parse_value_list(raw: str) -> List[str]:
    """Splits phrases like `'MRI', 'HV'`, `MRI or HV`, `10, 20 and 60` cleanly."""
    text = raw.strip().strip("()")
    parts = re.split(r"\s*(?:,|/|\bor\b|\band\b)\s*", text, flags=re.IGNORECASE)
    vals: List[str] = []
    for p in parts:
        cleaned = p.strip().strip("'\"").strip()
        if cleaned and cleaned not in vals:
            vals.append(cleaned)
    return vals


def _parse_agg_token(prefix: str) -> str:
    p = prefix.lower()
    if "distinct" in p or "unique" in p:
        return "COUNT DISTINCT (Unique Values)"
    if "count" in p or "number of" in p or "no. of" in p or "no of" in p:
        return "COUNT (Records)"
    if "avg" in p or "average" in p or "mean" in p:
        return "AVERAGE (Mean)"
    if "min" in p or "minimum" in p or "lowest" in p:
        return "MIN"
    if "max" in p or "maximum" in p or "highest" in p:
        return "MAX"
    return "SUM"


def _parse_criteria_clause(
    clause_text: str,
    lookup: Sequence[Tuple[str, str]],
    available_fields: Sequence[str],
    notes: List[str],
    warnings: List[str],
) -> List[Dict[str, Any]]:
    filters: List[Dict[str, Any]] = []
    if not clause_text or not clause_text.strip():
        return filters

    avail_set = {f.upper() for f in available_fields}

    # Split top-level conditions on " and " without breaking "between X and Y"
    tokens = re.split(r"\s+(?:and|&&)\s+(?=(?:[a-zA-Z_\"']))", clause_text.strip(), flags=re.IGNORECASE)
    # Rejoin numeric "between X and Y" pairs split by regex
    conditions: List[str] = []
    i = 0
    while i < len(tokens):
        cur = tokens[i].strip().strip(".;")
        if re.search(r"\bbetween\s+[\d.,']+$", cur, re.IGNORECASE) and i + 1 < len(tokens):
            nxt = tokens[i + 1].strip().strip(".;")
            if re.match(r"^[\d.,']+(\s|$)", nxt):
                conditions.append(f"{cur} and {nxt}")
                i += 2
                continue
        if cur:
            conditions.append(cur)
        i += 1

    # Also support comma-separated bare conditions only when they carry an explicit comparator
    expanded: List[str] = []
    for c in conditions:
        if re.search(r"\b(in|not in)\b", c, re.IGNORECASE):
            expanded.append(c)
        else:
            expanded.append(c)

    for cond in expanded:
        c = cond.strip().strip(",")
        if not c:
            continue

        # 1. BETWEEN: "<field> between <low> and <high>"
        m = re.match(r"^(.+?)\s+between\s+(-?[\d.,]+)\s+and\s+(-?[\d.,]+)$", c, re.IGNORECASE)
        if m:
            f_col = _match_field(m.group(1), lookup)
            if f_col:
                lo = float(m.group(2).replace(",", ""))
                hi = float(m.group(3).replace(",", ""))
                filters.append({"field": f_col, "op": ">=", "value": lo})
                filters.append({"field": f_col, "op": "<=", "value": hi})
                notes.append(f"Filter: {f_col} BETWEEN {lo:g} AND {hi:g}")
                continue

        # 2. IS NULL / BLANK / EMPTY
        m = re.match(r"^(.+?)\s+(?:is\s+)?(?:not\s+blank|not\s+null|not\s+empty|non[-\s]?blank)$", c, re.IGNORECASE)
        if m:
            f_col = _match_field(m.group(1), lookup)
            if f_col:
                filters.append({"field": f_col, "op": "IS NOT NULL", "value": ""})
                notes.append(f"Filter: {f_col} IS NOT NULL")
                continue

        m = re.match(r"^(.+?)\s+(?:is\s+)?(?:blank|null|empty|missing)$", c, re.IGNORECASE)
        if m:
            f_col = _match_field(m.group(1), lookup)
            if f_col:
                filters.append({"field": f_col, "op": "IS NULL", "value": ""})
                notes.append(f"Filter: {f_col} IS NULL")
                continue

        # 3. Numeric comparisons: >=, <=, !=, <>, >, <, words
        m = re.match(
            r"^(.+?)\s*(>=|<=|!=|<>|>|<|at least|at most|greater than or equal to|less than or equal to|greater than|more than|above|over|less than|below|under)\s+(-?[\d.,]+)\s*(?:kw|kva|bhp|rs|inr|units|kwh)?$",
            c,
            re.IGNORECASE,
        )
        if m:
            f_col = _match_field(m.group(1), lookup)
            raw_op = m.group(2).lower()
            op_map = {
                ">=": ">=", "at least": ">=", "greater than or equal to": ">=",
                "<=": "<=", "at most": "<=", "less than or equal to": "<=",
                ">": ">", "greater than": ">", "more than": ">", "above": ">", "over": ">",
                "<": "<", "less than": "<", "below": "<", "under": "<",
                "!=": "!=", "<>": "!=",
            }
            if f_col and raw_op in op_map:
                num_val = float(m.group(3).replace(",", ""))
                filters.append({"field": f_col, "op": op_map[raw_op], "value": num_val})
                notes.append(f"Filter: {f_col} {op_map[raw_op]} {num_val:g}")
                continue

        # 4. CONTAINS / LIKE
        m = re.match(r"^(.+?)\s+(?:contains|like|matching)\s+(.+)$", c, re.IGNORECASE)
        if m:
            f_col = _match_field(m.group(1), lookup)
            val = m.group(2).strip().strip("'\"")
            if f_col and val:
                filters.append({"field": f_col, "op": "LIKE", "value": val})
                notes.append(f"Filter: {f_col} LIKE '%{val}%'")
                continue

        # 5. NOT IN / IN / != / = / IS / ARE
        m = re.match(r"^(.+?)\s+(not\s+in|in|is\s+not|not\s+equals|!=|<>|=|equals|is|are)\s+(.+)$", c, re.IGNORECASE)
        if m:
            f_col = _match_field(m.group(1), lookup)
            raw_op = re.sub(r"\s+", " ", m.group(2).lower())
            vals = _parse_value_list(m.group(3))
            if f_col and vals:
                # Normalize DISCOM casing gently
                if f_col.upper() == "DISCOM":
                    vals = [_KNOWN_DISCOM_MAP.get(v.upper(), v.upper()) for v in vals]
                if raw_op in {"not in", "is not", "not equals", "!=", "<>"}:
                    op = "NOT IN" if len(vals) > 1 else "!="
                else:
                    op = "IN" if len(vals) > 1 else "="
                value_obj: Any = vals if op in {"IN", "NOT IN"} else vals[0]
                filters.append({"field": f_col, "op": op, "value": value_obj})
                notes.append(f"Filter: {f_col} {op} {vals if len(vals) > 1 else vals[0]}")
                continue

        # 6. Bare DISCOM names (e.g. "for KESCO" / "KESCO")
        discom_hits = [
            _KNOWN_DISCOM_MAP[tok.upper()]
            for tok in re.findall(r"[A-Za-z]+", c)
            if tok.upper() in _KNOWN_DISCOM_MAP
        ]
        if discom_hits and "DISCOM" in avail_set:
            dedup = list(dict.fromkeys(discom_hits))
            if len(dedup) == 1:
                filters.append({"field": "DISCOM", "op": "=", "value": dedup[0]})
            else:
                filters.append({"field": "DISCOM", "op": "IN", "value": dedup})
            notes.append(f"Filter: DISCOM IN {dedup}")
            continue

        # 7. Friendly shorthand: "in service"
        if re.search(r"\bin\s+service\b", c, re.IGNORECASE) and "CON_STATUS" in avail_set:
            filters.append({"field": "CON_STATUS", "op": "=", "value": "In Service"})
            notes.append("Filter: CON_STATUS = In Service")
            continue

        warnings.append(f"Could not parse condition phrase: '{c}' (skipped — please verify).")

    return filters


def parse_nl_deterministic(
    prompt: str,
    available_fields: Sequence[str],
    config: AppConfig = CONFIG,
) -> NLQuerySpec:
    """Offline schema-aware deterministic parser for utility-billing NL queries."""
    spec = NLQuerySpec(raw_prompt=prompt.strip(), parser_used="offline-deterministic")
    if not spec.raw_prompt:
        spec.warnings.append("Empty prompt provided.")
        return spec

    lookup = _build_lookup(available_fields, config.nl_column_synonyms)
    working = spec.raw_prompt

    # 1. Extract optional TOP N / LIMIT N
    m_lim = re.search(r"\b(?:top|first|limit)\s+(\d+)\b", working, re.IGNORECASE)
    if m_lim:
        spec.limit = max(1, int(m_lim.group(1)))
        spec.notes.append(f"Limit: Top {spec.limit} rows")
        working = (working[: m_lim.start()] + " " + working[m_lim.end() :]).strip()

    # 2. Separate result description from criteria clauses (`where` / `having` / `with filter`)
    criteria_parts: List[str] = []
    m_where = re.search(r"\b(?:where|having|filtered\s+by|filter\s+by)\b\s+(.+)$", working, re.IGNORECASE)
    if m_where:
        criteria_parts.append(m_where.group(1).strip())
        working = working[: m_where.start()].strip()

    # Extract trailing `for <DISCOM ...>` filter (e.g. "for KESCO and MVVNL")
    m_for = re.search(r"\bfor\s+([A-Za-z0-9_,\s]+)$", working, re.IGNORECASE)
    if m_for:
        for_text = m_for.group(1).strip()
        discom_found = [
            _KNOWN_DISCOM_MAP[t.upper()]
            for t in re.findall(r"[A-Za-z]+", for_text)
            if t.upper() in _KNOWN_DISCOM_MAP
        ]
        if discom_found:
            criteria_parts.insert(0, " and ".join([f"DISCOM in {', '.join(discom_found)}"]))
            working = working[: m_for.start()].strip()

    # 3. Extract optional column cross-tab dimension (`vs X`, `versus X`, `across X`, `cross-tab by X`)
    m_col = re.search(
        r"\b(?:vs\.?|versus|across|cross[-\s]?tab(?:ulated)?(?:\s+by)?|by\s+column)\s+([a-zA-Z0-9_\s]+)$",
        working,
        re.IGNORECASE,
    )
    if m_col:
        col_candidate = _match_field(m_col.group(1), lookup)
        if col_candidate:
            spec.col_field = col_candidate
            spec.notes.append(f"Column cross-tab: {col_candidate}")
            working = working[: m_col.start()].strip()

    # 4. Extract row dimensions (`X and Y wise`, `group by X, Y`, `by X`)
    m_wise = re.search(r"^(.+?)[-\s]+wise\b", working, re.IGNORECASE)
    if m_wise:
        row_zone = m_wise.group(1)
        row_zone = re.sub(r"^(?:show|give|get|generate|list|display|summary\s+of)\s+", "", row_zone, flags=re.IGNORECASE)
        spec.row_fields = _find_all_fields_in_order(row_zone, lookup)
        metrics_zone = working[m_wise.end() :].strip(" ,:-")
    else:
        m_by = re.search(r"\b(?:group\s+by|grouped\s+by|per)\s+([a-zA-Z0-9_,\s]+?)(?=\s+(?:show|with|for|having)|$)", working, re.IGNORECASE)
        if m_by:
            spec.row_fields = _find_all_fields_in_order(m_by.group(1), lookup)
            metrics_zone = (working[: m_by.start()] + " " + working[m_by.end() :]).strip()
        else:
            # Handle "<rows> by <metrics>" (e.g. "Top 10 divisions by distinct account count and avg load")
            # vs "<metrics> by <rows>" (e.g. "total billed amount by DISCOM")
            m_tail_by = re.search(r"^(.+?)\s+by\s+(.+)$", working, re.IGNORECASE)
            if m_tail_by:
                lhs, rhs = m_tail_by.group(1).strip(), m_tail_by.group(2).strip()
                agg_kw = re.compile(r"\b(distinct|unique|count|total|sum|avg|average|mean|min|max)\b", re.IGNORECASE)
                if agg_kw.search(rhs) and not agg_kw.search(lhs):
                    spec.row_fields = _find_all_fields_in_order(lhs, lookup)
                    metrics_zone = rhs
                else:
                    spec.row_fields = _find_all_fields_in_order(rhs, lookup)
                    metrics_zone = lhs
            else:
                metrics_zone = working

    if spec.col_field and spec.col_field in spec.row_fields:
        spec.row_fields = [r for r in spec.row_fields if r != spec.col_field]

    if spec.row_fields:
        spec.notes.append(f"Row groups: {', '.join(spec.row_fields)}")

    # 5. Extract Value Metrics from metrics_zone
    metrics_zone_clean = re.sub(
        r"^(?:show|give|get|generate|list|display|calculate|find|summary|of|with)\s+",
        "",
        metrics_zone.strip(),
        flags=re.IGNORECASE,
    )
    metric_chunks = re.split(r"\s*(?:,|\band\b|&|\+)\s*", metrics_zone_clean, flags=re.IGNORECASE)
    agg_re = re.compile(
        r"\b(distinct\s+count|unique\s+count|count\s+distinct|distinct|unique|count|number\s+of|no\.?\s+of|total|sum|average|avg|mean|minimum|min|maximum|max|lowest|highest)\b(?:\s+of)?\s*(.*)$",
        re.IGNORECASE,
    )
    seen_metrics = set()
    for chunk in metric_chunks:
        part = chunk.strip(" ,.;:")
        if not part:
            continue
        m_agg = agg_re.search(part)
        if m_agg:
            agg_fn = _parse_agg_token(m_agg.group(1))
            target_text = m_agg.group(2).strip()
            f_col = _match_field(target_text, lookup)
            if not f_col and "COUNT" in agg_fn:
                f_col = "ACCT_ID" if "ACCT_ID" in available_fields else available_fields[0]
            if f_col:
                # Avoid SUM on non-numeric text column -> promote to COUNT
                if agg_fn in {"SUM", "AVERAGE (Mean)"} and f_col not in NUMERIC_COLUMNS:
                    spec.warnings.append(f"'{f_col}' is not numeric; using COUNT instead of {agg_fn}.")
                    agg_fn = "COUNT (Records)"
                sig = (f_col, agg_fn)
                if sig not in seen_metrics:
                    seen_metrics.add(sig)
                    spec.value_fields.append({"field": f_col, "agg": agg_fn, "label": make_value_label(f_col, agg_fn)})
        else:
            f_col = _match_field(part, lookup)
            if f_col:
                agg_fn = "SUM" if f_col in NUMERIC_COLUMNS else "COUNT (Records)"
                sig = (f_col, agg_fn)
                if sig not in seen_metrics:
                    seen_metrics.add(sig)
                    spec.value_fields.append({"field": f_col, "agg": agg_fn, "label": make_value_label(f_col, agg_fn)})

    # Defaults if user omitted either rows or metrics
    if not spec.row_fields:
        fallback_row = next((c for c in ("DISCOM", "DIV_CODE", available_fields[0]) if c in available_fields), "")
        if fallback_row:
            spec.row_fields = [fallback_row]
            spec.warnings.append(f"No explicit row grouping detected; defaulted to '{fallback_row}'.")

    if not spec.value_fields:
        fallback_val = "ACCT_ID" if "ACCT_ID" in available_fields else available_fields[0]
        spec.value_fields = [{"field": fallback_val, "agg": "COUNT (Records)", "label": make_value_label(fallback_val, "COUNT (Records)")}]
        spec.warnings.append(f"No explicit metric detected; defaulted to Count of {fallback_val}.")

    spec.notes.append("Metrics: " + ", ".join(v["label"] for v in spec.value_fields))

    # 6. Parse filter criteria
    for c_text in criteria_parts:
        spec.filters.extend(_parse_criteria_clause(c_text, lookup, available_fields, spec.notes, spec.warnings))

    return spec


def _parse_with_llm(
    prompt: str,
    available_fields: Sequence[str],
    config: AppConfig = CONFIG,
) -> Optional[NLQuerySpec]:
    """
    Optional opt-in LLM parser (OpenAI-compatible chat completions API).
    Sends ONLY column names + prompt — NEVER raw consumer records.
    Validates every returned field/operator/predicate before returning.
    """
    if not config.nl_llm_api_key:
        return None

    system_msg = (
        "Convert the user's utility billing analytics request into strict JSON only (no markdown). "
        f"Available columns: {list(available_fields)}. "
        f"Allowed aggregations: {sorted(_ALLOWED_AGGS)}. "
        f"Allowed filter ops: {sorted(_ALLOWED_OPS)}. "
        'JSON schema: {"row_fields": [str], "col_field": str|null, '
        '"value_fields": [{"field": str, "agg": str}], '
        '"filters": [{"field": str, "op": str, "value": str|number|[str]}], '
        '"limit": int|null}. Use only listed columns.'
    )
    url = config.nl_llm_base_url.rstrip("/") + "/chat/completions"
    payload = json.dumps(
        {
            "model": config.nl_llm_model,
            "temperature": 0,
            "messages": [
                {"role": "system", "content": system_msg},
                {"role": "user", "content": prompt},
            ],
        }
    ).encode("utf-8")

    req = urllib.request.Request(
        url,
        data=payload,
        headers={
            "Content-Type": "application/json",
            "Authorization": f"Bearer {config.nl_llm_api_key}",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            body = json.loads(resp.read().decode("utf-8"))
        content = body["choices"][0]["message"]["content"].strip()
        content = re.sub(r"^```(?:json)?|```$", "", content, flags=re.MULTILINE).strip()
        data = json.loads(content)
    except (urllib.error.URLError, KeyError, json.JSONDecodeError, TimeoutError) as exc:
        logger.warning("Optional LLM NL parser failed (%s); falling back to offline parser.", exc)
        return None

    avail_map = {f.upper(): f for f in available_fields}
    rows = [avail_map[str(r).upper()] for r in (data.get("row_fields") or []) if str(r).upper() in avail_map]
    col_raw = data.get("col_field")
    col = avail_map.get(str(col_raw).upper()) if col_raw else None
    if col in rows:
        col = None

    vals: List[Dict[str, str]] = []
    for v in data.get("value_fields") or []:
        f_name = avail_map.get(str(v.get("field", "")).upper())
        agg = str(v.get("agg", "SUM"))
        if f_name and agg in _ALLOWED_AGGS:
            vals.append({"field": f_name, "agg": agg, "label": make_value_label(f_name, agg)})

    flts: List[Dict[str, Any]] = []
    for f in data.get("filters") or []:
        f_name = avail_map.get(str(f.get("field", "")).upper())
        op = str(f.get("op", "=")).upper()
        if f_name and op in _ALLOWED_OPS:
            flts.append({"field": f_name, "op": op, "value": f.get("value", "")})

    custom_pred = str(data.get("custom_predicate") or "").strip()
    if custom_pred and not validate_custom_predicate(custom_pred)[0]:
        custom_pred = ""

    if not rows or not vals:
        return None

    lim = data.get("limit")
    limit_int = int(lim) if isinstance(lim, (int, float)) and lim > 0 else None
    return NLQuerySpec(
        raw_prompt=prompt.strip(),
        row_fields=rows,
        col_field=col,
        value_fields=vals,
        filters=flts,
        custom_predicate=custom_pred,
        limit=limit_int,
        parser_used=f"llm:{config.nl_llm_model}",
        notes=[
            f"Row groups: {', '.join(rows)}",
            "Metrics: " + ", ".join(v["label"] for v in vals),
            *( [f"Column cross-tab: {col}"] if col else [] ),
            *( [f"Filter: {f['field']} {f['op']} {f['value']}"] for f in flts ),
        ],
    )


def parse_natural_language(
    prompt: str,
    available_fields: Sequence[str],
    use_llm_if_configured: bool = True,
    config: AppConfig = CONFIG,
) -> NLQuerySpec:
    """Translates natural language into a validated `NLQuerySpec` (LLM optional, offline default)."""
    if use_llm_if_configured and config.nl_llm_api_key:
        llm_spec = _parse_with_llm(prompt, available_fields, config=config)
        if llm_spec is not None:
            return llm_spec
    return parse_nl_deterministic(prompt, available_fields, config=config)
