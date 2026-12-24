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

import difflib
import json
import logging
import re
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

from config import CONFIG, AppConfig
from duckdb_pivot_engine import escape_sql_literal, make_sql_alias, quote_ident, validate_custom_predicate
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

EXAMPLE_NL_STRUCTURED: List[Dict[str, str]] = [
    {
        "label": "DISCOM & SUPPLY_TYPE — Load >= 5 KW, OPR_FLG Y, MRI/HV",
        "rows": "DISCOM, SUPPLY_TYPE",
        "cols": "",
        "values": "count of consumers, total billed amount, total outstanding",
        "filters": "load kw >= 5 and OPR_FLG is Y and billing cycle is MRI or HV",
    },
    {
        "label": "KESCO Division Summary — In Service",
        "rows": "DIVISION_NAME",
        "cols": "",
        "values": "consumer count, sum of paid amount, average load",
        "filters": "DISCOM is KESCO and connection status is In Service",
    },
    {
        "label": "Circle vs LOAD_UNIT — Distinct Accounts & Arrears > 50,000",
        "rows": "CIRCLE_NAME",
        "cols": "LOAD_UNIT",
        "values": "distinct account count, total arrears",
        "filters": "arrears > 50000",
    },
    {
        "label": "Top 15 Divisions by Outstanding (MRI/HV, INF_BILL N)",
        "rows": "DIVISION_NAME",
        "cols": "",
        "values": "total outstanding, count of consumers",
        "filters": "billing cycle in MRI, HV and inf bill = N and top 15",
    },
    {
        "label": "Billing Cycle vs METER_STATUS — Consumption",
        "rows": "BILL_CYC_CD",
        "cols": "METER_STATUS",
        "values": "count of records, total consumption",
        "filters": "",
    },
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
    avail_upper_map = {f.upper(): f for f in available_fields}
    avail_upper_keys = list(avail_upper_map.keys())

    def _resolve_col(phrase: str) -> Optional[str]:
        hit = _match_field(phrase, lookup)
        if hit:
            return hit
        cand = re.sub(r"[\s\-]+", "_", phrase.strip(" ,.;:()\"'")).upper()
        if len(cand) >= 4:
            close = difflib.get_close_matches(cand, avail_upper_keys, n=1, cutoff=0.8)
            if close:
                canon = avail_upper_map[close[0]]
                warnings.append(f"Auto-matched column '{phrase.strip()}' -> '{canon}' (please verify).")
                return canon
        return None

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
            f_col = _resolve_col(m.group(1))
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
            f_col = _resolve_col(m.group(1))
            if f_col:
                filters.append({"field": f_col, "op": "IS NOT NULL", "value": ""})
                notes.append(f"Filter: {f_col} IS NOT NULL")
                continue

        m = re.match(r"^(.+?)\s+(?:is\s+)?(?:blank|null|empty|missing)$", c, re.IGNORECASE)
        if m:
            f_col = _resolve_col(m.group(1))
            if f_col:
                filters.append({"field": f_col, "op": "IS NULL", "value": ""})
                notes.append(f"Filter: {f_col} IS NULL")
                continue

        # 3. Numeric comparisons: >=, <=, !=, <>, >, <, words
        m = re.match(
            r"^(.+?)\s*(>=|<=|!=|<>|>|<|at least|at most|greater than or equal to|less than or equal to|greater than|more than|above|over|less than|below|under)\s*(-?[\d.,]+)\s*(?:kw|kva|bhp|rs|inr|units|kwh)?$",
            c,
            re.IGNORECASE,
        )
        if m:
            f_col = _resolve_col(m.group(1))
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

        # 4. CONTAINS / LIKE (strip trailing descriptive words like "substring", "text", "string")
        m = re.match(r"^(.+?)\s+(?:contains|like|matching)\s+(.+)$", c, re.IGNORECASE)
        if m:
            f_col = _resolve_col(m.group(1))
            val = re.sub(r"\s+(?:substring|string|text|value|word)$", "", m.group(2).strip(), flags=re.IGNORECASE).strip().strip("'\"")
            if f_col and val:
                filters.append({"field": f_col, "op": "LIKE", "value": val})
                notes.append(f"Filter: {f_col} LIKE '%{val}%'")
                continue

        # 5. NOT IN / IN / != / = / IS / ARE / MUST BE / SHOULD BE (optional spaces around =, !=, <>)
        # Strip trailing filler "only" and leading "either " for natural phrasing
        c_norm = re.sub(r"\s+only$", "", c, flags=re.IGNORECASE).strip()
        m = re.match(
            r"^(.+?)(?:\s*(!=|<>|=)\s*|\s+(not\s+in|in|is\s+not|must\s+not\s+be|should\s+not\s+be|not\s+equals|equals|must\s+be|should\s+be|is|are)\s+)(.+)$",
            c_norm,
            re.IGNORECASE,
        )
        if m:
            f_col = _resolve_col(m.group(1))
            raw_op = re.sub(r"\s+", " ", (m.group(2) or m.group(3) or "").lower())
            rhs_clean = re.sub(r"^(?:either|any\s+of|one\s+of)\s+", "", m.group(4).strip(), flags=re.IGNORECASE)
            vals = _parse_value_list(rhs_clean)
            if f_col and vals:
                # Normalize DISCOM casing gently; preserve raw casing on flag values so agent can clarify if lowercase
                if f_col.upper() == "DISCOM":
                    vals = [_KNOWN_DISCOM_MAP.get(v.upper(), v.upper()) for v in vals]
                if raw_op in {"not in", "is not", "must not be", "should not be", "not equals", "!=", "<>"}:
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


def parse_structured_nl_inputs(
    rows_text: str,
    cols_text: str,
    values_text: str,
    filters_text: str,
    available_fields: Sequence[str],
    config: AppConfig = CONFIG,
) -> NLQuerySpec:
    """
    Parses the 4 explicit natural-language PivotTable inputs (Rows, Columns, Values, Filters)
    without cross-clause regex ambiguity, reusing the schema-aware synonym dictionary.
    """
    r_raw = str(rows_text or "").strip()
    c_raw = str(cols_text or "").strip()
    v_raw = str(values_text or "").strip()
    f_raw = str(filters_text or "").strip()

    prompt_parts: List[str] = []
    if r_raw:
        prompt_parts.append(f"Rows: {r_raw}")
    if c_raw:
        prompt_parts.append(f"Columns: {c_raw}")
    if v_raw:
        prompt_parts.append(f"Values: {v_raw}")
    if f_raw:
        prompt_parts.append(f"Filters: {f_raw}")

    spec = NLQuerySpec(raw_prompt=" | ".join(prompt_parts), parser_used="structured-nl")
    if not available_fields:
        spec.warnings.append("No dataset columns available.")
        return spec

    lookup = _build_lookup(available_fields, config.nl_column_synonyms)

    # Extract optional TOP N / LIMIT N from any input box
    def _pop_limit(txt: str) -> str:
        m_lim = re.search(r"\b(?:top|first|limit)\s+(\d+)\b", txt, re.IGNORECASE)
        if m_lim and spec.limit is None:
            spec.limit = max(1, int(m_lim.group(1)))
            spec.notes.append(f"Limit: Top {spec.limit} rows")
            return (txt[: m_lim.start()] + " " + txt[m_lim.end() :]).strip(" ,;and")
        return txt

    r_clean = _pop_limit(r_raw)
    v_clean = _pop_limit(v_raw)
    f_clean = _pop_limit(f_raw)

    # 1. Rows
    if r_clean:
        spec.row_fields = _find_all_fields_in_order(r_clean, lookup)
        if not spec.row_fields:
            spec.warnings.append(f"Could not match row field(s) from '{r_raw}'.")
    if not spec.row_fields:
        fallback_row = next((c for c in ("DISCOM", "DIV_CODE", available_fields[0]) if c in available_fields), "")
        if fallback_row:
            spec.row_fields = [fallback_row]
            if r_raw:
                spec.warnings.append(f"Defaulted row grouping to '{fallback_row}'.")
    spec.notes.append(f"Row groups: {', '.join(spec.row_fields)}")

    # 2. Columns (optional cross-tab)
    if c_raw:
        c_match = _match_field(c_raw, lookup)
        if c_match:
            if c_match in spec.row_fields:
                spec.warnings.append(f"Column '{c_match}' is already in Rows; keeping it in Rows.")
            else:
                spec.col_field = c_match
                spec.notes.append(f"Column cross-tab: {c_match}")
        else:
            spec.warnings.append(f"Could not match column cross-tab field from '{c_raw}' (ignored).")

    # 3. Values (metrics)
    if v_clean:
        agg_re = re.compile(
            r"\b(distinct\s+count|unique\s+count|count\s+distinct|distinct|unique|count|number\s+of|no\.?\s+of|total|sum|average|avg|mean|minimum|min|maximum|max|lowest|highest)\b(?:\s+of)?\s*(.*)$",
            re.IGNORECASE,
        )
        seen_metrics = set()
        for chunk in re.split(r"\s*(?:,|\band\b|&|\+)\s*", v_clean, flags=re.IGNORECASE):
            part = chunk.strip(" ,.;:")
            if not part:
                continue
            m_agg = agg_re.search(part)
            if m_agg:
                agg_fn = _parse_agg_token(m_agg.group(1))
                f_col = _match_field(m_agg.group(2).strip(), lookup)
                if not f_col and "COUNT" in agg_fn:
                    f_col = "ACCT_ID" if "ACCT_ID" in available_fields else available_fields[0]
            else:
                f_col = _match_field(part, lookup)
                agg_fn = ("SUM" if f_col in NUMERIC_COLUMNS else "COUNT (Records)") if f_col else ""
            if f_col and agg_fn:
                if agg_fn in {"SUM", "AVERAGE (Mean)"} and f_col not in NUMERIC_COLUMNS:
                    spec.warnings.append(f"'{f_col}' is not numeric; using COUNT instead of {agg_fn}.")
                    agg_fn = "COUNT (Records)"
                sig = (f_col, agg_fn)
                if sig not in seen_metrics:
                    seen_metrics.add(sig)
                    spec.value_fields.append({"field": f_col, "agg": agg_fn, "label": make_value_label(f_col, agg_fn)})
            else:
                spec.warnings.append(f"Could not match value metric from '{part}'.")
    if not spec.value_fields:
        fallback_val = "ACCT_ID" if "ACCT_ID" in available_fields else available_fields[0]
        spec.value_fields = [{"field": fallback_val, "agg": "COUNT (Records)", "label": make_value_label(fallback_val, "COUNT (Records)")}]
        if v_raw:
            spec.warnings.append(f"Defaulted metric to Count of {fallback_val}.")
    spec.notes.append("Metrics: " + ", ".join(v["label"] for v in spec.value_fields))

    # 4. Filters (optional)
    if f_clean:
        f_stripped = re.sub(r"^(?:where|having|filtered\s+by|filter\s+by)\s+", "", f_clean, flags=re.IGNORECASE).strip()
        if f_stripped:
            spec.filters = _parse_criteria_clause(f_stripped, lookup, available_fields, spec.notes, spec.warnings)

    return spec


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

    # 2. Separate multi-sentence criteria clauses (`where` / `having` OR sentences with `must be` / `should be` / `=`)
    criteria_parts: List[str] = []
    sentences = [s.strip() for s in re.split(r"(?<=[A-Za-z0-9'\"])\.\s+", working) if s.strip()]
    if len(sentences) > 1:
        kept_sentences: List[str] = []
        cond_sent_re = re.compile(
            r"\b(must\s+be|should\s+be|must\s+not\s+be|should\s+not\s+be|either\s+.+\s+or|contains|like|>=|<=|!=|<>|=)\b",
            re.IGNORECASE,
        )
        for idx_s, sent in enumerate(sentences):
            if idx_s > 0 and cond_sent_re.search(sent) and not re.search(r"\b(?:wise|group\s+by|summary)\b", sent, re.IGNORECASE):
                criteria_parts.append(sent.rstrip(".").strip())
            else:
                kept_sentences.append(sent)
        working = ". ".join(kept_sentences).strip()

    m_where = re.search(r"\b(?:where|having|filtered\s+by|filter\s+by)\b\s+(.+)$", working, re.IGNORECASE)
    if m_where:
        criteria_parts.insert(0, m_where.group(1).strip())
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

    # 4. Extract row dimensions — anchor `... wise` to the nearest preceding field phrase (not earlier sentences!)
    m_wise_local = re.search(
        r"\b(?:generate|show|give|get|display|create)\s+([A-Za-z0-9_]+(?:\s*(?:,|and)\s*[A-Za-z0-9_]+)?)[-\s]+wise\b",
        working,
        re.IGNORECASE,
    )
    if not m_wise_local:
        m_wise_local = re.search(r"([A-Za-z0-9_]+(?:\s*(?:,|and)\s*[A-Za-z0-9_]+)?)[-\s]+wise\b", working, re.IGNORECASE)
    if m_wise_local:
        row_zone = m_wise_local.group(1).strip()
        spec.row_fields = _find_all_fields_in_order(row_zone, lookup)
        metrics_zone = working[m_wise_local.end() :].strip(" ,:-.")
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


# ----------------- EDITABLE SQL, SUGGESTIONS & SQL -> 2x2 PIVOT SYNC -----------------
_SQL_KEYWORDS = {
    "SELECT", "FROM", "WHERE", "GROUP", "BY", "ORDER", "LIMIT", "OFFSET", "HAVING",
    "AS", "AND", "OR", "NOT", "IN", "IS", "NULL", "TRUE", "FALSE", "LIKE", "ILIKE",
    "BETWEEN", "CASE", "WHEN", "THEN", "ELSE", "END", "ASC", "DESC", "DISTINCT",
    "SUM", "COUNT", "AVG", "MEAN", "MIN", "MAX", "TRY_CAST", "CAST", "DOUBLE",
    "VARCHAR", "INTEGER", "BIGINT", "FLOAT", "COALESCE", "NULLIF", "TRIM", "UPPER",
    "LOWER", "LEFT", "RIGHT", "INNER", "JOIN", "ON", "UNION", "ALL", "WITH",
    "MASTER_DATA", "DIV_MAP", "D", "M", "ROWS", "ONLY", "ROUND",
}


def format_editable_sql(spec: NLQuerySpec, table_name: str = "master_data") -> str:
    """
    Renders clean, human-editable DuckDB SQL targeting the virtual `master_data` view
    (no 615 raw `.csv.gz` file paths cluttering the editor).
    """
    select_parts: List[str] = []
    group_parts: List[str] = []

    dims = list(spec.row_fields) + ([spec.col_field] if spec.col_field else [])
    for col in dims:
        q = quote_ident(col)
        select_parts.append(q)
        group_parts.append(q)

    used_aliases = set()
    for idx, v in enumerate(spec.value_fields):
        f_name = v["field"]
        agg = v["agg"].upper()
        label = v.get("label") or make_value_label(f_name, v["agg"])
        alias = make_sql_alias(label, idx)
        suffix = 2
        while alias.lower() in used_aliases:
            alias = f"{alias}_{suffix}"
            suffix += 1
        used_aliases.add(alias.lower())

        qf = quote_ident(f_name)
        is_num = f_name.upper() in NUMERIC_COLUMNS
        if "DISTINCT" in agg or "UNIQUE" in agg:
            expr = f"COUNT(DISTINCT NULLIF(TRIM(CAST({qf} AS VARCHAR)), ''))"
        elif "COUNT" in agg:
            expr = "COUNT(*)"
        elif "AVG" in agg or "MEAN" in agg:
            expr = f"AVG(TRY_CAST({qf} AS DOUBLE))" if is_num else "COUNT(*)"
        elif "MIN" in agg:
            expr = f"MIN(TRY_CAST({qf} AS DOUBLE))" if is_num else f"MIN({qf})"
        elif "MAX" in agg:
            expr = f"MAX(TRY_CAST({qf} AS DOUBLE))" if is_num else f"MAX({qf})"
        else:
            expr = f"SUM(TRY_CAST({qf} AS DOUBLE))" if is_num else "COUNT(*)"
        select_parts.append(f"{expr} AS {quote_ident(alias)}")

    where_parts: List[str] = []
    for f in spec.filters:
        f_name = f["field"]
        op = str(f.get("op", "=")).upper()
        val = f.get("value")
        qf = quote_ident(f_name)
        if op in {"=", "!="}:
            where_parts.append(f"{qf} {op} {escape_sql_literal(val)}")
        elif op in {"IN", "NOT IN"}:
            items = list(val) if isinstance(val, (list, tuple, set)) else [val]
            if items:
                joined = ", ".join(escape_sql_literal(x) for x in items)
                where_parts.append(f"{qf} {op} ({joined})")
            elif op == "IN":
                where_parts.append("1 = 0")
        elif op in {">=", "<=", ">", "<"}:
            where_parts.append(f"TRY_CAST({qf} AS DOUBLE) {op} {float(val):g}")
        elif op == "LIKE":
            where_parts.append(f"{qf} ILIKE {escape_sql_literal(f'%{val}%')}")
        elif op == "IS NULL":
            where_parts.append(f"({qf} IS NULL OR TRIM({qf}) = '' OR {qf} = '-')")
        elif op == "IS NOT NULL":
            where_parts.append(f"({qf} IS NOT NULL AND TRIM({qf}) != '' AND {qf} != '-')")

    if spec.custom_predicate and spec.custom_predicate.strip():
        where_parts.append(f"({spec.custom_predicate.strip()})")

    lines = [
        "SELECT",
        "    " + ",\n    ".join(select_parts or ["COUNT(*) AS \"Total_Records\""]),
        f"FROM {table_name}",
    ]
    if where_parts:
        lines.append("WHERE " + "\n  AND ".join(where_parts))
    if group_parts:
        lines.append("GROUP BY " + ", ".join(group_parts))
    if spec.limit and spec.limit > 0:
        first_metric_idx = len(group_parts) + 1 if spec.value_fields else 1
        lines.append(f"ORDER BY {first_metric_idx} DESC")
        lines.append(f"LIMIT {int(spec.limit)}")
    elif group_parts:
        lines.append("ORDER BY " + ", ".join(str(i + 1) for i in range(len(group_parts))))
    return "\n".join(lines)


def _split_top_level(text: str, delimiter: str = ",") -> List[str]:
    """Splits SQL text on delimiter outside quotes and parentheses."""
    parts: List[str] = []
    buf: List[str] = []
    depth = 0
    in_sq = False
    in_dq = False
    i = 0
    while i < len(text):
        ch = text[i]
        if ch == "'" and not in_dq:
            in_sq = not in_sq
            buf.append(ch)
        elif ch == '"' and not in_sq:
            in_dq = not in_dq
            buf.append(ch)
        elif not in_sq and not in_dq:
            if ch == "(":
                depth += 1
                buf.append(ch)
            elif ch == ")":
                depth = max(0, depth - 1)
                buf.append(ch)
            elif depth == 0 and text[i : i + len(delimiter)] == delimiter:
                parts.append("".join(buf).strip())
                buf = []
                i += len(delimiter)
                continue
            else:
                buf.append(ch)
        else:
            buf.append(ch)
        i += 1
    if buf:
        tail = "".join(buf).strip()
        if tail:
            parts.append(tail)
    return parts


def _strip_quotes(ident: str) -> str:
    s = ident.strip()
    if len(s) >= 2 and s[0] == '"' and s[-1] == '"':
        return s[1:-1].replace('""', '"')
    return s


def suggest_sql_corrections(
    sql_text: str,
    available_fields: Sequence[str],
    config: AppConfig = CONFIG,
) -> Dict[str, Any]:
    """
    Validates editable SQL and returns actionable suggestions + an optional
    one-click auto-corrected SQL string:
      {"is_safe": bool, "errors": [str], "suggestions": [str], "corrected_sql": str}
    """
    raw = str(sql_text or "").strip()
    errors: List[str] = []
    suggestions: List[str] = []
    corrected = raw

    if not raw:
        return {"is_safe": False, "errors": ["SQL query is empty."], "suggestions": [], "corrected_sql": ""}

    # Remove a harmless trailing semicolon as a suggested fix before safety check
    if corrected.endswith(";") and corrected.count(";") == 1:
        corrected = corrected[:-1].strip()
        suggestions.append("Removed trailing semicolon (';') for DuckDB subquery/parity execution.")

    ok_safe, safe_err = validate_custom_predicate(corrected)
    if not ok_safe:
        errors.append(safe_err)
        return {"is_safe": False, "errors": errors, "suggestions": suggestions, "corrected_sql": corrected}

    if not re.match(r"^(?:SELECT|WITH)\b", corrected, re.IGNORECASE):
        errors.append("Only read-only SELECT queries are allowed.")
        return {"is_safe": False, "errors": errors, "suggestions": suggestions, "corrected_sql": corrected}

    # Check unbalanced single quotes / parentheses
    stripped_no_esc = corrected.replace("''", "")
    if stripped_no_esc.count("'") % 2 != 0:
        errors.append("Unbalanced single quote (') detected in SQL.")
    if corrected.count("(") != corrected.count(")"):
        errors.append(f"Unbalanced parentheses: {corrected.count('(')} '(' vs {corrected.count(')')} ')'.")

    avail_upper = {f.upper(): f for f in available_fields}
    syn_map = {k.upper(): v for k, v in config.nl_column_synonyms.items() if v.upper() in avail_upper}

    # 1. Check FROM table reference
    m_from = re.search(r"\bFROM\s+([A-Za-z_\"][A-Za-z0-9_.\"]*)", corrected, re.IGNORECASE)
    if m_from:
        tbl = _strip_quotes(m_from.group(1))
        if tbl.lower() not in {"master_data", "div_map"} and "read_csv" not in corrected.lower():
            suggestions.append(f"Table '{tbl}' should be `master_data` (auto-fix available).")
            corrected = re.sub(
                rf"(\bFROM\s+){re.escape(m_from.group(1))}\b",
                r"\1master_data",
                corrected,
                count=1,
                flags=re.IGNORECASE,
            )

    # 2. Wrap bare SUM/AVG on numeric varchar columns in TRY_CAST(... AS DOUBLE)
    def _wrap_cast(match: re.Match[str]) -> str:
        fn = match.group(1).upper()
        inner = match.group(2).strip()
        if "TRY_CAST" in inner.upper() or "CAST(" in inner.upper() or inner == "*":
            return match.group(0)
        col_clean = _strip_quotes(inner)
        if col_clean.upper() in avail_upper and col_clean.upper() in NUMERIC_COLUMNS:
            canonical = avail_upper[col_clean.upper()]
            suggestions.append(
                f"`{fn}({canonical})` on text-loaded CSV column should use `{fn}(TRY_CAST(\"{canonical}\" AS DOUBLE))`."
            )
            return f'{fn}(TRY_CAST("{canonical}" AS DOUBLE))'
        return match.group(0)

    corrected = re.sub(
        r"\b(SUM|AVG|MIN|MAX)\s*\(\s*(\"?[A-Za-z_][A-Za-z0-9_]*\"?)\s*\)",
        _wrap_cast,
        corrected,
        flags=re.IGNORECASE,
    )

    # 3. Detect unknown / misspelled column names (double-quoted or unquoted outside single quotes)
    no_str_lits = re.sub(r"'[^']*'", "''", corrected)
    # Remove alias definitions right after AS
    no_aliases = re.sub(r'\bAS\s+"[^"]+"', "AS __ALIAS__", no_str_lits, flags=re.IGNORECASE)
    no_aliases = re.sub(r"\bAS\s+[A-Za-z_][A-Za-z0-9_]*", "AS __ALIAS__", no_aliases, flags=re.IGNORECASE)

    candidates = set(re.findall(r'"([A-Za-z_][A-Za-z0-9_]*)"', no_aliases))
    # Also scan uppercase/underscore tokens that look like column names
    for tok in re.findall(r"\b([A-Za-z][A-Za-z0-9_]{2,})\b", no_aliases):
        if "_" in tok or tok.isupper():
            if tok.upper() not in _SQL_KEYWORDS and tok != "__ALIAS__":
                candidates.add(tok)

    seen_bad = set()
    for cand in sorted(candidates):
        cu = cand.upper()
        if cu in avail_upper or cu in _SQL_KEYWORDS or cu == "__ALIAS__":
            continue
        if cu in seen_bad:
            continue
        seen_bad.add(cu)

        # Synonym match first, then fuzzy match
        replacement: Optional[str] = None
        if cu.replace("_", " ") in syn_map:
            replacement = avail_upper[syn_map[cu.replace("_", " ")].upper()]
        else:
            matches = difflib.get_close_matches(cu, list(avail_upper.keys()), n=1, cutoff=0.6)
            if matches:
                replacement = avail_upper[matches[0]]

        if replacement:
            suggestions.append(f"Unknown column `{cand}` — did you mean `{replacement}`?")
            corrected = re.sub(rf'"{re.escape(cand)}"', f'"{replacement}"', corrected)
            corrected = re.sub(rf"(?<!\")\b{re.escape(cand)}\b(?!\")", f'"{replacement}"', corrected)
        else:
            suggestions.append(f"Unknown column `{cand}` is not present in the selected dataset schema.")

    # 4. Suggest GROUP BY when aggregates and plain columns appear together without GROUP BY
    m_sel = re.search(r"^\s*SELECT\s+(.+?)\s+FROM\b", corrected, re.IGNORECASE | re.DOTALL)
    has_group_by = bool(re.search(r"\bGROUP\s+BY\b", corrected, re.IGNORECASE))
    if m_sel and not has_group_by:
        exprs = _split_top_level(m_sel.group(1), ",")
        agg_present = any(re.search(r"\b(SUM|COUNT|AVG|MIN|MAX)\s*\(", e, re.IGNORECASE) for e in exprs)
        plain_dims: List[str] = []
        for e in exprs:
            e_no_as = _split_top_level_alias(e)[0].strip()
            if not re.search(r"\b(SUM|COUNT|AVG|MIN|MAX)\s*\(", e_no_as, re.IGNORECASE):
                col_c = _strip_quotes(e_no_as)
                if col_c.upper() in avail_upper:
                    plain_dims.append(quote_ident(avail_upper[col_c.upper()]))
        if agg_present and plain_dims:
            suggestions.append(f"Missing `GROUP BY` clause — suggest adding `GROUP BY {', '.join(plain_dims)}`.")
            gb_clause = f"GROUP BY {', '.join(plain_dims)}"
            if re.search(r"\b(ORDER\s+BY|LIMIT)\b", corrected, re.IGNORECASE):
                corrected = re.sub(
                    r"(\b(?:ORDER\s+BY|LIMIT)\b)",
                    f"{gb_clause}\n\\1",
                    corrected,
                    count=1,
                    flags=re.IGNORECASE,
                )
            else:
                corrected = f"{corrected}\n{gb_clause}"

    # Deduplicate suggestions preserving order
    unique_suggestions = list(dict.fromkeys(suggestions))
    return {
        "is_safe": not errors,
        "errors": errors,
        "suggestions": unique_suggestions,
        "corrected_sql": corrected,
    }


def _split_top_level_alias(item: str) -> Tuple[str, Optional[str]]:
    """Splits `<expr> AS <alias>` only when `AS` is at parenthesis depth 0 (never inside CAST/TRY_CAST)."""
    depth = 0
    in_sq = False
    in_dq = False
    last_as: Optional[Tuple[int, int]] = None
    i = 0
    n = len(item)
    while i < n:
        ch = item[i]
        if ch == "'" and not in_dq:
            in_sq = not in_sq
        elif ch == '"' and not in_sq:
            in_dq = not in_dq
        elif not in_sq and not in_dq:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth = max(0, depth - 1)
            elif depth == 0 and item[i : i + 2].upper() == "AS":
                prev_ok = i == 0 or item[i - 1].isspace()
                next_ok = (i + 2) < n and item[i + 2].isspace()
                if prev_ok and next_ok:
                    last_as = (i, i + 2)
        i += 1
    if last_as:
        return item[: last_as[0]].strip(), item[last_as[1] :].strip()
    return item.strip(), None


def parse_sql_to_pivot_spec(
    sql_text: str,
    available_fields: Sequence[str],
) -> NLQuerySpec:
    """
    Reverse-parses a DuckDB SELECT query (generated or edited) back into an `NLQuerySpec`
    so the Excel-like 2x2 PivotTable options (FILTERS, COLUMNS, ROWS, VALUES) auto-update
    to match the SQL query.
    """
    spec = NLQuerySpec(raw_prompt="", parser_used="sql-sync")
    sql = str(sql_text or "").strip().rstrip(";").strip()
    if not sql:
        return spec

    avail_upper = {f.upper(): f for f in available_fields}

    # 1. Extract SELECT list
    m_sel = re.search(r"\bSELECT\s+(?:DISTINCT\s+)?(.+?)\s+FROM\b", sql, re.IGNORECASE | re.DOTALL)
    dim_cols: List[str] = []
    if m_sel:
        for item in _split_top_level(m_sel.group(1), ","):
            expr, _alias = _split_top_level_alias(item)
            expr_u = expr.upper()

            if re.search(r"\bCOUNT\s*\(\s*DISTINCT\b", expr_u):
                m_col = re.search(r'["]?([A-Za-z_][A-Za-z0-9_]*)["]?\s*(?:AS\s+VARCHAR|\))', expr, re.IGNORECASE)
                # Find any known column inside the expression
                found = next(
                    (avail_upper[t.upper()] for t in re.findall(r"[A-Za-z_][A-Za-z0-9_]*", expr) if t.upper() in avail_upper),
                    "ACCT_ID" if "ACCT_ID" in avail_upper else available_fields[0],
                )
                agg = "COUNT DISTINCT (Unique Values)"
                spec.value_fields.append({"field": found, "agg": agg, "label": make_value_label(found, agg)})
                continue

            m_fn = re.match(r"^(SUM|COUNT|AVG|MEAN|MIN|MAX)\s*\((.+)\)$", expr, re.IGNORECASE | re.DOTALL)
            if m_fn:
                fn = m_fn.group(1).upper()
                inner = m_fn.group(2).strip()
                agg_map = {
                    "SUM": "SUM",
                    "COUNT": "COUNT (Records)",
                    "AVG": "AVERAGE (Mean)",
                    "MEAN": "AVERAGE (Mean)",
                    "MIN": "MIN",
                    "MAX": "MAX",
                }
                agg = agg_map[fn]
                if inner == "*":
                    f_col = "ACCT_ID" if "ACCT_ID" in avail_upper else available_fields[0]
                else:
                    f_col = next(
                        (avail_upper[t.upper()] for t in re.findall(r"[A-Za-z_][A-Za-z0-9_]*", inner) if t.upper() in avail_upper),
                        "ACCT_ID" if "ACCT_ID" in avail_upper else available_fields[0],
                    )
                spec.value_fields.append({"field": f_col, "agg": agg, "label": make_value_label(f_col, agg)})
                continue

            # Plain dimension column
            clean_col = _strip_quotes(expr).split(".")[-1].strip()
            if clean_col.upper() in avail_upper:
                canon = avail_upper[clean_col.upper()]
                if canon not in dim_cols:
                    dim_cols.append(canon)

    # 2. Extract GROUP BY columns (authoritative for grouping dimensions)
    m_gb = re.search(
        r"\bGROUP\s+BY\s+(.+?)(?=\bHAVING\b|\bORDER\s+BY\b|\bLIMIT\b|$)",
        sql,
        re.IGNORECASE | re.DOTALL,
    )
    if m_gb:
        gb_cols: List[str] = []
        for g_item in _split_top_level(m_gb.group(1), ","):
            g_clean = _strip_quotes(g_item).split(".")[-1].strip()
            if g_clean.isdigit():
                idx = int(g_clean) - 1
                if 0 <= idx < len(dim_cols):
                    col_ref = dim_cols[idx]
                    if col_ref not in gb_cols:
                        gb_cols.append(col_ref)
            elif g_clean.upper() in avail_upper:
                canon = avail_upper[g_clean.upper()]
                if canon not in gb_cols:
                    gb_cols.append(canon)
        if gb_cols:
            dim_cols = gb_cols

    spec.row_fields = dim_cols

    # 3. Extract WHERE filters
    m_wh = re.search(
        r"\bWHERE\s+(.+?)(?=\bGROUP\s+BY\b|\bHAVING\b|\bORDER\s+BY\b|\bLIMIT\b|$)",
        sql,
        re.IGNORECASE | re.DOTALL,
    )
    if m_wh:
        raw_where = m_wh.group(1).strip()
        # Split top-level AND clauses
        conds = re.split(r"\s+AND\s+", raw_where, flags=re.IGNORECASE)
        unparsed_parts: List[str] = []
        for cond in conds:
            c = cond.strip()
            if not c:
                continue
            # TRY_CAST("COL" AS DOUBLE) op num
            m_cast = re.match(
                r'^(?:TRY_)?CAST\s*\(\s*"?([A-Za-z_][A-Za-z0-9_]*)"?\s+AS\s+\w+\s*\)\s*(>=|<=|!=|<>|>|<|=)\s*(-?[\d.,]+)$',
                c,
                re.IGNORECASE,
            )
            if m_cast and m_cast.group(1).upper() in avail_upper:
                col_c = avail_upper[m_cast.group(1).upper()]
                op = "!=" if m_cast.group(2) == "<>" else m_cast.group(2)
                spec.filters.append({"field": col_c, "op": op, "value": float(m_cast.group(3).replace(",", ""))})
                continue
            # "COL" IN ('A', 'B')
            m_in = re.match(
                r'^"?([A-Za-z_][A-Za-z0-9_]*)"?\s+(NOT\s+IN|IN)\s*\((.+)\)$',
                c,
                re.IGNORECASE,
            )
            if m_in and m_in.group(1).upper() in avail_upper:
                col_c = avail_upper[m_in.group(1).upper()]
                op = "NOT IN" if "NOT" in m_in.group(2).upper() else "IN"
                items = [x.strip().strip("'\"") for x in _split_top_level(m_in.group(3), ",") if x.strip()]
                spec.filters.append({"field": col_c, "op": op, "value": items})
                continue
            # "COL" = 'VAL' / != / ILIKE
            m_eq = re.match(
                r'^"?([A-Za-z_][A-Za-z0-9_]*)"?\s*(ILIKE|LIKE|!=|<>|=)\s*\'([^\']*)\'$',
                c,
                re.IGNORECASE,
            )
            if m_eq and m_eq.group(1).upper() in avail_upper:
                col_c = avail_upper[m_eq.group(1).upper()]
                raw_op = m_eq.group(2).upper()
                val = m_eq.group(3)
                if "LIKE" in raw_op:
                    spec.filters.append({"field": col_c, "op": "LIKE", "value": val.strip("%")})
                else:
                    spec.filters.append({"field": col_c, "op": "!=" if raw_op == "<>" else raw_op, "value": val})
                continue
            # "COL" >= num (unwrapped)
            m_num = re.match(
                r'^"?([A-Za-z_][A-Za-z0-9_]*)"?\s*(>=|<=|!=|<>|>|<|=)\s*(-?[\d.,]+)$',
                c,
                re.IGNORECASE,
            )
            if m_num and m_num.group(1).upper() in avail_upper:
                col_c = avail_upper[m_num.group(1).upper()]
                op = "!=" if m_num.group(2) == "<>" else m_num.group(2)
                spec.filters.append({"field": col_c, "op": op, "value": float(m_num.group(3).replace(",", ""))})
                continue
            # IS NULL / blank pattern
            m_null = re.search(r'"?([A-Za-z_][A-Za-z0-9_]*)"?\s+IS\s+(NOT\s+)?NULL', c, re.IGNORECASE)
            if m_null and m_null.group(1).upper() in avail_upper:
                col_c = avail_upper[m_null.group(1).upper()]
                spec.filters.append({"field": col_c, "op": "IS NOT NULL" if m_null.group(2) else "IS NULL", "value": ""})
                continue
            unparsed_parts.append(c)

        if unparsed_parts:
            spec.custom_predicate = " AND ".join(unparsed_parts)

    # 4. Extract LIMIT
    m_lim = re.search(r"\bLIMIT\s+(\d+)\b", sql, re.IGNORECASE)
    if m_lim:
        spec.limit = max(1, int(m_lim.group(1)))

    spec.notes = [
        *([f"Row groups: {', '.join(spec.row_fields)}"] if spec.row_fields else []),
        *(["Metrics: " + ", ".join(v["label"] for v in spec.value_fields)] if spec.value_fields else []),
        *(f"Filter: {f['field']} {f['op']} {f['value']}" for f in spec.filters),
    ]
    return spec
