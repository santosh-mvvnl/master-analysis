# UPPCL Master Billing Dynamic Pivot Analytics Portal

[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![Streamlit](https://img.shields.io/badge/Streamlit-1.40%2B-red.svg)](https://streamlit.io/)
[![DuckDB](https://img.shields.io/badge/DuckDB-Vectorized%20SQL-yellow.svg)](https://duckdb.org/)
[![Data Policy](https://img.shields.io/badge/Data%20Policy-Pure%20Authentic%20Portal%20Data-brightgreen.svg)]()

## Overview
Interactive, Excel-style **2x2 PivotTable Analytics Portal** directly querying authentic UPPCL master billing registers (`D:\Master Data\102026`, 615 compressed `.csv.gz` division files, dynamically discovered columns) using **DuckDB** as the default analytical engine.

---

## Global Standards Compliance (`global.md` Rules 1–15)
- **Rule #4 — Zero Synthetic Data:** Dynamic authentic values only from DuckDB; missing/absent fields render as `"-"` (zero placeholder options or defaults).
- **Rule #6 — 1:1 Summary-to-Detail Parity:** Live `SQL COUNT(*)` reconciliation (`[PARITY OK]` / `[PARITY MISMATCH]`) and drill-down record-level exports preserving every active filter.
- **Rule #7 & #12 — Excel AutoFilter Semantics & Cascading Filters:** Popover dropdowns with permanent top search box, unchecked-on-search default, `(Select All Search Results)`, `Add current selection to filter`, persistent committed-base snapshot, independent-exclusion DuckDB distinct lookups with caching, and dedicated **Reset All Filters**.
- **Rule #8 — Indian Number Formatting:** Centralized `format_in()` and `format_metric_value()` across KPI cards, tables, charts, tooltips, and Excel exports (`1,00,000`, `₹ Cr`; `0` decimals for counts, `2` decimals for amounts/loads).
- **Rule #9 — Configuration-Driven & Parameterized SQL:** Central [config.py](config.py) with env-var / JSON overrides, dynamic schema discovery (`discover_master_columns()`), safe identifier quoting, parameterized `?` filter bindings, and read-only validation on optional custom predicates.
- **Rule #10 — Automated Tests & Logging:** `tests/test_master_analysis.py` covering formatting, SQL safety, empty/null/duplicate/apostrophe cases, cascading filters, multi-metric 2D pivots, parity verification, tiered exports, dynamic batching, Rule #15 interactive pickers/validators, and standalone CLI execution.
- **Rule #13 — Portable Standalone CMD Script:** Self-contained `master_analysis_standalone.py` exporting both **Summary** (`.xlsx`) and **Detailed List** files with `--format auto|xlsx|csv|csv.gz`, auto-format thresholds (`AUTO_EXCEL_MAX_ROWS = 100_000`, `AUTO_EXCEL_MAX_CELLS = 5_000_000`), native DuckDB `COPY` CSV/CSV.GZ, and tiered styled vs. streaming `openpyxl(write_only=True)` Excel exports.
- **Rule #14 & 14.12 — DuckDB Default Engine & Dynamic Host Sizing:** Multi-threaded vectorized SQL directly over compressed `.csv.gz` master registers with runtime-calculated `memory_limit`, `threads`, and `max_temp_directory_size` from host RAM/CPU/disk, explicit `temp_directory` spilling, `enable_external_file_cache = false`, `union_by_name` mismatch fallback, and RAM-scaled batched execution.
- **Rule #15 — Mandatory Interactive Input Selection & 3-Option Optional Parquet Cache:** Neither the portal nor standalone CLI silently auto-imports hard-coded paths. Immediately after validating the selected folder and optional mapping workbook, both present **3 ordered choices** (+ Cancel): **Option 1: Continue Without Parquet** *(first & default-highlighted)*, **Option 2: Build / Refresh Parquet Files** (`<source_dir>/Parquet/` with ZSTD compression, atomic `.tmp` replacement, and incremental manifest refresh), and **Option 3: Use Existing Parquet Files** (manifest-validated; never silently falls back to Option 1). Supports `--input`, `--mapping`, `--no-mapping`, `--no-cache`, `--build-cache`, and `--use-cache`.
- **Additional Analytics Features:**
  - **Antigravity-Style Conversational SQL Agent:** Replaced the PivotTable Fields builder and 4-box inputs with a single chat prompt box (`st.chat_input` + `You >` in standalone CMD). The agent clarifies ambiguities (`LOAD` vs `LOAD_KW`, lowercase flags, column typos), supports multi-turn refinements (`add total outstanding`, `filter only KESCO`, `group by division`, `split by CON_STATUS`, `top 10`), shows editable Draft DuckDB SQL with suggestive corrections, and executes only on final submission (**Run Final SQL** / `run`). Works offline out-of-the-box and optionally upgrades to **OpenAI** (`OPENAI_API_KEY` / `NL_LLM_API_KEY`, default) with **Google Gemini** (`GEMINI_API_KEY`) and **Local Ollama** (`OLLAMA_BASE_URL`) selectable via dropdown, sending schema column names and small non-PII format samples only.
  - **Derived Billing Columns & KPIs:** `LOAD_KW` (matching MRI Analysis `CEIL` conversion), config-driven `ARREAR_BUCKET`, `% Share of Consumers`, `Collection Efficiency (%)`, `Avg Dues per Consumer`, and `Avg Load (KW)`.
  - **Case-Insensitive Filtering Toggle** (`--case-insensitive` / sidebar checkbox), **Saved Queries / Presets & History** (`--preset`, `--save-preset`), **Direct Read-Only SQL Mode** (`--sql` / `--sql-file`), **Data Quality Audit** (`--audit` + portal tab), **Month-over-Month (MoM) Comparison** (`--compare-input` + portal tab), **Empty 0-row CSV/CSV.GZ skipping**, **single-pass consumer-wise `.csv` hyperlink downloads**, **configurable download bind host/base URL**, and **`.meta.json` + `Export Audit` Excel trail**.

---

## Quick Start

### 1. Launch Interactive Portal
Double-click `run_portal.bat`, or run:
```powershell
python -m streamlit run portal.py
```
Opens at `http://localhost:8502`.

### 2. Run Standalone CLI Script (Rule #13)
```powershell
# Interactive guided mode (folder -> mapping -> 3-option Parquet -> 4-field NL -> CMD summary -> NL CSV list download)
python master_analysis_standalone.py

# Use original source data without Parquet + Natural Language -> Summary (.csv/.xlsx) + consumer-wise CSV list
python master_analysis_standalone.py ^
  --input "D:\Master Data\112026" --no-cache ^
  --ask "DISCOM wise count of consumers where load kw >= 5 and OPR_FLG is Y and billing cycle is MRI or HV"

# Build / refresh <source_dir>/Parquet/ cache once, then query fast with --use-cache
python master_analysis_standalone.py --input "D:\Master Data\112026" --build-cache --audit
python master_analysis_standalone.py --input "D:\Master Data\112026" --use-cache --compare-input "D:\Master Data\102026"

# Run the Option A 5-stage deterministic billing workflow (OpenAI default, offline fallback if no key)
python master_analysis_standalone.py --input "D:\Master Data\112026" --no-cache --workflow "Prepare the November 2026 Billing Performance Report for all DISCOMs."
python master_analysis_standalone.py --input "D:\Master Data\112026" --use-cache --compare-input "D:\Master Data\102026" --workflow "Compare October and November 2026 billing performance."
python master_analysis_standalone.py --input "D:\Master Data\112026" --no-cache --resume <TASK_ID> --approve-send --approved-by "Executive"

# Direct read-only SQL file + case-insensitive filters + preset save/load
python master_analysis_standalone.py --input "D:\Master Data\112026" --use-cache --sql-file query.sql
python master_analysis_standalone.py --input "D:\Master Data\112026" --no-cache --case-insensitive --preset "MRI High Load"
```

### 3. Run Automated Tests
```powershell
python -m pytest -v
```

---

## Project Structure
- `config.py` — Centralized env-overridable configuration, dynamic system resource sizing, arrear buckets, Parquet & download server settings, NL synonyms & optional LLM settings
- `master_schema.py` — Dynamic DuckDB schema discovery (CSV/CSV.GZ & Parquet), taxonomy, derived columns (`LOAD_KW`, `ARREAR_BUCKET`) & config-driven division mapping
- `parquet_cache.py` — Rule #15 3-option Parquet cache engine (`<source_dir>/Parquet/`, `manifest.json`, atomic ZSTD conversion, incremental refresh, validation)
- `analytics_extras.py` — Saved queries/presets & history, derived billing KPIs, Data Quality Audit, MoM comparison, CSV size estimator & `.meta.json` / `Export Audit` sheet helpers
- `duckdb_pivot_engine.py` — Parameterized DuckDB pivot/detail SQL (CSV & Parquet unified), dynamic batching/spilling, case-insensitive filters, cascading distinct lookups, parity checks, Indian formatter, tiered export engine & Rule #15 path pickers
- `nl_query_builder.py` — 4-field structured & free-text NL → Pivot Spec / editable SQL translator with suggestive corrections & round-trip sync
- `download_server.py` — Configurable bind-host (`127.0.0.1` default) opaque-token download server streaming single-pass 1:1 parity consumer-wise `.csv` lists on hyperlink click
- `sql_agent.py` — Antigravity-style multi-turn conversational SQL Agent (OpenAI default, with Gemini & Local Ollama dropdown options + offline schema-aware fallback, plus `extract_task_intent()` & `draft_executive_summary()`)
- `config_modules/` — Configurable `business_rules.py` and authorized `recipients.py` (zero invented emails)
- `models/` — Pydantic v2 contracts (`task_models.py`, `result_models.py`) for stage handoffs & checkpoints
- `pipeline/` — Deterministic orchestrator (`workflow_runner.py`), 5 modular stages (`stage_import.py`, `stage_processing.py`, `stage_analytics.py`, `stage_reporting.py`, `stage_communication.py`), and Streamlit panel (`ui_panel.py`)
- `reporting/excel_templates.py` — 9–11 sheet Consolidated UPPCL, DISCOM-wise & Division-wise Excel workbook builders (Indian formatting, AutoFilter, totals, XML sanitization)
- `communication/email_service.py` — Authorized SMTP transport enforcing human approval gate & attachment size caps
- `utils/workflow_logger.py` — Rotating `.log` + `.jsonl` audit logger and atomic checkpoint persistence
- `portal.py` — Streamlit enterprise UI with Rule #15 source & 3-option Parquet gates, Conversational SQL Agent chat box, editable Draft SQL, Saved Queries, Value Peek, Result Table/Chart/Export, Data Quality Audit & MoM Comparison tabs
- `master_analysis_standalone.py` — Self-contained, portable Windows CMD script synchronized with all portal rules & features
- `tests/test_master_analysis.py` — Automated pytest validation suite
