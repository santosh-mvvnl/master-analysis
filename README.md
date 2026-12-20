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
- **Rule #15 — Mandatory Interactive Folder / File Selection:** Neither the portal nor standalone CLI silently auto-imports hard-coded paths. The portal asks you to browse/enter and confirm the data folder and optional mapping workbook before loading; the standalone CLI opens native OS dialogs (with CMD fallback when headless or `--no-gui`), supports explicit `--input` / `--mapping` / `--no-mapping` flags for automation, validates paths, handles cancellation cleanly, and prints an audit summary before querying.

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
# Default summary + tiered detailed list export into ./output
python master_analysis_standalone.py --discom KESCO --limit-files 2

# Natural Language -> Auto SQL -> Summary (.xlsx with hyperlink) + Detail List
python master_analysis_standalone.py ^
  --input "D:\Master Data\102026" ^
  --ask "DISCOM and SUPPLY_TYPE wise count of consumers, total billed amount where load >= 5 and OPR_FLG is Y and billing cycle is MRI or HV" ^
  --format auto

# Custom Excel-style pivot + filters + format control
python master_analysis_standalone.py ^
  --input "D:\Master Data\102026" ^
  --discom KESCO,MVVNL ^
  --rows DISCOM,SUPPLY_TYPE ^
  --col LOAD_UNIT ^
  --values "ACCT_ID:COUNT,BILLED_AMOUNT:SUM" ^
  --filter "OPR_FLG=Y" ^
  --filter "BILL_CYC_CD=MRI,HV" ^
  --format auto
```

### 3. Run Automated Tests
```powershell
python -m pytest -v
```

---

## Project Structure
- `config.py` — Centralized env-overridable configuration, dynamic system resource sizing, NL synonyms & optional LLM settings
- `master_schema.py` — Dynamic DuckDB schema discovery, taxonomy & config-driven division mapping
- `duckdb_pivot_engine.py` — Parameterized DuckDB pivot/detail SQL, dynamic batching/spilling, cascading distinct lookups, parity checks, Indian formatter, tiered export engine & Rule #15 path pickers
- `nl_query_builder.py` — Natural language → Pivot Spec / SQL translator (offline deterministic default + optional opt-in LLM endpoint sending schema only)
- `download_server.py` — Localhost-bound (`127.0.0.1`) opaque-token download server streaming exact 1:1 parity detail lists on hyperlink click
- `portal.py` — Streamlit enterprise UI with Rule #15 source gate, Natural Language Query panel, 2x2 Excel PivotTable Fields, Rule #7 AutoFilters, Chart, and clickable download hyperlinks
- `master_analysis_standalone.py` — Self-contained, portable Windows CMD script with `--ask` NL support & embedded Excel hyperlinks
- `tests/test_master_analysis.py` — Automated pytest validation suite
