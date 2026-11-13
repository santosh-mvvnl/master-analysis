# UPPCL Master Billing Dynamic Pivot Analytics Portal

[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![Streamlit](https://img.shields.io/badge/Streamlit-1.40%2B-red.svg)](https://streamlit.io/)
[![DuckDB](https://img.shields.io/badge/DuckDB-Vectorized%20SQL-yellow.svg)](https://duckdb.org/)
[![Data Policy](https://img.shields.io/badge/Data%20Policy-Pure%20Authentic%20Portal%20Data-brightgreen.svg)]()

## 📌 Project Overview
The **UPPCL Master Billing Dynamic Pivot Analytics Portal** provides an interactive, high-performance pivot table engine modeled on **Microsoft Excel Pivot Tables**. It directly queries the complete October 2026 master billing registers across Uttar Pradesh electricity distribution companies (**DVVNL**, **KESCO**, **MVVNL**, **PuVVNL**, and **PVVNL**).

### Core Features
- **All 155 Master Data Columns Enabled:** Every raw column from `D:\Master Data\102026` is available for dynamic selection across Row Labels, Column Cross-Tabulation, Value Metrics, and AutoFilters.
- **Authoritative Administrative Hierarchy:** Automatically joins division codes with `D:\Division Name Mapping\UPPCL Division Code Mapping.xlsx` to expose `DISCOM`, `ZONE_NAME`, `CIRCLE_NAME`, `DIVISION_NAME`, and `DISTRICT`.
- **Vectorized Streaming SQL with DuckDB:** Queries compressed `.csv.gz` files in parallel across 16 CPU threads, eliminating RAM constraints and memory crashes.
- **Excel AutoFilter Semantics (Rule #7):** Integrated popover AutoFilters with top search box, `(Select All Search Results)`, and `Add current selection to filter` checkboxes.
- **Indian Number Formatting (Rule #8):** Compliant Indian comma grouping (`1,00,000`, `₹ Cr`) displayed across all metrics and summary cards.
- **Formatted Microsoft Excel (.xlsx) Export:** Native formatted `.xlsx` export with dark navy headers, bold Grand Total rows, auto-fitted columns, and numeric formatting.
- **Strict Zero Synthetic Data Policy (Rule #4):** 100% authentic source portal data; zero synthetic, mock, or placeholder values.

---

## 🚀 Quick Start Guide

### 1. Launch the Interactive Portal
Double-click:
```powershell
run_portal.bat
```
Or run from PowerShell:
```powershell
python -m streamlit run portal.py
```
The portal opens in your browser at `http://localhost:8502`.

---

## 📊 Quick-Start Pivot Presets
The portal includes pre-configured 1-click pivot table presets:
1. **DISCOM & Division Hierarchy Summary:** `DISCOM` $\rightarrow$ `ZONE` $\rightarrow$ `CIRCLE` $\rightarrow$ `DIVISION` breakdown of Consumer Counts, Total Load, Billed Amounts, Realized Payments, and Total Outstanding Dues.
2. **Tariff (Supply Type) vs Load Unit Matrix:** Cross-tabulation of Tariff Supply Types against Load Units (`KW`, `KVA`, `BHP`).
3. **Metering Quality & Billing Cycle Audit:** Cross-tabulation of Billing Cycles (`MRI`, `HV`, `MD01`, `SBM`) against Meter Status (`Normal`, `Defective`, `IDF`, `ADF`).
4. **Connection Status vs Operational Flag:** Cross-tabulation of consumer connection status (`In Service`, `TD`, `PD`) against operational status (`OPR_FLG = 'Y' / 'N'`).
5. **High-Load (>=5 kW) MRI & HV Realization:** Focuses on high-load connections and payment realization.

---

## 🔒 Zero Synthetic Data Policy
All metrics strictly reflect authentic master billing data from Uttar Pradesh distribution utilities joined with authoritative division mapping. Zero synthetic data generated.
