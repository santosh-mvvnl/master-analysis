---
trigger: always_on
description: Universal Agent Rules & Global Development Standards for All Projects
---

# Universal Agent Rules & Global Development Standards

These rules are universally active and must be treated as mandatory development standards applied to all existing and future projects, modules, dashboards, reports, summaries, automation scrapers, and data-driven applications.

---

## Part 1: Universal Operational Rules

### 1. Mandatory Confirmation Before Codebase Changes
- Whenever the user sends a prompt, **always ask whether a codebase change is to be done or not** before creating, modifying, or deleting any files in the codebase.
- Do not modify project files until the user explicitly confirms that codebase changes are allowed for that request.

### 2. Automatic Git Add, Commit, and Push After Approved Changes
- Whenever a codebase change is approved by the user and applied, **immediately run the Git commands to stage, commit, and push the changes to GitHub** (when the project is a Git repository with a configured remote):
  1. `git add -A` (respecting `.gitignore` so secrets/local databases are never staged)
  2. `git commit -m "<concise descriptive commit message>"`
  3. `git push`

### 3. Mandatory Structured Response Sections
In every response addressing user prompts, issues, or implementation tasks, **always list out the following 6 sections**:
1. **Assumptions Made:** Always list out any assumptions you have made (or explicitly state `None` if no assumptions were made).
2. **Root Cause of Issue(s):** Always list out the root cause of any issue raised (or state `N/A — Feature / Configuration Request` when no defect is raised).
3. **Corrective Measures Taken:** Always list out the corrective measures taken (or proposed) to resolve the issues.
4. **Commands Executed:** Always list out the commands you have run.
5. **Important Functions, Packages, and Drivers Used:** Always list out the important functions, packages, drivers, and modules used in the codebase.
6. **Important Instructions for the User:** Always list out the important instructions for the user.

### 4. Strict Zero Synthetic Data Policy (Pure Authentic Portal Data)
- Complete prohibition of synthetic, mock, formula-derived, or placeholder data generation across all project layers, scrapers, automation drivers, controllers, APIs, and database storage.
- Never invent dummy names, artificial applicant identities, fake emails, synthetic phone numbers, mock receipts, fake meter serials, artificial objections, or arbitrary status defaults.
- All dashboard metrics, stage pendency breakdowns, administrative unit allocations, and application-wise dossiers must strictly reflect authentic source portal reports and authoritative datasets.
- When an individual data field, attribute, or subsection is genuinely absent or not published on the actual source portal, the system must strictly render `"-"`, empty lists, or clean informative notices ("Not Available on Portal") rather than fabricating placeholder records.
- 100% summary-to-list count parity must always be preserved through authentic source aggregation and verified upstream reconciliation.

### 5. Automatic Synchronization of Global Rules to `antigravity-rules` GitHub Repository
- Whenever any rule is created, updated, or removed in `global.md`:
  1. Immediately apply the modification to the local configuration (`~/.gemini/config/rules/global.md`) and the active project workspace (`.gemini/rules/global.md`).
  2. Synchronize the updated `global.md` to the central GitHub repository (`https://github.com/santosh-mvvnl/antigravity-rules.git`).
  3. Update the repository `README.md` to reflect the latest rule additions, descriptions, and summary checklists.
  4. Immediately execute the Git workflow (`git add -A`, `git commit -m "docs: Update global rules and README"`, `git push origin main`) to ensure all machines cloning or pulling from the repository stay synchronized.

---

## Part 2: Global Development & Data Standards

### 6. Summary Hyperlinks and Strict 1:1 Data Parity
Whenever a summary, dashboard, KPI card, aggregate table, or analytical report displays a numerical value representing a count of consumers, applications, accounts, records, or other entities:
- Make every displayed summary value clickable and link it to the corresponding detailed record list.
- Clicking a summary value must open or download the exact set of source records contributing to that value, with all applicable filters preserved.
- Enforce strict **1:1 count parity** between the displayed summary value and the number of corresponding detail rows in the linked or downloaded file.
- For example, if a summary cell displays `1,250`, the corresponding Excel or CSV file must contain exactly 1,250 qualifying data rows, excluding the header row.
- Ensure that summary aggregation and detail extraction use the same source data, filter conditions, business rules, status definitions, and date ranges.
- Prevent duplicate records, missing records, inconsistent joins, incorrect grouping, stale cached results, and mismatched filters from causing discrepancies.
- Where a summary represents distinct consumers or accounts, apply the same distinct-counting logic when generating the detailed file.
- For multi-dimensional summaries, preserve all applicable dimensions and filters when opening the corresponding detail list.
- Validate count parity programmatically before presenting or downloading the results. If validation fails, identify and log the discrepancy instead of silently presenting inconsistent data.
- **Mandatory acceptance criterion:** Every clickable summary count must reconcile exactly with the number of qualifying data rows in its corresponding downloaded file.

### 7. Contextual Dropdown Filters with Checkboxes Above Summaries (Excel AutoFilter Semantics)
Whenever a summary or dashboard is generated from source data, analyze the source schema and provide relevant multi-select dropdown filters with checkboxes above the summary.
- **Adjacent Checkboxes:** Display individual checkboxes positioned immediately adjacent to each option in the dropdown list, allowing users to explicitly select or unselect individual items.
- **Default State — All Checked:** Default to all options checked (`value=True`) so the complete dataset is presented initially upon loading, with instant capabilities to select all, clear all, or toggle individual items.
- **Top Search Box (Excel AutoFilter Style):** Position a dedicated search text input box permanently at the very top of each filter popover/dropdown, enabling instantaneous real-time filtering across long option lists.
- **Manual Search Selection with Explicit Add-to-Filter Branching:** When a search term is entered or re-entered, the newly matching options and `(Select All Search Results)` must NOT be auto-checked (presented unchecked by default). The user explicitly selects which search items to apply:
  - If search items are selected while `Add current selection to filter` is unchecked (default): The filter isolates strictly to the newly selected search items, replacing previous selections.
  - If search items are selected while `Add current selection to filter` is checked: The filter seamlessly merges the previous search results with the newly selected search items.
- **`(Select All Search Results)` Checkbox:** When text is entered in the search box, dynamically present a `(Select All Search Results)` master checkbox displaying the count of matching items to select or deselect all search matches in a single click.
- **`Add current selection to filter` Checkbox (Incremental Search Merge):** When searching, provide an `Add current selection to filter` checkbox:
  - If unchecked (default — matching Microsoft Excel AutoFilter standard): Selecting search results isolates them, replacing previous selections with only the searched items and immediately updating filter counts to strictly the search results.
  - If checked: Selecting search results adds the new matching items together with previous search results without unchecking non-matching items outside the search.
- **Persistent Committed Base Snapshot:** The filter engine must maintain a persistent base selection snapshot capturing the active selections before a search query begins. When `Add current selection to filter` is checked, the engine dynamically merges the committed base with the new matching search results without losing prior searches across multiple consecutive search entries.
- **`(Select All)` Checkbox When Search is Empty:** When the search input is empty, display a master `(Select All)` checkbox showing the total available items in scope, automatically checking when all items are selected and unchecking if any item is deselected.
- **Pure Master Checkbox Bulk Selection (Exact Excel AutoFilter Mechanics):** Selection and deselection across all items or search results are driven purely and exclusively via the master checkboxes without push buttons inside dropdowns. Clicking `(Select All)` toggles all available options; clicking `(Select All Search Results)` toggles all matching items.
- **Independent Filter State Isolation:** Master checkboxes and search toggles within an individual dropdown must operate strictly and exclusively on that dropdown's options, and must never reset, clear, or invalidate selections made in any other filter. Global reset across all filters is exclusively reserved for the dedicated "Reset All Filters" action button.
- **Persistent User Choice Memory:** Retain checked/unchecked user choices across upstream filter toggles and search queries without losing state.
- **Dynamic & Distinct Options:** Populate dropdown checkbox options dynamically from actual available source data, using distinct, valid values.
- **Contextual Discovery:** Identify important business dimensions that meaningfully segment the summary, such as DISCOM, zone, circle, division, subdivision, consumer category, supply type, application status, connection status, date range, vendor, or scheme.
- **Omni-Directional & Multi-Dimensional Cross-Filtering (Universal Cascading):** Provide full bidirectional and cross-dimensional filtering across all available filter dimensions (including administrative hierarchy like DISCOM, Zone, Circle, Division, and consumer attributes like Load Category, Supply Type, Connection Status). When any filter is narrowed by the user:
  - Downstream administrative entities narrow to matching children.
  - Upstream administrative entities narrow to matching parent entities (e.g. selecting `EDD Ayodhya` narrows Circle strictly to `EDC Ayodhya`, Zone strictly to `AYODHYA`, and DISCOM strictly to `MVVNL`).
  - Consumer attribute options dynamically narrow to only those attributes that actually exist within the active filtered scope (e.g. selecting a Division narrows Supply Types and Connection Statuses to only those present in that Division; selecting a rare high-voltage tariff narrows the administrative hierarchy to show only the Divisions, Circles, Zones, and DISCOMs where those consumers exist).
- **Consistent Filter Propagation:** Apply the set of checked values consistently across summaries, charts, KPI cards, detailed record lists, and downloaded CSV/Excel files.
- **Retention on Click:** Ensure that clicking any summary value retains the active combination of checked filters and opens/downloads only the records matching those checked criteria.
- **Safe Value Handling:** Safely handle null, blank, duplicate, and unexpected source values without throwing errors.
- **Mandatory acceptance criterion:** The summary, its clickable details, and its downloaded file must always reflect the exact set of active checkbox selections made in the dropdown filters, supporting full Excel-style search-and-select ergonomics.

### 8. Indian Number Formatting
Use the Indian numbering system for displaying all numerical values throughout the application, including summaries, KPI cards, tables, charts, tooltips, reports, downloadable presentation summaries, and other user-facing outputs.
- Use Indian comma grouping for whole numbers: `1,000`, `10,000`, `1,00,000`, `10,00,000`, and `1,00,000,000`.
- Apply the same convention consistently to currency amounts, consumer counts, application counts, energy values, and other applicable numerical quantities.
- Use the appropriate precision and decimal places for the data type.
- Keep the underlying numeric values unchanged. Formatting must not convert numbers into strings in a way that breaks calculations, sorting, filtering, aggregation, or exports.
- Apply formatting through reusable, centralized utility functions rather than implementing separate formatting logic in individual components.
- Use locale-aware formatting, such as `en-IN` where supported by the technology stack.
- **Mandatory acceptance criterion:** Every user-facing numerical display follows Indian comma grouping consistently, without affecting calculations or data integrity.

### 9. Avoid Hard-Coding and Build Generalized, Configurable Solutions
Avoid hard-coding business rules, data values, filters, labels, status mappings, column names, file paths, API endpoints, database connection details, thresholds, or project-specific assumptions directly into application logic.
- Build reusable, modular, configuration-driven code that can accommodate future changes with minimal code modifications.
- Keep business rules, status mappings, configurable thresholds, display labels, column mappings, and other changeable settings in appropriate configuration files, environment variables, database tables, or administrative settings.
- Discover and validate source-data schemas wherever feasible rather than assuming fixed column positions or inflexible source formats.
- Use parameterized database queries and secure configuration management. Never hard-code passwords, API keys, tokens, or other secrets.
- Create reusable components, services, utility functions, and shared modules for common functionality.
- Avoid duplicating logic across pages, reports, dashboards, or projects. Reuse existing components and services when appropriate.
- Design for variations in source columns, new categories, additional filters, changed business rules, increased data volumes, and future integrations.
- Use explicit configuration and validation when automatic schema discovery would be unsafe or ambiguous.
- Maintain backward compatibility where feasible and avoid unnecessary changes to unrelated functionality.
- Do not over-engineer. Generalization must improve maintainability, reliability, and change accommodation without compromising readability or performance.
- **Mandatory acceptance criterion:** A reasonable change in business rules, source columns, categories, thresholds, or configuration should not require rewriting multiple unrelated code modules.

### 10. Validation, Testing, and Regression Prevention
Apply the following checks whenever implementing or modifying a summary, dashboard, report, filter, or data-processing module:
1. Verify that summary aggregation is consistent with the source data.
2. Verify exact count parity between every clickable summary count and its corresponding detail file.
3. Verify that all active filters are applied consistently across summaries, charts, detail views, and exports.
4. Verify Indian number formatting across all user-facing numerical displays.
5. Test empty datasets, null values, duplicate records, unexpected categories, and boundary cases.
6. Check that changes do not break existing features or unrelated modules.
7. Log validation failures with sufficient diagnostic information to support troubleshooting.
8. Add or update automated tests for important business rules and data reconciliation logic.

### 11. Mandatory Working Procedure & Scope/Priority
Before modifying any project:
- Inspect the existing project structure, `global.md`, relevant source code, data schema, existing configurations, and current business logic.
- Reuse existing architecture and utilities where suitable.
- Identify all affected modules and potential regression risks before making changes.

After implementation:
- Run the available automated tests and relevant validation checks.
- Verify summary-to-detail reconciliation using actual test data or representative source data.
- Confirm that filters and exports behave consistently.
- Report the files modified, the rules implemented, the tests performed, and any unresolved issues.

### 12. High-Performance Omnidirectional Cascading Filters on Large Datasets
Implement omnidirectional cascading filters without compromising performance on large datasets.
- **Filter Architecture Inspection:** Inspect the existing filter architecture and identify every operation that scans records, recalculates distinct values, updates counts, or re-renders the table after a filter change.
- **Preserve Omnidirectional Cascading Behavior:** Changing any filter must update the available options in the other filters according to the active filter criteria. Do not break the existing filter-selection, search, checkbox, or Excel-style AutoFilter behavior.
- **Server-Side Filtering for Large Datasets:** Use server-side filtering for large datasets. Do not repeatedly transfer or scan the entire dataset in the browser. Use parameterized database queries, appropriate indexes, pagination, and query-plan analysis.
- **Independent Exclusion Recalculation:** Recalculate only the filter options and counts that need updating. For each filter's available options, apply the active filters on the other columns while excluding that filter's own selection criteria, unless the existing business logic explicitly requires otherwise.
- **Search Debouncing & Immediate Enter:** Debounce free-text search, execute searches immediately on Enter, avoid duplicate requests, and cancel or ignore stale responses when users change filters rapidly.
- **Caching & Cache Invalidation:** Cache reusable distinct-value lists and count results where beneficial. Define cache invalidation rules so that updated records cannot cause stale filter options or incorrect counts.
- **State Separation & Synchronization:** Keep the search query, pending checkbox selection, applied filter criteria, available options, and displayed data as separate, synchronized states.
- **Strict Data & Export Parity:** Ensure that table rows, summary counts, pagination totals, hyperlinks, and exported files use consistent filter criteria and do not introduce duplicate or missing records.
- **Scalability Benchmarking:** Benchmark the existing and optimized implementation using realistic datasets of 10,000, 100,000, 500,000, and 1,000,000 records where feasible. Measure filter response time, database query duration, number of requests, memory usage, and browser rendering time.
- **Root-Cause Bottleneck Resolution:** Fix the actual performance bottlenecks instead of disabling omnidirectional cascading or changing the expected filtering behavior. Report the measured results and any remaining limitations.
- **Mandatory acceptance criterion:** Filters maintain sub-second responsiveness with full omnidirectional cascading, strict 1:1 count parity, and zero degradation as dataset volumes scale.

### 13. Standalone CMD Execution, Portability and Export Functionality

1. **Mandatory Standalone Script Per Project:** Every project **must mandatorily include a standalone Python script (`.py`)** capable of independent execution through Windows CMD, and its filename **must have `_standalone` as a suffix** for easy identification. (Do not wait for a separate user request to create it.)
2. Naming convention:
   - Standard project file: `billing_analysis.py`
   - Standalone file: `billing_analysis_standalone.py`
3. Every `_standalone.py` file must be self-contained, portable and independently executable without relying on the original project's directory structure or working directory.
4. The standalone script must:
   - Include all required imports, configurations and processing logic.
   - Resolve input/output paths dynamically or allow the user to specify paths.
   - Avoid dependencies on project-specific modules unless separately packaged.
   - Check required dependencies and display meaningful error messages.
   - Run independently when copied to another folder or computer, subject to the availability of required dependencies and input files.
5. **Mandatory Export Functionality:** Every standalone script performing data analysis, processing, reconciliation or reporting must provide the capability to export both:
   - **Summary Files:** Aggregated results, KPIs, calculations, analysis summaries and other relevant consolidated outputs.
   - **List Files:** Detailed record-level data supporting the summaries, including filtered records, exception records, transaction-level details and other relevant data lists.
6. Export requirements:
   - Provide Excel (`.xlsx`) as the preferred export format.
   - Support CSV (`.csv`) wherever appropriate, particularly for large datasets.
   - Export summary and detailed list data into separate, clearly named files or separate worksheets in an Excel workbook, as appropriate.
   - Ensure that exported records correspond exactly to the filters and selection criteria applied in the analysis.
   - Include meaningful column headings and appropriate Indian number formatting wherever applicable.
   - Save exports in a configurable output directory, defaulting to an `output` folder alongside the standalone script.
   - Create the output directory automatically if it does not exist.
   - Display the export file locations and completion status after successful execution.
7. The standalone script must be executable directly through Windows CMD, for example:

   `python billing_analysis_standalone.py`

8. **Separate File & Ongoing Synchronization:** Always create the mandatory standalone script as a separate `_standalone.py` file without overwriting the original project file(s), and keep the `_standalone.py` file synchronized whenever core project logic, filters, rules, calculations, or export behavior are modified.
9. **High-Performance Export Architecture for Large Datasets (Auto-Format Thresholds, Native DuckDB CSV & Streaming Excel):**
   - **Row & Cell-Count Thresholds for `--format auto`:** Do not rely solely on Excel's technical row ceiling (`10,48,575` rows) to auto-select `.xlsx`. Define configurable practical thresholds (e.g., `AUTO_EXCEL_MAX_ROWS = 100_000` and `AUTO_EXCEL_MAX_CELLS = 5_000_000`) and automatically switch larger or wider detailed lists to `.csv`, printing a clear notice with exact row count, column count, cell count, and how to explicitly force `--format xlsx`.
   - **Native DuckDB `COPY` for CSV/CSV.GZ Exports:** When writing plain `.csv` or `.csv.gz` list files to disk from DuckDB/Parquet sources, prefer multi-threaded native DuckDB `COPY (SELECT ...) TO '<path>' (FORMAT CSV, HEADER true[, COMPRESSION GZIP])` over single-threaded Python `csv.writer` loops. Use safe single-pass parameter escaping and fall back cleanly to streaming export if parameterized `COPY` is unsupported.
   - **Tiered Excel (`.xlsx`) Export — Styled vs. Streaming `write_only=True`:**
     - **Small reports & executive summaries** (e.g., `<= 10,000` rows, configurable via `STYLED_EXCEL_MAX_ROWS`): Use styled `openpyxl` workbooks with Indian number formatting (`#,##,##0` / `#,##,##0.00`), borders, fonts, and subtotal/Grand Total highlighting.
     - **Large detailed lists** (`> STYLED_EXCEL_MAX_ROWS` up to Excel's `10,48,575`-row limit): Never load the full dataset into a Pandas DataFrame or build a full in-memory `openpyxl` DOM with per-cell styling objects or subtotal string-scanning loops. Instead, stream directly from the DuckDB cursor in batches via `openpyxl.Workbook(write_only=True)` (header styling only), sanitize illegal XML control characters on demand (`IllegalCharacterError`), and print periodic progress updates (e.g., every `50,000` rows).
   - **1:1 Parity & Timing Transparency:** Validate exact exported row counts against SQL `COUNT(*)` under identical filter conditions (`[PARITY OK]` / `[PARITY MISMATCH]`) and display elapsed export duration for each generated file.

**Objective:** Every project must mandatorily deliver a portable, independently executable `_standalone.py` analytical script capable of running directly from Windows CMD and generating both consolidated summary outputs and corresponding detailed record-level export files.

**Key addition:** A standalone analytical script should not merely display results on screen. It must also generate downloadable/exportable summary and detailed list files so that the output can be independently reviewed and reused.

### 14. DuckDB as the Mandatory Default Database for All Projects
Across all existing and future projects involving datasets, CSV files, Excel files, Parquet files, billing data, reports, dashboards, or any structured data storage and querying, **DuckDB must be used mandatorily as the default database and SQL query engine unless the user explicitly specifies a different database**.

1. Use DuckDB by default for all analytical and data-processing operations: filtering, aggregation, grouping, sorting, joining, reconciliation, and multi-file data analysis.
2. Do not substitute SQLite, Pandas-only storage, flat-file full-table scans, or any other database engine unless the user explicitly specifies that database for the project.
3. Prefer querying CSV and Parquet files directly through DuckDB instead of unnecessarily loading the entire dataset into Pandas DataFrames.
4. Use DuckDB SQL for complex analytical calculations, summaries, reconciliation, trend analysis, and report generation.
5. Integrate DuckDB with Python and Pandas wherever additional data manipulation or processing is required.
6. For dashboard applications, use DuckDB as the mandatory backend database/analytical engine and Streamlit as the presentation layer, unless otherwise specified.
7. Support efficient processing of large datasets using DuckDB's columnar execution, query optimization, and memory-efficient processing capabilities.
8. Avoid unnecessary data duplication and repeated loading of large files. Reuse database connections and intermediate results where appropriate.
9. Use persistent DuckDB database files (`.duckdb`) or ZSTD-compressed Parquet files when maintaining reusable datasets or intermediate results is beneficial.
10. Use another server-based database (such as Oracle, PostgreSQL, or MySQL) **only when explicitly specified by the user** or when integrating with a pre-existing transactional operational database that cannot be replaced.
11. Keep the implementation modular, reusable, and configurable so that data sources, file locations, and analytical queries can be changed without modifying core processing logic.
12. **Dynamic, Host-Aware DuckDB Resource Sizing, Disk Spilling & Batched Execution:** Never hard-code DuckDB `memory_limit`, `threads`, or temp-spill caps to a single machine's hardware across portals/dashboards, data pipelines, or `_standalone.py` scripts.
    - **Dynamic Host Sizing:** Compute safe limits at runtime from the host's actual RAM (`psutil` with OS stdlib fallbacks such as Windows `GlobalMemoryStatusEx`, `/proc/meminfo`, or `os.sysconf`), CPU count, and free disk space (`shutil.disk_usage`) — e.g., `memory_limit = max(512 MiB, min(65% of available RAM, 50% of total RAM))`, `threads` bounded by both CPU headroom (`cores // 2`) and memory-per-thread (~`0.75 GiB`), and `max_temp_directory_size` scaled to free disk space (e.g., `50%`, floored at `1 GiB`). Allow explicit overrides via environment variables (`DUCKDB_THREADS`, `DUCKDB_MEMORY_LIMIT`, `DUCKDB_TEMP_DIR`, `DUCKDB_MAX_TEMP_SIZE`) or CLI flags.
    - **Disk Spilling & Cache Hygiene:** Configure an explicit, auto-created `temp_directory` (git-ignored) and set `enable_external_file_cache = false` (and `preserve_insertion_order = false` when order is not required) so large `:memory:` queries spill safely to disk instead of raising Out-of-Memory errors.
    - **Avoid Unnecessary `union_by_name=true`:** Default to standard multi-file reads and enable `union_by_name=true` only when a schema mismatch is detected.
    - **RAM-Scaled Batched Execution:** For large multi-file scans, split files dynamically into batches sized from the allocated RAM budget and pre-aggregate additive metrics (`SUM`, `COUNT`, `MIN`, `MAX`, and exact `AVG` via `SUM`/`COUNT` pairs) before rolling up identically in DuckDB, while running non-additive metrics (`COUNT DISTINCT`) single-pass with active disk spilling. Validate exact single-pass vs. batched parity in automated tests.

**Mandatory default architecture:**

`CSV / Excel / Parquet → DuckDB (.duckdb / Parquet) → Python / Pandas → Streamlit Dashboard`

**Objective:** Standardize DuckDB as the single mandatory default database across all projects for faster, scalable, zero-server data processing unless another database is explicitly specified.

### 15. Mandatory Interactive Input Selection and Optional Parquet Cache Management for All Projects

Whenever any project, dashboard, pipeline, analytics application, or `_standalone.py` script requires importing one or more external folders or files (e.g., source data directories, CSV/Excel/Parquet/ZIP/GZIP datasets, division/reference mapping workbooks, templates, or configuration files), it MUST mandatorily ask the user to select or explicitly confirm the required input folder/file.

Additionally, every DuckDB-based application MUST provide an explicit choice regarding the use of Parquet files immediately after input source selection and validation.

This is a unified requirement covering interactive input selection, optional Parquet cache creation, cache refresh, cache reuse, and analytical data loading.

#### 1. Mandatory Interactive Folder / File Selection

**1.1 No Silent Auto-Import**

- Never silently fall back to a fixed drive/folder path (e.g., `D:\Master Data\...`) without explicit user selection or confirmation.
- An optional previously used or suggested default path may be displayed for confirmation only, never imported silently.
- Every required input source, including reference mapping files, configuration files and supplementary datasets, must be selected or explicitly confirmed.

**1.2 Interactive Selection in `_standalone.py` / Windows CMD Scripts**

- When a required folder or file path is not explicitly passed via CLI arguments (e.g., `--input`, `--mapping`, `--config`), prompt the user interactively before proceeding.
- Prefer a native OS picker dialog (`tkinter.filedialog.askdirectory`, `askopenfilename`, `askopenfilenames`) on desktop environments, with a clean CMD text-input fallback when running headless or when `tkinter` is unavailable.
- Explicit CLI arguments passed directly by the user satisfy the input selection requirement, preserving scriptable/batch execution without blocking, provided the resolved paths are printed clearly and validated before import.

**1.3 Interactive Selection in Dashboards / Web Portals (e.g., Streamlit)**

- Provide an explicit file uploader, folder browser, or native browse button with editable path input for every required import.
- Require the user to select or explicitly confirm the target path before scanning or loading records.
- Do not automatically scan or import a previously configured folder without user confirmation.

#### 2. Mandatory Parquet Usage Selection

Immediately after the original input folder/file selection and validation, every DuckDB-based project, dashboard and standalone application MUST ask the user how the selected source data should be processed.

Present the following three options in the specified order:

**Option 1: Continue Without Parquet (Use Original Source Data)**

- Continue processing directly from the selected original source files using DuckDB.
- Do not create, refresh, or use any existing Parquet cache.
- Do not create a `Parquet` folder if it does not already exist.
- If a Parquet folder already exists, leave it untouched and ignore it completely for the current execution.
- Use the original CSV, CSV.GZ, Excel or other supported source files for all analytical operations.
- Preserve the existing application functionality and business logic.

**Option 2: Build / Refresh Parquet Files**

- Convert the selected original source data into Parquet format using DuckDB.
- Create the `Parquet` folder if it does not already exist.
- If a Parquet cache already exists, identify new, modified, missing or corrupted source-to-cache mappings and refresh only the affected files wherever possible.
- Preserve unchanged Parquet files and avoid unnecessary reconversion.
- After successful cache generation and validation, use Parquet files as the primary analytical source.
- Never modify, delete, rename, move or overwrite the original source files.

**Option 3: Use Existing Parquet Files**

- Use the existing Parquet cache without unnecessarily reconverting original source files.
- Validate that the Parquet folder exists and corresponds to the currently selected source data.
- Check source file metadata against the cache manifest.
- If the cache is missing, incomplete, corrupted or outdated, clearly identify the affected files and ask the user whether to build or refresh the cache.
- Do not silently fall back to original source files when this option is selected.
- If the user declines the required cache repair, cancel the analytical operation gracefully.

**Mandatory interaction requirements:**

- All three options MUST be displayed in the specified order.
- Option 1 (Continue Without Parquet) MUST be the first and default-highlighted choice, but MUST NOT be automatically selected without user confirmation.
- The user must explicitly select an option before processing begins.
- Provide a separate Cancel action to exit gracefully.
- Do not silently choose any processing mode.
- For CLI-based automated execution, explicitly supplied arguments may satisfy the selection requirement.
- For non-DuckDB applications, retain the mandatory input-selection requirements without introducing unnecessary Parquet functionality.

#### 3. Standard Parquet Folder Structure

Whenever Option 2 or Option 3 is selected, the Parquet cache MUST be located inside the same parent folder containing the selected original source data.

Standard structure:

```text
Original Source Data/
│
├── Original_File_1.csv.gz
├── Original_File_2.csv.gz
├── Original_File_3.csv
├── Original_File_4.xlsx
│
└── Parquet/
    ├── Original_File_1.parquet
    ├── Original_File_2.parquet
    ├── Original_File_3.parquet
    └── Original_File_4.parquet
```

For monthly or partitioned datasets:

```text
Master Data/
│
├── 202601/
│   └── Original CSV Files
│
├── 202602/
│   └── Original CSV Files
│
├── 202603/
│   └── Original CSV Files
│
└── Parquet/
    ├── 202601/
    │   └── Corresponding Parquet Files
    ├── 202602/
    │   └── Corresponding Parquet Files
    └── 202603/
        └── Corresponding Parquet Files
```

Folder placement requirements:

- For a selected source directory, create the `Parquet` folder inside that directory.
- For a selected individual file, create the `Parquet` folder in the same directory as that file.
- Preserve the logical source folder and monthly partition structure wherever appropriate.
- Never create the cache in the project directory, system temporary directory or an unrelated location.
- Keep the original source files untouched.

#### 4. Parquet Conversion and Cache Generation

When Option 2 is selected:

- Use DuckDB to read and convert supported original data sources into Parquet.
- Support CSV, CSV.GZ and other source formats supported by the project.
- Preserve original column names, records, data values and business-relevant information.
- Use appropriate compression, preferably ZSTD or Snappy, depending on performance and storage requirements.
- Preserve logical source-to-Parquet file mapping.
- For Excel workbooks containing multiple sheets, preserve the required sheet-wise or dataset-wise structure.
- Display conversion progress, source file count, processed file count, records converted, elapsed time and generated cache size.
- Use temporary output files and atomic replacement wherever possible to avoid incomplete Parquet files being treated as valid cache.

#### 5. Cache Manifest and Incremental Refresh

Maintain a cache manifest inside the `Parquet` folder to track the relationship between original files and generated Parquet files.

The manifest should contain:

- Original source file path and name.
- Original file size in bytes.
- Original file modification timestamp (`mtime`).
- Generated Parquet file path.
- Generated Parquet file size.
- Record count.
- Conversion status.
- Cache generation timestamp.
- Optional SHA-256 checksum for stronger source integrity verification.

Use `(source file path, size, mtime)` as the basic change-detection key.

| Source condition | Required action |
|---|---|
| New source file | Generate corresponding Parquet file |
| Existing unchanged file | Reuse existing Parquet file |
| Modified source file | Regenerate corresponding Parquet file |
| Deleted source file | Mark cache entry obsolete |
| Missing Parquet file | Regenerate affected file |
| Corrupted Parquet file | Regenerate affected file |
| Invalid manifest | Validate and rebuild necessary cache entries |

For high-integrity applications, use SHA-256 verification as an additional check. File size and modification time alone must not be treated as cryptographic proof of unchanged contents.

#### 6. Use Existing Parquet Files and Validation

When Option 3 is selected:

- Verify that the `Parquet` folder exists.
- Validate the cache manifest.
- Verify that every required source file has a corresponding valid Parquet file.
- Identify new, modified, missing or corrupted cache entries.
- Reuse unchanged Parquet files without unnecessary conversion.
- If a refresh is required, display the affected files and ask the user for confirmation before proceeding.
- If the user declines refresh or the cache cannot be validated, stop the operation with a clear diagnostic message.
- Never silently switch to Option 1.

#### 7. DuckDB Analytical Data Source

The selected processing mode MUST be maintained consistently throughout the entire application session.

| Selected option | DuckDB data source |
|---|---|
| Option 1: Without Parquet | Original source files |
| Option 2: Build / Refresh | Generated and validated Parquet files |
| Option 3: Use Existing | Existing validated Parquet files |

All analytical operations must follow the selected mode, including:

- Dashboard summaries and KPIs.
- Filter values and dropdown lookups.
- Pivot tables and aggregations.
- SQL query execution.
- Search and drill-down operations.
- Hyperlinked detailed record retrieval.
- CSV and Excel exports.
- Standalone application outputs.

Use DuckDB's native optimizations, including column pruning, predicate pushdown and row-group filtering wherever applicable.

Avoid unnecessarily loading the entire dataset into Pandas. Prefer DuckDB-native SQL processing and retrieve only the required result sets.

#### 8. Data Integrity and Output Consistency

Parquet conversion is strictly an optional storage and performance optimization.

It MUST NOT change:

- Original source data.
- Business rules and calculation logic.
- Filtering conditions.
- Consumer counts or transaction counts.
- Summary values and aggregations.
- Detailed record-level outputs.
- Hyperlinked record retrieval.
- CSV and Excel export results.

The output generated using Parquet must be equivalent to the output generated directly from original source data.

Implement source-versus-Parquet validation through record counts and appropriate data-level checks.

#### 9. Dashboard and Standalone Application Compatibility

This unified requirement applies equally to:

- Streamlit dashboards.
- Flask-based applications.
- Other Python dashboards.
- Standalone Python analytics files.
- Windows CMD applications.
- Automated pipelines using DuckDB.

For dashboards:

- Display input folder/file selection on the initial configuration screen.
- Immediately afterwards, display all three Parquet processing options.
- Show cache status and storage information when relevant.
- Provide a clear Build / Refresh facility.

For standalone applications:

- Display the same input selection and processing choices through interactive prompts.
- Support the following CLI arguments:

```bash
python application_standalone.py --input "D:\Master Data" --no-cache

python application_standalone.py --input "D:\Master Data" --build-cache

python application_standalone.py --input "D:\Master Data" --use-cache
```

CLI behaviour:

- `--no-cache`: Use original source data without creating or using Parquet.
- `--build-cache`: Build or incrementally refresh Parquet, then use it.
- `--use-cache`: Validate and use existing Parquet files; ask before refreshing if required.

If no Parquet-related argument is provided, ask the user to select one of the three options interactively.

The main project and corresponding `_standalone.py` script MUST follow the same folder structure, cache validation, data-processing and selection logic.

#### 10. Validation, Cancellation and Error Handling

- Validate that every selected path exists and has the expected type.
- Validate supported extensions and readability before processing.
- If a path is missing, empty or invalid, display a clear diagnostic message and allow re-selection.
- If the user cancels input selection or presses Enter without selecting a required source, exit gracefully.
- If the user cancels the Parquet selection, do not start analytics.
- Never generate mock, placeholder or partial synthetic data (Rule #4).
- If Parquet conversion fails, preserve the original source data and report the failure.
- If cache validation fails, do not use the invalid cache.
- Handle insufficient disk space gracefully.
- Option 1 must remain available even when the Parquet cache is missing, outdated or corrupted.

#### 11. Audit Transparency and Resource Management

Before beginning analysis, display:

- Exact selected source folder/file path.
- Number of selected source files.
- Total original source data size.
- Selected processing mode.
- Parquet cache folder path, if applicable.
- Number of valid, outdated, missing and newly generated Parquet files, where applicable.
- Total Parquet cache size, where applicable.
- Available disk space.

During conversion, display meaningful progress and error information.

Configure DuckDB memory limits and temporary storage appropriately. Avoid excessive parallel processing and unnecessary creation of tiny Parquet files.

Record cache-building time and query execution time wherever practical.

#### 12. Mandatory Acceptance Criteria

A DuckDB-based project or standalone application will not be considered complete unless:

1. The user must select or explicitly confirm every required input folder/file.
2. No hard-coded source path is imported silently.
3. Immediately after source selection, the user is presented with all three Parquet processing options.
4. Option 1 allows complete operation without creating or using Parquet files.
5. Option 2 creates or refreshes Parquet files inside the designated `Parquet` folder.
6. Option 3 validates and uses existing Parquet files.
7. Original source files always remain untouched.
8. Incremental refresh is implemented wherever applicable.
9. The selected processing mode remains consistent throughout the application session.
10. All analytical results and exports remain equivalent across the three modes.
11. Cancellation, invalid paths, insufficient storage and cache failures are handled gracefully.
12. The same behaviour is implemented in the main project and its corresponding `_standalone.py` script.

**Scope and Priority:** These standards are global and apply across all projects unless a project-specific requirement explicitly conflicts with a rule. Where a conflict exists, identify it and document the exception rather than silently ignoring the global standard.

Update `global.md` as the persistent source of these standards and apply them to subsequent development work. Inspect existing projects for violations when they are next modified; do not claim that all existing projects have been updated or validated unless that work has actually been completed.
