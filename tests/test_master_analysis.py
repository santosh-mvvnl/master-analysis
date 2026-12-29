"""
Automated Tests & Reconciliation Validation Suite (Rule #10).

Covers:
  - Indian number formatting (`format_in`, `format_metric_value`, edge cases)
  - SQL parameterization, empty IN(), identifier quoting, predicate safety
  - Dynamic schema discovery & missing-value normalization ('-', zero synthetic data)
  - 1D & 2D multi-metric pivot reshaping & Grand Totals
  - Cascading distinct-value lookup with independent exclusion
  - 1:1 count parity validation (`verify_count_parity`)
  - Tiered export format thresholds & native DuckDB COPY / streaming Excel
  - Standalone script independence & CLI execution
"""

from __future__ import annotations

import csv
import gzip
import io
import subprocess
import sys
import tempfile
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from config import AppConfig
import duckdb_pivot_engine as dpe
import master_schema as ms


def _create_sample_csv_gz(target: Path, rows: list[dict[str, str]]) -> str:
    target.parent.mkdir(parents=True, exist_ok=True)
    headers = list(rows[0].keys())
    with gzip.open(target, "wt", encoding="utf-8", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=headers)
        w.writeheader()
        w.writerows(rows)
    return str(target).replace("\\", "/")


@pytest.fixture()
def sample_env(tmp_path: Path):
    data_dir = tmp_path / "data"
    f1 = _create_sample_csv_gz(
        data_dir / "KESCO" / "KESCO_DIV501011_OCT_2026.csv.gz",
        [
            {"ACCT_ID": "101", "DIV_CODE": "DIV501011", "SUPPLY_TYPE": "10", "LOAD_UNIT": "KW", "LOAD": "5", "BILLED_AMOUNT": "1000.5", "OPR_FLG": "Y", "CON_STATUS": "In Service", "BILL_CYC_CD": "MRI", "DISTRICT": "KANPUR", "NAME": "A\x00B"},
            {"ACCT_ID": "102", "DIV_CODE": "DIV501011", "SUPPLY_TYPE": "20", "LOAD_UNIT": "KW", "LOAD": "10", "BILLED_AMOUNT": "2500", "OPR_FLG": "Y", "CON_STATUS": "In Service", "BILL_CYC_CD": "HV", "DISTRICT": "KANPUR", "NAME": "C'D"},
            {"ACCT_ID": "103", "DIV_CODE": "DIV501011", "SUPPLY_TYPE": "", "LOAD_UNIT": "", "LOAD": "0", "BILLED_AMOUNT": "", "OPR_FLG": "N", "CON_STATUS": "TD", "BILL_CYC_CD": "SBM", "DISTRICT": "", "NAME": "E"},
        ],
    )
    f2 = _create_sample_csv_gz(
        data_dir / "DVVNL" / "DVVNL_DIV211211_OCT_2026.csv.gz",
        [
            {"ACCT_ID": "201", "DIV_CODE": "DIV211211", "SUPPLY_TYPE": "10", "LOAD_UNIT": "KVA", "LOAD": "25", "BILLED_AMOUNT": "10000", "OPR_FLG": "Y", "CON_STATUS": "In Service", "BILL_CYC_CD": "MRI", "DISTRICT": "AGRA", "NAME": "F"},
            {"ACCT_ID": "201", "DIV_CODE": "DIV211211", "SUPPLY_TYPE": "10", "LOAD_UNIT": "KVA", "LOAD": "25", "BILLED_AMOUNT": "10000", "OPR_FLG": "Y", "CON_STATUS": "In Service", "BILL_CYC_CD": "MRI", "DISTRICT": "AGRA", "NAME": "F"},
        ],
    )
    con = dpe.get_duckdb_connection(db_path=":memory:")
    con.execute("CREATE TABLE div_map (DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)")
    con.execute("INSERT INTO div_map VALUES ('DIV501011','KANPUR DIV','CIRCLE 1','KANPUR ZONE','KESCO','KANPUR')")
    yield con, data_dir, [f1, f2], tmp_path
    con.close()


def test_format_in_indian_grouping():
    assert dpe.format_in(0) == "0"
    assert dpe.format_in(999) == "999"
    assert dpe.format_in(1000) == "1,000"
    assert dpe.format_in(100000) == "1,00,000"
    assert dpe.format_in(10000000) == "1,00,00,000"
    assert dpe.format_in(-123456.78, 2, prefix="₹ ") == "-₹ 1,23,456.78"
    assert dpe.format_in(None) == "-"
    assert dpe.format_in(float("nan")) == "-"
    assert dpe.format_metric_value(1250.0, "COUNT (Records)") == "1,250"
    assert dpe.format_metric_value(1250.5, "SUM") == "1,250.50"


def test_validate_custom_predicate_blocks_injection():
    assert dpe.validate_custom_predicate('TRY_CAST("LOAD" AS DOUBLE) >= 5')[0] is True
    assert dpe.validate_custom_predicate("1=1; DROP TABLE div_map")[0] is False
    assert dpe.validate_custom_predicate("DELETE FROM div_map")[0] is False
    assert dpe.validate_custom_predicate("1=1 -- comment")[0] is False


def test_empty_filter_in_returns_zero_rows(sample_env):
    con, _data_dir, files, _tmp = sample_env
    sql, params = dpe.build_pivot_sql(
        files,
        row_fields=["DISCOM"],
        value_fields=[{"field": "ACCT_ID", "agg": "COUNT (Records)"}],
        filters=[{"field": "OPR_FLG", "op": "IN", "value": []}],
    )
    df, _ = dpe.execute_pivot_query(con, sql, params)
    assert df.empty
    assert dpe.count_matching_rows(con, files, filters=[{"field": "OPR_FLG", "op": "IN", "value": []}]) == 0


def test_apostrophe_filter_parameterized_safely(sample_env):
    con, _data_dir, files, _tmp = sample_env
    cnt = dpe.count_matching_rows(con, files, filters=[{"field": "NAME", "op": "=", "value": "C'D"}])
    assert cnt == 1


def test_schema_discovery_and_missing_label(sample_env):
    con, _data_dir, files, _tmp = sample_env
    cols, discovered = ms.discover_master_columns(files[0], con=con)
    assert discovered is True
    assert "ACCT_ID" in cols and "BILLED_AMOUNT" in cols

    # Blank values become '-' (never fake placeholders)
    vals = dpe.get_distinct_filter_values(con, files, "SUPPLY_TYPE")
    assert "-" in vals and "10" in vals and "20" in vals
    assert "Option A" not in vals


def test_cascading_independent_exclusion(sample_env):
    con, _data_dir, files, _tmp = sample_env
    active = [{"field": "DISCOM", "op": "IN", "value": ["DVVNL"]}]
    load_units = dpe.get_distinct_filter_values(con, files, "LOAD_UNIT", active_filters=active)
    assert load_units == ["KVA"]
    # DISCOM itself excludes its own filter so user can still re-pick KESCO
    discoms = dpe.get_distinct_filter_values(con, files, "DISCOM", active_filters=active)
    assert set(discoms) == {"DVVNL", "KESCO"}


def test_2d_multi_metric_reshape_and_parity(sample_env):
    con, _data_dir, files, _tmp = sample_env
    vals = [
        {"field": "ACCT_ID", "agg": "COUNT (Records)"},
        {"field": "BILLED_AMOUNT", "agg": "SUM"},
    ]
    sql, params = dpe.build_pivot_sql(files, row_fields=["DISCOM", "SUPPLY_TYPE"], col_field="LOAD_UNIT", value_fields=vals)
    raw_df, _ = dpe.execute_pivot_query(con, sql, params)
    matrix, gt_df, meta = dpe.reshape_to_pivot_matrix(raw_df, ["DISCOM", "SUPPLY_TYPE"], "LOAD_UNIT", vals)
    assert gt_df is not None
    # Both metrics must be present (no silent dropping)
    assert any("Count of ACCT_ID" in m["col"] for m in meta)
    assert any("Sum of BILLED_AMOUNT" in m["col"] for m in meta)
    assert dpe.verify_count_parity(5, int(gt_df["Count of ACCT_ID | Grand Total"].iloc[0]), "test")[0] is True
    assert dpe.verify_count_parity(5, 4, "mismatch")[0] is False


def test_tiered_export_thresholds_and_xml_sanitization(sample_env):
    con, _data_dir, files, tmp = sample_env
    cfg = AppConfig(auto_excel_max_rows=10, auto_excel_max_cells=50, styled_excel_max_rows=2)
    fmt, msg = dpe.select_export_format(11, 2, "auto", config=cfg)
    assert fmt == "csv" and msg is not None
    fmt2, _ = dpe.select_export_format(5, 2, "auto", config=cfg)
    assert fmt2 == "xlsx"

    detail_sql, detail_params = dpe.build_detail_sql(files)
    csv_out = tmp / "detail.csv"
    n_csv, _ = dpe.export_query_to_csv_native(con, detail_sql, detail_params, csv_out)
    assert n_csv == 5 and csv_out.exists()

    xlsx_out = tmp / "detail.xlsx"
    n_xlsx, _ = dpe.export_query_to_excel_streaming(con, detail_sql, detail_params, xlsx_out)
    assert n_xlsx == 5 and xlsx_out.exists()
    wb = openpyxl.load_workbook(xlsx_out, read_only=True)
    row_count = sum(1 for _ in wb.active.iter_rows()) - 1
    wb.close()
    assert row_count == 5


def test_styled_excel_export_indian_format(sample_env):
    con, _data_dir, files, tmp = sample_env
    vals = [{"field": "ACCT_ID", "agg": "COUNT (Records)"}, {"field": "BILLED_AMOUNT", "agg": "SUM"}]
    sql, params = dpe.build_pivot_sql(files, ["DISCOM"], value_fields=vals)
    df, _ = dpe.execute_pivot_query(con, sql, params)
    mat, gt, meta = dpe.reshape_to_pivot_matrix(df, ["DISCOM"], None, vals)
    buf = io.BytesIO()
    dpe.export_pivot_to_excel(mat, buf, gt_df=gt, value_meta=meta)
    assert len(buf.getvalue()) > 1000


def test_standalone_script_cli_end_to_end(sample_env):
    _con, data_dir, _files, tmp = sample_env
    out_dir = tmp / "standalone_out"
    script = PROJECT_ROOT / "master_analysis_standalone.py"
    proc = subprocess.run(
        [
            sys.executable,
            str(script),
            "--input", str(data_dir),
            "--no-mapping",
            "--no-cache",
            "--output", str(out_dir),
            "--rows", "DISCOM,SUPPLY_TYPE",
            "--values", "ACCT_ID:COUNT,BILLED_AMOUNT:SUM",
            "--format", "csv",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    assert "[PARITY OK]" in proc.stdout
    assert list(out_dir.glob("master_pivot_summary_*.xlsx"))
    assert list(out_dir.glob("master_detail_list_*.csv"))

    # Rule #15: nonexistent explicit --mapping must fail cleanly
    bad_map = subprocess.run(
        [
            sys.executable,
            str(script),
            "--input", str(data_dir),
            "--mapping", str(tmp / "nonexistent_mapping.xlsx"),
            "--output", str(out_dir),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert bad_map.returncode == 1
    assert "does not exist" in bad_map.stderr


def test_dynamic_resources_and_spill_settings(tmp_path: Path, monkeypatch):
    from config import compute_dynamic_resources

    monkeypatch.delenv("DUCKDB_THREADS", raising=False)
    monkeypatch.delenv("DUCKDB_MEMORY_LIMIT", raising=False)
    monkeypatch.delenv("DUCKDB_MAX_TEMP_SIZE", raising=False)

    res = compute_dynamic_resources(temp_dir=str(tmp_path / "spill"))
    assert res.total_ram_gib > 0
    assert res.cpu_count >= 1
    assert 1 <= res.duckdb_threads <= res.cpu_count
    assert res.duckdb_memory_gib >= 0.5
    assert res.duckdb_max_temp_size.endswith("GiB")
    assert res.batch_target_mb >= 32.0

    con = dpe.get_duckdb_connection(temp_dir=str(tmp_path / "spill"))
    try:
        s = dpe.get_active_duckdb_settings(con)
        assert s["enable_external_file_cache"] == "false"
        assert "spill" in s["temp_directory"].replace("\\", "/")
        assert int(s["threads"]) == res.duckdb_threads
    finally:
        con.close()


def test_batched_pivot_matches_single_pass_exact_parity(sample_env):
    con, _data_dir, files, tmp = sample_env
    vals = [
        {"field": "ACCT_ID", "agg": "COUNT (Records)"},
        {"field": "BILLED_AMOUNT", "agg": "SUM"},
        {"field": "LOAD", "agg": "AVERAGE (Mean)"},
        {"field": "LOAD", "agg": "MIN"},
        {"field": "LOAD", "agg": "MAX"},
    ]
    # Single pass
    sql, params = dpe.build_pivot_sql(files, row_fields=["DISCOM"], value_fields=vals)
    single_df, _ = dpe.execute_pivot_query(con, sql, params)

    # Forced multi-batch (tiny batch_target_mb so each file is a separate batch)
    batch_cfg = AppConfig(cache_dir=str(tmp / "cache"))
    object.__setattr__(batch_cfg, "duckdb_batch_target_mb", 0.0001)
    batched_df, total_rows, _elapsed, _bsql, _bparams, n_batches = dpe.execute_pivot_batched(
        con, files, row_fields=["DISCOM"], value_fields=vals, config=batch_cfg
    )
    assert n_batches == len(files)
    assert total_rows == 5
    pd.testing.assert_frame_equal(
        single_df.sort_values("DISCOM").reset_index(drop=True),
        batched_df.sort_values("DISCOM").reset_index(drop=True),
        check_dtype=False,
        rtol=1e-9,
        atol=1e-9,
    )


def test_rule15_source_and_mapping_validators(sample_env):
    _con, data_dir, files, tmp = sample_env
    # Missing folder
    ok, err, df = dpe.validate_source_folder(str(tmp / "missing_dir"))
    assert ok is False and "does not exist" in err and df.empty
    # File instead of folder
    ok, err, _ = dpe.validate_source_folder(files[0])
    assert ok is False and "not a folder" in err
    # Empty folder
    empty_dir = tmp / "empty_dir"
    empty_dir.mkdir()
    ok, err, _ = dpe.validate_source_folder(str(empty_dir))
    assert ok is False and "No readable" in err
    # Valid nested folder
    ok, err, cat_df = dpe.validate_source_folder(str(data_dir))
    assert ok is True and err == "" and len(cat_df) == 2

    # Mapping file validation
    ok, err = dpe.validate_mapping_file("")
    assert ok is False
    bad_ext = tmp / "map.txt"
    bad_ext.write_text("x", encoding="utf-8")
    ok, err = dpe.validate_mapping_file(str(bad_ext))
    assert ok is False and "Unsupported" in err


def test_rule15_standalone_cancel_and_interactive_cmd(sample_env):
    _con, data_dir, _files, tmp = sample_env
    script = PROJECT_ROOT / "master_analysis_standalone.py"
    out_dir = tmp / "interactive_out"

    # Blank input cancels cleanly without importing any hard-coded path
    cancel = subprocess.run(
        [sys.executable, str(script), "--no-gui", "--output", str(out_dir)],
        input="\n",
        capture_output=True,
        text=True,
        check=False,
    )
    assert cancel.returncode == 0
    assert "[CANCELLED]" in cancel.stdout
    assert not list(out_dir.glob("master_pivot_summary_*.xlsx"))

    # Interactive CMD fallback accepts selected folder + blank mapping (skip)
    run_ok = subprocess.run(
        [
            sys.executable, str(script), "--no-gui",
            "--no-cache",
            "--output", str(out_dir),
            "--rows", "DISCOM",
            "--values", "ACCT_ID:COUNT",
            "--format", "csv",
        ],
        input=f"{data_dir}\n\n",
        capture_output=True,
        text=True,
        check=False,
    )
    assert run_ok.returncode == 0, f"STDOUT:\n{run_ok.stdout}\nSTDERR:\n{run_ok.stderr}"
    assert "[AUDIT] Selected folder:" in run_ok.stdout
    assert "[PARITY OK]" in run_ok.stdout
    assert list(out_dir.glob("master_detail_list_*.csv"))


def test_rule15_standalone_explicit_cli_no_mapping(sample_env):
    _con, data_dir, _files, tmp = sample_env
    script = PROJECT_ROOT / "master_analysis_standalone.py"
    out_dir = tmp / "nomap_out"
    proc = subprocess.run(
        [
            sys.executable, str(script),
            "--input", str(data_dir),
            "--no-mapping",
            "--no-cache",
            "--output", str(out_dir),
            "--rows", "DISCOM",
            "--values", "ACCT_ID:COUNT",
            "--format", "csv",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    assert "Skipped (raw columns only)" in proc.stdout
    assert "[PARITY OK]" in proc.stdout


def test_nl_query_builder_parses_criteria_and_metrics():
    from nl_query_builder import parse_natural_language

    avail = [
        "DISCOM", "ZONE_NAME", "CIRCLE_NAME", "DIVISION_NAME", "ACCT_ID",
        "SUPPLY_TYPE", "LOAD", "LOAD_UNIT", "OPR_FLG", "BILL_CYC_CD",
        "CON_STATUS", "BILLED_AMOUNT", "TOTAL_OUTSTANDING", "ARREAR", "METER_STATUS",
    ]
    spec = parse_natural_language(
        "DISCOM and SUPPLY_TYPE wise count of consumers, total billed amount and total outstanding "
        "where load >= 5 and OPR_FLG is Y and billing cycle is MRI or HV",
        avail,
        use_llm_if_configured=False,
    )
    assert spec.row_fields == ["DISCOM", "SUPPLY_TYPE"]
    assert spec.col_field is None
    assert len(spec.value_fields) == 3
    assert any(f["field"] == "LOAD" and f["op"] == ">=" and f["value"] == 5.0 for f in spec.filters)
    assert any(f["field"] == "OPR_FLG" and f["op"] == "=" and f["value"] == "Y" for f in spec.filters)
    assert any(f["field"] == "BILL_CYC_CD" and f["op"] == "IN" and set(f["value"]) == {"MRI", "HV"} for f in spec.filters)

    spec2 = parse_natural_language(
        "Top 10 divisions by distinct account count and avg load vs LOAD_UNIT "
        "where load between 5 and 50 and meter status is blank and mysteryphrase",
        avail,
        use_llm_if_configured=False,
    )
    assert spec2.limit == 10
    assert spec2.col_field == "LOAD_UNIT"
    assert any("DISTINCT" in v["agg"].upper() for v in spec2.value_fields)
    assert any(f["field"] == "LOAD" and f["op"] == ">=" and f["value"] == 5.0 for f in spec2.filters)
    assert any(f["field"] == "LOAD" and f["op"] == "<=" and f["value"] == 50.0 for f in spec2.filters)
    assert any(f["field"] == "METER_STATUS" and f["op"] == "IS NULL" for f in spec2.filters)
    assert any("mysteryphrase" in w for w in spec2.warnings)


def test_download_server_streams_exact_parity_csv(sample_env):
    import urllib.error
    import urllib.request
    from download_server import register_download_link

    _con, _data_dir, files, _tmp = sample_env
    url = register_download_link(
        file_list=files,
        filters=[{"field": "OPR_FLG", "op": "=", "value": "Y"}, {"field": "BILL_CYC_CD", "op": "IN", "value": ["MRI", "HV"]}],
        filename_stem="test_slice",
    )
    with urllib.request.urlopen(url, timeout=15) as resp:
        assert resp.status == 200
        assert (resp.headers.get("Content-Type") or "").startswith("text/csv")
        assert (resp.headers.get("Content-Disposition") or "").endswith('_consumers.csv"')
        assert resp.headers.get("X-Parity-Status") == "OK"
        row_cnt = int(resp.headers.get("X-Row-Count"))
        body = resp.read().decode("utf-8")
    lines = [ln for ln in body.splitlines() if ln.strip()]
    assert row_cnt == 4
    assert len(lines) - 1 == 4  # exact 1:1 row parity excluding header

    # Invalid token returns 404 cleanly
    bad_url = url.rsplit("/", 1)[0] + "/nonexistenttoken"
    with pytest.raises(urllib.error.HTTPError) as exc_info:
        urllib.request.urlopen(bad_url, timeout=5)
    assert exc_info.value.code == 404


def test_standalone_ask_nl_end_to_end_with_excel_hyperlink(sample_env):
    _con, data_dir, _files, tmp = sample_env
    script = PROJECT_ROOT / "master_analysis_standalone.py"
    out_dir = tmp / "nl_cli_out"
    proc = subprocess.run(
        [
            sys.executable, str(script),
            "--input", str(data_dir),
            "--no-mapping",
            "--no-cache",
            "--output", str(out_dir),
            "--ask", "DISCOM and SUPPLY_TYPE wise count of consumers and total billed amount where OPR_FLG is Y",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"STDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    assert "[SQL]" in proc.stdout
    assert "[PARITY OK]" in proc.stdout
    summaries = list(out_dir.glob("master_pivot_summary_*.xlsx"))
    lists = list(out_dir.glob("master_detail_list_*.csv"))
    assert summaries and lists

    wb = openpyxl.load_workbook(summaries[0])
    ws = wb.active
    has_link = any(cell.hyperlink is not None for row in ws.iter_rows() for cell in row)
    wb.close()
    assert has_link is True


def test_derive_dataset_label_dynamic():
    assert dpe.derive_dataset_label(r"D:\Master Data\092026") == "September 2026"
    assert dpe.derive_dataset_label(r"D:\Master Data\102026") == "October 2026"
    assert dpe.derive_dataset_label(r"D:\Master Data\2026-11") == "November 2026"
    assert dpe.derive_dataset_label(r"D:\Master Data\202604") == "April 2026"
    assert dpe.derive_dataset_label(r"D:\Master Data\Aug_2025") == "August 2025"
    assert dpe.derive_dataset_label(r"D:\CustomFolder") == "CustomFolder"
    assert dpe.derive_dataset_label("") == "Select Data Source"


def test_sql_suggestions_and_roundtrip_pivot_sync():
    from nl_query_builder import format_editable_sql, parse_natural_language, parse_sql_to_pivot_spec, suggest_sql_corrections

    avail = [
        "DISCOM", "DIVISION_NAME", "SUPPLY_TYPE", "LOAD", "LOAD_UNIT",
        "OPR_FLG", "BILL_CYC_CD", "ACCT_ID", "BILLED_AMOUNT", "TOTAL_OUTSTANDING",
    ]
    spec = parse_natural_language(
        "DISCOM and SUPPLY_TYPE wise count of consumers and total billed amount "
        "where load >= 5 and OPR_FLG is Y and billing cycle is MRI or HV",
        avail,
        use_llm_if_configured=False,
    )
    sql = format_editable_sql(spec)
    assert "FROM master_data" in sql
    assert "TRY_CAST(\"LOAD\" AS DOUBLE) >= 5" in sql

    synced = parse_sql_to_pivot_spec(sql, avail)
    assert synced.row_fields == ["DISCOM", "SUPPLY_TYPE"]
    assert any(v["field"] == "BILLED_AMOUNT" and v["agg"] == "SUM" for v in synced.value_fields)
    assert any(f["field"] == "OPR_FLG" and f["value"] == "Y" for f in synced.filters)
    assert any(f["field"] == "BILL_CYC_CD" and f["op"] == "IN" and set(f["value"]) == {"MRI", "HV"} for f in synced.filters)

    # Typo + missing TRY_CAST + missing GROUP BY + trailing semicolon
    bad_sql = "SELECT DISCOM, SUM(BILLED_AMNT) FROM wrong_table;"
    diag = suggest_sql_corrections(bad_sql, avail)
    assert diag["is_safe"] is True
    assert any("BILLED_AMOUNT" in s for s in diag["suggestions"])
    assert any("master_data" in s for s in diag["suggestions"])
    assert any("GROUP BY" in s for s in diag["suggestions"])
    assert "BILLED_AMOUNT" in diag["corrected_sql"]
    assert "FROM master_data" in diag["corrected_sql"]
    assert "GROUP BY" in diag["corrected_sql"]

    # DDL blocked
    unsafe = suggest_sql_corrections("DROP TABLE master_data", avail)
    assert unsafe["is_safe"] is False


def test_register_master_data_view_executes_editable_sql(sample_env):
    con, _data_dir, files, _tmp = sample_env
    dpe.register_master_data_view(con, files, has_mapping=True)
    df = con.execute('SELECT "DISCOM", COUNT(*) AS cnt FROM master_data GROUP BY "DISCOM" ORDER BY 1').df()
    assert int(df["cnt"].sum()) == 5
    assert set(df["DISCOM"].tolist()) == {"DVVNL", "KESCO"}


def test_csv_leading_and_trailing_apostrophes_preserved(tmp_path: Path):
    """Regression test: DuckDB must not auto-detect single quote as CSV escape char."""
    data_dir = tmp_path / "apostrophe_data"
    fp = _create_sample_csv_gz(
        data_dir / "MVVNL" / "MVVNL_DIV332542_NOV_2026.csv.gz",
        [
            {"ACCT_ID": "1", "DIV_CODE": "DIV332542", "BOOK_NO": "' 332542117890", "SERIAL_NBR": "'PO10316069", "NAME": "A", "OPR_FLG": "Y"},
            {"ACCT_ID": "2", "DIV_CODE": "DIV332542", "BOOK_NO": "' 332542117891", "SERIAL_NBR": "'PO10316070", "NAME": "B", "OPR_FLG": "Y"},
            {"ACCT_ID": "5775166000", "DIV_CODE": "DIV332542", "BOOK_NO": "' 332542117890", "SERIAL_NBR": "'PO10316069", "NAME": "SMT PUSHPA WO UMESH'", "OPR_FLG": "Y"},
        ],
    )
    con = dpe.get_duckdb_connection(temp_dir=str(tmp_path / "spill"))
    try:
        con.execute("CREATE TABLE div_map (DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)")
        assert dpe.count_matching_rows(con, [fp]) == 3
        dpe.register_master_data_view(con, [fp], has_mapping=True)
        row = con.execute('SELECT "NAME", "BOOK_NO" FROM master_data WHERE "ACCT_ID" = \'5775166000\'').fetchone()
        assert row == ("SMT PUSHPA WO UMESH'", "' 332542117890")
    finally:
        con.close()


def test_load_kw_derived_column_matches_mri_analysis(tmp_path: Path):
    """Verify LOAD_KW matches MRI Analysis CEIL(CEIL(LOAD) * factor) conversion exactly."""
    from nl_query_builder import parse_natural_language

    fp = _create_sample_csv_gz(
        tmp_path / "load_data" / "KESCO" / "KESCO_DIV501011_NOV_2026.csv.gz",
        [
            {"ACCT_ID": "1", "DIV_CODE": "DIV501011", "LOAD": "4.95", "LOAD_UNIT": "KW", "OPR_FLG": "Y", "BILL_CYC_CD": "MRI"},
            {"ACCT_ID": "2", "DIV_CODE": "DIV501011", "LOAD": "5.0", "LOAD_UNIT": "KW", "OPR_FLG": "Y", "BILL_CYC_CD": "MRI"},
            {"ACCT_ID": "3", "DIV_CODE": "DIV501011", "LOAD": "5.0", "LOAD_UNIT": "KVA", "OPR_FLG": "Y", "BILL_CYC_CD": "HV"},
            {"ACCT_ID": "4", "DIV_CODE": "DIV501011", "LOAD": "5.2", "LOAD_UNIT": "KVA", "OPR_FLG": "Y", "BILL_CYC_CD": "HV"},
            {"ACCT_ID": "5", "DIV_CODE": "DIV501011", "LOAD": "5.0", "LOAD_UNIT": "BHP", "OPR_FLG": "Y", "BILL_CYC_CD": "MRI"},
            {"ACCT_ID": "6", "DIV_CODE": "DIV501011", "LOAD": "10.5", "LOAD_UNIT": "BHP", "OPR_FLG": "Y", "BILL_CYC_CD": "MRI"},
            {"ACCT_ID": "7", "DIV_CODE": "DIV501011", "LOAD": "0", "LOAD_UNIT": "KW", "OPR_FLG": "Y", "BILL_CYC_CD": "MRI"},
            {"ACCT_ID": "8", "DIV_CODE": "DIV501011", "LOAD": "5.0", "LOAD_UNIT": "", "OPR_FLG": "Y", "BILL_CYC_CD": "MRI"},
        ],
    )
    con = dpe.get_duckdb_connection(temp_dir=str(tmp_path / "spill"))
    try:
        con.execute("CREATE TABLE div_map (DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)")
        dpe.register_master_data_view(con, [fp], has_mapping=True)
        rows = dict(con.execute('SELECT "ACCT_ID", "LOAD_KW" FROM master_data ORDER BY 1').fetchall())
        assert rows["1"] == 5      # CEIL(4.95) * 1.0 = 5
        assert rows["2"] == 5      # CEIL(5.0) * 1.0 = 5
        assert rows["3"] == 5      # CEIL(5.0 * 0.9) = CEIL(4.5) = 5
        assert rows["4"] == 6      # CEIL(6 * 0.9) = CEIL(5.4) = 6
        assert rows["5"] == 4      # CEIL(5.0 * 0.746) = CEIL(3.73) = 4  (< 5 KW!)
        assert rows["6"] == 9      # CEIL(11 * 0.746) = CEIL(8.206) = 9
        assert rows["7"] is None   # zero load
        assert rows["8"] is None   # blank unit

        # Raw LOAD >= 5 gives 6 rows (includes 5 BHP + blank unit, excludes 4.95 KW)
        raw_cnt = dpe.count_matching_rows(con, [fp], filters=[{"field": "LOAD", "op": ">=", "value": 5}])
        # Converted LOAD_KW >= 5 gives 5 rows (matches MRI Analysis!)
        kw_cnt = dpe.count_matching_rows(con, [fp], filters=[{"field": "LOAD_KW", "op": ">=", "value": 5}])
        assert raw_cnt == 6
        assert kw_cnt == 5

        # NL query maps "load kw >= 5" -> LOAD_KW
        avail = ms.build_selectable_fields(["ACCT_ID", "DIV_CODE", "LOAD", "LOAD_UNIT", "OPR_FLG", "BILL_CYC_CD"])
        assert "LOAD_KW" in avail
        spec = parse_natural_language(
            "DISCOM wise count of consumers where load kw >= 5 and OPR_FLG is Y",
            avail,
            use_llm_if_configured=False,
        )
        assert any(f["field"] == "LOAD_KW" and f["op"] == ">=" and f["value"] == 5.0 for f in spec.filters)
    finally:
        con.close()


def test_empty_gzip_files_excluded_in_edited_sql_view(tmp_path: Path):
    """Empty 0-byte .csv.gz files must be skipped cleanly without schema mismatch or union_by_name OOM."""
    data_dir = tmp_path / "empty_mix"
    valid_fp = _create_sample_csv_gz(
        data_dir / "MVVNL" / "MVVNL_DIV332542_NOV_2026.csv.gz",
        [
            {"ACCT_ID": "1", "DIV_CODE": "DIV332542", "LOAD": "5.0", "LOAD_UNIT": "KW", "OPR_FLG": "Y", "BILL_CYC_CD": "MRI", "BILLED_AMOUNT": "100.5", "TOTAL_OUTSTANDING": "250.25"},
            {"ACCT_ID": "2", "DIV_CODE": "DIV332542", "LOAD": "5.0", "LOAD_UNIT": "BHP", "OPR_FLG": "Y", "BILL_CYC_CD": "HV", "BILLED_AMOUNT": "50.0", "TOTAL_OUTSTANDING": "75.0"},
        ],
    )
    empty_fp = data_dir / "DVVNL" / "DVVNL_DIV211321_NOV_2026.csv.gz"
    empty_fp.parent.mkdir(parents=True, exist_ok=True)
    with gzip.open(empty_fp, "wb"):
        pass

    kept, skipped = dpe.filter_nonempty_files([str(empty_fp), valid_fp])
    assert skipped == 1
    assert kept == [valid_fp]

    con = dpe.get_duckdb_connection(temp_dir=str(tmp_path / "spill"))
    try:
        con.execute("CREATE TABLE div_map (DIV_CODE VARCHAR, DIVISION_NAME VARCHAR, CIRCLE_NAME VARCHAR, ZONE_NAME VARCHAR, DISCOM VARCHAR, DISTRICT VARCHAR)")
        dpe.register_master_data_view(con, [str(empty_fp), valid_fp], has_mapping=True)
        sql = (
            'SELECT "DISCOM", COUNT(*) AS "Count_of_ACCT_ID", '
            'SUM(TRY_CAST("BILLED_AMOUNT" AS DOUBLE)) AS "Sum_of_BILLED_AMOUNT", '
            'SUM(TRY_CAST("TOTAL_OUTSTANDING" AS DOUBLE)) AS "Sum_of_TOTAL_OUTSTANDING" '
            'FROM master_data '
            'WHERE TRY_CAST("LOAD_KW" AS DOUBLE) >= 5 AND "OPR_FLG" = \'Y\' AND "BILL_CYC_CD" IN (\'MRI\', \'HV\') '
            'GROUP BY "DISCOM" ORDER BY 1'
        )
        df = con.execute(sql).df()
        assert len(df) == 1
        assert int(df.iloc[0]["Count_of_ACCT_ID"]) == 1
        assert float(df.iloc[0]["Sum_of_BILLED_AMOUNT"]) == pytest.approx(100.5)
        assert float(df.iloc[0]["Sum_of_TOTAL_OUTSTANDING"]) == pytest.approx(250.25)
        assert dpe.count_matching_rows(
            con,
            [str(empty_fp), valid_fp],
            filters=[
                {"field": "LOAD_KW", "op": ">=", "value": 5},
                {"field": "OPR_FLG", "op": "=", "value": "Y"},
                {"field": "BILL_CYC_CD", "op": "IN", "value": ["MRI", "HV"]},
            ],
        ) == 1
    finally:
        con.close()


def test_parse_sql_notes_flat_strings_and_single_pass_download(sample_env):
    """Regression: spec.notes must contain only strings and download_server verifies expected_count in 1 pass."""
    import urllib.request
    from download_server import register_download_link
    from nl_query_builder import parse_sql_to_pivot_spec

    sql = (
        'SELECT "DISCOM", COUNT(*) AS "Count_of_ACCT_ID" '
        'FROM master_data '
        'WHERE TRY_CAST("LOAD_KW" AS DOUBLE) >= 5 AND "OPR_FLG" = \'Y\' AND "BILL_CYC_CD" IN (\'MRI\', \'HV\') '
        'GROUP BY "DISCOM" ORDER BY 1'
    )
    spec = parse_sql_to_pivot_spec(sql, ["DISCOM", "ACCT_ID", "LOAD_KW", "OPR_FLG", "BILL_CYC_CD"])
    assert spec.notes
    assert all(isinstance(n, str) for n in spec.notes)
    assert "Filter: LOAD_KW >= 5.0" in " | ".join(spec.notes)

    _con, _data_dir, files, _tmp = sample_env
    url = register_download_link(
        file_list=files,
        filters=[{"field": "OPR_FLG", "op": "=", "value": "Y"}, {"field": "BILL_CYC_CD", "op": "IN", "value": ["MRI", "HV"]}],
        filename_stem="single_pass",
        expected_count=4,
    )
    with urllib.request.urlopen(url, timeout=15) as resp:
        assert resp.status == 200
        assert (resp.headers.get("Content-Type") or "").startswith("text/csv")
        assert (resp.headers.get("Content-Disposition") or "").endswith('_consumers.csv"')
        assert resp.headers.get("X-Parity-Status") == "OK"
        assert int(resp.headers.get("X-Row-Count")) == 4
        body = resp.read().decode("utf-8")
    assert len([ln for ln in body.splitlines() if ln.strip()]) - 1 == 4

    # 0-row CSV export counts cleanly as 0 rows
    url_zero = register_download_link(
        file_list=files,
        filters=[{"field": "OPR_FLG", "op": "=", "value": "NONEXISTENT_FLAG"}],
        filename_stem="zero_rows",
        expected_count=0,
    )
    with urllib.request.urlopen(url_zero, timeout=15) as resp_zero:
        assert resp_zero.status == 200
        assert resp_zero.headers.get("X-Parity-Status") == "OK"
        assert int(resp_zero.headers.get("X-Row-Count")) == 0
        body_zero = resp_zero.read().decode("utf-8")
    assert len([ln for ln in body_zero.splitlines() if ln.strip()]) - 1 == 0


def test_parse_structured_nl_inputs():
    from nl_query_builder import parse_structured_nl_inputs

    avail = ["DISCOM", "SUPPLY_TYPE", "CON_STATUS", "ACCT_ID", "BILLED_AMOUNT", "TOTAL_OUTSTANDING", "LOAD_KW", "OPR_FLG", "BILL_CYC_CD"]
    spec = parse_structured_nl_inputs(
        rows_text="DISCOM, SUPPLY_TYPE",
        cols_text="CON_STATUS",
        values_text="count of consumers, total billed amount",
        filters_text="load kw >= 5 and OPR_FLG is Y and billing cycle is MRI or HV",
        available_fields=avail,
    )
    assert spec.row_fields == ["DISCOM", "SUPPLY_TYPE"]
    assert spec.col_field == "CON_STATUS"
    assert len(spec.value_fields) == 2
    assert any(f["field"] == "LOAD_KW" and f["op"] == ">=" and f["value"] == 5.0 for f in spec.filters)
    assert any(f["field"] == "OPR_FLG" and f["op"] == "=" and f["value"] == "Y" for f in spec.filters)
    assert any(f["field"] == "BILL_CYC_CD" and f["op"] == "IN" and f["value"] == ["MRI", "HV"] for f in spec.filters)
    assert all(isinstance(n, str) for n in spec.notes)


def test_standalone_interactive_nl_and_csv_list_yes_no(sample_env):
    """Verify standalone conversational SQL Agent loop prints summary at CMD, then downloads NL-requested CSV list."""
    _con, data_dir, _files, tmp = sample_env
    script = PROJECT_ROOT / "master_analysis_standalone.py"

    # Case 1: Chat prompt -> follow-up edit -> 'run' -> CMD summary -> download KESCO slice -> done
    out_slice = tmp / "standalone_nl_slice"
    proc_slice = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--no-cache", "--no-gui", "--output", str(out_slice)],
        input="DISCOM wise count of consumers where OPR_FLG is Y\nadd total billed amount\nrun\nKESCO\n\n",
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc_slice.returncode == 0, f"STDOUT:\n{proc_slice.stdout}\nSTDERR:\n{proc_slice.stderr}"
    assert "[DRAFT SQL]" in proc_slice.stdout
    assert "[SUMMARY TABLE]" in proc_slice.stdout
    assert "GRAND TOTAL" in proc_slice.stdout
    assert proc_slice.stdout.index("[SUMMARY TABLE]") < proc_slice.stdout.index("[LIST DOWNLOAD]")
    assert "[PARITY OK]" in proc_slice.stdout
    assert list(out_slice.glob("master_pivot_summary_*.csv"))
    kesco_csvs = list(out_slice.glob("KESCO_*_consumers.csv"))
    assert len(kesco_csvs) == 1
    summaries = list(out_slice.glob("master_pivot_summary_*.xlsx"))
    assert summaries
    wb = openpyxl.load_workbook(summaries[0])
    ws = wb.active
    has_row_link = any(ws.cell(row=r, column=1).hyperlink is not None for r in range(5, ws.max_row))
    wb.close()
    assert has_row_link is True

    # Case 2: Chat prompt -> 'run' -> CMD summary -> "none" skips list export
    out_no = tmp / "standalone_nl_no"
    proc_no = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--no-cache", "--no-gui", "--output", str(out_no)],
        input="DISCOM wise count of consumers where OPR_FLG is Y\nrun\nnone\n",
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc_no.returncode == 0, f"STDOUT:\n{proc_no.stdout}\nSTDERR:\n{proc_no.stderr}"
    assert "[SUMMARY TABLE]" in proc_no.stdout
    assert "[SUMMARY CSV]" in proc_no.stdout
    assert "Skipped consumer-wise list export" in proc_no.stdout
    assert list(out_no.glob("master_pivot_summary_*.csv"))
    assert list(out_no.glob("master_pivot_summary_*.xlsx"))
    assert not list(out_no.glob("master_detail_list_*.csv"))

    # Case 3: Chat prompt -> 'run' -> CMD summary -> "each group" splits per-group CSVs
    out_split = tmp / "standalone_nl_split"
    proc_split = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--no-cache", "--no-gui", "--output", str(out_split)],
        input="DISCOM wise count of consumers where OPR_FLG is Y\nrun\neach group\n\n",
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc_split.returncode == 0, f"STDOUT:\n{proc_split.stdout}\nSTDERR:\n{proc_split.stderr}"
    assert "[SPLIT CSV]" in proc_split.stdout
    assert len(list(out_split.glob("groups_*/*_consumers.csv"))) >= 1


def test_nl_optional_spaces_contains_substring_and_fuzzy_col():
    """Regression: parse 'opr_flg =y', 'opr_flg=Y', and 'mtr_config_typ_cd contains OA substring'."""
    from nl_query_builder import parse_structured_nl_inputs
    import master_analysis_standalone as mas

    avail = ["DISCOM", "ACCT_ID", "OPR_FLG", "MTR_CONFIG_TY_CD", "MTR_TYPE_CD"]
    spec = parse_structured_nl_inputs(
        rows_text="DISCOM",
        cols_text="",
        values_text="count of consumers",
        filters_text="opr_flg =y and mtr_config_typ_cd contains OA substring",
        available_fields=avail,
    )
    assert any(f["field"] == "OPR_FLG" and f["op"] == "=" and f["value"] == "y" for f in spec.filters)
    assert any(f["field"] == "MTR_CONFIG_TY_CD" and f["op"] == "LIKE" and f["value"] == "OA" for f in spec.filters)
    assert any("MTR_CONFIG_TY_CD" in w for w in spec.warnings)

    spec_nospace = parse_structured_nl_inputs("DISCOM", "", "count of consumers", "opr_flg=Y", avail)
    assert spec_nospace.filters == [{"field": "OPR_FLG", "op": "=", "value": "Y"}]

    _r, _c, _v, cli_flts, _lim = mas.parse_structured_nl_cli(
        "DISCOM", "", "count of consumers", "opr_flg =y and mtr_config_typ_cd contains OA substring", avail
    )
    assert {"field": "OPR_FLG", "op": "=", "value": "y"} in cli_flts
    assert {"field": "MTR_CONFIG_TY_CD", "op": "LIKE", "value": "OA"} in cli_flts


def test_rule15_parquet_cache_lifecycle_and_parity(sample_env):
    """Rule #15: Option 1 creates no Parquet/, Option 2 builds & incrementally refreshes, Option 3 validates & matches 1:1."""
    import parquet_cache as pc

    con, data_dir, files, _tmp = sample_env
    pq_dir = pc.resolve_parquet_dir(str(data_dir))
    assert not pq_dir.exists()

    # Option 1 status check leaves source untouched and creates no Parquet dir
    rep_before = pc.inspect_cache_status(str(data_dir), files, con=con)
    assert rep_before.parquet_dir_exists is False
    assert not pq_dir.exists()
    assert len(rep_before.new_files) == len(files)

    # Option 2 build cache inside <source_dir>/Parquet/
    rep_built, stats1 = pc.build_or_refresh_parquet_cache(con, str(data_dir), files, compression="ZSTD", verify_sha256=True)
    assert pq_dir.is_dir()
    assert (pq_dir / pc.MANIFEST_FILENAME).is_file()
    assert stats1["converted_count"] == len(files)
    assert stats1["reused_count"] == 0
    assert not stats1["failed_files"]
    assert rep_built.is_ready_for_use is True

    # Incremental refresh reuses unchanged files (0 reconverted)
    rep_reused, stats2 = pc.build_or_refresh_parquet_cache(con, str(data_dir), files, compression="ZSTD", verify_sha256=True)
    assert stats2["converted_count"] == 0
    assert stats2["reused_count"] == len(files)
    assert rep_reused.is_ready_for_use is True

    # Option 3 deep validate matches original CSV/CSV.GZ counts 1:1
    rep_use = pc.inspect_cache_status(str(data_dir), files, con=con, verify_sha256=True, deep_validate_parquet=True)
    assert rep_use.is_ready_for_use is True
    pq_files = pc.resolve_active_file_list(files, pc.MODE_USE, rep_use)
    assert dpe.count_matching_rows(con, files) == dpe.count_matching_rows(con, pq_files)


def test_case_insensitive_filters_arrear_bucket_and_extras(sample_env):
    """Covers case-insensitive filters, ARREAR_BUCKET, saved queries, derived KPIs, DQ audit, MoM & audit JSON."""
    from dataclasses import replace as dc_replace
    from config import CONFIG
    import analytics_extras as ae

    con, data_dir, files, tmp = sample_env

    # Case-sensitive returns 0 for lowercase 'y'; case-insensitive matches 4+
    cs_cnt = dpe.count_matching_rows(con, files, filters=[{"field": "OPR_FLG", "op": "=", "value": "y"}], config=CONFIG)
    ci_cfg = dc_replace(CONFIG, case_insensitive_filters=True)
    ci_cnt = dpe.count_matching_rows(con, files, filters=[{"field": "OPR_FLG", "op": "=", "value": "y"}], config=ci_cfg)
    assert cs_cnt == 0
    assert ci_cnt > 0

    # ARREAR_BUCKET derived column works cleanly on data containing TOTAL_OUTSTANDING
    ab_fp = _create_sample_csv_gz(
        tmp / "ab_data" / "KESCO" / "KESCO_DIV501011_NOV_2026.csv.gz",
        [
            {"ACCT_ID": "1", "DIV_CODE": "DIV501011", "TOTAL_OUTSTANDING": "0"},
            {"ACCT_ID": "2", "DIV_CODE": "DIV501011", "TOTAL_OUTSTANDING": "5000"},
            {"ACCT_ID": "3", "DIV_CODE": "DIV501011", "TOTAL_OUTSTANDING": "25000"},
            {"ACCT_ID": "4", "DIV_CODE": "DIV501011", "TOTAL_OUTSTANDING": "150000"},
        ],
    )
    dpe.register_master_data_view(con, [ab_fp], has_mapping=True)
    bkt_vals = {r[0] for r in con.execute('SELECT DISTINCT "ARREAR_BUCKET" FROM master_data').fetchall()}
    assert "0 or Credit" in bkt_vals and "<= 10,000" in bkt_vals and "> 1,00,000" in bkt_vals

    # Saved query preset round-trip
    sq_path = tmp / "saved_queries.json"
    ae.save_query_preset("TestPreset", {"rows": "DISCOM", "cols": "", "values": "count of consumers", "filters": "OPR_FLG is Y"}, sq_path)
    loaded = ae.load_saved_queries(sq_path)
    assert "TestPreset" in loaded["presets"]
    assert ae.delete_query_preset("TestPreset", sq_path) is True

    # Derived KPIs
    sum_df = pd.DataFrame([
        {"DISCOM": "DVVNL", "Count of ACCT_ID": 100, "Sum of BILLED_AMOUNT": 1000.0, "Sum of TOTAL_PAY_AMT": 800.0, "Sum of TOTAL_OUTSTANDING": 2000.0},
        {"DISCOM": "KESCO", "Count of ACCT_ID": 100, "Sum of BILLED_AMOUNT": 500.0, "Sum of TOTAL_PAY_AMT": 500.0, "Sum of TOTAL_OUTSTANDING": 0.0},
    ])
    v_specs = [
        {"field": "ACCT_ID", "agg": "COUNT", "label": "Count of ACCT_ID", "alias": "Count of ACCT_ID"},
        {"field": "BILLED_AMOUNT", "agg": "SUM", "label": "Sum of BILLED_AMOUNT", "alias": "Sum of BILLED_AMOUNT"},
        {"field": "TOTAL_PAY_AMT", "agg": "SUM", "label": "Sum of TOTAL_PAY_AMT", "alias": "Sum of TOTAL_PAY_AMT"},
        {"field": "TOTAL_OUTSTANDING", "agg": "SUM", "label": "Sum of TOTAL_OUTSTANDING", "alias": "Sum of TOTAL_OUTSTANDING"},
    ]
    kpi_df = ae.apply_derived_kpis(sum_df, v_specs)
    assert float(kpi_df.iloc[0]["% Share of Consumers"]) == pytest.approx(50.0)
    assert float(kpi_df.iloc[0]["Collection Efficiency (%)"]) == pytest.approx(80.0)
    assert float(kpi_df.iloc[0]["Avg Dues per Consumer (INR)"]) == pytest.approx(20.0)

    # Data Quality Audit & MoM comparison
    aud = ae.run_data_quality_audit(con, files, has_mapping=True, config=CONFIG)
    assert aud["total_rows"] == 5
    mom = ae.run_mom_comparison(con, files, files, group_field="DISCOM", config=CONFIG)
    assert not mom.empty and (mom["Consumers_Diff"] == 0).all()

    # Export audit JSON sidecar
    meta_p = ae.write_export_audit_json(tmp / "dummy.csv", {"parity": "OK", "rows": 5})
    assert meta_p.is_file()


def test_standalone_parquet_cli_audit_and_sql(sample_env):
    """Rule #15 CLI flags: --build-cache, --use-cache, --audit, --sql, and --case-insensitive."""
    _con, data_dir, _files, tmp = sample_env
    script = PROJECT_ROOT / "master_analysis_standalone.py"
    out_dir = tmp / "cli_pq_out"

    # Option 2: --build-cache + --audit
    p_build = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--build-cache", "--audit", "--no-nl", "--skip-list", "--output", str(out_dir)],
        capture_output=True, text=True, check=False,
    )
    assert p_build.returncode == 0, f"STDOUT:\n{p_build.stdout}\nSTDERR:\n{p_build.stderr}"
    assert "[CACHE DONE]" in p_build.stdout
    assert "[AUDIT REPORT]" in p_build.stdout
    assert (data_dir / "Parquet" / "manifest.json").is_file()
    assert list(out_dir.glob("*.meta.json"))

    # Option 3: --use-cache + --sql
    p_sql = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--use-cache", "--sql", 'SELECT "DISCOM", COUNT(*) AS cnt FROM master_data GROUP BY 1 ORDER BY 1', "--output", str(out_dir)],
        capture_output=True, text=True, check=False,
    )
    assert p_sql.returncode == 0, f"STDOUT:\n{p_sql.stdout}\nSTDERR:\n{p_sql.stderr}"
    assert "[SQL RESULT]" in p_sql.stdout
    assert list(out_dir.glob("custom_sql_result_*.csv"))

    # Interactive cancel at Parquet prompt exits cleanly without starting analytics
    p_cancel = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--no-gui", "--output", str(out_dir)],
        input="C\n", capture_output=True, text=True, check=False,
    )
    assert p_cancel.returncode == 0
    assert "[CANCELLED]" in p_cancel.stdout


def test_sql_agent_multi_turn_conversation_and_clarifications():
    """Verify Antigravity-style multi-turn offline SQL Agent clarifies, refines, confirms, and resets."""
    from sql_agent import AgentSessionState, run_agent_turn

    avail = ["DISCOM", "SUPPLY_TYPE", "CON_STATUS", "ACCT_ID", "BILLED_AMOUNT", "TOTAL_OUTSTANDING", "LOAD", "LOAD_KW", "OPR_FLG", "BILL_CYC_CD"]
    st = AgentSessionState()

    # Turn 1: triggers LOAD vs LOAD_KW and lowercase 'y' clarifications
    t1 = run_agent_turn(st, "DISCOM wise count of consumers where load >= 5 and opr_flg =y", avail, runtime_provider="offline")
    assert "LOAD_KW" in t1.reply
    assert "'Y'" in t1.reply
    assert "SELECT" in t1.draft_sql

    # Turn 2: accept pending suggestions
    t2 = run_agent_turn(st, "yes", avail, runtime_provider="offline")
    assert "LOAD_KW" in t2.draft_sql
    assert "'Y'" in t2.draft_sql

    # Turn 3: add metric & limit
    t3 = run_agent_turn(st, "add total outstanding", avail, runtime_provider="offline")
    assert "TOTAL_OUTSTANDING" in t3.draft_sql

    t4 = run_agent_turn(st, "split by CON_STATUS", avail, runtime_provider="offline")
    assert "CON_STATUS" in t4.draft_sql

    t5 = run_agent_turn(st, "top 10", avail, runtime_provider="offline")
    assert "LIMIT 10" in t5.draft_sql

    # Turn 6: submit run
    t6 = run_agent_turn(st, "run", avail, runtime_provider="offline")
    assert t6.action == "run"
    assert "LIMIT 10" in t6.draft_sql

    # Turn 7: reset clears state
    t7 = run_agent_turn(st, "reset", avail, runtime_provider="offline")
    assert t7.action == "reset"
    assert st.draft_sql == ""
    assert st.spec is None


def test_sql_agent_billed_flag_prompt_brains_and_pii_safe_sampler(sample_env):
    """Covers exact BILLED_Flag prompt, Gemini default brain, period pattern, PII-safe format sampling, and standalone sync."""
    from config import CONFIG
    from sql_agent import (
        BRAIN_OPTIONS,
        AgentSessionState,
        derive_period_pattern,
        repair_sql_after_error,
        resolve_brain_status,
        run_agent_turn,
        sample_column_formats,
    )
    import master_analysis_standalone as mas

    # Default brain is Google Gemini (GEMINI_API_KEY) with OpenAI and Ollama selectable
    assert [b[0] for b in BRAIN_OPTIONS] == ["gemini", "openai_compatible", "ollama"]
    assert CONFIG.nl_llm_provider == "gemini"
    assert CONFIG.gemini_model == "gemini-flash-latest"
    assert "gemini-flash-lite-latest" in CONFIG.gemini_fallback_models
    pid_oai, _live_oai, badge_oai = resolve_brain_status(CONFIG, runtime_provider="openai", runtime_api_key="")
    assert pid_oai == "openai_compatible" and "OpenAI" in badge_oai
    pid, _live, badge = resolve_brain_status(CONFIG, runtime_provider="gemini", runtime_api_key="")
    assert pid == "gemini" and "Gemini" in badge
    pid_ol, live_ol, badge_ol = resolve_brain_status(CONFIG, runtime_provider="ollama")
    assert pid_ol == "ollama" and live_ol is True and "Ollama" in badge_ol

    # Period token derivation
    assert derive_period_pattern("November 2026") == "NOV-2026"
    assert derive_period_pattern("October 2026") == "OCT-2026"

    # Exact user prompt (multi-sentence, 'must be', 'should be either mri or hv only', BILLED_Flag)
    avail = ["DISCOM", "ACCT_ID", "LAST_BILL_DATE", "OPR_FLG", "BILL_CYC_CD", "NAME", "MOBILE_NO", "ADDRESS"]
    prompt = (
        "generate the summary with a column inserted as BILLED_Flag based on last bill date "
        "and generate discom wise summary of total number of consumers and billed consumers. "
        "opr flag must be Y and bill cycle code should be either mri or hv only."
    )
    st = AgentSessionState()
    res = run_agent_turn(st, prompt, avail, period_label="November 2026", runtime_provider="offline")
    assert "BILLED_Flag" in res.reply or "Billed_Consumers" in res.draft_sql
    assert "NOV-2026" in res.draft_sql
    assert "UPPER(TRIM(\"OPR_FLG\")) = 'Y'" in res.draft_sql
    assert "IN ('MRI', 'HV')" in res.draft_sql
    assert 'GROUP BY "DISCOM"' in res.draft_sql

    # PII-safe format sampling excludes NAME, MOBILE_NO, ADDRESS, ACCT_ID
    con, _data_dir, files, _tmp = sample_env
    samples = sample_column_formats(
        con, files, "check NAME MOBILE_NO ADDRESS ACCT_ID OPR_FLG BILL_CYC_CD", avail, config=CONFIG
    )
    for pii_col in ("NAME", "MOBILE_NO", "ADDRESS", "ACCT_ID"):
        assert pii_col not in samples
    assert "OPR_FLG" in samples

    # Standalone CLI parser handles same multi-sentence natural filter phrasing
    r_cli, _c_cli, _v_cli, flts_cli, _l_cli = mas.parse_nl_cli(prompt, avail)
    assert r_cli == ["DISCOM"]
    assert any(f["field"] == "OPR_FLG" and f["op"] == "=" and f["value"] == "Y" for f in flts_cli)
    assert any(f["field"] == "BILL_CYC_CD" and f["op"] == "IN" and f["value"] == ["MRI", "HV"] for f in flts_cli)

    # Error self-repair runs cleanly without crashing
    rep = repair_sql_after_error(st, res.draft_sql, "Binder Error: bad col", avail, period_label="November 2026", runtime_provider="offline")
    assert isinstance(rep.reply, str) and len(rep.reply) > 0


def test_format_filter_chip_handles_scalar_float_and_all_types():
    """Regression test: numeric float/int/str/None filter values must never crash with TypeError: 'float' object is not iterable."""
    from duckdb_pivot_engine import format_filter_chip

    assert format_filter_chip({"field": "LOAD_KW", "op": ">=", "value": 5.0}) == ("LOAD_KW >=", "5")
    assert format_filter_chip({"field": "LOAD_KW", "op": "<", "value": 7.5}) == ("LOAD_KW <", "7.5")
    assert format_filter_chip({"field": "TOTAL_OUTSTANDING", "op": ">", "value": 10000}) == ("TOTAL_OUTSTANDING >", "10000")
    assert format_filter_chip({"field": "DISCOM", "op": "=", "value": "MVVNL"}) == ("DISCOM =", "MVVNL")
    assert format_filter_chip({"field": "DISCOM", "op": "IN", "value": ["MVVNL", "KESCO"]}) == ("DISCOM:", "MVVNL, KESCO")
    assert format_filter_chip({"field": "DISCOM", "op": "IN", "value": []}) == ("DISCOM:", "(None)")
    assert format_filter_chip({"field": "LAST_BILL_DATE", "op": "IS NULL", "value": None}) == ("LAST_BILL_DATE", "IS NULL")
    assert format_filter_chip({"field": "OPR_FLG", "op": "IS NOT NULL", "value": None}) == ("OPR_FLG", "IS NOT NULL")
    assert format_filter_chip({"field": "REMARK", "op": "LIKE", "value": "OK"}) == ("REMARK LIKE", "OK")
    assert format_filter_chip({"field": "DIV_CODE", "op": "=", "value": None}) == ("DIV_CODE =:", "(None)")


def test_sql_agent_custom_load_range_bucket_and_compound_refinement():
    """Reproduces user's 2-turn prompt switching LOAD->LOAD_KW AND building custom LOAD_RANGE CASE WHEN buckets."""
    import duckdb
    import pandas as pd
    from sql_agent import AgentSessionState, run_agent_turn

    avail = ["DISCOM", "ACCT_ID", "LOAD", "LOAD_UNIT", "LOAD_KW", "OPR_FLG", "SUPPLY_TYPE"]
    st = AgentSessionState()
    run_agent_turn(st, "DISCOM wise count of consumers where load >= 5 and OPR_FLG = Y", avail, runtime_provider="offline")

    follow_up = "instead of load use load_kw and make a field with load_range having 0 to 4KW, 5 to 9KW, 10 to 50KW, 51 to 74KW and 75KW&above"
    res = run_agent_turn(st, follow_up, avail, runtime_provider="offline")

    assert 'AS "LOAD_RANGE"' in res.draft_sql
    assert '"LOAD_KW"' in res.draft_sql
    for lbl in ("0 to 4KW", "5 to 9KW", "10 to 50KW", "51 to 74KW", "75KW&above"):
        assert f"'{lbl}'" in res.draft_sql
    assert 'GROUP BY "DISCOM", "LOAD_RANGE"' in res.draft_sql
    # Conflicting LOAD_KW >= 5 filter should be dropped so '0 to 4KW' is visible (and noted in reply)
    assert "LOAD_KW >= 5" in res.reply

    # Execute generated SQL directly in DuckDB to verify bucket boundaries including decimals, NULL, and negative
    con = duckdb.connect(":memory:")
    df = pd.DataFrame([
        {"DISCOM": "MVVNL", "ACCT_ID": "1", "LOAD": "2", "LOAD_UNIT": "KW", "LOAD_KW": "2", "OPR_FLG": "Y"},
        {"DISCOM": "MVVNL", "ACCT_ID": "2", "LOAD": "4.5", "LOAD_UNIT": "KW", "LOAD_KW": "4.5", "OPR_FLG": "Y"},
        {"DISCOM": "MVVNL", "ACCT_ID": "3", "LOAD": "5", "LOAD_UNIT": "KW", "LOAD_KW": "5", "OPR_FLG": "Y"},
        {"DISCOM": "MVVNL", "ACCT_ID": "4", "LOAD": "10", "LOAD_UNIT": "KW", "LOAD_KW": "10", "OPR_FLG": "Y"},
        {"DISCOM": "MVVNL", "ACCT_ID": "5", "LOAD": "51", "LOAD_UNIT": "KW", "LOAD_KW": "51", "OPR_FLG": "Y"},
        {"DISCOM": "MVVNL", "ACCT_ID": "6", "LOAD": "80", "LOAD_UNIT": "KW", "LOAD_KW": "80", "OPR_FLG": "Y"},
        {"DISCOM": "MVVNL", "ACCT_ID": "7", "LOAD": "", "LOAD_UNIT": "KW", "LOAD_KW": "", "OPR_FLG": "Y"},
        {"DISCOM": "MVVNL", "ACCT_ID": "8", "LOAD": "-1", "LOAD_UNIT": "KW", "LOAD_KW": "-1", "OPR_FLG": "Y"},
    ])
    con.register("master_data", df)
    out = con.execute(res.draft_sql).df()
    con.close()
    got = dict(zip(out["LOAD_RANGE"], out["Count_of_ACCT_ID"]))
    assert got == {
        "0 to 4KW": 2,
        "5 to 9KW": 1,
        "10 to 50KW": 1,
        "51 to 74KW": 1,
        "75KW&above": 1,
        "-": 2,
    }


def test_gemini_latest_alias_and_free_tier_fallback(monkeypatch):
    """Verifies `gemini-flash-latest` auto-falls back to `gemini-flash-lite-latest` on HTTP 429/404."""
    import urllib.error
    import sql_agent

    called = []

    def _fake_call(msgs, sys_txt, api_key, model):
        called.append(model)
        if model == "gemini-flash-latest":
            raise urllib.error.HTTPError("https://example.com", 429, "Quota exceeded", {}, None)
        return {"reply": "ok", "sql": "", "ready_to_run": False}

    monkeypatch.setattr(sql_agent, "_call_gemini", _fake_call)
    res, used_mdl = sql_agent._call_gemini_with_fallback(
        [{"role": "user", "content": "hi"}], "sys", "dummy-key", "gemini-flash-latest"
    )
    assert res == {"reply": "ok", "sql": "", "ready_to_run": False}
    assert used_mdl == "gemini-flash-lite-latest"
    assert called == ["gemini-flash-latest", "gemini-flash-lite-latest"]
