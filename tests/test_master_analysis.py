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
    """Verify standalone script prompts for 4 NL inputs, prints summary at CMD, then downloads NL-requested CSV list."""
    _con, data_dir, _files, tmp = sample_env
    script = PROJECT_ROOT / "master_analysis_standalone.py"

    # Case 1: 4 NL inputs (Rows, Columns, Values, Filters) -> CMD summary -> download KESCO slice -> done
    out_slice = tmp / "standalone_nl_slice"
    proc_slice = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--no-gui", "--output", str(out_slice)],
        input="DISCOM\n\ncount of consumers\nOPR_FLG is Y\nKESCO\n\n",
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc_slice.returncode == 0, f"STDOUT:\n{proc_slice.stdout}\nSTDERR:\n{proc_slice.stderr}"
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

    # Case 2: 4 NL inputs -> CMD summary -> "none" skips list export
    out_no = tmp / "standalone_nl_no"
    proc_no = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--no-gui", "--output", str(out_no)],
        input="DISCOM\n\ncount of consumers\nOPR_FLG is Y\nnone\n",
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

    # Case 3: 4 NL inputs -> CMD summary -> "each group" splits per-group CSVs
    out_split = tmp / "standalone_nl_split"
    proc_split = subprocess.run(
        [sys.executable, str(script), "--input", str(data_dir), "--no-mapping", "--no-gui", "--output", str(out_split)],
        input="DISCOM\n\ncount of consumers\nOPR_FLG is Y\neach group\n\n",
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
