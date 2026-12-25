"""Comprehensive test suite for Data Analytics Studio MCP."""

from __future__ import annotations

import csv
import io
import json
import os
import sqlite3
import sys
import threading
import warnings
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import duckdb
import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from data_analytics_studio import __version__  # noqa: E402
from data_analytics_studio.cli import main as cli_main  # noqa: E402
from data_analytics_studio.config import DataAnalyticsConfig, DataAnalyticsError, load_config  # noqa: E402
from data_analytics_studio.engine import DataAnalyticsEngine  # noqa: E402
from data_analytics_studio.loader import validate_url_ssrf  # noqa: E402
from data_analytics_studio.mcp_server import (  # noqa: E402
    SERVER_NAME,
    TOOL_DEFINITIONS,
    DataAnalyticsMCPServer,
)
from data_analytics_studio.sql_guard import SQLSecurityError, validate_read_only_sql  # noqa: E402


def _strip_descriptions(obj: Any) -> Any:
    if isinstance(obj, dict):
        return {k: _strip_descriptions(v) for k, v in obj.items() if k != "description"}
    if isinstance(obj, list):
        return [_strip_descriptions(x) for x in obj]
    return obj


def _call_mcp(
    server: DataAnalyticsMCPServer,
    name: str,
    arguments: Dict[str, Any],
) -> Tuple[Dict[str, Any], bool]:
    resp = server.handle_message(
        {
            "jsonrpc": "2.0",
            "id": 1,
            "method": "tools/call",
            "params": {"name": name, "arguments": arguments},
        }
    )
    assert resp is not None
    result = resp["result"]
    payload = json.loads(result["content"][0]["text"])
    return payload, bool(result.get("isError"))


# ---------------------------------------------------------------------------
# Local HTTP fixture for remote dataset loading & SSRF verification
# ---------------------------------------------------------------------------
class _HTTPFixtureState:
    def __init__(self) -> None:
        self.files: Dict[str, Tuple[bytes, str]] = {}
        self.seen_headers: List[Dict[str, str]] = []


def _start_http_server(state: _HTTPFixtureState) -> Tuple[ThreadingHTTPServer, str]:
    class Handler(BaseHTTPRequestHandler):
        protocol_version = "HTTP/1.1"

        def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
            return

        def do_GET(self) -> None:  # noqa: N802
            state.seen_headers.append({k.lower(): v for k, v in self.headers.items()})
            if self.path not in state.files:
                self.send_response(404)
                self.send_header("Content-Length", "0")
                self.end_headers()
                return
            data, ctype = state.files[self.path]
            self.send_response(200)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

    srv = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    port = srv.server_address[1]
    thread = threading.Thread(target=srv.serve_forever, daemon=True)
    thread.start()
    return srv, f"http://127.0.0.1:{port}"


# ---------------------------------------------------------------------------
# 1. Manifest Validity & 1:1 Parity Tests
# ---------------------------------------------------------------------------
def test_manifest_validity_and_tool_parity() -> None:
    manifest_path = ROOT / "manifest.avemo.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))

    assert manifest["schemaVersion"] == "1"
    assert manifest["slug"] == "data-analytics-studio"
    assert manifest["version"] == __version__ == "1.0.1"
    assert manifest["category"] == "automation"
    assert isinstance(manifest["tags"], list)
    assert 1 <= len(manifest["tags"]) <= 10
    assert manifest["homepageUrl"] == "https://github.com/juliusyolo/data-analytics-studio-mcp"
    assert manifest["docsUrl"] == "https://github.com/juliusyolo/data-analytics-studio-mcp#readme"
    assert manifest["driver"]["args"] == [
        "--quiet",
        "--from",
        "git+https://github.com/juliusyolo/data-analytics-studio-mcp@v1.0.1",
        "data-analytics-studio-mcp",
    ]

    # All secrets MUST be optional (zero-secret quick start)
    secrets_schema = manifest.get("secretsSchema", {})
    assert set(secrets_schema.keys()) == {"s3AccessKeyId", "s3SecretAccessKey", "httpAuthHeader"}
    for key, spec in secrets_schema.items():
        assert spec["required"] is False, f"Secret {key} must be optional"

    # Config defaults
    cfg_schema = manifest["configSchema"]
    assert cfg_schema["outputDir"]["defaultValue"] == "~/data-analytics-outputs"
    assert cfg_schema["memoryLimit"]["defaultValue"] == "2GB"
    assert cfg_schema["threads"]["defaultValue"] == 2
    assert cfg_schema["defaultMaxRows"]["defaultValue"] == 200
    assert cfg_schema["chartDpi"]["defaultValue"] == 200

    # Exact 1:1 parity between manifest actions and MCP TOOL_DEFINITIONS
    actions = manifest["actions"]
    assert len(actions) == 8
    assert len(TOOL_DEFINITIONS) == 8

    expected_risks = {
        "data_doctor": "read",
        "data_inspect_workbook": "read",
        "data_profile": "read",
        "data_query_sql": "read",
        "data_transform_export": "write",
        "data_reconcile": "write",
        "data_export_excel": "write",
        "data_render_chart": "write",
    }

    action_names = [a["name"] for a in actions]
    tool_names = [t["name"] for t in TOOL_DEFINITIONS]
    assert action_names == tool_names == list(expected_risks.keys())

    for action, tool in zip(actions, TOOL_DEFINITIONS):
        assert action["name"] == tool["name"]
        assert action["description"] == tool["description"]
        assert action["risk"] == expected_risks[action["name"]]
        expected_ro = action["risk"] == "read"
        assert tool["annotations"]["readOnlyHint"] is expected_ro
        assert _strip_descriptions(action["inputSchema"]) == _strip_descriptions(tool["inputSchema"])


# ---------------------------------------------------------------------------
# 2. Stdio MCP Roundtrip & Secret Redaction Tests
# ---------------------------------------------------------------------------
def test_stdio_mcp_roundtrip_and_secret_redaction(tmp_path: Path) -> None:
    secret_tok = "Bearer super_secret_api_token_987654"
    cfg = DataAnalyticsConfig(
        output_dir=tmp_path / "out",
        s3_access_key_id="AKIA_FAKE_KEY_12345",
        s3_secret_access_key="SUPER_SECRET_S3_VALUE_XYZ",
        http_auth_header=secret_tok,
    ).validate()
    server = DataAnalyticsMCPServer(cfg)

    requests_lines = "\n".join(
        [
            json.dumps({"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2024-11-05"}}),
            json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}),
            json.dumps({"jsonrpc": "2.0", "id": 2, "method": "ping"}),
            json.dumps({"jsonrpc": "2.0", "id": 3, "method": "tools/list"}),
            json.dumps({"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {"name": "data_doctor", "arguments": {}}}),
            json.dumps({"jsonrpc": "2.0", "id": 5, "method": "unknown/method"}),
            "{invalid-json",
        ]
    ) + "\n"

    inp = io.StringIO(requests_lines)
    out = io.StringIO()
    rc = server.serve_stdio(inp=inp, out=out)
    assert rc == 0

    lines = [json.loads(line) for line in out.getvalue().splitlines() if line.strip()]
    assert len(lines) == 6  # notification produces no response

    # 1. initialize
    assert lines[0]["id"] == 1
    assert lines[0]["result"]["serverInfo"]["name"] == SERVER_NAME
    assert lines[0]["result"]["serverInfo"]["version"] == __version__

    # 2. ping
    assert lines[1]["id"] == 2
    assert lines[1]["result"] == {}

    # 3. tools/list
    assert lines[2]["id"] == 3
    assert len(lines[2]["result"]["tools"]) == 8

    # 4. data_doctor — must succeed and never leak secrets
    doc_text = lines[3]["result"]["content"][0]["text"]
    assert lines[3]["result"]["isError"] is False
    doc_payload = json.loads(doc_text)
    assert doc_payload["ok"] is True
    assert doc_payload["duckdb_isolated_check"] is True
    assert doc_payload["config"]["s3_credentials_configured"] is True
    assert doc_payload["config"]["http_auth_header_configured"] is True
    assert "AKIA_FAKE_KEY_12345" not in doc_text
    assert "SUPER_SECRET_S3_VALUE_XYZ" not in doc_text
    assert "super_secret_api_token_987654" not in doc_text

    # 5. unknown method
    assert lines[4]["error"]["code"] == -32601

    # 6. parse error
    assert lines[5]["error"]["code"] == -32700

    # Verify error redaction even if a secret appears in a raised exception message
    payload, is_err = _call_mcp(
        server,
        "data_inspect_workbook",
        {"source": f"/nonexistent/SUPER_SECRET_S3_VALUE_XYZ/file.xlsx"},
    )
    assert is_err is True
    assert "SUPER_SECRET_S3_VALUE_XYZ" not in payload["error"]
    assert "***REDACTED***" in payload["error"]


# ---------------------------------------------------------------------------
# 3. SQL Guard Security Tests (Static + DuckDB Runtime Isolation)
# ---------------------------------------------------------------------------
@pytest.mark.parametrize(
    "good_sql",
    [
        "SELECT 1 + 1 AS total",
        "SELECT * FROM orders WHERE note = '; DROP TABLE orders; --'",
        "/* report */ WITH ranked AS (SELECT id, ROW_NUMBER() OVER (ORDER BY amount DESC) AS rn FROM orders) SELECT * FROM ranked;",
        "DESCRIBE orders",
        "SUMMARIZE orders",
        "SHOW TABLES",
        "EXPLAIN SELECT COUNT(*) FROM orders",
        "VALUES (1, 'a'), (2, 'b')",
        "PIVOT orders ON region USING SUM(amount)",
    ],
)
def test_sql_guard_allows_valid_read_only_queries(good_sql: str) -> None:
    cleaned = validate_read_only_sql(good_sql)
    assert cleaned
    assert not cleaned.endswith(";")


@pytest.mark.parametrize(
    "bad_sql",
    [
        "COPY (SELECT 1) TO '/tmp/exfil.csv'",
        "COPY orders TO '/tmp/exfil.parquet' (FORMAT PARQUET)",
        "DROP TABLE orders",
        "ATTACH '/tmp/evil.db' AS evil",
        "DETACH evil",
        "PRAGMA version",
        "INSTALL httpfs",
        "LOAD httpfs",
        "CREATE TABLE pwn (x INT)",
        "INSERT INTO orders VALUES (999)",
        "UPDATE orders SET amount = 0",
        "DELETE FROM orders",
        "ALTER TABLE orders ADD COLUMN hack INT",
        "CALL pragma_version()",
        "SET enable_external_access = true",
        "SELECT * FROM read_text('/etc/passwd')",
        "SELECT * FROM read_text ('/etc/passwd')",
        "SELECT * FROM '/etc/passwd'",
        "SELECT * FROM orders JOIN '/etc/passwd' ON true",
        "SELECT * FROM read_csv_auto('/etc/passwd')",
        "SELECT * FROM read_parquet('/tmp/secret.parquet')",
        "SELECT * FROM glob('/etc/*')",
        "SELECT getenv('HOME')",
        "SELECT * FROM duckdb_secrets()",
        "SELECT 1; DROP TABLE orders",
        "SELECT 1; SELECT 2",
        "WITH cte AS (SELECT 1) DELETE FROM orders",
        "WITH cte AS (SELECT 1) INSERT INTO orders VALUES (1)",
        "EXPLAIN DROP TABLE orders",
        "",
        "   -- just a comment",
    ],
)
def test_sql_guard_blocks_unsafe_queries(bad_sql: str) -> None:
    with pytest.raises(SQLSecurityError):
        validate_read_only_sql(bad_sql)


def test_query_sql_enforces_duckdb_external_access_lock(tmp_path: Path) -> None:
    csv_path = tmp_path / "mini.csv"
    csv_path.write_text("id,val\n1,10\n", encoding="utf-8")
    cfg = DataAnalyticsConfig(output_dir=tmp_path / "out").validate()
    engine = DataAnalyticsEngine(cfg)

    # Even a valid-looking query attempting a DuckDB external function is rejected
    with pytest.raises(SQLSecurityError):
        engine.query_sql({"mini": str(csv_path)}, "SELECT * FROM read_text('/etc/passwd')")

    # Verify runtime DuckDB configuration truly has external access disabled
    # (Using PRAGMA/current_setting is blocked by SQL guard; test directly on loader helper)
    from data_analytics_studio.loader import analytics_session, lock_duckdb_connection

    with analytics_session(cfg) as (con, _):
        lock_duckdb_connection(con)
        with pytest.raises(duckdb.Error):
            con.execute(f"SELECT * FROM read_csv_auto('{csv_path}')")
        with pytest.raises(duckdb.Error):
            con.execute("SET enable_external_access = true")


# ---------------------------------------------------------------------------
# 4. Multi-Format Loading, SSRF Protection & Cross-Format SQL JOIN
# ---------------------------------------------------------------------------
def _create_sample_xlsx(path: Path) -> None:
    wb = openpyxl.Workbook()
    ws_meta = wb.active
    ws_meta.title = "Meta"
    ws_meta.append(["campaign_id", "channel", "spend"])
    ws_meta.append(["CMP-1", "Meta Ads", 120.50])
    ws_meta.append(["CMP-2", "Meta Ads", 85.00])

    ws_google = wb.create_sheet("Google")
    ws_google.append(["campaign_id", "channel", "spend"])
    ws_google.append(["CMP-3", "Google Ads", 200.00])
    wb.save(str(path))


def _create_sample_sqlite(path: Path) -> None:
    con = sqlite3.connect(str(path))
    try:
        con.execute("CREATE TABLE customers (customer_id TEXT PRIMARY KEY, name TEXT, tier TEXT)")
        con.executemany(
            "INSERT INTO customers VALUES (?, ?, ?)",
            [
                ("C01", "Alice", "VIP"),
                ("C02", "Bob", "Standard"),
                ("C03", "陈明", "VIP"),
            ],
        )
        con.execute("CREATE TABLE regions (region_code TEXT, region_name TEXT)")
        con.executemany(
            "INSERT INTO regions VALUES (?, ?)",
            [("US", "North America"), ("CN", "华东")],
        )
        con.commit()
    finally:
        con.close()


def test_ssrf_blocks_private_urls_by_default() -> None:
    for blocked in (
        "http://127.0.0.1:8080/data.csv",
        "http://localhost/data.csv",
        "http://169.254.169.254/latest/meta-data/",
        "http://10.0.0.5/internal.csv",
        "http://[::1]/data.csv",
    ):
        with pytest.raises(DataAnalyticsError):
            validate_url_ssrf(blocked, allow_private_urls=False)


def test_multiformat_cross_join_and_http_loading(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    # 1. Local CSV
    orders_csv = tmp_path / "orders.csv"
    orders_csv.write_text(
        "order_id,customer_id,campaign_id,region_code,amount\n"
        "O1,C01,CMP-1,US,500.00\n"
        "O2,C02,CMP-2,US,250.00\n"
        "O3,C03,CMP-1,CN,800.00\n",
        encoding="utf-8",
    )

    # 2. Local JSONL
    refunds_jsonl = tmp_path / "refunds.jsonl"
    refunds_jsonl.write_text(
        '{"order_id": "O2", "refund_amount": 50.0}\n'
        '{"order_id": "O3", "refund_amount": 0.0}\n',
        encoding="utf-8",
    )

    # 3. Multi-sheet XLSX
    ads_xlsx = tmp_path / "ads.xlsx"
    _create_sample_xlsx(ads_xlsx)

    # 4. SQLite DB
    crm_db = tmp_path / "crm.sqlite"
    _create_sample_sqlite(crm_db)

    # 5. Remote HTTP CSV
    state = _HTTPFixtureState()
    state.files["/fx_rates.csv"] = (b"region_code,fx_rate\nUS,1.0\nCN,0.14\n", "text/csv")
    srv, base_url = _start_http_server(state)
    try:
        fx_url = f"{base_url}/fx_rates.csv"

        # Default config MUST block private localhost URL
        strict_engine = DataAnalyticsEngine(DataAnalyticsConfig(output_dir=tmp_path / "out").validate())
        with pytest.raises(DataAnalyticsError, match="SSRF"):
            strict_engine.query_sql({"fx": fx_url}, "SELECT * FROM fx")

        # Enable DATA_ANALYTICS_ALLOW_PRIVATE_URLS via env + optional httpAuthHeader
        monkeypatch.setenv("DATA_ANALYTICS_ALLOW_PRIVATE_URLS", "true")
        monkeypatch.setenv("DATA_ANALYTICS_HTTP_AUTH_HEADER", "Bearer local_test_token_123")
        monkeypatch.setenv("DATA_ANALYTICS_OUTPUT_DIR", str(tmp_path / "out"))
        cfg = load_config()
        assert cfg.allow_private_urls is True
        engine = DataAnalyticsEngine(cfg)

        sql = """
        WITH enriched AS (
            SELECT
                o.order_id,
                c.name AS customer_name,
                c.tier,
                a.channel,
                a.spend AS campaign_spend,
                o.amount - COALESCE(r.refund_amount, 0.0) AS net_amount,
                fx.fx_rate
            FROM orders o
            JOIN customers c ON o.customer_id = c.customer_id
            JOIN ads a ON o.campaign_id = a.campaign_id
            LEFT JOIN refunds r ON o.order_id = r.order_id
            JOIN fx ON o.region_code = fx.region_code
        )
        SELECT
            order_id,
            customer_name,
            tier,
            channel,
            net_amount,
            ROUND(net_amount * fx_rate, 2) AS usd_net,
            RANK() OVER (ORDER BY net_amount DESC) AS revenue_rank
        FROM enriched
        ORDER BY revenue_rank ASC
        """
        res = engine.query_sql(
            sources={
                "orders": str(orders_csv),
                "refunds": str(refunds_jsonl),
                "ads": {"path": str(ads_xlsx), "sheet": "Meta"},
                "customers": {"path": str(crm_db), "table": "customers"},
                "fx": fx_url,
            },
            sql=sql,
            max_rows=10,
        )
        assert res["ok"] is True
        assert res["total_rows"] == 3
        assert res["returned_rows"] == 3
        assert res["truncated"] is False
        assert res["rows"][0]["order_id"] == "O3"
        assert res["rows"][0]["customer_name"] == "陈明"
        assert res["rows"][0]["net_amount"] == 800.0
        assert res["rows"][0]["usd_net"] == 112.0
        assert res["rows"][0]["revenue_rank"] == 1
        assert res["rows"][2]["order_id"] == "O2"
        assert res["rows"][2]["net_amount"] == 200.0
        # Confirm auth header reached the HTTP server
        assert any(h.get("authorization") == "Bearer local_test_token_123" for h in state.seen_headers)
    finally:
        srv.shutdown()
        srv.server_close()


# ---------------------------------------------------------------------------
# 5. data_inspect_workbook (.xlsx & .sqlite)
# ---------------------------------------------------------------------------
def test_inspect_workbook_xlsx_and_sqlite(tmp_path: Path) -> None:
    cfg = DataAnalyticsConfig(output_dir=tmp_path / "out").validate()
    engine = DataAnalyticsEngine(cfg)

    xlsx_path = tmp_path / "multi.xlsx"
    _create_sample_xlsx(xlsx_path)
    res_xl = engine.inspect_workbook(str(xlsx_path), preview_rows=2)
    assert res_xl["ok"] is True
    assert res_xl["kind"] == "xlsx"
    assert res_xl["sheet_count"] == 2
    assert [s["name"] for s in res_xl["sheets"]] == ["Meta", "Google"]
    assert res_xl["sheets"][0]["headers"] == ["campaign_id", "channel", "spend"]
    assert res_xl["sheets"][0]["data_row_count"] == 2
    assert len(res_xl["sheets"][0]["preview_rows"]) == 2

    db_path = tmp_path / "crm.sqlite"
    _create_sample_sqlite(db_path)
    res_db = engine.inspect_workbook(str(db_path), preview_rows=2)
    assert res_db["ok"] is True
    assert res_db["kind"] == "sqlite"
    assert res_db["table_count"] == 2
    names = [t["name"] for t in res_db["tables"]]
    assert names == ["customers", "regions"]
    cust_tbl = res_db["tables"][0]
    assert cust_tbl["row_count"] == 3
    assert cust_tbl["column_count"] == 3
    assert len(cust_tbl["preview_rows"]) == 2


# ---------------------------------------------------------------------------
# 6. data_profile Statistical Profiling Tests
# ---------------------------------------------------------------------------
def test_profile_statistics_nulls_quantiles_topk_duplicates(tmp_path: Path) -> None:
    csv_path = tmp_path / "sales.csv"
    csv_path.write_text(
        "id,region,amount,status\n"
        "1,East,100.0,paid\n"
        "1,East,100.0,paid\n"
        "2,West,200.0,paid\n"
        "3,East,,refunded\n"
        "4,North,400.0,paid\n"
        "5,East,1000.0,pending\n",
        encoding="utf-8",
    )
    cfg = DataAnalyticsConfig(output_dir=tmp_path / "out").validate()
    engine = DataAnalyticsEngine(cfg)

    res = engine.profile(str(csv_path), top_k=2, sample_rows=3)
    assert res["ok"] is True
    assert res["row_count"] == 6
    assert res["column_count"] == 4
    assert res["duplicate_row_count"] == 1
    assert len(res["sample_rows"]) == 3

    cols = {c["name"]: c for c in res["columns"]}
    amt = cols["amount"]
    assert amt["logical_type"] == "numeric"
    assert amt["null_count"] == 1
    assert abs(amt["null_pct"] - 16.67) < 0.05
    assert amt["numeric_stats"]["min"] == 100.0
    assert amt["numeric_stats"]["max"] == 1000.0
    assert amt["numeric_stats"]["median"] == 200.0
    assert amt["numeric_stats"]["p95"] >= 400.0

    reg = cols["region"]
    assert reg["logical_type"] == "categorical"
    assert reg["distinct_count"] == 3
    assert reg["top_values"][0]["value"] == "East"
    assert reg["top_values"][0]["count"] == 4


# ---------------------------------------------------------------------------
# 7. data_reconcile + 5-sheet Excel Report + Duplicate Policies
# ---------------------------------------------------------------------------
def test_reconcile_full_workflow_and_excel_report(tmp_path: Path) -> None:
    stripe_csv = tmp_path / "stripe.csv"
    stripe_csv.write_text(
        "order_id,amount,currency\n"
        "ORD-1,100.00,USD\n"
        "ORD-2,200.005,USD\n"  # within 0.01 tolerance of 200.00
        "ORD-3,305.00,USD\n"   # mismatch vs 300.00 (+5.00)
        "ORD-4,50.00,USD\n",   # left-only
        encoding="utf-8",
    )
    ledger_csv = tmp_path / "ledger.csv"
    ledger_csv.write_text(
        "order_id,amount,currency\n"
        "ORD-1,100.00,USD\n"
        "ORD-2,200.00,USD\n"
        "ORD-3,300.00,USD\n"
        "ORD-5,75.00,USD\n",   # right-only
        encoding="utf-8",
    )

    cfg = DataAnalyticsConfig(output_dir=tmp_path / "out").validate()
    engine = DataAnalyticsEngine(cfg)

    res = engine.reconcile(
        left_source=str(stripe_csv),
        right_source=str(ledger_csv),
        join_keys=["order_id"],
        compare_columns=["amount", "currency"],
        tolerance=0.01,
        left_label="stripe",
        right_label="ledger",
        write_excel_report=True,
        output_name="stripe_vs_ledger.xlsx",
    )
    assert res["ok"] is True
    assert res["matched_count"] == 2       # ORD-1, ORD-2
    assert res["mismatch_count"] == 1      # ORD-3
    assert res["left_only_count"] == 1     # ORD-4
    assert res["right_only_count"] == 1    # ORD-5
    assert abs(res["left_total"] - 655.005) < 1e-6
    assert abs(res["right_total"] - 675.0) < 1e-6
    assert abs(res["net_diff"] - (-19.995)) < 1e-6
    assert res["sample_mismatches"][0]["order_id"] == "ORD-3"
    assert res["sample_mismatches"][0]["diff_amount"] == 5.0
    assert res["sample_left_only"][0]["order_id"] == "ORD-4"
    assert res["sample_right_only"][0]["order_id"] == "ORD-5"

    # Inspect generated 5-sheet Excel report via OpenPyXL
    report_path = Path(res["excel_report_path"])
    assert report_path.is_file()
    wb = openpyxl.load_workbook(str(report_path), data_only=False)
    try:
        assert wb.sheetnames == ["Summary", "Mismatches", "Left_Only", "Right_Only", "Matched"]
        sum_ws = wb["Summary"]
        summary_values = [sum_ws.cell(r, 2).value for r in range(1, sum_ws.max_row + 1)]
        assert any(isinstance(v, str) and v.startswith("=COUNTA('Mismatches'!") for v in summary_values)
        assert any(isinstance(v, str) and v.startswith("=COUNTA('Matched'!") for v in summary_values)
        assert wb["Mismatches"].freeze_panes == "A4"
    finally:
        wb.close()

    # Duplicate key policy tests
    dup_left = tmp_path / "dup_left.csv"
    dup_left.write_text(
        "order_id,amount\n"
        "ORD-1,40.0\n"
        "ORD-1,60.0\n",
        encoding="utf-8",
    )
    dup_right = tmp_path / "dup_right.csv"
    dup_right.write_text("order_id,amount\nORD-1,100.0\n", encoding="utf-8")

    with pytest.raises(DataAnalyticsError, match="Duplicate join keys"):
        engine.reconcile(str(dup_left), str(dup_right), ["order_id"], duplicate_key_policy="error")

    res_agg = engine.reconcile(str(dup_left), str(dup_right), ["order_id"], duplicate_key_policy="aggregate")
    assert res_agg["matched_count"] == 1
    assert res_agg["mismatch_count"] == 0
    assert res_agg["net_diff"] == 0.0

    res_first = engine.reconcile(str(dup_left), str(dup_right), ["order_id"], duplicate_key_policy="first")
    assert res_first["mismatch_count"] == 1
    assert res_first["sample_mismatches"][0]["diff_amount"] == -60.0


def test_tsv_json_loading_and_query_truncation(tmp_path: Path) -> None:
    tsv_file = tmp_path / "metrics.tsv"
    tsv_file.write_text("k\tval\n1\t10\n2\t20\n3\t30\n4\t40\n5\t50\n", encoding="utf-8")
    json_file = tmp_path / "labels.json"
    json_file.write_text(
        json.dumps([{"k": 1, "lbl": "one"}, {"k": 2, "lbl": "two"}, {"k": 3, "lbl": "three"}]),
        encoding="utf-8",
    )

    cfg = DataAnalyticsConfig(output_dir=tmp_path / "out").validate()
    engine = DataAnalyticsEngine(cfg)
    res = engine.query_sql(
        sources={"m": str(tsv_file), "l": str(json_file)},
        sql="SELECT m.k, m.val, l.lbl FROM m LEFT JOIN l ON m.k = l.k ORDER BY m.k",
        max_rows=2,
    )
    assert res["ok"] is True
    assert res["returned_rows"] == 2
    assert res["total_rows"] == 5
    assert res["truncated"] is True
    assert res["rows"][0] == {"k": 1, "val": 10, "lbl": "one"}


# ---------------------------------------------------------------------------
# 8. data_export_excel Executive Workbook & Live Formulas
# ---------------------------------------------------------------------------
def test_export_excel_formulas_freeze_panes_and_formatting(tmp_path: Path) -> None:
    orders_csv = tmp_path / "orders.csv"
    orders_csv.write_text(
        "region,orders,revenue,margin\n"
        "华东,120,45000.50,0.24\n"
        "北美,95,62000.00,0.31\n",
        encoding="utf-8",
    )
    cfg = DataAnalyticsConfig(output_dir=tmp_path / "out").validate()
    engine = DataAnalyticsEngine(cfg)

    res = engine.export_excel(
        sources={"orders": str(orders_csv)},
        sheets=[
            {
                "name": "Regional KPIs",
                "sql": "SELECT region, orders, revenue, margin FROM orders ORDER BY revenue DESC",
                "title": "Q1 区域业绩总览 (Regional KPIs)",
                "column_formats": {
                    "orders": "integer",
                    "revenue": "currency",
                    "margin": "percent",
                },
            },
            {
                "name": "Highlights",
                "rows": [
                    {"item": "New Logos", "count": 18, "arr": 144000.0},
                    {"item": "Expansions", "count": 7, "arr": 56000.0},
                ],
                "column_formats": {"count": "integer", "arr": "currency"},
            },
        ],
        theme="corporate_navy",
        freeze_panes=True,
        autofilter=True,
        summary_formulas=True,
        include_summary_sheet=True,
        output_name="q1_board_pack.xlsx",
    )

    assert res["ok"] is True
    assert res["sheet_count"] == 3
    xlsx_path = Path(res["output_path"])
    assert xlsx_path.is_file()

    wb = openpyxl.load_workbook(str(xlsx_path), data_only=False)
    try:
        assert wb.sheetnames == ["Summary", "Regional KPIs", "Highlights"]

        ws_reg = wb["Regional KPIs"]
        # Row 1 is banner title, Row 2 is header, Rows 3-4 are data, Row 5 is summary formula row
        assert ws_reg.freeze_panes == "A3"
        assert ws_reg.auto_filter.ref == "A2:D4"
        assert ws_reg["B5"].value == "=SUM(B3:B4)"
        assert ws_reg["C5"].value == "=SUM(C3:C4)"
        assert ws_reg["D5"].value == "=AVERAGE(D3:D4)"
        assert ws_reg["C3"].number_format == "$#,##0.00"
        assert ws_reg["D3"].number_format == "0.00%"

        ws_hi = wb["Highlights"]
        # No title banner -> header row 1, data rows 2-3, summary row 4
        assert ws_hi.freeze_panes == "A2"
        assert ws_hi["B4"].value == "=SUM(B2:B3)"
        assert ws_hi["C4"].value == "=SUM(C2:C3)"

        ws_sum = wb["Summary"]
        sum_formulas = [ws_sum.cell(r, 4).value for r in range(1, ws_sum.max_row + 1)]
        assert any(isinstance(v, str) and v.startswith("=SUM('Regional KPIs'!") for v in sum_formulas)
        assert any(isinstance(v, str) and v.startswith("=COUNTA('Highlights'!") for v in sum_formulas)
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# 9. data_render_chart (CJK + English, PNG & SVG, Multiple Chart Types)
# ---------------------------------------------------------------------------
def test_render_charts_cjk_english_png_and_svg(tmp_path: Path) -> None:
    cfg = DataAnalyticsConfig(output_dir=tmp_path / "charts", chart_dpi=150).validate()
    engine = DataAnalyticsEngine(cfg)

    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")

        # 1. Line chart (PNG, light theme, CJK + EN)
        res_line = engine.render_chart(
            chart_type="line",
            data=[
                {"month": "1月 Jan", "华东": 120, "北美": 95},
                {"month": "2月 Feb", "华东": 148, "北美": 110},
                {"month": "3月 Mar", "华东": 190, "北美": 135},
            ],
            x="month",
            y=["华东", "北美"],
            title="2026 Q1 月度营收趋势 (Monthly Revenue)",
            subtitle="单位: 万元 RMB",
            theme="light",
            output_format="png",
            show_values=True,
            output_name="line_cjk.png",
        )
        assert res_line["ok"] is True
        assert Path(res_line["output_path"]).is_file()
        assert res_line["size_bytes"] > 5000
        assert res_line["pixel_width"] >= 800
        assert res_line["pixel_height"] >= 450

        # 2. Stacked Bar (SVG, dark theme, from SQL query!)
        sales_csv = tmp_path / "channel_sales.csv"
        sales_csv.write_text(
            "quarter,organic,paid,partner\n"
            "Q1,120,80,30\n"
            "Q2,150,95,45\n"
            "Q3,180,110,55\n",
            encoding="utf-8",
        )
        res_stack = engine.render_chart(
            chart_type="stacked_bar",
            sources={"sales": str(sales_csv)},
            sql="SELECT quarter, organic, paid, partner FROM sales ORDER BY quarter",
            x="quarter",
            y=["organic", "paid", "partner"],
            title="渠道收入构成 (Revenue Mix)",
            theme="dark",
            output_format="svg",
            output_name="stacked_dark.svg",
        )
        assert res_stack["ok"] is True
        svg_path = Path(res_stack["output_path"])
        assert svg_path.is_file()
        svg_text = svg_path.read_text(encoding="utf-8")
        assert "<svg" in svg_text and len(svg_text) > 2000

        # 3. Funnel chart (PNG)
        res_funnel = engine.render_chart(
            chart_type="funnel",
            data=[
                {"stage": "访问 Visit", "users": 10000},
                {"stage": "注册 Sign Up", "users": 3200},
                {"stage": "试用 Trial", "users": 1150},
                {"stage": "付费 Paid", "users": 420},
            ],
            x="stage",
            y="users",
            title="获客转化漏斗 (Acquisition Funnel)",
            output_format="png",
            output_name="funnel.png",
        )
        assert res_funnel["ok"] is True
        assert res_funnel["size_bytes"] > 5000
        assert res_funnel["pixel_width"] >= 800

        # 4. Dual Axis chart (PNG)
        res_dual = engine.render_chart(
            chart_type="dual_axis",
            data=[
                {"month": "Jan", "revenue": 42000, "conv_rate": 2.4},
                {"month": "Feb", "revenue": 51000, "conv_rate": 2.9},
                {"month": "Mar", "revenue": 64000, "conv_rate": 3.5},
            ],
            x="month",
            y="revenue",
            y2="conv_rate",
            title="营收 vs 转化率 (Revenue vs Conversion Rate)",
            y_label="Revenue ($)",
            y2_label="Conversion (%)",
            output_format="png",
            output_name="dual_axis.png",
        )
        assert res_dual["ok"] is True
        assert res_dual["size_bytes"] > 5000

        # 5. Additional chart types smoke test: barh, donut, heatmap, scatter
        for ctype, sample_data, kwargs in [
            (
                "barh",
                [{"cat": "产品A", "val": 85}, {"cat": "产品B", "val": 62}],
                {"x": "cat", "y": "val"},
            ),
            (
                "donut",
                [{"seg": "Enterprise", "rev": 65}, {"seg": "SMB", "rev": 35}],
                {"x": "seg", "y": "rev"},
            ),
            (
                "heatmap",
                [
                    {"day": "Mon", "AM": 10, "PM": 25},
                    {"day": "Tue", "AM": 18, "PM": 32},
                ],
                {"x": "day", "y": ["AM", "PM"]},
            ),
            (
                "scatter",
                [
                    {"spend": 10, "roi": 2.1, "grp": "A"},
                    {"spend": 25, "roi": 3.4, "grp": "B"},
                ],
                {"x": "spend", "y": "roi", "series": "grp"},
            ),
            (
                "bar",
                [{"region": "华东", "q1": 120, "q2": 150}, {"region": "华南", "q1": 90, "q2": 115}],
                {"x": "region", "y": ["q1", "q2"]},
            ),
            (
                "area",
                [{"week": "W1", "dau": 1000}, {"week": "W2", "dau": 1350}, {"week": "W3", "dau": 1620}],
                {"x": "week", "y": "dau"},
            ),
            (
                "pie",
                [{"plan": "Pro", "share": 55}, {"plan": "Team", "share": 30}, {"plan": "Free", "share": 15}],
                {"x": "plan", "y": "share"},
            ),
        ]:
            r = engine.render_chart(
                chart_type=ctype,
                data=sample_data,
                title=f"Chart {ctype}",
                output_name=f"test_{ctype}.png",
                **kwargs,
            )
            assert r["ok"] is True
            assert Path(r["output_path"]).is_file()
            assert r["size_bytes"] > 3000

        # Verify no missing CJK glyph warnings when CJK font is installed
        if res_line["cjk_ready"]:
            glyph_warns = [str(w.message) for w in caught if "missing from font" in str(w.message)]
            assert not glyph_warns, f"Unexpected missing-glyph warnings: {glyph_warns}"


# ---------------------------------------------------------------------------
# 10. data_transform_export (Parquet, CSV, JSONL, XLSX round-trip integrity)
# ---------------------------------------------------------------------------
def test_transform_export_parquet_and_csv_roundtrip(tmp_path: Path) -> None:
    src_csv = tmp_path / "events.csv"
    src_csv.write_text(
        "event_id,user_id,category,price\n"
        "1,U1,books,19.99\n"
        "2,U2,tech,299.50\n"
        "3,U1,tech,49.00\n",
        encoding="utf-8",
    )
    cfg = DataAnalyticsConfig(output_dir=tmp_path / "exports").validate()
    engine = DataAnalyticsEngine(cfg)

    sql = (
        "SELECT user_id, COUNT(*) AS items, ROUND(SUM(price), 2) AS total_spend "
        "FROM events GROUP BY user_id ORDER BY total_spend DESC"
    )

    # Parquet export + DuckDB round-trip read
    pq_res = engine.transform_export(
        sources={"events": str(src_csv)},
        sql=sql,
        output_format="parquet",
        output_name="user_spend.parquet",
    )
    assert pq_res["ok"] is True
    assert pq_res["rows_written"] == 2
    assert len(pq_res["sha256"]) == 64
    pq_path = Path(pq_res["output_path"])
    assert pq_path.is_file()

    # Read exported Parquet right back via query_sql
    rt_pq = engine.query_sql({"pq": str(pq_path)}, "SELECT * FROM pq ORDER BY total_spend DESC")
    assert rt_pq["rows"] == [
        {"user_id": "U2", "items": 1, "total_spend": 299.5},
        {"user_id": "U1", "items": 2, "total_spend": 68.99},
    ]

    # CSV export + round-trip check
    csv_res = engine.transform_export(
        sources={"events": str(src_csv)},
        sql=sql,
        output_format="csv",
        output_name="user_spend.csv",
    )
    assert csv_res["ok"] is True
    assert csv_res["rows_written"] == 2
    with Path(csv_res["output_path"]).open("r", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    assert len(rows) == 2
    assert rows[0]["user_id"] == "U2"
    assert float(rows[0]["total_spend"]) == 299.5

    # JSONL export
    jl_res = engine.transform_export(
        sources={"events": str(src_csv)},
        sql=sql,
        output_format="jsonl",
        output_name="user_spend.jsonl",
    )
    assert jl_res["ok"] is True
    jl_lines = Path(jl_res["output_path"]).read_text(encoding="utf-8").strip().splitlines()
    assert len(jl_lines) == 2
    assert json.loads(jl_lines[0])["user_id"] == "U2"


# ---------------------------------------------------------------------------
# 11. CLI Smoke Tests
# ---------------------------------------------------------------------------
def test_cli_subcommands(tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("DATA_ANALYTICS_OUTPUT_DIR", str(tmp_path / "cli_out"))

    rc = cli_main(["doctor"])
    assert rc == 0
    doc_out = json.loads(capsys.readouterr().out)
    assert doc_out["ok"] is True

    csv_file = tmp_path / "cli_data.csv"
    csv_file.write_text("k,v\na,10\nb,20\n", encoding="utf-8")

    rc = cli_main(["convert", str(csv_file), "--to", "parquet", "--output-name", "cli_data.parquet"])
    assert rc == 0
    conv_out = json.loads(capsys.readouterr().out)
    assert conv_out["ok"] is True
    assert Path(conv_out["output_path"]).is_file()
