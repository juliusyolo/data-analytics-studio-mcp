# Data Analytics Studio MCP

Zero-secret, local & remote **DuckDB SQL analytics, statistical profiling, two-table financial reconciliation, executive Excel reporting (with live formulas), and publication-grade CJK+English Matplotlib chart rendering** via Model Context Protocol (MCP).

## Architecture & Security

- **Zero-Secret Quick Start**: All secrets (`s3AccessKeyId`, `s3SecretAccessKey`, `httpAuthHeader`) are optional — local files and public `http(s)://` datasets work immediately out of the box.
- **Unified Multi-Format Loader**: Transparently loads `.csv`, `.tsv`, `.parquet`, `.json`, `.jsonl`/`.ndjson`, `.xlsx` (via `openpyxl` with sheet selection — zero flaky DuckDB extension downloads), `.sqlite`/`.db` (via stdlib `sqlite3`), and remote `http(s)://` URLs into isolated in-memory DuckDB tables.
- **Defense-in-Depth SQL Sandbox**: Every analytical query passes a strict lexer-based read-only SQL validator (`SELECT`, `WITH`, `DESCRIBE`, `SUMMARIZE`, `SHOW`, `EXPLAIN`, `VALUES`, `PIVOT`, `UNPIVOT` only; rejects multi-statement `;`, DDL/DML, `COPY`, `ATTACH`, `PRAGMA`, `read_text(...)`, etc.) **and** executes with DuckDB `enable_external_access=false` and `lock_configuration=true`.
- **SSRF & Secret Protection**: Blocks private, loopback, and link-local IP addresses (including across HTTP redirects) by default (`DATA_ANALYTICS_ALLOW_PRIVATE_URLS=true` for trusted local testing only). Configured secrets are never returned in tool responses or tracebacks.
- **Publication-Grade Visuals & Spreadsheets**: Headless `matplotlib` (`Agg`) auto-discovers CJK + Latin fonts (`Noto Sans CJK`, `PingFang`, `Microsoft YaHei`, `DejaVu Sans`) and renders 11 chart types in PNG/SVG; `openpyxl` builds multi-sheet themed `.xlsx` workbooks with auto-fitted CJK widths, frozen panes, autofilters, number formats, and real `=SUM(...)`/`=AVERAGE(...)`/`=COUNTA(...)` Excel formulas.

## All 8 MCP Tools

| Tool | Risk | Capabilities |
|---|---|---|
| `data_doctor` | `read` | Check DuckDB/OpenPyXL/Matplotlib versions, discovered CJK+Latin fonts, memory/thread limits, output dir & redacted credential status |
| `data_inspect_workbook` | `read` | List sheets, row/col counts & header previews of `.xlsx` workbooks OR tables/columns of `.sqlite`/`.db` databases (local or HTTP(S)) |
| `data_profile` | `read` | Fast statistical profiling: row/col counts, inferred DuckDB types, null %, distinct count, min/max/mean/median/p95, top-k categoricals, duplicate rows & samples |
| `data_query_sql` | `read` | Register multi-format `sources` into isolated locked DuckDB and run read-only analytical SQL (`SELECT`/`WITH`/window functions/JOINs/PIVOT) |
| `data_transform_export` | `write` | Run read-only SQL over `sources` and atomically export full results to `.csv`, `.parquet`, `.json`, `.jsonl`, or `.xlsx` with SHA-256 |
| `data_reconcile` | `write` | Two-table financial/operational reconciliation with tolerance, duplicate key policies, net diffs & optional 5-sheet `.xlsx` report (`Summary`, `Mismatches`, `Left_Only`, `Right_Only`, `Matched`) |
| `data_export_excel` | `write` | Generate executive multi-sheet `.xlsx` workbooks from inline JSON rows and/or DuckDB SQL with themes, number formats, autofilters & live Excel formulas |
| `data_render_chart` | `write` | Render PNG or SVG charts (`line`, `bar`, `barh`, `stacked_bar`, `area`, `scatter`, `pie`, `donut`, `funnel`, `heatmap`, `dual_axis`) with CJK+EN labels & light/dark themes |

## Quick Start

```bash
# Run MCP stdio server directly via uvx
uvx --from git+https://github.com/juliusyolo/data-analytics-studio-mcp@v1.0.0 data-analytics-studio-mcp

# Or use the CLI directly
uvx --from git+https://github.com/juliusyolo/data-analytics-studio-mcp@v1.0.0 data-analytics-studio doctor
uvx --from git+https://github.com/juliusyolo/data-analytics-studio-mcp@v1.0.0 data-analytics-studio profile ./orders.csv
uvx --from git+https://github.com/juliusyolo/data-analytics-studio-mcp@v1.0.0 data-analytics-studio reconcile ./stripe.csv ./invoices.xlsx --key order_id --excel
```

## Development & Tests

```bash
uv run --with pytest pytest -v
```
