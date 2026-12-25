"""Stdio JSON-RPC 2.0 MCP Server for Data Analytics Studio.

Provides 8 production analytics tools with strict read-only SQL sandboxing,
DuckDB external-access isolation, SSRF protection, and secret redaction:
- `data_doctor`, `data_inspect_workbook`, `data_profile`, `data_query_sql` (read)
- `data_transform_export`, `data_reconcile`, `data_export_excel`, `data_render_chart` (write)
"""

from __future__ import annotations

import argparse
import json
import sys
import traceback
from typing import Any, Dict, List, Optional, TextIO

from . import __version__
from .charts import CHART_TYPES
from .config import DataAnalyticsConfig, DataAnalyticsError, load_config
from .engine import DUPLICATE_POLICIES, EXPORT_FORMATS, DataAnalyticsEngine
from .excel import EXCEL_THEMES
from .loader import SUPPORTED_FORMATS

SERVER_NAME = "data-analytics-studio-mcp"
DEFAULT_PROTOCOL_VERSION = "2024-11-05"

SERVER_INSTRUCTIONS = (
    "Data Analytics Studio is a zero-secret, local & remote DuckDB analytics MCP service for profiling, "
    "cross-format SQL analysis, two-table financial reconciliation, executive Excel workbooks (with live formulas), "
    "and publication-grade CJK+English business charts.\n\n"
    "Key tools:\n"
    "- Diagnostics & Inspection (read): `data_doctor`, `data_inspect_workbook` (.xlsx sheets & .sqlite tables), "
    "`data_profile` (types, nulls, quantiles, top-k, duplicates).\n"
    "- SQL Analytics (read): `data_query_sql` (multi-format CSV/TSV/Parquet/JSON/JSONL/XLSX/SQLite/HTTP(S) JOINs & "
    "window functions inside a strict read-only, external-access-locked DuckDB sandbox).\n"
    "- Export & Reconciliation (write): `data_transform_export` (csv/parquet/json/jsonl/xlsx), "
    "`data_reconcile` (two-table diff engine + optional 5-sheet reconciliation .xlsx), "
    "`data_export_excel` (multi-sheet themed .xlsx with live =SUM/=AVERAGE formulas), "
    "`data_render_chart` (11 chart types in PNG/SVG with CJK+EN typography)."
)

_SOURCE_SPEC_SCHEMA: Dict[str, Any] = {
    "oneOf": [
        {"type": "string", "minLength": 1},
        {
            "type": "object",
            "properties": {
                "path": {"type": "string", "minLength": 1},
                "format": {"type": "string", "enum": list(SUPPORTED_FORMATS)},
                "sheet": {"type": "string", "minLength": 1},
                "table": {"type": "string", "minLength": 1},
                "delimiter": {"type": "string", "minLength": 1},
                "header": {"type": "boolean"},
                "headers": {
                    "type": "object",
                    "additionalProperties": {"type": "string"},
                },
            },
            "required": ["path"],
            "additionalProperties": False,
        },
    ]
}

_SOURCES_MAP_SCHEMA: Dict[str, Any] = {
    "type": "object",
    "additionalProperties": _SOURCE_SPEC_SCHEMA,
}

_STRING_OR_STRING_ARRAY: Dict[str, Any] = {
    "oneOf": [
        {"type": "string", "minLength": 1},
        {
            "type": "array",
            "minItems": 1,
            "items": {"type": "string", "minLength": 1},
        },
    ]
}

TOOL_DEFINITIONS: List[Dict[str, Any]] = [
    {
        "name": "data_doctor",
        "description": "Check DuckDB, OpenPyXL, Matplotlib, and httpx versions, discovered CJK & Latin fonts, configured memory limit, thread cap, output directory writability, and optional credential presence flags (never exposing secrets).",
        "inputSchema": {
            "type": "object",
            "properties": {},
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True},
    },
    {
        "name": "data_inspect_workbook",
        "description": "List sheets, row/column counts, headers, and preview rows of an .xlsx workbook OR list tables/views, schemas, row counts, and preview rows of a .sqlite/.db database (accepts local path or http(s):// URL).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "source": {
                    "type": "string",
                    "minLength": 1,
                    "description": "Local path or http(s):// URL to an .xlsx workbook or .sqlite/.db database.",
                },
                "preview_rows": {
                    "type": "integer",
                    "minimum": 0,
                    "maximum": 50,
                    "description": "Number of sample data rows to preview per sheet/table (default 5).",
                },
                "headers": {
                    "type": "object",
                    "additionalProperties": {"type": "string"},
                    "description": "Optional HTTP headers when fetching a remote http(s):// URL.",
                },
            },
            "required": ["source"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True},
    },
    {
        "name": "data_profile",
        "description": "Fast statistical profiling of any CSV, TSV, Parquet, JSON, JSONL, XLSX, or SQLite dataset (local path or http(s):// URL): row/column counts, inferred DuckDB types, null counts & %, distinct counts, min/max/mean/stddev/median/p95 for numerics, top-k frequent values for categoricals, duplicate row detection, and sample rows.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "source": _SOURCE_SPEC_SCHEMA,
                "top_k": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 50,
                    "description": "Number of top frequent values returned for categorical columns (default 5).",
                },
                "sample_rows": {
                    "type": "integer",
                    "minimum": 0,
                    "maximum": 50,
                    "description": "Number of sample rows to include (default 5).",
                },
            },
            "required": ["source"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True},
    },
    {
        "name": "data_query_sql",
        "description": "Register one or more named multi-format datasets into an isolated in-memory DuckDB instance with external file access disabled, validate and run read-only analytical SQL (SELECT/WITH/window functions/JOINs/PIVOT), and return columns, rows (capped at max_rows), total row count, and execution time.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sources": _SOURCES_MAP_SCHEMA,
                "sql": {
                    "type": "string",
                    "minLength": 1,
                    "description": "Single read-only analytical SQL query (SELECT, WITH, DESCRIBE, SUMMARIZE, SHOW, EXPLAIN, VALUES, PIVOT, UNPIVOT).",
                },
                "max_rows": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 10000,
                    "description": "Maximum number of rows returned in the response payload (defaults to configured defaultMaxRows, 200).",
                },
            },
            "required": ["sources", "sql"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": True},
    },
    {
        "name": "data_transform_export",
        "description": "Run a validated read-only SQL query across one or more multi-format datasets and atomically export the full result set to .csv, .parquet, .json, .jsonl, or .xlsx in output_dir/output_name, returning path, rows written, byte size, and SHA-256.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sources": _SOURCES_MAP_SCHEMA,
                "sql": {
                    "type": "string",
                    "minLength": 1,
                    "description": "Single read-only analytical SQL query over registered sources.",
                },
                "output_format": {
                    "type": "string",
                    "enum": list(EXPORT_FORMATS),
                    "description": "Target export format.",
                },
                "output_dir": {"type": "string"},
                "output_name": {"type": "string"},
                "sheet_name": {"type": "string", "minLength": 1},
                "theme": {"type": "string", "enum": list(EXCEL_THEMES.keys())},
            },
            "required": ["sources", "sql", "output_format"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": False},
    },
    {
        "name": "data_reconcile",
        "description": "Two-table financial or operational reconciliation engine comparing left_source against right_source by join_keys with numeric tolerance, duplicate key policies (error/first/aggregate), net difference summary, sample diffs, and optional 5-sheet reconciliation .xlsx report (Summary, Mismatches, Left_Only, Right_Only, Matched).",
        "inputSchema": {
            "type": "object",
            "properties": {
                "left_source": _SOURCE_SPEC_SCHEMA,
                "right_source": _SOURCE_SPEC_SCHEMA,
                "join_keys": {
                    "type": "array",
                    "minItems": 1,
                    "items": {"type": "string", "minLength": 1},
                    "description": "One or more key column names present in both datasets.",
                },
                "compare_columns": {
                    "type": "array",
                    "items": {"type": "string", "minLength": 1},
                    "description": "Optional list of columns to compare (defaults to all shared non-key columns).",
                },
                "tolerance": {
                    "type": "number",
                    "minimum": 0,
                    "description": "Absolute numeric tolerance below which two numbers are treated as matched (default 0.01).",
                },
                "duplicate_key_policy": {
                    "type": "string",
                    "enum": list(DUPLICATE_POLICIES),
                    "description": "How to handle duplicate join keys: error (default), first, or aggregate (sums numeric columns).",
                },
                "left_label": {"type": "string", "minLength": 1},
                "right_label": {"type": "string", "minLength": 1},
                "max_sample_rows": {"type": "integer", "minimum": 1, "maximum": 500},
                "write_excel_report": {"type": "boolean"},
                "output_dir": {"type": "string"},
                "output_name": {"type": "string"},
                "theme": {"type": "string", "enum": list(EXCEL_THEMES.keys())},
            },
            "required": ["left_source", "right_source", "join_keys"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": False},
    },
    {
        "name": "data_export_excel",
        "description": "Create an executive-ready multi-sheet .xlsx workbook from inline JSON rows and/or DuckDB SQL queries over sources, with corporate styling themes, column number formats, frozen panes, autofilter, CJK-aware auto column widths, and live Excel =SUM()/=AVERAGE() summary formulas.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "sheets": {
                    "type": "array",
                    "minItems": 1,
                    "items": {
                        "type": "object",
                        "properties": {
                            "name": {"type": "string", "minLength": 1},
                            "rows": {"type": "array"},
                            "sql": {"type": "string", "minLength": 1},
                            "columns": {
                                "type": "array",
                                "items": {"type": "string", "minLength": 1},
                            },
                            "title": {"type": "string"},
                            "subtitle": {"type": "string"},
                            "column_formats": {
                                "type": "object",
                                "additionalProperties": {"type": "string"},
                            },
                            "summary_formulas": {"type": "boolean"},
                        },
                        "required": ["name"],
                        "additionalProperties": False,
                    },
                },
                "sources": _SOURCES_MAP_SCHEMA,
                "theme": {"type": "string", "enum": list(EXCEL_THEMES.keys())},
                "freeze_panes": {"type": "boolean"},
                "autofilter": {"type": "boolean"},
                "summary_formulas": {"type": "boolean"},
                "include_summary_sheet": {"type": "boolean"},
                "output_dir": {"type": "string"},
                "output_name": {"type": "string"},
            },
            "required": ["sheets"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": False},
    },
    {
        "name": "data_render_chart",
        "description": "Render publication-grade PNG or SVG business charts (line, bar, barh, stacked_bar, area, scatter, pie, donut, funnel, heatmap, dual_axis) from inline data OR a read-only DuckDB SQL query over sources, with auto-discovered CJK + English fonts, light/dark themes, value labels, and secondary y-axis support.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "chart_type": {
                    "type": "string",
                    "enum": list(CHART_TYPES),
                },
                "data": {
                    "type": "array",
                    "minItems": 1,
                    "items": {"type": "object"},
                },
                "sources": _SOURCES_MAP_SCHEMA,
                "sql": {"type": "string", "minLength": 1},
                "x": {"type": "string", "minLength": 1},
                "y": _STRING_OR_STRING_ARRAY,
                "y2": _STRING_OR_STRING_ARRAY,
                "series": {"type": "string", "minLength": 1},
                "value": {"type": "string", "minLength": 1},
                "title": {"type": "string"},
                "subtitle": {"type": "string"},
                "x_label": {"type": "string"},
                "y_label": {"type": "string"},
                "y2_label": {"type": "string"},
                "theme": {"type": "string", "enum": ["light", "dark"]},
                "output_format": {"type": "string", "enum": ["png", "svg"]},
                "width": {"type": "number", "minimum": 3, "maximum": 30},
                "height": {"type": "number", "minimum": 2, "maximum": 24},
                "dpi": {"type": "integer", "minimum": 72, "maximum": 600},
                "show_values": {"type": "boolean"},
                "rotate_x": {"type": "integer", "minimum": 0, "maximum": 90},
                "primary_style": {"type": "string", "enum": ["bar", "line"]},
                "output_dir": {"type": "string"},
                "output_name": {"type": "string"},
            },
            "required": ["chart_type"],
            "additionalProperties": False,
        },
        "annotations": {"readOnlyHint": False},
    },
]


class DataAnalyticsMCPServer:
    """Stdio JSON-RPC 2.0 MCP server for Data Analytics Studio."""

    def __init__(self, config: DataAnalyticsConfig) -> None:
        self.config = config
        self.engine = DataAnalyticsEngine(config)

    def _call_tool(self, name: str, arguments: Dict[str, Any]) -> Dict[str, Any]:
        args = arguments or {}

        if name == "data_doctor":
            return self.engine.doctor()

        if name == "data_inspect_workbook":
            if not args.get("source"):
                raise ValueError("`source` is required for `data_inspect_workbook`.")
            return self.engine.inspect_workbook(
                source=str(args["source"]),
                preview_rows=int(args.get("preview_rows", 5)),
                headers=args.get("headers"),
            )

        if name == "data_profile":
            if args.get("source") is None:
                raise ValueError("`source` is required for `data_profile`.")
            return self.engine.profile(
                source=args["source"],
                top_k=int(args.get("top_k", 5)),
                sample_rows=int(args.get("sample_rows", 5)),
            )

        if name == "data_query_sql":
            if args.get("sources") is None or not args.get("sql"):
                raise ValueError("`sources` and `sql` are required for `data_query_sql`.")
            return self.engine.query_sql(
                sources=args["sources"],
                sql=str(args["sql"]),
                max_rows=args.get("max_rows"),
            )

        if name == "data_transform_export":
            if args.get("sources") is None or not args.get("sql") or not args.get("output_format"):
                raise ValueError("`sources`, `sql`, and `output_format` are required for `data_transform_export`.")
            return self.engine.transform_export(
                sources=args["sources"],
                sql=str(args["sql"]),
                output_format=str(args["output_format"]),
                output_dir=args.get("output_dir"),
                output_name=args.get("output_name"),
                sheet_name=str(args.get("sheet_name") or "Results"),
                theme=str(args.get("theme") or "corporate_navy"),
            )

        if name == "data_reconcile":
            if (
                args.get("left_source") is None
                or args.get("right_source") is None
                or not args.get("join_keys")
            ):
                raise ValueError("`left_source`, `right_source`, and `join_keys` are required for `data_reconcile`.")
            return self.engine.reconcile(
                left_source=args["left_source"],
                right_source=args["right_source"],
                join_keys=args["join_keys"],
                compare_columns=args.get("compare_columns"),
                tolerance=float(args.get("tolerance", 0.01)),
                duplicate_key_policy=str(args.get("duplicate_key_policy") or "error"),
                left_label=str(args.get("left_label") or "left"),
                right_label=str(args.get("right_label") or "right"),
                max_sample_rows=int(args.get("max_sample_rows", 50)),
                write_excel_report=bool(args.get("write_excel_report", False)),
                output_dir=args.get("output_dir"),
                output_name=args.get("output_name"),
                theme=str(args.get("theme") or "corporate_navy"),
            )

        if name == "data_export_excel":
            if not args.get("sheets"):
                raise ValueError("`sheets` is required for `data_export_excel`.")
            return self.engine.export_excel(
                sheets=args["sheets"],
                sources=args.get("sources"),
                theme=str(args.get("theme") or "corporate_navy"),
                freeze_panes=bool(args.get("freeze_panes", True)),
                autofilter=bool(args.get("autofilter", True)),
                summary_formulas=bool(args.get("summary_formulas", True)),
                include_summary_sheet=bool(args.get("include_summary_sheet", False)),
                output_dir=args.get("output_dir"),
                output_name=args.get("output_name"),
            )

        if name == "data_render_chart":
            if not args.get("chart_type"):
                raise ValueError("`chart_type` is required for `data_render_chart`.")
            return self.engine.render_chart(
                chart_type=str(args["chart_type"]),
                data=args.get("data"),
                sources=args.get("sources"),
                sql=args.get("sql"),
                x=args.get("x"),
                y=args.get("y"),
                y2=args.get("y2"),
                series=args.get("series"),
                value=args.get("value"),
                title=args.get("title"),
                subtitle=args.get("subtitle"),
                x_label=args.get("x_label"),
                y_label=args.get("y_label"),
                y2_label=args.get("y2_label"),
                theme=str(args.get("theme") or "light"),
                output_format=str(args.get("output_format") or "png"),
                width=float(args.get("width", 10.0)),
                height=float(args.get("height", 6.0)),
                dpi=args.get("dpi"),
                show_values=args.get("show_values"),
                rotate_x=args.get("rotate_x"),
                primary_style=str(args.get("primary_style") or "bar"),
                output_dir=args.get("output_dir"),
                output_name=args.get("output_name"),
            )

        raise ValueError(f"Unknown tool: {name}")

    def handle_message(self, msg: Dict[str, Any]) -> Optional[Dict[str, Any]]:
        method = msg.get("method")
        req_id = msg.get("id")
        if method == "notifications/initialized":
            return None
        if method == "initialize":
            params = msg.get("params") or {}
            pv = params.get("protocolVersion") or DEFAULT_PROTOCOL_VERSION
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "protocolVersion": pv,
                    "capabilities": {"tools": {"listChanged": False}},
                    "serverInfo": {"name": SERVER_NAME, "version": __version__},
                    "instructions": SERVER_INSTRUCTIONS,
                },
            }
        if method == "ping":
            return {"jsonrpc": "2.0", "id": req_id, "result": {}}
        if method == "tools/list":
            return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOL_DEFINITIONS}}
        if method == "tools/call":
            params = msg.get("params") or {}
            tool_name = str(params.get("name") or "")
            tool_args = params.get("arguments") or {}
            try:
                payload = self._call_tool(tool_name, tool_args)
                safe_payload = self.config.redact_data(payload)
                is_err = safe_payload.get("ok") is False
                return {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "content": [
                            {"type": "text", "text": json.dumps(safe_payload, ensure_ascii=False, indent=2)}
                        ],
                        "isError": is_err,
                    },
                }
            except (DataAnalyticsError, ValueError, FileNotFoundError) as exc:
                err_obj: Dict[str, Any] = {
                    "ok": False,
                    "error": self.config.redact_text(str(exc)),
                }
                return {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "content": [
                            {"type": "text", "text": json.dumps(err_obj, ensure_ascii=False, indent=2)}
                        ],
                        "isError": True,
                    },
                }
            except Exception as exc:
                err_obj = {
                    "ok": False,
                    "error": self.config.redact_text(f"{exc.__class__.__name__}: {exc}"),
                    "traceback": self.config.redact_text(traceback.format_exc()),
                }
                return {
                    "jsonrpc": "2.0",
                    "id": req_id,
                    "result": {
                        "content": [
                            {"type": "text", "text": json.dumps(err_obj, ensure_ascii=False, indent=2)}
                        ],
                        "isError": True,
                    },
                }
        if req_id is None:
            return None
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": {"code": -32601, "message": f"Method not found: {method}"},
        }

    def serve_stdio(self, inp: TextIO = sys.stdin, out: TextIO = sys.stdout) -> int:
        for line in inp:
            raw = line.strip()
            if not raw:
                continue
            try:
                msg = json.loads(raw)
            except json.JSONDecodeError as exc:
                resp = {
                    "jsonrpc": "2.0",
                    "id": None,
                    "error": {"code": -32700, "message": f"Parse error: {exc}"},
                }
                out.write(json.dumps(resp) + "\n")
                out.flush()
                continue
            resp = self.handle_message(msg)
            if resp is not None:
                out.write(json.dumps(resp, ensure_ascii=False) + "\n")
                out.flush()
        return 0


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Data Analytics Studio stdio MCP server")
    parser.add_argument("--config", default=None, help="Optional JSON config file path")
    args = parser.parse_args(argv)
    cfg = load_config(args.config)
    return DataAnalyticsMCPServer(cfg).serve_stdio()


if __name__ == "__main__":
    sys.exit(main())
