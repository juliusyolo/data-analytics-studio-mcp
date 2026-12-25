"""Command-line interface for Data Analytics Studio."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Union

from .charts import CHART_TYPES
from .config import DataAnalyticsError, load_config
from .engine import DUPLICATE_POLICIES, EXPORT_FORMATS, DataAnalyticsEngine
from .excel import EXCEL_THEMES


def _parse_source_bindings(items: Optional[List[str]]) -> Dict[str, Union[str, Dict[str, Any]]]:
    """Parse `--source name=path` (or JSON spec after `=`) bindings."""
    out: Dict[str, Union[str, Dict[str, Any]]] = {}
    for item in items or []:
        if "=" not in item:
            raise ValueError(f"Invalid --source {item!r}; expected `table_name=/path/or/url`.")
        name, raw = item.split("=", 1)
        name = name.strip()
        raw = raw.strip()
        if not name or not raw:
            raise ValueError(f"Invalid --source {item!r}; table name and path must be non-empty.")
        if raw.startswith("{"):
            out[name] = json.loads(raw)
        else:
            out[name] = raw
    return out


def _build_single_source(
    path: str,
    fmt: Optional[str] = None,
    sheet: Optional[str] = None,
    table: Optional[str] = None,
) -> Union[str, Dict[str, Any]]:
    if fmt or sheet or table:
        spec: Dict[str, Any] = {"path": path}
        if fmt:
            spec["format"] = fmt
        if sheet:
            spec["sheet"] = sheet
        if table:
            spec["table"] = table
        return spec
    return path


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        prog="data-analytics-studio",
        description="Local & remote DuckDB SQL analytics, profiling, reconciliation, Excel & CJK+EN charts CLI",
    )
    parser.add_argument("--config", default=None, help="Optional JSON config file path")
    sub = parser.add_subparsers(dest="cmd", required=True)

    # doctor
    sub.add_parser("doctor", help="Check DuckDB, OpenPyXL, Matplotlib, CJK/Latin fonts & config")

    # inspect
    p_insp = sub.add_parser("inspect", help="Inspect sheets of an .xlsx workbook or tables of a .sqlite DB")
    p_insp.add_argument("source", help="Local path or http(s):// URL")
    p_insp.add_argument("--preview-rows", type=int, default=5)

    # profile
    p_prof = sub.add_parser("profile", help="Run statistical profiling on any CSV/TSV/Parquet/JSON/JSONL/XLSX/SQLite file")
    p_prof.add_argument("source", help="Local path or http(s):// URL")
    p_prof.add_argument("--format", default=None)
    p_prof.add_argument("--sheet", default=None)
    p_prof.add_argument("--table", default=None)
    p_prof.add_argument("--top-k", type=int, default=5)
    p_prof.add_argument("--sample-rows", type=int, default=5)

    # query
    p_q = sub.add_parser("query", help="Run read-only DuckDB SQL across one or more named datasets")
    p_q.add_argument("--source", action="append", required=True, help="Dataset binding `alias=/path/or/url`")
    p_q.add_argument("--sql", required=True, help="Read-only SQL query")
    p_q.add_argument("--max-rows", type=int, default=None)

    # reconcile
    p_rec = sub.add_parser("reconcile", help="Reconcile two datasets by join keys")
    p_rec.add_argument("left_source", help="Left dataset path or URL")
    p_rec.add_argument("right_source", help="Right dataset path or URL")
    p_rec.add_argument("--key", action="append", required=True, help="Join key column (repeatable)")
    p_rec.add_argument("--compare", action="append", default=None, help="Compare column (repeatable)")
    p_rec.add_argument("--tolerance", type=float, default=0.01)
    p_rec.add_argument("--duplicates", default="error", choices=list(DUPLICATE_POLICIES))
    p_rec.add_argument("--excel", action="store_true", help="Write 5-sheet reconciliation .xlsx report")
    p_rec.add_argument("--output-dir", default=None)
    p_rec.add_argument("--output-name", default=None)
    p_rec.add_argument("--theme", default="corporate_navy", choices=list(EXCEL_THEMES.keys()))

    # export-excel
    p_xl = sub.add_parser("export-excel", help="Generate executive multi-sheet .xlsx workbook")
    p_xl.add_argument("--spec", default=None, help="Path to JSON file containing `sheets` list (or {sheets, sources})")
    p_xl.add_argument("--source", action="append", default=None, help="Dataset binding `alias=/path/or/url`")
    p_xl.add_argument("--sql", default=None, help="Single-sheet SQL query over --source bindings")
    p_xl.add_argument("--sheet-name", default="Report")
    p_xl.add_argument("--theme", default="corporate_navy", choices=list(EXCEL_THEMES.keys()))
    p_xl.add_argument("--no-formulas", action="store_true")
    p_xl.add_argument("--summary-sheet", action="store_true")
    p_xl.add_argument("--output-dir", default=None)
    p_xl.add_argument("--output-name", default=None)

    # chart
    p_ch = sub.add_parser("chart", help="Render publication-grade PNG/SVG business chart")
    p_ch.add_argument("--type", required=True, choices=list(CHART_TYPES))
    p_ch.add_argument("--data", default=None, help="Path to JSON file containing inline row array")
    p_ch.add_argument("--source", action="append", default=None, help="Dataset binding `alias=/path/or/url`")
    p_ch.add_argument("--sql", default=None, help="Read-only SQL query over --source bindings")
    p_ch.add_argument("--x", default=None)
    p_ch.add_argument("--y", action="append", default=None)
    p_ch.add_argument("--y2", action="append", default=None)
    p_ch.add_argument("--series", default=None)
    p_ch.add_argument("--value", default=None)
    p_ch.add_argument("--title", default=None)
    p_ch.add_argument("--subtitle", default=None)
    p_ch.add_argument("--theme", default="light", choices=["light", "dark"])
    p_ch.add_argument("--format", default="png", choices=["png", "svg"])
    p_ch.add_argument("--width", type=float, default=10.0)
    p_ch.add_argument("--height", type=float, default=6.0)
    p_ch.add_argument("--dpi", type=int, default=None)
    p_ch.add_argument("--output-dir", default=None)
    p_ch.add_argument("--output-name", default=None)

    # convert
    p_conv = sub.add_parser("convert", help="Convert/transform a dataset via SQL to csv/parquet/json/jsonl/xlsx")
    p_conv.add_argument("source", help="Input dataset path or URL")
    p_conv.add_argument("--to", required=True, choices=list(EXPORT_FORMATS))
    p_conv.add_argument("--format", default=None, help="Explicit input format")
    p_conv.add_argument("--sheet", default=None, help="Input Excel sheet name")
    p_conv.add_argument("--table", default=None, help="Input SQLite table name")
    p_conv.add_argument("--sql", default="SELECT * FROM data", help="Read-only SQL over table `data`")
    p_conv.add_argument("--output-dir", default=None)
    p_conv.add_argument("--output-name", default=None)

    args = parser.parse_args(argv)
    cfg = load_config(args.config)
    engine = DataAnalyticsEngine(cfg)

    try:
        if args.cmd == "doctor":
            res = engine.doctor()
        elif args.cmd == "inspect":
            res = engine.inspect_workbook(source=args.source, preview_rows=args.preview_rows)
        elif args.cmd == "profile":
            src = _build_single_source(args.source, fmt=args.format, sheet=args.sheet, table=args.table)
            res = engine.profile(source=src, top_k=args.top_k, sample_rows=args.sample_rows)
        elif args.cmd == "query":
            sources = _parse_source_bindings(args.source)
            res = engine.query_sql(sources=sources, sql=args.sql, max_rows=args.max_rows)
        elif args.cmd == "reconcile":
            res = engine.reconcile(
                left_source=args.left_source,
                right_source=args.right_source,
                join_keys=args.key,
                compare_columns=args.compare,
                tolerance=args.tolerance,
                duplicate_key_policy=args.duplicates,
                write_excel_report=args.excel or bool(args.output_name),
                output_dir=args.output_dir,
                output_name=args.output_name,
                theme=args.theme,
            )
        elif args.cmd == "export-excel":
            sources = _parse_source_bindings(args.source)
            sheets_list: List[Dict[str, Any]]
            if args.spec:
                raw_spec = json.loads(Path(args.spec).read_text(encoding="utf-8"))
                if isinstance(raw_spec, list):
                    sheets_list = raw_spec
                elif isinstance(raw_spec, dict):
                    sheets_list = raw_spec.get("sheets") or []
                    if raw_spec.get("sources"):
                        sources = {**raw_spec["sources"], **sources}
                else:
                    raise ValueError("--spec JSON must be a list of sheets or an object with `sheets`.")
            elif args.sql:
                sheets_list = [{"name": args.sheet_name, "sql": args.sql}]
            else:
                raise ValueError("Provide either --spec or --sql (with --source) for `export-excel`.")
            res = engine.export_excel(
                sheets=sheets_list,
                sources=sources or None,
                theme=args.theme,
                summary_formulas=not args.no_formulas,
                include_summary_sheet=args.summary_sheet,
                output_dir=args.output_dir,
                output_name=args.output_name,
            )
        elif args.cmd == "chart":
            inline_data = json.loads(Path(args.data).read_text(encoding="utf-8")) if args.data else None
            sources = _parse_source_bindings(args.source)
            y_arg: Any = None
            if args.y:
                y_arg = args.y[0] if len(args.y) == 1 else args.y
            y2_arg: Any = None
            if args.y2:
                y2_arg = args.y2[0] if len(args.y2) == 1 else args.y2
            res = engine.render_chart(
                chart_type=args.type,
                data=inline_data,
                sources=sources or None,
                sql=args.sql,
                x=args.x,
                y=y_arg,
                y2=y2_arg,
                series=args.series,
                value=args.value,
                title=args.title,
                subtitle=args.subtitle,
                theme=args.theme,
                output_format=args.format,
                width=args.width,
                height=args.height,
                dpi=args.dpi,
                output_dir=args.output_dir,
                output_name=args.output_name,
            )
        elif args.cmd == "convert":
            src = _build_single_source(args.source, fmt=args.format, sheet=args.sheet, table=args.table)
            res = engine.transform_export(
                sources={"data": src},
                sql=args.sql,
                output_format=args.to,
                output_dir=args.output_dir,
                output_name=args.output_name,
            )
        else:
            raise ValueError(f"Unknown command: {args.cmd}")
    except (DataAnalyticsError, ValueError, FileNotFoundError) as exc:
        err_payload = {"ok": False, "error": cfg.redact_text(str(exc))}
        print(json.dumps(err_payload, ensure_ascii=False, indent=2), file=sys.stderr)
        return 1

    print(json.dumps(cfg.redact_data(res), ensure_ascii=False, indent=2))
    return 0 if res.get("ok", True) else 1


if __name__ == "__main__":
    sys.exit(main())
