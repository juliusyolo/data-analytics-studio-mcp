"""Core DataAnalyticsEngine implementing all 8 production MCP tools."""

from __future__ import annotations

import csv
import datetime as dt
import decimal
import json
import math
import os
import platform
import tempfile
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import duckdb
import httpx
import matplotlib
import openpyxl

from . import __version__
from .charts import CHART_THEMES, CHART_TYPES, discover_fonts, render_business_chart
from .config import (
    DataAnalyticsConfig,
    DataAnalyticsError,
    compute_file_sha256,
    resolve_output_path,
)
from .excel import EXCEL_THEMES, write_excel_workbook, write_reconciliation_workbook
from .loader import (
    _coerce_for_duckdb,
    _infer_duckdb_type,
    analytics_session,
    inspect_workbook_or_sqlite,
    load_source_into_duckdb,
    lock_duckdb_connection,
    quote_ident,
    quote_sql_str,
    serialize_value,
)
from .sql_guard import validate_read_only_sql

_NUMERIC_TYPE_PREFIXES = (
    "TINYINT",
    "SMALLINT",
    "INTEGER",
    "INT",
    "BIGINT",
    "HUGEINT",
    "UTINYINT",
    "USMALLINT",
    "UINTEGER",
    "UBIGINT",
    "UHUGEINT",
    "FLOAT",
    "DOUBLE",
    "REAL",
    "DECIMAL",
    "NUMERIC",
)

_TEMPORAL_TYPE_PREFIXES = (
    "DATE",
    "TIMESTAMP",
    "TIME",
    "INTERVAL",
)

EXPORT_FORMATS = ("csv", "parquet", "json", "jsonl", "xlsx")
DUPLICATE_POLICIES = ("error", "first", "aggregate")


def _is_numeric_type(duck_type: str) -> bool:
    up = (duck_type or "").strip().upper()
    return any(up == p or up.startswith(p + "(") or up.startswith(p + " ") for p in _NUMERIC_TYPE_PREFIXES)


def _is_temporal_type(duck_type: str) -> bool:
    up = (duck_type or "").strip().upper()
    return any(up == p or up.startswith(p + "(") or up.startswith(p + " ") for p in _TEMPORAL_TYPE_PREFIXES)


def _logical_type(duck_type: str) -> str:
    up = (duck_type or "").strip().upper()
    if up == "BOOLEAN":
        return "boolean"
    if _is_numeric_type(up):
        return "numeric"
    if _is_temporal_type(up):
        return "temporal"
    if "CHAR" in up or "TEXT" in up or "STRING" in up or up == "ENUM":
        return "categorical"
    return "other"


def _to_finite_float(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        f = float(val)
        return None if (math.isnan(f) or math.isinf(f)) else f
    if isinstance(val, decimal.Decimal):
        if val.is_nan() or val.is_infinite():
            return None
        return float(val)
    return None


def _execute_query_with_schema(
    con: duckdb.DuckDBPyConnection,
    validated_sql: str,
) -> Tuple[List[Dict[str, str]], duckdb.DuckDBPyConnection]:
    """Execute a validated read-only SQL query and extract column names + DuckDB types."""
    inferred_types: Optional[List[str]] = None
    try:
        rel = con.sql(validated_sql)
        inferred_types = [str(t) for t in rel.types]
    except Exception:
        inferred_types = None

    cur = con.execute(validated_sql)
    desc = cur.description or []
    columns: List[Dict[str, str]] = []
    for idx, d in enumerate(desc):
        cname = str(d[0])
        ctype = inferred_types[idx] if (inferred_types and idx < len(inferred_types)) else str(d[1] or "VARCHAR")
        columns.append({"name": cname, "type": ctype})
    return columns, cur


class DataAnalyticsEngine:
    """Production analytics engine powering all 8 Data Analytics Studio MCP tools."""

    def __init__(self, config: DataAnalyticsConfig) -> None:
        self.config = config

    # ------------------------------------------------------------------
    # 1. data_doctor
    # ------------------------------------------------------------------
    def doctor(self) -> Dict[str, Any]:
        """Inspect DuckDB, OpenPyXL, Matplotlib, discovered CJK/Latin fonts, limits, and config."""
        fonts = discover_fonts()
        output_dir = self.config.output_dir
        output_dir_writable = False
        output_dir_error: Optional[str] = None
        try:
            output_dir.mkdir(parents=True, exist_ok=True)
            probe = output_dir / f".das_write_check_{os.getpid()}"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink(missing_ok=True)
            output_dir_writable = True
        except Exception as exc:
            output_dir_error = str(exc)

        duckdb_smoke_ok = False
        try:
            with analytics_session(self.config) as (con, _):
                lock_duckdb_connection(con)
                val = con.execute("SELECT 1 + 1").fetchone()[0]
                duckdb_smoke_ok = val == 2
        except Exception:
            duckdb_smoke_ok = False

        return {
            "ok": duckdb_smoke_ok and output_dir_writable,
            "service_version": __version__,
            "python_version": platform.python_version(),
            "platform": platform.platform(),
            "dependencies": {
                "duckdb": duckdb.__version__,
                "openpyxl": openpyxl.__version__,
                "matplotlib": matplotlib.__version__,
                "httpx": httpx.__version__,
            },
            "duckdb_isolated_check": duckdb_smoke_ok,
            "fonts": fonts,
            "output_dir": str(output_dir),
            "output_dir_writable": output_dir_writable,
            "output_dir_error": output_dir_error,
            "config": self.config.to_safe_dict(),
            "supported_formats": ["csv", "tsv", "parquet", "json", "jsonl", "xlsx", "sqlite"],
            "supported_chart_types": list(CHART_TYPES),
            "supported_excel_themes": list(EXCEL_THEMES.keys()),
        }

    # ------------------------------------------------------------------
    # 2. data_inspect_workbook
    # ------------------------------------------------------------------
    def inspect_workbook(
        self,
        source: str,
        preview_rows: int = 5,
        headers: Optional[Dict[str, str]] = None,
    ) -> Dict[str, Any]:
        """List sheets/headers of an `.xlsx` workbook OR tables/columns of a `.sqlite`/`.db` database."""
        return inspect_workbook_or_sqlite(
            source=source,
            config=self.config,
            preview_rows=preview_rows,
            headers=headers,
        )

    # ------------------------------------------------------------------
    # 3. data_profile
    # ------------------------------------------------------------------
    def profile(
        self,
        source: Union[str, Dict[str, Any]],
        top_k: int = 5,
        sample_rows: int = 5,
    ) -> Dict[str, Any]:
        """Compute fast statistical profiling over any supported local or HTTP(S) dataset."""
        top_k = max(1, min(50, int(top_k)))
        sample_rows = max(0, min(50, int(sample_rows)))
        t0 = time.perf_counter()

        with analytics_session(self.config) as (con, stage_dir):
            load_meta = load_source_into_duckdb(con, "__profile", source, self.config, stage_dir)
            lock_duckdb_connection(con)

            row_count = int(con.execute('SELECT COUNT(*) FROM "__profile"').fetchone()[0])
            desc_rows = con.execute('DESCRIBE "__profile"').fetchall()
            col_count = len(desc_rows)

            duplicate_row_count = 0
            if row_count > 0:
                try:
                    distinct_rows = int(
                        con.execute('SELECT COUNT(*) FROM (SELECT DISTINCT * FROM "__profile")').fetchone()[0]
                    )
                    duplicate_row_count = max(0, row_count - distinct_rows)
                except duckdb.Error:
                    duplicate_row_count = 0
            duplicate_row_pct = round((duplicate_row_count / row_count) * 100.0, 2) if row_count else 0.0

            col_profiles: List[Dict[str, Any]] = []
            for drow in desc_rows:
                cname = str(drow[0])
                ctype = str(drow[1])
                q_col = quote_ident(cname)
                ltype = _logical_type(ctype)

                non_null, distinct_cnt = con.execute(
                    f'SELECT COUNT({q_col}), COUNT(DISTINCT {q_col}) FROM "__profile"'
                ).fetchone()
                non_null = int(non_null or 0)
                distinct_cnt = int(distinct_cnt or 0)
                null_cnt = max(0, row_count - non_null)
                null_pct = round((null_cnt / row_count) * 100.0, 2) if row_count else 0.0
                distinct_pct = round((distinct_cnt / non_null) * 100.0, 2) if non_null else 0.0

                profile_entry: Dict[str, Any] = {
                    "name": cname,
                    "duckdb_type": ctype,
                    "logical_type": ltype,
                    "null_count": null_cnt,
                    "null_pct": null_pct,
                    "non_null_count": non_null,
                    "distinct_count": distinct_cnt,
                    "distinct_pct": distinct_pct,
                }

                if ltype == "numeric" and non_null > 0:
                    stats = con.execute(
                        f"SELECT "
                        f"MIN({q_col}), "
                        f"MAX({q_col}), "
                        f"AVG(CAST({q_col} AS DOUBLE)), "
                        f"STDDEV_SAMP(CAST({q_col} AS DOUBLE)), "
                        f"quantile_cont(CAST({q_col} AS DOUBLE), 0.5), "
                        f"quantile_cont(CAST({q_col} AS DOUBLE), 0.95), "
                        f"SUM(CAST({q_col} AS DOUBLE)), "
                        f"SUM(CASE WHEN {q_col} = 0 THEN 1 ELSE 0 END), "
                        f"SUM(CASE WHEN {q_col} < 0 THEN 1 ELSE 0 END) "
                        f'FROM "__profile" WHERE {q_col} IS NOT NULL'
                    ).fetchone()
                    profile_entry["numeric_stats"] = {
                        "min": serialize_value(stats[0]),
                        "max": serialize_value(stats[1]),
                        "mean": serialize_value(round(stats[2], 6) if stats[2] is not None else None),
                        "stddev": serialize_value(round(stats[3], 6) if stats[3] is not None else None),
                        "median": serialize_value(round(stats[4], 6) if stats[4] is not None else None),
                        "p95": serialize_value(round(stats[5], 6) if stats[5] is not None else None),
                        "sum": serialize_value(round(stats[6], 6) if stats[6] is not None else None),
                        "zero_count": int(stats[7] or 0),
                        "negative_count": int(stats[8] or 0),
                    }
                elif ltype == "temporal" and non_null > 0:
                    t_min, t_max = con.execute(
                        f'SELECT MIN({q_col}), MAX({q_col}) FROM "__profile" WHERE {q_col} IS NOT NULL'
                    ).fetchone()
                    profile_entry["temporal_stats"] = {
                        "min": serialize_value(t_min),
                        "max": serialize_value(t_max),
                    }
                elif non_null > 0:
                    top_rows = con.execute(
                        f"SELECT CAST({q_col} AS VARCHAR) AS val, COUNT(*) AS cnt "
                        f'FROM "__profile" WHERE {q_col} IS NOT NULL '
                        f"GROUP BY 1 ORDER BY cnt DESC, val ASC LIMIT {top_k}"
                    ).fetchall()
                    profile_entry["top_values"] = [
                        {
                            "value": serialize_value(tv[0]),
                            "count": int(tv[1]),
                            "pct": round((int(tv[1]) / non_null) * 100.0, 2),
                        }
                        for tv in top_rows
                    ]
                    if ltype == "categorical":
                        min_len, max_len = con.execute(
                            f"SELECT MIN(LENGTH(CAST({q_col} AS VARCHAR))), "
                            f"MAX(LENGTH(CAST({q_col} AS VARCHAR))) "
                            f'FROM "__profile" WHERE {q_col} IS NOT NULL'
                        ).fetchone()
                        profile_entry["min_length"] = int(min_len) if min_len is not None else None
                        profile_entry["max_length"] = int(max_len) if max_len is not None else None

                col_profiles.append(profile_entry)

            samples: List[Dict[str, Any]] = []
            if sample_rows > 0 and row_count > 0:
                scur = con.execute(f'SELECT * FROM "__profile" LIMIT {sample_rows}')
                scols = [str(d[0]) for d in (scur.description or [])]
                for srow in scur.fetchall():
                    samples.append({scols[i]: serialize_value(srow[i]) for i in range(len(scols))})

        elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
        return {
            "ok": True,
            "format": load_meta.get("format"),
            "sheet": load_meta.get("sheet"),
            "sqlite_table": load_meta.get("sqlite_table"),
            "row_count": row_count,
            "column_count": col_count,
            "duplicate_row_count": duplicate_row_count,
            "duplicate_row_pct": duplicate_row_pct,
            "columns": col_profiles,
            "sample_rows": samples,
            "execution_ms": elapsed_ms,
        }

    # ------------------------------------------------------------------
    # 4. data_query_sql (strictly READ-ONLY, zero disk writes!)
    # ------------------------------------------------------------------
    def query_sql(
        self,
        sources: Dict[str, Union[str, Dict[str, Any]]],
        sql: str,
        max_rows: Optional[int] = None,
    ) -> Dict[str, Any]:
        """Register named datasets in an isolated locked DuckDB instance and execute read-only SQL."""
        if not isinstance(sources, dict):
            raise ValueError("`sources` must be an object mapping table names to file paths/URLs or source specs.")
        validated_sql = validate_read_only_sql(sql)
        cap = int(max_rows) if max_rows is not None else self.config.default_max_rows
        cap = max(1, min(10000, cap))

        t0 = time.perf_counter()
        with analytics_session(self.config) as (con, stage_dir):
            registered: List[Dict[str, Any]] = []
            for table_alias, src in sources.items():
                meta = load_source_into_duckdb(con, str(table_alias), src, self.config, stage_dir)
                registered.append(meta)

            # Lock DuckDB BEFORE executing user SQL
            lock_duckdb_connection(con)

            try:
                columns, cur = _execute_query_with_schema(con, validated_sql)
                col_names = [c["name"] for c in columns]

                fetched = cur.fetchmany(cap)
                rows_out = [
                    {col_names[i]: serialize_value(r[i]) for i in range(len(col_names))}
                    for r in fetched
                ]
                total_rows = len(rows_out)
                while True:
                    more = cur.fetchmany(4096)
                    if not more:
                        break
                    total_rows += len(more)
            except duckdb.Error as exc:
                raise DataAnalyticsError(self.config.redact_text(f"DuckDB SQL error: {exc}")) from exc

        elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
        return {
            "ok": True,
            "registered_tables": registered,
            "columns": columns,
            "rows": rows_out,
            "returned_rows": len(rows_out),
            "total_rows": total_rows,
            "truncated": total_rows > len(rows_out),
            "max_rows": cap,
            "execution_ms": elapsed_ms,
        }

    # ------------------------------------------------------------------
    # 5. data_transform_export (WRITE)
    # ------------------------------------------------------------------
    def transform_export(
        self,
        sources: Dict[str, Union[str, Dict[str, Any]]],
        sql: str,
        output_format: str,
        output_dir: Optional[str] = None,
        output_name: Optional[str] = None,
        sheet_name: str = "Results",
        theme: str = "corporate_navy",
    ) -> Dict[str, Any]:
        """Run a read-only SQL query over `sources` and export the full result to csv/parquet/json/jsonl/xlsx."""
        if not isinstance(sources, dict):
            raise ValueError("`sources` must be an object mapping table names to file paths/URLs or source specs.")
        fmt = (output_format or "").strip().lower().lstrip(".")
        if fmt == "ndjson":
            fmt = "jsonl"
        if fmt not in EXPORT_FORMATS:
            raise ValueError(f"Unsupported `output_format` {output_format!r}. Supported: {', '.join(EXPORT_FORMATS)}.")

        validated_sql = validate_read_only_sql(sql)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = resolve_output_path(
            default_dir=self.config.output_dir,
            default_name=f"export_{stamp}.{fmt}",
            expected_ext=f".{fmt}",
            output_dir=output_dir,
            output_name=output_name,
        )

        t0 = time.perf_counter()
        with analytics_session(self.config) as (con, stage_dir):
            registered: List[Dict[str, Any]] = []
            for table_alias, src in sources.items():
                meta = load_source_into_duckdb(con, str(table_alias), src, self.config, stage_dir)
                registered.append(meta)

            # Lock query connection BEFORE executing user SQL
            lock_duckdb_connection(con)

            try:
                columns, cur = _execute_query_with_schema(con, validated_sql)
                col_names = [c["name"] for c in columns]
                col_types = [c["type"] for c in columns]
                raw_rows = cur.fetchall()
            except duckdb.Error as exc:
                raise DataAnalyticsError(self.config.redact_text(f"DuckDB SQL error: {exc}")) from exc

        # Export outside the locked query connection (no user SQL ever touches the filesystem)
        if fmt == "xlsx":
            dict_rows = [
                {col_names[i]: serialize_value(r[i]) for i in range(len(col_names))}
                for r in raw_rows
            ]
            wb_res = write_excel_workbook(
                sheets=[{"name": sheet_name or "Results", "columns": col_names, "rows": dict_rows}],
                output_path=out_path,
                theme=theme,
                freeze_panes=True,
                autofilter=True,
                summary_formulas=False,
                include_summary_sheet=False,
            )
            elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
            return {
                "ok": True,
                "output_path": wb_res["output_path"],
                "output_format": fmt,
                "rows_written": len(raw_rows),
                "column_count": len(col_names),
                "columns": columns,
                "size_bytes": wb_res["size_bytes"],
                "sha256": wb_res["sha256"],
                "registered_tables": registered,
                "execution_ms": elapsed_ms,
            }

        out_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(prefix=".das_exp_", suffix=f".{fmt}", dir=str(out_path.parent))
        tmp_path = Path(tmp_name)
        try:
            if fmt == "csv":
                with os.fdopen(fd, "w", encoding="utf-8", newline="") as fh:
                    writer = csv.writer(fh)
                    writer.writerow(col_names)
                    for r in raw_rows:
                        writer.writerow([serialize_value(v) for v in r])
            elif fmt == "json":
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    records = [
                        {col_names[i]: serialize_value(r[i]) for i in range(len(col_names))}
                        for r in raw_rows
                    ]
                    json.dump(records, fh, ensure_ascii=False, indent=2)
            elif fmt == "jsonl":
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    for r in raw_rows:
                        rec = {col_names[i]: serialize_value(r[i]) for i in range(len(col_names))}
                        fh.write(json.dumps(rec, ensure_ascii=False) + "\n")
            elif fmt == "parquet":
                os.close(fd)
                self._write_parquet_safely(tmp_path, col_names, col_types, raw_rows)
            os.replace(tmp_path, out_path)
        except Exception as exc:
            tmp_path.unlink(missing_ok=True)
            raise DataAnalyticsError(f"Failed to export {fmt}: {exc}") from exc

        sha256_hex, size_bytes = compute_file_sha256(out_path)
        elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
        return {
            "ok": True,
            "output_path": str(out_path),
            "output_format": fmt,
            "rows_written": len(raw_rows),
            "column_count": len(col_names),
            "columns": columns,
            "size_bytes": size_bytes,
            "sha256": sha256_hex,
            "registered_tables": registered,
            "execution_ms": elapsed_ms,
        }

    def _write_parquet_safely(
        self,
        target_path: Path,
        col_names: Sequence[str],
        col_types: Sequence[str],
        raw_rows: Sequence[Tuple[Any, ...]],
    ) -> None:
        """Write rows to Parquet using a clean internal DuckDB connection (never executes user SQL)."""
        exp_con = duckdb.connect(":memory:")
        try:
            exp_con.execute(f"SET memory_limit = {quote_sql_str(self.config.memory_limit)}")
            exp_con.execute(f"SET threads = {int(self.config.threads)}")
            # Try declared DuckDB types first, falling back to Python-inferred types if unsupported
            try:
                col_defs = ", ".join(f"{quote_ident(c)} {t}" for c, t in zip(col_names, col_types))
                exp_con.execute(f"CREATE TABLE __export_out ({col_defs})")
                if raw_rows:
                    placeholders = ", ".join(["?"] * len(col_names))
                    for start in range(0, len(raw_rows), 5000):
                        exp_con.executemany(
                            f"INSERT INTO __export_out VALUES ({placeholders})",
                            raw_rows[start : start + 5000],
                        )
            except duckdb.Error:
                exp_con.execute("DROP TABLE IF EXISTS __export_out")
                inferred = [
                    _infer_duckdb_type([r[idx] for r in raw_rows])
                    for idx in range(len(col_names))
                ]
                col_defs = ", ".join(f"{quote_ident(c)} {t}" for c, t in zip(col_names, inferred))
                exp_con.execute(f"CREATE TABLE __export_out ({col_defs})")
                if raw_rows:
                    placeholders = ", ".join(["?"] * len(col_names))
                    for start in range(0, len(raw_rows), 5000):
                        chunk = [
                            tuple(_coerce_for_duckdb(r[i], inferred[i]) for i in range(len(col_names)))
                            for r in raw_rows[start : start + 5000]
                        ]
                        exp_con.executemany(
                            f"INSERT INTO __export_out VALUES ({placeholders})",
                            chunk,
                        )
            exp_con.execute(
                f"COPY __export_out TO {quote_sql_str(str(target_path))} (FORMAT PARQUET)"
            )
        finally:
            exp_con.close()

    # ------------------------------------------------------------------
    # 6. data_reconcile (WRITE)
    # ------------------------------------------------------------------
    def reconcile(
        self,
        left_source: Union[str, Dict[str, Any]],
        right_source: Union[str, Dict[str, Any]],
        join_keys: Sequence[str],
        compare_columns: Optional[Sequence[str]] = None,
        tolerance: float = 0.01,
        duplicate_key_policy: str = "error",
        left_label: str = "left",
        right_label: str = "right",
        max_sample_rows: int = 50,
        write_excel_report: bool = False,
        output_dir: Optional[str] = None,
        output_name: Optional[str] = None,
        theme: str = "corporate_navy",
    ) -> Dict[str, Any]:
        """Reconcile two datasets by join keys, detect mismatches & orphans, and optionally write a 5-sheet `.xlsx`."""
        keys = [str(k).strip() for k in (join_keys or []) if str(k).strip()]
        if not keys:
            raise ValueError("`join_keys` must contain at least one column name.")
        policy = (duplicate_key_policy or "error").strip().lower()
        if policy not in DUPLICATE_POLICIES:
            raise ValueError(
                f"Unsupported `duplicate_key_policy` {duplicate_key_policy!r}. "
                f"Supported: {', '.join(DUPLICATE_POLICIES)}."
            )
        tol = float(tolerance)
        if tol < 0:
            raise ValueError("`tolerance` must be >= 0.")
        sample_cap = max(1, min(500, int(max_sample_rows)))
        l_prefix = (left_label or "left").strip()
        r_prefix = (right_label or "right").strip()

        t0 = time.perf_counter()
        with analytics_session(self.config) as (con, stage_dir):
            load_source_into_duckdb(con, "__left_raw", left_source, self.config, stage_dir)
            load_source_into_duckdb(con, "__right_raw", right_source, self.config, stage_dir)
            lock_duckdb_connection(con)

            left_desc = {str(r[0]): str(r[1]) for r in con.execute('DESCRIBE "__left_raw"').fetchall()}
            right_desc = {str(r[0]): str(r[1]) for r in con.execute('DESCRIBE "__right_raw"').fetchall()}

            for k in keys:
                if k not in left_desc:
                    raise DataAnalyticsError(
                        f"Join key {k!r} not found in left source. Available: {', '.join(left_desc.keys())}."
                    )
                if k not in right_desc:
                    raise DataAnalyticsError(
                        f"Join key {k!r} not found in right source. Available: {', '.join(right_desc.keys())}."
                    )

            if compare_columns:
                comp_cols = [str(c).strip() for c in compare_columns if str(c).strip() and str(c).strip() not in keys]
                for c in comp_cols:
                    if c not in left_desc:
                        raise DataAnalyticsError(f"Compare column {c!r} not found in left source.")
                    if c not in right_desc:
                        raise DataAnalyticsError(f"Compare column {c!r} not found in right source.")
            else:
                comp_cols = [c for c in left_desc.keys() if c in right_desc and c not in keys]

            left_raw_count = int(con.execute('SELECT COUNT(*) FROM "__left_raw"').fetchone()[0])
            right_raw_count = int(con.execute('SELECT COUNT(*) FROM "__right_raw"').fetchone()[0])

            q_keys = ", ".join(quote_ident(k) for k in keys)

            def _count_dup_keys(tbl: str) -> Tuple[int, List[Dict[str, Any]]]:
                dup_rows = con.execute(
                    f"SELECT {q_keys}, COUNT(*) AS cnt FROM {quote_ident(tbl)} "
                    f"GROUP BY {q_keys} HAVING COUNT(*) > 1 ORDER BY cnt DESC LIMIT 10"
                ).fetchall()
                total_dups = int(
                    con.execute(
                        f"SELECT COUNT(*) FROM (SELECT {q_keys} FROM {quote_ident(tbl)} "
                        f"GROUP BY {q_keys} HAVING COUNT(*) > 1)"
                    ).fetchone()[0]
                )
                samples = [
                    {**{keys[i]: serialize_value(r[i]) for i in range(len(keys))}, "count": int(r[-1])}
                    for r in dup_rows
                ]
                return total_dups, samples

            left_dup_cnt, left_dup_samples = _count_dup_keys("__left_raw")
            right_dup_cnt, right_dup_samples = _count_dup_keys("__right_raw")

            if policy == "error" and (left_dup_cnt > 0 or right_dup_cnt > 0):
                raise DataAnalyticsError(
                    f"Duplicate join keys detected (left_duplicate_keys={left_dup_cnt}, "
                    f"right_duplicate_keys={right_dup_cnt}). Set `duplicate_key_policy` to "
                    f"'first' or 'aggregate' to handle duplicate keys. "
                    f"Samples: left={left_dup_samples[:3]}, right={right_dup_samples[:3]}"
                )

            def _prepare_side(raw_tbl: str, out_tbl: str, schema: Dict[str, str]) -> None:
                selected_cols = list(keys) + list(comp_cols)
                if policy == "first":
                    sel = ", ".join(quote_ident(c) for c in selected_cols)
                    con.execute(
                        f"CREATE TEMP TABLE {quote_ident(out_tbl)} AS "
                        f"SELECT {sel} FROM ("
                        f"  SELECT {sel}, ROW_NUMBER() OVER (PARTITION BY {q_keys}) AS __rn "
                        f"  FROM {quote_ident(raw_tbl)}"
                        f") WHERE __rn = 1"
                    )
                elif policy == "aggregate":
                    agg_exprs = [quote_ident(k) for k in keys]
                    for c in comp_cols:
                        qc = quote_ident(c)
                        if _is_numeric_type(schema[c]):
                            agg_exprs.append(f"SUM({qc}) AS {qc}")
                        else:
                            agg_exprs.append(f"FIRST({qc}) AS {qc}")
                    con.execute(
                        f"CREATE TEMP TABLE {quote_ident(out_tbl)} AS "
                        f"SELECT {', '.join(agg_exprs)} FROM {quote_ident(raw_tbl)} GROUP BY {q_keys}"
                    )
                else:
                    sel = ", ".join(quote_ident(c) for c in selected_cols)
                    con.execute(
                        f"CREATE TEMP TABLE {quote_ident(out_tbl)} AS "
                        f"SELECT {sel} FROM {quote_ident(raw_tbl)}"
                    )

            _prepare_side("__left_raw", "__left_prep", left_desc)
            _prepare_side("__right_raw", "__right_prep", right_desc)

            # Build FULL OUTER JOIN query
            join_cond = " AND ".join(
                f"l.{quote_ident(k)} IS NOT DISTINCT FROM r.{quote_ident(k)}" for k in keys
            )
            select_parts: List[str] = [
                f"CASE WHEN l.{quote_ident(keys[0])} IS NOT NULL OR "
                f"({' OR '.join(f'l.{quote_ident(k)} IS NOT NULL' for k in keys)}) THEN 1 ELSE 0 END AS __in_left",
                f"CASE WHEN r.{quote_ident(keys[0])} IS NOT NULL OR "
                f"({' OR '.join(f'r.{quote_ident(k)} IS NOT NULL' for k in keys)}) THEN 1 ELSE 0 END AS __in_right",
            ]
            # More robust side presence indicators via rowid/literal
            con.execute('ALTER TABLE "__left_prep" ADD COLUMN __has_left INTEGER DEFAULT 1')
            con.execute('ALTER TABLE "__right_prep" ADD COLUMN __has_right INTEGER DEFAULT 1')

            select_parts = [
                "COALESCE(l.__has_left, 0) AS __in_left",
                "COALESCE(r.__has_right, 0) AS __in_right",
            ]
            for k in keys:
                qk = quote_ident(k)
                select_parts.append(f"COALESCE(l.{qk}, r.{qk}) AS {quote_ident('__key_' + k)}")
            for c in comp_cols:
                qc = quote_ident(c)
                select_parts.append(f"l.{qc} AS {quote_ident('__l_' + c)}")
                select_parts.append(f"r.{qc} AS {quote_ident('__r_' + c)}")

            order_keys = ", ".join(quote_ident("__key_" + k) for k in keys)
            joined_rows = con.execute(
                f"SELECT {', '.join(select_parts)} "
                f'FROM "__left_prep" l FULL OUTER JOIN "__right_prep" r ON {join_cond} '
                f"ORDER BY {order_keys}"
            ).fetchall()

            numeric_comp_cols = [
                c for c in comp_cols if _is_numeric_type(left_desc[c]) and _is_numeric_type(right_desc[c])
            ]

            matched_rows: List[Dict[str, Any]] = []
            mismatch_rows: List[Dict[str, Any]] = []
            left_only_rows: List[Dict[str, Any]] = []
            right_only_rows: List[Dict[str, Any]] = []

            col_totals_acc: Dict[str, Dict[str, float]] = {
                c: {"left_total": 0.0, "right_total": 0.0} for c in numeric_comp_cols
            }

            n_keys = len(keys)
            for row in joined_rows:
                in_left = bool(row[0])
                in_right = bool(row[1])
                key_dict = {keys[i]: serialize_value(row[2 + i]) for i in range(n_keys)}

                base_idx = 2 + n_keys
                left_vals: Dict[str, Any] = {}
                right_vals: Dict[str, Any] = {}
                for c_idx, c in enumerate(comp_cols):
                    lv = row[base_idx + c_idx * 2]
                    rv = row[base_idx + c_idx * 2 + 1]
                    left_vals[c] = lv
                    right_vals[c] = rv
                    if c in col_totals_acc:
                        lf = _to_finite_float(lv)
                        rf = _to_finite_float(rv)
                        if in_left and lf is not None:
                            col_totals_acc[c]["left_total"] += lf
                        if in_right and rf is not None:
                            col_totals_acc[c]["right_total"] += rf

                if in_left and not in_right:
                    rec = dict(key_dict)
                    for c in comp_cols:
                        rec[f"{l_prefix}_{c}"] = serialize_value(left_vals[c])
                    left_only_rows.append(rec)
                    continue

                if in_right and not in_left:
                    rec = dict(key_dict)
                    for c in comp_cols:
                        rec[f"{r_prefix}_{c}"] = serialize_value(right_vals[c])
                    right_only_rows.append(rec)
                    continue

                # Present in both sides — compare all compare_columns
                diff_cols: List[str] = []
                rec = dict(key_dict)
                for c in comp_cols:
                    lv = left_vals[c]
                    rv = right_vals[c]
                    rec[f"{l_prefix}_{c}"] = serialize_value(lv)
                    rec[f"{r_prefix}_{c}"] = serialize_value(rv)
                    if c in numeric_comp_cols:
                        lf = _to_finite_float(lv)
                        rf = _to_finite_float(rv)
                        if lf is None and rf is None:
                            rec[f"diff_{c}"] = 0.0
                        elif lf is None or rf is None:
                            rec[f"diff_{c}"] = None
                            diff_cols.append(c)
                        else:
                            diff = round(lf - rf, 6)
                            rec[f"diff_{c}"] = diff
                            if abs(lf - rf) > tol + 1e-12:
                                diff_cols.append(c)
                    else:
                        slv = serialize_value(lv)
                        srv = serialize_value(rv)
                        if slv != srv:
                            diff_cols.append(c)

                if diff_cols:
                    rec["mismatched_columns"] = ", ".join(diff_cols)
                    mismatch_rows.append(rec)
                else:
                    matched_rows.append(rec)

        column_totals: Dict[str, Dict[str, float]] = {}
        for c, acc in col_totals_acc.items():
            lt = round(acc["left_total"], 6)
            rt = round(acc["right_total"], 6)
            column_totals[c] = {
                "left_total": lt,
                "right_total": rt,
                "net_diff": round(lt - rt, 6),
            }

        primary_col = numeric_comp_cols[0] if numeric_comp_cols else None
        left_total = column_totals[primary_col]["left_total"] if primary_col else None
        right_total = column_totals[primary_col]["right_total"] if primary_col else None
        net_diff = column_totals[primary_col]["net_diff"] if primary_col else None

        total_keys = len(matched_rows) + len(mismatch_rows) + len(left_only_rows) + len(right_only_rows)
        match_rate_pct = round((len(matched_rows) / total_keys) * 100.0, 2) if total_keys else 100.0

        excel_info: Optional[Dict[str, Any]] = None
        if write_excel_report or output_name:
            stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
            report_path = resolve_output_path(
                default_dir=self.config.output_dir,
                default_name=f"reconciliation_{stamp}.xlsx",
                expected_ext=".xlsx",
                output_dir=output_dir,
                output_name=output_name,
            )
            summary_metrics: List[Dict[str, Any]] = [
                {"metric": "Join Keys", "value": ", ".join(keys)},
                {"metric": "Compared Columns", "value": ", ".join(comp_cols) or "(keys only)"},
                {"metric": "Numeric Tolerance", "value": tol},
                {"metric": "Duplicate Key Policy", "value": policy},
                {"metric": "Left Source Rows", "value": left_raw_count},
                {"metric": "Right Source Rows", "value": right_raw_count},
                {"metric": "Match Rate (%)", "value": match_rate_pct},
            ]
            for c, tot in column_totals.items():
                summary_metrics.append({"metric": f"{l_prefix} Total ({c})", "value": tot["left_total"]})
                summary_metrics.append({"metric": f"{r_prefix} Total ({c})", "value": tot["right_total"]})
                summary_metrics.append({"metric": f"Net Diff ({c})", "value": tot["net_diff"]})

            excel_info = write_reconciliation_workbook(
                output_path=report_path,
                summary_metrics=summary_metrics,
                mismatches=mismatch_rows,
                left_only=left_only_rows,
                right_only=right_only_rows,
                matched=matched_rows,
                theme=theme,
                subtitle=f"Keys: {', '.join(keys)} | Tolerance: {tol} | Match Rate: {match_rate_pct}%",
            )

        elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)
        result: Dict[str, Any] = {
            "ok": True,
            "join_keys": keys,
            "compare_columns": comp_cols,
            "numeric_compare_columns": numeric_comp_cols,
            "tolerance": tol,
            "duplicate_key_policy": policy,
            "left_row_count": left_raw_count,
            "right_row_count": right_raw_count,
            "left_duplicate_keys": left_dup_cnt,
            "right_duplicate_keys": right_dup_cnt,
            "total_unique_keys": total_keys,
            "matched_count": len(matched_rows),
            "mismatch_count": len(mismatch_rows),
            "left_only_count": len(left_only_rows),
            "right_only_count": len(right_only_rows),
            "match_rate_pct": match_rate_pct,
            "primary_total_column": primary_col,
            "left_total": left_total,
            "right_total": right_total,
            "net_diff": net_diff,
            "column_totals": column_totals,
            "sample_mismatches": mismatch_rows[:sample_cap],
            "sample_left_only": left_only_rows[:sample_cap],
            "sample_right_only": right_only_rows[:sample_cap],
            "execution_ms": elapsed_ms,
        }
        if excel_info is not None:
            result["excel_report_path"] = excel_info["output_path"]
            result["excel_report_size_bytes"] = excel_info["size_bytes"]
            result["excel_report_sha256"] = excel_info["sha256"]
            result["excel_report_sheets"] = excel_info["sheets"]
        return result

    # ------------------------------------------------------------------
    # 7. data_export_excel (WRITE)
    # ------------------------------------------------------------------
    def export_excel(
        self,
        sheets: Sequence[Dict[str, Any]],
        sources: Optional[Dict[str, Union[str, Dict[str, Any]]]] = None,
        theme: str = "corporate_navy",
        freeze_panes: bool = True,
        autofilter: bool = True,
        summary_formulas: bool = True,
        include_summary_sheet: bool = False,
        output_dir: Optional[str] = None,
        output_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Build an executive-ready multi-sheet `.xlsx` workbook from inline rows and/or DuckDB SQL."""
        if not sheets:
            raise ValueError("`sheets` must contain at least one sheet specification.")

        needs_sql = any(isinstance(s, dict) and s.get("sql") for s in sheets)
        resolved_sheets: List[Dict[str, Any]] = []

        if needs_sql:
            with analytics_session(self.config) as (con, stage_dir):
                for table_alias, src in (sources or {}).items():
                    load_source_into_duckdb(con, str(table_alias), src, self.config, stage_dir)
                lock_duckdb_connection(con)

                for idx, spec in enumerate(sheets):
                    if not isinstance(spec, dict):
                        raise ValueError(f"Sheet entry #{idx + 1} must be an object.")
                    sheet_copy = dict(spec)
                    if spec.get("sql"):
                        validated_sql = validate_read_only_sql(str(spec["sql"]))
                        try:
                            columns, cur = _execute_query_with_schema(con, validated_sql)
                            col_names = [c["name"] for c in columns]
                            raw_rows = cur.fetchall()
                        except duckdb.Error as exc:
                            raise DataAnalyticsError(
                                self.config.redact_text(
                                    f"SQL error in sheet {spec.get('name', idx + 1)!r}: {exc}"
                                )
                            ) from exc
                        sheet_copy["columns"] = spec.get("columns") or col_names
                        sheet_copy["rows"] = [
                            {col_names[i]: serialize_value(r[i]) for i in range(len(col_names))}
                            for r in raw_rows
                        ]
                    resolved_sheets.append(sheet_copy)
        else:
            for idx, spec in enumerate(sheets):
                if not isinstance(spec, dict):
                    raise ValueError(f"Sheet entry #{idx + 1} must be an object.")
                resolved_sheets.append(dict(spec))

        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = resolve_output_path(
            default_dir=self.config.output_dir,
            default_name=f"report_{stamp}.xlsx",
            expected_ext=".xlsx",
            output_dir=output_dir,
            output_name=output_name,
        )
        return write_excel_workbook(
            sheets=resolved_sheets,
            output_path=out_path,
            theme=theme,
            freeze_panes=freeze_panes,
            autofilter=autofilter,
            summary_formulas=summary_formulas,
            include_summary_sheet=include_summary_sheet,
        )

    # ------------------------------------------------------------------
    # 8. data_render_chart (WRITE)
    # ------------------------------------------------------------------
    def render_chart(
        self,
        chart_type: str,
        data: Optional[List[Dict[str, Any]]] = None,
        sources: Optional[Dict[str, Union[str, Dict[str, Any]]]] = None,
        sql: Optional[str] = None,
        x: Optional[str] = None,
        y: Optional[Union[str, List[str]]] = None,
        y2: Optional[Union[str, List[str]]] = None,
        series: Optional[str] = None,
        value: Optional[str] = None,
        title: Optional[str] = None,
        subtitle: Optional[str] = None,
        x_label: Optional[str] = None,
        y_label: Optional[str] = None,
        y2_label: Optional[str] = None,
        theme: str = "light",
        output_format: str = "png",
        width: float = 10.0,
        height: float = 6.0,
        dpi: Optional[int] = None,
        show_values: Optional[bool] = None,
        rotate_x: Optional[int] = None,
        primary_style: str = "bar",
        output_dir: Optional[str] = None,
        output_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Render a publication-grade PNG/SVG chart from inline `data` OR a DuckDB SQL query over `sources`."""
        rows_data: List[Dict[str, Any]]
        if data is not None:
            if not isinstance(data, list) or not data:
                raise ValueError("`data` must be a non-empty list of row objects.")
            rows_data = data
        elif sql:
            validated_sql = validate_read_only_sql(sql)
            with analytics_session(self.config) as (con, stage_dir):
                for table_alias, src in (sources or {}).items():
                    load_source_into_duckdb(con, str(table_alias), src, self.config, stage_dir)
                lock_duckdb_connection(con)
                try:
                    columns, cur = _execute_query_with_schema(con, validated_sql)
                    col_names = [c["name"] for c in columns]
                    raw_rows = cur.fetchall()
                except duckdb.Error as exc:
                    raise DataAnalyticsError(self.config.redact_text(f"DuckDB SQL error: {exc}")) from exc
            rows_data = [
                {col_names[i]: serialize_value(r[i]) for i in range(len(col_names))}
                for r in raw_rows
            ]
        else:
            raise ValueError("Provide either inline `data` or `sql` (with optional `sources`) to render a chart.")

        fmt = (output_format or "png").strip().lower().lstrip(".")
        if fmt not in ("png", "svg"):
            raise ValueError("`output_format` must be 'png' or 'svg'.")
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = resolve_output_path(
            default_dir=self.config.output_dir,
            default_name=f"chart_{chart_type}_{stamp}.{fmt}",
            expected_ext=f".{fmt}",
            output_dir=output_dir,
            output_name=output_name,
        )

        return render_business_chart(
            data=rows_data,
            chart_type=chart_type,
            output_path=out_path,
            x=x,
            y=y,
            y2=y2,
            series=series,
            value=value,
            title=title,
            subtitle=subtitle,
            x_label=x_label,
            y_label=y_label,
            y2_label=y2_label,
            theme=theme,
            output_format=fmt,
            width=width,
            height=height,
            dpi=int(dpi) if dpi is not None else self.config.chart_dpi,
            show_values=show_values,
            rotate_x=rotate_x,
            primary_style=primary_style,
        )
