"""Unified multi-format table loader, SSRF-protected HTTP(S) fetcher, and DuckDB session manager.

Supports local files and remote `http(s)://` URLs (plus optional `s3://` when credentials are configured)
for `.csv`, `.tsv`, `.parquet`, `.json`, `.jsonl`/`.ndjson`, `.xlsx` (via `openpyxl`), and `.sqlite`/`.db`
(via Python `sqlite3`).
"""

from __future__ import annotations

import contextlib
import datetime as dt
import decimal
import ipaddress
import json
import math
import mimetypes
import os
import re
import socket
import sqlite3
import tempfile
import time
import uuid
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Sequence, Tuple, Union
from urllib.parse import unquote, urljoin, urlparse

import duckdb
import httpx
import openpyxl

from . import __version__
from .config import (
    DataAnalyticsConfig,
    DataAnalyticsError,
    parse_http_auth_header,
    sanitize_filename,
)

USER_AGENT = f"data-analytics-studio-mcp/{__version__}"
CHUNK_SIZE = 1024 * 1024  # 1 MiB
MAX_DOWNLOAD_BYTES = 512 * 1024 * 1024  # 512 MiB safety cap
MAX_REDIRECTS = 10
RETRYABLE_STATUS_CODES = {408, 425, 429, 500, 502, 503, 504}
BLOCKED_HOSTNAMES = {
    "localhost",
    "ip6-localhost",
    "ip6-loopback",
    "metadata.google.internal",
    "metadata",
}

SUPPORTED_FORMATS = ("csv", "tsv", "parquet", "json", "jsonl", "xlsx", "sqlite")

_EXT_TO_FORMAT = {
    ".csv": "csv",
    ".tsv": "tsv",
    ".tab": "tsv",
    ".parquet": "parquet",
    ".pq": "parquet",
    ".json": "json",
    ".jsonl": "jsonl",
    ".ndjson": "jsonl",
    ".xlsx": "xlsx",
    ".xlsm": "xlsx",
    ".sqlite": "sqlite",
    ".sqlite3": "sqlite",
    ".db": "sqlite",
}

_CONTENT_TYPE_TO_FORMAT = {
    "text/csv": "csv",
    "application/csv": "csv",
    "text/tab-separated-values": "tsv",
    "application/json": "json",
    "application/x-ndjson": "jsonl",
    "application/ndjson": "jsonl",
    "application/jsonl": "jsonl",
    "application/vnd.apache.parquet": "parquet",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": "xlsx",
    "application/vnd.sqlite3": "sqlite",
    "application/x-sqlite3": "sqlite",
}


def quote_ident(name: str) -> str:
    """Safely double-quote a SQL identifier for DuckDB or SQLite."""
    if not isinstance(name, str) or not name.strip():
        raise ValueError("SQL identifier must be a non-empty string.")
    return '"' + name.replace('"', '""') + '"'


def quote_sql_str(value: str) -> str:
    """Safely single-quote a SQL string literal."""
    return "'" + value.replace("'", "''") + "'"


def is_http_url(value: str) -> bool:
    low = (value or "").strip().lower()
    return low.startswith("http://") or low.startswith("https://")


def is_s3_url(value: str) -> bool:
    return (value or "").strip().lower().startswith("s3://")


def serialize_value(val: Any) -> Any:
    """Convert DuckDB / SQLite / OpenPyXL values to strict RFC 8259 JSON-safe Python primitives."""
    if val is None or isinstance(val, (bool, int, str)):
        return val
    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return None
        return val
    if isinstance(val, decimal.Decimal):
        if val.is_nan() or val.is_infinite():
            return None
        return float(val)
    if isinstance(val, (dt.datetime, dt.date, dt.time)):
        return val.isoformat()
    if isinstance(val, dt.timedelta):
        return str(val)
    if isinstance(val, (bytes, bytearray, memoryview)):
        return bytes(val).hex()
    if isinstance(val, uuid.UUID):
        return str(val)
    if isinstance(val, dict):
        return {str(k): serialize_value(v) for k, v in val.items()}
    if isinstance(val, (list, tuple)):
        return [serialize_value(v) for v in val]
    return str(val)


def _is_blocked_ip(ip_str: str) -> bool:
    try:
        ip = ipaddress.ip_address(ip_str)
    except ValueError:
        return True
    if isinstance(ip, ipaddress.IPv6Address) and ip.ipv4_mapped is not None:
        ip = ip.ipv4_mapped
    return bool(
        ip.is_private
        or ip.is_loopback
        or ip.is_link_local
        or ip.is_multicast
        or ip.is_reserved
        or ip.is_unspecified
    )


def validate_url_ssrf(url: str, allow_private_urls: bool = False) -> str:
    """Validate an http(s):// URL and block private/loopback/link-local targets unless explicitly allowed."""
    cleaned = (url or "").strip()
    parsed = urlparse(cleaned)
    scheme = (parsed.scheme or "").lower()
    if scheme not in ("http", "https"):
        raise ValueError(f"Unsupported URL scheme {scheme!r}; only http:// and https:// are allowed.")
    hostname = (parsed.hostname or "").strip().lower()
    if not hostname:
        raise ValueError("URL must contain a valid hostname.")

    if allow_private_urls:
        return cleaned

    if hostname in BLOCKED_HOSTNAMES or hostname.endswith(".localhost") or hostname.endswith(".local"):
        raise DataAnalyticsError(
            f"Blocked private/local URL host {hostname!r} (SSRF protection). "
            "Set DATA_ANALYTICS_ALLOW_PRIVATE_URLS=true only for trusted local testing."
        )

    try:
        ipaddress.ip_address(hostname)
        is_literal_ip = True
    except ValueError:
        is_literal_ip = False

    if is_literal_ip:
        if _is_blocked_ip(hostname):
            raise DataAnalyticsError(
                f"Blocked private/loopback/link-local IP address {hostname!r} (SSRF protection). "
                "Set DATA_ANALYTICS_ALLOW_PRIVATE_URLS=true only for trusted local testing."
            )
        return cleaned

    port = parsed.port or (443 if scheme == "https" else 80)
    try:
        infos = socket.getaddrinfo(hostname, port, type=socket.SOCK_STREAM)
    except socket.gaierror as exc:
        raise DataAnalyticsError(f"Could not resolve hostname {hostname!r}: {exc}") from exc

    if not infos:
        raise DataAnalyticsError(f"Hostname {hostname!r} resolved to no IP addresses.")

    for info in infos:
        addr = info[4][0].split("%", 1)[0]
        if _is_blocked_ip(addr):
            raise DataAnalyticsError(
                f"Blocked URL host {hostname!r} resolving to private/loopback/link-local IP {addr!r} "
                "(SSRF protection). Set DATA_ANALYTICS_ALLOW_PRIVATE_URLS=true only for trusted local testing."
            )

    return cleaned


def _extract_filename_from_cd(content_disposition: Optional[str]) -> Optional[str]:
    if not content_disposition:
        return None
    m_ext = re.search(r"filename\*\s*=\s*(?:UTF-8''|utf-8'')([^;\r\n]+)", content_disposition)
    if m_ext:
        return unquote(m_ext.group(1).strip().strip('"'))
    m_plain = re.search(r'filename\s*=\s*"([^"]+)"|filename\s*=\s*([^;\r\n]+)', content_disposition)
    if m_plain:
        raw = m_plain.group(1) or m_plain.group(2)
        if raw:
            return raw.strip().strip('"')
    return None


def _derive_filename(
    url: str,
    content_disposition: Optional[str] = None,
    content_type: Optional[str] = None,
) -> str:
    cd_name = _extract_filename_from_cd(content_disposition)
    if cd_name:
        return sanitize_filename(cd_name, fallback="dataset.dat")
    parsed = urlparse(url)
    path_part = unquote(parsed.path or "").rstrip("/")
    if path_part:
        candidate = Path(path_part).name
        if candidate and candidate not in (".", ".."):
            return sanitize_filename(candidate, fallback="dataset.dat")
    if content_type:
        ct_clean = content_type.split(";", 1)[0].strip().lower()
        fmt = _CONTENT_TYPE_TO_FORMAT.get(ct_clean)
        if fmt:
            return f"dataset.{fmt}"
        ext = mimetypes.guess_extension(ct_clean) or ""
        if ext:
            return sanitize_filename(f"dataset{ext}", fallback="dataset.dat")
    return "dataset.dat"


def _same_origin(url_a: str, url_b: str) -> bool:
    pa, pb = urlparse(url_a), urlparse(url_b)
    return (pa.scheme.lower(), (pa.hostname or "").lower(), pa.port) == (
        pb.scheme.lower(),
        (pb.hostname or "").lower(),
        pb.port,
    )


def fetch_http_dataset(
    url: str,
    staging_dir: Path,
    config: DataAnalyticsConfig,
    extra_headers: Optional[Dict[str, str]] = None,
    timeout_seconds: float = 120.0,
    max_retries: int = 3,
) -> Tuple[Path, Optional[str]]:
    """Download an HTTP(S) dataset into `staging_dir` with SSRF protection & retries.

    Returns `(local_path, detected_content_type)`.
    """
    target_url = validate_url_ssrf(url, allow_private_urls=config.allow_private_urls)
    staging_dir.mkdir(parents=True, exist_ok=True)

    base_headers: Dict[str, str] = {"User-Agent": USER_AGENT}
    auth_tuple = parse_http_auth_header(config.http_auth_header)
    if auth_tuple:
        base_headers[auth_tuple[0]] = auth_tuple[1]
    if extra_headers:
        for k, v in extra_headers.items():
            if k and v is not None:
                base_headers[str(k)] = str(v)

    last_err: Optional[Exception] = None
    timeout = httpx.Timeout(connect=20.0, read=timeout_seconds, write=timeout_seconds, pool=20.0)

    for attempt in range(max_retries):
        tmp_path: Optional[Path] = None
        try:
            with httpx.Client(http2=False, follow_redirects=False, timeout=timeout) as client:
                current_url = target_url
                req_headers = dict(base_headers)
                redirects = 0
                while True:
                    with client.stream("GET", current_url, headers=req_headers) as resp:
                        if resp.status_code in (301, 302, 303, 307, 308) and resp.headers.get("location"):
                            redirects += 1
                            if redirects > MAX_REDIRECTS:
                                raise DataAnalyticsError(f"Too many redirects (>{MAX_REDIRECTS}) while fetching URL.")
                            next_url = urljoin(current_url, resp.headers["location"])
                            validated_next = validate_url_ssrf(next_url, allow_private_urls=config.allow_private_urls)
                            if not _same_origin(current_url, validated_next):
                                # Never leak auth headers across origins
                                req_headers = {
                                    k: v
                                    for k, v in req_headers.items()
                                    if k.lower() not in ("authorization", "cookie", "x-api-key")
                                }
                            current_url = validated_next
                            continue

                        if resp.status_code in RETRYABLE_STATUS_CODES and attempt < max_retries - 1:
                            time.sleep(0.5 * (2**attempt))
                            break

                        if resp.status_code >= 400:
                            snippet = ""
                            try:
                                snippet = resp.read().decode("utf-8", errors="replace")[:300]
                            except Exception:
                                pass
                            raise DataAnalyticsError(
                                f"HTTP fetch failed with status {resp.status_code}: {snippet}".strip()
                            )

                        ctype = resp.headers.get("content-type")
                        derived_name = _derive_filename(
                            current_url,
                            content_disposition=resp.headers.get("content-disposition"),
                            content_type=ctype,
                        )
                        unique_prefix = uuid.uuid4().hex[:8]
                        final_path = staging_dir / f"{unique_prefix}_{derived_name}"
                        fd, tmp_name = tempfile.mkstemp(prefix=".das_dl_", suffix=".part", dir=str(staging_dir))
                        tmp_path = Path(tmp_name)
                        total = 0
                        with os.fdopen(fd, "wb") as fh:
                            for chunk in resp.iter_bytes(chunk_size=CHUNK_SIZE):
                                if chunk:
                                    total += len(chunk)
                                    if total > MAX_DOWNLOAD_BYTES:
                                        raise DataAnalyticsError(
                                            f"Remote dataset exceeds maximum download size ({MAX_DOWNLOAD_BYTES} bytes)."
                                        )
                                    fh.write(chunk)
                        os.replace(tmp_path, final_path)
                        tmp_path = None
                        return final_path, ctype
        except (httpx.TransportError, httpx.TimeoutException) as exc:
            if tmp_path is not None:
                tmp_path.unlink(missing_ok=True)
            last_err = exc
            if attempt < max_retries - 1:
                time.sleep(0.5 * (2**attempt))
                continue
            raise DataAnalyticsError(f"HTTP fetch failed after {max_retries} attempts: {exc}") from exc
        except Exception:
            if tmp_path is not None:
                tmp_path.unlink(missing_ok=True)
            raise

    raise DataAnalyticsError(f"HTTP fetch failed: {last_err}")


def normalize_source_spec(source: Union[str, Dict[str, Any]]) -> Dict[str, Any]:
    """Normalize a bare path/URL string or structured source object into a dict."""
    if isinstance(source, str):
        path = source.strip()
        if not path:
            raise ValueError("Source path/URL must be a non-empty string.")
        return {"path": path}
    if isinstance(source, dict):
        path = str(source.get("path") or "").strip()
        if not path:
            raise ValueError("Source object must include a non-empty `path` field.")
        spec: Dict[str, Any] = {"path": path}
        for key in ("format", "sheet", "table", "delimiter", "header", "headers"):
            if key in source and source[key] is not None:
                spec[key] = source[key]
        return spec
    raise ValueError("Source must be a file path/URL string or a source specification object.")


def detect_format(
    path_or_url: str,
    explicit_format: Optional[str] = None,
    content_type: Optional[str] = None,
) -> str:
    """Detect dataset format from explicit setting, file extension, or HTTP Content-Type."""
    if explicit_format:
        fmt = str(explicit_format).strip().lower().lstrip(".")
        if fmt == "ndjson":
            fmt = "jsonl"
        if fmt in ("sqlite3", "db"):
            fmt = "sqlite"
        if fmt == "xlsm":
            fmt = "xlsx"
        if fmt not in SUPPORTED_FORMATS:
            raise ValueError(
                f"Unsupported format {explicit_format!r}. Supported: {', '.join(SUPPORTED_FORMATS)}."
            )
        return fmt

    parsed = urlparse(path_or_url)
    candidate_path = parsed.path if parsed.scheme in ("http", "https", "s3") else path_or_url
    ext = Path(candidate_path).suffix.lower()
    if ext in _EXT_TO_FORMAT:
        return _EXT_TO_FORMAT[ext]

    if content_type:
        ct_clean = content_type.split(";", 1)[0].strip().lower()
        if ct_clean in _CONTENT_TYPE_TO_FORMAT:
            return _CONTENT_TYPE_TO_FORMAT[ct_clean]

    raise DataAnalyticsError(
        f"Could not infer dataset format for {path_or_url!r}. "
        f"Provide an explicit `format` ({', '.join(SUPPORTED_FORMATS)}) or use a recognized file extension."
    )


def _infer_duckdb_type(values: Sequence[Any]) -> str:
    """Infer a safe DuckDB SQL column type from Python cell values."""
    saw_bool = False
    saw_int = False
    saw_float = False
    saw_datetime = False
    saw_date = False
    saw_time = False
    saw_str = False
    saw_bytes = False

    for v in values:
        if v is None:
            continue
        if isinstance(v, bool):
            saw_bool = True
        elif isinstance(v, int):
            saw_int = True
        elif isinstance(v, (float, decimal.Decimal)):
            saw_float = True
        elif isinstance(v, dt.datetime):
            saw_datetime = True
        elif isinstance(v, dt.date):
            saw_date = True
        elif isinstance(v, dt.time):
            saw_time = True
        elif isinstance(v, (bytes, bytearray, memoryview)):
            saw_bytes = True
        else:
            saw_str = True

    active_kinds = sum(
        [
            saw_bool,
            saw_int or saw_float,
            saw_datetime or saw_date,
            saw_time,
            saw_str,
            saw_bytes,
        ]
    )
    if active_kinds == 0:
        return "VARCHAR"
    if active_kinds > 1:
        return "VARCHAR"
    if saw_bool:
        return "BOOLEAN"
    if saw_float:
        return "DOUBLE"
    if saw_int:
        # Guard against >64-bit signed ints
        for v in values:
            if isinstance(v, int) and not isinstance(v, bool):
                if v < -(2**63) or v > (2**63 - 1):
                    return "DOUBLE"
        return "BIGINT"
    if saw_datetime:
        return "TIMESTAMP"
    if saw_date:
        return "DATE"
    if saw_time:
        return "TIME"
    if saw_bytes:
        return "BLOB"
    return "VARCHAR"


def _coerce_for_duckdb(val: Any, col_type: str) -> Any:
    if val is None:
        return None
    if col_type == "VARCHAR":
        if isinstance(val, (dt.datetime, dt.date, dt.time)):
            return val.isoformat()
        if isinstance(val, (bytes, bytearray, memoryview)):
            return bytes(val).hex()
        return str(val)
    if col_type == "BOOLEAN":
        return bool(val)
    if col_type == "BIGINT":
        return int(val)
    if col_type == "DOUBLE":
        if isinstance(val, decimal.Decimal):
            if val.is_nan() or val.is_infinite():
                return None
            return float(val)
        f = float(val)
        return None if (math.isnan(f) or math.isinf(f)) else f
    if col_type == "TIMESTAMP":
        if isinstance(val, dt.datetime):
            if val.tzinfo is not None:
                return val.astimezone(dt.timezone.utc).replace(tzinfo=None)
            return val
        if isinstance(val, dt.date):
            return dt.datetime(val.year, val.month, val.day)
        return val
    if col_type == "DATE":
        if isinstance(val, dt.datetime):
            return val.date()
        return val
    if col_type == "BLOB":
        return bytes(val)
    return val


def _dedupe_column_names(raw_headers: Sequence[Any]) -> List[str]:
    seen: Dict[str, int] = {}
    cols: List[str] = []
    for idx, raw in enumerate(raw_headers):
        base = str(raw).strip() if raw is not None and str(raw).strip() else f"col_{idx + 1}"
        if base in seen:
            seen[base] += 1
            name = f"{base}_{seen[base]}"
            while name in seen:
                seen[base] += 1
                name = f"{base}_{seen[base]}"
            seen[name] = 1
            cols.append(name)
        else:
            seen[base] = 1
            cols.append(base)
    return cols


def _insert_rows_into_duckdb(
    con: duckdb.DuckDBPyConnection,
    table_name: str,
    columns: Sequence[str],
    col_types: Sequence[str],
    rows: Sequence[Sequence[Any]],
) -> int:
    q_table = quote_ident(table_name)
    col_defs = ", ".join(f"{quote_ident(c)} {t}" for c, t in zip(columns, col_types))
    con.execute(f"CREATE OR REPLACE TABLE {q_table} ({col_defs})")
    if not rows:
        return 0
    placeholders = ", ".join(["?"] * len(columns))
    insert_sql = f"INSERT INTO {q_table} VALUES ({placeholders})"
    batch_size = 5000
    for start in range(0, len(rows), batch_size):
        chunk = rows[start : start + batch_size]
        coerced = [
            tuple(_coerce_for_duckdb(row[c_idx], col_types[c_idx]) for c_idx in range(len(columns)))
            for row in chunk
        ]
        con.executemany(insert_sql, coerced)
    return len(rows)


def _select_xlsx_sheet(wb: openpyxl.Workbook, sheet: Optional[str]) -> str:
    sheetnames = wb.sheetnames
    if not sheetnames:
        raise DataAnalyticsError("Excel workbook contains no sheets.")
    if sheet is None or not str(sheet).strip():
        return sheetnames[0]
    requested = str(sheet).strip()
    if requested in sheetnames:
        return requested
    # Case-insensitive fallback
    lower_map = {s.lower(): s for s in sheetnames}
    if requested.lower() in lower_map:
        return lower_map[requested.lower()]
    raise DataAnalyticsError(
        f"Sheet {requested!r} not found in workbook. Available sheets: {', '.join(sheetnames)}."
    )


def _load_xlsx_into_duckdb(
    con: duckdb.DuckDBPyConnection,
    path: Path,
    table_name: str,
    sheet: Optional[str] = None,
    header: bool = True,
) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(str(path), read_only=True, data_only=True)
    try:
        chosen_sheet = _select_xlsx_sheet(wb, sheet)
        ws = wb[chosen_sheet]
        raw_rows: List[Tuple[Any, ...]] = []
        for row in ws.iter_rows(values_only=True):
            # Keep track of rows; strip trailing empty rows afterward
            raw_rows.append(tuple(row))
    finally:
        wb.close()

    # Trim leading and trailing completely-empty rows
    while raw_rows and all(v is None or (isinstance(v, str) and not v.strip()) for v in raw_rows[0]):
        raw_rows.pop(0)
    while raw_rows and all(v is None or (isinstance(v, str) and not v.strip()) for v in raw_rows[-1]):
        raw_rows.pop()

    if not raw_rows:
        raise DataAnalyticsError(f"Excel sheet {chosen_sheet!r} in {path.name!r} is empty.")

    # Trim trailing completely-empty columns
    max_width = max(len(r) for r in raw_rows)
    while max_width > 0:
        if all(len(r) < max_width or r[max_width - 1] is None for r in raw_rows):
            max_width -= 1
        else:
            break
    if max_width == 0:
        raise DataAnalyticsError(f"Excel sheet {chosen_sheet!r} in {path.name!r} has no non-empty cells.")

    padded_rows = [tuple(list(r[:max_width]) + [None] * max(0, max_width - len(r))) for r in raw_rows]

    if header:
        columns = _dedupe_column_names(padded_rows[0])
        data_rows = padded_rows[1:]
    else:
        columns = [f"col_{i + 1}" for i in range(max_width)]
        data_rows = padded_rows

    col_types = [
        _infer_duckdb_type([row[c_idx] for row in data_rows])
        for c_idx in range(len(columns))
    ]
    row_count = _insert_rows_into_duckdb(con, table_name, columns, col_types, data_rows)
    return {
        "table": table_name,
        "format": "xlsx",
        "sheet": chosen_sheet,
        "rows": row_count,
        "columns": len(columns),
    }


def _load_sqlite_into_duckdb(
    con: duckdb.DuckDBPyConnection,
    path: Path,
    table_name: str,
    sqlite_table: Optional[str] = None,
) -> Dict[str, Any]:
    uri = f"file:{path.resolve()}?mode=ro"
    scon = sqlite3.connect(uri, uri=True)
    try:
        cur = scon.cursor()
        tables = [
            row[0]
            for row in cur.execute(
                "SELECT name FROM sqlite_master WHERE type IN ('table', 'view') "
                "AND name NOT LIKE 'sqlite_%' ORDER BY name"
            ).fetchall()
        ]
        if not tables:
            raise DataAnalyticsError(f"SQLite database {path.name!r} contains no user tables or views.")

        if sqlite_table and str(sqlite_table).strip():
            req = str(sqlite_table).strip()
            if req in tables:
                chosen = req
            else:
                lower_map = {t.lower(): t for t in tables}
                if req.lower() in lower_map:
                    chosen = lower_map[req.lower()]
                else:
                    raise DataAnalyticsError(
                        f"Table {req!r} not found in SQLite database. Available tables: {', '.join(tables)}."
                    )
        else:
            chosen = tables[0]

        q_chosen = quote_ident(chosen)
        cur.execute(f"SELECT * FROM {q_chosen}")
        raw_col_names = [desc[0] for desc in (cur.description or [])]
        if not raw_col_names:
            raise DataAnalyticsError(f"SQLite table {chosen!r} has no columns.")
        columns = _dedupe_column_names(raw_col_names)
        data_rows = cur.fetchall()
    finally:
        scon.close()

    col_types = [
        _infer_duckdb_type([row[c_idx] for row in data_rows])
        for c_idx in range(len(columns))
    ]
    row_count = _insert_rows_into_duckdb(con, table_name, columns, col_types, data_rows)
    return {
        "table": table_name,
        "format": "sqlite",
        "sqlite_table": chosen,
        "available_tables": tables,
        "rows": row_count,
        "columns": len(columns),
    }


def _load_json_into_duckdb(
    con: duckdb.DuckDBPyConnection,
    path: Path,
    table_name: str,
    fmt: str,
) -> Dict[str, Any]:
    q_table = quote_ident(table_name)
    q_path = quote_sql_str(str(path))
    if fmt == "jsonl":
        try:
            con.execute(
                f"CREATE OR REPLACE TABLE {q_table} AS "
                f"SELECT * FROM read_json_auto({q_path}, format='newline_delimited')"
            )
        except duckdb.Error:
            con.execute(f"CREATE OR REPLACE TABLE {q_table} AS SELECT * FROM read_json_auto({q_path})")
    else:
        try:
            con.execute(f"CREATE OR REPLACE TABLE {q_table} AS SELECT * FROM read_json_auto({q_path})")
        except duckdb.Error:
            # Fallback via Python json.loads for edge cases (e.g., JSON object with nested array or single object)
            raw = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(raw, dict):
                records = [raw]
            elif isinstance(raw, list):
                records = [r for r in raw if isinstance(r, dict)]
            else:
                raise DataAnalyticsError(f"JSON file {path.name!r} does not contain tabular objects.")
            if not records:
                raise DataAnalyticsError(f"JSON file {path.name!r} contains no records.")
            cols_ordered: List[str] = []
            for rec in records:
                for k in rec.keys():
                    if k not in cols_ordered:
                        cols_ordered.append(str(k))
            data_rows = [tuple(rec.get(c) for c in cols_ordered) for rec in records]
            col_types = [
                _infer_duckdb_type([r[idx] for r in data_rows]) for idx in range(len(cols_ordered))
            ]
            _insert_rows_into_duckdb(con, table_name, cols_ordered, col_types, data_rows)

    row_count = int(con.execute(f"SELECT COUNT(*) FROM {q_table}").fetchone()[0])
    col_count = len(con.execute(f"DESCRIBE {q_table}").fetchall())
    return {
        "table": table_name,
        "format": fmt,
        "rows": row_count,
        "columns": col_count,
    }


def _configure_s3_secret(con: duckdb.DuckDBPyConnection, config: DataAnalyticsConfig) -> None:
    if config.s3_access_key_id and config.s3_secret_access_key:
        con.execute(
            f"CREATE OR REPLACE TEMP SECRET __das_s3 ("
            f"TYPE S3, "
            f"KEY_ID {quote_sql_str(config.s3_access_key_id)}, "
            f"SECRET {quote_sql_str(config.s3_secret_access_key)}"
            f")"
        )


def load_source_into_duckdb(
    con: duckdb.DuckDBPyConnection,
    table_name: str,
    source: Union[str, Dict[str, Any]],
    config: DataAnalyticsConfig,
    staging_dir: Path,
) -> Dict[str, Any]:
    """Load a local file, HTTP(S) URL, or S3 URI into a DuckDB in-memory table."""
    spec = normalize_source_spec(source)
    raw_path = spec["path"]
    explicit_fmt = spec.get("format")
    content_type: Optional[str] = None

    if is_s3_url(raw_path):
        fmt = detect_format(raw_path, explicit_format=explicit_fmt)
        if fmt not in ("csv", "tsv", "parquet", "json", "jsonl"):
            raise DataAnalyticsError(
                f"Direct s3:// loading supports csv/tsv/parquet/json/jsonl (got {fmt!r}). "
                "Download .xlsx or .sqlite locally first."
            )
        _configure_s3_secret(con, config)
        q_table = quote_ident(table_name)
        q_uri = quote_sql_str(raw_path)
        try:
            if fmt == "parquet":
                con.execute(f"CREATE OR REPLACE TABLE {q_table} AS SELECT * FROM read_parquet({q_uri})")
            elif fmt in ("csv", "tsv"):
                delim = spec.get("delimiter") or ("\t" if fmt == "tsv" else None)
                header_opt = bool(spec.get("header", True))
                opts = [f"header={'true' if header_opt else 'false'}"]
                if delim:
                    opts.append(f"delim={quote_sql_str(str(delim))}")
                con.execute(
                    f"CREATE OR REPLACE TABLE {q_table} AS SELECT * FROM read_csv_auto({q_uri}, {', '.join(opts)})"
                )
            elif fmt == "jsonl":
                con.execute(
                    f"CREATE OR REPLACE TABLE {q_table} AS "
                    f"SELECT * FROM read_json_auto({q_uri}, format='newline_delimited')"
                )
            else:
                con.execute(f"CREATE OR REPLACE TABLE {q_table} AS SELECT * FROM read_json_auto({q_uri})")
        except duckdb.Error as exc:
            raise DataAnalyticsError(
                config.redact_text(f"Failed to load S3 dataset {raw_path!r}: {exc}")
            ) from exc
        row_count = int(con.execute(f"SELECT COUNT(*) FROM {q_table}").fetchone()[0])
        col_count = len(con.execute(f"DESCRIBE {q_table}").fetchall())
        return {"table": table_name, "format": fmt, "rows": row_count, "columns": col_count}

    if is_http_url(raw_path):
        local_path, content_type = fetch_http_dataset(
            url=raw_path,
            staging_dir=staging_dir,
            config=config,
            extra_headers=spec.get("headers"),
        )
        fmt = detect_format(str(local_path), explicit_format=explicit_fmt, content_type=content_type)
    else:
        local_path = Path(os.path.expanduser(raw_path)).resolve()
        if not local_path.is_file():
            raise FileNotFoundError(f"Dataset file not found: {local_path}")
        fmt = detect_format(str(local_path), explicit_format=explicit_fmt)

    q_table = quote_ident(table_name)
    q_path = quote_sql_str(str(local_path))

    try:
        if fmt in ("csv", "tsv"):
            delim = spec.get("delimiter") or ("\t" if fmt == "tsv" else None)
            header_opt = bool(spec.get("header", True))
            opts = [f"header={'true' if header_opt else 'false'}", "auto_detect=true"]
            if delim:
                opts.append(f"delim={quote_sql_str(str(delim))}")
            con.execute(
                f"CREATE OR REPLACE TABLE {q_table} AS SELECT * FROM read_csv_auto({q_path}, {', '.join(opts)})"
            )
            row_count = int(con.execute(f"SELECT COUNT(*) FROM {q_table}").fetchone()[0])
            col_count = len(con.execute(f"DESCRIBE {q_table}").fetchall())
            return {"table": table_name, "format": fmt, "rows": row_count, "columns": col_count}

        if fmt == "parquet":
            con.execute(f"CREATE OR REPLACE TABLE {q_table} AS SELECT * FROM read_parquet({q_path})")
            row_count = int(con.execute(f"SELECT COUNT(*) FROM {q_table}").fetchone()[0])
            col_count = len(con.execute(f"DESCRIBE {q_table}").fetchall())
            return {"table": table_name, "format": fmt, "rows": row_count, "columns": col_count}

        if fmt in ("json", "jsonl"):
            return _load_json_into_duckdb(con, local_path, table_name, fmt)

        if fmt == "xlsx":
            return _load_xlsx_into_duckdb(
                con,
                local_path,
                table_name,
                sheet=spec.get("sheet"),
                header=bool(spec.get("header", True)),
            )

        if fmt == "sqlite":
            return _load_sqlite_into_duckdb(
                con,
                local_path,
                table_name,
                sqlite_table=spec.get("table"),
            )
    except DataAnalyticsError:
        raise
    except Exception as exc:
        raise DataAnalyticsError(
            config.redact_text(f"Failed to load dataset {raw_path!r} as {fmt}: {exc}")
        ) from exc

    raise DataAnalyticsError(f"Unsupported format: {fmt}")


def inspect_workbook_or_sqlite(
    source: str,
    config: DataAnalyticsConfig,
    preview_rows: int = 5,
    headers: Optional[Dict[str, str]] = None,
) -> Dict[str, Any]:
    """Inspect sheets of an `.xlsx` workbook OR tables/views of a `.sqlite`/`.db` database."""
    cleaned = (source or "").strip()
    if not cleaned:
        raise ValueError("`source` must be a non-empty file path or http(s):// URL.")
    preview_rows = max(0, min(50, int(preview_rows)))

    with tempfile.TemporaryDirectory(prefix="das_inspect_") as tmpdir:
        tmp_path = Path(tmpdir)
        content_type: Optional[str] = None
        if is_http_url(cleaned):
            local_path, content_type = fetch_http_dataset(
                url=cleaned,
                staging_dir=tmp_path,
                config=config,
                extra_headers=headers,
            )
        else:
            local_path = Path(os.path.expanduser(cleaned)).resolve()
            if not local_path.is_file():
                raise FileNotFoundError(f"File not found: {local_path}")

        fmt = detect_format(str(local_path), content_type=content_type)
        if fmt not in ("xlsx", "sqlite"):
            raise DataAnalyticsError(
                f"`data_inspect_workbook` supports `.xlsx` workbooks and `.sqlite`/`.db` databases "
                f"(detected {fmt!r}). Use `data_profile` for flat files."
            )

        size_bytes = local_path.stat().st_size

        if fmt == "xlsx":
            wb = openpyxl.load_workbook(str(local_path), read_only=True, data_only=True)
            try:
                sheets_info: List[Dict[str, Any]] = []
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    row_count = 0
                    col_count = 0
                    header_vals: List[Any] = []
                    previews: List[List[Any]] = []
                    for r in ws.iter_rows(values_only=True):
                        if all(v is None or (isinstance(v, str) and not v.strip()) for v in r):
                            continue
                        # Trim trailing Nones
                        trimmed = list(r)
                        while trimmed and trimmed[-1] is None:
                            trimmed.pop()
                        col_count = max(col_count, len(trimmed))
                        if row_count == 0:
                            header_vals = [serialize_value(v) for v in trimmed]
                        elif len(previews) < preview_rows:
                            previews.append([serialize_value(v) for v in trimmed])
                        row_count += 1
                    data_row_count = max(0, row_count - 1) if row_count > 0 else 0
                    sheets_info.append(
                        {
                            "name": sname,
                            "total_non_empty_rows": row_count,
                            "data_row_count": data_row_count,
                            "column_count": col_count,
                            "headers": header_vals,
                            "preview_rows": previews,
                        }
                    )
            finally:
                wb.close()

            return {
                "ok": True,
                "kind": "xlsx",
                "source": cleaned,
                "size_bytes": size_bytes,
                "sheet_count": len(sheets_info),
                "sheets": sheets_info,
            }

        # SQLite
        uri = f"file:{local_path.resolve()}?mode=ro"
        scon = sqlite3.connect(uri, uri=True)
        try:
            cur = scon.cursor()
            objs = cur.execute(
                "SELECT name, type FROM sqlite_master WHERE type IN ('table', 'view') "
                "AND name NOT LIKE 'sqlite_%' ORDER BY name"
            ).fetchall()
            tables_info: List[Dict[str, Any]] = []
            for tname, ttype in objs:
                q_tname = quote_ident(tname)
                col_rows = cur.execute(f"PRAGMA table_info({q_tname})").fetchall()
                cols = [
                    {
                        "name": c[1],
                        "type": c[2] or "ANY",
                        "notnull": bool(c[3]),
                        "primary_key": bool(c[5]),
                    }
                    for c in col_rows
                ]
                cnt = int(cur.execute(f"SELECT COUNT(*) FROM {q_tname}").fetchone()[0])
                preview_data: List[Dict[str, Any]] = []
                if preview_rows > 0:
                    pcur = scon.execute(f"SELECT * FROM {q_tname} LIMIT ?", (preview_rows,))
                    pcols = [d[0] for d in (pcur.description or [])]
                    for prow in pcur.fetchall():
                        preview_data.append(
                            {pcols[i]: serialize_value(prow[i]) for i in range(len(pcols))}
                        )
                tables_info.append(
                    {
                        "name": tname,
                        "type": ttype,
                        "row_count": cnt,
                        "column_count": len(cols),
                        "columns": cols,
                        "preview_rows": preview_data,
                    }
                )
        finally:
            scon.close()

        return {
            "ok": True,
            "kind": "sqlite",
            "source": cleaned,
            "size_bytes": size_bytes,
            "table_count": len(tables_info),
            "tables": tables_info,
        }


def lock_duckdb_connection(con: duckdb.DuckDBPyConnection) -> None:
    """Disable external filesystem/network access and lock DuckDB configuration."""
    con.execute("SET enable_external_access = false")
    try:
        con.execute("SET lock_configuration = true")
    except duckdb.Error:
        # Older DuckDB builds may not support lock_configuration, though 1.1+ does.
        pass


@contextlib.contextmanager
def analytics_session(
    config: DataAnalyticsConfig,
) -> Iterator[Tuple[duckdb.DuckDBPyConnection, Path]]:
    """Context manager yielding an isolated in-memory DuckDB connection and temp staging directory."""
    con = duckdb.connect(":memory:")
    with tempfile.TemporaryDirectory(prefix="das_stage_") as tmpdir:
        try:
            con.execute(f"SET memory_limit = {quote_sql_str(config.memory_limit)}")
            con.execute(f"SET threads = {int(config.threads)}")
            yield con, Path(tmpdir)
        finally:
            try:
                con.close()
            except Exception:
                pass
