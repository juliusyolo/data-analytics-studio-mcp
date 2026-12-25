"""Executive-grade multi-sheet Excel (.xlsx) generator via OpenPyXL with live Excel formulas."""

from __future__ import annotations

import datetime as dt
import decimal
import math
import os
import re
import tempfile
import unicodedata
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .config import DataAnalyticsError, compute_file_sha256

EXCEL_THEMES: Dict[str, Dict[str, str]] = {
    "corporate_navy": {
        "banner_bg": "102A43",
        "banner_fg": "FFFFFF",
        "header_bg": "1B365D",
        "header_fg": "FFFFFF",
        "zebra_bg": "F4F7FB",
        "total_bg": "E6EEF8",
        "total_fg": "102A43",
        "border": "D9E2EC",
        "accent": "2563EB",
    },
    "slate_minimal": {
        "banner_bg": "1E293B",
        "banner_fg": "F8FAFC",
        "header_bg": "334155",
        "header_fg": "FFFFFF",
        "zebra_bg": "F8FAFC",
        "total_bg": "F1F5F9",
        "total_fg": "0F172A",
        "border": "E2E8F0",
        "accent": "475569",
    },
    "warm_sand": {
        "banner_bg": "2C2420",
        "banner_fg": "FAF7F2",
        "header_bg": "4A3B32",
        "header_fg": "FFFFFF",
        "zebra_bg": "FAF7F2",
        "total_bg": "F3ECE2",
        "total_fg": "2C2420",
        "border": "E7DFD5",
        "accent": "B45309",
    },
}

NUMBER_FORMAT_PRESETS: Dict[str, str] = {
    "currency": "$#,##0.00",
    "percent": "0.00%",
    "integer": "#,##0",
    "float": "#,##0.00",
    "date": "yyyy-mm-dd",
    "datetime": "yyyy-mm-dd hh:mm",
    "text": "@",
}

_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]+")


def sanitize_sheet_name(name: str, used_names: set[str], fallback: str = "Sheet") -> str:
    """Return a valid unique Excel sheet name (<=31 chars, no illegal chars)."""
    cleaned = _INVALID_SHEET_CHARS_RE.sub("_", (name or "").strip()).strip("'")
    if not cleaned:
        cleaned = fallback
    base = cleaned[:31]
    candidate = base
    suffix_idx = 2
    while candidate.lower() in used_names:
        suffix = f"_{suffix_idx}"
        candidate = f"{base[: 31 - len(suffix)]}{suffix}"
        suffix_idx += 1
    used_names.add(candidate.lower())
    return candidate


def quote_excel_sheet(sheet_name: str) -> str:
    return "'" + sheet_name.replace("'", "''") + "'"


def _display_width(value: Any) -> int:
    if value is None:
        return 0
    text = str(value)
    if "\n" in text:
        text = max(text.splitlines(), key=len, default="")
    width = 0
    for ch in text:
        width += 2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1
    return width


def _is_numeric_value(val: Any) -> bool:
    if isinstance(val, bool) or val is None:
        return False
    if isinstance(val, (int, float, decimal.Decimal)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return False
        if isinstance(val, decimal.Decimal) and (val.is_nan() or val.is_infinite()):
            return False
        return True
    return False


def _excel_safe_value(val: Any) -> Any:
    """Prepare a cell value for OpenPyXL while neutralizing accidental non-numeric objects."""
    if val is None or isinstance(val, (bool, int, str)):
        return val
    if isinstance(val, float):
        return None if (math.isnan(val) or math.isinf(val)) else val
    if isinstance(val, decimal.Decimal):
        return None if (val.is_nan() or val.is_infinite()) else float(val)
    if isinstance(val, dt.datetime):
        if val.tzinfo is not None:
            return val.astimezone(dt.timezone.utc).replace(tzinfo=None)
        return val
    if isinstance(val, (dt.date, dt.time)):
        return val
    if isinstance(val, (bytes, bytearray, memoryview)):
        return bytes(val).hex()
    return str(val)


def _resolve_num_format(fmt_spec: Optional[str]) -> Optional[str]:
    if not fmt_spec:
        return None
    key = str(fmt_spec).strip()
    return NUMBER_FORMAT_PRESETS.get(key.lower(), key)


def _detect_numeric_columns(
    columns: Sequence[str],
    rows: Sequence[Sequence[Any]],
    column_formats: Dict[str, str],
) -> Dict[int, str]:
    """Identify numeric column indices and decide whether summary formula should be SUM or AVERAGE."""
    result: Dict[int, str] = {}
    for c_idx, col_name in enumerate(columns):
        fmt_hint = (column_formats.get(col_name) or "").strip().lower()
        non_null = [r[c_idx] for r in rows if c_idx < len(r) and r[c_idx] is not None]
        if not non_null:
            continue
        if all(_is_numeric_value(v) for v in non_null):
            # Avoid summing ID-like integer columns unless explicitly formatted as currency/integer/float
            low_name = col_name.lower()
            is_id_col = (
                low_name in ("id", "year", "month", "day", "zip", "zipcode", "postal_code")
                or low_name.endswith("_id")
            ) and fmt_hint not in ("currency", "float", "integer", "percent")
            if is_id_col:
                continue
            if fmt_hint == "percent" or any(k in low_name for k in ("pct", "rate", "ratio", "margin", "percent")):
                result[c_idx] = "AVERAGE"
            else:
                result[c_idx] = "SUM"
    return result


def _populate_styled_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    columns: Sequence[str],
    rows: Sequence[Sequence[Any]],
    palette: Dict[str, str],
    title: Optional[str] = None,
    subtitle: Optional[str] = None,
    column_formats: Optional[Dict[str, str]] = None,
    freeze_panes: bool = True,
    autofilter: bool = True,
    summary_formulas: bool = True,
) -> Dict[str, Any]:
    col_formats = column_formats or {}
    thin_side = Side(style="thin", color=palette["border"])
    double_side = Side(style="double", color=palette["header_bg"])
    top_total_side = Side(style="thin", color=palette["header_bg"])

    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(left=thin_side, right=thin_side, top=top_total_side, bottom=double_side)

    header_fill = PatternFill(start_color=palette["header_bg"], end_color=palette["header_bg"], fill_type="solid")
    zebra_fill = PatternFill(start_color=palette["zebra_bg"], end_color=palette["zebra_bg"], fill_type="solid")
    total_fill = PatternFill(start_color=palette["total_bg"], end_color=palette["total_bg"], fill_type="solid")
    banner_fill = PatternFill(start_color=palette["banner_bg"], end_color=palette["banner_bg"], fill_type="solid")

    header_font = Font(name="Calibri", size=11, bold=True, color=palette["header_fg"])
    body_font = Font(name="Calibri", size=10, color="0F172A")
    total_font = Font(name="Calibri", size=10, bold=True, color=palette["total_fg"])
    banner_font = Font(name="Calibri", size=13, bold=True, color=palette["banner_fg"])
    sub_font = Font(name="Calibri", size=10, italic=True, color="475569")

    current_row = 1
    n_cols = max(1, len(columns))

    if title:
        ws.cell(row=current_row, column=1, value=title)
        if n_cols > 1:
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=n_cols)
        banner_cell = ws.cell(row=current_row, column=1)
        banner_cell.font = banner_font
        banner_cell.fill = banner_fill
        banner_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[current_row].height = 28
        current_row += 1

    if subtitle:
        ws.cell(row=current_row, column=1, value=subtitle)
        if n_cols > 1:
            ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=n_cols)
        sub_cell = ws.cell(row=current_row, column=1)
        sub_cell.font = sub_font
        sub_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[current_row].height = 20
        current_row += 1

    header_row = current_row
    col_widths: List[int] = [max(10, _display_width(c) + 4) for c in columns]

    for c_idx, col_name in enumerate(columns, start=1):
        cell = ws.cell(row=header_row, column=c_idx, value=str(col_name))
        cell.font = header_font
        cell.fill = header_fill
        cell.border = cell_border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[header_row].height = 24

    data_start_row = header_row + 1
    for r_offset, row_vals in enumerate(rows):
        excel_row = data_start_row + r_offset
        is_zebra = (r_offset % 2) == 1
        for c_idx, col_name in enumerate(columns, start=1):
            raw_v = row_vals[c_idx - 1] if (c_idx - 1) < len(row_vals) else None
            val = _excel_safe_value(raw_v)
            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            cell.font = body_font
            cell.border = cell_border
            if is_zebra:
                cell.fill = zebra_fill
            fmt_str = _resolve_num_format(col_formats.get(col_name))
            if fmt_str:
                cell.number_format = fmt_str
            if _is_numeric_value(val):
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            col_widths[c_idx - 1] = max(col_widths[c_idx - 1], min(55, _display_width(val) + 3))
        ws.row_dimensions[excel_row].height = 19

    data_end_row = data_start_row + len(rows) - 1
    numeric_cols = _detect_numeric_columns(columns, rows, col_formats) if rows else {}
    has_summary_row = False

    if summary_formulas and rows and columns:
        total_row = data_end_row + 1
        has_summary_row = True
        for c_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=total_row, column=c_idx)
            cell.font = total_font
            cell.fill = total_fill
            cell.border = total_border
            zero_idx = c_idx - 1
            col_letter = get_column_letter(c_idx)
            if zero_idx in numeric_cols:
                fn = numeric_cols[zero_idx]
                cell.value = f"={fn}({col_letter}{data_start_row}:{col_letter}{data_end_row})"
                fmt_str = _resolve_num_format(col_formats.get(col_name))
                if fmt_str:
                    cell.number_format = fmt_str
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 1:
                cell.value = "Total / Summary"
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[total_row].height = 22

    # Auto-fit column widths
    for c_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = max(10, min(55, width))

    if freeze_panes and columns:
        ws.freeze_panes = f"A{header_row + 1}"

    if autofilter and columns:
        last_col = get_column_letter(len(columns))
        last_filter_row = max(header_row, data_end_row)
        ws.auto_filter.ref = f"A{header_row}:{last_col}{last_filter_row}"

    ws.views.sheetView[0].showGridLines = True

    return {
        "name": ws.title,
        "rows": len(rows),
        "columns": len(columns),
        "column_names": list(columns),
        "header_row": header_row,
        "data_start_row": data_start_row,
        "data_end_row": data_end_row,
        "numeric_cols": {columns[idx]: (get_column_letter(idx + 1), fn) for idx, fn in numeric_cols.items()},
        "has_summary_formulas": has_summary_row,
    }


def _normalize_sheet_rows(
    sheet_spec: Dict[str, Any],
) -> Tuple[List[str], List[List[Any]]]:
    raw_rows = sheet_spec.get("rows")
    explicit_cols = sheet_spec.get("columns")

    if raw_rows is None:
        raw_rows = []
    if not isinstance(raw_rows, list):
        raise ValueError(f"Sheet {sheet_spec.get('name')!r}: `rows` must be a list.")

    if raw_rows and isinstance(raw_rows[0], dict):
        if explicit_cols:
            columns = [str(c) for c in explicit_cols]
        else:
            columns = []
            for rec in raw_rows:
                if isinstance(rec, dict):
                    for k in rec.keys():
                        ks = str(k)
                        if ks not in columns:
                            columns.append(ks)
        matrix = [[rec.get(c) if isinstance(rec, dict) else None for c in columns] for rec in raw_rows]
        return columns, matrix

    if explicit_cols:
        columns = [str(c) for c in explicit_cols]
    elif raw_rows and isinstance(raw_rows[0], (list, tuple)):
        columns = [f"col_{i + 1}" for i in range(len(raw_rows[0]))]
    else:
        columns = ["value"]

    matrix = []
    for r in raw_rows:
        if isinstance(r, (list, tuple)):
            matrix.append(list(r))
        else:
            matrix.append([r])
    return columns, matrix


def write_excel_workbook(
    sheets: Sequence[Dict[str, Any]],
    output_path: Path,
    theme: str = "corporate_navy",
    freeze_panes: bool = True,
    autofilter: bool = True,
    summary_formulas: bool = True,
    include_summary_sheet: bool = False,
) -> Dict[str, Any]:
    """Create an executive-ready multi-sheet `.xlsx` workbook with optional live formulas."""
    if not sheets:
        raise ValueError("At least one sheet specification is required.")

    theme_key = (theme or "corporate_navy").strip().lower()
    if theme_key not in EXCEL_THEMES:
        raise ValueError(f"Unsupported Excel `theme` {theme!r}. Supported: {', '.join(EXCEL_THEMES)}.")
    palette = EXCEL_THEMES[theme_key]

    wb = openpyxl.Workbook()
    # Remove default sheet once we populate real sheets
    default_ws = wb.active
    used_names: set[str] = set()
    if include_summary_sheet:
        used_names.add("summary")

    sheet_meta: List[Dict[str, Any]] = []
    for idx, spec in enumerate(sheets):
        raw_name = str(spec.get("name") or f"Sheet{idx + 1}")
        safe_name = sanitize_sheet_name(raw_name, used_names, fallback=f"Sheet{idx + 1}")
        ws = wb.create_sheet(title=safe_name)
        columns, matrix = _normalize_sheet_rows(spec)
        sheet_summary_flag = spec.get("summary_formulas")
        if sheet_summary_flag is None:
            sheet_summary_flag = summary_formulas
        meta = _populate_styled_sheet(
            ws=ws,
            columns=columns,
            rows=matrix,
            palette=palette,
            title=spec.get("title"),
            subtitle=spec.get("subtitle"),
            column_formats=spec.get("column_formats"),
            freeze_panes=freeze_panes,
            autofilter=autofilter,
            summary_formulas=bool(sheet_summary_flag),
        )
        sheet_meta.append(meta)

    if include_summary_sheet:
        sum_ws = wb.create_sheet(title="Summary", index=0)
        summary_columns = ["Sheet", "Metric", "Column", "Formula Value"]
        summary_rows: List[List[Any]] = []
        for meta in sheet_meta:
            q_sheet = quote_excel_sheet(meta["name"])
            if meta["rows"] > 0:
                rng_a = f"{q_sheet}!A{meta['data_start_row']}:A{meta['data_end_row']}"
                summary_rows.append([meta["name"], "Row Count", meta["column_names"][0], f"=COUNTA({rng_a})"])
                for col_name, (col_letter, fn) in meta["numeric_cols"].items():
                    rng_c = f"{q_sheet}!{col_letter}{meta['data_start_row']}:{col_letter}{meta['data_end_row']}"
                    summary_rows.append([meta["name"], fn, col_name, f"={fn}({rng_c})"])
            else:
                summary_rows.append([meta["name"], "Row Count", "-", 0])
        _populate_styled_sheet(
            ws=sum_ws,
            columns=summary_columns,
            rows=summary_rows,
            palette=palette,
            title="Executive Summary",
            subtitle="Auto-generated cross-sheet Excel formulas",
            column_formats={"Formula Value": "float"},
            freeze_panes=freeze_panes,
            autofilter=autofilter,
            summary_formulas=False,
        )

    wb.remove(default_ws)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".das_xlsx_", suffix=".xlsx", dir=str(output_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(str(tmp_path))
        os.replace(tmp_path, output_path)
    except Exception as exc:
        tmp_path.unlink(missing_ok=True)
        raise DataAnalyticsError(f"Failed to write Excel workbook: {exc}") from exc

    sha256_hex, size_bytes = compute_file_sha256(output_path)
    out_sheets = [
        {
            "name": m["name"],
            "rows": m["rows"],
            "columns": m["columns"],
            "has_summary_formulas": m["has_summary_formulas"],
        }
        for m in sheet_meta
    ]
    if include_summary_sheet:
        out_sheets.insert(
            0,
            {"name": "Summary", "rows": len(summary_rows), "columns": 4, "has_summary_formulas": True},
        )
    return {
        "ok": True,
        "output_path": str(output_path),
        "theme": theme_key,
        "sheet_count": len(out_sheets),
        "sheets": out_sheets,
        "size_bytes": size_bytes,
        "sha256": sha256_hex,
    }


def write_reconciliation_workbook(
    output_path: Path,
    summary_metrics: List[Dict[str, Any]],
    mismatches: List[Dict[str, Any]],
    left_only: List[Dict[str, Any]],
    right_only: List[Dict[str, Any]],
    matched: List[Dict[str, Any]],
    theme: str = "corporate_navy",
    subtitle: str = "Automated two-table reconciliation report",
) -> Dict[str, Any]:
    """Write a 5-sheet reconciliation `.xlsx` report (`Summary`, `Mismatches`, `Left_Only`, `Right_Only`, `Matched`)."""
    theme_key = (theme or "corporate_navy").strip().lower()
    if theme_key not in EXCEL_THEMES:
        raise ValueError(f"Unsupported Excel `theme` {theme!r}. Supported: {', '.join(EXCEL_THEMES)}.")
    palette = EXCEL_THEMES[theme_key]

    wb = openpyxl.Workbook()
    default_ws = wb.active

    # Populate detail sheets first so we can verify exact ranges for live formulas on Summary
    detail_specs = [
        ("Mismatches", mismatches, "Rows Present in Both Sources With Differences Beyond Tolerance"),
        ("Left_Only", left_only, "Keys Present Only in Left Source"),
        ("Right_Only", right_only, "Keys Present Only in Right Source"),
        ("Matched", matched, "Keys Matching Across All Compared Columns"),
    ]
    detail_meta: Dict[str, Dict[str, Any]] = {}
    for tab_name, records, tab_sub in detail_specs:
        ws = wb.create_sheet(title=tab_name)
        if records:
            cols, mat = _normalize_sheet_rows({"name": tab_name, "rows": records})
        else:
            cols, mat = ["status"], []
        meta = _populate_styled_sheet(
            ws=ws,
            columns=cols,
            rows=mat,
            palette=palette,
            title=tab_name.replace("_", " "),
            subtitle=tab_sub,
            freeze_panes=True,
            autofilter=True,
            summary_formulas=bool(mat),
        )
        detail_meta[tab_name] = meta

    # Create Summary sheet at index 0 with live COUNTA formulas referencing detail tabs
    sum_ws = wb.create_sheet(title="Summary", index=0)
    sum_rows: List[List[Any]] = []
    formula_count_map = {
        "Mismatches Count (Live Formula)": "Mismatches",
        "Left-Only Count (Live Formula)": "Left_Only",
        "Right-Only Count (Live Formula)": "Right_Only",
        "Matched Count (Live Formula)": "Matched",
    }
    for label, tab_name in formula_count_map.items():
        m = detail_meta[tab_name]
        if m["rows"] > 0:
            q_tab = quote_excel_sheet(tab_name)
            formula = f"=COUNTA({q_tab}!A{m['data_start_row']}:A{m['data_end_row']})"
        else:
            formula = 0
        sum_rows.append([label, formula])

    for item in summary_metrics:
        sum_rows.append([item["metric"], item["value"]])

    _populate_styled_sheet(
        ws=sum_ws,
        columns=["Metric", "Value"],
        rows=sum_rows,
        palette=palette,
        title="Reconciliation Summary",
        subtitle=subtitle,
        freeze_panes=True,
        autofilter=False,
        summary_formulas=False,
    )

    wb.remove(default_ws)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".das_recon_", suffix=".xlsx", dir=str(output_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(str(tmp_path))
        os.replace(tmp_path, output_path)
    except Exception as exc:
        tmp_path.unlink(missing_ok=True)
        raise DataAnalyticsError(f"Failed to write reconciliation Excel report: {exc}") from exc

    sha256_hex, size_bytes = compute_file_sha256(output_path)
    return {
        "output_path": str(output_path),
        "size_bytes": size_bytes,
        "sha256": sha256_hex,
        "sheets": ["Summary", "Mismatches", "Left_Only", "Right_Only", "Matched"],
    }
