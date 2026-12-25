"""Headless publication-grade Matplotlib business chart renderer with auto-discovered CJK+Latin fonts."""

from __future__ import annotations

import math
import os
import platform
import struct
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import matplotlib

matplotlib.use("Agg")

import matplotlib.font_manager as fm  # noqa: E402
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402

from .config import DataAnalyticsError, compute_file_sha256  # noqa: E402

CHART_TYPES = (
    "line",
    "bar",
    "barh",
    "stacked_bar",
    "area",
    "scatter",
    "pie",
    "donut",
    "funnel",
    "heatmap",
    "dual_axis",
)

CHART_THEMES: Dict[str, Dict[str, Any]] = {
    "light": {
        "fig_bg": "#FFFFFF",
        "axes_bg": "#FFFFFF",
        "text": "#0F172A",
        "muted_text": "#475569",
        "grid": "#E2E8F0",
        "spine": "#CBD5E1",
        "palette": [
            "#2563EB",
            "#0D9488",
            "#F59E0B",
            "#EF4444",
            "#8B5CF6",
            "#EC4899",
            "#10B981",
            "#6366F1",
            "#F97316",
            "#06B6D4",
        ],
        "heatmap_cmap": "YlGnBu",
    },
    "dark": {
        "fig_bg": "#0F172A",
        "axes_bg": "#1E293B",
        "text": "#F8FAFC",
        "muted_text": "#94A3B8",
        "grid": "#334155",
        "spine": "#475569",
        "palette": [
            "#38BDF8",
            "#2DD4BF",
            "#FBBF24",
            "#FB7185",
            "#A78BFA",
            "#F472B6",
            "#34D399",
            "#818CF6",
            "#FB923C",
            "#22D3EE",
        ],
        "heatmap_cmap": "viridis",
    },
}

_CJK_FONT_PATHS = [
    # Linux
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "/usr/share/fonts/opentype/adobe-source-han-sans/SourceHanSansSC-Regular.otf",
    # macOS
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
    # Windows
    "C:/Windows/Fonts/msyh.ttc",
    "C:/Windows/Fonts/msyhbd.ttc",
    "C:/Windows/Fonts/simhei.ttf",
    "C:/Windows/Fonts/simsun.ttc",
]

_LATIN_FONT_PATHS = [
    "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "/System/Library/Fonts/Helvetica.ttc",
    "C:/Windows/Fonts/segoeui.ttf",
    "C:/Windows/Fonts/arial.ttf",
]

_CJK_FAMILY_PREFERENCES = [
    "Noto Sans CJK SC",
    "Noto Sans CJK JP",
    "Noto Sans CJK TC",
    "Noto Sans CJK HK",
    "PingFang SC",
    "PingFang HK",
    "Hiragino Sans GB",
    "STHeiti",
    "Microsoft YaHei",
    "SimHei",
    "WenQuanYi Micro Hei",
    "Source Han Sans SC",
]

_REGISTERED_FONT_PATHS: set[str] = set()
_FONT_CACHE: Optional[Dict[str, Any]] = None


def discover_fonts() -> Dict[str, Any]:
    """Discover and register available CJK and Latin system fonts for Matplotlib."""
    global _FONT_CACHE
    if _FONT_CACHE is not None:
        return dict(_FONT_CACHE)

    cjk_paths: List[str] = []
    cjk_families: List[str] = []
    latin_paths: List[str] = []
    latin_families: List[str] = []

    for candidate in _CJK_FONT_PATHS:
        if os.path.isfile(candidate):
            cjk_paths.append(candidate)
            if candidate not in _REGISTERED_FONT_PATHS:
                try:
                    fm.fontManager.addfont(candidate)
                    _REGISTERED_FONT_PATHS.add(candidate)
                except Exception:
                    pass
            try:
                fam = fm.FontProperties(fname=candidate).get_name()
                if fam and fam not in cjk_families:
                    cjk_families.append(fam)
            except Exception:
                pass

    for candidate in _LATIN_FONT_PATHS:
        if os.path.isfile(candidate):
            latin_paths.append(candidate)
            if candidate not in _REGISTERED_FONT_PATHS:
                try:
                    fm.fontManager.addfont(candidate)
                    _REGISTERED_FONT_PATHS.add(candidate)
                except Exception:
                    pass
            try:
                fam = fm.FontProperties(fname=candidate).get_name()
                if fam and fam not in latin_families:
                    latin_families.append(fam)
            except Exception:
                pass

    # Also inspect already-registered matplotlib font families
    installed_names = {f.name for f in fm.fontManager.ttflist}
    for pref in _CJK_FAMILY_PREFERENCES:
        if pref in installed_names and pref not in cjk_families:
            cjk_families.append(pref)

    for fallback in ("Noto Sans", "DejaVu Sans", "Arial", "Helvetica"):
        if fallback in installed_names and fallback not in latin_families:
            latin_families.append(fallback)

    # Build final ordered sans-serif fallback chain (CJK first so mixed CJK+EN renders seamlessly)
    chain: List[str] = []
    for fam in cjk_families + latin_families + ["DejaVu Sans"]:
        if fam and fam not in chain:
            chain.append(fam)

    info = {
        "platform": platform.system(),
        "cjk_ready": len(cjk_families) > 0,
        "primary_font": chain[0] if chain else "DejaVu Sans",
        "cjk_families": cjk_families,
        "latin_families": latin_families,
        "cjk_font_paths": cjk_paths,
        "latin_font_paths": latin_paths,
        "font_fallback_chain": chain,
    }
    _FONT_CACHE = info
    return dict(info)


def _to_float(val: Any) -> float:
    if val is None or isinstance(val, bool):
        return float("nan")
    try:
        return float(val)
    except (TypeError, ValueError):
        return float("nan")


def _format_num(val: float) -> str:
    if math.isnan(val) or math.isinf(val):
        return ""
    abs_v = abs(val)
    if abs_v >= 1_000_000_000:
        return f"{val / 1_000_000_000:.2f}B"
    if abs_v >= 1_000_000:
        return f"{val / 1_000_000:.2f}M"
    if abs_v >= 10_000:
        return f"{val:,.0f}"
    if abs_v == int(abs_v):
        return f"{int(val):,}"
    return f"{val:,.2f}"


def _read_png_dimensions(path: Path) -> Tuple[Optional[int], Optional[int]]:
    try:
        with path.open("rb") as fh:
            header = fh.read(24)
        if len(header) >= 24 and header[:8] == b"\x89PNG\r\n\x1a\n":
            w, h = struct.unpack(">II", header[16:24])
            return int(w), int(h)
    except Exception:
        pass
    return None, None


def _extract_series_matrix(
    data: List[Dict[str, Any]],
    x_col: str,
    y_cols: List[str],
    series_col: Optional[str] = None,
) -> Tuple[List[str], Dict[str, List[float]]]:
    """Return ordered x category labels and a mapping of series_name -> aligned float values."""
    if series_col:
        x_labels: List[str] = []
        series_names: List[str] = []
        lookup: Dict[Tuple[str, str], float] = {}
        y_key = y_cols[0]
        for row in data:
            xv = str(row.get(x_col, ""))
            sv = str(row.get(series_col, ""))
            yv = _to_float(row.get(y_key))
            if xv not in x_labels:
                x_labels.append(xv)
            if sv not in series_names:
                series_names.append(sv)
            if not math.isnan(yv):
                lookup[(xv, sv)] = lookup.get((xv, sv), 0.0) + yv
        series_map: Dict[str, List[float]] = {}
        for sv in series_names:
            series_map[sv] = [lookup.get((xv, sv), 0.0) for xv in x_labels]
        return x_labels, series_map

    x_labels = [str(row.get(x_col, "")) for row in data]
    series_map = {}
    for yc in y_cols:
        series_map[yc] = [_to_float(row.get(yc)) for row in data]
    return x_labels, series_map


def _should_rotate_x(labels: Sequence[str]) -> int:
    if not labels:
        return 0
    max_len = max(len(str(lbl)) for lbl in labels)
    if len(labels) >= 10 or (len(labels) >= 6 and max_len >= 8) or max_len >= 14:
        return 30
    return 0


def render_business_chart(
    data: List[Dict[str, Any]],
    chart_type: str,
    output_path: Path,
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
    dpi: int = 200,
    show_values: Optional[bool] = None,
    rotate_x: Optional[int] = None,
    primary_style: str = "bar",
) -> Dict[str, Any]:
    """Render a publication-grade PNG or SVG business chart from tabular row dicts."""
    ctype = (chart_type or "").strip().lower()
    if ctype not in CHART_TYPES:
        raise ValueError(f"Unsupported `chart_type` {chart_type!r}. Supported: {', '.join(CHART_TYPES)}.")
    if not data:
        raise DataAnalyticsError("Cannot render chart: input dataset has 0 rows.")

    theme_name = (theme or "light").strip().lower()
    if theme_name not in CHART_THEMES:
        raise ValueError(f"Unsupported `theme` {theme!r}. Supported: {', '.join(CHART_THEMES)}.")
    style = CHART_THEMES[theme_name]
    palette = style["palette"]

    fmt = (output_format or "png").strip().lower().lstrip(".")
    if fmt not in ("png", "svg"):
        raise ValueError("`output_format` must be 'png' or 'svg'.")

    # Normalize column selections
    all_cols = list(data[0].keys())
    if not all_cols:
        raise DataAnalyticsError("Input rows contain no columns.")

    x_col = x or all_cols[0]
    if isinstance(y, str):
        y_cols = [y]
    elif isinstance(y, list) and y:
        y_cols = [str(c) for c in y]
    else:
        # Auto-pick numeric-looking columns excluding x and series
        y_cols = [c for c in all_cols if c not in (x_col, series)]
        if not y_cols:
            y_cols = [all_cols[-1]]

    if isinstance(y2, str):
        y2_cols = [y2]
    elif isinstance(y2, list) and y2:
        y2_cols = [str(c) for c in y2]
    else:
        y2_cols = []

    if show_values is None:
        show_values = ctype in ("bar", "barh", "funnel", "pie", "donut", "heatmap")

    font_info = discover_fonts()
    font_chain = font_info["font_fallback_chain"]

    rc_overrides = {
        "font.family": "sans-serif",
        "font.sans-serif": font_chain,
        "axes.unicode_minus": False,
        "figure.facecolor": style["fig_bg"],
        "axes.facecolor": style["axes_bg"],
        "axes.edgecolor": style["spine"],
        "axes.labelcolor": style["text"],
        "text.color": style["text"],
        "xtick.color": style["muted_text"],
        "ytick.color": style["muted_text"],
        "grid.color": style["grid"],
        "savefig.facecolor": style["fig_bg"],
        "savefig.edgecolor": style["fig_bg"],
    }

    output_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path: Optional[Path] = None

    with plt.rc_context(rc_overrides):
        fig, ax = plt.subplots(figsize=(float(width), float(height)), dpi=int(dpi))
        fig.patch.set_facecolor(style["fig_bg"])
        ax.set_facecolor(style["axes_bg"])

        has_top_legend = False

        def _place_top_legend(
            handles: Optional[List[Any]] = None,
            labels: Optional[List[str]] = None,
            n_items: int = 2,
        ) -> None:
            nonlocal has_top_legend
            has_top_legend = True
            ncol = min(max(1, n_items), 5)
            kwargs: Dict[str, Any] = {
                "frameon": False,
                "loc": "lower center",
                "bbox_to_anchor": (0.5, 1.02),
                "ncol": ncol,
                "fontsize": 9.5,
                "columnspacing": 1.2,
                "handletextpad": 0.5,
            }
            if handles is not None and labels is not None:
                ax.legend(handles, labels, **kwargs)
            else:
                ax.legend(**kwargs)

        def _style_cartesian(axis: Any, grid_axis: str = "y", keep_right_spine: bool = False) -> None:
            axis.spines["top"].set_visible(False)
            if not keep_right_spine:
                axis.spines["right"].set_visible(False)
            axis.spines["left"].set_color(style["spine"])
            axis.spines["bottom"].set_color(style["spine"])
            axis.grid(True, axis=grid_axis, linestyle="--", linewidth=0.8, alpha=0.65, zorder=0)
            axis.set_axisbelow(True)
            axis.tick_params(labelsize=10)

        try:
            if ctype == "line":
                x_labels, series_map = _extract_series_matrix(data, x_col, y_cols, series)
                xs = np.arange(len(x_labels))
                for idx, (sname, vals) in enumerate(series_map.items()):
                    color = palette[idx % len(palette)]
                    ax.plot(
                        xs,
                        vals,
                        marker="o",
                        linewidth=2.4,
                        markersize=6,
                        color=color,
                        label=sname,
                        zorder=3,
                    )
                    if show_values:
                        for xi, yv in zip(xs, vals):
                            if not math.isnan(yv):
                                ax.annotate(
                                    _format_num(yv),
                                    (xi, yv),
                                    textcoords="offset points",
                                    xytext=(0, 7),
                                    ha="center",
                                    fontsize=8.5,
                                    color=style["text"],
                                )
                ax.set_xticks(xs)
                rot = rotate_x if rotate_x is not None else _should_rotate_x(x_labels)
                ax.set_xticklabels(x_labels, rotation=rot, ha="right" if rot else "center")
                _style_cartesian(ax, "y")
                if len(series_map) > 1:
                    _place_top_legend(n_items=len(series_map))

            elif ctype == "area":
                x_labels, series_map = _extract_series_matrix(data, x_col, y_cols, series)
                xs = np.arange(len(x_labels))
                for idx, (sname, vals) in enumerate(series_map.items()):
                    color = palette[idx % len(palette)]
                    clean_vals = [0.0 if math.isnan(v) else v for v in vals]
                    ax.plot(xs, clean_vals, linewidth=2.2, color=color, label=sname, zorder=3)
                    ax.fill_between(xs, clean_vals, alpha=0.22, color=color, zorder=2)
                    if show_values:
                        for xi, yv in zip(xs, clean_vals):
                            ax.annotate(
                                _format_num(yv),
                                (xi, yv),
                                textcoords="offset points",
                                xytext=(0, 6),
                                ha="center",
                                fontsize=8.5,
                                color=style["text"],
                            )
                ax.set_xticks(xs)
                rot = rotate_x if rotate_x is not None else _should_rotate_x(x_labels)
                ax.set_xticklabels(x_labels, rotation=rot, ha="right" if rot else "center")
                _style_cartesian(ax, "y")
                if len(series_map) > 1:
                    _place_top_legend(n_items=len(series_map))

            elif ctype == "bar":
                x_labels, series_map = _extract_series_matrix(data, x_col, y_cols, series)
                xs = np.arange(len(x_labels))
                n_series = max(1, len(series_map))
                total_w = 0.72
                bar_w = total_w / n_series
                for idx, (sname, vals) in enumerate(series_map.items()):
                    color = palette[idx % len(palette)]
                    clean_vals = [0.0 if math.isnan(v) else v for v in vals]
                    offset = (idx - (n_series - 1) / 2.0) * bar_w
                    bars = ax.bar(
                        xs + offset,
                        clean_vals,
                        width=bar_w * 0.92,
                        color=color,
                        label=sname,
                        zorder=3,
                    )
                    if show_values:
                        for bar, yv in zip(bars, clean_vals):
                            ax.annotate(
                                _format_num(yv),
                                (bar.get_x() + bar.get_width() / 2.0, bar.get_height()),
                                textcoords="offset points",
                                xytext=(0, 4),
                                ha="center",
                                va="bottom",
                                fontsize=8.5,
                                color=style["text"],
                            )
                ax.set_xticks(xs)
                rot = rotate_x if rotate_x is not None else _should_rotate_x(x_labels)
                ax.set_xticklabels(x_labels, rotation=rot, ha="right" if rot else "center")
                _style_cartesian(ax, "y")
                ax.margins(y=0.14)
                if n_series > 1:
                    _place_top_legend(n_items=n_series)

            elif ctype == "barh":
                x_labels, series_map = _extract_series_matrix(data, x_col, y_cols, series)
                ys = np.arange(len(x_labels))
                n_series = max(1, len(series_map))
                total_h = 0.72
                bar_h = total_h / n_series
                for idx, (sname, vals) in enumerate(series_map.items()):
                    color = palette[idx % len(palette)]
                    clean_vals = [0.0 if math.isnan(v) else v for v in vals]
                    offset = (idx - (n_series - 1) / 2.0) * bar_h
                    bars = ax.barh(
                        ys + offset,
                        clean_vals,
                        height=bar_h * 0.92,
                        color=color,
                        label=sname,
                        zorder=3,
                    )
                    if show_values:
                        for bar, yv in zip(bars, clean_vals):
                            ax.annotate(
                                _format_num(yv),
                                (bar.get_width(), bar.get_y() + bar.get_height() / 2.0),
                                textcoords="offset points",
                                xytext=(5, 0),
                                ha="left",
                                va="center",
                                fontsize=8.5,
                                color=style["text"],
                            )
                ax.set_yticks(ys)
                ax.set_yticklabels(x_labels)
                ax.invert_yaxis()
                _style_cartesian(ax, "x")
                ax.margins(x=0.16)
                if n_series > 1:
                    _place_top_legend(n_items=n_series)

            elif ctype == "stacked_bar":
                x_labels, series_map = _extract_series_matrix(data, x_col, y_cols, series)
                xs = np.arange(len(x_labels))
                bottoms = np.zeros(len(x_labels), dtype=float)
                for idx, (sname, vals) in enumerate(series_map.items()):
                    color = palette[idx % len(palette)]
                    arr = np.array([0.0 if math.isnan(v) else v for v in vals], dtype=float)
                    ax.bar(xs, arr, width=0.62, bottom=bottoms, color=color, label=sname, zorder=3)
                    bottoms = bottoms + arr
                if show_values:
                    for xi, tot in zip(xs, bottoms):
                        ax.annotate(
                            _format_num(float(tot)),
                            (xi, tot),
                            textcoords="offset points",
                            xytext=(0, 4),
                            ha="center",
                            va="bottom",
                            fontsize=8.5,
                            fontweight="bold",
                            color=style["text"],
                        )
                ax.set_xticks(xs)
                rot = rotate_x if rotate_x is not None else _should_rotate_x(x_labels)
                ax.set_xticklabels(x_labels, rotation=rot, ha="right" if rot else "center")
                _style_cartesian(ax, "y")
                ax.margins(y=0.14)
                if len(series_map) > 1:
                    _place_top_legend(n_items=len(series_map))

            elif ctype == "scatter":
                y_key = y_cols[0]
                if series:
                    groups: Dict[str, Tuple[List[float], List[float]]] = {}
                    for row in data:
                        g = str(row.get(series, ""))
                        xv = _to_float(row.get(x_col))
                        yv = _to_float(row.get(y_key))
                        if math.isnan(xv) or math.isnan(yv):
                            continue
                        groups.setdefault(g, ([], []))
                        groups[g][0].append(xv)
                        groups[g][1].append(yv)
                    for idx, (gname, (gx, gy)) in enumerate(groups.items()):
                        ax.scatter(
                            gx,
                            gy,
                            s=58,
                            alpha=0.85,
                            color=palette[idx % len(palette)],
                            edgecolors=style["fig_bg"],
                            linewidth=0.7,
                            label=gname,
                            zorder=3,
                        )
                    if len(groups) > 1:
                        _place_top_legend(n_items=len(groups))
                else:
                    gx = [_to_float(r.get(x_col)) for r in data]
                    gy = [_to_float(r.get(y_key)) for r in data]
                    ax.scatter(
                        gx,
                        gy,
                        s=58,
                        alpha=0.85,
                        color=palette[0],
                        edgecolors=style["fig_bg"],
                        linewidth=0.7,
                        zorder=3,
                    )
                _style_cartesian(ax, "both")

            elif ctype in ("pie", "donut"):
                y_key = y_cols[0]
                labels = [str(r.get(x_col, "")) for r in data]
                vals = [max(0.0, _to_float(r.get(y_key))) for r in data]
                vals = [0.0 if math.isnan(v) else v for v in vals]
                total = sum(vals)
                if total <= 0:
                    raise DataAnalyticsError("Pie/Donut chart requires positive numeric values.")
                colors = [palette[i % len(palette)] for i in range(len(labels))]
                wedge_props = (
                    {"width": 0.42, "edgecolor": style["fig_bg"], "linewidth": 2.0}
                    if ctype == "donut"
                    else {"edgecolor": style["fig_bg"], "linewidth": 1.6}
                )
                wedges, texts, autotexts = ax.pie(
                    vals,
                    labels=None,
                    colors=colors,
                    autopct=(lambda pct: f"{pct:.1f}%" if pct >= 3.5 else "") if show_values else None,
                    startangle=90,
                    counterclock=False,
                    pctdistance=0.78 if ctype == "donut" else 0.65,
                    wedgeprops=wedge_props,
                )
                if autotexts:
                    for at in autotexts:
                        at.set_color("#FFFFFF" if theme_name == "light" else "#0F172A")
                        at.set_fontsize(9)
                        at.set_fontweight("bold")
                if ctype == "donut":
                    ax.text(
                        0,
                        0.06,
                        _format_num(total),
                        ha="center",
                        va="center",
                        fontsize=16,
                        fontweight="bold",
                        color=style["text"],
                    )
                    ax.text(
                        0,
                        -0.14,
                        y_label or y_key,
                        ha="center",
                        va="center",
                        fontsize=9.5,
                        color=style["muted_text"],
                    )
                legend_labels = [
                    f"{lbl}  ({_format_num(v)}, {v / total * 100:.1f}%)" for lbl, v in zip(labels, vals)
                ]
                ax.legend(
                    wedges,
                    legend_labels,
                    loc="center left",
                    bbox_to_anchor=(1.02, 0.5),
                    frameon=False,
                    fontsize=9.5,
                )
                ax.set_aspect("equal")

            elif ctype == "funnel":
                y_key = y_cols[0]
                stages = [str(r.get(x_col, "")) for r in data]
                vals = [max(0.0, _to_float(r.get(y_key))) for r in data]
                vals = [0.0 if math.isnan(v) else v for v in vals]
                max_val = max(vals) if vals else 0.0
                if max_val <= 0:
                    raise DataAnalyticsError("Funnel chart requires positive numeric values.")
                ys = np.arange(len(stages))
                for idx, (stage, val) in enumerate(zip(stages, vals)):
                    left = (max_val - val) / 2.0
                    color = palette[idx % len(palette)]
                    ax.barh(
                        idx,
                        val,
                        left=left,
                        height=0.66,
                        color=color,
                        edgecolor=style["fig_bg"],
                        linewidth=1.5,
                        zorder=3,
                    )
                    overall_pct = (val / vals[0] * 100.0) if vals[0] > 0 else 0.0
                    step_info = ""
                    if idx > 0 and vals[idx - 1] > 0:
                        step_info = f" | step {val / vals[idx - 1] * 100.0:.1f}%"
                    label_txt = f"{_format_num(val)} ({overall_pct:.1f}%{step_info})"
                    if show_values:
                        text_x = max_val / 2.0
                        inside = (val / max_val) >= 0.36
                        ax.text(
                            text_x if inside else left + val + max_val * 0.02,
                            idx,
                            label_txt,
                            ha="center" if inside else "left",
                            va="center",
                            fontsize=9.5,
                            fontweight="bold" if inside else "normal",
                            color="#FFFFFF" if inside else style["text"],
                            zorder=4,
                        )
                ax.set_yticks(ys)
                ax.set_yticklabels(stages, fontsize=10.5, fontweight="bold")
                ax.invert_yaxis()
                ax.set_xlim(0, max_val * 1.18)
                ax.set_xticks([])
                for sp in ("top", "right", "bottom", "left"):
                    ax.spines[sp].set_visible(False)

            elif ctype == "heatmap":
                if value or (len(y_cols) == 1 and series):
                    # Long-form pivot: rows=y/series, cols=x, cell=value
                    row_key = series or y_cols[0]
                    val_key = value or y_cols[0]
                    col_labels: List[str] = []
                    row_labels: List[str] = []
                    grid_map: Dict[Tuple[str, str], float] = {}
                    for r in data:
                        cv = str(r.get(x_col, ""))
                        rv = str(r.get(row_key, ""))
                        vv = _to_float(r.get(val_key))
                        if cv not in col_labels:
                            col_labels.append(cv)
                        if rv not in row_labels:
                            row_labels.append(rv)
                        grid_map[(rv, cv)] = vv
                    matrix = np.array(
                        [[grid_map.get((rv, cv), float("nan")) for cv in col_labels] for rv in row_labels],
                        dtype=float,
                    )
                else:
                    # Wide-form matrix: rows=x_col, cols=y_cols
                    row_labels = [str(r.get(x_col, "")) for r in data]
                    col_labels = list(y_cols)
                    matrix = np.array(
                        [[_to_float(r.get(c)) for c in col_labels] for r in data],
                        dtype=float,
                    )

                im = ax.imshow(matrix, aspect="auto", cmap=style["heatmap_cmap"])
                cbar = fig.colorbar(im, ax=ax, pad=0.02, fraction=0.04)
                cbar.ax.tick_params(labelsize=9, colors=style["muted_text"])
                ax.set_xticks(np.arange(len(col_labels)))
                ax.set_yticks(np.arange(len(row_labels)))
                rot = rotate_x if rotate_x is not None else _should_rotate_x(col_labels)
                ax.set_xticklabels(col_labels, rotation=rot, ha="right" if rot else "center")
                ax.set_yticklabels(row_labels)

                finite_vals = matrix[np.isfinite(matrix)]
                vmax = float(np.max(finite_vals)) if finite_vals.size else 1.0
                vmin = float(np.min(finite_vals)) if finite_vals.size else 0.0
                mid = (vmax + vmin) / 2.0
                if show_values:
                    for i in range(matrix.shape[0]):
                        for j in range(matrix.shape[1]):
                            v = float(matrix[i, j])
                            if not math.isnan(v):
                                txt_color = "#FFFFFF" if v > mid else "#0F172A"
                                if theme_name == "dark":
                                    txt_color = "#0F172A" if v > mid else "#F8FAFC"
                                ax.text(
                                    j,
                                    i,
                                    _format_num(v),
                                    ha="center",
                                    va="center",
                                    fontsize=9,
                                    fontweight="bold",
                                    color=txt_color,
                                )

            elif ctype == "dual_axis":
                if not y2_cols:
                    if len(y_cols) >= 2:
                        y2_cols = [y_cols[-1]]
                        y_cols = y_cols[:-1]
                    else:
                        raise ValueError(
                            "`dual_axis` chart requires `y2` (secondary y-axis column) or at least 2 `y` columns."
                        )
                x_labels = [str(r.get(x_col, "")) for r in data]
                xs = np.arange(len(x_labels))
                handles: List[Any] = []
                labels_leg: List[str] = []

                p_style = (primary_style or "bar").strip().lower()
                n_pri = len(y_cols)
                bar_w = 0.65 / max(1, n_pri)
                for idx, yc in enumerate(y_cols):
                    vals = [_to_float(r.get(yc)) for r in data]
                    clean = [0.0 if math.isnan(v) else v for v in vals]
                    color = palette[idx % len(palette)]
                    if p_style == "line":
                        (ln,) = ax.plot(xs, vals, marker="o", linewidth=2.4, color=color, label=yc, zorder=3)
                        handles.append(ln)
                    else:
                        offset = (idx - (n_pri - 1) / 2.0) * bar_w
                        bars = ax.bar(xs + offset, clean, width=bar_w * 0.9, color=color, alpha=0.88, label=yc, zorder=3)
                        handles.append(bars)
                        if show_values:
                            for bar, yv in zip(bars, clean):
                                ax.annotate(
                                    _format_num(yv),
                                    (bar.get_x() + bar.get_width() / 2.0, bar.get_height()),
                                    textcoords="offset points",
                                    xytext=(0, 3),
                                    ha="center",
                                    va="bottom",
                                    fontsize=8,
                                    color=style["text"],
                                )
                    labels_leg.append(yc)

                ax2 = ax.twinx()
                ax2.spines["top"].set_visible(False)
                ax2.spines["right"].set_color(style["spine"])
                ax2.tick_params(labelsize=10, colors=style["muted_text"])

                for idx, yc2 in enumerate(y2_cols):
                    vals2 = [_to_float(r.get(yc2)) for r in data]
                    color2 = palette[(len(y_cols) + idx) % len(palette)]
                    (ln2,) = ax2.plot(
                        xs,
                        vals2,
                        marker="s",
                        linewidth=2.6,
                        markersize=6,
                        color=color2,
                        label=yc2,
                        zorder=5,
                    )
                    handles.append(ln2)
                    labels_leg.append(yc2)
                    if show_values:
                        for xi, yv in zip(xs, vals2):
                            if not math.isnan(yv):
                                ax2.annotate(
                                    _format_num(yv),
                                    (xi, yv),
                                    textcoords="offset points",
                                    xytext=(0, 7),
                                    ha="center",
                                    fontsize=8.5,
                                    fontweight="bold",
                                    color=color2,
                                )

                ax.set_xticks(xs)
                rot = rotate_x if rotate_x is not None else _should_rotate_x(x_labels)
                ax.set_xticklabels(x_labels, rotation=rot, ha="right" if rot else "center")
                _style_cartesian(ax, "y", keep_right_spine=True)
                ax.margins(y=0.14)
                ax2.margins(y=0.18)
                ax2.set_ylabel(y2_label or ", ".join(y2_cols), fontsize=10.5, color=style["text"])
                _place_top_legend(handles=handles, labels=labels_leg, n_items=len(labels_leg))

            # Axis labels (skip for pie/donut/funnel)
            if ctype not in ("pie", "donut", "funnel"):
                if ctype == "barh":
                    ax.set_xlabel(y_label or ", ".join(y_cols), fontsize=10.5, labelpad=8)
                    if x_label:
                        ax.set_ylabel(x_label, fontsize=10.5, labelpad=8)
                else:
                    if x_label or ctype in ("scatter", "heatmap"):
                        ax.set_xlabel(x_label or x_col, fontsize=10.5, labelpad=8)
                    if y_label or ctype in ("line", "bar", "stacked_bar", "area", "scatter", "dual_axis"):
                        ax.set_ylabel(y_label or ", ".join(y_cols), fontsize=10.5, labelpad=8)

            # Title & subtitle (extra headroom when a top horizontal legend is placed above axes)
            title_pad = 30 if has_top_legend else 12
            if title and subtitle:
                fig.suptitle(title, fontsize=14, fontweight="bold", color=style["text"], y=0.99 if has_top_legend else 0.98)
                ax.set_title(subtitle, fontsize=10.5, color=style["muted_text"], pad=title_pad)
            elif title:
                ax.set_title(title, fontsize=14, fontweight="bold", color=style["text"], pad=32 if has_top_legend else 14)
            elif subtitle:
                ax.set_title(subtitle, fontsize=10.5, color=style["muted_text"], pad=title_pad)

            top_rect = 0.92 if (title and subtitle and has_top_legend) else (0.94 if (title and subtitle) else 0.96 if has_top_legend else 1.0)
            fig.tight_layout(rect=[0, 0, 1, top_rect])

            fd, tmp_name = tempfile.mkstemp(prefix=".das_chart_", suffix=f".{fmt}", dir=str(output_path.parent))
            os.close(fd)
            tmp_path = Path(tmp_name)
            fig.savefig(
                str(tmp_path),
                format=fmt,
                dpi=int(dpi),
                facecolor=style["fig_bg"],
                bbox_inches="tight",
                pad_inches=0.25,
            )
            os.replace(tmp_path, output_path)
            tmp_path = None
        finally:
            plt.close(fig)
            if tmp_path is not None:
                tmp_path.unlink(missing_ok=True)

    sha256_hex, size_bytes = compute_file_sha256(output_path)
    px_w, px_h = _read_png_dimensions(output_path) if fmt == "png" else (None, None)

    result: Dict[str, Any] = {
        "ok": True,
        "output_path": str(output_path),
        "output_format": fmt,
        "chart_type": ctype,
        "theme": theme_name,
        "width_inches": float(width),
        "height_inches": float(height),
        "dpi": int(dpi),
        "rows_plotted": len(data),
        "size_bytes": size_bytes,
        "sha256": sha256_hex,
        "font_used": font_info["primary_font"],
        "cjk_ready": font_info["cjk_ready"],
    }
    if px_w is not None and px_h is not None:
        result["pixel_width"] = px_w
        result["pixel_height"] = px_h
    return result
