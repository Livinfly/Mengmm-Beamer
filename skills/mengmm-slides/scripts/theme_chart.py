#!/usr/bin/env python3
"""Generate publication- and presentation-ready charts synced with Mengmm 7x3 theme colors.

Usage:
  uv run --with matplotlib --with pillow python3 skills/mengmm-slides/scripts/theme_chart.py \
    --spec chart.json --theme red --depth standard --out-prefix charts/perf
"""

from __future__ import annotations

import argparse
import json
import pathlib
import re
import sys
from typing import Sequence

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib import font_manager  # noqa: E402

THEMES: dict[str, dict[str, str]] = {
    "blue": {"light": "#2B4C8C", "standard": "#191970", "deep": "#0F144A"},
    "red": {"light": "#B3261E", "standard": "#8C1515", "deep": "#5E0D0D"},
    "purple": {"light": "#82318E", "standard": "#660874", "deep": "#43054D"},
    "black": {"light": "#454545", "standard": "#262626", "deep": "#141414"},
    "brown": {"light": "#7C4D2B", "standard": "#5C3317", "deep": "#3D210E"},
    "green": {"light": "#2E6F5E", "standard": "#1B4D3E", "deep": "#103227"},
    "teal": {"light": "#1D6F82", "standard": "#0F4C5C", "deep": "#09313C"},
}

NEUTRAL_GRAYS = ["#94A3B8", "#CBD5E1", "#64748B", "#475569", "#B0BEC5"]
_HEX_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")


def resolve_primary_hex(theme: str = "blue", depth: str = "standard", custom_color: str | None = None) -> str:
    if custom_color:
        m = _HEX_RE.match(custom_color.strip())
        if not m:
            raise ValueError(f"无效自定义色：{custom_color!r}")
        return f"#{m.group(1).upper()}"
    if theme not in THEMES:
        raise ValueError(f"未知主题色：{theme!r}")
    if depth not in THEMES[theme]:
        raise ValueError(f"未知深度：{depth!r}")
    return THEMES[theme][depth]


def _mix_hex(hex_color: str, target_rgb: tuple[int, int, int], weight: float) -> str:
    hx = hex_color.lstrip("#")
    r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
    tr, tg, tb = target_rgb
    nr = round(r * weight + tr * (1 - weight))
    ng = round(g * weight + tg * (1 - weight))
    nb = round(b * weight + tb * (1 - weight))
    return f"#{nr:02X}{ng:02X}{nb:02X}"


def _configure_fonts() -> None:
    preferred = [
        "PingFang SC",
        "Hiragino Sans GB",
        "Noto Sans CJK SC",
        "Source Han Sans SC",
        "Microsoft YaHei",
        "SimHei",
        "Arial Unicode MS",
        "DejaVu Sans",
    ]
    available = {f.name for f in font_manager.fontManager.ttflist}
    chosen = [f for f in preferred if f in available]
    if not chosen:
        chosen = ["DejaVu Sans"]
    plt.rcParams["font.sans-serif"] = chosen
    plt.rcParams["axes.unicode_minus"] = False


def render_chart(
    spec: dict,
    *,
    theme: str = "blue",
    depth: str = "standard",
    custom_color: str | None = None,
    out_prefix: pathlib.Path,
    dpi: int = 300,
) -> tuple[pathlib.Path, pathlib.Path]:
    _configure_fonts()
    primary = resolve_primary_hex(theme=theme, depth=depth, custom_color=custom_color)
    secondary = _mix_hex(primary, (255, 255, 255), 0.55)
    dark = _mix_hex(primary, (0, 0, 0), 0.65)

    chart_type = spec.get("type", "bar")
    figsize = tuple(spec.get("figsize", [7.2, 4.2]))
    title = spec.get("title", "")
    xlabel = spec.get("xlabel", "")
    ylabel = spec.get("ylabel", "")
    show_values = bool(spec.get("show_values", True))
    value_fmt = spec.get("value_format", "{:.1f}")

    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("white")

    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color("#CBD5E1")
    ax.spines["bottom"].set_color("#CBD5E1")
    ax.tick_params(colors="#334155", labelsize=10.5)

    if chart_type in ("bar", "horizontal_bar"):
        labels = spec["labels"]
        values = spec["values"]
        highlight_idx = spec.get("highlight_index", len(values) - 1)
        if isinstance(highlight_idx, int):
            highlight_set = {highlight_idx if highlight_idx >= 0 else len(values) + highlight_idx}
        else:
            highlight_set = set(highlight_idx or [])
        colors = [primary if i in highlight_set else NEUTRAL_GRAYS[0] for i in range(len(values))]

        if chart_type == "bar":
            bars = ax.bar(labels, values, color=colors, width=0.56, zorder=3)
            ax.grid(axis="y", linestyle="--", alpha=0.35, color="#CBD5E1", zorder=0)
            if show_values:
                for idx, bar in enumerate(bars):
                    h = bar.get_height()
                    ax.text(
                        bar.get_x() + bar.get_width() / 2.0,
                        h,
                        value_fmt.format(h),
                        ha="center",
                        va="bottom",
                        fontsize=10,
                        fontweight="bold" if idx in highlight_set else "normal",
                        color=dark if idx in highlight_set else "#475569",
                    )
        else:
            y_pos = list(range(len(labels)))
            bars = ax.barh(y_pos, values, color=colors, height=0.56, zorder=3)
            ax.set_yticks(y_pos)
            ax.set_yticklabels(labels)
            ax.invert_yaxis()
            ax.grid(axis="x", linestyle="--", alpha=0.35, color="#CBD5E1", zorder=0)
            if show_values:
                for idx, bar in enumerate(bars):
                    w = bar.get_width()
                    ax.text(
                        w,
                        bar.get_y() + bar.get_height() / 2.0,
                        "  " + value_fmt.format(w),
                        ha="left",
                        va="center",
                        fontsize=10,
                        fontweight="bold" if idx in highlight_set else "normal",
                        color=dark if idx in highlight_set else "#475569",
                    )

    elif chart_type == "grouped_bar":
        categories = spec["categories"]
        series_list = spec["series"]
        n_series = len(series_list)
        width = min(0.75 / max(1, n_series), 0.32)
        base_x = list(range(len(categories)))
        gray_cursor = 0

        for s_idx, s in enumerate(series_list):
            offset = (s_idx - (n_series - 1) / 2.0) * width
            xs = [x + offset for x in base_x]
            is_hi = bool(s.get("highlight", s_idx == n_series - 1))
            color = primary if is_hi else NEUTRAL_GRAYS[gray_cursor % len(NEUTRAL_GRAYS)]
            if not is_hi:
                gray_cursor += 1
            bars = ax.bar(xs, s["values"], width=width * 0.92, label=s["name"], color=color, zorder=3)
            if show_values:
                for bar in bars:
                    h = bar.get_height()
                    ax.text(
                        bar.get_x() + bar.get_width() / 2.0,
                        h,
                        value_fmt.format(h),
                        ha="center",
                        va="bottom",
                        fontsize=9,
                        fontweight="bold" if is_hi else "normal",
                        color=dark if is_hi else "#475569",
                    )

        ax.set_xticks(base_x)
        ax.set_xticklabels(categories)
        max_val = max((v for s in series_list for v in s["values"]), default=1.0)
        if max_val > 0:
            ax.set_ylim(0, max_val * 1.18)
        ax.grid(axis="y", linestyle="--", alpha=0.35, color="#CBD5E1", zorder=0)
        ax.legend(frameon=False, loc="lower left", bbox_to_anchor=(0.0, 1.01), ncol=min(4, n_series), fontsize=9.5)

    elif chart_type == "line":
        x_vals = spec["x"]
        series_list = spec["series"]
        gray_cursor = 0
        for s_idx, s in enumerate(series_list):
            is_hi = bool(s.get("highlight", s_idx == len(series_list) - 1))
            if is_hi:
                color = primary
                lw = 2.6
                marker = "o"
                ls = "-"
                z = 4
            else:
                color = secondary if (s_idx == len(series_list) - 2 and len(series_list) > 2) else NEUTRAL_GRAYS[gray_cursor % len(NEUTRAL_GRAYS)]
                gray_cursor += 1
                lw = 1.7
                marker = "s"
                ls = "--"
                z = 3
            ax.plot(x_vals, s["values"], label=s["name"], color=color, linewidth=lw, linestyle=ls, marker=marker, markersize=5.5, zorder=z)

        ax.grid(True, linestyle="--", alpha=0.35, color="#CBD5E1", zorder=0)
        ax.legend(frameon=False, loc="best", fontsize=9.5)
    else:
        raise ValueError(f"不支持的图表类型：{chart_type!r}（支持 bar / horizontal_bar / grouped_bar / line）")

    if title:
        title_pad = 28 if chart_type == "grouped_bar" else 12
        ax.set_title(title, fontsize=13, fontweight="bold", color=dark, pad=title_pad, loc="left")
    if xlabel:
        ax.set_xlabel(xlabel, fontsize=10.5, color="#334155")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=10.5, color="#334155")

    fig.tight_layout()
    out_prefix.parent.mkdir(parents=True, exist_ok=True)
    png_path = out_prefix.with_suffix(".png")
    pdf_path = out_prefix.with_suffix(".pdf")
    fig.savefig(png_path, dpi=dpi, bbox_inches="tight", facecolor="white")
    fig.savefig(pdf_path, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return png_path, pdf_path


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="生成与 Mengmm 主题色自动同步的矢量 PDF + 高清 PNG 图表。")
    parser.add_argument("--spec", required=True, help="图表数据 JSON 文件路径")
    parser.add_argument("--theme", default="blue", choices=list(THEMES.keys()), help="Mengmm 主题色系")
    parser.add_argument("--depth", default="standard", choices=["light", "standard", "deep"], help="深度档位")
    parser.add_argument("--custom-color", default=None, help="自定义 6 位十六进制主色（覆盖 theme+depth）")
    parser.add_argument("--out-prefix", required=True, help="输出文件前缀（自动生成 .png 和 .pdf）")
    parser.add_argument("--dpi", type=int, default=300, help="PNG 输出 DPI（默认 300）")
    args = parser.parse_args(argv)

    spec_path = pathlib.Path(args.spec)
    if not spec_path.is_file():
        print(f"错误：找不到图表配置文件 {spec_path}", file=sys.stderr)
        return 1

    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"))
        png_path, pdf_path = render_chart(
            spec,
            theme=args.theme,
            depth=args.depth,
            custom_color=args.custom_color,
            out_prefix=pathlib.Path(args.out_prefix),
            dpi=args.dpi,
        )
        print(f"已生成配色同步图表：{png_path} 与 {pdf_path}")
        return 0
    except (ValueError, KeyError, json.JSONDecodeError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
