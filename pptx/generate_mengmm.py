#!/usr/bin/env python3
"""CLI generator for Mengmm PowerPoint (.pptx) templates."""

from __future__ import annotations

import argparse
import json
import pathlib
import sys
from typing import Sequence

from layouts import (
    VALID_ASPECT_RATIOS,
    VALID_CONTENT_LOGO_POS,
    VALID_COVER_LOGO_POS,
    VALID_MODES,
    DeckConfig,
    build_presentation,
)
from themes import VALID_DEPTHS, VALID_THEMES


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="生成与 Mengmm-Beamer 风格一致的 PowerPoint (.pptx) 模板（支持多主题色、画幅切换与可选 Logo）。"
    )
    parser.add_argument("--config", type=str, default=None, help="JSON 配置文件路径（CLI 参数可覆盖配置项）")
    parser.add_argument("--title", type=str, default=None, help="封面与页脚主标题")
    parser.add_argument("--subtitle", type=str, default=None, help="封面副标题 1")
    parser.add_argument("--subtitle2", type=str, default=None, help="封面副标题 2（可选，如原论文作者）")
    parser.add_argument("--subtitle3", type=str, default=None, help="封面副标题 3（可选，如原论文机构）")
    parser.add_argument("--subtitle4", type=str, default=None, help="封面副标题 4（可选）")
    parser.add_argument("--subtitle5", type=str, default=None, help="封面副标题 5（可选）")
    parser.add_argument("--author", type=str, default=None, help="作者 / 汇报人")
    parser.add_argument("--institute", type=str, default=None, help="机构 / 学校名称（传空字符串隐藏）")
    parser.add_argument("--date", type=str, default=None, help="日期字符串（默认当天中文日期）")
    parser.add_argument("--short-title", type=str, default=None, help="页脚短标题")
    parser.add_argument("--short-author", type=str, default=None, help="页脚短作者名")
    parser.add_argument("--short-institute", type=str, default=None, help="页脚短机构名")
    parser.add_argument("--aspect-ratio", choices=VALID_ASPECT_RATIOS, default=None, help="画幅比例（默认 16-9）")
    parser.add_argument("--theme", choices=VALID_THEMES, default=None, help="主题色系（默认 blue）")
    parser.add_argument("--depth", choices=VALID_DEPTHS, default=None, help="主题色深度档位（默认 standard）")
    parser.add_argument("--custom-color", type=str, default=None, help="自定义 6 位 Hex 主色（如 #2C3E50）")
    parser.add_argument("--font", type=str, default=None, help="正文字体名（如 Microsoft YaHei / PingFang SC）")
    parser.add_argument("--font-scale", type=float, default=None, help="正文字号倍率（默认 1.0，范围 0.6~2.0）")
    parser.add_argument("--min-font-size", type=float, default=None, help="正文最小字号下限（pt，如 24）")
    parser.add_argument("--logo", type=str, default=None, help="主 Logo 图片路径（不填则完全隐藏）")
    parser.add_argument("--header-logo", type=str, default=None, help="深色标题栏反白 Logo 路径（可选，默认复用 --logo）")
    parser.add_argument("--cover-logo-pos", choices=VALID_COVER_LOGO_POS, default=None, help="封面 Logo 位置")
    parser.add_argument("--content-logo-pos", choices=VALID_CONTENT_LOGO_POS, default=None, help="正文 Logo 位置")
    parser.add_argument("--cover-logo-height", type=float, default=None, help="封面 Logo 高度（英寸，默认 0.62）")
    parser.add_argument("--content-logo-height", type=float, default=None, help="正文 Logo 高度（英寸，默认 0.36）")
    parser.add_argument("--watermark-opacity", type=float, default=None, help="水印不透明度 0.0~1.0（默认 0.08）")
    parser.add_argument("--frame-separator", type=str, default=None, help="页码分隔符（默认 /）")
    parser.add_argument("--mode", choices=VALID_MODES, default=None, help="生成模式：demo（完整展示）或 starter（精简起步）")
    parser.add_argument("--slides-json", type=str, default=None, help="自定义页面内容 JSON 路径（支持 bullets/two_column/table/figure/code 与演讲备注）")
    parser.add_argument("--output", "-o", type=str, default=None, help="输出 .pptx 路径")
    return parser


def load_config(args: argparse.Namespace) -> tuple[DeckConfig, pathlib.Path]:
    raw: dict = {}
    if args.config:
        cfg_path = pathlib.Path(args.config)
        if not cfg_path.is_file():
            raise FileNotFoundError(f"找不到配置文件：{cfg_path}")
        raw = json.loads(cfg_path.read_text(encoding="utf-8"))

    # Normalize hyphen keys from JSON if user wrote kebab-case
    normalized = {k.replace("-", "_"): v for k, v in raw.items()}

    output_from_cfg = normalized.pop("output", None)

    cli_fields = (
        "title",
        "subtitle",
        "subtitle2",
        "subtitle3",
        "subtitle4",
        "subtitle5",
        "author",
        "institute",
        "date",
        "short_title",
        "short_author",
        "short_institute",
        "aspect_ratio",
        "theme",
        "depth",
        "custom_color",
        "font",
        "font_scale",
        "min_font_size",
        "logo",
        "header_logo",
        "cover_logo_pos",
        "content_logo_pos",
        "cover_logo_height",
        "content_logo_height",
        "watermark_opacity",
        "frame_separator",
        "mode",
    )
    for field in cli_fields:
        val = getattr(args, field, None)
        if val is not None:
            normalized[field] = val

    if args.slides_json:
        slides_path = pathlib.Path(args.slides_json)
        if not slides_path.is_file():
            raise FileNotFoundError(f"找不到 slides JSON 文件：{slides_path}")
        normalized["slides_spec"] = json.loads(slides_path.read_text(encoding="utf-8"))

    config = DeckConfig(**normalized)
    default_out = f"mengmm_{'16x9' if config.aspect_ratio == '16-9' else '4x3'}.pptx"
    out_path = pathlib.Path(args.output or output_from_cfg or default_out)
    return config, out_path


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        config, out_path = load_config(args)
        prs = build_presentation(config)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(out_path))
        print(f"已生成 Mengmm PPTX 模板：{out_path}（{config.aspect_ratio}, {config.theme}/{config.depth}, 共 {len(prs.slides)} 页）")
        return 0
    except (ValueError, FileNotFoundError, json.JSONDecodeError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
