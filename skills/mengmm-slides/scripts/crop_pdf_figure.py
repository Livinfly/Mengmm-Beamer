#!/usr/bin/env python3
"""Crop high-DPI figures or tables from any PDF page with automatic whitespace trimming.

Usage:
  uv run --with pypdfium2 --with pillow python3 skills/mengmm-slides/scripts/crop_pdf_figure.py \
    --pdf paper.pdf --page 3 --bbox 0.05,0.10,0.95,0.52 --output figures/fig1.png
"""

from __future__ import annotations

import argparse
import pathlib
import sys
from typing import Sequence

import pypdfium2 as pdfium
from PIL import Image, ImageChops


def trim_whitespace(img: Image.Image, padding: int = 12, threshold: int = 248) -> Image.Image:
    rgb = img.convert("RGB")
    bg = Image.new("RGB", rgb.size, (255, 255, 255))
    diff = ImageChops.difference(rgb, bg).convert("L")
    mask = diff.point(lambda p: 255 if p > (255 - threshold) else 0)
    bbox = mask.getbbox()
    if not bbox:
        return img
    x0, y0, x1, y1 = bbox
    x0 = max(0, x0 - padding)
    y0 = max(0, y0 - padding)
    x1 = min(img.width, x1 + padding)
    y1 = min(img.height, y1 + padding)
    return img.crop((x0, y0, x1, y1))


def parse_bbox(raw: str) -> tuple[float, float, float, float]:
    parts = [float(p.strip()) for p in raw.split(",")]
    if len(parts) != 4:
        raise ValueError("bbox 必须为 4 个 0~1 之间的浮点数：x0,y0,x1,y1")
    x0, y0, x1, y1 = parts
    if not (0.0 <= x0 < x1 <= 1.0 and 0.0 <= y0 < y1 <= 1.0):
        raise ValueError(f"非法归一化 bbox：{parts}（需满足 0 <= x0 < x1 <= 1 且 0 <= y0 < y1 <= 1）")
    return x0, y0, x1, y1


def crop_pdf_figure(
    pdf_path: pathlib.Path,
    page_num: int,
    output_path: pathlib.Path,
    *,
    bbox: tuple[float, float, float, float] | None = None,
    dpi: int = 300,
    trim: bool = True,
    padding: int = 12,
) -> pathlib.Path:
    if not pdf_path.is_file():
        raise FileNotFoundError(f"找不到 PDF 文件：{pdf_path}")

    pdf = pdfium.PdfDocument(str(pdf_path))
    try:
        if page_num < 1 or page_num > len(pdf):
            raise ValueError(f"页码 {page_num} 越界（共 {len(pdf)} 页）")
        page = pdf[page_num - 1]
        scale = dpi / 72.0
        bitmap = page.render(scale=scale)
        img = bitmap.to_pil().convert("RGB")
    finally:
        pdf.close()

    if bbox is not None:
        x0, y0, x1, y1 = bbox
        img = img.crop((
            round(x0 * img.width),
            round(y0 * img.height),
            round(x1 * img.width),
            round(y1 * img.height),
        ))

    if trim:
        img = trim_whitespace(img, padding=padding)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    img.save(output_path, format="PNG")
    return output_path


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="从 PDF 高分辨率裁取配图或表格，并自动去除多余白边。")
    parser.add_argument("--pdf", required=True, help="源 PDF 文件路径")
    parser.add_argument("--page", type=int, required=True, help="页码（从 1 开始）")
    parser.add_argument("--bbox", default=None, help="可选归一化裁切框 x0,y0,x1,y1（范围 0~1）")
    parser.add_argument("--dpi", type=int, default=300, help="渲染分辨率 DPI（默认 300）")
    parser.add_argument("--no-trim", action="store_true", help="禁用自动去白边")
    parser.add_argument("--padding", type=int, default=12, help="去白边后保留的像素留白（默认 12）")
    parser.add_argument("--output", "-o", required=True, help="输出 PNG 路径")
    args = parser.parse_args(argv)

    try:
        bbox = parse_bbox(args.bbox) if args.bbox else None
        out = crop_pdf_figure(
            pathlib.Path(args.pdf),
            args.page,
            pathlib.Path(args.output),
            bbox=bbox,
            dpi=args.dpi,
            trim=not args.no_trim,
            padding=args.padding,
        )
        with Image.open(out) as im:
            print(f"已裁切保存：{out}（{im.width}x{im.height}px）")
        return 0
    except (ValueError, FileNotFoundError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
