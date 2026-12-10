#!/usr/bin/env python3
"""Render all slides of a PDF deck to PNGs plus a labeled contact-sheet grid for visual QA.

Usage:
  uv run --with pypdfium2 --with pillow python3 skills/mengmm-slides/scripts/render_preview.py \
    --pdf output/deck.pdf --out-dir /tmp/deck_preview
"""

from __future__ import annotations

import argparse
import math
import pathlib
import sys
from typing import Sequence

import pypdfium2 as pdfium
from PIL import Image, ImageDraw


def render_pdf_preview(
    pdf_path: pathlib.Path,
    out_dir: pathlib.Path,
    *,
    dpi: int = 144,
    cols: int = 3,
    thumb_width: int = 560,
) -> tuple[list[pathlib.Path], pathlib.Path]:
    if not pdf_path.is_file():
        raise FileNotFoundError(f"找不到 PDF 文件：{pdf_path}")

    out_dir.mkdir(parents=True, exist_ok=True)
    pdf = pdfium.PdfDocument(str(pdf_path))
    page_paths: list[pathlib.Path] = []
    thumbs: list[Image.Image] = []

    try:
        scale = dpi / 72.0
        for idx in range(len(pdf)):
            page = pdf[idx]
            img = page.render(scale=scale).to_pil().convert("RGB")
            p_out = out_dir / f"page_{idx + 1:02d}.png"
            img.save(p_out, format="PNG")
            page_paths.append(p_out)

            ratio = thumb_width / img.width
            th = img.resize((thumb_width, round(img.height * ratio)), Image.Resampling.LANCZOS)
            thumbs.append(th)
    finally:
        pdf.close()

    if not thumbs:
        raise ValueError("PDF 不包含任何页面")

    rows = math.ceil(len(thumbs) / cols)
    gap = 24
    label_h = 26
    cell_w = thumb_width
    cell_h = max(t.height for t in thumbs) + label_h
    sheet_w = gap + cols * (cell_w + gap)
    sheet_h = gap + rows * (cell_h + gap)

    sheet = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    draw = ImageDraw.Draw(sheet)

    for idx, th in enumerate(thumbs):
        r = idx // cols
        c = idx % cols
        x = gap + c * (cell_w + gap)
        y = gap + r * (cell_h + gap)
        draw.rectangle([x - 1, y - 1, x + th.width + 1, y + th.height + 1], outline=(148, 163, 184), width=1)
        sheet.paste(th, (x, y))
        draw.text((x + 4, y + th.height + 6), f"Slide {idx + 1}", fill=(30, 41, 59))

    sheet_path = out_dir / "contact_sheet.png"
    sheet.save(sheet_path, format="PNG")
    return page_paths, sheet_path


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="将 PDF 幻灯片逐页渲染为 PNG 并生成网格总览图以供视觉自检。")
    parser.add_argument("--pdf", required=True, help="待检查的 PDF 文件路径")
    parser.add_argument("--out-dir", required=True, help="预览输出目录")
    parser.add_argument("--dpi", type=int, default=144, help="渲染 DPI（默认 144）")
    parser.add_argument("--cols", type=int, default=3, help="拼图总览列数（默认 3）")
    args = parser.parse_args(argv)

    try:
        pages, sheet = render_pdf_preview(
            pathlib.Path(args.pdf),
            pathlib.Path(args.out_dir),
            dpi=args.dpi,
            cols=args.cols,
        )
        print(f"已渲染 {len(pages)} 页预览图，拼图总览：{sheet}")
        return 0
    except (ValueError, FileNotFoundError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
