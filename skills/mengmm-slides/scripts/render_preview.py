#!/usr/bin/env python3
"""Render all slides of a PDF deck to PNGs plus a labeled contact-sheet grid for visual QA.

Usage:
  uv run --with pypdfium2 --with pillow python3 skills/mengmm-slides/scripts/render_preview.py \
    --pdf output/deck.pdf --out-dir /tmp/deck_preview
"""

from __future__ import annotations

import argparse
import math
import os
import pathlib
import shutil
import subprocess
import sys
import tempfile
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


def _build_libreoffice_env(tmp_dir: pathlib.Path) -> dict[str, str]:
    """Ensure headless LibreOffice on macOS resolves system & Office CJK fonts cleanly."""
    env = os.environ.copy()
    if sys.platform == "darwin" and not env.get("FONTCONFIG_FILE"):
        candidate_dirs = [
            pathlib.Path.home() / "Library/Fonts",
            pathlib.Path("/Library/Fonts"),
            pathlib.Path("/System/Library/Fonts"),
            pathlib.Path("/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts"),
            pathlib.Path("/Applications/LibreOffice.app/Contents/Resources/fonts/truetype"),
        ]
        existing = [str(d) for d in candidate_dirs if d.is_dir()]
        if existing:
            cache_dir = pathlib.Path(tempfile.gettempdir()) / "mengmm_fontconfig_cache"
            cache_dir.mkdir(parents=True, exist_ok=True)
            fc_file = tmp_dir / "fonts.conf"
            dirs_xml = "\n".join(f"  <dir>{d}</dir>" for d in existing)
            fc_file.write_text(
                '<?xml version="1.0"?>\n'
                '<!DOCTYPE fontconfig SYSTEM "fonts.dtd">\n'
                "<fontconfig>\n"
                f"{dirs_xml}\n"
                f"  <cachedir>{cache_dir}</cachedir>\n"
                "</fontconfig>\n",
                encoding="utf-8",
            )
            env["FONTCONFIG_FILE"] = str(fc_file)
    return env


def convert_pptx_to_pdf(pptx_path: pathlib.Path, out_dir: pathlib.Path) -> pathlib.Path:
    if not pptx_path.is_file():
        raise FileNotFoundError(f"找不到 PPTX 文件：{pptx_path}")
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        mac_bin = pathlib.Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
        if mac_bin.is_file():
            soffice = str(mac_bin)
    if not soffice:
        raise FileNotFoundError("未找到 LibreOffice（soffice），请先安装 LibreOffice（如 macOS: brew install --cask libreoffice）")
    out_dir.mkdir(parents=True, exist_ok=True)
    env = _build_libreoffice_env(out_dir)
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
        check=True,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        env=env,
    )
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    if not pdf_path.is_file():
        raise FileNotFoundError(f"LibreOffice 转换未生成预期 PDF：{pdf_path}")
    return pdf_path


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="将 PDF 或 PPTX 幻灯片逐页渲染为 PNG 并生成网格总览图以供视觉自检。")
    src = parser.add_mutually_exclusive_group(required=True)
    src.add_argument("--pdf", help="待检查的 PDF 文件路径")
    src.add_argument("--pptx", help="待检查的 PPTX 文件路径（需本机安装 LibreOffice soffice）")
    parser.add_argument("--out-dir", required=True, help="预览输出目录")
    parser.add_argument("--dpi", type=int, default=144, help="渲染 DPI（默认 144）")
    parser.add_argument("--cols", type=int, default=3, help="拼图总览列数（默认 3）")
    args = parser.parse_args(argv)

    try:
        if args.pptx:
            with tempfile.TemporaryDirectory(prefix="mengmm_pptx_pdf_") as tmp_dir:
                pdf_path = convert_pptx_to_pdf(pathlib.Path(args.pptx), pathlib.Path(tmp_dir))
                pages, sheet = render_pdf_preview(
                    pdf_path,
                    pathlib.Path(args.out_dir),
                    dpi=args.dpi,
                    cols=args.cols,
                )
        else:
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
