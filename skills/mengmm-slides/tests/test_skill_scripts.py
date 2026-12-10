"""Automated tests for skills/mengmm-slides scripts and SKILL.md structure."""

from __future__ import annotations

import json
import pathlib
import sys

import pytest
from PIL import Image

SKILL_DIR = pathlib.Path(__file__).resolve().parent.parent
SCRIPTS_DIR = SKILL_DIR / "scripts"
REPO_ROOT = SKILL_DIR.parent.parent

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from crop_pdf_figure import main as crop_main  # noqa: E402
from render_preview import main as preview_main  # noqa: E402
from theme_chart import THEMES, main as chart_main  # noqa: E402


@pytest.mark.parametrize(
    ("chart_spec", "theme", "depth"),
    [
        (
            {
                "type": "bar",
                "title": "Q4 核心转化率对比",
                "labels": ["Q1", "Q2", "Q3", "Q4"],
                "values": [12.4, 15.1, 18.0, 24.6],
                "ylabel": "转化率 (%)",
            },
            "blue",
            "standard",
        ),
        (
            {
                "type": "horizontal_bar",
                "title": "各方案推理延迟（越低越好）",
                "labels": ["Baseline A", "Baseline B", "Ours"],
                "values": [182.0, 129.5, 41.2],
                "xlabel": "Latency (ms)",
            },
            "red",
            "standard",
        ),
        (
            {
                "type": "grouped_bar",
                "title": "多基准准确率对比",
                "categories": ["Bench-1", "Bench-2", "Bench-3"],
                "series": [
                    {"name": "Baseline", "values": [71.2, 68.4, 74.0], "highlight": False},
                    {"name": "Ours", "values": [79.8, 76.5, 82.1], "highlight": True},
                ],
                "ylabel": "Accuracy (%)",
            },
            "green",
            "deep",
        ),
        (
            {
                "type": "line",
                "title": "训练收敛曲线",
                "x": [1, 2, 3, 4, 5],
                "series": [
                    {"name": "Baseline", "values": [2.4, 1.9, 1.5, 1.3, 1.2], "highlight": False},
                    {"name": "Ours", "values": [2.3, 1.4, 0.9, 0.7, 0.55], "highlight": True},
                ],
                "xlabel": "Epoch",
                "ylabel": "Loss",
            },
            "purple",
            "light",
        ),
    ],
)
def test_theme_chart_all_types(tmp_path: pathlib.Path, chart_spec: dict, theme: str, depth: str):
    spec_file = tmp_path / "spec.json"
    spec_file.write_text(json.dumps(chart_spec, ensure_ascii=False), encoding="utf-8")
    prefix = tmp_path / f"chart_{chart_spec['type']}"

    rc = chart_main(["--spec", str(spec_file), "--theme", theme, "--depth", depth, "--out-prefix", str(prefix)])
    assert rc == 0
    png = prefix.with_suffix(".png")
    pdf = prefix.with_suffix(".pdf")
    assert png.is_file() and png.stat().st_size > 1000
    assert pdf.is_file() and pdf.stat().st_size > 1000


def test_theme_chart_palette_matches_pptx():
    pptx_themes_text = (REPO_ROOT / "pptx" / "themes.py").read_text(encoding="utf-8")
    for shades in THEMES.values():
        for hx in shades.values():
            assert hx in pptx_themes_text


def test_crop_pdf_figure_and_render_preview(tmp_path: pathlib.Path):
    sample_pdf = REPO_ROOT / "latex" / "new.pdf"
    assert sample_pdf.is_file()

    # 1. Crop a region from page 1 of latex/new.pdf
    cropped_out = tmp_path / "cropped.png"
    rc_crop = crop_main([
        "--pdf", str(sample_pdf),
        "--page", "1",
        "--bbox", "0.05,0.20,0.95,0.75",
        "--dpi", "150",
        "--output", str(cropped_out),
    ])
    assert rc_crop == 0
    with Image.open(cropped_out) as im:
        assert im.width > 200 and im.height > 100

    # 2. Render contact sheet + individual slide previews
    preview_dir = tmp_path / "preview"
    rc_prev = preview_main(["--pdf", str(sample_pdf), "--out-dir", str(preview_dir), "--dpi", "100"])
    assert rc_prev == 0
    assert (preview_dir / "page_01.png").is_file()
    assert (preview_dir / "contact_sheet.png").is_file()


def test_skill_md_structure_and_links():
    skill_md = SKILL_DIR / "SKILL.md"
    assert skill_md.is_file()
    lines = skill_md.read_text(encoding="utf-8").splitlines()
    assert len(lines) < 500, f"SKILL.md too long: {len(lines)} lines"
    text = "\n".join(lines)
    assert text.startswith("---\n")
    assert "name: mengmm-slides" in text
    assert "description:" in text
    assert (SKILL_DIR / "references" / "scenarios.md").is_file()
    assert (SKILL_DIR / "references" / "layout-and-qa.md").is_file()
    # Ensure template-reuse guardrail and new native layouts are documented
    assert "figure_top" in text
    assert "dual_figure" in text
    assert "--font-scale" in text

