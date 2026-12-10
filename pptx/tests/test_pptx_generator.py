"""Automated test suite for Mengmm PPTX theme engine, layouts, and CLI generator."""

from __future__ import annotations

import json
import pathlib
import sys

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn

PPTX_DIR = pathlib.Path(__file__).resolve().parent.parent
if str(PPTX_DIR) not in sys.path:
    sys.path.insert(0, str(PPTX_DIR))

from generate_mengmm import main as cli_main  # noqa: E402
from layouts import (  # noqa: E402
    VALID_ASPECT_RATIOS,
    VALID_CONTENT_LOGO_POS,
    VALID_COVER_LOGO_POS,
    DeckConfig,
    build_presentation,
)
from themes import THEMES, resolve_palette  # noqa: E402

EXPECTED_THEMES = {
    "blue": {"light": "#2B4C8C", "standard": "#191970", "deep": "#0F144A"},
    "red": {"light": "#B3261E", "standard": "#8C1515", "deep": "#5E0D0D"},
    "purple": {"light": "#82318E", "standard": "#660874", "deep": "#43054D"},
    "black": {"light": "#454545", "standard": "#262626", "deep": "#141414"},
    "brown": {"light": "#7C4D2B", "standard": "#5C3317", "deep": "#3D210E"},
    "green": {"light": "#2E6F5E", "standard": "#1B4D3E", "deep": "#103227"},
    "teal": {"light": "#1D6F82", "standard": "#0F4C5C", "deep": "#09313C"},
}


@pytest.fixture()
def sample_logo(tmp_path: pathlib.Path) -> pathlib.Path:
    img_path = tmp_path / "school_logo.png"
    img = Image.new("RGBA", (240, 120), (179, 38, 30, 255))
    img.save(img_path, format="PNG")
    return img_path


@pytest.fixture()
def sample_header_logo(tmp_path: pathlib.Path) -> pathlib.Path:
    img_path = tmp_path / "school_logo_white.png"
    img = Image.new("RGBA", (200, 100), (255, 255, 255, 255))
    img.save(img_path, format="PNG")
    return img_path


def _pictures_on_slide(slide):
    return [sh for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE]


def _all_text(slide) -> str:
    chunks = []
    for sh in slide.shapes:
        if sh.has_text_frame:
            chunks.append(sh.text_frame.text)
    return "\n".join(chunks)


def test_theme_table_matches_spec():
    assert THEMES == EXPECTED_THEMES
    for theme_name, depths in EXPECTED_THEMES.items():
        for depth_name, expected_hex in depths.items():
            pal = resolve_palette(theme=theme_name, depth=depth_name)
            assert f"#{pal.primary}" == expected_hex
            # Verify 75% and 50% mixing with black
            r, g, b = pal.primary[0], pal.primary[1], pal.primary[2]
            assert pal.secondary == (round(r * 0.75), round(g * 0.75), round(b * 0.75))
            assert pal.dark == (round(r * 0.50), round(g * 0.50), round(b * 0.50))


def test_custom_color_and_invalid_theme_errors():
    pal1 = resolve_palette(custom_color="#2C3E50")
    pal2 = resolve_palette(custom_color="2C3E50")
    assert pal1.primary == pal2.primary
    assert str(pal1.primary) == "2C3E50"

    with pytest.raises(ValueError):
        resolve_palette(theme="magenta")
    with pytest.raises(ValueError):
        resolve_palette(theme="blue", depth="ultra")
    with pytest.raises(ValueError):
        resolve_palette(custom_color="#GGGGGG")


@pytest.mark.parametrize(
    ("ratio", "expected_w_in", "expected_h_in"),
    [
        ("16-9", 13.333, 7.5),
        ("4-3", 10.0, 7.5),
    ],
)
def test_aspect_ratio_dimensions(ratio: str, expected_w_in: float, expected_h_in: float):
    assert ratio in VALID_ASPECT_RATIOS
    prs = build_presentation(DeckConfig(aspect_ratio=ratio, mode="starter"))
    assert abs(prs.slide_width.inches - expected_w_in) < 0.01
    assert abs(prs.slide_height.inches - expected_h_in) < 0.01


def test_no_logo_produces_zero_pictures():
    prs = build_presentation(DeckConfig(mode="demo", logo=None, header_logo=None))
    for slide in prs.slides:
        assert _pictures_on_slide(slide) == []


@pytest.mark.parametrize("cover_pos", list(VALID_COVER_LOGO_POS))
def test_all_cover_logo_positions(sample_logo: pathlib.Path, cover_pos: str):
    prs = build_presentation(
        DeckConfig(
            mode="starter",
            logo=str(sample_logo),
            cover_logo_pos=cover_pos,
            content_logo_pos="none",
        )
    )
    cover_slide = prs.slides[0]
    pics = _pictures_on_slide(cover_slide)
    if cover_pos == "none":
        assert len(pics) == 0
    else:
        assert len(pics) == 1
        pic = pics[0]
        assert pic.left >= 0
        assert pic.top >= 0
        assert pic.left + pic.width <= prs.slide_width + 5000
        assert pic.top + pic.height <= prs.slide_height + 5000


@pytest.mark.parametrize("content_pos", list(VALID_CONTENT_LOGO_POS))
def test_all_content_logo_positions(
    sample_logo: pathlib.Path,
    sample_header_logo: pathlib.Path,
    content_pos: str,
):
    prs = build_presentation(
        DeckConfig(
            mode="starter",
            logo=str(sample_logo),
            header_logo=str(sample_header_logo),
            cover_logo_pos="none",
            content_logo_pos=content_pos,
            watermark_opacity=0.10,
        )
    )
    # In starter mode: slide 0 = cover, slide 1 = outline, slide 2 = content, slide 3 = thanks
    content_slide = prs.slides[2]
    thanks_slide = prs.slides[3]
    pics = _pictures_on_slide(content_slide)
    assert len(_pictures_on_slide(thanks_slide)) == 0

    if content_pos == "none":
        assert len(pics) == 0
    else:
        assert len(pics) == 1
        pic = pics[0]
        assert pic.left >= 0
        assert pic.top >= 0
        assert pic.left + pic.width <= prs.slide_width + 5000
        assert pic.top + pic.height <= prs.slide_height + 5000
        if content_pos == "watermark":
            blip = pic._element.find(f".//{qn('a:blip')}")
            assert blip is not None
            alpha = blip.find(qn("a:alphaModFix"))
            assert alpha is not None
            assert alpha.get("amt") == "10000"


def test_missing_logo_path_raises(tmp_path: pathlib.Path):
    missing = tmp_path / "does_not_exist.png"
    with pytest.raises(FileNotFoundError):
        build_presentation(DeckConfig(logo=str(missing)))


def test_footline_page_numbers_and_cli(tmp_path: pathlib.Path, sample_logo: pathlib.Path):
    out_file = tmp_path / "custom_out.pptx"
    cfg_file = tmp_path / "cfg.json"
    cfg_file.write_text(
        json.dumps(
            {
                "title": "CLI 测试汇报",
                "subtitle": "自动生成验证",
                "author": "测试作者",
                "institute": "测试机构",
                "theme": "green",
                "depth": "deep",
                "aspect_ratio": "16-9",
                "logo": str(sample_logo),
                "cover_logo_pos": "top-right",
                "content_logo_pos": "header-right",
                "mode": "demo",
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    exit_code = cli_main(["--config", str(cfg_file), "--output", str(out_file)])
    assert exit_code == 0
    assert out_file.exists()

    reloaded = Presentation(str(out_file))
    total = len(reloaded.slides)
    assert total >= 7
    for idx, slide in enumerate(reloaded.slides, start=1):
        txt = _all_text(slide)
        assert f"{idx} / {total}" in txt
        assert "测试作者" in txt
        assert "测试机构" in txt


def test_custom_slides_json_and_speaker_notes(tmp_path: pathlib.Path, sample_logo: pathlib.Path):
    chart_path = tmp_path / "chart.png"
    Image.new("RGB", (600, 400), (25, 25, 112)).save(chart_path)

    slides_json = tmp_path / "deck.json"
    slides_json.write_text(
        json.dumps(
            {
                "include_cover": True,
                "include_outline": True,
                "include_thanks": True,
                "thanks_text": "Q & A",
                "sections": [
                    {
                        "name": "背景与架构",
                        "slides": [
                            {
                                "title": "项目痛点",
                                "subsection": "1. 背景",
                                "layout": "bullets",
                                "items": ["延迟偏高", "运维成本高"],
                                "notes": "第一页讲稿：用 60 秒说明业务痛点。",
                            },
                            {
                                "title": "方案权衡",
                                "layout": "two_column",
                                "left": {"title": "方案 A", "items": ["快", "省"], "style": "block"},
                                "right": {"title": "方案 B", "items": ["稳", "通用"], "style": "example"},
                                "notes": "第二页讲稿：对比两种技术路线。",
                            },
                        ],
                    },
                    {
                        "name": "指标与代码",
                        "slides": [
                            {
                                "title": "核心性能对比",
                                "layout": "table",
                                "headers": ["指标", "旧版本", "新版本"],
                                "rows": [["P99 延迟", "180ms", "42ms"], ["吞吐量", "1.2k", "4.8k"]],
                                "caption": "来源：压测报告 v2",
                            },
                            {
                                "title": "压测曲线",
                                "layout": "figure",
                                "image": str(chart_path),
                                "caption": "图 1：延迟分布",
                                "items": ["P99 下降 76%", "CPU 降低 30%"],
                            },
                            {
                                "title": "启动命令",
                                "layout": "code",
                                "lead": "本地一键启动：",
                                "code": "python3 generate_mengmm.py --slides-json deck.json",
                            },
                        ],
                    },
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    out_file = tmp_path / "custom_deck.pptx"
    rc = cli_main(
        [
            "--title", "架构评审汇报",
            "--author", "工程师",
            "--institute", "研发中心",
            "--theme", "blue",
            "--depth", "light",
            "--logo", str(sample_logo),
            "--slides-json", str(slides_json),
            "--output", str(out_file),
        ]
    )
    assert rc == 0
    prs = Presentation(str(out_file))
    # 1 cover + 1 outline + 5 content + 1 thanks = 8 slides
    assert len(prs.slides) == 8
    assert prs.slides[2].notes_slide.notes_text_frame.text == "第一页讲稿：用 60 秒说明业务痛点。"
    assert prs.slides[3].notes_slide.notes_text_frame.text == "第二页讲稿：对比两种技术路线。"
    assert "Q & A" in _all_text(prs.slides[7])
    # Figure slide (index 5) should contain header-right logo + figure image = 2 pictures
    assert len(_pictures_on_slide(prs.slides[5])) == 2


def test_new_academic_layouts_and_font_config(tmp_path: pathlib.Path):
    wide_img = tmp_path / "wide.png"
    left_img = tmp_path / "left.png"
    right_img = tmp_path / "right.png"
    Image.new("RGB", (1200, 420), (25, 25, 112)).save(wide_img)
    Image.new("RGB", (600, 500), (43, 76, 140)).save(left_img)
    Image.new("RGB", (600, 500), (15, 76, 92)).save(right_img)

    slides_json = tmp_path / "academic.json"
    slides_json.write_text(
        json.dumps(
            {
                "include_cover": True,
                "include_outline": False,
                "include_thanks": True,
                "sections": [
                    {
                        "name": "方法与实验",
                        "slides": [
                            {
                                "title": "宽图上置 + 下方多栏",
                                "layout": "figure_top",
                                "image": str(wide_img),
                                "caption": "宽幅架构图示例",
                                "columns": [
                                    {"title": "要点 A", "style": "example", "items": ["第一条", "第二条"]},
                                    {"title": "要点 B", "style": "example", "items": ["第三条", "第四条"]},
                                ],
                            },
                            {
                                "title": "双图并排对比",
                                "layout": "dual_figure",
                                "left_image": str(left_img),
                                "right_image": str(right_img),
                                "left_caption": "左图：准确率",
                                "right_caption": "右图：人工盲测",
                                "caption": "核心结论：综合胜率 89%",
                            },
                            {
                                "title": "三大核心创新",
                                "layout": "three_column",
                                "columns": [
                                    {"title": "创新一", "items": ["提速 1200x"]},
                                    {"title": "创新二", "items": ["开源数据集"]},
                                    {"title": "创新三", "items": ["单步精修"]},
                                ],
                            },
                            {
                                "title": "方法对比表",
                                "layout": "table",
                                "headers": ["方法", "类型", "耗时"],
                                "col_widths": [2, 1, 1],
                                "highlight_last_row": True,
                                "rows": [["Baseline", "矢量", "300s"], ["Ours", "矢量", "0.5s"]],
                            },
                        ],
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    out_file = tmp_path / "academic_out.pptx"
    rc = cli_main(
        [
            "--title", "学术汇报",
            "--author", "作者",
            "--institute", "实验室",
            "--font", "Microsoft YaHei",
            "--font-scale", "1.2",
            "--slides-json", str(slides_json),
            "--output", str(out_file),
        ]
    )
    assert rc == 0
    prs = Presentation(str(out_file))
    # 1 cover + 4 content + 1 thanks = 6 slides
    assert len(prs.slides) == 6
    # figure_top has 1 picture; dual_figure has 2 pictures
    assert len(_pictures_on_slide(prs.slides[1])) == 1
    assert len(_pictures_on_slide(prs.slides[2])) == 2
    assert "综合胜率 89%" in _all_text(prs.slides[2])
    assert "创新三" in _all_text(prs.slides[3])

    # Verify custom East-Asian XML font binding on content runs
    ea_fonts = set()
    for sh in prs.slides[3].shapes:
        if sh.has_text_frame:
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    rPr = r._r.find(qn("a:rPr"))
                    if rPr is not None:
                        ea = rPr.find(qn("a:ea"))
                        if ea is not None and ea.get("typeface"):
                            ea_fonts.add(ea.get("typeface"))
    assert "Microsoft YaHei" in ea_fonts

    # Invalid font_scale / min_font_size must raise ValueError
    with pytest.raises(ValueError):
        DeckConfig(font_scale=3.0)
    with pytest.raises(ValueError):
        DeckConfig(min_font_size=50.0)


def test_min_font_size_subtitles_and_rich_layouts(tmp_path: pathlib.Path):
    img = tmp_path / "sample.png"
    Image.new("RGB", (600, 600), (25, 25, 112)).save(img)

    slides_json = tmp_path / "rich24.json"
    slides_json.write_text(
        json.dumps(
            {
                "include_cover": True,
                "include_outline": True,
                "outline_title": "目录",
                "include_thanks": True,
                "sections": [
                    {
                        "name": "方法与对比",
                        "slides": [
                            {
                                "title": "双栏四卡片",
                                "layout": "two_column",
                                "left": {"cards": [{"title": "卡片1", "items": ["**加粗词**：说明1"]}, {"title": "卡片3", "items": ["要点3"]}]},
                                "right": {"cards": [{"title": "卡片2", "items": ["要点2"]}, {"title": "卡片4", "items": ["要点4"]}]},
                            },
                            {
                                "title": "三步流程",
                                "layout": "three_column",
                                "arrows": True,
                                "columns": [
                                    {"title": "步骤1", "items": ["造数"]},
                                    {"title": "步骤2", "items": ["排序"]},
                                    {"title": "步骤3", "items": ["扩散"]},
                                ],
                                "bottom": {"title": "核心思路", "style": "example", "items": ["慢师造数，快生蒸馏"]},
                            },
                            {
                                "title": "表格加要点",
                                "layout": "table",
                                "style": "booktabs",
                                "headers": ["方法", "耗时"],
                                "rows": [["基线", "300s"], ["本文", "0.5s"]],
                                "highlight_last_row": True,
                                "items": ["**本文** 提速 600 倍"],
                            },
                            {
                                "title": "左图右多块",
                                "layout": "figure",
                                "image": str(img),
                                "blocks": [
                                    {"title": "块一", "items": ["要点A", "要点B"]},
                                    {"title": "块二", "items": ["要点C"]},
                                ],
                            },
                        ],
                    }
                ],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    out_file = tmp_path / "rich24.pptx"
    rc = cli_main(
        [
            "--title", "主标题",
            "--subtitle", "副标题1",
            "--subtitle2", "原作者列表",
            "--subtitle3", "原论文机构",
            "--author", "汇报人：张三",
            "--institute", "",
            "--font", "Microsoft YaHei",
            "--min-font-size", "24",
            "--slides-json", str(slides_json),
            "--output", str(out_file),
        ]
    )
    assert rc == 0
    prs = Presentation(str(out_file))
    assert len(prs.slides) == 7
    cover_txt = _all_text(prs.slides[0])
    assert "原作者列表" in cover_txt
    assert "原论文机构" in cover_txt
    assert "汇报人：张三" in cover_txt
    assert "→" in _all_text(prs.slides[3])
    assert "慢师造数" in _all_text(prs.slides[3])
    assert "**" not in _all_text(prs.slides[2])

    # Every non-chrome content text run on outline & content slides must be >= 24pt
    for slide in list(prs.slides)[1:-1]:
        for sh in slide.shapes:
            top_in = sh.top / 914400.0
            bot_in = (sh.top + sh.height) / 914400.0
            if bot_in <= 0.55 or top_in >= 6.90:
                continue
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip():
                            assert r.font.size.pt >= 24.0



