"""Mengmm PPTX slide geometry, chrome renderers, logo placement, and deck builders."""

from __future__ import annotations

import datetime
import pathlib
from dataclasses import dataclass

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from themes import ThemePalette, resolve_palette

VALID_ASPECT_RATIOS = ("16-9", "4-3")
VALID_COVER_LOGO_POS = (
    "bottom-center",
    "top-center",
    "top-left",
    "top-right",
    "bottom-left",
    "bottom-right",
    "none",
)
VALID_CONTENT_LOGO_POS = (
    "header-right",
    "top-right",
    "bottom-right",
    "bottom-left",
    "watermark",
    "none",
)
VALID_MODES = ("demo", "starter")

DEFAULT_FONT = "PingFang SC"
MONO_FONT = "Menlo"
SCRIPT_FONT = "Georgia"


@dataclass
class DeckConfig:
    title: str = "题目"
    subtitle: str = "副标题"
    author: str = "作者"
    institute: str = "机构"
    date: str = ""
    short_title: str | None = None
    short_author: str | None = None
    short_institute: str | None = None
    aspect_ratio: str = "16-9"
    theme: str = "blue"
    depth: str = "standard"
    custom_color: str | None = None
    font: str = DEFAULT_FONT
    font_scale: float = 1.0
    logo: str | None = None
    header_logo: str | None = None
    cover_logo_pos: str = "bottom-center"
    content_logo_pos: str = "header-right"
    cover_logo_height: float = 0.62
    content_logo_height: float = 0.36
    watermark_opacity: float = 0.08
    frame_separator: str = "/"
    mode: str = "demo"
    slides_spec: dict | None = None

    def __post_init__(self) -> None:
        if not self.date:
            today = datetime.date.today()
            self.date = f"{today.year}年{today.month}月{today.day}日"
        if not self.font or not self.font.strip():
            self.font = DEFAULT_FONT
        if not (0.6 <= self.font_scale <= 2.0):
            raise ValueError(f"font_scale 应在 0.6 ~ 2.0 之间，收到：{self.font_scale}")
        if self.aspect_ratio not in VALID_ASPECT_RATIOS:
            raise ValueError(f"未知画幅：{self.aspect_ratio!r}，可选值：{', '.join(VALID_ASPECT_RATIOS)}")
        if self.cover_logo_pos not in VALID_COVER_LOGO_POS:
            raise ValueError(
                f"未知封面 Logo 位置：{self.cover_logo_pos!r}，可选值：{', '.join(VALID_COVER_LOGO_POS)}"
            )
        if self.content_logo_pos not in VALID_CONTENT_LOGO_POS:
            raise ValueError(
                f"未知正文 Logo 位置：{self.content_logo_pos!r}，可选值：{', '.join(VALID_CONTENT_LOGO_POS)}"
            )
        if self.mode not in VALID_MODES:
            raise ValueError(f"未知生成模式：{self.mode!r}，可选值：{', '.join(VALID_MODES)}")
        if not (0.0 <= self.watermark_opacity <= 1.0):
            raise ValueError(f"watermark_opacity 应在 0.0 ~ 1.0 之间，收到：{self.watermark_opacity}")

    @property
    def eff_short_title(self) -> str:
        return self.short_title if self.short_title is not None else self.title

    @property
    def eff_short_author(self) -> str:
        return self.short_author if self.short_author is not None else self.author

    @property
    def eff_short_institute(self) -> str:
        return self.short_institute if self.short_institute is not None else self.institute


@dataclass(frozen=True)
class SlideGeometry:
    width: float
    height: float
    topbar_h: float = 0.48
    frametitle_h: float = 0.56
    foot_row_h: float = 0.26
    margin_x: float = 0.65

    @property
    def foot_h(self) -> float:
        return self.foot_row_h * 2

    @property
    def content_top(self) -> float:
        return self.topbar_h + self.frametitle_h + 0.25

    @property
    def content_bottom(self) -> float:
        return self.height - self.foot_h - 0.20

    @property
    def content_width(self) -> float:
        return self.width - self.margin_x * 2


def get_geometry(aspect_ratio: str) -> SlideGeometry:
    if aspect_ratio == "16-9":
        return SlideGeometry(width=13.333, height=7.5)
    if aspect_ratio == "4-3":
        return SlideGeometry(width=10.0, height=7.5, margin_x=0.55)
    raise ValueError(f"不支持的画幅：{aspect_ratio!r}")


def _validate_logo_path(path_str: str | None) -> pathlib.Path | None:
    if not path_str:
        return None
    p = pathlib.Path(path_str)
    if not p.is_file():
        raise FileNotFoundError(f"找不到 Logo 文件：{p}")
    return p


def _add_rect(slide, left: float, top: float, width: float, height: float, fill: RGBColor, border: RGBColor | None = None):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if border is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = border
        shape.line.width = Pt(0.75)
    return shape


def _apply_run_font(
    run,
    *,
    font_name: str,
    font_size: float,
    color: RGBColor,
    bold: bool = False,
    italic: bool = False,
) -> None:
    """Set run typography including explicit Latin/East-Asian OOXML typeface bindings."""
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", font_name)


def _set_textbox_text(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    font_size: float = 14,
    color: RGBColor,
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    font_name: str = DEFAULT_FONT,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    _apply_run_font(
        run,
        font_name=font_name,
        font_size=font_size,
        color=color,
        bold=bold,
        italic=italic,
    )
    return tb


def _apply_picture_opacity(picture, opacity: float) -> None:
    """Apply native DrawingML alphaModFix transparency to a picture shape."""
    blip = picture._element.find(f".//{qn('a:blip')}")
    if blip is None:
        return
    amt = max(0, min(100000, int(round(opacity * 100000))))
    existing = blip.find(qn("a:alphaModFix"))
    if existing is not None:
        blip.remove(existing)
    alpha_el = etree.SubElement(blip, qn("a:alphaModFix"))
    alpha_el.set("amt", str(amt))


def _place_picture_fitted(
    slide,
    img_path: pathlib.Path,
    *,
    height_in: float,
    max_width_in: float | None = None,
    left_in: float = 0.0,
    top_in: float = 0.0,
    center_x: float | None = None,
    right_x: float | None = None,
    center_y: float | None = None,
    bottom_y: float | None = None,
    opacity: float | None = None,
):
    with Image.open(img_path) as im:
        w_px, h_px = im.size
    aspect = (w_px / h_px) if h_px else 1.0
    h = height_in
    w = h * aspect
    if max_width_in is not None and w > max_width_in:
        w = max_width_in
        h = w / aspect

    if center_x is not None:
        left = center_x - w / 2.0
    elif right_x is not None:
        left = right_x - w
    else:
        left = left_in

    if center_y is not None:
        top = center_y - h / 2.0
    elif bottom_y is not None:
        top = bottom_y - h
    else:
        top = top_in

    pic = slide.shapes.add_picture(str(img_path), Inches(left), Inches(top), width=Inches(w), height=Inches(h))
    if opacity is not None:
        _apply_picture_opacity(pic, opacity)
    return pic


def draw_smoothbars_header(
    slide,
    geom: SlideGeometry,
    palette: ThemePalette,
    sections: list[tuple[str, int]],
    active_section_idx: int,
    active_dot_idx: int,
    *,
    has_frametitle: bool,
    font_name: str = DEFAULT_FONT,
) -> None:
    _add_rect(slide, 0, 0, geom.width, geom.topbar_h, palette.dark)
    if not has_frametitle:
        _add_rect(slide, 0, geom.topbar_h, geom.width, 0.025, palette.secondary)

    if not sections:
        return

    pad_x = 0.32
    usable_w = geom.width - pad_x * 2
    col_w = usable_w / len(sections)
    dot_d = 0.072
    dot_gap = 0.038

    for idx, (sec_name, slide_count) in enumerate(sections):
        x = pad_x + idx * col_w
        is_active = idx == active_section_idx
        _set_textbox_text(
            slide,
            x,
            0.03,
            col_w - 0.08,
            0.22,
            sec_name,
            font_size=9.5,
            color=palette.white if is_active else palette.header_muted,
            bold=is_active,
            align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.BOTTOM,
            font_name=font_name,
        )
        for d_idx in range(slide_count):
            dot_x = x + 0.05 + d_idx * (dot_d + dot_gap)
            dot_y = 0.30
            oval = slide.shapes.add_shape(
                MSO_SHAPE.OVAL,
                Inches(dot_x),
                Inches(dot_y),
                Inches(dot_d),
                Inches(dot_d),
            )
            if is_active and d_idx == active_dot_idx:
                oval.fill.solid()
                oval.fill.fore_color.rgb = palette.white
                oval.line.color.rgb = palette.white
            else:
                oval.fill.background()
                oval.line.color.rgb = palette.white if is_active else palette.header_muted
            oval.line.width = Pt(0.75)


def draw_frametitle(
    slide,
    geom: SlideGeometry,
    palette: ThemePalette,
    title: str,
    header_logo_path: pathlib.Path | None,
    content_logo_pos: str,
    logo_height: float,
    *,
    font_name: str = DEFAULT_FONT,
) -> None:
    top = geom.topbar_h
    _add_rect(slide, 0, top, geom.width, geom.frametitle_h, palette.primary)
    _add_rect(slide, 0, top + geom.frametitle_h, geom.width, 0.028, palette.secondary)

    show_header_logo = content_logo_pos == "header-right" and header_logo_path is not None
    title_w = geom.width - (2.4 if show_header_logo else 0.7)
    _set_textbox_text(
        slide,
        0.35,
        top + 0.04,
        title_w,
        geom.frametitle_h - 0.08,
        title,
        font_size=20,
        color=palette.white,
        bold=True,
        align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.MIDDLE,
        font_name=font_name,
    )
    if show_header_logo and header_logo_path is not None:
        max_h = min(logo_height, geom.frametitle_h - 0.12)
        _place_picture_fitted(
            slide,
            header_logo_path,
            height_in=max_h,
            max_width_in=2.0,
            right_x=geom.width - 0.32,
            center_y=top + geom.frametitle_h / 2.0,
        )


def draw_footline(
    slide,
    geom: SlideGeometry,
    palette: ThemePalette,
    config: DeckConfig,
    subsection: str,
    subsubsection: str,
    page_num: int,
    total_pages: int,
) -> None:
    y1 = geom.height - geom.foot_h
    y2 = y1 + geom.foot_row_h
    _add_rect(slide, 0, y1, geom.width, geom.foot_row_h, palette.primary)
    _add_rect(slide, 0, y2, geom.width, geom.foot_row_h, palette.dark)

    pad = 0.28
    side_w = geom.width * 0.30
    mid_w = geom.width - 2 * side_w - 2 * pad

    # Row 1: author | subsection | institute
    _set_textbox_text(
        slide, pad, y1, side_w, geom.foot_row_h, config.eff_short_author,
        font_size=9.5, color=palette.white, align=PP_ALIGN.LEFT, font_name=config.font,
    )
    if subsection:
        _set_textbox_text(
            slide, pad + side_w, y1, mid_w, geom.foot_row_h, subsection,
            font_size=9.5, color=palette.white, align=PP_ALIGN.CENTER, font_name=config.font,
        )
    _set_textbox_text(
        slide, geom.width - pad - side_w, y1, side_w, geom.foot_row_h, config.eff_short_institute,
        font_size=9.5, color=palette.white, align=PP_ALIGN.RIGHT, font_name=config.font,
    )

    # Row 2: title | subsubsection | page / total
    _set_textbox_text(
        slide, pad, y2, side_w, geom.foot_row_h, config.eff_short_title,
        font_size=9.5, color=palette.white, align=PP_ALIGN.LEFT, font_name=config.font,
    )
    if subsubsection:
        _set_textbox_text(
            slide, pad + side_w, y2, mid_w, geom.foot_row_h, subsubsection,
            font_size=9.5, color=palette.white, align=PP_ALIGN.CENTER, font_name=config.font,
        )
    page_label = f"{page_num} {config.frame_separator} {total_pages}"
    _set_textbox_text(
        slide, geom.width - pad - side_w, y2, side_w, geom.foot_row_h, page_label,
        font_size=9.5, color=palette.white, align=PP_ALIGN.RIGHT, font_name=config.font,
    )


def place_content_background_logo(
    slide,
    geom: SlideGeometry,
    logo_path: pathlib.Path | None,
    config: DeckConfig,
) -> None:
    if logo_path is None:
        return
    pos = config.content_logo_pos
    if pos in ("none", "header-right"):
        return

    if pos == "top-right":
        _place_picture_fitted(
            slide,
            logo_path,
            height_in=config.content_logo_height,
            max_width_in=2.2,
            right_x=geom.width - 0.35,
            top_in=geom.topbar_h + geom.frametitle_h + 0.14,
        )
    elif pos == "bottom-right":
        _place_picture_fitted(
            slide,
            logo_path,
            height_in=config.content_logo_height,
            max_width_in=2.2,
            right_x=geom.width - 0.35,
            bottom_y=geom.height - geom.foot_h - 0.14,
        )
    elif pos == "bottom-left":
        _place_picture_fitted(
            slide,
            logo_path,
            height_in=config.content_logo_height,
            max_width_in=2.2,
            left_in=0.35,
            bottom_y=geom.height - geom.foot_h - 0.14,
        )
    elif pos == "watermark":
        avail_h = geom.content_bottom - geom.content_top
        _place_picture_fitted(
            slide,
            logo_path,
            height_in=avail_h * 0.62,
            max_width_in=geom.width * 0.45,
            center_x=geom.width / 2.0,
            center_y=(geom.content_top + geom.content_bottom) / 2.0,
            opacity=config.watermark_opacity,
        )


def _add_bullets(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    items: list[str],
    palette: ThemePalette,
    *,
    font_size: float = 16,
    space_after: float = 10,
    font_name: str = DEFAULT_FONT,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    for idx, text in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        bullet = p.add_run()
        bullet.text = "●  "
        _apply_run_font(
            bullet,
            font_name=font_name,
            font_size=max(10, font_size - 3),
            color=palette.primary,
        )

        body = p.add_run()
        body.text = text
        _apply_run_font(
            body,
            font_name=font_name,
            font_size=font_size,
            color=palette.text,
        )
    return tb


def _add_block_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    items: list[str],
    palette: ThemePalette,
    *,
    example_style: bool = False,
    font_name: str = DEFAULT_FONT,
    font_scale: float = 1.0,
) -> None:
    if example_style:
        title_sz = round(16 * font_scale, 1)
        body_sz = round(14 * font_scale, 1)
        hdr_h = max(0.40, 0.36 * font_scale)
        _set_textbox_text(
            slide, left, top, width, hdr_h, title,
            font_size=title_sz, color=palette.primary, bold=True, align=PP_ALIGN.LEFT, font_name=font_name,
        )
        _add_bullets(
            slide, left + 0.12, top + hdr_h + 0.04, width - 0.16, height - hdr_h - 0.08,
            items, palette, font_size=body_sz, space_after=8, font_name=font_name,
        )
    else:
        title_sz = round(15 * font_scale, 1)
        body_sz = round(13.5 * font_scale, 1)
        hdr_h = max(0.42, 0.38 * font_scale)
        _add_rect(slide, left, top, width, height, palette.tint, border=palette.border)
        _add_rect(slide, left, top, width, hdr_h, palette.primary)
        _set_textbox_text(
            slide, left + 0.14, top, width - 0.28, hdr_h, title,
            font_size=title_sz, color=palette.white, bold=True, align=PP_ALIGN.LEFT, font_name=font_name,
        )
        _add_bullets(
            slide, left + 0.16, top + hdr_h + 0.14, width - 0.30, height - hdr_h - 0.22,
            items, palette, font_size=body_sz, space_after=8, font_name=font_name,
        )


def _build_cover_slide(
    prs: Presentation,
    geom: SlideGeometry,
    palette: ThemePalette,
    config: DeckConfig,
    sections: list[tuple[str, int]],
    logo_path: pathlib.Path | None,
    total_pages: int,
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    draw_smoothbars_header(slide, geom, palette, sections, -1, -1, has_frametitle=False, font_name=config.font)

    banner_x = 0.95 if geom.width > 11 else 0.70
    banner_w = geom.width - banner_x * 2
    banner_y = 2.05
    banner_h = 1.65

    # Cover logo (top-center)
    if logo_path is not None and config.cover_logo_pos == "top-center":
        _place_picture_fitted(
            slide,
            logo_path,
            height_in=config.cover_logo_height,
            max_width_in=3.0,
            center_x=geom.width / 2.0,
            bottom_y=banner_y - 0.28,
        )

    # Corner cover logos
    if logo_path is not None:
        pos = config.cover_logo_pos
        if pos == "top-left":
            _place_picture_fitted(
                slide, logo_path, height_in=config.cover_logo_height, max_width_in=2.4,
                left_in=0.45, top_in=geom.topbar_h + 0.28,
            )
        elif pos == "top-right":
            _place_picture_fitted(
                slide, logo_path, height_in=config.cover_logo_height, max_width_in=2.4,
                right_x=geom.width - 0.45, top_in=geom.topbar_h + 0.28,
            )
        elif pos == "bottom-left":
            _place_picture_fitted(
                slide, logo_path, height_in=config.cover_logo_height, max_width_in=2.4,
                left_in=0.45, bottom_y=geom.height - geom.foot_h - 0.25,
            )
        elif pos == "bottom-right":
            _place_picture_fitted(
                slide, logo_path, height_in=config.cover_logo_height, max_width_in=2.4,
                right_x=geom.width - 0.45, bottom_y=geom.height - geom.foot_h - 0.25,
            )

    # Full-width primary title banner
    _add_rect(slide, banner_x, banner_y, banner_w, banner_h, palette.primary)
    _set_textbox_text(
        slide, banner_x + 0.3, banner_y + 0.20, banner_w - 0.6, 0.72,
        config.title, font_size=30, color=palette.white, bold=True, align=PP_ALIGN.CENTER, font_name=config.font,
    )
    if config.subtitle:
        _set_textbox_text(
            slide, banner_x + 0.3, banner_y + 0.94, banner_w - 0.6, 0.48,
            config.subtitle, font_size=18, color=palette.white, align=PP_ALIGN.CENTER, font_name=config.font,
        )

    # Author, institute, date
    _set_textbox_text(
        slide, banner_x, banner_y + banner_h + 0.36, banner_w, 0.42,
        config.author, font_size=18, color=palette.text, align=PP_ALIGN.CENTER, font_name=config.font,
    )
    _set_textbox_text(
        slide, banner_x, banner_y + banner_h + 0.80, banner_w, 0.36,
        config.institute, font_size=14, color=palette.muted, align=PP_ALIGN.CENTER, font_name=config.font,
    )
    _set_textbox_text(
        slide, banner_x, banner_y + banner_h + 1.22, banner_w, 0.38,
        config.date, font_size=15, color=palette.text, align=PP_ALIGN.CENTER, font_name=config.font,
    )

    if logo_path is not None and config.cover_logo_pos == "bottom-center":
        _place_picture_fitted(
            slide,
            logo_path,
            height_in=config.cover_logo_height,
            max_width_in=3.0,
            center_x=geom.width / 2.0,
            top_in=banner_y + banner_h + 1.72,
        )

    draw_footline(slide, geom, palette, config, "", "", 1, total_pages)


def _build_outline_slide(
    prs: Presentation,
    geom: SlideGeometry,
    palette: ThemePalette,
    config: DeckConfig,
    sections: list[tuple[str, int]],
    page_num: int,
    total_pages: int,
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    draw_smoothbars_header(slide, geom, palette, sections, -1, -1, has_frametitle=False, font_name=config.font)

    start_y = 1.65
    step_y = 0.82
    circle_d = 0.36
    base_x = 1.45 if geom.width > 11 else 1.05

    for idx, (sec_name, _) in enumerate(sections, start=1):
        y = start_y + (idx - 1) * step_y
        oval = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(base_x),
            Inches(y),
            Inches(circle_d),
            Inches(circle_d),
        )
        oval.fill.solid()
        oval.fill.fore_color.rgb = palette.primary
        oval.line.fill.background()
        tf = oval.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = str(idx)
        _apply_run_font(run, font_name=config.font, font_size=13, color=palette.white, bold=True)

        _set_textbox_text(
            slide, base_x + circle_d + 0.24, y - 0.04, 6.5, 0.44,
            sec_name, font_size=round(20 * config.font_scale, 1), color=palette.primary,
            bold=False, align=PP_ALIGN.LEFT, font_name=config.font,
        )

    draw_footline(slide, geom, palette, config, "", "", page_num, total_pages)


def _build_thanks_slide(
    prs: Presentation,
    geom: SlideGeometry,
    palette: ThemePalette,
    config: DeckConfig,
    sections: list[tuple[str, int]],
    page_num: int,
    total_pages: int,
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    draw_smoothbars_header(slide, geom, palette, sections, -1, -1, has_frametitle=False, font_name=config.font)
    _set_textbox_text(
        slide,
        1.0,
        2.55,
        geom.width - 2.0,
        1.6,
        "Thanks!",
        font_size=54,
        color=palette.text,
        italic=True,
        align=PP_ALIGN.CENTER,
        font_name=SCRIPT_FONT,
    )
    draw_footline(slide, geom, palette, config, "", "", page_num, total_pages)


def _prepare_content_slide(
    prs: Presentation,
    geom: SlideGeometry,
    palette: ThemePalette,
    config: DeckConfig,
    sections: list[tuple[str, int]],
    sec_idx: int,
    dot_idx: int,
    title: str,
    subsection: str,
    subsubsection: str,
    page_num: int,
    total_pages: int,
    logo_path: pathlib.Path | None,
    header_logo_path: pathlib.Path | None,
):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Place watermark/corner logos BEFORE foreground content so watermark stays behind text
    place_content_background_logo(slide, geom, logo_path, config)
    draw_smoothbars_header(slide, geom, palette, sections, sec_idx, dot_idx, has_frametitle=True, font_name=config.font)
    draw_frametitle(
        slide,
        geom,
        palette,
        title,
        header_logo_path,
        config.content_logo_pos,
        config.content_logo_height,
        font_name=config.font,
    )
    draw_footline(slide, geom, palette, config, subsection, subsubsection, page_num, total_pages)
    return slide


def _set_speaker_notes(slide, notes: str | None) -> None:
    if not notes:
        return
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = notes


def _render_custom_slide_body(
    slide,
    spec: dict,
    geom: SlideGeometry,
    palette: ThemePalette,
    *,
    font_name: str = DEFAULT_FONT,
    font_scale: float = 1.0,
) -> None:
    layout = spec.get("layout", "bullets")
    top = geom.content_top + 0.15
    avail_h = geom.content_bottom - top

    def scaled(base_pt: float) -> float:
        return round(base_pt * font_scale, 1)

    if layout == "bullets":
        items = spec.get("items", [])
        _add_bullets(
            slide,
            geom.margin_x,
            top + 0.10,
            geom.content_width,
            avail_h - 0.15,
            items,
            palette,
            font_size=float(spec.get("font_size", scaled(17))),
            space_after=float(spec.get("space_after", 14)),
            font_name=font_name,
        )
    elif layout == "two_column":
        gap = 0.42
        col_w = (geom.content_width - gap) / 2.0
        for idx, side_key in enumerate(("left", "right")):
            col = spec.get(side_key, {})
            x = geom.margin_x + idx * (col_w + gap)
            style = col.get("style", "block")
            _add_block_card(
                slide,
                x,
                top + 0.10,
                col_w,
                min(4.35, avail_h - 0.15),
                col.get("title", ""),
                col.get("items", []),
                palette,
                example_style=(style == "example"),
                font_name=font_name,
                font_scale=font_scale,
            )
    elif layout == "three_column":
        cols = spec.get("columns", [])
        if not cols or len(cols) != 3:
            raise ValueError("three_column 版式必须提供包含 3 项的 columns 列表")
        gap = 0.30
        col_w = (geom.content_width - 2 * gap) / 3.0
        for idx, col in enumerate(cols):
            x = geom.margin_x + idx * (col_w + gap)
            style = col.get("style", "block")
            _add_block_card(
                slide,
                x,
                top + 0.10,
                col_w,
                min(4.50, avail_h - 0.15),
                col.get("title", ""),
                col.get("items", []),
                palette,
                example_style=(style == "example"),
                font_name=font_name,
                font_scale=font_scale,
            )
    elif layout == "table":
        headers = spec.get("headers", [])
        rows = spec.get("rows", [])
        if not headers:
            raise ValueError("table 版式必须提供非空的 headers 字段")
        tbl_h = min(4.2, max(1.6, 0.58 * (len(rows) + 1)))
        tbl_shape = slide.shapes.add_table(
            len(rows) + 1,
            len(headers),
            Inches(geom.margin_x),
            Inches(top + 0.15),
            Inches(geom.content_width),
            Inches(tbl_h),
        )
        table = tbl_shape.table
        col_weights = spec.get("col_widths")
        if col_weights and len(col_weights) == len(headers):
            total_w = float(sum(col_weights))
            if total_w > 0:
                for ci, wt in enumerate(col_weights):
                    table.columns[ci].width = Inches(geom.content_width * (float(wt) / total_w))
        for c, h_text in enumerate(headers):
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = palette.primary
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(h_text)
            _apply_run_font(r, font_name=font_name, font_size=scaled(14), color=palette.white, bold=True)
        highlight_last = bool(spec.get("highlight_last_row", False))
        for r_idx, row_vals in enumerate(rows, start=1):
            is_hi = highlight_last and (r_idx == len(rows))
            bg = palette.border if is_hi else (palette.tint if r_idx % 2 == 1 else palette.white)
            for c_idx, val in enumerate(row_vals):
                if c_idx >= len(headers):
                    break
                cell = table.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER if c_idx == 0 else PP_ALIGN.LEFT
                r = p.add_run()
                r.text = str(val)
                _apply_run_font(
                    r,
                    font_name=font_name,
                    font_size=scaled(13),
                    color=palette.primary if (c_idx == 0 or is_hi) else palette.text,
                    bold=(c_idx == 0 or is_hi),
                )
        caption = spec.get("caption", "")
        if caption:
            _set_textbox_text(
                slide,
                geom.margin_x,
                top + 0.25 + tbl_h,
                geom.content_width,
                0.40,
                caption,
                font_size=scaled(12),
                color=palette.muted,
                align=PP_ALIGN.CENTER,
                font_name=font_name,
            )
    elif layout == "figure":
        img_str = spec.get("image")
        if not img_str:
            raise ValueError("figure 版式必须提供 image 路径")
        img_path = _validate_logo_path(img_str)
        assert img_path is not None
        items = spec.get("items", [])
        caption = spec.get("caption", "")
        cap_h = 0.38 if caption else 0.0
        if items:
            # Left image + right bullet commentary
            img_ratio = max(0.30, min(0.70, float(spec.get("image_ratio", 0.56))))
            img_w = geom.content_width * img_ratio
            text_w = geom.content_width - img_w - 0.38
            _place_picture_fitted(
                slide,
                img_path,
                height_in=avail_h - cap_h - 0.20,
                max_width_in=img_w,
                center_x=geom.margin_x + img_w / 2.0,
                center_y=top + (avail_h - cap_h) / 2.0,
            )
            if caption:
                _set_textbox_text(
                    slide,
                    geom.margin_x,
                    geom.content_bottom - cap_h,
                    img_w,
                    cap_h,
                    caption,
                    font_size=scaled(11.5),
                    color=palette.muted,
                    align=PP_ALIGN.CENTER,
                    font_name=font_name,
                )
            _add_bullets(
                slide,
                geom.margin_x + img_w + 0.38,
                top + 0.18,
                text_w,
                avail_h - 0.25,
                items,
                palette,
                font_size=float(spec.get("font_size", scaled(15))),
                space_after=12,
                font_name=font_name,
            )
        else:
            _place_picture_fitted(
                slide,
                img_path,
                height_in=avail_h - cap_h - 0.20,
                max_width_in=geom.content_width,
                center_x=geom.width / 2.0,
                center_y=top + (avail_h - cap_h) / 2.0,
            )
            if caption:
                _set_textbox_text(
                    slide,
                    geom.margin_x,
                    geom.content_bottom - cap_h,
                    geom.content_width,
                    cap_h,
                    caption,
                    font_size=scaled(12),
                    color=palette.muted,
                    align=PP_ALIGN.CENTER,
                    font_name=font_name,
                )
    elif layout == "figure_top":
        img_str = spec.get("image")
        if not img_str:
            raise ValueError("figure_top 版式必须提供 image 路径")
        img_path = _validate_logo_path(img_str)
        assert img_path is not None
        items = spec.get("items", [])
        columns = spec.get("columns", [])
        caption = spec.get("caption", "")
        has_bottom = bool(items or columns)
        img_ratio = max(0.35, min(0.75, float(spec.get("image_ratio", 0.54 if has_bottom else 0.86))))
        img_h = avail_h * img_ratio
        _place_picture_fitted(
            slide,
            img_path,
            height_in=img_h - 0.10,
            max_width_in=geom.content_width,
            center_x=geom.width / 2.0,
            center_y=top + img_h / 2.0,
        )
        cur_y = top + img_h + 0.06
        if caption:
            cap_h = 0.34
            _set_textbox_text(
                slide,
                geom.margin_x,
                cur_y,
                geom.content_width,
                cap_h,
                caption,
                font_size=scaled(11.5),
                color=palette.muted,
                align=PP_ALIGN.CENTER,
                font_name=font_name,
            )
            cur_y += cap_h + 0.06
        rem_h = max(0.8, geom.content_bottom - cur_y)
        if columns:
            gap = 0.30
            col_w = (geom.content_width - gap * (len(columns) - 1)) / len(columns)
            for idx, col in enumerate(columns):
                cx = geom.margin_x + idx * (col_w + gap)
                style = col.get("style", "example")
                _add_block_card(
                    slide,
                    cx,
                    cur_y,
                    col_w,
                    rem_h,
                    col.get("title", ""),
                    col.get("items", []),
                    palette,
                    example_style=(style == "example"),
                    font_name=font_name,
                    font_scale=font_scale,
                )
        elif items:
            _add_bullets(
                slide,
                geom.margin_x,
                cur_y + 0.04,
                geom.content_width,
                rem_h - 0.04,
                items,
                palette,
                font_size=float(spec.get("font_size", scaled(14.5))),
                space_after=8,
                font_name=font_name,
            )
    elif layout == "dual_figure":
        left_str = spec.get("left_image")
        right_str = spec.get("right_image")
        if not left_str or not right_str:
            raise ValueError("dual_figure 版式必须提供 left_image 与 right_image 路径")
        left_path = _validate_logo_path(left_str)
        right_path = _validate_logo_path(right_str)
        assert left_path is not None and right_path is not None
        items = spec.get("items", [])
        caption = spec.get("caption", "")
        left_cap = spec.get("left_caption", "")
        right_cap = spec.get("right_caption", "")
        sub_cap_h = 0.34 if (left_cap or right_cap) else 0.0
        bottom_h = (1.35 if items else (0.44 if caption else 0.0))
        fig_h = max(2.2, avail_h - sub_cap_h - bottom_h - 0.16)
        split = max(0.32, min(0.68, float(spec.get("split_ratio", 0.50))))
        gap = 0.30
        lw = (geom.content_width - gap) * split
        rw = geom.content_width - gap - lw
        rx = geom.margin_x + lw + gap
        _place_picture_fitted(
            slide,
            left_path,
            height_in=fig_h - 0.08,
            max_width_in=lw,
            center_x=geom.margin_x + lw / 2.0,
            center_y=top + fig_h / 2.0,
        )
        _place_picture_fitted(
            slide,
            right_path,
            height_in=fig_h - 0.08,
            max_width_in=rw,
            center_x=rx + rw / 2.0,
            center_y=top + fig_h / 2.0,
        )
        cur_y = top + fig_h + 0.04
        if sub_cap_h > 0:
            if left_cap:
                _set_textbox_text(
                    slide, geom.margin_x, cur_y, lw, sub_cap_h, left_cap,
                    font_size=scaled(11.5), color=palette.muted, align=PP_ALIGN.CENTER, font_name=font_name,
                )
            if right_cap:
                _set_textbox_text(
                    slide, rx, cur_y, rw, sub_cap_h, right_cap,
                    font_size=scaled(11.5), color=palette.muted, align=PP_ALIGN.CENTER, font_name=font_name,
                )
            cur_y += sub_cap_h + 0.06
        if items:
            _add_bullets(
                slide,
                geom.margin_x,
                cur_y + 0.02,
                geom.content_width,
                max(0.8, geom.content_bottom - cur_y),
                items,
                palette,
                font_size=float(spec.get("font_size", scaled(14))),
                space_after=6,
                font_name=font_name,
            )
        elif caption:
            _set_textbox_text(
                slide,
                geom.margin_x,
                geom.content_bottom - bottom_h,
                geom.content_width,
                bottom_h,
                caption,
                font_size=scaled(12.5),
                color=palette.primary,
                bold=True,
                align=PP_ALIGN.CENTER,
                font_name=font_name,
            )
    elif layout == "code":
        lead = spec.get("lead", "")
        code_top = top + (0.65 if lead else 0.15)
        if lead:
            _set_textbox_text(
                slide,
                geom.margin_x,
                top + 0.05,
                geom.content_width,
                0.50,
                lead,
                font_size=scaled(15),
                color=palette.text,
                align=PP_ALIGN.LEFT,
                font_name=font_name,
            )
        code_h = max(1.8, geom.content_bottom - code_top - 0.20)
        _add_rect(slide, geom.margin_x, code_top, geom.content_width, code_h, RGBColor(0xF6, 0xF8, 0xFC), border=palette.border)
        _add_rect(slide, geom.margin_x, code_top, 0.08, code_h, palette.primary)
        _set_textbox_text(
            slide,
            geom.margin_x + 0.24,
            code_top + 0.14,
            geom.content_width - 0.36,
            code_h - 0.28,
            spec.get("code", ""),
            font_size=float(spec.get("font_size", scaled(12.5))),
            color=palette.text,
            align=PP_ALIGN.LEFT,
            anchor=MSO_ANCHOR.MIDDLE,
            font_name=MONO_FONT,
        )
    else:
        raise ValueError(
            f"未知自定义页版式：{layout!r}（支持 bullets / two_column / three_column / table / figure / figure_top / dual_figure / code）"
        )


def _build_from_slides_spec(
    prs: Presentation,
    geom: SlideGeometry,
    palette: ThemePalette,
    config: DeckConfig,
    logo_path: pathlib.Path | None,
    header_logo_path: pathlib.Path | None,
) -> Presentation:
    spec = config.slides_spec or {}
    raw_sections = spec.get("sections", [])
    include_cover = bool(spec.get("include_cover", True))
    include_outline = bool(spec.get("include_outline", True))
    include_thanks = bool(spec.get("include_thanks", True))

    sections = [(s.get("name", f"章节 {i+1}"), len(s.get("slides", []))) for i, s in enumerate(raw_sections)]
    content_count = sum(cnt for _, cnt in sections)
    total_pages = (1 if include_cover else 0) + (1 if include_outline else 0) + content_count + (1 if include_thanks else 0)

    page_num = 1
    if include_cover:
        _build_cover_slide(prs, geom, palette, config, sections, logo_path, total_pages)
        _set_speaker_notes(prs.slides[-1], spec.get("cover_notes"))
        page_num += 1

    if include_outline:
        _build_outline_slide(prs, geom, palette, config, sections, page_num, total_pages)
        _set_speaker_notes(prs.slides[-1], spec.get("outline_notes"))
        page_num += 1

    for sec_idx, sec in enumerate(raw_sections):
        for dot_idx, slide_spec in enumerate(sec.get("slides", [])):
            slide = _prepare_content_slide(
                prs,
                geom,
                palette,
                config,
                sections,
                sec_idx,
                dot_idx,
                slide_spec.get("title", ""),
                slide_spec.get("subsection", ""),
                slide_spec.get("subsubsection", ""),
                page_num,
                total_pages,
                logo_path,
                header_logo_path,
            )
            _render_custom_slide_body(
                slide,
                slide_spec,
                geom,
                palette,
                font_name=config.font,
                font_scale=config.font_scale,
            )
            _set_speaker_notes(slide, slide_spec.get("notes"))
            page_num += 1

    if include_thanks:
        _build_thanks_slide(prs, geom, palette, config, sections, page_num, total_pages)
        thanks_text = spec.get("thanks_text")
        if thanks_text:
            for sh in prs.slides[-1].shapes:
                if sh.has_text_frame and sh.text_frame.text == "Thanks!":
                    sh.text_frame.paragraphs[0].runs[0].text = thanks_text
        _set_speaker_notes(prs.slides[-1], spec.get("thanks_notes"))

    return prs


def build_presentation(config: DeckConfig) -> Presentation:
    palette = resolve_palette(
        theme=config.theme,
        depth=config.depth,
        custom_color=config.custom_color,
    )
    geom = get_geometry(config.aspect_ratio)
    logo_path = _validate_logo_path(config.logo)
    header_logo_path = _validate_logo_path(config.header_logo) if config.header_logo else logo_path

    prs = Presentation()
    prs.slide_width = Inches(geom.width)
    prs.slide_height = Inches(geom.height)

    # Set clean white Slide Master background so newly added slides inherit crisp canvas
    master_bg = prs.slide_master.background.fill
    master_bg.solid()
    master_bg.fore_color.rgb = palette.white

    if config.slides_spec is not None:
        return _build_from_slides_spec(prs, geom, palette, config, logo_path, header_logo_path)

    if config.mode == "starter":
        sections = [("示例章节", 1)]
        total_pages = 4
        _build_cover_slide(prs, geom, palette, config, sections, logo_path, total_pages)
        _build_outline_slide(prs, geom, palette, config, sections, 2, total_pages)
        s = _prepare_content_slide(
            prs, geom, palette, config, sections, 0, 0,
            "示例页面", "1. 快速开始", "", 3, total_pages, logo_path, header_logo_path,
        )
        _add_bullets(
            s, geom.margin_x, geom.content_top + 0.35, geom.content_width, 4.0,
            [
                "默认 16:9 宽屏与午夜蓝（blue / standard）主题，支持一键切换 4:3",
                "内置 7 色系 × 3 深度档位与任意自定义色（与 LaTeX / Typst 完全一致）",
                "支持配置学校/组织 Logo，封面 7 种位置与正文 6 种位置自由组合",
            ],
            palette,
            font_size=18,
            space_after=16,
        )
        _build_thanks_slide(prs, geom, palette, config, sections, 4, total_pages)
        return prs

    # Full demo mode (8 slides total)
    sections = [
        ("课题背景", 1),
        ("研究内容", 3),
        ("计划进度", 1),
    ]
    total_pages = 8

    # Slide 1: Cover
    _build_cover_slide(prs, geom, palette, config, sections, logo_path, total_pages)

    # Slide 2: Outline / TOC
    _build_outline_slide(prs, geom, palette, config, sections, 2, total_pages)

    # Slide 3: Section 0, Dot 0 - Overview Bullets
    s3 = _prepare_content_slide(
        prs, geom, palette, config, sections, 0, 0,
        "Mengmm 多格式模板概览", "", "", 3, total_pages, logo_path, header_logo_path,
    )
    _add_bullets(
        s3, geom.margin_x, geom.content_top + 0.30, geom.content_width, 4.4,
        [
            "三端统一设计：latex/（Beamer）、typst/（纯原生）、pptx/（PowerPoint）",
            "复刻经典 Mengmm 视觉：顶部 smoothbars 圆点进度、深色标题栏、双行页脚",
            "7 大色系（蓝/红/紫/黑/棕/绿/青）× 3 档深浅（light/standard/deep）+ 自定义色",
            "可选学校/组织 Logo：不填则完全隐藏，填路径后支持封面 7 种与正文 6 种位置",
        ],
        palette,
        font_size=17,
        space_after=16,
    )

    # Slide 4: Section 1, Dot 0 - Two-Column Block Cards
    s4 = _prepare_content_slide(
        prs, geom, palette, config, sections, 1, 0,
        "多主题色与灵活 Logo 配置", "1. 主题扩展", "a. 配色与角标", 4, total_pages, logo_path, header_logo_path,
    )
    gap = 0.45
    card_w = (geom.content_width - gap) / 2.0
    card_h = 4.25
    card_y = geom.content_top + 0.30
    _add_block_card(
        s4, geom.margin_x, card_y, card_w, card_h,
        "7 色系 × 3 深度档位",
        [
            "色系：blue / red / purple / black / brown / green / teal",
            "深度：light（明快）、standard（标准）、deep（深沉）",
            "自动按 100% / 75% / 50% 派生三层结构深浅",
            "可通过 --custom-color #RRGGBB 指定任意品牌色",
        ],
        palette,
    )
    _add_block_card(
        s4, geom.margin_x + card_w + gap, card_y, card_w, card_h,
        "学校 / 组织 Logo 位置",
        [
            "封面 7 种：bottom-center / top-center / 四角 / none",
            "正文 6 种：header-right / top-right / 底角 / watermark / none",
            "header-logo 可单独指定深色标题栏专用反白校徽",
            "watermark 使用 DrawingML 原生透明度渲染",
        ],
        palette,
    )

    # Slide 5: Section 1, Dot 1 - Styled Academic Table
    s5 = _prepare_content_slide(
        prs, geom, palette, config, sections, 1, 1,
        "三端模板对比与选型建议", "2. 排版示例", "", 5, total_pages, logo_path, header_logo_path,
    )
    rows, cols_cnt = 5, 4
    tbl_h = 3.65
    tbl_shape = s5.shapes.add_table(
        rows, cols_cnt,
        Inches(geom.margin_x), Inches(geom.content_top + 0.45),
        Inches(geom.content_width), Inches(tbl_h),
    )
    table = tbl_shape.table
    headers = ["维度", "LaTeX Beamer", "Typst", "PowerPoint (.pptx)"]
    data = [
        ["编译 / 编辑方式", "XeLaTeX / Overleaf", "原生 CLI / Web App", "PowerPoint / WPS / Keynote"],
        ["公式与引用", "极强（学术论文原生）", "极强（现代语法、秒级编译）", "支持基础公式与自由排版"],
        ["多人协作修改", "Git 文本协作", "Git 文本协作", "直接拖放编辑，非技术友好"],
        ["主题与 Logo", "Mengmm.sty 宏配置", "mengmm.typ 参数配置", "预置母版 + Python 一键生成"],
    ]
    for c, h_text in enumerate(headers):
        cell = table.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = palette.primary
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h_text
        r.font.name = DEFAULT_FONT
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = palette.white

    for r_idx, row_vals in enumerate(data, start=1):
        bg = palette.tint if r_idx % 2 == 1 else palette.white
        for c_idx, val in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_idx == 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            r.font.name = DEFAULT_FONT
            r.font.size = Pt(13)
            r.font.bold = c_idx == 0
            r.font.color.rgb = palette.primary if c_idx == 0 else palette.text

    # Slide 6: Section 1, Dot 2 - Example Block & CLI Snippet
    s6 = _prepare_content_slide(
        prs, geom, palette, config, sections, 1, 2,
        "命令行一键定制示例", "2. 排版示例", "", 6, total_pages, logo_path, header_logo_path,
    )
    _add_block_card(
        s6, geom.margin_x, geom.content_top + 0.15, geom.content_width, 1.9,
        "示例块（对应 Beamer exampleblock）",
        [
            "直接打开 mengmm_16x9.pptx 或 mengmm_4x3.pptx 即可编辑内容；",
            "如需切换色系或批量注入学校/组织 Logo，可运行下方命令一键重生成：",
        ],
        palette,
        example_style=True,
    )
    code_y = geom.content_top + 2.15
    code_h = 2.15
    _add_rect(s6, geom.margin_x, code_y, geom.content_width, code_h, RGBColor(0xF6, 0xF8, 0xFC), border=palette.border)
    _add_rect(s6, geom.margin_x, code_y, 0.08, code_h, palette.primary)
    snippet = (
        "python3 generate_mengmm.py \\\n"
        "  --theme red --depth deep --aspect-ratio 16-9 \\\n"
        "  --logo ../assets/logos/school.png \\\n"
        "  --header-logo ../assets/logos/school_white.png \\\n"
        "  --cover-logo-pos top-right --content-logo-pos header-right \\\n"
        "  --output custom_slides.pptx"
    )
    _set_textbox_text(
        s6, geom.margin_x + 0.24, code_y + 0.14, geom.content_width - 0.36, code_h - 0.28,
        snippet, font_size=12.5, color=palette.text, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE, font_name=MONO_FONT,
    )

    # Slide 7: Section 2, Dot 0 - Schedule
    s7 = _prepare_content_slide(
        prs, geom, palette, config, sections, 2, 0,
        "计划进度", "", "", 7, total_pages, logo_path, header_logo_path,
    )
    _add_bullets(
        s7, geom.margin_x, geom.content_top + 0.45, geom.content_width, 4.0,
        [
            "一月：完成文献调研与基线复现",
            "二月：搭建实验框架并对比多种方法性能",
            "三、四月：整理实验结果，使用 Mengmm 模板制作中期与答辩幻灯片",
            "五月：撰写毕业论文与项目总结文档",
        ],
        palette,
        font_size=18,
        space_after=18,
    )

    # Slide 8: Thanks
    _build_thanks_slide(prs, geom, palette, config, sections, 8, total_pages)
    return prs
