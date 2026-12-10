"""Mengmm PPTX slide geometry, chrome renderers, logo placement, and deck builders."""

from __future__ import annotations

import datetime
import pathlib
import re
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
    subtitle2: str = ""
    subtitle3: str = ""
    subtitle4: str = ""
    subtitle5: str = ""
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
    min_font_size: float | None = None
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
        if self.min_font_size is not None and not (8.0 <= self.min_font_size <= 40.0):
            raise ValueError(f"min_font_size 应在 8.0 ~ 40.0 之间，收到：{self.min_font_size}")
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
    margin_x: float = 0.48

    @property
    def foot_h(self) -> float:
        return self.foot_row_h * 2

    @property
    def content_top(self) -> float:
        return self.topbar_h + self.frametitle_h + 0.22

    @property
    def content_bottom(self) -> float:
        return self.height - self.foot_h - 0.18

    @property
    def content_width(self) -> float:
        return self.width - self.margin_x * 2


def get_geometry(aspect_ratio: str) -> SlideGeometry:
    if aspect_ratio == "16-9":
        return SlideGeometry(width=13.333, height=7.5, margin_x=0.48)
    if aspect_ratio == "4-3":
        return SlideGeometry(width=10.0, height=7.5, margin_x=0.45)
    raise ValueError(f"不支持的画幅：{aspect_ratio!r}")


def _validate_logo_path(path_str: str | None) -> pathlib.Path | None:
    if not path_str:
        return None
    p = pathlib.Path(path_str)
    if not p.is_file():
        raise FileNotFoundError(f"找不到 Logo 文件：{p}")
    return p


def _clear_shadow(shape) -> None:
    """Disable default theme drop shadows for crisp flat Beamer aesthetics in PowerPoint & LibreOffice."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:effectLst")):
        spPr.remove(old)
    etree.SubElement(spPr, qn("a:effectLst"))
    style = shape._element.find(qn("p:style"))
    if style is not None:
        effect_ref = style.find(qn("a:effectRef"))
        if effect_ref is not None:
            effect_ref.set("idx", "0")


def _set_cell_borders(
    cell,
    *,
    top: tuple[float, RGBColor] | None = None,
    bottom: tuple[float, RGBColor] | None = None,
    left: tuple[float, RGBColor] | None = None,
    right: tuple[float, RGBColor] | None = None,
) -> None:
    """Explicitly configure OOXML cell borders (for crisp booktabs three-line academic tables)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for tag, spec in (("a:lnL", left), ("a:lnR", right), ("a:lnT", top), ("a:lnB", bottom)):
        for old in tcPr.findall(qn(tag)):
            tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(tag))
        if spec is None:
            ln.set("w", "0")
            etree.SubElement(ln, qn("a:noFill"))
        else:
            width_pt, rgb = spec
            ln.set("w", str(int(round(width_pt * 12700))))
            ln.set("cap", "flat")
            ln.set("cmpd", "sng")
            solid = etree.SubElement(ln, qn("a:solidFill"))
            clr = etree.SubElement(solid, qn("a:srgbClr"))
            clr.set("val", f"{rgb[0]:02X}{rgb[1]:02X}{rgb[2]:02X}")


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
    _clear_shadow(shape)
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


def _fitted_image_height(img_path: pathlib.Path, max_height_in: float, max_width_in: float) -> float:
    """Return the actual rendered height (inches) of an image fitted within (max_width_in, max_height_in)."""
    with Image.open(img_path) as im:
        w_px, h_px = im.size
    aspect = (w_px / h_px) if h_px else 1.0
    h = max_height_in
    w = h * aspect
    if w > max_width_in:
        w = max_width_in
        h = w / aspect
    return h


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
            _clear_shadow(oval)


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
    font_size: float = 20.0,
) -> None:
    top = geom.topbar_h
    _add_rect(slide, 0, top, geom.width, geom.frametitle_h, palette.primary)
    _add_rect(slide, 0, top + geom.frametitle_h, geom.width, 0.028, palette.secondary)

    show_header_logo = content_logo_pos == "header-right" and header_logo_path is not None
    title_w = geom.width - (2.4 if show_header_logo else 0.7)
    _set_textbox_text(
        slide,
        0.35,
        top + 0.03,
        title_w,
        geom.frametitle_h - 0.06,
        title,
        font_size=font_size,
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


def _resolve_size(base_pt: float, font_scale: float = 1.0, min_font_size: float | None = None) -> float:
    sz = round(base_pt * font_scale, 1)
    if min_font_size is not None:
        return max(min_font_size, sz)
    return sz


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
    min_font_size: float | None = None,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    bullet_sz = max(min_font_size, font_size - 2) if min_font_size is not None else max(10, font_size - 3)
    for idx, text in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after if idx < len(items) - 1 else 0)
        bullet = p.add_run()
        bullet.text = "•  "
        _apply_run_font(
            bullet,
            font_name=font_name,
            font_size=bullet_sz,
            color=palette.primary,
            bold=True,
        )

        # Support lightweight inline **bold** spans
        parts = re.split(r"(\*\*[^*]+\*\*)", str(text))
        for part in parts:
            if not part:
                continue
            is_bold = part.startswith("**") and part.endswith("**") and len(part) > 4
            run = p.add_run()
            run.text = part[2:-2] if is_bold else part
            _apply_run_font(
                run,
                font_name=font_name,
                font_size=font_size,
                color=palette.text,
                bold=is_bold,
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
    min_font_size: float | None = None,
) -> None:
    if example_style:
        body_sz = _resolve_size(14, font_scale, min_font_size)
        title_sz = max(body_sz, _resolve_size(16, font_scale, min_font_size))
        hdr_h = max(0.40, title_sz / 72.0 * 1.48)
        _set_textbox_text(
            slide, left, top, width, hdr_h, title,
            font_size=title_sz, color=palette.primary, bold=True, align=PP_ALIGN.LEFT, font_name=font_name,
        )
        _add_bullets(
            slide, left + 0.08, top + hdr_h + 0.04, width - 0.12, max(0.4, height - hdr_h - 0.06),
            items, palette, font_size=body_sz, space_after=6 if body_sz >= 22 else 8,
            font_name=font_name, min_font_size=min_font_size,
        )
    else:
        body_sz = _resolve_size(13.5, font_scale, min_font_size)
        title_sz = max(body_sz, _resolve_size(15, font_scale, min_font_size))
        hdr_h = max(0.42, title_sz / 72.0 * 1.58)
        _add_rect(slide, left, top, width, height, palette.tint, border=palette.border)
        _add_rect(slide, left, top, width, hdr_h, palette.primary)
        _set_textbox_text(
            slide, left + 0.12, top, width - 0.22, hdr_h, title,
            font_size=title_sz, color=palette.white, bold=True, align=PP_ALIGN.LEFT, font_name=font_name,
        )
        _add_bullets(
            slide, left + 0.10, top + hdr_h + 0.10, width - 0.18, max(0.4, height - hdr_h - 0.14),
            items, palette, font_size=body_sz, space_after=6 if body_sz >= 22 else 8,
            font_name=font_name, min_font_size=min_font_size,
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

    banner_x = 0.72 if geom.width > 11 else 0.55
    banner_w = geom.width - banner_x * 2

    extra_subs = [
        (val, base_sz)
        for val, base_sz in (
            (config.subtitle2, 15.0),
            (config.subtitle3, 14.0),
            (config.subtitle4, 13.5),
            (config.subtitle5, 13.5),
        )
        if val and val.strip()
    ]
    # Keep cover subtitle hierarchy refined even when min_font_size is high (e.g. 24pt)
    title_sz = max(_resolve_size(30, config.font_scale, config.min_font_size), (config.min_font_size + 8.0) if config.min_font_size else 30.0)
    if config.min_font_size is not None:
        sub1_sz = max(round(18 * config.font_scale, 1), round(config.min_font_size * 0.85, 1))
        sub_extra_sizes = [
            max(round(bsz * config.font_scale, 1), round(config.min_font_size * (0.72 if idx == 0 else 0.67), 1))
            for idx, (_, bsz) in enumerate(extra_subs)
        ]
    else:
        sub1_sz = round(18 * config.font_scale, 1)
        sub_extra_sizes = [round(bsz * config.font_scale, 1) for _, bsz in extra_subs]
    author_sz = _resolve_size(18, config.font_scale, config.min_font_size)
    inst_sz = _resolve_size(14, config.font_scale, config.min_font_size)
    date_sz = _resolve_size(15, config.font_scale, config.min_font_size)

    def _est_banner_lines(txt: str, f_pt: float, box_w: float) -> int:
        if not txt:
            return 0
        eff_len = sum(1.05 if ord(ch) > 127 else 0.54 for ch in txt)
        cpl = max(10.0, ((box_w - 0.16) * 72.0) / max(10.0, f_pt))
        return max(1, int(-(-eff_len // cpl)))

    inner_w = banner_w - 0.6
    title_lines = _est_banner_lines(config.title, title_sz, inner_w)
    title_h = max(0.62, title_lines * (title_sz * 1.25 / 72.0) + 0.10)
    sub1_lines = _est_banner_lines(config.subtitle, sub1_sz, inner_w) if config.subtitle else 0
    sub1_h = max(0.42, sub1_lines * (sub1_sz * 1.25 / 72.0) + 0.08) if config.subtitle else 0.0
    extra_hs = [
        max(0.34, _est_banner_lines(val, s, inner_w) * (s * 1.25 / 72.0) + 0.06)
        for (val, _), s in zip(extra_subs, sub_extra_sizes)
    ]
    banner_h = 0.20 + title_h + (0.06 + sub1_h if sub1_h else 0.0) + (0.08 + sum(h + 0.03 for h in extra_hs) if extra_hs else 0.0) + 0.18
    banner_h = max(1.65, banner_h)

    below_items = []
    if config.author:
        below_items.append((config.author, author_sz, palette.text))
    if config.institute:
        below_items.append((config.institute, inst_sz, palette.muted))
    if config.date:
        below_items.append((config.date, date_sz, palette.text))
    below_total_h = sum(max(0.38, sz / 72.0 * 1.55) + 0.10 for _, sz, _ in below_items)
    content_center_y = (geom.topbar_h + (geom.height - geom.foot_h)) / 2.0
    total_stack_h = banner_h + 0.36 + below_total_h
    banner_y = max(geom.topbar_h + 0.45, content_center_y - total_stack_h / 2.0)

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
    cur_y = banner_y + 0.22
    _set_textbox_text(
        slide, banner_x + 0.3, cur_y, banner_w - 0.6, title_h,
        config.title, font_size=title_sz, color=palette.white, bold=True, align=PP_ALIGN.CENTER, font_name=config.font,
    )
    cur_y += title_h
    if config.subtitle:
        cur_y += 0.06
        _set_textbox_text(
            slide, banner_x + 0.3, cur_y, banner_w - 0.6, sub1_h,
            config.subtitle, font_size=sub1_sz, color=palette.white, align=PP_ALIGN.CENTER, font_name=config.font,
        )
        cur_y += sub1_h
    if extra_subs:
        cur_y += 0.10
        soft_white = RGBColor(0xDC, 0xE2, 0xF5)
        for (val, _), s_sz, h in zip(extra_subs, sub_extra_sizes, extra_hs):
            _set_textbox_text(
                slide, banner_x + 0.3, cur_y, banner_w - 0.6, h,
                val, font_size=s_sz, color=soft_white, align=PP_ALIGN.CENTER, font_name=config.font,
            )
            cur_y += h + 0.04

    # Author, institute (optional), date
    meta_y = banner_y + banner_h + 0.36
    for text_val, m_sz, m_col in below_items:
        row_h = max(0.38, m_sz / 72.0 * 1.55)
        _set_textbox_text(
            slide, banner_x, meta_y, banner_w, row_h,
            text_val, font_size=m_sz, color=m_col, align=PP_ALIGN.CENTER, font_name=config.font,
        )
        meta_y += row_h + 0.10

    if logo_path is not None and config.cover_logo_pos == "bottom-center":
        _place_picture_fitted(
            slide,
            logo_path,
            height_in=config.cover_logo_height,
            max_width_in=3.0,
            center_x=geom.width / 2.0,
            top_in=meta_y + 0.12,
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
    *,
    outline_title: str = "",
) -> None:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    has_title = bool(outline_title)
    draw_smoothbars_header(slide, geom, palette, sections, -1, -1, has_frametitle=has_title, font_name=config.font)
    if has_title:
        title_sz = max(20.0, _resolve_size(20.0, config.font_scale, (config.min_font_size + 4.0) if config.min_font_size else None))
        draw_frametitle(slide, geom, palette, outline_title, None, "none", 0.0, font_name=config.font, font_size=title_sz)

    item_sz = _resolve_size(20, config.font_scale, config.min_font_size)
    num_sz = _resolve_size(13, config.font_scale, config.min_font_size)
    circle_d = max(0.38, num_sz / 72.0 * 1.45)
    row_h = max(0.46, item_sz / 72.0 * 1.50)

    top_bound = (geom.content_top + 0.25) if has_title else 1.45
    bot_bound = geom.content_bottom - 0.15
    n_sec = max(1, len(sections))
    avail_span = bot_bound - top_bound
    step_y = min(0.86, max(row_h + 0.12, avail_span / n_sec))
    total_h = (n_sec - 1) * step_y + row_h
    start_y = top_bound + max(0.0, (avail_span - total_h) / 2.0)
    base_x = 1.45 if geom.width > 11 else 1.05

    for idx, (sec_name, _) in enumerate(sections, start=1):
        y = start_y + (idx - 1) * step_y
        oval = slide.shapes.add_shape(
            MSO_SHAPE.OVAL,
            Inches(base_x),
            Inches(y + (row_h - circle_d) / 2.0),
            Inches(circle_d),
            Inches(circle_d),
        )
        oval.fill.solid()
        oval.fill.fore_color.rgb = palette.primary
        oval.line.fill.background()
        _clear_shadow(oval)
        tf = oval.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.02)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        run = p.add_run()
        run.text = str(idx)
        _apply_run_font(run, font_name=config.font, font_size=num_sz, color=palette.white, bold=True)

        _set_textbox_text(
            slide, base_x + circle_d + 0.26, y, geom.width - base_x - circle_d - 1.2, row_h,
            sec_name, font_size=item_sz, color=palette.primary,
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
    title_sz = max(
        20.0,
        _resolve_size(20.0, config.font_scale, (config.min_font_size + 4.0) if config.min_font_size else None),
    )
    draw_frametitle(
        slide,
        geom,
        palette,
        title,
        header_logo_path,
        config.content_logo_pos,
        config.content_logo_height,
        font_name=config.font,
        font_size=title_sz,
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
    min_font_size: float | None = None,
) -> None:
    layout = spec.get("layout", "bullets")
    top = geom.content_top + 0.10
    avail_h = geom.content_bottom - top

    def scaled(base_pt: float) -> float:
        return _resolve_size(base_pt, font_scale, min_font_size)

    def est_lines_h(items_list: list[str], f_pt: float, box_w: float, sp_after: float) -> float:
        if not items_list:
            return 0.0
        # box_w is the textbox width in inches; subtract left+right internal margins (0.08in)
        usable_pt = max(72.0, (box_w - 0.08) * 72.0) * 0.96
        total_lines = 0
        for it in items_list:
            clean = str(it).replace("**", "")
            bullet_pt = 1.05 * f_pt
            # Tokenize into CJK chars, spaces, and ASCII words to mirror real word wrapping
            tokens: list[str] = []
            buf = ""
            for ch in clean:
                if ord(ch) > 127:
                    if buf:
                        tokens.append(buf)
                        buf = ""
                    tokens.append(ch)
                elif ch == " ":
                    if buf:
                        tokens.append(buf)
                        buf = ""
                    tokens.append(" ")
                else:
                    buf += ch
            if buf:
                tokens.append(buf)
            lines = 1
            cur = bullet_pt
            for tok in tokens:
                if len(tok) == 1 and ord(tok) > 127:
                    w = 1.02 * f_pt
                elif tok == " ":
                    w = 0.30 * f_pt
                else:
                    w = sum((0.64 if c.isupper() else 0.54) for c in tok) * f_pt
                if cur + w > usable_pt and cur > bullet_pt:
                    lines += 1
                    cur = w if tok != " " else 0.0
                else:
                    cur += w
            total_lines += lines
        line_h = (f_pt * 1.28) / 72.0
        gaps_h = max(0, len(items_list) - 1) * (sp_after / 72.0)
        return total_lines * line_h + gaps_h + 0.08

    def est_card_h(col_dict: dict, card_w: float) -> float:
        is_ex = col_dict.get("style", "block") == "example"
        b_sz = scaled(14 if is_ex else 13.5)
        t_sz = max(b_sz, scaled(16 if is_ex else 15))
        hdr_h = max(0.40 if is_ex else 0.42, t_sz / 72.0 * (1.48 if is_ex else 1.58))
        inner_w = card_w - (0.12 if is_ex else 0.18)
        sp_a = 6 if b_sz >= 22 else 8
        body_chrome = 0.08 if is_ex else 0.22
        return hdr_h + est_lines_h(col_dict.get("items", []), b_sz, inner_w, sp_a) + body_chrome

    if layout == "bullets":
        items = spec.get("items", [])
        f_sz = float(spec.get("font_size", scaled(17)))
        if min_font_size is not None:
            f_sz = max(min_font_size, f_sz)
        sp_a = float(spec.get("space_after", 10 if f_sz >= 22 else 14))
        bullets_h = est_lines_h(items, f_sz, geom.content_width, sp_a)
        b_top = top + max(0.10, (avail_h - bullets_h) / 2.0)
        _add_bullets(
            slide,
            geom.margin_x,
            b_top,
            geom.content_width,
            max(0.8, geom.content_bottom - b_top),
            items,
            palette,
            font_size=f_sz,
            space_after=sp_a,
            font_name=font_name,
            min_font_size=min_font_size,
        )
    elif layout == "two_column":
        gap = 0.32
        col_w = (geom.content_width - gap) / 2.0
        left_col = spec.get("left", {})
        right_col = spec.get("right", {})
        if left_col.get("cards") or right_col.get("cards"):
            sub_gap = 0.28
            # Compute tight uniform height across all stacked cards
            all_cards = (left_col.get("cards") or []) + (right_col.get("cards") or [])
            max_n = max(len(left_col.get("cards") or [1]), len(right_col.get("cards") or [1]))
            need_sub = max((est_card_h(c, col_w) for c in all_cards), default=1.6)
            max_sub = (avail_h - 0.12 - sub_gap * (max_n - 1)) / max_n
            sub_h = min(max_sub, max(1.25, need_sub))
            total_stack = sub_h * max_n + sub_gap * (max_n - 1)
            start_y = top + max(0.06, (avail_h - total_stack) / 2.0)
            for idx, col in enumerate((left_col, right_col)):
                x = geom.margin_x + idx * (col_w + gap)
                for ci, sc in enumerate(col.get("cards", [])):
                    _add_block_card(
                        slide,
                        x,
                        start_y + ci * (sub_h + sub_gap),
                        col_w,
                        sub_h,
                        sc.get("title", ""),
                        sc.get("items", []),
                        palette,
                        example_style=(sc.get("style", "block") == "example"),
                        font_name=font_name,
                        font_scale=font_scale,
                        min_font_size=min_font_size,
                    )
        else:
            need_h = max(est_card_h(left_col, col_w), est_card_h(right_col, col_w))
            card_h = min(avail_h - 0.12, max(1.45, need_h))
            start_y = top + max(0.06, (avail_h - card_h) / 2.0)
            for idx, col in enumerate((left_col, right_col)):
                x = geom.margin_x + idx * (col_w + gap)
                style = col.get("style", "block")
                _add_block_card(
                    slide,
                    x,
                    start_y,
                    col_w,
                    card_h,
                    col.get("title", ""),
                    col.get("items", []),
                    palette,
                    example_style=(style == "example"),
                    font_name=font_name,
                    font_scale=font_scale,
                    min_font_size=min_font_size,
                )
    elif layout == "three_column":
        cols = spec.get("columns", [])
        if not cols or len(cols) != 3:
            raise ValueError("three_column 版式必须提供包含 3 项的 columns 列表")
        show_arrows = bool(spec.get("arrows", False))
        bottom_blk = spec.get("bottom")
        gap = 0.36 if show_arrows else 0.22
        col_w = (geom.content_width - 2 * gap) / 3.0
        bottom_h = 0.0
        if bottom_blk:
            bottom_h = max(1.00, est_card_h(bottom_blk, geom.content_width))
        max_card_h = avail_h - bottom_h - (0.32 if bottom_h > 0 else 0.14)
        need_card_h = max(est_card_h(c, col_w) for c in cols)
        card_h = min(max_card_h, max(1.45, need_card_h))
        group_h = card_h + (0.34 + bottom_h if bottom_h > 0 else 0.0)
        start_y = top + max(0.06, (avail_h - group_h) / 2.0)
        for idx, col in enumerate(cols):
            x = geom.margin_x + idx * (col_w + gap)
            style = col.get("style", "block")
            _add_block_card(
                slide,
                x,
                start_y,
                col_w,
                card_h,
                col.get("title", ""),
                col.get("items", []),
                palette,
                example_style=(style == "example"),
                font_name=font_name,
                font_scale=font_scale,
                min_font_size=min_font_size,
            )
            if show_arrows and idx < 2:
                _set_textbox_text(
                    slide,
                    x + col_w,
                    start_y + card_h / 2.0 - 0.26,
                    gap,
                    0.52,
                    "→",
                    font_size=scaled(24),
                    color=palette.primary,
                    bold=True,
                    align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE,
                    font_name=font_name,
                )
        if bottom_blk:
            _add_block_card(
                slide,
                geom.margin_x,
                start_y + card_h + 0.34,
                geom.content_width,
                bottom_h,
                bottom_blk.get("title", ""),
                bottom_blk.get("items", []),
                palette,
                example_style=(bottom_blk.get("style", "example") == "example"),
                font_name=font_name,
                font_scale=font_scale,
                min_font_size=min_font_size,
            )
    elif layout == "table":
        headers = spec.get("headers", [])
        rows = spec.get("rows", [])
        if not headers:
            raise ValueError("table 版式必须提供非空的 headers 字段")
        tbl_style = spec.get("style", "filled")
        is_booktabs = tbl_style == "booktabs"
        items = spec.get("items", [])
        caption = spec.get("caption", "")
        hdr_sz = scaled(14)
        cell_sz = scaled(13)
        item_sz = float(spec.get("font_size", scaled(14.5)))
        if min_font_size is not None:
            item_sz = max(min_font_size, item_sz)
        below_h = est_lines_h(items, item_sz, geom.content_width, 8) + (0.24 if items else 0.0)
        cap_h = max(0.42, scaled(12) / 72.0 * 1.55) if (caption and not items) else 0.0
        row_h_est = max(0.52, cell_sz / 72.0 * 1.75)
        max_tbl_h = max(1.8, avail_h - below_h - cap_h - 0.16)
        tbl_h = min(max_tbl_h, max(1.6, row_h_est * (len(rows) + 1)))
        group_h = tbl_h + below_h + cap_h
        tbl_top = top + max(0.08, (avail_h - group_h) / 2.0)
        tbl_shape = slide.shapes.add_table(
            len(rows) + 1,
            len(headers),
            Inches(geom.margin_x),
            Inches(tbl_top),
            Inches(geom.content_width),
            Inches(tbl_h),
        )
        table = tbl_shape.table
        if is_booktabs:
            # Strip PowerPoint's built-in blue table style so booktabs renders crisp white
            tblPr = table._tbl.tblPr
            for old in tblPr.findall(qn("a:tableStyleId")):
                tblPr.remove(old)
        col_weights = spec.get("col_widths")
        if col_weights and len(col_weights) == len(headers):
            total_w = float(sum(col_weights))
            if total_w > 0:
                for ci, wt in enumerate(col_weights):
                    table.columns[ci].width = Inches(geom.content_width * (float(wt) / total_w))
        for c, h_text in enumerate(headers):
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = palette.white if is_booktabs else palette.primary
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            if is_booktabs:
                _set_cell_borders(cell, top=(1.6, palette.primary), bottom=(1.0, palette.primary))
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(h_text)
            _apply_run_font(
                r,
                font_name=font_name,
                font_size=hdr_sz,
                color=palette.text if is_booktabs else palette.white,
                bold=True,
            )
        highlight_last = bool(spec.get("highlight_last_row", False))
        for r_idx, row_vals in enumerate(rows, start=1):
            is_last = r_idx == len(rows)
            is_hi = highlight_last and is_last
            if is_booktabs:
                bg = palette.white
            else:
                bg = palette.border if is_hi else (palette.tint if r_idx % 2 == 1 else palette.white)
            for c_idx, val in enumerate(row_vals):
                if c_idx >= len(headers):
                    break
                cell = table.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                if is_booktabs:
                    top_b = (0.6, palette.border) if (is_hi and r_idx > 1) else None
                    bot_b = (1.6, palette.primary) if is_last else None
                    _set_cell_borders(cell, top=top_b, bottom=bot_b)
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER if (c_idx == 0 or is_booktabs) else PP_ALIGN.LEFT
                r = p.add_run()
                r.text = str(val)
                _apply_run_font(
                    r,
                    font_name=font_name,
                    font_size=cell_sz,
                    color=(palette.primary if is_hi else palette.text) if is_booktabs else (palette.primary if (c_idx == 0 or is_hi) else palette.text),
                    bold=(is_hi if is_booktabs else (c_idx == 0 or is_hi)),
                )
        if items:
            _add_bullets(
                slide,
                geom.margin_x,
                tbl_top + tbl_h + 0.24,
                geom.content_width,
                max(0.6, geom.content_bottom - (tbl_top + tbl_h + 0.24)),
                items,
                palette,
                font_size=item_sz,
                space_after=8,
                font_name=font_name,
                min_font_size=min_font_size,
            )
        elif caption:
            _set_textbox_text(
                slide,
                geom.margin_x,
                tbl_top + tbl_h + 0.18,
                geom.content_width,
                cap_h,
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
        blocks = spec.get("blocks", [])
        caption = spec.get("caption", "")
        cap_sz = scaled(11.5)
        cap_h = max(0.38, cap_sz / 72.0 * 1.50) if caption else 0.0
        if items or blocks:
            # Left image + right bullet/block commentary
            img_ratio = max(0.30, min(0.70, float(spec.get("image_ratio", 0.56))))
            img_w = geom.content_width * img_ratio
            text_w = geom.content_width - img_w - 0.36
            _place_picture_fitted(
                slide,
                img_path,
                height_in=avail_h - cap_h - 0.16,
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
                    font_size=cap_sz,
                    color=palette.muted,
                    align=PP_ALIGN.CENTER,
                    font_name=font_name,
                )
            rx = geom.margin_x + img_w + 0.36
            if blocks:
                bgap = 0.22
                raw_hs = [est_card_h(blk, text_w) for blk in blocks]
                max_total = avail_h - 0.12 - bgap * (len(blocks) - 1)
                tot_raw = sum(raw_hs)
                if tot_raw > max_total and tot_raw > 0:
                    scale_f = max_total / tot_raw
                    hs = [h * scale_f for h in raw_hs]
                else:
                    hs = raw_hs
                stack_h = sum(hs) + bgap * (len(blocks) - 1)
                cur_by = top + max(0.06, (avail_h - stack_h) / 2.0)
                for blk, bh in zip(blocks, hs):
                    _add_block_card(
                        slide,
                        rx,
                        cur_by,
                        text_w,
                        bh,
                        blk.get("title", ""),
                        blk.get("items", []),
                        palette,
                        example_style=(blk.get("style", "example") == "example"),
                        font_name=font_name,
                        font_scale=font_scale,
                        min_font_size=min_font_size,
                    )
                    cur_by += bh + bgap
            else:
                f_sz = float(spec.get("font_size", scaled(15)))
                if min_font_size is not None:
                    f_sz = max(min_font_size, f_sz)
                sp_a = 8 if f_sz >= 22 else 12
                bullets_h = est_lines_h(items, f_sz, text_w, sp_a)
                b_top = top + max(0.10, (avail_h - bullets_h) / 2.0)
                _add_bullets(
                    slide,
                    rx,
                    b_top,
                    text_w,
                    max(0.8, geom.content_bottom - b_top),
                    items,
                    palette,
                    font_size=f_sz,
                    space_after=sp_a,
                    font_name=font_name,
                    min_font_size=min_font_size,
                )
        else:
            _place_picture_fitted(
                slide,
                img_path,
                height_in=avail_h - cap_h - 0.16,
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
        cap_sz = scaled(11.5)
        cap_h = max(0.36, cap_sz / 72.0 * 1.48) if caption else 0.0
        item_sz = float(spec.get("font_size", scaled(14.5)))
        if min_font_size is not None:
            item_sz = max(min_font_size, item_sz)
        sp_a = 5 if item_sz >= 22 else 8
        img_gap = 0.20 if has_bottom else 0.0
        if "image_ratio" in spec:
            img_ratio = max(0.30, min(0.75, float(spec["image_ratio"])))
            max_img_h = avail_h * img_ratio
            if items:
                bot_need = est_lines_h(items, item_sz, geom.content_width, sp_a)
            elif columns:
                col_w_tmp = (geom.content_width - 0.30 * (len(columns) - 1)) / len(columns)
                bot_need = max((est_card_h(c, col_w_tmp) for c in columns), default=1.4)
            else:
                bot_need = 0.0
        elif has_bottom:
            if items:
                bot_need = est_lines_h(items, item_sz, geom.content_width, sp_a)
            else:
                col_w_tmp = (geom.content_width - 0.30 * (len(columns) - 1)) / len(columns)
                bot_need = max((est_card_h(c, col_w_tmp) for c in columns), default=1.5)
            need_h = bot_need + cap_h + img_gap + 0.18
            max_img_h = max(avail_h * 0.36, min(avail_h * 0.62, avail_h - need_h))
        else:
            bot_need = 0.0
            max_img_h = avail_h - cap_h - 0.12
        actual_img_h = _fitted_image_height(img_path, max(1.1, max_img_h - 0.04), geom.content_width)
        group_h = actual_img_h + (cap_h + 0.06 if caption else 0.0) + (img_gap + bot_need if has_bottom else 0.0)
        start_y = top + max(0.10, (avail_h - min(avail_h, group_h)) / 2.0)
        _place_picture_fitted(
            slide,
            img_path,
            height_in=actual_img_h,
            max_width_in=geom.content_width,
            center_x=geom.width / 2.0,
            center_y=start_y + actual_img_h / 2.0,
        )
        cur_y = start_y + actual_img_h + (0.06 if caption else img_gap)
        if caption:
            _set_textbox_text(
                slide,
                geom.margin_x,
                cur_y,
                geom.content_width,
                cap_h,
                caption,
                font_size=cap_sz,
                color=palette.muted,
                align=PP_ALIGN.CENTER,
                font_name=font_name,
            )
            cur_y += cap_h + (img_gap if has_bottom else 0.0)
        rem_h = max(0.8, geom.content_bottom - cur_y)
        if columns:
            gap = 0.30
            col_w = (geom.content_width - gap * (len(columns) - 1)) / len(columns)
            col_h = min(rem_h, max(1.1, bot_need))
            for idx, col in enumerate(columns):
                cx = geom.margin_x + idx * (col_w + gap)
                style = col.get("style", "example")
                _add_block_card(
                    slide,
                    cx,
                    cur_y,
                    col_w,
                    col_h,
                    col.get("title", ""),
                    col.get("items", []),
                    palette,
                    example_style=(style == "example"),
                    font_name=font_name,
                    font_scale=font_scale,
                    min_font_size=min_font_size,
                )
        elif items:
            _add_bullets(
                slide,
                geom.margin_x,
                cur_y,
                geom.content_width,
                rem_h,
                items,
                palette,
                font_size=item_sz,
                space_after=sp_a,
                font_name=font_name,
                min_font_size=min_font_size,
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
        cap_sz = scaled(11.5)
        sub_cap_h = max(0.36, cap_sz / 72.0 * 1.48) if (left_cap or right_cap) else 0.0
        item_sz = float(spec.get("font_size", scaled(14)))
        if min_font_size is not None:
            item_sz = max(min_font_size, item_sz)
        sp_a = 5 if item_sz >= 22 else 6
        if items:
            bottom_h = est_lines_h(items, item_sz, geom.content_width, sp_a)
        elif caption:
            bottom_h = max(0.44, scaled(12.5) / 72.0 * 1.50)
        else:
            bottom_h = 0.0
        img_gap = 0.20 if bottom_h > 0 else 0.0
        max_fig_h = max(1.8, min(avail_h * 0.64, avail_h - sub_cap_h - bottom_h - img_gap - 0.16))
        split = max(0.30, min(0.70, float(spec.get("split_ratio", 0.50))))
        gap = 0.30
        lw = (geom.content_width - gap) * split
        rw = geom.content_width - gap - lw
        rx = geom.margin_x + lw + gap
        actual_fig_h = max(
            _fitted_image_height(left_path, max_fig_h, lw),
            _fitted_image_height(right_path, max_fig_h, rw),
        )
        group_h = actual_fig_h + (sub_cap_h + 0.06 if sub_cap_h else 0.0) + (img_gap + bottom_h if bottom_h else 0.0)
        start_y = top + max(0.10, (avail_h - min(avail_h, group_h)) / 2.0)
        _place_picture_fitted(
            slide,
            left_path,
            height_in=actual_fig_h,
            max_width_in=lw,
            center_x=geom.margin_x + lw / 2.0,
            center_y=start_y + actual_fig_h / 2.0,
        )
        _place_picture_fitted(
            slide,
            right_path,
            height_in=actual_fig_h,
            max_width_in=rw,
            center_x=rx + rw / 2.0,
            center_y=start_y + actual_fig_h / 2.0,
        )
        cur_y = start_y + actual_fig_h + (0.06 if sub_cap_h else img_gap)
        if sub_cap_h > 0:
            if left_cap:
                _set_textbox_text(
                    slide, geom.margin_x, cur_y, lw, sub_cap_h, left_cap,
                    font_size=cap_sz, color=palette.muted, align=PP_ALIGN.CENTER, font_name=font_name,
                )
            if right_cap:
                _set_textbox_text(
                    slide, rx, cur_y, rw, sub_cap_h, right_cap,
                    font_size=cap_sz, color=palette.muted, align=PP_ALIGN.CENTER, font_name=font_name,
                )
            cur_y += sub_cap_h + img_gap
        if items:
            _add_bullets(
                slide,
                geom.margin_x,
                cur_y,
                geom.content_width,
                max(0.8, geom.content_bottom - cur_y),
                items,
                palette,
                font_size=item_sz,
                space_after=sp_a,
                font_name=font_name,
                min_font_size=min_font_size,
            )
        elif caption:
            _set_textbox_text(
                slide,
                geom.margin_x,
                cur_y,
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
        _build_outline_slide(
            prs, geom, palette, config, sections, page_num, total_pages,
            outline_title=str(spec.get("outline_title", "")),
        )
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
                min_font_size=config.min_font_size,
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
