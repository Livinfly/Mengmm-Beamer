"""Unified Mengmm color themes (7 hues x 3 depth levels + custom hex)."""

from __future__ import annotations

import re
from dataclasses import dataclass

from pptx.dml.color import RGBColor

THEMES: dict[str, dict[str, str]] = {
    "blue": {"light": "#2B4C8C", "standard": "#191970", "deep": "#0F144A"},
    "red": {"light": "#B3261E", "standard": "#8C1515", "deep": "#5E0D0D"},
    "purple": {"light": "#82318E", "standard": "#660874", "deep": "#43054D"},
    "black": {"light": "#454545", "standard": "#262626", "deep": "#141414"},
    "brown": {"light": "#7C4D2B", "standard": "#5C3317", "deep": "#3D210E"},
    "green": {"light": "#2E6F5E", "standard": "#1B4D3E", "deep": "#103227"},
    "teal": {"light": "#1D6F82", "standard": "#0F4C5C", "deep": "#09313C"},
}

VALID_THEMES = tuple(THEMES.keys())
VALID_DEPTHS = ("light", "standard", "deep")

_HEX_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")


@dataclass(frozen=True)
class ThemePalette:
    primary: RGBColor
    secondary: RGBColor
    dark: RGBColor
    tint: RGBColor
    border: RGBColor
    header_muted: RGBColor
    text: RGBColor
    muted: RGBColor
    white: RGBColor


def parse_hex_color(value: str) -> RGBColor:
    match = _HEX_RE.match(value.strip())
    if not match:
        raise ValueError(f"无效的十六进制颜色值：{value!r}（应为 6 位 Hex，例如 #2C3E50）")
    hx = match.group(1)
    return RGBColor(int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))


def _mix(c1: RGBColor, c2: RGBColor, weight1: float) -> RGBColor:
    w2 = 1.0 - weight1
    return RGBColor(
        round(c1[0] * weight1 + c2[0] * w2),
        round(c1[1] * weight1 + c2[1] * w2),
        round(c1[2] * weight1 + c2[2] * w2),
    )


def resolve_palette(
    theme: str = "blue",
    depth: str = "standard",
    custom_color: str | None = None,
) -> ThemePalette:
    if custom_color:
        primary = parse_hex_color(custom_color)
    else:
        if theme not in THEMES:
            raise ValueError(f"未知主题色：{theme!r}，可选值：{', '.join(VALID_THEMES)}")
        if depth not in VALID_DEPTHS:
            raise ValueError(f"未知深度档位：{depth!r}，可选值：{', '.join(VALID_DEPTHS)}")
        primary = parse_hex_color(THEMES[theme][depth])

    black = RGBColor(0x00, 0x00, 0x00)
    white = RGBColor(0xFF, 0xFF, 0xFF)
    secondary = _mix(primary, black, 0.75)
    dark = _mix(primary, black, 0.50)
    tint = _mix(primary, white, 0.10)
    border = _mix(primary, white, 0.28)
    header_muted = _mix(white, dark, 0.52)

    return ThemePalette(
        primary=primary,
        secondary=secondary,
        dark=dark,
        tint=tint,
        border=border,
        header_muted=header_muted,
        text=RGBColor(0x1A, 0x1A, 0x1A),
        muted=RGBColor(0x55, 0x55, 0x55),
        white=white,
    )
