"""Color palettes, slide geometry, and explicit DrawingML run formatting."""

import re
from types import MappingProxyType

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Pt

SLIDE_W, SLIDE_H = 13.333, 7.5
MARGIN_X, CONTENT_RIGHT = 0.42, 12.91
CONTENT_TOP, CONTENT_BOTTOM = 0.98, 6.96
CONTENT_W = CONTENT_RIGHT - MARGIN_X
DEFAULT_THEME = "white_blue"
FONT_CJK, FONT_SERIF, FONT_SANS = "PingFang SC", "Times New Roman", "Arial"
SECTION_HEADER_H = 0.36
CARD_TONES = MappingProxyType({
    "surface": "card_bg", "tint": "panel_tint", "accent_tint": "accent_tint", "teal_tint": "teal_tint",
})

TOKENS = (
    "canvas", "section_tint", "card_bg", "panel_tint", "accent_tint", "teal_tint",
    "card_border", "rule", "ink", "body_ink", "muted", "accent", "secondary",
    "teal", "alert", "amber", "placeholder_bg", "placeholder_border", "badge_bg",
)
_PALETTES = {
    "white_blue": ("FFFFFF FFFFFF FFFFFF F3F5F8 E8EEFC E9F5F2 E6EAEF C9D0D8 1B2430 2F3A48 "
                   "6B7684 2F75C3 1F497D 0E9F8A C0392B D97706 F3F5F8 94A3B8 E8EEFC"),
    "pure_white": ("FFFFFF FFFFFF FFFFFF F3F5F8 EEF2F7 F0FDFA E6EAEF C9D0D8 1B2430 2F3A48 "
                   "6B7684 1E40AF 334155 0F766E B91C1C B45309 F8FAFC 94A3B8 EEF2F7"),
}
THEMES = MappingProxyType({
    name: MappingProxyType(dict(zip(TOKENS, ("#" + code for code in codes.split()), strict=True)))
    for name, codes in _PALETTES.items()
})
ALIASES = {"primary": "accent", "bg": "card_bg", "tint": "panel_tint"}
HEX = re.compile(r"#[0-9a-fA-F]{6}")


def is_color(value):
    return isinstance(value, str) and (value in TOKENS or value in ALIASES or value == "white" or HEX.fullmatch(value) is not None)


def rgb(theme, token):
    code = "#FFFFFF" if token == "white" else token
    if not HEX.fullmatch(code):
        code = theme[ALIASES.get(token, token)]
    return RGBColor.from_string(code[1:].upper())


def set_run_font(run, theme, *, size_pt, color="ink", bold=False, italic=False, latin=FONT_SANS):
    font = run.font
    font.size, font.bold, font.italic = Pt(size_pt), bold, italic
    font.color.rgb = rgb(theme, color)
    props = run._r.get_or_add_rPr()
    font_tags = tuple(qn(f"a:{script}") for script in ("latin", "ea", "cs"))
    successors = tuple(qn(f"a:{tag}") for tag in ("sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst"))
    for child in list(props):
        if child.tag in font_tags:
            props.remove(child)
    index = next((i for i, child in enumerate(props) if child.tag in successors), len(props))
    for offset, (tag, family) in enumerate(zip(font_tags, (latin, FONT_CJK, latin), strict=True)):
        props.insert(index + offset, etree.Element(tag, typeface=family))
