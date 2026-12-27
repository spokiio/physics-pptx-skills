"""Central design tokens and XML font/styling helpers for physics-academic-pptx.

Strictly privacy-clean: contains zero institutional logos, private decks, or personal defaults.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

from lxml import etree
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn

# 16:9 Widescreen Canvas (inches)
SLIDE_W = 13.333
SLIDE_H = 7.500

# Safe Content Margins (inches)
MARGIN_X = 0.42
CONTENT_RIGHT = 12.91
CONTENT_W = CONTENT_RIGHT - MARGIN_X
HEADER_TOP = 0.16
HEADER_RULE_Y = 0.78
CONTENT_TOP = 0.88
FOOTER_Y = 7.04
CONTENT_BOTTOM = 6.98  # Leave breathing room above page number

# Restrained Physics Seminar Palette
COLORS: Dict[str, tuple[int, int, int]] = {
    "bg": (255, 255, 255),
    "ink": (26, 26, 26),                # #1A1A1A primary body & title
    "muted": (85, 85, 85),              # #555555 captions, citations, metadata
    "subtle": (120, 120, 120),          # #787878 page numbers & soft notes
    "rule": (65, 68, 85),               # #414455 thin structural horizontal lines
    "divider_light": (214, 219, 228),   # #D6DBE4 light inner divider
    "navy": (30, 69, 136),              # #1E4588 academic accent (headings, vertical rule)
    "accent_red": (192, 0, 0),          # #C00000 callouts, highlights, anomalies only
    "accent_orange": (217, 78, 40),     # #D94E28 secondary data/curve highlight
    "placeholder_bg": (247, 248, 250),  # #F7F8FA clean placeholder ground
    "placeholder_border": (138, 148, 166),  # #8A94A6 dashed placeholder border
    "tint": (248, 250, 253),            # #F8FAFD optional node fill
}

# Typography Scale (pt)
FONT_SIZES = {
    "cover_title": 34,
    "cover_subtitle": 18,
    "cover_meta": 18,
    "slide_title": 30,
    "paper_title": 24,
    "section_heading": 20,
    "takeaway": 20,
    "body": 17,
    "body_compact": 15,
    "caption": 14,
    "legend": 12,
    "citation": 11,
    "page_num": 12,
    "placeholder_title": 14,
    "placeholder_meta": 11,
}

# Cross-platform academic fonts
FONT_CJK = "PingFang SC"
FONT_LATIN_SERIF = "Times New Roman"
FONT_LATIN_SANS = "Arial"
FONT_MATH = "Cambria Math"


def rgb(name: str) -> RGBColor:
    if name in COLORS:
        return RGBColor(*COLORS[name])
    h = name.lstrip("#")
    if len(h) == 6:
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    return RGBColor(*COLORS["ink"])


def set_run_font(
    run: Any,
    *,
    size_pt: float,
    color_name: str = "ink",
    bold: bool = False,
    italic: bool = False,
    latin_font: str = FONT_LATIN_SANS,
    ea_font: str = FONT_CJK,
) -> None:
    """Set run font explicitly on a:latin, a:ea, and a:cs in OOXML schema order."""
    font = run.font
    font.size = int(size_pt * 12700)  # Pt to EMU
    font.bold = bold
    font.italic = italic
    font.color.rgb = rgb(color_name)
    font.name = latin_font

    rPr = run._r.get_or_add_rPr()
    for tag, typeface in (("a:latin", latin_font), ("a:ea", ea_font), ("a:cs", latin_font)):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", typeface)


def load_brand_config(path: Optional[str]) -> Tuple[Dict[str, Any], Optional[Path]]:
    """Load optional external branding JSON and return (config_dict, config_parent_dir)."""
    if not path:
        return {}, None
    p = Path(path).expanduser().resolve()
    if not p.exists():
        raise FileNotFoundError(f"Brand config not found: {p}")
    data = json.loads(p.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError("Brand config must be a JSON object.")
    return data, p.parent
