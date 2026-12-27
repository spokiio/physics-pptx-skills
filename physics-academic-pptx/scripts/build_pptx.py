"""Deterministic native editable PPTX builder for physics-academic-pptx.

Translates a validated JSON deck spec (schema_version 2.0) into a clean white-canvas,
figure-first, zero-card-clutter 16:9 PowerPoint presentation with native shapes,
preserved aspect ratios, mandatory figure citations/legends, and dual-track OMML/PNG math.
"""

from __future__ import annotations

import io
import math
import re
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

from lxml import etree
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from design_tokens import (
    CONTENT_W,
    CONTENT_RIGHT,
    FONT_CJK,
    FONT_LATIN_SANS,
    FONT_LATIN_SERIF,
    FONT_SIZES,
    FOOTER_Y,
    HEADER_RULE_Y,
    HEADER_TOP,
    MARGIN_X,
    SLIDE_H,
    SLIDE_W,
    load_brand_config,
    rgb,
    set_run_font,
)
from math_omml import (
    latex_to_omml_element,
    omml_to_plain_fallback,
    render_latex_png,
    wrap_shape_in_mc_alternate_content,
)

from text_layout import text_height


def _clear_line(shape: Any) -> None:
    shape.line.fill.background()


def _disable_shadow(shape: Any) -> None:
    shape.shadow.inherit = False


def _add_textbox(
    slide: Any,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    *,
    size_pt: float = 17,
    color_name: str = "ink",
    bold: bool = False,
    italic: bool = False,
    align: PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    latin_font: str = FONT_LATIN_SANS,
    ea_font: str = FONT_CJK,
    line_spacing: float = 1.22,
    margin_lr: float = 0.03,
    margin_tb: float = 0.02,
    name: Optional[str] = None,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)

    lines = text.split("\n")
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        run = p.add_run()
        run.text = line
        set_run_font(
            run,
            size_pt=size_pt,
            color_name=color_name,
            bold=bold,
            italic=italic,
            latin_font=latin_font,
            ea_font=ea_font,
        )
    return tb


def _fit_rect(x: float, y: float, w: float, h: float, aspect: float) -> Tuple[float, float, float, float]:
    if w <= 0 or h <= 0:
        return x, y, max(0.1, w), max(0.1, h)
    box_aspect = w / h
    if aspect >= box_aspect:
        fw = w
        fh = w / aspect
    else:
        fh = h
        fw = h * aspect
    fx = x + (w - fw) / 2.0
    fy = y + (h - fh) / 2.0
    return fx, fy, fw, fh


def _resolve_path(raw: Optional[str], base_dir: Optional[Path]) -> Optional[Path]:
    if not raw:
        return None
    p = Path(raw).expanduser()
    if not p.is_absolute() and base_dir is not None:
        p = (base_dir / p).resolve()
    return p


def _add_header_and_footer(
    slide: Any,
    title: str,
    slide_num: int,
    *,
    header_style: str,
    brand: Dict[str, Any],
    brand_dir: Optional[Path],
) -> None:
    """Render clean white seminar header + optional external logo + subtle slide number."""
    logo_path = _resolve_path(brand.get("header_logo"), brand_dir)
    has_logo = bool(logo_path and logo_path.exists())

    title_w = 9.50 if has_logo else CONTENT_W
    title_x = MARGIN_X
    if header_style == "numbered":
        _add_textbox(slide, title_x, HEADER_TOP, 0.62, 0.56, f"{slide_num:02d}",
                     size_pt=16, bold=True, color_name="navy", valign=MSO_ANCHOR.MIDDLE,
                     name="slide_header_index")
        title_x += 0.72
        title_w -= 0.72
    _add_textbox(
        slide, title_x, HEADER_TOP, title_w, 0.56, title,
        size_pt=FONT_SIZES["slide_title"], color_name="ink", bold=True,
        align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.MIDDLE, name="slide_header_title",
    )

    if has_logo and logo_path:
        with Image.open(logo_path) as im:
            lw, lh = im.size
        fx, fy, fw, fh = _fit_rect(SLIDE_W - MARGIN_X - 2.35, 0.12, 2.35, 0.60, lw / max(1, lh))
        lp = slide.shapes.add_picture(str(logo_path), Inches(fx), Inches(fy), width=Inches(fw), height=Inches(fh))
        lp.name = "external_header_logo"

    if header_style == "rule":
        rule_w = (SLIDE_W - MARGIN_X - 2.55 - MARGIN_X) if has_logo else CONTENT_W
        _add_hline(slide, MARGIN_X, HEADER_RULE_Y, rule_w, color_name="rule", width_pt=1.25)

    _add_textbox(
        slide, SLIDE_W - 1.10, FOOTER_Y, 0.72, 0.34, f"{slide_num}",
        size_pt=FONT_SIZES["page_num"], color_name="subtle",
        latin_font=FONT_LATIN_SANS, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE,
        name="slide_page_number",
    )


def _build_cover(
    slide: Any, s: Dict[str, Any], meta: Dict[str, Any],
    brand: Dict[str, Any], brand_dir: Optional[Path],
) -> None:
    title = str(s.get("title") or meta.get("title") or "学术汇报")
    subtitle = str(s.get("subtitle") or meta.get("subtitle") or "").strip()
    author = str(s.get("author") or meta.get("author") or brand.get("default_author") or "").strip()
    context = str(s.get("advisor_or_context") or meta.get("advisor_or_context") or brand.get("default_affiliation") or "").strip()
    date_str = str(s.get("date") or meta.get("date") or "").strip()

    _add_hline(slide, 0.45, 0.72, SLIDE_W - 0.90, color_name="rule", width_pt=1.25)
    _add_hline(slide, 0.45, 5.70, SLIDE_W - 0.90, color_name="rule", width_pt=1.25)

    title_h = text_height(title, 10.54, FONT_SIZES["cover_title"], 1.22) + 0.04
    _add_textbox(
        slide, 1.36, 1.65, 10.6, max(0.85, title_h), title,
        size_pt=FONT_SIZES["cover_title"], color_name="ink", bold=True,
        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, name="cover_title",
    )

    cur_y = 1.65 + max(0.85, title_h) + 0.22
    if subtitle:
        sub_h = text_height(subtitle, 9.94, FONT_SIZES["cover_subtitle"], 1.22, serif=True) + 0.04
        _add_textbox(
            slide, 1.66, cur_y, 10.0, max(0.45, sub_h), subtitle,
            size_pt=FONT_SIZES["cover_subtitle"], color_name="muted",
            latin_font=FONT_LATIN_SERIF, align=PP_ALIGN.CENTER, name="cover_subtitle",
        )
        cur_y += max(0.45, sub_h) + 0.32
    else:
        cur_y += 0.42

    meta_lines = [x for x in (author, context, date_str) if x]
    if meta_lines:
        _add_textbox(
            slide, 2.0, max(3.65, cur_y), 9.33, 1.55, "\n".join(meta_lines),
            size_pt=FONT_SIZES["cover_meta"], color_name="ink",
            align=PP_ALIGN.CENTER, line_spacing=1.45, name="cover_meta",
        )

    logos = [p for p in (_resolve_path(lp, brand_dir) for lp in (brand.get("cover_logos") or [])) if p and p.exists()]
    if logos:
        n = len(logos)
        gap = min(0.5, 2 / n)
        slot_w = min(3.2, (SLIDE_W - 1.6 - (n - 1) * gap) / n)
        total_w = n * slot_w + (n - 1) * gap
        start_x = (SLIDE_W - total_w) / 2.0
        for i, lp in enumerate(logos):
            with Image.open(lp) as im:
                iw, ih = im.size
            fx, fy, fw, fh = _fit_rect(start_x + i * (slot_w + gap), 5.92, slot_w, 1.10, iw / max(1, ih))
            pic = slide.shapes.add_picture(str(lp), Inches(fx), Inches(fy), width=Inches(fw), height=Inches(fh))
            pic.name = f"external_cover_logo_{i}"


def _build_closing(slide: Any, s: Dict[str, Any], meta: Dict[str, Any], brand: Dict[str, Any]) -> None:
    title = str(s.get("title") or "欢迎提问")
    subtitle = str(s.get("subtitle") or "Thank You & Questions")
    author = str(s.get("author") or meta.get("author") or brand.get("default_author") or "").strip()
    contact = str(s.get("contact") or meta.get("date") or "").strip()

    _add_hline(slide, 0.45, 0.72, SLIDE_W - 0.90, color_name="rule", width_pt=1.25)
    _add_hline(slide, 0.45, 6.70, SLIDE_W - 0.90, color_name="rule", width_pt=1.25)

    _add_textbox(
        slide, 1.5, 2.35, SLIDE_W - 3.0, 1.10, title,
        size_pt=44, color_name="ink", bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE,
        name="closing_title",
    )
    _add_textbox(
        slide, 1.5, 3.45, SLIDE_W - 3.0, 0.65, subtitle,
        size_pt=22, color_name="muted", latin_font=FONT_LATIN_SERIF, align=PP_ALIGN.CENTER,
        name="closing_subtitle",
    )
    footer_lines = [x for x in (author, contact) if x]
    if footer_lines:
        _add_textbox(
            slide, 2.0, 4.90, SLIDE_W - 4.0, 1.00, "  |  ".join(footer_lines),
            size_pt=16, color_name="subtle", align=PP_ALIGN.CENTER, name="closing_meta",
        )


ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
VALIGN = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
FONTS = {"sans": FONT_LATIN_SANS, "serif": FONT_LATIN_SERIF}


def _box(slide, kind, rect, name, *, fill=None, color=None, width=1, dashed=False):
    shape = slide.shapes.add_shape(kind, *(Inches(v) for v in rect))
    shape.name = name
    _disable_shadow(shape)
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    else:
        shape.fill.background()
    if color:
        _stroke(shape, color, width, dashed)
    else:
        _clear_line(shape)
    return shape


def _stroke(shape, color, width, dashed=False, head="none"):
    shape.line.color.rgb = rgb(color)
    shape.line.width = Pt(width)
    line = shape.line._get_or_add_ln()
    if dashed:
        etree.SubElement(line, qn("a:prstDash"), val="dash")
    if head == "both":
        etree.SubElement(line, qn("a:headEnd"), type="triangle")
    if head != "none":
        etree.SubElement(line, qn("a:tailEnd"), type="triangle")


def _connector(slide, points, name, color, width, *, dashed=False, head="none"):
    # python-pptx records the original endpoint direction with flipH and flipV.
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(Inches(v) for v in points))
    line.name = name
    _stroke(line, color, width, dashed, head)
    return line


def _add_hline(slide, x, y, w, color_name="rule", width_pt=1.25):
    return _connector(slide, (x, y, x + w, y), "structural_rule", color_name, width_pt)


def _build_outline(slide, spec):
    items = spec["items"]
    cols = 1 if len(items) <= 5 else 2
    rows = math.ceil(len(items) / cols)
    step = min(0.93, 5.1 / rows)
    start_y = 3.83 - (rows * step) / 2
    for i, item in enumerate(items):
        col, row = divmod(i, rows)
        x = 2.15 if cols == 1 else 0.88 + col * 6.0
        y = start_y + row * step
        text = re.sub(r"^\d+[.、)]\s*", "", item) if isinstance(item, str) else item["text"]
        if isinstance(item, dict) and item.get("label"):
            text = f"{item['label']}  {text}"
        _add_textbox(slide, x, y, 0.55, min(0.55, step), f"{i + 1:02d}",
                     size_pt=16, bold=True, color_name="navy", valign=MSO_ANCHOR.MIDDLE)
        _add_textbox(slide, x + 0.66, y, 8.1 if cols == 1 else 5.05, min(0.55, step),
                     text, size_pt=21, valign=MSO_ANCHOR.MIDDLE)


def _fit_picture(slide, bitmap, rect, name):
    pic = slide.shapes.add_picture(bitmap, *(Inches(v) for v in rect))
    pic.name = name
    return pic


def _figure_meta(slide, el, rect, name):
    x, y, w, h = rect
    y += h + 0.03
    align = ALIGN[el.get("meta_align", "center")]
    width = max(0.01, w)
    for key, size, color, serif in (
        ("legend_note", 12, "muted", False),
        ("citation", 11, "subtle", True),
        ("caption", 13, "ink", False),
    ):
        value = el.get(key)
        if value:
            height = text_height(value, width, size, serif=serif) + 0.02
            _add_textbox(slide, x, y, w, height, value, size_pt=size, color_name=color,
                         align=align, latin_font=FONT_LATIN_SERIF if serif else FONT_LATIN_SANS,
                         line_spacing=1.12, margin_lr=0, margin_tb=0, name=f"{name}_{key}")
            y += height


def _image(slide, el, rect, name, base_dir):
    with Image.open(_resolve_path(el["path"], base_dir)) as original:
        bitmap = ImageOps.exif_transpose(original).convert("RGBA")
    if "crop" in el:
        x0, y0, x1, y1 = el["crop"]
        iw, ih = bitmap.size
        bitmap = bitmap.crop((math.floor(x0 * iw), math.floor(y0 * ih),
                              math.ceil(x1 * iw), math.ceil(y1 * ih)))
    x, y, w, h = rect
    if el.get("fit", "contain") == "fill":
        fitted = rect
    else:
        fitted = _fit_rect(x, y, w, h, bitmap.width / bitmap.height)
    stream = io.BytesIO()
    bitmap.save(stream, format="PNG")
    pic = _fit_picture(slide, stream, fitted, name)
    if el.get("fit") == "fill":
        aspect = bitmap.width / bitmap.height
        box_aspect = w / h
        if aspect > box_aspect:
            pic.crop_left = pic.crop_right = (1 - box_aspect / aspect) / 2
        elif aspect < box_aspect:
            pic.crop_top = pic.crop_bottom = (1 - aspect / box_aspect) / 2
    if el.get("show_meta", True):
        _figure_meta(slide, el, fitted, name)
    elif el.get("caption"):
        _figure_meta(slide, {"caption": el["caption"], "meta_align": el.get("meta_align", "center")}, fitted, name)


def _placeholder(slide, el, rect, name):
    if "aspect_ratio" in el:
        a, b = map(float, el["aspect_ratio"].split(":"))
        rect = _fit_rect(*rect, a / b)
    shape = _box(slide, MSO_SHAPE.RECTANGLE, rect, name,
                 fill="placeholder_bg", color="placeholder_border", width=1.25, dashed=True)
    lines = [[{"text": el["label"], "bold": True, "size_pt": 14}]]
    if el.get("hint"):
        lines.append([{"text": el["hint"], "size_pt": 11, "color": "muted"}])
    _write_text(shape.text_frame, lines, {"align": "center", "valign": "middle", "space_after_pt": 3},
                margin_lr=0.12, margin_tb=0.04)
    _figure_meta(slide, el, rect, name)


def _text_paragraphs(el):
    if "runs" in el:
        paragraphs = [[]]
        for run in el["runs"]:
            for i, line in enumerate(run["text"].split("\n")):
                if i:
                    paragraphs.append([])
                if line:
                    paragraphs[-1].append({**run, "text": line})
        return paragraphs
    if "text" in el:
        return [[{"text": line}] for line in el["text"].split("\n")]
    numbered = "numbered" in el
    paragraphs = []
    for i, item in enumerate(el["numbered" if numbered else "bullets"], start=1):
        prefix = f"{i}. " if numbered else "• "
        parts = [{"text": prefix}]
        if isinstance(item, str):
            parts.append({"text": item})
        else:
            if item.get("label"):
                parts.append({"text": item["label"] + "  ", "bold": True})
            parts.append({"text": item["text"]})
        paragraphs.append(parts)
    return paragraphs


def _write_text(tf, paragraphs, options, *, margin_lr=0.03, margin_tb=0.02):
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.vertical_anchor = VALIGN[options.get("valign", "top")]
    tf.margin_left = tf.margin_right = Inches(margin_lr)
    tf.margin_top = tf.margin_bottom = Inches(margin_tb)
    for i, runs in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN[options.get("align", "left")]
        p.line_spacing = options.get("line_spacing", 1.22)
        p.space_after = Pt(options.get("space_after_pt", 6) if i + 1 < len(paragraphs) else 0)
        for part in runs:
            for j, line in enumerate(part["text"].splitlines() or [""]):
                if j:
                    p.add_line_break()
                run = p.add_run()
                run.text = line
                set_run_font(
                    run,
                    size_pt=part.get("size_pt", options.get("size_pt", 16)),
                    bold=part.get("bold", options.get("bold", False)),
                    italic=part.get("italic", options.get("italic", False)),
                    color_name=part.get("color", options.get("color", "ink")),
                    latin_font=FONTS[part.get("font", options.get("font", "sans"))],
                )


def _text(slide, el, rect, name):
    x, y, w, h = rect
    if el.get("accent_bar"):
        _connector(slide, (x + 0.025, y, x + 0.025, y + h), name + "_accent", el["accent_bar"], 2.4)
        inset = min(0.12, w / 4)
        rect = (x + inset, y, w - inset, h)
    shape = slide.shapes.add_textbox(*(Inches(v) for v in rect))
    shape.name = name + "_" + el.get("role", "body")
    _write_text(shape.text_frame, _text_paragraphs(el), el)


def _math(slide, el, rect, name, notes):
    x, y, w, h = rect
    style = el.get("style", "plain")
    if style == "framed":
        _box(slide, MSO_SHAPE.RECTANGLE, rect, name + "_frame", color="divider_light")
    if style == "rule_left":
        _connector(slide, (x + 0.025, y, x + 0.025, y + h), name + "_accent", "navy", 2)
    caption = el.get("caption")
    cap_h = text_height(caption, w, 12) + 0.02 if caption else 0
    eq_h = max(h / 2, h - (cap_h + 0.04 if caption else 0))
    eq_rect = (x, y, w, eq_h)
    mode = el.get("mode", "omml")
    latex = el["latex"].strip()
    size = el.get("size_pt", 20)
    color = str(rgb(el.get("color", "ink")))
    notes.append(f"[Equation LaTeX ({mode.upper()})] {latex}")
    if mode == "png":
        png, pw, ph = render_latex_png(latex, font_size=size, color_hex=color)
        natural_w, natural_h = pw / 300, ph / 300
        factor = min(1, w / natural_w, eq_h / natural_h)
        fw, fh = natural_w * factor, natural_h * factor
        _fit_picture(slide, io.BytesIO(png), (x + (w - fw) / 2, y + (eq_h - fh) / 2, fw, fh), name + "_png")
    else:
        shape = _add_textbox(slide, *eq_rect, "", align=PP_ALIGN.CENTER,
                             valign=MSO_ANCHOR.MIDDLE, name=name + "_omml")
        paragraph = shape.text_frame.paragraphs[0]._p
        for run in list(paragraph.findall(qn("a:r"))):
            paragraph.remove(run)
        omml = latex_to_omml_element(latex, size_pt=size, color_hex=color)
        paragraph.append(omml)
        wrap_shape_in_mc_alternate_content(shape._element, omml_to_plain_fallback(omml),
                                           size_pt=size, color_hex=color)
    if caption:
        _add_textbox(slide, x, y + eq_h + 0.04, w, max(0.01, h - eq_h - 0.04), caption,
                     size_pt=12, color_name="muted", align=PP_ALIGN.CENTER, line_spacing=1.12,
                     margin_lr=0, margin_tb=0, name=name + "_caption")


def _label(slide, text, center_x, y, name, color, size, *, max_width=3):
    w = min(max_width, CONTENT_W)
    x = min(max(MARGIN_X, center_x - w / 2), CONTENT_RIGHT - w)
    height = text_height(text, w, size) + 0.02
    _add_textbox(slide, x, y, w, height, text, size_pt=size, color_name=color,
                 align=PP_ALIGN.CENTER, line_spacing=1.12, margin_lr=0, margin_tb=0,
                 name=name + "_annotation")


def _line(slide, el, name):
    x1, y1, x2, y2 = (el[k] for k in ("x1", "y1", "x2", "y2"))
    color = el.get("color", "rule")
    _connector(slide, (x1, y1, x2, y2), name, color, el.get("width_pt", 1.5),
               dashed=el.get("dashed", False),
               head=el.get("head", "end" if el["type"] == "arrow" else "none"))
    if el.get("label"):
        size = el.get("label_size_pt", 12)
        _label(slide, el["label"], (x1 + x2) / 2, (y1 + y2) / 2 - size * 1.3 / 72 - 0.05,
               name, el.get("label_color", color), size)


def _callout(slide, el, rect, name):
    kind = MSO_SHAPE.OVAL if el["type"] == "callout_oval" else MSO_SHAPE.RECTANGLE
    color = el.get("color", "accent_red")
    _box(slide, kind, rect, name, color=color, width=el.get("width_pt", 1.75),
         dashed=el.get("dashed", False))
    if el.get("label"):
        x, y, w, h = rect
        label = el["label"]
        pos = el.get("label_pos", "top")
        width = min(3, max(1.3, w))
        height = text_height(label, width, 12) + 0.02
        centers = {"top": (x + w / 2, y - height - 0.04), "bottom": (x + w / 2, y + h + 0.04),
                   "right": (x + w + 0.04 + width / 2, y + (h - height) / 2),
                   "left": (x - 0.04 - width / 2, y + (h - height) / 2)}
        cx, cy = centers[pos]
        _label(slide, label, cx, cy, name, color, 12, max_width=width)


def _node(slide, el, rect, name):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if el.get("shape") == "round_rect" else MSO_SHAPE.RECTANGLE
    shape = _box(slide, kind, rect, name, fill=el.get("fill", "bg"), color=el.get("border_color", "rule"))
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        shape.adjustments[0] = 0.11
    size = el.get("size_pt", 14)
    lines = [[{"text": el["text"], "bold": True, "size_pt": size}]]
    if el.get("subtext"):
        lines.append([{"text": el["subtext"], "size_pt": size * 0.84, "color": "muted"}])
    _write_text(shape.text_frame, lines, {"align": "center", "valign": "middle",
                                        "color": el.get("text_color", "ink"), "space_after_pt": 3},
                margin_lr=0.09, margin_tb=0.04)


def _table(slide, el, rect, name):
    rows = [el["headers"], *el["rows"]]
    cols = len(rows[0])
    shape = slide.shapes.add_table(len(rows), cols, *(Inches(v) for v in rect))
    shape.name = name
    table = shape.table
    table.first_row = table.last_row = table.first_col = table.last_col = False
    table.horz_banding = table.vert_banding = False
    weights = el.get("col_widths", [1] * cols)
    full_width = shape.width
    # Normalize after scaling by the largest weight to avoid overflow in the sum.
    weights = [value / max(weights) for value in weights]
    used, cumulative = 0, 0
    total = sum(weights)
    for i, weight in enumerate(weights):
        cumulative += weight
        end = round(full_width * cumulative / total)
        table.columns[i].width = end - used
        used = end
    for row_idx, row in enumerate(rows):
        for col_idx, value in enumerate(row):
            cell = table.cell(row_idx, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb("bg")
            tf = cell.text_frame
            _write_text(tf, [[{"text": str(value)}]],
                        {"size_pt": el.get("size_pt", 14), "bold": row_idx == 0,
                         "valign": "middle", "line_spacing": 1.12, "align": "left" if col_idx == 0 else "center"})
            tf.margin_left = tf.margin_right = 0
            tf.margin_top = tf.margin_bottom = 0
            cell.margin_left = cell.margin_right = Inches(0.09)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tc_pr = cell._tc.get_or_add_tcPr()
            for edge in ("L", "R", "T", "B", "TlToBr", "BlToTr"):
                line = etree.Element(qn(f"a:ln{edge}"))
                tc_pr.insert(("L", "R", "T", "B", "TlToBr", "BlToTr").index(edge), line)
                stroke = None
                if row_idx == 0 and edge == "T" or row_idx == len(rows) - 1 and edge == "B":
                    stroke = (1.5, "ink")
                elif row_idx == 0 and edge == "B":
                    stroke = (0.75, "rule")
                if stroke:
                    width, color = stroke
                    line.set("w", str(int(Pt(width))))
                    fill = etree.SubElement(line, qn("a:solidFill"))
                    etree.SubElement(fill, qn("a:srgbClr"), val=str(rgb(color)))
                else:
                    etree.SubElement(line, qn("a:noFill"))


def _build_canvas(slide, spec, base_dir, notes):
    for i, el in enumerate(spec["elements"], start=1):
        kind = el["type"]
        name = f"canvas_{kind}_{i:02d}"
        if kind in ("arrow", "line"):
            _line(slide, el, name)
            continue
        if kind == "divider":
            x, y, length = el["x"], el["y"], el["length"]
            end = (x + length, y) if el.get("orientation", "h") == "h" else (x, y + length)
            _connector(slide, (x, y, *end), name, el.get("color", "divider_light"), el.get("width_pt", 0.75))
            continue
        if kind == "dot":
            d = el.get("diameter", 0.14)
            color = el.get("color", "navy")
            _box(slide, MSO_SHAPE.OVAL, (el["cx"] - d / 2, el["cy"] - d / 2, d, d),
                 name, fill=None if el.get("hollow") else color, color=color)
            continue
        rect = tuple(el[k] for k in ("x", "y", "w", "h"))
        if kind == "image":
            _image(slide, el, rect, name, base_dir)
        elif kind == "math":
            _math(slide, el, rect, name, notes)
        else:
            render = {"placeholder": _placeholder, "text": _text, "callout_box": _callout,
                      "callout_oval": _callout, "node": _node, "table": _table}[kind]
            render(slide, el, rect, name)


def build_deck(spec, output_path, *, base_dir=None, brand_config_path=None):
    brand, brand_dir = load_brand_config(brand_config_path)
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    # Remove the template's core metadata, including last editor and inherited timestamps.
    for prop in list(prs.core_properties._element):
        prs.core_properties._element.remove(prop)

    blank = prs.slide_layouts[6]
    meta = spec.get("meta", {})
    for i, s in enumerate(spec["slides"], start=1):
        slide = prs.slides.add_slide(blank)
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb("bg")
        notes = [s["notes"].strip()] if s.get("notes") else []
        layout = s["layout"]
        if layout == "cover":
            _build_cover(slide, s, meta, brand, brand_dir)
        elif layout == "closing":
            _build_closing(slide, s, meta, brand)
        else:
            _add_header_and_footer(slide, s["title"], i,
                                   header_style=s.get("header_style", spec.get("header_style", "rule")),
                                   brand=brand, brand_dir=brand_dir)
            if layout == "outline":
                _build_outline(slide, s)
            elif layout == "canvas":
                _build_canvas(slide, s, base_dir, notes)
            else:
                raise ValueError(f"Unsupported layout: {layout}")
        if notes:
            slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return output_path
