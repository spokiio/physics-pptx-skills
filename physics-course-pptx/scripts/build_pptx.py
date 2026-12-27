"""Build editable course slides from a validated spec."""

from __future__ import annotations

import io
import json
import math
import os
import tempfile
from itertools import combinations
from pathlib import Path

from lxml import etree
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from math_omml import latex_to_omml_element, omml_to_plain_fallback, render_latex_png, wrap_shape_in_mc_alternate_content
from text_layout import text_height, text_width
from themes import (
    CARD_TONES, CONTENT_BOTTOM, CONTENT_RIGHT, CONTENT_TOP, DEFAULT_THEME,
    FONT_SANS, FONT_SERIF, MARGIN_X, SECTION_HEADER_H, SLIDE_H, SLIDE_W, THEMES, rgb, set_run_font,
)

ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
VALIGN = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
RECT, ROUND, OVAL = MSO_SHAPE.RECTANGLE, MSO_SHAPE.ROUNDED_RECTANGLE, MSO_SHAPE.OVAL
SPACING = 1.18
FIGURE_FIELDS = ("legend_note", "citation", "caption")


def _path(raw, base_dir):
    path = Path(raw).expanduser()
    return base_dir / path if base_dir is not None else path


def _load_brand(path):
    if path is None:
        return {}, None
    path = Path(path).expanduser()
    config = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(config, dict) or config.keys() - {"logo", "logo_path", "footer", "footer_text"}:
        raise ValueError("Brand config accepts logo and footer (or logo_path and footer_text).")
    if any(not isinstance(v, str) for v in config.values()):
        raise ValueError("Brand logo and footer must be strings.")
    return config, path.parent


def _clean_bitmap(path):
    with Image.open(path) as source:
        upright = ImageOps.exif_transpose(source).convert("RGBA")
        # A fresh pixel buffer cannot inherit Pillow's EXIF, XMP, ICC or comment fields.
        return Image.frombytes("RGBA", upright.size, upright.tobytes())


def _png(bitmap):
    stream = io.BytesIO()
    bitmap.save(stream, format="PNG")
    stream.seek(0)
    return stream


def _fit(rect, aspect):
    x, y, w, h = rect
    fw = min(w, h * aspect)
    fh = min(h, w / aspect)
    return x + (w - fw) / 2, y + (h - fh) / 2, fw, fh


def _inside(inner, outer, tolerance=0):
    x, y, w, h = inner
    ox, oy, ow, oh = outer
    return (x >= ox - tolerance and y >= oy - tolerance
            and x + w <= ox + ow + tolerance and y + h <= oy + oh + tolerance)


def _intersects(a, b, gap=0):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return ax < bx + bw + gap and bx < ax + aw + gap and ay < by + bh + gap and by < ay + ah + gap


def _measure(text, width, size, *, bold=False, serif=False):
    if width <= 0:
        raise ValueError("Text needs a positive content width.")
    return text_height(text, max(0.001, width - 0.025), size, SPACING, bold=bold, serif=serif) + 0.03


def _room(name, need, available):
    if need > available + 0.0001:
        raise ValueError(f"{name} needs {need:.2f} in, with {available:.2f} in available. Enlarge the box or shorten its content.")


def _entry_runs(item):
    if isinstance(item, str):
        return [{"text": item}]
    label = [{"text": item["label"] + "  ", "bold": True}] if item.get("label") else []
    return [*label, {"text": item.get("text", item.get("detail", ""))}]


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
    key = "numbered" if "numbered" in el else "bullets"
    return [[{"text": f"{i}. " if key == "numbered" else "• "}, *_entry_runs(item)]
            for i, item in enumerate(el[key], 1)]


def _clip_arrow(source, target, gap=0.055):
    def center(rect):
        x, y, w, h = rect
        return x + w / 2, y + h / 2

    sx, sy = center(source)
    tx, ty = center(target)
    dx, dy = tx - sx, ty - sy
    length = math.hypot(dx, dy)
    if not length:
        return None
    ux, uy = dx / length, dy / length

    def radius(rect):
        return min(rect[2] / (2 * abs(ux)) if ux else math.inf,
                   rect[3] / (2 * abs(uy)) if uy else math.inf) + gap

    a, b = radius(source), radius(target)
    if length - a - b < 0.065:
        return None
    return sx + ux * a, sy + uy * a, tx - ux * b, ty - uy * b


def _segment_hits(points, rect, gap=0.025):
    x1, y1, x2, y2 = points
    x, y, w, h = rect
    lo, hi = 0.0, 1.0
    for start, delta, low, high in ((x1, x2 - x1, x - gap, x + w + gap),
                                    (y1, y2 - y1, y - gap, y + h + gap)):
        if abs(delta) < 1e-9:
            if not low <= start <= high:
                return False
            continue
        t0, t1 = sorted(((low - start) / delta, (high - start) / delta))
        lo, hi = max(lo, t0), min(hi, t1)
        if lo > hi:
            return False
    return True


class SlideWriter:
    def __init__(self, slide, theme, base_dir, notes):
        self.slide = slide
        self.theme = theme
        self.base_dir = base_dir
        self.notes = notes

    def stroke(self, shape, color, width, *, dashed=False, head="none"):
        shape.line.color.rgb = rgb(self.theme, color)
        shape.line.width = Pt(width)
        line = shape.line._get_or_add_ln()
        if dashed:
            etree.SubElement(line, qn("a:prstDash"), val="dash")
        if head == "both":
            etree.SubElement(line, qn("a:headEnd"), type="triangle")
        if head != "none":
            etree.SubElement(line, qn("a:tailEnd"), type="triangle")

    def line(self, points, name, color="rule", width=0.75, *, dashed=False, head="none"):
        shape = self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, *(Inches(v) for v in points))
        shape.name = name
        shape.shadow.inherit = False
        self.stroke(shape, color, width, dashed=dashed, head=head)
        return shape

    def box(self, rect, name, *, kind=RECT, fill=None, color=None, width=0.75, dashed=False):
        shape = self.slide.shapes.add_shape(kind, *(Inches(v) for v in rect))
        shape.name = name
        shape.shadow.inherit = False
        if kind == ROUND:
            shape.adjustments[0] = min(0.5, (3 / 72) / min(rect[2:]))
        if fill:
            shape.fill.solid()
            shape.fill.fore_color.rgb = rgb(self.theme, fill)
        else:
            shape.fill.background()
        if color:
            self.stroke(shape, color, width, dashed=dashed)
        else:
            shape.line.fill.background()
        return shape

    def write(self, tf, paragraphs, options, *, margin_lr=0, margin_tb=0):
        tf.clear()
        tf.word_wrap = True
        tf.auto_size = MSO_AUTO_SIZE.NONE
        tf.vertical_anchor = VALIGN[options.get("valign", "top")]
        tf.margin_left = tf.margin_right = Inches(margin_lr)
        tf.margin_top = tf.margin_bottom = Inches(margin_tb)
        for i, runs in enumerate(paragraphs):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = ALIGN[options.get("align", "left")]
            p.line_spacing = options.get("line_spacing", SPACING)
            p.space_after = Pt(options.get("space_after_pt", 0) if i + 1 < len(paragraphs) else 0)
            for part in runs or [{"text": ""}]:
                for j, line in enumerate(part["text"].split("\n")):
                    if j:
                        p.add_line_break()
                    run = p.add_run()
                    run.text = line
                    set_run_font(
                        run, self.theme, size_pt=part.get("size_pt", options.get("size_pt", 15)),
                        color=part.get("color", options.get("color", "ink")),
                        bold=part.get("bold", options.get("bold", False)),
                        italic=part.get("italic", options.get("italic", False)),
                        latin=FONT_SERIF if part.get("font", options.get("font")) == "serif" else FONT_SANS,
                    )

    def text(self, rect, name, text, **options):
        shape = self.slide.shapes.add_textbox(*(Inches(v) for v in rect))
        shape.name = name
        self.write(shape.text_frame, _text_paragraphs({"text": text}), options)
        return shape

    def measured(self, x, y, w, name, text, **options):
        h = _measure(text, w, options.get("size_pt", 15), bold=options.get("bold", False),
                     serif=options.get("font") == "serif")
        self.text((x, y, w, h), name, text, **options)
        return h

    def picture(self, stream, rect, name):
        shape = self.slide.shapes.add_picture(stream, *(Inches(v) for v in rect))
        shape.name = name
        # Suppress the filename-derived description generated by the image API.
        shape._element.nvPicPr.cNvPr.attrib.pop("descr", None)
        return shape

    def pill(self, rect, name, text, *, tone="neutral", size=12):
        x, y, w, h = rect
        _room(name, _measure(text, w - 0.20, size, bold=True) + 0.035, h)
        neutral = tone == "neutral"
        shape = self.box(rect, name, fill="badge_bg" if neutral else tone)
        self.write(shape.text_frame, [[{"text": text}]],
                   {"size_pt": size, "color": "accent" if neutral else "white", "bold": True,
                    "align": "center", "valign": "middle"}, margin_lr=0.10, margin_tb=0.015)
        return shape

    def pill_width(self, text, size=12):
        return max(0.43, text_width(text, size, bold=True) + 0.29)

    def marker(self, x, y, diameter, name, number, color="accent"):
        text = str(number)
        if len(text.splitlines()) != 1 or text_width(text, 12, bold=True) > diameter - 0.02:
            raise ValueError(f"{name} number needs to fit a {diameter:.2f} in circle at 12 pt.")
        shape = self.box((x, y, diameter, diameter), name, kind=OVAL, fill=color)
        self.write(shape.text_frame, [[{"text": text}]],
                   {"size_pt": 12, "color": "white", "bold": True, "align": "center", "valign": "middle",
                    "line_spacing": 1.0})
        shape.text_frame.word_wrap = False

    def header(self, slide, style, number):
        tag = slide.get("section_tag")
        left, right = 0.50, 12.83
        title_x, title_right = left, right
        if tag:
            w = min(2.8, self.pill_width(tag))
            self.pill((right - w, 0.27, w, 0.34), "section_tag", tag)
            title_right -= w + 0.22
        if style == "numbered":
            self.pill((left, 0.27, 0.49, 0.34), "header_number", f"{number:02d}")
            title_x += 0.67
        self.text((title_x, 0.18, title_right - title_x, 0.51), "slide_title", slide["title"], size_pt=30, bold=True)
        if slide.get("subtitle"):
            self.text((title_x, 0.69, title_right - title_x, 0.24), "slide_subtitle", slide["subtitle"],
                      size_pt=13, color="muted")
        if style == "rule":
            self.line((left, 0.95, right, 0.95), "header_rule")

    def footer(self, slide, number, brand, brand_dir, *, page=True):
        logo = brand.get("logo", brand.get("logo_path"))
        start = 0.50
        if logo:
            bitmap = _clean_bitmap(_path(logo, brand_dir))
            rect = _fit((start, 7.055, 0.79, 0.26), bitmap.width / bitmap.height)
            self.picture(_png(bitmap), rect, "brand_logo")
            start += 0.96
        note = slide.get("footer_note")
        footer = brand.get("footer", brand.get("footer_text"))
        text = "  ·  ".join(part for part in (note, footer) if part)
        if text:
            self.text((start, 7.08, 11.8 - start, 0.30), "footer_note", text, size_pt=12, color="muted")
        if page:
            self.text((12.21, 7.08, 0.62, 0.29), "page_number", f"{number:02d}", size_pt=12,
                      color="muted", align="right")

    def decoration(self):
        # Total horizontal span is 1.66 inches, under 15% of the slide width.
        for i, (x, y) in enumerate(((11.48, 0.66), (11.71, 0.89))):
            points = ((x, y + 0.54), (x + 0.49, y), (x + 1.43, y), (x + 0.94, y + 0.54), (x, y + 0.54))
            for j, (a, b) in enumerate(zip(points, points[1:])):
                self.line((*a, *b), f"decorative_{i}_{j}", "rule")

    def cover(self, slide, meta, *, theme_name):
        highlights = slide.get("highlights")
        bar_h = 0.06 if theme_name == "white_blue" else 0.04
        self.box((0, 0, SLIDE_W, bar_h), "cover_top_edge", fill="accent")
        if not highlights:
            self.decoration()
        x, y, w = 0.60, 1.33 if highlights else 1.78, 10.40
        if slide.get("badge"):
            y += self.measured(x, y, w, "cover_badge", slide["badge"], size_pt=12,
                               bold=True, color="accent") + 0.22
        y += self.measured(x, y, w, "cover_title", slide["title"], size_pt=32, bold=True)
        if slide.get("accent_rule", True):
            y += 0.18
            self.box((x, y, 1.70, 0.045), "cover_rule", fill="accent")
            y += 0.045
        if slide.get("subtitle"):
            y += 0.24
            y += self.measured(x, y, w, "cover_subtitle", slide["subtitle"], size_pt=18, color="body_ink")
        context = slide.get("context", meta.get("course"))
        if context:
            y += 0.29
            y += self.measured(x, y, w, "cover_context", context, size_pt=14, color="muted")
        attribution = "  ·  ".join(value for value in (slide.get("presenter", meta.get("presenter")),
                                                         slide.get("date", meta.get("date"))) if value)
        if attribution:
            y += 0.14
            y += self.measured(x, y, w, "cover_attribution", attribution, size_pt=14, color="muted")
        if highlights:
            gap = 0.34
            width = (SLIDE_W - 2 * x - (len(highlights) - 1) * gap) / len(highlights)
            preview_y = max(5.12, y + 0.36)
            _room("cover highlights", preview_y + 0.54, CONTENT_BOTTOM)
            for i, item in enumerate(highlights, 1):
                self.card({"title": item["label"], "body": item["detail"], "variant": "top_rule",
                           "title_size_pt": 15, "body_size_pt": 14},
                          (x + (i - 1) * (width + gap), preview_y, width, CONTENT_BOTTOM - preview_y),
                          f"comp_{i:02d}__cover_highlight__")
        else:
            _room("cover", y, CONTENT_BOTTOM)

    def outline(self, slide, number):
        items = slide["items"]
        self.header(slide, "rule", number)
        cols = 1 if len(items) <= 5 else 2
        rows = math.ceil(len(items) / cols)
        w = 9.85 if cols == 1 else 5.96
        stride = min(1.20, 5.53 / rows)
        row_h = stride - 0.17
        _room("outline rows", 0.39, row_h)
        for i, item in enumerate(items):
            col, row = divmod(i, rows)
            x = 1.18 if cols == 1 else 0.60 + col * 6.18
            y = 1.28 + row * stride
            self.box((x, y, w, row_h), f"layout_outline_{i}_frame", fill="panel_tint")
            self.box((x, y, 2.25 / 72, row_h), f"outline_accent_{i}", fill="accent")
            self.marker(x + 0.20, y + (row_h - 0.36) / 2, 0.36, f"outline_number_{i}", f"{i+1:02d}")
            label, detail = (item, "") if isinstance(item, str) else (item["label"], item.get("detail", ""))
            paragraphs = [[{"text": label, "size_pt": 16, "bold": True}]]
            if detail:
                paragraphs.append([{"text": detail, "size_pt": 13, "color": "body_ink"}])
            # Keep the background editable independently of the content frame.
            text = self.slide.shapes.add_textbox(Inches(x + 0.94), Inches(y + 0.046), Inches(w - 1.14),
                                                       Inches(row_h - 0.092))
            text.name = f"outline_item_{i}"
            self.write(text.text_frame, paragraphs, {"valign": "middle", "space_after_pt": 3})

    def section_divider(self, slide):
        self.decoration()
        x, y, w = 0.60, 2.45, 10.4
        if "number" in slide:
            label = f"第 {slide['number']:02d} 节" if isinstance(slide["number"], int) else slide["number"]
            y += self.measured(x, y, w, "section_index", label, size_pt=18, bold=True, color="accent") + 0.20
        self.box((x, y, 1.60, 0.045), "section_rule", fill="accent")
        y += 0.27
        y += self.measured(x, y, w, "slide_title", slide["title"], size_pt=32, bold=True)
        if slide.get("subtitle"):
            y += 0.22
            y += self.measured(x, y, w, "section_subtitle", slide["subtitle"], size_pt=18, color="body_ink")
        _room("section divider", y, CONTENT_BOTTOM)

    def closing(self, slide, number):
        self.header(slide, "rule", number)
        x, y, w = 0.50, 1.36, 12.33
        if slide.get("takeaway"):
            text = slide["takeaway"]
            h = _measure(text, w - 28 / 72, 17, bold=True) + 24 / 72
            _room("closing takeaway", y + h, 6.92)
            self.card({"variant": "callout", "title": text}, (x, y, w, h), "comp_01__closing__")
            y += h + 0.42
        if slide.get("references"):
            y += self.measured(x, y, w, "reference_heading", "参考资料", size_pt=13, bold=True, color="muted") + 0.09
            for i, ref in enumerate(slide["references"]):
                h = _measure(ref, w, 12, serif=True)
                _room("closing references", y + h, 6.92)
                self.text((x, y, w, h), f"reference_{i}", ref, size_pt=12, color="muted", font="serif")
                y += h + 0.045

    def label(self, caption, cx, y, name, color, size, *, max_width=3.0):
        w = min(max_width, max(0.36, text_width(caption, size) + 0.09))
        h = _measure(caption, w, size)
        x = max(MARGIN_X, min(cx - w / 2, CONTENT_RIGHT - w))
        y = max(CONTENT_TOP, min(y, CONTENT_BOTTOM - h))
        self.text((x, y, w, h), name + "_annotation", caption, size_pt=size, color=color, align="center")

    def connector(self, el, name):
        x1, y1, x2, y2 = points = tuple(el[k] for k in ("x1", "y1", "x2", "y2"))
        color = el.get("color", "accent" if el["type"] == "arrow" else "rule")
        self.line(points, name, color, el.get("width_pt", 1.5), dashed=el.get("dashed", False),
                  head=el.get("head", "end" if el["type"] == "arrow" else "none"))
        if el.get("label"):
            size = el.get("label_size_pt", 12)
            self.label(el["label"], (x1 + x2) / 2, (y1 + y2) / 2 - size * SPACING / 72 - 0.10,
                       name, el.get("label_color", color), size)

    def callout(self, el, rect, name):
        x, y, w, h = rect
        color = el.get("color", "alert")
        self.box(rect, name, kind=OVAL if el["type"] == "callout_oval" else RECT, color=color,
                 width=el.get("width_pt", 1.25), dashed=el.get("dashed", False))
        if el.get("label"):
            label = el["label"]
            size = el.get("label_size_pt", 12)
            width = min(3, max(0.36, text_width(label, size) + 0.09))
            ht = _measure(label, width, size)
            positions = {"top": (x + w / 2, y - ht - 0.045), "bottom": (x + w / 2, y + h + 0.045),
                         "right": (x + w + width / 2 + 0.045, y + (h - ht) / 2),
                         "left": (x - width / 2 - 0.045, y + (h - ht) / 2)}
            self.label(label, *positions[el.get("label_pos", "top")], name, el.get("label_color", color), size)

    def free_text(self, el, rect, name):
        x, y, w, h = rect
        if el.get("accent_bar"):
            self.line((x + 0.025, y, x + 0.025, y + h), name + "_accent", el["accent_bar"], 2)
            inset = min(0.14, w / 4)
            rect = x + inset, y, w - inset, h
        shape = self.slide.shapes.add_textbox(*(Inches(v) for v in rect))
        shape.name = name
        role = el.get("role")
        defaults = {"size_pt": 22, "bold": True} if role == "hero_title" else {"color": "body_ink"}
        if role == "citation":
            defaults = {"size_pt": 12, "font": "serif", "color": "muted"}
        self.write(shape.text_frame, _text_paragraphs(el), {**defaults, **el},
                   margin_lr=0.025, margin_tb=0.017)

    def figure(self, el, rect, name):
        x, y, w, h = rect
        show_meta = el.get("show_meta", True)
        fields = [(key, el[key]) for key in FIGURE_FIELDS if el.get(key) and (show_meta or key == "caption")]
        sizes = [_measure(text, w, 13 if key == "caption" else 12, serif=key != "caption") for key, text in fields]
        space = sum(sizes) + 0.034 * len(fields) + (0.04 if fields else 0)
        _room(name, space + 0.20, h)
        visual = x, y, w, h - space
        if el["type"] == "placeholder":
            if "aspect_ratio" in el:
                a, b = map(float, el["aspect_ratio"].split(":"))
                visual = _fit(visual, a / b)
            shape = self.box(visual, name, fill="placeholder_bg", color="placeholder_border", width=1, dashed=True)
            rows = [[{"text": el["label"], "size_pt": 15, "bold": True}]]
            if el.get("hint"):
                rows.append([{"text": el["hint"], "size_pt": 12, "color": "muted"}])
            self.write(shape.text_frame, rows, {"align": "center", "valign": "middle", "space_after_pt": 4},
                       margin_lr=0.12, margin_tb=0.065)
        else:
            bitmap = _clean_bitmap(_path(el["path"], self.base_dir))
            if "crop" in el:
                x0, y0, x1, y1 = el["crop"]
                iw, ih = bitmap.size
                bitmap = bitmap.crop((math.floor(x0 * iw), math.floor(y0 * ih), math.ceil(x1 * iw), math.ceil(y1 * ih)))
            aspect = bitmap.width / bitmap.height
            fill = el.get("fit") == "fill"
            if not fill:
                visual = _fit(visual, aspect)
            picture = self.picture(_png(bitmap), visual, name)
            if fill:
                box_aspect = w / visual[3]
                if aspect > box_aspect:
                    picture.crop_left = picture.crop_right = (1 - box_aspect / aspect) / 2
                elif aspect < box_aspect:
                    picture.crop_top = picture.crop_bottom = (1 - aspect / box_aspect) / 2
        bottom = visual[1] + visual[3] + 0.055
        for (key, value), ht in zip(fields, sizes, strict=True):
            caption = key == "caption"
            self.text((x, bottom, w, ht), f"{name}_{key}", value, size_pt=13 if caption else 12,
                      color="ink" if caption else "muted", font="sans" if caption else "serif",
                      align=el.get("meta_align", "center"))
            bottom += ht + 0.034

    def node(self, el, rect, name):
        shape = self.box(rect, name, kind=ROUND if el.get("shape") == "round_rect" else RECT,
                         fill=el.get("fill", "card_bg"), color=el.get("border_color", "card_border"))
        rows = [[{"text": el["text"], "bold": True, "size_pt": el.get("size_pt", 15)}]]
        if el.get("subtext"):
            rows.append([{"text": el["subtext"], "size_pt": 12, "color": "muted"}])
        self.write(shape.text_frame, rows, {"color": el.get("text_color", "ink"), "align": "center",
                                          "valign": "middle", "space_after_pt": 3}, margin_lr=0.10, margin_tb=0.05)

    def equation(self, el, rect, name):
        x, y, w, h = rect
        mode, latex = el.get("mode", "omml"), el["latex"].strip()
        size, color = el.get("size_pt", 20), str(rgb(self.theme, el.get("color", "ink")))
        png, pw, ph = render_latex_png(latex, font_size=size, color_hex=color)
        nw, nh = pw / 300, ph / 300
        _room(name + " equation width", nw, w)
        _room(name + " equation height", nh, h)
        self.notes.append(f"[Equation LaTeX ({mode.upper()})] {latex}")
        if mode == "png":
            self.picture(io.BytesIO(png), (x + (w - nw) / 2, y + (h - nh) / 2, nw, nh), name)
            return
        shape = self.slide.shapes.add_textbox(*(Inches(v) for v in rect))
        shape.name = name
        self.write(shape.text_frame, [[]], {"align": "center", "valign": "middle", "size_pt": size})
        paragraph = shape.text_frame.paragraphs[0]._p
        for run in list(paragraph.findall(qn("a:r"))):
            paragraph.remove(run)
        omml = latex_to_omml_element(latex, size_pt=size, color_hex=color)
        paragraph.append(omml)
        wrap_shape_in_mc_alternate_content(shape._element, omml_to_plain_fallback(omml),
                                           size_pt=size, color_hex=color)

    def math(self, el, rect, name):
        x, y, w, h = rect
        style = el.get("style", "plain")
        if style == "framed":
            self.box(rect, name + "_frame", color="card_border")
            x, w = x + 0.075, w - 0.15
        elif style == "rule_left":
            self.line((x + 0.025, y, x + 0.025, y + h), name + "_accent", "accent", 2)
            x, w = x + 0.10, w - 0.10
        cap = el.get("caption")
        cap_h = _measure(cap, w, 12) if cap else 0
        eq_h = h - cap_h - (0.045 if cap else 0)
        self.equation(el, (x, y, w, eq_h), name)
        if cap:
            self.text((x, y + eq_h + 0.045, w, cap_h), name + "_caption", cap, size_pt=12, color="muted", align="center")

    def table(self, el, rect, name):
        rows = [el["headers"], *el["rows"]]
        cols = len(rows[0])
        shape = self.slide.shapes.add_table(len(rows), cols, *(Inches(v) for v in rect))
        shape.name = name
        table = shape.table
        table.first_row = table.last_row = table.first_col = table.last_col = False
        table.horz_banding = table.vert_banding = False
        weights = el.get("col_widths", [1] * cols)
        weights = [value / max(weights) for value in weights]
        size = el.get("size_pt", 14)
        widths = [rect[2] * weight / sum(weights) for weight in weights]
        heights = [max(_measure(str(value), w - 0.18, size, bold=i == 0) for value, w in zip(row, widths, strict=True))
                   + 0.08 for i, row in enumerate(rows)]
        extra = (rect[3] - sum(heights)) / len(heights)
        _room(name, sum(heights), rect[3])
        full_width, full_height = shape.width, shape.height
        for axis, values, extent, attribute in ((table.columns, widths, full_width, "width"),
                                                (table.rows, [h + max(extra, 0) for h in heights], full_height, "height")):
            used = 0
            for i, (dimension, value) in enumerate(zip(axis, values, strict=True)):
                end = extent if i + 1 == len(values) else used + Inches(value)
                setattr(dimension, attribute, end - used)
                used = end
        header_fill = "accent_tint" if el.get("tinted_header") else "panel_tint"
        row_rules = [(1.5, "ink"), (0.75, "rule"), *([(0.5, "card_border")] * (len(rows) - 2)), (1.5, "ink")]
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                cell = table.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(self.theme, header_fill if r == 0 else "card_bg")
                self.write(cell.text_frame, [[{"text": str(value)}]],
                           {"size_pt": size, "bold": r == 0, "valign": "middle",
                            "color": "ink" if r == 0 else "body_ink",
                            "align": "left" if c == 0 else "center"})
                cell.margin_left = cell.margin_right = Inches(0.09)
                cell.margin_top = cell.margin_bottom = Inches(0.03)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                for i, edge in enumerate(("L", "R", "T", "B", "TlToBr", "BlToTr")):
                    line = etree.Element(qn(f"a:ln{edge}"))
                    cell._tc.get_or_add_tcPr().insert(i, line)
                    stroke = {"T": row_rules[r], "B": row_rules[r + 1]}.get(edge)
                    if stroke is None:
                        etree.SubElement(line, qn("a:noFill"))
                    else:
                        width, color = stroke
                        line.set("w", str(int(Pt(width))))
                        fill = etree.SubElement(line, qn("a:solidFill"))
                        etree.SubElement(fill, qn("a:srgbClr"), val=str(rgb(self.theme, color)))

    def card_surface(self, el, rect, prefix):
        x, y, w, h = rect
        variant = el.get("variant", "boxed")
        tone = el.get("tone", "surface")
        color = el.get("accent_color", "accent")
        fill = CARD_TONES[tone]
        if variant == "top_rule":
            self.box(rect, prefix + "outer")
            self.box((x, y, w, 2.25 / 72), prefix + "accent", fill=el.get("accent_color", "ink"))
            return x, y + 0.15, w, h - 0.20
        if variant == "callout":
            self.box(rect, prefix + "outer", fill="panel_tint" if tone == "surface" else fill)
            self.box((x, y, 3 / 72, h), prefix + "accent", fill=color)
        else:
            self.box(rect, prefix + "outer", fill=fill, color="card_border")
            accent = el.get("accent", "none")
            if accent == "left":
                self.box((x, y, 2.5 / 72, h), prefix + "accent", fill=color)
            elif accent == "top":
                self.box((x, y, w, 2.5 / 72), prefix + "accent", fill=color)
        return x + 14 / 72, y + 12 / 72, w - 28 / 72, h - 24 / 72

    def card(self, el, rect, prefix):
        x, y, w, h = self.card_surface(el, rect, prefix)
        bottom = y + h
        if el.get("badge"):
            self.pill((x, y, min(w, self.pill_width(el["badge"])), 0.34), prefix + "badge", el["badge"])
            y += 0.45
        if el.get("kicker"):
            y += self.measured(x, y, w, prefix + "kicker", el["kicker"], size_pt=12,
                               bold=True, color="accent") + 0.055
        title_size = el.get("title_size_pt", 17)
        title_h = _measure(el["title"], w, title_size, bold=True)
        _room(prefix + "title", title_h, bottom - y)
        self.text((x, y, w, title_h), prefix + "title", el["title"], size_pt=title_size, bold=True)
        y += title_h + 0.07
        if not any(k in el for k in ("body", "bullets", "items")):
            return
        if "body" in el:
            runs = _text_paragraphs({"text": el["body"]})
        elif "bullets" in el:
            runs = _text_paragraphs(el)
        else:
            runs = [_entry_runs(item) for item in el["items"]]
        body_size = el.get("body_size_pt", 15)
        body_h = sum(_measure("".join(run["text"] for run in paragraph), w, body_size,
                              bold=any(run.get("bold") for run in paragraph)) for paragraph in runs)
        body_h += (len(runs) - 1) * 4 / 72
        _room(prefix + "body", body_h, bottom - y)
        shape = self.slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(body_h))
        shape.name = prefix + "body"
        self.write(shape.text_frame, runs, {"size_pt": body_size, "space_after_pt": 4, "color": "body_ink"})

    def equation_card(self, el, rect, prefix):
        tone = "accent_tint" if el.get("tone") == "accent_tint" else "tint"
        x, y, w, h = self.card_surface({**el, "variant": "callout", "tone": tone}, rect, prefix)
        end = y + h
        if el.get("title"):
            y += self.measured(x, y, w, prefix + "title", el["title"], size_pt=15, bold=True, color="accent") + 0.09
        symbols = el["symbols"]
        rows = [("symbols", "符号：" + ("，".join(symbols) if isinstance(symbols, list) else symbols)),
                ("condition", "成立条件：" + el["condition"])]
        sizes = [_measure(value, w, 13) for _, value in rows]
        strip_y = end - sum(sizes) - 0.045
        divider_y = strip_y - 0.105
        self.equation(el, (x, y, w, divider_y - y - 0.07), prefix + "equation")
        self.line((x, divider_y, x + w, divider_y), prefix + "divider")
        for (key, value), ht in zip(rows, sizes, strict=True):
            self.text((x, strip_y, w, ht), prefix + key, value, size_pt=13,
                      color="body_ink", valign="middle")
            strip_y += ht + 0.045

    def section_header(self, el, rect, prefix):
        x, y, w, h = rect
        rule = 0.75 / 72
        size = 14
        text_h = _measure(el["text"], w, size, bold=True)
        _room(prefix + "text and rule", text_h + rule + 0.02, h)
        self.box(rect, prefix + "outer")
        self.text((x, y, w, text_h), prefix + "label", el["text"], size_pt=size, bold=True,
                  color=el.get("color", "ink"))
        rule_y = y + min(h - rule, text_h + 0.09)
        self.box((x, rule_y, w, rule), prefix + "rule", fill="ink")

    def numbered_list(self, el, rect, prefix):
        x, y, w, h = rect
        diameter, indent, gap = 0.28, 0.42, 0.16
        title_size, body_size = el.get("title_size_pt", 16), el.get("body_size_pt", 14)
        width = w - indent
        color = el.get("accent_color", "accent")
        bottom = y + h
        self.box(rect, prefix + "outer")
        for i, item in enumerate(el["items"], 1):
            name = f"{prefix}item_{i:02d}_"
            title = item["title"]
            detail = item.get("detail")
            title_h = _measure(title, width, title_size, bold=True)
            detail_y = y + max(diameter, title_h) + 0.025
            detail_h = _measure(detail, width, body_size) if detail else 0
            end = detail_y + detail_h if detail else y + max(diameter, title_h)
            _room(name + "content height", end - y, bottom - y)
            self.marker(x, y, diameter, name + "number", item.get("number", i), color)
            self.text((x + indent, y, width, max(diameter, title_h)), name + "title", title,
                      size_pt=title_size, bold=True, valign="middle")
            if detail:
                self.text((x + indent, detail_y, width, detail_h), name + "detail", detail,
                          size_pt=body_size, color="body_ink")
            y = end + gap

    def step_flow(self, el, rect, prefix):
        x, y, w, h = rect
        self.box(rect, prefix + "outer")
        steps = el["steps"]
        horizontal = el.get("orientation", "h") == "h"
        color = el.get("accent_color", "accent")
        gap = 0.33 if horizontal else 0.28
        span = ((w if horizontal else h) - (len(steps) - 1) * gap) / len(steps)
        _room(prefix + "step size", 0.32, span)
        frames = [(x + i * (span + gap), y, span, h) if horizontal else (x, y + i * (span + gap), w, span)
                  for i in range(len(steps))]
        for i, (source, target) in enumerate(zip(frames, frames[1:]), 1):
            self.line(_clip_arrow(source, target), f"{prefix}arrow_{i:02d}", "muted", 1.25, head="end")
        for i, (step, frame) in enumerate(zip(steps, frames, strict=True), 1):
            self.step(step, frame, f"{prefix}step_{i:02d}", i, color, horizontal)

    def step(self, step, frame, name, i, color, horizontal):
        x, y, w, h = frame
        self.box(frame, name, fill="card_bg", color="card_border")
        self.box((x, y, w, 2.25 / 72), name + "_accent", fill=color)
        vpad = 0.12 if horizontal else 0.075
        px, py = x + 0.13, y + vpad
        usable_w, bottom = w - 0.26, y + h - vpad
        number_y = py if horizontal else y + (h - 0.32) / 2
        self.marker(px, number_y, 0.32, name + "_number", i, color)
        title_x, title_y, title_w = px, py + 0.40, usable_w
        if not horizontal:
            title_x, title_y, title_w = px + 0.64, py, usable_w - 0.64
        if step.get("record"):
            record = step["record"]
            available = usable_w if horizontal else min(usable_w * 0.34, 2.7)
            rw = min(available, self.pill_width(record))
            rh = max(0.32, _measure(record, rw - 0.20, 12, bold=True) + 0.045)
            self.pill((px if horizontal else px + usable_w - rw, bottom - rh, rw, rh), name + "_record", record)
            if horizontal:
                bottom -= rh + 0.085
            else:
                title_w -= rw + 0.12
        if step.get("tag"):
            tag = step["tag"]
            tag_w = min(usable_w - 0.57 if horizontal else title_w, self.pill_width(tag))
            if horizontal:
                self.pill((px + usable_w - tag_w, py, tag_w, 0.32), name + "_tag", tag)
            else:
                self.pill((title_x + title_w - tag_w, py, tag_w, 0.32), name + "_tag", tag)
                title_w -= tag_w + 0.09
        title_h = _measure(step["title"], title_w, 15, bold=True)
        _room(name + " title", title_y + title_h, bottom)
        self.text((title_x, title_y, title_w, title_h), name + "_title", step["title"],
                  size_pt=15, bold=True)
        if step.get("detail"):
            top = title_y + title_h + 0.045
            detail_h = _measure(step["detail"], title_w, 12)
            _room(name + " detail", top + detail_h, bottom)
            self.text((title_x, top, title_w, detail_h), name + "_detail", step["detail"], size_pt=12, color="body_ink")

    def cycle_diagram(self, el, rect, prefix):
        x, y, w, h = rect
        self.box(rect, prefix + "outer")
        footer = [(key, el[key], _measure(el[key], w - 0.18, 12, serif=True)) for key in ("legend_note", "citation")]
        footer_y = y + h - sum(row[2] for row in footer) - 0.07
        self.line((x + 0.09, footer_y - 0.075, x + w - 0.09, footer_y - 0.075), prefix + "divider")
        fy = footer_y
        for key, value, ht in footer:
            self.text((x + 0.09, fy, w - 0.18, ht), prefix + key, value, size_pt=12, color="muted", font="serif")
            fy += ht + 0.035

        region = (x + 0.11, y + 0.08, w - 0.22, footer_y - y - 0.25)
        bx, by, bw, bh = region
        if el.get("boundary_label"):
            self.box(region, prefix + "boundary", color="rule", dashed=True)
            ht = self.measured(bx + 0.13, by + 0.06, bw - 0.26, prefix + "boundary_label",
                               el["boundary_label"], size_pt=12, bold=True, color="muted")
            region = bx + 0.12, by + ht + 0.11, bw - 0.24, bh - ht - 0.21
        nodes, arrows, labels, center = _cycle_layout(el, region)
        for i, arrow in enumerate(arrows, 1):
            self.line(arrow, f"{prefix}arrow_{i:02d}", "accent", 1.2, head="end")
        for i, (node, area) in enumerate(zip(el["nodes"], nodes, strict=True), 1):
            role = node.get("role", "normal")
            name = f"{prefix}node_{i:02d}"
            shape = self.box(area, name, fill="accent_tint" if role == "accent" else "card_bg", color="rule")
            if role != "normal":
                nx, ny, nw, _ = area
                self.box((nx, ny, nw, 2.25 / 72), name + "_accent", fill=role)
            rows = [[{"text": node["label"], "bold": True, "size_pt": 14,
                      "color": "ink" if role == "normal" else role}]]
            if node.get("detail"):
                rows.append([{"text": node["detail"], "size_pt": 12, "color": "body_ink"}])
            self.write(shape.text_frame, rows, {"align": "center", "valign": "middle", "space_after_pt": 2},
                       margin_lr=0.10, margin_tb=0.04)
        if center:
            shape = self.box(center, prefix + "center", fill="panel_tint")
            rows = [[{"text": el["center_label"], "bold": True, "size_pt": 14}]]
            if el.get("center_sublabel"):
                rows.append([{"text": el["center_sublabel"], "size_pt": 12, "color": "muted"}])
            self.write(shape.text_frame, rows, {"align": "center", "valign": "middle", "space_after_pt": 2},
                       margin_lr=0.13, margin_tb=0.04)
        for i, value, area in labels:
            self.text(area, f"{prefix}edge_{i:02d}", value, size_pt=12, color="body_ink", align="center")

    def canvas(self, slide):
        renderers = {"image": self.figure, "placeholder": self.figure, "text": self.free_text,
                     "math": self.math, "callout_box": self.callout, "callout_oval": self.callout,
                     "node": self.node, "table": self.table}
        composites = {"card": self.card, "equation_card": self.equation_card,
                      "step_flow": self.step_flow, "cycle_diagram": self.cycle_diagram,
                      "section_header": self.section_header, "numbered_list": self.numbered_list}
        for i, el in enumerate(slide["elements"], 1):
            kind = el["type"]
            name = f"canvas_{kind}_{i:02d}"
            prefix = f"comp_{i:02d}__{kind}__"
            try:
                if kind in ("arrow", "line"):
                    self.connector(el, name)
                elif kind == "divider":
                    x, y, length = el["x"], el["y"], el["length"]
                    end = (x, y + length) if el.get("orientation") == "v" else (x + length, y)
                    self.line((x, y, *end), name, el.get("color", "rule"), el.get("width_pt", 0.75),
                              dashed=el.get("dashed", False))
                elif kind == "dot":
                    d = el.get("diameter", 0.14)
                    color = el.get("color", "accent")
                    self.box((el["cx"] - d / 2, el["cy"] - d / 2, d, d), name, kind=OVAL,
                             fill=None if el.get("hollow") else color, color=color)
                else:
                    height = el.get("h", SECTION_HEADER_H) if kind == "section_header" else el["h"]
                    rect = el["x"], el["y"], el["w"], height
                    if kind == "numbered_list":
                        prefix = f"comp_{i:02d}__nlist__"
                    if kind == "badge":
                        self.pill(rect, prefix + "outer", el["text"], tone=el.get("tone", "neutral"),
                                  size=el.get("size_pt", 12))
                    elif kind in composites:
                        composites[kind](el, rect, prefix)
                    else:
                        renderers[kind](el, rect, name)
            except (OSError, ValueError) as exc:
                raise ValueError(f"elements[{i - 1}] ({kind}): {exc}") from exc


def _cycle_label_layout(values, arrows, obstacles, region, center):
    choices = []
    for i, value in enumerate(values, 1):
        if not value:
            continue
        x1, y1, x2, y2 = arrows[i - 1]
        mx, my = (x1 + x2) / 2, (y1 + y2) / 2
        dx, dy = x2 - x1, y2 - y1
        length = math.hypot(dx, dy)
        ux, uy = dx / length, dy / length
        nx, ny = uy, -ux
        if nx * (mx - center[0]) + ny * (my - center[1]) < 0:
            nx, ny = -nx, -ny
        w = min(2.0, text_width(value, 12) + 0.075)
        h = _measure(value, w, 12)
        offset = abs(nx) * w / 2 + abs(ny) * h / 2
        candidates = []
        for sign in (1, -1):
            for extra in (0.065, 0.18, 0.32, 0.48, 0.65):
                for along in (0, -0.15, 0.15, -0.31, 0.31):
                    cx = mx + sign * nx * (offset + extra) + along * ux
                    cy = my + sign * ny * (offset + extra) + along * uy
                    area = cx - w / 2, cy - h / 2, w, h
                    if (_inside(area, region) and not any(_intersects(area, ob, 0.04) for ob in obstacles)
                            and not any(_segment_hits(arrow, area) for arrow in arrows)):
                        candidates.append(area)
        if not candidates:
            return None
        choices.append((i, value, candidates))
    choices.sort(key=lambda pair: len(pair[2]))

    def place(index, placed):
        if index == len(choices):
            return sorted(placed)
        i, value, candidates = choices[index]
        for area in candidates:
            if not any(_intersects(area, prior[2], 0.03) for prior in placed):
                solution = place(index + 1, [*placed, (i, value, area)])
                if solution is not None:
                    return solution
        return None

    return place(0, [])


def _cycle_layout(el, region):
    x, y, w, h = region
    cx, cy = x + w / 2, y + h / 2
    count = len(el["nodes"])
    direction = -1 if el.get("direction", "cw") == "ccw" else 1
    center = None
    if el.get("center_label"):
        label, detail = el["center_label"], el.get("center_sublabel", "")
        cw = min(w * 0.37, max(1.25, text_width(label, 14, bold=True) + 0.45, text_width(detail, 12) + 0.45))
        ch = _measure(label, cw - 0.26, 14, bold=True) + 0.14
        if detail:
            ch += _measure(detail, cw - 0.26, 12) + 0.027
        center = cx - cw / 2, cy - ch / 2, cw, ch
        if not _inside(center, region):
            raise ValueError("The center label needs a taller or wider cycle diagram.")
    for fraction in (0.27, 0.24, 0.21, 0.18):
        nw = min(2.55, w * fraction)
        if nw < 0.60:
            continue
        heights = []
        for node in el["nodes"]:
            size = _measure(node["label"], nw - 0.20, 14, bold=True) + 0.11
            if node.get("detail"):
                size += _measure(node["detail"], nw - 0.20, 12) + 0.027
            heights.append(size)
        nh = max(0.49, *heights)
        for phase in range(2):
            for margin in (0.0, 0.13, 0.24):
                rx, ry = (w - nw) / 2 - margin, (h - nh) / 2 - margin
                if min(rx, ry) <= 0:
                    continue
                angles = [-math.pi / 2 + math.pi / count * phase + direction * math.tau * i / count
                          for i in range(count)]
                nodes = [(cx + rx * math.cos(a) - nw / 2, cy + ry * math.sin(a) - nh / 2, nw, nh)
                         for a in angles]
                obstacles = nodes + ([center] if center else [])
                if any(_intersects(a, b, 0.09) for a, b in combinations(obstacles, 2)):
                    continue
                arrows = [_clip_arrow(a, b) for a, b in zip(nodes, nodes[1:] + nodes[:1], strict=True)]
                if any(arrow is None or any(_segment_hits(arrow, ob) for ob in obstacles) for arrow in arrows):
                    continue
                labels = _cycle_label_layout(el.get("edges", []), arrows, obstacles, region, (cx, cy))
                if labels is not None:
                    return nodes, arrows, labels, center
    raise ValueError("Cycle nodes, arrows and labels need more room. Enlarge the diagram or shorten its labels.")


def build_deck(spec, output_path, *, base_dir=None, brand_config_path=None):
    brand, brand_dir = _load_brand(brand_config_path)
    theme_name = spec.get("theme", DEFAULT_THEME)
    theme = THEMES[theme_name]
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(SLIDE_W), Inches(SLIDE_H)
    core = prs.core_properties._element
    for child in list(core):
        core.remove(child)
    core.attrib.clear()
    core.text = None
    blank = prs.slide_layouts[6]
    meta = spec.get("meta", {})
    for i, options in enumerate(spec["slides"], 1):
        slide = prs.slides.add_slide(blank)
        layout = options["layout"]
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = rgb(theme, "canvas" if layout in ("canvas", "outline") else "section_tint")
        notes = [options["notes"].strip()] if options.get("notes") else []
        writer = SlideWriter(slide, theme, base_dir, notes)
        style = options.get("header_style", spec.get("header_style", "rule"))
        try:
            if layout == "cover":
                writer.cover(options, meta, theme_name=theme_name)
            elif layout == "canvas":
                writer.header(options, style, i)
                writer.canvas(options)
            elif layout == "section_divider":
                writer.section_divider(options)
            else:
                getattr(writer, layout)(options, i)
            writer.footer(options, i, brand, brand_dir, page=layout != "cover")
        except (OSError, ValueError) as exc:
            raise ValueError(f"Slide {i} ({layout}): {exc}") from exc
        if notes:
            slide.notes_slide.notes_text_frame.text = "\n\n".join(notes)
    destination = Path(output_path)
    destination.parent.mkdir(parents=True, exist_ok=True)
    # Save beside the destination and publish only after the package is complete.
    with tempfile.NamedTemporaryFile(dir=destination.parent, suffix=".pptx", delete=False) as tmp:
        staged = Path(tmp.name)
    try:
        prs.save(str(staged))
        os.replace(staged, destination)
    finally:
        staged.unlink(missing_ok=True)
    return destination
