"""Audit built PPTX objects and render a headless Pillow layout preview."""

from __future__ import annotations

import io
import math
import re
import zipfile
from dataclasses import asdict, dataclass
from itertools import combinations
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

from design_tokens import CONTENT_BOTTOM, CONTENT_RIGHT, CONTENT_TOP, MARGIN_X
from lint_deck import STALE_TOKENS, shared_metadata_missing
from math_omml import A14_NS, A_NS, MC_NS, M_NS, P_NS, render_latex_png
from text_layout import EMU_PER_IN, _load_pil_font, layout_textframe, paragraph_height, rgb_tuple

NS = {"m": M_NS, "a": A_NS, "a14": A14_NS, "mc": MC_NS, "p": P_NS}
OMML_NOTE = re.compile(r"^\[Equation LaTeX \(OMML\)\] ([^\r\n]+)$", re.M)
OVERLAY = re.compile(r"^canvas_(?:callout_box|callout_oval|arrow|line|divider|dot)_|_(?:annotation|callout|frame|accent)$")


@dataclass
class VerifyIssue:
    severity: str
    slide: int
    rule: str
    message: str


def _xpath(el, path):
    return etree._Element.xpath(el, path, namespaces=NS)


def _overlap(a, b):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    width = min(ax + aw, bx + bw) - max(ax, bx)
    height = min(ay + ah, by + bh) - max(ay, by)
    return max(0, width) * max(0, height) / max(1e-10, min(aw * ah, bw * bh))


def _xml_rect(shape):
    transforms = _xpath(shape, "./p:spPr/a:xfrm")
    if not transforms:
        return None
    xf = transforms[0]
    off, ext = xf.find(f"{{{A_NS}}}off"), xf.find(f"{{{A_NS}}}ext")
    if off is None or ext is None:
        return None
    return tuple(int(v) / EMU_PER_IN for v in (off.get("x"), off.get("y"), ext.get("cx"), ext.get("cy")))


def _xml_name(shape):
    properties = _xpath(shape, "./p:nvSpPr/p:cNvPr")
    return properties[0].get("name", "omml_shape") if properties else "omml_shape"


def _extract_omml_note_equations(slide):
    if not slide.has_notes_slide:
        return []
    tf = slide.notes_slide.notes_text_frame
    return OMML_NOTE.findall(tf.text) if tf is not None else []


def _inspect_text(tf, width, height, name, report, *, cell=None):
    text = tf.text
    for token in STALE_TOKENS:
        if token in text:
            report("ERROR", "stale_text", f"{name!r} contains stale token {token!r}.")
    if not text.strip():
        return
    frame = tf if cell is None else cell
    scale = 144
    width_px = width / EMU_PER_IN * scale
    available_w, paragraphs = layout_textframe(tf, width_px, scale,
                                               margin_left=frame.margin_left, margin_right=frame.margin_right)
    available_h = max(0, (height - frame.margin_top - frame.margin_bottom) / EMU_PER_IN)
    needed_h = paragraph_height(paragraphs) / scale
    needed_w = max((line[1] for _, _, lines, _ in paragraphs for line in lines), default=0) / scale
    if needed_h > available_h + 0.055 or needed_w > available_w / scale + 0.025:
        report("ERROR", "text_overflow",
               f"{name!r} needs {needed_w:.2f} × {needed_h:.2f} in, with {available_w / scale:.2f} × {available_h:.2f} in available.")
    elif needed_h > available_h + 0.025:
        report("WARNING", "text_overflow", f"{name!r} needs {needed_h:.2f} in of height, with {available_h:.2f} in available.")


def verify_pptx(pptx_path: Path, spec: dict | None = None) -> list[VerifyIssue]:
    issues = []
    if not pptx_path.is_file():
        return [VerifyIssue("ERROR", 0, "missing_file", f"PPTX not found: {pptx_path}")]
    with zipfile.ZipFile(pptx_path) as archive:
        for item in archive.infolist():
            if item.filename.startswith("ppt/media/") and not item.is_dir() and item.file_size == 0:
                issues.append(VerifyIssue("ERROR", 0, "empty_media", f"Zero-byte media entry: {item.filename}"))
    prs = Presentation(str(pptx_path))
    if any(text.strip() for text in prs.core_properties._element.itertext()):
        issues.append(VerifyIssue("ERROR", 0, "core_properties", "Core properties must be empty."))
    expected = spec.get("slides", []) if isinstance(spec, dict) else []
    if spec is not None and len(prs.slides) != len(expected):
        issues.append(VerifyIssue("ERROR", 0, "slide_count", f"Expected {len(expected)} slides, found {len(prs.slides)}."))
    sw, sh = prs.slide_width / EMU_PER_IN, prs.slide_height / EMU_PER_IN

    for idx, slide in enumerate(prs.slides, start=1):
        def report(severity, rule, message):
            issues.append(VerifyIssue(severity, idx, rule, message))

        boxes = []
        visible_text = []

        def inspect_rect(name, rect, *, overlay=False):
            x, y, w, h = rect
            eps = 0.002
            if x < -eps or y < -eps or x + w > sw + eps or y + h > sh + eps:
                report("ERROR", "out_of_bounds", f"{name!r} extends outside slide (x={x:.2f}, y={y:.2f}, w={w:.2f}, h={h:.2f}).")
            elif name.startswith("canvas_") and (
                x < MARGIN_X - eps or y < CONTENT_TOP - eps
                or x + w > CONTENT_RIGHT + eps or y + h > CONTENT_BOTTOM + eps
            ):
                report("ERROR", "out_of_bounds", f"{name!r} extends beyond the safe content area.")
            if not overlay and w > 0 and h > 0:
                boxes.append((name, rect))

        for shape in slide.shapes:
            name = shape.name or ""
            rect = tuple(v / EMU_PER_IN for v in (shape.left, shape.top, shape.width, shape.height))
            inspect_rect(name, rect, overlay=shape.shape_type == MSO_SHAPE_TYPE.LINE or bool(OVERLAY.search(name)))
            if shape.has_text_frame:
                _inspect_text(shape.text_frame, shape.width, shape.height, name, report)
                if shape.width > 0 and shape.height > 0:
                    visible_text.append(shape.text_frame.text)
            if shape.has_table:
                table = shape.table
                for r, row in enumerate(table.rows):
                    for c, col in enumerate(table.columns):
                        cell = table.cell(r, c)
                        _inspect_text(cell.text_frame, col.width, row.height, f"{name}[{r},{c}]", report, cell=cell)
                        if col.width > 0 and row.height > 0:
                            visible_text.append(cell.text)

        tree = slide.shapes._spTree
        for _ in _xpath(tree, ".//a14:m[not(ancestor::mc:Choice[@Requires='a14' and parent::mc:AlternateContent])]"):
            report("ERROR", "unwrapped_omml", "Found <a14:m> outside the required mc:Choice wrapper.")
        equation_count = 0
        for ac in _xpath(tree, ".//mc:AlternateContent"):
            choices = _xpath(ac, "./mc:Choice[@Requires='a14']")
            fallbacks = _xpath(ac, "./mc:Fallback")
            if len(choices) != 1:
                report("ERROR", "mc_choice_missing", "Expected one mc:Choice Requires='a14'.")
                continue
            if len(fallbacks) != 1 or not _xpath(fallbacks[0], "./p:sp/p:txBody//a:t"):
                report("ERROR", "mc_fallback_missing", "Expected one mc:Fallback with a readable text shape.")
            if len(ac) != 2 or len(ac) >= 1 and ac[0] is not choices[0]:
                report("ERROR", "mc_structure", "Expected mc:Choice followed by mc:Fallback.")
            shapes = _xpath(choices[0], "./p:sp")
            if len(shapes) != 1 or not any(_xpath(s, ".//a14:m//m:oMath") for s in shapes):
                report("ERROR", "mc_empty_omml", "Expected one shape with <a14:m> and <m:oMath> in mc:Choice.")
            for xml_shape in shapes:
                equation_count += 1
                for omml in _xpath(xml_shape, ".//m:oMath"):
                    formula_text = "".join(node.text or "" for node in _xpath(omml, ".//m:t"))
                    for token in STALE_TOKENS:
                        if token in formula_text:
                            report("ERROR", "stale_text", f"{_xml_name(xml_shape)!r} contains stale token {token!r}.")
                    if not len(omml):
                        report("ERROR", "empty_omml", "Empty <m:oMath> node inside mc:Choice.")
                rect = _xml_rect(xml_shape)
                if rect is None or min(rect[2:]) <= 0:
                    report("ERROR", "omml_geometry", "Native equation is missing a positive shape rectangle.")
                else:
                    inspect_rect(_xml_name(xml_shape), rect)

        if equation_count != len(_extract_omml_note_equations(slide)):
            report("ERROR", "omml_notes", "Each native equation needs one ordered OMML LaTeX entry in the slide notes.")
        if idx <= len(expected) and isinstance(expected[idx - 1], dict):
            for j, key in shared_metadata_missing(expected[idx - 1].get("elements", []), "\n".join(visible_text)):
                report("ERROR", "hidden_figure_meta", f"Image elements[{j}].{key} is absent from exported slide text.")
        for (name1, rect1), (name2, rect2) in combinations(boxes, 2):
            ratio = _overlap(rect1, rect2)
            if ratio > 0.18:
                report("ERROR" if ratio >= 0.45 else "WARNING", "overlap",
                       f"{name1!r} and {name2!r} overlap by {ratio:.0%} of the smaller box.")
    return issues


def format_verify_issues(issues):
    errors = sum(i.severity == "ERROR" for i in issues)
    warnings = len(issues) - errors
    lines = [f"Verify summary: {errors} ERROR(s), {warnings} WARNING(s)"]
    for i in issues:
        loc = f"S{i.slide:02d}" if i.slide else "DECK"
        lines.append(f"  [{i.severity:7s}] {loc} ({i.rule}): {i.message}")
    return "\n".join(lines)


def _draw_stroke(draw, points, color, width, dashed=False):
    if not dashed:
        draw.line(points, fill=color, width=width, joint="curve")
        return
    dash = max(4, 4 * width)
    period = dash * 1.75
    phase = 0
    for (x1, y1), (x2, y2) in zip(points, points[1:]):
        dx, dy = x2 - x1, y2 - y1
        length = math.hypot(dx, dy)
        at = 0
        while at < length - 0.001:
            shown = phase < dash
            segment = min(length - at, (dash if shown else period) - phase)
            if shown:
                draw.line([(x1 + dx * t / length, y1 + dy * t / length) for t in (at, at + segment)],
                          fill=color, width=width)
            at += segment
            phase += segment
            if phase >= period - 1e-6:
                phase = 0


def _line_width(line, scale):
    return max(1, round((line.width.pt if line.width else 1) * scale / 72))


def _draw_connector(draw, shape, rect, scale):
    x, y, w, h = rect
    xf = _xpath(shape._element, "./p:spPr/a:xfrm")[0]
    flip_h = xf.get("flipH") in ("1", "true")
    flip_v = xf.get("flipV") in ("1", "true")
    start = (x + w * flip_h, y + h * flip_v)
    end = (x + w * (not flip_h), y + h * (not flip_v))
    color = rgb_tuple(shape.line.color)
    width = _line_width(shape.line, scale)
    dashed = bool(_xpath(shape._element, ".//a:prstDash[@val!='solid']"))
    _draw_stroke(draw, [start, end], color, width, dashed)
    for token, tip, other in (("headEnd", start, end), ("tailEnd", end, start)):
        if not _xpath(shape._element, f".//a:{token}[@type='triangle']"):
            continue
        dx, dy = tip[0] - other[0], tip[1] - other[1]
        length = math.hypot(dx, dy)
        if not length:
            continue
        ux, uy = dx / length, dy / length
        arrow_h, half_w = min(length, 4.15 * width), 1.75 * width
        base = (tip[0] - arrow_h * ux, tip[1] - arrow_h * uy)
        draw.polygon([tip, (base[0] - half_w * uy, base[1] + half_w * ux),
                      (base[0] + half_w * uy, base[1] - half_w * ux)], fill=color)


def _draw_shape(draw, shape, rect, scale):
    x, y, w, h = rect
    bounds = (x, y, x + w, y + h)
    fill = rgb_tuple(shape.fill.fore_color, None) if shape.fill.type == MSO_FILL.SOLID else None
    stroke = rgb_tuple(shape.line.color) if shape.line.fill.type == MSO_FILL.SOLID else None
    width = _line_width(shape.line, scale)
    dashed = bool(stroke and _xpath(shape._element, ".//a:prstDash[@val!='solid']"))
    kind = shape.auto_shape_type
    outline = None if dashed else stroke
    if kind == MSO_SHAPE.OVAL:
        draw.ellipse(bounds, fill=fill, outline=outline, width=width)
        if dashed:
            points = [(x + w / 2 + w / 2 * math.cos(t * math.tau / 128),
                       y + h / 2 + h / 2 * math.sin(t * math.tau / 128)) for t in range(129)]
            _draw_stroke(draw, points, stroke, width, True)
    elif kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        radius = float(shape.adjustments[0]) * min(w, h)
        draw.rounded_rectangle(bounds, radius=radius, fill=fill, outline=outline, width=width)
    else:
        draw.rectangle(bounds, fill=fill, outline=outline, width=width)
        if dashed:
            points = [(x, y), (x + w, y), (x + w, y + h), (x, y + h), (x, y)]
            _draw_stroke(draw, points, stroke, width, True)


def _draw_textframe(draw, tf, rect, scale, *, cell=None):
    x, y, w, h = rect
    frame = tf if cell is None else cell
    usable, paragraphs = layout_textframe(tf, w, scale, margin_left=frame.margin_left,
                                         margin_right=frame.margin_right)
    ml, mt, mb = (v * scale / EMU_PER_IN for v in (frame.margin_left, frame.margin_top, frame.margin_bottom))
    anchor = frame.vertical_anchor
    extra = max(0, h - mt - mb - paragraph_height(paragraphs))
    y += mt + (extra / 2 if anchor == MSO_ANCHOR.MIDDLE else extra if anchor == MSO_ANCHOR.BOTTOM else 0)
    for align, before, lines, after in paragraphs:
        y += before
        for pieces, text_width, line_height in lines:
            dx = (usable - text_width) / 2 if align == PP_ALIGN.CENTER else usable - text_width if align == PP_ALIGN.RIGHT else 0
            tx = x + ml + dx
            fonts = [piece.font(scale) for piece in pieces]
            ascent = max((font.getmetrics()[0] for font in fonts), default=0)
            descent = max((font.getmetrics()[1] for font in fonts), default=0)
            baseline = y + (line_height + ascent - descent) / 2
            for piece, font in zip(pieces, fonts):
                draw.text((tx, baseline), piece.text, font=font, fill=piece.color, anchor="ls")
                tx += font.getlength(piece.text)
            y += line_height
        y += after


def _draw_table(draw, table, x, y, scale):
    borders = []
    for r, row in enumerate(table.rows):
        h = row.height / EMU_PER_IN * scale
        cx = x
        for c, col in enumerate(table.columns):
            w = col.width / EMU_PER_IN * scale
            cell = table.cell(r, c)
            fill = rgb_tuple(cell.fill.fore_color, (255, 255, 255)) if cell.fill.type == MSO_FILL.SOLID else (255, 255, 255)
            draw.rectangle((cx, y, cx + w, y + h), fill=fill)
            _draw_textframe(draw, cell.text_frame, (cx, y, w, h), scale, cell=cell)
            edges = {"T": (cx, y, cx + w, y), "B": (cx, y + h, cx + w, y + h),
                     "L": (cx, y, cx, y + h), "R": (cx + w, y, cx + w, y + h)}
            for edge, points in edges.items():
                rules = _xpath(cell._tc, f"./a:tcPr/a:ln{edge}[a:solidFill/a:srgbClr]")
                if rules:
                    line = rules[0]
                    code = _xpath(line, "./a:solidFill/a:srgbClr")[0].get("val")
                    color = tuple(bytes.fromhex(code))
                    width = max(1, round(int(line.get("w", 12700)) * scale / EMU_PER_IN))
                    borders.append((points, color, width))
            cx += w
        y += h
    for points, color, width in borders:
        draw.line(points, fill=color, width=width)


def _paste_picture(img, shape, rect):
    x, y, w, h = rect
    with Image.open(io.BytesIO(shape.image.blob)) as source:
        bitmap = source.convert("RGBA")
    pw, ph = bitmap.size
    crop = (pw * shape.crop_left, ph * shape.crop_top, pw * (1 - shape.crop_right), ph * (1 - shape.crop_bottom))
    size = (max(1, round(w)), max(1, round(h)))
    bitmap = bitmap.resize(size, Image.Resampling.LANCZOS, box=crop)
    img.paste(bitmap, (round(x), round(y)), bitmap)


def _draw_omml(img, draw, xml_shape, latex, scale):
    rect = _xml_rect(xml_shape)
    if rect is None:
        return
    x, y, w, h = (v * scale for v in rect)
    attrs = _xpath(xml_shape, ".//m:r/a:rPr")
    size = int(attrs[0].get("sz", 2000)) / 100 if attrs else 20
    colors = _xpath(attrs[0], "./a:solidFill/a:srgbClr") if attrs else []
    color = colors[0].get("val") if colors else "1A1A1A"
    if latex:
        try:
            png, pw, ph = render_latex_png(latex, font_size=size, color_hex=color)
            ratio = min(scale / 300, w / pw, h / ph)
            ew, eh = max(1, round(pw * ratio)), max(1, round(ph * ratio))
            with Image.open(io.BytesIO(png)) as source:
                bitmap = source.convert("RGBA").resize((ew, eh), Image.Resampling.LANCZOS)
            img.paste(bitmap, (round(x + (w - ew) / 2), round(y + (h - eh) / 2)), bitmap)
            return
        except ValueError:
            pass
    fallback = "".join(el.text or "" for el in _xpath(xml_shape, ".//m:t"))
    font = _load_pil_font(size * scale / 72, serif=True)
    draw.text((x + w / 2, y + h / 2), fallback, fill=tuple(bytes.fromhex(color)), font=font, anchor="mm")


def render_preview(pptx_path: Path, out_dir: Path, *, slide_width_px: int = 1280) -> dict[str, Any]:
    out_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(pptx_path))
    scale = slide_width_px * EMU_PER_IN / prs.slide_width
    slide_size = (slide_width_px, round(prs.slide_height * scale / EMU_PER_IN))
    slide_paths, rendered_imgs = [], []
    for idx, slide in enumerate(prs.slides, start=1):
        img = Image.new("RGB", slide_size, "white")
        draw = ImageDraw.Draw(img)
        equations = iter(_extract_omml_note_equations(slide))
        shapes = {sh._element: sh for sh in slide.shapes}
        for el in slide.shapes._spTree:
            if el.tag == f"{{{MC_NS}}}AlternateContent":
                for xml_shape in _xpath(el, "./mc:Choice[@Requires='a14']/p:sp"):
                    _draw_omml(img, draw, xml_shape, next(equations, None), scale)
                continue
            shape = shapes.get(el)
            if shape is None:
                continue
            rect = tuple(v * scale / EMU_PER_IN for v in (shape.left, shape.top, shape.width, shape.height))
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                _paste_picture(img, shape, rect)
            elif shape.shape_type == MSO_SHAPE_TYPE.LINE:
                _draw_connector(draw, shape, rect, scale)
            elif shape.has_table:
                _draw_table(draw, shape.table, *rect[:2], scale)
            else:
                if shape.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                    _draw_shape(draw, shape, rect, scale)
                if shape.has_text_frame:
                    _draw_textframe(draw, shape.text_frame, rect, scale)
        path = out_dir / f"slide_{idx:02d}.png"
        img.save(path)
        slide_paths.append(path)
        rendered_imgs.append(img)

    # Contact Sheet with non-overlapping badge bar above each slide thumbnail
    cols = 3
    rows = max(1, (len(rendered_imgs) + cols - 1) // cols)
    tw, th = 560, 315
    pad = 18
    cell_label_h = 24
    banner_h = 46
    sheet = Image.new(
        "RGB",
        (cols * tw + (cols + 1) * pad, banner_h + rows * (th + cell_label_h) + (rows + 1) * pad),
        (238, 240, 244),
    )
    sdraw = ImageDraw.Draw(sheet)
    bfnt = _load_pil_font(18, bold=True)
    sdraw.text(
        (pad, 12),
        f"Layout Preview  ·  {pptx_path.name}  ({len(rendered_imgs)} slides)",
        fill=(30, 40, 60),
        font=bfnt,
    )
    badge_fnt = _load_pil_font(13, bold=True)
    for i, im in enumerate(rendered_imgs):
        r, c = divmod(i, cols)
        ox = pad + c * (tw + pad)
        oy = banner_h + pad + r * (th + cell_label_h + pad)
        sdraw.rectangle([ox, oy, ox + 46, oy + 20], fill=(30, 69, 136))
        sdraw.text((ox + 8, oy + 2), f"S{i+1:02d}", fill=(255, 255, 255), font=badge_fnt)
        sheet.paste(im.resize((tw, th), Image.LANCZOS), (ox, oy + cell_label_h))

    cs_path = out_dir / "contact_sheet.png"
    sheet.save(cs_path)
    return {
        "contact_sheet": str(cs_path),
        "slides": [str(p) for p in slide_paths],
        "count": len(slide_paths),
    }


def verify_issues_to_dict(issues: list[VerifyIssue]) -> list[dict[str, Any]]:
    return [asdict(i) for i in issues]
