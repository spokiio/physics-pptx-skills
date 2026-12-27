"""Audit editable PowerPoint geometry and render a headless Pillow preview."""

from __future__ import annotations

import io
import math
import re
import zipfile
from collections import defaultdict
from dataclasses import asdict, dataclass
from itertools import combinations
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image, ImageDraw, UnidentifiedImageError
from pptx import Presentation
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.exc import PackageNotFoundError
from pptx.shapes.autoshape import Shape

from lint_deck import FIGURES, GLYPHS, STALE_TOKENS
from math_omml import A14_NS, A_NS, MC_NS, M_NS, P_NS, latex_to_omml_element, render_latex_png
from text_layout import EMU_PER_IN, _load_pil_font, layout_textframe, paragraph_height, rgb_tuple
from themes import CONTENT_BOTTOM, CONTENT_RIGHT, CONTENT_TOP, MARGIN_X, SLIDE_H, SLIDE_W

NS = {"m": M_NS, "a": A_NS, "a14": A14_NS, "mc": MC_NS, "p": P_NS}
OMML_NOTE = re.compile(r"^\[Equation LaTeX \(OMML\)\] ([^\r\n]+)$", re.M)
COMPOSITE = re.compile(r"^(comp_\d{2,}__[a-z_]+)__(.+)$")
FRAMING = re.compile(r"^canvas_(?:callout_box|callout_oval)_\d+$|_frame$")
NONCONTENT = re.compile(r"^(?:accent|divider|boundary|arrow_\d+|(?:step|node)_\d+_accent)$")
STEP = re.compile(r"^(step_\d+)(?:_(.+))?$")
MEDIA_METADATA = {"exif", "xmp", "xml:com.adobe.xmp", "comment", "comments", "raw profile type exif", "raw profile type xmp"}


@dataclass
class VerifyIssue:
    severity: str
    slide: int
    rule: str
    message: str


def _xpath(el, path):
    return etree._Element.xpath(el, path, namespaces=NS)


def _rect(shape):
    return tuple(v / EMU_PER_IN for v in (shape.left, shape.top, shape.width, shape.height))


def _xml_rect(shape):
    offsets = _xpath(shape, "./p:spPr/a:xfrm/a:off")
    extents = _xpath(shape, "./p:spPr/a:xfrm/a:ext")
    if len(offsets) != 1 or len(extents) != 1:
        return None
    off, ext = offsets[0], extents[0]
    try:
        return tuple(int(v) / EMU_PER_IN for v in (off.get("x"), off.get("y"), ext.get("cx"), ext.get("cy")))
    except (TypeError, ValueError):
        return None


def _xml_name(shape):
    return next(iter(_xpath(shape, "./p:nvSpPr/p:cNvPr/@name")), "omml_shape")


def _extract_omml_note_equations(slide):
    if not slide.has_notes_slide:
        return []
    tf = slide.notes_slide.notes_text_frame
    return OMML_NOTE.findall(tf.text) if tf is not None else []


def _overlap(a, b, tolerance=0.012):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    dx = min(ax + aw, bx + bw) - max(ax, bx)
    dy = min(ay + ah, by + bh) - max(ay, by)
    if min(dx, dy) <= tolerance:
        return 0.0
    return dx * dy / min(aw * ah, bw * bh)


def _contains(outer, child, tolerance=0.04):
    x, y, w, h = outer
    cx, cy, cw, ch = child
    return cx >= x - tolerance and cy >= y - tolerance and cx + cw <= x + w + tolerance and cy + ch <= y + h + tolerance


def _inspect_text(tf, width, height, name, report, *, cell=None):
    text = tf.text
    if not text.strip():
        return
    for token in STALE_TOKENS:
        if token in text:
            report("ERROR", "stale_text", f"{name!r} contains stale token {token!r}.")
    if "fallback" not in name and (match := GLYPHS.search(text)):
        report("ERROR", "unsafe_glyph", f"{name!r} uses {match[0]!r}. Use OMML math or a safe glyph.")
    frame = tf if cell is None else cell
    scale = 288
    available_w, paragraphs = layout_textframe(tf, width / EMU_PER_IN * scale, scale,
                                               margin_left=frame.margin_left, margin_right=frame.margin_right)
    available_h = (height - frame.margin_top - frame.margin_bottom) / EMU_PER_IN
    needed_h = paragraph_height(paragraphs) / scale
    needed_w = max((line[1] for _, _, lines, _ in paragraphs for line in lines), default=0) / scale
    overrun = max(needed_h - available_h, needed_w - available_w / scale)
    if overrun > 0.008:
        severity = "ERROR" if overrun > 0.03 else "WARNING"
        report(severity, "text_overflow", f"{name!r} needs {needed_w:.2f} × {needed_h:.2f} in, "
               f"with {available_w / scale:.2f} × {available_h:.2f} in available.")


def _inspect_media(archive, report):
    for item in archive.infolist():
        if not item.filename.startswith("ppt/media/") or item.is_dir():
            continue
        if item.file_size == 0:
            report("ERROR", "empty_media", f"Zero-byte media: {item.filename}.")
            continue
        try:
            with Image.open(io.BytesIO(archive.read(item))) as bitmap:
                bitmap.load()
                fields = {key.casefold() for key in bitmap.info} | {key.casefold() for key in getattr(bitmap, "text", {})}
                if bitmap.getexif() or fields & MEDIA_METADATA:
                    report("ERROR", "media_metadata", f"Remove EXIF, XMP and comment metadata from {item.filename}.")
        except (UnidentifiedImageError, OSError, ValueError, Image.DecompressionBombError) as exc:
            report("ERROR", "invalid_media", f"Unreadable raster media {item.filename}: {exc}.")


def _inspect_composites(groups, report):
    boxes = []
    for group, children in groups.items():
        frames = [(part, rect) for part, rect in children if part == "outer"]
        if len(frames) != 1:
            report("ERROR", "composite_outer", f"{group} requires exactly one outer rectangle.")
            continue
        outer = frames[0][1]
        boxes.append((group + "__outer", outer))
        peers = []
        step_rects = {part: rect for part, rect in children if re.fullmatch(r"step_\d+", part)}
        names = set()
        tolerance = 0.002 if group.endswith(("__section_header", "__nlist")) else 0.04
        for part, rect in children:
            if part in names:
                report("ERROR", "composite_name", f"{group} has duplicate part {part!r}.")
            names.add(part)
            if part == "outer":
                continue
            if not _contains(outer, rect, tolerance):
                report("ERROR", "composite_containment", f"{group} part {part!r} extends outside its outer rectangle.")
            step = STEP.fullmatch(part)
            if step and step[2] and (step[1] not in step_rects or not _contains(step_rects[step[1]], rect)):
                report("ERROR", "composite_containment", f"{group} part {part!r} extends outside its step frame.")
            if not NONCONTENT.fullmatch(part):
                peers.append((part, rect))
        for (a, r1), (b, r2) in combinations(peers, 2):
            if a in step_rects and b.startswith(a + "_") or b in step_rects and a.startswith(b + "_"):
                continue
            if _overlap(r1, r2, tolerance=0.002):
                report("ERROR", "composite_overlap", f"{group} peer parts {a!r} and {b!r} overlap.")
    return boxes


def _equation_text(el):
    return tuple(node.text or "" for node in _xpath(el, ".//m:oMath//m:t"))


def _math_signature(el):
    def signature(node):
        children = [child for child in node if child.tag not in (f"{{{A_NS}}}rPr", f"{{{M_NS}}}rPr")]
        return node.tag, tuple(sorted(node.attrib.items())), node.text, tuple(signature(child) for child in children)

    return tuple(signature(formula) for formula in _xpath(el, ".//m:oMath"))


def _inspect_omml(slide, inspect_rect, report):
    tree = slide.shapes._spTree
    for _ in _xpath(tree, ".//a14:m[not(ancestor::mc:Choice[@Requires='a14' and parent::mc:AlternateContent])]"):
        report("ERROR", "unwrapped_omml", "Found a14:m outside an a14 mc:Choice.")
    notes = _extract_omml_note_equations(slide)
    count = 0
    for ac in _xpath(tree, ".//mc:AlternateContent"):
        choice = _xpath(ac, "./mc:Choice[@Requires='a14']")
        fallback = _xpath(ac, "./mc:Fallback")
        if len(choice) != 1 or choice[0].nsmap.get("a14") != A14_NS:
            report("ERROR", "mc_choice_missing", "Expected one mc:Choice with Requires='a14' and the DrawingML 2010 namespace.")
            continue
        if ac.getparent() is not tree or len(ac) != 2 or ac[0] is not choice[0] or len(choice[0]) != 1:
            report("ERROR", "mc_structure", "Equation needs one direct slide choice shape followed by a fallback.")
        alternatives = _xpath(fallback[0], "./p:sp") if len(fallback) == 1 and len(fallback[0]) == 1 else []
        if len(alternatives) != 1 or not any(t.strip() for t in _xpath(alternatives[0], "./p:txBody//a:t/text()")):
            report("ERROR", "mc_fallback_missing", "Expected one fallback text shape with readable text.")
        shapes = _xpath(choice[0], "./p:sp")
        if len(shapes) != 1:
            report("ERROR", "mc_empty_omml", "The a14 choice must have one equation shape.")
        for native in shapes:
            name, rect = _xml_name(native), _xml_rect(native)
            equations = _xpath(native, "./p:txBody/a:p/a14:m/m:oMathPara/m:oMath")
            if len(equations) != 1 or not any(t.strip() for t in _equation_text(native)):
                report("ERROR", "mc_empty_omml", f"{name!r} needs one populated m:oMath within a14:m.")
            if rect is None or min(rect[2:]) <= 0:
                report("ERROR", "omml_geometry", f"{name!r} is missing a positive equation rectangle.")
            else:
                inspect_rect(name, rect)
            if alternatives and rect is not None:
                other = alternatives[0]
                if _xml_rect(other) != rect or _xml_name(other) != name or (
                    _xpath(other, "./p:nvSpPr/p:cNvPr/@id") != _xpath(native, "./p:nvSpPr/p:cNvPr/@id")
                ):
                    report("ERROR", "mc_fallback_geometry", f"{name!r} and its fallback must share geometry, name and ID.")
                elif _xpath(other, "./p:txBody"):
                    shape = Shape(other, slide.shapes)
                    _inspect_text(shape.text_frame, shape.width, shape.height, name + " fallback", report)
            if count < len(notes):
                try:
                    expected = latex_to_omml_element(notes[count])
                    if _math_signature(expected) != _math_signature(native):
                        report("ERROR", "omml_notes_order", f"Ordered LaTeX entry {count+1} differs from {name!r}.")
                except (ValueError, RecursionError) as exc:
                    report("ERROR", "omml_notes_order", f"Invalid LaTeX entry {count+1}: {exc}")
            count += 1
    if count != len(notes):
        report("ERROR", "omml_notes", "Each native equation requires one ordered OMML LaTeX entry in the slide notes.")


def _inspect_slide(slide, sw, sh, expected, report):
    colors = _xpath(slide._element, "./p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr[not(*)]/@val")
    if [color.upper() for color in colors] != ["FFFFFF"]:
        report("ERROR", "slide_background", "The slide background must be an explicit solid #FFFFFF fill.")

    top, groups, visible = [], defaultdict(list), []

    def inspect_rect(name, rect, overlay=False):
        if not _contains((0, 0, sw, sh), rect, 0.002) or min(rect[2:]) < 0:
            report("ERROR", "out_of_bounds", f"{name!r} extends outside the slide.")
        match = COMPOSITE.fullmatch(name)
        if match or name.startswith("canvas_"):
            safe = (MARGIN_X, CONTENT_TOP, CONTENT_RIGHT - MARGIN_X, CONTENT_BOTTOM - CONTENT_TOP)
            # Composite containment applies separately to children with its own tolerance.
            if (not match or match[2] == "outer") and not _contains(safe, rect, 0.002):
                report("ERROR", "safe_area", f"{name!r} extends beyond the safe canvas.")
        if match:
            groups[match[1]].append((match[2], rect))
        elif not (overlay or FRAMING.search(name)) and min(rect[2:]) > 0:
            top.append((name, rect))

    for shape in slide.shapes:
        name, rect = shape.name, _rect(shape)
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            report("ERROR", "nested_group", f"{name!r} is a group. Course shapes must remain directly editable on the slide.")
        inspect_rect(name, rect, overlay=shape.shape_type == MSO_SHAPE_TYPE.LINE or name.startswith("decorative_"))
        if shape.has_text_frame:
            _inspect_text(shape.text_frame, shape.width, shape.height, name, report)
            visible.append(shape.text_frame.text)
        if shape.has_table:
            for r, row in enumerate(shape.table.rows):
                for c, col in enumerate(shape.table.columns):
                    cell = shape.table.cell(r, c)
                    _inspect_text(cell.text_frame, col.width, row.height, f"{name}[{r},{c}]", report, cell=cell)
                    visible.append(cell.text)
    _inspect_omml(slide, inspect_rect, report)
    top.extend(_inspect_composites(groups, report))
    for (a, r1), (b, r2) in combinations(top, 2):
        ratio = _overlap(r1, r2)
        if ratio:
            report("ERROR" if ratio >= 0.12 else "WARNING", "overlap",
                   f"{a!r} and {b!r} overlap by {ratio:.0%} of the smaller box.")
    visible_text = " ".join(" ".join(visible).split())
    for i, el in enumerate(expected.get("elements", [])):
        if el.get("type") in FIGURES:
            for key in ("legend_note", "citation"):
                value = el.get(key)
                expected_text = " ".join(value.split()) if isinstance(value, str) else ""
                if expected_text and expected_text not in visible_text:
                    report("ERROR", "hidden_figure_meta", f"elements[{i}].{key} is absent from slide text.")


def verify_pptx(pptx_path, spec=None):
    issues = []

    def deck_report(severity, rule, message):
        issues.append(VerifyIssue(severity, 0, rule, message))

    try:
        with zipfile.ZipFile(pptx_path) as archive:
            _inspect_media(archive, deck_report)
        prs = Presentation(str(pptx_path))
    except (OSError, KeyError, ValueError, zipfile.BadZipFile, etree.XMLSyntaxError, PackageNotFoundError) as exc:
        deck_report("ERROR", "invalid_package", f"Cannot open the PowerPoint package: {exc}")
        return issues

    core = prs.core_properties._element
    if len(core) or core.attrib or (core.text or "").strip():
        deck_report("ERROR", "core_properties", "Core properties must be completely empty.")
    sw, sh = prs.slide_width / EMU_PER_IN, prs.slide_height / EMU_PER_IN
    if abs(sw - SLIDE_W) > 0.002 or abs(sh - SLIDE_H) > 0.002:
        deck_report("ERROR", "slide_size", f"Expected {SLIDE_W} × {SLIDE_H} in.")
    expected = spec["slides"] if spec is not None else []
    if spec is not None and len(prs.slides) != len(expected):
        deck_report("ERROR", "slide_count", f"Expected {len(expected)} slides, found {len(prs.slides)}.")
    for idx, slide in enumerate(prs.slides, 1):
        def report(severity, rule, message):
            issues.append(VerifyIssue(severity, idx, rule, message))
        _inspect_slide(slide, sw, sh, expected[idx - 1] if idx <= len(expected) else {}, report)
    return issues


def format_verify_issues(issues):
    errors = sum(i.severity == "ERROR" for i in issues)
    warnings = len(issues) - errors
    lines = [f"Verify summary: {errors} ERROR(s), {warnings} WARNING(s)"]
    for issue in issues:
        loc = f"S{issue.slide:02d}" if issue.slide else "DECK"
        lines.append(f"  [{issue.severity:7s}] {loc} ({issue.rule}): {issue.message}")
    return "\n".join(lines)


def verify_issues_to_dict(issues):
    return [asdict(issue) for issue in issues]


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
    if fill is None and stroke is None:
        return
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
    borders = {}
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
                    borders[points] = (color, width)
            cx += w
        y += h
    # Paint the rules after the contiguous cell fills so shared edges stay visible.
    for points, (color, width) in borders.items():
        _draw_stroke(draw, (points[:2], points[2:]), color, width)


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


def render_preview(pptx_path: Path, out_dir: Path, *, slide_width_px: int = 1600) -> dict[str, Any]:
    if not 1 <= slide_width_px <= 8000:
        raise ValueError("Preview width must be between 1 and 8000 px.")
    out_dir.mkdir(parents=True, exist_ok=True)
    prs = Presentation(str(pptx_path))
    scale = slide_width_px * EMU_PER_IN / prs.slide_width
    slide_size = (slide_width_px, round(prs.slide_height * scale / EMU_PER_IN))
    slide_paths, rendered_imgs = [], []
    tw, th = 480, 270
    for idx, slide in enumerate(prs.slides, start=1):
        fill = slide.background.fill
        background = rgb_tuple(fill.fore_color, (255, 255, 255)) if fill.type == MSO_FILL.SOLID else (255, 255, 255)
        img = Image.new("RGB", slide_size, background)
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
        rendered_imgs.append(img.resize((tw, th), Image.Resampling.LANCZOS))

    # Contact Sheet with non-overlapping badge bar above each slide thumbnail
    cols = 3
    rows = max(1, (len(rendered_imgs) + cols - 1) // cols)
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
        sheet.paste(im, (ox, oy + cell_label_h))

    cs_path = out_dir / "contact_sheet.png"
    sheet.save(cs_path)
    return {
        "contact_sheet": str(cs_path),
        "slides": [str(p) for p in slide_paths],
        "count": len(slide_paths),
    }


