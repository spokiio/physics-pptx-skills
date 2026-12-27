"""Schema, typography, provenance and prose checks for course decks."""

from __future__ import annotations

import json
import math
import re
import warnings
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, Dict, List, Tuple

from PIL import Image

from math_omml import UnsupportedMathSyntaxError, render_latex_png, validate_latex_for_omml
from themes import CARD_TONES, CONTENT_BOTTOM, CONTENT_RIGHT, CONTENT_TOP, MARGIN_X, SECTION_HEADER_H, THEMES, is_color

MODES = ("concept_bridge", "topic_seminar", "lab_experiment")
HEADER_STYLES = ("rule", "numbered", "clean")
LAYOUTS = ("cover", "outline", "section_divider", "closing", "canvas")
SOURCE_KINDS = ("user_supplied", "literature", "self_experiment", "self_schematic", "ai_generated", "placeholder")
TEXT_ROLES = ("body", "heading", "takeaway", "annotation", "callout", "citation", "hero_title")
RECT_TYPES = ("image", "placeholder", "text", "math", "callout_box", "callout_oval", "node", "table",
              "card", "equation_card", "step_flow", "cycle_diagram", "badge", "section_header", "numbered_list")
PRIMITIVES = (*RECT_TYPES, "arrow", "line", "divider", "dot")
FIGURES = ("image", "placeholder", "cycle_diagram")
HARD_PHRASES = ("闭环", "明牌", "抓手", "赋能", "对齐", "组合拳", "沉淀", "心智", "打法", "阵地", "痛点", "落地",
                "顶层设计", "颗粒度", "方法论沉淀")
SOFT_PHRASES = ("本质上", "值得注意的是", "综上所述", "这启示我们", "毋庸置疑", "显而易见", "画龙点睛",
                "不言而喻", "众所周知", "不难发现", "由此可见", "具有重要意义")
CONTRAST = re.compile(r"不是[^。！？!?]{0,150}而是")
GLYPHS = re.compile(r"[⟩⟨⊥ℐℏ₀₁₂₃₄₅₆₇₈₉]")
STALE_TOKENS = ("Lorem ipsum", "单击此处", "TODO", "TBD", "XXXX")


@dataclass
class LintIssue:
    severity: str
    slide: int
    rule: str
    message: str


def _number(value):
    if type(value) not in (int, float):
        return False
    try:
        return math.isfinite(value)
    except OverflowError:
        return False


def _string(value):
    return isinstance(value, str) and not re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]", value)


def _nonempty(value):
    return _string(value) and bool(value.strip())


def _color(value):
    return is_color(value)


def _entries(values):
    return isinstance(values, list) and bool(values) and all(
        _nonempty(entry) or (isinstance(entry, dict) and _string(entry.get("label", ""))
                             and _nonempty(entry.get("text", entry.get("detail", entry.get("label")))))
        for entry in values
    )


def _positive(value):
    return _number(value) and value > 0


def _point(x, y):
    return (MARGIN_X - 1e-9 <= x <= CONTENT_RIGHT + 1e-9
            and CONTENT_TOP - 1e-9 <= y <= CONTENT_BOTTOM + 1e-9)


def _validate_geometry(el, kind, report):
    if kind in RECT_TYPES:
        x, y, w = (el.get(k) for k in ("x", "y", "w"))
        h = el.get("h", SECTION_HEADER_H if kind == "section_header" else None)
        if not (_number(x) and _number(y) and _positive(w) and _positive(h)):
            report("element_geometry", "x/y must be finite numbers and w/h must be positive finite numbers.")
        elif not (_point(x, y) and _point(x + w, y + h)):
            report("element_bounds", "Rectangle extends beyond the safe content area.")
        else:
            return (x, y, x + w, y + h)
    elif kind in ("arrow", "line"):
        x1, y1, x2, y2 = (el.get(k) for k in ("x1", "y1", "x2", "y2"))
        if not all(_number(v) for v in (x1, y1, x2, y2)) or (x1, y1) == (x2, y2):
            report("element_geometry", "Connector requires two distinct finite endpoints.")
        elif not (_point(x1, y1) and _point(x2, y2)):
            report("element_bounds", "Connector endpoint is outside the safe content area.")
    elif kind == "divider":
        x, y, length = (el.get(k) for k in ("x", "y", "length"))
        if not (_number(x) and _number(y) and _positive(length)):
            report("element_geometry", "Divider requires finite x/y and positive length.")
        else:
            dx, dy = (0, length) if el.get("orientation") == "v" else (length, 0)
            if not (_point(x, y) and _point(x + dx, y + dy)):
                report("element_bounds", "Divider extends beyond the safe content area.")
    elif kind == "dot":
        x, y, diameter = el.get("cx"), el.get("cy"), el.get("diameter", 0.14)
        if not (_number(x) and _number(y) and _positive(diameter)):
            report("element_geometry", "Dot requires finite cx/cy and positive diameter.")
        else:
            r = diameter / 2
            if not (_point(x - r, y - r) and _point(x + r, y + r)):
                report("element_bounds", "Dot extends beyond the safe content area.")
    return None


def _optional(el, fields, predicate, report, rule="element_field"):
    for key in fields:
        if key in el and not predicate(el[key]):
            report(rule, f"Invalid {key}: {el[key]!r}.")


def _choices(el, choices, report):
    for key, allowed in choices.items():
        _optional(el, (key,), lambda value: value in allowed, report)


def _bool(value):
    return type(value) is bool


def _strings(value, *, blanks=False):
    return isinstance(value, list) and bool(value) and all((_string if blanks else _nonempty)(item) for item in value)


def _required(el, key, predicate, report, rule="element_field"):
    if not predicate(el.get(key)):
        report(rule, f"{key} is required and must have a valid value.")


def _size(value, low, high):
    return _number(value) and low <= value <= high


def _typography(el, limits, report):
    for key, (low, high) in limits.items():
        if key in el and not _size(el[key], low, high):
            report("typography", f"{key} must be {low if low == high else f'{low}–{high}'} pt.")


def _provenance(el, kind, base_dir, report):
    _choices(el, {"meta_align": ("center", "left"), "fit": ("contain", "fill")}, report)
    _optional(el, ("show_meta",), _bool, report)
    if kind == "cycle_diagram":
        return
    if kind == "placeholder":
        _required(el, "label", _nonempty, report, "figure_placeholder")
        def aspect_ratio(value):
            return isinstance(value, str) and re.fullmatch(r"\d+(?:\.\d+)?:\d+(?:\.\d+)?", value) and all(
                _positive(float(part)) for part in value.split(":"))
        _optional(el, ("aspect_ratio",), aspect_ratio, report)
        if el.get("show_meta") is False:
            report("figure_placeholder", "Placeholders must display their own figure metadata.")
        return
    if "crop" in el:
        crop = el["crop"]
        if not (isinstance(crop, list) and len(crop) == 4 and all(_number(n) for n in crop)
                and 0 <= crop[0] < crop[2] <= 1 and 0 <= crop[1] < crop[3] <= 1):
            report("image_crop", "crop must be [x0, y0, x1, y1] with ordered normalized coordinates.")
    raw = el.get("path")
    if not _nonempty(raw):
        report("figure_path", "Image requires a non-empty path.")
        return
    try:
        path = base_dir / Path(raw).expanduser()
        if not path.is_file():
            report("figure_missing_file", f"Image file not found: {path}.")
            return
        with Image.open(path) as image:
            image.load()
    except (OSError, ValueError, RuntimeError, Image.DecompressionBombError) as exc:
        report("figure_invalid_image", f"Pillow could not load the image: {exc}.")


def _text_fields(el, report):
    keys = ("text", "bullets", "numbered", "runs")
    if sum(key in el for key in keys) != 1:
        report("text_content", "Supply exactly one of text, bullets, numbered, or runs.")
    _optional(el, ("text",), _nonempty, report)
    _optional(el, ("bullets", "numbered"), _entries, report)
    _optional(el, ("line_spacing",), _positive, report)
    _optional(el, ("space_after_pt",), lambda v: _number(v) and 0 <= v <= 1584, report)
    _optional(el, ("accent_bar",), lambda v: v is False or is_color(v), report)
    _choices(el, {"align": ("left", "center", "right"), "valign": ("top", "middle", "bottom"),
                  "font": ("sans", "serif"), "role": TEXT_ROLES}, report)
    role = el.get("role")
    _text_role_font(el, role, report)
    if "runs" not in el:
        return
    runs = el["runs"]
    if not (isinstance(runs, list) and runs and all(isinstance(r, dict) and _string(r.get("text")) for r in runs)
            and any(r["text"].strip() for r in runs)):
        report("text_runs", "runs requires objects with string text and at least one visible run.")
        return
    bounds = _role_sizes(role)
    for run in runs:
        _text_role_font(run, role, report)
        _typography(run, {"size_pt": bounds}, report)
        _optional(run, ("bold", "italic"), _bool, report)
        _optional(run, ("color",), is_color, report)
        _choices(run, {"font": ("sans", "serif")}, report)


def _role_sizes(role):
    if role == "hero_title":
        return 20, 24
    if role == "citation":
        return 12, 12
    return 12, 18


def _text_role_font(props, role, report):
    if role == "hero_title" and props.get("bold", True) is not True:
        report("typography", "hero_title requires bold text.")
    if role == "citation" and props.get("font", "serif") != "serif":
        report("typography", "Citations require Times New Roman and PingFang SC.")


def _math_fields(el, report):
    _choices(el, {"mode": ("omml", "png"), "style": ("plain", "rule_left", "framed")}, report)
    latex = el.get("latex")
    if not _nonempty(latex) or "\n" in latex or "\r" in latex:
        report("math_syntax", "latex must be a non-empty single-line expression.")
        return
    failures = []
    try:
        validate_latex_for_omml(latex)
    except (ValueError, RecursionError) as exc:
        failures.append(f"OMML: {exc}")
    try:
        with warnings.catch_warnings(record=True) as caught:
            warnings.simplefilter("always", UserWarning)
            render_latex_png(latex, font_size=18, dpi=120)
        for item in caught:
            if "glyph" in str(item.message).lower():
                failures.append(f"mathtext: {item.message}")
    except (UnsupportedMathSyntaxError, RecursionError) as exc:
        failures.append(f"mathtext: {exc}")
    if failures:
        report("math_syntax", " | ".join(failures))


def _table_fields(el, report):
    headers, rows = el.get("headers"), el.get("rows")
    if not _strings(headers):
        report("table_headers", "headers must be a non-empty list of non-empty strings.")
        return
    if not (isinstance(rows, list) and rows and all(
            isinstance(row, list) and len(row) == len(headers) and all(_string(v) or _number(v) for v in row)
            for row in rows)):
        report("table_rows", "Supply non-empty rows of strings or finite numbers matching the header length.")
    _optional(el, ("col_widths",), lambda v: isinstance(v, list) and len(v) == len(headers) and all(_positive(n) for n in v), report)
    _optional(el, ("tinted_header",), _bool, report)
    _choices(el, {"style": ("three_line",)}, report)


def _records(values, low, high, key, report, rule):
    if not (isinstance(values, list) and low <= len(values) and (high is None or len(values) <= high)
            and all(isinstance(item, dict) and _nonempty(item.get(key)) for item in values)):
        count = f"at least {low}" if high is None else f"{low}–{high}"
        report(rule, f"Supply {count} objects with a non-empty {key}.")
        return []
    return values


def _course_fields(el, kind, report):
    if kind in ("card", "equation_card"):
        _choices(el, {"accent": ("none", "left", "top")}, report)
    if kind == "card":
        _choices(el, {"variant": ("boxed", "top_rule", "callout"), "tone": tuple(CARD_TONES)}, report)
        _required(el, "title", _nonempty, report, "card_title")
        if sum(key in el for key in ("body", "bullets", "items")) > 1:
            report("card_content", "Use at most one of body, bullets, or items.")
        _optional(el, ("body", "badge", "kicker"), _nonempty, report)
        _optional(el, ("bullets", "items"), _entries, report)
        _typography(el, {"title_size_pt": (12, 18), "body_size_pt": (12, 18)}, report)
    elif kind == "equation_card":
        _choices(el, {"tone": ("surface", "tint", "accent_tint")}, report)
        _required(el, "symbols", lambda v: _nonempty(v) or _strings(v), report, "missing_symbols")
        _required(el, "condition", _nonempty, report, "missing_condition")
    elif kind == "step_flow":
        _choices(el, {"orientation": ("h", "v")}, report)
        for step in _records(el.get("steps"), 2, 6, "title", report, "flow_steps"):
            _optional(step, ("detail", "record", "tag"), _nonempty, report)
    elif kind == "cycle_diagram":
        _choices(el, {"direction": ("cw", "ccw")}, report)
        nodes = _records(el.get("nodes"), 3, 6, "label", report, "cycle_nodes")
        for node in nodes:
            _choices(node, {"role": ("normal", "accent", "alert")}, report)
            _optional(node, ("detail",), _nonempty, report)
        _optional(el, ("edges",), lambda v: _strings(v, blanks=True) and len(v) == len(nodes), report, "cycle_edges")
        _optional(el, ("boundary_label", "center_label", "center_sublabel"), _nonempty, report)
        if el.get("center_sublabel") and not el.get("center_label"):
            report("cycle_center", "center_sublabel requires center_label.")
    elif kind == "badge":
        _required(el, "text", _nonempty, report, "badge_text")
        _choices(el, {"tone": ("neutral", "accent", "secondary", "alert")}, report)
    elif kind == "section_header":
        _required(el, "text", _nonempty, report, "section_header_text")
    elif kind == "numbered_list":
        for item in _records(el.get("items"), 1, None, "title", report, "numbered_list_items"):
            _optional(item, ("detail",), _nonempty, report)
            _optional(item, ("number",), lambda v: (type(v) is int and v > 0)
                      or (_nonempty(v) and not any(ch.isspace() for ch in v)), report)
        _typography(el, {"title_size_pt": (12, 18), "body_size_pt": (12, 18)}, report)


def _element(el, kind, base_dir, allow_ai, report):
    _validate_geometry(el, kind, report)
    _optional(el, ("color", "border_color", "text_color", "label_color", "accent_color"), is_color, report)
    _optional(el, ("bold", "italic", "dashed", "hollow"), _bool, report)
    _optional(el, ("width_pt",), lambda v: _number(v) and 0 < v <= 1584, report)
    _optional(el, ("label", "caption", "subtext", "hint", "title"), _string, report)
    _choices(el, {"source_kind": SOURCE_KINDS, "source_type": SOURCE_KINDS}, report)
    if "ai_generated" in (el.get("source_kind"), el.get("source_type")) and allow_ai is not True:
        report("ai_image_lock", "AI-generated assets require allow_image_gen: true.")
    if "source_kind" in el and "source_type" in el and el["source_kind"] != el["source_type"]:
        report("figure_source", "source_kind and source_type must agree when both are supplied.")
    bounds = (12, 18)
    if kind in ("math", "equation_card"):
        bounds = (16, 24)
        _math_fields(el, report)
    elif kind == "text":
        bounds = _role_sizes(el.get("role"))
        _text_fields(el, report)
    elif kind == "badge":
        bounds = (12, 13)
    _typography(el, {"size_pt": bounds, "label_size_pt": (12, 18)}, report)
    if kind in FIGURES:
        for key, rule in (("citation", "missing_citation"), ("legend_note", "missing_legend")):
            _required(el, key, _nonempty, report, rule)
        _provenance(el, kind, base_dir, report)
    if kind in ("arrow", "line"):
        _choices(el, {"head": ("end", "both", "none")}, report)
    elif kind in ("callout_box", "callout_oval"):
        _choices(el, {"label_pos": ("top", "bottom", "right", "left")}, report)
    elif kind == "divider":
        _choices(el, {"orientation": ("h", "v")}, report)
    elif kind == "node":
        _choices(el, {"shape": ("rect", "round_rect")}, report)
        _optional(el, ("fill",), is_color, report)
        _required(el, "text", _nonempty, report, "node_text")
    elif kind == "table":
        _table_fields(el, report)
    _course_fields(el, kind, report)


def _field_texts(record, keys):
    for key in keys:
        if _string(record.get(key)):
            yield record[key]


def _objects(value):
    return (entry for entry in value if isinstance(entry, dict)) if isinstance(value, list) else ()


def _entry_labels(value):
    if isinstance(value, list):
        for entry in value:
            if _string(entry):
                yield entry
            elif isinstance(entry, dict):
                fields = list(_field_texts(entry, ("label", "text", "detail")))
                if fields:
                    yield " ".join(fields)


def _element_prose(el):
    yield from _field_texts(el, ("title", "body", "text", "label", "badge", "kicker", "caption", "subtext", "hint",
                                 "center_label", "center_sublabel", "boundary_label", "condition", "legend_note"))
    if _string(el.get("symbols")):
        yield el["symbols"]
    if isinstance(el.get("runs"), list):
        yield "".join(run.get("text", "") for run in _objects(el["runs"]) if _string(run.get("text")))
    for key in ("bullets", "numbered", "items", "edges", "symbols", "headers"):
        if key == "items" and el.get("type") == "numbered_list":
            for item in _objects(el.get("items")):
                yield from _field_texts(item, ("title", "detail", "number"))
        else:
            yield from _entry_labels(el.get(key))
    if isinstance(el.get("rows"), list):
        for row in el["rows"]:
            yield from _entry_labels(row)
    for record in _objects(el.get("steps")):
        yield from _field_texts(record, ("title", "detail", "record", "tag"))
    for record in _objects(el.get("nodes")):
        yield from _field_texts(record, ("label", "detail"))


def _prose(blocks, citations, report):
    for block in [*blocks, *citations]:
        if match := GLYPHS.search(block):
            report("unsafe_glyph", f"Glyph {match[0]!r} may be missing in PowerPoint. Use native OMML math or a safe glyph.")
        for token in STALE_TOKENS:
            if token in block:
                report("stale_text", f"Remove scaffold text {token!r}.")
    for block in blocks:
        if CONTRAST.search(block):
            report("contrast_cliche", "State the claim and its conditions directly.")
        for token in HARD_PHRASES:
            if token in block:
                report("corporate_jargon", f"Replace {token!r} with a specific observation, mechanism or action.")
        for token in SOFT_PHRASES:
            if token in block:
                report("prose_filler", f"Trim filler phrase {token!r}.", "WARNING")


def _fingerprint(elements):
    def coord(value):
        return round(value * 4) if _number(value) and abs(value) <= 30 else None

    def signature(el):
        kind = el.get("type")
        height = el.get("h", SECTION_HEADER_H if kind == "section_header" else None)
        geometry = ("x", "y", "w", "x1", "y1", "x2", "y2", "cx", "cy", "length")
        return repr(kind), coord(height), *(coord(el.get(key)) for key in geometry)

    return tuple(sorted(map(signature, elements), key=repr))


def _underfilled(elements):
    if len(elements) not in (1, 2) or any(el.get("type") != "text" for el in elements):
        return False
    return all(len("".join(_element_prose(el)).strip()) <= 44
               or (_positive(el.get("w")) and _positive(el.get("h")) and el["w"] * el["h"] < 1.5)
               for el in elements)


def _slide_fields(slide, report):
    layout = slide.get("layout")
    if layout not in LAYOUTS:
        report("slide_layout", f"Unknown layout {layout!r}.")
        return False
    _required(slide, "title", _nonempty, report, "slide_title")
    _optional(slide, ("subtitle", "notes"), _string, report)
    if _string(slide.get("notes")) and re.search(r"^\s*\[Equation LaTeX \((?:OMML|PNG)\)\]", slide["notes"], re.M):
        report("reserved_notes", "Equation marker lines in speaker notes are reserved for the builder.")
    if layout == "cover":
        _optional(slide, ("context", "presenter", "date", "badge"), _string, report)
        _optional(slide, ("accent_rule",), _bool, report)
        if "highlights" in slide:
            for item in _records(slide["highlights"], 2, 3, "label", report, "cover_highlights"):
                _required(item, "detail", _nonempty, report, "cover_highlights")
    if layout == "outline":
        title = slide.get("title")
        folded_title = title.casefold() if _string(title) else ""
        if (not ("提纲" in folded_title or "outline" in folded_title)
                or any(label in folded_title for label in ("目录", "contents", "agenda"))):
            report("outline_title", "Use 提纲 or Outline. Omit 目录, Contents, Table of Contents, and Agenda.")
        items = slide.get("items")
        if not (isinstance(items, list) and items and all(
                _nonempty(item) or (isinstance(item, dict) and _nonempty(item.get("label"))
                                    and _string(item.get("detail", ""))) for item in items)):
            report("outline_items", "Supply strings or objects with label and optional detail.")
    if layout == "section_divider":
        _optional(slide, ("number",), lambda v: _nonempty(v) or (type(v) is int and v > 0), report)
    if layout == "closing":
        _optional(slide, ("takeaway",), _string, report)
        _optional(slide, ("references",), lambda v: isinstance(v, list) and all(_nonempty(s) for s in v), report)
    if layout == "canvas":
        _choices(slide, {"header_style": HEADER_STYLES}, report)
        _optional(slide, ("section_tag", "footer_note"), _string, report)
    return True


def lint_spec(spec, *, base_dir=None):
    issues = []
    base_dir = Path(base_dir) if base_dir is not None else Path.cwd()
    if not isinstance(spec, dict):
        return [LintIssue("ERROR", 0, "schema", "Deck spec must be a JSON object.")]

    def deck_report(rule, message, severity="ERROR"):
        issues.append(LintIssue(severity, 0, rule, message))

    if spec.get("schema_version") != "1.0":
        deck_report("schema_version", 'schema_version must be "1.0".')
    for key, allowed in (("theme", tuple(THEMES)), ("mode", MODES), ("header_style", HEADER_STYLES)):
        _optional(spec, (key,), lambda v: v in allowed, deck_report, key)
    for key in ("allow_image_gen", "asset_intake_confirmed"):
        _optional(spec, (key,), _bool, deck_report, key)
    if "meta" in spec:
        if not isinstance(spec["meta"], dict):
            deck_report("meta", "meta must be an object.")
        else:
            _optional(spec["meta"], ("course", "presenter", "date"), _string, deck_report, "meta")
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        deck_report("slides", "slides must be a non-empty list.")
        return issues
    has_image, previous = False, None
    for i, slide in enumerate(slides, 1):
        def report(rule, message, severity="ERROR"):
            issues.append(LintIssue(severity, i, rule, message))

        if not isinstance(slide, dict):
            report("slide_type", "Each slide must be an object.")
            previous = None
            continue
        if not _slide_fields(slide, report):
            previous = None
            continue
        layout = slide["layout"]
        blocks = list(_field_texts(slide, ("title", "subtitle", "context", "presenter", "date", "badge", "takeaway",
                                           "section_tag", "footer_note", "number")))
        if layout == "cover" and isinstance(spec.get("meta"), dict):
            used = {"course": "context", "presenter": "presenter", "date": "date"}
            blocks += list(_field_texts(spec["meta"], (key for key, override in used.items() if override not in slide)))
        blocks += list(_entry_labels(slide.get("items")))
        if layout == "cover":
            for item in _objects(slide.get("highlights")):
                blocks.extend(_field_texts(item, ("label", "detail")))
        citations = list(_entry_labels(slide.get("references")))
        if layout == "canvas":
            elements = slide.get("elements")
            if not isinstance(elements, list):
                report("canvas_elements", "canvas requires an elements list.")
                previous = None
                continue
            valid = []
            for j, el in enumerate(elements):
                def element_report(rule, message, severity="ERROR"):
                    report(rule, f"elements[{j}]: {message}", severity)

                if not isinstance(el, dict) or el.get("type") not in PRIMITIVES:
                    element_report("primitive_type", "Unknown or malformed primitive.")
                    continue
                kind = el["type"]
                valid.append(el)
                has_image |= kind == "image"
                _element(el, kind, base_dir, spec.get("allow_image_gen"), element_report)
                prose = list(_element_prose(el))
                if kind == "text" and el.get("role") == "citation":
                    citations.extend(prose)
                else:
                    blocks.extend(prose)
                citations.extend(_field_texts(el, ("citation",)))
            if _underfilled(valid):
                report("underfilled_slide", "One or two small text boxes need a substantive visual or a different layout.", "WARNING")
            fingerprint = _fingerprint(valid)
            if fingerprint and fingerprint == previous:
                report("duplicate_layout", "Adjacent content slides use the same primitive geometry.", "WARNING")
            previous = fingerprint
        else:
            previous = None
        _prose(blocks, citations, report)
    if has_image and spec.get("asset_intake_confirmed") is not True:
        deck_report("asset_intake", "Confirm which user-supplied images must appear before selecting other assets.", "WARNING")
    return issues


def lint_spec_file(spec_path: Path) -> Tuple[List[LintIssue], Any]:
    def invalid_constant(value):
        raise ValueError(f"{value} is not a JSON number.")

    try:
        spec = json.loads(spec_path.read_text(encoding="utf-8"), parse_constant=invalid_constant)
    except (OSError, UnicodeError, ValueError) as exc:
        return [LintIssue("ERROR", 0, "json_syntax", f"Invalid JSON in {spec_path.name}: {exc}")], None
    issues = lint_spec(spec, base_dir=spec_path.parent)
    return issues, spec


def format_issues(issues: List[LintIssue]) -> str:
    if not issues:
        return "CHECK OK: 0 ERROR(s), 0 WARNING(s)."
    errs = [i for i in issues if i.severity == "ERROR"]
    warns = [i for i in issues if i.severity == "WARNING"]
    lines = [f"Lint summary: {len(errs)} ERROR(s), {len(warns)} WARNING(s)"]
    for i in issues:
        loc = "DECK" if i.slide == 0 else f"S{i.slide:02d}"
        lines.append(f"  [{i.severity:7s}] {loc} ({i.rule}): {i.message}")
    return "\n".join(lines)


def issues_to_dict(issues: List[LintIssue]) -> List[Dict[str, Any]]:
    return [asdict(i) for i in issues]
