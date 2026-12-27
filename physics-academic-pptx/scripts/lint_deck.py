"""Validate the v2 deck schema, authored geometry, and academic content."""

from __future__ import annotations

import json
import math
import re
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Any, List, Tuple

from PIL import Image

from design_tokens import COLORS, CONTENT_BOTTOM, CONTENT_RIGHT, CONTENT_TOP, CONTENT_W, MARGIN_X
from math_omml import UnsupportedMathSyntaxError, validate_math_spec

VALID_MODES = ("paper_reading", "research_progress")
VALID_HEADER_STYLES = ("rule", "numbered", "clean")
VALID_LAYOUTS = ("cover", "outline", "closing", "canvas")
VALID_SOURCE_TYPES = ("literature", "self_experiment", "self_schematic", "ai_generated")
VALID_EVIDENCE_TYPES = ("observation", "model_assumption", "interpretation", "literature", "plan")
RECT_TYPES = ("image", "placeholder", "text", "math", "callout_box", "callout_oval", "node", "table")
VISUAL_TYPES = ("image", "placeholder", "node", "table", "math", "arrow")
TEXT_ROLES = ("body", "heading", "takeaway", "annotation", "callout", "citation")
CONTENT_RECT = (MARGIN_X, CONTENT_TOP, CONTENT_RIGHT, CONTENT_BOTTOM)

HARD_BANNED_PHRASES = [
    "这是一个非常好的问题",
    "这是一个好问题",
    "很高兴为您解答",
    "毋庸置疑",
    "显而易见的是",
    "本质上",
    "在本质层面",
    "值得注意的是",
    "需要特别说明的是",
    "综上所述",
    "总而言之",
    "这启示我们",
    "由此可见",
    "众所周知",
    "不言而喻",
    "深刻揭示了",
    "完美诠释了",
    "闭环",
    "抓手",
    "赋能",
    "组合拳",
    "心智",
    "打法",
    "阵地",
    "降维打击",
    "破局",
    "生态位",
]

SOFT_WARNING_PHRASES = [
    "具有重要意义",
    "落地",
    "沉淀",
    "对齐",
    "痛点",
    "链路",
    "第一性原理",
]

BANNED_PATTERNS = [
    (re.compile(r"不是[^。！？\n]+?而是"), "禁用对比模板“不是……而是……”（请直接陈述正向物理事实与成立边界）"),
    (re.compile(r"不仅.{1,25}而且"), "建议避免空泛递进模板“不仅……而且……”（直接给具体观测量与机制）"),
]

STALE_TOKENS = ["Lorem ipsum", "单击此处", "TODO", "TBD", "XXXX", "Name name name"]

CJK_RE = re.compile(r"[\u3400-\u9fff\uf900-\ufaff\U00020000-\U000323af]")


@dataclass
class LintIssue:
    severity: str  # "ERROR" | "WARNING"
    slide: int     # 0 for deck-level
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
    return isinstance(value, str) and (value in COLORS or re.fullmatch(r"#?[0-9A-Fa-f]{6}", value))


def _entries(values):
    return isinstance(values, list) and bool(values) and all(
        _nonempty(entry) or (isinstance(entry, dict) and _nonempty(entry.get("text"))
                             and _string(entry.get("label", "")))
        for entry in values
    )


def _positive(value):
    return _number(value) and value > 0


def _point(x, y):
    return (MARGIN_X - 1e-9 <= x <= CONTENT_RIGHT + 1e-9
            and CONTENT_TOP - 1e-9 <= y <= CONTENT_BOTTOM + 1e-9)


def _validate_geometry(el, kind, report):
    if kind in RECT_TYPES:
        x, y, w, h = (el.get(k) for k in ("x", "y", "w", "h"))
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


def _image_fields(el, kind, base_dir, allow_image_gen, report):
    _choices(el, {"source_type": ("placeholder",) if kind == "placeholder" else VALID_SOURCE_TYPES,
                  "meta_align": ("center", "left")}, report)
    if "source_type" not in el:
        report("figure_source", "source_type is required.")
    if el.get("source_type") == "ai_generated" and allow_image_gen is not True:
        report("ai_image_lock", "AI-generated image requires allow_image_gen: true.")
    for key, rule in (("citation", "missing_citation"), ("legend_note", "missing_legend")):
        if not _nonempty(el.get(key)):
            report(rule, f"Every figure and placeholder requires non-empty {key}.")
    _optional(el, ("caption",), _string, report)
    if kind == "placeholder":
        if not _nonempty(el.get("label")):
            report("figure_placeholder", "Placeholder requires a non-empty label.")
        _optional(el, ("hint",), _string, report)
        def aspect_ratio(value):
            if not isinstance(value, str) or not re.fullmatch(r"\d+(?:\.\d+)?:\d+(?:\.\d+)?", value):
                return False
            return all(_positive(float(part)) for part in value.split(":"))
        _optional(el, ("aspect_ratio",), aspect_ratio, report)
        return

    _choices(el, {"fit": ("contain", "fill")}, report)
    _optional(el, ("show_meta",), lambda value: type(value) is bool, report)
    if "crop" in el:
        crop = el["crop"]
        if not (isinstance(crop, list) and len(crop) == 4 and all(_number(n) for n in crop)
                and 0 <= crop[0] < crop[2] <= 1 and 0 <= crop[1] < crop[3] <= 1):
            report("image_crop", "crop must be [x0, y0, x1, y1] with ordered normalized coordinates.")
    if not _nonempty(el.get("path")):
        report("figure_path_type", "Image requires a non-empty file path.")
        return
    try:
        path = Path(el["path"]).expanduser()
        if not path.is_absolute() and base_dir is not None:
            path = base_dir / path
        if not path.is_file():
            report("figure_missing_file", f"Image file not found: {path}.")
            return
        with Image.open(path) as bitmap:
            bitmap.load()
    except (OSError, ValueError, RuntimeError, Image.DecompressionBombError) as exc:
        report("figure_invalid_image", f"Pillow could not load the image: {exc}.")


def _validate_text(el, report):
    fields = [key for key in ("text", "bullets", "numbered", "runs") if key in el]
    if len(fields) != 1:
        report("text_content", "Supply exactly one of text, bullets, numbered, or runs.")
    _optional(el, ("text",), _nonempty, report)
    _optional(el, ("bullets", "numbered"), _entries, report)
    _optional(el, ("line_spacing",), _positive, report)
    _optional(el, ("space_after_pt",), lambda n: _number(n) and 0 <= n <= 1584, report)
    _choices(el, {"align": ("left", "center", "right"), "valign": ("top", "middle", "bottom"),
                  "font": ("sans", "serif"), "role": TEXT_ROLES}, report)
    _optional(el, ("accent_bar",), lambda v: v is False or v in ("navy", "accent_red"), report)
    if "runs" in el:
        runs = el["runs"]
        if not (isinstance(runs, list) and runs and all(
                isinstance(run, dict) and _string(run.get("text")) for run in runs)):
            report("text_runs", "runs must be a non-empty list of objects with string text.")
            return
        if not any(run["text"].strip() for run in runs):
            report("text_runs", "runs must contain visible text.")
        for i, run in enumerate(runs):
            def run_issue(rule, message):
                report(rule, f"runs[{i}]: {message}")
            _optional(run, ("bold", "italic"), lambda value: type(value) is bool, run_issue)
            _optional(run, ("size_pt",), _font_size, run_issue)
            _optional(run, ("color",), _color, run_issue)
            _choices(run, {"font": ("sans", "serif")}, run_issue)


def _font_size(value):
    return _number(value) and 1 <= value <= 400


def _validate_table(el, report):
    headers, rows = el.get("headers"), el.get("rows")
    if not isinstance(headers, list) or not headers or not all(_nonempty(v) for v in headers):
        report("table_headers", "headers must be a non-empty list of non-empty strings.")
        return
    if not (isinstance(rows, list) and rows and all(
            isinstance(row, list) and len(row) == len(headers)
            and all(_string(v) or _number(v) for v in row) for row in rows)):
        report("table_rows", "rows must contain rows of strings or finite numbers matching the header length.")
    _optional(el, ("col_widths",), lambda v: isinstance(v, list) and len(v) == len(headers)
              and all(_positive(w) for w in v), report)


def _validate_element(el, kind, base_dir, allow_image_gen, report):
    rect = _validate_geometry(el, kind, report)
    _optional(el, ("size_pt", "label_size_pt"), _font_size, report)
    _optional(el, ("color", "border_color", "text_color", "label_color"), _color, report)
    _optional(el, ("bold", "italic", "dashed", "hollow"), lambda value: type(value) is bool, report)
    _optional(el, ("width_pt",), lambda v: _number(v) and 0 < v <= 1584, report)
    _optional(el, ("label", "caption", "subtext"), _string, report)
    if kind in ("image", "placeholder"):
        _image_fields(el, kind, base_dir, allow_image_gen, report)
    elif kind == "text":
        _validate_text(el, report)
    elif kind == "math":
        latex = el.get("latex")
        mode = el.get("mode", "omml")
        _choices(el, {"style": ("plain", "rule_left", "framed"), "mode": ("omml", "png")}, report)
        if not _nonempty(latex) or any(c in latex for c in "\r\n"):
            report("math_syntax", "latex must be a non-empty single-line expression.")
        elif mode in ("omml", "png"):
            try:
                validate_math_spec(latex, mode=mode)
            except (UnsupportedMathSyntaxError, ValueError, RecursionError) as exc:
                report("math_syntax", str(exc))
    elif kind in ("arrow", "line"):
        _choices(el, {"head": ("end", "both", "none")}, report)
    elif kind in ("callout_box", "callout_oval"):
        _choices(el, {"label_pos": ("top", "bottom", "right", "left")}, report)
    elif kind == "divider":
        _choices(el, {"orientation": ("h", "v")}, report)
    elif kind == "node":
        _choices(el, {"shape": ("rect", "round_rect"), "fill": ("bg", "tint")}, report)
        if not _nonempty(el.get("text")):
            report("node_text", "Node requires non-empty text.")
    elif kind == "table":
        _validate_table(el, report)
    return rect


def _entry_texts(entries):
    if isinstance(entries, list):
        for entry in entries:
            if isinstance(entry, str):
                yield entry
            elif isinstance(entry, dict):
                for k in ("label", "text"):
                    if isinstance(entry.get(k), str):
                        yield entry[k]


def _element_texts(el):
    """Yield authored prose, marking text that is bibliographic and excluded from density."""
    kind = el.get("type")
    citation = kind == "text" and el.get("role") == "citation"
    for key in ("text", "label", "subtext", "hint", "caption", "legend_note", "citation"):
        if isinstance(el.get(key), str):
            yield key, el[key], citation or key == "citation"
    if isinstance(el.get("runs"), list):
        yield "runs", "".join(
            r["text"] for r in el["runs"] if isinstance(r, dict) and isinstance(r.get("text"), str)
        ), citation
    for key in ("bullets", "numbered", "headers"):
        for value in _entry_texts(el.get(key)):
            yield key, value, citation
    if isinstance(el.get("rows"), list):
        for row in el["rows"]:
            for value in _entry_texts(row):
                yield "rows", value, False


def _normalized(text):
    return " ".join(text.split())


def shared_metadata_missing(elements, visible_text):
    normalized = _normalized(visible_text)
    for i, el in enumerate(elements):
        if not isinstance(el, dict) or el.get("type") != "image" or el.get("show_meta") is not False:
            continue
        for key in ("citation", "legend_note"):
            value = el.get(key)
            if _nonempty(value) and _normalized(value) not in normalized:
                yield i, key


def _union_area(rects):
    x_coords = sorted({v for x0, _, x1, _ in rects for v in (x0, x1)})
    area = 0
    for left, right in zip(x_coords, x_coords[1:]):
        intervals = sorted((y0, y1) for x0, y0, x1, y1 in rects if x0 < right and x1 > left)
        bottom = CONTENT_TOP
        for y0, y1 in intervals:
            area += max(0, y1 - max(y0, bottom)) * (right - left)
            bottom = max(bottom, y1)
    return area


def _check_prose(text_fields, layout, allow, report):
    total_cjk = 0
    for field, text, citation in text_fields:
        if not citation:
            total_cjk += len(CJK_RE.findall(text))
        for stale in STALE_TOKENS:
            if stale in text:
                report("ERROR", "stale_placeholder", f"{field}: contains stale token {stale!r}.")
        if citation:
            continue
        for phrase in HARD_BANNED_PHRASES:
            if phrase in text and phrase not in allow:
                report("ERROR", "ai_slop_banned", f"{field}: contains banned phrase {phrase!r}.")
        for phrase in SOFT_WARNING_PHRASES:
            if phrase in text and phrase not in allow:
                report("WARNING", "ai_slop_soft", f"{field}: replace {phrase!r} with a concrete mechanism or metric.")
        for pattern, message in BANNED_PATTERNS:
            for match in pattern.finditer(text):
                if match[0] not in allow:
                    level = "ERROR" if "不是" in pattern.pattern else "WARNING"
                    report(level, "rhetorical_template", f"{field}: {message} ({match[0]!r}).")
        if layout in ("canvas", "outline") and ("!" in text or "！" in text):
            report("WARNING", "exclamation_bloat", f"{field}: avoid exclamation marks in academic prose.")
    if total_cjk > 145:
        level = "ERROR" if total_cjk > 220 else "WARNING"
        threshold = 220 if level == "ERROR" else 145
        report(level, "text_density", f"Non-citation CJK count is {total_cjk} (>{threshold}). Tighten or split the slide.")


def _canvas_checks(elements, base_dir, allow_image_gen, report, text_fields):
    if not isinstance(elements, list):
        report("ERROR", "canvas_elements", "canvas.elements must be a JSON list.")
        return
    boxes, visible, has_visual = [], [], False
    for i, el in enumerate(elements):
        if not isinstance(el, dict) or el.get("type") not in (*RECT_TYPES, "arrow", "line", "divider", "dot"):
            kind = el.get("type") if isinstance(el, dict) else el
            report("ERROR", "element_type", f"elements[{i}]: unknown element type {kind!r}.")
            continue
        kind = el["type"]
        def element_issue(rule, message):
            report("ERROR", rule, f"elements[{i}]: {message}")
        rect = _validate_element(el, kind, base_dir, allow_image_gen, element_issue)
        has_visual |= kind in VISUAL_TYPES
        if kind == "text" and rect:
            boxes.append(rect)
        for key, value, citation in _element_texts(el):
            if kind == "image" and el.get("show_meta") is False and key in ("legend_note", "citation"):
                continue
            text_fields.append((f"elements[{i}].{key}", value, citation))
            visible.append(value)
    for i, key in shared_metadata_missing(elements, "\n".join(visible)):
        report("ERROR", "hidden_figure_meta", f"elements[{i}].{key}: include this text visibly elsewhere on the slide.")
    if not has_visual and _union_area(boxes) < 0.18 * CONTENT_W * (CONTENT_BOTTOM - CONTENT_TOP):
        report("WARNING", "underfilled_slide",
               "Text occupies under 18% of the canvas. Compose a mechanism flowchart, three-line comparison table, or subfigure.")


def lint_spec(spec: Any, *, base_dir: Path | None = None) -> List[LintIssue]:
    if not isinstance(spec, dict):
        return [LintIssue("ERROR", 0, "root_type", "Deck spec root must be a JSON object.")]
    issues = []
    def deck_issue(rule, message, level="ERROR"):
        issues.append(LintIssue(level, 0, rule, message))

    if spec.get("schema_version") != "2.0":
        deck_issue("schema_version", "schema_version must be '2.0'.")
    if spec.get("mode") not in VALID_MODES:
        deck_issue("mode", f"Expected one of {VALID_MODES}.")
    if spec.get("header_style", "rule") not in VALID_HEADER_STYLES:
        deck_issue("header_style", f"Expected one of {VALID_HEADER_STYLES}.")
    meta = spec.get("meta", {})
    if not isinstance(meta, dict):
        deck_issue("meta_type", "meta must be an object.")
        meta = {}
    slide_strings = ("title", "subtitle", "author", "advisor_or_context", "date", "contact")
    for key in slide_strings:
        if key in meta and not _string(meta[key]):
            deck_issue("meta_field", f"meta.{key} must be a string.")
    for key, rule in (("allow_image_gen", "allow_image_gen_type"), ("asset_intake_confirmed", "asset_intake_type")):
        if type(spec.get(key, False)) is not bool:
            deck_issue(rule, f"{key} must be a JSON boolean (true/false).")
    if spec.get("asset_intake_confirmed", False) is False:
        deck_issue("asset_intake", "Confirm the inventory of user-supplied figures before delivery.", "WARNING")

    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        deck_issue("slides", "slides must be a non-empty JSON list.")
        return issues
    if spec.get("mode") == "paper_reading":
        if not any(isinstance(s, dict) and s.get("layout") == "outline" for s in slides):
            deck_issue("mode_paper_outline", "A paper-reading deck needs a 提纲 slide.", "WARNING")
        if not 9 <= len(slides) <= 15:
            deck_issue("mode_slide_count", "Plan around 10–13 slides for a 10+5 minute paper reading.", "WARNING")

    for idx, slide in enumerate(slides, start=1):
        def report(level, rule, message):
            issues.append(LintIssue(level, idx, rule, message))
        if not isinstance(slide, dict):
            report("ERROR", "slide_type", "Slide entry must be a JSON object.")
            continue
        layout = slide.get("layout")
        if layout not in VALID_LAYOUTS:
            report("ERROR", "layout", f"Unknown layout {layout!r}.")
            continue
        title = slide.get("title")
        if layout == "outline" and (not _nonempty(title) or "提纲" not in title or "目录" in title):
            report("ERROR", "outline_title", "Outline title must contain 提纲 and exclude 目录.")
        elif isinstance(title, str) and "目录" in title:
            report("ERROR", "no_mulu", "Use 提纲 for academic seminar navigation.")
        if layout == "canvas" and not _nonempty(title):
            report("ERROR", "slide_title", "Canvas requires a non-empty title.")
        if "notes" in slide and (not _string(slide["notes"]) or re.search(r"^\s*\[Equation LaTeX \(", slide["notes"], re.M)):
            report("ERROR", "slide_notes", "notes must be text without reserved equation note markers.")
        for key, choices in (("header_style", VALID_HEADER_STYLES), ("evidence_type", VALID_EVIDENCE_TYPES)):
            if key in slide and slide[key] not in choices:
                report("ERROR", key, f"Invalid {key}: {slide[key]!r}.")
        allow = slide.get("allow_phrases", [])
        if not isinstance(allow, list) or not all(_nonempty(value) for value in allow):
            report("ERROR", "allow_phrases", "allow_phrases must be a list of non-empty strings.")
            allow = []
        text_fields = []
        for key in slide_strings:
            value = slide.get(key, meta.get(key) if layout in ("cover", "closing") else None)
            if _string(value):
                text_fields.append((key, value, False))
            elif key in slide:
                report("ERROR", "slide_field", f"{key} must be a string.")
        if layout == "outline":
            if not _entries(slide.get("items")):
                report("ERROR", "outline_items", "Outline requires a non-empty items list.")
            text_fields.extend(("items", s, False) for s in _entry_texts(slide.get("items")))
        if layout == "canvas":
            _canvas_checks(slide.get("elements"), base_dir, spec.get("allow_image_gen"), report, text_fields)
        elif "elements" in slide:
            report("ERROR", "canvas_elements", "Only canvas slides accept elements.")
        _check_prose(text_fields, layout, set(allow), report)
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
