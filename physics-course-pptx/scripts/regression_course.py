#!/usr/bin/env python3
"""End-to-end regression tests for course deck lint, packaging, geometry and preview."""

from __future__ import annotations

import sys

sys.dont_write_bytecode = True

import ast
import copy
import io
import json
import shutil
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path

from lxml import etree
from PIL import Image, ImageDraw, PngImagePlugin
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches

from build_pptx import _segment_hits, build_deck
from lint_deck import FIGURES, PRIMITIVES, lint_spec, lint_spec_file
from pdf_tools import extract_pdf_figure, rasterize_pdf_to_contact_sheet
from themes import DEFAULT_THEME, SLIDE_H, SLIDE_W, THEMES, TOKENS, rgb
from verify_and_preview import NS, _extract_omml_note_equations, render_preview, verify_pptx

ROOT = Path(__file__).resolve().parents[1]
SMOKE = ROOT / "fixtures" / "smoke_deck.json"
SCRIPT = ROOT / "scripts" / "deck_cli.py"
PROVENANCE = {"citation": "Source: original teaching sketch.", "legend_note": "Arrows show traversal."}
PALETTES = {
    "white_blue": ("FFFFFF FFFFFF FFFFFF F3F5F8 E8EEFC E9F5F2 E6EAEF C9D0D8 1B2430 2F3A48 "
                   "6B7684 2F75C3 1F497D 0E9F8A C0392B D97706 F3F5F8 94A3B8 E8EEFC"),
    "pure_white": ("FFFFFF FFFFFF FFFFFF F3F5F8 EEF2F7 F0FDFA E6EAEF C9D0D8 1B2430 2F3A48 "
                   "6B7684 1E40AF 334155 0F766E B91C1C B45309 F8FAFC 94A3B8 EEF2F7"),
}


def fixture():
    return json.loads(SMOKE.read_text(encoding="utf-8"))


def rect(kind, x=0.6, y=1.15, w=3.6, h=1.2, **fields):
    return {"type": kind, "x": x, "y": y, "w": w, "h": h, **fields}


def deck(*elements, **fields):
    return {"schema_version": "1.0", **fields,
            "slides": [{"layout": "canvas", "title": "实验条件与结果", "elements": list(elements)}]}


def cycle(count=4, **fields):
    return rect("cycle_diagram", w=9.2, h=5.55, **{
        **PROVENANCE, "nodes": [{"label": f"状态 {i+1}", "detail": "热交换"} for i in range(count)],
        "edges": [f"传递 {i+1}" for i in range(count)], "center_label": "工作介质",
        "center_sublabel": "循环", "boundary_label": "系统边界", **fields,
    })


def equation(kind="math", **fields):
    metadata = {"symbols": ["x 为读数", "y 为响应"], "condition": "环境温度恒定。"} if kind == "equation_card" else {}
    return rect(kind, w=4.42, h=2.20, **{**metadata, "latex": r"x^2+y^2=1", **fields})


def xp(el, expression):
    return etree._Element.xpath(el, expression, namespaces=NS)


def points(shape):
    root = xp(shape._element, "./p:spPr/a:xfrm")[0]
    x, y, w, h = (getattr(shape, key).inches for key in ("left", "top", "width", "height"))
    fh = root.get("flipH") in ("1", "true")
    fv = root.get("flipV") in ("1", "true")
    return x + w * fh, y + h * fv, x + w * (not fh), y + h * (not fv)


class Workspace(unittest.TestCase):
    def setUp(self):
        sandbox = tempfile.TemporaryDirectory(prefix="course-regression-")
        self.addCleanup(sandbox.cleanup)
        self.work = Path(sandbox.name)

    def build(self, spec, *, verify=True, brand=None):
        path = self.work / "deck.pptx"
        self.assertEqual([], lint_spec(spec, base_dir=self.work))
        build_deck(spec, path, base_dir=self.work, brand_config_path=brand)
        if verify:
            self.assertEqual([], verify_pptx(path, spec))
        return path

    def rule(self, issues, rule, severity="ERROR"):
        self.assertIn((rule, severity), [(issue.rule, issue.severity) for issue in issues], issues)

    def rewrite_package(self, path, changes, *, additions=None):
        target = self.work / "changed.pptx"
        with zipfile.ZipFile(path) as original, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as edited:
            for member in original.namelist():
                data = original.read(member)
                edited.writestr(member, changes[member](data) if member in changes else data)
            for name, data in (additions or {}).items():
                edited.writestr(name, data)
        return target

    def run_cli(self, *args, exit_code=0, script=SCRIPT):
        result = subprocess.run([sys.executable, str(script), *map(str, args)],
                                cwd=self.work, capture_output=True, text=True, check=False)
        self.assertEqual(exit_code, result.returncode, result.stderr + result.stdout)
        self.assertEqual("", result.stderr)
        return result.stdout


class LintRegression(Workspace):
    def test_editorial_fields_keep_typography_and_prose_rules(self):
        self.assertEqual(19, len(PRIMITIVES))
        for element, rule in (
            (rect("card", title="测量", variant="raised"), "element_field"),
            (rect("card", title="测量", kicker=""), "element_field"),
            (rect("card", title="测量", kicker="闭环"), "corporate_jargon"),
            (rect("section_header"), "section_header_text"),
            ({"type": "section_header", "x": .6, "y": 6.7, "w": 3, "text": "校准"}, "element_bounds"),
            (rect("numbered_list", items=[]), "numbered_list_items"),
            (rect("numbered_list", items=[{"title": "校准", "number": True}]), "element_field"),
            (rect("numbered_list", items=[{"title": "闭环"}]), "corporate_jargon"),
            (rect("numbered_list", items=[{"title": "校准"}], body_size_pt=11), "typography"),
            (rect("numbered_list", items=[{"title": "校准"}], title_size_pt=19), "typography"),
        ):
            self.rule(lint_spec(deck(element)), rule)
        for highlights, rule in (([], "cover_highlights"), ([{"label": "测量", "detail": "记录"}], "cover_highlights"),
                                 ([{"label": "测量", "detail": "记录"}, {"label": "误差"}], "cover_highlights"),
                                 ([{"label": "闭环", "detail": "记录"}] * 2, "corporate_jargon")):
            self.rule(lint_spec({**deck(), "slides": [
                {"layout": "cover", "title": "实验", "highlights": highlights},
            ]}), rule)

    def test_deck_schema_and_strict_types(self):
        for key, value, rule in (("schema_version", 1.0, "schema_version"), ("theme", {}, "theme"),
                                 ("mode", "unlisted", "mode"), ("header_style", 12, "header_style"),
                                 ("allow_image_gen", 1, "allow_image_gen"), ("allow_image_gen", "false", "allow_image_gen"),
                                 ("asset_intake_confirmed", 1, "asset_intake_confirmed"), ("meta", [], "meta"),
                                 ("slides", [], "slides")):
            with self.subTest(key=key, value=value):
                self.rule(lint_spec({**deck(), key: value}), rule)
        self.rule(lint_spec([]), "schema")
        self.rule(lint_spec({"schema_version": "1.0", "slides": [{}]}), "slide_layout")
        self.rule(lint_spec({"schema_version": "1.0", "slides": [None]}), "slide_type")
        self.rule(lint_spec(deck({"type": []})), "primitive_type")
        spec = self.work / "malformed.json"
        for content in ('{"allow_image_gen": NaN}', "{"):
            spec.write_text(content)
            self.rule(lint_spec_file(spec)[0], "json_syntax")

    def test_outline_titles(self):
        spec = {**deck(), "slides": [{"layout": "outline", "items": ["模型", {"label": "结果", "detail": "误差"}]}]}
        for title in ("汇报提纲", "实验提纲", "Outline", "Experiment OUTLINE"):
            with self.subTest(title=title):
                spec["slides"][0]["title"] = title
                self.assertEqual([], lint_spec(spec))
        for title in ("目录", "提纲与目录", "Table of Contents", "Contents", "Agenda", "Outline and AGENDA",
                      "Outline and contents", "Outline 目录", "实验步骤"):
            with self.subTest(title=title):
                spec["slides"][0]["title"] = title
                self.rule(lint_spec(spec), "outline_title")

    def test_slide_layout_validation(self):
        for layout, extra, rule in (("outline", {"items": []}, "outline_items"), ("cover", {"accent_rule": 1}, "element_field"),
                                    ("section_divider", {"number": False}, "element_field"),
                                    ("closing", {"references": [""]}, "element_field"),
                                    ("canvas", {"elements": {}}, "canvas_elements"),
                                    ("canvas", {"elements": [], "header_style": "other"}, "element_field")):
            with self.subTest(layout=layout):
                self.rule(lint_spec({**deck(), "slides": [{"layout": layout, "title": "提纲", **extra}]}), rule)
        self.rule(lint_spec({**deck(), "slides": [{"layout": "cover", "title": "定律", "notes":
                                                   "[Equation LaTeX (OMML)] x"}]}), "reserved_notes")

    def test_asset_intake_ai_lock_and_paths(self):
        image = self.work / "input.png"
        Image.new("RGB", (120, 85), "white").save(image)
        figure = rect("image", h=1.6, path=image.name, source_kind="ai_generated", **PROVENANCE)
        cases = [
            ({}, "ai_image_lock", "ERROR"), ({}, "asset_intake", "WARNING"),
            ({"allow_image_gen": 1, "asset_intake_confirmed": 1}, "ai_image_lock", "ERROR"),
        ]
        for values, rule, severity in cases:
            self.rule(lint_spec(deck(figure, **values), base_dir=self.work), rule, severity)
        self.assertEqual([], lint_spec(deck(figure, allow_image_gen=True, asset_intake_confirmed=True), base_dir=self.work))
        self.rule(lint_spec(deck(dict(figure, path="absent.png"), allow_image_gen=True), base_dir=self.work),
                  "figure_missing_file")
        self.rule(lint_spec(deck(dict(figure, crop=[0, 0, 0, 1]), allow_image_gen=True), base_dir=self.work), "image_crop")
        image.write_text("invalid")
        self.rule(lint_spec(deck(figure, allow_image_gen=True), base_dir=self.work), "figure_invalid_image")

    def test_figure_and_formula_required_metadata(self):
        for visual in (rect("image", path="absent.png", **PROVENANCE),
                       rect("placeholder", label="实验图", **PROVENANCE), cycle()):
            self.assertIn(visual["type"], FIGURES)
            for key, rule in (("citation", "missing_citation"), ("legend_note", "missing_legend")):
                with self.subTest(type=visual["type"], key=key):
                    self.rule(lint_spec(deck(dict(visual, **{key: " "}))), rule)
        self.rule(lint_spec(deck(equation("equation_card", symbols=[]))), "missing_symbols")
        self.rule(lint_spec(deck(equation("equation_card", condition=""))), "missing_condition")

    def test_dual_latex_validation_for_each_mode(self):
        for kind in ("math", "equation_card"):
            for mode in ("omml", "png"):
                for latex, engine in ((r"\const+x", "mathtext:"), (r"\frac{1", "OMML:"),
                                      (r"\begin{matrix}x\end{matrix}", "OMML:"), (r"\widehat{xy}", "OMML:")):
                    with self.subTest(kind=kind, mode=mode, latex=latex):
                        issues = lint_spec(deck(equation(kind, latex=latex, mode=mode)))
                        self.rule(issues, "math_syntax")
                        self.assertTrue(any(engine in issue.message for issue in issues))
                self.assertEqual([], lint_spec(deck(equation(kind, mode=mode, latex=r"$\frac{x}{2}$"))))
        self.rule(lint_spec(deck(equation(latex="x\ny"))), "math_syntax")

    def test_prose_and_glyph_rules(self):
        for phrase, rule, severity in (("边界不是容器而是气体", "contrast_cliche", "ERROR"),
                                       ("测量结果用于赋能", "corporate_jargon", "ERROR"),
                                       ("值得注意的是热量变化", "prose_filler", "WARNING"),
                                       ("TODO", "stale_text", "ERROR")):
            self.rule(lint_spec(deck(rect("text", text=phrase))), rule, severity)
        self.rule(lint_spec(deck(rect("text", runs=[{"text": "不是边界"}, {"text": "而是容器"}]))), "contrast_cliche")
        for glyph in "⟩⟨⊥ℐℏ₀₁₂₃₄₅₆₇₈₉":
            with self.subTest(glyph=glyph):
                self.rule(lint_spec(deck(rect("text", text=glyph))), "unsafe_glyph")
        self.assertEqual([], lint_spec(deck(equation(latex=r"\hbar + x_0"))))

    def test_canvas_variety_and_primitive_typography(self):
        small = rect("text", text="样品")
        self.rule(lint_spec(deck(small)), "underfilled_slide", "WARNING")
        repeated = deck(small)
        repeated["slides"].append(copy.deepcopy(repeated["slides"][0]))
        self.rule(lint_spec(repeated), "duplicate_layout", "WARNING")
        repeated["slides"][1]["elements"][0]["x"] += 2
        self.assertNotIn("duplicate_layout", [issue.rule for issue in lint_spec(repeated)])
        for element in (rect("text", text="测量", size_pt=11), rect("text", text="概念", role="hero_title", size_pt=19),
                        rect("text", text="概念", role="hero_title", bold=False), rect("text", role="citation", text="Source", font="sans"),
                        rect("text", runs=[{"text": "measure", "size_pt": 25}]), equation(size_pt=25),
                        rect("card", title="模型", title_size_pt=23), rect("card", title="模型", body_size_pt=19),
                        rect("table", headers=["量"], rows=[[1]], size_pt=11), rect("badge", text="范围", size_pt=14)):
            with self.subTest(element=element):
                self.rule(lint_spec(deck(element)), "typography")
        for element in (rect("text", text="概念", role="hero_title", size_pt=24), equation(size_pt=16),
                        rect("badge", text="范围", size_pt=13)):
            self.assertFalse(any(issue.severity == "ERROR" for issue in lint_spec(deck(element))))

    def test_primitive_schema_and_safe_geometry(self):
        cases = (
            (rect("text", text="条件", w=-2), "element_geometry"),
            (rect("text", text="条件", x=0.41), "element_bounds"),
            (rect("text", text="条件", y=0.97), "element_bounds"),
            (rect("text", text="条件", x=12, w=1), "element_bounds"),
            (rect("text", text="条件", y=6, h=0.97), "element_bounds"),
            (rect("text", text="条件", color="invalid"), "element_field"),
            (rect("text", text="条件", bullets=["测量"]), "text_content"),
            (rect("text", runs=[{"text": ""}]), "text_runs"),
            ({"type": "arrow", "x1": 1, "x2": 1, "y1": 2, "y2": 2}, "element_geometry"),
            ({"type": "line", "x1": 0.4, "x2": 2, "y1": 2, "y2": 2}, "element_bounds"),
            ({"type": "divider", "x": 1, "y": 1, "length": -1}, "element_geometry"),
            ({"type": "dot", "cx": 1, "cy": 1, "diameter": 1}, "element_bounds"),
            (rect("node"), "node_text"),
            (rect("table", headers=[], rows=[]), "table_headers"),
            (rect("table", headers=["量"], rows=[[1, 2]]), "table_rows"),
            (rect("card", title="模型", body="说明", bullets=["内容"]), "card_content"),
            (rect("step_flow", steps=[{"title": "记录"}]), "flow_steps"),
            (cycle(nodes=[{"label": "测量"}]), "cycle_nodes"),
            (cycle(edges=["传递"]), "cycle_edges"),
            (cycle(center_label="", center_sublabel="系统"), "cycle_center"),
            (rect("badge", text=""), "badge_text"),
        )
        for element, rule in cases:
            with self.subTest(element=element):
                self.rule(lint_spec(deck(element)), rule)


class BuildRegression(Workspace):
    def test_long_prose_and_four_cards_fit(self):
        chinese = (
            "把温度探头固定在水样中心，保持浸入深度不变，并避免探头接触杯壁。待读数稳定后记下初始水温与室温，"
            "随后按等时间间隔记录水温。各组使用相同的容器与水量，并把容器放在同一位置。开始记录前用搅拌使水温均匀，"
            "记录过程中保持相同的搅拌速率。每次重复测量前，检查探头是否回到原先的位置。\n"
            "从每次读数中减去同时测得的室温，得到样品与空气之间的温差。对正温差取对数，再用同一时间区间拟合各组曲线。"
            "若拟合残差随时间系统性变化，检查室温漂移和探头的响应延迟。根据重复测量估计拟合斜率的不确定度，"
            "并在报告中注明拟合的起止时刻及其对应的温差范围。比较斜率时同时给出各组的置信区间。"
        )
        english = (
            "Record the water temperature at equal time intervals while holding the vessel, water volume, and probe "
            "position fixed. Subtract the measured room temperature from each reading and fit the logarithm of the "
            "positive temperature difference over the same time interval in each trial. Report the slope and its "
            "uncertainty from repeated trials."
        )
        for language, prose in (("Chinese", chinese), ("English", english)):
            with self.subTest(language=language):
                self.build(deck(rect("text", w=11.9, h=2.5, text=prose)))

        cards = [rect("card", x=0.5 + i * 3, w=2.8, h=1.5, title=title, body=body)
                 for i, (title, body) in enumerate((("校准", "记录探头偏差"), ("采样", "以固定间隔读取温度"),
                                                     ("拟合", "估计冷却速率"), ("复测", "比较重复试验")))]
        self.build(deck(*cards))

    def test_all_themes_fonts_xml_and_preview(self):
        color_ns = NS["a"]
        self.assertEqual("white_blue", DEFAULT_THEME)
        self.assertEqual(set(PALETTES), set(THEMES))
        for theme, codes in PALETTES.items():
            with self.subTest(theme=theme):
                self.assertEqual(dict(zip(TOKENS, ("#" + code for code in codes.split()), strict=True)), THEMES[theme])
                for token, value in {**THEMES[theme], "primary": THEMES[theme]["accent"],
                                     "tint": THEMES[theme]["panel_tint"], "white": "#FFFFFF", "#00aBcD": "#00ABCD"}.items():
                    self.assertEqual(value[1:], str(rgb(THEMES[theme], token)))
                spec = fixture()
                spec["theme"] = theme
                path = self.build(spec)
                prs = Presentation(path)
                self.assertAlmostEqual(SLIDE_W, prs.slide_width.inches, places=4)
                self.assertEqual(SLIDE_H, prs.slide_height.inches)
                self.assertEqual({"cover", "outline", "section_divider", "canvas", "closing"},
                                 {slide["layout"] for slide in spec["slides"]})
                for slide in prs.slides:
                    tree = slide.shapes._spTree
                    self.assertEqual(MSO_FILL.SOLID, slide.background.fill.type)
                    self.assertEqual("FFFFFF", str(slide.background.fill.fore_color.rgb))
                    self.assertFalse(xp(tree, ".//p:grpSp | .//a:gradFill | .//a:outerShdw"))
                    for run in xp(tree, ".//a:r[a:t]/a:rPr | .//m:r/a:rPr"):
                        fonts = [etree.QName(child).localname for child in run
                                 if child.tag in {f"{{{color_ns}}}{tag}" for tag in ("latin", "ea", "cs")}]
                        self.assertEqual(["latin", "ea", "cs"], fonts)
                        self.assertEqual("PingFang SC", run.find(qn("a:ea")).get("typeface"))
                    for part in xp(tree, ".//p:cNvPr[contains(@name, 'citation') or contains(@name, 'legend_note')]/../.."):
                        sizes = xp(part, ".//a:rPr/@sz")
                        self.assertTrue(sizes and all(size == "1200" for size in sizes))
                        self.assertEqual({"Times New Roman"}, set(xp(part, ".//a:latin/@typeface")))
                self.assertEqual(0, len(prs.core_properties._element))
                native = xp(prs.slides[3].shapes._spTree, "./mc:AlternateContent/mc:Choice[@Requires='a14']/p:sp")
                self.assertEqual(1, len(native))
                self.assertEqual("comp_02__equation_card__equation", xp(native[0], "./p:nvSpPr/p:cNvPr/@name")[0])
                self.assertEqual([r"\Delta U = Q - W"], _extract_omml_note_equations(prs.slides[3]))
                preview = render_preview(path, self.work / theme)
                self.assertEqual(7, preview["count"])
                self.assertTrue(Path(preview["contact_sheet"]).is_file())
                for file in preview["slides"]:
                    with Image.open(file) as image:
                        self.assertEqual((1600, 900), image.size)
                        self.assertEqual((255, 255, 255), image.getpixel((1, 15)))
                self.check_editorial_shapes(prs, preview, theme)
                table = next(shape.table for shape in prs.slides[4].shapes if shape.has_table)
                self.assertEqual(["19050", "9525"], xp(table.cell(0, 0)._tc, "./a:tcPr/*[a:solidFill]/@w"))
                self.assertEqual(["9525", "6350"], xp(table.cell(1, 0)._tc, "./a:tcPr/*[a:solidFill]/@w"))
                self.assertEqual(["6350", "19050"], xp(table.cell(3, 0)._tc, "./a:tcPr/*[a:solidFill]/@w"))
                self.assertFalse(xp(table.cell(1, 1)._tc, "./a:tcPr/a:lnL/a:solidFill | ./a:tcPr/a:lnR/a:solidFill"))

    def check_editorial_shapes(self, prs, preview, theme):
        palette = THEMES[theme]
        cover, outline, divider, energy, cycle_slide, lab, closing = [
            {shape.name: shape for shape in slide.shapes} for slide in prs.slides
        ]
        for accent, width in ((cover["cover_rule"], 1.70), (divider["section_rule"], 1.60)):
            self.assertAlmostEqual(width, accent.width.inches, places=4)
            self.assertAlmostEqual(0.045, accent.height.inches, places=4)
        self.assertAlmostEqual(0.06 if theme == "white_blue" else 0.04,
                               cover["cover_top_edge"].height.inches, places=4)

        for shape in (outline["outline_number_0"], lab["comp_01__step_flow__step_01_number"],
                      lab["comp_03__nlist__item_01_number"]):
            self.assertEqual(MSO_SHAPE.OVAL, shape.auto_shape_type)
            self.assertEqual(shape.width, shape.height)
            self.assertEqual(palette["accent"][1:], str(shape.fill.fore_color.rgb))
            paragraph = shape.text_frame.paragraphs[0]
            self.assertEqual(PP_ALIGN.CENTER, paragraph.alignment)
            self.assertEqual(MSO_ANCHOR.MIDDLE, shape.text_frame.vertical_anchor)
            run, = paragraph.runs
            self.assertEqual((12, True, "FFFFFF"), (run.font.size.pt, run.font.bold, str(run.font.color.rgb)))
        for shape in (outline["layout_outline_0_frame"], energy["canvas_placeholder_04"],
                      energy["comp_02__equation_card__outer"], cycle_slide["comp_01__cycle_diagram__node_01"],
                      lab["comp_01__step_flow__step_01"], lab["comp_01__step_flow__step_02_record"],
                      lab["comp_04__card__outer"], lab["comp_05__card__outer"], closing["comp_01__closing__outer"]):
            self.assertEqual(MSO_SHAPE.RECTANGLE, shape.auto_shape_type)
            self.assertFalse(shape.shadow.inherit)
        for outer in (cover["comp_01__cover_highlight__outer"], energy["comp_01__card__outer"]):
            self.assertEqual(MSO_FILL.BACKGROUND, outer.fill.type)
            self.assertEqual(MSO_FILL.BACKGROUND, outer.line.fill.type)
        for shapes, prefix in ((lab, "comp_05__card__"), (closing, "comp_01__closing__"),
                               (energy, "comp_02__equation_card__")):
            outer, accent = shapes[prefix + "outer"], shapes[prefix + "accent"]
            self.assertEqual(MSO_FILL.BACKGROUND, outer.line.fill.type)
            self.assertEqual((outer.left, outer.top, outer.height), (accent.left, accent.top, accent.height))
            self.assertEqual(3, accent.width.pt)
        self.assertEqual(0.75, lab["comp_04__card__outer"].line.width.pt)

        def pixel(x, y):
            return round(x * 1600 / SLIDE_W), round(y * 1600 / SLIDE_W)

        def color(token):
            return tuple(bytes.fromhex(palette[token][1:]))

        with Image.open(preview["slides"][5]) as image:
            for location, token in (((0.67, 6.25), "teal"), ((1.0, 6.15), "teal_tint"),
                                    ((3.0, 3.955), "ink"), ((0.79, 4.14), "accent")):
                self.assertEqual(color(token), image.getpixel(pixel(*location)))
            digits = image.crop((*pixel(.73, 4.17), *pixel(.85, 4.32)))
            self.assertTrue(any(value == (255, 255, 255) for _, value in digits.getcolors(digits.width * digits.height)))
        with Image.open(preview["slides"][4]) as image:
            table_shape = cycle_slide["canvas_table_02"]
            x = table_shape.left.inches + .05
            y = table_shape.top.inches
            edges = [(y, "ink")]
            for row_index, row in enumerate(table_shape.table.rows):
                y += row.height.inches
                edges.append((y, ("rule", "card_border", "card_border", "ink")[row_index]))
            for y, token in edges:
                self.assertEqual(color(token), image.getpixel((pixel(x, y)[0], int(y * 1600 / prs.slide_width.inches))))

    def test_default_cover_without_highlights(self):
        spec = deck()
        spec["slides"] = [{"layout": "cover", "title": "实验条件", "subtitle": "热交换测量"}]
        slide = Presentation(self.build(spec)).slides[0]
        self.assertEqual(THEMES[DEFAULT_THEME]["section_tint"][1:], str(slide.background.fill.fore_color.rgb))
        names = {shape.name for shape in slide.shapes}
        self.assertIn("decorative_0_0", names)
        self.assertFalse(any("__cover_highlight__" in name for name in names))

    def test_remaining_core_primitives_headers_and_native_math_order(self):
        spec = deck(
            rect("text", x=0.6, y=1.2, w=4, h=0.62, size_pt=23, role="hero_title", text="Thermal impulse"),
            rect("text", x=0.6, y=2.02, w=4, h=0.80, bullets=[{"label": "A", "text": "Read the sensor"}]),
            rect("math", x=4.40, y=3.34, w=3.5, h=1.14, latex=r"E=mc^2", style="framed", caption="Energy scale"),
            rect("math", x=4.40, y=4.67, w=3.5, h=1.14, latex=r"p=mv", style="rule_left"),
            rect("math", x=9.22, y=3.34, w=2.9, h=0.78, latex=r"\frac{x}{2}", mode="png"),
            rect("callout_box", x=8.3, y=1.23, w=1.1, h=1.02, dashed=True, label="Sensor", label_pos="right"),
            rect("callout_oval", x=8.3, y=2.42, w=1.1, h=0.66, dashed=True),
            {"type": "line", "x1": 8.5, "x2": 10, "y1": 4.6, "y2": 4.6, "dashed": True, "head": "both"},
            {"type": "divider", "x": 8.45, "y": 5.3, "length": 1.2, "orientation": "v"},
            {"type": "dot", "cx": 9.44, "cy": 5.56, "hollow": True, "color": "#7D4825"},
            header_style="numbered", mode="topic_seminar",
        )
        spec["slides"][0]["subtitle"] = "Two formulas and a sensor layout"
        path = self.build(spec)
        slide = Presentation(path).slides[0]
        self.assertEqual([r"E=mc^2", r"p=mv"], _extract_omml_note_equations(slide))
        self.assertEqual(2, len(xp(slide.shapes._spTree, "./mc:AlternateContent")))
        self.assertTrue(any(shape.name == "header_number" for shape in slide.shapes))
        self.assertTrue(any(shape.name == "canvas_math_05" and shape.shape_type == MSO_SHAPE_TYPE.PICTURE
                            for shape in slide.shapes))
        self.assertEqual(1, render_preview(path, self.work / "remaining")["count"])

    def test_wrapped_card_and_equation_metadata(self):
        spec = deck(
            rect("card", w=3.17, h=3.1, title="测量不确定度与温度传感器的校准关系",
                 items=[{"label": "校准", "detail": "记录稳定读数和参考温度"}], badge="校准", tone="tint", accent="top"),
            rect("equation_card", x=4.10, w=3.30, h=3.1, title="线性近似", latex=r"y=ax+b",
                 symbols=["a 为响应的斜率", "b 为零输入时的输出", "y 为采样后的读数"],
                 condition="参考温度稳定，且测量值处在仪器校准的线性区间内。"),
            rect("badge", x=8.0, w=1.5, h=0.46, text="误差来源", tone="alert", size_pt=13),
        )
        path = self.build(spec)
        shapes = {s.name: s for s in Presentation(path).slides[0].shapes}
        title = shapes["comp_01__card__title"]
        self.assertGreater(title.height.inches, 0.40)
        self.assertGreater(shapes["comp_01__card__body"].top, title.top + title.height)
        self.assertGreater(shapes["comp_02__equation_card__condition"].top, shapes["comp_02__equation_card__symbols"].top)
        with self.assertRaisesRegex(ValueError, "needs.*available"):
            tiny = copy.deepcopy(spec)
            tiny["slides"][0]["elements"][0]["h"] = 1.00
            build_deck(tiny, self.work / "impossible.pptx")

    def test_cycle_sizes_directions_and_clearance(self):
        for count in range(3, 7):
            for direction in ("cw", "ccw"):
                with self.subTest(count=count, direction=direction):
                    spec = deck(cycle(count, direction=direction))
                    path = self.build(spec)
                    slide = Presentation(path).slides[0]
                    shapes = {s.name.split("__")[-1]: s for s in slide.shapes}
                    self.assertEqual(count, sum(name.startswith("edge_") for name in shapes))
                    self.assertEqual(count, sum(name.startswith("arrow_") for name in shapes))
                    first_arrow = points(shapes["arrow_01"])
                    self.assertEqual(direction == "cw", first_arrow[2] > first_arrow[0])
                    for i in range(1, count + 1):
                        coords = points(shapes[f"arrow_{i:02d}"])
                        for name, item in shapes.items():
                            if name.startswith(("node_", "edge_")) or name == "center":
                                area = tuple(getattr(item, key).inches for key in ("left", "top", "width", "height"))
                                self.assertFalse(_segment_hits(coords, area, 0.015), (i, name))

    def test_vertical_steps_and_tags(self):
        steps = [{"title": "传感器读数", "detail": "保存温度序列", "record": "记录温度", "tag": "测量"}] * 6
        el = rect("step_flow", w=10, h=5.70, orientation="v", steps=steps)
        spec = deck(el, mode="lab_experiment", header_style="clean")
        path = self.build(spec)
        slide = Presentation(path).slides[0]
        self.assertFalse(any(shape.name == "header_rule" for shape in slide.shapes))
        arrows = [points(shape) for shape in slide.shapes if "__arrow_" in shape.name]
        self.assertEqual(5, len(arrows))
        self.assertTrue(all(y2 > y1 and x1 == x2 for x1, y1, x2, y2 in arrows))

    def test_image_crop_exif_xmp_and_external_brand(self):
        source = self.work / "figure.png"
        img = Image.new("RGB", (140, 80), (231, 20, 47))
        ImageDraw.Draw(img).rectangle((70, 0, 139, 79), fill=(20, 52, 229))
        exif = Image.Exif()
        exif[274] = 6
        exif[315] = "sample metadata"
        info = PngImagePlugin.PngInfo()
        info.add_itxt("XML:com.adobe.xmp", "<xmp>sample metadata</xmp>")
        info.add_text("Comment", "sample metadata")
        img.save(source, pnginfo=info, exif=exif)
        cfg = self.work / "brand.json"
        cfg.write_text(json.dumps({"logo": "figure.png", "footer": "Instructional materials"}))
        spec = deck(rect("image", w=4.8, h=4.55, path=source.name, fit="fill", crop=[0, 0, 1, 1], **PROVENANCE),
                    asset_intake_confirmed=True)
        path = self.build(spec, brand=cfg)
        slide = Presentation(path).slides[0]
        self.assertTrue(any(s.name == "brand_logo" for s in slide.shapes))
        self.assertIn("Instructional materials", next(s.text for s in slide.shapes if s.name == "footer_note"))
        embedded = next(s for s in slide.shapes if s.name == "canvas_image_01")
        self.assertFalse(xp(embedded._element, "./p:nvPicPr/p:cNvPr/@descr"))
        with Image.open(io.BytesIO(embedded.image.blob)) as bitmap:
            self.assertEqual((80, 140), bitmap.size)
            self.assertFalse(bitmap.info)
            self.assertFalse(bitmap.getexif())
            self.assertEqual((231, 20, 47, 255), bitmap.getpixel((20, 15)))
        with zipfile.ZipFile(path) as archive:
            for name in archive.namelist():
                self.assertNotIn(b"sample metadata", archive.read(name))
        with Image.open(source) as original:
            self.assertTrue(original.getexif())


class VerifyRegression(Workspace):
    def test_nonwhite_slide_background_fails_verify(self):
        path = self.build(fixture())
        prs = Presentation(path)
        prs.slides[2].background.fill.fore_color.rgb = RGBColor.from_string("E8EEFC")
        prs.save(path)
        issues = json.loads(self.run_cli("verify", "--pptx", path, "--json", exit_code=1))
        self.assertEqual([(3, "slide_background", "ERROR")],
                         [(issue["slide"], issue["rule"], issue["severity"]) for issue in issues])

    def test_editorial_composite_containment_and_peer_overlap(self):
        spec = deck(
            rect("section_header", x=0.6, y=1.2, w=4, h=0.36, text="检查条件"),
            rect("numbered_list", x=0.6, y=1.7, w=4, h=1.7, items=[
                {"title": "校准传感器", "detail": "记录参考温度", "number": 4},
                {"title": "测量水温"},
            ]),
        )
        path = self.build(spec)
        prs = Presentation(path)
        shapes = {shape.name: shape for shape in prs.slides[0].shapes}
        shapes["comp_01__section_header__rule"].width += Inches(0.025)
        shapes["comp_02__nlist__item_01_title"].left = shapes["comp_02__nlist__outer"].left
        prs.save(path)
        issues = verify_pptx(path, spec)
        self.assertTrue(any(i.rule == "composite_containment" and "__section_header" in i.message for i in issues))
        self.assertTrue(any(i.rule == "composite_overlap" and "__nlist" in i.message for i in issues))

    def test_empty_core_and_zero_byte_or_tagged_media(self):
        path = self.build(deck())

        def edit_core(data):
            root = etree.fromstring(data)
            etree.SubElement(root, "{http://purl.org/dc/elements/1.1/}creator")
            return etree.tostring(root)

        exif = Image.Exif()
        exif[274] = 1
        pic = Image.new("RGB", (80, 80))
        photo = io.BytesIO()
        pic.save(photo, "JPEG", exif=exif)
        tagged = io.BytesIO()
        metadata = PngImagePlugin.PngInfo()
        metadata.add_text("Comment", "source metadata")
        pic.save(tagged, "PNG", pnginfo=metadata)
        changed = self.rewrite_package(path, {"docProps/core.xml": edit_core}, additions={
            "ppt/media/empty.png": b"", "ppt/media/tagged.jpg": photo.getvalue(),
            "ppt/media/comment.png": tagged.getvalue(), "ppt/media/invalid.png": b"not an image",
        })
        issues = verify_pptx(changed)
        for rule in ("core_properties", "empty_media", "media_metadata", "invalid_media"):
            self.rule(issues, rule)
        self.assertEqual(2, sum(i.rule == "media_metadata" for i in issues))

    def test_package_errors_slide_dimensions_and_bounds(self):
        self.rule(verify_pptx(self.work / "missing.pptx"), "invalid_package")
        path = self.build(deck(rect("node", text="对象")))
        prs = Presentation(path)
        prs.slide_width = Inches(12)
        prs.slides[0].shapes[2].left = Inches(11)
        prs.save(path)
        issues = verify_pptx(path, {"slides": []})
        for rule in ("slide_size", "slide_count", "out_of_bounds", "safe_area"):
            self.rule(issues, rule)

    def test_inter_element_overlay_and_overlap(self):
        spec = deck(rect("card", w=4.2, h=2, title="模型"), rect("card", x=5.2, w=4.1, h=2, title="结果"),
                    rect("callout_box", x=0.7, y=1.2, w=3.7, h=1.6),
                    {"type": "arrow", "x1": 1.0, "x2": 6, "y1": 2.55, "y2": 2.55})
        path = self.build(spec)
        prs = Presentation(path)
        items = {s.name: s for s in prs.slides[0].shapes}
        for part in ("outer", "title"):
            shape = items[f"comp_02__card__{part}"]
            shape.left -= Inches(1.6)
        prs.save(path)
        self.rule(verify_pptx(path), "overlap")

    def test_composite_peer_containment_duplicates_and_missing_outer(self):
        path = self.build(fixture())
        prs = Presentation(path)
        slide = prs.slides[3]
        shapes = {s.name: s for s in slide.shapes}
        card = "comp_01__card__"
        shapes[card + "body"].top = shapes[card + "title"].top
        shapes[card + "accent"].left = Inches(0.39)
        shapes[card + "accent"].name = card + "body"
        shapes["comp_03__badge__outer"].name = "comp_03__badge__body"
        cycle_shapes = {s.name: s for s in prs.slides[4].shapes}
        c = "comp_01__cycle_diagram__"
        cycle_shapes[c + "edge_01"].left = cycle_shapes[c + "node_01"].left
        cycle_shapes[c + "edge_01"].top = cycle_shapes[c + "node_01"].top
        prs.save(path)
        issues = verify_pptx(path)
        for rule in ("composite_containment", "composite_overlap", "composite_name", "composite_outer"):
            self.rule(issues, rule)
        self.assertTrue(any(i.slide == 5 and i.rule == "composite_overlap" for i in issues))

    def test_edited_text_rejects_stale_copy_and_missing_glyphs(self):
        path = self.build(deck(rect("node", text="样品")))
        prs = Presentation(path)
        node = next(s for s in prs.slides[0].shapes if s.name == "canvas_node_01")
        node.text = "TODO ⟨"
        prs.save(path)
        issues = verify_pptx(path)
        self.rule(issues, "stale_text")
        self.rule(issues, "unsafe_glyph")

    def test_step_child_escapes_own_frame(self):
        path = self.build(fixture())
        prs = Presentation(path)
        items = {shape.name: shape for shape in prs.slides[5].shapes}
        items["comp_01__step_flow__step_01_title"].left = items["comp_01__step_flow__step_02"].left + Inches(0.10)
        prs.save(path)
        issues = verify_pptx(path)
        self.assertTrue(any(issue.rule == "composite_containment" and "step frame" in issue.message for issue in issues))

    def test_text_and_table_cell_overflow_and_hidden_figure_metadata(self):
        spec = fixture()
        path = self.build(spec)
        prs = Presentation(path)
        items = {s.name: s for s in prs.slides[3].shapes}
        items["comp_01__card__body"].height = Inches(0.044)
        items["canvas_placeholder_04_citation"].text = "Different source"
        table = next(s.table for s in prs.slides[4].shapes if s.has_table)
        table.cell(2, 0).text = "温" * 200
        prs.save(path)
        issues = verify_pptx(path, spec)
        self.rule(issues, "hidden_figure_meta")
        overflow_errors = [i.message for i in issues if (i.rule, i.severity) == ("text_overflow", "ERROR")]
        self.assertTrue(any("card__body" in message for message in overflow_errors))
        self.assertTrue(any("[2,0]" in message for message in overflow_errors))

    def test_malformed_native_forms(self):
        path = self.build(deck(equation()))
        slide_part = "ppt/slides/slide1.xml"
        for fault, rule in (("choice", "mc_choice_missing"), ("fallback", "mc_fallback_missing"),
                            ("order", "mc_structure"), ("empty", "mc_empty_omml"),
                            ("fallback_name", "mc_fallback_geometry"), ("unwrap", "unwrapped_omml"),
                            ("length", "omml_geometry")):
            with self.subTest(fault=fault):
                def edit_slide(data):
                    tree = etree.fromstring(data)
                    wrapper = xp(tree, ".//mc:AlternateContent")[0]
                    choice, fallback = list(wrapper)
                    if fault == "choice":
                        choice.set("Requires", "m")
                    elif fault == "fallback":
                        wrapper.remove(fallback)
                    elif fault == "order":
                        wrapper.insert(0, fallback)
                    elif fault == "empty":
                        for node in xp(choice, ".//m:t"):
                            node.text = ""
                    elif fault == "fallback_name":
                        xp(fallback, ".//p:cNvPr")[0].set("name", "other")
                    elif fault == "unwrap":
                        wrapper.getparent().replace(wrapper, choice[0])
                    elif fault == "length":
                        xp(choice, "./p:sp/p:spPr/a:xfrm/a:ext")[0].set("cx", "0")
                    return etree.tostring(tree)
                self.rule(verify_pptx(self.rewrite_package(path, {slide_part: edit_slide})), rule)

    def test_notes_count_and_shape_order(self):
        path = self.build(deck(equation(latex="x^2"), rect("math", x=5.4, latex="y^2")))
        prs = Presentation(path)
        slide = prs.slides[0]
        slide.notes_slide.notes_text_frame.text = "[Equation LaTeX (OMML)] x_2\n[Equation LaTeX (OMML)] y^2"
        prs.save(path)
        self.rule(verify_pptx(path), "omml_notes_order")
        slide.notes_slide.notes_text_frame.text = "General narration"
        prs.save(path)
        self.rule(verify_pptx(path), "omml_notes")

    def test_nested_group_and_warning_threshold(self):
        spec = deck(rect("node", x=0.7, w=2.0, text="模型"), rect("node", x=2.6, w=2, text="系统"))
        path = self.build(spec, verify=False)
        self.rule(verify_pptx(path), "overlap", "WARNING")
        prs = Presentation(path)
        slide = prs.slides[0]
        group = slide.shapes.add_group_shape()
        group.shapes.add_textbox(Inches(4), Inches(4), Inches(1), Inches(1))
        prs.save(path)
        self.rule(verify_pptx(path), "nested_group")


class DeliveryRegression(Workspace):
    def test_cli_runs_with_only_the_standalone_skill(self):
        isolated = self.work / "isolated"
        shutil.copytree(ROOT, isolated)
        script = isolated / "scripts" / SCRIPT.name
        spec = isolated / "fixtures" / SMOKE.name
        path = self.work / "anonymous.pptx"
        self.assertEqual([], json.loads(self.run_cli("check", "--spec", spec, "--json", script=script)))
        self.assertIn("0 ERROR(s), 0 WARNING(s)", self.run_cli("build", "--spec", spec, "--output", path, script=script))
        self.assertEqual([], json.loads(self.run_cli("verify", "--pptx", path, "--spec", spec, "--json", script=script)))
        self.assertEqual(7, json.loads(self.run_cli("preview", "--pptx", path, "--out-dir", self.work / "preview",
                                                   script=script))["count"])
        self.assertFalse(list(isolated.rglob("__pycache__")))
        self.assertFalse(list(isolated.rglob("*.pyc")))

    def test_pdf_extract_and_rasterize(self):
        if not (sys.platform == "darwin" and shutil.which("swift") or shutil.which("pdftoppm")):
            self.skipTest("PDFKit or Poppler is needed to test the optional PDF commands.")
        pdf = self.work / "synthetic.pdf"
        source = Image.new("RGB", (600, 400), "white")
        ImageDraw.Draw(source).rectangle((50, 50, 550, 350), fill="navy")
        source.save(pdf, save_all=True, append_images=[Image.new("RGB", (600, 400), "gray")])
        figure = extract_pdf_figure(pdf, 1, self.work / "figure.png", width_px=600, crop=(0.2, 0.2, 0.8, 0.8))
        with Image.open(figure) as image:
            self.assertEqual((360, 240), image.size)
            self.assertLess(image.getpixel((180, 120))[0], 10)
        output = rasterize_pdf_to_contact_sheet(pdf, self.work / "pdf")
        self.assertEqual(2, output["count"])
        self.assertTrue(Path(output["contact_sheet"]).is_file())
        with self.assertRaises(ValueError):
            extract_pdf_figure(pdf, 0, figure)
        with self.assertRaises(ValueError):
            extract_pdf_figure(pdf, 1, figure, crop=(0.8, 0.8, 0.2, 0.2))

    def test_privacy_and_clean_tree(self):
        self.assertFalse(list(ROOT.rglob("__pycache__")))
        self.assertFalse(list(ROOT.rglob("*.pyc")))
        for file in ROOT.rglob("*"):
            if not file.is_file():
                continue
            self.assertIn(file.suffix, ("", ".md", ".txt", ".py", ".json", ".yaml"))
            content = file.read_text(encoding="utf-8")
            self.assertNotIn("/" + "Users" + "/", content, str(file))
            self.assertNotIn("physics-" + "academic-pptx", content, str(file))
        for script in (SCRIPT, ROOT / "scripts" / "regression_course.py"):
            module = ast.parse(script.read_text(encoding="utf-8")).body
            assign = next(i for i, node in enumerate(module) if isinstance(node, ast.Assign)
                          and ast.unparse(node.targets[0]) == "sys.dont_write_bytecode")
            self.assertTrue(module[assign].value.value is True)
            first_local = next(i for i, node in enumerate(module)
                               if isinstance(node, ast.ImportFrom) and (script.parent / f"{node.module}.py").is_file())
            self.assertLess(assign, first_local)
        with (ROOT / "SKILL.md").open(encoding="utf-8") as skill:
            delimiter, name, description, end = [next(skill).strip() for _ in range(4)]
        self.assertEqual(("---", "name: physics-course-pptx", "---"), (delimiter, name, end))
        self.assertTrue(description.startswith("description: ") and len(description) < 250)


if __name__ == "__main__":
    unittest.main(verbosity=2)
