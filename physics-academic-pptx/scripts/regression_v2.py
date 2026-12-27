#!/usr/bin/env python3
"""Exercise v2 regressions with synthetic assets in a temporary directory."""

from __future__ import annotations

import copy
import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

sys.dont_write_bytecode = True

from lxml import etree
from PIL import Image
from pptx import Presentation

from build_pptx import build_deck
from lint_deck import lint_spec
from verify_and_preview import NS, render_preview, verify_pptx


def rect(kind, x, y, w, h, **options):
    return dict(type=kind, x=x, y=y, w=w, h=h, **options)


def deck(*elements):
    return {
        "schema_version": "2.0",
        "mode": "research_progress",
        "asset_intake_confirmed": True,
        "allow_image_gen": False,
        "slides": [{"layout": "canvas", "title": "Synthetic test", "elements": list(elements)}],
    }


def xpath(element, query):
    return etree._Element.xpath(element, query, namespaces=NS)


class CanvasRegression(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory(prefix="physics-pptx-regression-")
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.pptx = self.root / "deck.pptx"
        picture = Image.new("RGB", (64, 32), (192, 0, 0))
        picture.paste((30, 69, 136), (32, 0, 64, 32))
        picture.save(self.root / "panels.png")

    def build(self, spec):
        self.assertEqual(lint_spec(spec, base_dir=self.root), [])
        build_deck(spec, self.pptx, base_dir=self.root)
        return Presentation(str(self.pptx)).slides[0]

    def image(self, **options):
        return rect("image", 1, 1, 4, 2, path="panels.png", source_type="self_schematic",
                    citation="Synthetic panels", legend_note="Blue identifies the cropped half.", **options)

    def test_arrow_directions(self):
        endpoints = [(3, 3, 1, 2), (6, 2, 4, 3), (7, 3, 9, 2), (10, 2, 12, 3)]
        spec = deck(*(dict(type="arrow", x1=x, y1=y, x2=u, y2=v, width_pt=3, color="accent_red")
                      for x, y, u, v in endpoints))
        slide = self.build(spec)
        shapes = [s for s in slide.shapes if s.name.startswith("canvas_arrow")]
        for shape, (x1, y1, x2, y2) in zip(shapes, endpoints, strict=True):
            xf = xpath(shape._element, "./p:spPr/a:xfrm")[0]
            self.assertEqual(xf.get("flipH") in ("1", "true"), x2 < x1)
            self.assertEqual(xf.get("flipV") in ("1", "true"), y2 < y1)
            self.assertTrue(xpath(shape._element, "./p:spPr/a:ln/a:tailEnd[@type='triangle']"))
            self.assertFalse(xpath(shape._element, "./p:spPr/a:ln/a:headEnd"))
            for value, expected in zip(
                (shape.begin_x.inches, shape.begin_y.inches, shape.end_x.inches, shape.end_y.inches),
                (x1, y1, x2, y2),
            ):
                self.assertAlmostEqual(value, expected, places=4)
        preview = render_preview(self.pptx, self.root / "preview", slide_width_px=1333)
        with Image.open(preview["slides"][0]) as bmp:
            for x1, y1, x2, y2 in endpoints:
                scale = bmp.width / 13.333
                red = (192, 0, 0)
                tx, ty = int(scale * x2), int(scale * y2)
                self.assertTrue(any(bmp.getpixel((tx + dx, ty + dy)) == red
                                    for dx in (-1, 0, 1) for dy in (-1, 0, 1)))
                # An off-axis sample lies inside the triangle at the end only.
                sign_x = 1 if x2 > x1 else -1
                sign_y = 1 if y2 > y1 else -1
                self.assertEqual(bmp.getpixel((tx - 16 * sign_x, ty - 3 * sign_y)), red)
                sx, sy = int(scale * x1), int(scale * y1)
                self.assertEqual(bmp.getpixel((sx + 16 * sign_x, sy + 3 * sign_y)), (255, 255, 255))

    def test_three_line_table(self):
        spec = deck(rect("table", 1, 1.2, 9, 3, headers=["Regime", "Exponent"],
                         rows=[["Diffusive", 1], ["Ballistic", 2]], col_widths=[1, 2]))
        slide = self.build(spec)
        shape = next(s for s in slide.shapes if s.has_table)
        self.assertAlmostEqual(shape.table.columns[0].width.inches, 3)
        for i, row in enumerate(shape.table.rows):
            for cell in row.cells:
                element = cell._tc
                self.assertEqual(xpath(element, "./a:tcPr/a:solidFill/a:srgbClr/@val"), ["FFFFFF"])
                self.assertTrue(xpath(element, "./a:tcPr/a:lnL/a:noFill"))
                self.assertTrue(xpath(element, "./a:tcPr/a:lnR/a:noFill"))
                if i == 0:
                    self.assertEqual(xpath(element, "./a:tcPr/a:lnT/@w"), ["19050"])
                    self.assertEqual(xpath(element, "./a:tcPr/a:lnT/a:solidFill/a:srgbClr/@val"), ["1A1A1A"])
                    self.assertEqual(xpath(element, "./a:tcPr/a:lnB/@w"), ["9525"])
                    self.assertEqual(xpath(element, "./a:tcPr/a:lnB/a:solidFill/a:srgbClr/@val"), ["414455"])
                else:
                    self.assertTrue(xpath(element, "./a:tcPr/a:lnT/a:noFill"))
                if i == 1:
                    self.assertTrue(xpath(element, "./a:tcPr/a:lnB/a:noFill"))
                if i == 2:
                    self.assertEqual(xpath(element, "./a:tcPr/a:lnB/@w"), ["19050"])
                    self.assertEqual(xpath(element, "./a:tcPr/a:lnB/a:solidFill/a:srgbClr/@val"), ["1A1A1A"])
        self.assertEqual(verify_pptx(self.pptx, spec), [])

    def test_image_crop_and_metadata(self):
        spec = deck(self.image(crop=[0.5, 0, 1, 1]))
        slide = self.build(spec)
        cropped = next(s for s in slide.shapes if s.name.startswith("canvas_image") and not s.has_text_frame)
        legend = next(s for s in slide.shapes if s.name.endswith("_legend_note"))
        self.assertAlmostEqual(cropped.width.inches, cropped.height.inches)
        self.assertAlmostEqual(legend.top.inches - cropped.top.inches - cropped.height.inches, 0.03, places=4)
        with Image.open(io.BytesIO(cropped.image.blob)) as bitmap:
            self.assertEqual(bitmap.size, (32, 32))
            self.assertEqual(bitmap.convert("RGB").getextrema(), ((30, 30), (69, 69), (136, 136)))
        result = render_preview(self.pptx, self.root / "preview", slide_width_px=1333)
        with Image.open(result["slides"][0]) as bmp:
            self.assertEqual(bmp.getpixel((300, 200)), (30, 69, 136))
            self.assertEqual(bmp.getpixel((150, 200)), (255, 255, 255))
        hidden = deck(self.image(show_meta=False))
        self.assertIn("hidden_figure_meta", {i.rule for i in lint_spec(hidden, base_dir=self.root)})
        hidden["slides"][0]["elements"].extend([
            rect("text", 1, 3.3, 4, 0.5, text="Blue identifies the cropped half."),
            rect("text", 1, 3.9, 4, 0.4, text="Synthetic panels", role="citation"),
        ])
        self.build(hidden)
        self.assertEqual(verify_pptx(self.pptx, hidden), [])

    def test_plain_math_and_omml_preview_queue(self):
        spec = deck(
            rect("math", 1, 1, 3, 1, latex="x^2", mode="png"),
            rect("math", 5, 1, 4, 1, latex=r"\alpha=\frac{1}{2}", color="navy", size_pt=23),
            rect("text", 5, 1, 3, 0.3, text="overlay", role="annotation"),
        )
        slide = self.build(spec)
        tree = slide.shapes._spTree
        self.assertEqual(len(slide.shapes), 5)  # Header, rule, number, PNG, annotation.
        wrapper = xpath(tree, "./mc:AlternateContent")[0]
        self.assertTrue(xpath(wrapper, "./mc:Choice[@Requires='a14']/p:sp//a14:m//m:oMath/*"))
        self.assertTrue(xpath(wrapper, "./mc:Fallback/p:sp//a:t"))
        self.assertFalse(xpath(wrapper, "./mc:Choice/p:sp/p:spPr/a:solidFill"))
        self.assertEqual(wrapper.getnext().tag, f"{{{NS['p']}}}sp")
        self.assertIn("[Equation LaTeX (PNG)] x^2", slide.notes_slide.notes_text_frame.text)
        self.assertIn(r"[Equation LaTeX (OMML)] \alpha=\frac{1}{2}", slide.notes_slide.notes_text_frame.text)
        self.assertEqual(verify_pptx(self.pptx, spec), [])
        import verify_and_preview
        with patch.object(verify_and_preview, "render_latex_png", wraps=verify_and_preview.render_latex_png) as render:
            render_preview(self.pptx, self.root / "preview")
        self.assertEqual([call.args[0] for call in render.call_args_list], [r"\alpha=\frac{1}{2}"])
        self.assertEqual(render.call_args.kwargs["font_size"], 23)
        self.assertEqual(render.call_args.kwargs["color_hex"], "1E4588")

    def test_strict_schema_and_image_gate(self):
        image = self.image()
        image["source_type"] = "ai_generated"
        spec = deck(image)
        spec["allow_image_gen"] = "false"
        spec["asset_intake_confirmed"] = "true"
        self.assertEqual({i.rule for i in lint_spec(spec, base_dir=self.root)},
                         {"allow_image_gen_type", "asset_intake_type", "ai_image_lock"})
        self.assertEqual(lint_spec([])[0].rule, "root_type")
        spec["schema_version"] = "1.0"
        self.assertIn("schema_version", {i.rule for i in lint_spec(spec, base_dir=self.root)})

    def test_invalid_elements_and_outline(self):
        cropped = self.image(crop=[0.9, 0, 0.3, 1])
        equation = rect("math", 6, 1, 3, 1, latex=r"\frac{1}{2")
        dot = dict(type="dot", cx=True, cy=2)
        spec = deck(cropped, equation, dot, rect("node", 12.5, 1, 1, 1, text="Outside"))
        spec["slides"].append({"layout": "outline", "title": "Outline", "items": ["Context"]})
        self.assertEqual({i.rule for i in lint_spec(spec, base_dir=self.root)},
                         {"image_crop", "math_syntax", "element_geometry", "element_bounds", "outline_title"})

    def test_underfilled_slide_uses_union_area(self):
        box = rect("text", 1, 1, 5, 2, bullets=["First", "Second"])
        sparse = deck(box, copy.deepcopy(box))
        self.assertEqual([(i.rule, i.severity) for i in lint_spec(sparse)], [("underfilled_slide", "WARNING")])
        self.assertEqual(lint_spec(deck(box, rect("node", 7, 2, 2, 1, text="Mechanism"))), [])

    def test_prose_gates_include_rich_runs_and_exclude_citations(self):
        text = rect("text", 1, 1, 7, 3, runs=[
            {"text": "本质"}, {"text": "上不是同一过程，而是另一种过程。"},
        ])
        spec = deck(text)
        self.assertEqual({i.rule for i in lint_spec(spec)}, {"ai_slop_banned", "rhetorical_template"})
        for count, expected in ((145, []), (146, ["WARNING"]), (220, ["WARNING"]), (221, ["ERROR"])):
            body = rect("text", 1, 1, 7, 3, text="势" * count)
            citation = rect("text", 1, 4.5, 7, 1, text="刊" * 250, role="citation")
            self.assertEqual([i.severity for i in lint_spec(deck(body, citation)) if i.rule == "text_density"], expected)

    def test_overflow_and_unintended_overlap(self):
        spec = deck(
            rect("node", 1, 1, 2, 0.7, text="Overlap"),
            rect("text", 1, 1, 2, 0.7, runs=[
                {"text": "Small prefix. ", "size_pt": 10},
                {"text": "Long bold text that must wrap across many lines.", "size_pt": 26, "bold": True},
            ]),
            rect("table", 5, 1, 2, 1.2, headers=["Heading"],
                 rows=[["A much longer entry that will wrap repeatedly in this narrow column"]], size_pt=20),
        )
        self.build(spec)
        issues = verify_pptx(self.pptx, spec)
        self.assertTrue(any(i.rule == "text_overflow" and "canvas_text" in i.message and i.severity == "ERROR" for i in issues))
        self.assertTrue(any(i.rule == "text_overflow" and "canvas_table" in i.message and i.severity == "ERROR" for i in issues))
        self.assertTrue(any(i.rule == "overlap" and i.severity == "ERROR" for i in issues))


if __name__ == "__main__":
    unittest.main(verbosity=2)
