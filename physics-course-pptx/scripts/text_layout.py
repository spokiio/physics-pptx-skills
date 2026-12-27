"""Font lookup and word-aware text layout shared by the builder and Pillow QA."""

from __future__ import annotations

import re
from dataclasses import dataclass, replace
from functools import lru_cache
from pathlib import Path

from PIL import ImageFont
from pptx.text.text import _Run

EMU_PER_IN = 914400
EMU_PER_PT = 12700
CJK = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff01-\uff60]")
TOKENS = re.compile(r"[\u2e80-\u9fff\uf900-\ufaff\uff01-\uff60]|[^\s\u2e80-\u9fff\uf900-\ufaff\uff01-\uff60]+|[^\S\n]+|\n")


@lru_cache(maxsize=256)
def _load_pil_font(px, *, bold=False, italic=False, serif=False, cjk=False):
    px = max(1, round(px))
    suffix = " Bold Italic" if bold and italic else " Bold" if bold else " Italic" if italic else ""
    mac = Path("/System/Library/Fonts")
    extra = mac / "Supplemental"
    family = "Times New Roman" if serif else "Arial"
    latin = extra / f"{family}{suffix}.ttf"
    if serif:
        fallback = "DejaVuSerif" + ("-BoldItalic" if bold and italic else "-Bold" if bold else "-Italic" if italic else "")
    else:
        fallback = "DejaVuSans" + ("-BoldOblique" if bold and italic else "-Bold" if bold else "-Oblique" if italic else "")
    cjk_fonts = [
        (mac / ("STHeiti Medium.ttc" if bold else "STHeiti Light.ttc"), 0),
        (mac / "PingFang.ttc", 0),
        (Path("/usr/share/fonts/opentype/noto") / f"NotoSansCJK-{'Bold' if bold else 'Regular'}.ttc", 2),
        (extra / "Arial Unicode.ttf", 0),
    ]
    candidates = [(latin, 0), (fallback + ".ttf", 0)]
    if cjk:
        candidates = cjk_fonts + candidates
    for path, index in candidates:
        try:
            return ImageFont.truetype(str(path), px, index=index)
        except OSError:
            continue
    try:
        return ImageFont.load_default(size=px)
    except TypeError:
        return ImageFont.load_default()


@dataclass(frozen=True)
class Span:
    text: str
    size: float = 16
    color: tuple = (26, 26, 26)
    bold: bool = False
    italic: bool = False
    serif: bool = False

    def font(self, scale):
        return _load_pil_font(
            self.size * scale / 72, bold=self.bold, italic=self.italic,
            serif=self.serif, cjk=bool(CJK.search(self.text)),
        )

    def width(self, scale):
        return self.font(scale).getlength(self.text)


def _trim(pieces):
    while pieces and not pieces[-1].text.rstrip():
        pieces.pop()
    if pieces:
        pieces[-1] = replace(pieces[-1], text=pieces[-1].text.rstrip())
    return pieces


def _wrap_text(spans, max_width, scale):
    """Wrap across formatting boundaries, breaking a long word only if it cannot fit."""
    full_text = "".join(span.text for span in spans)
    ranges = []
    end = 0
    for span in spans:
        ranges.append((end, end + len(span.text), span))
        end += len(span.text)

    current = []
    width = 0
    first = 0
    for token in TOKENS.finditer(full_text):
        start, stop = token.span()
        if token[0] == "\n":
            yield _trim(current)
            current, width = [], 0
            continue
        if token[0].isspace() and not current:
            continue
        while ranges[first][1] <= start:
            first += 1
        pieces = []
        for a, b, span in ranges[first:]:
            if a >= stop:
                break
            pieces.append(replace(span, text=full_text[max(a, start):min(b, stop)]))
        token_width = sum(piece.width(scale) for piece in pieces)
        if current and width + token_width > max_width:
            yield _trim(current)
            current, width = [], 0
            if token[0].isspace():
                continue
        if token_width <= max_width or token[0].isspace():
            current.extend(pieces)
            width += token_width
            continue
        for piece in pieces:
            for char in piece.text:
                glyph = replace(piece, text=char)
                advance = glyph.width(scale)
                if current and width + advance > max_width:
                    yield current
                    current, width = [], 0
                current.append(glyph)
                width += advance
    yield _trim(current)


def _line_height(line, scale, spacing, default_size):
    size = max((piece.size for piece in line), default=default_size)
    base = size * scale / 72
    return base * spacing if spacing is not None else base * 1.22


def text_width(text, size_pt, *, bold=False, serif=False):
    scale = 288
    return max((sum(piece.width(scale) for piece in pieces)
                for pieces in _wrap_text([Span(text, size_pt, bold=bold, serif=serif)], float("inf"), scale)),
               default=0) / scale


def text_height(text, width_in, size_pt, spacing=1.18, *, serif=False, bold=False, italic=False):
    scale = 288
    spans = [Span(text, size_pt, serif=serif, bold=bold, italic=italic)]
    return sum(
        _line_height(line, scale, spacing, size_pt)
        for line in _wrap_text(spans, width_in * scale, scale)
    ) / scale


def rgb_tuple(color, default=(26, 26, 26)):
    try:
        return tuple(color.rgb)
    except (AttributeError, TypeError, ValueError):
        return default


def layout_textframe(tf, width_px, scale, *, margin_left=None, margin_right=None):
    """Return laid-out paragraphs and per-line run fragments for measurement and drawing."""
    left = tf.margin_left if margin_left is None else margin_left
    right = tf.margin_right if margin_right is None else margin_right
    usable_width = max(0, width_px - ((left or 0) + (right or 0)) * scale / EMU_PER_IN)
    paragraphs = []
    for p in tf.paragraphs:
        spans = []
        for child in p._p:
            if child.tag.endswith("}br"):
                spans.append(Span("\n"))
            elif child.tag.endswith("}r"):
                run = _Run(child, p)
                font = run.font
                spans.append(Span(
                    run.text, font.size.pt if font.size else 16, rgb_tuple(font.color),
                    bool(font.bold), bool(font.italic), "Times" in (font.name or ""),
                ))
        if not spans and not any(par.text for par in tf.paragraphs):
            continue
        spacing = p.line_spacing
        default_size = spans[0].size if spans else 16
        lines = []
        for pieces in _wrap_text(spans, usable_width if tf.word_wrap is not False else float("inf"), scale):
            height = spacing.pt * scale / 72 if hasattr(spacing, "pt") else _line_height(pieces, scale, spacing, default_size)
            width = sum(piece.width(scale) for piece in pieces)
            lines.append((pieces, width, height))
        before = p.space_before or 0
        after = p.space_after or 0
        paragraphs.append((p.alignment, before * scale / EMU_PER_IN, lines, after * scale / EMU_PER_IN))
    return usable_width, paragraphs


def paragraph_height(paragraphs):
    return sum(before + sum(line[2] for line in lines) + after for _, before, lines, after in paragraphs)
