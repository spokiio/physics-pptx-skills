"""Dual-track physics equation renderer:
1. Native editable PowerPoint OMML wrapped strictly in Microsoft's documented
   <mc:AlternateContent><mc:Choice Requires="a14">...</mc:Choice><mc:Fallback>...</mc:Fallback></mc:AlternateContent>
   structure so PowerPoint never prompts for repair and older readers fall back cleanly.
2. Crisp 300 DPI transparent PNG renderer via matplotlib mathtext (for expressions supported
   by matplotlib mathtext; explicitly rejects unsupported multi-line matrix/aligned environments).
"""

from __future__ import annotations

import copy
import io
from functools import lru_cache
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from lxml import etree

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


class UnsupportedMathSyntaxError(ValueError):
    """Raised when LaTeX math contains commands/environments not safely supported."""


SYMBOLS: Dict[str, str] = {
    # Lowercase Greek
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ",
    "epsilon": "ϵ", "varepsilon": "ε", "zeta": "ζ", "eta": "η",
    "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ",
    "lambda": "λ", "mu": "μ", "nu": "ν", "xi": "ξ",
    "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ",
    "sigma": "σ", "varsigma": "ς", "tau": "τ", "upsilon": "υ",
    "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    # Uppercase Greek
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ",
    "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ", "Upsilon": "Υ",
    "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
    # Operators & relations
    "partial": "∂", "nabla": "∇", "infty": "∞", "hbar": "ℏ", "ell": "ℓ",
    "times": "×", "cdot": "·", "pm": "±", "mp": "∓", "div": "÷",
    "propto": "∝", "approx": "≈", "sim": "∼", "simeq": "≃", "equiv": "≡",
    "neq": "≠", "ne": "≠", "le": "≤", "leq": "≤", "ge": "≥", "geq": "≥",
    "ll": "≪", "gg": "≫", "in": "∈", "notin": "∉", "subset": "⊂",
    "subseteq": "⊆", "forall": "∀", "exists": "∃", "perp": "⊥", "parallel": "∥",
    "to": "→", "rightarrow": "→", "leftarrow": "←", "leftrightarrow": "↔",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔",
    "langle": "⟨", "rangle": "⟩", "dots": "…", "cdots": "⋯", "ldots": "…",
    "degree": "°", "circ": "∘", "dagger": "†", "star": "⋆",
    "quad": "  ", "qquad": "    ", ",": "\u2009", ";": "\u2005", ":": "\u2005", "!": "",
}

BLACKBOARD_MAP = {
    "R": "ℝ", "C": "ℂ", "Z": "ℤ", "N": "ℕ", "Q": "ℚ", "E": "𝔼", "P": "ℙ",
}

CAL_MAP = {
    "O": "𝒪", "H": "ℋ", "L": "ℒ", "F": "ℱ", "D": "𝒟", "U": "𝒰", "N": "𝒩", "E": "ℰ",
}

NARY_OPS = {
    "int": "∫", "iint": "∬", "iiint": "∭", "oint": "∮", "sum": "∑", "prod": "∏",
}

ACCENTS = {
    "vec": "\u20D7", "hat": "\u0302", "bar": "\u0304",
    "overline": "\u0304", "dot": "\u0307", "ddot": "\u0308", "tilde": "\u0303",
}

ROMAN_FUNCS = {
    "sin", "cos", "tan", "cot", "sec", "csc",
    "sinh", "cosh", "tanh", "arcsin", "arccos", "arctan",
    "exp", "ln", "log", "lim", "sup", "inf", "max", "min",
    "det", "tr", "Tr", "Re", "Im", "arg", "deg", "const",
}

ROMAN_TEXT_CMDS = {"mathrm", "text", "operatorname", "rm"}
BOLD_CMDS = {"mathbf", "boldsymbol", "bm"}
UNSUPPORTED_ENV_MARKERS = (r"\begin{", r"\end{", r"\matrix", r"\pmatrix", r"\bmatrix", r"\cases", r"\\")


def _m(tag: str, **attrib: str) -> etree._Element:
    el = etree.Element(f"{{{M_NS}}}{tag}")
    for k, v in attrib.items():
        el.set(f"{{{M_NS}}}{k}", v)
    return el


def _a(tag: str, **attrib: str) -> etree._Element:
    return etree.Element(f"{{{A_NS}}}{tag}", **attrib)


def _make_run(
    text: str,
    *,
    size_pt: float = 20.0,
    color_hex: str = "1A1A1A",
    normal: bool = False,
    bold: bool = False,
) -> etree._Element:
    r = _m("r")
    if normal or bold:
        rPr = _m("rPr")
        sty_val = "b" if (bold and normal) else ("bi" if bold else "p")
        rPr.append(_m("sty", val=sty_val))
        r.append(rPr)

    arPr = _a("rPr", lang="en-US", sz=str(int(round(size_pt * 100))), dirty="0")
    if bold:
        arPr.set("b", "1")
    sf = _a("solidFill")
    sf.append(_a("srgbClr", val=color_hex))
    arPr.append(sf)
    arPr.append(_a("latin", typeface="Cambria Math"))
    arPr.append(_a("ea", typeface="PingFang SC"))
    arPr.append(_a("cs", typeface="Cambria Math"))
    r.append(arPr)

    t = _m("t")
    if text.startswith(" ") or text.endswith(" "):
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    r.append(t)
    return r


class _RawLatexScanner:
    """Character-level scanner that preserves whitespace inside \\text{...} and \\mathrm{...}."""

    def __init__(self, latex: str) -> None:
        s = latex.strip()
        if s.startswith("$$") and s.endswith("$$"):
            s = s[2:-2].strip()
        elif s.startswith("$") and s.endswith("$"):
            s = s[1:-1].strip()
        self.src = s
        self.pos = 0
        self.n = len(s)

    def skip_ws(self) -> None:
        while self.pos < self.n and self.src[self.pos].isspace():
            self.pos += 1

    def peek_token(self) -> Optional[str]:
        saved = self.pos
        tok = self.next_token()
        self.pos = saved
        return tok

    def next_token(self) -> Optional[str]:
        self.skip_ws()
        if self.pos >= self.n:
            return None
        ch = self.src[self.pos]
        if ch == "\\":
            self.pos += 1
            if self.pos >= self.n:
                return "\\"
            nxt = self.src[self.pos]
            if nxt.isalpha():
                start = self.pos
                while self.pos < self.n and self.src[self.pos].isalpha():
                    self.pos += 1
                return "\\" + self.src[start:self.pos]
            self.pos += 1
            return "\\" + nxt
        if ch.isdigit():
            start = self.pos
            while self.pos < self.n and (self.src[self.pos].isdigit() or self.src[self.pos] == "."):
                self.pos += 1
            return self.src[start:self.pos]
        self.pos += 1
        return ch

    def read_verbatim_braced(self) -> str:
        """Read a `{...}` group preserving internal spaces verbatim."""
        self.skip_ws()
        if self.pos >= self.n or self.src[self.pos] in "}_^":
            raise UnsupportedMathSyntaxError("Missing text command argument.")
        if self.src[self.pos] != "{":
            return self.next_token() or ""
        self.pos += 1
        out: List[str] = []
        depth = 1
        while self.pos < self.n and depth > 0:
            ch = self.src[self.pos]
            if ch == "{":
                depth += 1
                self.pos += 1
            elif ch == "}":
                depth -= 1
                self.pos += 1
                if depth == 0:
                    break
            elif ch == "\\":
                tok = self.next_token() or ""
                cmd = tok[1:]
                if cmd in SYMBOLS:
                    out.append(SYMBOLS[cmd])
                elif cmd in ("{", "}", "%", "|", " "):
                    out.append(" " if cmd == " " else cmd)
                else:
                    raise UnsupportedMathSyntaxError(f"Unsupported command inside text group: {tok}")
            else:
                out.append(ch)
                self.pos += 1
        if depth:
            raise UnsupportedMathSyntaxError("Unclosed LaTeX text group.")
        return "".join(out)


class _OmmlParser:
    def __init__(self, latex: str, size_pt: float, color_hex: str) -> None:
        for bad in UNSUPPORTED_ENV_MARKERS:
            if bad in latex:
                raise UnsupportedMathSyntaxError(
                    f"Unsupported multi-line/matrix LaTeX construct ({bad!r}). Split into single-line equations or supply an external rendered figure."
                )
        self.sc = _RawLatexScanner(latex)
        self.size_pt = size_pt
        self.color_hex = color_hex

    def parse(self) -> List[etree._Element]:
        nodes = self._parse_seq(stop_tokens=set())
        if self.sc.peek_token() is not None:
            raise UnsupportedMathSyntaxError("Unmatched \\right delimiter.")
        if not any(
            el.tag == f"{{{M_NS}}}nary" or el.tag == f"{{{M_NS}}}t" and (el.text or "").strip()
            for node in nodes for el in node.iter()
        ):
            raise UnsupportedMathSyntaxError("LaTeX has no displayable equation.")
        return nodes

    def _parse_seq(self, stop_tokens: set[str]) -> List[etree._Element]:
        nodes: List[etree._Element] = []
        while True:
            tok = self.sc.peek_token()
            if tok is None or tok in stop_tokens or tok == r"\right":
                break
            nodes.extend(self._parse_item())
        return nodes

    def _close(self, expected: str) -> None:
        if self.sc.next_token() != expected:
            raise UnsupportedMathSyntaxError(f"Missing LaTeX closing token {expected!r}.")

    def _parse_group(self) -> List[etree._Element]:
        tok = self.sc.peek_token()
        if tok in (None, "}", "_", "^", r"\right"):
            raise UnsupportedMathSyntaxError("Missing LaTeX command or script argument.")
        return self._parse_atom()

    def _parse_item(self) -> List[etree._Element]:
        tok = self.sc.peek_token()
        if tok is None:
            return []
        if tok.startswith("\\") and tok[1:] in NARY_OPS:
            return [self._parse_nary()]
        base = self._parse_atom()
        if not base:
            return []
        return self._attach_scripts(base)

    def _attach_scripts(self, base: List[etree._Element]) -> List[etree._Element]:
        sub: Optional[List[etree._Element]] = None
        sup: Optional[List[etree._Element]] = None
        while self.sc.peek_token() in ("_", "^"):
            op = self.sc.next_token()
            arg = self._parse_group()
            if (op == "_" and sub is not None) or (op == "^" and sup is not None):
                raise UnsupportedMathSyntaxError("Repeated script on the same LaTeX atom.")
            if op == "_":
                sub = arg
            else:
                sup = arg
        if sub is None and sup is None:
            return base
        if sub is not None and sup is not None:
            node = _m("sSubSup")
            e, sub_el, sup_el = _m("e"), _m("sub"), _m("sup")
            for b in base:
                e.append(b)
            for s in sub:
                sub_el.append(s)
            for s in sup:
                sup_el.append(s)
            node.extend([e, sub_el, sup_el])
            return [node]
        if sub is not None:
            node = _m("sSub")
            e, sub_el = _m("e"), _m("sub")
            for b in base:
                e.append(b)
            for s in sub:
                sub_el.append(s)
            node.extend([e, sub_el])
            return [node]
        node = _m("sSup")
        e, sup_el = _m("e"), _m("sup")
        for b in base:
            e.append(b)
        for s in sup:
            sup_el.append(s)
        node.extend([e, sup_el])
        return [node]

    def _parse_nary(self) -> etree._Element:
        cmd = self.sc.next_token()[1:]
        ch = NARY_OPS[cmd]
        sub: Optional[List[etree._Element]] = None
        sup: Optional[List[etree._Element]] = None
        while self.sc.peek_token() in ("_", "^"):
            op = self.sc.next_token()
            arg = self._parse_group()
            if (op == "_" and sub is not None) or (op == "^" and sup is not None):
                raise UnsupportedMathSyntaxError("Repeated script on the same LaTeX atom.")
            if op == "_":
                sub = arg
            else:
                sup = arg
        nary = _m("nary")
        pr = _m("naryPr")
        pr.append(_m("chr", val=ch))
        if sub is None:
            pr.append(_m("subHide", val="1"))
        if sup is None:
            pr.append(_m("supHide", val="1"))
        nary.append(pr)

        sub_el, sup_el, e = _m("sub"), _m("sup"), _m("e")
        if sub:
            for s in sub:
                sub_el.append(s)
        if sup:
            for s in sup:
                sup_el.append(s)
        if self.sc.peek_token() not in (None, "}", r"\right"):
            for it in self._parse_item():
                e.append(it)
        nary.extend([sub_el, sup_el, e])
        return nary

    def _delimiter(self) -> str:
        token = self.sc.next_token()
        if token in ("(", ")", "[", "]", "|", "<", ">", "/"):
            return token
        delimiters = {
            r"\{": "{", r"\lbrace": "{", r"\}": "}", r"\rbrace": "}", r"\|": "‖",
            r"\langle": "⟨", r"\rangle": "⟩", r"\vert": "|", r"\Vert": "‖",
            r"\lvert": "|", r"\rvert": "|", r"\lVert": "‖", r"\rVert": "‖", ".": "",
        }
        if token not in delimiters:
            raise UnsupportedMathSyntaxError(f"Invalid LaTeX delimiter {token!r}.")
        return delimiters[token]

    def _parse_atom(self) -> List[etree._Element]:
        tok = self.sc.next_token()
        if tok is None:
            return []
        if tok in ("}", "_", "^", "$"):
            raise UnsupportedMathSyntaxError(f"Unexpected LaTeX token {tok!r}.")
        if tok == "{":
            items = self._parse_seq(stop_tokens={"}"})
            self._close("}")
            return items
        if tok in (r"\frac", r"\dfrac", r"\tfrac"):
            num = self._parse_group()
            den = self._parse_group()
            f = _m("f")
            num_el, den_el = _m("num"), _m("den")
            for n in num:
                num_el.append(n)
            for d in den:
                den_el.append(d)
            f.extend([num_el, den_el])
            return [f]
        if tok == r"\sqrt":
            deg = None
            if self.sc.peek_token() == "[":
                self.sc.next_token()
                deg = self._parse_seq(stop_tokens={"]"})
                self._close("]")
            body = self._parse_group()
            rad = _m("rad")
            pr = _m("radPr")
            if deg is None:
                pr.append(_m("degHide", val="1"))
            rad.append(pr)
            deg_el, e = _m("deg"), _m("e")
            if deg:
                for d in deg:
                    deg_el.append(d)
            for b in body:
                e.append(b)
            rad.extend([deg_el, e])
            return [rad]
        if tok == r"\left":
            beg = self._delimiter()
            inner = self._parse_seq(stop_tokens={r"\right"})
            self._close(r"\right")
            end = self._delimiter()
            d = _m("d")
            dPr = _m("dPr")
            dPr.append(_m("begChr", val=beg))
            dPr.append(_m("endChr", val=end))
            d.append(dPr)
            e = _m("e")
            for it in inner:
                e.append(it)
            d.append(e)
            return [d]
        if tok.startswith("\\"):
            cmd = tok[1:]
            if cmd in ACCENTS:
                body = self._parse_group()
                acc = _m("acc")
                accPr = _m("accPr")
                accPr.append(_m("chr", val=ACCENTS[cmd]))
                acc.append(accPr)
                e = _m("e")
                for b in body:
                    e.append(b)
                acc.append(e)
                return [acc]
            if cmd in ROMAN_TEXT_CMDS:
                txt = self.sc.read_verbatim_braced()
                return [_make_run(txt, size_pt=self.size_pt, color_hex=self.color_hex, normal=True)]
            if cmd in BOLD_CMDS:
                txt = self.sc.read_verbatim_braced()
                return [_make_run(txt, size_pt=self.size_pt, color_hex=self.color_hex, normal=True, bold=True)]
            if cmd == "mathbb":
                raw = self.sc.read_verbatim_braced()
                mapped = "".join(BLACKBOARD_MAP.get(c, c) for c in raw)
                if any(c.isalpha() and c not in BLACKBOARD_MAP for c in raw):
                    raise UnsupportedMathSyntaxError(f"Unsupported \\mathbb symbol: {raw!r}")
                return [_make_run(mapped, size_pt=self.size_pt, color_hex=self.color_hex, normal=True)]
            if cmd == "mathcal":
                raw = self.sc.read_verbatim_braced()
                mapped = "".join(CAL_MAP.get(c, c) for c in raw)
                if any(c.isalpha() and c not in CAL_MAP for c in raw):
                    raise UnsupportedMathSyntaxError(f"Unsupported \\mathcal symbol: {raw!r}")
                return [_make_run(mapped, size_pt=self.size_pt, color_hex=self.color_hex, normal=True)]
            if cmd in ROMAN_FUNCS:
                return [_make_run(cmd, size_pt=self.size_pt, color_hex=self.color_hex, normal=True)]
            if cmd in SYMBOLS:
                sym = SYMBOLS[cmd]
                if not sym:
                    return []
                return [_make_run(sym, size_pt=self.size_pt, color_hex=self.color_hex, normal=True)]
            if cmd in ("{", "}", "|", "%", " "):
                ch = " " if cmd == " " else cmd
                return [_make_run(ch, size_pt=self.size_pt, color_hex=self.color_hex, normal=True)]
            raise UnsupportedMathSyntaxError(
                f"Unsupported LaTeX command {tok!r} in OMML converter. Switch this equation to mode='png' or simplify syntax."
            )

        is_var = len(tok) == 1 and tok.isalpha()
        return [_make_run(tok, size_pt=self.size_pt, color_hex=self.color_hex, normal=not is_var)]


def latex_to_omml_element(latex: str, *, size_pt: float = 20.0, color_hex: str = "1A1A1A") -> etree._Element:
    """Convert LaTeX math string into PowerPoint <a14:m> OMML element."""
    parser = _OmmlParser(latex, size_pt=size_pt, color_hex=color_hex)
    nodes = parser.parse()

    a14_m = etree.Element(f"{{{A14_NS}}}m", nsmap={"a14": A14_NS, "m": M_NS})
    oMathPara = _m("oMathPara")
    props = _m("oMathParaPr")
    props.append(_m("jc", val="center"))
    oMathPara.append(props)
    oMath = _m("oMath")
    for n in nodes:
        oMath.append(n)
    oMathPara.append(oMath)
    a14_m.append(oMathPara)
    return a14_m


def omml_to_plain_fallback(omml_el: etree._Element) -> str:
    """Extract clean readable plain text from an OMML subtree for <mc:Fallback>."""
    parts = [e.text for e in omml_el.iter(f"{{{M_NS}}}t") if e.text]
    return "".join(parts) or "Equation"


def wrap_shape_in_mc_alternate_content(
    sp_el: etree._Element,
    fallback_text: str,
    *,
    size_pt: float = 18.0,
    color_hex: str = "1A1A1A",
) -> etree._Element:
    """Wrap a PowerPoint <p:sp> containing <a14:m> in OOXML <mc:AlternateContent>."""
    parent = sp_el.getparent()
    if parent is None:
        raise ValueError("Shape element must be attached to slide spTree before wrapping.")
    idx = parent.index(sp_el)

    ac = etree.Element(
        f"{{{MC_NS}}}AlternateContent",
        nsmap={"mc": MC_NS, "a14": A14_NS},
    )
    choice = etree.SubElement(ac, f"{{{MC_NS}}}Choice", Requires="a14")
    fallback = etree.SubElement(ac, f"{{{MC_NS}}}Fallback")

    # Build clean plain-text fallback <p:sp> sharing geometry & id
    fb_sp = copy.deepcopy(sp_el)
    txBody = fb_sp.find(f"{{{P_NS}}}txBody")
    if txBody is not None:
        for p in list(txBody.findall(f"{{{A_NS}}}p")):
            txBody.remove(p)
        p = etree.SubElement(txBody, f"{{{A_NS}}}p")
        pPr = etree.SubElement(p, f"{{{A_NS}}}pPr", algn="ctr")
        _ = pPr
        r = etree.SubElement(p, f"{{{A_NS}}}r")
        rPr = etree.SubElement(r, f"{{{A_NS}}}rPr", lang="en-US", sz=str(int(round(size_pt * 100))), dirty="0")
        sf = etree.SubElement(rPr, f"{{{A_NS}}}solidFill")
        etree.SubElement(sf, f"{{{A_NS}}}srgbClr", val=color_hex)
        etree.SubElement(rPr, f"{{{A_NS}}}latin", typeface="Cambria Math")
        etree.SubElement(rPr, f"{{{A_NS}}}ea", typeface="PingFang SC")
        etree.SubElement(rPr, f"{{{A_NS}}}cs", typeface="Cambria Math")
        t = etree.SubElement(r, f"{{{A_NS}}}t")
        t.text = fallback_text

    # Move original <p:sp> into Choice and insert AlternateContent at original index
    parent.remove(sp_el)
    choice.append(sp_el)
    fallback.append(fb_sp)
    parent.insert(idx, ac)
    return ac


def validate_latex_for_omml(latex: str) -> None:
    """Reject unsupported LaTeX and expressions that produce no native content."""
    if not isinstance(latex, str) or not latex.strip() or "\n" in latex or "\r" in latex:
        raise UnsupportedMathSyntaxError("Expected a non-empty, single-line LaTeX expression.")
    for marker in UNSUPPORTED_ENV_MARKERS:
        if marker in latex:
            raise UnsupportedMathSyntaxError(f"Unsupported construct {marker!r}. Split the expression into single-line equations.")
    omml = latex_to_omml_element(latex)
    if not any((node.text or "").strip() for node in omml.iter(f"{{{M_NS}}}t")):
        raise UnsupportedMathSyntaxError("LaTeX produced no visible equation.")


def render_latex_png(
    latex: str,
    *,
    font_size: float = 20.0,
    color_hex: str = "#1A1A1A",
    dpi: int = 300,
    out_path: Optional[Path] = None,
) -> Tuple[bytes, int, int]:
    """Render single-line LaTeX math via matplotlib mathtext into a 300 DPI transparent PNG."""
    for bad in UNSUPPORTED_ENV_MARKERS:
        if bad in latex:
            raise UnsupportedMathSyntaxError(
                f"matplotlib mathtext does not support {bad!r}; split into single-line equations or supply an external rendered image."
            )

    data, w, h = _mathtext_png(latex.strip(), font_size, color_hex, dpi)
    if out_path is not None:
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_bytes(data)
    return data, w, h


@lru_cache(maxsize=128)
def _mathtext_png(latex, font_size, color_hex, dpi):
    from matplotlib.backends.backend_agg import FigureCanvasAgg
    from matplotlib.figure import Figure
    from PIL import Image

    expr = latex.strip()
    if expr.startswith("$$") and expr.endswith("$$"):
        expr = expr[1:-1]
    if not (expr.startswith("$") and expr.endswith("$")):
        expr = f"${expr}$"

    fig = Figure(figsize=(0.01, 0.01), dpi=dpi)
    FigureCanvasAgg(fig)
    fig.patch.set_alpha(0.0)
    fig.text(
        0,
        0,
        expr,
        fontsize=font_size,
        color=color_hex if color_hex.startswith("#") else f"#{color_hex}",
        usetex=False,
        math_fontfamily="stix",
    )
    buf = io.BytesIO()
    try:
        fig.savefig(buf, format="png", dpi=dpi, transparent=True, bbox_inches="tight", pad_inches=0.06)
    except Exception as exc:
        raise UnsupportedMathSyntaxError(f"matplotlib mathtext failed to render {latex!r}: {exc}") from exc

    data = buf.getvalue()
    # Remove savefig's ancillary software/dpi fields and keep only pixels.
    with Image.open(io.BytesIO(data)) as image:
        pixels = Image.frombytes("RGBA", image.size, image.convert("RGBA").tobytes())
    clean = io.BytesIO()
    pixels.save(clean, format="PNG")
    return clean.getvalue(), *pixels.size
