#!/usr/bin/env python3
"""Unified CLI for physics-academic-pptx skill.

Subcommands:
  check          Lint JSON deck spec (schema, academic rules, anti-AI-slop, image policy)
  build          Build native editable .pptx from validated JSON spec
  verify         Audit built .pptx for bounds, overlaps, broken media, stale tokens, OMML validity
  preview        Render headless per-slide PNGs + contact_sheet.png from .pptx
  pdf-extract    (macOS) Render & crop a figure from a user-supplied PDF page
  rasterize-pdf  (macOS) Rasterize an exported PDF into PNGs + contact sheet
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

# Keep machine-local bytecode out of the shareable skill directory.
sys.dont_write_bytecode = True

# Ensure sibling modules resolve cleanly regardless of CWD
SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from build_pptx import build_deck
from lint_deck import format_issues, issues_to_dict, lint_spec_file
from pdf_tools import extract_pdf_figure, rasterize_pdf_to_contact_sheet
from verify_and_preview import format_verify_issues, render_preview, verify_issues_to_dict, verify_pptx


def _cmd_check(args: argparse.Namespace) -> int:
    spec_path = Path(args.spec).expanduser().resolve()
    issues, _ = lint_spec_file(spec_path)
    if args.json:
        print(json.dumps(issues_to_dict(issues), ensure_ascii=False, indent=2))
    else:
        print(format_issues(issues))
    has_err = any(i.severity == "ERROR" for i in issues)
    return 1 if has_err else 0


def _cmd_build(args: argparse.Namespace) -> int:
    spec_path = Path(args.spec).expanduser().resolve()
    out_path = Path(args.output).expanduser().resolve()
    issues, spec = lint_spec_file(spec_path)
    errs = [i for i in issues if i.severity == "ERROR"]
    if errs and not args.force:
        print(format_issues(issues), file=sys.stderr)
        print("Build aborted due to lint ERRORs. Fix spec or pass --force only for debugging.", file=sys.stderr)
        return 1
    if issues:
        print(format_issues(issues))
    built = build_deck(spec, out_path, base_dir=spec_path.parent, brand_config_path=args.brand_config)
    print(f"BUILT: {built}")
    return 0


def _cmd_verify(args: argparse.Namespace) -> int:
    pptx_path = Path(args.pptx).expanduser().resolve()
    spec = None
    if args.spec:
        spec = json.loads(Path(args.spec).expanduser().resolve().read_text(encoding="utf-8"))
    issues = verify_pptx(pptx_path, spec=spec)
    if args.json:
        print(json.dumps(verify_issues_to_dict(issues), ensure_ascii=False, indent=2))
    else:
        print(format_verify_issues(issues))
    has_err = any(i.severity == "ERROR" for i in issues)
    return 1 if has_err else 0


def _cmd_preview(args: argparse.Namespace) -> int:
    pptx_path = Path(args.pptx).expanduser().resolve()
    out_dir = Path(args.out_dir).expanduser().resolve()
    res = render_preview(pptx_path, out_dir, slide_width_px=args.width)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_pdf_extract(args: argparse.Namespace) -> int:
    pdf_path = Path(args.pdf).expanduser().resolve()
    out_path = Path(args.out).expanduser().resolve()
    crop = None
    if args.crop:
        parts = [float(x.strip()) for x in args.crop.split(",")]
        if len(parts) != 4:
            raise ValueError("--crop must be x0,y0,x1,y1 in [0,1]")
        crop = (parts[0], parts[1], parts[2], parts[3])
    saved = extract_pdf_figure(
        pdf_path, args.page, out_path, crop=crop, width_px=args.width, autocrop=args.autocrop
    )
    print(f"EXTRACTED: {saved}")
    return 0


def _cmd_rasterize_pdf(args: argparse.Namespace) -> int:
    pdf_path = Path(args.pdf).expanduser().resolve()
    out_dir = Path(args.out_dir).expanduser().resolve()
    res = rasterize_pdf_to_contact_sheet(pdf_path, out_dir, width_px=args.width, renderer_label=args.label)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(prog="deck_cli.py", description="Physics Academic PPTX CLI")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_check = sub.add_parser("check", help="Lint a JSON deck spec")
    p_check.add_argument("--spec", required=True)
    p_check.add_argument("--json", action="store_true")
    p_check.set_defaults(func=_cmd_check)

    p_build = sub.add_parser("build", help="Build native editable .pptx from JSON spec")
    p_build.add_argument("--spec", required=True)
    p_build.add_argument("--output", required=True)
    p_build.add_argument("--brand-config", default=None, help="Optional external JSON branding config (outside skill dir)")
    p_build.add_argument("--force", action="store_true", help="Ignore lint errors (debug only)")
    p_build.set_defaults(func=_cmd_build)

    p_verify = sub.add_parser("verify", help="Audit built .pptx for geometric & structural quality")
    p_verify.add_argument("--pptx", required=True)
    p_verify.add_argument("--spec", default=None)
    p_verify.add_argument("--json", action="store_true")
    p_verify.set_defaults(func=_cmd_verify)

    p_prev = sub.add_parser("preview", help="Render headless layout preview PNGs + contact sheet")
    p_prev.add_argument("--pptx", required=True)
    p_prev.add_argument("--spec", default=None)
    p_prev.add_argument("--out-dir", required=True)
    p_prev.add_argument("--width", type=int, default=1280)
    p_prev.set_defaults(func=_cmd_preview)

    p_ext = sub.add_parser("pdf-extract", help="(macOS) Render & crop a figure from a PDF page")
    p_ext.add_argument("--pdf", required=True)
    p_ext.add_argument("--page", type=int, required=True)
    p_ext.add_argument("--out", required=True)
    p_ext.add_argument("--crop", default=None, help="Normalized x0,y0,x1,y1 in [0,1]")
    p_ext.add_argument("--width", type=int, default=2200)
    p_ext.add_argument("--autocrop", action="store_true")
    p_ext.set_defaults(func=_cmd_pdf_extract)

    p_rast = sub.add_parser("rasterize-pdf", help="(macOS) Rasterize exported PDF to PNGs + contact sheet")
    p_rast.add_argument("--pdf", required=True)
    p_rast.add_argument("--out-dir", required=True)
    p_rast.add_argument("--width", type=int, default=1280)
    p_rast.add_argument("--label", default="PowerPoint PDF Export (PDFKit)")
    p_rast.set_defaults(func=_cmd_rasterize_pdf)

    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
