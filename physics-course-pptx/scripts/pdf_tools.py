"""Extract PDF figures and rasterize exported slide PDFs with PDFKit or Poppler."""

from __future__ import annotations

import math
import re
import shutil
import sys
import subprocess
import tempfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from PIL import Image, ImageChops, ImageDraw

from text_layout import _load_pil_font


SWIFT_RENDER_SCRIPT = r'''
import PDFKit
import AppKit
import Foundation

let args = CommandLine.arguments
guard args.count >= 5 else {
    fputs("Usage: script <pdf> <out_dir> <width_px> <page_spec>\n", stderr)
    exit(2)
}
let pdfPath = args[1]
let outDir = args[2]
guard let targetWidth = Double(args[3]), targetWidth > 0, targetWidth.isFinite else {
    fputs("Invalid positive width_px: \(args[3])\n", stderr)
    exit(2)
}
let pageSpec = args[4]

guard let doc = PDFDocument(url: URL(fileURLWithPath: pdfPath)) else {
    fputs("Failed to open PDF: \(pdfPath)\n", stderr)
    exit(1)
}

var pages: [Int] = []
if pageSpec == "all" {
    pages = Array(0..<doc.pageCount)
} else if let p = Int(pageSpec), p >= 1, p <= doc.pageCount {
    pages = [p - 1]
} else {
    fputs("Invalid page \(pageSpec) for PDF with \(doc.pageCount) pages\n", stderr)
    exit(1)
}

var failed = 0
for idx in pages {
    guard let page = doc.page(at: idx) else {
        fputs("ERROR: missing page \(idx + 1)\n", stderr)
        failed += 1
        continue
    }
    let bounds = page.bounds(for: .mediaBox)
    let scale = CGFloat(targetWidth) / max(bounds.width, 1.0)
    let w = max(1, Int(round(bounds.width * scale)))
    let h = max(1, Int(round(bounds.height * scale)))
    let colorSpace = CGColorSpaceCreateDeviceRGB()
    guard let ctx = CGContext(
        data: nil, width: w, height: h, bitsPerComponent: 8, bytesPerRow: 0,
        space: colorSpace, bitmapInfo: CGImageAlphaInfo.premultipliedLast.rawValue
    ) else {
        fputs("ERROR: failed to create CGContext for page \(idx + 1)\n", stderr)
        failed += 1
        continue
    }

    ctx.setFillColor(red: 1, green: 1, blue: 1, alpha: 1)
    ctx.fill(CGRect(x: 0, y: 0, width: w, height: h))
    ctx.scaleBy(x: scale, y: scale)
    page.draw(with: .mediaBox, to: ctx)

    guard let cgImg = ctx.makeImage(),
          let png = NSBitmapImageRep(cgImage: cgImg).representation(using: .png, properties: [:]) else {
        fputs("ERROR: failed to encode PNG for page \(idx + 1)\n", stderr)
        failed += 1
        continue
    }
    let outPath = "\(outDir)/page_\(String(format: "%02d", idx + 1)).png"
    try png.write(to: URL(fileURLWithPath: outPath))
    print(outPath)
}
if failed > 0 {
    exit(1)
}
'''


def _validate_width(width_px: int) -> None:
    if type(width_px) is not int or width_px <= 0:
        raise ValueError(f"width_px must be a positive integer (got {width_px!r}).")


def _validate_crop(crop: Tuple[float, float, float, float]) -> None:
    x0, y0, x1, y1 = crop
    if not all(math.isfinite(v) for v in crop):
        raise ValueError(f"Crop coordinates must be finite numbers (got {crop}).")
    if not (0.0 <= x0 < x1 <= 1.0 and 0.0 <= y0 < y1 <= 1.0):
        raise ValueError(f"Crop must satisfy 0 <= x0 < x1 <= 1 and 0 <= y0 < y1 <= 1 (got {crop}).")


def _run_swift_pdf_render(pdf_path: Path, out_dir: Path, width_px: int, page_spec: str) -> List[Path]:
    with tempfile.TemporaryDirectory(prefix="course-pdfkit-") as temp:
        work = Path(temp)
        swift_file = work / "render.swift"
        swift_file.write_text(SWIFT_RENDER_SCRIPT, encoding="utf-8")
        proc = subprocess.run(
            ["swift", "-module-cache-path", str(work / "modules"), str(swift_file),
             str(pdf_path), str(out_dir), str(width_px), page_spec],
            capture_output=True, text=True, check=False,
        )
        if proc.returncode:
            raise RuntimeError(f"Swift PDFKit render failed: {proc.stderr.strip()}")
        return [Path(line.strip()) for line in proc.stdout.splitlines() if line.strip()]


def _run_poppler(pdf_path: Path, out_dir: Path, width_px: int, page_spec: str) -> List[Path]:
    with tempfile.TemporaryDirectory(prefix="course-poppler-") as temp:
        work = Path(temp)
        args = ["pdftoppm", "-png", "-scale-to-x", str(width_px), "-scale-to-y", "-1"]
        if page_spec != "all":
            args += ["-f", page_spec, "-l", page_spec]
        proc = subprocess.run([*args, str(pdf_path), str(work / "page")],
                              capture_output=True, text=True, check=False)
        if proc.returncode:
            raise RuntimeError(f"Poppler render failed: {proc.stderr.strip()}")
        outputs = []
        for bitmap in sorted(work.glob("page-*.png"), key=lambda p: int(p.stem.rsplit("-", 1)[-1])):
            page = int(re.search(r"-(\d+)$", bitmap.stem)[1])
            destination = out_dir / f"page_{page:02d}.png"
            shutil.move(bitmap, destination)
            outputs.append(destination)
        return outputs


def _render_pdf(pdf_path: Path, out_dir: Path, width_px: int, page_spec: str) -> List[Path]:
    _validate_width(width_px)
    out_dir.mkdir(parents=True, exist_ok=True)
    if sys.platform == "darwin" and shutil.which("swift"):
        try:
            return _run_swift_pdf_render(pdf_path, out_dir, width_px, page_spec)
        except RuntimeError:
            if not shutil.which("pdftoppm"):
                raise
    if shutil.which("pdftoppm"):
        return _run_poppler(pdf_path, out_dir, width_px, page_spec)
    raise RuntimeError("PDF rendering needs Swift with PDFKit on macOS or Poppler (pdftoppm) on PATH.")


def _trim_whitespace(im: Image.Image, pad_px: int = 12) -> Image.Image:
    bg = Image.new(im.mode, im.size, (255, 255, 255))
    diff = ImageChops.difference(im.convert("RGB"), bg.convert("RGB"))
    bbox = diff.getbbox()
    if not bbox:
        return im
    x0 = max(0, bbox[0] - pad_px)
    y0 = max(0, bbox[1] - pad_px)
    x1 = min(im.width, bbox[2] + pad_px)
    y1 = min(im.height, bbox[3] + pad_px)
    return im.crop((x0, y0, x1, y1))


def extract_pdf_figure(
    pdf_path: Path,
    page: int,
    out_path: Path,
    *,
    crop: Optional[Tuple[float, float, float, float]] = None,
    width_px: int = 2200,
    autocrop: bool = False,
) -> Path:
    """Render one page of a user-supplied PDF at high DPI and optionally crop (x0,y0,x1,y1 in 0..1)."""
    _validate_width(width_px)
    if type(page) is not int or page < 1:
        raise ValueError("page must be a positive integer.")
    if crop is not None:
        _validate_crop(crop)
    if not pdf_path.is_file():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")
    with tempfile.TemporaryDirectory() as td:
        rendered = _render_pdf(pdf_path, Path(td), width_px, str(page))
        if not rendered:
            raise RuntimeError(f"No image produced for page {page} of {pdf_path}")
        with Image.open(rendered[0]) as im:
            work = im.convert("RGB")
            if crop is not None:
                x0, y0, x1, y1 = crop
                box = (
                    int(round(x0 * work.width)),
                    int(round(y0 * work.height)),
                    int(round(x1 * work.width)),
                    int(round(y1 * work.height)),
                )
                if box[2] <= box[0] or box[3] <= box[1]:
                    raise ValueError(f"Crop produced empty pixel box {box}.")
                work = work.crop(box)
            if autocrop:
                work = _trim_whitespace(work)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            work.save(out_path, format="PNG")
    return out_path


def rasterize_pdf_to_contact_sheet(
    pdf_path: Path,
    out_dir: Path,
    *,
    width_px: int = 1280,
    renderer_label: str = "Slide PDF preview",
) -> Dict[str, object]:
    """Rasterize all pages of an exported slide PDF into per-page PNGs + contact sheet."""
    _validate_width(width_px)
    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF not found: {pdf_path}")
    pages = _render_pdf(pdf_path, out_dir, width_px, "all")
    if not pages:
        raise RuntimeError(f"No pages rasterized from {pdf_path}")

    cols = 3
    rows = (len(pages) + cols - 1) // cols
    tw, th = 480, 320
    pad = 18
    cell_label_h = 24
    banner_h = 46

    sheet = Image.new(
        "RGB",
        (cols * tw + (cols + 1) * pad, banner_h + rows * (th + cell_label_h) + (rows + 1) * pad),
        (238, 240, 244),
    )
    draw = ImageDraw.Draw(sheet)
    bfnt = _load_pil_font(18, bold=True)
    badge_fnt = _load_pil_font(13, bold=True)
    draw.text((pad, 12), f"{renderer_label}  —  {pdf_path.name}  ({len(pages)} pages)", fill=(30, 40, 60), font=bfnt)

    for i, path in enumerate(pages):
        r, c = divmod(i, cols)
        ox = pad + c * (tw + pad)
        oy = banner_h + pad + r * (th + cell_label_h + pad)
        draw.rectangle([ox, oy, ox + 46, oy + 20], fill=(30, 69, 136))
        draw.text((ox + 8, oy + 2), f"P{i+1:02d}", fill=(255, 255, 255), font=badge_fnt)
        with Image.open(path) as loaded:
            im = loaded.convert("RGB")
            im.thumbnail((tw, th), Image.Resampling.LANCZOS)
        sheet.paste(im, (ox + (tw - im.width) // 2, oy + cell_label_h + (th - im.height) // 2))

    cs_path = out_dir / "contact_sheet_pdf.png"
    sheet.save(cs_path)
    return {
        "contact_sheet": str(cs_path),
        "pages": [str(p) for p in pages],
        "count": len(pages),
    }
