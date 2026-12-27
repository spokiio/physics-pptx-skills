# Physics Course PowerPoint

Every slide uses a pure white `#FFFFFF` background in both themes. The default `white_blue` theme uses `#2F75C3` blue structural accents and optional `#F3F5F8` or `#E8EEFC` callout fills. The 19 canvas primitives include transparent top-rule columns, borderless callouts, section headers, numbered lists, and editable booktabs tables.

Use `提纲` in Chinese outline titles or `Outline` in English outline titles. Avoid `目录`, `Contents`, `Table of Contents`, and `Agenda`. The AI author keeps academic prose concise and slides visually balanced without fixed word, character, or card caps. The verifier enforces the white background and checks geometric text overflow and overlap.

Build editable, 16:9 course presentations from JSON. The package includes the builder, linter, verifier, Pillow preview, PDF figure tooling, and an anonymous seven-slide example. It needs Python 3.10 or later. Install dependencies in a virtual environment from the skill directory.

```sh
python -m pip install -r requirements.txt
```

Set `python` to the interpreter for that environment. Run the four steps in sequence.

```sh
python scripts/deck_cli.py check --spec fixtures/smoke_deck.json
python scripts/deck_cli.py build --spec fixtures/smoke_deck.json --output /tmp/course_smoke/smoke_deck.pptx
python scripts/deck_cli.py verify --pptx /tmp/course_smoke/smoke_deck.pptx --spec fixtures/smoke_deck.json
python scripts/deck_cli.py preview --pptx /tmp/course_smoke/smoke_deck.pptx --out-dir /tmp/course_smoke/preview
python scripts/regression_course.py
```

`check` and `verify` accept `--json` for automation. Errors return exit status 1. Warnings appear in the report and should be resolved before delivery. Preview emits individual 1600 × 900 PNGs and `contact_sheet.png` by default. It uses installed fonts, so glyph metrics can differ from the PowerPoint renderer. On systems without PingFang SC, install a CJK font such as Noto Sans CJK SC for the headless renderer.

The smoke deck shows all three card variants and both editorial list and section primitives. The regression suite exercises both themes, verifies editable geometry, and checks that the package strips image metadata and leaves core document properties empty.

PDF commands use Swift and PDFKit on macOS or Poppler's `pdftoppm` on other platforms. Crop coordinates are fractions of the rendered page measured from its top-left corner.

```sh
python scripts/deck_cli.py pdf-extract --pdf source.pdf --page 2 --crop 0.12,0.18,0.88,0.76 --out figure.png
python scripts/deck_cli.py rasterize-pdf --pdf exported_deck.pdf --out-dir pdf_preview
```

Optional `build --brand-config path/to/config.json` reads an external config with `logo` and/or `footer`. Relative logo paths resolve against that config. Logo pixels are sanitized in memory. The skill ships without institutional assets. Source image paths in the deck spec resolve against the spec directory.

See the [schema reference](references/design_spec.md) for shape fields and the [quality gate](references/quality_gate.md) for verification and visual checks.
