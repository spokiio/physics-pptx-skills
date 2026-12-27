# Physics Academic PPTX v2

Create editable, white 16:9 slides for paper readings and research seminars. Schema `"2.0"` retains the `cover`, `outline`, and `closing` presets. Author content on `canvas` with ordered images, text, equations, connectors, annotations, flowchart shapes, and three-line tables.

The [canvas reference](references/design_spec.md) lists every field. The [synthetic fixture](fixtures/smoke_deck.json) shows two crops from one source image, shared figure attribution, a native equation and mechanism flowchart, a timeline, and a diagnostic table. For existing fixed-slot specs, preserve the talk content and recompose each content slide as `canvas` with explicit coordinates.

## Setup

From the skill directory, install the Python dependencies into an isolated environment.

```bash
python3 -m venv ~/.local/share/physics-pptx-venv
~/.local/share/physics-pptx-venv/bin/python -m pip install -r requirements.txt
```

For optional branding, pass `build --brand-config /path/to/local_brand.json`. Store the config and logos outside the package. Relative logo paths resolve from the config directory.

```json
{
  "header_logo": "header-logo.png",
  "cover_logos": ["cover-logo.png"],
  "default_author": "Presenter",
  "default_affiliation": "Department"
}
```

## Smoke test

Set `SKILL_DIR` to the directory containing this README. Run the CLI from any directory.

```bash
SKILL_DIR=/path/to/physics-academic-pptx
PY="${PHYSICS_PPTX_PYTHON:-$HOME/.local/share/physics-pptx-venv/bin/python}"
CLI="$SKILL_DIR/scripts/deck_cli.py"
SPEC="$SKILL_DIR/fixtures/smoke_deck.json"
OUT=/tmp/v2_smoke

cd /tmp
"$PY" "$CLI" check --spec "$SPEC"
"$PY" "$CLI" build --spec "$SPEC" --output "$OUT/smoke.pptx"
"$PY" "$CLI" verify --pptx "$OUT/smoke.pptx" --spec "$SPEC"
"$PY" "$CLI" preview --pptx "$OUT/smoke.pptx" --out-dir "$OUT/preview"
"$PY" "$SKILL_DIR/scripts/regression_v2.py"
```

On macOS, use `pdf-extract` to crop an approved source PDF and `rasterize-pdf` to inspect a PowerPoint PDF export.

```bash
"$PY" "$CLI" pdf-extract --pdf /path/to/paper.pdf --page 1 --out /tmp/panel.png --crop 0.05,0.05,0.55,0.65
"$PY" "$CLI" rasterize-pdf --pdf /path/to/exported.pdf --out-dir /tmp/pdf_qa
```
