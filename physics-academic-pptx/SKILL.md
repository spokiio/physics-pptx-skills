---
name: physics-academic-pptx
description: >-
  Create and verify editable PowerPoint decks for physics seminars, paper readings,
  and research group meetings. Compose white slides from cropped figures, annotated
  schematics, native equations, and academic tables on a free canvas. Use for .pptx
  delivery that requires figure attribution and automated layout checks.
---

# Physics Academic PPTX v2

Use schema `"2.0"`. The structural presets are `cover`, `outline`, and `closing`. Compose every content slide as `canvas` with an ordered list of editable elements.

## Intake and composition

1. Confirm the required images, approved source files, and planned figures with the user before drafting the deck. Reuse confirmations already provided. Read [voice and image policy](references/voice_and_image_policy.md) for asset intake, placeholders, and the explicit authorization required for generated images.
2. Read the actual source material and choose the talk structure in [modes and structure](references/modes_and_structure.md). Build each slide around the observable, governing mechanism, and evidence. Identify model assumptions and open tests.
3. Follow the [canvas schema](references/design_spec.md). Title the outline `提纲`. Give every figure and placeholder a visible citation and legend. Use plain, native OMML for equations by default and define symbols in a caption or notes.

**Subfigure decomposition and on-figure annotation rule.** A single reduced 5–7-panel figure is prohibited. Isolate the panels needed for the claim with `pdf-extract` or `image.crop`. Arrange them in causal reading order, left to right where practical. Connect the highlighted region to the zoom with a red `callout_box`, an `arrow`, and a concise `annotation` label.

**Sparse slide rule.** Replace an empty two-bullet content slide with a mechanism diagram using `node` and `arrow`, a three-line comparison `table`, or a quantitative scaling diagram grounded in the source.

## Build and inspect

Use the installed physics PPTX venv or a Python interpreter with the dependencies in [requirements.txt](requirements.txt). Run `check`, `build`, `verify`, and `preview` using [the CLI examples](README.md). Resolve errors and review warnings against the [quality gate](references/quality_gate.md). Inspect the contact sheet and full-size previews of dense or annotated slides before delivering.

Keep working decks, private data, and branding assets outside the skill package. Use `--brand-config` for external logos and author or affiliation defaults. The packaged smoke fixture uses synthetic figures.
