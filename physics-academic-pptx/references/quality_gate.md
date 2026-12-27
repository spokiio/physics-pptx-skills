# Quality gates

## Before build

Run `deck_cli.py check --spec <deck.json>`. Resolve every error. Review warnings with the actual slide purpose in mind.

- The root is an object with `schema_version: "2.0"`. Image-policy flags must be booleans. Every primitive must have valid fields and finite dimensions wholly inside the safe content area. Crops must be ordered normalized rectangles. Image files must decode with Pillow. Equations must parse in their chosen mode.
- The outline title must contain `提纲` and cannot contain `目录`. Every image and placeholder needs non-empty `citation` and `legend_note`. If automatic metadata is hidden, place both values visibly elsewhere on the slide. AI-generated images require `allow_image_gen: true`.
- The hard phrase list and the `不是……而是……` pattern fail lint. Soft phrases and exclamation marks in body copy warn. Non-citation text over 145 CJK characters warns and over 220 fails.
- `underfilled_slide` warns if there is no image, placeholder, node, table, math, or arrow and the union of text boxes covers less than 18% of the content area. Replace a sparse two-bullet slide with a mechanism, comparison, or quantitative diagram.

## After build

Run `deck_cli.py verify --pptx <deck.pptx> --spec <deck.json>`. This checks slide count, empty core properties, non-empty media, bounds, stale placeholder tokens, and actual metadata presence for manual figure attribution.

The verifier measures text with real fonts and word-aware wrapping, including run sizes and table cells. It checks for unintended overlap between body text, figures, equations, nodes, and tables. Connectors, callout outlines, dots, dividers, and intentional annotation/callout text can overlay the content. OMML must have a non-empty native equation inside the required Choice and a readable Fallback, with matching OMML notes.

## Visual review

Run `deck_cli.py preview --pptx <deck.pptx> --out-dir <preview_dir>`. Review `contact_sheet.png` and the individual PNGs at presentation size.

1. Compare text hierarchy and slide balance across the deck.
2. Read every displayed axis, legend, citation, and numeric table cell. Inspect the crop boundaries and verify that arrows actually connect the intended regions and point in the intended directions.
3. Check that zooms explain the highlighted features, that independent equations have breathing room, and that captions and annotation labels clear neighboring text.
4. Correct the slide spec, then repeat all four commands. For presentation-engine fidelity on macOS, rasterize a PDF exported from PowerPoint using `rasterize-pdf`.
