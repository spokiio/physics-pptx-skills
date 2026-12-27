# Technical voice and image authorization

## Slide copy

Lead with the physical result or question. Follow with the measured variable, dominant mechanism, governing relation, and domain of validity. Define symbols and control variables. Show uncertainty, units, and the baseline on quantitative slides.

Use `evidence_type` where it helps distinguish measured results (`observation`), model idealizations (`model_assumption`), inferences (`interpretation`), published claims (`literature`), and future tests (`plan`). Aim for 25–120 non-citation CJK characters on a content slide. A short mechanism diagram often carries a stronger claim than two isolated bullets.

The linter maintains 27 hard-banned phrases covering generic praise, stock rhetorical transitions, and corporate jargon. It rejects the `不是……而是……` template and flags vague soft-list terms. Reserve `allow_phrases` for exact wording required by a direct quotation or established technical term and document the reason in notes.

## Image intake and provenance

1. Confirm which figures the user requires, which files or PDFs may be used, and which plots remain to be supplied. Set `asset_intake_confirmed: true` after that confirmation.
2. Extract from approved sources or use a `placeholder` with a descriptive label, useful aspect ratio, source hint, and visible attribution and legend fields. Use `source_type: "literature"`, `"self_experiment"`, or `"self_schematic"` for supplied figures.
3. Generate an image only when the user explicitly authorizes it for the task. Then set `allow_image_gen: true`, use `source_type: "ai_generated"`, and label the visual as AI-generated and conceptual. The default is `allow_image_gen: false`.

Every figure needs both provenance and a reading key. Use year, venue, and first author for published figures, a source description for own work, and a planned source for placeholders. The `legend_note` should decode the relevant axes and units, colors, symbols, or scale bar. Cropped panels may share a visible citation and legend, with their required fields retained in the JSON. See the [subfigure decomposition and on-figure annotation rule](design_spec.md#subfigure-decomposition-and-on-figure-annotation-rule).
