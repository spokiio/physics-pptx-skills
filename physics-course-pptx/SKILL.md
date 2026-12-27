---
name: physics-course-pptx
description: Build editable white-and-blue PowerPoint decks for physics courses and teaching labs, with native equations, attributed diagrams, and a headless preview.
---

# Physics Course PowerPoint

1. Establish the audience, available time, and physical question. Confirm which user-supplied images must appear before choosing supplementary figures. Record that confirmation as `asset_intake_confirmed`.
2. Choose a mode using [modes and structure](references/modes_and_structure.md). Use pure white `#FFFFFF` backgrounds on every slide in either theme. The default `white_blue` theme uses `#2F75C3` blue structural accents and offers local `#F3F5F8` and `#E8EEFC` callout fills.
3. Write an anonymous JSON spec when drafting templates or fixtures. Use the [layout and primitive schema](references/design_spec.md) and [seven-slide example](fixtures/smoke_deck.json). Keep branding in a separate user-supplied config.
4. Run `check`, then `build`, `verify`, and `preview` with [the CLI commands](README.md). Resolve all errors and warnings and inspect the contact sheet. Check dense slides at full size using the [quality gate](references/quality_gate.md).

Lead with the physical mechanism or measurement. State what is held fixed, define symbols, and give the regime in which each equation applies. Trim filler, corporate jargon, and formulaic contrasts. As the author, judge conciseness and visual density by academic clarity and balance. There are no fixed word, character, or card caps. Resolve geometric overflow and overlap flagged by `verify`. Use `提纲` in Chinese outline titles and `Outline` in English outline titles. Avoid `目录`, `Contents`, `Table of Contents`, and `Agenda`. Set slide titles at 28–32 pt, hero titles at 20–24 pt, and ordinary slide text at 12–18 pt.

Use user assets first. Fill gaps with attributable literature figures or native diagrams second. Keep `allow_image_gen: false` by default. Changing it requires explicit user permission. Show a citation and legend for every image, placeholder, and cycle diagram. Keep local paths, identifying details, source material, and generated artifacts out of the distributed skill. Follow the [voice and image policy](references/voice_and_image_policy.md) when handling external material.
