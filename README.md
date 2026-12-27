# Physics PPTX Skills

Two standalone, privacy-clean AI agent skills for generating **editable, pure-white academic PowerPoint (`.pptx`) decks** tailored to physics research seminars, paper readings, course talks, and teaching labs.

两套独立可复用的物理学术与课程 PPT 生成 Skill，面向**组会汇报 / 文献精读**与**物理课程专题 / 实验报告**，输出原生可编辑 PowerPoint（含原生 OMML 公式、规范文献标注与无头预览）。

---

## Included Skills

| Skill | Target Use Case | Visual Style | Highlights |
|---|---|---|---|
| [`physics-academic-pptx/`](./physics-academic-pptx/SKILL.md) | Research group seminars, paper readings, thesis/progress updates | Pure white `#FFFFFF` free-canvas, restrained ink/navy/red palette, zero decorative cards | Free-canvas 12 primitives, PDF panel extraction & cropping, native OMML equations (`mc:AlternateContent`), mandatory figure citation + legend, 3-tier image policy |
| [`physics-course-pptx/`](./physics-course-pptx/SKILL.md) | Undergraduate/graduate physics courses, cross-topic talks, lab reports | Pure white `#FFFFFF` canvas + cobalt-blue editorial accents (`white_blue` / `pure_white`), zero shadows | 19 editable primitives (`card` × 3 variants, `equation_card` with mandatory symbols & validity conditions, `step_flow`, `cycle_diagram`, `section_header`, `numbered_list`, booktabs tables) |

### Shared Quality Gates
- **Strict Typography Hierarchy**: Top-left slide titles `28–32 pt`, hero/paper titles `20–24 pt`, body/cards/labels/captions/citations `12–18 pt`, with explicit DrawingML `a:latin`, `a:ea`, and `a:cs` font tags.
- **Native Editable Equations**: LaTeX compiled to MS-ODRAWXML `mc:AlternateContent` OMML by default (validated against both OMML and Matplotlib mathtext parsers).
- **Mandatory Attribution & Image Policy**: Every figure, schematic, and placeholder requires a visible `citation` and `legend_note`. AI image generation is locked off (`allow_image_gen: false`) unless explicitly authorized.
- **Automated Verification & Headless Preview**: Built-in `check` (lint), `build`, `verify` (empty `core.xml`, stripped image EXIF/metadata, pure-white background check, real-font text overflow, composite containment & peer overlap), and `preview` (Pillow PNG + contact sheet, no PowerPoint GUI automation required).
- **Zero Privacy Leaks**: No bundled personal/institutional logos or private decks; optional branding is injected externally via `--brand-config <json>`.

---

## Sanitized Examples (`examples/`)

All examples below are generated from anonymous synthetic/open-topic specs with empty `docProps/core.xml` and stripped metadata.

### 1. Research Seminar (`physics-academic-pptx`)
- Deck: [`examples/physics-academic-pptx/academic_demo.pptx`](./examples/physics-academic-pptx/academic_demo.pptx)
- Synthetic 6-slide seminar on *Brownian Escape in a Tilted Periodic Potential* (multi-panel figure cropping, native OMML equations, callout overlays, academic table).

![Academic Seminar Contact Sheet](./examples/physics-academic-pptx/contact_sheet.png)

### 2. Physics Course Presentation (`physics-course-pptx`)
- Deck: [`examples/physics-course-pptx/entropy_life_course.pptx`](./examples/physics-course-pptx/entropy_life_course.pptx)
- 11-slide concept-bridge course deck on *Entropy Cycles in Living Systems* (pure-white `white_blue` editorial theme, `equation_card`, closed biosphere `cycle_diagram`, blackbody radiation booktabs table, ATP `step_flow`, and structured placeholder).

![Physics Course Contact Sheet](./examples/physics-course-pptx/contact_sheet.png)

---

## Quick Start

### 1. Create a Python Environment
Both skills share the same lightweight Python dependencies (`python-pptx`, `Pillow`, `lxml`, `matplotlib`, `numpy`):

```bash
python3 -m venv ~/.local/share/physics-pptx-venv
~/.local/share/physics-pptx-venv/bin/pip install -r physics-course-pptx/requirements.txt
```

### 2. Run the CLI Directly

```bash
PY=~/.local/share/physics-pptx-venv/bin/python

# Course PPTX workflow
$PY physics-course-pptx/scripts/deck_cli.py check   --spec physics-course-pptx/fixtures/smoke_deck.json
$PY physics-course-pptx/scripts/deck_cli.py build   --spec physics-course-pptx/fixtures/smoke_deck.json --output /tmp/demo.pptx
$PY physics-course-pptx/scripts/deck_cli.py verify  --pptx /tmp/demo.pptx --spec physics-course-pptx/fixtures/smoke_deck.json
$PY physics-course-pptx/scripts/deck_cli.py preview --pptx /tmp/demo.pptx --out-dir /tmp/demo_preview

# Academic PPTX workflow
$PY physics-academic-pptx/scripts/deck_cli.py check   --spec physics-academic-pptx/fixtures/smoke_deck.json
$PY physics-academic-pptx/scripts/deck_cli.py build   --spec physics-academic-pptx/fixtures/smoke_deck.json --output /tmp/acad.pptx
$PY physics-academic-pptx/scripts/deck_cli.py verify  --pptx /tmp/acad.pptx --spec physics-academic-pptx/fixtures/smoke_deck.json
$PY physics-academic-pptx/scripts/deck_cli.py preview --pptx /tmp/acad.pptx --out-dir /tmp/acad_preview
```

### 3. Register as Agent Skills
- **Codex / Agent Skills**: Symlink either folder into `~/.codex/skills/` (or `~/.agents/skills/`):
  ```bash
  ln -s /path/to/physics-pptx-skills/physics-academic-pptx ~/.codex/skills/physics-academic-pptx
  ln -s /path/to/physics-pptx-skills/physics-course-pptx   ~/.codex/skills/physics-course-pptx
  ```
- **Antigravity**: Add each folder path to `~/.gemini/config/skills.json`.

---

## License

MIT License — see [`LICENSE`](./LICENSE).
