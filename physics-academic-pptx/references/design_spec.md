# V2 canvas schema and design

## Deck and structural presets

Set `schema_version` to the string `"2.0"` and `mode` to `paper_reading` or `research_progress`. Set `asset_intake_confirmed` and `allow_image_gen` to JSON booleans. Both default to false. Optional `meta` stores cover defaults. Every slide accepts `notes` and may use an `evidence_type` from the [voice policy](voice_and_image_policy.md).

| Layout | Fields and rendering |
| --- | --- |
| `cover` | `title`, `subtitle`, `author`, `advisor_or_context`, `date`. Centered on white with thin `#414455` rules and optional external bottom logos. |
| `outline` | `title` containing `提纲` with no `目录`, plus `items` as strings or `{label?, text}` objects. The preset numbers the rows. |
| `closing` | Optional `title`, `subtitle`, `author`, `contact`. Defaults to `欢迎提问` and `Thank You & Questions`. |
| `canvas` | Non-empty `title` and ordered `elements`. Places a 30 pt title top left, an optional external logo top right, and a 12 pt slide number bottom right. Set `header_style` on the deck or slide. `rule` adds a thin `#414455` rule at 0.78 in, `numbered` prefixes a separate index, and `clean` shows the title alone. |

## Coordinates and composition

The slide is 13.333 × 7.500 inches. Measure from the top left. The safe content area extends from x = 0.42 to 12.91 and y = 0.88 to 6.98. Keep the whole primitive inside that area and reserve extra room for generated labels and figure metadata. Later elements draw in front of earlier elements.

A rectangular primitive takes `x, y, w, h` with positive width and height. Connectors use endpoint coordinates. A divider uses its origin and length. A dot uses its center and diameter. Text and plain math have a transparent background.

| Token | Value | Use |
| --- | --- | --- |
| `bg` | `#FFFFFF` | Slide, table cells, default node fill |
| `ink` | `#1A1A1A` | Primary text, table outer rules |
| `muted`, `subtle` | `#555555`, `#787878` | Legend, citation, slide number |
| `rule`, `divider_light` | `#414455`, `#D6DBE4` | Rules, dividers, node borders |
| `navy`, `accent_red`, `accent_orange` | `#1E4588`, `#C00000`, `#D94E28` | Hierarchy, highlights, data accents |
| `tint` | `#F8FAFD` | Optional node fill |

Color fields also accept six-digit hex strings. Use sans serif for slide copy, Times New Roman for Latin citations, and Cambria Math for native equation glyphs.

## Primitives

| `type` | Required fields beyond geometry | Options and defaults |
| --- | --- | --- |
| `image` | `path`, `source_type`, `citation`, `legend_note` | `crop: [x0,y0,x1,y1]` specifies normalized corners in the source image and is applied via Pillow before embedding. `fit: "contain"` centers the whole crop. `"fill"` center-crops again to fill the frame without stretching. `show_meta: true`, `meta_align: "center"` or `"left"`, optional `caption`. Resolve relative paths from the spec. |
| `placeholder` | `label`, `source_type: "placeholder"`, `citation`, `legend_note` | Optional `aspect_ratio` such as `"4:3"` and `hint`. A `#F7F8FA` rectangle with dashed `#8A94A6` border. |
| `text` | Exactly one of `text`, `bullets`, `numbered`, `runs` | `size_pt: 16`, `color: "ink"`, `bold: false`, `italic: false`, `align: "left"` or `"center"` or `"right"`, `valign: "top"` or `"middle"` or `"bottom"`, `font: "sans"` or `"serif"`, `line_spacing: 1.22`, `space_after_pt: 6`, `accent_bar: false` or `"navy"` or `"accent_red"`. |
| `math` | `latex` | `mode: "omml"` or `"png"`, `size_pt: 20`, `color: "ink"`, optional `caption`. `style: "plain"` by default. `"rule_left"` adds a thin left rule and `"framed"` adds an unfilled border. |
| `arrow`, `line` | `x1, y1, x2, y2` | `color: "rule"`, `width_pt: 1.5`, `dashed: false`, `head: "end"` for arrows or `"none"` for lines. Both accept `"end"`, `"both"`, and `"none"`. Optional `label`, `label_color`, `label_size_pt: 12`. |
| `callout_box`, `callout_oval` | Rectangle geometry | Unfilled. `color: "accent_red"`, `width_pt: 1.75`, `dashed: false`. Optional `label` with `label_pos: "top"` or `"bottom"` or `"right"` or `"left"`. |
| `node` | `text` | Optional `subtext`. `shape: "rect"` or `"round_rect"`, `border_color: "rule"` at 1 pt, `fill: "bg"` or `"tint"`, `text_color: "ink"`, `size_pt: 14`. |
| `divider` | `x, y, length` | `orientation: "h"` or `"v"`, `color: "divider_light"`, `width_pt: 0.75`. |
| `dot` | `cx, cy` | `diameter: 0.14`, `color: "navy"`, `hollow: false`. |
| `table` | `headers`, `rows` | Column headers are strings. Each row has one text or numeric value per column. `col_widths` takes positive relative weights. `size_pt: 14`. White cells, 1.5 pt ink top and bottom rules, 0.75 pt header rule, and no vertical rules. |

### Text, math, and figure details

- Text `role` defaults to `body`. Other roles are `heading`, `takeaway`, `annotation`, `callout`, and `citation`. Use `annotation` or `callout` for intentional overlays. A `citation` text box is excluded from density.
- `bullets` and `numbered` take strings or `{label?, text}`. `runs` takes objects with `text` and optional `bold`, `italic`, `color`, `size_pt`, and `font`. Run styling inherits from the element. Use Unicode for inline symbols or subscripts.
- Figure metadata starts 0.03 in below the actual rendered picture or placeholder. Legends use 12 pt muted text. Citations use 11 pt subtle text in Times New Roman for Latin characters. With `show_meta: false`, keep both fields and repeat their wording visibly in a nearby text box or shared legend/citation. Reserve enough space for metadata after fitting.
- OMML math stays editable in PowerPoint through `mc:AlternateContent` with `mc:Choice Requires="a14"` and a plain-text fallback. Both modes preserve LaTeX in the notes using their respective `[Equation LaTeX (OMML)]` and `[Equation LaTeX (PNG)]` markers. Use separate equations for unsupported multiline environments.

### Subfigure decomposition and on-figure annotation rule

A 5–7-panel figure must be decomposed when the panels cannot be read at slide size. Crop the key panels via `pdf-extract` or `image.crop` and place them in causal order from left to right. Follow the image in Z-order with a red `callout_box`, a connector to the zoom, and short `annotation` text. Retain axis units and legends on the panels that need them.

Give short slides a mechanism diagram, a three-line table, or a quantitative scaling diagram. Two sparse bullets alone fail the visual review.
