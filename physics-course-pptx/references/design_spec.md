# JSON and visual system

Set `schema_version` to `"1.0"`. The other deck-level fields and defaults are shown below.

| Field | Values |
| --- | --- |
| `theme` | `white_blue` (default) or `pure_white` |
| `mode` | `concept_bridge` (default), `topic_seminar`, `lab_experiment` |
| `header_style` | `rule` (default), `numbered`, `clean` |
| `allow_image_gen`, `asset_intake_confirmed` | JSON booleans, both default to `false` |
| `meta` | Optional object with `course`, `presenter`, `date` strings |
| `slides` | Non-empty array of slide objects |

Every slide has `layout` and `title` and accepts `subtitle` and `notes`. Keep CJK text in regular boxes and use editable equations for math glyphs. Fill and line colors accept raw `#RRGGBB` or a token from [themes.py](../scripts/themes.py).

| Use | Color tokens |
| --- | --- |
| Slide backgrounds | `canvas`, `section_tint` (both `#FFFFFF` in both themes) |
| Local surfaces | `card_bg`, `panel_tint`, `accent_tint`, `teal_tint`, `badge_bg` |
| Rules and outlines | `card_border`, `rule` |
| Text | `ink`, `body_ink`, `muted`, `white` |
| Accents | `accent`, `secondary`, `teal`, `alert`, `amber` |
| Placeholders | `placeholder_bg`, `placeholder_border` |

`primary`, `tint`, and `bg` alias `accent`, `panel_tint`, and `card_bg`, respectively. `white` always resolves to `#FFFFFF`. Both themes use pure white backgrounds on every layout, hairline structural rules, and sharp rectangular panels. In `white_blue`, use `#2F75C3` blue for structural accents and `#F3F5F8` or `#E8EEFC` for optional local callouts.

| Layout | Additional fields |
| --- | --- |
| `cover` | `context`, `presenter`, `date`, `badge`, `accent_rule` (defaults to true), and optional `highlights` of 2–3 objects with `label` and `detail`. Highlights form a bottom row of top-rule columns. Slide values override corresponding deck metadata. |
| `outline` | `items` of strings or objects with `label` and optional `detail`. Title must contain `提纲` (Chinese) or `Outline` (English, case-insensitive). Omit `目录`, `Contents`, `Table of Contents`, and `Agenda`. |
| `section_divider` | Optional `number` as a positive integer or custom label. |
| `closing` | Optional `takeaway` and `references` as a list of strings. |
| `canvas` | `elements` array, optional `section_tag`, `footer_note`, and `header_style` override. |

The slide is 13.333 × 7.5 inches. Canvas geometry is in inches from the top left. Keep the full element inside x 0.42–12.91 and y 0.98–6.96. Slide titles use 28–32 pt, with 30 pt for canvas, outline, and closing titles and 32 pt for covers and dividers. Hero titles use 20–24 pt bold. Ordinary text uses 12–18 pt, formulas 16–24 pt, and badges 12–13 pt. Citations and legend notes use 12 pt Times New Roman and PingFang SC. All runs carry explicit Latin, East Asian, and complex-script typefaces.

## Core primitives

Rectangular elements use `x`, `y`, `w`, `h`. Lines, arrows, dividers, and dots use the coordinates below.

| `type` | Content and options |
| --- | --- |
| `image` | `path`, `citation`, `legend_note`, optional `source_kind`, `caption`, `fit` (`contain` or `fill`), normalized crop `[x0,y0,x1,y1]`, `meta_align` (`left` or `center`). Height includes figure metadata. Set `show_meta: false` only when the same citation and legend are visible elsewhere on that slide. |
| `placeholder` | `label`, `citation`, `legend_note`, optional `hint`, `caption`, `aspect_ratio` such as `"16:9"`. Height includes figure metadata. |
| `text` | Exactly one of `text`, `bullets`, `numbered`, or `runs`. List entries can be strings or objects with `label` and `text`. Rich runs accept `text`, `size_pt`, `color`, `font`, `bold`, `italic`. The frame also accepts `align`, `valign`, `line_spacing`, `space_after_pt`, `accent_bar` (color), and `role`. Use `hero_title` for the prominent concept title, `citation` for 12 pt serif. |
| `math` | `latex`, optional `size_pt`, `color`, `caption`, `mode` (`omml` default or `png`), `style` (`plain`, `rule_left`, `framed`). |
| `arrow`, `line` | `x1`, `y1`, `x2`, `y2`, optional `color`, `width_pt`, `dashed`, `head` (`end`, `both`, `none`), `label`, `label_size_pt`, `label_color`. |
| `callout_box`, `callout_oval` | Optional `color`, `width_pt`, `dashed`, `label`, `label_size_pt`, `label_color`, `label_pos` (`top`, `bottom`, `left`, `right`). |
| `node` | `text`, optional `subtext`, `shape` (`rect` or `round_rect`), `size_pt`, `fill`, `text_color`, `border_color`. |
| `divider` | `x`, `y`, `length`, optional `orientation` (`h` or `v`), `color`, `width_pt`. |
| `dot` | `cx`, `cy`, optional `diameter`, `color`, `hollow`. |
| `table` | `headers`, `rows`, optional `col_widths` as positive relative weights, `size_pt`, `tinted_header`. Booktabs style uses 1.5 pt top and bottom rules, a 0.75 pt header rule, and 0.5 pt horizontal body rules. The header uses `panel_tint` or `accent_tint` when `tinted_header` is true. |

## Course primitives

Course primitives use `x`, `y`, `w`, and `h`, with a default height for `section_header`. They are editable slide-level shapes named `comp_<index>__<type>__<part>`. Indices start at 1 in element order. The numbered list uses `nlist` in the composite name.

| `type` | Content and options |
| --- | --- |
| `card` | `title`, optional `body`, `bullets`, or `items` (choose one). Also accepts `variant`, `kicker` (12 pt bold), `badge`, `accent`, `accent_color`, `tone`, `title_size_pt`, `body_size_pt`. |
| `equation_card` | `latex`, `symbols` as a string or list of strings, `condition`, optional `title`, `mode`, `size_pt`, `accent_color`, and `tone` (`tint` or `accent_tint`). The 3 pt left accent frames the equation and the measured symbols and conditions strip. Use single-line LaTeX that both OMML and mathtext support. |
| `step_flow` | `steps` of 2–6 objects with `title`, optional `detail`, `record`, `tag`. Optional `orientation` (`h` or `v`) and `accent_color`. |
| `cycle_diagram` | `nodes` of 3–6 objects with `label`, optional `detail`, `role` (`normal`, `accent`, `alert`). Optional `edges` has one label per node in traversal order, with empty strings to skip individual labels. Other fields are `center_label`, `center_sublabel`, `boundary_label`, `direction` (`cw` or `ccw`), required `citation` and `legend_note`. |
| `badge` | `text`, optional `tone` (`neutral`, `accent`, `secondary`, `alert`), `size_pt`. |
| `section_header` | `text`, optional `color` (defaults to `ink`), optional `h` (defaults to 0.36 in). A 14 pt bold label sits above a full-width 0.75 pt ink rule. |
| `numbered_list` | `items` of objects with `title`, optional `detail` and `number`. Numbering starts at 1 and accepts a positive integer or short custom label that fits the 0.28 in circle at 12 pt. Also accepts `accent_color`, `title_size_pt` (default 16), and `body_size_pt` (default 14). |

### Card variants

| `variant` | Treatment |
| --- | --- |
| `boxed` (default) | 0.75 pt border and optional 2.5 pt accent. `accent` accepts `none` (default), `left`, or `top`. |
| `top_rule` | Transparent column with a 2.25 pt top rule. The rule uses `ink` by default and accepts `accent_color`. |
| `callout` | Borderless strip with a 3 pt left bar. Set `accent_color` to `accent`, `amber`, `alert`, or `teal` to match the callout's meaning. |

`tone` accepts `surface`, `tint`, `accent_tint`, and `teal_tint`. `surface` defaults to `card_bg` for a boxed card and `panel_tint` for a callout. `tint` uses `panel_tint`.

Canvas headers and footers sit outside element geometry. Use few accents and meaningful badges. The AI author judges conciseness and visual density by academic clarity and visual balance, without fixed word, character, or card caps. Allow room for body copy, multi-line formula details, and visible figure sources. The verifier checks text overflow and geometric overlap. Split an overfull slide or enlarge the relevant primitive.
