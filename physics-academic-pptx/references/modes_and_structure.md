# Talk modes and content structure

Use `cover`, `outline`, and `closing` for the structural slides. The outline title must contain `提纲`. The content modules below all use `canvas`. Choose elements and coordinates around the claim and evidence on each slide.

## Paper reading

Plan for a 10-minute talk and 5 minutes of questions, typically 10–13 slides including the structure. The cover can share the paper title and seminar context.

| Module | Content and possible composition |
| --- | --- |
| 1. 论文基本信息 | Paper title, authors, affiliation, venue, year, and a readable first-page excerpt if useful. A placeholder carries the planned source and legend until the approved asset is available. |
| 2. 核心科学问题 | Name the observable, the bottleneck, and the control parameter. Pair the question with a mechanism sketch or scaling diagram. |
| 3. 研究背景与现状 | Trace the specific prior results that motivate the work. Use cropped literature panels, a timeline, or a three-line comparison of regimes. |
| 4. 关键研究结果 | Decompose multi-panel source figures with `image.crop` or `pdf-extract`. Arrange the evidence in causal reading order. Mark critical regions with red `callout_box`, `arrow`, and `annotation`. |
| 5. 最终科学结论 | Tie the quantitative claims to the measured variables and assumptions. Use a visual summary when a mechanism or regime comparison carries the argument. |
| 6. 学术价值与局限 | Compare with a baseline. Identify where evidence supports the mechanism and where competing interpretations remain possible. |
| 7. 个人思辨与启发 | State one testable extension with a control variable, predicted direction of change, and failure criterion. |

Check that the talk explains what the authors wanted to learn, how they tested it, why that method matters, what the data show, which assumptions connect data to interpretation, and what experiment could resolve the remaining question.

## Research progress

Use the group meeting to answer three questions. What physical system is being studied? Which observable or bottleneck defines progress? What is the next test and its success criterion?

| Stage | Content and possible composition |
| --- | --- |
| Context and prior work | State the physical motivation and the existing measurement limit. Consider a timeline using `divider`, `dot`, and cited panels. |
| Model, apparatus, or algorithm | Use a native `node` / `arrow` diagram for mechanism or signal flow. Put dimensions, control variables, and equations next to the relevant steps. |
| Results and diagnosis | Show trajectories, scaling curves, or comparisons with units and uncertainties. Connect highlighted regions to zoomed views. Use a three-line table for controlled diagnostic comparisons. |
| Next test | Identify the parameter to vary, the baseline to hold fixed, and the precision or acceptance criterion. |

Replace a sparse two-bullet slide with a vector mechanism diagram, a three-line comparison table, or a quantitative scaling diagram whenever that visual can express the physical relationship.
