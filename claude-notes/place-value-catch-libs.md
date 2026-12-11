---
name: place-value-catch-libs
description: "builds/_pv_vis.py + _catch_pv_ws_vis.js - place-value charts, base-ten blocks, pair dots, tenths/hundredths for CATCH number slides + worksheets; label and pointer gotchas"
metadata: 
  node_type: memory
  type: reference
  originSessionId: a718fe17-375f-4307-85c0-a5198fe5352d
  modified: 2026-09-08T04:20:11.526Z
---

Place-value visual pair, mirroring [[fraction-visual-libs]] and [[written-algorithm-libs]]:

- `builds/_pv_vis.py` (slides) - `pv_chart` (headers may include `"."`), `chart_ring`,
  `block_group` (per-place `per_row` wrapping), `numeral` (digit width `size * 0.0145`,
  group gap only at 5+ digits, returns `xs` so rings land on the right digit), `expander`,
  `rename_row`, `number_line(labels=...)` where a `None` label draws a red blank box,
  `line_pointer`, `pair_dots`, `odd_even_card`, `digit_strip`, `tenths_bar`,
  `hundredths_grid`, `money_row`, `scatter`, `estimate_frame`, `rounding_line`.
- `builds/_catch_pv_ws_vis.js` (PDFKit twins) - same names in camelCase, plus
  `stepsStrip`, `answerRule`, `wordBank`, `drawBox`.

Gotchas found the hard way:

- `V.line_pointer` draws its label at `y - 1.16"`. In a `worked_panel` the draw callback
  starts at `panel_y + 0.80`, so a line placed less than ~1.2" below that puts the label
  on the dark heading tab. Give the line at least `py + 1.20`.
- Do not repeat the panel heading inside `_worked_*`. `you_do_slide` already prints it on
  the tab; a second copy both duplicates and collides.
- `blockGroup` labels must share one baseline (the tallest column), or a short pile of
  ones floats its label halfway up the group.
- `digitStrip` reserves 74pt for the title and starts the digits at `x + 86`, so it needs
  ~175pt of width. At 110pt the digits wrap vertically and spill out of the panel.
- Number-line labels above 9999 need explicit spaced strings (`"10 000"`); the default
  formatter prints `10000`, which contradicts the unit's own numeral rule.

Unit built with these: `output/CATCH_Term4_Week2_Number_PlaceValue` (132 slides, 20 PDFs).
