---
name: written-algorithm-libs
description: "builds/_w6as_vis.py + _catch_alg_vis.js - scalable H/T/O column set-out with a two-level rename strip, MAB blocks, bar model and rounding line, for the written addition/subtraction algorithm on CATCH slides and worksheets"
metadata: 
  node_type: memory
  type: reference
  originSessionId: 3afa8230-661c-4cd8-af05-1149f2eaa03e
  modified: 2026-08-19T23:39:30.211Z
---

Reusable machinery for any unit that teaches the vertical algorithm.

**Slides — `builds/_w6as_vis.py`** (python-pptx, 13.333 x 7.5). Every piece takes
`scale=` so the same set-out works full size on an I Do slide, at 0.6 in a
vocabulary card, and at 0.55 inside a `worked_panel`:

- `alg_frame(sl, x, y, heads, top, bottom, op, scale)` — H/T/O headers, a rename
  strip, the two numbers, the operator and the rule. `alg_answer`, `alg_above`,
  `alg_strike`, `alg_column_ring` place the pieces so each gets its own click.
- `alg_set_out(...)` draws a complete static one; `above` accepts `{i: "1"}` or
  `{i: (level, "14")}`.
- **The rename strip has two levels** (`GAP_H = 0.62`, `LEVEL_H = 0.30`). Level 0
  is the first rename; level 1 is the second, for a column renamed twice (452 -
  187). `alg_above_strike` crosses out the level-0 value. Without this a
  double-rename subtraction cannot be drawn honestly.
- `ones_blocks` / `ten_rod` / `block_ring` / `trade_arrow` (MAB), `whole_bar` /
  `part_bars` / `bar_model` / `fact_list`, `round_line`, `estimate_row`,
  `check_row`.
- Generic banners (`answer_banner`, `rule_banner`, `misconception`, `panel`,
  `option_card`) are re-exported from `_frac_vis.py` — they were never
  fraction-specific.

**Worksheets — `builds/_catch_alg_vis.js`** (PDFKit) mirrors the same set-out so
the sheet matches the board. `algFrame(doc, x, y, o)` with `aboveBlank: true`
(dashed rename boxes), `rowBox: true` (light guide boxes in empty digit cells)
and `answer` omitted gives a blank frame students fill in — that guide-box
option is what stops a blank frame reading as dead space. Also `mabOnes`,
`mabRod`, `barModel`, `roundLine`, `stepsStrip`.

**Layout gotchas**

- `division_slide` in `_catch_lib.py` spaces its right-hand explanation lines
  0.78" apart, so each step's `text` must render in **two lines or fewer**
  (~74 chars at size 19 in the 6.30" box) or consecutive steps overlap.
- `step_row`-style chips need >= 0.95" of vertical pitch; three-line
  explanations at 0.80" pitch collide.
- `reteach(...)` prefixes "Optional Reteach: ", so the title itself must stay
  short or it wraps onto the intro line.
- PDF worked panels: `L.workedPanel` inner height is `h - 35`; size the panel
  from `A.algHeight(metrics)`, not by eye, or the green answer row prints over
  the panel border.

Built for [[catch-template-builder]] Week 6 Sessions 3-5; worksheet furniture
comes from [[catch-worksheet-lib]].
