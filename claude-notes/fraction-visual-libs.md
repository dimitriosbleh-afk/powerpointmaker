---
name: fraction-visual-libs
description: "builds/_frac_vis.py + builds/_catch_frac_ws_vis.js - reusable fraction visuals (bars, walls, 0-1 number lines, renaming arrows, misconception band) for CATCH slides and worksheets; vertical-footprint gotchas"
metadata: 
  node_type: memory
  type: project
  originSessionId: 58809a57-e9bf-413c-8795-8b5ac6de1b48
  modified: 2026-08-19T23:21:16.291Z
---

Fraction pictures for the CATCH house style live in two matched modules, built for the
Week 8 Year 6 fractions unit (`builds/build_catch_w8_fractions_unit.py` +
`build_catch_w8_fractions_resources.js`).

**`builds/_frac_vis.py`** (python-pptx, 13.333 x 7.5 canvas). Import as `V`.
`frac`/`frac_row`/`frac_row_w` (stacked a/b glyphs and mixed rows like
`[(1,2), "+", (1,4), "=", (3,4)]`), `frac_bar` (bar cut into `den` parts, `label_side`
= left/right/bottom), `frac_wall` (returns one shape list per row so each bar gets its
own click), `frac_line` (0-1 line, `labels` dict, `marks` with optional captions),
`rename_pair` (a/b = c/d with x k arrows above and below), `answer_banner`,
`rule_banner`, `misconception` (the red band every hinge closes on), `panel`,
`option_card`, `whole_bracket`.

**`builds/_catch_frac_ws_vis.js`** (PDFKit, beside `_catch_ws_lib.js`). Same vocabulary
on paper: `frac`, `fracRow`, `fracBar`, `labelledBar`, `fracLine`, `fracBlank`
(empty box over box for students to fill), `renameRow` (with arrows),
`renameSlot` (compact: red "x k" caption over `a/b = [ ]/d`, printed denominator),
`answerSlot`, `circlePair`.

**Vertical footprints - the thing that bit repeatedly:**
- `rename_pair` / `renameRow` occupy `0.66 + frac_h(size) + 0.62` inches (or
  `fracH(size) + 34` points) because the x k labels sit outside the glyphs. Budget for
  the whole block, not the glyph. `renameSlot` is `11 + fracH(size)` and is what fits
  in a stacked question column.
- A CATCH hinge slide has 2.04 to 5.50 of usable height once the misconception band is
  placed at y 5.60, h 1.30. A rename block plus a labelled number line does not fit;
  use `frac_row` equivalences instead.
- The `you_do_slide` worked panel gives the draw callback exactly 4.45 x 3.75 inches
  (origin x+0.25, y = panel top + 0.80). Two bars with bottom labels plus a banner is
  the most that fits.
- PDFKit `workedPanel(h)` must be at least `content bottom + 27 + 8` - the callback's
  inner origin is 27pt below the panel top. Underestimating this pushes the last bar
  caption or arrow label onto the next section heading.

Fluency for this unit was decimal division rather than whole-number short division, so
`_catch_lib.division_slide` and `fluency_practice_slide` now take `headers`; pass
`["O", "", "t"]` with a "." digit column, and the renaming flag reads
"1 one becomes 10 tenths".

Related: [[catch-template-builder]], [[catch-worksheet-lib]], [[catch-lesson-preferences]]
