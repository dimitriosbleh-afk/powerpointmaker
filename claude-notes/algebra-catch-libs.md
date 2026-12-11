---
name: algebra-catch-libs
description: builds/_alg_vis.py + _catch_algebra_ws_vis.js and the new shared Your Turn / sequence-fluency frames in _catch_frames.py (T4 W3 Algebra unit); the unknown-box glyph gotcha
metadata:
  node_type: memory
  type: project
  originSessionId: e991947e-8942-42a0-b5ef-559fc5c58766
  modified: 2026-10-13T10:27:27.738Z
---

Term 4 Week 3 2026 Year 3/4 Algebra CATCH unit (built 2026-10-13):
`output/CATCH_Term4_Week3_Number_Algebra` (107 slides, 16 PDFs), driver
`builds/build_catch_algebra_unit.py`, sessions `_alg_s1..s4.py`, resources
`build_catch_algebra_resources.js`.

New shared frames in `_catch_frames.py` (reuse for every later CATCH week):
- `you_do_parts` - Your Turn slide 1 per the updated brief: three columns (Part 1 mild + two Core),
  each with First/Next/Then steps, its own worked example, ~3 questions, one click per answer.
- `you_do_extension` - Your Turn slide 2, extension only, own worked example.
- `seq_fluency` / `seq_slide` / `seq_practice_slide` - number-sequence (multiples) fluency trio;
  the rename flag is the skip count crossing a ten (`flag_text` for counting back).

Visuals: `_alg_vis.py` (seq_row, ppw_bar with any part as the unknown, balance, array with split,
equal_bars, option_grid, step_at). PDF twins in `_catch_algebra_ws_vis.js` (eq, qText, ppwBar,
balance, array, equalBars).

VTLM 2.0 pass (2026-10-13, user asked for it after a review against the VTLM 2.0 guides):
`AL.move_cards` + `AL.self_question_strip` make a weekly advance organiser (`organiser(prs, n)`
in `_alg_common.py`, shown after each Launch), `do_now()` adds a spaced retrieval slide of the
week's earlier content, Part 3 worked examples fade (half-finished, then an error to find),
exit tickets carry one find-the-mistake item, hinge notes carry SC CHECK + COLD CALL lines,
I Do notes carry a THINK ALOUD self-questioning block. A new strategy must be modelled in an
I Do before a We Do uses it (split array moved to S3 I Do 3). Reuse this shape for later weeks.

**Gotcha:** Arial draws the empty box (U+25A1) at half a digit's height, so unknowns read as specks.
Slides: `enlarge_boxes(prs)` splits every run holding one and prints it 1.55x (runs with no explicit
size are skipped - keep the box out of template-styled titles). PDFs: `eq()` draws a real square
instead of the glyph; never put the box inside plain `L.txt` paragraphs.

Related: [[catch-shared-frames]], [[catch-lesson-preferences]], [[catch-worksheet-lib]]
