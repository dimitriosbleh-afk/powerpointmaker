---
name: vertical-algorithms-catch-unit
description: "T4 W4 2026 Y3/4 vertical algorithms CATCH unit (_va_*); reusable alg_slide stepper, MAB/area/extended-multiplication visuals, VTLM 2.0 now a standing requirement in the CATCH prompt"
metadata:
  node_type: memory
  type: project
  originSessionId: 79643d0d-5d53-45de-8726-4cca10c3da85
  modified: 2026-10-20T00:03:47.328Z
---

Term 4 Week 4 2026, Year 3/4, built 2026-10-20: `output/CATCH_Term4_Week4_Number_Vertical_Algorithms`
(114 slides, 16 PDFs). Driver `builds/build_catch_vertical_unit.py`, sessions `_va_s1..s4.py`,
common `_va_common.py`, resources `build_catch_vertical_resources.js`.
Sequence: S1 add (MAB first), S2 subtract + check by adding, S3 2-digit x 1-digit
(array, area model, extended, short), S4 review/application (choose operation, estimate).

Reusable pieces:
- `_va_vis.py`: `alg_slide` (column calc, one click per step with Step chips; +, - or x;
  `astrike` for double renames), `mab` / `flat` / `rod` / `cubes` / `place_mat`,
  `area_model`, `ext_set_out` (partial products), `word_bar`, `move_cards` organiser,
  `routine_strip` ("Line up / Ones first / Rename? / Check it").
- `_catch_va_ws_vis.js` (PDF): compact `frame`, `extFrame`, `divFrame` (with `rem`), `mab`,
  `splitArray`.
- Shared frames gained `a_dx` on `you_do_parts` parts (answer beside a short question) and
  `curriculum_slide(desc_size, col_weights)` for long verbatim descriptor lists.

**VTLM 2.0 is now a standing requirement** in `IMPORTANT/CATCH MATH LESSON PROMPT.md` (section
"Victorian Teaching and Learning Model"), added at the user's request; guides are
`~/Downloads/VTLM_20_guides.zip`.

Review panel caught what self-QA missed: hinge distractors whose number did not match the
error the misconception text described (work each distractor's error forward), a worked
example mixing 96 and 98, and openings running ~17 min. Check distractors arithmetically.

Related: [[algebra-catch-libs]], [[catch-shared-frames]], [[written-algorithm-libs]], [[catch-deck-gate]]

**Session 4 replaced 2026-10-22 (user asked for an open-ended project, not word problems)**: `_va_s4p.py`
"Market Day Project" (driver uses it; old `_va_s4.py` kept). Pairs plan a stall: $200 budget, up to 9 packs,
price list shows "one pack brings in $X" so takings stay 2-digit x 1-digit; zeros-on-top is counted on;
$600 goal per table of 3 pairs (a class goal is too easy). Icons via `builds/make_market_icons.js`
(theme pictograms -> assets/catch/market). Driver `--standalone N` builds one session as its own deck.
Lesson for project sessions: open choices quietly create untaught maths (3-digit x 1, zero renames) -
constrain the choices (per-pack takings, pack caps) rather than the openness.
