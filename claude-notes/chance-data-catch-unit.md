---
name: chance-data-catch-unit
description: "T4 W9 2026 Y3/4 Chance and Data CATCH unit (_cd_*): chance line, spinners, tally tables, column graphs, pictographs, 2x2 magic-zero multiplication stepper; freeform EMU gotcha"
metadata:
  node_type: memory
  type: project
  originSessionId: bdc25cea-3a6d-416c-9c53-80b053f7366b
  modified: 2026-11-24T22:44:52.062Z
---

Term 4 Week 9 2026, Year 3/4, built 2026-11-25: `output/CATCH_Term4_Week9_Chance_and_Data`
(114 slides, 12 PDFs: scaffold, extension, answer key per session; no practice sheet).
Driver `builds/build_catch_chance_data_unit.py`, sessions `_cd_s1..s4.py`, common `_cd_common.py`,
visuals `_cd_vis.py`, PDFs `build_catch_chance_data_resources.js` + `_catch_cd_ws_vis.js`.

Sequence (teacher confirmed, asked for independent AND dependent in S2): S1 chance words +
ordering, S2 experiments/tally/frequency/variation + independent/dependent, S3 column graph +
many-to-one pictograph, S4 class investigation + fair-game review. Fluency: vertical
multiplication (S1 2x1, S2 2x2 magic zero) then bus stop (S3 no rem, S4 rem).

Reusable in `_cd_vis.py`: `chance_line`/`drop_card`, `spinner` (equal or fractional sectors),
`coin`, `dice`, `bag`, `ratio_bar`, `tally`, `grid_table` (cells revealable, tally cells),
`column_graph` (bars returned per category), `pictograph` (half symbols, key, rows revealable),
`mult_slide`/`mult_practice_slide` (Th H T O, two partial rows, magic zero in purple, renames
at level 0 red / level 1 blue, old rename struck), `money_bar`, `metre_strip`.

Gotchas: python-pptx freeform local coords are stored as ints - build in EMU with scale=1.0 or
every pie slice snaps to whole inches and renders as a square. `column_graph` creates its bars
immediately, so strip their ids from the frame's click step or a shape gets two click blocks.
`rename_flag` in `division_slide` is 3.6" wide: "RENAME: 1 hundred = 10 tens" wraps - use
"1 hundred = 10 tens". `you_do_parts` answers at a_dy 0.44 collide with any question that wraps
to two lines at 13pt - keep Part questions under ~40 characters.

Related: [[catch-shared-frames]], [[catch-deck-gate]], [[worded-problems-catch-unit]]
