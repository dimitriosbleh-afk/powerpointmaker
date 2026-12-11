---
name: worded-problems-catch-unit
description: "T4 W8 2026 Y3/4 worded problems CATCH unit (_wp_*): read-draw-write-solve-answer routine, problem_slide / two_step_slide builders, rounding fluency trio, map daily review"
metadata:
  node_type: memory
  type: project
  originSessionId: 3fee2b39-370c-4f57-a459-d75706dfdef6
  modified: 2026-11-16T23:49:14.107Z
---

Term 4 Week 8 2026, Year 3/4, built 2026-11-17: `output/CATCH_Term4_Week8_Number_Worded_Problems`
(114 slides, 12 PDFs - scaffold, extension, answer key per session; NO practice sheet, the
Explore slide links the scaffold/extension/key instead). Driver `builds/build_catch_wordprob_unit.py`,
sessions `_wp_s1..s4.py`, common `_wp_common.py`, visuals `_wp_vis.py`, PDFs
`build_catch_wordprob_resources.js`.

Sequence (user said "start" to it): S1 add/subtract via part-part-whole bar (whole vs part missing,
248 + box = 615), S2 equal groups + times as many (2-digit x 1-digit), S3 share vs group (division
bracket, no remainder, check with x), S4 review: choose the operation + two-step problems.
Week 4 ([[vertical-algorithms-catch-unit]]) had already taught the algorithms alone.

Reusable in `_wp_vis.py`: `problem_slide` (bar -> number sentence + empty set-out -> column or
division steps -> answer, one click each), `two_step_slide`, `group_bar`, `groups_unknown`,
`compare_bars` (times as many), `circles`, `mini_div` (any-size division bracket), `mini_cols`,
`round_line` + `round_fluency` trio (rounding has no rename, so the brief's "renaming" fluency
rule was read as "flag the deciding digit"). `_wp_common.map_review` = grid map + 4 click-revealed
questions with cell rings, answers asserted from `_map_data.json`.

Gotchas: `nb()` uses U+2212 minus because LibreOffice breaks lines after a hyphen even beside a
non-breaking space. Two-level renames in `mini_cols` only make sense if level 0 exists - for small
finished set-outs write the final renamed value directly (W4 shorthand). Map compass must sit
top-left (0.62, 2.40) or its W label leaves the slide.

Related: [[catch-shared-frames]], [[catch-deck-gate]], [[maps-grids-catch-unit]], [[shape-catch-libs]]
