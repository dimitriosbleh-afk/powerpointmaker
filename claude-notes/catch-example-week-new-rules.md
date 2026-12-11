---
name: catch-example-week-new-rules
description: "Dec 2026 example week: T4 W9 Chance and Data rebuilt as 5 sessions under the new CATCH rules (_cdx_* overrides, add_fluency, quick_facts_slide, one-slide Your Turn, sheets by strand) so James can decide on next year"
metadata:
  node_type: memory
  type: project
  originSessionId: bdfbfe10-ffb6-427e-beb7-8fbb6d57266c
  modified: 2026-12-02T11:02:44.206Z
---

Built 2026-12-02 at James's request ("example week ... so I can decide if we want to use it next
year"). Output `output/CATCH_Example_Week_Chance_and_Data/` (134 slides + 22 PDFs). The delivered
Week 9 unit (`_cd_*`) was NOT changed.

- `builds/_cdx_common.py` + `_cdx_s1..s4.py` OVERRIDE the delivered `_cd_sN.SESSION_N` dicts
  (fluency, you_do_1/you_do_2=None, header notes via `swap_lines`, launch->five-card organiser);
  `_cdx_s5.py` is a new review/application lesson (fete day). Driver
  `build_catch_example_week_chance_data.py`; PDFs `build_catch_example_week_resources.js`.
- Shared layer added in `_catch_frames.py`: `sub_slide`/`sub_practice_slide` take `op="+"`,
  `add_fluency` (Session 1 addition trio), `quick_facts_slide` / `quick_facts_fluency`
  (Session 5, 30 facts, stopwatch up, 4:00 cap).
- Our Week is five cards (one per session, today marked) - the delivered 3-card organiser left
  S4/S5 with no "Today" card.
- Open decision for James: quick-facts book set-out kept as Q1-15 left half / Q16-30 right half
  to match [[catch-intro-slides-fluency]], although reviewers wanted 3 columns of 10 to mirror
  the slide.

Related: [[chance-data-catch-unit]], [[catch-lesson-preferences]], [[catch-shared-frames]]
