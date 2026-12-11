---
name: catch-shared-frames
description: builds/_catch_frames.py holds every generic CATCH lesson frame; per-unit modules only carry curriculum tables and thin wrappers
metadata: 
  node_type: memory
  type: project
  originSessionId: a718fe17-375f-4307-85c0-a5198fe5352d
  modified: 2026-09-08T04:20:20.100Z
---

The CATCH lesson frames were extracted out of the first unit module into
`builds/_catch_frames.py`: `curriculum_slide`, `overview_slide`, `link_overview`,
`launch_needs`, `explore_needs`, `built`, `hinge`, `reteach`, `vocab_title`, `vocab_card`,
`reflect_slide`, `review_slide`, `you_do_slide`, `sub_slide`, `sub_practice_slide`,
`fluency`, `session`, plus `BAND` / `band_panel`.

A per-unit module (`_ang_common.py`, `_pv_common.py`) now holds only: `TERM_LINE`,
`UNIT_LINE`, `TOPIC`, `PRACTICE_NAME`, `practice_link`, `CURRICULUM`, `WEEKLY_OVERVIEW`,
the three note blocks, `front_matter`, and a `session` wrapper that injects
`practice_href`.

**Why:** each new week was copying ~750 lines of frame code, so a fix to the misconception
band or the overview table only landed in one unit.

**How to apply:** build a new CATCH week by writing `_<unit>_common.py` + `_<unit>_s1..sN.py`
+ `_<unit>_vis.py` and importing the frames. Never fork `_catch_frames.py`. Companion PDFs
go through `_catch_ws_lib.js` ([[catch-worksheet-lib]]) with a per-unit visual module, and
the built deck must pass [[catch-deck-gate]].

`overview_slide` drops unused columns from the right; `hinge` auto-sizes the misconception
band from the body length (see [[catch-lesson-preferences]] for the 17pt floor the user
asked for).
