---
name: catch-intro-slides-fluency
description: "CATCH \"Introduction to Slides & Fluency\" induction decks (Years 1-2, 3-4, 5-6; 10 sessions) - shared Daily Review halves + per-level fluency modules, grid-book sections slide, cut-out tabs"
metadata:
  node_type: memory
  type: project
  originSessionId: bdfbfe10-ffb6-427e-beb7-8fbb6d57266c
  modified: 2026-12-02T12:02:03.556Z
---

Built 2026-12-02 for next year's first two weeks: 10 sessions of ~5 min Daily Review (CATCH
symbols/routines) + ~5 min Number Fluency (grid-book set-out). Three decks in
`output/CATCH_Intro_Slides_and_Fluency/` (Years 3-4 is the unsuffixed file; "(Years 1-2)",
"(Years 5-6)"), plus `Resources/Grid Book Section Tabs.pdf/.docx`.

- `builds/build_catch_intro_slides_fluency.py [34|12|56|all]`: the Daily Review halves (identical
  in every deck) + assembly; level modules `_intro_fl_34/12/56.py` hold FLUENCY_LABEL,
  CONTENTS_FLUENCY, fluency_1..10 and the maths samples used inside review slides (ROUTINE_2/6,
  SAMPLE_9, your_turn_sample, find-mistakes page, optional hinge_sample). Shared helpers
  (check() incl. "groups of"/"shared between"/"r" remainders, margins(middle=), speedy set-out
  and quiz, tips_slide, book_sections_slide, move_slide) in `_intro_common.py`.
- Slide 2 = teacher set-up of grid-book sections: 5 equal sections (48-page: 9 each + 3 spare;
  64-page: 12 each + 4 spare), colours shared with the tabs (`SECTIONS`).
- Tabs: `builds/build_grid_book_tabs.py` (python-docx L-shaped tables, staggered tabs, converted
  to PDF by LibreOffice). Gotchas: python-docx ignores cell widths unless table.columns[i].width
  is set; the lightning emoji renders as a coloured emoji (invisible on orange) - drawn instead
  (pptx LIGHTNING_BOLT shape, PNG in the docx).
- Speedy Number Facts (renamed from Quick Facts at James's request): answers reveal one COLUMN per
  click (3 clicks) - both `_intro_lib.quick_facts` and `_catch_frames.quick_facts_slide`; answer box
  width grows with the longest answer.
- `_intro_lib.GridBook` items added for Years 1-2: dot, stick (a ten), ring (groups / plates).
- Decisions the panel settled: Mild/Warm/Spicy names everywhere; lesson order taught as CATCH Today
  first; Speedy book set-out = answers only, Q1-15 left half, Q16-30 right half (Years 1-2: no
  middle margin, Q16 starts halfway across), score/30 + time, rule off. Years 5-6: up to 2 digits
  a box in equations, 1 digit a box in algorithms.
- Years 1-2 (10 Dec 2026, teacher request): blank SCRAPBOOKS, not grid books - no grid, no ruled
  margins, no section tabs. `_intro_fl_12.py` sets BOOK="scrapbook", PAPER="blank" (GridBook
  paper="blank" draws a plain page; cells still place items), SECTIONS_SLIDE=False (no slide 2),
  LEGEND_REPLACE (template legend text, hidden + visible), CONTENTS_NOTES. Bookwork = keep work neat
  and organised: next clean page each day, date+title at top, big space, box answers, rub out
  gently; "Check your page" replaces rule-off, Session 4 adds "Which page is neater?". Years 3-4/5-6
  output verified unchanged (markitdown diff) - keep the getattr defaults when editing shared code.
- Fluency follows the fixed CATCH day pattern [[catch-lesson-preferences]].

Years 1-2 v3 (10 Dec 2026): fluency halves are now WHITEBOARD-only (board ready / check board /
tips / which board is neater, paper="whiteboard", Speedy 10 via `I.speedy_ten`); scrapbook stays
for Your Turn (BOOK). Your Turn sample = `F.you_do_three_slides`; lv hooks YOUR_TURN_HOW,
FIND_MISTAKES_SAY. Several builds/ files are CRLF - edit with newline='' to keep endings.
