---
name: dce-model-examples
description: "Dec 2026 DCE Model Example weeks (Grade 2, 3/4, 5/6) built so every planner-review row is Yes; session_dce assembler, Friday Option 1/2, audit script, evidence review docx"
metadata:
  node_type: memory
  type: project
  originSessionId: 82256e20-6d7f-4f64-ae9b-28d29f4bce22
  modified: 2026-12-03T22:01:46.089Z
---

Built 2026-12-03/04 after Jack reviewed three areas' planners (Grade 2, 3/4, 5/6) against the
CATCH prompt, the DCE Numeracy Learning Model (template hidden slide 4) and VTLM 2.0, then asked
for an example week per year level where every review-table row is Yes, plus a new evidence review.
Output: `output/CATCH_DCE_Model_Examples/<grade folder>/` (deck + Resources) and the review docx.

- Driver `builds/build_catch_dce_examples.py [2|34|56|all]`; modules `_dce2*` (Grade 2 four
  operations, Week 9), `_dce34*` (wraps the `_cdx_*` Example Week + `_dce34_s5b` games day),
  `_dce56*` (FDP Week 6; reuses `_cd_s2`/`_cd_s4` multiplication/division fluency). PDFs:
  `build_catch_dce_resources.js` -> `output/_dce_pdf/<grade>/`, copied in by the driver.
- Shared layer added to `_catch_frames.py`: `session_dce` (DCE order: Launch 'I Do' chevron ->
  LI/SC -> hook + Our Week -> vocab -> I Do -> Hinge 1; Explore 'We Do' chevron -> We Do -> Hinge 2;
  Summarise 'You Do' divider -> Your Turn -> `after_you_do` -> exit -> reflect), `stage_chevron`,
  `summarise_divider`, `rotation_slide`, `dce_timing`, `link_paragraph_to_slide`.
- Friday: user chose BOTH options as examples - Option 1 review/apply + rotation (Your Turn, game,
  Teacher Table check-ins), Option 2 games day; overview Lesson Focus cell links each option.
- Grade 2 fluency follows the Years 1-2 intro set-out (sticks/dots, arrays, rings - no vertical
  algorithms), via `_intro_lib.model_slide`.
- `scripts/audit_dce_examples.py` checks all 31 rows x 3 decks and writes evidence JSON.
- Open: Level 5/6 descriptor wording came from VCAA extracts (site would not serve full text) -
  flagged for Jack to verify; Level 7 not quoted (VC2M6N09 used as ceiling).

Related: [[catch-example-week-new-rules]], [[catch-shared-frames]], [[catch-deck-gate]],
[[catch-intro-slides-fluency]]

Outcome (4 Dec 2026): review panel ran 4 rounds; key lessons for any Friday rotation - Your Turn
must be a named station and the rotation slide must come BEFORE the Your Turn slide (else the
teacher clicks through every answer); $5 is a note in Australia; Do Now must change the numbers
of the exit-ticket error; check-in group numbers must match across Do Now, exit sort lines and
both options. Review docx: `output/CATCH_DCE_Model_Examples/DCE Model Examples - Review with
Evidence.docx` (built from the audit JSON by a scratch docx-js script). Open decisions for Jack:
worded-problem lessons vs the "mostly equations" rule; Grade 3/4 delivered hinges cluster on B.

Planning-day walkthroughs (4 Dec 2026): one 9-slide Google Slides deck per area showing Session 1
stage by stage (real slide images, VTLM 2.0 tag per stage, Friday options, how to present).
Built with `builds/build_dce_planning_day.py` + `pd_content.py` (expects g1/g2/g3 image folders
rendered from the decks; LibreOffice skips hidden slides 4-7, so page = slide - 4 past slide 7),
uploaded via Drive create_file (.pptx converted). Copies in
`output/CATCH_DCE_Model_Examples/Planning Day Walkthroughs/`.

Prompt folded in (4 Dec 2026): `IMPORTANT/CATCH MATH LESSON PROMPT.md` now carries every rule
these weeks needed (DCE model section + slide order, dce_timing header notes, two hinges +
Optional Reteach, exit ticket section, Session 5 Option 1/2 in the WEEKLY BRIEF, curriculum
lookup from VCAA/ACARA sites incl. numeracy progressions, audit in Definition of done).
`audit_dce_examples.py --deck <folder>` audits any Sessions 1-5 week. Jack wrote the fluency
sections himself - leave them alone.

Wording + Friday change (10 Dec 2026): stages are I Do / We Do / You Do (Apply) and the check is
CFU (school's "DCE Maths Instructional Model Overview.docx"). `session_dce` runs `dce_relabel`
(skips template slides 8-53, which later sessions still clone by old label) and swaps slide 4's
week picture for a native table (`model_week_table`). Friday is now ONE option only - Challenging
Task / Explicit Review Lesson / Games (blank = Explicit Review), no rotation or teacher group.
The three example decks still have two Friday options + rotation, so audit `dce_friday` FAILS on
them by design until Jack decides whether to rebuild their Session 5.
Vocab slide now grows through the week (`vocab_week`); You Do (Apply) divider pictures each
material (`material_tiles`, pictures from builds/make_catch_material_images.js).

10 Dec 2026 (later): all examples now ONE Friday option each - Grade 2 Games (_dce2_s5b),
Grade 3/4 Explicit Review (_dce34 SESSION_5), Grade 5/6 Challenging Task (_dce56_s5); the second
options are no longer built. Build copies only the PDFs a deck links into Resources. NEW Grade 1
(Discovery 1) week: `_dce1*.py` (Friday = Games), PDFs in build_catch_dce_resources.js `G1`,
output `output/CATCH_DCE_Model_Examples/Grade 1 - Week 9 Four Operations/`; built from Jack's
"NEW Discovery 1 Week 9 Term 4 Maths.pptx" + the Grade 1 planner review (fixes applied). Audit
0 failing for all four. Another session was switching Grade 1 grid books -> scrapbooks at the
same time (Years 1-2 set-out) - check its state before editing _dce1*.

Grade 1 scrapbook (10 Dec 2026): Grade 1 (`_dce1*`, Discovery 1) uses blank scrapbooks like the
Years 1-2 intro deck [[catch-intro-slides-fluency]] - `_dce1.PAPER="blank"`, own `margins()` (date +
title, no margin line), `G2.practice_slide(paper=)`, MATERIALS key "scrapbook", and GRADES["1"]
`replace` / `notes_replace` post-pass for template wording ("Grid Book" -> "Scrapbook").
Grade 2 output verified unchanged. Resources PDFs were not touched.

Blank templates (10 Dec 2026): `builds/make_catch_blank_templates.py` copies the four model decks
into `output/CATCH_DCE_Model_Examples/Blank Templates/` with content stripped (same slide count,
stage prefixes kept, "[ ... ]" placeholders, notes -> "[Teacher notes for this slide]", hidden
slides 4-7 untouched, animations removed). Rerun it after any model deck is rebuilt.

Years 1-2 rules (10 Dec 2026, teachers' decision, now in the CATCH prompt section "Years 1-2
(Year 1 and Year 2)"): ALL fluency on whiteboards (paper="whiteboard", no grid/margin/date/title;
`_dce2.fluency_trio`/`practice_slide`), Speedy = 10 facts (`I.speedy_ten` via
`_dce2.speedy_ten_fn`, 1 click, nothing recorded; `_dce2.quick_facts_fn` stays 30 because
`_dce56` uses it), Your Turn = 3 slides of one easy/medium/hard each (`F.you_do_three_slides`,
3 questions per band). Audit rows c_one_slide / c_screen / c_fluency_three accept these forms.
Years 1 and 2 both use SCRAPBOOKS from the main lesson (I Do on); only fluency says
whiteboard. GRADES["1"]/["2"] `replace` swaps template "Grid Book" wording; resources JS sets
`S.book="scrapbook"` for G1/G2. Intro Years 1-2 deck finished for whiteboards (10 Dec 2026).

Book set-out slides (10 Dec 2026, awaiting Jack's approval): `builds/_book_setout.py`, hooked in
`session_dce` after the You Do (Apply) divider: I Do: Set Out Your Scrapbook/Grid Book (today's
Core questions on the page, from `F.LAST_YOU_DO` recorded by the Your Turn builders), We Do: Set
Up Your Page (+ "A neat page" list), I Do: Gluing In a Sheet (A5 cut / A4 whole-or-trim). Years
1-2 scrapbook: no margin, ruled line at the bottom; Years 3-6 grid book (not the fluency book):
left margin only, rule off. Audit's We Do finder now stops at the divider; blank-template script
keeps these slides whole. If accepted, add to the CATCH prompt for Weeks 1-3 of each term ONLY.
Assumption flagged: grid books are A4 (A4 sheets trimmed, not folded).

Planning-day showcase (10 Dec 2026): 10-slide CATCH-template deck (incl. slide-fix vs VTLM split slide and two Intro Slides & Fluency outline slides; Jack treats CATCH Maths and the DCE model as ONE model) summarising the planner review
+ 2027 fluency scope and sequences + Friday Speedy facts, every slide with a DCE model / VTLM 2.0
strip. `builds/build_planning_day_showcase.py` (clones template slides 1 and 8; header title box
moved to x 4.95 so it clears the CATCH logo), screenshots in `assets/planning_day/`, output
`output/CATCH_DCE_Model_Examples/Planning Day Showcase/`. Scope and sequences live in
`output/CATCH_Intro_Slides_and_Fluency/CATCH_Fluency_Scope_and_Sequence/`.

Folders (10 Dec 2026, Jack's request): output/CATCH_DCE_Model_Examples/ is now one folder per
area - Discovery 1 (Grade 1), Discovery 2 (Grade 2), Challenge 3-6 (Grade 3/4 deck), Enrichment
5-6 (Grade 5/6) - each holding its model deck + Resources, its blank template and a copy of
Maths Planner Review.docx (original kept at the root, with Planning Day Showcase). The build,
blank-template and audit scripts write/read these folders; deck + blank-template files are named by area too (e.g. "Challenge 3-6, Week 9 - ...", "Enrichment 5-6 - CATCH Week Blank Template.pptx").
