---
name: catch-lesson-preferences
description: "Jack's standing preferences for CATCH numeracy decks - single-slide click animations instead of duplicate reveal slides, rename not carry, visuals in vocab and hinge reveals"
metadata: 
  node_type: memory
  type: feedback
  originSessionId: c67ac134-7191-4ac4-8228-77fc8aba4d37
  modified: 2026-08-11T22:44:14.784Z
---

Standing feedback given 2026-08-10 on the Week 8 Session 2 CATCH deck. Apply to all future
lessons in this house style unless told otherwise.

- **No duplicate reveal slides.** A question and its answer belong on ONE slide with a
  click-to-reveal animation, not on consecutive slides. This replaces the `withReveal`
  duplicate-pair pattern used by the PptxGenJS theme system.
- **Appear (presetID 1) is the chosen effect** - it survives the trip into Google Slides.
  Jack picked it over fade and over motion effects when offered all three.
- **Worked examples reveal step by step**, one click per step, each step paired with its own
  written instruction on the slide (a Step 1 / Step 2 / Step 3 chip beside the explanation).
  Do not dump a finished worked example on screen.
- **Say "rename", never "carry"** in division and subtraction algorithms, and teach the
  renaming explicitly in place-value language: "1 hundred becomes 10 tens", "1 ten becomes
  10 ones". Show H/T/O column headers over the dividend and flag the rename on screen.
- **Hinge/CFU reveals must include a visual representation**, not just the numeric answer -
  e.g. equal-length gap bars showing why the correct option works and the distractor does not.
- **Vocabulary title slides need a small diagram beside each word**, not the word alone.
- **Concept slides should reveal and build visually** across clicks rather than presenting a
  finished diagram (e.g. bar, then the shift arrows, then the second bar).
- **Teacher scripts must be rewritten whenever a slide changes.** Notes carry a CLICK 1 /
  CLICK 2 block per step plus a closing `ANIMATION: N clicks reveal the steps in order.` line.

Added 2026-08-12:

- **Number Fluency is three slides, not two**: I Do model, whiteboard your-turn, then a THIRD
  slide of several questions for the fluency book. That third slide carries its own worked
  example for students to refer to, the questions get harder one to the next, and each answer
  appears on its own click.
- **Every You Do slide needs a worked example on the slide**, showing exactly the method and
  set-out students are to copy into their books — not just the question sets.
- **Worksheets:** the enabling scaffold must pre-draw the template AND the visual aid AND open
  with a completed worked example. The practice sheet must open with a worked example of the
  set-out, then leave real working space (a dashed working box per question, not one ruled
  line). Keep a question and its answer line on the same page.
- Questions on the sheets must match the Mild / Warm / Spicy sets on the You Do slide -
  Mild maps to the Enabling Scaffold, Warm to the Practice Sheet, Spicy to the Extension.

Implementation lives in [[catch-template-builder]] (`click_reveal`, `capture`, `step_chip`,
`div_frame`/`div_rename`/`rename_flag`, `gap_pair`).

Added 2026-08-19 (full brief kept at docs/catch-lesson-brief.md - point new sessions at it):

- **Strip the template's VC 2.0 slide** and rebuild it with the content descriptors actually
  relevant to the topic, as dot points under the grade-level title in the table, same font/format.
- **Weekly overview cells link to the lesson.** Replace the template's external Drive links with
  internal links to each session's "Lesson N" section-header slide - do not just strip them.
- **Exit Ticket slide uses the whiteboard icon** in every session.
- **Hinge slides end with one more instant reveal: the common misconception** behind one option,
  with a teacher-facing explanation of why students fall for it. Always the last click.
- **Vocabulary: large and centred**, everything inside the table cell walls, nothing overlapping
  or bunched.
- **Every worksheet** (scaffold, practice, extension) needs a worked example, visuals/images,
  First/Next/Then instruction language, large writing space, and content tied to the You Do task.
  Enabling = support + templates + simplified language. Extension = problem solving and reasoning,
  not space-limited.
- **Full COMPANION WORKSHEET SPEC now lives in docs/catch-lesson-brief.md** - four PDFs per
  session, content lifted from the You Do slide (mild/warm/spicy -> scaffold/practice/extension),
  deck visual identity sampled from the rendered deck, drawn PDF visuals not descriptions,
  scaffolds two-up and extensions full page, filenames preserved if the deck links to them, and a
  seven-point hard QA gate (no overlaps, no fused words from string concatenation, one page per
  PDF, nothing past safe bottom, nothing clipped, render every page and look at it, work every
  answer). Treat those gates as blockers, not advice.

Added 2026-12-02 (supersedes the two-slide You Do, the per-part worked examples and the
week-long fluency topic above; full rules in `IMPORTANT/CATCH MATH LESSON PROMPT.md`):

- **Your Turn is ONE slide**: Enabler, Core and Extension tables together, small title so the
  tables are bigger, Extension may be a smaller table. One Core worked example only, one
  First / Next / Then line, answers click in one by one. Frame: `you_do_one_slide` in
  `builds/_catch_frames.py` (old `you_do_parts`/`you_do_extension` kept for delivered units).
- **Number & Algebra questions are mostly equations / number form**, only 1-2 worded problems.
- **Fluency is fixed by session**: S1 add, S2 subtract, S3 multiply, S4 divide, S5 timed
  30-question quick facts (odd weeks add/sub facts, even weeks multiplication facts), students
  record score and time; answers click in one by one.
- **Core Worksheet only for Measurement/Space/Statistics/Probability**; Number & Algebra gets a
  Core Template (formula/algorithm/scaffold) only if needed. Half-page Reading Prompt (map, grid)
  for those strands only if needed. Enabling Scaffold must ramp into the Core task.
- **Our Week slide is always shown**, never hidden/skipped.
