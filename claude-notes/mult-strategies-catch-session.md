---
name: mult-strategies-catch-session
description: "builds/build_catch_mult_strategies.py - one CATCH session teaching Box, Lattice and Vertical 2-digit x 1-digit multiplication (I Do + We Do each, Google Classroom You Do) plus a We Do sheet; reusable lattice() visual"
metadata:
  node_type: memory
  type: project
  originSessionId: 79643d0d-5d53-45de-8726-4cca10c3da85
  modified: 2026-10-28T21:51:42.542Z
---

Built 29 Oct 2026 at the user's request: `output/CATCH_Multiplication_Strategies/` - 15-slide deck + `Resources/Multiplication Strategies We Do Sheet.pdf` (`builds/build_catch_mult_strategies_sheet.js`). Lean single-session shape the user asked for: cover, VC2.0, routine slides, Lesson header, LI/SC, then Box I Do/We Do, Lattice I Do/We Do, Vertical I Do/We Do, one You Do ("Go on Google Classroom, choose a strategy from today and practise." with steps + 34 x 6 worked all three ways). No daily review/hinge/exit ticket - not asked for. Weekly overview slide deleted (single session). Panel signed off in 2 rounds.

Reusable: `lattice(sl, x, y, cell, top, by)` (python-pptx; returns frame + product/answer/renamed helpers; tens above the diagonal, sum from bottom right, read down the left then along the bottom) and its PDFKit twin in the sheet script. Box uses `_va_vis.area_model`, Vertical uses `_va_vis.alg_slide`.

Lessons: in I Do notes put the boards ASK before the SAY line that states the answer; rename labels should restate the step ("48 ones = 4 tens, 8 ones"); use non-breaking spaces so number sentences never wrap mid-sentence. The teacher's Google Classroom questions were Math-Drills 2-digit x 1-digit (Hard) - teaching numbers avoid that sheet's items. Related: [[vertical-algorithms-catch-unit]], [[catch-lesson-preferences]].
