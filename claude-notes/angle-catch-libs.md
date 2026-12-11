---
name: angle-catch-libs
description: "builds/_ang_vis.py + _catch_ang_ws_vis.js: angle figures, turn dials, folded right-angle testers, naming ladder and protractors for CATCH angle slides + worksheets; freeform-vs-preset bounds and translucent-tester gotchas"
metadata: 
  node_type: memory
  type: project
  originSessionId: a718fe17-375f-4307-85c0-a5198fe5352d
  modified: 2026-09-08T01:48:33.121Z
---

Built for the Term 4 Week 1 2026 Measurement: Angles unit
(`builds/build_catch_angles_unit.py` + `build_catch_angles_resources.js`,
`_ang_common.py`, `_ang_s1.py` .. `_ang_s4.py`). Reuse for any angle, turn or
2D-shape-corner topic.

**Angle convention, identical in both libraries:** `base` is the direction of
the first arm in degrees anticlockwise from east (0 = right, 90 = up); `size` is
how far the second arm opens anticlockwise from it. Screen y grows downward in
both python-pptx and PDFKit, so `point()` subtracts the sine.

`builds/_ang_vis.py` (python-pptx): `angle_figure`, `sector`, `arc_marker`,
`right_angle_square`, `turn_dial` / `turn_card` / `turn_arrow`,
`right_angle_tester`, `tester_on_angle`, `angle_tile`, `protractor`,
`degree_strip`, `polygon_angles`, `path_grid`, `door_swing`, `tap_handle`,
`sort_box`, `compare_row`. Generic banners are re-exported from `_frac_vis`.

`builds/_catch_ang_ws_vis.js` is the paper twin: `angleFigure`, `angleBox`,
`turnDial` (with a `blank: true` dial for students to draw on), `tester`,
`testerOn`, `nameStrip` (the six-name reference ladder), `protractor`,
`polygon`, `stepsStrip`, `wordBank`, `answerRule`, `clockNoHour`, `drawBox`.

`builds/_catch_angles_core.js` holds the four core practice sheets and the
Session 4 summative assessment (Level 4, VC2M4M04, 6 questions, 21 marks, two
pages) with its marking rubric - a mark scheme, three total-score bands and a
strand-by-strand "what to look for" table. It exports `attach(ctx)`, which hangs
`practice` on each session object and returns the assessment builders, so the
long question data stays out of the resources build script.

**Gotchas, all of which cost time:**

- **Never use the PIE / ARC / BLOCK_ARC presets for a wedge.** A preset carries
  the bounding box of its *whole circle*, so any angle drawn near a slide edge
  fails `check_bounds` even though nothing visible leaves the canvas. `sector`,
  `arc_marker` and `annulus` build freeform paths (`shapes.build_freeform` +
  `add_line_segments`, ~48 segments) so the box is the ink itself. Strip the
  freeform's `p:style` or it inherits the theme drop shadow.
- **`fit_figure` / `figure_bounds`** give the real bounding box of a sweep
  (vertex, both arm tips, and any compass point the sweep passes). Without it a
  reflex angle spills out of the card it is drawn in. `angle_tile` and
  `angleBox` both scale through it.
- **The right-angle tester must be translucent** (`opacity=0.58` /
  `fillOpacity(0.58)`). Drawn opaque it hides an acute angle underneath it, and
  drawn under an obtuse angle it disappears - neither reads. Translucent works
  both ways round: the tester sticks out past a smaller angle and sits inside a
  bigger one.
- **`polygon_angles` picks the interior opening** with a point-in-polygon test
  on the bisector, so the winding order of the points does not matter. A right
  angle gets the square only - an arc drawn over it reads as a smudge. Two
  labelled vertices whose bisectors point at each other (a dart's sharp point
  and its notch) collide; label only one.
- **Protractor numbers need two passes**: lay every pad rectangle down, then
  every number. Pad-then-text per label lets a later pad clip the number beside
  it (120 renders as 20). Below r 1.55in (deck) or 42pt (paper) the scale keeps
  only 0, 90 and 180 - seven numbers cannot clear each other.
- A `turn_dial` with fraction 0 draws the face and start ray only; passing a
  tiny non-zero fraction leaves an ugly arrow stub.
- The green hinge banner holds about **36 characters** on one line. Longer
  titles wrap onto the prompt underneath.
- **`doc.addPage()` restores pdfkit's default 42pt margins**, which `newDoc`
  had zeroed - so page 2 of a multi-page sheet silently auto-paginates the
  moment the footer is drawn. `_catch_ws_lib.js` now exports `newPage(doc)`;
  use it instead of `addPage()` for every sheet that runs past one page.
- **An `angleBox` draws a right-angle square automatically at 90 degrees**,
  which answers the very question a "name this angle" item is asking. Pass
  `square: false` on any set where the answer is the name.
- The hinge misconception band is sized from its own text and pinned to the
  bottom of the slide (`band_y = 7.02 - band_h`), with 17pt body / 19pt heading
  rather than `_frac_vis`'s shipped 15/18 - it is read off a projector. The
  size args on `_frac_vis.misconception` default to the old values so the mass,
  capacity and fraction decks are untouched.
- `L.clock`'s numerals sit at r*0.62 and its minute hand reaches r*0.76, so the
  hand crosses the 12. `clockNoHour` repaints that numeral on a white pad.
- `sub_slide` in `_ang_common.py` fits **at most 5 steps plus the answer**
  (text rows step 0.80in from y 1.62); each step's instruction must stay within
  two lines at 19pt in a 6.10in box.

Related: [[catch-template-builder]], [[catch-worksheet-lib]],
[[catch-lesson-preferences]], [[catch-deck-gate]], [[written-algorithm-libs]]
