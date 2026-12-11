---
name: capacity-catch-libs
description: builds/_cap_vis.py + _catch_cap_ws_vis.js - measuring-jug visuals (scale, water, braces on one space, tenths bar) for CATCH capacity slides and worksheets; layout gotchas
metadata:
  type: reference
---

Capacity twin of [[mass-scale-catch-libs]]. `builds/_cap_vis.py` layers over
`_mass_vis.py` for python-pptx slides; `builds/_catch_cap_ws_vis.js` is the
PDFKit port for worksheets. Same API shape in both:

`jug(x, y, w, h, hi, major, lo=0, minor=, level=, unit=, label_size=,
level_label=, decimals=, handle=, pointer=)` -> dict(body, scale, minor, water,
pointer). Also `jug_y`, `jug_brace`, `jug_count`, `jug_answer` (JS only),
`bottle/carton/bucket/spoon/cup`, `tenths_bar`, `equals_row`, `order_row`,
`sort_boxes`, `steps_strip` (JS). Colours WATER #BFE3F2, WATER_EDGE #4FA8C8,
GLASS #5A625F.

Gotchas learned the hard way:
- Draw the water BEFORE the glass so the outline sits over its top edge.
- Scale labels live in a 42pt/0.6in gutter to the LEFT of the jug. Anything
  else placed there (a "Container P" letter, a reading chip) collides with them
  - put those above or below the jug instead.
- `jug_brace` and `pointer` share the gutter on the RIGHT. Use one or the
  other on a given jug, never both.
- Numbering spaces with braces needs about 12pt/0.18in per space to stay
  legible, so pick a scale range that gives a tall space (0-600 over a 110pt
  jug, not 0-1000).
- The unit caption hangs BELOW `y + h`. A worked-example panel needs ~46pt of
  slack under the jug or the caption lands on the next heading.

See [[catch-template-builder]] and [[catch-worksheet-lib]] for the surrounding
machinery, and [[catch-deck-gate]] for the checks.
