---
name: mass-scale-catch-libs
description: "builds/_mass_vis.py + _catch_mass_ws_vis.js - scale strips with unmarked ticks, kitchen dials, beam balances, packets and benchmark tiles for CATCH mass/measurement slides and worksheets"
metadata: 
  node_type: memory
  type: reference
  originSessionId: 3c33d788-fd4d-48c6-843b-e867bef246c4
  modified: 2026-08-25T03:13:23.124Z
---

Reusable measurement machinery for any CATCH unit about mass, capacity, length or
temperature - anything read off a scaled instrument. Built for Week 8 Term 3 2026
"Measurement: Mass", Sessions 1-5 (`builds/build_catch_mass_unit.py`,
`_mass_common.py`, `_mass_s1.py` ... `_mass_s5.py`).

**Slides - `builds/_mass_vis.py`** (python-pptx, 13.333 x 7.5). Everything returns
its shapes (or a dict of groups) so each piece can take its own click:

- `scale_strip(sl, x, y, w, lo, hi, major, minor=, unit=, pointer=)` - the hero
  visual. Returns `dict(base, minor, pointer)`, so the axis, the unmarked ticks
  and the arrow can each be a separate reveal. `minor=5` puts 4 unmarked ticks in
  every labelled gap, which is exactly the "reading between the marks" case.
- `hops(...)` - skip-counting arrows above a strip, one shape list per hop. Block
  arrows, not arcs: `MSO_SHAPE.ARC` renders as a quarter arc and reads wrong.
- `gap_brace(...)` - a square brace under one gap with its value; call it once per
  gap with "1".."5" to teach counting GAPS rather than marks.
- `dial(sl, cx, cy, r, lo, hi, major, value=, unit=)` - kitchen-scale dial, 0 at
  the lower left sweeping 300 degrees clockwise. Put the unit caption BELOW the
  hub (`cy + r*0.26`); above the hub it collides with the top labels.
- `balance(sl, cx, y, w=, tilt=, left_label=, right_label=, col_h=, base_w=)` -
  beam balance, `tilt` names the side that is DOWN. Occupies `w + 1.20` wide and
  `0.79 + col_h` tall.
- `cubes_row`, `clips_row`, `paperclip`, `packet`, `object_card`,
  `benchmark_tile`, `order_row`, `compare_line`, `sort_box`/`sort_boxes`, `ring`.
- Banners (`answer_banner`, `rule_banner`, `misconception`, `option_card`,
  `panel`) are re-exported from `_frac_vis.py`.

**Worksheets - `builds/_catch_mass_ws_vis.js`** (PDFKit) mirrors the same set,
so the sheet matches the board. Built on `_catch_ws_lib.js` furniture. Adds
`stepsStrip` (auto-heights to the tallest wrapped step) and `answerSlot`.

**Layout gotchas learned the hard way**

- `sl.shapes.add_connector` inherits the template's drop shadow; strip `p:style`
  and set `shadow.inherit = False` or every tick mark smears. `_mass_vis._line`
  does this - use it instead of `add_connector` directly.
- Dial labels need a NARROW box (`labelSize * 3.4`) at radius `0.62r` with ticks
  starting at `0.82r`. A wide centred box lets the horizontal ticks strike
  through the digits, so "100" reads as "400".
- A balance whose beam is too short lets the pans overlap the base: you need
  `arm * cos(tilt) - 0.6 > base_w / 2`. Pass a smaller `base_w` for compact ones.
- `hinge_slide` question text wraps out of the green banner past ~38 characters.
- `division_slide` with 5 steps ends its check line near y 7.0 - fine on a white
  slide, but nothing else can go below the answer.
- On worksheets, content must finish by y 770 or the pushed-down callout bar
  lands on the footer. The build has a separate `guardCallout` for this.

Companion PDFs: `builds/build_catch_mass_resources.js` - 20 sheets (practice /
scaffold / extension / answer key per session). Scaffolds for Sessions 1, 2 and 5
print two-up; Sessions 3 and 4 stay full page because a scale strip needs the
width.

Related: [[catch-template-builder]], [[catch-worksheet-lib]],
[[catch-lesson-preferences]], [[mass-scale-visual-lib]] (the older PptxGenJS
twin, for the non-CATCH theme system).
