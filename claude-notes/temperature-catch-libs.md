---
name: temperature-catch-libs
description: "builds/_temp_vis.py + _catch_temp_ws_vis.js - thermometers, space braces, degree lines with jumps, digital readouts for CATCH temperature slides and worksheets; capture/click and label-gutter gotchas"
metadata: 
  node_type: memory
  type: reference
  originSessionId: ae5462f6-d235-4517-964a-986316274f3a
  modified: 2026-09-08T04:14:10.574Z
---

Temperature twin of [[mass-scale-catch-libs]] and [[capacity-catch-libs]].
`builds/_temp_vis.py` layers over `_mass_vis.py` (which already held
`thermometer` and `thermo_y`) for python-pptx slides; `_catch_temp_ws_vis.js`
is the PDFKit port for worksheets. Unit built with them:
`build_catch_temperature_unit.py` + `build_catch_temperature_resources.js`
(Term 3 Week 10, 3 sessions).

Python side: `thermo_brace`, `thermo_count`, `thermo_tick_marker`,
`thermo_card`, `digital_readout`, `benchmark_strip`, `temp_line`,
`degree_line` / `degree_jump` / `difference_line`, `weather_card`,
`space_working` (returns the three written lines, not shapes), `steps_strip`.
JS side: same names in camelCase plus `thermoAnswer`, `digitalBlank`,
`blankJumpLine`, `tempCard`, `stepsStrip` (horizontal band) vs `stepsColumn`
(First/Next/Then chips), `answerRule`, `wordBank`.

Gotchas learned the hard way:
- `_mass_vis.thermometer` defaults `unit="degrees C"`, and that caption sits at
  `y - 0.62` - it collides with a `built()` prompt or a band header almost
  every time. Pass `unit=None` and add the unit yourself.
- **`capture` only sees shapes drawn inside its own call.** Handing it a
  pre-drawn `parts["body"]` list gives an empty step and silently loses a
  click, which the deck gate then flags as "N clicks but M CLICK blocks". To
  build an instrument across clicks, call `thermometer` three times with the
  new `body=` / `ticks=` flags: `ticks=False, labels=False` for the bare tube,
  `body=False` for the scale, `body=False, ticks=False, labels=False` with a
  value for the column.
- Six labelled marks is the ceiling on a card-sized thermometer (~1.0 in tall
  in a Your Turn band, ~3.5 in card). Eleven (0 to 50 in fives) is unreadable.
- Space-count numerals live inside ONE gap, so their boxes must be shorter than
  the space they label. On a 3.35 in column, 0-30 in tens gives 0.22 in per
  space - use `box_h=0.22, size=13`. A 0-50 scale halves that and they stack.
- The scale numbers own the strip right of the tube; a brace or a count sits
  past them (`gutter=1.30` py, `LABEL_GUTTER + 12` pt in JS). Left of the tube
  is free for a reading label or the space count.
- A `degree_jump` label hangs 1.30 in / 30 pt ABOVE the axis. Nothing else can
  sit in that band - it is what broke both Session 3 worked panels first try.
- Worksheet minor ticks need lineWidth 1.1 and 7 pt reach; 0.9 and 5 pt are
  invisible at print size.
- `_catch_lib.fluency_practice_slide` gained `dense=True` (six questions fit,
  four is the default grid) and `hint_size` (four hint lines only clear the
  panel border at 12 pt).
- `_catch_frames.session` gained a `fluency_fn` hook plus `div_fluency`, for a
  week whose fluency focus is short division rather than written subtraction.

See [[catch-template-builder]] and [[catch-worksheet-lib]] for the surrounding
machinery, and [[catch-deck-gate]] for the checks.
