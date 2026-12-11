---
name: maps-grids-catch-unit
description: T4 W6 2026 Y3/4 Space grids/maps CATCH unit - builds/_map_vis.py + _catch_map_ws_vis.js share _map_data.json; answers asserted from the data; label/route z-order gotchas
metadata:
  node_type: memory
  type: project
  originSessionId: 07d8b00d-4921-4cfc-bff5-da04c1151d63
  modified: 2026-11-04T21:59:25.980Z
---

Unit: `output/CATCH_Term4_Week6_Space_Maps_Grids/` (95 slides, 12 PDFs), built Nov 2026 by `builds/build_catch_mapping_unit.py` (+ `_map_common.py`, `_map_s1..4.py`) and `builds/build_catch_mapping_resources.js`. S1 Map it (bird's-eye, landmarks), S2 Grid it (letter then number, spreadsheet), S3 Move it (compass + jumps), S4 review/application (school fair). PLC fluency skipped on the teacher's instruction (no fluency block). No core Practice sheet: the Your Turn slide carries its own map (`you_do_map` frame in `_map_common.py`: map left, three tier bands right).

Reusable: `builds/_map_data.json` holds every map (places as [name, col, row, pictogram, colour], water/oval/board features, optional `compass_cell`); `_map_vis.py` (slides: `grid_map`, `cell_ring`, `column_band`, `row_band`, `path_segments`, `coord_grid`, `mini_grid`, `map_key`, `compass_rose`) and `_catch_map_ws_vis.js` (PDF twin). `ref`/`at`/`walk` work answers out of the data and `walk` raises if a route crosses water, so every printed answer is asserted at build time. Pictograms are rendered once to `assets/map_icons/` by `builds/_map_icons.js`.

Conventions match [[mapping-cat-camp]] (Week 7 CAT): letters across the top, numbers down the side, row 1 at the top, north up, so north makes the row number smaller.

**Gotchas:** routes drawn through cell centres cross the place names, so routes run in a lane near each square's top-left corner, and the names are redrawn on a map-coloured patch on top (`labels_to_front` / `relabel`). Jump counters are drawn after all arrows, or a turn runs a line through them. An in-cell compass collides with the column letters on the top row: put it in an empty middle-row cell, or outside the map. `cell_ring(sl, d, "C1", GREEN)` silently takes GREEN as the row - pass `color=`.

Related: [[catch-shared-frames]], [[catch-worksheet-lib]], [[catch-lesson-preferences]].
