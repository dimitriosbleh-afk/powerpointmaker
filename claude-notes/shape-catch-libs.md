---
name: shape-catch-libs
description: "T4 W5 2026 Y3/4 Shape CATCH unit (3 sessions) - builds/_sh_vis.py + _catch_sh_ws_vis.js 3D solids, nets with glue tabs, cubby; full-page net sheets"
metadata:
  node_type: memory
  type: project
  originSessionId: 79643d0d-5d53-45de-8726-4cca10c3da85
  modified: 2026-10-27T00:22:55.346Z
---

Unit: `output/CATCH_Term4_Week5_Space_Shape/` (74 slides, 14 PDFs), built by `builds/build_catch_shape_unit.py` (+ `_sh_common.py`, `_sh_s1..3.py`) and `builds/build_catch_shape_resources.js`. S1 faces/edges/vertices, S2 build from nets (the teacher's requested lesson), S3 cubby-house design project. Brief said "4 sessions" but filled only 3 rows - built 3 (Oct 2026).

Reusable visuals:
- `_sh_vis.py`: oblique-projection solids (`draw_solid`, `SH.box(w,h,d)`, `SOLIDS` incl. cube, rect/tri/pentagonal prism, square/tri pyramid), `edge_lines`, `vertex_dots`, `face_numbers`, curved objects, `draw_net` (cube, cereal-box rect prism 1.4x2.0x0.6, tri prism, square/tri pyramid, open tray, custom cells), `cubby`, `tower`, `cube_stack`. `SH.counts(solid)` returns (F, E, V) - use it to check answers.
- `_catch_sh_ws_vis.js`: PDFKit twin (same SOLIDS, nets with grey glue tabs, `cubeTower`). `bigNet()` in the resources build makes one net per full page with a "Like this" panel.

Gotchas: draw box nets non-square (cereal box) or students read them as cubes; draw the folded object in the same orientation as the net. Panel caught Your Turn / exit items repeating objects already counted in the I Do table and hinges - pick unmodelled solids (tri pyramid, pentagonal/hexagonal prism) for independent items. Session cfg `explore_links` adds extra linked sheets to the Explore slide (see [[catch-shared-frames]]).
