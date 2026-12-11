---
name: parallel-catch-builds
description: "When Jack runs the same CATCH prompt in two terminals at once, the second build must own separately named files and freeze snapshots of shared libs"
metadata:
  node_type: memory
  type: feedback
  originSessionId: 6b2307e8-bf2a-43d6-b99b-f8cb6df82ae8
  modified: 2026-10-13T10:19:25.988Z
---

Jack sometimes runs the same weekly CATCH prompt in two terminals "in succession"
with a slight change, and asks that the second run save under different file and
folder names so neither overwrites the other (T4 W3 2026 Algebra, 2026-10-13).

**Why:** both runs edit the same repo at the same time; the other terminal was
rewriting `_catch_frames.py` mid-build, which would have changed my slides under me.

**How to apply:**
- Give every owned file a suffix/prefix (`_algb_*.py`, `build_catch_algebra_b_unit.py`,
  `build_catch_algebra_b_resources.js`) and its own output folder (`..._Algebra_B`).
- Snapshot the shared libraries the other run may touch (`_catch_frames.py` ->
  `_algb_frames.py`, `_catch_ws_lib.js` -> `_algb_ws_lib.js`) and import the copies.
  This knowingly forks [[catch-shared-frames]]; note it in the final summary so
  Jack can choose which version to keep.
- Render QA into the scratchpad (`qa_render.py --out <scratch>`), never the shared
  `slidetemp/`, which the other run may `--clean`.

Related: [[algebra-catch-libs]], [[catch-deck-gate]]
