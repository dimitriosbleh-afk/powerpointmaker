---
name: camp-cat-assessment-deck
description: "builds/build_catch_camp_cat_deck.py - CATCH deck run alongside the 4-page Camp Mapping CAT (T4 W7 2026); I Do/We Do before each Part on parallel maps; panel's no-leak rules"
metadata:
  node_type: memory
  type: project
  originSessionId: 3df28380-16b5-4bc7-8653-344e556c42ed
  modified: 2026-11-15T21:54:27.732Z
---

`builds/build_catch_camp_cat_deck.py` -> `output/CATCH_Term4_Week7_Camp_Mapping_Assessment/` (30 slides + Resources: the teacher's paper from Downloads, the existing Answer Sheet and Rubric from [[mapping-cat-camp]]). Built 16 Nov 2026. Shape: warm-up, LI/SC, Explore (links paper), how it works, then per Part A-D: I Do, We Do, Your Turn (Part D: I Do only), checklist, reflect. Two sittings, split after Part B, about 70 minutes each.

Practice maps are injected into `M.MAPS` in the script (wombat camp, picnic rug "tarp", "mymap"), not added to `_map_data.json`. Every answer is asserted with `M.check`.

**Why / how to apply (review panel, 3 rounds):** a deck that teaches *during* a common assessment must never pre-teach a paper answer. The panel removed: place names or squares shared with the paper's camp; the same option letter as Q4(a); the map-vs-photo line (the Q4b answer); the square-vs-point contrast (the Q15 answer); any reminder naming one question. It also made two sittings the rule, put the same help/time/recording rules on every Your Turn (record help on the class list, not the Answer Sheet), and added an 80% decision line to every We Do. Open item: the Answer Sheet still says "about 60 minutes, page 4 can be a second sitting".
