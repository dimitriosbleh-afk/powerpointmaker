---
name: plc-tricky-facts-unit
description: "T4 W3-5 2026 Year 4 PLC focus-group unit on tricky times tables (13 x 15-min sessions + post test); shape, shared-layer additions, open decision"
metadata:
  node_type: memory
  type: project
  originSessionId: f81b2a34-aa7a-4ada-8c13-01ba71d8f245
  modified: 2026-10-25T23:26:38.100Z
---

Built Oct 2026: `builds/manifests/t4_plc_tricky_facts.json` + `builds/t4_plc_s1..s13_*.json` -> `output/Term4_PLC_Focus_Tricky_Times_Tables/`. Target facts 8x8 9x7 8x6 7x9 6x9 8x3 9x9 7x4 6x8 8x9 6x7; SMART goal 80% improve by 18% (= +2 of 11 facts on post test Part A). School has its own pre-test.

Shape per 15-min session (minutes: 15): DR, fluency, LI, launch, I Do (workedExample + splitArray), We Do round (3), hinge choice, You Do split (independent -> Worksheet/Extension; focus group -> Enabler = Supported Worksheet, then HFL Fact Practice Scaffold / Fact Match Cards from S1), exit, closing.

Whole-table fact card sets (x1-x10, `cards` resource, 4 cols, cardH 92) added 26 Oct 2026: Sevens in S1, Eights S2, Nines S4, Sixes S6.

Shared-layer additions made for it: `splitArray` diagram (themes/core/diagrams.js; slides + paper), validator minutes floor 10 (was 20), Teacher Resources slide trims descriptions to fit when many resources.

**Why:** small-group intervention format the validator didn't support.
**How to apply:** reuse this shape for future PLC focus groups; open decision with user: target facts deliberately repeat between slides and sheet recall tables (rule 85 exemption?). Tall splitArrays (9-10 rows) shrink too small in heroVisual frames; use text partial models in We Do. `baseTen` has no paper twin and overflows title cards.
