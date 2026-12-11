---
name: catch-deck-gate
description: scripts/check_catch_deck.py - the seven automated gates a built CATCH deck must pass before visual QA
metadata:
  type: reference
---

`python scripts/check_catch_deck.py "output/<UnitFolder>/<deck>.pptx"` runs
every automated gate for a CATCH deck in one go: bounds, fade transition on
every slide, animation targets, click count vs speaker notes, ASCII notes,
Resources/*.pdf link resolution, markitdown. Exits non-zero on any failure.
Verified green on both the Week 8 Mass and Week 9 Capacity decks.

Two XML facts it encodes, both of which cost time to rediscover:
- The template's fade lives inside `mc:AlternateContent`, so a direct
  `find(qn("p:transition"))` on the slide element finds nothing. Search with
  `iter`.
- A click is one `p:cTn` with `nodeType="clickEffect"`. Shapes revealed
  together are `withEffect` siblings and must NOT be counted. Counting
  `p:cond evt="onNext"` gives 1 for every animated slide.

Notes may account for clicks either one block per click ("CLICK 1 - ...") or
with a single range block ("CLICK 1 to 4 - the answers, one at a time") where
the reveals are identical; the gate accepts both.

Passing this is the minimum bar, not delivery. Visual QA via
`scripts/qa_render.py` still follows, and Google Slides / PowerPoint
compatibility is the user's check - report it as pending.
