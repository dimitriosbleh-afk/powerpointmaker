---
name: catch-template-builder
description: "builds/build_catch_w8s2_subtraction_compensation.py - python-pptx recipe for re-authoring lessons inside the school's Google-Slides \"CATCH\" template (clone-slide helper, icon legend, gotchas)"
metadata: 
  node_type: memory
  type: project
  originSessionId: c67ac134-7191-4ac4-8228-77fc8aba4d37
  modified: 2026-08-18T23:19:39.968Z
---

The Diamond Creek East "CATCH" numeracy deck (`Session N, Week W - Number_ ...pptx`, supplied
by the user from Downloads) is a Google Slides export with bespoke chalkboard chrome. It cannot
be reproduced by the PptxGenJS theme system — lessons are re-authored into it with python-pptx.

**`builds/_catch_lib.py` holds all the shared machinery**; per-unit scripts import it with
`from _catch_lib import *`. Existing units: `build_catch_w8s2_subtraction_compensation.py`
(one session), `build_catch_w5s345_addsub.py` (three sessions) and `build_catch_time_unit.py`
(five sessions, ~148 slides). Multi-session decks are data-driven: one `SESSION_N` config dict
per session plus a generic `session(prs, cfg)` assembler — copy that pattern for any
multi-session ask. The library covers clone/delete/transition, text + drawing helpers, click
animation, generic slide wrappers (`white_slide`, `hinge_slide`, `wedo_slide`, `vocab_card`),
the whole lesson shape (`divider_review`, `needs_launch`, `section_header`, `li_sc_slide`,
`vocab_title_slide`, `you_do_slide`, `fluency_practice_slide`, `division_slide`, `exit_slide`,
`summarise_slide`, `reflect_slide`, `matrix_slide`, `session`), maths visuals (`div_frame`
short division, `gap_pair`, `number_line`, `pv_columns`, `partition_row`, `tenths_bar`), time
visuals (`clock_face`, `digital_box`, `day_bar`, `unit_ladder`), and `finish()` /
`copy_resources()`.

`clock_face(sl, cx, cy, r, hour, minute, marks=..., minute_numbers=...)` draws a full analogue
clock and returns its parts grouped (`face`, `numbers`, `minute_numbers`, `hands`) so any part
can get its own click. Gotcha: two-digit numerals (10, 11, 12 and 15, 20 ...) wrap to stacked
digits unless the label box is wide enough AND `wrap=False` — `textbox()` takes a `wrap` arg
for exactly this.

Assembly of a big unit script is done by `builds/_tu_assemble.py`, which stitches part files in
dependency order (helpers -> lesson content -> configs -> `session`/`build`). Configs reference
helper functions, so helpers must be spliced in ahead of them.

**Method:** load the template, keep front matter (slides 1-7: title, VC2.0, weekly overview,
plus hidden learning-model + icon-legend slides 4-7), `clone_slide()` the design bases, strip
their body shapes with `keep_only()`, re-author content, then delete original slides 8-53.
Clone first and delete last — the bases must still exist while cloning.

**Design bases (template slide numbers):** 8 daily-review divider, 12 fluency divider,
22 lesson section header, 23 LI/SC, 24 vocab title, 27 Launch, 31 green Hinge, 37 Explore,
40 plain white teaching slide, 44 Worked Example / Student Question, 52 Summarise,
53 Review Matrix. Chevrons (Launch/Hinge/Explore/Summarise) are pure vector groups, so they
deep-copy without relationship fixups.

**Gotchas:**
- `clone_slide` must re-add source rels in numeric rId order after touching `notes_slide`
  (layout = rId1, notes = rId2, images/hyperlinks = rId3+) or copied shape XML stops resolving.
- Strip `p:timing` from clones: the template animates shapes the rebuild deletes.
- `slide.shapes.add_shape` inherits a theme drop shadow via `p:style`; `shadow.inherit = False`
  is not enough — remove the `p:style` element. That is what the `add_shape()` helper does.
- Table graphicFrame widths in the export are smaller than the real table, so recompute width
  from `tblGrid` when deleting columns rather than subtracting.
- Canvas is 13.333 x 7.5 in, not the theme system's 10 x 5.625.
- The template's Weekly Overview table carries live Google Drive hyperlinks to the deck it was
  copied from, and its last column is a vertically merged NAPLAN cell with its own fill and
  type size. Split the merge, strip the hyperlinks and copy a normal column's `tcPr` before
  writing a new unit's content, or teachers get stale links to someone else's slides.
- The teacher-notes ASCII rule bites when a slide-face string with a maths symbol is reused in
  the notes. Keep the division sign on the slide and spell it out in the script.

Response icons live in `assets/catch/` (whiteboard, gridbook, teacher, choral, turntalk, thumb,
materials, tick, cross, mild/warm/spicy), extracted from the template's hidden legend slides 5-7.
The "optional slide" icon is rebuilt from ovals plus `icon_teacher.png`.

Added 2026-08-20 (Week 8 fractions unit): `_catch_lib.py` gained
`link_cell_to_slide(cell, source_slide, target_slide)` for internal slide jumps - the
weekly-overview Session headings now link to each "Lesson N" section header instead of
carrying the template's stale Drive links. `division_slide` and
`fluency_practice_slide` take a `headers` list so decimal fluency can show O . t
columns, and `exit_slide` takes `title`, `icon_name` and `question_size` (exit tickets
use the whiteboard icon, and word-problem questions need ~22pt to fit the box).

The overview table's real width comes from `sum(column.width)`, NOT `graphic.width` -
using the graphicFrame width squashes every column to a letter per line. Copy column
1's `tcPr` and first-run `rPr` across the other session columns or their fills and font
sizes stay different.

Jack's preferred session order (from his edits to the Week 7 deck): Lesson N header
FIRST, then Daily Review, Fluency, Launch, LI/SC, Vocab, Explore, I Do, Hinge, We Do,
Hinge, You Do, Exit Ticket, Review & Reflect. No Summarise slide, no Review Matrix.
26 slides per session.

Transitions: the template uses a slow 700ms fade; `set_fade()` applies it to every slide.
Reveals stay as duplicate slide pairs (as in the PptxGenJS lessons), not animations.

Related: [[og-friday-review-template]]
