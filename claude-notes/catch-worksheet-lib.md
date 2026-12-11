---
name: catch-worksheet-lib
description: "builds/_catch_ws_lib.js + per-unit visual modules - PDFKit worksheet primitives styled to match the CATCH deck (chalkboard header, Mild/Core/Spicy badge, clocks, bar models); pagination, two-up, draw-order and file-lock gotchas"
metadata: 
  node_type: memory
  type: project
  originSessionId: 00fbd618-e71b-4a25-99b4-f639f45443d8
  modified: 2026-08-19T12:39:08.780Z
---

`builds/_catch_ws_lib.js` is the shared CATCH worksheet furniture (header band, CATCH
wordmark, Mild/Core/Spicy badge, boxes, two-up, footer). Per-unit visual modules sit
beside it and require it:
  - `builds/_catch_addsub_vis.js` - number-box frames, the three-row "add to both" set-out,
    the orange constant-difference bar model, First/Next/Then chips
  - `builds/_catch_frac_ws_vis.js` - stacked fraction glyphs, part-bars, 0-1 number
    lines, renaming rows/slots, blank fraction frames (see [[fraction-visual-libs]])
  - time visuals (clocks, day bar, jump lines) live inside `_catch_ws_lib.js` itself
Unit builds: `build_catch_time_resources.js`, `build_catch_w6_addsub_resources.js`.
They exist so the PDFs read as part of the CATCH deck rather than the generic navy
`themes/pdf_helpers.js` house style.

Palette sampled from the rendered deck: chalkboard `#3D4844`, gold rule `#DEC139`,
callout cyan `#00B0F0`, gauge green/yellow/red `#469947 / #FFCD00 / #D8321F`,
answer green `#4E8A3A`, blue `#1F77B4`, light blue `#DCE6F1`.

Design decisions worth reusing:
- Worksheet tier maps 1:1 to the You Do slide's mild/warm/spicy columns:
  Enabling Scaffold = Mild, Practice Sheet = Core/Warm, Extension = Spicy. The header
  badge reuses the slide's gauge dial so students see the same signal on paper.
- Every sheet reproduces that session's `you_do_worked` set-out in a `workedPanel(...)`
  with the same dark "set it out like this" header bar as the slide.
- Enabling scaffolds are two-up (`twoUp` + `cutLine`) because the models are pre-drawn
  and answers are short. Extensions stay full page - problem solving needs the room.

Gotchas:
- **PDFKit auto-paginates.** Any `doc.text()` whose y passes the bottom margin silently
  adds a page (one sheet ballooned to 36 pages). `newDoc` zeroes `page.margins.top/bottom`;
  the build also asserts `doc.bufferedPageRange().count === 1` per file.
- Long labels wrap to one letter per line inside narrow cells. `txt/bold` take
  `nowrap: true` (-> `lineBreak: false`) - use it for anything in a fixed-width slot.
- Two-up bands are `HALF.tops = [30, 440]`, cut at 416. The bottom half must finish by
  ~795 or it collides with the footer at 804.
- Filenames were deliberately left unchanged so the deck's existing `Resources/...`
  hyperlinks keep resolving. Verify with the `.rels` Target scan before renaming.

- **Draw order matters**: fill a bar/rule BEFORE the value boxes that cap it, or the fill
  paints over the box borders.
- Clock numerals need `r*0.62` with ticks stopping at `r*0.855`, or the ticks collide with
  the digits. This is invisible below ~110 dpi - zoom before signing off.
- A locked PDF (teacher has it open in Acrobat) throws EBUSY on Windows. Both unit builds
  catch it, warn, and keep going rather than crashing.

Related: [[catch-template-builder]], [[time-clock-helper]], [[catch-lesson-preferences]]
