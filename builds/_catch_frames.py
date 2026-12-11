"""
The generic CATCH lesson frames, shared by every unit built on the Diamond Creek
East template.

A per-unit module (`_ang_common.py`, `_pv_common.py`, ...) supplies its own
curriculum table, weekly overview, topic names and per-session content, and
calls into here for everything that is the same every week: the tier bands, the
front-matter rebuild, the teaching-slide frames, the daily-review set, the two
Your Turn slides, the written-subtraction fluency trio and the session
assembler.

Nothing in this module is angle-specific or place-value-specific. Anything that
is belongs in the unit module.
"""

import copy
import os
import re

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

from _catch_lib import (
    B_EXPLORE, B_SUMMARISE, B_VOCAB_TITLE, BLACK, BLUE, CHALK, GREEN, RED, WHITE,
    add_shape, callout, capture, click_note, click_reveal, clone_slide,
    division_slide, divider_fluency, divider_review, exit_slide,
    fluency_practice_slide, hinge_slide, icon, li_sc_slide,
    link_cell_to_slide, needs_launch, notes, one, optional_icon, overview_cell,
    section_header, set_cell, set_para, set_runs, step_chip, textbox,
    white_slide, worked_panel,
)
import _frac_vis as V
import _w6as_vis as A
import _alg_vis as AL

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

LINK_BLUE = RGBColor(0x1B, 0x55, 0xA0)

# The template's overview table ships with a label column, four session columns
# and a merged NAPLAN column.
TEMPLATE_OVERVIEW_COLS = 6

# --------------------------------------------------------------------------------------
# Tier bands - the same three tiers as the gauges and the worksheets
# --------------------------------------------------------------------------------------

BAND = {
    "mild": ("Mild", RGBColor(0x46, 0x99, 0x47), WHITE,
             RGBColor(0xEC, 0xF5, 0xEC)),
    "warm": ("Core", RGBColor(0xFF, 0xCD, 0x00), CHALK,
             RGBColor(0xFF, 0xF8, 0xDE)),
    "spicy": ("Spicy", RGBColor(0xD8, 0x32, 0x1F), WHITE,
              RGBColor(0xFB, 0xEA, 0xE7)),
}


def band_panel(sl, x, y, w, h, tier, label, blurb=None, draw=None, lines=None,
               line_size=18, head_h=0.50, show_tier=True):
    """A green / yellow / red question panel for a Your Turn slide.

    `draw(sl, x, y, w, h)` is handed the body area under the header strip, so a
    band can hold drawn angles rather than only text.
    """
    name, colour, ink, tint = BAND[tier]
    made = [V.panel(sl, x, y, w, h, fill=tint, line=colour, line_w=1.5)]

    head = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, head_h)
    head.fill.solid()
    head.fill.fore_color.rgb = colour
    head.line.fill.background()
    made.append(head)
    # The gauge icons are roughly twice as wide as they are tall, and `icon`
    # scales on height, so the label has to start clear of the full width.
    icon(sl, tier, x + 0.10, y + 0.06, head_h - 0.12)
    made.append(textbox(sl, x + 1.02, y, 2.45, head_h,
                        "%s  -  %s" % (name, label) if show_tier else label,
                        size=19, bold=True,
                        color=ink, anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    if blurb:
        made.append(textbox(sl, x + 3.55, y, w - 3.70, head_h, blurb, size=14,
                            color=ink, align=PP_ALIGN.RIGHT,
                            anchor=MSO_ANCHOR.MIDDLE, wrap=False))

    body_y = y + head_h + 0.10
    body_h = h - head_h - 0.18
    if lines:
        made.append(textbox(sl, x + 0.18, body_y, w - 0.36, body_h, lines,
                            size=line_size, color=BLACK, space_after=6))
    if draw:
        made += list(draw(sl, x + 0.18, body_y, w - 0.36, body_h) or [])
    return made



# --------------------------------------------------------------------------------------
# Front matter
# --------------------------------------------------------------------------------------

def _bullet_cell(cell, lines, size, bold=False, donor=None):
    """Rewrite a curriculum cell as dot points, keeping the template's run format.

    A cell that was just un-merged has no runs at all, so it has no format to
    reuse and would print left-aligned and upright next to its italic centred
    neighbours. `donor` supplies (pPr, rPr) taken from a cell that does.
    """
    tf = cell.text_frame
    tf.word_wrap = True
    first = tf.paragraphs[0]
    rpr = copy.deepcopy(first.runs[0]._r.get_or_add_rPr()) if first.runs else None
    ppr = copy.deepcopy(first._p.get_or_add_pPr())
    if donor is not None:
        donor_ppr, donor_rpr = donor
        if rpr is None and donor_rpr is not None:
            rpr = copy.deepcopy(donor_rpr)
        if not first.runs and donor_ppr is not None:
            ppr = copy.deepcopy(donor_ppr)

    for extra in list(tf.paragraphs)[1:]:
        extra._p.getparent().remove(extra._p)
    for run in list(first.runs):
        run._r.getparent().remove(run._r)

    for i, line in enumerate(lines):
        para = first if i == 0 else tf.add_paragraph()
        if i > 0:
            para._p.insert(0, copy.deepcopy(ppr))
        para.space_after = Pt(4)
        run = para.add_run()
        run.text = "-  " + line
        if rpr is not None:
            run._r.insert(0, copy.deepcopy(rpr))
        run.font.size = Pt(size)
        run.font.bold = bold
    return cell


def curriculum_slide(prs, curriculum, note_lines, desc_size=10, col_weights=None):
    """Strip the template's own VC2.0 table and write this unit's descriptors.

    `curriculum` is a list of (level title, [descriptors], [I can progressions]),
    one entry per column, left to right. A week with many descriptors per level
    passes a smaller `desc_size` so the verbatim text stays inside the table,
    and `col_weights` to give the wordier levels wider columns.
    """
    slide = prs.slides[1]
    table = next(shape for shape in slide.shapes if shape.has_table).table

    # The progression row merges the Level 4 and Level 5 cells, which would
    # swallow the Level 5 column. Split every merge before writing.
    for row in range(len(table.rows)):
        for col in range(len(table.columns)):
            cell = table.cell(row, col)
            if cell.is_merge_origin:
                cell.split()

    # A split cell keeps the merged cell's paragraph format, so copy column 0's
    # across or Level 5 prints left-aligned and upright while the rest are
    # centred italics.
    for row in range(len(table.rows)):
        donor = table.cell(row, 0).text_frame.paragraphs[0]
        donor_ppr = copy.deepcopy(donor._p.get_or_add_pPr())
        donor_rpr = (copy.deepcopy(donor.runs[0]._r.get_or_add_rPr())
                     if donor.runs else None)
        for col in range(1, len(table.columns)):
            para = table.cell(row, col).text_frame.paragraphs[0]
            old_ppr = para._p.find(qn("a:pPr"))
            if old_ppr is not None:
                para._p.remove(old_ppr)
            para._p.insert(0, copy.deepcopy(donor_ppr))
            if donor_rpr is not None and para.runs:
                element = para.runs[0]._r
                old_rpr = element.find(qn("a:rPr"))
                if old_rpr is not None:
                    element.remove(old_rpr)
                element.insert(0, copy.deepcopy(donor_rpr))

    donors = []
    for row in range(len(table.rows)):
        para = table.cell(row, 0).text_frame.paragraphs[0]
        donors.append((copy.deepcopy(para._p.get_or_add_pPr()),
                       copy.deepcopy(para.runs[0]._r.get_or_add_rPr())
                       if para.runs else None))

    if col_weights:
        total = sum(column.width for column in table.columns)
        for column, weight in zip(table.columns, col_weights):
            column.width = int(total * weight / float(sum(col_weights)))

    for col, (level, descriptors, progressions) in enumerate(curriculum):
        set_cell(table.cell(0, col), level)
        _bullet_cell(table.cell(1, col), descriptors, desc_size, donor=donors[1])
        _bullet_cell(table.cell(2, col), progressions, 9, donor=donors[2])

    notes(slide, "\n".join(note_lines))
    return slide


def overview_slide(prs, rows, sessions, note_lines, focus_row_height=1.15):
    """Rebuild the weekly overview from this unit's own content.

    The template's table is built for four sessions plus a merged NAPLAN column.
    Columns are dropped from the right until the label column plus `sessions`
    remain, then all of them are widened to fill the same space. The real table
    width comes from the column grid, NOT from graphic.width - the exported
    graphicFrame is narrower than the table it holds.
    """
    slide = prs.slides[2]
    graphic = next(shape for shape in slide.shapes if shape.has_table)
    table = graphic.table

    for row in range(len(table.rows)):
        for col in range(len(table.columns)):
            cell = table.cell(row, col)
            if cell.is_merge_origin:
                cell.split()

    donor_tc = [copy.deepcopy(table.cell(r, 1)._tc.tcPr)
                for r in range(len(table.rows))]
    donor_rpr = []
    for r in range(len(table.rows)):
        para = table.cell(r, 1).text_frame.paragraphs[0]
        rpr = (copy.deepcopy(para.runs[0]._r.get_or_add_rPr())
               if para.runs else None)
        if rpr is not None:
            # The template's RESOURCES cells link out to the deck it was copied
            # from. Carry the size and weight across, never the stale link.
            for link in rpr.findall(qn("a:hlinkClick")):
                rpr.remove(link)
        donor_rpr.append(rpr)

    total = sum(column.width for column in table.columns)
    grid = table._tbl.tblGrid
    for index in range(TEMPLATE_OVERVIEW_COLS - 1, sessions, -1):
        grid.remove(grid[index])
        for row in table._tbl.tr_lst:
            row.remove(row.tc_lst[index])

    label_w = int(total * (0.16 if sessions <= 4 else 0.13))
    each = int((total - label_w) / sessions)
    table.columns[0].width = label_w
    for column in list(table.columns)[1:]:
        column.width = each
    graphic.width = label_w + each * sessions
    table.rows[3].height = Inches(focus_row_height)

    for r, row in enumerate(rows):
        for c, text in enumerate(row):
            overview_cell(table.cell(r, c), text)

    for r in range(len(table.rows)):
        for c in range(2, sessions + 1):
            target = table.cell(r, c)
            if donor_tc[r] is not None:
                existing = target._tc.tcPr
                if existing is not None:
                    target._tc.remove(existing)
                target._tc.append(copy.deepcopy(donor_tc[r]))
            if donor_rpr[r] is None:
                continue
            for para in target.text_frame.paragraphs:
                for run in para.runs:
                    element = run._r
                    old = element.find(qn("a:rPr"))
                    if old is not None:
                        element.remove(old)
                    element.insert(0, copy.deepcopy(donor_rpr[r]))

    for r in range(1, len(table.rows)):
        for c in range(1, sessions + 1):
            for para in table.cell(r, c).text_frame.paragraphs:
                for run in para.runs:
                    run.font.underline = False
                    run.font.color.rgb = BLACK
                    run.font.size = Pt(11)

    notes(slide, "\n".join(note_lines))
    return slide


def link_overview(prs, header_slides):
    """Point each Session cell at that session's Lesson N header slide.

    Only the template's own first column carried link styling, so the other
    headings would read as plain text while behaving as links. Style all four the
    same once they are wired up.
    """
    slide = prs.slides[2]
    table = next(shape for shape in slide.shapes if shape.has_table).table
    for index, target in enumerate(header_slides):
        cell = table.cell(0, index + 1)
        link_cell_to_slide(cell, slide, target)
        for para in cell.text_frame.paragraphs:
            for run in para.runs:
                run.font.underline = True
                run.font.color.rgb = LINK_BLUE


# --------------------------------------------------------------------------------------
# Shared slide frames
# --------------------------------------------------------------------------------------

def launch_needs(prs, title, materials, note_lines, icon_name="materials"):
    """The Launch 'you will need' slide, with the template's blank third column
    filled in with the hands-on materials this session needs."""
    sl = needs_launch(prs, title, note_lines)
    table = next(shape for shape in sl.shapes if shape.has_table).table

    donor = table.cell(0, 1).text_frame.paragraphs[0]
    donor_rpr = (copy.deepcopy(donor.runs[0]._r.get_or_add_rPr())
                 if donor.runs else None)
    head = table.cell(0, 2)
    head.vertical_anchor = table.cell(0, 1).vertical_anchor
    set_cell(head, "Materials")
    para = head.text_frame.paragraphs[0]
    para.alignment = donor.alignment
    if donor_rpr is not None and para.runs:
        element = para.runs[0]._r
        old = element.find(qn("a:rPr"))
        if old is not None:
            element.remove(old)
        element.insert(0, copy.deepcopy(donor_rpr))

    # The third column's cell runs y 5.10 to 7.06; keep both pieces inside it.
    textbox(sl, 8.85, 5.20, 4.05, 0.58, materials, size=14, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)
    icon(sl, icon_name, 10.35, 5.85, 1.05)
    return sl


def explore_needs(prs, title, href, note_lines, label="Practice Sheet",
                  extra_links=()):
    """The Explore 'you will need' slide, with its third column linked to the
    sheet a teacher would print for this session. `extra_links` adds more
    (label, href) lines under it, each its own link."""
    sl = clone_slide(prs, B_EXPLORE)
    set_runs(one(sl, "1409"), title)
    for shape in sl.shapes:
        if shape.has_table:
            cell = shape.table.cell(1, 2)
            set_cell(cell, label)
            first = cell.text_frame.paragraphs[0]
            run = first.runs[0]
            run.hyperlink.address = href
            for extra_label, extra_href in extra_links:
                para = copy.deepcopy(first._p)
                first._p.getparent().append(para)
                new = cell.text_frame.paragraphs[-1]
                new.runs[0].text = extra_label
                new.runs[0].hyperlink.address = extra_href
    notes(sl, "\n".join(note_lines))
    return sl


def built(prs, title, icon_name, draw, note_lines, prompt=None, extra_icons=(),
          prompt_size=21):
    """A white teaching slide that builds across clicks.

    draw(sl) returns a list of click steps (each a list of shapes). Used for Daily
    Review, Launch, I Do and We Do alike.
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    for index, name in enumerate(extra_icons):
        icon(sl, name, 10.75 - index * 1.15, 0.20, 1.05)
    if prompt:
        textbox(sl, 0.95, 1.50, 10.85, 0.52, prompt, size=prompt_size, bold=True,
                color=CHALK)
    steps = draw(sl)
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(len(steps))]))
    return sl


def hinge(prs, question, prompt, draw, misc_heading, misc_body, note_lines,
          icon_name="whiteboard"):
    """Hinge / CFU frame.

    draw(sl) returns the click steps that build the visual answer. One more click
    is appended: the common misconception behind the wrong option.
    """
    sl = hinge_slide(prs, question, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.95, 1.56, 11.15, 0.52, prompt, size=20, color=BLACK)
    steps = draw(sl)

    # The band is sized to its own text and pinned to the bottom of the slide,
    # so a longer explanation grows upward instead of spilling over the footer.
    # Body type is 17pt here rather than the shared default of 15 - this is read
    # off a projector from the back of the room.
    per_line = 88
    lines = max(1, -(-len(misc_body) // per_line))
    band_h = min(0.70 + lines * 0.30, 1.60)
    band_y = 7.02 - band_h
    steps.append(capture(sl, lambda: V.misconception(
        sl, 0.95, band_y, 11.45, misc_heading, misc_body, h=band_h, size=17,
        head_size=19)))
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + [
        "",
        "CLICK %d - the common misconception, and why students fall for it."
        % len(steps),
        "",
        click_note(len(steps)),
    ]))
    return sl


def reteach(prs, title, intro, draw, note_lines):
    """Optional re-teach slide: orange optional icon, no animation.

    Pitched at the Level 2 descriptor - the same task with the model already
    drawn - so a student who missed the check has somewhere to stand.
    """
    sl = white_slide(prs, "Optional Reteach: " + title)
    optional_icon(sl, 11.95, 0.18, 1.05)
    if intro:
        textbox(sl, 0.95, 1.52, 10.80, 0.52, intro, size=21, bold=True, color=CHALK)
    draw(sl)
    notes(sl, "\n".join(note_lines + [
        "",
        "TEACHER NOTES:",
        "Optional. Skip this slide if about 80 percent or more were correct on the",
        "check just before it.",
    ]))
    return sl


def vocab_title(prs, word_a, word_b, draw_a, draw_b, note_lines):
    """Two vocabulary words, large and centred, each with a diagram in its own cell.

    draw_x(sl, cx, cy, cw, ch) is handed the centre x and the top-left of the
    diagram cell so nothing can spill over a border.
    """
    sl = clone_slide(prs, B_VOCAB_TITLE)
    graphic = next(shape for shape in sl.shapes if shape.has_table)
    table = graphic.table

    grid = table._tbl.tblGrid
    for index in (3, 2):
        grid.remove(grid[index])
        for row in table._tbl.tr_lst:
            row.remove(row.tc_lst[index])

    col_w, word_h, cell_h = 4.55, 1.15, 2.60
    for column in table.columns:
        column.width = Inches(col_w)
    table.rows[0].height = Inches(word_h)
    table.rows[1].height = Inches(cell_h)
    graphic.width = Inches(col_w * 2)
    graphic.height = Inches(word_h + cell_h)
    graphic.left = Inches((13.333 - col_w * 2) / 2.0)
    graphic.top = Inches(2.62)

    for col, word in enumerate((word_a, word_b)):
        cell = table.cell(0, col)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        set_cell(cell, word, size=32, bold=True)
        cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        table.cell(1, col).vertical_anchor = MSO_ANCHOR.MIDDLE

    left = graphic.left / 914400.0
    diagram_top = graphic.top / 914400.0 + word_h
    for col, draw in enumerate((draw_a, draw_b)):
        draw(sl, left + col * col_w + col_w / 2.0, diagram_top, col_w, cell_h)

    notes(sl, "\n".join(note_lines))
    return sl


# --- Progressive vocabulary: the week's words so far, one card per session ---------------

VOCAB_PALE = RGBColor(0xDC, 0xE6, 0xF1)
VOCAB_GREY = RGBColor(0x8A, 0x8A, 0x8A)


def _fit_diagram(sl, draw, x, y, w, h):
    """Draw a vocabulary diagram at its normal size, then shrink it into the
    box. Returns its caption text (the wide line under the picture), which is
    removed so the caller can set it at a readable size."""
    cw, ch, ox, oy = 4.55, 2.60, 4.0, 2.0
    made = capture(sl, lambda: draw(sl, ox + cw / 2.0, oy, cw, ch))
    caption = ""
    for shape in list(made):
        if (shape.has_text_frame and shape.width >= Inches(3.5)
                and shape.top >= Inches(oy + 1.45) and shape.text_frame.text.strip()):
            caption = shape.text_frame.text.strip()
            shape._element.getparent().remove(shape._element)
            made.remove(shape)
    # A lone sum sits in a box far wider than its text: trim it so the text
    # itself, not the empty box, fills the space.
    if len(made) == 1 and made[0].has_text_frame:
        box = made[0]
        run = box.text_frame.paragraphs[0].runs[0]
        need = Inches(0.15 + len(run.text) * run.font.size.pt * 0.62 / 72.0)
        if need < box.width:
            box.left += (box.width - need) // 2
            box.width = need
    left = min(s.left for s in made)
    top = min(s.top for s in made)
    full_w = max(s.left + s.width for s in made) - left
    full_h = max(s.top + s.height for s in made) - top
    scale = min(Inches(w) / float(full_w), Inches(h) / float(full_h), 1.35)
    dx = Inches(x) + (Inches(w) - full_w * scale) / 2.0
    dy = Inches(y) + (Inches(h) - full_h * scale) / 2.0
    for shape in made:
        sx, sy, sw, sh = shape.left, shape.top, shape.width, shape.height
        shape.left = int(dx + (sx - left) * scale)
        shape.top = int(dy + (sy - top) * scale)
        shape.width, shape.height = int(sw * scale), int(sh * scale)
        for el in shape._element.iter(qn("a:rPr"), qn("a:endParaRPr")):
            if el.get("sz"):
                el.set("sz", str(max(100, int(int(el.get("sz")) * scale))))
        for el in shape._element.iter(qn("a:ln")):
            if el.get("w"):
                el.set("w", str(int(int(el.get("w")) * scale)))
    return caption


def _vocab_word(sl, x, y, w, h, word, draw, big):
    word_h, cap_h = (0.52, 0.42) if big else (0.36, 0.40)
    textbox(sl, x, y, w, word_h, word,
            size=(24 if len(word) * 0.21 < w else 20) if big else 17, bold=True,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    caption = _fit_diagram(sl, draw, x + 0.08, y + word_h + 0.04, w - 0.16,
                           h - word_h - cap_h - 0.12)
    if caption:
        textbox(sl, x, y + h - cap_h, w, cap_h, caption, size=15 if big else 12,
                bold=True, color=BLUE, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)


def _learned(topic):
    """The lesson topic as a student line: 'Option 1: ' is a teacher label."""
    return topic.split(": ", 1)[1] if topic.startswith("Option ") else topic


def vocab_week(prs, cfg):
    """'CATCH this vocabulary', laid out like Our Week: one card per session so
    far with that session's words and pictures. It grows each session and never
    shows a later session's words. The strips say what was learned last session
    and what is learned this session; one click reveals this session's part.

    The week's words collect on `prs` as the sessions are built in order. A
    second option of the same lesson (both are "Lesson 5") replaces the first.
    A word already met this week is not repeated: its picture gets a blue box.
    """
    label = cfg["lesson_label"]
    week = [s for s in getattr(prs, "catch_vocab", []) if s["label"] != label]
    met = [word for s in week for word, _ in s["words"]]
    today = [(cfg["word_a"], cfg["mini_a"]), (cfg["word_b"], cfg["mini_b"])]
    new = [pair for pair in today if pair[0] not in met]
    again = [word for word, _ in today if word in met]
    last = week[-1] if week else None

    sl = clone_slide(prs, B_VOCAB_TITLE)
    graphic = next(shape for shape in sl.shapes if shape.has_table)
    graphic._element.getparent().remove(graphic._element)

    x0, full, gap, top, height = 0.55, 12.20, 0.15, 3.12, 3.98
    learned = _learned(cfg["topic"])
    half = (full - gap) / 2.0

    def strip(x, w, head, text, fill):
        box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, 2.14, w, 0.84)
        box.fill.solid()
        box.fill.fore_color.rgb = fill
        box.line.fill.background()
        textbox(sl, x + 0.12, 2.18, w - 0.24, 0.32, head, size=15, bold=True,
                color=WHITE, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.12, 2.50, w - 0.24, 0.44, text,
                size=20 if len(text) <= 37 else 16 if len(text) <= 46 else 14, bold=True, color=WHITE,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    def card(x, w, tag, now):
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, top, w, height)
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE if now else VOCAB_PALE
        box.line.color.rgb = BLUE if now else VOCAB_GREY
        box.line.width = Pt(3.0 if now else 1.25)
        textbox(sl, x, top + 0.08, w, 0.34, tag, size=16, bold=True,
                color=BLUE if now else CHALK, align=PP_ALIGN.CENTER)

    def words(x, w, pairs, big):
        """Side by side on a wide card, stacked on a narrow one."""
        y, h = top + 0.46, height - 0.54
        if w >= 4.6:
            slot = w / len(pairs)
            boxes = [(x + i * slot + 0.08, y, slot - 0.16, h)
                     for i in range(len(pairs))]
        else:
            slot = h / len(pairs)
            boxes = [(x + 0.08, y + i * slot, w - 0.16, slot - 0.04)
                     for i in range(len(pairs))]
        for (word, draw), (bx, by, bw, bh) in zip(pairs, boxes):
            _vocab_word(sl, bx, by, bw, bh, word, draw, big)
        return boxes

    past_w = 2.30 if new else min(3.60, (full - gap * (len(week) - 1)) / len(week))
    used = len(week) * past_w + max(0, len(week) - 1) * gap
    now_w = min(8.40, full - used - (gap if week else 0)) if new else 0
    x = x0 + (full - used - (now_w + (gap if week else 0) if new else 0)) / 2.0
    where = {}
    for entry in week:
        card(x, past_w, "Last session" if entry is last
             else entry["label"].replace("Lesson", "Session"), False)
        for (word, _), box in zip(entry["words"],
                                  words(x, past_w, entry["words"], False)):
            where[word] = box
        x += past_w + gap
    if last:
        strip(x0, half, "Last session we learned", _learned(last["topic"]), GREEN)

    def reveal():
        if last:
            strip(x0 + half + gap, half, "This session we learn", learned, BLUE)
        else:
            strip(x0 + full / 4.0, full / 2.0, "This session we learn", learned, BLUE)
        if new:
            card(x, now_w, "This session", True)
            words(x, now_w, new, now_w >= 4.6)
        for word in again:
            bx, by, bw, bh = where[word]
            V.panel(sl, bx, by, bw, bh, line=BLUE, line_w=3.0)

    click_reveal(sl, [capture(sl, reveal)])

    lines = []
    if last:
        lines += [
            "START (before the click):",
            "- Last session we learned: %s." % _learned(last["topic"]),
            "- Read last session's words with me: %s."
            % ", ".join(word for word, _ in last["words"] ),
            "  Everyone, together, on three.",
            "",
        ]
    lines += ["CLICK 1 - this session's learning%s: %s."
              % (" and new words" if new else "; blue boxes mark the words we use again",
                 ", ".join(word for word, _ in today)), ""]
    notes(sl, "\n".join(lines + list(cfg["vocab_title_notes"]) + ["", click_note(1)]))

    if new:
        week = week + [dict(label=label, topic=cfg["topic"], words=new)]
    prs.catch_vocab = week
    return sl


def vocab_card(prs, word, definition, example_lines, nonexample_lines,
               example_draw=None, nonexample_draw=None, note_lines=None):
    """Word, plain definition, then a drawn example and non-example side by side."""
    sl = white_slide(prs, word, icon_name="choral")
    textbox(sl, 0.80, 1.50, 11.60, 0.62, definition, size=22, color=BLACK)

    for x0, heading in ((0.80, "Example"), (6.90, "Non-example")):
        box = V.panel(sl, x0, 2.32, 5.60, 3.55)
        textbox(sl, x0 + 0.15, 2.44, 4.60, 0.42, heading, size=19, bold=True,
                color=CHALK)

    if example_draw:
        example_draw(sl, 0.95, 2.96, 5.30, 2.80)
    if nonexample_draw:
        nonexample_draw(sl, 7.05, 2.96, 5.30, 2.80)

    textbox(sl, 0.95, 5.98, 5.30, 1.00, example_lines, size=17, color=BLACK,
            space_after=5)
    textbox(sl, 7.05, 5.98, 5.30, 1.00, nonexample_lines, size=17, color=BLACK,
            space_after=5)

    icon(sl, "tick", 5.55, 2.38, 0.55)
    icon(sl, "cross", 11.72, 2.38, 0.55)
    notes(sl, "\n".join(note_lines))
    return sl


def reflect_slide(prs, criteria, question, note_lines):
    sl = clone_slide(prs, B_SUMMARISE)
    set_runs(one(sl, "2332"), "Review & Reflect")
    set_para(one(sl, "2333"), 0, "Show what you can do")
    body = one(sl, "2334")
    set_para(body, 0, criteria[0])
    set_para(body, 1, criteria[1])
    set_para(body, 2, criteria[2])
    set_para(body, 3, question)
    icon(sl, "thumb", 11.35, 2.05, 0.90)
    icon(sl, "turntalk", 12.30, 2.05, 0.90)
    notes(sl, "\n".join(note_lines))
    return sl



# --------------------------------------------------------------------------------------
# Daily Review - one retrieval slide per session, answers on their own clicks
# --------------------------------------------------------------------------------------

def review_slide(prs, title, prompt, questions, note_lines,
                 icon_name="whiteboard", prompt_size=18, question_size=24,
                 answer_size=22, columns=2):
    """A retrieval set. Each question's answer appears on its own click.

    questions: list of dicts with `q` (the prompt), `a` (the answer) and an
    optional `draw(sl, x, y, w, h)` for the instrument or diagram being read.
    Pitched so a student working at Level 2 can attempt every item.

    `columns` = 2 gives a 2 x 2 grid; `columns` = 4 gives one tall row, which is
    what an upright instrument like a thermometer or a measuring jug needs.
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.60, 1.40, 12.20, 0.62, prompt, size=prompt_size, bold=True,
            color=CHALK)

    # A set with instruments to read needs a tall panel; a plain arithmetic set
    # would just leave a band of white between the question and its answer.
    has_draw = any(spec.get("draw") for spec in questions)
    gap = 0.22
    col_w = (12.20 - (columns - 1) * gap) / float(columns)
    if columns >= 4:
        panel_h, draw_h, answer_dy = 4.56, 3.14, 3.94
    else:
        panel_h = 2.30 if has_draw else 2.10
        draw_h, answer_dy = 1.08, (1.76 if has_draw else 1.34)

    reveal = []
    for index, spec in enumerate(questions):
        x = 0.60 + (index % columns) * (col_w + gap)
        y = 2.12 + (index // columns) * (panel_h + 0.16)
        V.panel(sl, x, y, col_w, panel_h)
        textbox(sl, x + 0.16, y + 0.12, col_w - 0.32, 0.48,
                "%d.   %s" % (index + 1, spec["q"]), size=question_size, bold=True,
                color=BLACK)
        if spec.get("draw"):
            spec["draw"](sl, x + 0.16, y + 0.62, col_w - 0.32, draw_h)
        reveal.append(capture(
            sl, lambda x=x, y=y, spec=spec, dy=answer_dy, cw=col_w: textbox(
                sl, x + 0.16, y + dy, cw - 0.32, 0.46, spec["a"], size=answer_size,
                bold=True, color=GREEN)))

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl



# --------------------------------------------------------------------------------------
# Your Turn - two slides per session, both completable from the screen
# --------------------------------------------------------------------------------------

def you_do_slide(prs, title, steps, worked_heading, worked_draw, bands,
                 callout_line, note_lines, icon_name="gridbook",
                 callout_top="Now move to your grid book"):
    """Worked example on the left, two tier bands stacked on the right.

    bands: list of dicts with keys tier / label / blurb and either `lines` or a
    `draw(sl, x, y, w, h)` callback, plus an optional `h` (default 2.24).
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    if steps:
        textbox(sl, 0.60, 1.44, 12.20, 0.40,
                "   ".join("%d. %s" % (i + 1, s) for i, s in enumerate(steps)),
                size=16, bold=True, color=CHALK)

    worked_panel(sl, 0.55, 1.86, 5.05, 4.44, worked_heading, worked_draw)
    callout(sl, 0.55, 6.40, 5.05, 0.80, callout_top, callout_line)

    y = 1.86
    for spec in bands:
        h = spec.get("h", 2.56)
        band_panel(sl, 5.85, y, 6.95, h, spec["tier"], spec["label"],
                   blurb=spec.get("blurb"), draw=spec.get("draw"),
                   lines=spec.get("lines"), line_size=spec.get("size", 18))
        y += h + 0.14

    notes(sl, "\n".join(note_lines))
    return sl


# Your Turn as the brief now has it (docs/catch-lesson-brief.md): slide 1 holds
# Part 1 (green) and both Core parts (yellow) side by side, each with its own
# First / Next / Then steps, worked example and about three questions; slide 2
# holds the extension alone. Every answer is its own click.

def _example_box(sl, x, y, w, h, draw, heading="Example"):
    V.panel(sl, x, y, w, h, fill=WHITE, line=CHALK, line_w=1.0)
    textbox(sl, x + 0.10, y + 0.04, w - 0.20, 0.30, heading, size=13, bold=True,
            color=CHALK)
    draw(sl, x + 0.10, y + 0.34, w - 0.20, h - 0.40)


def you_do_parts(prs, title, parts, note_lines, top_line=None,
                 icon_name="gridbook"):
    """Three tier columns: Part 1 (mild) and two Core parts (warm).

    parts: dicts with tier, label, steps (three First / Next / Then lines),
    worked(sl, x, y, w, h), questions [(question, answer)], optional q_size,
    a_size and ex_h (worked example height).
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.50, 1.36, 11.20, 0.40,
            top_line or "Work in your grid book. Start with Part 1.", size=17,
            bold=True, color=CHALK)

    col_w, gap, top, height = 4.05, 0.17, 1.82, 5.12
    reveal = []
    for index, part in enumerate(parts):
        x = 0.45 + index * (col_w + gap)
        band_panel(sl, x, top, col_w, height, part["tier"], part["label"],
                   head_h=0.48)
        textbox(sl, x + 0.14, top + 0.56, col_w - 0.28, 0.82, part["steps"],
                size=15, bold=True, color=CHALK)
        ex_h = part.get("ex_h", 1.50)
        _example_box(sl, x + 0.12, top + 1.42, col_w - 0.24, ex_h, part["worked"])

        qy = top + 1.42 + ex_h + 0.10
        row_h = (top + height - 0.06 - qy) / float(len(part["questions"]))
        for q_index, (question, answer) in enumerate(part["questions"]):
            ry = qy + q_index * row_h
            textbox(sl, x + 0.14, ry, col_w - 0.28, 0.36,
                    "%s  %s" % ("(%s)" % "abcdefghijkl"[index * 3 + q_index],
                                question),
                    size=part.get("q_size", 17), bold=True, color=BLACK)
            # a_dx moves a short answer beside its question instead of under it.
            reveal.append(capture(sl, lambda x=x, ry=ry, answer=answer,
                                  size=part.get("a_size", 16),
                                  dy=part.get("a_dy", 0.36),
                                  dx=part.get("a_dx", 0.48): textbox(
                sl, x + dx, ry + dy, col_w - dx - 0.14, 0.34, answer, size=size,
                bold=True, color=GREEN)))

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def you_do_extension(prs, title, steps, worked, questions, note_lines,
                     label="Extension", blurb=None, worked_heading=None,
                     icon_name="gridbook", q_size=18):
    """The red extension part on its own slide, with its own worked example.

    worked(sl, x, y, w, h) draws the new move; steps are its First / Next /
    Then lines, printed under it. questions: [(question, answer)].
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.50, 1.36, 11.20, 0.40,
            "For when Parts 1 to 3 are done. Work in your grid book.", size=17,
            bold=True, color=CHALK)

    def draw(sl_, px, py):
        worked(sl_, px + 0.20, py, 5.20, 2.85)
        textbox(sl_, px + 0.22, py + 2.96, 5.20, 1.10, steps, size=16, bold=True,
                color=CHALK, space_after=4)

    worked_panel(sl, 0.45, 1.82, 5.60, 5.12,
                 worked_heading or "Worked example - the new move", draw)

    x, y, w, h = 6.25, 1.82, 6.62, 5.12
    band_panel(sl, x, y, w, h, "spicy", label, blurb=blurb, head_h=0.48)
    row_h = (h - 0.62) / float(len(questions))
    reveal = []
    for index, (question, answer) in enumerate(questions):
        ry = y + 0.60 + index * row_h
        textbox(sl, x + 0.16, ry, w - 0.32, row_h - 0.44,
                "(%s)  %s" % ("jkl"[index], question), size=q_size, bold=True,
                color=BLACK)
        reveal.append(capture(sl, lambda ry=ry, answer=answer: textbox(
            sl, x + 0.52, ry + row_h - 0.46, w - 0.68, 0.40, answer, size=17,
            bold=True, color=GREEN)))

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


# Your Turn as the brief has it from Term 4 Week 10 on: ONE slide. A smaller
# title buys height for three bands side by side - Enabler (green), Core
# (yellow, the widest, carrying the only worked example) and Extension (red,
# narrowest). One First / Next / Then line serves the whole slide, and every
# answer is its own click, Enabler first, then Core, then Extension.
# you_do_parts / you_do_extension above stay for the units already delivered.

# What the last Your Turn builder was given: the book set-out slides
# (_book_setout) lay out the same Core questions.
LAST_YOU_DO = {}


def you_do_one_slide(prs, title, steps, enabler, core, extension, note_lines,
                     icon_name="gridbook", title_size=24):
    """Enabler, Core and Extension on one Your Turn slide.

    steps: one line, e.g. "First, ...   Next, ...   Then, ...".
    enabler / core / extension: dicts with label and questions
    [(question, answer)], optional draw(sl, x, y, w, h) + draw_h for a
    diagram above the questions, q_size, a_size and a_dy (answer offset
    under its question). core also takes worked(sl, x, y, w, h) and ex_h.
    """
    LAST_YOU_DO.update(title=title, enabler=enabler, core=core, three=False)
    sl = white_slide(prs, title)
    head = one(sl, "1530")
    head.top, head.height = Inches(0.20), Inches(0.56)
    set_runs(head, title, size=title_size)
    icon(sl, icon_name, 12.32, 0.14, 0.78)
    textbox(sl, 0.40, 0.80, 11.80, 0.62, steps, size=16, bold=True, color=CHALK)

    top, height, gap = 1.46, 5.46, 0.12
    columns = [("mild", enabler, 3.80), ("warm", core, 5.30),
               ("spicy", extension, 3.30)]
    reveal = []
    letter = iter("abcdefghijklmnop")
    x = 0.36
    for tier, part, w in columns:
        band_panel(sl, x, top, w, height, tier, part["label"], head_h=0.48,
                   show_tier=False)
        y = top + 0.58
        if part.get("worked"):
            ex_h = part.get("ex_h", 1.90)
            _example_box(sl, x + 0.12, y, w - 0.24, ex_h, part["worked"],
                         heading="Worked example - set it out like this")
            y += ex_h + 0.10
        if part.get("draw"):
            draw_h = part.get("draw_h", 1.20)
            part["draw"](sl, x + 0.14, y, w - 0.28, draw_h)
            y += draw_h + 0.08

        q_size = part.get("q_size", 17)
        per_line = (w - 0.28) * 72 / (q_size * 0.56)  # rough characters a line
        # A worded problem wraps, so its answer drops below the last line and
        # its row is sized to fit; spare height is shared between the rows.
        offsets = [part.get("a_dy", -(-(len(q) + 5) // int(per_line))
                            * q_size * 0.0185 + 0.06)
                   for q, _ in part["questions"]]
        spare = top + height - 0.06 - y - sum(d + 0.36 for d in offsets)
        assert spare >= 0, "Your Turn %s band overflows by %.2f in" % (
            part["label"], -spare)
        ry = y
        for (question, answer), dy in zip(part["questions"], offsets):
            textbox(sl, x + 0.14, ry, w - 0.28, dy,
                    "(%s)  %s" % (next(letter), question),
                    size=q_size, bold=True, color=BLACK)
            reveal.append(capture(sl, lambda x=x, w=w, ry=ry, answer=answer,
                                  dy=dy, size=part.get("a_size", 16): textbox(
                sl, x + 0.48, ry + dy, w - 0.62, 0.34, answer, size=size,
                bold=True, color=GREEN)))
            ry += dy + 0.36 + spare / len(offsets)
        x += w + gap

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def _note_items(lines):
    """Split a notes section into items: a '- ' line plus its indented lines."""
    items = []
    for line in lines:
        if line.startswith("- ") or not items:
            items.append([line])
        else:
            items[-1].append(line)
    return items


def you_do_three_slides(prs, title, steps, enabler, core, extension, note_lines,
                        icon_name="gridbook", title_size=24):
    """Your Turn split over three slides (Years 1-2, for cognitive load): each
    slide has ONE easy (Enabler), ONE medium (Core) and ONE hard (Extension)
    question, side by side, answers one click each.

    Takes the same arguments as you_do_one_slide; every part needs exactly 3
    questions. Question k of each part goes on slide k, lettered across the
    three slides (a-c, d-f, g-i). The enabler picture (draw) shows on slide 1
    only, beside the question it was drawn for; the Core worked example shows
    on every slide. note_lines are the one-slide notes: their SAY, DO and
    WATCH FOR items move to the slide that holds the letter they name (letters
    are re-mapped), and the answer lines are rebuilt per slide.
    """
    LAST_YOU_DO.update(title=title, enabler=enabler, core=core, three=True)
    parts = [("mild", enabler, 3.80), ("warm", core, 5.30), ("spicy", extension, 3.30)]
    for _, part, _ in parts:
        assert len(part["questions"]) == 3, (
            "Your Turn %s needs exactly 3 questions (one per slide)" % part["label"])
    # Old one-slide letters ran Enabler, Core, Extension; new ones run by slide.
    old = [(p, k) for p in range(3) for k in range(3)]
    remap = {"abcdefghi"[i]: "abcdefghi"[k * 3 + p] for i, (p, k) in enumerate(old)}
    slide_of = {"abcdefghi"[k * 3 + p]: k for p in range(3) for k in range(3)}

    def relabel(text):
        return re.sub(r"\(([a-i])\)", lambda m: "(%s)" % remap[m.group(1)], text)

    # Parse the one-slide notes into sections.
    answer_line = any(l.startswith("ANSWER:") for l in note_lines)
    sections, current = {}, None
    for line in note_lines:
        head = line.rstrip(":")
        if line.endswith(":") and head in ("SAY", "DO", "TEACHER NOTES", "WATCH FOR"):
            current = head
            sections[current] = []
        elif current and line.strip() and not line.startswith("CLICK"):
            sections[current].append(line)

    def placed(name):
        """Items of a section, relabelled, grouped by the slide they belong to."""
        out = {0: [], 1: [], 2: []}
        for item in _note_items(sections.get(name, [])):
            text = [relabel(l) for l in item]
            letters = re.findall(r"\(([a-i])\)", " ".join(text))
            out[slide_of[letters[0]] if letters else 0].append(text)
        return out

    say, do, watch = placed("SAY"), placed("DO"), placed("WATCH FOR")
    level = ("Easy", "Medium", "Hard")
    first = None
    for k in range(3):
        sl = white_slide(prs, title)
        head = one(sl, "1530")
        head.top, head.height = Inches(0.20), Inches(0.56)
        set_runs(head, "%s (%d of 3)" % (title, k + 1), size=title_size)
        icon(sl, icon_name, 12.32, 0.14, 0.78)
        textbox(sl, 0.40, 0.80, 11.80, 0.62, steps, size=16, bold=True, color=CHALK)
        top, height, gap, x = 1.46, 5.46, 0.12, 0.36
        reveal, lines = [], []
        for p, (tier, part, w) in enumerate(parts):
            letter = "abcdefghi"[k * 3 + p]
            question, answer = part["questions"][k]
            band_panel(sl, x, top, w, height, tier,
                       "%s - %s" % (level[p], part["label"]), head_h=0.48,
                       show_tier=False)
            y = top + 0.62
            if part.get("worked"):
                ex_h = part.get("ex_h", 1.90)
                _example_box(sl, x + 0.12, y, w - 0.24, ex_h, part["worked"],
                             heading="Worked example - set it out like this")
                y += ex_h + 0.16
            if part.get("draw") and k == 0:
                draw_h = part.get("draw_h", 1.20)
                part["draw"](sl, x + 0.14, y, w - 0.28, draw_h)
                y += draw_h + 0.12
            q_size = min(part.get("q_size", 17) + 5, 24)
            a_size = min(part.get("a_size", 16) + 4, 22)
            per_line = int((w - 0.28) * 72 / (q_size * 0.50))
            q_h = -(-(len(question) + 4) // per_line) * q_size * 0.0185 + 0.10
            assert y + q_h + 0.50 <= top + height - 0.06, (
                "Your Turn %s slide %d overflows" % (part["label"], k + 1))
            textbox(sl, x + 0.14, y, w - 0.28, q_h, "(%s)  %s" % (letter, question),
                    size=q_size, bold=True, color=BLACK)
            reveal.append(capture(sl, lambda x=x, w=w, y=y, q_h=q_h, answer=answer,
                                  a_size=a_size: textbox(
                sl, x + 0.48, y + q_h + 0.04, w - 0.62, 0.46, answer, size=a_size,
                bold=True, color=GREEN)))
            lines.append("%s (%s): %s -> %s" % (
                level[p], letter, question.replace("÷", "divided by")
                .replace("×", "x").replace("−", "-"), answer))
            x += w + gap
        click_reveal(sl, reveal)

        text = []
        if answer_line:
            text += ["ANSWER: " + "  ".join(
                "(%s) %s" % ("abcdefghi"[k * 3 + p], parts[p][1]["questions"][k][1])
                for p in range(3)), ""]
        text += ["SAY:"]
        if k == 0:
            text += [l for item in say[0] for l in item]
        else:
            text += ["- Part %d of 3. One easy, one medium and one hard question." % (k + 1),
                     "- Start where it feels right. Move up when you are ready."]
            text += [l for item in say[k] for l in item]
        do_lines = [l for item in do[k] for l in item]
        if do_lines:
            text += ["", "DO:"] + do_lines
        text += ["", "TEACHER NOTES:", "Reveal each answer when most of the room has it."]
        text += lines
        text += ["", "CLICK 1 to 3 - the answers: easy, medium, hard."]
        watch_lines = [l for item in watch[k] for l in item]
        if watch_lines:
            text += ["", "WATCH FOR:"] + watch_lines
        notes(sl, "\n".join(text + ["", click_note(len(reveal))]))
        first = first or sl
    return first


# --------------------------------------------------------------------------------------
# Number Fluency - vertical subtraction, the same routine all week
# --------------------------------------------------------------------------------------

FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Written subtraction, set out in place-value columns.",
    "- Line the numbers up under H, T and O. Ones first, then tens, then hundreds.",
    "- When the top digit is too small we RENAME from the column to its left.",
    "- 1 ten becomes 10 ones. 1 hundred becomes 10 tens.",
    "",
    "DO:",
    "- Fluency books open. Whiteboards out for the second slide.",
    "",
    "TEACHER NOTES:",
    "Say rename, not borrow and not carry, all week. The digit does not move -",
    "it changes unit.",
]


def sub_slide(prs, title, icon_name, headers, top, bottom, steps, answer, check,
              note_lines, x=1.45, y=2.30, scale=1.0, op="-"):
    """Vertical subtraction (or addition, op="+") built one column at a time,
    a click per step.

    steps: list of dicts with optional keys
        ring    = index          ring the column being worked on
        above   = {index: text} or {index: (level, text)}   renamed digits
        strike  = [index, ...]   digits crossed out because they were renamed
        astrike = [(index, level), ...]  cross out an annotation that has itself
                  been renamed again - what happens to the 10 written over an
                  internal zero when the next column takes one off it
        ans     = (index, digit), or a list of them for a step that finishes
                  several columns at once
        flag    = red banner text under the set-out
        text    = the written instruction for this step, on the right
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    A.alg_frame(sl, x, y, headers, top, bottom, op, scale=scale)

    line_y = 1.62
    flags = [0]
    reveal = []
    for step in steps:
        def draw(step=step, ly=line_y):
            made = []
            if step.get("ring") is not None:
                made.append(A.alg_column_ring(sl, x, y, step["ring"], scale=scale))
            for index, text in (step.get("above") or {}).items():
                level, value = text if isinstance(text, tuple) else (0, text)
                made.append(A.alg_above(sl, x, y, index, value, scale=scale,
                                        level=level))
            for index in step.get("strike") or ():
                made.append(A.alg_strike(sl, x, y, index, scale=scale))
            for index, level in step.get("astrike") or ():
                made.append(A.alg_above_strike(sl, x, y, index, level=level,
                                               scale=scale))
            answers = step.get("ans")
            if answers:
                if not isinstance(answers, list):
                    answers = [answers]
                for index, digit in answers:
                    made.append(A.alg_answer(sl, x, y, index, digit,
                                             scale=scale))
            if step.get("flag"):
                made += V.rule_banner(sl, x - 0.70,
                                      y + A.frame_h(scale) + 0.22 + flags[0] * 0.66,
                                      5.05, step["flag"], size=16, h=0.56,
                                      colour=RED)
                flags[0] += 1
            made.append(textbox(sl, 6.60, ly, 6.10, 0.78, step["text"], size=19,
                                color=BLACK))
            return made
        reveal.append(capture(sl, draw))
        line_y += 0.80

    reveal.append(capture(sl, lambda: (
        V.answer_banner(sl, 6.60, line_y + 0.10, 6.10, answer, size=28, h=0.66)
        + [textbox(sl, 6.60, line_y + 0.88, 6.10, 0.56, check, size=17,
                   color=CHALK)]
    )))

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def sub_practice_slide(prs, title, worked, questions, note_lines,
                       instruction="Solve these in your fluency book. Each one is "
                                   "a little harder than the last.",
                       footer="Set out every one in columns. Ones first.",
                       op="-"):
    """Worked example plus a graded set, answers revealed one click each.

    worked: dict(headers, top, bottom, answer, above, strikes, caption, hints)
    questions: list of (prompt, answer), easiest first.
    """
    sl = white_slide(prs, title, icon_name="gridbook")

    def draw_worked(sl_, px, py):
        A.alg_set_out(sl_, px + 1.05, py + 0.14, worked["headers"], worked["top"],
                      worked["bottom"], op, answer=worked["answer"],
                      above=worked.get("above"), strikes=worked.get("strikes", ()),
                      scale=0.86)
        textbox(sl_, px + 0.22, py + 3.06, 4.60, 0.46, worked["caption"], size=22,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl_, px + 0.22, py + 3.50, 4.60, 0.90, worked["hints"], size=14,
                color=CHALK, space_after=4)

    worked_panel(sl, 0.55, 1.45, 5.05, 5.25, "Worked example - copy this method",
                 draw_worked)

    textbox(sl, 5.90, 1.52, 6.90, 0.80, instruction, size=18, bold=True,
            color=CHALK)

    reveal = []
    for index, (prompt, answer) in enumerate(questions):
        cx = 5.90 + (index % 2) * 3.55
        cy = 2.44 + (index // 2) * 1.42
        V.panel(sl, cx, cy, 3.35, 1.26)
        textbox(sl, cx + 0.16, cy + 0.16, 3.00, 0.46, "%d.   %s" % (index + 1, prompt),
                size=21, bold=True, color=BLACK)
        reveal.append(capture(sl, lambda cx=cx, cy=cy, answer=answer: textbox(
            sl, cx + 0.16, cy + 0.70, 3.00, 0.48, answer, size=24, bold=True,
            color=GREEN)))

    textbox(sl, 5.90, 6.72, 6.90, 0.46, footer, size=17, color=CHALK)

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def fluency(prs, divider_focus, model, turn, practice):
    divider_fluency(prs, divider_focus, FLUENCY_NOTE)
    sub_slide(prs, **model)
    sub_slide(prs, **turn)
    sub_practice_slide(prs, **practice)


# Session 1 of every week is addition: the same column set-out with op="+".
# The rename moment is 10 ones becoming 1 ten, written above the tens column.
ADD_FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Written addition, set out in place-value columns.",
    "- Line the numbers up under H, T and O. Ones first, then tens, then hundreds.",
    "- When a column makes 10 or more we RENAME: 10 ones become 1 ten, and we",
    "  write the 1 at the top of the tens column.",
    "",
    "DO:",
    "- Fluency books open. Whiteboards out for the second slide.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry. The 1 is not a one any more - it is 1 ten.",
]


def add_fluency(prs, divider_focus, model, turn, practice):
    divider_fluency(prs, divider_focus, ADD_FLUENCY_NOTE)
    sub_slide(prs, op="+", **model)
    sub_slide(prs, op="+", **turn)
    sub_practice_slide(prs, op="+", **practice)


# Session 5 of every week is one timed slide of 30 quick facts (odd weeks
# addition and subtraction facts, even weeks multiplication facts). Same
# layout every week so scores and times can be compared.
QF_CREAM = RGBColor(0xFF, 0xF2, 0xCC)


def _record_box(sl, x, y, w, h, text):
    shape = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = QF_CREAM
    shape.line.color.rgb = CHALK
    textbox(sl, x, y, w, h, text, size=20, bold=True, color=BLACK,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def quick_facts_slide(prs, title, facts, note_lines, size=24):
    """Timed Speedy Number Facts: 30 questions in 3 columns of 10; each click
    shows one whole column of answers (3 clicks)."""
    assert len(facts) == 30, "quick facts are always 30 questions"
    sl = white_slide(prs, title, icon_name="gridbook")
    textbox(sl, 0.75, 1.42, 6.2, 0.50, "Answers only. Be quick!", size=22,
            bold=True, color=CHALK)
    _record_box(sl, 7.30, 1.40, 2.55, 0.55, "Score: ___ / 30")
    _record_box(sl, 10.05, 1.40, 2.55, 0.55, "Time: _______")
    col_w, ans_w = 4.0, 0.70
    clicks = []
    for i, (q, a) in enumerate(facts):
        c, r = i // 10, i % 10
        # One answer x per column, sized so the longest sum in the column
        # still leaves its answer on one line.
        longest = max(len("%s =" % fq) for fq, _ in facts[c * 10:c * 10 + 10])
        csize = min(size, (col_w - 0.78 - 0.12 - ans_w) / (longest * 0.0076))
        x = 0.75 + c * (col_w + 0.15)
        y = 2.05 + r * 0.485
        textbox(sl, x, y, 0.70, 0.44, "%d." % (i + 1), size=size - 3, color=CHALK,
                anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)
        textbox(sl, x + 0.78, y, 2.6, 0.44, "%s =" % q, size=csize, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE, wrap=False)
        ax = x + 0.78 + longest * csize * 0.0076 + 0.12
        clicks.append(capture(sl, lambda ax=ax, y=y, a=a, csize=csize: textbox(
            sl, ax, y, ans_w, 0.44, a, size=csize, bold=True, color=GREEN,
            anchor=MSO_ANCHOR.MIDDLE, wrap=False)))
    columns = [sum(clicks[c * 10:c * 10 + 10], []) for c in range(3)]
    click_reveal(sl, columns)
    notes(sl, "\n".join(note_lines + ["", click_note(len(columns))]))
    return sl


QUICK_FACTS_NOTE = [
    "SAY:",
    "- Speedy Number Facts. 30 questions, answers only, as fast as you can.",
    "- Write your score out of 30 and your time. Beat your own score next week.",
    "",
    "DO:",
    "- Fluency books open at the Speedy Number Facts section: date and title.",
    "- Same set-out every week (as taught in the Introduction to Slides and",
    "  Fluency deck): Q1 to 15 down the left half, Q16 to 30 down the right.",
    "- Stopwatch counting UP on the board. Same 4:00 cap every week.",
    "",
    "TEACHER NOTES:",
    "Same layout and count every week, so scores and times compare.",
]


def quick_facts_fluency(prs, divider_focus, title, facts, note_lines):
    divider_fluency(prs, divider_focus, QUICK_FACTS_NOTE)
    quick_facts_slide(prs, title, facts, note_lines)


# The same three-slide routine for a week whose fluency focus is short division
# rather than written subtraction. The division set-out and its practice slide
# already live in _catch_lib; only the divider's teacher note differs.
DIV_FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Short division: three digits shared by one digit.",
    "- Set it out in the division bracket with H, T and O over the dividend.",
    "- When a column has something left over we RENAME it into the next column.",
    "- 1 hundred becomes 10 tens. 1 ten becomes 10 ones.",
    "",
    "DO:",
    "- Fluency books open. Whiteboards out for the second slide.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry, all week. The digit does not move - it changes unit.",
    "Call it the division bracket, not the bus stop.",
]


def div_fluency(prs, divider_focus, model, turn, practice):
    divider_fluency(prs, divider_focus, DIV_FLUENCY_NOTE)
    division_slide(prs, **model)
    division_slide(prs, **turn)
    fluency_practice_slide(prs, dense=True, **practice)


# The same three-slide routine for a week whose fluency focus is number
# sequences of multiples. The rename moment is the skip count crossing a ten:
# 9 + 3 is 12 ones, and 10 of those ones become 1 ten.
SEQ_FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Counting in multiples and finding the pattern.",
    "- Each jump adds the same amount. Watch the ones digit as we go.",
    "- When the ones go past 9 we RENAME: 10 ones become 1 ten.",
    "",
    "DO:",
    "- Fluency books open. Whiteboards out for the second slide.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry. The ones did not go anywhere - ten of them are now",
    "counted as 1 ten.",
]

SEQ_BOX_W, SEQ_GAP = 0.95, 0.22


def seq_slide(prs, title, icon_name, items, step_text, steps, note_lines,
              rule=None, prompt=None):
    """A number sequence built one click per step, each step with its own
    written instruction beside an orange Step chip.

    items: the sequence, with None for a blank the class fills in.
    steps: dicts with optional keys
        show  = [index, ...]       boxes (and the jump into them) that appear now
        fill  = [(index, text)]    green answers written into blanks
        flag  = index              red ring and "rename" note under that box
        text  = the instruction for this step
    rule: the pattern banner, revealed as the last click.
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.60, 1.36, 12.20, 0.40, prompt, size=18, bold=True,
                color=CHALK)
    x = (13.333 - (len(items) * SEQ_BOX_W + (len(items) - 1) * SEQ_GAP)) / 2.0
    y = 2.62

    hidden = set(i for step in steps for i in step.get("show", ()))
    parts = AL.seq_row(sl, x, y, items, step_text, box_w=SEQ_BOX_W, gap=SEQ_GAP)
    # Pull the hidden boxes and their incoming jumps out of the base layer; they
    # are revealed by their step instead.
    late = {}
    for i in hidden:
        late[i] = parts["boxes"][i] + (parts["jumps"][i - 1] if i > 0 else [])

    line_y = 3.88
    reveal = []
    for number, step in enumerate(steps, 1):
        def draw(step=step, ly=line_y, number=number):
            made = []
            for index, text in step.get("fill", ()):
                made.append(AL.seq_fill(sl, x, y, index, text, box_w=SEQ_BOX_W,
                                        gap=SEQ_GAP))
            if step.get("flag") is not None:
                fx = AL.seq_x(x, step["flag"], SEQ_BOX_W, SEQ_GAP)
                made.append(AL.ring(sl, fx + SEQ_BOX_W / 2.0, y + 0.40,
                                    SEQ_BOX_W + 0.30, 1.06, color=RED))
                made.append(textbox(sl, fx - 0.75, y + 0.88, SEQ_BOX_W + 1.50,
                                    0.34, step.get("flag_text",
                                                   "10 ones = 1 ten"),
                                    size=13,
                                    bold=True, color=RED, align=PP_ALIGN.CENTER,
                                    wrap=False))
            made.append(step_chip(sl, 0.95, ly, "Step %d" % number))
            made.append(textbox(sl, 2.45, ly - 0.02, 10.30, 0.58, step["text"],
                                size=19, color=BLACK, anchor=MSO_ANCHOR.MIDDLE))
            return made
        shapes = capture(sl, draw)
        for i in step.get("show", ()):
            shapes = late[i] + shapes
        reveal.append(shapes)
        line_y += 0.60

    if rule:
        reveal.append(capture(sl, lambda: V.rule_banner(
            sl, 0.95, max(line_y + 0.06, 6.28), 11.45, rule, size=19, h=0.62)))

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def seq_practice_slide(prs, title, worked, questions, note_lines,
                       instruction="Write these in your fluency book. Each one is "
                                   "a little harder than the last.",
                       footer="Find the jump first. Then keep it the same."):
    """Worked example plus a graded set of sequences, answers one click each.

    worked: dict(items, step_text, answers {index: text}, caption, hints)
    questions: list of (prompt, answer), easiest first.
    """
    sl = white_slide(prs, title, icon_name="gridbook")

    def draw_worked(sl_, px, py):
        box_w, gap = 0.70, 0.16
        n = len(worked["items"])
        sx = px + (5.05 - (n * box_w + (n - 1) * gap)) / 2.0
        AL.seq_row(sl_, sx, py + 0.72, worked["items"], worked["step_text"],
                   box_w=box_w, box_h=0.66, gap=gap, size=22, jump_size=14)
        for index, text in worked["answers"].items():
            AL.seq_fill(sl_, sx, py + 0.72, index, text, box_w=box_w, box_h=0.66,
                        gap=gap, size=22)
        textbox(sl_, px + 0.22, py + 1.62, 4.60, 0.46, worked["caption"], size=20,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl_, px + 0.22, py + 2.20, 4.60, 1.60, worked["hints"], size=15,
                color=CHALK, space_after=5)

    worked_panel(sl, 0.55, 1.45, 5.05, 5.25, "Worked example - copy this method",
                 draw_worked)
    textbox(sl, 5.90, 1.52, 6.90, 0.80, instruction, size=18, bold=True,
            color=CHALK)

    reveal = []
    for index, (prompt, answer) in enumerate(questions):
        cx = 5.90 + (index % 2) * 3.55
        cy = 2.44 + (index // 2) * 1.42
        V.panel(sl, cx, cy, 3.35, 1.26)
        textbox(sl, cx + 0.12, cy + 0.12, 3.12, 0.50, "%d.  %s" % (index + 1, prompt),
                size=18, bold=True, color=BLACK)
        reveal.append(capture(sl, lambda cx=cx, cy=cy, answer=answer: textbox(
            sl, cx + 0.16, cy + 0.72, 3.05, 0.44, answer, size=19, bold=True,
            color=GREEN)))

    textbox(sl, 5.90, 6.72, 6.90, 0.46, footer, size=17, color=CHALK)
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def seq_fluency(prs, divider_focus, model, turn, practice):
    divider_fluency(prs, divider_focus, SEQ_FLUENCY_NOTE)
    seq_slide(prs, **model)
    seq_slide(prs, **turn)
    seq_practice_slide(prs, **practice)



# --------------------------------------------------------------------------------------
# Session assembly
# --------------------------------------------------------------------------------------

def session(prs, cfg):
    """Lesson header first, then the daily routine, then the teaching sequence."""
    header = section_header(prs, cfg["lesson_label"], cfg["topic"], cfg["header_notes"])

    divider_review(prs, cfg["review_focus"], cfg["review_divider_notes"])
    for builder in cfg["reviews"]:
        builder(prs)

    # A unit whose fluency focus is short division passes `fluency_fn=div_fluency`;
    # everything else keeps the written-subtraction trio.
    cfg.get("fluency_fn", fluency)(
        prs, cfg["fluency_focus"], cfg["fluency_model"], cfg["fluency_turn"],
        cfg["fluency_practice"])

    launch_needs(prs, cfg["launch_title"], cfg["launch_materials"],
                 cfg["launch_notes"])
    cfg["launch"](prs)

    li_sc_slide(prs, cfg["intention"], cfg["criteria"], cfg["li_notes"])
    vocab_title(prs, cfg["word_a"], cfg["word_b"], cfg["mini_a"], cfg["mini_b"],
                cfg["vocab_title_notes"])
    cfg["vocab_a"](prs)
    cfg["vocab_b"](prs)

    explore_needs(prs, cfg["explore_title"], cfg["practice_href"],
                  cfg["explore_notes"],
                  label=cfg.get("explore_label", "Practice Sheet"),
                  extra_links=cfg.get("explore_links", ()))
    for builder in cfg["i_do"]:
        builder(prs)

    cfg["hinge_1"](prs)
    cfg["reteach_1"](prs)
    for builder in cfg["we_do"]:
        builder(prs)
    cfg["hinge_2"](prs)
    cfg["reteach_2"](prs)

    cfg["you_do_1"](prs)
    if cfg.get("you_do_2"):  # one-slide Your Turn units have no second slide
        cfg["you_do_2"](prs)

    exit_sl = exit_slide(prs, cfg["exit_prompt"], cfg["exit_questions"],
                         cfg["exit_blanks"], cfg["exit_notes"],
                         title="Exit Ticket: Show what you know",
                         icon_name="whiteboard",
                         question_size=cfg.get("exit_size", 20))
    # A unit can add a drawing to its exit ticket (e.g. a blank grid to use).
    if cfg.get("exit_draw"):
        cfg["exit_draw"](exit_sl)
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    return header



# --------------------------------------------------------------------------------------
# The Diamond Creek East Numeracy Learning Model order (Dec 2026)
#
#   Review (5) -> Fluency (5) -> Launch 'I Do' (5-10) -> Hinge ->
#   Explore 'We Do' (20-25) -> Hinge -> Summarise 'You Do' (15-20)
#
# `session` above keeps the order the delivered units were taught in. New weeks
# use `session_dce`: the Launch chevron carries the I Do, the Explore chevron
# moves to just before the We Do, and a Summarise divider opens the You Do, so
# every chevron reads the same as slide 4 of the template.
# --------------------------------------------------------------------------------------

from _catch_lib import B_SUMMARISE as _B_SUMMARISE, summarise_slide  # noqa: E402
from _catch_lib import FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE  # noqa: E402


# The DCE Maths Instructional Model names its stages I Do, We Do and You Do
# (Apply); the template's chevrons still say Launch, Explore and Summarise.
STAGE_LABEL = {"Launch": ["I Do"], "Explore": ["We Do"],
               "Summarise": ["You Do", "(Apply)"]}


def stage_chevron(sl, stage, part=None, size=28):
    """Relabel a template chevron ('Launch', 'Explore', 'Summarise') with the
    instructional model's stage name: I Do, We Do, You Do (Apply)."""
    for shape in sl.shapes:
        if shape.shape_type != 6:
            continue
        for inner in shape.shapes:
            if inner.has_text_frame and inner.text_frame.text.strip() == stage:
                set_runs(inner, STAGE_LABEL[stage], size=size)
                # The template shrinks this text to fit; two lines at a set
                # size already fit the chevron, so turn the shrinking off.
                body = inner.text_frame._txBody.bodyPr
                for fit in list(body):
                    if fit.tag in (qn("a:normAutofit"), qn("a:spAutoFit")):
                        body.remove(fit)
                for para in inner.text_frame.paragraphs:
                    para.runs[0].font.bold = True
                return inner
    raise ValueError("no %s chevron on this slide" % stage)


# What students collect for the You Do. A CATCH icon comes first (value "icon:name");
# everything else is hands-on and gets its own picture from assets/catch/materials
# (drawn by make_catch_material_images.js) beside the hands-on symbol.
MATERIALS = {
    "grid book": "icon:gridbook", "scrapbook": "icon:gridbook", "whiteboard": "icon:whiteboard",
    "worksheet": "sheet:worksheet",
    "bag of counter": "counters_bag", "bags of counter": "counters_bag",
    "counter": "counters", "dice": "dice", "coin": "coin", "play money": "money",
    "cup": "cups", "spinner": "spinner", "ruler": "ruler",
    "fraction strip": "fraction_strips", "hundred grid": "hundred_grid",
    "number line": "number_line", "game card": "game_cards",
    "fdp card": "fdp_cards", "animal card": "animal_cards",
    "game board": "game_board", "mab": "mab", "clock": "clock",
    "kitchen scale": "scales", "measuring jug": "jug", "thermometer": "thermometer",
    "protractor": "protractor", "tape measure": "tape_measure",
    "3d shape": "shapes_3d", "calculator": "calculator",
    "number track": "number_track", "unifix cube": "unifix", "unifix": "unifix",
    "paper plate": "plates", "plate": "plates", "ten frame": "ten_frame",
    "playing card": "game_cards", "card": "game_cards",
}
MATERIAL_DIR = os.path.join(ROOT, "assets", "catch", "materials")


def _material(item):
    """(label, kind, picture path) for one material. An item is a name in
    MATERIALS, or (label, picture path) for a one-off hands-on material."""
    if not isinstance(item, str):
        label, path = item
        if not os.path.exists(path):
            raise ValueError("no picture at %s for material '%s'" % (path, label))
        return label, "hands", path
    label = item.strip()
    key = label.lower()
    for lead in ("a ", "an ", "2 "):
        if key.startswith(lead):
            key = key[len(lead):]
    for tail in (" each pair", " each"):
        if key.endswith(tail):
            key = key[:-len(tail)]
    value = MATERIALS.get(key) or (MATERIALS.get(key[:-1]) if key.endswith("s")
                                   else None)
    if value is None:
        raise ValueError(
            "no picture for material '%s': draw it in make_catch_material_images.js "
            "and add it to MATERIALS, or pass (label, picture path)" % label)
    kind, _, name = value.rpartition(":")
    if kind == "icon":
        path = os.path.join(ROOT, "assets", "catch", "icon_%s.png" % name)
    else:
        path = os.path.join(MATERIAL_DIR, name + ".png")
    return label[0].upper() + label[1:], kind or "hands", path


def material_tiles(sl, items, y=2.70, h=1.78):
    """One picture tile per material, left to right."""
    found = [_material(item) for item in items]
    gap = 0.25
    w = min(2.85, (12.60 - gap * (len(found) - 1)) / len(found))
    for index, (label, kind, path) in enumerate(found):
        x = 0.37 + index * (w + gap)
        V.panel(sl, x, y, w, h, fill=WHITE)
        size = h - 0.58
        if kind == "hands":
            small = 0.85
            left = x + (w - size - small - 0.10) / 2.0
            icon(sl, "materials", left, y + 0.10 + (size - small) / 2.0, small)
            left += small + 0.10
        else:
            left = x + (w - size) / 2.0
        picture = sl.shapes.add_picture(path, Inches(left), Inches(y + 0.10),
                                        height=Inches(size))
        picture._element.nvPicPr.cNvPr.set("descr", label)
        textbox(sl, x + 0.04, y + h - 0.44, w - 0.08, 0.40, label,
                size=18 if len(label) <= 20 else 15, bold=True, color=CHALK,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def summarise_divider(prs, title, materials, steps, note_lines):
    """The Summarise 'You Do' divider: a picture of each material, then
    First / Next / Then.

    materials: "Grid books, counters" or a list (see `_material`).
    steps: three strings, the same First / Next / Then as the Your Turn slide.
    """
    sl = clone_slide(prs, _B_SUMMARISE)
    set_runs(one(sl, "2332"), title)
    set_para(one(sl, "2333"), 0, "Materials:")
    if isinstance(materials, str):
        materials = re.split(r",\s*|\s+and\s+", materials)
    material_tiles(sl, materials)
    body = one(sl, "2334")
    body.top, body.height = Inches(4.52), Inches(2.80)
    set_para(body, 0, "Instructions:")
    set_para(body, 1, "First: " + steps[0])
    set_para(body, 2, "Next: " + steps[1])
    set_para(body, 3, "Then: " + steps[2])
    # Paragraph 3 is the template's empty spacer: give it the size of the
    # First / Next lines so all three instructions match.
    for para in body.text_frame.paragraphs[1:4]:
        for run in para.runs:
            run.font.size = Pt(24)
            run.font.bold = False
            run.font.italic = False
    stage_chevron(sl, "Summarise", "You Do")
    notes(sl, "\n".join(note_lines))
    return sl


def rotation_slide(prs, title, stations, note_lines, prompt=None):
    """Friday rotation: up to three stations side by side.

    stations: dicts with name, icon, lines (short student-facing lines) and an
    optional colour (RGBColor) for the heading strip.
    """
    sl = white_slide(prs, title, icon_name="teacher")
    if prompt:
        textbox(sl, 0.60, 1.40, 12.20, 0.50, prompt, size=20, bold=True,
                color=CHALK)
    n = len(stations)
    gap = 0.22
    w = (12.20 - (n - 1) * gap) / float(n)
    for index, spec in enumerate(stations):
        x = 0.60 + index * (w + gap)
        y = 2.05
        V.panel(sl, x, y, w, 4.85)
        head = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, 0.62)
        head.fill.solid()
        head.fill.fore_color.rgb = spec.get("colour", BLUE)
        head.line.fill.background()
        textbox(sl, x + 0.12, y, w - 0.95, 0.62, spec["name"], size=20, bold=True,
                color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
        icon(sl, spec["icon"], x + w - 0.78, y + 0.04, 0.54)
        textbox(sl, x + 0.18, y + 0.80, w - 0.36, 3.90, spec["lines"], size=17,
                color=BLACK, space_after=8)
    notes(sl, "\n".join(note_lines))
    return sl


def link_paragraph_to_slide(cell, index, source_slide, target_slide):
    """Point one paragraph of a table cell at another slide, so a cell can hold
    two jumps (e.g. Session 5 Option 1 and Option 2)."""
    rid = source_slide.part.relate_to(target_slide.part,
                                      "http://schemas.openxmlformats.org/"
                                      "officeDocument/2006/relationships/slide")
    para = cell.text_frame.paragraphs[index]
    for run in para.runs:
        rpr = run._r.get_or_add_rPr()
        link = rpr.get_or_add_hlinkClick()
        link.set(qn("r:id"), rid)
        link.set("action", "ppaction://hlinksldjump")
        run.font.underline = True
        run.font.color.rgb = LINK_BLUE
    return para


def dce_timing(review=5, fluency=7, before_i_do=5, i_do=5, explore=20,
               you_do=14, close=4, friday=False):
    """The session's TIMING note, laid out as the DCE learning model, with the
    cuts that keep it there. friday=True is Session 5: one timed fluency slide."""
    if friday:
        fluency = 6
    launch = before_i_do + i_do
    total = review + fluency + launch + explore + you_do + close
    lines = [
        "TIMING (DCE learning model, about %d min):" % total,
        "Review %d | Fluency %d | Launch 'I Do' %d | Hinge | Explore 'We Do' %d |"
        % (review, fluency, launch, explore),
    ]
    lines += [
        "Hinge | Summarise 'You Do' %d (Your Turn %d, Exit + Reflect %d)."
        % (you_do + close, you_do, close),
        "KEEP TO TIME: before the I Do %d min - LI/SC 1, hook 1.5, Our Week"
        % before_i_do,
        "30 sec (full choral read in Session 1 only), vocab 2 (choral read,",
    ]
    if friday:
        lines.append("one turn and tell). Speedy Facts 4 + marking 2.")
    else:
        lines += ["one turn and tell). Fluency practice: Q1-4 for all, Q5-6 for early",
                  "finishers; mark with one click each."]
    return [_relabel(line) for line in lines]


# Old stage names -> the instructional model's, for slide text and notes. Each
# rule leaves text no rule matches again, so a deck can be relabelled twice.
RELABEL = [
    (r"Launch 'I Do'", "I Do"), (r"Explore 'We Do'", "We Do"),
    (r"Summarise 'You Do'", "You Do (Apply)"),
    (r"\bHinge [Qq]uestions\b", "CFUs"), (r"\b[Hh]inge [Qq]uestion\b", "CFU"),
    (r"\b[Hh]inges\b", "CFUs"), (r"\b[Hh]inge\b", "CFU"),
    (r"\bLaunch\b", "I Do"), (r"\bExplore\b", "We Do"),
    (r"\bSummarise\b", "You Do (Apply)"),
]


def _relabel(text):
    for old, new in RELABEL:
        text = re.sub(old, new, text)
    return text


MODEL_YELLOW = RGBColor(0xF1, 0xC2, 0x32)
MODEL_DAY = [RGBColor(0x3C, 0x78, 0xD8), RGBColor(0xFF, 0x99, 0x00)]


def _cell_border(cell, colour="595959", width=9525):
    tc_pr = cell._tc.get_or_add_tcPr()
    for side in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for old in tc_pr.findall(qn(side)):
            tc_pr.remove(old)
        ln = tc_pr.makeelement(qn(side), {"w": str(width), "cmpd": "sng"})
        fill = ln.makeelement(qn("a:solidFill"), {})
        fill.append(fill.makeelement(qn("a:srgbClr"), {"val": colour}))
        ln.append(fill)
        tc_pr.insert(0, ln)


def _model_cell(cell, lines, size, bold=False, italic=False, fill=WHITE,
                colour=BLACK, align=PP_ALIGN.CENTER, bullets=False):
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = cell.margin_right = Inches(0.04)
    cell.margin_top = cell.margin_bottom = Inches(0.02)
    tf = cell.text_frame
    tf.word_wrap = True
    for index, line in enumerate(lines):
        para = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        para.alignment = align if index == 0 or not bullets else PP_ALIGN.LEFT
        run = para.add_run()
        run.text = line
        run.font.size = Pt(size if index == 0 or not bullets else 7.5)
        run.font.bold = bold if index == 0 else False
        run.font.italic = italic
        run.font.name = "Arial"
        run.font.color.rgb = colour
    _cell_border(cell)


FRIDAY_MODEL = ["Challenging Task", "or Explicit Review", "or Games (one only)"]


def model_week_table(slide):
    """Swap the Learning Model slide's week picture (it reads Launch / Explore /
    Summarise / Hinge) for a table in the instructional model's words."""
    picture = next((s for s in slide.shapes if s.shape_type == 13 and
                    s.width > Inches(10)), None)
    if picture is None:
        return
    x, y, w, h = picture.left, picture.top, picture.width, picture.height
    picture._element.getparent().remove(picture._element)
    heights = [0.36, 0.78, 0.40, 0.40, 0.42, 0.42, 0.42, 0.36]
    graphic = slide.shapes.add_table(len(heights), 10, x, y, w, Inches(sum(heights)))
    table = graphic.table
    tbl_pr = table._tbl.tblPr
    for flag in ("firstRow", "bandRow"):
        tbl_pr.set(flag, "0")
    for row, height in zip(table.rows, heights):
        row.height = Inches(height)
    stage_w = int(w / 5 * 0.72)
    for col in range(10):
        table.columns[col].width = stage_w if col % 2 == 0 else int(w / 5) - stage_w

    def span(row, col, last_col):
        cell = table.cell(row, col)
        if last_col > col:
            cell.merge(table.cell(row, last_col))
        return cell

    _model_cell(span(0, 0, 9), ["A MATHS WEEK AT DCEPS"], 11, bold=True,
                fill=MODEL_YELLOW)
    days = ["MONDAY", "TUESDAY", "WEDNESDAY", "THURSDAY", "FRIDAY"]
    for day, name in enumerate(days):
        col = day * 2
        notes_ = (FRIDAY_MODEL if name == "FRIDAY" else
                  ["Explicit Instruction", "Hands On", "Problem Solving"])
        _model_cell(span(1, col, col + 1), [name] + ["- " + n for n in notes_], 13,
                    fill=MODEL_DAY[day % 2], colour=BLACK, bullets=True)
        _model_cell(span(2, col, col + 1), ["Review"], 11)
        _model_cell(span(3, col, col + 1), ["Fluency"], 11)
        _model_cell(table.cell(4, col), ["I Do"], 11)
        _model_cell(table.cell(4, col + 1), ["CFU"], 11, italic=True)
        _model_cell(table.cell(5, col), ["We Do"], 11)
        _model_cell(table.cell(5, col + 1), ["CFU"], 11, italic=True)
        _model_cell(span(6, col, col + 1), ["You Do (Apply)"], 11)
    _model_cell(span(7, 0, 9), ["FLUENCY - UNDERSTANDING - PROBLEM SOLVING - "
                                "REASONING - POSITIVE DISPOSITION"], 10,
                fill=MODEL_YELLOW)
    # Keep the table in the picture's place in the drawing order.
    graphic.name = "DCE maths week"


def dce_relabel(prs):
    """Every slide (the hidden Learning Model slide included) and every note:
    Launch -> I Do, Explore -> We Do, Summarise -> You Do (Apply), Hinge -> CFU."""
    def frames(shapes):
        for shape in shapes:
            if shape.shape_type == 6:
                yield from frames(shape.shapes)
            elif shape.has_text_frame:
                yield shape.text_frame
            elif getattr(shape, "has_table", False) and shape.has_table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        yield cell.text_frame
    # Template slides 8-53 are still in the deck until finish() deletes them, and
    # later sessions clone them by their old labels: leave them alone.
    for number, slide in enumerate(prs.slides, 1):
        if FIRST_LESSON_SLIDE <= number <= LAST_LESSON_SLIDE:
            continue
        if any(s.has_text_frame and "Numeracy Learning Model" in s.text_frame.text
               for s in slide.shapes):
            model_week_table(slide)
        for frame in frames(slide.shapes):
            for para in frame.paragraphs:
                for run in para.runs:
                    new = _relabel(run.text)
                    if new != run.text:
                        run.text = new
        if slide.has_notes_slide:
            tf = slide.notes_slide.notes_text_frame
            new = _relabel(tf.text)
            if new != tf.text:
                tf.text = new


# --- Fluency: the divider's words and the title in the book -------------------------

OPERATION_WORD = {1: "Addition", 2: "Subtraction", 3: "Multiplication", 4: "Division",
                  5: "Speedy Facts"}
WHITEBOARD_LEVELS = ("1", "2")   # Years 1-2 do fluency on whiteboards: no title


def fluency_row(row_id):
    """The scope-and-sequence row with this id, e.g. Y34-T2W7-S1."""
    import _fluency_ss_common as SS
    level = row_id[1:].split("-")[0]
    for row in SS.rows(level):
        if row["id"] == row_id:
            return dict(row, level=level)
    raise ValueError("no fluency row %s in the scope and sequence" % row_id)


TITLE_WORDS = ("Addition", "Subtraction", "Multiplication", "Division", "Speedy Facts")
TEACHER_TERMS = ("renaming", "set-out", "set out", "contracted", "extended", "cases",
                 "mixed", "benchmark", "bridge", "level", "(", ":")


def check_student_title(title, row_id):
    """A Years 3-6 fluency title is what students write in their book: kids'
    words, 2 to 4 words, the operation in it, no teacher terms."""
    problems = []
    if len(title.split()) > 4 or len(title) > 25:
        problems.append("longer than 4 words / 25 characters")
    if not any(word.lower() in title.lower() for word in TITLE_WORDS):
        problems.append("no operation word (%s)" % ", ".join(TITLE_WORDS))
    found = [term for term in TEACHER_TERMS if term in title.lower()]
    if found:
        problems.append("teacher terms %s" % found)
    if problems:
        raise ValueError("fluency_title %r for %s: %s" % (title, row_id,
                                                         "; ".join(problems)))


def fluency_heading(cfg):
    """(divider text, book title or None, the row) for a session.

    cfg["fluency_row"] names the session's scope-and-sequence row and
    cfg["fluency_title"] the short student title for it. Years 3-6 (and
    Foundation) show that title on the divider and in the example book; Years
    1-2 (cfg["fluency_level"] "1" or "2", or a Y1 / Y2 row) show only the
    operation and write no title. A session config with neither keeps its own
    fluency_focus (older units)."""
    session = cfg.get("session")
    level = cfg.get("fluency_level")
    row = None
    if cfg.get("fluency_row"):
        row = fluency_row(cfg["fluency_row"])
        level = row["level"]
        if session and row["session"] != session:
            raise ValueError("fluency row %s is a Session %d row, not Session %d"
                             % (row["id"], row["session"], session))
        if level not in WHITEBOARD_LEVELS:
            title = cfg.get("fluency_title")
            if not title:
                raise ValueError("session %s: fluency_row %s needs a fluency_title "
                                 "(the short student title)" % (session, row["id"]))
            check_student_title(title, row["id"])
            return title, title, row
    if level in WHITEBOARD_LEVELS:
        return OPERATION_WORD[session], None, row
    return cfg["fluency_focus"], None, row


def book_title(sl, title, x=0.73, y=0.12, w=8.60, h=0.44):
    """The top of a fluency-book page: the date in the margin, the skill as the
    title - what students write before they start."""
    page = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    page.fill.solid()
    page.fill.fore_color.rgb = WHITE
    page.line.color.rgb = RGBColor(0xB8, 0xC4, 0xD0)
    margin = sl.shapes.add_connector(1, Inches(x + 0.95), Inches(y), Inches(x + 0.95),
                                     Inches(y + h))
    margin.line.color.rgb = RED
    margin.line.width = Pt(1.5)
    textbox(sl, x + 0.05, y, 0.88, h, "Date", size=12, color=CHALK,
            anchor=MSO_ANCHOR.MIDDLE, italic=True)
    textbox(sl, x + 1.05, y, w - 1.12, h, title, size=16 if len(title) <= 58 else 13,
            bold=True, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
    return page


def session_dce(prs, cfg):
    """Lesson header, Daily Review, Fluency, then Launch 'I Do', Explore
    'We Do' and Summarise 'You Do', each opened by its own chevron slide."""
    header = section_header(prs, cfg["lesson_label"], cfg["topic"],
                            cfg["header_notes"])
    if cfg.get("header_kind"):
        set_para(one(header, "969"), 2, cfg["header_kind"])

    divider_review(prs, cfg["review_focus"], cfg["review_divider_notes"])
    for builder in cfg["reviews"]:
        builder(prs)

    focus, title, row = fluency_heading(cfg)
    before = len(prs.slides._sldIdLst)
    cfg.get("fluency_fn", fluency)(
        prs, focus, cfg["fluency_model"], cfg["fluency_turn"],
        cfg["fluency_practice"])
    if row:
        # The teacher sees the row's full wording; the slide shows the title.
        tf = prs.slides[before].notes_slide.notes_text_frame
        tf.text = tf.text + "\n\nSCOPE AND SEQUENCE ROW: %s - %s" % (
            row["id"], row["goal"].replace("−", "-").replace("×", "x")
            .replace("÷", "divided by"))
    if title:
        # every example after the divider shows the page students write on
        for index in range(before + 1, len(prs.slides._sldIdLst)):
            book_title(prs.slides[index], title)

    # Launch 'I Do': learning intention first, then the hook and Our Week,
    # the words, and the modelling.
    stage_chevron(launch_needs(prs, cfg["launch_title"], cfg["launch_materials"],
                               cfg["launch_notes"]), "Launch", "I Do")
    li_sc_slide(prs, cfg["intention"], cfg["criteria"], cfg["li_notes"])
    cfg["launch"](prs)
    if cfg.get("word_a"):
        vocab_week(prs, cfg)
        cfg["vocab_a"](prs)
        cfg["vocab_b"](prs)
    for builder in cfg["i_do"]:
        builder(prs)
    cfg["hinge_1"](prs)
    cfg["reteach_1"](prs)

    # Explore 'We Do'.
    stage_chevron(explore_needs(prs, cfg["explore_title"], cfg["practice_href"],
                                cfg["explore_notes"],
                                label=cfg.get("explore_label", "Practice Sheet"),
                                extra_links=cfg.get("explore_links", ())),
                  "Explore", "We Do")
    for builder in cfg["we_do"]:
        builder(prs)
    cfg["hinge_2"](prs)
    cfg["reteach_2"](prs)

    # Summarise 'You Do'.
    summary = cfg["summarise"]
    summarise_divider(prs, summary["title"], summary["materials"], summary["steps"],
                      summary["notes"])
    # The book set-out slides (I Do, We Do, gluing in) go here, after the
    # divider; they are built once the Your Turn has given its Core questions.
    set_out_at = len(prs.slides._sldIdLst)
    LAST_YOU_DO.clear()
    # A Session 5 rotation goes BEFORE the Your Turn slide: the teacher reaches
    # the rotation instructions without clicking through (and showing) every
    # answer, and the Your Turn slide then stays up, answers hidden, as the
    # Your Turn station for both rounds.
    rotation = cfg.get("after_you_do", ())
    for builder in rotation:
        builder(prs)
    you = cfg["you_do_1"](prs)
    if rotation and you is not None:
        tf = you.notes_slide.notes_text_frame
        text = tf.text.replace(
            "Reveal each answer when most of the room has it.",
            "Leave this slide up, answers hidden, for both rotation rounds. "
            "Reveal\n(a) to (h) after round 2, before the exit ticket, so every "
            "group can\ntick or fix.")
        tf.text = text
    if cfg.get("you_do_2"):
        cfg["you_do_2"](prs)
    if LAST_YOU_DO:
        import _book_setout
        _book_setout.add(prs, cfg, set_out_at, dict(LAST_YOU_DO))

    exit_sl = exit_slide(prs, cfg["exit_prompt"], cfg["exit_questions"],
                         cfg["exit_blanks"], cfg["exit_notes"],
                         title="Exit Ticket: Show what you know",
                         icon_name="whiteboard",
                         question_size=cfg.get("exit_size", 20))
    if cfg.get("exit_draw"):
        cfg["exit_draw"](exit_sl)
    reflect = reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                            cfg["reflect_notes"])
    stage_chevron(reflect, "Summarise", "You Do")
    dce_relabel(prs)
    return header
