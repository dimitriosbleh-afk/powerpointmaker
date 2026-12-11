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
import _algb_vis as AL

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

LINK_BLUE = RGBColor(0x1B, 0x55, 0xA0)
NL = chr(10)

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
               line_size=18, head_h=0.50):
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
                        "%s  -  %s" % (name, label), size=19, bold=True,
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


def curriculum_slide(prs, curriculum, note_lines):
    """Strip the template's own VC2.0 table and write this unit's descriptors.

    `curriculum` is a list of (level title, [descriptors], [I can progressions]),
    one entry per column, left to right.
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

    for col, (level, descriptors, progressions) in enumerate(curriculum):
        set_cell(table.cell(0, col), level)
        _bullet_cell(table.cell(1, col), descriptors, 10, donor=donors[1])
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


def explore_needs(prs, title, href, note_lines, label="Practice Sheet"):
    """The Explore 'you will need' slide, with its third column linked to the
    sheet a teacher would print for this session."""
    sl = clone_slide(prs, B_EXPLORE)
    set_runs(one(sl, "1409"), title)
    for shape in sl.shapes:
        if shape.has_table:
            cell = shape.table.cell(1, 2)
            set_cell(cell, label)
            run = cell.text_frame.paragraphs[0].runs[0]
            run.hyperlink.address = href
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
    # The CFU checkpoint is the decision the misconception click informs, so
    # it goes last, with its three bands in order.
    lines = list(note_lines)
    cfu = []
    if "CFU CHECKPOINT:" in lines:
        at = lines.index("CFU CHECKPOINT:")
        cfu = lines[at:]
        lines = lines[:at]
        while lines and lines[-1] == "":
            lines.pop()
    first_hinge = any("We Do" in line for line in cfu)
    middle = ([
        "60 to 79 percent - give the rest one example to try on their boards,",
        "and re-teach the students who chose the misconception option for 2",
        "minutes. Then everyone into the We Do.",
    ] if first_hinge else [
        "60 to 79 percent - the rest start Your Turn while you re-teach the",
        "students who chose the misconception option.",
    ])
    if cfu:
        cfu = [cfu[0], cfu[1]] + middle + [
            "Below 60 percent - teach the re-teach slide to everyone next."]
    notes(sl, NL.join(lines + [
        "",
        "CLICK %d - the common misconception, and why students fall for it."
        % len(steps),
    ] + ([""] + cfu if cfu else []) + ["", click_note(len(steps))]))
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
        ex_h = part.get("ex_h", 1.55)
        _example_box(sl, x + 0.12, top + 1.42, col_w - 0.24, ex_h, part["worked"])

        qy = top + 1.42 + ex_h + 0.10
        row_h = (top + height - 0.16 - qy) / float(len(part["questions"]))
        for q_index, (question, answer) in enumerate(part["questions"]):
            ry = qy + q_index * row_h
            textbox(sl, x + 0.14, ry, col_w - 0.28, 0.36,
                    "%s  %s" % ("(%s)" % "abcdefghijkl"[index * 3 + q_index],
                                question),
                    size=part.get("q_size", 17), bold=True, color=BLACK)
            reveal.append(capture(sl, lambda x=x, ry=ry, answer=answer,
                                  size=part.get("a_size", 16): textbox(
                sl, x + 0.48, ry + 0.37, col_w - 0.62, 0.32, answer, size=size,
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
              note_lines, x=1.45, y=2.30, scale=1.0):
    """Vertical subtraction built one column at a time, a click per step.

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
    A.alg_frame(sl, x, y, headers, top, bottom, "-", scale=scale)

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
                       footer="Set out every one in columns. Ones first."):
    """Worked example plus a graded set, answers revealed one click each.

    worked: dict(headers, top, bottom, answer, above, strikes, caption, hints)
    questions: list of (prompt, answer), easiest first.
    """
    sl = white_slide(prs, title, icon_name="gridbook")

    def draw_worked(sl_, px, py):
        A.alg_set_out(sl_, px + 1.05, py + 0.14, worked["headers"], worked["top"],
                      worked["bottom"], "-", answer=worked["answer"],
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
        flag  = index or [index, ...]   red ring and rename note under each box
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
            flags = step.get("flag")
            if flags is not None and not isinstance(flags, (list, tuple)):
                flags = [flags]
            # Every rename gets its own ring and label. Labels are one box
            # pitch wide so neighbouring renames never collide.
            for flag in flags or ():
                fx = AL.seq_x(x, flag, SEQ_BOX_W, SEQ_GAP)
                made.append(AL.ring(sl, fx + SEQ_BOX_W / 2.0, y + 0.40,
                                    SEQ_BOX_W + 0.16, 0.94, color=RED))
                made.append(textbox(sl, fx - SEQ_GAP / 2.0 + 0.01, y + 0.90,
                                    SEQ_BOX_W + SEQ_GAP - 0.02, 0.36,
                                    "rename", size=13, bold=True, color=RED,
                                    align=PP_ALIGN.CENTER))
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
                  cfg["explore_notes"])
    for builder in cfg["i_do"]:
        builder(prs)

    cfg["hinge_1"](prs)
    cfg["reteach_1"](prs)
    for builder in cfg["we_do"]:
        builder(prs)
    cfg["hinge_2"](prs)
    cfg["reteach_2"](prs)

    cfg["you_do_1"](prs)
    cfg["you_do_2"](prs)

    exit_slide(prs, cfg["exit_prompt"], cfg["exit_questions"], cfg["exit_blanks"],
               cfg["exit_notes"], title="Exit Ticket: Show what you know",
               icon_name="whiteboard", question_size=cfg.get("exit_size", 20))
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    return header
