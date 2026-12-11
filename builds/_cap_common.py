"""
Week 9 Measurement: Capacity unit - shared frames, front matter and the session
assembler.

The source planner runs five lessons; this unit folds them into three, so each
session carries a little more than one source lesson:

    Session 1  = source lessons 1 + 2   litres, millilitres, and reading a jug
    Session 2  = source lesson  3       reading between the marks
    Session 3  = source lessons 4 + 5   mixed units, decimals, compare and order

Imported by builds/build_catch_capacity_unit.py; the per-session content lives in
_cap_s1.py, _cap_s2.py and _cap_s3.py, each exporting one SESSION_N config dict.
"""

import copy
import os

from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from pptx.oxml.ns import qn

from _catch_lib import (
    B_SUMMARISE, B_VOCAB_TITLE, BLACK, CHALK, GREEN, WHITE, capture, click_note,
    click_reveal, clone_slide, digital_box, divider_fluency, divider_review,
    division_slide, exit_slide, fluency_practice_slide, hinge_slide, icon,
    li_sc_slide, link_cell_to_slide, needs_explore, needs_launch, notes, one,
    optional_icon, overview_cell, section_header, set_cell, set_para, set_runs,
    textbox, white_slide, you_do_slide,
)
import _cap_vis as V

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

TERM_LINE = "Challenge     Week 9, Term 3, 2026"
UNIT_LINE = "Sessions 1 to 3 - Measurement: Capacity"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Litres, Millilitres and the Jug Scale",
    2: "Reading Between the Marks",
    3: "Litres and Millilitres Together",
}
PRACTICE_NAME = {
    1: "Litres Millilitres and Jugs Practice",
    2: "Reading Between the Marks Practice",
    3: "Litres and Millilitres Together Practice",
}


def practice_link(session):
    return "Resources/Session %d %s.pdf" % (session, PRACTICE_NAME[session])


# --------------------------------------------------------------------------------------
# Front matter
# --------------------------------------------------------------------------------------

CURRICULUM = [
    ("Level 2", [
        "VC2M2M01: measure and compare objects based on length, capacity and "
        "mass using appropriate uniform informal units.",
    ], [
        "I can say which of two containers holds more by pouring one into the "
        "other.",
        "I can measure how much a container holds by counting the same cup or "
        "scoop each time.",
        "I can put two or three containers in order by how much they hold.",
    ]),
    ("Level 3", [
        "VC2M3M01: identify which metric units are used to measure everyday "
        "items; use measurement to solve problems in authentic contexts.",
        "VC2M3M02: measure and compare objects using familiar metric units of "
        "length, mass and capacity, and instruments with labelled markings.",
    ], [
        "I can name millilitres and litres as the units we use for capacity.",
        "I can choose millilitres or litres for an everyday container.",
        "I can read a measuring jug when the water sits on a labelled line.",
    ]),
    ("Level 4", [
        "VC2M4M01: measure and compare objects using familiar metric units of "
        "length, mass and capacity, and instruments with unmarked or partially "
        "marked scales.",
    ], [
        "I can work out what one small space on a jug scale is worth.",
        "I can read a water level that sits between two labelled marks.",
        "I can read and write a capacity as 1 L 500 mL and as 1.5 L.",
    ]),
    ("Level 5", [
        "VC2M5M01: choose appropriate metric units when measuring length, mass "
        "and capacity; convert between units; use scaled instruments to measure "
        "and compare lengths, masses, capacities and temperatures.",
    ], [
        "I can choose a sensible measuring jug for the amount I am measuring.",
        "I can convert between millilitres and litres using 1 L = 1000 mL.",
        "I can compare and order capacities given in mixed units, and justify "
        "the order.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3"],
    ["DAILY REVIEW", "Reading mass scales", "Elapsed time, am and pm",
     "Subtraction: split the place value"],
    ["FLUENCY (PLC)", "Short division with renaming",
     "Short division with renaming", "Short division with renaming"],
    ["LESSON FOCUS", "Litres, millilitres and the jug scale",
     "Reading between the marks",
     "Litres and millilitres together, compare and order"],
    ["RESOURCES", "Enabling Scaffold\nPractice\nExtension",
     "Enabling Scaffold\nPractice\nExtension",
     "Enabling Scaffold\nPractice\nExtension"],
]

TITLE_NOTES = [
    "SAY:",
    "- Three sessions this week, all about capacity - how much a container holds.",
    "- We choose the unit, read a measuring jug, then compare and order.",
    "",
    "DO:",
    "- Have whiteboards and markers ready every session.",
    "- Keep three benchmark containers on the front bench all week: a 600 mL",
    "  bottle, a 1 L milk carton and a 2 L bottle.",
    "- Sessions 1 and 3 need a few measuring jugs for a station rotation.",
    "",
    "TEACHER NOTES:",
    "This unit follows Measurement: Mass, so students already know how to read a",
    "scale with labelled and unmarked marks. A jug is the same skill turned on",
    "its side - say that out loud in Session 1.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Print the Practice, Enabling Scaffold and Extension for each session from",
    "the Resources folder.",
]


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
        run.text = "•  " + line
        if rpr is not None:
            run._r.insert(0, copy.deepcopy(rpr))
        run.font.size = Pt(size)
        run.font.bold = bold
    return cell


def curriculum_slide(prs):
    """Strip the template's addition/subtraction VC2.0 table and set the capacity one."""
    slide = prs.slides[1]
    table = next(shape for shape in slide.shapes if shape.has_table).table

    # The template's progression row merges the Level 4 and Level 5 cells, which
    # would swallow the Level 5 column. Split every merge before writing.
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

    for col, (level, descriptors, progressions) in enumerate(CURRICULUM):
        set_cell(table.cell(0, col), level)
        _bullet_cell(table.cell(1, col), descriptors, 9, donor=donors[1])
        _bullet_cell(table.cell(2, col), progressions, 8, donor=donors[2])

    notes(slide, "\n".join([
        "TEACHER NOTES:",
        "Victorian Curriculum 2.0 content descriptors for capacity, Levels 2 to 5.",
        "Row 2 is the content descriptor. Row 3 is the matching I can progression.",
        "Year 3/4 sits across the Level 3 and Level 4 columns. Level 2 is the",
        "informal-unit work most students have already done; Level 5 is where",
        "Session 3 stretches the students who are ready.",
    ]))
    return slide


def overview_slide(prs):
    """Rebuild the weekly overview from this unit's own content.

    The template's table is built for four sessions plus a merged NAPLAN column.
    This unit runs three, so two columns are removed and the remaining four
    widened to fill the same space. The real table width comes from the column
    grid, NOT from graphic.width - the exported graphicFrame is narrower than
    the table it holds.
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
    for index in (5, 4):
        grid.remove(grid[index])
        for row in table._tbl.tr_lst:
            row.remove(row.tc_lst[index])

    each = int(total / 4)
    for column in table.columns:
        column.width = each
    graphic.width = each * 4
    table.rows[3].height = Inches(1.05)

    for r, row in enumerate(WEEKLY_OVERVIEW):
        for c, text in enumerate(row):
            overview_cell(table.cell(r, c), text)

    for r in range(len(table.rows)):
        for c in range(2, 4):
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
        for c in range(1, 4):
            for para in table.cell(r, c).text_frame.paragraphs:
                for run in para.runs:
                    run.font.underline = False
                    run.font.color.rgb = BLACK

    notes(slide, "\n".join([
        "SAY:",
        "- Here is the shape of the week.",
        "",
        "TEACHER NOTES:",
        "Click a Session heading to jump straight to that lesson.",
        "Daily Review and Fluency stay the same shape all week so the routine is",
        "predictable; only the lesson focus changes.",
        "Session 2 is the one that matters most - reading a level between the",
        "marks. It has a whole session to itself because it was the largest gap",
        "in the parallel Mass unit.",
    ]))
    return slide


def front_matter(prs):
    title = prs.slides[0]
    set_runs(one(title, "731"), TERM_LINE)
    set_runs(one(title, "734"), UNIT_LINE)
    notes(title, "\n".join(TITLE_NOTES))
    curriculum_slide(prs)
    overview_slide(prs)


def link_overview(prs, header_slides):
    """Point each Session cell at that session's Lesson N header slide."""
    slide = prs.slides[2]
    table = next(shape for shape in slide.shapes if shape.has_table).table
    for index, target in enumerate(header_slides):
        link_cell_to_slide(table.cell(0, index + 1), slide, target)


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


def built(prs, title, icon_name, draw, note_lines, prompt=None, extra_icons=()):
    """A white teaching slide that builds across clicks.

    draw(sl) returns a list of click steps (each a list of shapes). Used for Daily
    Review, Launch, I Do and We Do alike.
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    for index, name in enumerate(extra_icons):
        icon(sl, name, 10.75 - index * 1.15, 0.20, 1.05)
    if prompt:
        textbox(sl, 0.95, 1.56, 10.85, 0.48, prompt, size=21, bold=True, color=CHALK)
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
        textbox(sl, 0.95, 1.58, 11.15, 0.46, prompt, size=20, color=BLACK)
    steps = draw(sl)
    steps.append(capture(sl, lambda: V.misconception(
        sl, 0.95, 5.50, 11.45, misc_heading, misc_body, h=1.40)))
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
    """Optional re-teach slide: orange optional icon, no animation."""
    sl = white_slide(prs, "Optional Reteach: " + title)
    optional_icon(sl, 11.95, 0.18, 1.05)
    if intro:
        textbox(sl, 0.95, 1.56, 10.80, 0.50, intro, size=21, bold=True, color=CHALK)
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
# Number Fluency - short division with renaming, the same routine all week
# --------------------------------------------------------------------------------------

FLUENCY_NOTE = [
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


def fluency(prs, model, turn, practice):
    divider_fluency(prs, "Short Division with Renaming", FLUENCY_NOTE)
    division_slide(prs, **model)
    division_slide(prs, **turn)
    fluency_practice_slide(prs, **practice)


# --------------------------------------------------------------------------------------
# Session assembly
# --------------------------------------------------------------------------------------

def session(prs, cfg):
    """Order confirmed by the teacher: lesson header first, no summarise or matrix."""
    header = section_header(prs, cfg["lesson_label"], cfg["topic"], cfg["header_notes"])

    divider_review(prs, cfg["review_focus"], cfg["review_divider_notes"])
    for builder in cfg["reviews"]:
        builder(prs)

    fluency(prs, cfg["fluency_model"], cfg["fluency_turn"], cfg["fluency_practice"])

    launch_needs(prs, cfg["launch_title"], cfg["launch_materials"],
                 cfg["launch_notes"])
    cfg["launch"](prs)

    li_sc_slide(prs, cfg["intention"], cfg["criteria"], cfg["li_notes"])
    vocab_title(prs, cfg["word_a"], cfg["word_b"], cfg["mini_a"], cfg["mini_b"],
                cfg["vocab_title_notes"])
    cfg["vocab_a"](prs)
    cfg["vocab_b"](prs)

    needs_explore(prs, cfg["explore_title"], practice_link(cfg["session"]),
                  cfg["explore_notes"])
    for builder in cfg["i_do"]:
        builder(prs)

    cfg["hinge_1"](prs)
    cfg["reteach_1"](prs)
    for builder in cfg["we_do"]:
        builder(prs)
    cfg["hinge_2"](prs)
    cfg["reteach_2"](prs)

    you_do_slide(prs, cfg["you_do_title"], cfg["you_do_steps"], cfg["you_do_columns"],
                 cfg["you_do_callout"], cfg["you_do_notes"],
                 worked_draw=cfg["you_do_worked"])
    exit_slide(prs, cfg["exit_prompt"], cfg["exit_questions"], cfg["exit_blanks"],
               cfg["exit_notes"], title="Exit Ticket: Show what you know",
               icon_name="whiteboard", question_size=cfg.get("exit_size", 20))
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    return header
