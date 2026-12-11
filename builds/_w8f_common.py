"""
Week 8 fractions unit - shared frames, front matter and the session assembler.

Imported by builds/build_catch_w8_fractions_unit.py; the per-session content lives
in _w8f_s1.py ... _w8f_s4.py, each exporting one SESSION_N config dict.
"""

import copy
import os

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

from _catch_lib import (
    B_LI_SC, B_SUMMARISE, B_VOCAB_TITLE, BLACK, BLUE, CHALK, GREEN, ORANGE, RED,
    WHITE, YELLOW, add_shape, capture, click_note, click_reveal, clone_para,
    divider_fluency, divider_review, division_slide, exit_slide,
    fluency_practice_slide, hinge_slide, icon, li_sc_slide, link_cell_to_slide,
    needs_explore, needs_launch, notes, one, optional_icon, overview_cell, set_cell,
    set_para, set_runs, section_header, textbox, white_slide, you_do_slide,
)
import _frac_vis as V

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

TERM_LINE = "Challenge     Week 8, Term 3, 2026"
UNIT_LINE = "Sessions 1 to 4 - Number: Understanding & Operating with Fractions"
YEAR_LEVEL = "Year 6"

TOPIC = {
    1: "Comparing and Ordering Fractions",
    2: "Comparing Related-Denominator Fractions",
    3: "Adding and Subtracting Fractions",
    4: "Real-World Fraction Problems",
}
PRACTICE_NAME = {
    1: "Comparing Fractions Practice",
    2: "Renaming and Comparing Practice",
    3: "Adding and Subtracting Practice",
    4: "Fraction Word Problems Practice",
}


def practice_link(session):
    return "Resources/Session %d %s.pdf" % (session, PRACTICE_NAME[session])


# --------------------------------------------------------------------------------------
# Front matter
# --------------------------------------------------------------------------------------

CURRICULUM = [
    ("Level 4", [
        "Find equivalent representations of fractions using related denominators "
        "and make connections between fraction and decimal notation.",
        "Count by quarters, halves and thirds, including mixed numerals; locate and "
        "represent these fractions as numbers on number lines.",
    ], [
        "I can name the denominator as the size of each piece and the numerator as "
        "the count of pieces.",
        "I can place halves, quarters and thirds on a number line from 0 to 1.",
        "I can find an equivalent fraction using a related denominator, such as "
        "1/2 = 2/4.",
    ]),
    ("Level 5", [
        "Compare and order fractions with the same and related denominators "
        "including mixed numerals, applying knowledge of factors and multiples; "
        "represent these fractions on a number line.",
        "Solve problems involving addition and subtraction of fractions with the "
        "same or related denominators, using different strategies.",
    ], [
        "I can compare fractions with the same denominator by comparing the "
        "numerators.",
        "I can rename one fraction so that two related fractions share a "
        "denominator, then compare or order them.",
        "I can add and subtract fractions with the same or related denominators.",
    ]),
    ("Level 6", [
        "Apply knowledge of equivalence to compare, order and represent common "
        "fractions including halves, thirds and quarters on the same number line "
        "and justify reasoning.",
        "Solve problems involving addition and subtraction of fractions using "
        "knowledge of equivalent fractions.",
    ], [
        "I can order a set of fractions with different denominators on one number "
        "line and justify the order.",
        "I can find a common denominator for two unrelated fractions and use it to "
        "add or subtract them.",
        "I can solve a word problem by choosing the operation, renaming, and "
        "checking the answer makes sense.",
    ]),
    ("Level 7", [
        "Find equivalent representations of rational numbers and represent "
        "positive and negative rational numbers on a number line.",
        "Use the 4 operations with positive rational numbers including fractions "
        "and decimals to solve problems using efficient calculation strategies.",
    ], [
        "I can move between fractions, decimals and percentages for the same "
        "quantity.",
        "I can add and subtract fractions efficiently by choosing the lowest common "
        "denominator.",
        "I can solve multi-step problems with fractions and justify each step.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4"],
    ["DAILY REVIEW", "The four operations", "The four operations",
     "Fractions and decimals", "Fractions, decimals and measurement"],
    ["FLUENCY (PLC)", "Decimal division", "Decimal division", "Decimal division",
     "Decimal division"],
    ["LESSON FOCUS", "Comparing and ordering fractions",
     "Comparing related-denominator fractions",
     "Adding and subtracting fractions", "Real-world fraction problems"],
    ["RESOURCES", "Enabling Scaffold\nPractice\nExtension",
     "Enabling Scaffold\nPractice\nExtension",
     "Enabling Scaffold\nPractice\nExtension",
     "Enabling Scaffold\nPractice\nExtension"],
]

TITLE_NOTES = [
    "SAY:",
    "- Four sessions this week, all about fractions.",
    "- We compare them, order them, rename them, then add and subtract them.",
    "",
    "DO:",
    "- Have whiteboards, markers and the printed fraction wall ready every session.",
    "",
    "TEACHER NOTES:",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Print the Practice, Enabling Scaffold and Extension for each session from",
    "the Resources folder.",
]


def _bullet_cell(cell, lines, size, bold=False):
    """Rewrite a curriculum cell as dot points, keeping the template's run format."""
    tf = cell.text_frame
    tf.word_wrap = True
    first = tf.paragraphs[0]
    rpr = copy.deepcopy(first.runs[0]._r.get_or_add_rPr()) if first.runs else None
    ppr = copy.deepcopy(first._p.get_or_add_pPr())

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
    """Strip the template's addition/subtraction VC2.0 table and set the fraction one."""
    slide = prs.slides[1]
    table = next(shape for shape in slide.shapes if shape.has_table).table
    for col, (level, descriptors, progressions) in enumerate(CURRICULUM):
        set_cell(table.cell(0, col), level)
        _bullet_cell(table.cell(1, col), descriptors, 9)
        _bullet_cell(table.cell(2, col), progressions, 8)
    notes(slide, "\n".join([
        "TEACHER NOTES:",
        "Victorian Curriculum 2.0 content descriptors for fractions, Levels 4 to 7.",
        "Row 2 is the content descriptor. Row 3 is the matching I can progression.",
        "Year 6 sits in the Level 6 column; the columns either side show where the",
        "class has come from and where it is heading.",
    ]))
    return slide


def overview_slide(prs):
    """Rebuild the weekly overview from this unit's own content.

    The template's last column is a vertically merged NAPLAN cell; this week has
    four sessions, so the merge is split, that column removed, and the remaining
    five widened to fill the same space.
    """
    slide = prs.slides[2]
    graphic = next(shape for shape in slide.shapes if shape.has_table)
    table = graphic.table

    for row in range(len(table.rows)):
        cell = table.cell(row, 5)
        if cell.is_merge_origin:
            cell.split()

    # The exported graphicFrame width is smaller than the real table, so the new
    # column width has to come from the grid, not from graphic.width.
    total = sum(column.width for column in table.columns)

    grid = table._tbl.tblGrid
    grid.remove(grid[5])
    for row in table._tbl.tr_lst:
        row.remove(row.tc_lst[5])

    each = int(total / 5)
    for column in table.columns:
        column.width = each
    graphic.width = each * 5
    table.rows[3].height = Inches(1.05)

    # The template's session columns carry different fills and run sizes; copy
    # column 1's formatting across so the four sessions look identical.
    for r in range(len(table.rows)):
        donor = table.cell(r, 1)
        donor_tc_pr = donor._tc.tcPr
        donor_para = donor.text_frame.paragraphs[0]
        donor_rpr = (copy.deepcopy(donor_para.runs[0]._r.get_or_add_rPr())
                     if donor_para.runs else None)
        for c in (2, 3, 4):
            target = table.cell(r, c)
            if donor_tc_pr is not None:
                existing = target._tc.tcPr
                if existing is not None:
                    target._tc.remove(existing)
                target._tc.append(copy.deepcopy(donor_tc_pr))
            para = target.text_frame.paragraphs[0]
            if donor_rpr is not None and para.runs:
                run = para.runs[0]._r
                old = run.find(qn("a:rPr"))
                if old is not None:
                    run.remove(old)
                run.insert(0, copy.deepcopy(donor_rpr))

    for r, row in enumerate(WEEKLY_OVERVIEW):
        for c, text in enumerate(row):
            cell = overview_cell(table.cell(r, c), text)
            if r and c:
                for para in cell.text_frame.paragraphs:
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


def review_slide(prs, title, icon_name, draw, note_lines, prompt=None):
    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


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
        sl, 0.95, 5.60, 11.45, misc_heading, misc_body, h=1.30)))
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
    sl = clone_slide_vocab(prs)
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


def clone_slide_vocab(prs):
    from _catch_lib import clone_slide
    return clone_slide(prs, B_VOCAB_TITLE)


def reflect_slide(prs, criteria, question, note_lines):
    from _catch_lib import clone_slide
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
# Daily Review visuals shared across sessions
# --------------------------------------------------------------------------------------

COL_W = 1.05
HEAD_H = 0.52
ROW_H = 0.72


def column_frame(sl, x, y, headers, top_digits, bottom_digits, op):
    """Place-value headers, two rows of digits, an operator and a rule underneath."""
    made = []
    for i, head in enumerate(headers):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * COL_W, y, COL_W, HEAD_H)
        cell.fill.solid()
        cell.fill.fore_color.rgb = BLUE
        cell.line.color.rgb = WHITE
        cell.line.width = Pt(1.0)
        tf = cell.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = head
        run.font.size = Pt(20)
        run.font.bold = True
        run.font.name = "Arial"
        run.font.color.rgb = WHITE
        made.append(cell)

    for row, digits in enumerate((top_digits, bottom_digits)):
        for i, digit in enumerate(digits):
            made.append(textbox(sl, x + i * COL_W, y + HEAD_H + row * ROW_H, COL_W,
                                ROW_H, digit, size=34, color=BLACK,
                                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    made.append(textbox(sl, x - 0.72, y + HEAD_H + ROW_H, 0.62, ROW_H, op, size=34,
                        bold=True, color=BLACK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE))

    rule = sl.shapes.add_connector(
        1, Inches(x - 0.72), Inches(y + HEAD_H + 2 * ROW_H + 0.04),
        Inches(x + len(headers) * COL_W), Inches(y + HEAD_H + 2 * ROW_H + 0.04))
    rule.line.color.rgb = BLACK
    rule.line.width = Pt(2.5)
    made.append(rule)
    return made


def column_answer(sl, x, y, index, digit, color=GREEN):
    return textbox(sl, x + index * COL_W, y + HEAD_H + 2 * ROW_H + 0.10, COL_W, ROW_H,
                   digit, size=34, bold=True, color=color, align=PP_ALIGN.CENTER,
                   anchor=MSO_ANCHOR.MIDDLE)


def column_rename(sl, x, y, index, digit, row=0):
    """The small red renamed digit written into a column."""
    return textbox(sl, x + index * COL_W - 0.20, y + HEAD_H + row * ROW_H - 0.06, 0.42,
                   0.36, digit, size=17, bold=True, color=RED, align=PP_ALIGN.CENTER)


def array_grid(sl, x, y, cols, rows, cell=0.30, split_after=None,
               fill_a=ORANGE, fill_b=BLUE):
    """A cols x rows array of squares, optionally split into two colours after a row."""
    made = []
    for r in range(rows):
        for c in range(cols):
            square = add_shape(sl, MSO_SHAPE.RECTANGLE, x + c * cell, y + r * cell,
                               cell, cell)
            square.fill.solid()
            square.fill.fore_color.rgb = (
                fill_a if (split_after is None or r < split_after) else fill_b)
            square.line.color.rgb = WHITE
            square.line.width = Pt(1.0)
            made.append(square)
    return made


# --------------------------------------------------------------------------------------
# Number Fluency - decimal division in the division bracket
# --------------------------------------------------------------------------------------

FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Dividing a decimal by a single digit.",
    "- Set it out in the division bracket and keep the point lined up.",
    "- When a column has something left over we RENAME it into the next column.",
    "- 1 one becomes 10 tenths. 1 ten becomes 10 ones.",
    "",
    "DO:",
    "- Fluency books open.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry, all week. The digit does not move - it changes unit.",
    "Call it the division bracket, not the bus stop.",
]


def fluency(prs, model, turn, practice):
    divider_fluency(prs, "Renaming Into Tenths", FLUENCY_NOTE)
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

    needs_launch(prs, cfg["launch_title"], cfg["launch_notes"])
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
               icon_name="whiteboard", question_size=cfg.get("exit_size", 32))
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    return header
