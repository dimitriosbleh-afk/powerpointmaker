"""
Week 6 addition & subtraction unit - front matter, shared frames, session assembler.

Imported by builds/build_catch_w6_addsub_unit.py; the per-session content lives in
_w6as_s3.py ... _w6as_s5.py, each exporting one SESSION_N config dict.
"""

import copy
import os

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    B_SUMMARISE, B_VOCAB_TITLE, BLACK, CHALK, clone_slide, click_note, click_reveal,
    capture, divider_fluency, divider_review, division_slide, exit_slide,
    fluency_practice_slide, hinge_slide, icon, li_sc_slide, link_cell_to_slide,
    needs_explore, needs_launch, notes, one, optional_icon, overview_cell,
    section_header, set_cell, set_para, set_runs, textbox, white_slide, you_do_slide,
)
import _w6as_vis as V

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

TERM_LINE = "Challenge     Week 6, Term 3, 2026"
UNIT_LINE = "Sessions 3 to 5 - Number: Addition & Subtraction 2"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    3: "The Written Addition Algorithm",
    4: "The Written Subtraction Algorithm",
    5: "Choosing a Strategy and Checking",
}
PRACTICE_NAME = {
    3: "Addition Algorithm Practice",
    4: "Subtraction Algorithm Practice",
    5: "Choosing And Checking Practice",
}


def practice_link(session):
    return "Resources/Session %d %s.pdf" % (session, PRACTICE_NAME[session])


# --------------------------------------------------------------------------------------
# Front matter
# --------------------------------------------------------------------------------------

CURRICULUM = [
    ("Level 2", [
        "Add and subtract one- and two-digit numbers, representing problems using "
        "number sentences, and solve using part-part-whole reasoning and a variety "
        "of calculation strategies.",
        "Partition, rearrange and regroup two- and three-digit numbers in different "
        "ways to assist in calculations.",
    ], [
        "I can add and subtract two-digit numbers using parts and wholes.",
        "I can split a number into hundreds, tens and ones.",
        "I can write a number sentence for an addition or subtraction problem.",
    ]),
    ("Level 3", [
        "Add and subtract two- and three-digit numbers using place value to "
        "partition, rearrange and regroup numbers to assist in calculations "
        "without a calculator.",
        "Estimate the quantity of objects in collections and make estimates when "
        "solving problems to determine the reasonableness of calculations.",
    ], [
        "I can line the digits up in the right place value columns.",
        "I can rename 10 ones as 1 ten when a column goes past 9.",
        "I can rename 1 ten as 10 ones when there are not enough ones to subtract.",
    ]),
    ("Level 4", [
        "Develop efficient strategies and use appropriate digital tools for solving "
        "problems involving addition and subtraction, including the written "
        "algorithm.",
        "Find unknown values in numerical equations involving addition and "
        "subtraction, using the properties of numbers and operations.",
    ], [
        "I can add and subtract three-digit numbers with the written algorithm.",
        "I can rename more than once in the same calculation.",
        "I can check a subtraction by adding my answer back on.",
    ]),
    ("Level 5", [
        "Choose and use estimation and rounding to check and explain the "
        "reasonableness of calculations.",
        "Solve problems involving addition and subtraction of larger numbers using "
        "efficient mental and written strategies.",
    ], [
        "I can round numbers to estimate an answer before I calculate.",
        "I can decide whether an answer is reasonable and say why.",
        "I can choose the most efficient strategy for the numbers I am given.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2", "Session 3",
     "Session 4", "Session 5"],
    ["DAILY REVIEW", "Common Assessment Task", "Number talk", "Near doubles",
     "Money: working out change", "Money: estimate to check"],
    ["FLUENCY (PLC)", "", "", "Short division with renaming",
     "Short division with renaming", "Short division with renaming"],
    ["LESSON FOCUS", "", "", "The written addition algorithm",
     "The written subtraction algorithm",
     "Choosing a strategy and checking your answer"],
    ["RESOURCES", "", "", "Enabling Scaffold\nPractice\nExtension",
     "Enabling Scaffold\nPractice\nExtension",
     "Enabling Scaffold\nPractice\nExtension"],
]

TITLE_NOTES = [
    "SAY:",
    "- Three sessions this week, all on the written method.",
    "- We add with it, we subtract with it, then we learn to check our answers.",
    "",
    "DO:",
    "- Have whiteboards, markers and grid books ready every session.",
    "- Optional: MAB blocks for the re-teach slides.",
    "",
    "TEACHER NOTES:",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Say RENAME all week, never carry. 1 ten becomes 10 ones.",
    "Print the Practice, Enabling Scaffold and Extension for each session from",
    "the Resources folder.",
]


def _match_format(donor, target):
    """Give `target` the donor cell's fill and run format, creating a run if needed."""
    donor_pr = donor._tc.tcPr
    if donor_pr is not None:
        existing = target._tc.tcPr
        if existing is not None:
            target._tc.remove(existing)
        target._tc.append(copy.deepcopy(donor_pr))
    donor_para = donor.text_frame.paragraphs[0]
    if not donor_para.runs:
        return target
    target_para = target.text_frame.paragraphs[0]
    if not target_para.runs:
        target_para.add_run().text = ""
    run = target_para.runs[0]._r
    run.remove(run.get_or_add_rPr())
    run.insert(0, copy.deepcopy(donor_para.runs[0]._r.get_or_add_rPr()))
    return target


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
    """Replace the template's VC 2.0 table with the descriptors for this topic."""
    slide = prs.slides[1]
    table = next(shape for shape in slide.shapes if shape.has_table).table

    # The template merges the Level 4 and Level 5 progression cells. Split them so
    # every level gets its own column, and give the freed cell the donor's format.
    for row in range(len(table.rows)):
        for col in range(len(table.columns)):
            cell = table.cell(row, col)
            if cell.is_merge_origin:
                cell.split()
    for row in range(len(table.rows)):
        _match_format(table.cell(row, 2), table.cell(row, 3))

    for col, (level, descriptors, progressions) in enumerate(CURRICULUM):
        set_cell(table.cell(0, col), level)
        _bullet_cell(table.cell(1, col), descriptors, 9)
        _bullet_cell(table.cell(2, col), progressions, 8)
    notes(slide, "\n".join([
        "TEACHER NOTES:",
        "Victorian Curriculum 2.0 content descriptors for addition and subtraction,",
        "Levels 2 to 5. Row 2 is the content descriptor. Row 3 is the matching",
        "I can progression.",
        "Year 3/4 sits across the Level 3 and Level 4 columns; the columns either",
        "side show where the class has come from and where it is heading.",
    ]))
    return slide


def overview_slide(prs):
    """Rebuild the weekly overview from this unit's own content.

    The template's last column is a vertically merged NAPLAN cell. This week runs
    five sessions, so the merge is split and that column is restyled to match a
    normal session column.
    """
    slide = prs.slides[2]
    table = next(shape for shape in slide.shapes if shape.has_table).table

    for row in range(len(table.rows)):
        cell = table.cell(row, 5)
        if cell.is_merge_origin:
            cell.split()

    for row in range(len(table.rows)):
        _match_format(table.cell(row, 4), table.cell(row, 5))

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
        "Sessions 1 and 2 sit outside this deck. Sessions 3 to 5 are built here.",
        "Daily Review and Fluency keep the same shape each day so the routine is",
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
    """Point the Session 3/4/5 cells at their own Lesson header slide."""
    slide = prs.slides[2]
    table = next(shape for shape in slide.shapes if shape.has_table).table
    for index, target in enumerate(header_slides):
        link_cell_to_slide(table.cell(0, index + 3), slide, target)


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
# Number Fluency - short division with renaming
# --------------------------------------------------------------------------------------

FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Short division, three digits shared by one digit.",
    "- Set it out in the division bracket and keep the columns lined up.",
    "- When a column has something left over we RENAME it into the next column.",
    "- 1 hundred becomes 10 tens. 1 ten becomes 10 ones.",
    "",
    "DO:",
    "- Fluency books open.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry, all week. The digit does not move - it changes unit.",
    "Call it the division bracket, not the bus stop.",
]


def fluency(prs, model, turn, practice):
    divider_fluency(prs, "Renaming Across Columns", FLUENCY_NOTE)
    division_slide(prs, **model)
    division_slide(prs, **turn)
    fluency_practice_slide(prs, **practice)


# --------------------------------------------------------------------------------------
# Session assembly
# --------------------------------------------------------------------------------------

def session(prs, cfg):
    """Lesson header first, then the CATCH sequence through to Review & Reflect."""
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
               icon_name="whiteboard")
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    return header
