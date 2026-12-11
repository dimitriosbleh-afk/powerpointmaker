"""
Week 5, Term 3 2026 - Sessions 3 to 5: Addition & Subtraction Strategies

Converts output/AddSubY34_Lesson3/4/5 (delivered previously as "New Week 5 Session 3-5")
into the Diamond Creek East "CATCH" template, in the current house format:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - division fluency uses renaming language in place-value terms, never "carry"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual representation, not just the numeric answer
  - vocabulary words carry a diagram beside them
  - teacher scripts carry a CLICK block per step

Shared machinery lives in builds/_catch_lib.py.

Usage:  python builds/build_catch_w5s345_addsub.py
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from _catch_lib import *  # noqa: F401,F403
from _catch_lib import (
    B_EXPLORE, B_FLUENCY_DIVIDER, B_HINGE, B_LAUNCH, B_LESSON_HEADER, B_LI_SC,
    B_REVIEW_DIVIDER, B_REVIEW_MATRIX, B_SUMMARISE, B_VOCAB_TITLE,
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE,
)

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Week5_Sessions3-5_AddSub")
OUT_NAME = "Sessions 3-5, Week 5 -  Number_ Addition & Subtraction.pptx"

SOURCES = {
    3: ("AddSubY34_Lesson3_Place_Value_Partitioning", "resources-session3",
        "Session 3 Lesson 3 "),
    4: ("AddSubY34_Lesson4_Jump_Strategy_Number_Line", "resources-session4",
        "Session 4 Lesson 4 "),
    5: ("AddSubY34_Lesson5_Addition_Compensation", "resources-session5",
        "Session 5 Lesson 5 "),
}
PRACTICE = {
    3: "Place Value Partitioning Practice",
    4: "Jump Strategy Practice",
    5: "Addition By Compensation Practice",
}


def resource_map():
    """{absolute source pdf: flat destination filename} across all three sessions."""
    mapping = {}
    for session, (folder, sub, prefix) in SOURCES.items():
        base = os.path.join(ROOT, "output", folder, sub)
        for stem in ("Enabling Scaffold", "Extension", "Answer Key", PRACTICE[session]):
            mapping[os.path.join(base, prefix + stem + ".pdf")] = (
                "Session %d %s.pdf" % (session, stem)
            )
    return mapping


def practice_link(session):
    return "Resources/Session %d %s.pdf" % (session, PRACTICE[session])


# --------------------------------------------------------------------------------------
# Front matter
# --------------------------------------------------------------------------------------

WEEKLY_OVERVIEW = [
    ["*Click name to jump to lesson", "Session 1", "Session 2", "Session 3",
     "Session 4", "Session 5"],
    ["DAILY REVIEW", "CAT\nCAT Pg 1\nCAT Pg 2", "Stadium Rehearsal",
     "Decimals: whole and part", "Decimals and tenths", "Decimals and tenths"],
    ["FLUENCY (PLC)", "", "", "Division", "Division", "Division"],
    ["LESSON FOCUS", "", "", "Place value partitioning for addition",
     "The jump strategy on a number line",
     "Addition by compensation (round and adjust)"],
    ["RESOURCES", "", "", "Enabling Scaffold\nExtension",
     "Enabling Scaffold\nExtension", "Enabling Scaffold\nExtension"],
]


def front_matter(prs):
    title = prs.slides[0]
    set_runs(one(title, "731"), "Challenge     Week 5, Term 3, 2026")
    set_runs(one(title, "734"), "Sessions 3 to 5 - Addition & Subtraction Strategies")
    notes(title, "\n".join([
        "SAY:",
        "- Three sessions this week: place value partitioning, the jump strategy,",
        "  then addition by compensation.",
        "",
        "TEACHER NOTES:",
        "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
        "Reveals are on-slide animations. Click to step through each worked example.",
        "Print the Enabling Scaffold and Extension for each session from Resources.",
    ]))

    overview = prs.slides[2]
    table = next(shape for shape in overview.shapes if shape.has_table).table

    # The template's last column is the NAPLAN column: vertically merged, with a
    # different fill and type size. Split it and match a normal session column.
    for r in range(len(table.rows)):
        cell = table.cell(r, 5)
        if cell.is_merge_origin:
            cell.split()

    for r in range(len(table.rows)):
        donor, target = table.cell(r, 4), table.cell(r, 5)
        donor_tc_pr = donor._tc.tcPr
        if donor_tc_pr is not None:
            existing = target._tc.tcPr
            if existing is not None:
                target._tc.remove(existing)
            target._tc.append(copy.deepcopy(donor_tc_pr))
        donor_para = donor.text_frame.paragraphs[0]
        if donor_para.runs:
            target_para = target.text_frame.paragraphs[0]
            if target_para.runs:
                run = target_para.runs[0]._r
                run.remove(run.get_or_add_rPr())
                run.insert(0, copy.deepcopy(donor_para.runs[0]._r.get_or_add_rPr()))

    for r, row in enumerate(WEEKLY_OVERVIEW):
        for c, text in enumerate(row):
            if r < len(table.rows) and c < len(table.columns):
                cell = overview_cell(table.cell(r, c), text)
                if r and c:  # body cells: drop the template's link styling
                    for para in cell.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.underline = False
                            run.font.color.rgb = BLACK


# --------------------------------------------------------------------------------------
# Daily Review: decimals
# --------------------------------------------------------------------------------------

def decimal_whole_part(prs, title, number, whole, tenths, icon_name, note_lines,
                       prompt=None):
    """A decimal split into its whole-number part and its tenths part."""
    sl = white_slide(prs, title, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.95, 1.58, 8.0, 0.50, prompt, size=21, bold=True, color=CHALK)

    numbox(sl, 1.10, 2.35, number, w=2.60, h=1.20, size=52)

    step1 = capture(sl, lambda: (
        shift_arrow(sl, 1.55, 3.70, 0.30, 0.62, ""),
        textbox(sl, 0.60, 4.45, 2.20, 0.50, whole, size=24, bold=True, color=BLUE,
                align=PP_ALIGN.CENTER),
        textbox(sl, 0.60, 4.95, 2.20, 0.45, "whole number", size=17, color=CHALK,
                align=PP_ALIGN.CENTER),
    ))
    step2 = capture(sl, lambda: (
        shift_arrow(sl, 3.05, 3.70, 0.30, 0.62, ""),
        textbox(sl, 2.30, 4.45, 2.20, 0.50, "%s tenths" % tenths, size=24, bold=True,
                color=ORANGE, align=PP_ALIGN.CENTER),
        textbox(sl, 2.30, 4.95, 2.20, 0.45, "the part", size=17, color=CHALK,
                align=PP_ALIGN.CENTER),
    ))
    step3 = capture(sl, lambda: (
        tenths_bar(sl, 6.40, 2.55, int(tenths)),
        textbox(sl, 6.40, 3.35, 4.60, 0.50, "%s out of 10 parts shaded" % tenths,
                size=19, color=CHALK, align=PP_ALIGN.CENTER),
    ))
    step4 = capture(sl, lambda: textbox(
        sl, 6.40, 4.30, 6.10, 0.70,
        "%s = %s and %s tenths" % (number, whole, tenths), size=28, bold=True,
        color=GREEN))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join(note_lines + ["", click_note(4)]))
    return sl


def tenths_slide(prs, title, shaded, icon_name, note_lines, prompt=None):
    """A bar in ten parts read as a fraction, a decimal and a count of tenths."""
    sl = white_slide(prs, title, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.95, 1.58, 9.0, 0.50, prompt, size=21, bold=True, color=CHALK)

    tenths_bar(sl, 1.10, 2.45, shaded, w=6.20, h=0.85)
    textbox(sl, 1.10, 3.45, 6.20, 0.45, "The whole is split into 10 equal parts.",
            size=19, color=CHALK, align=PP_ALIGN.CENTER)

    step1 = capture(sl, lambda: textbox(
        sl, 8.10, 2.35, 4.40, 0.70, "%d parts shaded" % shaded, size=26, bold=True,
        color=CHALK))
    step2 = capture(sl, lambda: textbox(
        sl, 8.10, 3.25, 4.40, 0.70, "%d tenths  =  %d/10" % (shaded, shaded), size=28,
        bold=True, color=ORANGE))
    step3 = capture(sl, lambda: textbox(
        sl, 8.10, 4.20, 4.40, 0.75, "= 0.%d" % shaded, size=40, bold=True, color=GREEN))
    step4 = capture(sl, lambda: textbox(
        sl, 1.10, 4.55, 6.20, 1.20,
        ["The digit after the decimal point counts tenths.",
         "0.%d means %d tenths." % (shaded, shaded)],
        size=20, color=BLACK, space_after=10))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join(note_lines + ["", click_note(4)]))
    return sl


# ======================================================================================
# SESSION 3 - Place value partitioning for addition
# ======================================================================================

def s3_launch(prs):
    sl = white_slide(prs, "214 is made of parts", icon_name="teacher")
    numbox(sl, 1.10, 1.85, "214", w=2.60, h=1.15, size=50)

    step1 = capture(sl, lambda: (
        pv_columns(sl, 1.10, 3.35, ["H", "T", "O"], [["2", "1", "4"]], col_w=0.90),
        textbox(sl, 7.10, 1.95, 5.10, 0.70, "Every digit sits in a column.", size=21,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        textbox(sl, 4.35, 3.42, 3.00, 0.45, "2 hundreds", size=19, bold=True,
                color=BLUE),
        textbox(sl, 4.35, 3.92, 3.00, 0.45, "1 ten", size=19, bold=True, color=BLUE),
        textbox(sl, 4.35, 4.42, 3.00, 0.45, "4 ones", size=19, bold=True, color=BLUE),
        textbox(sl, 7.10, 2.85, 5.10, 0.80, "The column tells you what the digit is "
                                            "worth.", size=21, color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        partition_row(sl, 1.10, 5.35, ["200", "10", "4"], box_w=1.05, gap=0.40,
                      size=24),
        textbox(sl, 7.10, 3.95, 5.10, 0.80, "So 214 is 200 and 10 and 4.", size=21,
                color=BLACK),
    ))
    step4 = capture(sl, lambda: textbox(
        sl, 7.10, 5.05, 5.10, 0.80, "Breaking a number up like this is called "
                                    "partitioning.", size=24, bold=True, color=ORANGE))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Look at 214. It is one number, but it is made of parts.",
        "",
        "CLICK 1 - the columns:",
        "- Every digit sits in a column: hundreds, tens, ones.",
        "",
        "CLICK 2 - what each digit is worth:",
        "- The 2 is 2 hundreds. The 1 is 1 ten. The 4 is 4 ones.",
        "- The column tells you what the digit is worth, not the digit on its own.",
        "",
        "CLICK 3 - write the parts:",
        "- 214 is 200 and 10 and 4.",
        "",
        "CLICK 4 - name it:",
        "- Breaking a number up like that is called partitioning.",
        "",
        "WATCH FOR:",
        "- Students reading the 1 in 214 as 'one' instead of 'one ten'.",
        "",
        click_note(4),
    ]))
    return sl


def s3_i_do_1(prs):
    sl = white_slide(prs, "Watch me: partition both numbers", icon_name="teacher")
    textbox(sl, 0.95, 1.60, 5.60, 0.55, "214 + 325", size=34, bold=True, color=BLACK)

    step1 = capture(sl, lambda: (
        textbox(sl, 0.95, 2.35, 1.30, 0.70, "214 =", size=26, bold=True, color=BLACK,
                anchor=MSO_ANCHOR.MIDDLE),
        partition_row(sl, 2.35, 2.35, ["200", "10", "4"], box_w=0.95, gap=0.38,
                      size=24),
        step_chip(sl, 7.30, 1.95, "Step 1"),
        textbox(sl, 8.85, 2.03, 3.70, 0.85, "Partition the first number.", size=20,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        textbox(sl, 0.95, 3.35, 1.30, 0.70, "325 =", size=26, bold=True, color=BLACK,
                anchor=MSO_ANCHOR.MIDDLE),
        partition_row(sl, 2.35, 3.35, ["300", "20", "5"], box_w=0.95, gap=0.38,
                      size=24),
        step_chip(sl, 7.30, 3.05, "Step 2"),
        textbox(sl, 8.85, 3.13, 3.70, 0.85, "Partition the second number.", size=20,
                color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 0.95, 4.45, 6.40, 0.50, "Hundreds under hundreds.  Tens under "
                                            "tens.  Ones under ones.", size=19,
                bold=True, color=RED),
        pv_columns(sl, 2.35, 4.95, ["H", "T", "O"], [["2", "1", "4"], ["3", "2", "5"]],
                   col_w=0.90, row_h=0.62, head_h=0.46, size=22),
        step_chip(sl, 7.30, 4.15, "Step 3"),
        textbox(sl, 8.85, 4.23, 3.70, 0.85, "Line the columns up.", size=20,
                color=BLACK),
    ))
    step4 = capture(sl, lambda: textbox(
        sl, 7.30, 5.35, 5.10, 0.90, "Matching parts are ready to add.", size=24,
        bold=True, color=ORANGE))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me. 214 plus 325. Both numbers get partitioned first.",
        "",
        "CLICK 1 - partition 214:",
        "- 214 is 200 and 10 and 4.",
        "",
        "CLICK 2 - partition 325:",
        "- 325 is 300 and 20 and 5.",
        "",
        "CLICK 3 - line them up:",
        "- Hundreds under hundreds, tens under tens, ones under ones.",
        "- If the columns do not line up, the parts will not match.",
        "",
        "CLICK 4 - what we have now:",
        "- The matching parts are ready to add. That is the next slide.",
        "",
        click_note(4),
    ]))
    return sl


def s3_i_do_2(prs):
    sl = white_slide(prs, "Watch me: add the parts, then recombine",
                     icon_name="teacher")
    textbox(sl, 0.95, 1.58, 6.00, 0.50, "214 + 325", size=30, bold=True, color=BLACK)

    step1 = capture(sl, lambda: (
        equation_row(sl, 0.95, 2.20, "200", "+", "300", "=", "500", bw=1.15, h=0.80,
                     size=26, colors={"c": BLUE}),
        step_chip(sl, 7.55, 2.25, "Hundreds", w=1.75),
        textbox(sl, 9.55, 2.33, 3.00, 0.60, "2 hundreds + 3 hundreds", size=19,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        equation_row(sl, 0.95, 3.25, "10", "+", "20", "=", "30", bw=1.15, h=0.80,
                     size=26, colors={"c": BLUE}),
        step_chip(sl, 7.55, 3.30, "Tens", w=1.75),
        textbox(sl, 9.55, 3.38, 3.00, 0.60, "1 ten + 2 tens", size=19, color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        equation_row(sl, 0.95, 4.30, "4", "+", "5", "=", "9", bw=1.15, h=0.80,
                     size=26, colors={"c": BLUE}),
        step_chip(sl, 7.55, 4.35, "Ones", w=1.75),
        textbox(sl, 9.55, 4.43, 3.00, 0.60, "4 ones + 5 ones", size=19, color=BLACK),
    ))
    step4 = capture(sl, lambda: (
        textbox(sl, 0.95, 5.35, 6.20, 0.50, "Recombine the parts:", size=20, bold=True,
                color=RED),
        partition_row(sl, 0.95, 5.85, ["500", "30", "9"], box_w=0.95, gap=0.38,
                      size=24, color=BLUE),
        textbox(sl, 7.55, 5.35, 5.00, 0.90, "214 + 325 = 539", size=32, bold=True,
                color=GREEN),
    ))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Now I add the matching parts, one column at a time.",
        "",
        "CLICK 1 - hundreds:",
        "- 2 hundreds plus 3 hundreds is 5 hundreds. That is 500.",
        "",
        "CLICK 2 - tens:",
        "- 1 ten plus 2 tens is 3 tens. That is 30.",
        "",
        "CLICK 3 - ones:",
        "- 4 ones plus 5 ones is 9 ones.",
        "",
        "CLICK 4 - recombine:",
        "- Now I put the parts back together. 500 and 30 and 9 is 539.",
        "",
        "WATCH FOR:",
        "- Students adding across columns, for example 200 plus 20.",
        "",
        click_note(4),
    ]))
    return sl


def s3_hinge_1(prs):
    sl = hinge_slide(prs, "Partition and add:  342 + 251", icon_name="whiteboard")
    textbox(sl, 1.10, 1.75, 5.60, 0.60, "342 + 251", size=34, bold=True, color=BLACK)
    textbox(sl, 7.00, 1.80, 4.90, 1.20,
            "Partition both numbers, add the matching parts, then recombine.",
            size=21, color=BLACK)

    step1 = capture(sl, lambda: (
        textbox(sl, 1.10, 2.55, 1.30, 0.65, "342 =", size=24, bold=True, color=BLACK,
                anchor=MSO_ANCHOR.MIDDLE),
        partition_row(sl, 2.45, 2.55, ["300", "40", "2"], box_w=0.90, gap=0.34,
                      size=22, box_h=0.65),
        textbox(sl, 1.10, 3.35, 1.30, 0.65, "251 =", size=24, bold=True, color=BLACK,
                anchor=MSO_ANCHOR.MIDDLE),
        partition_row(sl, 2.45, 3.35, ["200", "50", "1"], box_w=0.90, gap=0.34,
                      size=22, box_h=0.65),
    ))
    step2 = capture(sl, lambda: (
        textbox(sl, 1.10, 4.20, 1.30, 0.65, "add", size=22, bold=True, color=RED,
                anchor=MSO_ANCHOR.MIDDLE),
        partition_row(sl, 2.45, 4.20, ["500", "90", "3"], box_w=0.90, gap=0.34,
                      size=22, box_h=0.65, color=BLUE),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 1.10, 5.20, 6.20, 0.70, "342 + 251 = 593", size=32, bold=True,
                color=GREEN),
        pv_columns(sl, 7.60, 3.35, ["H", "T", "O"], [["5", "9", "3"]], col_w=0.90,
                   row_h=0.70, head_h=0.50, size=24),
        textbox(sl, 7.60, 4.65, 2.70, 0.45, "500 + 90 + 3", size=18, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER),
        icon(sl, "tick", 11.10, 3.55, 0.95),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn on whiteboards. 342 plus 251.",
        "- Partition both numbers, add the matching parts, then put them back together.",
        "",
        "DO:",
        "- Say 'Show me on three, two, one.' Students chin their boards.",
        "- Scan for 593 before you click.",
        "",
        "CLICK 1 - the two partitions:",
        "- 342 is 300 and 40 and 2. 251 is 200 and 50 and 1.",
        "",
        "CLICK 2 - add the matching parts:",
        "- 500, 90 and 3.",
        "",
        "CLICK 3 - recombine and check:",
        "- 500 and 90 and 3 is 593. Read the columns: 5 hundreds, 9 tens, 3 ones.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more have 593.",
        "PIVOT if students add across columns or lose a part.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s3_reteach_blocks(prs):
    sl = white_slide(prs, "Another way: group the blocks")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 8.0, 0.50, "342 + 251 with base ten blocks", size=22,
            bold=True, color=CHALK)

    rows = [("Flats (hundreds)", "3 + 2 = 5 flats", "500", 2.30),
            ("Rods (tens)", "4 + 5 = 9 rods", "90", 3.45),
            ("Units (ones)", "2 + 1 = 3 units", "3", 4.60)]
    for label, sums, value, y in rows:
        chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, y, 2.65, 0.70)
        chip.fill.solid()
        chip.fill.fore_color.rgb = BLUE
        chip.line.fill.background()
        tf = chip.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = label
        run.font.size = Pt(16)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, 3.85, y + 0.10, 3.20, 0.50, sums, size=22, color=BLACK)
        numbox(sl, 7.25, y - 0.02, value, w=1.35, h=0.74, size=24, color=BLUE)

    textbox(sl, 0.95, 5.70, 8.00, 0.65, "500 + 90 + 3 = 593", size=32, bold=True,
            color=GREEN)
    textbox(sl, 9.10, 2.35, 3.30, 3.00,
            ["You never mix the groups.",
             "Flats join flats.",
             "Rods join rods.",
             "Units join units."],
            size=21, color=BLACK, space_after=14)
    notes(sl, "\n".join([
        "SAY:",
        "- Same question, told with blocks.",
        "- 3 flats and 2 flats is 5 flats. That is 500.",
        "- 4 rods and 5 rods is 9 rods. That is 90.",
        "- 2 units and 1 unit is 3 units.",
        "- You never mix the groups. Flats join flats, rods join rods, units join units.",
        "",
        "DO:",
        "- If you have blocks, build it. Re-check with 231 + 145.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s3_we_do(prs):
    sl = wedo_slide(prs, "Partition and add together", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)

    def column(x, a, b, parts_a, parts_b, sums, total, reveal_steps=None):
        textbox(sl, x, 1.85, 4.60, 0.55, "%s + %s" % (a, b), size=28, bold=True,
                color=BLACK)
        rows = []
        rows.append(capture(sl, lambda: (
            textbox(sl, x, 2.55, 1.15, 0.60, "%s =" % a, size=20, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, x + 1.20, 2.55, parts_a, box_w=0.85, gap=0.30, size=20,
                          box_h=0.60),
            textbox(sl, x, 3.30, 1.15, 0.60, "%s =" % b, size=20, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, x + 1.20, 3.30, parts_b, box_w=0.85, gap=0.30, size=20,
                          box_h=0.60),
        )))
        rows.append(capture(sl, lambda: (
            textbox(sl, x, 4.10, 1.15, 0.60, "add", size=20, bold=True, color=RED,
                    anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, x + 1.20, 4.10, sums, box_w=0.85, gap=0.30, size=20,
                          box_h=0.60, color=BLUE),
        )))
        rows.append(capture(sl, lambda: textbox(
            sl, x, 5.00, 4.60, 0.65, "%s + %s = %s" % (a, b, total), size=28,
            bold=True, color=GREEN)))
        if reveal_steps is None:
            for row in rows:
                pass
        return rows

    column(1.00, "214", "325", ["200", "10", "4"], ["300", "20", "5"],
           ["500", "30", "9"], "539")
    student = column(7.50, "173", "215", ["100", "70", "3"], ["200", "10", "5"],
                     ["300", "80", "8"], "388")

    click_reveal(sl, student)
    notes(sl, "\n".join([
        "SAY:",
        "- On the left is the one we did together. Use it as your model.",
        "- With your partner: 173 plus 215.",
        "- Partition both, add the matching parts, then recombine.",
        "",
        "DO:",
        "- Turn and talk for 30 seconds, then work it on whiteboards.",
        "- Take each step from the class before you click.",
        "",
        "CLICK 1 - the partitions:",
        "- 173 is 100 and 70 and 3. 215 is 200 and 10 and 5.",
        "",
        "CLICK 2 - add the matching parts:",
        "- 300, 80 and 8.",
        "",
        "CLICK 3 - recombine:",
        "- 300 and 80 and 8 is 388.",
        "",
        "WATCH FOR:",
        "- Partners who partition 173 as 100 + 7 + 3.",
        "",
        click_note(3),
    ]))
    return sl


def s3_hinge_2(prs):
    sl = hinge_slide(prs, "Which partition of 236 is correct?", icon_name="thumb")
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    def option(x, letter, parts):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.12, 5.10, 2.05)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        badge = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.22, 2.30, 0.85, 0.70)
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(0x6F, 0xBF, 0x52)
        badge.line.fill.background()
        tf = badge.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = letter
        run.font.size = Pt(28)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 1.28, 2.42, 3.60, 0.50, "236 =", size=22, bold=True,
                color=CHALK)
        partition_row(sl, x + 0.35, 3.20, parts, box_w=1.15, gap=0.40, size=24,
                      box_h=0.75)

    option(0.90, "A", ["200", "30", "6"])
    option(7.00, "B", ["200", "3", "6"])

    step1 = capture(sl, lambda: (
        icon(sl, "tick", 1.05, 4.35, 0.80),
        icon(sl, "cross", 7.15, 4.35, 0.80),
    ))
    step2 = capture(sl, lambda: (
        textbox(sl, 2.05, 4.45, 3.90, 0.80,
                ["The 3 is in the tens column,", "so it is worth 30."], size=19,
                bold=True, color=GREEN, space_after=2),
        pv_columns(sl, 1.20, 5.45, ["H", "T", "O"], [["2", "3", "6"]], col_w=0.85,
                   row_h=0.60, head_h=0.44, size=20),
        textbox(sl, 3.85, 5.60, 2.60, 0.85, "200  30  6", size=20, bold=True,
                color=GREEN),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 8.15, 4.45, 3.90, 0.80,
                ["B reads the 3 as 3 ones.", "That loses 27."], size=19, bold=True,
                color=RED, space_after=2),
        pv_columns(sl, 7.30, 5.45, ["H", "T", "O"], [["2", "3", "6"]], col_w=0.85,
                   row_h=0.60, head_h=0.44, size=20),
        textbox(sl, 9.95, 5.60, 2.60, 0.85, "200  3  6  =  209", size=20, bold=True,
                color=RED),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Finger vote. Which one is the correct partition of 236?",
        "- Hold up one finger for A or two fingers for B on three.",
        "",
        "DO:",
        "- Scan the room before you click. The answer is A.",
        "",
        "CLICK 1 - the verdict:",
        "- A is correct. B is not.",
        "",
        "CLICK 2 - why A works:",
        "- The 3 sits in the tens column, so it is worth 30, not 3.",
        "",
        "CLICK 3 - what B loses:",
        "- B reads the 3 as 3 ones. That only makes 209, so 27 has gone missing.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more choose A.",
        "PIVOT if students choose B - they are reading digits, not columns.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s3_reteach_value(prs):
    sl = white_slide(prs, "Every digit has a value")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 8.0, 0.50, "Read each digit by its column.  354:", size=22,
            bold=True, color=CHALK)

    pv_columns(sl, 1.10, 2.30, ["H", "T", "O"], [["3", "5", "4"]], col_w=1.20,
               row_h=0.85, head_h=0.55, size=30)
    for i, (digit, value, words) in enumerate((("3", "300", "3 hundreds"),
                                               ("5", "50", "5 tens"),
                                               ("4", "4", "4 ones"))):
        y = 4.05 + i * 0.80
        textbox(sl, 1.10, y, 2.10, 0.60, "%s means" % digit, size=20, color=CHALK)
        textbox(sl, 3.30, y, 2.10, 0.60, words, size=20, bold=True, color=BLUE)
        numbox(sl, 5.55, y - 0.04, value, w=1.40, h=0.64, size=22, color=BLUE)

    textbox(sl, 7.60, 2.45, 4.90, 2.60,
            ["The digit tells you how many.",
             "The column tells you how much.",
             "Say the column name every time you read a digit."],
            size=21, color=BLACK, space_after=16)
    textbox(sl, 7.60, 5.35, 4.90, 0.60, "354 = 300 + 50 + 4", size=28, bold=True,
            color=GREEN)
    textbox(sl, 7.60, 6.10, 4.90, 0.55, "Re-check together:  407", size=22, bold=True,
            color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Let us slow the reading down. 354.",
        "- The 3 is in the hundreds column, so it means 3 hundreds. That is 300.",
        "- The 5 is in the tens column, so it means 5 tens. That is 50.",
        "- The 4 is in the ones column, so it means 4 ones.",
        "- The digit tells you how many. The column tells you how much.",
        "",
        "DO:",
        "- Read each digit with its column name. Re-check together with 407.",
        "- Ask what the 0 is doing in 407.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


# ======================================================================================
# SESSION 4 - The jump strategy on a number line
# ======================================================================================

def s4_launch(prs):
    sl = white_slide(prs, "Big jumps get there faster", icon_name="teacher")
    textbox(sl, 0.95, 1.58, 7.4, 0.50, "345 + 178", size=30, bold=True, color=BLACK)

    step1 = capture(sl, lambda: (
        textbox(sl, 0.95, 2.25, 11.40, 0.60,
                "Counting on by ones from 345 would take 178 counts. Too slow.",
                size=21, color=BLACK),
        textbox(sl, 0.95, 2.90, 11.40, 0.60,
                "345, 346, 347, 348, 349, 350, 351, 352, ...", size=22, bold=True,
                color=RED),
    ))
    parts = number_line(sl, 1.40, 5.15, 10.30,
                        ["345", "445", "515", "523"],
                        [(0, 1, "+100"), (1, 2, "+70"), (2, 3, "+8")])
    step2 = capture(sl, lambda: textbox(
        sl, 0.95, 3.65, 11.40, 0.60, "Instead, break 178 into 100 + 70 + 8 and take "
                                     "three big jumps.", size=21, color=BLACK))

    click_reveal(sl, [step1, step2, parts["line"]] +
                 [j for j in parts["jumps"]] +
                 [capture(sl, lambda: textbox(
                     sl, 0.95, 6.00, 11.40, 0.65,
                     "Three jumps instead of 178 counts.", size=26, bold=True,
                     color=ORANGE))])
    notes(sl, "\n".join([
        "SAY:",
        "- 345 plus 178. Imagine standing on 345 on a giant number line.",
        "",
        "CLICK 1 - the slow way:",
        "- We could count on by ones. That is 178 counts. Far too slow.",
        "",
        "CLICK 2 - the idea:",
        "- Instead we break 178 into 100 and 70 and 8, and take big jumps.",
        "",
        "CLICK 3 - the line appears:",
        "- Here is our number line, starting at 345.",
        "",
        "CLICK 4, 5, 6 - the three jumps:",
        "- Jump 100 to 445. Jump 70 to 515. Jump 8 to 523.",
        "",
        "CLICK 7 - name it:",
        "- Three jumps instead of 178 counts.",
        "",
        "TEACHER NOTES:",
        "This is an empty number line - the spacing is not to scale, the jumps are.",
        "",
        click_note(7),
    ]))
    return sl


def s4_i_do_1(prs):
    sl = white_slide(prs, "Watch me: keep one number whole", icon_name="teacher")
    textbox(sl, 0.95, 1.58, 7.4, 0.50, "345 + 178", size=30, bold=True, color=BLACK)

    parts = number_line(sl, 1.40, 5.60, 10.30, ["345", "445", "515", "523"],
                        [(0, 1, "+100"), (1, 2, "+70"), (2, 3, "+8")])
    for jump in parts["jumps"][1:]:
        for shape in jump:
            shape._element.getparent().remove(shape._element)

    step1 = capture(sl, lambda: (
        step_chip(sl, 0.95, 2.15, "Step 1"),
        textbox(sl, 2.50, 2.23, 4.30, 0.55, "Keep 345 whole. Start there.", size=21,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        step_chip(sl, 0.95, 2.90, "Step 2"),
        textbox(sl, 2.50, 2.98, 4.30, 0.55, "Break the other number.", size=21,
                color=BLACK),
        partition_row(sl, 7.20, 2.82, ["100", "70", "8"], box_w=0.90, gap=0.32,
                      size=20, box_h=0.62, color=RED),
    ))
    step3 = capture(sl, lambda: (
        step_chip(sl, 0.95, 3.65, "Step 3"),
        textbox(sl, 2.50, 3.73, 6.60, 0.55, "Take the biggest jump first: +100.",
                size=21, color=BLACK),
    ))

    click_reveal(sl, [step1, step2, step3, parts["line"], parts["jumps"][0],
                      capture(sl, lambda: textbox(
                          sl, 1.40, 6.30, 10.30, 0.60,
                          "345 + 100 = 445.  We still have 78 to add.", size=26,
                          bold=True, color=GREEN))])
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me. 345 plus 178.",
        "",
        "CLICK 1 - Step 1:",
        "- I keep 345 whole. I do not break that one. I start there.",
        "",
        "CLICK 2 - Step 2:",
        "- I break the other number instead. 178 is 100 and 70 and 8.",
        "",
        "CLICK 3 - Step 3:",
        "- Biggest jump first. That is the hundred.",
        "",
        "CLICK 4 - the line:",
        "- Here is my number line starting at 345.",
        "",
        "CLICK 5 - the first jump:",
        "- Jump 100. I land on 445.",
        "",
        "CLICK 6 - where we are up to:",
        "- 345 plus 100 is 445, and I still have 78 to add. That is the next slide.",
        "",
        "WATCH FOR:",
        "- Students breaking both numbers. Only the second number gets broken.",
        "",
        click_note(6),
    ]))
    return sl


def s4_i_do_2(prs):
    sl = white_slide(prs, "Watch me: finish the smaller jumps", icon_name="teacher")
    textbox(sl, 0.95, 1.58, 7.4, 0.50, "345 + 178", size=30, bold=True, color=BLACK)

    parts = number_line(sl, 1.40, 4.10, 10.30, ["345", "445", "515", "523"],
                        [(0, 1, "+100"), (1, 2, "+70"), (2, 3, "+8")])
    for shape in parts["jumps"][1] + parts["jumps"][2]:
        shape._element.getparent().remove(shape._element)
    parts = number_line(sl, 1.40, 4.10, 10.30, ["", "", "", ""],
                        [(1, 2, "+70"), (2, 3, "+8")])
    for shape in parts["line"]:
        shape._element.getparent().remove(shape._element)

    textbox(sl, 0.95, 2.20, 11.40, 0.55, "We have used the 100. Still to add: 70 and 8.",
            size=21, color=BLACK)

    step1 = parts["jumps"][0] + capture(sl, lambda: textbox(
        sl, 1.40, 4.90, 5.00, 0.55, "445 + 70 = 515", size=26, bold=True, color=BLUE))
    step2 = parts["jumps"][1] + capture(sl, lambda: textbox(
        sl, 6.70, 4.90, 5.00, 0.55, "515 + 8 = 523", size=26, bold=True, color=BLUE))
    step3 = capture(sl, lambda: (
        textbox(sl, 0.95, 5.65, 11.40, 0.55, "All of 178 is used:  100 + 70 + 8.",
                size=21, color=BLACK),
        textbox(sl, 0.95, 6.25, 11.40, 0.65, "345 + 178 = 523", size=32, bold=True,
                color=GREEN),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- We left off on 445, with 70 and 8 still to add.",
        "",
        "CLICK 1 - the tens jump:",
        "- Jump 70. 445 plus 70 is 515.",
        "",
        "CLICK 2 - the ones jump:",
        "- Jump 8. 515 plus 8 is 523.",
        "",
        "CLICK 3 - check we used it all:",
        "- Add my jumps: 100 and 70 and 8 is 178. All of it is used.",
        "- So 345 plus 178 is 523.",
        "",
        "DO:",
        "- Always check the jumps add back to the number you broke up.",
        "",
        "WATCH FOR:",
        "- Students who stop after two jumps and forget the ones.",
        "",
        click_note(3),
    ]))
    return sl


def s4_hinge_1(prs):
    sl = hinge_slide(prs, "Jump to add:  256 + 130", icon_name="whiteboard")
    textbox(sl, 1.10, 1.75, 6.60, 0.55,
            "Draw the number line and the jumps. Where do you land?", size=21,
            color=BLACK)

    parts = number_line(sl, 1.40, 4.20, 10.00, ["256", "356", "386"],
                        [(0, 1, "+100"), (1, 2, "+30")])
    step_line = parts["line"]
    step_a = parts["jumps"][0]
    step_b = parts["jumps"][1]
    step_c = capture(sl, lambda: (
        textbox(sl, 1.40, 5.20, 10.00, 0.70, "256 + 130 = 386", size=32, bold=True,
                color=GREEN),
        textbox(sl, 1.40, 5.95, 10.00, 0.55, "130 = 100 + 30, so two jumps.", size=21,
                color=CHALK),
        icon(sl, "tick", 11.55, 5.10, 0.95),
    ))

    click_reveal(sl, [step_line, step_a, step_b, step_c])
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn on whiteboards. 256 plus 130.",
        "- Draw the line, keep 256 whole, break the 130.",
        "",
        "DO:",
        "- Say 'Show me on three, two, one.' Scan for 386 before you click.",
        "",
        "CLICK 1 - the line:",
        "- Start on 256.",
        "",
        "CLICK 2 - first jump:",
        "- 130 is 100 and 30. Jump the hundred first. 256 plus 100 is 356.",
        "",
        "CLICK 3 - second jump:",
        "- Jump 30. 356 plus 30 is 386.",
        "",
        "CLICK 4 - the answer:",
        "- 256 plus 130 is 386.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more land on 386.",
        "PIVOT if students cannot hold the +30 jump in one go.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(4),
    ]))
    return sl


def s4_reteach_tens(prs):
    sl = white_slide(prs, "Another way: jump by ten, three times")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 10.0, 0.50,
            "If jumping +30 in one go feels tricky, jump ten at a time.", size=22,
            bold=True, color=CHALK)

    number_line(sl, 1.40, 3.55, 10.00, ["256", "356", "366", "376", "386"],
                [(0, 1, "+100"), (1, 2, "+10"), (2, 3, "+10"), (3, 4, "+10")])
    textbox(sl, 1.40, 4.45, 10.00, 0.55,
            "Same landing place. Three tens is the same as thirty.", size=22,
            color=BLACK, align=PP_ALIGN.CENTER)
    textbox(sl, 1.40, 5.20, 10.00, 0.70, "256 + 130 = 386", size=32, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, 1.40, 6.05, 10.00, 0.55, "Re-check together:  318 + 140", size=22,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- Jumping 30 in one go is quicker, but it is fine to jump ten at a time.",
        "- 356, 366, 376, 386. Count the tens with me.",
        "- You land in the same place. Three tens is the same as thirty.",
        "",
        "DO:",
        "- Count the ten-jumps aloud together, then re-check with 318 + 140.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
        "Aim to move students to one bigger jump over time.",
    ]))
    return sl


def s4_we_do(prs):
    sl = white_slide(prs, "Jump back to subtract:  482 - 150", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)
    textbox(sl, 0.95, 1.60, 9.40, 0.55,
            "With your partner: keep 482 whole, break the 150, then jump LEFT.",
            size=21, color=BLACK)

    textbox(sl, 0.95, 2.30, 5.40, 0.55, "150 = 100 + 50", size=24, bold=True,
            color=RED)
    parts = number_line(sl, 1.40, 4.30, 10.00, ["332", "382", "482"],
                        [(2, 1, "-100"), (1, 0, "-50")])

    step1 = parts["jumps"][0] + capture(sl, lambda: textbox(
        sl, 0.95, 5.25, 5.40, 0.55, "482 - 100 = 382", size=26, bold=True, color=BLUE))
    step2 = parts["jumps"][1] + capture(sl, lambda: textbox(
        sl, 6.90, 5.25, 5.40, 0.55, "382 - 50 = 332", size=26, bold=True, color=BLUE))
    step3 = capture(sl, lambda: textbox(
        sl, 0.95, 6.05, 11.40, 0.70, "482 - 150 = 332", size=32, bold=True,
        color=GREEN))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Together now. 482 take away 150.",
        "- Subtraction jumps go the other way. We jump LEFT, backwards.",
        "- Keep 482 whole. Break the 150 into 100 and 50.",
        "",
        "DO:",
        "- Turn and talk for 30 seconds, then work it on whiteboards.",
        "- Take each jump from the class before you click.",
        "",
        "CLICK 1 - jump back a hundred:",
        "- 482 take away 100 is 382.",
        "",
        "CLICK 2 - jump back fifty:",
        "- 382 take away 50 is 332.",
        "",
        "CLICK 3 - the answer:",
        "- 482 take away 150 is 332.",
        "",
        "WATCH FOR:",
        "- Partners jumping right. Ask: is the answer bigger or smaller than 482?",
        "",
        click_note(3),
    ]))
    return sl


def s4_hinge_2(prs):
    sl = hinge_slide(prs, "Which line shows  374 + 200?", icon_name="thumb")
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    def option(x, letter, labels, jumps):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.12, 5.10, 2.55)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        badge = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.22, 2.28, 0.80, 0.62)
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(0x6F, 0xBF, 0x52)
        badge.line.fill.background()
        tf = badge.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = letter
        run.font.size = Pt(26)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        number_line(sl, x + 0.55, 4.05, 4.05, labels, jumps, label_size=16)

    option(0.90, "A", ["374", "474", "574"], [(0, 1, "+100"), (1, 2, "+100")])
    option(7.00, "B", ["374", "574", "674"], [(0, 1, "+200"), (1, 2, "+100")])

    step1 = capture(sl, lambda: (
        icon(sl, "tick", 1.05, 4.85, 0.80),
        icon(sl, "cross", 7.15, 4.85, 0.80),
    ))
    step2 = capture(sl, lambda: textbox(
        sl, 2.05, 4.95, 3.90, 0.90,
        ["200 is 2 hundreds.", "Two jumps of 100 land on 574."], size=19, bold=True,
        color=GREEN, space_after=2))
    step3 = capture(sl, lambda: (
        textbox(sl, 8.15, 4.95, 3.90, 0.90,
                ["B jumps 300 altogether.", "That is 100 too far."], size=19,
                bold=True, color=RED, space_after=2),
        textbox(sl, 0.90, 6.10, 11.40, 0.65, "374 + 200 = 574", size=30, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Finger vote. Which number line shows 374 plus 200?",
        "- Hold up one finger for A or two fingers for B on three.",
        "",
        "DO:",
        "- Scan the room before you click. The answer is A.",
        "",
        "CLICK 1 - the verdict:",
        "- A is correct. B is not.",
        "",
        "CLICK 2 - why A works:",
        "- 200 is 2 hundreds, so two jumps of 100. That lands on 574.",
        "",
        "CLICK 3 - what B does wrong:",
        "- Add B's jumps: 200 and 100 is 300. That is 100 too far.",
        "- Always add your jumps back to check.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more choose A.",
        "PIVOT if students are not checking that the jumps total the number added.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s4_reteach_back(prs):
    sl = white_slide(prs, "Subtraction jumps go back")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 10.4, 0.50,
            "To take away, jump LEFT. Break the number you are taking off.", size=22,
            bold=True, color=CHALK)

    textbox(sl, 0.95, 2.35, 5.40, 0.50, "285 - 40", size=28, bold=True, color=BLACK)
    number_line(sl, 1.40, 4.10, 10.00, ["245", "265", "285"],
                [(2, 1, "-20"), (1, 0, "-20")])
    textbox(sl, 1.40, 4.95, 10.00, 0.55, "Two jumps of 20 to the left.", size=22,
            color=BLACK, align=PP_ALIGN.CENTER)
    textbox(sl, 1.40, 5.55, 10.00, 0.70, "285 - 40 = 245", size=32, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, 1.40, 6.30, 10.00, 0.50, "Re-check together:  376 - 130", size=22,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- Adding moves right along the line. Taking away moves left.",
        "- 285 take away 40. Break the 40 into 20 and 20 if that helps.",
        "- Jump back 20 to 265. Jump back 20 again to 245.",
        "",
        "DO:",
        "- Point left as you say 'take away'. Re-check with 376 - 130.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


# ======================================================================================
# SESSION 5 - Addition by compensation (round and adjust)
# ======================================================================================

def s5_launch(prs):
    sl = white_slide(prs, "199 is almost 200", icon_name="teacher")
    textbox(sl, 0.95, 1.58, 7.4, 0.50, "348 + 199", size=30, bold=True, color=BLACK)

    step1 = capture(sl, lambda: (
        numbox(sl, 1.10, 2.35, "199", w=1.80, h=0.95, size=34),
        shift_arrow(sl, 3.20, 2.55, 0.55, 0.55, "+1"),
        numbox(sl, 4.55, 2.35, "200", w=1.80, h=0.95, size=34, color=GREEN,
               line=GREEN),
        textbox(sl, 7.20, 2.40, 5.10, 0.85, "199 is only 1 away from 200.", size=21,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: textbox(
        sl, 7.20, 3.35, 5.10, 1.00,
        "200 is a FRIENDLY number. It is easy to add in your head.", size=21,
        color=BLACK))
    step3 = capture(sl, lambda: (
        textbox(sl, 1.10, 3.75, 5.60, 0.60, "348 + 200 = 548", size=30, bold=True,
                color=BLUE),
        textbox(sl, 7.20, 4.45, 5.10, 0.85, "Adding 200 is much easier than adding 199.",
                size=21, color=BLACK),
    ))
    step4 = capture(sl, lambda: (
        textbox(sl, 1.10, 4.70, 6.20, 0.60, "But I added 1 too many.", size=26,
                bold=True, color=RED),
        textbox(sl, 7.20, 5.40, 5.10, 0.90, "So I will have to give that 1 back.",
                size=24, bold=True, color=ORANGE),
    ))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- 348 plus 199. That 199 is awkward to add.",
        "",
        "CLICK 1 - how close it is:",
        "- 199 is only 1 away from 200.",
        "",
        "CLICK 2 - name it:",
        "- 200 is a friendly number. Round numbers are easy to add in your head.",
        "",
        "CLICK 3 - the easy sum:",
        "- 348 plus 200 is 548. Much easier.",
        "",
        "CLICK 4 - the catch:",
        "- But I added 1 too many, so I will have to give that 1 back.",
        "- Hold that thought. That is exactly what we learn today.",
        "",
        "TEACHER NOTES:",
        "Do not finish it here. The adjustment is modelled in the Explore.",
        "",
        click_note(4),
    ]))
    return sl


def s5_i_do_1(prs):
    sl = white_slide(prs, "Watch me: add the friendly number", icon_name="teacher")
    textbox(sl, 0.95, 1.58, 7.4, 0.50, "348 + 199", size=30, bold=True, color=BLACK)

    step1 = capture(sl, lambda: (
        step_chip(sl, 0.95, 2.25, "Step 1"),
        textbox(sl, 2.50, 2.33, 4.60, 0.55, "Find a friendly number.", size=21,
                color=BLACK),
        numbox(sl, 0.95, 3.05, "199", w=1.70, h=0.90, size=32),
        shift_arrow(sl, 2.90, 3.22, 0.50, 0.55, "+1"),
        numbox(sl, 4.15, 3.05, "200", w=1.70, h=0.90, size=32, color=GREEN,
               line=GREEN),
        textbox(sl, 7.30, 2.30, 5.10, 0.85, "199 rounds up to 200. I added 1 to get "
                                            "there.", size=21, color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        step_chip(sl, 0.95, 4.25, "Step 2"),
        textbox(sl, 2.50, 4.33, 4.60, 0.55, "Add it on.", size=21, color=BLACK),
        textbox(sl, 0.95, 5.05, 6.20, 0.70, "348 + 200 = 548", size=34, bold=True,
                color=BLUE),
        textbox(sl, 7.30, 3.40, 5.10, 0.85, "348 plus 200 is 548. That is a jump I can "
                                            "do in my head.", size=21, color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 0.95, 5.95, 7.20, 0.60, "Remember: I added 1 too many.", size=26,
                bold=True, color=RED),
        textbox(sl, 7.30, 4.50, 5.10, 1.00, "548 is not the answer yet. I still owe "
                                            "1 back.", size=21, color=BLACK),
    ))
    step4 = capture(sl, lambda: textbox(
        sl, 7.30, 5.70, 5.10, 0.90, "Keep track of what you changed.", size=24,
        bold=True, color=ORANGE))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me. 348 plus 199.",
        "",
        "CLICK 1 - Step 1, find the friendly number:",
        "- 199 rounds up to 200. I had to add 1 to get there. Remember that 1.",
        "",
        "CLICK 2 - Step 2, add it on:",
        "- 348 plus 200 is 548. That is a jump I can do in my head.",
        "",
        "CLICK 3 - the catch:",
        "- 548 is not the answer yet. I added 1 too many, so I owe 1 back.",
        "",
        "CLICK 4 - the habit:",
        "- Keep track of what you changed. That is what makes this strategy work.",
        "",
        "WATCH FOR:",
        "- Students who stop at 548. Ask: what did you change to get there?",
        "",
        click_note(4),
    ]))
    return sl


def s5_i_do_2(prs):
    sl = white_slide(prs, "Watch me: adjust the answer", icon_name="teacher")
    textbox(sl, 0.95, 1.58, 7.4, 0.50, "348 + 200 = 548", size=30, bold=True,
            color=BLUE)

    step1 = capture(sl, lambda: (
        step_chip(sl, 0.95, 2.30, "Step 3"),
        textbox(sl, 2.50, 2.38, 5.20, 0.55, "Adjust by what you changed.", size=21,
                color=BLACK),
        textbox(sl, 7.40, 2.35, 4.90, 0.90, "I rounded 199 UP by 1, so I take 1 back.",
                size=21, color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        equation_row(sl, 0.95, 3.15, "548", "-", "1", "=", "547", bw=1.20, h=0.90,
                     size=30, colors={"b": RED, "c_line": RED}),
        textbox(sl, 7.40, 3.40, 4.90, 0.90, "548 take away 1 is 547.", size=21,
                color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 0.95, 4.40, 7.20, 0.70, "348 + 199 = 547", size=34, bold=True,
                color=GREEN),
        textbox(sl, 7.40, 4.40, 4.90, 0.90, "That is the answer to the question we "
                                            "were actually asked.", size=21,
                color=BLACK),
    ))
    step4 = capture(sl, lambda: (
        rename_flag(sl, 0.95, 5.45, "Rounded UP  ->  take back", w=4.60),
        rename_flag(sl, 5.85, 5.45, "Rounded DOWN  ->  add on", w=4.60,
                    colour=GREEN),
        textbox(sl, 0.95, 6.25, 11.40, 0.60,
                "Compensation: change the number to make it easy, then undo the change.",
                size=21, bold=True, color=ORANGE),
    ))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- We had 548, but that is not the answer yet.",
        "",
        "CLICK 1 - Step 3, adjust:",
        "- I rounded 199 up by 1, so now I take 1 back.",
        "",
        "CLICK 2 - do the adjustment:",
        "- 548 take away 1 is 547.",
        "",
        "CLICK 3 - the real answer:",
        "- 348 plus 199 is 547.",
        "",
        "CLICK 4 - the rule both ways:",
        "- If you rounded UP, take back. If you rounded DOWN, add on.",
        "- That is compensation: change the number to make it easy, then undo it.",
        "",
        "WATCH FOR:",
        "- Students adjusting the wrong way and getting 549.",
        "",
        click_note(4),
    ]))
    return sl


def s5_hinge_1(prs):
    sl = hinge_slide(prs, "Friendly number, then adjust:  256 + 98",
                     icon_name="whiteboard")
    textbox(sl, 7.00, 1.80, 4.90, 1.00,
            "Add a friendly number, then adjust your answer.", size=21, color=BLACK)
    textbox(sl, 1.10, 1.80, 5.60, 0.60, "256 + 98", size=32, bold=True, color=BLACK)

    step1 = capture(sl, lambda: (
        numbox(sl, 1.10, 2.55, "98", w=1.50, h=0.80, size=28),
        shift_arrow(sl, 2.85, 2.68, 0.45, 0.50, "+2"),
        numbox(sl, 3.95, 2.55, "100", w=1.50, h=0.80, size=28, color=GREEN,
               line=GREEN),
        textbox(sl, 7.00, 3.05, 4.90, 0.60, "98 needs 2 to reach 100.", size=20,
                bold=True, color=ORANGE),
    ))
    step2 = capture(sl, lambda: textbox(
        sl, 1.10, 3.60, 6.20, 0.60, "256 + 100 = 356", size=30, bold=True, color=BLUE))
    step3 = capture(sl, lambda: (
        equation_row(sl, 1.10, 4.35, "356", "-", "2", "=", "354", bw=1.15, h=0.85,
                     size=28, colors={"b": RED, "c_line": RED}),
        textbox(sl, 7.00, 3.85, 4.90, 0.85, "I added 2 too many, so take 2 back.",
                size=20, color=BLACK),
    ))
    step4 = capture(sl, lambda: (
        textbox(sl, 1.10, 5.50, 6.20, 0.70, "256 + 98 = 354", size=32, bold=True,
                color=GREEN),
        number_line(sl, 7.05, 5.55, 4.00, ["354", "356"], [(0, 1, "back 2")],
                    label_size=15),
        icon(sl, "tick", 11.55, 5.30, 0.90),
    ))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn on whiteboards. 256 plus 98.",
        "- Find a friendly number, add it, then adjust.",
        "",
        "DO:",
        "- Say 'Show me on three, two, one.' Scan for 354 before you click.",
        "",
        "CLICK 1 - the friendly number:",
        "- 98 needs 2 to reach 100. Remember that 2.",
        "",
        "CLICK 2 - the easy sum:",
        "- 256 plus 100 is 356.",
        "",
        "CLICK 3 - adjust:",
        "- I added 2 too many, so I take 2 back. 356 take away 2 is 354.",
        "",
        "CLICK 4 - the answer:",
        "- 256 plus 98 is 354. Step back 2 on the line to see it.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more have 354.",
        "PIVOT if students add the 2 instead of taking it back.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(4),
    ]))
    return sl


def s5_reteach_overjump(prs):
    sl = white_slide(prs, "Over-jump, then step back")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 10.4, 0.50, "256 + 98 on a number line", size=22,
            bold=True, color=CHALK)

    number_line(sl, 1.60, 3.75, 9.60, ["256", "354", "356"],
                [(0, 2, "+100  (too far)"), (2, 1, "back 2")])
    textbox(sl, 1.60, 4.70, 9.60, 0.55, "Jump +100 to 356. We jumped 2 too far. "
                                        "Step back 2.", size=22, color=BLACK,
            align=PP_ALIGN.CENTER)
    textbox(sl, 1.60, 5.35, 9.60, 0.70, "256 + 98 = 354", size=32, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, 1.60, 6.15, 9.60, 0.50, "Re-check together:  427 + 99", size=22,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- Picture it as a jump that goes too far.",
        "- Jump 100 and you land on 356. But 98 is not 100, so you went 2 too far.",
        "- Step back 2 and you land on 354.",
        "",
        "DO:",
        "- Walk the jump with your finger, then step back. Re-check with 427 + 99.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
        "Different representation to the boxes: same maths on a line.",
    ]))
    return sl


def s5_we_do(prs):
    sl = white_slide(prs, "Fill up to a friendly number", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)
    textbox(sl, 0.95, 1.58, 9.40, 0.50, "With your partner:  485 + 365", size=28,
            bold=True, color=BLACK)
    textbox(sl, 0.95, 2.25, 9.40, 0.50, "This time it is the FIRST number that is "
                                        "close to a friendly number.", size=20,
            color=CHALK)

    step1 = capture(sl, lambda: (
        numbox(sl, 0.95, 2.90, "485", w=1.60, h=0.85, size=30),
        shift_arrow(sl, 2.80, 3.05, 0.50, 0.55, "+15"),
        numbox(sl, 4.05, 2.90, "500", w=1.60, h=0.85, size=30, color=GREEN,
               line=GREEN),
        textbox(sl, 7.20, 2.90, 5.10, 0.85, "485 needs 15 to reach 500.", size=21,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        textbox(sl, 0.95, 4.00, 6.20, 0.60, "500 + 365 = 865", size=30, bold=True,
                color=BLUE),
        textbox(sl, 7.20, 3.85, 5.10, 0.85, "Now the sum is easy: 500 plus 365.",
                size=21, color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        equation_row(sl, 0.95, 4.75, "865", "-", "15", "=", "850", bw=1.20, h=0.85,
                     size=28, colors={"b": RED, "c_line": RED}),
        textbox(sl, 7.20, 4.80, 5.10, 0.90, "We added 15 to get to 500, so take 15 "
                                            "back.", size=21, color=BLACK),
    ))
    step4 = capture(sl, lambda: textbox(
        sl, 0.95, 5.95, 11.40, 0.70, "485 + 365 = 850", size=34, bold=True,
        color=GREEN))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Together now. 485 plus 365.",
        "- This time it is the first number that is close to a friendly number.",
        "",
        "DO:",
        "- Turn and talk for 30 seconds, then work it on whiteboards.",
        "- Take each step from the class before you click.",
        "",
        "CLICK 1 - fill up:",
        "- 485 needs 15 to reach 500. That is the amount we change.",
        "",
        "CLICK 2 - the easy sum:",
        "- 500 plus 365 is 865.",
        "",
        "CLICK 3 - adjust:",
        "- We added 15 to get there, so we take 15 back. 865 take away 15 is 850.",
        "",
        "CLICK 4 - the answer:",
        "- 485 plus 365 is 850.",
        "",
        "WATCH FOR:",
        "- Partners who forget the adjustment and answer 865.",
        "",
        click_note(4),
    ]))
    return sl


def s5_hinge_2(prs):
    sl = hinge_slide(prs, "Smartest move for  437 + 295?", icon_name="thumb")
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    def option(x, letter, lines):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.12, 5.10, 1.60)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        badge = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.22, 2.30, 0.85, 0.70)
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(0x6F, 0xBF, 0x52)
        badge.line.fill.background()
        tf = badge.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = letter
        run.font.size = Pt(28)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 1.28, 2.34, 3.60, 1.20, lines, size=21, bold=True,
                color=CHALK, space_after=6)

    option(0.90, "A", ["Add 300,", "then take 5 back."])
    option(7.00, "B", ["Add 300,", "then add 5 more."])

    step1 = capture(sl, lambda: (
        icon(sl, "tick", 1.05, 3.90, 0.80),
        icon(sl, "cross", 7.15, 3.90, 0.80),
    ))
    step2 = capture(sl, lambda: (
        textbox(sl, 2.05, 3.98, 3.90, 0.80,
                ["295 rounded UP by 5,", "so take 5 back."], size=19, bold=True,
                color=GREEN, space_after=2),
        textbox(sl, 1.05, 5.05, 5.00, 1.10,
                ["437 + 300 = 737", "737 - 5 = 732"], size=24, bold=True, color=GREEN,
                space_after=6),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 8.15, 3.98, 3.90, 0.80,
                ["B adjusts the wrong way", "and lands 10 too high."], size=19,
                bold=True, color=RED, space_after=2),
        textbox(sl, 7.15, 5.05, 5.00, 1.10,
                ["437 + 300 = 737", "737 + 5 = 742   too big"], size=24, bold=True,
                color=RED, space_after=6),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Finger vote. Which is the smartest move for 437 plus 295?",
        "- A: add 300, then take 5 back. B: add 300, then add 5 more.",
        "- Hold up one finger for A or two fingers for B on three.",
        "",
        "DO:",
        "- Scan the room before you click. The answer is A.",
        "",
        "CLICK 1 - the verdict:",
        "- A is correct. B is not.",
        "",
        "CLICK 2 - why A works:",
        "- 295 rounded UP by 5, so we give that 5 back. 737 take away 5 is 732.",
        "",
        "CLICK 3 - what B does wrong:",
        "- B adjusts the wrong way and lands on 742. That is 10 too high.",
        "- Ask: did we add too much or too little to start with?",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more choose A.",
        "PIVOT if students adjust in the wrong direction.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s5_reteach_direction(prs):
    sl = white_slide(prs, "Which way do you adjust?")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.58, 10.4, 0.50, "Ask yourself: did I add too much, or not "
                                        "enough?", size=22, bold=True, color=CHALK)

    panels = [
        (0.85, "Rounded UP", "TAKE BACK", RED,
         ["276 + 99", "99 -> 100  (up by 1)", "276 + 100 = 376", "376 - 1 = 375"]),
        (7.00, "Rounded DOWN", "ADD ON", GREEN,
         ["276 + 102", "102 -> 100  (down by 2)", "276 + 100 = 376", "376 + 2 = 378"]),
    ]
    for x, heading, rule, colour, lines in panels:
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.30, 5.45, 4.05)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        textbox(sl, x + 0.20, 2.45, 3.00, 0.50, heading, size=21, bold=True,
                color=CHALK)
        chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 3.20, 2.42, 2.05, 0.58)
        chip.fill.solid()
        chip.fill.fore_color.rgb = colour
        chip.line.fill.background()
        tf = chip.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = rule
        run.font.size = Pt(17)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 0.25, 3.25, 4.95, 2.80, lines, size=22, color=BLACK,
                space_after=14)

    textbox(sl, 0.85, 6.50, 11.60, 0.45, "Re-check together:  354 + 199   and   "
                                         "354 + 201", size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- The only tricky part is which way to adjust. Ask yourself one question:",
        "- Did I add too much, or not enough?",
        "- If you rounded UP you added too much, so take it back.",
        "- If you rounded DOWN you did not add enough, so add it on.",
        "",
        "DO:",
        "- Read both panels together, then re-check with 354 + 199 and 354 + 201.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


# ======================================================================================
# Daily Review wrappers
# ======================================================================================

def s3_dr_model(prs):
    return decimal_whole_part(
        prs, "Decimals: whole and part", "3.4", "3", "4", "teacher",
        [
            "SAY:",
            "- A decimal has two jobs. It shows a whole number and a part of one.",
            "",
            "CLICK 1 - the whole:",
            "- The 3 sits before the point, so it is 3 whole ones.",
            "",
            "CLICK 2 - the part:",
            "- The 4 sits after the point, so it is 4 tenths. Not 4 ones. 4 tenths.",
            "",
            "CLICK 3 - see the tenths:",
            "- Here is one whole split into 10 equal parts, with 4 shaded.",
            "",
            "CLICK 4 - read it together:",
            "- 3.4 is 3 and 4 tenths.",
            "",
            "WATCH FOR:",
            "- Students reading 3.4 as 'three point four' with no idea what the 4 is worth.",
        ])


def s3_dr_turn(prs):
    return decimal_whole_part(
        prs, "Your turn: 12.6", "12.6", "12", "6", "whiteboard",
        [
            "SAY:",
            "- Your turn. 12.6. Which part is the whole number? Which part is the part?",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it. Scan before you click.",
            "",
            "CLICK 1 - the whole:",
            "- 12 whole ones.",
            "",
            "CLICK 2 - the part:",
            "- 6 tenths.",
            "",
            "CLICK 3 - see the tenths:",
            "- 6 of the 10 parts shaded.",
            "",
            "CLICK 4 - read it together:",
            "- 12.6 is 12 and 6 tenths.",
        ],
        prompt="Which is the whole? Which is the part?")


def _tenths_notes(shaded, is_model):
    lead = ([
        "SAY:",
        "- One whole, split into 10 equal parts. Each part is one tenth.",
    ] if is_model else [
        "SAY:",
        "- Your turn. Read the bar three ways.",
        "",
        "DO:",
        "- 60 seconds on whiteboards, then chin it. Scan before you click.",
    ])
    return lead + [
        "",
        "CLICK 1 - count the shaded parts:",
        "- %d parts are shaded." % shaded,
        "",
        "CLICK 2 - as tenths and as a fraction:",
        "- %d tenths, which we write as %d over 10." % (shaded, shaded),
        "",
        "CLICK 3 - as a decimal:",
        "- The same amount is 0.%d." % shaded,
        "",
        "CLICK 4 - the link:",
        "- The digit after the decimal point counts tenths.",
        "",
        "WATCH FOR:",
        "- Students reading 0.%d as %d ones." % (shaded, shaded),
    ]


def s4_dr_model(prs):
    return tenths_slide(prs, "Decimals and tenths", 3, "teacher",
                        _tenths_notes(3, True))


def s4_dr_turn(prs):
    return tenths_slide(prs, "Your turn: read the bar", 7, "whiteboard",
                        _tenths_notes(7, False),
                        prompt="Say it as tenths, as a fraction, and as a decimal.")


def s5_dr_model(prs):
    return tenths_slide(prs, "Decimals and tenths", 6, "teacher",
                        _tenths_notes(6, True))


def s5_dr_turn(prs):
    return tenths_slide(prs, "Your turn: read the bar", 9, "whiteboard",
                        _tenths_notes(9, False),
                        prompt="Say it as tenths, as a fraction, and as a decimal.")


# ======================================================================================
# Vocabulary cards
# ======================================================================================

def s3_vocab_partition(prs):
    def example(sl, x, y):
        textbox(sl, x, y - 0.05, 5.20, 0.45, "214", size=26, bold=True, color=BLACK)
        partition_row(sl, x, y + 0.50, ["200", "10", "4"], box_w=1.00, gap=0.36,
                      size=22, box_h=0.70)

    def nonexample(sl, x, y):
        textbox(sl, x, y - 0.05, 5.20, 0.45, "214", size=26, bold=True, color=BLACK)
        partition_row(sl, x, y + 0.50, ["2", "1", "4"], box_w=1.00, gap=0.36,
                      size=22, box_h=0.70, color=RED)

    return vocab_card(
        prs, "Partition",
        "Break a number into its place value parts.",
        ["200 and 10 and 4 rebuild 214."],
        ["2 and 1 and 4 only make 7.", "The columns have been ignored."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Partition means to break a number into its place value parts.",
            "- 214 partitions into 200, 10 and 4. Add those back and you get 214.",
            "- On the right the digits have been split with no place value. 2 and 1",
            "  and 4 only make 7.",
            "",
            "DO:",
            "- Say the word partition together. Then partition 365 on whiteboards.",
        ])


def s3_vocab_place_value(prs):
    def example(sl, x, y):
        pv_columns(sl, x + 0.55, y - 0.15, ["H", "T", "O"], [["2", "1", "4"]],
                   col_w=1.15, row_h=0.72, head_h=0.50, size=24)
        textbox(sl, x + 0.55, y + 1.20, 3.45, 0.45, "200      10        4", size=17,
                bold=True, color=BLUE, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        partition_row(sl, x + 0.55, y + 0.15, ["2", "1", "4"], box_w=1.15, gap=0.00,
                      size=24, box_h=0.72, color=RED)
        textbox(sl, x + 0.55, y + 1.20, 3.45, 0.45, "2          1          4", size=17,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Place Value",
        "The column a digit sits in tells you what it is worth.",
        ["The 1 is in the tens column,", "so it is worth 10."],
        ["Without columns every digit", "looks like it is worth its face value."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Place value means the column decides what a digit is worth.",
            "- The 1 in 214 is in the tens column, so it is worth 10, not 1.",
            "- Take the columns away and every digit looks the same size. That is the",
            "  mistake we are avoiding.",
            "",
            "DO:",
            "- Point to each column and name it: hundreds, tens, ones.",
        ])


def s4_vocab_number_line(prs):
    def example(sl, x, y):
        number_line(sl, x + 0.30, y + 0.65, 4.60, ["0", "100", "200", "300"], None,
                    label_size=16)

    def nonexample(sl, x, y):
        number_line(sl, x + 0.30, y + 0.65, 4.60, ["0", "300", "100", "200"], None,
                    label_size=16)

    return vocab_card(
        prs, "Number Line",
        "A line where numbers sit in order, used for jumping to add or subtract.",
        ["The numbers climb in order,", "so you can see the jumps."],
        ["These are out of order,", "so the jumps make no sense."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A number line puts numbers in order so we can jump along it.",
            "- On the left the numbers climb in order. That is what makes it useful.",
            "- On the right they are jumbled, so a jump would tell you nothing.",
            "",
            "DO:",
            "- Say the word number line together, then trace it left to right.",
        ])


def s4_vocab_jump(prs):
    def example(sl, x, y):
        number_line(sl, x + 0.40, y + 0.85, 4.40, ["345", "445"], [(0, 1, "+100")],
                    label_size=17)

    def nonexample(sl, x, y):
        textbox(sl, x, y + 0.35, 5.20, 0.90, "345, 346, 347, 348, 349, ...", size=22,
                bold=True, color=RED)
        textbox(sl, x, y + 1.15, 5.20, 0.45, "one at a time", size=17, color=CHALK)

    return vocab_card(
        prs, "Jump",
        "Moving along the number line by a chunk, not one at a time.",
        ["One jump of 100 lands on 445."],
        ["Counting on by ones is not a jump.", "It takes far too long."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A jump moves a chunk at a time, not one at a time.",
            "- One jump of 100 takes us from 345 to 445.",
            "- Counting 346, 347, 348 is not jumping. That is counting, and it is slow.",
            "",
            "DO:",
            "- Say the word jump together. Ask for the biggest jump they could take.",
        ])


def s5_vocab_friendly(prs):
    def example(sl, x, y):
        for i, (small, big) in enumerate((("99", "100"), ("199", "200"))):
            ry = y + 0.10 + i * 0.95
            numbox(sl, x + 0.30, ry, small, w=1.35, h=0.72, size=24)
            textbox(sl, x + 1.75, ry, 0.70, 0.72, "->", size=24, bold=True, color=RED,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            numbox(sl, x + 2.55, ry, big, w=1.45, h=0.72, size=24, color=GREEN,
                   line=GREEN)

    def nonexample(sl, x, y):
        numbox(sl, x + 0.30, y + 0.55, "47", w=1.35, h=0.72, size=24)
        textbox(sl, x + 1.75, y + 0.55, 0.70, 0.72, "->", size=24, bold=True,
                color=RED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        numbox(sl, x + 2.55, y + 0.55, "45", w=1.45, h=0.72, size=24, color=RED,
               line=RED)

    return vocab_card(
        prs, "Friendly Number",
        "A round number that is easy to add in your head.",
        ["99 and 199 are one step from", "a friendly hundred."],
        ["45 is not friendly.", "It is no easier to add than 47."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A friendly number is a round number that is easy to add in your head.",
            "- 99 is one step from 100. 199 is one step from 200.",
            "- 45 is not friendly. Adding 45 is no easier than adding 47.",
            "",
            "DO:",
            "- Say the word friendly number together. Ask for the friendly number near 98.",
        ])


def s5_vocab_compensation(prs):
    def example(sl, x, y):
        textbox(sl, x + 0.15, y - 0.05, 5.00, 0.45, "348 + 199", size=22, bold=True,
                color=BLACK)
        textbox(sl, x + 0.15, y + 0.45, 5.00, 0.45, "348 + 200 = 548", size=22,
                bold=True, color=BLUE)
        textbox(sl, x + 0.15, y + 0.95, 5.00, 0.45, "548 - 1 = 547", size=22,
                bold=True, color=GREEN)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.15, y - 0.05, 5.00, 0.45, "348 + 199", size=22, bold=True,
                color=BLACK)
        textbox(sl, x + 0.15, y + 0.45, 5.00, 0.45, "348 + 200 = 548", size=22,
                bold=True, color=BLUE)
        textbox(sl, x + 0.15, y + 0.95, 5.00, 0.45, "answer: 548", size=22, bold=True,
                color=RED)

    return vocab_card(
        prs, "Compensation",
        "Change a number to make it easy, then undo the change at the end.",
        ["Added 1 too many, so 1 comes", "back off. The answer is 547."],
        ["The change was never undone,", "so this answer is 1 too big."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Compensation means you change a number to make the sum easy, then undo",
            "  the change.",
            "- On the left, 1 was added to make 200, so 1 comes back off at the end.",
            "- On the right the change was never undone, so the answer is 1 too big.",
            "",
            "DO:",
            "- Say the word compensation together.",
            "",
            "WATCH FOR:",
            "- Forgetting to adjust is the main error in this lesson.",
        ])


# ======================================================================================
# Vocabulary diagrams
# ======================================================================================

def mini_partition(sl, cx, row_top):
    partition_row(sl, cx - 1.20, row_top + 0.26, ["200", "10", "4"], box_w=0.64,
                  gap=0.26, size=13, box_h=0.44)
    textbox(sl, cx - 1.30, row_top + 0.74, 2.60, 0.35, "214 = 200 + 10 + 4", size=13,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_place_value(sl, cx, row_top):
    pv_columns(sl, cx - 1.05, row_top + 0.14, ["H", "T", "O"], [["2", "1", "4"]],
               col_w=0.70, row_h=0.44, head_h=0.34, size=16, head_size=13)
    textbox(sl, cx - 1.30, row_top + 0.76, 2.60, 0.35, "200      10      4", size=13,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_number_line(sl, cx, row_top):
    number_line(sl, cx - 1.10, row_top + 0.40, 2.20, ["0", "50", "100"], None,
                tick_h=0.12, label_size=12)


def mini_jump(sl, cx, row_top):
    # The full number_line jump caption sits above the axis, which would land in the
    # header cell, so the label is drawn inside the row instead.
    textbox(sl, cx - 1.10, row_top + 0.08, 2.20, 0.32, "+100", size=13, bold=True,
            color=RED, align=PP_ALIGN.CENTER)
    number_line(sl, cx - 1.10, row_top + 0.52, 2.20, ["345", "445"], None,
                tick_h=0.12, label_size=12)


def mini_friendly(sl, cx, row_top):
    numbox(sl, cx - 1.30, row_top + 0.28, "99", w=0.90, h=0.46, size=16, line_w=1.0)
    textbox(sl, cx - 0.34, row_top + 0.28, 0.66, 0.46, "->", size=17, bold=True,
            color=RED, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    numbox(sl, cx + 0.36, row_top + 0.28, "100", w=0.94, h=0.46, size=16, color=GREEN,
           line=GREEN, line_w=1.0)
    textbox(sl, cx - 1.30, row_top + 0.80, 2.60, 0.32, "round to something easy",
            size=12, bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_compensation(sl, cx, row_top):
    textbox(sl, cx - 1.30, row_top + 0.20, 2.60, 0.34, "+ 200", size=16, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 1.30, row_top + 0.54, 2.60, 0.34, "then  - 1", size=16, bold=True,
            color=RED, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 1.30, row_top + 0.86, 2.60, 0.30, "change it, then undo it",
            size=12, bold=True, color=CHALK, align=PP_ALIGN.CENTER)



# ======================================================================================
# You Do worked examples - the method students copy into their books
# ======================================================================================

def s3_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "231 + 145", size=24, bold=True, color=BLACK)
    for row, (label, parts, colour) in enumerate((
            ("231 =", ["200", "30", "1"], BLACK),
            ("145 =", ["100", "40", "5"], BLACK),
            ("add", ["300", "70", "6"], BLUE))):
        ry = y + 0.60 + row * 0.72
        textbox(sl, x + 0.25, ry, 0.95, 0.52, label, size=18, bold=True,
                color=RED if label == "add" else BLACK, anchor=MSO_ANCHOR.MIDDLE)
        partition_row(sl, x + 1.25, ry, parts, box_w=0.72, gap=0.24, size=17,
                      box_h=0.52, color=colour)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "231 + 145 = 376", size=26, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def s4_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "234 + 120", size=24, bold=True, color=BLACK)
    textbox(sl, x + 0.25, y + 0.52, 4.45, 0.42, "Break 120 into 100 + 20.", size=17,
            color=RED)
    number_line(sl, x + 0.50, y + 2.05, 3.95, ["234", "334", "354"],
                [(0, 1, "+100"), (1, 2, "+20")], label_size=15)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "234 + 120 = 354", size=26, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def s5_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "245 + 99", size=24, bold=True, color=BLACK)
    for row, (text, colour) in enumerate((
            ("99 goes up by 1 to make 100", RED),
            ("245 + 100 = 345", BLUE),
            ("345 - 1 = 344", RED))):
        textbox(sl, x + 0.25, y + 0.62 + row * 0.62, 4.45, 0.50, text, size=19,
                bold=True, color=colour)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "245 + 99 = 344", size=26, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


FLUENCY_PRACTICE_NOTE_TAIL = [
    "",
    "DO:",
    "- Students rule up and copy the method from the left before they start.",
    "- Circulate while they work. Click each answer only once the class is ready.",
    "",
    "WATCH FOR:",
    "- Answers with no renaming shown. The working is the point, not the answer.",
]

# ======================================================================================
# Session configuration
# ======================================================================================

def _turn_notes(question, answer, steps):
    return [
        "SAY:",
        u"- Your turn. %s. Name the columns first: hundreds, tens, ones." % question,
        "- Rename any leftover into the next column.",
        "",
        "DO:",
        "- 90 seconds on whiteboards, then chin it. Scan before you click.",
    ] + steps + [
        "",
        "WATCH FOR:",
        "- Students who leave a column blank instead of writing a digit there.",
        "- Anyone saying carry. Recast it as renaming.",
    ]


SESSION_3 = dict(
    session=3,
    review_focus="Decimals: whole and part",
    review_divider_notes=[
        "SAY:",
        "- Quick warm up before we start. Today we are reading decimals.",
        "- Every decimal has a whole number part and a part smaller than one.",
        "",
        "DO:",
        "- Whiteboards and pens out. Keep this to about 5 minutes.",
    ],
    review_model=s3_dr_model,
    review_turn=s3_dr_turn,

    fluency_model=dict(
        title=u"Division with renaming: 824 ÷ 4", icon_name="teacher", divisor="4",
        digits=["8", "2", "4"],
        quotient=["2", "0", "6"],
        steps=[
            dict(q=(0, "2"), text=u"8 hundreds ÷ 4 = 2 hundreds. Nothing left over."),
            dict(q=(1, "0"), rn=(2, "2"), flag="2 tens become 20 ones",
                 text=u"2 tens ÷ 4 = 0 tens, with 2 tens left over. Write the 0 to "
                      u"hold the tens place."),
            dict(text=u"Rename the 2 tens as 20 ones.  20 ones + 4 ones = 24 ones."),
            dict(q=(2, "6"), text=u"24 ones ÷ 4 = 6 ones."),
        ],
        answer=u"824 ÷ 4 = 206", check="Check:  4 x 206 = 824",
        note_lines=[
            "SAY:",
            "- Watch me share 824 into 4 groups. Read the columns with me.",
            "",
            "CLICK 1 - hundreds:",
            "- 8 hundreds shared into 4 groups is 2 hundreds each.",
            "",
            "CLICK 2 - tens:",
            "- 2 tens shared into 4 groups is 0 tens each, with 2 tens left over.",
            "- I still write the 0. It holds the tens place. Without it we would have 26.",
            "",
            "CLICK 3 - rename:",
            "- I rename the 2 tens as 20 ones. Say it with me: 2 tens become 20 ones.",
            "- 20 ones and the 4 ones already there makes 24 ones.",
            "",
            "CLICK 4 - ones:",
            "- 24 ones shared into 4 groups is 6 ones each.",
            "",
            "CLICK 5 - answer and check:",
            "- 824 divided by 4 is 206. Check: 4 times 206 is 824.",
            "",
            "WATCH FOR:",
            "- Students dropping the zero and writing 26.",
        ]),
    fluency_turn=dict(
        title=u"Your turn: 728 ÷ 7", icon_name="whiteboard", divisor="7",
        digits=["7", "2", "8"],
        quotient=["1", "0", "4"],
        steps=[
            dict(q=(0, "1"), text=u"7 hundreds ÷ 7 = 1 hundred."),
            dict(q=(1, "0"), rn=(2, "2"), flag="2 tens become 20 ones",
                 text=u"2 tens ÷ 7 = 0 tens, with 2 tens left over. Write the 0."),
            dict(text=u"Rename the 2 tens as 20 ones.  20 ones + 8 ones = 28 ones."),
            dict(q=(2, "4"), text=u"28 ones ÷ 7 = 4 ones."),
        ],
        answer=u"728 ÷ 7 = 104", check="Check:  7 x 104 = 728",
        note_lines=_turn_notes("728 divided by 7", "104", [
            "",
            "CLICK 1 - hundreds:",
            "- 7 hundreds shared into 7 groups is 1 hundred each.",
            "",
            "CLICK 2 - tens:",
            "- 2 tens will not share into 7 groups, so 0 tens, with 2 tens left over.",
            "- Write the 0 to hold the place.",
            "",
            "CLICK 3 - rename:",
            "- 2 tens become 20 ones. 20 and 8 makes 28 ones.",
            "",
            "CLICK 4 - ones:",
            "- 28 ones shared into 7 groups is 4 ones each.",
            "",
            "CLICK 5 - the answer:",
            "- 728 divided by 7 is 104.",
        ])),

    launch_title="Prior Knowledge: Every Digit Has a Value",
    launch_notes=[
        "SAY:",
        "- In this Launch we look at what a 3-digit number is really made of.",
        "- Whiteboards ready. Grid books stay closed for now.",
        "",
        "DO:",
        "- Hand out whiteboards before you click on.",
        "",
        "TEACHER NOTES:",
        "Launch runs about 5 to 10 minutes.",
    ],
    launch=s3_launch,
    fluency_practice=dict(
        title="Fluency practice: your turn in your book",
        worked=dict(divisor="4", digits=["8", "2", "4"], quotient=["2", "0", "6"],
                    renames={2: "2"}, answer="824 divided by 4 = 206",
                    hints=["8 hundreds share into 4: 2 hundreds.",
                           "2 tens will not share: write 0, rename as 20 ones.",
                           "20 + 4 = 24 ones. 24 share into 4: 6 ones."]),
        questions=[("693 / 3 =", "231"), ("852 / 4 =", "213"),
                   ("615 / 5 =", "123"), ("918 / 9 =", "102")],
        note_lines=[
            "SAY:",
            "- Rule up in your fluency book and copy the worked example on the left.",
            "- Then work down the four questions. They get harder as you go.",
            "- Question 1 has nothing left over. Question 2 renames once.",
            "- Question 3 renames twice. Question 4 has a zero in the answer.",
        ] + FLUENCY_PRACTICE_NOTE_TAIL),

    lesson_label="Lesson 3",
    topic="Addition & Subtraction: Place Value Partitioning for Addition",
    topic_short="Place Value Partitioning for Addition",
    header_notes=[
        "SAY:",
        "- This is our explicit teaching for today.",
        "- We are partitioning numbers by place value so we can add them in parts.",
        "",
        "TEACHER NOTES:",
        "Session 3 of the week. No regrouping in the modelled examples.",
    ],
    intention="We are learning to partition numbers by place value to add them.",
    criteria=[
        "Break a 3-digit number into hundreds, tens and ones",
        "Add the hundreds, tens and ones separately",
        "Recombine the parts to find the total",
    ],
    li_notes=[
        "SAY:",
        "- Read the learning objective with me.",
        "- Three things to be able to do by the end of the lesson.",
        "- The first one is breaking a number up. Everyone can do that today.",
        "",
        "DO:",
        "- Read the success criteria together, then leave them up while you model.",
    ],
    word_a="Partition", word_b="Place Value",
    mini_a=mini_partition, mini_b=mini_place_value,
    vocab_title_notes=[
        "SAY:",
        "- Two words for today: partition, and place value.",
        "- Partition means breaking a number into its parts. Point to the bar of parts.",
        "- Place value means the column decides what a digit is worth.",
        "- Say them with me: partition. Place value.",
        "",
        "DO:",
        "- Choral response on each word, then move on. Keep this short.",
    ],
    vocab_a=s3_vocab_partition, vocab_b=s3_vocab_place_value,

    explore_title="Partitioning to Add",
    practice_href=practice_link(3),
    explore_notes=[
        "SAY:",
        "- In the Explore you will need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson.",
        "- Enabling scaffold and extension are in the same Resources folder.",
    ],
    i_do_1=s3_i_do_1, i_do_2=s3_i_do_2,
    hinge_1=s3_hinge_1, reteach_1=s3_reteach_blocks,
    we_do=s3_we_do,
    hinge_2=s3_hinge_2, reteach_2=s3_reteach_value,

    you_do_title="Your turn: partition and add",
    you_do_steps=["First: partition both numbers.", "Next: add H+H, T+T, O+O.",
                  "Then: recombine the parts."],
    you_do_columns=[
        ("mild", "Mild", ["231 + 145", "342 + 156", "415 + 172"],
         "Enabling Scaffold - place value boxes are pre-drawn."),
        ("warm", "Warm", ["517 + 263", "618 + 279", "734 + 148"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["586 + 325", "467 + 358", "Explain your parts"],
         "Extension - a column makes ten or more here."),
    ],
    you_do_worked=s3_you_do_worked,
    you_do_callout="Line up hundreds under hundreds!",
    you_do_notes=[
        "SAY:",
        "- Your turn. Partition both numbers, add the matching parts, then recombine.",
        "- Start where you are ready. Mild, warm or spicy.",
        "",
        "DO:",
        "- Circulate. Ask: what is that digit worth?",
        "- Mild students get the Enabling Scaffold. Spicy students get the Extension.",
        "",
        "WATCH FOR:",
        "- In warm and spicy a column makes ten or more, so a part has to be renamed.",
        "- Take that as a preview. The written algorithm comes later in the unit.",
    ],
    exit_prompt="Partition both numbers and add. Show your hundreds, tens and ones.",
    exit_questions=("415 + 162", "352 + 214"),
    exit_blanks=["First number: ____ + ____ + ____",
                 "Second number: ____ + ____ + ____", "Total: ____"],
    exit_notes=[
        "SAY:",
        "- Exit ticket. Two questions. Show your parts, not just the answer.",
        "",
        "DO:",
        "- Independent and silent. Collect grid books or exit slips.",
        "",
        "TEACHER NOTES:",
        "Assesses all three success criteria. Answers: 577 and 566.",
    ],
    materials="Materials: Whiteboards, Grid Books, Practice Sheet",
    instructions=["First: share how you partitioned your numbers.",
                  "Next: show the strategy 'Partition and add' in your grid book."],
    summarise_notes=[
        "SAY:",
        "- Let us pull the lesson together.",
        "- Who can tell me how they partitioned their numbers?",
        "- Why do the columns have to line up?",
        "",
        "DO:",
        "- Take two or three student explanations. Record one on the board.",
    ],
    reflect_criteria=[
        "I can break a 3-digit number into hundreds, tens and ones.",
        "I can add the hundreds, tens and ones separately.",
        "I can recombine the parts to find the total.",
    ],
    reflect_question="Turn and talk: why is 30 not the same as 3 in the number 236?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why 30 is not the same as 3 in 236.",
        "",
        "DO:",
        "- Read each goal, pause, and scan the thumbs before moving on.",
    ],
)


SESSION_4 = dict(
    session=4,
    review_focus="Decimals and tenths",
    review_divider_notes=[
        "SAY:",
        "- Quick warm up. Today we read tenths as fractions and as decimals.",
        "",
        "DO:",
        "- Whiteboards and pens out. Keep this to about 5 minutes.",
    ],
    review_model=s4_dr_model,
    review_turn=s4_dr_turn,

    fluency_model=dict(
        title=u"Division with renaming: 968 ÷ 8", icon_name="teacher", divisor="8",
        digits=["9", "6", "8"],
        quotient=["1", "2", "1"],
        steps=[
            dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
                 text=u"9 hundreds ÷ 8 = 1 hundred, with 1 hundred left over."),
            dict(text=u"Rename the 1 hundred as 10 tens.  10 tens + 6 tens = 16 tens."),
            dict(q=(1, "2"), text=u"16 tens ÷ 8 = 2 tens."),
            dict(q=(2, "1"), text=u"8 ones ÷ 8 = 1 one."),
        ],
        answer=u"968 ÷ 8 = 121", check="Check:  8 x 121 = 968",
        note_lines=[
            "SAY:",
            "- Watch me share 968 into 8 groups. Read the columns with me.",
            "",
            "CLICK 1 - hundreds:",
            "- 9 hundreds shared into 8 groups is 1 hundred each, with 1 hundred over.",
            "",
            "CLICK 2 - rename:",
            "- I cannot share 1 hundred between 8, so I rename it.",
            "- 1 hundred becomes 10 tens. Say it with me.",
            "- 10 tens and the 6 tens already there makes 16 tens.",
            "",
            "CLICK 3 - tens:",
            "- 16 tens shared into 8 groups is 2 tens each.",
            "",
            "CLICK 4 - ones:",
            "- 8 ones shared into 8 groups is 1 one each.",
            "",
            "CLICK 5 - answer and check:",
            "- 968 divided by 8 is 121. Check: 8 times 121 is 968.",
            "",
            "WATCH FOR:",
            "- Anyone saying carry. Recast it as renaming.",
        ]),
    fluency_turn=dict(
        title=u"Your turn: 855 ÷ 5", icon_name="whiteboard", divisor="5",
        digits=["8", "5", "5"],
        quotient=["1", "7", "1"],
        steps=[
            dict(q=(0, "1"), rn=(1, "3"), flag="3 hundreds become 30 tens",
                 text=u"8 hundreds ÷ 5 = 1 hundred, with 3 hundreds left over."),
            dict(text=u"Rename 3 hundreds as 30 tens.  30 tens + 5 tens = 35 tens."),
            dict(q=(1, "7"), text=u"35 tens ÷ 5 = 7 tens."),
            dict(q=(2, "1"), text=u"5 ones ÷ 5 = 1 one."),
        ],
        answer=u"855 ÷ 5 = 171", check="Check:  5 x 171 = 855",
        note_lines=_turn_notes("855 divided by 5", "171", [
            "",
            "CLICK 1 - hundreds:",
            "- 8 hundreds shared into 5 groups is 1 hundred each, with 3 hundreds over.",
            "",
            "CLICK 2 - rename:",
            "- 3 hundreds become 30 tens. 30 and 5 makes 35 tens.",
            "",
            "CLICK 3 - tens:",
            "- 35 tens shared into 5 groups is 7 tens each.",
            "",
            "CLICK 4 - ones:",
            "- 5 ones shared into 5 groups is 1 one each.",
            "",
            "CLICK 5 - the answer:",
            "- 855 divided by 5 is 171.",
        ])),

    launch_title="Prior Knowledge: Counting On Is Slow",
    launch_notes=[
        "SAY:",
        "- In this Launch we find a faster way than counting on.",
        "- Whiteboards ready. Grid books stay closed for now.",
        "",
        "DO:",
        "- Hand out whiteboards before you click on.",
    ],
    launch=s4_launch,
    fluency_practice=dict(
        title="Fluency practice: your turn in your book",
        worked=dict(divisor="8", digits=["9", "6", "8"], quotient=["1", "2", "1"],
                    renames={1: "1"}, answer="968 divided by 8 = 121",
                    hints=["9 hundreds share into 8: 1 hundred, 1 hundred over.",
                           "Rename 1 hundred as 10 tens. 10 + 6 = 16 tens.",
                           "16 tens share into 8: 2 tens. 8 ones share into 8: 1."]),
        questions=[("848 / 4 =", "212"), ("756 / 6 =", "126"),
                   ("927 / 9 =", "103"), ("675 / 5 =", "135")],
        note_lines=[
            "SAY:",
            "- Rule up in your fluency book and copy the worked example on the left.",
            "- Then work down the four questions. They get harder as you go.",
            "- Question 1 has nothing left over. Question 2 renames once.",
            "- Question 3 has a zero in the answer. Question 4 renames twice.",
        ] + FLUENCY_PRACTICE_NOTE_TAIL),

    lesson_label="Lesson 4",
    topic="Addition & Subtraction: The Jump Strategy on a Number Line",
    topic_short="The Jump Strategy on a Number Line",
    header_notes=[
        "SAY:",
        "- This is our explicit teaching for today.",
        "- We keep one number whole and jump the other one in parts.",
        "",
        "TEACHER NOTES:",
        "Session 4 of the week. Works for addition and subtraction.",
    ],
    intention="We are learning to use the jump strategy on a number line to add and "
              "subtract.",
    criteria=[
        "Break one number into hundreds, tens and ones to jump",
        "Jump along a number line to add and subtract",
        "Read the number I land on",
    ],
    li_notes=[
        "SAY:",
        "- Read the learning objective with me.",
        "- Three things to be able to do by the end of the lesson.",
        "- The first one is breaking a number up, which we did yesterday.",
        "",
        "DO:",
        "- Read the success criteria together, then leave them up while you model.",
    ],
    word_a="Number Line", word_b="Jump",
    mini_a=mini_number_line, mini_b=mini_jump,
    vocab_title_notes=[
        "SAY:",
        "- Two words for today: number line, and jump.",
        "- A number line puts numbers in order. Point to it.",
        "- A jump moves a chunk at a time, not one at a time.",
        "- Say them with me: number line. Jump.",
        "",
        "DO:",
        "- Choral response on each word, then move on. Keep this short.",
    ],
    vocab_a=s4_vocab_number_line, vocab_b=s4_vocab_jump,

    explore_title="Jumping to Add and Subtract",
    practice_href=practice_link(4),
    explore_notes=[
        "SAY:",
        "- In the Explore you will need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson.",
        "- Enabling scaffold and extension are in the same Resources folder.",
    ],
    i_do_1=s4_i_do_1, i_do_2=s4_i_do_2,
    hinge_1=s4_hinge_1, reteach_1=s4_reteach_tens,
    we_do=s4_we_do,
    hinge_2=s4_hinge_2, reteach_2=s4_reteach_back,

    you_do_title="Your turn: jump it",
    you_do_steps=["First: keep one number whole.",
                  "Next: break the other into parts.",
                  "Then: jump and read where you land."],
    you_do_columns=[
        ("mild", "Mild", ["234 + 120", "356 + 130", "271 + 210"],
         "Enabling Scaffold - number lines drawn with the jumps marked."),
        ("warm", "Warm", ["345 + 178", "263 + 125", "482 - 150"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["528 + 264", "613 - 245", "Explain your jumps"],
         "Extension - choose your own jump sizes and justify them."),
    ],
    you_do_worked=s4_you_do_worked,
    you_do_callout="Add your jumps back to check!",
    you_do_notes=[
        "SAY:",
        "- Your turn. Keep one number whole, break the other, then jump.",
        "- Start where you are ready. Mild, warm or spicy.",
        "",
        "DO:",
        "- Circulate. Ask: do your jumps add back to the number you broke up?",
        "- Mild students get the Enabling Scaffold. Spicy students get the Extension.",
        "",
        "WATCH FOR:",
        "- Students breaking both numbers instead of one.",
        "- Subtraction jumps going the wrong way.",
    ],
    exit_prompt="Use a number line and jumps. Show every jump you take.",
    exit_questions=("263 + 125", "350 - 120"),
    exit_blanks=["My jumps: ____", "I landed on: ____"],
    exit_notes=[
        "SAY:",
        "- Exit ticket. Two questions. Draw the line and show every jump.",
        "",
        "DO:",
        "- Independent and silent. Collect grid books or exit slips.",
        "",
        "TEACHER NOTES:",
        "Assesses all three success criteria. Answers: 388 and 230.",
    ],
    materials="Materials: Whiteboards, Grid Books, Practice Sheet",
    instructions=["First: share the jumps you chose.",
                  "Next: show the strategy 'Jump to add' in your grid book."],
    summarise_notes=[
        "SAY:",
        "- Let us pull the lesson together.",
        "- Who took the fewest jumps? How did you choose them?",
        "- How do you check your jumps are right?",
        "",
        "DO:",
        "- Take two or three student explanations. Record one on the board.",
    ],
    reflect_criteria=[
        "I can break one number into hundreds, tens and ones to jump.",
        "I can jump along a number line to add and subtract.",
        "I can read the number I land on.",
    ],
    reflect_question="Turn and talk: how do you check your jumps add up to the number "
                     "you broke up?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how you check your jumps.",
        "",
        "DO:",
        "- Read each goal, pause, and scan the thumbs before moving on.",
    ],
)


SESSION_5 = dict(
    session=5,
    review_focus="Decimals and tenths",
    review_divider_notes=[
        "SAY:",
        "- Quick warm up. Tenths again, as fractions and as decimals.",
        "",
        "DO:",
        "- Whiteboards and pens out. Keep this to about 5 minutes.",
    ],
    review_model=s5_dr_model,
    review_turn=s5_dr_turn,

    fluency_model=dict(
        title=u"Division with renaming: 906 ÷ 6", icon_name="teacher", divisor="6",
        digits=["9", "0", "6"],
        quotient=["1", "5", "1"],
        steps=[
            dict(q=(0, "1"), rn=(1, "3"), flag="3 hundreds become 30 tens",
                 text=u"9 hundreds ÷ 6 = 1 hundred, with 3 hundreds left over."),
            dict(text=u"Rename 3 hundreds as 30 tens.  30 tens + 0 tens = 30 tens."),
            dict(q=(1, "5"), text=u"30 tens ÷ 6 = 5 tens."),
            dict(q=(2, "1"), text=u"6 ones ÷ 6 = 1 one."),
        ],
        answer=u"906 ÷ 6 = 151", check="Check:  6 x 151 = 906",
        note_lines=[
            "SAY:",
            "- Watch me share 906 into 6 groups. Notice the zero in the tens column.",
            "",
            "CLICK 1 - hundreds:",
            "- 9 hundreds shared into 6 groups is 1 hundred each, with 3 hundreds over.",
            "",
            "CLICK 2 - rename:",
            "- 3 hundreds become 30 tens. There were no tens to start with, so 30 tens.",
            "",
            "CLICK 3 - tens:",
            "- 30 tens shared into 6 groups is 5 tens each.",
            "",
            "CLICK 4 - ones:",
            "- 6 ones shared into 6 groups is 1 one each.",
            "",
            "CLICK 5 - answer and check:",
            "- 906 divided by 6 is 151. Check: 6 times 151 is 906.",
            "",
            "WATCH FOR:",
            "- Students skipping the tens column because it shows a zero.",
        ]),
    fluency_turn=dict(
        title=u"Your turn: 744 ÷ 6", icon_name="whiteboard", divisor="6",
        digits=["7", "4", "4"],
        quotient=["1", "2", "4"],
        steps=[
            dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
                 text=u"7 hundreds ÷ 6 = 1 hundred, with 1 hundred left over."),
            dict(text=u"Rename 1 hundred as 10 tens.  10 tens + 4 tens = 14 tens."),
            dict(q=(1, "2"), rn=(2, "2"), flag="2 tens become 20 ones",
                 text=u"14 tens ÷ 6 = 2 tens, with 2 tens left over."),
            dict(text=u"Rename 2 tens as 20 ones.  20 ones + 4 ones = 24 ones."),
            dict(q=(2, "4"), text=u"24 ones ÷ 6 = 4 ones."),
        ],
        answer=u"744 ÷ 6 = 124", check="Check:  6 x 124 = 744",
        note_lines=_turn_notes("744 divided by 6", "124", [
            "",
            "CLICK 1 - hundreds:",
            "- 7 hundreds shared into 6 groups is 1 hundred each, with 1 hundred over.",
            "",
            "CLICK 2 - rename:",
            "- 1 hundred becomes 10 tens. 10 and 4 makes 14 tens.",
            "",
            "CLICK 3 - tens:",
            "- 14 tens shared into 6 groups is 2 tens each, with 2 tens left over.",
            "",
            "CLICK 4 - rename again:",
            "- This one renames twice. 2 tens become 20 ones. 20 and 4 makes 24 ones.",
            "",
            "CLICK 5 - ones:",
            "- 24 ones shared into 6 groups is 4 ones each.",
            "",
            "CLICK 6 - the answer:",
            "- 744 divided by 6 is 124.",
        ])),

    launch_title="Prior Knowledge: Round Numbers Are Easier",
    launch_notes=[
        "SAY:",
        "- In this Launch we notice that some numbers are much easier to add.",
        "- Whiteboards ready. Grid books stay closed for now.",
        "",
        "DO:",
        "- Hand out whiteboards before you click on.",
    ],
    launch=s5_launch,
    fluency_practice=dict(
        title="Fluency practice: your turn in your book",
        worked=dict(divisor="6", digits=["9", "0", "6"], quotient=["1", "5", "1"],
                    renames={1: "3"}, answer="906 divided by 6 = 151",
                    hints=["9 hundreds share into 6: 1 hundred, 3 hundreds over.",
                           "Rename 3 hundreds as 30 tens. 30 + 0 = 30 tens.",
                           "30 tens share into 6: 5 tens. 6 ones share into 6: 1."]),
        questions=[("884 / 4 =", "221"), ("816 / 8 =", "102"),
                   ("945 / 7 =", "135"), ("774 / 6 =", "129")],
        note_lines=[
            "SAY:",
            "- Rule up in your fluency book and copy the worked example on the left.",
            "- Then work down the four questions. They get harder as you go.",
            "- Question 1 has nothing left over. Question 2 has a zero in the answer.",
            "- Questions 3 and 4 rename twice.",
        ] + FLUENCY_PRACTICE_NOTE_TAIL),

    lesson_label="Lesson 5",
    topic="Addition & Subtraction: Addition by Compensation",
    topic_short="Addition by Compensation",
    header_notes=[
        "SAY:",
        "- This is our explicit teaching for today.",
        "- We round to a friendly number, add it, then adjust the answer.",
        "",
        "TEACHER NOTES:",
        "Session 5 of the week. The adjustment direction is the hard part.",
    ],
    intention="We are learning to add by using a friendly number and then adjusting "
              "the answer.",
    criteria=[
        "Find a friendly number close to a tricky number",
        "Add the friendly number, then adjust my answer",
        "Explain why adjusting gives the right total",
    ],
    li_notes=[
        "SAY:",
        "- Read the learning objective with me.",
        "- Three things to be able to do by the end of the lesson.",
        "- The first one is spotting a friendly number. Everyone can do that today.",
        "",
        "DO:",
        "- Read the success criteria together, then leave them up while you model.",
    ],
    word_a="Friendly Number", word_b="Compensation",
    mini_a=mini_friendly, mini_b=mini_compensation,
    vocab_title_notes=[
        "SAY:",
        "- Two words for today: friendly number, and compensation.",
        "- A friendly number is round and easy to add. Point to 99 becoming 100.",
        "- Compensation means you change a number, then undo the change at the end.",
        "- Say them with me: friendly number. Compensation.",
        "",
        "DO:",
        "- Choral response on each word, then move on. Keep this short.",
    ],
    vocab_a=s5_vocab_friendly, vocab_b=s5_vocab_compensation,

    explore_title="Round and Adjust",
    practice_href=practice_link(5),
    explore_notes=[
        "SAY:",
        "- In the Explore you will need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson.",
        "- Enabling scaffold and extension are in the same Resources folder.",
    ],
    i_do_1=s5_i_do_1, i_do_2=s5_i_do_2,
    hinge_1=s5_hinge_1, reteach_1=s5_reteach_overjump,
    we_do=s5_we_do,
    hinge_2=s5_hinge_2, reteach_2=s5_reteach_direction,

    you_do_title="Your turn: add friendly, then adjust",
    you_do_steps=["First: find the friendly number.", "Next: add it on.",
                  "Then: adjust by what you changed."],
    you_do_columns=[
        ("mild", "Mild", ["245 + 99", "156 + 98", "378 + 199"],
         "Enabling Scaffold - the friendly number is already chosen."),
        ("warm", "Warm", ["462 + 298", "583 + 497", "347 + 199"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["629 + 598", "485 + 365", "Explain your steps"],
         "Extension - choose the friendly number and justify the adjustment."),
    ],
    you_do_worked=s5_you_do_worked,
    you_do_callout="Write down what you changed!",
    you_do_notes=[
        "SAY:",
        "- Your turn. Find the friendly number, add it on, then adjust.",
        "- Start where you are ready. Mild, warm or spicy.",
        "",
        "DO:",
        "- Circulate. Ask: what did you change, and which way do you adjust?",
        "- Mild students get the Enabling Scaffold. Spicy students get the Extension.",
        "",
        "WATCH FOR:",
        "- Students who forget the adjustment entirely.",
        "- Students who adjust the wrong way. Ask: did you add too much or too little?",
    ],
    exit_prompt="Use compensation. Show your friendly number and your adjustment.",
    exit_questions=("463 + 199", "376 + 98"),
    exit_blanks=["Friendly number: ____", "Easy sum: ____", "Adjust: ____",
                 "Answer: ____"],
    exit_notes=[
        "SAY:",
        "- Exit ticket. Two questions. Show the friendly number and the adjustment.",
        "",
        "DO:",
        "- Independent and silent. Collect grid books or exit slips.",
        "",
        "TEACHER NOTES:",
        "Assesses all three success criteria. Answers: 662 and 474.",
    ],
    materials="Materials: Whiteboards, Grid Books, Practice Sheet",
    instructions=["First: share the friendly number you chose.",
                  "Next: show the strategy 'Round and adjust' in your grid book."],
    summarise_notes=[
        "SAY:",
        "- Let us pull the lesson together.",
        "- Who can tell me the friendly number they used?",
        "- Why does the answer need adjusting at the end?",
        "",
        "DO:",
        "- Take two or three student explanations. Record one on the board.",
    ],
    reflect_criteria=[
        "I can find a friendly number close to a tricky number.",
        "I can add the friendly number, then adjust my answer.",
        "I can explain why adjusting gives the right total.",
    ],
    reflect_question="Turn and talk: how do you know which way to adjust?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how you know which way to adjust.",
        "",
        "DO:",
        "- Read each goal, pause, and scan the thumbs before moving on.",
    ],
)


# ======================================================================================
# Session assembly
# ======================================================================================



def build():
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)

    for cfg in (SESSION_3, SESSION_4, SESSION_5):
        print("Building Session %d..." % cfg["session"])
        session(prs, cfg)

    out_path = finish(prs, OUT_DIR, OUT_NAME, FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)
    copy_resources(OUT_DIR, resource_map())
    return out_path


if __name__ == "__main__":
    build()
