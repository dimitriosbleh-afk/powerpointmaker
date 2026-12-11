"""
Session 2, Week 8 - Number: Addition & Subtraction 9
Subtraction Using Compensation (Constant Difference)

Rebuilds output/AddSubY34_Lesson6_Subtraction_Compensation into the Diamond Creek East
"CATCH" template. Shared machinery lives in builds/_catch_lib.py.

Usage:  python builds/build_catch_w8s2_subtraction_compensation.py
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

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Week8_Session2_Subtraction_Compensation")
OUT_NAME = "Session 2, Week 8 -  Number_ Addition & Subtraction 9.pptx"
SRC_RESOURCES = os.path.join(
    ROOT, "output", "AddSubY34_Lesson6_Subtraction_Compensation", "resources-session6"
)
RESOURCES = {
    os.path.join(SRC_RESOURCES, "Session 6 Lesson 6 Subtraction By Compensation Practice.pdf"):
        "Session 2 Subtraction By Compensation Practice.pdf",
    os.path.join(SRC_RESOURCES, "Session 6 Lesson 6 Answer Key.pdf"):
        "Session 2 Answer Key.pdf",
    os.path.join(SRC_RESOURCES, "Session 6 Lesson 6 Enabling Scaffold.pdf"):
        "Session 2 Enabling Scaffold.pdf",
    os.path.join(SRC_RESOURCES, "Session 6 Lesson 6 Extension.pdf"):
        "Session 2 Extension.pdf",
}



# --------------------------------------------------------------------------------------
# Stage 1 - Daily Review: bridge to 10
# --------------------------------------------------------------------------------------

def daily_review_divider(prs):
    sl = clone_slide(prs, B_REVIEW_DIVIDER)
    set_runs(one(sl, "824"), "Bridge to 10")
    notes(sl, "\n".join([
        "SAY:",
        "- Quick mental maths warm up before we start.",
        "- Today we are reviewing bridge to 10.",
        "",
        "DO:",
        "- Whiteboards and pens out.",
        "- Keep the pace fast - about 5 minutes for the whole review.",
        "",
        "TEACHER NOTES:",
        "Daily Review focus: bridge to 10, doubles and near doubles.",
    ]))
    return sl



def daily_review_model(prs):
    sl = white_slide(prs, "Bridge to 10: watch me", icon_name="teacher")
    textbox(sl, 0.95, 1.55, 5.0, 0.45, "Worked example", size=20, bold=True, color=CHALK)
    equation_row(sl, 0.95, 2.05, "8", "+", "7", "=", "?")
    textbox(sl, 6.30, 2.25, 6.10, 0.55, "Start with 8 and 7.", size=20, color=BLACK)

    step1 = capture(sl, lambda: (
        equation_row(sl, 0.95, 3.20, "8", "+", "2", "=", "10",
                     colors={"b": RED, "c": RED}),
        textbox(sl, 6.30, 3.40, 6.10, 0.55,
                "Split the 7 into 2 and 5.  8 + 2 makes 10.", size=20, color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        equation_row(sl, 0.95, 4.35, "10", "+", "5", "=", "15",
                     colors={"a": RED, "c_line": RED, "c": RED}),
        textbox(sl, 6.30, 4.55, 6.10, 0.55, "Then add the 5 that is left.", size=20,
                color=BLACK),
    ))
    step3 = capture(sl, lambda: textbox(sl, 0.95, 5.65, 6.20, 0.60, "8 + 7 = 15",
                                        size=32, bold=True, color=GREEN))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me. 8 plus 7. I want to get to 10 first.",
        "",
        "CLICK 1 - split the 7:",
        "- I split the 7 into 2 and 5. 8 plus 2 makes 10.",
        "",
        "CLICK 2 - add what is left:",
        "- Now 10 plus 5 is 15.",
        "",
        "CLICK 3 - the answer:",
        "- So 8 plus 7 equals 15.",
        "",
        "WATCH FOR:",
        "- Students who add the whole second number instead of bridging to 10 first.",
        "",
        click_note(3),
    ]))
    return sl



def daily_review_turn(prs):
    sl = white_slide(prs, "Your turn: 9 + 6", icon_name="whiteboard")
    textbox(sl, 0.95, 1.60, 6.0, 0.45, "Use bridge to 10.", size=22, bold=True,
            color=CHALK)
    equation_row(sl, 0.95, 2.25, "9", "+", "6", "=", "?", bw=1.05, h=1.00, size=34)
    textbox(sl, 7.40, 2.55, 5.20, 1.20,
            ["What do you add to 9 to make 10?", "How much is left to add?"],
            size=20, color=BLACK, space_after=10)

    step1 = capture(sl, lambda: equation_row(
        sl, 0.95, 3.70, "9", "+", "1", "=", "10", bw=1.05, h=1.00, size=34,
        colors={"b": RED, "c": RED}))
    step2 = capture(sl, lambda: equation_row(
        sl, 0.95, 4.95, "10", "+", "5", "=", "15", bw=1.05, h=1.00, size=34,
        colors={"a": RED, "c": RED, "c_line": RED}))
    step3 = capture(sl, lambda: textbox(sl, 7.40, 5.20, 5.20, 0.60, "9 + 6 = 15",
                                        size=34, bold=True, color=GREEN))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn. 9 plus 6 using bridge to 10.",
        "- Show me on your whiteboard and chin it.",
        "",
        "DO:",
        "- 60 seconds, then say 'Show me on three, two, one.'",
        "- Scan the room before you click.",
        "",
        "CLICK 1 - get to 10:",
        "- 9 plus 1 makes 10. Who had that first step?",
        "",
        "CLICK 2 - add what is left:",
        "- 10 plus 5 is 15.",
        "",
        "CLICK 3 - the answer:",
        "- 9 plus 6 is 15. Tick it if you had it.",
        "",
        click_note(3),
    ]))
    return sl



# --------------------------------------------------------------------------------------
# Stage 1 - Number Fluency: division with renaming and remainders
# --------------------------------------------------------------------------------------

def fluency_divider(prs):
    sl = clone_slide(prs, B_FLUENCY_DIVIDER)
    set_runs(one(sl, "894"), "Renaming and Remainders")
    notes(sl, "\n".join([
        "SAY:",
        "- Number fluency next. Same short division algorithm, two things to watch.",
        "- First, renaming. When there is a leftover we rename it into the next column.",
        "- 1 hundred becomes 10 tens. 1 ten becomes 10 ones.",
        "- Second, remainders. Sometimes there is an amount left at the very end.",
        "",
        "DO:",
        "- Grid books open. Rule up if your class records fluency there.",
        "",
        "TEACHER NOTES:",
        "Say rename, not carry, all lesson. The digit does not move - it changes unit.",
    ]))
    return sl



def fluency_model(prs):
    sl = white_slide(prs, u"Division with renaming: 458 ÷ 3", icon_name="teacher")
    x, y = 1.20, 2.85
    div_frame(sl, x, y, "3", ["4", "5", "8"], headers=["H", "T", "O"])

    step1 = capture(sl, lambda: (
        div_quotient(sl, x, y, 0, "1"),
        textbox(sl, 6.30, 1.72, 6.30, 0.60,
                u"4 hundreds ÷ 3 = 1 hundred, with 1 hundred left over.", size=19,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        div_rename(sl, x, y, 1, "1"),
        rename_flag(sl, x, 4.55, "1 hundred becomes 10 tens"),
        textbox(sl, 6.30, 2.42, 6.30, 0.85,
                "Rename the 1 hundred as 10 tens.  10 tens + 5 tens = 15 tens.",
                size=19, color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        div_quotient(sl, x, y, 1, "5"),
        textbox(sl, 6.30, 3.35, 6.30, 0.60, u"15 tens ÷ 3 = 5 tens.", size=19,
                color=BLACK),
    ))
    step4 = capture(sl, lambda: (
        div_quotient(sl, x, y, 2, "2"),
        div_remainder(sl, x, y, 3, "2"),
        textbox(sl, 6.30, 3.95, 6.30, 0.60,
                u"8 ones ÷ 3 = 2 ones, with 2 ones left over.", size=19, color=BLACK),
        textbox(sl, 6.30, 4.60, 6.30, 0.55, "Those 2 ones are the remainder.",
                size=19, bold=True, color=RED),
    ))
    step5 = capture(sl, lambda: (
        textbox(sl, 6.30, 5.30, 6.30, 0.60, u"458 ÷ 3 = 152 r 2", size=32, bold=True,
                color=GREEN),
        textbox(sl, 6.30, 6.05, 6.30, 0.50, "Check:  3 x 152 = 456,  + 2 = 458",
                size=18, color=CHALK),
    ))

    click_reveal(sl, [step1, step2, step3, step4, step5])
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me share 458 into 3 groups.",
        "- Read the columns with me: hundreds, tens, ones.",
        "",
        "CLICK 1 - hundreds:",
        "- 4 hundreds shared into 3 groups is 1 hundred each, with 1 hundred left over.",
        "",
        "CLICK 2 - rename:",
        "- I cannot share 1 hundred between 3 groups, so I rename it.",
        "- 1 hundred becomes 10 tens. Say that with me.",
        "- 10 tens and the 5 tens already there makes 15 tens.",
        "",
        "CLICK 3 - tens:",
        "- 15 tens shared into 3 groups is 5 tens each. Nothing left over this time.",
        "",
        "CLICK 4 - ones and remainder:",
        "- 8 ones shared into 3 groups is 2 ones each, with 2 ones left over.",
        "- Those 2 ones cannot be shared, so they are the remainder. We write r 2.",
        "",
        "CLICK 5 - answer and check:",
        "- 458 divided by 3 is 152 remainder 2.",
        "- Check: 3 times 152 is 456, plus the remainder 2 makes 458.",
        "",
        "WATCH FOR:",
        "- Students saying carry. Recast it: we rename 1 hundred as 10 tens.",
        "",
        click_note(5),
    ]))
    return sl



def fluency_turn(prs):
    sl = white_slide(prs, u"Your turn: 95 ÷ 4", icon_name="whiteboard")
    textbox(sl, 1.20, 1.58, 7.4, 0.50,
            "Rename any leftover, then look for a remainder.", size=21, bold=True,
            color=CHALK)
    x, y = 1.60, 3.35
    div_frame(sl, x, y, "4", ["9", "5"], headers=["T", "O"])

    step1 = capture(sl, lambda: (
        div_quotient(sl, x, y, 0, "2"),
        textbox(sl, 6.40, 2.35, 6.20, 0.60,
                u"9 tens ÷ 4 = 2 tens, with 1 ten left over.", size=20, color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        div_rename(sl, x, y, 1, "1"),
        rename_flag(sl, x, 5.05, "1 ten becomes 10 ones"),
        textbox(sl, 6.40, 3.10, 6.20, 0.85,
                "Rename the 1 ten as 10 ones.  10 ones + 5 ones = 15 ones.", size=20,
                color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        div_quotient(sl, x, y, 1, "3"),
        div_remainder(sl, x, y, 2, "3"),
        textbox(sl, 6.40, 4.10, 6.20, 0.60,
                u"15 ones ÷ 4 = 3 ones, with 3 ones left over.", size=20, color=BLACK),
    ))
    step4 = capture(sl, lambda: textbox(
        sl, 6.40, 5.00, 6.20, 0.60, u"95 ÷ 4 = 23 r 3", size=32, bold=True,
        color=GREEN))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn. 95 divided by 4. Name the columns first: tens and ones.",
        "- Rename any leftover, and watch for a remainder at the end.",
        "",
        "DO:",
        "- 90 seconds on whiteboards, then chin it. Scan before you click.",
        "",
        "CLICK 1 - tens:",
        "- 9 tens shared into 4 groups is 2 tens, with 1 ten left over.",
        "",
        "CLICK 2 - rename:",
        "- That 1 ten is renamed as 10 ones. Say it with me: 1 ten becomes 10 ones.",
        "- 10 ones and 5 ones makes 15 ones.",
        "",
        "CLICK 3 - ones:",
        "- 15 ones shared into 4 groups is 3 ones, with 3 ones left over.",
        "- That leftover is the remainder.",
        "",
        "CLICK 4 - the answer:",
        "- 95 divided by 4 is 23 remainder 3.",
        "",
        "WATCH FOR:",
        "- Students who write 2 tens then stop, forgetting to rename the leftover ten.",
        "",
        click_note(4),
    ]))
    return sl



# --------------------------------------------------------------------------------------
# Launch
# --------------------------------------------------------------------------------------

def launch_needs(prs):
    sl = clone_slide(prs, B_LAUNCH)
    set_runs(one(sl, "1042"), "Prior Knowledge: The Gap Between Two Numbers")
    notes(sl, "\n".join([
        "SAY:",
        "- In this Launch we are thinking about what a subtraction really shows.",
        "- Get your whiteboard ready. Grid books stay closed for now.",
        "",
        "DO:",
        "- Hand out whiteboards and pens before you click on.",
        "",
        "TEACHER NOTES:",
        "Launch runs about 5 to 10 minutes.",
    ]))
    return sl



def launch_gap(prs):
    sl = white_slide(prs, "Keep the gap the same", icon_name="teacher")
    equation_row(sl, 0.95, 1.70, "534", "-", "395", "=", "?", bw=1.15, h=0.85, size=30)
    textbox(sl, 7.10, 1.80, 5.10, 0.60, "395 is messy. 400 is easy.", size=21,
            color=BLACK)

    top, arrows, bottom = gap_pair(sl, 0.95, 3.20, "395", "534", "400", "539", "+5",
                                   top_label="the gap", bottom_label="same gap")

    step1 = top + capture(sl, lambda: textbox(
        sl, 7.10, 2.60, 5.10, 1.00,
        "A subtraction shows the GAP between two numbers.", size=21, color=BLACK))
    step2 = arrows + capture(sl, lambda: textbox(
        sl, 7.10, 3.80, 5.10, 1.00, "Slide BOTH numbers up by the same amount.",
        size=21, color=BLACK))
    step3 = bottom + capture(sl, lambda: textbox(
        sl, 7.10, 4.90, 5.10, 0.60, "The gap does not change.", size=21, color=BLACK))
    step4 = capture(sl, lambda: textbox(
        sl, 7.10, 5.70, 5.10, 0.70, "Move both, keep the gap.", size=26, bold=True,
        color=ORANGE))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Look at 534 take away 395. The 395 is messy and hard.",
        "- But 400 is easy to take away.",
        "",
        "CLICK 1 - show the gap:",
        "- A subtraction is really the gap between the two numbers.",
        "- Trace along the bar from 395 up to 534. That length is the answer.",
        "",
        "CLICK 2 - move both:",
        "- Watch what happens if I slide both numbers up by 5.",
        "- Hold two fingers a gap apart and move both hands together as you say it.",
        "",
        "CLICK 3 - the second bar arrives:",
        "- Look at the two bars. Same length. The gap did not change.",
        "- Ask: did the gap get bigger or smaller? Neither.",
        "",
        "CLICK 4 - name it:",
        "- Move both, keep the gap. That is the whole idea for today.",
        "",
        "TEACHER NOTES:",
        "Do not solve it yet. This slide only sets up the idea.",
        "",
        click_note(4),
    ]))
    return sl



# --------------------------------------------------------------------------------------
# Lesson opening: section header, LI/SC, vocabulary
# --------------------------------------------------------------------------------------

def lesson_header(prs):
    sl = clone_slide(prs, B_LESSON_HEADER)
    set_runs(one(sl, "970"), "Lesson 2")
    body = one(sl, "969")
    set_para(body, 0, "Addition & Subtraction: Subtraction Using Compensation")
    set_para(body, 2, "Explicit Teaching")
    notes(sl, "\n".join([
        "SAY:",
        "- This is our explicit teaching for today.",
        "- We are using compensation again, but this time for subtraction.",
        "",
        "TEACHER NOTES:",
        "Session 2 of the Week 8 sequence. Follows Addition Using Compensation.",
    ]))
    return sl



def li_sc(prs):
    sl = clone_slide(prs, B_LI_SC)
    body = one(sl, "978")
    set_para(body, 2, "We are learning to keep the difference the same to make a "
                      "subtraction easier.")
    set_para(body, 6, "Find a round number close to the number I am subtracting")
    set_para(body, 7, "Change both numbers by the same amount to keep the difference")
    clone_para(body, 7)
    set_para(body, 8, "Solve the easier subtraction")
    notes(sl, "\n".join([
        "SAY:",
        "- Read the learning objective with me.",
        "- Three things to be able to do by the end of the lesson.",
        "- The first one is finding a round number nearby. Everyone can do that today.",
        "",
        "DO:",
        "- Read the success criteria together, then leave them up while you model.",
    ]))
    return sl



def vocab_title(prs):
    sl = clone_slide(prs, B_VOCAB_TITLE)
    graphic = next(shape for shape in sl.shapes if shape.has_table)
    table = graphic.table
    set_cell(table.cell(0, 0), "Difference")
    set_cell(table.cell(0, 1), "Constant Difference")
    # The template leaves two spare word columns; drop them so the table is not
    # half empty.
    grid = table._tbl.tblGrid
    for index in (3, 2):
        grid.remove(grid[index])
        for row in table._tbl.tr_lst:
            row.remove(row.tc_lst[index])
    graphic.width = sum(int(col.get("w")) for col in grid)

    # A small diagram in each word's cell, so the term has a picture beside it.
    left = graphic.left / 914400.0
    top = graphic.top / 914400.0
    col_w = [column.width / 914400.0 for column in table.columns]
    row_top = top + table.rows[0].height / 914400.0

    cell_a = left + col_w[0] / 2
    gap_bar(sl, cell_a - 1.20, row_top + 0.12, 1.30, "12", "30", box_w=0.55,
            box_h=0.44, size=15, label="the difference")

    cell_b = left + col_w[0] + col_w[1] / 2
    gap_bar(sl, cell_b - 1.25, row_top + 0.14, 1.20, "12", "30", box_w=0.55,
            box_h=0.36, size=14)
    gap_bar(sl, cell_b - 1.05, row_top + 0.60, 1.20, "15", "33", box_w=0.55,
            box_h=0.36, size=14)

    notes(sl, "\n".join([
        "SAY:",
        "- Two words we need today: difference, and constant difference.",
        "- Difference is the gap between two numbers. Point to the bar.",
        "- Constant means stays the same, so constant difference means the gap stays",
        "  the same. Point to the two bars that match.",
        "- Say them with me: difference. Constant difference.",
        "",
        "DO:",
        "- Choral response on each word, then move on. Keep this short.",
    ]))
    return sl



def vocab_difference(prs):
    def example(sl, x, y):
        gap_bar(sl, x, y + 0.35, 2.30, "98", "150", box_w=0.95, box_h=0.80, size=22,
                label="difference = 52")

    def nonexample(sl, x, y):
        equation_row(sl, x, y + 0.35, "98", "+", "150", "=", "248", bw=0.95, h=0.80,
                     gap=0.10, size=22)
        textbox(sl, x, y + 1.19, 4.40, 0.40, "total = 248", size=15, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs,
        "Difference",
        "The gap between two numbers. What is left when you subtract.",
        ["98 to 150 is a gap of 52.", "So 150 - 98 = 52."],
        ["248 is the total, not the gap.", "Adding does not give the difference."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Difference means the gap between two numbers.",
            "- From 98 up to 150 the gap is 52. That is the difference.",
            "- Adding the two numbers gives a total, not a gap.",
            "",
            "DO:",
            "- Point along the bar as you say 'from 98 up to 150'.",
            "- Say the word difference together.",
        ],
    )



def vocab_constant_difference(prs):
    def example(sl, x, y):
        gap_bar(sl, x, y - 0.05, 2.10, "98", "150", box_w=0.90, box_h=0.66, size=20)
        gap_bar(sl, x + 0.30, y + 1.05, 2.10, "100", "152", box_w=0.90, box_h=0.66,
                size=20, label="same length")

    def nonexample(sl, x, y):
        gap_bar(sl, x, y - 0.05, 2.10, "98", "150", box_w=0.90, box_h=0.66, size=20)
        gap_bar(sl, x + 0.30, y + 1.05, 1.50, "100", "150", box_w=0.90, box_h=0.66,
                size=20, label="shorter gap")

    return vocab_card(
        prs,
        "Constant Difference",
        "Move both numbers the same amount and the gap stays the same.",
        ["Both numbers moved up 2.", "The bars are the same length."],
        ["Only one number moved.", "The gap has changed, so the answer changes."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Constant means stays the same.",
            "- Constant difference means the gap stays the same.",
            "- On the left, both numbers moved up 2, so the bars match.",
            "- On the right, only one number moved, so the gap shrank.",
            "",
            "DO:",
            "- Trace both bars on the left. Ask: are they the same length?",
            "",
            "WATCH FOR:",
            "- This is the misconception for the whole lesson - changing only one number.",
        ],
    )



# --------------------------------------------------------------------------------------
# Explore / I Do
# --------------------------------------------------------------------------------------

def explore_needs(prs):
    sl = clone_slide(prs, B_EXPLORE)
    set_runs(one(sl, "1409"), "Using Constant Difference for Subtraction")
    for shape in sl.shapes:
        if shape.has_table:
            set_cell(shape.table.cell(1, 2), "Practice Sheet")
            run = shape.table.cell(1, 2).text_frame.paragraphs[0].runs[0]
            run.hyperlink.address = (
                "Resources/Session 2 Subtraction By Compensation Practice.pdf"
            )
    notes(sl, "\n".join([
        "SAY:",
        "- In the Explore you will need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson.",
        "- Enabling scaffold and extension are in the same Resources folder.",
        "",
        "TEACHER NOTES:",
        "Explore runs about 20 to 25 minutes including the checks for understanding.",
    ]))
    return sl



def i_do_step1(prs):
    sl = white_slide(prs, "Watch me: slide both numbers up", icon_name="teacher")
    equation_row(sl, 0.95, 1.70, "534", "-", "395", "=", "?", bw=1.15, h=0.85, size=30)

    top, arrows, bottom = gap_pair(sl, 0.95, 3.20, "395", "534", "400", "539", "+5",
                                   top_label="the gap", bottom_label="same gap")

    step1 = top + capture(sl, lambda: (
        step_chip(sl, 7.10, 1.75, "Step 1"),
        textbox(sl, 8.65, 1.83, 3.90, 0.90, "Find a round number near 395.", size=20,
                color=BLACK),
        textbox(sl, 7.10, 2.55, 5.20, 0.50, "395 is 5 away from 400.", size=20,
                color=BLACK),
    ))
    step2 = arrows + capture(sl, lambda: (
        step_chip(sl, 7.10, 3.25, "Step 2"),
        textbox(sl, 8.65, 3.33, 3.90, 0.90, "Add 5 to BOTH numbers.", size=20,
                color=BLACK),
        textbox(sl, 7.10, 4.05, 5.20, 0.50, "395 + 5 = 400        534 + 5 = 539",
                size=20, color=BLACK),
    ))
    step3 = bottom + capture(sl, lambda: (
        step_chip(sl, 7.10, 4.80, "Step 3"),
        textbox(sl, 8.65, 4.88, 3.90, 0.90, "Check the gap.", size=20, color=BLACK),
        textbox(sl, 7.10, 5.65, 5.20, 0.70, "The gap has not changed.", size=24,
                bold=True, color=ORANGE),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me. 534 take away 395.",
        "",
        "CLICK 1 - Step 1, find a round number:",
        "- 395 is messy. The closest round number is 400.",
        "- 395 is 5 away from 400. Here is the gap between 395 and 534.",
        "",
        "CLICK 2 - Step 2, add to both:",
        "- I add 5 to BOTH numbers, not just one.",
        "- 395 plus 5 is 400. 534 plus 5 is 539.",
        "",
        "CLICK 3 - Step 3, check the gap:",
        "- Look at the two bars. Same length, so the gap has not changed.",
        "",
        "TEACHER NOTES:",
        "Step 1 of 2. The next slide does the easy subtraction.",
        "",
        "WATCH FOR:",
        "- Students who add to only one number. Stress: the SAME amount to BOTH.",
        "",
        click_note(3),
    ]))
    return sl



def i_do_step2(prs):
    sl = white_slide(prs, "Watch me: do the easy subtraction", icon_name="teacher")
    equation_row(sl, 0.95, 1.85, "534", "-", "395", "=", "?", bw=1.15, h=0.85, size=30)

    step1 = capture(sl, lambda: (
        textbox(sl, 0.95, 2.95, 5.60, 0.50, "Add 5 to both.", size=21, bold=True,
                color=RED),
        equation_row(sl, 0.95, 3.65, "539", "-", "400", "=", "?", bw=1.15, h=0.85,
                     size=30, colors={"a": RED, "b": RED}),
        step_chip(sl, 7.40, 2.05, "Step 1"),
        textbox(sl, 8.95, 2.13, 3.60, 0.90, "Rewrite it as 539 - 400.", size=20,
                color=BLACK),
    ))
    step2 = capture(sl, lambda: (
        fill_slot(sl, 0.95, 3.65, 2, "139", bw=1.15, h=0.85, size=30, line=RED),
        step_chip(sl, 7.40, 3.15, "Step 2"),
        textbox(sl, 8.95, 3.23, 3.60, 0.90, "Take away 4 hundreds. 539 - 400 = 139.",
                size=20, color=BLACK),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 0.95, 4.90, 6.20, 0.60, "So 534 - 395 = 139", size=32, bold=True,
                color=GREEN),
        step_chip(sl, 7.40, 4.35, "Step 3"),
        textbox(sl, 8.95, 4.43, 3.60, 0.90, "The gap did not change, so the answer "
                                            "is the same.", size=20, color=BLACK),
    ))
    step4 = capture(sl, lambda: textbox(
        sl, 7.40, 5.75, 5.00, 0.90, "Making the number round did the hard work.",
        size=21, bold=True, color=ORANGE))

    click_reveal(sl, [step1, step2, step3, step4])
    notes(sl, "\n".join([
        "SAY:",
        "- Here is the same subtraction. Watch how easy it gets.",
        "",
        "CLICK 1 - rewrite it:",
        "- I add 5 to both numbers, so 534 - 395 becomes 539 - 400.",
        "",
        "CLICK 2 - solve the easy one:",
        "- 539 take away 400. Take away 4 hundreds. That is 139.",
        "",
        "CLICK 3 - answer the original:",
        "- Because the gap did not change, 534 minus 395 is also 139.",
        "",
        "CLICK 4 - name the move:",
        "- Making the number round did the hard work for us.",
        "",
        "DO:",
        "- Write 539 - 400 = 139, then 534 - 395 = 139 underneath it.",
        "",
        click_note(4),
    ]))
    return sl



# --------------------------------------------------------------------------------------
# Hinge 1 - whiteboards
# --------------------------------------------------------------------------------------

def hinge_one(prs):
    sl = hinge_slide(prs, "Keep the difference:  463 - 298", icon_name="whiteboard")
    equation_row(sl, 1.10, 2.00, "463", "-", "298", "=", "?", bw=1.15, h=0.90, size=32)
    textbox(sl, 7.00, 2.00, 4.90, 1.00,
            "Add the same amount to both, then do the easy subtraction.", size=21,
            color=BLACK)
    textbox(sl, 7.00, 3.15, 4.90, 0.50, "Hint: 298 needs 2 to reach 300.", size=20,
            bold=True, color=ORANGE)

    step1 = capture(sl, lambda: (
        textbox(sl, 1.10, 3.25, 5.60, 0.50, "Add 2 to both:", size=21, bold=True,
                color=RED),
        equation_row(sl, 1.10, 3.80, "465", "-", "300", "=", "?", bw=1.15, h=0.90,
                     size=32, colors={"a": RED, "b": RED}),
    ))
    step2 = capture(sl, lambda: (
        fill_slot(sl, 1.10, 3.80, 2, "165", bw=1.15, h=0.90, size=32, line=RED),
        textbox(sl, 1.10, 5.15, 6.00, 0.65, "So 463 - 298 = 165", size=32, bold=True,
                color=GREEN),
    ))
    step3 = capture(sl, lambda: (
        gap_bar(sl, 7.00, 4.10, 1.75, "298", "463", box_w=0.85, box_h=0.55, size=18),
        gap_bar(sl, 7.25, 5.05, 1.75, "300", "465", box_w=0.85, box_h=0.55, size=18,
                label="same gap"),
        icon(sl, "tick", 11.05, 4.55, 0.90),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn on whiteboards. 463 take away 298.",
        "- Make 298 into a round number by adding to both numbers.",
        "",
        "DO:",
        "- Say 'Show me on three, two, one.' Students chin their boards.",
        "- Scan for: add 2 to both, 465 - 300 = 165. Then click.",
        "",
        "CLICK 1 - the move:",
        "- We add 2 to both, so it becomes 465 - 300.",
        "",
        "CLICK 2 - the answer:",
        "- 465 take away 300 is 165, so 463 take away 298 is also 165.",
        "",
        "CLICK 3 - why it works:",
        "- Here are the two bars. Same length, so same answer.",
        "- Trace both bars with your finger.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more had 165.",
        "PIVOT if the common error is adding 2 to only one number.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl



def reteach_bars(prs):
    sl = white_slide(prs, "Why the gap stays the same")
    optional_icon(sl, 11.95, 0.18, 1.05)
    gap_pair(sl, 1.00, 2.60, "298", "463", "300", "465", "+2", bar_w=3.40,
             top_label="same length", bottom_label="same length")
    textbox(sl, 7.30, 2.30, 5.00, 2.60,
            [
                "Both bars are exactly the same length.",
                "The length of the bar IS the difference.",
                "Both numbers moved up 2, so the bar did not stretch or shrink.",
            ],
            size=21, color=BLACK, space_after=16)
    textbox(sl, 7.30, 5.20, 5.00, 0.60, "Same length = same answer.", size=26,
            bold=True, color=ORANGE)
    textbox(sl, 7.30, 6.00, 5.00, 0.55, "Re-check together:  372 - 197", size=22,
            bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Let us look at why the gap stays the same.",
        "- Here are two bars that are exactly the same length.",
        "- The top bar goes from 298 to 463. The bottom goes from 300 to 465.",
        "- Both moved up 2, so the bar is the same length. Same length, same answer.",
        "",
        "DO:",
        "- Trace both bars with your finger. Then re-check with 372 - 197.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl



# --------------------------------------------------------------------------------------
# We Do
# --------------------------------------------------------------------------------------

def we_do(prs):
    sl = wedo_slide(prs, "Solve using constant difference", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)

    def worked(x, top, bottom, shifted_top, shifted_bottom, answer, add_label):
        equation_row(sl, x, 1.90, top, "-", bottom, "=", "?", bw=0.95, h=0.85,
                     gap=0.14, size=28)
        textbox(sl, x + 0.05, 2.86, 4.60, 0.42, add_label, size=18, color=BLACK)
        equation_row(sl, x, 3.32, shifted_top, "-", shifted_bottom, "=", answer,
                     bw=0.95, h=0.85, gap=0.14, size=28, colors={"a": RED, "b": RED})
        textbox(sl, x + 0.05, 4.28, 4.60, 0.42, "Do the easy subtraction", size=18,
                color=BLACK)
        equation_row(sl, x, 4.74, top, "-", bottom, "=", answer, bw=0.95, h=0.85,
                     gap=0.14, size=28,
                     colors={"c": RED, "c_line": RED, "c_bold": True})
        textbox(sl, x + 0.05, 5.70, 4.60, 0.42, "The gap did not change", size=18,
                color=BLACK)

    def student(x, top, bottom, prompt):
        equation_row(sl, x, 1.90, top, "-", bottom, "=", "?", bw=0.95, h=0.85,
                     gap=0.14, size=28)
        textbox(sl, x + 0.05, 2.86, 4.60, 0.42, prompt, size=18, color=BLACK)
        equation_row(sl, x, 3.32, "", "-", "", "=", "", bw=0.95, h=0.85, gap=0.14,
                     size=28)
        textbox(sl, x + 0.05, 4.28, 4.60, 0.42, "Do the easy subtraction", size=18,
                color=BLACK)
        equation_row(sl, x, 4.74, top, "-", bottom, "=", "", bw=0.95, h=0.85,
                     gap=0.14, size=28)
        textbox(sl, x + 0.05, 5.70, 4.60, 0.42, "The gap did not change", size=18,
                color=BLACK)

    worked(1.00, "534", "395", "539", "400", "139", "Add 5 to both")
    student(7.50, "352", "197", "197 needs how many to reach 200?")

    step1 = capture(sl, lambda: (
        fill_slot(sl, 7.50, 3.32, 0, "355", bw=0.95, h=0.85, gap=0.14, size=28,
                  color=RED),
        fill_slot(sl, 7.50, 3.32, 1, "200", bw=0.95, h=0.85, gap=0.14, size=28,
                  color=RED),
    ))
    step2 = capture(sl, lambda: fill_slot(
        sl, 7.50, 3.32, 2, "155", bw=0.95, h=0.85, gap=0.14, size=28))
    step3 = capture(sl, lambda: fill_slot(
        sl, 7.50, 4.74, 2, "155", bw=0.95, h=0.85, gap=0.14, size=28, color=RED,
        line=RED, bold=True))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- On the left is the one we did together. Use it as your model.",
        "- Now with your partner: 352 take away 197.",
        "- What round number is 197 close to? How much do we add to both?",
        "",
        "DO:",
        "- Turn and talk for 30 seconds, then work it on whiteboards.",
        "- Take the steps from the class before each click.",
        "",
        "CLICK 1 - add to both:",
        "- 197 needs 3 to reach 200, so add 3 to both. It becomes 355 - 200.",
        "",
        "CLICK 2 - the easy subtraction:",
        "- 355 take away 200 is 155.",
        "",
        "CLICK 3 - back to the original:",
        "- The gap did not change, so 352 take away 197 is also 155.",
        "",
        "WATCH FOR:",
        "- Partners who add 3 to only one number.",
        "",
        click_note(3),
    ]))
    return sl



# --------------------------------------------------------------------------------------
# Hinge 2 - finger vote
# --------------------------------------------------------------------------------------

def hinge_two(prs):
    sl = hinge_slide(prs, "Which keeps the difference?   423 - 296", icon_name="thumb")
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    def option(x, letter, caption, expression):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.12, 5.10, 2.20)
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

        textbox(sl, x + 1.28, 2.40, 3.60, 0.50, caption, size=21, bold=True,
                color=CHALK)
        equation_row(sl, x + 0.22, 3.25, expression[0], "-", expression[1], "=", "?",
                     bw=1.00, h=0.80, gap=0.15, size=26)

    option(0.90, "A", "add 4 to both", ("427", "300"))
    option(7.00, "B", "add 4 to one", ("427", "296"))

    step1 = capture(sl, lambda: (
        icon(sl, "tick", 1.05, 4.50, 0.80),
        icon(sl, "cross", 7.15, 4.50, 0.80),
    ))
    step2 = capture(sl, lambda: (
        textbox(sl, 2.05, 4.58, 3.90, 0.80,
                ["Both numbers changed.", "427 - 300 = 127."], size=19, bold=True,
                color=GREEN, space_after=2),
        gap_bar(sl, 1.20, 5.58, 1.55, "296", "423", box_w=0.72, box_h=0.48, size=14),
        gap_bar(sl, 1.45, 6.18, 1.55, "300", "427", box_w=0.72, box_h=0.48, size=14),
    ))
    step3 = capture(sl, lambda: (
        textbox(sl, 8.15, 4.58, 3.90, 0.80,
                ["Only one number changed.", "The gap is now longer."], size=19,
                bold=True, color=RED, space_after=2),
        gap_bar(sl, 7.30, 5.58, 1.55, "296", "423", box_w=0.72, box_h=0.48, size=14),
        gap_bar(sl, 7.30, 6.18, 1.95, "296", "427", box_w=0.72, box_h=0.48, size=14),
    ))

    click_reveal(sl, [step1, step2, step3])
    notes(sl, "\n".join([
        "SAY:",
        "- Finger vote. Which one keeps the difference the same for 423 take away 296?",
        "- A is add 4 to both. B is add 4 to one.",
        "- Hold up one finger for A or two fingers for B on three.",
        "",
        "DO:",
        "- Scan the room before you click. The answer is A.",
        "",
        "CLICK 1 - the verdict:",
        "- A is correct. B is not.",
        "",
        "CLICK 2 - why A works:",
        "- Both numbers moved up 4, so the bars are the same length.",
        "- 427 take away 300 is 127, so 423 take away 296 is also 127.",
        "",
        "CLICK 3 - why B does not:",
        "- Only the top number moved, so the bottom bar is longer.",
        "- A longer gap means a different answer.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more choose A.",
        "PIVOT if students choose B - they are changing only one number.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl



def reteach_frame(prs):
    sl = white_slide(prs, "A frame you can always use")
    optional_icon(sl, 11.95, 0.18, 1.05)
    equation_row(sl, 1.00, 1.80, "645", "-", "398", "=", "?", bw=1.15, h=0.85, size=30)

    steps = [
        ("Step 1", "The bottom number 398 needs 2 to reach 400."),
        ("Step 2", "Add 2 to BOTH:  647 - 400."),
        ("Step 3", "647 - 400 = 247."),
    ]
    y = 3.15
    for label, text in steps:
        step_chip(sl, 1.00, y, label)
        textbox(sl, 2.55, y + 0.08, 9.20, 0.50, text, size=21, color=BLACK)
        y += 0.95

    textbox(sl, 1.00, 6.10, 8.00, 0.60, "So 645 - 398 = 247", size=30, bold=True,
            color=GREEN)
    textbox(sl, 7.30, 1.95, 5.00, 0.90,
            "Round the bottom number, then match the top.", size=22, bold=True,
            color=ORANGE)
    notes(sl, "\n".join([
        "SAY:",
        "- Here is a frame you can use every time.",
        "- Make the bottom number round, then do the same to the top.",
        "- 398 needs 2 to reach 400, so add 2 to both. 647 take away 400 is 247.",
        "",
        "DO:",
        "- Fill the frame together, then re-check with 281 - 195.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl



# --------------------------------------------------------------------------------------
# You Do and Exit Ticket
# --------------------------------------------------------------------------------------

def you_do(prs):
    sl = white_slide(prs, "Your turn: keep the difference", icon_name="gridbook")

    steps = ["First: round the bottom number.",
             "Next: add the same amount to the top.",
             "Then: do the easy subtraction."]
    x = 0.85
    for step in steps:
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.60, 3.75, 0.66)
        band.fill.solid()
        band.fill.fore_color.rgb = LIGHTBLUE
        band.line.fill.background()
        tf = band.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = step
        run.font.size = Pt(16)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK
        x += 3.90

    columns = [
        ("mild", "Mild", ["47 - 19", "63 - 28", "85 - 39"],
         "Enabling Scaffold - the add to both step is already shown."),
        ("warm", "Warm", ["463 - 199", "532 - 295", "641 - 398"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["726 - 497", "803 - 596", "Explain why it works"],
         "Extension - choose the amount and explain constant difference."),
    ]
    x = 0.85
    for key, label, questions, blurb in columns:
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.55, 3.75, 3.55)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        icon(sl, key, x + 0.20, 2.74, 0.46)
        textbox(sl, x + 1.35, 2.78, 2.20, 0.50, label, size=22, bold=True, color=CHALK)
        textbox(sl, x + 0.25, 3.50, 3.30, 1.70, questions, size=22, color=BLACK,
                space_after=8)
        textbox(sl, x + 0.25, 5.32, 3.30, 0.70, blurb, size=14, color=CHALK)
        x += 3.90

    callout(sl, 7.60, 6.35, 5.10, 0.80, "Now move to your grid book",
            "Leave the steps on your whiteboard to help!")
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn now. Round the bottom number, do the same to the top, subtract.",
        "- Start where you are ready. Mild, warm or spicy.",
        "",
        "DO:",
        "- Circulate. Ask: did you change BOTH numbers by the same amount?",
        "- Mild students get the Enabling Scaffold sheet.",
        "- Spicy students get the Extension sheet.",
        "",
        "WATCH FOR:",
        "- Students changing only one number, or rounding the top number instead.",
    ]))
    return sl



def exit_ticket(prs):
    sl = white_slide(prs, "Show what you know", icon_name="gridbook")
    textbox(sl, 0.85, 1.55, 11.60, 0.55,
            "Use constant difference. Show what you add to both numbers.", size=22,
            bold=True, color=CHALK)

    for i, (x, question) in enumerate(((1.30, ("645", "398")), (7.40, ("274", "195")))):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x - 0.35, 2.35, 4.90, 3.45)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        textbox(sl, x - 0.20, 2.50, 4.60, 0.45, "Question %d" % (i + 1), size=19,
                bold=True, color=CHALK)
        equation_row(sl, x, 3.15, question[0], "-", question[1], "=", "?", bw=1.05,
                     h=0.85, size=30)
        textbox(sl, x - 0.20, 4.35, 4.60, 1.35,
                ["I added ____ to both numbers.", "New subtraction: ____ - ____",
                 "Answer: ____"],
                size=18, color=BLACK, space_after=8)

    notes(sl, "\n".join([
        "SAY:",
        "- Exit ticket. Two questions using constant difference.",
        "- Show me what you added to both numbers, not just the answer.",
        "",
        "DO:",
        "- Independent and silent. Collect grid books or exit slips.",
        "",
        "TEACHER NOTES:",
        "Assesses success criteria 2 and 3. Answers: 247 and 79.",
    ]))
    return sl



# --------------------------------------------------------------------------------------
# Summarise
# --------------------------------------------------------------------------------------

def summarise(prs):
    sl = clone_slide(prs, B_SUMMARISE)
    set_runs(one(sl, "2332"), "Using Constant Difference for Subtraction")
    materials = one(sl, "2333")
    set_para(materials, 0, "Materials: Whiteboards, Grid Books, Practice Sheet")
    instructions = one(sl, "2334")
    set_para(instructions, 1, "First: share how you made the bottom number round.")
    set_para(instructions, 2,
             "Next: show the strategy 'Keep the difference the same' in your grid book.")
    notes(sl, "\n".join([
        "SAY:",
        "- Let us pull the lesson together.",
        "- Who can tell me how they made the bottom number round?",
        "- Why does changing both numbers keep the answer the same?",
        "",
        "DO:",
        "- Take two or three student explanations. Record one on the board.",
    ]))
    return sl



def review_reflect(prs):
    sl = clone_slide(prs, B_SUMMARISE)
    set_runs(one(sl, "2332"), "Review & Reflect")
    materials = one(sl, "2333")
    set_para(materials, 0, "Show me a thumb for each goal:")
    instructions = one(sl, "2334")
    set_para(instructions, 0,
             "I can find a round number close to the number I am subtracting.")
    set_para(instructions, 1,
             "I can change both numbers by the same amount to keep the difference.")
    set_para(instructions, 2, "I can solve the easier subtraction.")
    set_para(instructions, 3,
             "Turn and talk: why does changing both numbers keep the answer the same?")
    icon(sl, "thumb", 11.35, 2.05, 0.90)
    icon(sl, "turntalk", 12.30, 2.05, 0.90)
    notes(sl, "\n".join([
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why changing both numbers keeps the answer",
        "  the same.",
        "",
        "DO:",
        "- Read each goal, pause, and scan the thumbs before moving on.",
        "- Note any students showing thumbs down for goal 2 or 3.",
    ]))
    return sl



def review_matrix(prs):
    sl = clone_slide(prs, B_REVIEW_MATRIX)
    notes(sl, "\n".join([
        "SAY:",
        "- Choose the review activity that suits your class today.",
        "",
        "TEACHER NOTES:",
        "Pick one cell based on what you saw during the Explore.",
    ]))
    return sl



# --------------------------------------------------------------------------------------
# Assembly
# --------------------------------------------------------------------------------------

def retitle_front_matter(prs):
    slide = prs.slides[0]
    set_runs(one(slide, "734"), "Session 2 - Addition & Subtraction 9")
    notes(slide, "\n".join([
        "SAY:",
        "- Session 2 for the week. Today it is subtraction using compensation.",
        "",
        "TEACHER NOTES:",
        "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
        "Reveals are on-slide animations. Click to step through each worked example.",
    ]))



def build():
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    original_count = len(prs.slides._sldIdLst)

    retitle_front_matter(prs)

    print("Building lesson slides...")
    daily_review_divider(prs)
    daily_review_model(prs)
    daily_review_turn(prs)

    fluency_divider(prs)
    fluency_model(prs)
    fluency_turn(prs)

    launch_needs(prs)
    launch_gap(prs)

    lesson_header(prs)
    li_sc(prs)
    vocab_title(prs)
    vocab_difference(prs)
    vocab_constant_difference(prs)

    explore_needs(prs)
    i_do_step1(prs)
    i_do_step2(prs)

    hinge_one(prs)
    reteach_bars(prs)

    we_do(prs)

    hinge_two(prs)
    reteach_frame(prs)

    you_do(prs)
    exit_ticket(prs)

    summarise(prs)
    review_reflect(prs)
    review_matrix(prs)

    new_count = len(prs.slides._sldIdLst) - original_count
    print("  built %d lesson slides" % new_count)

    delete_slides(prs, range(FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE + 1))

    for slide in prs.slides:
        set_fade(slide)

    problems = check_bounds(prs) + check_animation(prs)
    if problems:
        print("LAYOUT / ANIMATION WARNINGS (%d):" % len(problems))
        for line in problems:
            print(line)

    animated = sum(
        1 for slide in prs.slides if slide._element.find(qn("p:timing")) is not None
    )
    print("  %d slides carry click animations" % animated)

    os.makedirs(OUT_DIR, exist_ok=True)
    out_path = os.path.join(OUT_DIR, OUT_NAME)
    prs.save(out_path)
    copy_resources(OUT_DIR, RESOURCES)
    print("Wrote %s (%d slides)" % (out_path, len(prs.slides._sldIdLst)))
    return out_path

if __name__ == "__main__":
    build()
