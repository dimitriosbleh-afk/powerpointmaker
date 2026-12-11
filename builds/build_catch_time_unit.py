"""
Week 7, Term 3 2026 - Time & Duration, Sessions 1 to 5 (Year 3/4 Measurement).

Converts output/Time_And_Duration_Year3_4_Unit into the Diamond Creek East "CATCH"
template, in the current house format:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - Number Fluency is three slides: model, whiteboard turn, then a book practice set
    with its own worked example and answers revealed one click each
  - division fluency uses renaming language in place-value terms, never "carry"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual representation, not just the answer
  - vocabulary words carry a diagram beside them
  - You Do slides carry a worked example of the set-out students must copy

Shared machinery lives in builds/_catch_lib.py.

Usage:  python builds/build_catch_time_unit.py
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

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Week7_Time_And_Duration")
OUT_NAME = "Sessions 1-5, Week 7 -  Measurement_ Time & Duration.pptx"

SRC_RESOURCES = os.path.join(ROOT, "output", "Time_And_Duration_Year3_4_Unit",
                             "Resources")
PRACTICE = {
    1: "Units of Time Practice",
    2: "Reading Clocks Practice",
    3: "Estimating Time Practice",
    4: "am and pm Practice",
    5: "Elapsed Time Practice",
}


def resource_map():
    """{absolute source pdf: flat destination filename} across all five sessions."""
    mapping = {}
    for session in range(1, 6):
        prefix = "Session %d Lesson %d " % (session, session)
        for stem in ("Enabling Scaffold", "Extension", "Answer Key", PRACTICE[session]):
            mapping[os.path.join(SRC_RESOURCES, prefix + stem + ".pdf")] = (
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
    ["DAILY REVIEW", "Jump strategy", "Partition to add and subtract",
     "Tenths and hundredths", "Renaming decimals", "Counting by fractions"],
    ["FLUENCY (PLC)", "Short division", "Short division", "Short division",
     "Short division", "Short division"],
    ["LESSON FOCUS", "Units of time and how they fit together",
     "Reading clocks to the nearest minute",
     "Clocks with no marks, and estimating time", "Using am and pm",
     "How long between two times"],
    ["RESOURCES", "Enabling Scaffold\nExtension", "Enabling Scaffold\nExtension",
     "Enabling Scaffold\nExtension", "Enabling Scaffold\nExtension",
     "Enabling Scaffold\nExtension"],
]


def front_matter(prs):
    title = prs.slides[0]
    set_runs(one(title, "731"), "Challenge     Week 7, Term 3, 2026")
    set_runs(one(title, "734"), "Sessions 1 to 5 - Measurement: Time & Duration")
    notes(title, "\n".join([
        "SAY:",
        "- Five sessions this week, all about time.",
        "- Units of time, reading clocks, estimating, am and pm, then elapsed time.",
        "",
        "TEACHER NOTES:",
        "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
        "Reveals are on-slide animations. Click to step through each worked example.",
        "Print the Enabling Scaffold and Extension for each session from Resources.",
        "A geared demonstration clock is worth having on hand all week.",
    ]))

    overview = prs.slides[2]
    table = next(shape for shape in overview.shapes if shape.has_table).table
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
                if r and c:
                    for para in cell.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.underline = False
                            run.font.color.rgb = BLACK


# --------------------------------------------------------------------------------------
# Extra visuals used only by this unit
# --------------------------------------------------------------------------------------

def hundredths_grid(sl, x, y, side, shaded, fill=None):
    """10 x 10 grid with the first `shaded` squares filled."""
    made = []
    cell = side / 10.0
    fill = fill or ORANGE
    for row in range(10):
        for col in range(10):
            index = row * 10 + col
            square = add_shape(sl, MSO_SHAPE.RECTANGLE, x + col * cell,
                               y + row * cell, cell, cell)
            square.fill.solid()
            square.fill.fore_color.rgb = fill if index < shaded else WHITE
            square.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
            square.line.width = Pt(0.5)
            made.append(square)
    return made


def strip_tenths(sl, x, y, w, shaded, h=0.55):
    """Fraction strip in ten parts (thin wrapper over the shared tenths bar)."""
    return tenths_bar(sl, x, y, shaded, w=w, h=h)


# --------------------------------------------------------------------------------------
# Daily Review - one generic animated frame, per-session content supplied as a callback
# --------------------------------------------------------------------------------------

def review_slide(prs, title, icon_name, draw, note_lines, prompt=None):
    """draw(sl) returns a list of click steps (each a list of shapes)."""
    sl = white_slide(prs, title, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.95, 1.56, 11.20, 0.48, prompt, size=21, bold=True, color=CHALK)
    steps = draw(sl)
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(len(steps))]))
    return sl


def review_divider(prs, focus, note_lines):
    return divider_review(prs, focus, note_lines)


# ======================================================================================
# Daily Review content, session by session
# ======================================================================================

def _jump_review(question, labels, jumps, answer, note_lines):
    """Shared frame for the Session 1 jump-strategy reviews."""
    def draw(sl):
        parts = number_line(sl, 1.40, 4.05, 10.00, labels, jumps)
        steps = [parts["line"]] + parts["jumps"]
        steps.append(capture(sl, lambda: textbox(
            sl, 1.40, 5.05, 10.00, 0.75, answer, size=34, bold=True, color=GREEN,
            align=PP_ALIGN.CENTER)))
        return steps
    return draw, note_lines


def s1_dr_model(prs):
    draw, note_lines = _jump_review(
        "48 + 35", ["48", "78", "83"], [(0, 1, "+30"), (1, 2, "+5")], "48 + 35 = 83",
        [
            "SAY:",
            "- Warm up with the jump strategy. Keep the first number whole.",
            "- 35 is 30 and 5, so that is two jumps.",
            "",
            "CLICK 1 - the line: start on 48.",
            "CLICK 2 - jump the tens: 48 plus 30 lands on 78.",
            "CLICK 3 - jump the ones: 78 plus 5 lands on 83.",
            "CLICK 4 - the answer: 48 plus 35 is 83.",
        ])
    return review_slide(prs, "Jump strategy: 48 + 35", "teacher", draw, note_lines,
                        prompt="Keep the first number whole. Jump the tens, then the ones.")


def s1_dr_turn_a(prs):
    draw, note_lines = _jump_review(
        "156 + 27", ["156", "176", "183"], [(0, 1, "+20"), (1, 2, "+7")],
        "156 + 27 = 183",
        [
            "SAY:",
            "- Your turn. 156 plus 27. Jump the tens first, then the ones.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it. Scan before you click.",
            "",
            "CLICK 1 - the line.  CLICK 2 - plus 20 to 176.",
            "CLICK 3 - plus 7 to 183.  CLICK 4 - the answer.",
        ])
    return review_slide(prs, "Your turn: 156 + 27", "whiteboard", draw, note_lines,
                        prompt="Jump the tens first, then the ones. Show your jumps.")


def s1_dr_turn_b(prs):
    draw, note_lines = _jump_review(
        "83 - 26", ["57", "63", "83"], [(2, 1, "-20"), (1, 0, "-6")], "83 - 26 = 57",
        [
            "SAY:",
            "- Your turn. 83 take away 26. Subtraction jumps go LEFT.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1 - the line.  CLICK 2 - back 20 to 63.",
            "CLICK 3 - back 6 to 57.  CLICK 4 - the answer.",
            "",
            "WATCH FOR:",
            "- Students jumping right. Ask: is the answer bigger or smaller than 83?",
        ])
    return review_slide(prs, "Your turn: 83 - 26", "whiteboard", draw, note_lines,
                        prompt="Jump BACK by tens first, then the ones.")


def _partition_review(a, b, op, parts_a, parts_b, sums, answer, note_lines):
    def draw(sl):
        textbox(sl, 0.95, 2.10, 6.00, 0.60, "%s %s %s" % (a, op, b), size=30,
                bold=True, color=BLACK)
        rows = []
        rows.append(capture(sl, lambda: (
            textbox(sl, 0.95, 2.95, 1.25, 0.62, "%s =" % a, size=21, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, 2.30, 2.95, parts_a, box_w=1.00, gap=0.36, size=22,
                          box_h=0.62),
            textbox(sl, 0.95, 3.75, 1.25, 0.62, "%s =" % b, size=21, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, 2.30, 3.75, parts_b, box_w=1.00, gap=0.36, size=22,
                          box_h=0.62),
        )))
        rows.append(capture(sl, lambda: (
            textbox(sl, 0.95, 4.65, 1.25, 0.62, op, size=21, bold=True, color=RED,
                    anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, 2.30, 4.65, sums, box_w=1.00, gap=0.36, size=22,
                          box_h=0.62, color=BLUE),
        )))
        rows.append(capture(sl, lambda: textbox(
            sl, 0.95, 5.60, 8.00, 0.70, answer, size=32, bold=True, color=GREEN)))
        return rows
    return draw, note_lines


def s2_dr_model(prs):
    draw, note_lines = _partition_review(
        "234", "152", "+", ["200", "30", "4"], ["100", "50", "2"],
        ["300", "80", "6"], "234 + 152 = 386",
        [
            "SAY:",
            "- Warm up. Split each number into hundreds, tens and ones.",
            "",
            "CLICK 1 - partition both numbers.",
            "CLICK 2 - add the matching parts: 300, 80 and 6.",
            "CLICK 3 - put them back together: 386.",
        ])
    return review_slide(prs, "Partition to add: 234 + 152", "teacher", draw, note_lines,
                        prompt="Split each number, add the matching parts, then recombine.")


def s2_dr_turn_a(prs):
    draw, note_lines = _partition_review(
        "367", "215", "+", ["300", "60", "7"], ["200", "10", "5"],
        ["500", "70", "12"], "367 + 215 = 582",
        [
            "SAY:",
            "- Your turn. 367 plus 215. Split into hundreds, tens and ones.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1 - the two partitions.",
            "CLICK 2 - the matching parts: 500, 70 and 12.",
            "CLICK 3 - 500 and 70 and 12 makes 582.",
            "",
            "WATCH FOR:",
            "- The ones make 12, so this one needs renaming when recombining.",
        ])
    return review_slide(prs, "Your turn: 367 + 215", "whiteboard", draw, note_lines,
                        prompt="Split into hundreds, tens and ones. Add each part.")


def s2_dr_turn_b(prs):
    draw, note_lines = _partition_review(
        "285", "143", "-", ["200", "80", "5"], ["100", "40", "3"],
        ["100", "40", "2"], "285 - 143 = 142",
        [
            "SAY:",
            "- Your turn. 285 take away 143. Subtract each part.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1 - the two partitions.",
            "CLICK 2 - subtract each column: 100, 40 and 2.",
            "CLICK 3 - the answer is 142.",
        ])
    return review_slide(prs, "Your turn: 285 - 143", "whiteboard", draw, note_lines,
                        prompt="Subtract the hundreds, then the tens, then the ones.")


def s3_dr_model(prs):
    def draw(sl):
        strip_tenths(sl, 1.20, 2.35, 8.20, 10, h=0.70)
        textbox(sl, 1.20, 3.20, 8.20, 0.45, "one whole, cut into 10 equal parts",
                size=18, color=CHALK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: textbox(
                sl, 1.20, 3.95, 10.60, 0.60, "Each part is one tenth.", size=24,
                bold=True, color=BLACK)),
            capture(sl, lambda: textbox(
                sl, 1.20, 4.70, 10.60, 0.60, "10 tenths make 1 whole.", size=24,
                bold=True, color=ORANGE)),
            capture(sl, lambda: textbox(
                sl, 1.20, 5.50, 10.60, 0.70, "1 = 10 tenths = 1.0", size=32,
                bold=True, color=GREEN)),
        ]
    return review_slide(prs, "1 whole = ten tenths", "teacher", draw, [
        "SAY:",
        "- Warm up on tenths. Here is one whole strip cut into 10 equal parts.",
        "",
        "CLICK 1 - name the part: each one is a tenth.",
        "CLICK 2 - count them: 10 tenths make 1 whole.",
        "CLICK 3 - write it: 1 = 10 tenths = 1.0",
    ], prompt="Count the equal parts with me.")


def s3_dr_turn_a(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.30, 5.60, 0.60, "How many TENTHS in 1 whole?", size=24,
                bold=True, color=BLACK)
        textbox(sl, 0.95, 4.10, 5.60, 0.60, "How many HUNDREDTHS in 1 tenth?",
                size=24, bold=True, color=BLACK)
        return [
            capture(sl, lambda: textbox(sl, 7.20, 2.30, 5.00, 0.70, "10 tenths",
                                        size=32, bold=True, color=GREEN)),
            capture(sl, lambda: textbox(sl, 7.20, 4.10, 5.00, 0.70, "10 hundredths",
                                        size=32, bold=True, color=GREEN)),
            capture(sl, lambda: textbox(
                sl, 0.95, 5.35, 11.40, 0.70,
                "Each part splits into 10 smaller parts every time.", size=24,
                bold=True, color=ORANGE)),
        ]
    return review_slide(prs, "Your turn: tenths and hundredths", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Two questions on your whiteboard.",
        "",
        "DO:",
        "- 45 seconds, then chin it.",
        "",
        "CLICK 1 - ten tenths in one whole.",
        "CLICK 2 - ten hundredths in one tenth.",
        "CLICK 3 - the pattern: each part splits into 10 smaller parts.",
    ], prompt="Answer both on your whiteboard.")


def s3_dr_turn_b(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.35, 7.60, 0.70, "0.1  is the same as  ____ hundredths",
                size=28, bold=True, color=BLACK)
        return [
            capture(sl, lambda: hundredths_grid(sl, 8.90, 2.20, 2.60, 10)),
            capture(sl, lambda: textbox(
                sl, 0.95, 3.40, 7.60, 0.60,
                "One tenth is one whole column of the hundred square.", size=21,
                color=BLACK)),
            capture(sl, lambda: textbox(
                sl, 0.95, 4.35, 7.60, 0.75, "0.1 = 10 hundredths", size=32, bold=True,
                color=GREEN)),
        ]
    return review_slide(prs, "Your turn: finish the sentence", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Think of one tenth split into 10 little parts.",
        "",
        "DO:",
        "- 45 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the hundred square with one column shaded.",
        "CLICK 2 - that column is one tenth.",
        "CLICK 3 - so 0.1 is 10 hundredths.",
    ], prompt="Think: one tenth split into 10 little parts.")


def _rename_decimal_review(number, tenths, hundredths, note_lines, prompt):
    total = tenths * 10 + hundredths

    def draw(sl):
        textbox(sl, 0.95, 2.30, 3.20, 0.90, number, size=48, bold=True, color=BLACK)
        return [
            capture(sl, lambda: hundredths_grid(sl, 8.30, 2.05, 3.10, total)),
            capture(sl, lambda: textbox(
                sl, 0.95, 3.40, 7.00, 0.60,
                "%d tenths and %d hundredths" % (tenths, hundredths), size=26,
                bold=True, color=BLUE)),
            capture(sl, lambda: textbox(
                sl, 0.95, 4.25, 7.00, 0.60,
                "%d tenths = %d hundredths" % (tenths, tenths * 10), size=24,
                bold=True, color=ORANGE)),
            capture(sl, lambda: textbox(
                sl, 0.95, 5.15, 7.00, 0.80,
                "%s = %d hundredths" % (number, total), size=34, bold=True,
                color=GREEN)),
        ]
    return draw, note_lines, prompt


def s4_dr_model(prs):
    draw, note_lines, prompt = _rename_decimal_review("0.25", 2, 5, [
        "SAY:",
        "- Warm up on renaming decimals. Read 0.25 as tenths and hundredths.",
        "",
        "CLICK 1 - the hundred square with 25 shaded.",
        "CLICK 2 - that is 2 whole columns and 5 more: 2 tenths and 5 hundredths.",
        "CLICK 3 - 2 tenths is the same as 20 hundredths.",
        "CLICK 4 - so 0.25 is 25 hundredths altogether.",
    ], "Read it as tenths and hundredths, then as hundredths altogether.")
    return review_slide(prs, "Rename 0.25", "teacher", draw, note_lines, prompt=prompt)


def s4_dr_turn_a(prs):
    draw, note_lines, prompt = _rename_decimal_review("0.40", 4, 0, [
        "SAY:",
        "- Your turn. How many tenths? How many hundredths altogether?",
        "",
        "DO:",
        "- 45 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the shaded square.  CLICK 2 - 4 tenths, 0 hundredths.",
        "CLICK 3 - 4 tenths is 40 hundredths.  CLICK 4 - 0.40 = 40 hundredths.",
        "",
        "WATCH FOR:",
        "- Students reading 0.40 as forty. It is forty hundredths, less than one.",
    ], "How many tenths?  How many hundredths altogether?")
    return review_slide(prs, "Your turn: rename 0.40", "whiteboard", draw, note_lines,
                        prompt=prompt)


def s4_dr_turn_b(prs):
    draw, note_lines, prompt = _rename_decimal_review("0.18", 1, 8, [
        "SAY:",
        "- Your turn. Write it as tenths and hundredths, then total the hundredths.",
        "",
        "DO:",
        "- 45 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the shaded square.  CLICK 2 - 1 tenth and 8 hundredths.",
        "CLICK 3 - 1 tenth is 10 hundredths.  CLICK 4 - 0.18 = 18 hundredths.",
    ], "Write it as tenths and hundredths, then total the hundredths.")
    return review_slide(prs, "Your turn: rename 0.18", "whiteboard", draw, note_lines,
                        prompt=prompt)


def _count_review(sequence, revealed, closing, note_lines, prompt):
    def draw(sl):
        textbox(sl, 0.95, 2.45, 11.40, 0.90, "   ".join(sequence), size=32, bold=True,
                color=BLACK)
        steps = []
        for i, term in enumerate(revealed):
            steps.append(capture(sl, lambda term=term, i=i: textbox(
                sl, 0.95 + i * 3.70, 3.75, 3.50, 0.80, term, size=34, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)))
        steps.append(capture(sl, lambda: textbox(
            sl, 0.95, 5.15, 11.40, 0.80, closing, size=26, bold=True, color=ORANGE)))
        return steps
    return draw, note_lines, prompt


def s5_dr_model(prs):
    draw, note_lines, prompt = _count_review(
        ["1/4", "2/4", "3/4", "1", "1 1/4", "___", "___", "___"],
        ["1 2/4", "1 3/4", "2"],
        "Four quarters make one whole, then the count starts again.",
        [
            "SAY:",
            "- Count by quarters with me: one quarter, two quarters, three quarters, one.",
            "- Keep going past one.",
            "",
            "CLICK 1, 2, 3 - the next three terms, one at a time.",
            "CLICK 4 - the pattern: four quarters make a whole.",
        ], "Count with me, then work out the next three terms.")
    return review_slide(prs, "Count by quarters", "choral", draw, note_lines,
                        prompt=prompt)


def s5_dr_turn_a(prs):
    draw, note_lines, prompt = _count_review(
        ["1/3", "2/3", "1", "___", "___", "___"],
        ["1 1/3", "1 2/3", "2"],
        "Three thirds make one whole.",
        [
            "SAY:",
            "- Your turn. Keep counting by thirds. Write the next three terms.",
            "",
            "DO:",
            "- 45 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1, 2, 3 - the three terms.  CLICK 4 - three thirds make a whole.",
        ], "Write the next three terms.")
    return review_slide(prs, "Your turn: count by thirds", "whiteboard", draw,
                        note_lines, prompt=prompt)


def s5_dr_turn_b(prs):
    draw, note_lines, prompt = _count_review(
        ["1/2", "1", "1 1/2", "___", "___", "___", "___"],
        ["2", "2 1/2", "3"],
        "Two halves make one whole. Say the mixed numbers out loud.",
        [
            "SAY:",
            "- Your turn. Count by halves. Include the mixed numbers.",
            "",
            "DO:",
            "- 45 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1, 2, 3 - the terms.  CLICK 4 - two halves make a whole.",
            "",
            "TEACHER NOTES:",
            "The fourth term is 3 and a half - say it if the class needs it.",
        ], "Include the mixed numbers. Write the next four terms.")
    return review_slide(prs, "Your turn: count by halves", "whiteboard", draw,
                        note_lines, prompt=prompt)


# ======================================================================================
# SESSION 1 - Units of time and how they fit together
# ======================================================================================

def s1_launch(prs):
    sl = white_slide(prs, "Seconds, minutes, hours - which one fits?",
                     icon_name="teacher")
    events = [("A blink", "seconds", 2.30), ("Play lunch", "minutes", 3.55),
              ("A night of sleep", "hours", 4.80)]
    for label, unit, y in events:
        chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, y, 3.90, 0.85)
        chip.fill.solid()
        chip.fill.fore_color.rgb = LIGHTBLUE
        chip.line.fill.background()
        tf = chip.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = label
        run.font.size = Pt(24)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK

    steps = []
    for i, (label, unit, y) in enumerate(events):
        steps.append(capture(sl, lambda y=y, unit=unit: (
            shift_arrow(sl, 5.15, y + 0.12, 0.60, 0.58, "", color=ORANGE),
            textbox(sl, 6.05, y + 0.16, 3.20, 0.60, unit, size=28, bold=True,
                    color=GREEN),
        )))
    steps.append(capture(sl, lambda: textbox(
        sl, 0.95, 6.00, 11.40, 0.75,
        "We pick the unit that gives a sensible-sized number.", size=26, bold=True,
        color=ORANGE)))

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- How long does each of these take? Do not give me a number yet - give me a unit.",
        "",
        "CLICK 1 - a blink: seconds. Far too short for minutes.",
        "CLICK 2 - play lunch: minutes. We would never say 1200 seconds.",
        "CLICK 3 - a night of sleep: hours.",
        "",
        "CLICK 4 - name the idea:",
        "- We pick the unit that gives a sensible-sized number.",
        "",
        "DO:",
        "- Take a couple of student examples for each unit before you click.",
        "",
        click_note(4),
    ]))
    return sl


def s1_i_do_1(prs):
    sl = white_slide(prs, "Watch me: building the units of time", icon_name="teacher")
    rows = [("1 minute", "60 seconds"), ("1 hour", "60 minutes"),
            ("1 day", "24 hours")]
    steps = []
    for i, row in enumerate(rows):
        steps.append(capture(sl, lambda i=i, row=row: (
            unit_ladder(sl, 1.10, 1.95 + i * 0.90, [row], w=5.40, row_h=0.74),
            step_chip(sl, 7.20, 2.00 + i * 0.90, "Step %d" % (i + 1)),
            textbox(sl, 8.75, 2.08 + i * 0.90, 3.80, 0.70,
                    ["Count 60 seconds and you have a minute.",
                     "Count 60 minutes and you have an hour.",
                     "Count 24 hours and you have a whole day."][i], size=17,
                    color=BLACK),
        )))
    steps.append(capture(sl, lambda: (
        textbox(sl, 1.10, 4.90, 11.20, 0.60,
                "Each unit is built from the one below it.", size=26, bold=True,
                color=ORANGE),
        textbox(sl, 1.10, 5.65, 11.20, 0.90,
                ["To go DOWN a unit (bigger number), multiply.",
                 "To go UP a unit (smaller number), divide."], size=21, color=BLACK,
                space_after=6),
    )))

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me build the units of time from the smallest up.",
        "",
        "CLICK 1 - seconds to minutes: 60 seconds make 1 minute.",
        "CLICK 2 - minutes to hours: 60 minutes make 1 hour.",
        "CLICK 3 - hours to days: 24 hours make 1 day.",
        "",
        "CLICK 4 - the rule:",
        "- Going down a unit makes the number bigger, so we multiply.",
        "- Going up a unit makes the number smaller, so we divide.",
        "",
        "WATCH FOR:",
        "- Students who think 100 seconds make a minute. It is 60.",
        "",
        click_note(4),
    ]))
    return sl


def s1_i_do_2(prs):
    sl = white_slide(prs, "Watch me: which is longer, 2 minutes or 100 seconds?",
                     icon_name="teacher")
    textbox(sl, 0.95, 1.58, 11.40, 0.50,
            "Different units. I cannot compare them yet.", size=22, bold=True,
            color=RED)

    steps = [
        capture(sl, lambda: (
            step_chip(sl, 0.95, 2.25, "Step 1"),
            textbox(sl, 2.50, 2.33, 9.60, 0.55,
                    "Change both to the SAME unit. Seconds is easiest here.",
                    size=21, color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 3.05, "Step 2"),
            textbox(sl, 2.50, 3.13, 9.60, 0.55,
                    "2 minutes = 2 x 60 = 120 seconds.", size=21, color=BLACK),
            unit_ladder(sl, 2.50, 3.80, [("2 minutes", "120 seconds")], w=5.00,
                        row_h=0.72),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 4.75, "Step 3"),
            textbox(sl, 2.50, 4.83, 9.60, 0.55,
                    "Now compare: 120 seconds against 100 seconds.", size=21,
                    color=BLACK),
        )),
        capture(sl, lambda: (
            textbox(sl, 0.95, 5.60, 11.40, 0.75,
                    "2 minutes is longer than 100 seconds.", size=32, bold=True,
                    color=GREEN),
            textbox(sl, 0.95, 6.35, 11.40, 0.50,
                    "Same unit first, then compare. Always.", size=22, bold=True,
                    color=ORANGE),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Which is longer, 2 minutes or 100 seconds?",
        "- I cannot tell yet, because the units are different.",
        "",
        "CLICK 1 - Step 1: change both to the same unit.",
        "CLICK 2 - Step 2: 2 minutes is 2 lots of 60, so 120 seconds.",
        "CLICK 3 - Step 3: now compare 120 with 100.",
        "CLICK 4 - the answer: 2 minutes is longer.",
        "",
        "WATCH FOR:",
        "- Students who compare 2 with 100 and say 100 seconds is longer.",
        "",
        click_note(4),
    ]))
    return sl


def s1_hinge_1(prs):
    sl = hinge_slide(prs, "Which is longer:  1 hour or 75 minutes?",
                     icon_name="whiteboard")
    textbox(sl, 7.00, 1.85, 4.90, 1.00,
            "Change to the SAME unit first, then compare.", size=21, color=BLACK)
    textbox(sl, 1.10, 1.85, 5.60, 0.60, "1 hour   or   75 minutes", size=30,
            bold=True, color=BLACK)

    steps = [
        capture(sl, lambda: (
            unit_ladder(sl, 1.10, 2.70, [("1 hour", "60 minutes")], w=5.00,
                        row_h=0.74),
            textbox(sl, 7.00, 3.05, 4.90, 0.55, "1 hour is 60 minutes.", size=20,
                    bold=True, color=ORANGE),
        )),
        capture(sl, lambda: (
            textbox(sl, 1.10, 3.65, 5.60, 0.55, "60 minutes  or  75 minutes",
                    size=26, bold=True, color=BLUE),
        )),
        capture(sl, lambda: (
            textbox(sl, 1.10, 4.45, 6.20, 0.75, "75 minutes is longer.", size=32,
                    bold=True, color=GREEN),
            gap_bar(sl, 7.00, 4.35, 1.60, "0", "60", box_w=0.72, box_h=0.48, size=14,
                    label="1 hour"),
            gap_bar(sl, 7.00, 5.30, 2.00, "0", "75", box_w=0.72, box_h=0.48, size=14,
                    label="75 minutes"),
            icon(sl, "tick", 11.10, 4.70, 0.90),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn on whiteboards. Which is longer, 1 hour or 75 minutes?",
        "- Change to the same unit first.",
        "",
        "DO:",
        "- Say 'Show me on three, two, one.' Scan before you click.",
        "",
        "CLICK 1 - convert: 1 hour is 60 minutes.",
        "CLICK 2 - now both are in minutes: 60 or 75.",
        "CLICK 3 - the answer and the picture: the 75 bar is longer.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more say 75 minutes.",
        "PIVOT if students compare 1 with 75 without converting.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s1_reteach_line_up(prs):
    sl = white_slide(prs, "Line the units up to compare")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "Every 1 minute sits above 60 seconds. Match the units, then compare.",
            size=21, bold=True, color=CHALK)

    for i, (minutes, seconds) in enumerate((("1 min", "60 s"), ("2 min", "120 s"),
                                            ("3 min", "180 s"))):
        x = 1.30 + i * 3.60
        numbox(sl, x, 2.45, minutes, w=2.40, h=0.80, size=24, color=BLUE)
        shift_arrow(sl, x + 1.05, 3.35, 0.30, 0.55, "x 60")
        numbox(sl, x, 4.15, seconds, w=2.40, h=0.80, size=24, color=ORANGE)

    textbox(sl, 0.95, 5.25, 11.40, 0.70,
            "Once both rows are in the same unit, the bigger number is the longer time.",
            size=22, color=BLACK)
    textbox(sl, 0.95, 6.05, 11.40, 0.55, "Re-check together:  90 seconds or 2 minutes?",
            size=22, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Let us line the units up so they are easy to compare.",
        "- Every 1 minute sits above 60 seconds. Two minutes above 120 seconds.",
        "- Once both rows are the same unit, the bigger number is the longer time.",
        "",
        "DO:",
        "- Point to the matching pairs. Re-check with 90 seconds or 2 minutes.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s1_we_do(prs):
    sl = white_slide(prs, "Together: 3 minutes = ? seconds", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)
    textbox(sl, 0.95, 1.60, 9.40, 0.50,
            "With your partner: we are going DOWN a unit, so the number gets bigger.",
            size=21, color=BLACK)

    steps = [
        capture(sl, lambda: (
            step_chip(sl, 0.95, 2.30, "Step 1"),
            textbox(sl, 2.50, 2.38, 9.60, 0.55,
                    "1 minute = 60 seconds, so we multiply by 60.", size=21,
                    color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 3.20, "Step 2"),
            textbox(sl, 2.50, 3.28, 9.60, 0.55, "3 x 60 = 180.", size=21,
                    color=BLACK),
            unit_ladder(sl, 2.50, 3.95, [("3 minutes", "180 seconds")], w=5.20,
                        row_h=0.76),
        )),
        capture(sl, lambda: (
            textbox(sl, 0.95, 5.05, 11.40, 0.80, "3 minutes = 180 seconds", size=34,
                    bold=True, color=GREEN),
            textbox(sl, 0.95, 5.95, 11.40, 0.55,
                    "Check it makes sense: more seconds than minutes, so the number grew.",
                    size=20, color=CHALK),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Together now. 3 minutes is how many seconds?",
        "- We are going down a unit, so the number gets bigger.",
        "",
        "DO:",
        "- Turn and talk for 30 seconds, then work it on whiteboards.",
        "",
        "CLICK 1 - Step 1: 1 minute is 60 seconds, so we multiply by 60.",
        "CLICK 2 - Step 2: 3 times 60 is 180.",
        "CLICK 3 - the answer, and the sense check.",
        "",
        "WATCH FOR:",
        "- Partners who divide by 60 and get a smaller number.",
        "",
        click_note(3),
    ]))
    return sl


def s1_hinge_2(prs):
    sl = hinge_slide(prs, "Choose the best unit:  boiling a kettle", icon_name="thumb")
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    def option(x, letter, answer):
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
        textbox(sl, x + 1.28, 2.42, 3.60, 0.70, answer, size=24, bold=True,
                color=CHALK)

    option(0.90, "A", "about 3 minutes")
    option(7.00, "B", "about 3 hours")

    steps = [
        capture(sl, lambda: (
            icon(sl, "tick", 1.05, 3.90, 0.80),
            icon(sl, "cross", 7.15, 3.90, 0.80),
        )),
        capture(sl, lambda: textbox(
            sl, 2.05, 3.98, 3.90, 0.90,
            ["Minutes gives a sensible number.", "You wait a few minutes."], size=19,
            bold=True, color=GREEN, space_after=2)),
        capture(sl, lambda: (
            textbox(sl, 8.15, 3.98, 3.90, 0.90,
                    ["3 hours is most of an afternoon.", "Far too long for a kettle."],
                    size=19, bold=True, color=RED, space_after=2),
            textbox(sl, 0.90, 5.35, 11.40, 0.70,
                    "Picture the event first, then pick the unit that fits it.",
                    size=26, bold=True, color=ORANGE, align=PP_ALIGN.CENTER),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Finger vote. Which unit fits boiling a kettle?",
        "- Hold up one finger for A or two fingers for B on three.",
        "",
        "DO:",
        "- Scan the room before you click. The answer is A.",
        "",
        "CLICK 1 - the verdict.",
        "CLICK 2 - why A works: minutes gives a sensible-sized number.",
        "CLICK 3 - why B does not: 3 hours is most of an afternoon.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more choose A.",
        "PIVOT if students are guessing rather than picturing the event.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s1_reteach_picture(prs):
    sl = white_slide(prs, "Picture the event, then pick the unit")
    optional_icon(sl, 11.95, 0.18, 1.05)
    panels = [
        ("SECONDS", "very quick", ["a clap", "a jump", "a blink"], ORANGE),
        ("MINUTES", "you could sit through it", ["brushing teeth", "play lunch",
                                                 "a song"], BLUE),
        ("HOURS", "a big part of the day", ["a night of sleep", "a school day",
                                            "a long drive"], CHALK),
    ]
    x = 0.85
    for heading, gist, examples, colour in panels:
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 1.85, 3.75, 4.20)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.20, 2.02, 3.35, 0.62)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = heading
        run.font.size = Pt(21)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 0.25, 2.85, 3.25, 0.50, gist, size=17, italic=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.35, 3.55, 3.05, 2.00, examples, size=20, color=BLACK,
                space_after=10)
        x += 3.90

    textbox(sl, 0.85, 6.20, 11.60, 0.55,
            "Re-check together:  how long to eat your lunch?", size=22, bold=True,
            color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Before you choose a unit, picture the event happening.",
        "- Seconds are for things that are over almost straight away.",
        "- Minutes are for things you could sit through.",
        "- Hours are for a big part of the day.",
        "",
        "DO:",
        "- Take one class example for each column. Re-check with eating lunch.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s1_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "4 minutes = ? seconds", size=22, bold=True,
            color=BLACK)
    textbox(sl, x + 0.25, y + 0.55, 4.45, 0.42, "Going DOWN a unit, so multiply.",
            size=17, color=RED)
    unit_ladder(sl, x + 0.35, y + 1.05, [("1 minute", "60 seconds")], w=4.25,
                row_h=0.62)
    textbox(sl, x + 0.25, y + 1.85, 4.45, 0.50, "4 x 60 = 240", size=24, bold=True,
            color=BLUE)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "4 minutes = 240 seconds", size=22,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def s1_vocab_duration(prs):
    def example(sl, x, y):
        gap_bar(sl, x + 0.20, y + 0.35, 2.60, "start", "finish", box_w=1.05,
                box_h=0.70, size=17, label="how long it lasted")

    def nonexample(sl, x, y):
        clock_face(sl, x + 2.40, y + 0.78, 0.78, hour=3, minute=0, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.68, 5.00, 0.40, "3 o'clock is a moment, not a length",
                size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Duration",
        "How long something lasts, from the start to the finish.",
        ["The bar shows the whole stretch of time."],
        ["A time on a clock is a point in the day,", "not how long something took."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Duration means how long something lasts.",
            "- The bar shows the whole stretch from start to finish. That is a duration.",
            "- A clock showing 3 o'clock tells you a moment, not how long.",
            "",
            "DO:",
            "- Say the word duration together. Ask for the duration of play lunch.",
        ])


def s1_vocab_convert(prs):
    def example(sl, x, y):
        unit_ladder(sl, x + 0.30, y + 0.15, [("2 minutes", "120 seconds")], w=4.90,
                    row_h=0.70)
        textbox(sl, x + 0.30, y + 1.05, 4.90, 0.45, "x 60 to go down a unit", size=17,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        unit_ladder(sl, x + 0.30, y + 0.15, [("2 minutes", "2 seconds")], w=4.90,
                    row_h=0.70)
        textbox(sl, x + 0.30, y + 1.05, 4.90, 0.45, "the number was never changed",
                size=17, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Convert",
        "Change a time into a different unit, keeping the same length.",
        ["2 minutes and 120 seconds are", "the same length of time."],
        ["Swapping the word without changing", "the number is not converting."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Convert means change into a different unit without changing the length.",
            "- 2 minutes and 120 seconds are the same amount of time, written two ways.",
            "- On the right the word changed but the number did not. That is not converting.",
            "",
            "DO:",
            "- Say the word convert together.",
            "",
            "WATCH FOR:",
            "- Students who change the unit but leave the number alone.",
        ])


# ======================================================================================
# Shared clock-reading frames (Sessions 2 and 3)
# ======================================================================================

def clock_teach(prs, title, icon_name, hour, minute, lines, digital, note_lines,
                minute_numbers=False, marks="minutes", prompt=None, hinge=False,
                numbers=True):
    """Clock on the left, reasoning revealed line by line on the right.

    lines: list of (text, colour) revealed one click each.
    digital: the digital time revealed on the final click, with a tick if hinge.
    """
    if hinge:
        sl = hinge_slide(prs, title, icon_name=icon_name)
        top = 1.80
    else:
        sl = white_slide(prs, title, icon_name=icon_name)
        top = 1.62
        if prompt:
            textbox(sl, 0.95, top, 11.20, 0.48, prompt, size=21, bold=True,
                    color=CHALK)
            top += 0.62

    clock_face(sl, 3.45, 4.30, 1.90, hour=hour, minute=minute, marks=marks,
               numbers=numbers, minute_numbers=minute_numbers)

    steps = []
    y = top + 0.30
    for text, colour in lines:
        steps.append(capture(sl, lambda y=y, text=text, colour=colour: textbox(
            sl, 6.85, y, 5.55, 0.80, text, size=21, bold=(colour is not BLACK),
            color=colour)))
        y += 0.86

    steps.append(capture(sl, lambda y=y: (
        digital_box(sl, 6.85, y + 0.15, 2.60, 0.85, digital),
        textbox(sl, 9.70, y + 0.30, 2.70, 0.55, "the time", size=19, color=CHALK),
    ) + ((icon(sl, "tick", 11.20, 5.85, 0.85),) if hinge else ())))

    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(len(steps))]))
    return sl


# ======================================================================================
# SESSION 2 - Reading clocks to the nearest minute
# ======================================================================================

def s2_launch(prs):
    sl = white_slide(prs, "Two hands on the clock", icon_name="teacher")
    clock_face(sl, 3.45, 4.20, 1.90, hour=3, minute=0, marks="minutes")

    steps = [
        capture(sl, lambda: (
            textbox(sl, 6.85, 2.05, 5.55, 0.80,
                    "The SHORT hand tells you the hour.", size=24, bold=True,
                    color=CHALK),
        )),
        capture(sl, lambda: (
            textbox(sl, 6.85, 2.95, 5.55, 0.80,
                    "The LONG hand tells you the minutes.", size=24, bold=True,
                    color=RED),
        )),
        capture(sl, lambda: textbox(
            sl, 6.85, 3.95, 5.55, 1.00,
            "Both hands go around the same face, but they mean different things.",
            size=21, color=BLACK)),
        capture(sl, lambda: textbox(
            sl, 6.85, 5.10, 5.55, 0.90, "Always read the short hand first.", size=26,
            bold=True, color=ORANGE)),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Here is a clock. It has two hands and they do different jobs.",
        "",
        "CLICK 1 - the short hand tells you the hour.",
        "CLICK 2 - the long hand tells you the minutes.",
        "CLICK 3 - both go around the same face, so it is easy to mix them up.",
        "CLICK 4 - the habit: always read the short hand first.",
        "",
        "DO:",
        "- Have students hold up a short arm and a long arm and show you 3 o'clock.",
        "",
        click_note(4),
    ]))
    return sl


def s2_i_do_1(prs):
    sl = white_slide(prs, "Watch me: each number is 5 minutes", icon_name="teacher")
    parts = clock_face(sl, 3.45, 4.25, 1.90, hour=12, minute=0, marks="minutes",
                       minute_numbers=True)
    for shape in parts["minute_numbers"]:
        shape._element.getparent().remove(shape._element)

    steps = [
        capture(sl, lambda: (
            clock_face(sl, 3.45, 4.25, 1.90, marks=None, numbers=False,
                       minute_numbers=True)["minute_numbers"],
            textbox(sl, 6.85, 2.00, 5.55, 0.85,
                    "Count the little marks between two numbers. There are 5.",
                    size=21, color=BLACK),
        )),
        capture(sl, lambda: textbox(
            sl, 6.85, 2.95, 5.55, 0.85,
            "So every number the long hand passes is 5 more minutes.", size=21,
            color=BLACK)),
        capture(sl, lambda: textbox(
            sl, 6.85, 3.90, 5.55, 0.85,
            "The red numbers are the minutes: 5, 10, 15, 20 ...", size=21, bold=True,
            color=RED)),
        capture(sl, lambda: textbox(
            sl, 6.85, 4.95, 5.55, 1.00,
            "Count by 5s around the clock to read the long hand.", size=26, bold=True,
            color=ORANGE)),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- The numbers on a clock do two jobs. Watch.",
        "",
        "CLICK 1 - the minute numbers appear outside the face.",
        "- Count the little marks between two numbers with me. There are 5.",
        "CLICK 2 - so every number the long hand passes is 5 more minutes.",
        "CLICK 3 - read the red numbers: 5, 10, 15, 20 and so on.",
        "CLICK 4 - the habit: count by 5s to read the long hand.",
        "",
        "DO:",
        "- Count around the red numbers together, twice.",
        "",
        "WATCH FOR:",
        "- Students reading the long hand on 5 as five minutes instead of 25.",
        "",
        click_note(4),
    ]))
    return sl


def s2_i_do_2(prs):
    return clock_teach(
        prs, "Watch me: reading 7:25", "teacher", 7, 25,
        [("Short hand is just past 7, so the hour is 7.", CHALK),
         ("Long hand is on 5. Count by 5s: 5, 10, 15, 20, 25.", RED),
         ("7 hours and 25 minutes.", BLACK)],
        "7:25",
        [
            "SAY:",
            "- Watch me read this clock.",
            "",
            "CLICK 1 - the hour: the short hand is just past 7, so the hour is 7.",
            "- Not 8. We take the number it has already passed.",
            "CLICK 2 - the minutes: the long hand is on 5. Count by 5s to 25.",
            "CLICK 3 - put them together: 7 hours and 25 minutes.",
            "CLICK 4 - write it: 7:25.",
            "",
            "WATCH FOR:",
            "- Students rounding the hour up to 8 because the hand is close to it.",
        ],
        minute_numbers=True, prompt="Short hand first, then count the minutes by 5s.")


def s2_i_do_3(prs):
    return clock_teach(
        prs, "Watch me: reading the exact minute, 7:23", "teacher", 7, 23,
        [("Long hand is between 4 and 5.", RED),
         ("The 4 is 20 minutes. Land there first.", CHALK),
         ("Now count the little marks on: 21, 22, 23.", RED),
         ("Short hand is still just past 7.", CHALK)],
        "7:23",
        [
            "SAY:",
            "- This time the long hand is not on a number. Watch what I do.",
            "",
            "CLICK 1 - the long hand is between 4 and 5.",
            "CLICK 2 - land on the number BEFORE it. The 4 is 20 minutes.",
            "CLICK 3 - now count the little marks on from there: 21, 22, 23.",
            "CLICK 4 - check the hour: still just past 7.",
            "CLICK 5 - write it: 7:23.",
            "",
            "DO:",
            "- Point at the marks as you count them on.",
            "",
            "WATCH FOR:",
            "- Students who land on the number AFTER and count backwards by mistake.",
        ],
        minute_numbers=True,
        prompt="Land on the number before, then count the little marks on.")


def s2_hinge_1(prs):
    return clock_teach(
        prs, "What time is this clock?", "whiteboard", 4, 40,
        [("Short hand is past 4, so the hour is 4.", CHALK),
         ("Long hand is on 8. Count by 5s to 40.", RED),
         ("4 hours and 40 minutes.", BLACK)],
        "4:40",
        [
            "SAY:",
            "- Your turn on whiteboards. Read this clock and write the digital time.",
            "- Short hand for the hour, long hand for the minutes.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan for 4:40 before you click.",
            "",
            "CLICK 1 - the hour is 4.",
            "CLICK 2 - the long hand is on 8, so 40 minutes.",
            "CLICK 3 - 4 hours and 40 minutes.",
            "CLICK 4 - the digital time: 4:40.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 4:40.",
            "PIVOT if students write 4:08 - they read the number, not the minutes.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        minute_numbers=True, hinge=True)


def s2_reteach_minutes(prs):
    sl = white_slide(prs, "Use the minute numbers, and the smaller hour")
    optional_icon(sl, 11.95, 0.18, 1.05)
    clock_face(sl, 3.45, 4.25, 1.85, hour=4, minute=40, marks="minutes",
               minute_numbers=True)
    textbox(sl, 6.85, 1.95, 5.55, 0.85, "Two steps, every time:", size=24, bold=True,
            color=CHALK)
    for i, (label, text) in enumerate((
            ("Step 1", "Count by 5s around the RED numbers to the long hand."),
            ("Step 2", "Take the SMALLER hour - the number the short hand has "
                       "already passed."))):
        step_chip(sl, 6.85, 2.85 + i * 1.15, label)
        textbox(sl, 8.40, 2.93 + i * 1.15, 4.05, 1.00, text, size=19, color=BLACK)
    textbox(sl, 6.85, 5.25, 5.55, 0.80, "Minutes first is fine. The hour is the trap.",
            size=22, bold=True, color=ORANGE)
    textbox(sl, 6.85, 6.10, 5.55, 0.50, "Re-check together:  the clock above.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Two steps every time you read a clock.",
        "- Step 1: count by 5s around the red numbers to the long hand.",
        "- Step 2: take the smaller hour - the number the short hand has gone past.",
        "- The minutes are usually fine. The hour is where the mistakes happen.",
        "",
        "DO:",
        "- Read the clock on this slide together using the two steps.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s2_we_do(prs):
    return clock_teach(
        prs, "Read it together", "whiteboard", 2, 15,
        [("Long hand on 3. Count by 5s: 5, 10, 15.", RED),
         ("Short hand just past 2, so the hour is 2.", CHALK),
         ("2 hours and 15 minutes. This one is quarter past.", BLACK)],
        "2:15",
        [
            "SAY:",
            "- Together now. Read this clock with your partner.",
            "",
            "DO:",
            "- Turn and talk for 30 seconds, then work it on whiteboards.",
            "- Take each step from the class before you click.",
            "",
            "CLICK 1 - the minutes: long hand on 3, so 15 minutes.",
            "CLICK 2 - the hour: just past 2.",
            "CLICK 3 - 2 hours and 15 minutes, also called quarter past 2.",
            "CLICK 4 - the digital time: 2:15.",
            "",
            "WATCH FOR:",
            "- Partners who write 3:15 because the long hand is on the 3.",
        ],
        minute_numbers=True, prompt="With your partner: short hand first.")


def s2_hinge_2(prs):
    return clock_teach(
        prs, "Read to the exact minute", "whiteboard", 9, 23,
        [("Long hand is between 4 and 5.", RED),
         ("Land on 4 first: that is 20 minutes.", CHALK),
         ("Count the marks on: 21, 22, 23.", RED),
         ("Short hand is just past 9.", CHALK)],
        "9:23",
        [
            "SAY:",
            "- Your turn on whiteboards. Read this one to the exact minute.",
            "- Land on the nearest number below, then count the little marks on.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan for 9:23 before you click.",
            "",
            "CLICK 1 - the long hand sits between 4 and 5.",
            "CLICK 2 - land on 4: that is 20 minutes.",
            "CLICK 3 - count on: 21, 22, 23.",
            "CLICK 4 - the hour is 9.",
            "CLICK 5 - the digital time: 9:23.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 9:23.",
            "PIVOT if students stop at 9:20 without counting the marks.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        minute_numbers=True, hinge=True)


def s2_reteach_past_to(prs):
    sl = white_slide(prs, "Past and to")
    optional_icon(sl, 11.95, 0.18, 1.05)
    clock_face(sl, 3.45, 4.25, 1.85, hour=8, minute=50, marks="minutes",
               minute_numbers=True)
    textbox(sl, 6.85, 1.95, 5.55, 0.85, "The long hand tells you which words to use:",
            size=22, bold=True, color=CHALK)
    for i, (side, text, colour) in enumerate((
            ("RIGHT side", "count minutes PAST the hour", BLUE),
            ("LEFT side", "count minutes TO the next hour", ORANGE))):
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 6.85, 2.85 + i * 1.05,
                         5.55, 0.80)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = "%s  -  %s" % (side, text)
        run.font.size = Pt(17)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
    textbox(sl, 6.85, 5.10, 5.55, 0.90,
            "This clock is 10 to 9, which is also 8:50.", size=24, bold=True,
            color=GREEN)
    textbox(sl, 6.85, 6.10, 5.55, 0.50, "Re-check together:  25 to 6.", size=20,
            bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- The long hand also tells you which words to use.",
        "- On the right side of the clock we count minutes PAST the hour.",
        "- On the left side we count minutes TO the next hour.",
        "- This clock is 10 to 9. On a digital clock that is 8:50.",
        "",
        "DO:",
        "- Say both forms together. Re-check with 25 to 6.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
        "The digital form is the one they write. Past and to is how we speak.",
    ]))
    return sl


def s2_you_do_worked(sl, x, y):
    clock_face(sl, x + 2.45, y + 1.20, 1.05, hour=2, minute=15, marks="minutes",
               minute_numbers=True)
    textbox(sl, x + 0.25, y + 2.45, 4.45, 0.42, "Short hand just past 2  ->  hour 2",
            size=16, bold=True, color=CHALK)
    textbox(sl, x + 0.25, y + 2.85, 4.45, 0.42, "Long hand on 3  ->  15 minutes",
            size=16, bold=True, color=RED)
    digital_box(sl, x + 1.65, y + 3.30, 1.65, 0.55, "2:15", size=24)


def s2_vocab_hour_hand(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.85, 0.85, hour=3, minute=0, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.80, 5.00, 0.40, "the SHORT hand", size=16,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.85, 0.85, hour=12, minute=15, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.80, 5.00, 0.40, "that is the LONG hand", size=16,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Hour Hand",
        "The short hand. It tells you the hour.",
        ["Short and fat. It moves slowly,", "once around in 12 hours."],
        ["The long thin hand is the minute", "hand, not the hour hand."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- The hour hand is the SHORT one. It tells you the hour.",
            "- It moves slowly - once around the whole clock in 12 hours.",
            "- The long thin hand is the minute hand, not the hour hand.",
            "",
            "DO:",
            "- Say the words hour hand together. Point to it on the class clock.",
        ])


def s2_vocab_minute_hand(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.85, 0.85, hour=12, minute=25, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.80, 5.00, 0.40, "the LONG hand, on 5 = 25 minutes",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.55, 5.00, 0.60, "long hand on 5", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.25, 5.00, 0.60, "so 5 minutes", size=22,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Minute Hand",
        "The long hand. Every number it passes is 5 minutes.",
        ["On the 5 means 5 fives,", "which is 25 minutes."],
        ["Reading the number itself gives", "5 minutes, which is wrong."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- The minute hand is the LONG one. Every number it passes is 5 minutes.",
            "- On the 5 means five lots of five, which is 25 minutes.",
            "- Reading the number itself gives 5 minutes. That is the trap.",
            "",
            "DO:",
            "- Say the words minute hand together, then count around by 5s.",
            "",
            "WATCH FOR:",
            "- This is the main error in the lesson.",
        ])


# ======================================================================================
# Shared two-option hinge (A / B finger vote)
# ======================================================================================

def two_option_hinge(prs, title, option_a, option_b, verdict_a, verdict_b,
                     note_lines, draw_a=None, draw_b=None, panel_h=1.60,
                     icon_name="thumb"):
    sl = hinge_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    for x, letter, caption in ((0.90, "A", option_a), (7.00, "B", option_b)):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.12, 5.10, panel_h)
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
        textbox(sl, x + 1.28, 2.40, 3.60, 0.90, caption, size=23, bold=True,
                color=CHALK)

    if draw_a:
        draw_a(sl, 0.90, 2.12 + panel_h)
    if draw_b:
        draw_b(sl, 7.00, 2.12 + panel_h)

    verdict_y = 2.12 + panel_h + (1.65 if (draw_a or draw_b) else 0.20)
    steps = [
        capture(sl, lambda: (
            icon(sl, "tick", 1.05, verdict_y, 0.80),
            icon(sl, "cross", 7.15, verdict_y, 0.80),
        )),
        capture(sl, lambda: textbox(
            sl, 2.05, verdict_y + 0.08, 3.90, 0.90, verdict_a, size=19, bold=True,
            color=GREEN, space_after=2)),
        capture(sl, lambda: textbox(
            sl, 8.15, verdict_y + 0.08, 3.90, 0.90, verdict_b, size=19, bold=True,
            color=RED, space_after=2)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(3)]))
    return sl


# ======================================================================================
# SESSION 3 - Clocks with no marks, and estimating time
# ======================================================================================

def s3_launch(prs):
    sl = white_slide(prs, "Same clock, fewer clues", icon_name="teacher")
    textbox(sl, 1.30, 1.72, 4.20, 0.45, "WITH marks", size=22, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    clock_face(sl, 3.40, 4.05, 1.70, hour=3, minute=40, marks="minutes",
               minute_numbers=False)
    textbox(sl, 7.20, 1.72, 4.20, 0.45, "NO marks", size=22, bold=True, color=RED,
            align=PP_ALIGN.CENTER)
    clock_face(sl, 9.30, 4.05, 1.70, hour=3, minute=40, marks=None)

    steps = [
        capture(sl, lambda: textbox(
            sl, 0.95, 6.00, 11.40, 0.55,
            "Both clocks show exactly the same time.", size=26, bold=True,
            color=BLACK, align=PP_ALIGN.CENTER)),
        capture(sl, lambda: textbox(
            sl, 0.95, 6.55, 11.40, 0.55,
            "When the little marks are gone, the numbers become our scale.",
            size=24, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Here are two clocks. Look carefully at the difference.",
        "- The one on the right has no little minute marks.",
        "",
        "CLICK 1 - they show exactly the same time.",
        "CLICK 2 - when the marks are gone, the numbers become our scale.",
        "",
        "DO:",
        "- Ask which clock is easier to read, and why.",
        "",
        click_note(2),
    ]))
    return sl


def s3_i_do_1(prs):
    return clock_teach(
        prs, "Watch me: reading an unmarked clock", "teacher", 3, 40, marks=None,
        lines=[("No little marks, so I use the numbers.", CHALK),
               ("Long hand points at 8. Count by 5s: 5, 10, 15, 20, 25, 30, 35, 40.",
                RED),
               ("Short hand is past 3, so the hour is 3.", CHALK)],
        digital="3:40",
        note_lines=[
            "SAY:",
            "- Watch me read a clock with no minute marks.",
            "",
            "CLICK 1 - the marks are gone, so the numbers are my scale.",
            "CLICK 2 - the long hand points at 8. Count by 5s all the way to 40.",
            "CLICK 3 - the short hand is past 3, so the hour is 3.",
            "CLICK 4 - the time is 3:40.",
            "",
            "DO:",
            "- Count the 5s aloud together as you point.",
        ],
        prompt="No marks? Use the numbers as your scale.")


def s3_i_do_2(prs):
    return clock_teach(
        prs, "Watch me: estimating between the numbers", "teacher", 6, 13, marks=None,
        lines=[("Long hand is BETWEEN 2 and 3.", RED),
               ("2 is 10 minutes. 3 is 15 minutes.", CHALK),
               ("It is closer to the 2, so a bit past 10.", RED),
               ("A good estimate is about 13 minutes.", BLACK)],
        digital="about 6:13",
        note_lines=[
            "SAY:",
            "- This time the long hand is not on a number at all.",
            "",
            "CLICK 1 - it sits between 2 and 3.",
            "CLICK 2 - the 2 is 10 minutes and the 3 is 15 minutes.",
            "CLICK 3 - it is closer to the 2, so it is a bit past 10.",
            "CLICK 4 - a good estimate is about 13 minutes.",
            "CLICK 5 - so about 6:13.",
            "",
            "TEACHER NOTES:",
            "Estimating is the skill here. Anything from 12 to 14 is a good answer.",
            "",
            "WATCH FOR:",
            "- Students who want one exact answer. Praise a sensible close answer.",
        ],
        prompt="Between two numbers? Work out which one it is closer to.")


def s3_hinge_1(prs):
    return clock_teach(
        prs, "Read this clock (no marks)", "whiteboard", 10, 25, marks=None,
        lines=[("Long hand on 5. Count by 5s to 25.", RED),
               ("Short hand is past 10, so the hour is 10.", CHALK)],
        digital="10:25",
        note_lines=[
            "SAY:",
            "- Your turn on whiteboards. Use the numbers as your scale.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan for 10:25 before you click.",
            "",
            "CLICK 1 - the minutes: long hand on 5, so 25 minutes.",
            "CLICK 2 - the hour is 10.",
            "CLICK 3 - the time is 10:25.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 10:25.",
            "PIVOT if students cannot count on without the little marks.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        hinge=True)


def s3_reteach_imagine(prs):
    sl = white_slide(prs, "Imagine the little marks back on")
    optional_icon(sl, 11.95, 0.18, 1.05)
    clock_face(sl, 3.45, 4.25, 1.85, hour=10, minute=25, marks="minutes",
               minute_numbers=True)
    textbox(sl, 6.85, 1.95, 5.55, 0.90,
            "Picture the marks back on the face:", size=24, bold=True, color=CHALK)
    for i, text in enumerate(("Between each number there are 5 little marks.",
                              "Each little mark is 1 minute.",
                              "Land on the number first, then count on.")):
        textbox(sl, 6.85, 2.85 + i * 0.85, 5.55, 0.75, text, size=20, color=BLACK)
    textbox(sl, 6.85, 5.45, 5.55, 0.80, "The numbers never move. Trust them.",
            size=24, bold=True, color=ORANGE)
    textbox(sl, 6.85, 6.25, 5.55, 0.50, "Re-check together:  the clock above.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- If the marks are missing, picture them back on.",
        "- Between each number there are 5 little marks, and each one is 1 minute.",
        "- Land on the number first, then count on from there.",
        "- The numbers never move, so you can always trust them.",
        "",
        "DO:",
        "- Read the clock on this slide together.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s3_we_do(prs):
    return clock_teach(
        prs, "Read it together (no marks)", "whiteboard", 7, 50, marks=None,
        lines=[("Long hand on 10. Count by 5s to 50.", RED),
               ("Short hand is past 7, nearly at 8.", CHALK),
               ("Take the smaller hour: 7.", BLACK)],
        digital="7:50",
        note_lines=[
            "SAY:",
            "- Together now. Read this clock with your partner.",
            "",
            "DO:",
            "- Turn and talk for 30 seconds, then work it on whiteboards.",
            "",
            "CLICK 1 - the minutes: long hand on 10, so 50 minutes.",
            "CLICK 2 - the short hand is nearly at 8.",
            "CLICK 3 - but we take the SMALLER hour, so 7.",
            "CLICK 4 - the time is 7:50.",
            "",
            "WATCH FOR:",
            "- Partners who write 8:50. The hour has not arrived yet.",
        ],
        prompt="With your partner: watch the hour carefully on this one.")


def s3_hinge_2(prs):
    return two_option_hinge(
        prs, "How long to read ONE page of our class book?",
        "about 2 minutes", "about 2 hours",
        ["Minutes fits a page.", "You could time it in class."],
        ["2 hours is a whole morning.", "Far too long for one page."],
        [
            "SAY:",
            "- Finger vote. How long to read one page of our class book?",
            "- Hold up one finger for A or two fingers for B on three.",
            "",
            "DO:",
            "- Scan the room before you click. The answer is A.",
            "",
            "CLICK 1 - the verdict.",
            "CLICK 2 - why A works: a page takes a couple of minutes.",
            "CLICK 3 - why B does not: 2 hours is a whole morning.",
            "",
            "DO:",
            "- If there is time, actually time one page and compare.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose A.",
            "PIVOT if students have no reference times to compare against.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ])


def s3_reteach_known(prs):
    sl = white_slide(prs, "Use times you already know")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "Compare a new event with something you have already timed.", size=22,
            bold=True, color=CHALK)
    anchors = [("About 1 minute", ["brushing one side of your teeth", "reading a page"],
                BLUE),
               ("About 10 minutes", ["packing up the classroom", "walking to the oval"],
                ORANGE),
               ("About 1 hour", ["a maths lesson", "a swimming lesson"], CHALK)]
    x = 0.85
    for heading, examples, colour in anchors:
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.30, 3.75, 3.30)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.20, 2.48, 3.35, 0.62)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = heading
        run.font.size = Pt(19)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 0.30, 3.35, 3.15, 1.90, examples, size=18, color=BLACK,
                space_after=12)
        x += 3.90
    textbox(sl, 0.85, 5.90, 11.60, 0.55,
            "Ask: is the new thing longer or shorter than one of these?", size=22,
            bold=True, color=ORANGE)
    textbox(sl, 0.85, 6.45, 11.60, 0.50, "Re-check together:  eating your lunch.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- The trick with estimating is to compare with something you already know.",
        "- You know roughly how long brushing your teeth takes. Use it.",
        "- Ask yourself: is this new thing longer or shorter than that?",
        "",
        "DO:",
        "- Build the class list of anchor times and keep it on the wall.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s3_you_do_worked(sl, x, y):
    clock_face(sl, x + 2.45, y + 1.15, 1.00, hour=3, minute=40, marks=None)
    textbox(sl, x + 0.25, y + 2.35, 4.45, 0.42, "No marks - use the numbers.",
            size=16, bold=True, color=RED)
    textbox(sl, x + 0.25, y + 2.75, 4.45, 0.42, "Long hand on 8: count 5s to 40.",
            size=16, bold=True, color=CHALK)
    digital_box(sl, x + 1.65, y + 3.20, 1.65, 0.55, "3:40", size=24)


def s3_vocab_estimate(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.80, 0.80, hour=6, minute=13, marks=None)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "about 13 minutes past 6",
                size=16, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.55, 5.00, 0.60, "I do not know.", size=24,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.30, 5.00, 0.60, "There are no marks.", size=20,
                color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Estimate",
        "A smart, close answer using what you already know.",
        ["About 13 minutes past 6.", "Close is good enough here."],
        ["Giving up is not estimating.", "Use the numbers you can see."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An estimate is a smart, close answer - not a guess and not a giveaway.",
            "- About 13 minutes past 6 is a great estimate.",
            "- Saying I do not know is not estimating. Use the numbers you can see.",
            "",
            "DO:",
            "- Say the word estimate together.",
        ])


def s3_vocab_scale(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.80, 0.80, hour=12, minute=0, marks=None)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "the numbers are the scale",
                size=16, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        circle = add_shape(sl, MSO_SHAPE.OVAL, x + 1.75, y, 1.60, 1.60)
        circle.fill.solid()
        circle.fill.fore_color.rgb = WHITE
        circle.line.color.rgb = CHALK
        circle.line.width = Pt(2.5)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "no numbers, nothing to count",
                size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Scale",
        "The marks or numbers you count along to read a measurement.",
        ["The clock numbers are the scale.", "Each one is 5 minutes."],
        ["With nothing marked at all,", "there is nothing to count along."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A scale is what you count along to read a measurement.",
            "- On a clock the numbers are the scale, and each one is 5 minutes.",
            "- A face with nothing on it gives you nothing to count.",
            "",
            "DO:",
            "- Say the word scale together. Point to the scale on a ruler too.",
        ])


# ======================================================================================
# SESSION 4 - Using am and pm
# ======================================================================================

def s4_launch(prs):
    sl = white_slide(prs, "7 o'clock ... twice a day!", icon_name="teacher")
    clock_face(sl, 3.00, 3.55, 1.35, hour=7, minute=0, marks="fives")
    clock_face(sl, 6.60, 3.55, 1.35, hour=7, minute=0, marks="fives")
    textbox(sl, 1.65, 5.05, 2.70, 0.45, "breakfast", size=20, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)
    textbox(sl, 5.25, 5.05, 2.70, 0.45, "dinner", size=20, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)

    steps = [
        capture(sl, lambda: textbox(
            sl, 9.10, 2.40, 3.40, 1.20,
            "Two clocks. Exactly the same hands. Very different times of day.",
            size=21, color=BLACK)),
        capture(sl, lambda: day_bar(sl, 1.30, 6.05, 10.40)["bar"]),
        capture(sl, lambda: textbox(
            sl, 9.10, 3.85, 3.40, 1.30,
            "The clock face only goes to 12, so every hour happens twice a day.",
            size=21, color=BLACK)),
        capture(sl, lambda: textbox(
            sl, 9.10, 5.25, 3.40, 0.80, "We need am and pm.", size=26, bold=True,
            color=ORANGE)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Look at these two clocks. The hands are in exactly the same place.",
        "- One is breakfast time. One is dinner time.",
        "",
        "CLICK 1 - same hands, very different times of day.",
        "CLICK 2 - here is the whole day as a bar, midnight to midnight.",
        "CLICK 3 - the clock face only goes to 12, so every hour happens twice.",
        "CLICK 4 - that is why we need am and pm.",
        "",
        click_note(4),
    ]))
    return sl


def s4_i_do_1(prs):
    sl = white_slide(prs, "Watch me: one whole day", icon_name="teacher")
    steps = [
        capture(sl, lambda: (
            day_bar(sl, 1.20, 3.20, 10.60, h=0.80)["bar"],
            step_chip(sl, 0.95, 2.30, "Step 1"),
            textbox(sl, 2.50, 2.38, 9.60, 0.55,
                    "A day starts and ends at midnight.", size=21, color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 4.65, "Step 2"),
            textbox(sl, 2.50, 4.73, 9.60, 0.55,
                    "Midnight to midday is the morning half. We call it am.", size=21,
                    color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 5.40, "Step 3"),
            textbox(sl, 2.50, 5.48, 9.60, 0.55,
                    "Midday to midnight is the afternoon and night half. That is pm.",
                    size=21, color=BLACK),
        )),
        capture(sl, lambda: textbox(
            sl, 0.95, 6.20, 11.40, 0.60,
            "Every time in the day sits in one half or the other.", size=26,
            bold=True, color=ORANGE)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me lay out one whole day.",
        "",
        "CLICK 1 - Step 1: a day starts and ends at midnight.",
        "CLICK 2 - Step 2: midnight to midday is the morning half. That is am.",
        "CLICK 3 - Step 3: midday to midnight is the afternoon and night. That is pm.",
        "CLICK 4 - every time in the day sits in one half or the other.",
        "",
        "TEACHER NOTES:",
        "am is ante meridiem, before midday. pm is post meridiem, after midday.",
        "Students do not need the Latin, but it helps some to hear it once.",
        "",
        click_note(4),
    ]))
    return sl


def s4_i_do_2(prs):
    sl = white_slide(prs, "Watch me: adding am or pm", icon_name="teacher")
    rows = [("School starts at 9 in the MORNING.", "9 am", BLUE),
            ("Dinner is at 6 at NIGHT.", "6 pm", CHALK)]
    steps = []
    for i, (sentence, answer, colour) in enumerate(rows):
        steps.append(capture(sl, lambda i=i, sentence=sentence: (
            step_chip(sl, 0.95, 2.20 + i * 1.55, "Step %d" % (i + 1)),
            textbox(sl, 2.50, 2.28 + i * 1.55, 6.20, 0.60, sentence, size=21,
                    color=BLACK),
        )))
        steps.append(capture(sl, lambda i=i, answer=answer, colour=colour: (
            shift_arrow(sl, 4.40, 2.90 + i * 1.55, 0.34, 0.50, ""),
            textbox(sl, 5.20, 2.92 + i * 1.55, 3.40, 0.55, answer, size=30, bold=True,
                    color=GREEN),
        )))
    steps.append(capture(sl, lambda: (
        textbox(sl, 0.95, 5.45, 11.40, 0.60,
                "Ask yourself: morning, or afternoon and night?", size=26, bold=True,
                color=ORANGE),
        textbox(sl, 0.95, 6.15, 11.40, 0.55,
                "Morning is am. Everything after midday is pm.", size=21,
                color=BLACK),
    )))
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me put am or pm onto a time.",
        "",
        "CLICK 1 - school starts at 9 in the morning.",
        "CLICK 2 - morning is am, so 9 am.",
        "CLICK 3 - dinner is at 6 at night.",
        "CLICK 4 - night is after midday, so 6 pm.",
        "CLICK 5 - the question to ask every time: morning, or after midday?",
        "",
        "WATCH FOR:",
        "- Students who guess. Make them say which half of the day it is in.",
        "",
        click_note(5),
    ]))
    return sl


def s4_hinge_1(prs):
    return two_option_hinge(
        prs, "Breakfast at 7 o'clock - am or pm?", "7 am", "7 pm",
        ["Breakfast is in the morning.", "Morning is am."],
        ["7 pm is dinner time,", "not breakfast."],
        [
            "SAY:",
            "- Finger vote. Breakfast at 7 o'clock - is that am or pm?",
            "- Hold up one finger for A or two fingers for B on three.",
            "",
            "DO:",
            "- Scan the room before you click. The answer is A.",
            "",
            "CLICK 1 - the verdict.",
            "CLICK 2 - why A works: breakfast is in the morning, and morning is am.",
            "CLICK 3 - why B does not: 7 pm is dinner time.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose A.",
            "PIVOT if students cannot say which half of the day an event sits in.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ])


def s4_reteach_halves(prs):
    sl = white_slide(prs, "am = morning,  pm = afternoon and night")
    optional_icon(sl, 11.95, 0.18, 1.05)
    day_bar(sl, 1.20, 2.60, 10.60, h=0.90,
            events=[(0.29, "7 am  breakfast", BLUE), (0.79, "7 pm  dinner", ORANGE)])
    for i, (heading, examples, colour) in enumerate((
            ("am - the sun comes up, the day begins",
             "waking up, breakfast, school starts, play lunch", BLUE),
            ("pm - afternoon, evening and night",
             "lunch, home time, dinner, bedtime", ORANGE))):
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 1.20, 4.55 + i * 1.05,
                         10.60, 0.72)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = heading
        run.font.size = Pt(20)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, 1.20, 5.32 + i * 1.05, 10.60, 0.42, examples, size=18,
                color=BLACK, align=PP_ALIGN.CENTER)
    textbox(sl, 1.20, 6.55, 10.60, 0.45, "Re-check together:  bedtime at 8 o'clock.",
            size=20, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- Put every event on the day bar before you choose am or pm.",
        "- am is the morning: waking up, breakfast, school starting, play lunch.",
        "- pm is afternoon, evening and night: lunch, home time, dinner, bedtime.",
        "",
        "DO:",
        "- Point to where each class event sits on the bar. Re-check with bedtime.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s4_we_do(prs):
    sl = white_slide(prs, "Label these with am or pm", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)
    textbox(sl, 0.95, 1.60, 9.40, 0.48,
            "With your partner: which half of the day is each one in?", size=21,
            color=BLACK)

    items = [("Waking up, 7 o'clock", "7 am"),
             ("Soccer training, 5 o'clock, after school", "5 pm"),
             ("Play lunch, 11 o'clock", "11 am"),
             ("Watching a movie, 8 o'clock at night", "8 pm")]
    steps = []
    for i, (event, answer) in enumerate(items):
        y = 2.30 + i * 1.00
        chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, y, 7.20, 0.78)
        chip.fill.solid()
        chip.fill.fore_color.rgb = LIGHTBLUE
        chip.line.fill.background()
        tf = chip.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = event
        run.font.size = Pt(19)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK
        steps.append(capture(sl, lambda y=y, answer=answer: textbox(
            sl, 8.55, y + 0.10, 3.60, 0.58, answer, size=28, bold=True, color=GREEN)))

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Together now. Label each one with am or pm.",
        "- Say which half of the day it is in before you answer.",
        "",
        "DO:",
        "- Turn and talk, then take each answer from the class before you click.",
        "",
        "CLICK 1 - waking up is morning, so 7 am.",
        "CLICK 2 - after school is afternoon, so 5 pm.",
        "CLICK 3 - play lunch is morning, so 11 am.",
        "CLICK 4 - at night, so 8 pm.",
        "",
        click_note(4),
    ]))
    return sl


def s4_hinge_2(prs):
    return two_option_hinge(
        prs, "Which is earlier in the day?", "10 am", "10 pm",
        ["am is the morning half,", "so 10 am comes first."],
        ["10 pm is at night,", "near the end of the day."],
        [
            "SAY:",
            "- Finger vote. Which is earlier in the day, 10 am or 10 pm?",
            "- Hold up one finger for A or two fingers for B on three.",
            "",
            "DO:",
            "- Scan the room before you click. The answer is A.",
            "",
            "CLICK 1 - the verdict.",
            "CLICK 2 - why A works: am is the morning half, so it comes first.",
            "CLICK 3 - why B does not: 10 pm is at night, near the end of the day.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose A.",
            "PIVOT if students order by the number and ignore am and pm.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ])


def s4_reteach_twelves(prs):
    sl = white_slide(prs, "The tricky 12s")
    optional_icon(sl, 11.95, 0.18, 1.05)
    day_bar(sl, 1.20, 2.55, 10.60, h=0.90)
    for i, (heading, text, colour) in enumerate((
            ("12 in the middle of the DAY", "midday  =  12 pm", ORANGE),
            ("12 in the middle of the NIGHT", "midnight  =  12 am", BLUE))):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, 0.95 + i * 6.05, 4.55, 5.45, 1.65)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        textbox(sl, 1.15 + i * 6.05, 4.72, 5.05, 0.50, heading, size=18, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 1.15 + i * 6.05, 5.35, 5.05, 0.65, text, size=28, bold=True,
                color=colour, align=PP_ALIGN.CENTER)
    textbox(sl, 0.95, 6.40, 11.60, 0.50,
            "Re-check together:  is lunchtime 12 am or 12 pm?", size=20, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- The two 12s are the tricky ones, so learn them as a pair.",
        "- 12 in the middle of the day is midday, and we write 12 pm.",
        "- 12 in the middle of the night is midnight, and we write 12 am.",
        "",
        "DO:",
        "- Point to both 12s on the day bar. Re-check with lunchtime.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
        "Many adults get these two wrong, so it is worth naming that.",
    ]))
    return sl


def s4_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "Soccer at 5 o'clock, after school", size=19,
            bold=True, color=BLACK)
    textbox(sl, x + 0.25, y + 0.62, 4.45, 0.42, "After school is the afternoon.",
            size=17, color=RED)
    day_bar(sl, x + 0.35, y + 1.20, 4.25, h=0.55)
    textbox(sl, x + 0.25, y + 2.35, 4.45, 0.42, "Afternoon sits in the pm half.",
            size=17, color=CHALK)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "5 pm", size=28, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def s4_vocab_am(prs):
    def example(sl, x, y):
        day_bar(sl, x + 0.25, y + 0.30, 4.90, h=0.55,
                events=[(0.29, "7 am", BLUE)])

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.50, 5.00, 0.60, "dinner at 6 am", size=24,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.25, 5.00, 0.60, "6 am is before school", size=20,
                color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "am",
        "From midnight to midday - the morning half of the day.",
        ["Breakfast at 7 am sits in", "the first half of the day."],
        ["Dinner is not in the morning,", "so 6 am is wrong."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- am means from midnight to midday. That is the morning half.",
            "- Breakfast at 7 am sits in the first half of the day.",
            "- Dinner at 6 am would be before school. That cannot be right.",
            "",
            "DO:",
            "- Say am together. Ask for one am event from their own morning.",
        ])


def s4_vocab_pm(prs):
    def example(sl, x, y):
        day_bar(sl, x + 0.25, y + 0.30, 4.90, h=0.55,
                events=[(0.79, "7 pm", ORANGE)])

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.50, 5.00, 0.60, "waking up at 7 pm", size=24,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.25, 5.00, 0.60, "7 pm is after dinner", size=20,
                color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "pm",
        "From midday to midnight - the afternoon and night half of the day.",
        ["Dinner at 7 pm sits in", "the second half of the day."],
        ["Waking up at 7 pm would be", "the wrong half of the day."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- pm means from midday to midnight. Afternoon, evening and night.",
            "- Dinner at 7 pm sits in the second half of the day.",
            "- Waking up at 7 pm would be the wrong half.",
            "",
            "DO:",
            "- Say pm together. Ask for one pm event from their own evening.",
        ])


# ======================================================================================
# SESSION 5 - How long between two times (elapsed time)
# ======================================================================================

def _elapsed(prs, title, icon_name, labels, jumps, answer, lines, note_lines,
             prompt=None, hinge=False, extra=None):
    if hinge:
        sl = hinge_slide(prs, title, icon_name=icon_name)
        top = 1.80
    else:
        sl = white_slide(prs, title, icon_name=icon_name)
        top = 1.60
    if prompt:
        textbox(sl, 0.95, top, 11.20, 0.48, prompt, size=21, bold=True, color=CHALK)

    parts = number_line(sl, 1.40, 4.20, 10.00, labels, jumps)
    steps = [parts["line"]] + parts["jumps"]
    for i, text in enumerate(lines):
        steps.append(capture(sl, lambda i=i, text=text: textbox(
            sl, 0.95, 4.90 + i * 0.62, 11.40, 0.58, text, size=21, color=BLACK)))
    steps.append(capture(sl, lambda: (
        textbox(sl, 0.95, 4.90 + len(lines) * 0.62, 11.40, 0.75, answer, size=32,
                bold=True, color=GREEN),
    ) + ((icon(sl, "tick", 11.30, 2.35, 0.85),) if hinge else ())))

    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(len(steps))]))
    return sl


def s5_launch(prs):
    return _elapsed(
        prs, "How long was the movie?", "teacher",
        ["2:00", "3:00", "3:30"], [(0, 1, "1 hour"), (1, 2, "30 min")],
        "The movie went for 1 hour and 30 minutes.",
        ["The movie starts at 2:00 and ends at 3:30.",
         "We COUNT ON from the start time to the finish time."],
        [
            "SAY:",
            "- A movie starts at 2 o'clock and finishes at half past 3.",
            "- How long did it go for? We do not take away - we count on.",
            "",
            "CLICK 1 - the line, from the start time to the finish time.",
            "CLICK 2 - jump one whole hour to 3:00.",
            "CLICK 3 - jump 30 minutes to 3:30.",
            "CLICK 4, 5 - read the two sentences with the class.",
            "CLICK 6 - add the jumps: 1 hour and 30 minutes.",
            "",
            "TEACHER NOTES:",
            "Counting on is the strategy for the whole session.",
        ],
        prompt="Count ON from the start time to the finish time.")


def s5_i_do_1(prs):
    return _elapsed(
        prs, "Watch me: counting on in whole hours", "teacher",
        ["9:00", "10:00", "11:00", "12:00"],
        [(0, 1, "1 hour"), (1, 2, "1 hour"), (2, 3, "1 hour")],
        "9:00 to 12:00 is 3 hours.",
        ["Start at 9:00. Finish at 12:00.",
         "Count the hour jumps: 1, 2, 3."],
        [
            "SAY:",
            "- Watch me. Start at 9 o'clock, finish at 12 o'clock.",
            "",
            "CLICK 1 - the line with the o'clock times marked.",
            "CLICK 2, 3, 4 - jump one whole hour at a time.",
            "CLICK 5, 6 - read the steps.",
            "CLICK 7 - count the jumps: 3 hours.",
            "",
            "DO:",
            "- Count the jumps aloud with the class as you point.",
            "",
            "WATCH FOR:",
            "- Students who subtract 9 from 12 without thinking. Here it works, but",
            "  it will not when the minutes are uneven.",
        ],
        prompt="Whole hours first. Count the jumps.")


def s5_i_do_2(prs):
    return _elapsed(
        prs, "Watch me: hours, then minutes", "teacher",
        ["9:15", "10:15", "10:45"], [(0, 1, "1 hour"), (1, 2, "30 min")],
        "9:15 to 10:45 is 1 hour and 30 minutes.",
        ["Jump the whole hour first: 9:15 to 10:15.",
         "Then jump the minutes: 10:15 to 10:45 is 30 minutes."],
        [
            "SAY:",
            "- This one does not start on an o'clock. Watch the order I use.",
            "",
            "CLICK 1 - the line.",
            "CLICK 2 - jump the whole hour first: 9:15 to 10:15.",
            "CLICK 3 - then jump the minutes: 10:15 to 10:45 is 30 minutes.",
            "CLICK 4, 5 - read the steps.",
            "CLICK 6 - add the jumps: 1 hour and 30 minutes.",
            "",
            "TEACHER NOTES:",
            "Hours first, then minutes. Keeps the numbers small and tidy.",
        ],
        prompt="Big jumps first: whole hours, then the minutes.")


def s5_hinge_1(prs):
    return _elapsed(
        prs, "How long is the bus trip?", "whiteboard",
        ["8:00", "9:00", "9:30"], [(0, 1, "1 hour"), (1, 2, "30 min")],
        "The bus trip is 1 hour and 30 minutes.",
        ["The bus leaves at 8:00 am and arrives at 9:30 am."],
        [
            "SAY:",
            "- Your turn on whiteboards. The bus leaves at 8:00 am, arrives 9:30 am.",
            "- Draw the line and count on.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan before you click.",
            "",
            "CLICK 1 - the line.  CLICK 2 - one whole hour to 9:00.",
            "CLICK 3 - 30 minutes to 9:30.  CLICK 4 - the sentence.",
            "CLICK 5 - the answer: 1 hour and 30 minutes.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more have 1 hour 30 minutes.",
            "PIVOT if students take 8 from 9:30 and answer 1:30 as a time.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        hinge=True)


def s5_reteach_next_oclock(prs):
    sl = white_slide(prs, "Jump to the next o'clock first")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "Small tidy jumps are easier to add up. Try 8:40 to 11:10.", size=22,
            bold=True, color=CHALK)
    number_line(sl, 1.40, 4.15, 10.00, ["8:40", "9:00", "11:00", "11:10"],
                [(0, 1, "20 min"), (1, 2, "2 hours"), (2, 3, "10 min")])
    textbox(sl, 0.95, 4.95, 11.40, 0.55,
            "Get to the next o'clock, then jump the whole hours, then finish the minutes.",
            size=21, color=BLACK)
    textbox(sl, 0.95, 5.60, 11.40, 0.70,
            "20 min + 2 hours + 10 min = 2 hours 30 minutes", size=30, bold=True,
            color=GREEN)
    textbox(sl, 0.95, 6.40, 11.40, 0.50, "Re-check together:  9:50 to 11:20.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- When the start time is awkward, get to the next o'clock first.",
        "- 8:40 to 9:00 is 20 minutes. Now the numbers are tidy.",
        "- Then jump the whole hours: 9:00 to 11:00 is 2 hours.",
        "- Then finish the minutes: 11:00 to 11:10 is 10 minutes.",
        "- Add them up: 2 hours and 30 minutes.",
        "",
        "DO:",
        "- Re-check together with 9:50 to 11:20.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s5_we_do(prs):
    return _elapsed(
        prs, "Swimming: 3:00 to 5:15", "whiteboard",
        ["3:00", "4:00", "5:00", "5:15"],
        [(0, 1, "1 hour"), (1, 2, "1 hour"), (2, 3, "15 min")],
        "The swimming lesson is 2 hours and 15 minutes.",
        ["Whole hours first: 3:00 to 5:00 is 2 hours.",
         "Then the minutes: 5:00 to 5:15 is 15 minutes."],
        [
            "SAY:",
            "- Together now. Swimming starts at 3:00 and finishes at 5:15.",
            "",
            "DO:",
            "- Turn and talk for 30 seconds, then work it on whiteboards.",
            "",
            "CLICK 1 - the line.  CLICK 2, 3 - the two whole hours.",
            "CLICK 4 - the 15 minutes.  CLICK 5, 6 - the steps.",
            "CLICK 7 - the answer: 2 hours and 15 minutes.",
            "",
            "WATCH FOR:",
            "- Partners who write 2:15. That looks like a time, not a duration.",
        ],
        prompt="With your partner: whole hours first, then the minutes.")


def s5_hinge_2(prs):
    return _elapsed(
        prs, "School start to lunch", "whiteboard",
        ["9:00 am", "12:00 pm", "12:30 pm"],
        [(0, 1, "3 hours"), (1, 2, "30 min")],
        "School start to lunch is 3 hours and 30 minutes.",
        ["School starts at 9:00 am. Lunch is at 12:30 pm.",
         "This one crosses midday, so keep counting straight through 12."],
        [
            "SAY:",
            "- Your turn on whiteboards. School starts 9:00 am, lunch is 12:30 pm.",
            "- Careful - this one crosses midday.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan before you click.",
            "",
            "CLICK 1 - the line.  CLICK 2 - 3 whole hours to midday.",
            "CLICK 3 - 30 minutes past midday.  CLICK 4, 5 - the steps.",
            "CLICK 6 - the answer: 3 hours and 30 minutes.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more have 3 hours 30 minutes.",
            "PIVOT if students stop counting at 12 or restart from 1.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        hinge=True)


def s5_reteach_two_ways(prs):
    sl = white_slide(prs, "Two ways to write the answer")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "60 minutes = 1 hour. Use it to swap between the two forms.", size=22,
            bold=True, color=CHALK)
    pairs = [("90 minutes", "1 hour 30 minutes"), ("135 minutes", "2 hours 15 minutes"),
             ("180 minutes", "3 hours")]
    for i, (left, right) in enumerate(pairs):
        y = 2.45 + i * 1.05
        numbox(sl, 1.40, y, left, w=3.60, h=0.78, size=22, color=BLUE)
        shift_arrow(sl, 5.35, y + 0.10, 0.34, 0.55, "")
        numbox(sl, 6.35, y, right, w=4.90, h=0.78, size=22, color=GREEN)
    textbox(sl, 0.95, 5.80, 11.40, 0.60,
            "Both are correct. Hours and minutes is usually easier to picture.",
            size=22, bold=True, color=ORANGE)
    textbox(sl, 0.95, 6.45, 11.40, 0.50, "Re-check together:  105 minutes.", size=20,
            bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- An elapsed time can be written two ways, and both are correct.",
        "- 90 minutes is the same as 1 hour and 30 minutes.",
        "- Use 60 minutes = 1 hour to swap between them.",
        "- Hours and minutes is usually easier to picture.",
        "",
        "DO:",
        "- Re-check together with 105 minutes.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s5_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "2:00 to 3:30", size=22, bold=True,
            color=BLACK)
    textbox(sl, x + 0.25, y + 0.55, 4.45, 0.42, "Count ON from the start.", size=17,
            color=RED)
    number_line(sl, x + 0.40, y + 1.85, 4.10, ["2:00", "3:00", "3:30"],
                [(0, 1, "1 hr"), (1, 2, "30 min")], label_size=13)
    textbox(sl, x + 0.25, y + 2.35, 4.45, 0.42, "Add the jumps.", size=17,
            color=CHALK)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "1 hour 30 minutes", size=22,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def s5_vocab_elapsed(prs):
    def example(sl, x, y):
        number_line(sl, x + 0.35, y + 1.15, 4.60, ["2:00", "3:30"],
                    [(0, 1, "1 hr 30 min")], label_size=15)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "the time in between", size=16,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.78, 0.78, hour=3, minute=30, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.68, 5.00, 0.40, "3:30 is when, not how long",
                size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Elapsed Time",
        "How much time has passed between a start time and a finish time.",
        ["From 2:00 to 3:30 is", "1 hour and 30 minutes."],
        ["3:30 tells you WHEN,", "not how long it took."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Elapsed time is how much time has passed between two times.",
            "- From 2 o'clock to half past 3 is 1 hour and 30 minutes. That is elapsed.",
            "- 3:30 on its own tells you when, not how long.",
            "",
            "DO:",
            "- Say elapsed time together.",
            "",
            "WATCH FOR:",
            "- Answers written as 1:30, which looks like a time on a clock.",
        ])


def s5_vocab_count_on(prs):
    def example(sl, x, y):
        number_line(sl, x + 0.35, y + 1.20, 4.60, ["9:00", "10:00", "10:45"],
                    [(0, 1, "1 hr"), (1, 2, "45 min")], label_size=14)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.55, 5.00, 0.60, "10:45 - 9:00", size=26,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.30, 5.00, 0.60, "written like column subtraction",
                size=18, color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Count On",
        "Jump forward from the start time until you reach the finish time.",
        ["Hours first, then minutes.", "Add the jumps to get the answer."],
        ["Time does not subtract in columns.", "60 minutes make an hour, not 100."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Count on means jump forward from the start until you reach the finish.",
            "- Whole hours first, then the minutes. Then add your jumps.",
            "- Setting it out like column subtraction does not work, because 60",
            "  minutes make an hour, not 100.",
            "",
            "DO:",
            "- Say count on together.",
        ])


# ======================================================================================
# Vocabulary title diagrams
# ======================================================================================

def mini_duration(sl, cx, row_top):
    gap_bar(sl, cx - 1.15, row_top + 0.22, 1.10, "start", "end", box_w=0.60,
            box_h=0.44, size=11, label="how long")


def mini_convert(sl, cx, row_top):
    textbox(sl, cx - 1.30, row_top + 0.16, 2.60, 0.34, "2 min", size=15, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 1.30, row_top + 0.48, 2.60, 0.30, "x 60", size=12, bold=True,
            color=RED, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 1.30, row_top + 0.74, 2.60, 0.34, "120 s", size=15, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)



def mini_hour_hand(sl, cx, row_top):
    clock_face(sl, cx, row_top + 0.50, 0.42, hour=3, minute=0, marks=None,
               numbers=False)


def mini_minute_hand(sl, cx, row_top):
    clock_face(sl, cx, row_top + 0.50, 0.42, hour=12, minute=25, marks=None,
               numbers=False)


def mini_estimate(sl, cx, row_top):
    clock_face(sl, cx, row_top + 0.46, 0.38, hour=6, minute=13, marks=None,
               numbers=False)
    textbox(sl, cx - 1.20, row_top + 0.86, 2.40, 0.30, "about 13 past", size=12,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def mini_scale(sl, cx, row_top):
    number_line(sl, cx - 1.05, row_top + 0.52, 2.10, ["0", "5", "10"], None,
                tick_h=0.12, label_size=11)


def mini_am(sl, cx, row_top):
    day_bar(sl, cx - 1.25, row_top + 0.16, 2.50, h=0.34)


def mini_pm(sl, cx, row_top):
    day_bar(sl, cx - 1.25, row_top + 0.16, 2.50, h=0.34)


def mini_elapsed(sl, cx, row_top):
    number_line(sl, cx - 1.10, row_top + 0.56, 2.20, ["2:00", "3:30"], None,
                tick_h=0.12, label_size=11)
    textbox(sl, cx - 1.20, row_top + 0.12, 2.40, 0.30, "1 hr 30 min", size=12,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_count_on(sl, cx, row_top):
    number_line(sl, cx - 1.10, row_top + 0.56, 2.20, ["9:00", "10:00", "10:45"],
                [(0, 1, "")], tick_h=0.12, label_size=10)

FLUENCY_NOTE_TIME = [
    "SAY:",
    "- Number fluency next. Short division, three digits shared by one digit.",
    "- When a column has something left over we RENAME it into the next column.",
    "- 1 hundred becomes 10 tens. 1 ten becomes 10 ones.",
    "",
    "DO:",
    "- Fluency books open and ruled up.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry, all week. The digit does not move - it changes unit.",
]


def _turn_notes(question, steps):
    return [
        "SAY:",
        "- Your turn. %s. Name the columns first: hundreds, tens, ones." % question,
        "- Rename any leftover into the next column.",
        "",
        "DO:",
        "- 90 seconds on whiteboards, then chin it. Scan before you click.",
    ] + steps + [
        "",
        "WATCH FOR:",
        "- Anyone saying carry. Recast it as renaming.",
    ]


FLUENCY_PRACTICE_TAIL = [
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

SESSION_1 = dict(
    session=1,
    review_focus="Jump Strategy",
    review_divider_notes=[
        "SAY:",
        "- Quick mental maths warm up. Today we are reviewing the jump strategy.",
        "- Keep one number whole, break the other, then jump.",
        "",
        "DO:",
        "- Whiteboards and pens out. Keep this to about 5 minutes.",
    ],
    reviews=[s1_dr_model, s1_dr_turn_a, s1_dr_turn_b],

    fluency_model=dict(
        title=u"Division with renaming: 372 ÷ 3", icon_name="teacher", divisor="3",
        digits=["3", "7", "2"], quotient=["1", "2", "4"],
        steps=[
            dict(q=(0, "1"), text=u"3 hundreds ÷ 3 = 1 hundred. Nothing left over."),
            dict(q=(1, "2"), rn=(2, "1"), flag="1 ten becomes 10 ones",
                 text=u"7 tens ÷ 3 = 2 tens, with 1 ten left over."),
            dict(text=u"Rename the 1 ten as 10 ones.  10 ones + 2 ones = 12 ones."),
            dict(q=(2, "4"), text=u"12 ones ÷ 3 = 4 ones."),
        ],
        answer=u"372 ÷ 3 = 124", check="Check:  3 x 124 = 372",
        note_lines=[
            "SAY:",
            "- Watch me share 372 into 3 groups. Read the columns with me.",
            "",
            "CLICK 1 - hundreds: 3 hundreds shared into 3 is 1 hundred each.",
            "",
            "CLICK 2 - tens: 7 tens shared into 3 is 2 tens, with 1 ten left over.",
            "",
            "CLICK 3 - rename: 1 ten becomes 10 ones. Say it with me.",
            "- 10 ones and the 2 ones already there makes 12 ones.",
            "",
            "CLICK 4 - ones: 12 ones shared into 3 is 4 ones each.",
            "",
            "CLICK 5 - answer and check: 372 divided by 3 is 124.",
            "",
            "WATCH FOR:",
            "- Anyone saying carry. Recast it as renaming.",
        ]),
    fluency_turn=dict(
        title=u"Your turn: 456 ÷ 3", icon_name="whiteboard", divisor="3",
        digits=["4", "5", "6"], quotient=["1", "5", "2"],
        steps=[
            dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
                 text=u"4 hundreds ÷ 3 = 1 hundred, with 1 hundred left over."),
            dict(text=u"Rename 1 hundred as 10 tens.  10 tens + 5 tens = 15 tens."),
            dict(q=(1, "5"), text=u"15 tens ÷ 3 = 5 tens."),
            dict(q=(2, "2"), text=u"6 ones ÷ 3 = 2 ones."),
        ],
        answer=u"456 ÷ 3 = 152", check="Check:  3 x 152 = 456",
        note_lines=_turn_notes("456 divided by 3", [
            "",
            "CLICK 1 - hundreds: 1 hundred each, with 1 hundred left over.",
            "CLICK 2 - rename: 1 hundred becomes 10 tens. 10 and 5 makes 15 tens.",
            "CLICK 3 - tens: 15 tens shared into 3 is 5 tens each.",
            "CLICK 4 - ones: 6 ones shared into 3 is 2 ones each.",
            "CLICK 5 - the answer: 152.",
        ])),
    fluency_practice=dict(
        title="Fluency practice: your turn in your book",
        worked=dict(divisor="3", digits=["3", "7", "2"], quotient=["1", "2", "4"],
                    renames={2: "1"}, answer="372 divided by 3 = 124",
                    hints=["3 hundreds share into 3: 1 hundred.",
                           "7 tens share into 3: 2 tens, 1 ten over.",
                           "Rename 1 ten as 10 ones. 12 ones share into 3: 4."]),
        questions=[("486 / 2 =", "243"), ("693 / 3 =", "231"),
                   ("852 / 4 =", "213"), ("918 / 9 =", "102")],
        note_lines=[
            "SAY:",
            "- Rule up in your fluency book and copy the worked example on the left.",
            "- Then work down the four questions. They get harder as you go.",
            "- Question 1 has nothing left over. Question 2 is the same.",
            "- Question 3 renames once. Question 4 has a zero in the answer.",
        ] + FLUENCY_PRACTICE_TAIL),

    launch_title="Prior Knowledge: How Long Does It Take?",
    launch_notes=[
        "SAY:",
        "- In this Launch we think about which unit of time fits an event.",
        "- Whiteboards ready. Grid books stay closed for now.",
        "",
        "DO:",
        "- Hand out whiteboards before you click on.",
        "",
        "TEACHER NOTES:",
        "Launch runs about 5 to 10 minutes.",
    ],
    launch=s1_launch,

    lesson_label="Lesson 1",
    topic="Time & Duration: Units of Time and How They Fit Together",
    topic_short="Units of Time",
    header_notes=[
        "SAY:",
        "- This is our explicit teaching for today.",
        "- We are learning how the units of time fit together, and how to compare them.",
        "",
        "TEACHER NOTES:",
        "Session 1 of the week. Everything later this week rests on 60 and 24.",
    ],
    intention="We are learning how units of time fit together and how to compare "
              "them.",
    criteria=[
        "Name the units of time in order: seconds, minutes, hours, days",
        "Use 60 seconds = 1 minute and 60 minutes = 1 hour to convert",
        "Compare two times by changing them to the same unit first",
    ],
    li_notes=[
        "SAY:",
        "- Read the learning objective with me.",
        "- Three things to be able to do by the end of the lesson.",
        "- The first one is naming the units in order. Everyone can do that today.",
        "",
        "DO:",
        "- Read the success criteria together, then leave them up while you model.",
    ],
    word_a="Duration", word_b="Convert",
    mini_a=mini_duration, mini_b=mini_convert,
    vocab_title_notes=[
        "SAY:",
        "- Two words for today: duration, and convert.",
        "- Duration is how long something lasts. Point to the bar.",
        "- Convert means change into a different unit without changing the length.",
        "- Say them with me: duration. Convert.",
        "",
        "DO:",
        "- Choral response on each word, then move on. Keep this short.",
    ],
    vocab_a=s1_vocab_duration, vocab_b=s1_vocab_convert,

    explore_title="Comparing Units of Time",
    explore_notes=[
        "SAY:",
        "- In the Explore you will need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson.",
        "- Enabling scaffold and extension are in the same Resources folder.",
    ],
    i_do=[s1_i_do_1, s1_i_do_2],
    hinge_1=s1_hinge_1, reteach_1=s1_reteach_line_up,
    we_do=[s1_we_do],
    hinge_2=s1_hinge_2, reteach_2=s1_reteach_picture,

    you_do_title="Your turn: units of time",
    you_do_steps=["First: picture the event.", "Next: choose the best unit.",
                  "Then: convert using 60 or 24."],
    you_do_columns=[
        ("mild", "Mild", ["2 min = ? s", "3 min = ? s", "2 h = ? min"],
         "Enabling Scaffold - the conversion ladder is drawn for you."),
        ("warm", "Warm", ["5 min = ? s", "4 h = ? min", "120 s = ? min"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["1 day = ? min", "150 s vs 3 min", "Explain your unit"],
         "Extension - compare and justify."),
    ],
    you_do_callout="Same unit first, then compare!",
    you_do_notes=[
        "SAY:",
        "- Your turn. Picture the event, choose the unit, then convert.",
        "- Start where you are ready. Mild, warm or spicy.",
        "",
        "DO:",
        "- Circulate. Ask: are both times in the same unit yet?",
        "- Mild students get the Enabling Scaffold. Spicy students get the Extension.",
        "",
        "WATCH FOR:",
        "- Students who divide when they should multiply. Going down a unit makes the",
        "  number bigger.",
    ],
    you_do_worked=s1_you_do_worked,
    exit_prompt="Show how you changed the units before you compared.",
    exit_questions=("Longer: 1 hour or 75 minutes?", "Best unit to measure a night of sleep?"),
    exit_blanks=["Both in the same unit: ____", "My answer: ____", "How I know: ____"],
    exit_notes=[
        "SAY:",
        "- Exit ticket. Two questions. Show the converting, not just the answer.",
        "",
        "DO:",
        "- Independent and silent. Collect grid books or exit slips.",
        "",
        "TEACHER NOTES:",
        "Assesses all three success criteria. Answers: 75 minutes; hours.",
    ],
    materials="Materials: Whiteboards, Grid Books, Practice Sheet",
    instructions=["First: share how you converted between the units.",
                  "Next: show the strategy 'Same unit first' in your grid book."],
    summarise_notes=[
        "SAY:",
        "- Let us pull the lesson together.",
        "- Who can tell me how they changed minutes into seconds?",
        "- Why do both times have to be in the same unit before we compare?",
        "",
        "DO:",
        "- Take two or three student explanations. Record one on the board.",
    ],
    reflect_criteria=[
        "I can name the units of time in order: seconds, minutes, hours, days.",
        "I can use 60 seconds = 1 minute and 60 minutes = 1 hour to convert.",
        "I can compare two times by changing them to the same unit first.",
    ],
    reflect_question="Turn and talk: why can you not compare 2 minutes with 100 "
                     "seconds straight away?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner why you cannot compare different units.",
        "",
        "DO:",
        "- Read each goal, pause, and scan the thumbs before moving on.",
    ],
)


def _div(title, icon_name, divisor, digits, quotient, steps, answer, check, notes_):
    return dict(title=title, icon_name=icon_name, divisor=divisor, digits=digits,
                quotient=quotient, steps=steps, answer=answer, check=check,
                note_lines=notes_)


def _practice(worked, questions, ramp):
    return dict(
        title="Fluency practice: your turn in your book",
        worked=worked, questions=questions,
        note_lines=[
            "SAY:",
            "- Rule up in your fluency book and copy the worked example on the left.",
            "- Then work down the four questions. They get harder as you go.",
        ] + ramp + FLUENCY_PRACTICE_TAIL)


SESSION_2 = dict(
    session=2,
    review_focus="Partition to Add and Subtract",
    review_divider_notes=[
        "SAY:",
        "- Quick warm up. Split each number into hundreds, tens and ones.",
        "",
        "DO:",
        "- Whiteboards and pens out. Keep this to about 5 minutes.",
    ],
    reviews=[s2_dr_model, s2_dr_turn_a, s2_dr_turn_b],
    fluency_model=_div(
        u"Division with renaming: 624 ÷ 4", "teacher", "4", ["6", "2", "4"],
        ["1", "5", "6"],
        [dict(q=(0, "1"), rn=(1, "2"), flag="2 hundreds become 20 tens",
              text=u"6 hundreds ÷ 4 = 1 hundred, with 2 hundreds left over."),
         dict(text=u"Rename 2 hundreds as 20 tens.  20 tens + 2 tens = 22 tens."),
         dict(q=(1, "5"), rn=(2, "2"), flag="2 tens become 20 ones",
              text=u"22 tens ÷ 4 = 5 tens, with 2 tens left over."),
         dict(text=u"Rename 2 tens as 20 ones.  20 ones + 4 ones = 24 ones."),
         dict(q=(2, "6"), text=u"24 ones ÷ 4 = 6 ones.")],
        u"624 ÷ 4 = 156", "Check:  4 x 156 = 624",
        ["SAY:",
         "- Watch me share 624 into 4 groups. This one renames twice.",
         "",
         "CLICK 1 - hundreds: 1 hundred each, 2 hundreds left over.",
         "CLICK 2 - rename: 2 hundreds become 20 tens. 20 and 2 makes 22 tens.",
         "CLICK 3 - tens: 5 tens each, 2 tens left over.",
         "CLICK 4 - rename again: 2 tens become 20 ones. 20 and 4 makes 24 ones.",
         "CLICK 5 - ones: 6 ones each.",
         "CLICK 6 - answer and check.",
         "",
         "WATCH FOR:",
         "- Anyone saying carry. Recast it as renaming."]),
    fluency_turn=_div(
        u"Your turn: 738 ÷ 6", "whiteboard", "6", ["7", "3", "8"], ["1", "2", "3"],
        [dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
              text=u"7 hundreds ÷ 6 = 1 hundred, with 1 hundred left over."),
         dict(text=u"Rename 1 hundred as 10 tens.  10 tens + 3 tens = 13 tens."),
         dict(q=(1, "2"), rn=(2, "1"), flag="1 ten becomes 10 ones",
              text=u"13 tens ÷ 6 = 2 tens, with 1 ten left over."),
         dict(text=u"Rename 1 ten as 10 ones.  10 ones + 8 ones = 18 ones."),
         dict(q=(2, "3"), text=u"18 ones ÷ 6 = 3 ones.")],
        u"738 ÷ 6 = 123", "Check:  6 x 123 = 738",
        _turn_notes("738 divided by 6", [
            "", "CLICK 1 - hundreds.  CLICK 2 - rename to 13 tens.",
            "CLICK 3 - tens.  CLICK 4 - rename to 18 ones.",
            "CLICK 5 - ones.  CLICK 6 - the answer: 123."])),
    fluency_practice=_practice(
        dict(divisor="4", digits=["6", "2", "4"], quotient=["1", "5", "6"],
             renames={1: "2", 2: "2"}, answer="624 divided by 4 = 156",
             hints=["6 hundreds share into 4: 1 hundred, 2 over.",
                    "Rename 2 hundreds as 20 tens. 22 tens share into 4: 5, 2 over.",
                    "Rename 2 tens as 20 ones. 24 ones share into 4: 6."]),
        [("848 / 4 =", "212"), ("756 / 6 =", "126"), ("927 / 9 =", "103"),
         ("675 / 5 =", "135")],
        ["- Question 1 has nothing left over. Question 2 renames once.",
         "- Question 3 has a zero in the answer. Question 4 renames twice."]),
    launch_title="Prior Knowledge: The Two Hands",
    launch_notes=["SAY:",
                  "- In this Launch we look at what each hand on the clock does.",
                  "- Whiteboards ready. Grid books stay closed for now.",
                  "",
                  "DO:",
                  "- A geared demonstration clock is ideal here if you have one."],
    launch=s2_launch,
    lesson_label="Lesson 2",
    topic="Time & Duration: Reading Clocks to the Nearest Minute",
    topic_short="Reading Clocks to the Nearest Minute",
    header_notes=["SAY:",
                  "- This is our explicit teaching for today.",
                  "- We are reading analogue clocks to the exact minute.",
                  "",
                  "TEACHER NOTES:",
                  "Session 2. Rests on counting by 5s from Session 1."],
    intention="We are learning to read the time on analogue and digital clocks to the "
              "nearest minute.",
    criteria=["Read o'clock, half past and quarter past or to",
              "Read to the nearest 5 minutes and match a clock to a digital time",
              "Read a clock to the exact minute"],
    li_notes=["SAY:",
              "- Read the learning objective with me.",
              "- The first one is o'clock and half past. Everyone can do that today.",
              "",
              "DO:",
              "- Read the success criteria together, then leave them up."],
    word_a="Hour Hand", word_b="Minute Hand",
    mini_a=mini_hour_hand, mini_b=mini_minute_hand,
    vocab_title_notes=["SAY:",
                       "- Two words for today: hour hand, and minute hand.",
                       "- The hour hand is short. The minute hand is long.",
                       "- Say them with me: hour hand. Minute hand.",
                       "",
                       "DO:",
                       "- Choral response on each word, then move on."],
    vocab_a=s2_vocab_hour_hand, vocab_b=s2_vocab_minute_hand,
    explore_title="Reading Clocks to the Minute",
    explore_notes=["SAY:",
                   "- In the Explore you will need your whiteboard and the sheet.",
                   "",
                   "DO:",
                   "- Print the practice sheet before the lesson."],
    i_do=[s2_i_do_1, s2_i_do_2, s2_i_do_3],
    hinge_1=s2_hinge_1, reteach_1=s2_reteach_minutes,
    we_do=[s2_we_do],
    hinge_2=s2_hinge_2, reteach_2=s2_reteach_past_to,
    you_do_title="Your turn: reading clocks",
    you_do_steps=["First: read the short hand for the hour.",
                  "Next: count by 5s for the minutes.",
                  "Then: count on the little marks."],
    you_do_columns=[
        ("mild", "Mild", ["o'clock", "half past", "quarter past"],
         "Enabling Scaffold - minute numbers printed on every clock."),
        ("warm", "Warm", ["to 5 minutes", "match to digital", "draw the hands"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["exact minute", "past and to", "Explain the hour"],
         "Extension - read to the exact minute and justify the hour."),
    ],
    you_do_callout="Short hand first, every time!",
    you_do_notes=["SAY:",
                  "- Your turn. Short hand for the hour, then count the minutes by 5s.",
                  "",
                  "DO:",
                  "- Circulate. Ask: which number has the short hand gone past?",
                  "",
                  "WATCH FOR:",
                  "- The hour rounded up when the short hand is close to the next number."],
    you_do_worked=s2_you_do_worked,
    exit_prompt="Read each clock and write the digital time.",
    exit_questions=("Read the clock: 4:40", "Read to the exact minute: 9:23"),
    exit_blanks=["Hour: ____", "Minutes: ____", "Digital time: ____"],
    exit_notes=["SAY:",
                "- Exit ticket. Two clocks. Write the hour and minutes separately.",
                "",
                "DO:",
                "- Independent and silent. Collect exit slips.",
                "",
                "TEACHER NOTES:",
                "Answers: 4:40 and 9:23. Use the clocks from the hinge slides."],
    materials="Materials: Whiteboards, Practice Sheet, demonstration clock",
    instructions=["First: share how you worked out the hour.",
                  "Next: show two clocks you read in your grid book."],
    summarise_notes=["SAY:",
                     "- Let us pull the lesson together.",
                     "- How did you know which hour to write?",
                     "",
                     "DO:",
                     "- Take two or three student explanations."],
    reflect_criteria=["I can read o'clock, half past and quarter past or to.",
                      "I can read to the nearest 5 minutes and match a digital time.",
                      "I can read a clock to the exact minute."],
    reflect_question="Turn and talk: how do you know which hour to write when the "
                     "short hand is between two numbers?",
    reflect_notes=["SAY:",
                   "- Thumbs up, sideways or down for each goal.",
                   "- Now turn and tell your partner how you choose the hour.",
                   "",
                   "DO:",
                   "- Read each goal, pause, and scan the thumbs."],
)


SESSION_3 = dict(
    session=3,
    review_focus="Tenths and Hundredths",
    review_divider_notes=["SAY:",
                          "- Quick warm up on tenths and hundredths.",
                          "",
                          "DO:",
                          "- Whiteboards and pens out. About 5 minutes."],
    reviews=[s3_dr_model, s3_dr_turn_a, s3_dr_turn_b],
    fluency_model=_div(
        u"Division with renaming: 856 ÷ 4", "teacher", "4", ["8", "5", "6"],
        ["2", "1", "4"],
        [dict(q=(0, "2"), text=u"8 hundreds ÷ 4 = 2 hundreds. Nothing left over."),
         dict(q=(1, "1"), rn=(2, "1"), flag="1 ten becomes 10 ones",
              text=u"5 tens ÷ 4 = 1 ten, with 1 ten left over."),
         dict(text=u"Rename 1 ten as 10 ones.  10 ones + 6 ones = 16 ones."),
         dict(q=(2, "4"), text=u"16 ones ÷ 4 = 4 ones.")],
        u"856 ÷ 4 = 214", "Check:  4 x 214 = 856",
        ["SAY:",
         "- Watch me share 856 into 4 groups.",
         "",
         "CLICK 1 - hundreds: 2 hundreds each, nothing over.",
         "CLICK 2 - tens: 1 ten each, 1 ten left over.",
         "CLICK 3 - rename: 1 ten becomes 10 ones. 10 and 6 makes 16 ones.",
         "CLICK 4 - ones: 4 ones each.",
         "CLICK 5 - answer and check.",
         "",
         "WATCH FOR:",
         "- Anyone saying carry. Recast it as renaming."]),
    fluency_turn=_div(
        u"Your turn: 693 ÷ 3", "whiteboard", "3", ["6", "9", "3"], ["2", "3", "1"],
        [dict(q=(0, "2"), text=u"6 hundreds ÷ 3 = 2 hundreds."),
         dict(q=(1, "3"), text=u"9 tens ÷ 3 = 3 tens."),
         dict(q=(2, "1"), text=u"3 ones ÷ 3 = 1 one."),
         dict(text=u"Nothing was left over at any step, so no renaming here.")],
        u"693 ÷ 3 = 231", "Check:  3 x 231 = 693",
        _turn_notes("693 divided by 3", [
            "", "CLICK 1, 2, 3 - each column shares exactly.",
            "CLICK 4 - nothing left over, so no renaming this time.",
            "CLICK 5 - the answer: 231."])),
    fluency_practice=_practice(
        dict(divisor="4", digits=["8", "5", "6"], quotient=["2", "1", "4"],
             renames={2: "1"}, answer="856 divided by 4 = 214",
             hints=["8 hundreds share into 4: 2 hundreds.",
                    "5 tens share into 4: 1 ten, 1 ten over.",
                    "Rename 1 ten as 10 ones. 16 ones share into 4: 4."]),
        [("884 / 4 =", "221"), ("816 / 8 =", "102"), ("945 / 7 =", "135"),
         ("774 / 6 =", "129")],
        ["- Question 1 has nothing left over. Question 2 has a zero in the answer.",
         "- Questions 3 and 4 rename twice."]),
    launch_title="Prior Knowledge: Clocks Without Marks",
    launch_notes=["SAY:",
                  "- In this Launch we compare a clock with marks to one without.",
                  "",
                  "DO:",
                  "- Whiteboards ready."],
    launch=s3_launch,
    lesson_label="Lesson 3",
    topic="Time & Duration: Clocks With No Marks, and Estimating Time",
    topic_short="Unmarked Clocks and Estimating",
    header_notes=["SAY:",
                  "- This is our explicit teaching for today.",
                  "- We read clocks without minute marks, and we estimate durations.",
                  "",
                  "TEACHER NOTES:",
                  "Session 3. Estimating is a skill in its own right - praise close answers."],
    intention="We are learning to read clocks with no minute marks and to estimate how "
              "long things take.",
    criteria=["Read a clock to the nearest 5 minutes using the numbers",
              "Estimate the time on a clock with no marks",
              "Estimate how long an everyday event takes"],
    li_notes=["SAY:",
              "- Read the learning objective with me.",
              "- The first one uses the numbers, which we practised yesterday.",
              "",
              "DO:",
              "- Read the success criteria together, then leave them up."],
    word_a="Estimate", word_b="Scale",
    mini_a=mini_estimate, mini_b=mini_scale,
    vocab_title_notes=["SAY:",
                       "- Two words for today: estimate, and scale.",
                       "- An estimate is a smart close answer.",
                       "- A scale is what you count along to read a measurement.",
                       "- Say them with me: estimate. Scale.",
                       "",
                       "DO:",
                       "- Choral response on each word, then move on."],
    vocab_a=s3_vocab_estimate, vocab_b=s3_vocab_scale,
    explore_title="Reading and Estimating Without Marks",
    explore_notes=["SAY:",
                   "- In the Explore you will need your whiteboard and the sheet.",
                   "",
                   "DO:",
                   "- Print the practice sheet before the lesson.",
                   "- A stopwatch or the classroom timer is useful today."],
    i_do=[s3_i_do_1, s3_i_do_2],
    hinge_1=s3_hinge_1, reteach_1=s3_reteach_imagine,
    we_do=[s3_we_do],
    hinge_2=s3_hinge_2, reteach_2=s3_reteach_known,
    you_do_title="Your turn: estimating time",
    you_do_steps=["First: use the numbers as your scale.",
                  "Next: land on the number before.",
                  "Then: estimate the extra minutes."],
    you_do_columns=[
        ("mild", "Mild", ["hands on numbers", "read to 5 min", "one estimate"],
         "Enabling Scaffold - the minute numbers are printed on."),
        ("warm", "Warm", ["hands between", "estimate the minute", "three events"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["justify your estimate", "order four events",
                            "Explain your scale"],
         "Extension - justify each estimate."),
    ],
    you_do_callout="Close is good enough - but show your thinking!",
    you_do_notes=["SAY:",
                  "- Your turn. Use the numbers as your scale and estimate.",
                  "",
                  "DO:",
                  "- Circulate. Ask: which number is it closer to?",
                  "",
                  "WATCH FOR:",
                  "- Students who freeze because there is no exact answer."],
    you_do_worked=s3_you_do_worked,
    exit_prompt="Read the clock, then estimate the event.",
    exit_questions=("Read this clock (no marks): 10:25",
                    "How long to eat your lunch?"),
    exit_blanks=["My reading: ____", "My estimate: ____", "How I know: ____"],
    exit_notes=["SAY:",
                "- Exit ticket. One clock, one estimate. Show your thinking.",
                "",
                "DO:",
                "- Independent and silent. Collect exit slips.",
                "",
                "TEACHER NOTES:",
                "Answers: 10:25; any sensible estimate in minutes with a reason."],
    materials="Materials: Whiteboards, Practice Sheet, a timer",
    instructions=["First: share the estimate you made and why.",
                  "Next: record two readings in your grid book."],
    summarise_notes=["SAY:",
                     "- Let us pull the lesson together.",
                     "- Whose estimate was closest, and how did they work it out?",
                     "",
                     "DO:",
                     "- Take two or three student explanations."],
    reflect_criteria=["I can read a clock to the nearest 5 minutes using the numbers.",
                      "I can estimate the time on a clock with no marks.",
                      "I can estimate how long an everyday event takes."],
    reflect_question="Turn and talk: what do you compare a new event with when you "
                     "estimate?",
    reflect_notes=["SAY:",
                   "- Thumbs up, sideways or down for each goal.",
                   "- Now turn and tell your partner what you compare against.",
                   "",
                   "DO:",
                   "- Read each goal, pause, and scan the thumbs."],
)


SESSION_4 = dict(
    session=4,
    review_focus="Renaming Decimals",
    review_divider_notes=["SAY:",
                          "- Quick warm up. Rename decimals as tenths and hundredths.",
                          "",
                          "DO:",
                          "- Whiteboards and pens out. About 5 minutes."],
    reviews=[s4_dr_model, s4_dr_turn_a, s4_dr_turn_b],
    fluency_model=_div(
        u"Division with renaming: 945 ÷ 5", "teacher", "5", ["9", "4", "5"],
        ["1", "8", "9"],
        [dict(q=(0, "1"), rn=(1, "4"), flag="4 hundreds become 40 tens",
              text=u"9 hundreds ÷ 5 = 1 hundred, with 4 hundreds left over."),
         dict(text=u"Rename 4 hundreds as 40 tens.  40 tens + 4 tens = 44 tens."),
         dict(q=(1, "8"), rn=(2, "4"), flag="4 tens become 40 ones",
              text=u"44 tens ÷ 5 = 8 tens, with 4 tens left over."),
         dict(text=u"Rename 4 tens as 40 ones.  40 ones + 5 ones = 45 ones."),
         dict(q=(2, "9"), text=u"45 ones ÷ 5 = 9 ones.")],
        u"945 ÷ 5 = 189", "Check:  5 x 189 = 945",
        ["SAY:",
         "- Watch me share 945 into 5 groups. Big renames in this one.",
         "",
         "CLICK 1 - hundreds: 1 hundred each, 4 hundreds over.",
         "CLICK 2 - rename: 4 hundreds become 40 tens. 40 and 4 makes 44 tens.",
         "CLICK 3 - tens: 8 tens each, 4 tens over.",
         "CLICK 4 - rename again: 4 tens become 40 ones. 40 and 5 makes 45 ones.",
         "CLICK 5 - ones: 9 ones each.",
         "CLICK 6 - answer and check.",
         "",
         "WATCH FOR:",
         "- Anyone saying carry. Recast it as renaming."]),
    fluency_turn=_div(
        u"Your turn: 672 ÷ 4", "whiteboard", "4", ["6", "7", "2"], ["1", "6", "8"],
        [dict(q=(0, "1"), rn=(1, "2"), flag="2 hundreds become 20 tens",
              text=u"6 hundreds ÷ 4 = 1 hundred, with 2 hundreds left over."),
         dict(text=u"Rename 2 hundreds as 20 tens.  20 tens + 7 tens = 27 tens."),
         dict(q=(1, "6"), rn=(2, "3"), flag="3 tens become 30 ones",
              text=u"27 tens ÷ 4 = 6 tens, with 3 tens left over."),
         dict(text=u"Rename 3 tens as 30 ones.  30 ones + 2 ones = 32 ones."),
         dict(q=(2, "8"), text=u"32 ones ÷ 4 = 8 ones.")],
        u"672 ÷ 4 = 168", "Check:  4 x 168 = 672",
        _turn_notes("672 divided by 4", [
            "", "CLICK 1 - hundreds.  CLICK 2 - rename to 27 tens.",
            "CLICK 3 - tens.  CLICK 4 - rename to 32 ones.",
            "CLICK 5 - ones.  CLICK 6 - the answer: 168."])),
    fluency_practice=_practice(
        dict(divisor="5", digits=["9", "4", "5"], quotient=["1", "8", "9"],
             renames={1: "4", 2: "4"}, answer="945 divided by 5 = 189",
             hints=["9 hundreds share into 5: 1 hundred, 4 over.",
                    "Rename 4 hundreds as 40 tens. 44 tens share into 5: 8, 4 over.",
                    "Rename 4 tens as 40 ones. 45 ones share into 5: 9."]),
        [("682 / 2 =", "341"), ("936 / 3 =", "312"), ("725 / 5 =", "145"),
         ("812 / 4 =", "203")],
        ["- Questions 1 and 2 share exactly. Question 3 renames once.",
         "- Question 4 renames and has a zero in the answer."]),
    launch_title="Prior Knowledge: The Same Time Twice",
    launch_notes=["SAY:",
                  "- In this Launch we notice that every hour happens twice a day.",
                  "",
                  "DO:",
                  "- Whiteboards ready."],
    launch=s4_launch,
    lesson_label="Lesson 4",
    topic="Time & Duration: Using am and pm",
    topic_short="Using am and pm",
    header_notes=["SAY:",
                  "- This is our explicit teaching for today.",
                  "- We are using am and pm to say which half of the day a time is in.",
                  "",
                  "TEACHER NOTES:",
                  "Session 4. The two 12s are the hardest part."],
    intention="We are learning to use am and pm to describe times of the day.",
    criteria=["Name times of day as morning, afternoon or night",
              "Label a time with am or pm correctly",
              "Put times in order across a whole day"],
    li_notes=["SAY:",
              "- Read the learning objective with me.",
              "- The first one is naming morning, afternoon or night. Everyone can do that.",
              "",
              "DO:",
              "- Read the success criteria together, then leave them up."],
    word_a="am", word_b="pm",
    mini_a=mini_am, mini_b=mini_pm,
    vocab_title_notes=["SAY:",
                       "- Two words for today: am, and pm.",
                       "- am is midnight to midday. pm is midday to midnight.",
                       "- Say them with me: am. pm.",
                       "",
                       "DO:",
                       "- Choral response on each word, then move on."],
    vocab_a=s4_vocab_am, vocab_b=s4_vocab_pm,
    explore_title="Labelling Times With am and pm",
    explore_notes=["SAY:",
                   "- In the Explore you will need your whiteboard and the sheet.",
                   "",
                   "DO:",
                   "- Print the practice sheet before the lesson."],
    i_do=[s4_i_do_1, s4_i_do_2],
    hinge_1=s4_hinge_1, reteach_1=s4_reteach_halves,
    we_do=[s4_we_do],
    hinge_2=s4_hinge_2, reteach_2=s4_reteach_twelves,
    you_do_title="Your turn: am and pm",
    you_do_steps=["First: picture the event in the day.",
                  "Next: decide which half it is in.",
                  "Then: label it am or pm."],
    you_do_columns=[
        ("mild", "Mild", ["breakfast", "bedtime", "play lunch"],
         "Enabling Scaffold - the day bar is printed to mark on."),
        ("warm", "Warm", ["label 6 times", "order a day", "midday or midnight"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["12 am or 12 pm", "order across a day",
                            "Explain your choice"],
         "Extension - the tricky 12s and justifying."),
    ],
    you_do_callout="Which half of the day is it in?",
    you_do_notes=["SAY:",
                  "- Your turn. Picture the event, decide the half, then label it.",
                  "",
                  "DO:",
                  "- Circulate. Ask: is that before or after midday?",
                  "",
                  "WATCH FOR:",
                  "- The two 12s. Midday is 12 pm and midnight is 12 am."],
    you_do_worked=s4_you_do_worked,
    exit_prompt="Label each time and explain which half of the day it is in.",
    exit_questions=("Waking up at 6:30", "A movie at 7:30 at night"),
    exit_blanks=["Half of the day: ____", "am or pm: ____", "How I know: ____"],
    exit_notes=["SAY:",
                "- Exit ticket. Two events. Say which half of the day each is in.",
                "",
                "DO:",
                "- Independent and silent. Collect exit slips.",
                "",
                "TEACHER NOTES:",
                "Answers: 6:30 am and 7:30 pm."],
    materials="Materials: Whiteboards, Practice Sheet",
    instructions=["First: share how you decided am or pm.",
                  "Next: draw your own day bar in your grid book."],
    summarise_notes=["SAY:",
                     "- Let us pull the lesson together.",
                     "- What do you ask yourself before you write am or pm?",
                     "",
                     "DO:",
                     "- Take two or three student explanations."],
    reflect_criteria=["I can name times of day as morning, afternoon or night.",
                      "I can label a time with am or pm correctly.",
                      "I can put times in order across a whole day."],
    reflect_question="Turn and talk: which is midday, 12 am or 12 pm?",
    reflect_notes=["SAY:",
                   "- Thumbs up, sideways or down for each goal.",
                   "- Now turn and tell your partner which 12 is midday.",
                   "",
                   "DO:",
                   "- Read each goal, pause, and scan the thumbs."],
)


SESSION_5 = dict(
    session=5,
    review_focus="Counting by Fractions",
    review_divider_notes=["SAY:",
                          "- Quick warm up. Counting on in fractions.",
                          "",
                          "DO:",
                          "- Whiteboards and pens out. About 5 minutes."],
    reviews=[s5_dr_model, s5_dr_turn_a, s5_dr_turn_b],
    fluency_model=_div(
        u"Division with renaming: 728 ÷ 4", "teacher", "4", ["7", "2", "8"],
        ["1", "8", "2"],
        [dict(q=(0, "1"), rn=(1, "3"), flag="3 hundreds become 30 tens",
              text=u"7 hundreds ÷ 4 = 1 hundred, with 3 hundreds left over."),
         dict(text=u"Rename 3 hundreds as 30 tens.  30 tens + 2 tens = 32 tens."),
         dict(q=(1, "8"), text=u"32 tens ÷ 4 = 8 tens. Nothing left over."),
         dict(q=(2, "2"), text=u"8 ones ÷ 4 = 2 ones.")],
        u"728 ÷ 4 = 182", "Check:  4 x 182 = 728",
        ["SAY:",
         "- Watch me share 728 into 4 groups.",
         "",
         "CLICK 1 - hundreds: 1 hundred each, 3 hundreds over.",
         "CLICK 2 - rename: 3 hundreds become 30 tens. 30 and 2 makes 32 tens.",
         "CLICK 3 - tens: 8 tens each, nothing over this time.",
         "CLICK 4 - ones: 2 ones each.",
         "CLICK 5 - answer and check.",
         "",
         "WATCH FOR:",
         "- Anyone saying carry. Recast it as renaming."]),
    fluency_turn=_div(
        u"Your turn: 819 ÷ 3", "whiteboard", "3", ["8", "1", "9"], ["2", "7", "3"],
        [dict(q=(0, "2"), rn=(1, "2"), flag="2 hundreds become 20 tens",
              text=u"8 hundreds ÷ 3 = 2 hundreds, with 2 hundreds left over."),
         dict(text=u"Rename 2 hundreds as 20 tens.  20 tens + 1 ten = 21 tens."),
         dict(q=(1, "7"), text=u"21 tens ÷ 3 = 7 tens."),
         dict(q=(2, "3"), text=u"9 ones ÷ 3 = 3 ones.")],
        u"819 ÷ 3 = 273", "Check:  3 x 273 = 819",
        _turn_notes("819 divided by 3", [
            "", "CLICK 1 - hundreds: 2 hundreds each, 2 over.",
            "CLICK 2 - rename to 21 tens.  CLICK 3 - tens: 7 tens each.",
            "CLICK 4 - ones: 3 ones each.  CLICK 5 - the answer: 273."])),
    fluency_practice=_practice(
        dict(divisor="4", digits=["7", "2", "8"], quotient=["1", "8", "2"],
             renames={1: "3"}, answer="728 divided by 4 = 182",
             hints=["7 hundreds share into 4: 1 hundred, 3 over.",
                    "Rename 3 hundreds as 30 tens. 32 tens share into 4: 8.",
                    "8 ones share into 4: 2."]),
        [("864 / 4 =", "216"), ("738 / 6 =", "123"), ("952 / 7 =", "136"),
         ("618 / 6 =", "103")],
        ["- Question 1 renames once. Question 2 renames twice.",
         "- Question 3 renames twice. Question 4 has a zero in the answer."]),
    launch_title="Prior Knowledge: Counting On",
    launch_notes=["SAY:",
                  "- In this Launch we work out how long something lasted.",
                  "",
                  "DO:",
                  "- Whiteboards ready."],
    launch=s5_launch,
    lesson_label="Lesson 5",
    topic="Time & Duration: How Long Between Two Times",
    topic_short="Elapsed Time",
    header_notes=["SAY:",
                  "- This is our explicit teaching for today.",
                  "- We are working out how long there is between two times.",
                  "",
                  "TEACHER NOTES:",
                  "Session 5. Pulls together everything from the week."],
    intention="We are learning to work out how long there is between two times.",
    criteria=["Count on in whole hours from a start time",
              "Find the elapsed time between two times using a number line",
              "Write the answer in hours and minutes"],
    li_notes=["SAY:",
              "- Read the learning objective with me.",
              "- The first one is counting whole hours. Everyone can do that today.",
              "",
              "DO:",
              "- Read the success criteria together, then leave them up."],
    word_a="Elapsed Time", word_b="Count On",
    mini_a=mini_elapsed, mini_b=mini_count_on,
    vocab_title_notes=["SAY:",
                       "- Two words for today: elapsed time, and count on.",
                       "- Elapsed time is how much time has passed.",
                       "- Count on means jump forward from the start.",
                       "- Say them with me: elapsed time. Count on.",
                       "",
                       "DO:",
                       "- Choral response on each word, then move on."],
    vocab_a=s5_vocab_elapsed, vocab_b=s5_vocab_count_on,
    explore_title="Counting On Between Two Times",
    explore_notes=["SAY:",
                   "- In the Explore you will need your whiteboard and the sheet.",
                   "",
                   "DO:",
                   "- Print the practice sheet before the lesson."],
    i_do=[s5_i_do_1, s5_i_do_2],
    hinge_1=s5_hinge_1, reteach_1=s5_reteach_next_oclock,
    we_do=[s5_we_do],
    hinge_2=s5_hinge_2, reteach_2=s5_reteach_two_ways,
    you_do_title="Your turn: how long between two times",
    you_do_steps=["First: mark the start and finish.",
                  "Next: jump the whole hours.",
                  "Then: jump the minutes and add."],
    you_do_columns=[
        ("mild", "Mild", ["9:00 to 11:00", "2:00 to 4:00", "3:00 to 3:30"],
         "Enabling Scaffold - number lines drawn with the jumps marked."),
        ("warm", "Warm", ["9:15 to 10:45", "8:00 to 9:30", "3:00 to 5:15"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["11:30 am to 1:00 pm", "8:40 to 11:10",
                            "Explain your jumps"],
         "Extension - crossing midday and awkward starts."),
    ],
    you_do_callout="Hours first, then the minutes!",
    you_do_notes=["SAY:",
                  "- Your turn. Mark both times, jump the hours, then the minutes.",
                  "",
                  "DO:",
                  "- Circulate. Ask: have you added all your jumps?",
                  "",
                  "WATCH FOR:",
                  "- Answers written as 2:15 instead of 2 hours 15 minutes."],
    you_do_worked=s5_you_do_worked,
    exit_prompt="Use a number line and count on. Show every jump.",
    exit_questions=("Train: 10:00 am to 11:45 am",
                    "Netball: 11:30 am to 1:00 pm"),
    exit_blanks=["My jumps: ____", "Total: ____ hours ____ minutes"],
    exit_notes=["SAY:",
                "- Exit ticket. Two journeys. Show every jump.",
                "",
                "DO:",
                "- Independent and silent. Collect exit slips.",
                "",
                "TEACHER NOTES:",
                "Answers: 1 hour 45 minutes; 1 hour 30 minutes (crosses midday)."],
    materials="Materials: Whiteboards, Practice Sheet",
    instructions=["First: share the jumps you chose.",
                  "Next: show one elapsed time in your grid book."],
    summarise_notes=["SAY:",
                     "- Let us pull the lesson together, and the week.",
                     "- Why do we count on instead of taking away?",
                     "",
                     "DO:",
                     "- Take two or three student explanations."],
    reflect_criteria=["I can count on in whole hours from a start time.",
                      "I can find the elapsed time between two times using a number line.",
                      "I can write the answer in hours and minutes."],
    reflect_question="Turn and talk: why does 1:30 not mean the same as 1 hour and 30 "
                     "minutes?",
    reflect_notes=["SAY:",
                   "- Thumbs up, sideways or down for each goal.",
                   "- Now turn and tell your partner why 1:30 is not a duration.",
                   "",
                   "DO:",
                   "- Read each goal, pause, and scan the thumbs."],
)

SESSIONS = [SESSION_1, SESSION_2, SESSION_3, SESSION_4, SESSION_5]
# ======================================================================================
# Session assembly
# ======================================================================================

def session(prs, cfg):
    divider_review(prs, cfg["review_focus"], cfg["review_divider_notes"])
    for builder in cfg["reviews"]:
        builder(prs)

    divider_fluency(prs, "Renaming Across Columns", FLUENCY_NOTE_TIME)
    division_slide(prs, **cfg["fluency_model"])
    division_slide(prs, **cfg["fluency_turn"])
    fluency_practice_slide(prs, **cfg["fluency_practice"])

    needs_launch(prs, cfg["launch_title"], cfg["launch_notes"])
    cfg["launch"](prs)

    section_header(prs, cfg["lesson_label"], cfg["topic"], cfg["header_notes"])
    li_sc_slide(prs, cfg["intention"], cfg["criteria"], cfg["li_notes"])
    vocab_title_slide(prs, cfg["word_a"], cfg["word_b"], cfg["mini_a"], cfg["mini_b"],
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
               cfg["exit_notes"])

    summarise_slide(prs, cfg["topic_short"], cfg["materials"], cfg["instructions"],
                    cfg["summarise_notes"])
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    matrix_slide(prs)


def build():
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)

    for cfg in SESSIONS:
        print("Building Session %d..." % cfg["session"])
        session(prs, cfg)

    out_path = finish(prs, OUT_DIR, OUT_NAME, FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)
    copy_resources(OUT_DIR, resource_map())
    return out_path


if __name__ == "__main__":
    build()
