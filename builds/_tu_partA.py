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
