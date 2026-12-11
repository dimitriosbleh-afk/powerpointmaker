"""
Term 4 Week 2, 2026 - Number: Place Value (Year 3/4). This unit's own content:
the curriculum table, the weekly overview, the topic and resource names.

Everything that is the same for every CATCH unit - the tier bands, the front
matter rebuild, the teaching-slide frames, the daily review set, the two Your
Turn slides, the written-subtraction fluency trio and the session assembler -
lives in _catch_frames.py and is re-exported here so the session modules can
keep importing from one place.

Five sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief rather than from an existing planner. The thread is the place-value
system itself:

    Session 1  what each place is worth, and renaming        (VC2M3N02, floor
               a number in more than one way                  VC2M2N01/N02)
    Session 2  extending left - reading, writing and          (VC2M3N02,
               ordering past 10 000, and estimating           VC2M3N06)
               to a sensible place
    Session 3  what the ones place tells you - odd and even   (VC2M3N01)
    Session 4  extending right - tenths and hundredths        (VC2M4N01)
    Session 5  review and application of the whole week

Level 2 (VC2M2N01, VC2M2N02) is the floor - Mild sets, enabling scaffolds and
every re-teach slide. Level 5 (VC2M5N01, decimals beyond two places on a number
line) is the ceiling - Spicy sets and the extension sheets only.

Imported by builds/build_catch_placevalue_unit.py; the per-session content lives
in _pv_s1.py .. _pv_s5.py, each exporting one SESSION_N config dict.
"""

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, LINK_BLUE, ROOT, band_panel, built, explore_needs, hinge,
    launch_needs, link_overview, reflect_slide, reteach, review_slide,
    sub_practice_slide, sub_slide, vocab_card, vocab_title, you_do_slide,
)

TERM_LINE = "Challenge     Week 2, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 5 - Number: Place Value"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Renaming Numbers and the Job of Zero",
    2: "Numbers Beyond 10 000",
    3: "Odd and Even Numbers",
    4: "Tenths and Hundredths",
    5: "Place Value All Together",
}

# Must match PRACTICE_NAME in builds/build_catch_placevalue_resources.js.
PRACTICE_NAME = {
    1: "Session 1 Renaming Numbers Practice",
    2: "Session 2 Beyond 10 000 Practice",
    3: "Session 3 Odd and Even Practice",
    4: "Session 4 Tenths and Hundredths Practice",
    5: "Session 5 Review and Apply Practice",
}


def practice_link(session):
    """The Explore slide links to that session's core practice sheet.

    The two Your Turn slides are still designed to be worked straight into the
    grid book, so printing stays optional - but when a class does need paper,
    this is the sheet, and it carries the same task with more questions and
    more working space.
    """
    return "Resources/%s.pdf" % PRACTICE_NAME[session]


CURRICULUM = [
    ("Level 2", [
        "VC2M2N01: recognise, represent and order numbers to at least 1000 "
        "using physical and virtual materials, numerals and number lines.",
        "VC2M2N02: partition, rearrange, regroup and rename two- and "
        "three-digit numbers using standard and non-standard groupings; "
        "recognise the role of a zero digit in place value notation.",
    ], [
        "I can say what each digit in a three-digit number is worth.",
        "I can rename a number, such as 245 as 24 tens and 5 ones.",
        "I can find a missing number on a number line.",
    ]),
    ("Level 3", [
        "VC2M3N01: identify, explain and use the properties of odd and even "
        "numbers.",
        "VC2M3N02: recognise, represent and order natural numbers using naming "
        "and writing conventions for numerals beyond 10 000.",
        "VC2M3N06: estimate the quantity of objects in collections and make "
        "estimates when solving problems to determine the reasonableness of "
        "calculations.",
    ], [
        "I can read, write and order numbers beyond 10 000.",
        "I can say whether a number is odd or even and explain how I know.",
        "I can estimate a collection and say which place I estimated to.",
    ]),
    ("Level 4", [
        "VC2M4N01: recognise and extend the application of place value to "
        "tenths and hundredths and use the conventions of decimal notation to "
        "name and represent decimals.",
    ], [
        "I can show tenths and hundredths on a bar or a grid.",
        "I can read and write a decimal, and say what each digit is worth.",
        "I can rename a decimal, such as 0.25 as 25 hundredths.",
    ]),
    ("Level 5", [
        "VC2M5N01: interpret, compare and order numbers with more than 2 "
        "decimal places, including numbers greater than one, using place value "
        "understanding; represent these on a number line.",
    ], [
        "I can read a number with thousandths and say what each digit is worth.",
        "I can compare and order decimals with different numbers of places.",
        "I can place a decimal on a number line and justify where it goes.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4", "Session 5"],
    ["DAILY REVIEW", "Angles: an angle is a measure of turn",
     "Angles: turns compared to a right angle",
     "Temperature: read to the nearest marking",
     "Rounding in addition: which rounding is best?",
     "Rounding in addition: which rounding is best?"],
    ["FLUENCY (PLC)", "Subtraction: 4 digits with renaming",
     "Subtraction: 4 digits with renaming",
     "Subtraction: 4 digits, renaming across a zero",
     "Subtraction: 4 digits, renaming across a zero",
     "Subtraction: 4 digits, renaming across a zero"],
    ["LESSON FOCUS", "What each place is worth, and renaming a number",
     "Reading, writing and ordering beyond 10 000, and estimating",
     "Odd and even: what the ones digit tells you",
     "Extending right: tenths and hundredths",
     "Review and apply: place value all together"],
    ["RESOURCES", "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Five sessions this week, all about place value.",
    "- We start with what each digit is worth, go out past ten thousand, look",
    "  at what the ones digit tells us, then go the other way into decimals.",
    "",
    "DO:",
    "- Whiteboards and markers ready every session.",
    "- Sessions 1 and 4 need base ten blocks or MAB on the front bench.",
    "- Session 3 needs counters, about 25 per pair.",
    "",
    "TEACHER NOTES:",
    "Some students may remember renaming from earlier years; if it feels new,",
    "that is okay - we build it together.",
    "The whole week hangs on one idea: each place is ten times the one to its",
    "right, and that keeps working in both directions.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Every session has four sheets in the Resources folder: a core Practice",
    "sheet, an Enabling Scaffold, an Extension and an Answer Key. The two Your",
    "Turn slides still work without printing anything.",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for place value, Levels 2 to 5.",
    "Row 2 is the content descriptor. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those two carry",
    "the I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Mild sets, the enabling scaffolds and every",
    "re-teach slide are pitched there.",
    "Level 5 is the ceiling: decimals past two places, and placing them on a",
    "number line, appear only in the Spicy sets and the extension sheets.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Daily Review and Fluency keep the same shape all week so the routine is",
    "predictable; only the lesson focus changes.",
    "Session 1 is the foundation. If students cannot say what each digit is",
    "worth, Sessions 2 and 4 will not land.",
    "Session 4 is the biggest step of the week - the same system, but to the",
    "right of the decimal point. Session 5 is review and application.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 5, OVERVIEW_NOTES,
                     focus_row_height=1.25)


def session(prs, cfg):
    """Add this unit's practice-sheet link, then run the shared assembler."""
    return F.session(prs, dict(cfg, practice_href=practice_link(cfg["session"])))
