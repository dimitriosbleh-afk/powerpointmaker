"""
Term 4 Week 1, 2026 - Measurement: Angles (Year 3/4). This unit's own content:
the curriculum table, the weekly overview, the topic and resource names.

Everything that is the same for every CATCH unit - the tier bands, the front
matter rebuild, the teaching-slide frames, the daily review set, the two Your
Turn slides, the written-subtraction fluency trio and the session assembler -
lives in _catch_frames.py and is re-exported here so the session modules can
keep importing from one place.

Four sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief rather than from an existing planner:

    Session 1  angles as turns - quarter, half, three-quarter  (VC2M3M05)
    Session 2  the right angle as the benchmark for comparing  (VC2M3M05)
    Session 3  naming angles against the right angle           (VC2M4M04)
    Session 4  review and application of the whole week

Level 2 (VC2M2M05) is the floor - Mild sets, enabling scaffolds and every
re-teach slide. Level 5 (VC2M5M04, degrees and the protractor) is the ceiling -
Spicy sets and the extension sheets only.

Imported by builds/build_catch_angles_unit.py; the per-session content lives in
_ang_s1.py .. _ang_s4.py, each exporting one SESSION_N config dict.
"""

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, LINK_BLUE, ROOT, band_panel, built, explore_needs, hinge,
    launch_needs, link_overview, reflect_slide, reteach, review_slide,
    sub_practice_slide, sub_slide, vocab_card, vocab_title, you_do_slide,
)

TERM_LINE = "Challenge     Week 1, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 4 - Measurement: Angles"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Angles as Turns",
    2: "The Right Angle as our Benchmark",
    3: "Naming Angles",
    4: "Angles All Around Us",
}

# Must match PRACTICE_NAME in builds/build_catch_angles_resources.js.
PRACTICE_NAME = {
    1: "Session 1 Angles as Turns Practice",
    2: "Session 2 The Right Angle Practice",
    3: "Session 3 Naming Angles Practice",
    4: "Session 4 Review and Apply Practice",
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
        "VC2M2M05: identify, describe and demonstrate quarter, half, "
        "three-quarter and full measures of turn in everyday situations.",
    ], [
        "I can show a quarter turn and a half turn with my body or a pointer.",
        "I can find things that turn in the classroom and describe the turn.",
        "I can draw an arrow to show how far something has turned.",
    ]),
    ("Level 3", [
        "VC2M3M05: identify angles as measures of turn and use right angles as "
        "a reference to compare angles in everyday situations.",
    ], [
        "I can say that an angle is an amount of turn.",
        "I can find right angles on everyday objects.",
        "I can say whether an angle is smaller than, the same as or bigger than "
        "a right angle.",
    ]),
    ("Level 4", [
        "VC2M4M04: estimate and compare angles using angle names including "
        "acute, obtuse, straight angle, reflex and revolution, and recognise "
        "their relationship to a right angle.",
    ], [
        "I can name an angle as acute, right, obtuse, straight, reflex or a "
        "revolution.",
        "I can use a right-angle template to compare angles around me.",
        "I can estimate an angle's name and explain my reasoning.",
    ]),
    ("Level 5", [
        "VC2M5M04: estimate, construct and measure angles in degrees, using "
        "appropriate tools, including a protractor, and relate these measures "
        "to angle names.",
    ], [
        "I can say that a right angle is 90 degrees and a straight angle is 180.",
        "I can estimate an angle in degrees and check it with a protractor.",
        "I can construct an angle of a given size and name it.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4"],
    ["DAILY REVIEW", "Addition and subtraction: partition, rearrange, regroup",
     "Temperature: read to the nearest marking",
     "Capacity: which unit measures it?",
     "Capacity: estimating with familiar items"],
    ["FLUENCY (PLC)", "Subtraction: 3 digits, no renaming",
     "Subtraction: 4 digits, no renaming", "Subtraction: 3 digits with renaming",
     "Subtraction: 4 digits with renaming"],
    ["LESSON FOCUS", "Angles as turns: quarter, half, three-quarter, full",
     "The right angle as our benchmark for comparing",
     "Naming angles: acute, right, obtuse, straight, reflex, revolution",
     "Review and apply: angles all around us"],
    ["RESOURCES", "Practice\nEnabling Scaffold\nExtension\nAnswer Key",
     "Practice\nEnabling Scaffold\nExtension\nAnswer Key",
     "Practice\nEnabling Scaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key\nASSESSMENT + Rubric"],
]

TITLE_NOTES = [
    "SAY:",
    "- Four sessions this week, all about angles.",
    "- We start with turns, then use a right angle to compare, then name them.",
    "",
    "DO:",
    "- Whiteboards and markers ready every session.",
    "- Session 2 needs one square of paper per student for the right-angle",
    "  tester. Keep those testers in maths books all week.",
    "",
    "TEACHER NOTES:",
    "Some students may remember quarter and half turns from earlier years; if it",
    "feels new, that is okay - we build it together.",
    "The whole week hangs on one idea: an angle is an amount of turn, and the",
    "right angle is the ruler we measure other angles against.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Every session has four sheets in the Resources folder: a core Practice",
    "sheet, an Enabling Scaffold, an Extension and an Answer Key. The two Your",
    "Turn slides still work without printing anything.",
    "Session 4 also carries a collectable summative assessment (Level 4, 6",
    "questions, 21 marks, about 30 minutes) and its marking rubric.",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for angles, Levels 2 to 5.",
    "Row 2 is the content descriptor. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those two carry",
    "the I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Mild sets, the enabling scaffolds and every",
    "re-teach slide are pitched there.",
    "Level 5 is the ceiling: degrees and the protractor appear only in the",
    "Spicy sets and the extension sheets.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Daily Review and Fluency keep the same shape all week so the routine is",
    "predictable; only the lesson focus changes.",
    "Session 2 is the hinge of the week. Everything after it depends on",
    "students holding a right angle in their heads as the thing to compare to.",
    "Session 4 is review and application - no new content.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 4, OVERVIEW_NOTES)


def session(prs, cfg):
    """Add this unit's practice-sheet link, then run the shared assembler."""
    return F.session(prs, dict(cfg, practice_href=practice_link(cfg["session"])))
