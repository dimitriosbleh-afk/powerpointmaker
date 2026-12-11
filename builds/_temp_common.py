"""
Term 3 Week 10, 2026 - Measurement: Temperature (Year 3/4). This unit's own
content: the curriculum table, the weekly overview, the topic and resource
names, and the short-division fluency wiring.

Everything that is the same for every CATCH unit - the tier bands, the front
matter rebuild, the teaching-slide frames, the daily review set, the two Your
Turn slides and the session assembler - lives in _catch_frames.py and is
re-exported here so the session modules can keep importing from one place.

Three sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief rather than from an existing planner:

    Session 1  reading a thermometer on the labelled marks   (VC2M3M02)
    Session 2  reading between the marks, unmarked and part
               units, including half degrees                 (VC2M4M01)
    Session 3  review and application of the whole week

The brief left the Level 2 and Level 5 blocks empty, so the floor and ceiling
are taken from the neighbouring measurement descriptors: VC2M2M01 for the
informal-unit floor, and VC2M5M01 for the ceiling - it is the descriptor that
names temperature and scaled instruments explicitly.

Fluency all three sessions is short division with renaming, so this unit passes
`fluency_fn=F.div_fluency` rather than the shared written-subtraction trio.

Imported by builds/build_catch_temperature_unit.py; the per-session content
lives in _temp_s1.py, _temp_s2.py and _temp_s3.py, each exporting one SESSION_N
config dict.
"""

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, LINK_BLUE, ROOT, band_panel, built, div_fluency, explore_needs, hinge,
    launch_needs, link_overview, reflect_slide, reteach, review_slide,
    vocab_card, vocab_title, you_do_slide,
)
from _catch_lib import division_slide, fluency_practice_slide  # noqa: F401

TERM_LINE = "Challenge     Week 10, Term 3, 2026"
UNIT_LINE = "Sessions 1 to 3 - Measurement: Temperature"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Reading a Thermometer",
    2: "Reading Between the Marks",
    3: "Temperature All Around Us",
}

# Must match PRACTICE_NAME in builds/build_catch_temperature_resources.js.
PRACTICE_NAME = {
    1: "Session 1 Reading a Thermometer Practice",
    2: "Session 2 Reading Between the Marks Practice",
    3: "Session 3 Temperature Review and Apply Practice",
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
        "VC2M2M01: measure and compare objects based on length, capacity and "
        "mass using appropriate uniform informal units.",
    ], [
        "I can say which of two things is hotter or colder.",
        "I can put things in order from coldest to hottest.",
        "I can count the marks on a scale one at a time.",
    ]),
    ("Level 3", [
        "VC2M3M02: measure and compare objects using familiar metric units of "
        "length, mass and capacity, and instruments with labelled markings.",
    ], [
        "I can name degrees Celsius as the unit we use for temperature.",
        "I can read a thermometer when the top of the column is on a numbered "
        "mark.",
        "I can compare two temperatures and say which is hotter.",
    ]),
    ("Level 4", [
        "VC2M4M01: use scaled and digital instruments to interpret unmarked "
        "and partial units to measure and compare lengths, masses, capacities, "
        "durations and temperatures, using appropriate units.",
    ], [
        "I can work out what one small space on a thermometer is worth.",
        "I can read a temperature that sits between two numbered marks.",
        "I can read and write a part unit such as 28.5 degrees Celsius.",
    ]),
    ("Level 5", [
        "VC2M5M01: choose appropriate metric units when measuring length, mass "
        "and capacity; use scaled instruments to measure and compare lengths, "
        "masses, capacities and temperatures.",
    ], [
        "I can choose a sensible thermometer and scale for what I am measuring.",
        "I can work out the change in temperature between two readings.",
        "I can compare and order temperatures and justify my order.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3"],
    ["DAILY REVIEW",
     "Mass: whole and part units, 560 g and 2.5 kg",
     "Capacity: read to the nearest marking",
     "Subtraction: regrouping across place values"],
    ["FLUENCY (PLC)", "Short division with renaming",
     "Short division with renaming", "Short division with renaming"],
    ["LESSON FOCUS",
     "Degrees Celsius and reading a thermometer on the labelled marks",
     "Reading between the marks: what is one small space worth?",
     "Review and apply: compare, order and find the change"],
    ["RESOURCES", "Practice\nEnabling Scaffold\nExtension\nAnswer Key",
     "Practice\nEnabling Scaffold\nExtension\nAnswer Key",
     "Practice\nEnabling Scaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Three sessions this week, all about temperature.",
    "- We read a thermometer, then read between the marks, then use it.",
    "",
    "DO:",
    "- Whiteboards and markers ready every session.",
    "- Keep one real thermometer on the front bench all week if you have one.",
    "- Session 1 needs a jug of cold water and a jug of warm water.",
    "",
    "TEACHER NOTES:",
    "This unit follows Measurement: Capacity, so the scale-reading skill is the",
    "same one turned upright. Some of you may remember reading a jug; if this",
    "feels new, that is okay - we build it together.",
    "The whole week hangs on one idea: a thermometer is a number line standing",
    "up, and the small spaces have a value you can work out.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Every session has four sheets in the Resources folder: a core Practice",
    "sheet, an Enabling Scaffold, an Extension and an Answer Key. The two Your",
    "Turn slides still work without printing anything.",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for temperature, Levels 2",
    "to 5. Row 2 is the content descriptor. Row 3 is the matching I can",
    "progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those two carry",
    "the I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Mild sets, the enabling scaffolds and every",
    "re-teach slide are pitched there.",
    "Level 5 is the ceiling: choosing the instrument, working out the change",
    "and justifying an order appear only in the Spicy sets and the extension",
    "sheets.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Daily Review and Fluency keep the same shape all week so the routine is",
    "predictable; only the lesson focus changes.",
    "Session 2 is the hinge of the week. Everything in Session 3 depends on",
    "students being able to value one small space before they read it.",
    "Session 3 is review and application - no new content.",
]


# --------------------------------------------------------------------------------------
# Number Fluency - short division with renaming, the same routine all week
# --------------------------------------------------------------------------------------

FLUENCY_FOCUS = "Short Division with Renaming"


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 3, OVERVIEW_NOTES)


def session(prs, cfg):
    """Add this unit's practice link and division fluency, then run the shared
    assembler."""
    return F.session(prs, dict(cfg, practice_href=practice_link(cfg["session"]),
                               fluency_fn=F.div_fluency))
