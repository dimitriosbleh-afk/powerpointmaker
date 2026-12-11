"""
Term 4 Week 3, 2026 - Number: Algebra (Year 3/4). This unit's own content: the
curriculum table, the weekly overview, the topic and resource names.

Everything that is the same for every CATCH unit lives in _catch_frames.py and
is re-exported here so the session modules can keep importing from one place.

Four sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief. The thread is "undo it to find the missing number":

    Session 1  addition and subtraction are inverses - fact     VC2M3A01,
               families and unknowns in + and - sentences       VC2M3A02, VC2M4A01
    Session 2  the equals sign means "the same as" - balances   VC2M4A01,
               and true / false without working out both sides  VC2M3A02
    Session 3  multiplication and division are inverses -       VC2M3A03,
               arrays, fact families and unknowns in x and /    VC2M4A02
    Session 4  review and application of the whole week

Level 2 (VC2M2A01-A04) is the floor - Mild sets, enabling scaffolds and every
re-teach slide. Level 5 (VC2M5A01, VC2M5A02) is the ceiling - the Extension
slides and sheets only.

Imported by builds/build_catch_algebra_unit.py; the per-session content lives in
_alg_s1.py .. _alg_s4.py, each exporting one SESSION_N config dict.
"""

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, ROOT, built, hinge, link_overview, reteach, review_slide,
    seq_fluency, vocab_card, vocab_title, you_do_extension, you_do_parts,
)

TERM_LINE = "Challenge     Week 3, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 4 - Number: Algebra"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Addition and Subtraction Undo Each Other",
    2: "The Equals Sign Means the Same As",
    3: "Multiplication and Division Undo Each Other",
    4: "Algebra All Together",
}

# Must match PRACTICE_NAME in builds/build_catch_algebra_resources.js.
PRACTICE_NAME = {
    1: "Session 1 Inverse Operations Practice",
    2: "Session 2 Balancing Equations Practice",
    3: "Session 3 Multiply and Divide Practice",
    4: "Session 4 Review and Apply Practice",
}


def practice_link(session):
    """The Explore slide links to that session's practice sheet. Its questions
    are the first Your Turn slide's, with room to work and the models drawn."""
    return "Resources/%s.pdf" % PRACTICE_NAME[session]


CURRICULUM = [
    ("Level 2", [
        "VC2M2A01: recognise, describe and create additive patterns that "
        "increase or decrease by a constant amount, using numbers, shapes and "
        "objects, and identify missing elements in the pattern.",
        "VC2M2A02: recall and demonstrate proficiency with addition facts to "
        "20; extend and apply facts to develop related subtraction facts.",
        "VC2M2A03: recall and demonstrate proficiency with multiplication facts "
        "for twos; extend and apply facts to develop the related division facts "
        "using doubling and halving.",
        "VC2M2A04: apply repetition in arithmetic operations, including "
        "multiplication as repeated addition and division as repeated "
        "subtraction.",
    ], [
        "I can use 8 + 7 = 15 to say 15 - 7 = 8.",
        "I can double and halve to find twos facts.",
        "I can find the missing number in a pattern.",
    ]),
    ("Level 3", [
        "VC2M3A01: recognise and explain the connection between addition and "
        "subtraction as inverse operations, apply to partition numbers and find "
        "unknown values in number sentences.",
        "VC2M3A02: extend and apply knowledge of addition and subtraction facts "
        "to 20 to develop efficient mental strategies for computation with "
        "larger numbers without a calculator.",
        "VC2M3A03: recall and demonstrate proficiency with multiplication facts "
        "for 3, 4, 5 and 10; extend and apply facts to develop the related "
        "division facts.",
    ], [
        "I can write the fact family for a part-part-whole bar.",
        "I can use the inverse to find a missing number.",
        "I can use a times fact to find a division fact.",
    ]),
    ("Level 4", [
        "VC2M4A01: find unknown values in numerical equations involving "
        "addition and subtraction, using the properties of numbers and "
        "operations.",
        "VC2M4A02: recall and demonstrate proficiency with multiplication facts "
        "up to 10 × 10 and related division facts, and explain the "
        "patterns in these; extend and apply facts to develop efficient mental "
        "and written strategies for computation with larger numbers without a "
        "calculator.",
    ], [
        "I can make both sides of an equation the same.",
        "I can say if an equation is true without working out both sides.",
        "I can use facts to 10 × 10 to find a missing number.",
    ]),
    ("Level 5", [
        "VC2M5A01: recognise and explain the connection between multiplication "
        "and division as inverse operations and use this to develop families of "
        "number facts.",
        "VC2M5A02: find unknown values in numerical equations involving "
        "multiplication and division using the properties of numbers and "
        "operations.",
    ], [
        "I can write the fact family for any times fact.",
        "I can use multiplication to undo a division.",
        "I can find the unknown in 3 × 5 = 30 ÷ □.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4"],
    ["DAILY REVIEW",
     "Place value: partition into thousands, hundreds, tens and ones",
     "Place value: expanded (factor) form",
     "Angles: quarter, half and three-quarter turns and right angles",
     "Time: read time to the minute"],
    ["FLUENCY (PLC)", "Sequences: multiples of 3 and 4",
     "Sequences: multiples of 3 and 4",
     "Sequences: multiples of 6 and 7",
     "Sequences: multiples of 6 and 7"],
    ["LESSON FOCUS",
     "Addition and subtraction undo each other: fact families and missing "
     "numbers",
     "The equals sign means the same as: balancing number sentences",
     "Multiplication and division undo each other: arrays and missing numbers",
     "Review and apply: choose the strategy"],
    ["RESOURCES", "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Four sessions this week, all about finding missing numbers.",
    "- We learn to undo adding and subtracting, then to balance both sides of",
    "  an equals sign, then to undo multiplying and dividing.",
    "",
    "DO:",
    "- Whiteboards and markers ready every session.",
    "- Session 1 needs connecting cubes. Session 2 needs a balance scale if you",
    "  have one. Session 3 needs counters, about 40 per pair.",
    "",
    "TEACHER NOTES:",
    "Some students may remember fact families from earlier years; if this feels",
    "new, that is okay - we build it together.",
    "The whole week hangs on one idea: an operation can be undone, and the",
    "equals sign means both sides are the same amount.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Every session has four sheets in the Resources folder: a Practice sheet",
    "(the same questions as the first Your Turn slide), an Enabling Scaffold,",
    "an Extension and an Answer Key. The Your Turn slides work without printing.",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for algebra, Levels 2 to 5.",
    "Row 2 is the content descriptor. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those two carry",
    "the I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Mild sets, the enabling scaffolds and every",
    "re-teach slide are pitched there.",
    "Level 5 is the ceiling: multiplication and division fact families and",
    "unknowns appear only on the Extension slides and sheets.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Daily Review and Fluency keep the same shape all week so the routine is",
    "predictable; only the lesson focus changes.",
    "Session 1 is the foundation: undo the operation to find the missing",
    "number. Session 2 builds on it with the equals sign. Session 3 is the",
    "biggest step - the same idea with multiplication and division.",
    "Session 4 is review and application.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 4, OVERVIEW_NOTES,
                     focus_row_height=1.25)


def session(prs, cfg):
    """Add this unit's practice-sheet link and the sequence fluency, then run
    the shared assembler."""
    return F.session(prs, dict(cfg, practice_href=practice_link(cfg["session"]),
                               fluency_fn=seq_fluency))


# --------------------------------------------------------------------------------------
# Advance organiser and Do Now - shared by Sessions 1 to 3 (Session 4's Launch is the
# full organiser)
# --------------------------------------------------------------------------------------

import _alg_vis as AL  # noqa: E402

ORGANISER_STATES = {
    1: ["now", "next", "next"],
    2: ["done", "now", "next"],
    3: ["done", "done", "now"],
}


def organiser(prs, session):
    def draw(sl):
        return [
            [s for card in AL.move_cards(sl, ORGANISER_STATES[session]) for s in card],
            F.capture(sl, lambda: AL.self_question_strip(sl, 0.70, 5.85, 11.94)),
        ]

    today = ["undo adding and taking away", "balance both sides of =",
             "undo times and divide"][session - 1]
    return built(
        prs, "Our Week: Three Moves", "teacher", draw,
        [
            "SAY:",
            "- This week we learn three moves for finding a missing number.",
            "- Today is the card with the blue border: we %s." % today,
            "- Whatever the move, we ask ourselves the same four questions.",
            "- Read them with me: Where is the box? What do I know? What undoes",
            "  it? Check it.",
            "",
            "DO:",
            "- Choral read the four questions. Point back to them in the I Do,",
            "  the We Do and Your Turn.",
            "",
            "CLICK 1 - the three moves, today's one highlighted.",
            "CLICK 2 - the four questions we ask ourselves.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done, so students see the week build.",
        ],
        prompt="Three ways to find a missing number. Today is the blue one.",
    )


def do_now(prs, title, questions, note_lines):
    """A two-item retrieval check on this week's earlier algebra, after the Daily
    Review, so the week's own content is spaced as well."""
    sl = review_slide(prs, "Do Now: " + title,
                      "From earlier this week. Write the box on your whiteboard.",
                      questions, note_lines, question_size=26, answer_size=24)
    F.textbox(sl, 0.60, 4.70, 12.20, 0.44, "Ask yourself:", size=18, bold=True,
              color=F.CHALK)
    AL.self_question_strip(sl, 0.60, 5.20, 12.20)
    return sl
