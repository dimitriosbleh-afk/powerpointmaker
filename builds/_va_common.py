"""
Term 4 Week 4, 2026 - Number: Vertical Algorithms (Year 3/4). This unit's own
content: the curriculum table, the weekly overview, the topic and resource names,
the advance organiser and the Do Now.

Everything that is the same for every CATCH unit lives in _catch_frames.py and
is re-exported here so the session modules can import from one place.

Four sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief. The thread is "line up the places, start at the ones, rename when
a place is too full or too short":

    Session 1  vertical addition with renaming           VC2M3N04, VC2M4N06
    Session 2  vertical subtraction with renaming        VC2M3N04, VC2M4N06,
               (check by adding - the inverse)           VC2M4A01
    Session 3  vertical multiplication, 2-digit x        VC2M3N05, VC2M4N06,
               1-digit: area model -> extended -> short  VC2M4N05, VC2M4A02
    Session 4  review and application: choose the        VC2M4N09, VC2M3N08
               operation, set it out, estimate to check

Level 2 (VC2M2N04-N06, VC2M2A03-A04) is the floor - Mild parts, enabling
scaffolds and every re-teach slide. Level 5 (VC2M5N02-N10, VC2M5A01-A02) is the
ceiling - the Extension slides and sheets only.
"""

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, ROOT, built, hinge, link_overview, reteach, review_slide,
    seq_fluency, vocab_card, vocab_title, you_do_extension, you_do_parts,
)
import _va_vis as VA

TERM_LINE = "Challenge     Week 4, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 4 - Number: Vertical Algorithms"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Add in Columns and Rename",
    2: "Subtract in Columns and Rename",
    3: "Multiply in Columns and Rename",
    4: "Market Day Project",
}

# Must match PRACTICE_NAME in builds/build_catch_vertical_resources.js.
PRACTICE_NAME = {
    1: "Session 1 Column Addition Practice",
    2: "Session 2 Column Subtraction Practice",
    3: "Session 3 Column Multiplication Practice",
    4: "Session 4 Market Day Planner",
}


def practice_link(session):
    """The Explore slide links to that session's practice sheet. Its questions
    are the first Your Turn slide's, with the columns drawn and room to work."""
    return "Resources/%s.pdf" % PRACTICE_NAME[session]


CURRICULUM = [
    ("Level 2", [
        "VC2M2N04: add and subtract one- and two-digit numbers, represent problems "
        "using number sentences and solve using part-part-whole reasoning and a "
        "variety of calculation strategies.",
        "VC2M2N05: multiply and divide by one-digit numbers using repeated "
        "addition, equal grouping, arrays and partitioning to support a variety of "
        "calculation strategies.",
        "VC2M2N06: use mathematical modelling to solve practical problems involving "
        "additive and multiplicative situations, including money transactions; "
        "represent situations and choose calculation strategies; interpret and "
        "communicate solutions in terms of the context.",
        "VC2M2A03: recall and demonstrate proficiency with multiplication facts for "
        "twos; extend and apply facts to develop the related division facts using "
        "doubling and halving.",
        "VC2M2A04: apply repetition in arithmetic operations, including "
        "multiplication as repeated addition and division as repeated subtraction.",
    ], [
        "I can add and subtract 2-digit numbers.",
        "I can use an array to multiply.",
        "I can say which operation a story needs.",
    ]),
    ("Level 3", [
        "VC2M3N04: add and subtract two- and three-digit numbers using place value "
        "to partition, rearrange and regroup numbers to assist in calculations "
        "without a calculator.",
        "VC2M3N05: multiply and divide one- and two-digit numbers, representing "
        "problems using number sentences, diagrams and arrays, and using a variety "
        "of calculation strategies.",
        "VC2M3N08: use mathematical modelling to solve practical problems involving "
        "additive and multiplicative situations, including financial contexts; "
        "formulate problems using number sentences and choose calculation "
        "strategies, using digital tools where appropriate; interpret and "
        "communicate solutions in terms of the situation.",
    ], [
        "I can add 3-digit numbers in columns and rename.",
        "I can subtract 3-digit numbers in columns and rename.",
        "I can split a 2-digit number to multiply.",
    ]),
    ("Level 4", [
        "VC2M4N05: solve problems involving multiplying or dividing natural numbers "
        "by multiples and powers of 10 without a calculator, using the "
        "multiplicative relationship between the place value of digits.",
        "VC2M4N06: develop efficient mental and written strategies and use "
        "appropriate digital tools for solving problems involving addition and "
        "subtraction, and multiplication and division where there is no "
        "remainder.",
        "VC2M4N09: use mathematical modelling to solve practical problems that "
        "involve additive and multiplicative situations, including financial "
        "contexts; formulate the problems using number sentences and choose "
        "efficient calculation strategies, using digital tools where appropriate; "
        "interpret and communicate solutions in terms of the situation.",
        "VC2M4N10: follow and create algorithms involving a sequence of steps and "
        "decisions that use addition or multiplication to generate sets of "
        "numbers; identify and describe any emerging patterns.",
        "VC2M4A01: find unknown values in numerical equations involving addition "
        "and subtraction, using the properties of numbers and operations.",
        "VC2M4A02: recall and demonstrate proficiency with multiplication facts up "
        "to 10 × 10 and related division facts, and explain the patterns in "
        "these; extend and apply facts to develop efficient mental and written "
        "strategies for computation with larger numbers without a calculator.",
    ], [
        "I can multiply a 2-digit number in columns and rename.",
        "I can check a subtraction by adding.",
        "I can choose the operation for a word problem.",
    ]),
    ("Level 5", [
        "VC2M5N02: express natural numbers as products of their factors, recognise "
        "multiples and determine if one number is divisible by another.",
        "VC2M5N06: solve problems involving multiplication of larger numbers by "
        "one- or two-digit numbers, choosing efficient mental and written "
        "calculation strategies and using digital tools where appropriate; check "
        "the reasonableness of answers.",
        "VC2M5N07: solve problems involving division, choosing efficient mental and "
        "written strategies and using digital tools where appropriate; interpret "
        "any remainder according to the context and express results as a whole "
        "number, decimal or fraction.",
        "VC2M5N08: check and explain the reasonableness of solutions to problems, "
        "including financial contexts using estimation strategies appropriate to "
        "the context.",
        "VC2M5N09: use mathematical modelling to solve practical problems involving "
        "additive and multiplicative situations, including simple financial "
        "planning contexts; formulate the problems, choosing operations and "
        "efficient mental and written calculation strategies, and using digital "
        "tools where appropriate; interpret and communicate solutions in terms of "
        "the situation.",
        "VC2M5N10: follow a mathematical algorithm involving branching and "
        "repetition (iteration); create and use algorithms involving a sequence "
        "of steps and decisions and digital tools to experiment with factors, "
        "multiples and divisibility; identify, interpret and describe emerging "
        "patterns.",
        "VC2M5A01: recognise and explain the connection between multiplication "
        "and division as inverse operations and use this to develop families of "
        "number facts.",
        "VC2M5A02: find unknown values in numerical equations involving "
        "multiplication and division using the properties of numbers and "
        "operations.",
    ], [
        "I can multiply a 3-digit number by a 1-digit number.",
        "I can estimate to check an answer is reasonable.",
        "I can divide and explain the remainder.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4"],
    ["DAILY REVIEW",
     "Algebra: find unknowns in equivalent number sentences (6 + 8 = □ + 10)",
     "Algebra: follow and create a multiplying pattern rule",
     "Place value: rename and regroup numbers (1574 = 15 hundreds, 7 tens, "
     "4 ones)",
     "Place value: why even numbers are divisible by 2 and odd numbers are not"],
    ["FLUENCY (PLC)", "Sequences: multiples of 8", "Sequences: multiples of 8",
     "Sequences: multiples of 9", "Sequences: multiples of 9"],
    ["LESSON FOCUS",
     "Add 3-digit numbers in columns: rename 10 ones as 1 ten and 10 tens as "
     "1 hundred",
     "Subtract 3-digit numbers in columns: rename 1 ten as 10 ones and 1 hundred "
     "as 10 tens; check by adding",
     "Multiply a 2-digit number by a 1-digit number: area model, then columns "
     "with renaming",
     "Market Day project: plan a stall - cost, takings and profit in columns, "
     "estimate to check"],
    ["RESOURCES", "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key",
     "Practice\nScaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Four sessions this week, all about working in columns.",
    "- We add, then subtract, then multiply, and each time we rename when a",
    "  place is too full or too short.",
    "",
    "DO:",
    "- Whiteboards and markers ready every session.",
    "- Sessions 1 and 2 need base-ten blocks (MAB), about one tub per pair.",
    "- Session 3 needs counters or grid paper for arrays.",
    "",
    "TEACHER NOTES:",
    "Some students may remember the written method from Term 3; if it feels new,",
    "that is okay - every step is modelled again with blocks first.",
    "Say rename all week, never carry or borrow. The digit does not travel - ten",
    "of one unit become one of the next.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "Every session has four sheets in the Resources folder: a Practice sheet",
    "(the same questions as the first Your Turn slide, with columns drawn), an",
    "Enabling Scaffold, an Extension and an Answer Key. Your Turn works without",
    "printing.",
    "",
    "DECISION POINTS each session: Hinge 1 (before the We Do), Hinge 2 (before",
    "Your Turn) and the Exit Ticket (before the next session).",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week, Levels 2 to 5.",
    "Row 2 is the content descriptor. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those two carry",
    "the I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Mild sets, the enabling scaffolds and every",
    "re-teach slide are pitched there.",
    "Level 5 is the ceiling: larger numbers, estimating to check, and division",
    "with remainders appear only on the Extension slides and sheets.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Daily Review and Fluency keep the same shape all week so the routine is",
    "predictable; only the lesson focus changes.",
    "Session 1 is the foundation: line up the places and rename 10 ones as 1 ten.",
    "Session 2 runs the rename the other way. Session 3 is the biggest step -",
    "renaming tens in multiplication. Session 4 is a Market Day project that",
    "applies all three moves.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES, desc_size=7,
                       col_weights=[0.85, 0.70, 1.15, 1.30])
    F.overview_slide(prs, WEEKLY_OVERVIEW, 4, OVERVIEW_NOTES,
                     focus_row_height=1.25)


def session(prs, cfg):
    """Add this unit's practice-sheet link and the sequence fluency, then run
    the shared assembler."""
    return F.session(prs, dict(cfg, practice_href=practice_link(cfg["session"]),
                               fluency_fn=seq_fluency))


# --------------------------------------------------------------------------------------
# Advance organiser and Do Now
# --------------------------------------------------------------------------------------

ORGANISER_STATES = {
    1: ["now", "next", "next"],
    2: ["done", "now", "next"],
    3: ["done", "done", "now"],
    4: ["done", "done", "done"],
}

TODAY = {
    1: "add, and rename 10 ones as 1 ten",
    2: "subtract, and rename 1 ten as 10 ones",
    3: "multiply, and rename ones as tens",
    4: "use all three moves to plan a Market Day stall",
}


def organiser(prs, session):
    def draw(sl):
        return [
            [s for card in VA.move_cards(sl, ORGANISER_STATES[session]) for s in card],
            F.capture(sl, lambda: VA.routine_strip(sl, 0.70, 5.90, 11.94)),
        ]

    return built(
        prs, "Our Week: Three Column Moves", "teacher", draw,
        [
            "SAY:",
            ("- This week we learn three column moves." if session < 4 else
             "- This week we learned three column moves."),
            ("- Today is the card with the blue border: we %s." % TODAY[session]
             if session < 4 else
             "- Every card is done. Today we %s." % TODAY[session]),
            "- Whatever the move, we ask ourselves the same four questions.",
            "- Read them with me, on three. Line up. Ones first. Rename? Check it.",
            "",
            "DO:",
            "- Choral read the four questions. Point back to them in the I Do,",
            "  the We Do and Your Turn.",
            "",
            ("CLICK 1 - the three moves, today's one highlighted." if session < 4
             else "CLICK 1 - the three moves, all three done."),
            "CLICK 2 - the four questions we ask ourselves.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done, so students see the week build.",
        ],
        prompt=("Three ways to work in columns. Today is the blue one."
                if session < 4 else "Three ways to work in columns. Which one fits?"),
    )


def do_now(prs, title, questions, note_lines):
    """A short retrieval check on this week's earlier column work, after the Daily
    Review, so the week's own content is spaced as well."""
    sl = review_slide(prs, "Do Now: " + title,
                      "From earlier this week. Set it out in columns on your "
                      "whiteboard.",
                      questions, ["OPTIONAL: skip this Do Now if the Daily Review ran "
                                  "past 5 minutes.", ""] + note_lines,
                      question_size=26, answer_size=24)
    F.optional_icon(sl, 10.80, 0.18, 1.05)
    F.textbox(sl, 0.60, 4.70, 12.20, 0.44, "Ask yourself:", size=18, bold=True,
              color=F.CHALK)
    VA.routine_strip(sl, 0.60, 5.20, 12.20)
    return sl
