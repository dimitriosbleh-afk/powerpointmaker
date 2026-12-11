"""
EXAMPLE WEEK - Term 4 Week 9 Chance and Data rebuilt to the December 2026
CATCH rules, so the team can decide whether to use them next year.

The delivered Week 9 unit (`_cd_*`, output/CATCH_Term4_Week9_Chance_and_Data)
is left untouched. This module reuses its content and changes only what the
new rules change:

    - five sessions; Session 5 is the review / application lesson
    - fluency fixed by session: 1 addition, 2 subtraction, 3 multiplication,
      4 division, 5 timed quick facts (Week 9 is odd: addition and
      subtraction facts)
    - Your Turn is ONE slide (Enabler, Core, Extension) - `you_do_one_slide`
    - sheets by strand (Statistics and Probability): Enabling Scaffold, Core
      Worksheet, Reading Prompt where needed, Extension, Answer Key
    - Our Week shown every session
"""

import _catch_frames as F
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

import _cd_vis as CD
from _catch_lib import BLUE, CHALK, GREEN, add_shape, capture, textbox
from _cd_common import (  # noqa: F401  (the session modules import these)
    CURRICULUM, bus_fluency, built, do_now, hinge, mult_fluency, question_strip,
    reteach, review_slide, vocab_card,
)

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week, Levels 2 to 5,",
    "pasted from the weekly brief. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those carry the",
    "I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Enabler on Your Turn, the enabling scaffolds and",
    "every re-teach slide are pitched there.",
    "Simple fair-game judgements on a spinner (Sessions 4 and 5) are VC2M4P02:",
    "relationships between outcomes in games.",
    "Level 5 is the ceiling: equally likely outcomes, relative frequency",
    "(3 out of 10), the mode, survey bias and proving a dice game fair by",
    "listing every outcome appear only in the Extensions.",
    "VC2M5ST02 (line graphs) was briefed but no session is built on it - the",
    "week's data is categorical, not change over time.",
]

TERM_LINE = "Challenge     Week 9, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 5 - Chance and Data (example week)"

TOPIC = {
    1: "How Likely Is It?",
    2: "Chance Experiments",
    3: "Show the Data",
    4: "Our Class Investigation",
    5: "Fete Day Problems",
}

# Sessions whose questions need the information on a half-page Reading Prompt.
READING_PROMPT = {3, 5}



def resource_links(session):
    extra = [("Core Worksheet", "Resources/Session %d Core Worksheet.pdf" % session)]
    if session in READING_PROMPT:
        extra.append(("Reading Prompt",
                      "Resources/Session %d Reading Prompt.pdf" % session))
    extra += [("Extension", "Resources/Session %d Extension.pdf" % session),
              ("Answer Key", "Resources/Session %d Answer Key.pdf" % session)]
    return "Resources/Session %d Enabling Scaffold.pdf" % session, extra


def sheet_list(session):
    names = ["Scaffold", "Core Worksheet"]
    if session in READING_PROMPT:
        names.append("Reading Prompt")
    return "\n".join(names + ["Extension", "Answer Key"])


WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4", "Session 5"],
    ["DAILY REVIEW",
     "Money: change using part-part-whole",
     "Time: to the minute and duration",
     "Fractions: sharing equally (1/3, 1/5)",
     "1/4 m = 0.25 m = 25 cm",
     "Rounding to the nearest 10 and 100"],
    ["FLUENCY (fixed)",
     "Addition: 3-digit, renaming",
     "Subtraction: 3-digit, renaming",
     "Multiplication: 2-digit x 1-digit",
     "Division: short division",
     "Quick facts (timed, 30): + and - facts"],
    ["LESSON FOCUS",
     "How likely is it? Chance words; order events",
     "Chance experiments: tally, tables, variation; independent and dependent",
     "Show the data: column graphs and many-to-one pictographs",
     "A class statistical investigation",
     "Review and apply: fete day problems"],
    ["RESOURCES"] + [sheet_list(n) for n in range(1, 6)],
]

TITLE_NOTES = [
    "SAY:",
    "- Five sessions this week, all about chance and data.",
    "- How likely is something? What happens when we try it lots of times?",
    "  How do we show what we found?",
    "",
    "DO:",
    "- Whiteboards and grid books every session.",
    "- Session 2 needs a coin for each pair and a 4-colour spinner or dice.",
    "- Session 5 needs a timer for quick facts.",
    "",
    "TEACHER NOTES:",
    "EXAMPLE WEEK: the Term 4 Week 9 unit rebuilt to the new CATCH rules",
    "(fixed fluency days, one-slide Your Turn, sheets by strand).",
    "Session 1 teaches the chance words, Session 2 runs chance experiments,",
    "Session 3 turns tables into graphs, Session 4 runs a class investigation",
    "and Session 5 reviews the week through problem solving.",
    "Fluency is fixed by session: addition, subtraction, multiplication,",
    "division, then timed quick facts. Say rename all week, never carry.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each one.",
    "Sheets in the Resources folder: every session has an Enabling Scaffold,",
    "a Core Worksheet, an Extension and an Answer Key. Sessions 3 and 5 also",
    "have a half-page Reading Prompt. Your Turn still runs off the slide and",
    "the grid book - printing is optional.",
    "",
    "DECISION POINTS each session: Hinge 1 (before the We Do), Hinge 2 (before",
    "Your Turn) and the Exit Ticket (before the next session).",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Fluency is the same every week by session number: Session 1 addition,",
    "2 subtraction, 3 multiplication, 4 division, 5 timed quick facts (odd",
    "weeks addition and subtraction facts, even weeks multiplication facts).",
    "Session 1 is the foundation: the chance words. Session 2 tests chance with",
    "real experiments and tables. Session 3 shows the data - the many-to-one",
    "pictograph is the hardest move of the week. Session 4 runs a class",
    "investigation. Session 5 reviews the week through fete day problems.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES, desc_size=7,
                       col_weights=[0.80, 1.20, 1.25, 1.25])
    F.overview_slide(prs, WEEKLY_OVERVIEW, 5, OVERVIEW_NOTES,
                     focus_row_height=1.25)


# --------------------------------------------------------------------------------------
# Our Week - one card per session, today's marked, shown every session
# --------------------------------------------------------------------------------------

CARDS = [("Chance words", 1), ("Experiments", 2), ("Show the data", 3),
         ("Investigate", 4), ("Fete problems", 5)]

TODAY = {
    1: "chance words: how likely is it?",
    2: "chance experiments: try it lots of times and record it",
    3: "show the data in column graphs and pictographs",
    4: "run our own class investigation",
    5: "choose the right tool to solve fete day problems",
}


def _picture(sl, index, x, y):
    if index == 0:
        parts = CD.chance_line(sl, x + 0.30, y + 0.55, 1.55,
                               words=["impossible", "certain"], size=9,
                               chip_w=0.80, chip_h=0.30, ends=False)
        return CD.chance_shapes(parts, ["impossible", "certain"])
    if index == 1:
        return (CD.spinner(sl, x + 0.55, y + 0.55, 0.42,
                           ["red", "blue", "yellow", "green"], labels=False)
                + CD.tally(sl, x + 1.15, y + 0.38, 6, h=0.36))
    if index == 2:
        g = CD.column_graph(sl, x - 0.25, y - 0.05, 2.35, 1.30, ["", "", ""],
                            [3, 5, 2], 6, 2, y_label=None, size=8, gridlines=False)
        return g["frame"] + [s for bar in g["bars"] for s in bar]
    if index == 3:
        return (CD.card(sl, x + 0.05, y + 0.05, 1.90, 0.46, "Favourite sport?",
                        size=12)
                + CD.tally(sl, x + 0.45, y + 0.70, 7, h=0.36))
    return (CD.spinner(sl, x + 0.50, y + 0.55, 0.40, ["red", "red", "red", "blue"],
                       labels=False)
            + CD.bag(sl, x + 1.05, y + 0.15, 0.90, 0.80,
                     [("red", 3), ("yellow", 1)]))


def organiser_cards(sl, session, y=2.05, h=3.55):
    made = []
    for index, (title, number) in enumerate(CARDS):
        state = ("done" if number < session else
                 "now" if number == session else "next")
        x = 0.55 + index * 2.48
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, 2.30, h)
        box.fill.solid()
        box.fill.fore_color.rgb = (CD.PALE_BLUE if state != "next" else
                                   CD.RGBColor(0xEE, 0xEE, 0xEE))
        box.line.color.rgb = BLUE if state == "now" else CD.GREY
        box.line.width = Pt(3.0 if state == "now" else 1.25)
        made.append(box)
        made.append(textbox(sl, x + 0.06, y + 0.10, 2.18, 0.70, title, size=18,
                            bold=True, color=CHALK if state != "next" else CD.GREY,
                            align=PP_ALIGN.CENTER))
        made += _picture(sl, index, x + 0.15, y + 0.95)
        tag = {"done": "Done", "now": "Today",
               "next": "Session %d" % number}[state]
        made.append(textbox(sl, x + 0.06, y + h - 0.50, 2.18, 0.40, tag, size=16,
                            bold=True, color={"done": GREEN, "now": BLUE,
                                              "next": CD.GREY}[state],
                            align=PP_ALIGN.CENTER))
    return made


def organiser(prs, session):
    def draw(sl):
        return [capture(sl, lambda: organiser_cards(sl, session)),
                capture(sl, lambda: question_strip(sl, 0.55, 5.90, 12.20))]

    return built(
        prs, "Our Week: Chance and Data", "teacher", draw,
        [
            "SAY:",
            "- This week has five sessions about chance and data.",
            "- Today is the card with the blue border: %s." % TODAY[session],
            "- Whatever we do, we ask the same five questions.",
            "- Read them with me. Everyone, together, on three.",
            "",
            "DO:",
            "- Choral read the five questions. Point back to them in the I Do, the",
            "  We Do and Your Turn.",
            "",
            "CLICK 1 - the five sessions, today's one highlighted.",
            "CLICK 2 - the five questions we ask every time.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done, so students see the week build.",
        ],
        prompt="Five sessions this week. Today is the blue one.",
    )


def quick_facts_fluency(prs, divider_focus, model, turn, practice):
    """Session 5's one timed slide, in the session assembler's call shape
    (model carries the slide; turn and practice are unused)."""
    F.quick_facts_fluency(prs, divider_focus, **model)


FLUENCY_FN = {
    1: F.add_fluency,
    2: F.fluency,
    3: mult_fluency,
    4: bus_fluency,
    5: quick_facts_fluency,
}


def explore_notes(session):
    lines = [
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the one slide and the grid book. Printing is",
        "  optional.",
        "- Enabling Scaffold (two to a page): the Mild questions with the model",
        "  drawn; it finishes on a Core-style question so students can move on.",
        "- Core Worksheet: the Core questions from the slide with room to work",
        "  and the models drawn.",
    ]
    if session in READING_PROMPT:
        lines += ["- Reading Prompt (two to a page): the data the questions use,",
                  "  for students who struggle to read it off the board."]
    lines += ["- Extension (two to a page) for early finishers. Click the links",
              "  to open them."]
    return lines


def session(prs, cfg):
    href, extra = resource_links(cfg["session"])
    return F.session(prs, dict(cfg, practice_href=href, explore_links=extra,
                               explore_label="Enabling Scaffold",
                               explore_notes=explore_notes(cfg["session"]),
                               fluency_fn=FLUENCY_FN[cfg["session"]]))


def swap_lines(lines, old, new):
    """Replace the run of note lines `old` (exact) with `new`."""
    out = list(lines)
    i = out.index(old[0])
    assert out[i:i + len(old)] == old, old
    out[i:i + len(old)] = new
    return out
