"""
Term 4 Week 9, 2026 - Statistics and Probability: Chance and Data (Year 3/4).
This unit's own content: the curriculum table, the weekly overview, the topic
and resource names, the advance organiser, the Do Now and the two fluency
routines.

Four sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief (the sequence was confirmed by the teacher before building):

    Session 1  the language of chance: impossible, unlikely,   VC2M3P01,
               likely, certain; order events by likelihood     VC2M4P01
    Session 2  chance experiments: list outcomes, tally,       VC2M3P02,
               frequency tables, variation; independent and    VC2M4P02,
               dependent events                                VC2M4P01,
                                                               VC2M3ST01
    Session 3  show the data: column graphs and many-to-one    VC2M3ST02,
               pictographs, read the key, interpret            VC2M4ST01,
                                                               VC2M4ST02
    Session 4  review and application: a class statistical    VC2M3ST03,
               investigation, with a chance judgement          VC2M4ST03

Level 2 (VC2M2ST01-02) is the floor - Part 1 of Your Turn, the enabling
scaffolds and every re-teach slide. Level 5 (VC2M5ST01-03, VC2M5P01-02) is the
ceiling - the Extension slide and sheet only.

Fluency: vertical multiplication with the magic zero (Sessions 1-2) and the bus
stop (short division) with and without remainders (Sessions 3-4).
"""

from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, ROOT, built, link_overview, reteach, review_slide,
    vocab_card, vocab_title, you_do_extension, you_do_parts,
)
from _catch_lib import (
    BLUE, CHALK, GREEN, add_shape, capture, division_slide, divider_fluency,
    fluency_practice_slide, textbox,
)
import _cd_vis as CD


def hinge(prs, question, prompt, draw, misc_heading, misc_body, note_lines,
          **kw):
    """The shared hinge frame, with this unit's CLICK lines moved to the end of
    the notes so they sit next to the misconception click the frame appends."""
    clicks = [line for line in note_lines if line.startswith("CLICK ")]
    rest = [line for line in note_lines if not line.startswith("CLICK ")]
    tidy = []
    for line in rest:
        if line == "" and tidy and tidy[-1] == "":
            continue
        tidy.append(line)
    while tidy and tidy[-1] == "":
        tidy.pop()
    return F.hinge(prs, question, prompt, draw, misc_heading, misc_body,
                   tidy + [""] + clicks, **kw)


TERM_LINE = "Challenge     Week 9, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 4 - Chance and Data"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "How Likely Is It?",
    2: "Chance Experiments",
    3: "Show the Data",
    4: "Our Class Investigation",
}


def resource_links(session):
    """The Explore slide links to that session's printed sheets. There is no
    practice sheet this week: Your Turn runs off the slides and the grid
    book."""
    return ("Resources/Session %d Enabling Scaffold.pdf" % session,
            [("Extension", "Resources/Session %d Extension.pdf" % session),
             ("Answer Key", "Resources/Session %d Answer Key.pdf" % session)])


CURRICULUM = [
    ("Level 2", [
        "VC2M2ST01: acquire data for categorical variables through surveys, "
        "observation, experiment and using digital tools; sort data into relevant "
        "categories and display data using lists and tables",
        "VC2M2ST02: create different graphical representations of data using "
        "software where appropriate; compare the different representations, and "
        "identify and describe common and distinctive features in response to "
        "questions",
    ], [
        "I can sort data into categories and count each one.",
        "I can read a picture graph where one picture is one.",
        "I can say which display is easier to read.",
    ]),
    ("Level 3", [
        "VC2M3ST01: acquire data for categorical and discrete numerical variables "
        "to address a question of interest or purpose by observing, collecting and "
        "accessing data sets; record the data using appropriate methods, including "
        "frequency tables and spreadsheets",
        "VC2M3ST02: create and compare different graphical representations of data "
        "sets, including using software where appropriate; interpret the data in "
        "terms of the context",
        "VC2M3ST03: conduct guided statistical investigations involving the "
        "collection, representation and interpretation of data for categorical and "
        "discrete numerical variables with respect to questions of interest",
        "VC2M3P01: identify practical activities and everyday events that involve "
        "chance, and describe possible outcomes and events as 'likely' or "
        "'unlikely' and identify some events as 'certain' or 'impossible', "
        "explaining reasoning",
        "VC2M3P02: conduct repeated chance experiments; identify and describe "
        "possible outcomes, record the results, and recognise and discuss the "
        "variation",
    ], [
        "I can use impossible, unlikely, likely and certain.",
        "I can tally results in a frequency table.",
        "I can draw a column graph and say what it shows.",
    ]),
    ("Level 4", [
        "VC2M4ST01: acquire data for categorical and discrete numerical variables "
        "to address a question of interest or purpose using digital tools; "
        "represent data using many-to-one pictographs, column graphs and other "
        "displays or visualisations; interpret and discuss the information that "
        "has been created",
        "VC2M4ST02: analyse the effectiveness of different displays or "
        "visualisations in illustrating and comparing data distributions, then "
        "discuss the shape of distributions and the variation in the data",
        "VC2M4ST03: conduct statistical investigations, collecting data through "
        "survey responses and other methods; record and display data using digital "
        "tools; interpret the data and communicate the results",
        "VC2M4P01: describe possible everyday events and the possible outcomes of "
        "chance experiments and order outcomes or events based on their likelihood "
        "of occurring; identify independent or dependent events",
        "VC2M4P02: conduct repeated chance experiments to observe relationships "
        "between outcomes in games and other chance situations, and identify and "
        "describe the variation in results",
    ], [
        "I can order events from least to most likely.",
        "I can tell independent and dependent events apart.",
        "I can read a pictograph key where one picture is many.",
    ]),
    ("Level 5", [
        "VC2M5ST01: acquire, validate and represent data for nominal and ordinal "
        "categorical and discrete numerical variables to address a question of "
        "interest or purpose using software including spreadsheets; discuss and "
        "report on data distributions in terms of highest frequency (mode) and "
        "shape, in the context of the data",
        "VC2M5ST02: interpret line graphs representing change over time; discuss "
        "the relationships that are represented and conclusions that can be made",
        "VC2M5ST03: plan and conduct statistical investigations by posing "
        "questions or identifying a problem and collecting relevant data; choose "
        "appropriate displays and interpret the data; communicate findings within "
        "the context of the investigation",
        "VC2M5P01: list the possible outcomes of chance experiments involving "
        "equally likely outcomes and compare to those that are not equally likely",
        "VC2M5P02: conduct repeated chance experiments, including those with and "
        "without equally likely outcomes, and observe and record the results; use "
        "frequency to compare outcomes and estimate their likelihoods",
    ], [
        "I can tell if outcomes are equally likely.",
        "I can find the mode of a data set.",
        "I can say if a game is fair and prove it.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4"],
    ["DAILY REVIEW",
     "Money: calculate change using part-part-whole",
     "Time: read time to the minute and find duration",
     "Fractions: sharing equally is dividing (1/3, 1/5)",
     "Fractions and decimals: 1/4 m = 0.25 m = 25 cm"],
    ["FLUENCY (PLC)",
     "Vertical multiplication: 1-digit x 2-digit and 2-digit x 2-digit (magic zero)",
     "Vertical multiplication: 1-digit x 2-digit and 2-digit x 2-digit (magic zero)",
     "Division: bus stop strategy with and without remainders",
     "Division: bus stop strategy with and without remainders"],
    ["LESSON FOCUS",
     "How likely is it? Impossible, unlikely, likely, certain; order events",
     "Chance experiments: tally, frequency tables, variation; independent and "
     "dependent events",
     "Show the data: column graphs and many-to-one pictographs",
     "Review and apply: a class statistical investigation with a chance question"],
    ["RESOURCES", "Scaffold\nExtension\nAnswer Key", "Scaffold\nExtension\nAnswer Key",
     "Scaffold\nExtension\nAnswer Key", "Scaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Four sessions this week, all about chance and data.",
    "- How likely is something? What happens when we try it lots of times?",
    "  How do we show what we found?",
    "",
    "DO:",
    "- Whiteboards and grid books every session.",
    "- Session 2 needs a coin for each pair and a 4-colour spinner or dice.",
    "",
    "TEACHER NOTES:",
    "Session 1 teaches the chance words, Session 2 runs chance experiments and",
    "records them in frequency tables, Session 3 turns tables into column",
    "graphs and pictographs, and Session 4 puts the whole cycle together in a",
    "class investigation.",
    "Fluency: vertical multiplication (Sessions 1 and 2), then the bus stop",
    "(Sessions 3 and 4). Say rename all week, never carry.",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each one.",
    "Every session has three sheets in the Resources folder: an Enabling",
    "Scaffold and an Extension (both two to a page) and an Answer Key. Your Turn",
    "runs off the slides and the grid book - there is no practice sheet to print.",
    "",
    "DECISION POINTS each session: Hinge 1 (before the We Do), Hinge 2 (before",
    "Your Turn) and the Exit Ticket (before the next session).",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week, Levels 2 to 5,",
    "pasted from the weekly brief. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those carry the",
    "I Do, We Do and hinge questions.",
    "Level 2 is the floor: Part 1 of Your Turn, the enabling scaffolds and every",
    "re-teach slide are pitched there.",
    "Level 5 is the ceiling: equally likely outcomes, relative frequency",
    "(3 out of 10), the mode, survey bias and fair games appear only on the",
    "Extension slides and sheets.",
    "VC2M5ST02 (line graphs) was briefed but no session is built on it - the",
    "week's data is categorical, not change over time.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Daily Review and Fluency keep the same shape all week; only the lesson",
    "focus changes.",
    "Session 1 is the foundation: the chance words. Session 2 tests chance with",
    "real experiments and tables. Session 3 shows the data - the many-to-one",
    "pictograph is the hardest move of the week. Session 4 pulls it all",
    "together in an investigation.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES, desc_size=7,
                       col_weights=[0.80, 1.20, 1.25, 1.25])
    F.overview_slide(prs, WEEKLY_OVERVIEW, 4, OVERVIEW_NOTES,
                     focus_row_height=1.25)


# --------------------------------------------------------------------------------------
# Number Fluency routines
# --------------------------------------------------------------------------------------

MULT_FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Vertical multiplication, set out in place-value",
    "  columns.",
    "- Ones first. When the ones make 10 or more we RENAME: 10 ones become",
    "  1 ten, and we write the 1 above the tens.",
    "- Multiplying by a tens digit? Put the magic zero in the ones first.",
    "",
    "DO:",
    "- Fluency books open. Whiteboards out for the second slide.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry. The magic zero is there because the tens digit is",
    "really tens: 36 x 20 is 36 x 2 x 10.",
]

BUS_FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. The bus stop: three digits shared by one digit.",
    "- Set it out under the bus stop with H, T and O over the number.",
    "- When a column has some left over we RENAME it into the next column.",
    "- 1 hundred becomes 10 tens. 1 ten becomes 10 ones.",
    "- Some left at the very end? That is the remainder. Write r and the number.",
    "",
    "DO:",
    "- Fluency books open. Whiteboards out for the second slide.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry. The digit does not move - it changes unit.",
    "A remainder is always smaller than the number we share by.",
]


def mult_fluency(prs, divider_focus, model, turn, practice):
    divider_fluency(prs, divider_focus, MULT_FLUENCY_NOTE)
    CD.mult_slide(prs, **model)
    CD.mult_slide(prs, **turn)
    CD.mult_practice_slide(prs, **practice)


def bus_fluency(prs, divider_focus, model, turn, practice):
    divider_fluency(prs, divider_focus, BUS_FLUENCY_NOTE)
    division_slide(prs, **model)
    division_slide(prs, **turn)
    fluency_practice_slide(prs, dense=True, **practice)


def session(prs, cfg):
    """Link the Explore slide to this session's sheets and pick the fluency
    routine, then run the shared assembler."""
    href, extra = resource_links(cfg["session"])
    fluency_fn = mult_fluency if cfg["session"] <= 2 else bus_fluency
    return F.session(prs, dict(cfg, practice_href=href, explore_links=extra,
                               explore_label="Enabling Scaffold",
                               fluency_fn=fluency_fn))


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
    1: "chance words: how likely is it?",
    2: "chance experiments: try it lots of times and record it",
    3: "show the data in column graphs and pictographs",
    4: "use everything in our own class investigation",
}

CARDS = [
    ("Chance words", "Session 1"),
    ("Chance experiments", "Session 2"),
    ("Show the data", "Session 3"),
]

QUESTIONS = ["What could happen?", "How likely is it?", "What did we get?",
             "How can we show it?", "What does it tell us?"]
Q_FILL = (CD.TEAL, CD.ORANGE, BLUE, CD.PURPLE, GREEN)


def question_strip(sl, x, y, w, h=0.58, size=16, gap=0.12):
    """The five questions students ask themselves all week."""
    chip_w = (w - gap * 4) / 5.0
    made = []
    for index, text in enumerate(QUESTIONS):
        cx = x + index * (chip_w + gap)
        made.append(CD._rect(sl, cx, y, chip_w, h, Q_FILL[index], line=None,
                             kind=MSO_SHAPE.ROUNDED_RECTANGLE))
        made.append(textbox(sl, cx + 0.04, y, chip_w - 0.08, h, text, size=size,
                            bold=True, color=CD.WHITE, align=PP_ALIGN.CENTER,
                            anchor=CD.MSO_ANCHOR.MIDDLE))
    return made


def _card_picture(sl, index, x, y, live):
    if index == 0:
        parts = CD.chance_line(sl, x + 0.45, y + 0.55, 2.20,
                               words=["impossible", "certain"], size=11,
                               chip_w=1.05, chip_h=0.34, ends=False)
        made = CD.chance_shapes(parts, ["impossible", "certain"])
        made.append(textbox(sl, x, y + 1.20, 3.10, 0.60,
                            ["unlikely  |  likely", "in between"], size=13,
                            bold=True, color=CHALK, align=PP_ALIGN.CENTER))
        return made
    if index == 1:
        made = CD.spinner(sl, x + 0.90, y + 0.62, 0.58, ["red", "blue", "yellow",
                                                         "green"], labels=False,
                          pointer=40)
        made += CD.tally(sl, x + 1.75, y + 0.40, 7, h=0.42)
        return made
    parts = CD.column_graph(sl, x + 0.10, y - 0.02, 2.95, 1.42, ["", "", ""],
                            [3, 5, 2], 6, 2, y_label=None, size=9,
                            gridlines=False)
    return parts["frame"] + [s for bar in parts["bars"] for s in bar]


def organiser_cards(sl, states, y=2.05, h=3.55):
    out = []
    for index, ((title, when), state) in enumerate(zip(CARDS, states)):
        x = 0.70 + index * 4.07
        before = set(s.shape_id for s in sl.shapes)
        live = state != "next"
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, 3.80, h)
        box.fill.solid()
        box.fill.fore_color.rgb = (CD.PALE_BLUE if live else
                                   CD.RGBColor(0xEE, 0xEE, 0xEE))
        box.line.color.rgb = BLUE if state == "now" else CD.GREY
        box.line.width = Pt(3.0 if state == "now" else 1.25)
        textbox(sl, x + 0.10, y + 0.10, 3.60, 0.46, title, size=21, bold=True,
                color=CHALK if live else CD.GREY, align=PP_ALIGN.CENTER)
        _card_picture(sl, index, x + 0.35, y + 0.85, live)
        tag = {"done": "Done", "now": "Today", "next": "Coming: " + when}[state]
        textbox(sl, x + 0.10, y + h - 0.50, 3.60, 0.40, tag, size=16, bold=True,
                color={"done": GREEN, "now": BLUE, "next": CD.GREY}[state],
                align=PP_ALIGN.CENTER)
        out.append([s for s in sl.shapes if s.shape_id not in before])
    return out


def organiser(prs, session):
    def draw(sl):
        return [
            [s for card in organiser_cards(sl, ORGANISER_STATES[session]) for s in card],
            capture(sl, lambda: question_strip(sl, 0.70, 5.90, 11.94)),
        ]

    return built(
        prs, "Our Week: Chance and Data", "teacher", draw,
        [
            "SAY:",
            ("- This week has three big ideas about chance and data." if session < 4
             else "- This week we learned three big ideas about chance and data."),
            ("- Today is the card with the blue border: %s" % TODAY[session]
             if session < 4 else
             "- Every card is done. Today we %s." % TODAY[session]),
            "- Whatever we do, we ask the same five questions.",
            "- Read them with me. Everyone, together, on three.",
            "",
            "DO:",
            "- Choral read the five questions. Point back to them in the I Do, the",
            "  We Do and Your Turn.",
            "",
            ("CLICK 1 - the three big ideas, today's one highlighted."
             if session < 4 else "CLICK 1 - the three big ideas, all done."),
            "CLICK 2 - the five questions we ask every time.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done, so students see the week build.",
        ],
        prompt=("Three big ideas this week. Today is the blue one."
                if session < 4 else "Three big ideas. Today we use all of them."),
    )


def do_now(prs, title, questions, note_lines):
    """A short retrieval check on this week's earlier sessions, after the Daily
    Review, so the week's own content is spaced as well."""
    sl = review_slide(prs, "Do Now: " + title,
                      "From earlier this week. Answer on your whiteboard.",
                      questions, ["OPTIONAL: skip this Do Now if the Daily Review ran "
                                  "past 5 minutes.", ""] + note_lines,
                      question_size=20, answer_size=21)
    F.optional_icon(sl, 10.80, 0.18, 1.05)
    return sl
