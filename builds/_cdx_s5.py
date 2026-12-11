"""
EXAMPLE WEEK Session 5 - Review: Fete Day Problems (Year 3/4).

The last session of the week is review / open-ended / application: no new
content. The I Do, We Do and hinges revisit the moves students wobbled on this
week, set inside one real-world context (a school fete):

    I Do     read, choose the tool, answer - ordering a lucky dip (S1)
    Hinge 1  reading a column graph between gridlines, scale of 4 (S3 wobble)
    We Do 1  dependent and independent picks from the lucky dip (S2)
    We Do 2  is the two-coin game fair? list outcomes, then variation (S2, S4)
    Hinge 2  which spinner game is fair? (S1 extension, S4)
    Your Turn  application: the student chooses the tool

Core: VC2M3P01, VC2M4P01, VC2M4P02, VC2M3ST02, VC2M4ST01.
Floor: VC2M2ST01 (read a table of counts). Ceiling: VC2M5P01 (dice totals are
not equally likely), VC2M5P02 (estimate from frequency).

Fluency: Session 5 is always the timed 30-question quick facts; Week 9 is an
odd week, so addition and subtraction facts.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, textbox
from _catch_frames import you_do_one_slide
import _frac_vis as V
import _cd_vis as CD
from _cd_vis import ring
from _cdx_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
)


# ======================================================================================
# Daily Review - rounding to the nearest 10 and 100
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Rounding",
        "Round each number. Answer on your whiteboard.",
        [
            {"q": "Round 47 to the nearest 10.", "a": "50"},
            {"q": "Round 263 to the nearest 10.", "a": "260"},
            {"q": "Round 451 to the nearest 100.", "a": "500"},
            {"q": "Round 745 to the nearest 10.", "a": "750 (5 rounds up)"},
        ],
        [
            "SAY:",
            "- Daily Review. Rounding to the nearest 10 and the nearest 100.",
            "- Find the two tens, or hundreds, it sits between. Which one is it",
            "  closer to?",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "- Sketch a quick number line for anyone stuck: 40 ... 47 ... 50.",
            "",
            "CLICK 1 - 50.",
            "CLICK 2 - 260.",
            "CLICK 3 - 500.",
            "CLICK 4 - 750: a 5 in the ones rounds up.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of rounding (Week 8). Keep it brisk - about 4",
            "minutes.",
            "",
            "WATCH FOR:",
            "- 451 rounded to 400 by looking at the ones digit. Ask: which place",
            "  are we rounding to? Look one place to the right of it.",
        ],
        question_size=24,
        answer_size=26,
    )


def do_now_1(prs):
    return do_now(
        prs, "Keys and Spinners",
        [
            {"q": "Key: 1 picture = 2. Ava drew 9 pictures for 9 votes. Fix it.",
             "a": "4 and a half pictures"},
            {"q": "Spinner: 3 red parts, 1 blue. Order red, blue, green, least "
                  "likely first.",
             "a": "green, blue, red"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - 4 and a half. Ava drew one picture per vote and did not",
            "  read the key: 2, 4, 6, 8, then half is 9.",
            "CLICK 2 - green (impossible), blue (unlikely), red (likely).",
            "",
            "TEACHER NOTES:",
            "Item 1 is the error from the Session 4 exit ticket. Item 2 is",
            "Session 4 exit Question 2 - sit with those students.",
        ])


# ======================================================================================
# Number Fluency - timed quick facts (odd week: addition and subtraction facts)
# ======================================================================================

FLUENCY_FOCUS = "Speedy Number Facts"

QUICK_FACTS = [
    # friends of 10 and 20
    ("7 + 3", "10"), ("6 + 4", "10"), ("2 + 8", "10"), ("10 - 4", "6"),
    ("10 - 7", "3"), ("13 + 7", "20"), ("15 + 5", "20"), ("20 - 6", "14"),
    ("20 - 12", "8"), ("11 + 9", "20"),
    # doubles
    ("6 + 6", "12"), ("8 + 8", "16"), ("7 + 7", "14"), ("9 + 9", "18"),
    ("15 + 15", "30"), ("25 + 25", "50"), ("16 - 8", "8"), ("14 - 7", "7"),
    ("18 - 9", "9"), ("12 + 12", "24"),
    # repeated addition, then mixed
    ("2 + 2 + 2", "6"), ("5 + 5 + 5", "15"), ("3 + 3 + 3 + 3", "12"),
    ("4 + 4 + 4", "12"), ("10 + 10 + 10", "30"), ("5 + 5 + 5 + 5", "20"),
    ("9 + 1", "10"), ("17 + 3", "20"), ("30 - 15", "15"), ("6 + 6 + 6", "18"),
]

FLUENCY_MODEL = dict(
    title="Speedy Number Facts: Week 9",
    facts=QUICK_FACTS,
    note_lines=[
        "SAY:",
        "- Speedy Number Facts. Friends of 10 and 20, doubles and repeated addition.",
        "- Answers only, in your fluency book. Q1 to 15 down the left half, Q16",
        "  to 30 down the right half.",
        "- Ready... start the timer... go!",
        "",
        "DO:",
        "- Start a stopwatch counting UP on the board. Stop it at 4:00 - the",
        "  same cap every week.",
        "- Students write the time showing the moment they finish. Not finished",
        "  at 4:00? Write 4:00 and score what you did.",
        "- Reveal the answers one column at a time. Students tick, then write",
        "  their score out of 30 and their time.",
        "",
        "CLICK 1 - answers 1 to 10.",
        "CLICK 2 - answers 11 to 20.",
        "CLICK 3 - answers 21 to 30.",
        "",
        "TEACHER NOTES:",
        "Odd week: addition and subtraction facts. Even weeks use multiplication",
        "facts. Same 30-question layout every week so scores compare.",
        "",
        "WATCH FOR:",
        "- Counting on fingers for doubles. Name the fact: double 8 is 16.",
    ],
)


# ======================================================================================
# Launch - fete day
# ======================================================================================

def launch(prs):
    def draw(sl):
        stalls = []
        for i, title in enumerate(("Spinner Game", "Lucky Dip", "Ticket Sales")):
            x = 0.60 + i * 4.15
            V.panel(sl, x, 2.05, 3.90, 3.25)
            textbox(sl, x, 2.12, 3.90, 0.46, title, size=22, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER)
            stalls.append(x)
        CD.spinner(sl, stalls[0] + 1.95, 3.70, 0.85, ["red", "red", "red", "blue"],
                   labels=False, pointer=60)
        textbox(sl, stalls[0], 4.65, 3.90, 0.40, "Red wins a lolly.", size=17,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        CD.bag(sl, stalls[1] + 0.95, 2.75, 2.00, 1.80,
               [("red", 6), ("blue", 3), ("yellow", 1)])
        textbox(sl, stalls[1], 4.65, 3.90, 0.40, "Yellow wins the big prize.",
                size=17, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        g = CD.column_graph(sl, stalls[2] + 0.10, 2.62, 3.70, 2.60,
                            ["dip", "toss", "spin"], [12, 10, 16], 16, 4,
                            y_label=None, size=12)
        del g

        def tag(i, text, fill):
            return lambda: [CD._rect(sl, stalls[i] + 0.70, 5.40, 2.50, 0.52, fill,
                                     line=None, kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                            CD._label(sl, stalls[i] + 0.70, 5.40, 2.50, 0.52, text,
                                      18, color=CD.WHITE)]

        return [
            capture(sl, tag(0, "chance words", CD.ORANGE)),
            capture(sl, tag(1, "chance words", CD.ORANGE)),
            capture(sl, tag(2, "data: graph", BLUE)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.10, 12.15,
                "Today: choose the right tool for each problem.", size=20, h=0.60)),
        ]

    return built(
        prs, "Fete Day!", "turntalk", draw,
        [
            "SAY:",
            "- Our school fete has three stalls. Look at each one.",
            "- Turn and tell: which stalls need chance words? Which one needs us",
            "  to read data?",
            "",
            "DO:",
            "- After turn and tell, cold call two pairs. Expect: the spinner and",
            "  the lucky dip are chance; ticket sales is data.",
            "",
            "CLICK 1 - the spinner game: chance words.",
            "CLICK 2 - the lucky dip: chance words.",
            "CLICK 3 - ticket sales: read the graph.",
            "CLICK 4 - today's job.",
            "",
            "TEACHER NOTES:",
            "Review and application session: every stall comes back in the I Do,",
            "We Do and hinges. If your school runs a fete or market day, use its",
            "real stalls.",
        ],
        prompt="Three stalls at our school fete.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_fair(sl, cx, top, cw, ch):
    CD.spinner(sl, cx, top + 1.00, 0.78, ["red", "blue", "red", "blue"],
               labels=False)
    textbox(sl, cx - 2.10, top + 1.92, 4.20, 0.40, "the same chance for each player",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_scale(sl, cx, top, cw, ch):
    CD.column_graph(sl, cx - 1.55, top + 0.10, 3.10, 1.80, ["A", "B"], [8, 12], 16, 4,
                    y_label=None, size=12)
    textbox(sl, cx - 2.10, top + 1.92, 4.20, 0.40, "the numbers up the side",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Fair. Every player has the same chance to win.",
    "- Scale. The numbers up the side of a graph. They go up in even jumps.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Fair comes from VC2M4P02 (outcomes in games); scale from VC2M3ST02 and",
    "VC2M4ST01 (column graphs).",
]


def vocab_fair(prs):
    def example(sl, x, y, w, h):
        CD.spinner(sl, x + 1.40, y + 1.30, 1.00, ["red", "blue", "red", "blue"],
                   labels=False)
        textbox(sl, x + 2.70, y + 0.70, 2.50, 1.30,
                ["Red: half.", "Blue: half."], size=19, bold=True,
                color=GREEN)

    def nonexample(sl, x, y, w, h):
        CD.spinner(sl, x + 1.40, y + 1.30, 1.00, ["red", "red", "red", "blue"],
                   labels=False)
        textbox(sl, x + 2.70, y + 0.70, 2.50, 1.30,
                ["Red: 3 quarters.", "Blue: 1 quarter."], size=19, bold=True,
                color=RED)

    return vocab_card(
        prs, "Fair",
        "A game is fair when every player has the same chance to win.",
        ["Red and blue have the same", "amount of space."],
        ["Red has 3 times the space.", "Red is likely to win."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Fair. Say it with me.",
            "- Red moves on red, blue moves on blue. Here each colour has half the",
            "  spinner: the same amount of space. Same chance. Fair.",
            "- Non-example: red has 3 times as much space as blue. Red is likely to",
            "  win. Not fair.",
            "",
            "DO:",
            "- Ask: how could we make the non-example fair? Boards. Write it...",
            "  chin it... show me. Expect: make 2 red and 2 blue.",
        ])


def vocab_scale(prs):
    def example(sl, x, y, w, h):
        CD.column_graph(sl, x + 0.60, y + 0.05, 4.20, 2.70, ["A", "B", "C"],
                        [8, 12, 4], 16, 4, y_label=None, size=14)

    def nonexample(sl, x, y, w, h):
        gx, gy, gh = x + 1.30, y + 0.20, 2.20
        CD._line(sl, gx, gy, gx, gy + gh, color=BLACK, width=2.0)
        for i, label in enumerate(("0", "2", "5", "10", "20")):
            ty = gy + gh - gh * i / 4.0
            CD._line(sl, gx - 0.10, ty, gx, ty, color=BLACK, width=1.5)
            textbox(sl, gx - 0.75, ty - 0.17, 0.58, 0.34, label, size=16,
                    bold=True, color=BLACK, align=PP_ALIGN.RIGHT)
        textbox(sl, x + 2.00, y + 0.60, 3.20, 1.20,
                ["Jumps of 2, 3, 5, 10.", "Not even!"], size=19, bold=True,
                color=RED)

    return vocab_card(
        prs, "Scale",
        "The scale is the numbers up the side of a graph. It goes up in even jumps.",
        ["0, 4, 8, 12, 16: jumps of 4", "every time."],
        ["The jumps change size.", "The graph would trick us."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Scale. Say it with me.",
            "- This scale goes up in 4s every time: 0, 4, 8, 12, 16.",
            "- Non-example: 0, 2, 5, 10, 20. The jumps change size, so the columns",
            "  would trick us.",
            "",
            "DO:",
            "- Ask: what is the jump on the example? Fingers, voices off. Expect: 4.",
        ])


# ======================================================================================
# I Do - read, choose the tool, answer
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        CD.card(sl, 0.60, 1.50, 12.15, 0.78,
                "Lucky dip: 6 red, 3 blue, 1 yellow ticket. Yellow wins the big prize. "
                "Is winning it likely? Order the colours, least likely first.",
                size=17, line=CD.TEAL)

        def bag():
            made = CD.bag(sl, 8.40, 2.55, 2.40, 2.10,
                          [("red", 6), ("blue", 3), ("yellow", 1)])
            made.append(textbox(sl, 7.60, 4.70, 4.00, 0.40, "10 tickets", size=17,
                                bold=True, color=CHALK, align=PP_ALIGN.CENTER))
            return made

        def order():
            made = []
            for i, (word, fill) in enumerate((("yellow: 1", CD.COLOURS["yellow"]),
                                              ("blue: 3", BLUE),
                                              ("red: 6", RED))):
                x = 7.20 + i * 1.95
                made += [CD._rect(sl, x, 5.25, 1.75, 0.55, fill, line=None,
                                  kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                         CD._label(sl, x, 5.25, 1.75, 0.55, word, 18,
                                   color=BLACK if i == 0 else CD.WHITE)]
            made.append(textbox(sl, 7.20, 5.82, 5.65, 0.34,
                                "least likely  ->  most likely", size=15,
                                bold=True, color=CHALK, align=PP_ALIGN.CENTER))
            return made

        return [
            capture(sl, lambda: CD.step_at(
                sl, 0.60, 2.60, 1, "Read: two jobs. How likely is yellow? Then "
                "put the colours in order.", w=5.40)),
            capture(sl, lambda: CD.step_at(
                sl, 0.60, 3.55, 2, "Choose the tool: count each colour out of "
                "10, then use chance words.", w=5.40)),
            capture(sl, lambda: CD.step_at(
                sl, 0.60, 4.50, 3, "Work: yellow 1 of 10, blue 3 of 10, red 6 of "
                "10.", w=5.40) + bag()),
            capture(sl, order),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 6.30, 12.15,
                "Answer: winning the big prize is unlikely, 1 of 10.", size=22,
                h=0.62)),
        ]

    return built(
        prs, "I Do: Read, Choose, Answer", "teacher", draw,
        [
            "SAY:",
            "- Watch me solve a fete problem in three moves: read, choose, answer.",
            "- Read: there are two jobs. How likely is yellow? Then order the",
            "  colours.",
            "- Choose the tool: this is chance, so I count each colour out of 10",
            "  and use chance words.",
            "- Work: 1 yellow, 3 blue, 6 red. 10 tickets.",
            "- Order: yellow has the fewest, then blue, then red.",
            "- Answer in a sentence: winning the big prize is unlikely - 1 of 10.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is the question really asking?",
            "- Is this chance or data? Which tool fits?",
            "- Does my answer use a chance word and a reason?",
            "",
            "CHECK (mid-model): before click 4 - boards: which colour is most",
            "likely? Write it... chin it... show me. Expect: red, 6 of 10.",
            "",
            "CLICK 1 - read: the two jobs.",
            "CLICK 2 - choose the tool.",
            "CLICK 3 - the work and the bag.",
            "CLICK 4 - the order.",
            "CLICK 5 - the answer sentence.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 1 (chance words, ordering). Point back to the Our Week",
            "questions: what could happen? how likely is it?",
        ],
        prompt=None,
    )


# ======================================================================================
# Hinge 1 and re-teach - reading between the gridlines
# ======================================================================================

STALLS = ["lucky dip", "ring toss", "spinner"]
SOLD = [12, 10, 16]
GRAPH = dict(x=1.95, y=2.55, w=5.40, h=2.95, top=16, step=4)


def hinge_1(prs):
    options = [("A", "8"), ("B", "10"), ("C", "12"), ("D", "2 and a half")]

    def draw(sl):
        centres = CD.option_row(sl, options, y=1.62, h=0.78, size=24)
        g = GRAPH
        CD.column_graph(sl, g["x"], g["y"], g["w"], g["h"], STALLS, SOLD, g["top"],
                        g["step"], title="Tickets sold", y_label="Tickets", size=14)

        def read():
            gx = g["x"] + 0.95
            y10 = CD.graph_y(g["y"], g["h"], g["top"], 10)
            slot = (g["w"] - 1.05) / 3.0
            made = [ring(sl, centres[1][0], centres[1][1], 3.00, 0.98),
                    CD._line(sl, gx, y10, gx + slot * 1.5, y10, color=RED,
                             width=2.5)]
            made.append(textbox(sl, gx - 0.62, y10 - 0.18, 0.50, 0.36, "10",
                                size=15, bold=True, color=RED,
                                align=PP_ALIGN.RIGHT))
            return made

        return [
            capture(sl, read),
            capture(sl, lambda: V.answer_banner(
                sl, 8.00, 3.10, 4.80, "B: 10 tickets", size=24, h=0.62)
                + [textbox(sl, 8.00, 3.85, 4.80, 1.30,
                           ["The scale goes up in 4s.", "Halfway between 8 and 12",
                            "is 10."], size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "How many tickets did the ring toss sell?",
        None,
        draw,
        "Reading the nearest gridline",
        "A reads the line below and C the line above. On a scale of 4s, halfway "
        "between 8 and 12 is 10. D counts the gridlines, not the numbers.",
        [
            "SAY:",
            "- Fete ticket sales. Read the title and the scale first.",
            "- How many tickets did the ring toss sell? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and Cs.",
            "",
            "CLICK 1 - the correct option and the line across to the scale.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 1. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know it is 10 because ...",
            "",
            "TEACHER NOTES:",
            "This was the Session 3 Hinge 1 wobble (scale of 2s); here the scale",
            "is 4s, so the halfway value is not the next whole number.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        from _catch_lib import number_line
        parts = number_line(sl, 1.30, 3.30, 10.60, ["8", "9", "10", "11", "12"],
                            label_size=28)
        del parts
        textbox(sl, 1.30, 2.30, 10.60, 0.60,
                "One jump of 4 on the scale: from 8 to 12.", size=22, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        ring(sl, 6.60, 3.55, 1.10, 1.10, color=RED)
        textbox(sl, 4.80, 4.35, 3.60, 0.50, "halfway", size=22, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.35, 11.45,
                        "Halfway between 8 and 12 is 10.", size=26, h=0.70)

    return reteach(
        prs, "Read Between the Lines",
        "When a column stops between two lines, find the number halfway.",
        draw,
        [
            "SAY:",
            "- The scale jumps from 8 to 12. That is a jump of 4.",
            "- Count the numbers in between: 9, 10, 11.",
            "- The middle one, halfway, is 10.",
            "",
            "DO:",
            "- Have students hold a ruler across from the top of the column to the",
            "  scale.",
            "- Try next on boards: halfway between 12 and 16. Expect 14.",
        ],
    )


# ======================================================================================
# We Do - lucky dip picks, then the coin game
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        CD.bag(sl, 0.90, 2.20, 2.40, 2.10, [("yellow", 2), ("red", 8)],
               label="Start: 2 yellow, 8 red")
        qs = [("First pick: is yellow likely?", "unlikely: 2 of 10"),
              ("Mia picks yellow and keeps it. How many yellow now?",
               "1 yellow of 9 tickets"),
              ("Is her next pick independent or dependent?",
               "dependent: the bag changed"),
              ("What if she puts the ticket back?",
               "independent: still 2 of 10")]
        steps = []
        for i, (q, a) in enumerate(qs):
            y = 2.05 + i * 1.10
            textbox(sl, 7.00, y, 5.90, 0.62, "%d. %s" % (i + 1, q), size=17,
                    bold=True, color=BLACK)
            ans = lambda y=y, a=a: [textbox(sl, 7.30, y + 0.58, 5.60, 0.40, a,
                                            size=17, bold=True, color=GREEN)]
            if i == 1:
                steps.append(capture(sl, lambda ans=ans: ans() + CD.bag(
                    sl, 3.90, 2.20, 2.40, 2.10, [("yellow", 1), ("red", 8)],
                    label="Keep it: 1 yellow, 8 red") + [CD._line(
                        sl, 3.40, 3.30, 3.80, 3.30, color=CHALK, width=2.5,
                        arrow=True)]))
            else:
                steps.append(capture(sl, ans))
        return steps

    return built(
        prs, "We Do: The Lucky Dip", "whiteboard", draw,
        [
            "SAY:",
            "- The lucky dip has 2 yellow tickets and 8 red.",
            "- I will do the first one. 2 of 10 is less than half: unlikely.",
            "- Your turn. Mia picks a yellow and keeps it. How many yellow now?",
            "  Write it... chin it... show me.",
            "- Is her next pick independent or dependent? Write it... chin it...",
            "  show me.",
            "- What if she puts it back? Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does question 1; students do 2 to 4 on boards.",
            "- After question 3, cold call: How do you know it is dependent? Then:",
            "  Do you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is dependent because ...",
            "",
            "CLICK 1 - unlikely, 2 of 10 (teacher).",
            "CLICK 2 - 1 yellow of 9, and the new bag.",
            "CLICK 3 - dependent.",
            "CLICK 4 - independent if it goes back.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 2 (independent and dependent). Dependent means the",
            "first pick changed what is in the bag.",
        ],
        prompt=None,
    )


OUTCOMES = [("H", "H", "A"), ("H", "T", "B"), ("T", "H", "B"), ("T", "T", "A")]


def we_do_2(prs):
    def draw(sl):
        CD.card(sl, 0.60, 1.55, 12.15, 0.62,
                "Toss 2 coins. Player A wins if they match. Player B wins if they "
                "are different.", size=18, line=CD.TEAL)
        textbox(sl, 0.60, 2.35, 4.80, 0.40, "Every outcome:", size=18, bold=True,
                color=CHALK)

        def row(i):
            first, second, who = OUTCOMES[i]
            y = 2.85 + i * 0.78
            return lambda: (CD.coin(sl, 0.80, y, 0.62, first)
                            + CD.coin(sl, 1.55, y, 0.62, second)
                            + [textbox(sl, 2.40, y + 0.08, 2.80, 0.46,
                                       "Player %s wins" % who, size=18, bold=True,
                                       color=BLUE if who == "A" else CD.ORANGE)])

        return [
            capture(sl, row(0)),
            capture(sl, lambda: row(1)() + row(2)() + row(3)()),
            capture(sl, lambda: V.answer_banner(
                sl, 5.70, 2.85, 7.05, "A: 2 ways. B: 2 ways. Fair!", size=24,
                h=0.66)),
            capture(sl, lambda: [textbox(
                sl, 5.70, 3.85, 7.05, 0.90,
                ["20 games: A won 12, B won 8.", "Is the game broken?"], size=20,
                bold=True, color=BLACK)]),
            capture(sl, lambda: V.answer_banner(
                sl, 5.70, 5.00, 7.05, "No: results vary. Still fair.", size=24,
                h=0.66)),
        ]

    return built(
        prs, "We Do: Is the Coin Game Fair?", "whiteboard", draw,
        [
            "SAY:",
            "- A fete game with 2 coins. A wins if they match; B wins if they are",
            "  different.",
            "- I will list the first outcome: heads, heads. They match: A wins.",
            "- Your turn: list the other outcomes on your board. Write it... chin",
            "  it... show me.",
            "- Count the ways for each player. Is it fair? Write it... chin it...",
            "  show me.",
            "- 20 games: A won 12. Is the game broken? Turn and tell.",
            "",
            "DO:",
            "- Teacher does the first outcome; students list the rest.",
            "- After click 3, cold call: How do you know it is fair? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is fair because ...",
            "",
            "CLICK 1 - heads, heads (teacher).",
            "BEFORE CLICK 2 - boards: the other outcomes.",
            "CLICK 2 - HT, TH, TT.",
            "CLICK 3 - 2 ways each: fair.",
            "CLICK 4 - the results of 20 games.",
            "CLICK 5 - not broken: results vary.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 2 (variation) and Session 4 (fair games). HT and TH",
            "are different outcomes - which coin is which matters.",
        ],
        prompt=None,
    )


# ======================================================================================
# Hinge 2 and re-teach - which game is fair?
# ======================================================================================

SPINNERS = [
    ("A", ["red", "red", "red", "blue"], "red 3, blue 1"),
    ("B", ["red", "blue", "red", "blue"], "red 2, blue 2"),
    ("C", [("red", 0.5), ("blue", 0.25), ("yellow", 0.25)], "red half, blue quarter"),
    ("D", ["red", "red", "blue", "yellow"], "red 2, blue 1"),
]


def hinge_2(prs):
    def draw(sl):
        for i, (letter, sectors, _) in enumerate(SPINNERS):
            x = 0.80 + i * 3.05
            CD._rect(sl, x, 2.10, 2.80, 2.45, CD.PALE_BLUE, line=BLUE)
            textbox(sl, x + 0.10, 2.15, 0.45, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            CD.spinner(sl, x + 1.40, 3.12, 0.82, sectors, labels=False)

        def labels():
            made = [CD.ring(sl, 0.80 + 3.05 + 1.40, 3.30, 3.20, 2.75)]
            for i, (_, _, text) in enumerate(SPINNERS):
                x = 0.80 + i * 3.05
                made.append(textbox(sl, x, 4.08, 2.80, 0.40, text, size=16,
                                    bold=True, color=GREEN if i == 1 else RED,
                                    align=PP_ALIGN.CENTER))
            return made

        return [
            capture(sl, labels),
            capture(sl, lambda: V.answer_banner(
                sl, 0.80, 4.68, 11.95,
                "B: red and blue have the same space - the same chance.", size=22,
                h=0.56)),
        ]

    return hinge(
        prs, "Which spinner game is fair?",
        "Red player moves on red. Blue player moves on blue.",
        draw,
        "Counting colours, not space",
        "C has one red part and one blue part, so it looks fair. But the red part "
        "is half the spinner and blue is only a quarter. Compare the size of each "
        "colour's space, not the number of parts.",
        [
            "SAY:",
            "- A spinner race at the fete. Red moves on red, blue moves on blue.",
            "- Which spinner makes the game fair? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct option and the space for each colour.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "C is the Session 1 Extension idea (equally likely means equal space)",
            "met by the whole class. Yellow in C and D wins nothing - it does not",
            "change fairness between red and blue, only the size of their spaces.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        CD.spinner(sl, 2.40, 3.60, 1.20, ["red", "blue", "red", "blue"], size=15)
        CD.spinner(sl, 8.80, 3.60, 1.20, [("red", 0.5), ("blue", 0.25),
                                          ("yellow", 0.25)], size=15)
        textbox(sl, 4.00, 2.70, 2.80, 1.60, ["Red: half", "Blue: half", "Fair"],
                size=22, bold=True, color=GREEN)
        textbox(sl, 10.30, 2.70, 2.60, 1.60, ["Red: half", "Blue: quarter",
                                              "Not fair"], size=22, bold=True,
                color=RED)
        V.answer_banner(sl, 0.95, 5.35, 11.45,
                        "Fair means each player's colour has the same space.",
                        size=24, h=0.70)

    return reteach(
        prs, "Same Space, Same Chance",
        "Look at how much space each colour gets.",
        draw,
        [
            "SAY:",
            "- On the left, red is half and blue is half. Same space. Fair.",
            "- On the right, red is half but blue is only a quarter. Not fair.",
            "",
            "DO:",
            "- Fold a paper circle into quarters and colour it to test each one.",
            "- Try next on boards: 6 equal parts, 3 red, 3 blue. Fair? Expect yes.",
        ],
    )


# ======================================================================================
# Your Turn - one slide
# ======================================================================================

def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Bag: 4 red, 1 blue. Pick blue: likely?", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Tool: count out of 5. Blue is 1 of 5.",
            size=14, bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Answer: picking blue is unlikely.",
            size=15, bold=True, color=GREEN)


def _stalls(sl, x, y, w, h):
    CD.grid_table(sl, x + 0.30, y, [1.80, 0.90],
                  [["Stall", "Votes"], ["lucky dip", "7"], ["ring toss", "5"],
                   ["spinner", "3"], ["face paint", "5"]],
                  row_h=0.30, size=13, head_fill=CHALK)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Every problem: read it, choose the tool, answer in a sentence - like",
    "  the worked example.",
    "- Core (d) and (e) have more than one right answer. Choose your tool and",
    "  prove it.",
    "",
    "DO:",
    "- 12 minutes. Circulate: start with the students who chose C in Hinge 2.",
    "- Where to start (d): ask which stalls got the most votes. Where to start",
    "  (e): draw a circle, split it into equal parts first.",
    "- Enabling Scaffold: table and graph axes drawn. Core Worksheet: graph",
    "  axes, spinner and bag drawn. Reading Prompt: the vote table and the",
    "  stall facts.",
    "- Point back to the Our Week slide: the five questions.",
    "- Feedback names the step: You chose to count the parts first - that is",
    "  why you could prove it was not fair.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) lucky dip  (b) ring toss and face paint  (c) 20 votes.",
    "Core: (d) open - e.g. lucky dip and ring toss (or face paint): 12 of 20",
    "votes; accept any pair with the votes as the reason  (e) open - e.g. 1",
    "blue part of 4 equal parts; check blue is there but has less than half",
    "(f) dependent - now 2 yellow of 9.",
    "Extension: (g) not fair: a total of 7 has 6 ways, 2 or 12 has 2 ways of",
    "36. Fix, e.g. friend wins on 2, 3, 11 or 12 (1 + 2 + 2 + 1 = 6 ways).",
    "(h) about 25 - 5 of 20 is 1 in 4. Level 5 VC2M5P01, VC2M5P02.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) blue given half the spinner. Ask: is half unlikely? Unlikely means",
    "  less than half.",
]


def you_do(prs):
    return you_do_one_slide(
        prs, "Your Turn: Fete Day Problems",
        "First, read the problem.   Next, choose the tool: chance words, a table "
        "or a graph.   Then, answer in a sentence.",
        enabler=dict(label="Enabler", draw=_stalls, draw_h=1.56, q_size=16,
                     a_size=15, questions=[
                         ("Which stall got the most votes?", "lucky dip"),
                         ("Which two stalls tie?", "ring toss, face paint"),
                         ("How many votes in all?", "20 votes"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=15, a_size=15,
                  questions=[
                      ("The fete can keep only 2 stalls. Use the votes to choose. "
                       "Why those 2?", "e.g. lucky dip, ring toss: 12 of 20"),
                      ("Design a spinner where blue is unlikely but possible. "
                       "Draw it.", "e.g. 1 blue part of 4"),
                      ("Lucky dip: 3 yellow, 7 red. Sam takes a yellow and keeps "
                       "it. Independent or dependent?",
                       "dependent: 2 yellow of 9"),
                  ]),
        extension=dict(label="Extension", q_size=14, a_size=13, questions=[
            ("Roll 2 dice and add. You win on 7. Your friend wins on 2 or 12. "
             "Fair? Change it to make it fair.",
             "no: 6 ways vs 2. Friend: 2, 3, 11, 12"),
            ("Ring toss: 5 hits in 20 throws. Estimate the hits in 100 throws.",
             "about 25"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_5 = dict(
    session=5,
    lesson_label="Lesson 5",
    topic="Review: Fete Day Problems",
    header_notes=[
        "SAY:",
        "- This week: chance words, experiments, graphs and an investigation.",
        "- Today we use all of it to solve problems at a school fete.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 5 of 5 (example week) - review and application.",
        "No new content: the I Do, We Do and hinges revisit the moves students",
        "wobbled on (ordering, reading a scale, dependent events, fair games)",
        "and Your Turn asks students to choose the tool.",
        "",
        "MATERIALS: a visible timer for quick facts; 2 coins per pair.",
        "",
        "TIMING (about 59 of 60 min): Review + Do Now 5, Quick facts 8, Launch +",
        "Our Week 5, LI/SC + vocab 4, I Do 5, Hinge 3, We Do x2 9, Hinge 3, Your",
        "Turn 12, Exit + Reflect 5. Short of time: skip the Do Now and keep Your",
        "Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (reading a scale), Hinge 2 (fair games), Exit",
        "Ticket.",
    ],
    review_focus="Rounding to the Nearest 10 and 100",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Rounding.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of rounding, then a two-item Do Now.",
    ],
    reviews=[daily_review, do_now_1],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=None,
    fluency_practice=None,
    launch_title="Prior Knowledge: Fete Day",
    launch_materials="Whiteboards, a timer, 2 coins per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch, turn to your partner.",
        "",
        "DO:",
        "- Have 2 coins per pair ready for the We Do.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 5)),
    intention="We are learning to choose and use chance and data tools to solve "
              "problems.",
    criteria=["read a table or a graph to answer a question.",
              "use a chance word or a fair test and give a reason.",
              "choose the right tool to solve a chance or data problem."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: fetes, sport and games all use chance and data.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2ST01), in reach for everyone. The",
        "second is VC2M3P01 / VC2M4P02. The third is the week's application.",
    ],
    word_a="Fair",
    word_b="Scale",
    mini_a=mini_fair,
    mini_b=mini_scale,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_fair,
    vocab_b=vocab_scale,
    explore_title="Fete Day Problems",
    explore_notes=[],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard. Give a reason.",
    exit_questions=("Mia says: 1 yellow and 9 red, so picking yellow is "
                    "impossible. Find her mistake. Fix it.",
                    "A graph goes up in 4s. A column stops halfway between 12 and "
                    "16. What number does it show?"),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: find Mia's mistake and fix it. Question 2: read the scale.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: (1) unlikely, not impossible - there is 1 yellow, so it can",
        "happen. (2) 14.",
        "",
        "SORT THE BOARDS:",
        "- Question 1 wrong: revisit the chance line in next week's Daily Review.",
        "- Question 2 wrong: note for the next statistics unit - reading scales.",
    ],
    reflect_criteria=["I can read a table or a graph to answer a question.",
                      "I can use a chance word or a fair test and give a reason.",
                      "I can choose the right tool to solve a problem."],
    reflect_question="Turn and talk: what was tricky this week? What will you do "
                     "next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: what was tricky this week? What will",
        "  you do next time you meet a problem like it?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Metacognition close for the week: planning (which tool?), monitoring",
        "(does my answer make sense?) and evaluating (what will I do next time?).",
    ],
)
