"""
DCE MODEL EXAMPLE - Grade 3/4 Session 5, OPTION 2: Games Day (Chance and Data).

The DCE learning model's Friday: games, small-group check-ins, re-teach if
needed. It still runs the full lesson shape, so the games are taught, not just
played:

    Launch 'I Do'      three games; the teacher models a Lucky Dip turn
    Hinge 1            a chance word for the Lucky Dip bag
    Explore 'We Do'    Graph Builder and Fair or Not? played together
    Hinge 2            reading the Graph Builder graph (scale of 2)
    Summarise 'You Do' one Your Turn slide, then the games rotation with the
                       teacher table for check-ins

Core: VC2M3P01, VC2M3P02, VC2M4P01, VC2M4P02, VC2M3ST02. Floor: VC2M2ST01.
Ceiling: VC2M5P01 (outcomes of two dice are not equally likely).
"""

from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

import _catch_frames as F
import _cd_vis as CD
import _frac_vis as V
import _cdx_common as X
import _cdx_s5 as S5
from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, textbox
from _cdx_common import built, hinge, reteach
from _dce34 import retime, GREEN_BAND, ORANGE_BAND, BLUE_BAND

YELLOW = CD.COLOURS["yellow"]


def _resources():
    base = "Resources/Session 5 Games Day %s.pdf"
    return (base % "Enabling Scaffold",
            [("Core Worksheet", base % "Core Worksheet"),
             ("Extension", base % "Extension"),
             ("Answer Key", base % "Answer Key")])


# ======================================================================================
# Launch - the three games
# ======================================================================================

GAMES = [
    ("Lucky Dip", "Say the chance word, then pick."),
    ("Graph Builder", "Roll, colour, read the graph."),
    ("Fair or Not?", "Spin and tally. Is it fair?"),
]


def launch(prs):
    def draw(sl):
        xs = [0.60 + i * 4.15 for i in range(3)]
        for x, (name, line) in zip(xs, GAMES):
            V.panel(sl, x, 2.05, 3.90, 3.30)
            textbox(sl, x, 2.12, 3.90, 0.46, name, size=24, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER)
            textbox(sl, x + 0.10, 4.70, 3.70, 0.50, line, size=16, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)
        CD.bag(sl, xs[0] + 0.95, 2.70, 2.00, 1.85, [("yellow", 3), ("red", 7)])
        g = CD.column_graph(sl, xs[1] + 0.05, 2.62, 3.80, 2.05,
                            ["1", "2", "3", "4", "5", "6"], [2, 4, 3, 5, 1, 3], 6, 2,
                            y_label=None, size=12, gridlines=True)
        del g
        CD.spinner(sl, xs[2] + 1.95, 3.60, 0.95, ["red", "red", "red", "blue"],
                   labels=False, pointer=120)

        def tag(i, text, fill):
            return lambda: [
                CD._rect(sl, xs[i] + 0.55, 5.48, 2.80, 0.52, fill, line=None,
                         kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                CD._label(sl, xs[i] + 0.55, 5.48, 2.80, 0.52, text, 17,
                          color=CD.WHITE)]

        return [
            capture(sl, tag(0, "chance words", CD.ORANGE)),
            capture(sl, tag(1, "data: graphs", BLUE)),
            capture(sl, tag(2, "fair games", GREEN_BAND)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.18, 12.15,
                "Win by using the maths, not by luck alone.", size=20, h=0.58)),
        ]

    return built(
        prs, "Games Day!", "turntalk", draw,
        [
            "SAY:",
            "- Games day. Three games, and every one uses this week's maths.",
            "- Turn and tell: which game uses chance words? Which one builds a",
            "  graph?",
            "",
            "DO:",
            "- After turn and tell, cold call two pairs. Expect: Lucky Dip and Fair",
            "  or Not? use chance; Graph Builder makes a column graph.",
            "",
            "CLICK 1 - Lucky Dip: chance words.",
            "CLICK 2 - Graph Builder: data.",
            "CLICK 3 - Fair or Not?: fair games.",
            "CLICK 4 - today's goal.",
            "",
            "TEACHER NOTES:",
            "OPTION 2 (games day). The games are taught before they are played: the I Do",
            "models Lucky Dip and the We Do plays the other two with the class.",
        ],
        prompt="Today we play three games that use our chance and data maths.")


def our_week(prs):
    saved = X.TODAY[5]
    X.TODAY[5] = "use the week's maths to play three games"
    try:
        return X.organiser(prs, 5)
    finally:
        X.TODAY[5] = saved


# ======================================================================================
# I Do - a Lucky Dip turn
# ======================================================================================

def i_do(prs):
    def draw(sl):
        CD.card(sl, 0.60, 1.50, 12.15, 0.70,
                "Lucky Dip rules: say the chance word for yellow, then pick one "
                "without looking and KEEP it. Right word = 1 point.", size=17,
                line=CD.TEAL)
        CD.bag(sl, 8.35, 2.45, 2.30, 2.05, [("yellow", 3), ("red", 7)],
               label="Start: 3 yellow, 7 red")

        def after():
            return CD.bag(sl, 8.35, 5.05, 2.30, 1.55, [("yellow", 2), ("red", 7)],
                          label=None) + [
                textbox(sl, 10.80, 5.35, 2.20, 0.90, ["Now: 2 yellow,", "7 red"],
                        size=16, bold=True, color=RED)]

        return [
            capture(sl, lambda: CD.step_at(
                sl, 0.60, 2.55, 1, "Count: 3 yellow of 10 counters.", w=5.80)),
            capture(sl, lambda: CD.step_at(
                sl, 0.60, 3.45, 2, "Compare: 3 is less than half of 10. I say "
                "unlikely.", w=5.80)),
            capture(sl, lambda: CD.step_at(
                sl, 0.60, 4.35, 3, "Pick and keep: I got yellow! My word was "
                "right: 1 point.", w=5.80)),
            capture(sl, lambda: CD.step_at(
                sl, 0.60, 5.25, 4, "The bag changed: 2 yellow of 9. The next pick "
                "is dependent.", w=5.80) + after()),
        ]

    return built(
        prs, "I Do: Play a Lucky Dip Turn", "teacher", draw,
        [
            "SAY:",
            "- Watch me take a Lucky Dip turn. I think out loud the whole time.",
            "- Count first: 3 yellow counters out of 10.",
            "- Is 3 more or less than half of 10? Less. So yellow is unlikely.",
            "- I pick without looking and keep it. Yellow! Unlikely things can",
            "  still happen. My word was right, so I score a point.",
            "- I kept the counter, so the bag has changed: 2 yellow out of 9.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- How many of my colour? How many altogether?",
            "- More or less than half?",
            "- Did the last pick change the bag?",
            "",
            "CHECK (mid-model): before click 4 - boards: how many counters are in",
            "the bag now? Write it... chin it... show me. Expect 9.",
            "",
            "CLICK 1 - count the yellow.",
            "CLICK 2 - compare with half: unlikely.",
            "CLICK 3 - pick and keep, score the point.",
            "CLICK 4 - the new bag: dependent.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 1 (chance words) and Session 2 (dependent events).",
            "Point to the Our Week questions: what could happen? how likely is it?",
        ])


# ======================================================================================
# Hinge 1 + re-teach - the chance word for the bag
# ======================================================================================

def hinge_1(prs):
    options = [("A", "impossible"), ("B", "unlikely"), ("C", "likely"),
               ("D", "certain")]

    def draw(sl):
        centres = CD.option_row(sl, options, y=2.12, h=0.80, size=24)
        CD.bag(sl, 1.10, 3.15, 1.80, 1.70, [("yellow", 4), ("red", 6)],
               label="4 yellow, 6 red")

        def reveal():
            parts = CD.chance_line(sl, 4.20, 3.80, 7.80, size=15, chip_w=1.45,
                                   chip_h=0.42, ends=False)
            made = CD.chance_shapes(parts)
            made.append(CD.ring(sl, centres[1][0], centres[1][1], 3.00, 1.00))
            made.append(CD._line(sl, CD.chance_x(4.20, 7.80, "unlikely"), 3.42,
                                 CD.chance_x(4.20, 7.80, "unlikely"), 3.68,
                                 color=RED, width=2.5, arrow=True))
            made.append(textbox(sl, 3.40, 3.10, 3.00, 0.30, "pick yellow", size=14,
                                bold=True, color=RED, align=PP_ALIGN.CENTER))
            return made

        return [
            capture(sl, reveal),
            capture(sl, lambda: V.answer_banner(
                sl, 4.20, 4.70, 7.80, "B: 4 of 10 is less than half. Unlikely.",
                size=22, h=0.60)),
        ]

    return hinge(
        prs, "Lucky Dip: your chance word?",
        "The bag has 4 yellow and 6 red. You will pick yellow. Which word scores?",
        draw,
        "Counting one colour only",
        "C looks at 4 yellow and thinks 4 is a lot. Compare yellow with ALL the "
        "counters: 4 of 10 is less than half, so yellow is unlikely.",
        [
            "SAY:",
            "- New bag: 4 yellow, 6 red. Which chance word scores the point?",
            "- Write A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct option and the chance line.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the Explore.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know it is unlikely because ...",
        ])


def reteach_1(prs):
    def draw(sl):
        CD.ratio_bar(sl, 1.30, 2.70, 10.60, [("yellow", 4), ("red", 6)], h=0.80,
                     size=22)
        CD._line(sl, 6.60, 2.40, 6.60, 3.80, color=CHALK, width=2.5)
        textbox(sl, 5.10, 3.85, 3.00, 0.44, "half way", size=20, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 1.30, 4.40, 10.60, 0.50,
                "Yellow does not reach half way. Less than half = unlikely.",
                size=22, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45,
                        "Compare your colour with ALL the counters.", size=26, h=0.70)

    return reteach(
        prs, "Is It More Than Half?",
        "Line the counters up in a bar. Does yellow pass half way?",
        draw,
        [
            "SAY:",
            "- Here are the 10 counters in one bar: 4 yellow, then 6 red.",
            "- The line in the middle is half way. Yellow stops before it.",
            "- Less than half means unlikely. More than half means likely.",
            "",
            "DO:",
            "- Line up real counters in a row on the floor or a desk.",
            "- Try next on boards: 7 yellow, 3 red. Pick yellow? Expect likely.",
        ])


# ======================================================================================
# We Do - Graph Builder together, then Fair or Not? together
# ======================================================================================

ROLLS = [4, 2, 6, 4, 1, 3, 4, 2, 5, 6, 4, 2]


def we_do_1(prs):
    counts = [ROLLS.count(n) for n in range(1, 7)]

    def draw(sl):
        textbox(sl, 0.60, 1.55, 6.20, 0.50, "Our class rolled the dice 12 times:",
                size=19, bold=True, color=CHALK)
        for i, n in enumerate(ROLLS):
            CD.dice(sl, 0.70 + (i % 6) * 0.95, 2.15 + (i // 6) * 0.95, 0.78, n)
        cats = [str(n) for n in range(1, 7)]
        g = CD.column_graph(sl, 6.95, 1.55, 5.85, 3.70, cats, counts, 4, 1,
                            title="Graph Builder", y_label="Rolls", size=14)
        base, late = CD.grid_table(
            sl, 0.70, 4.20, [1.00] + [0.78] * 6,
            [["Roll"] + cats, ["Count"] + [str(c) for c in counts]], row_h=0.50,
            size=17, hide={(1, c) for c in range(1, 7)})
        del base
        qs = [("Which number was rolled most?", "4: 4 times"),
              ("How many more 4s than 6s?", "2 more")]
        steps = [late[(1, 1)] + late[(1, 2)] + g["bars"][0] + g["bars"][1],
                 [s for c in range(3, 7) for s in late[(1, c)]]
                 + [s for b in g["bars"][2:] for s in b]]
        for i, (q, a) in enumerate(qs):
            y = 5.45 + i * 0.72
            textbox(sl, 0.70, y, 6.40, 0.40, "%d. %s" % (i + 1, q), size=18,
                    bold=True, color=BLACK)
            steps.append(capture(sl, lambda y=y, a=a: [textbox(
                sl, 7.20, y, 5.40, 0.40, a, size=18, bold=True, color=GREEN)]))
        return steps

    return built(
        prs, "We Do: Play Graph Builder Together", "whiteboard", draw,
        [
            "SAY:",
            "- Graph Builder: roll the dice and colour one square in that",
            "  number's column. Here are 12 class rolls.",
            "- I will count the 1s and the 2s and build their columns.",
            "- Your turn: count the 3s, 4s, 5s and 6s on your board. Write it...",
            "  chin it... show me.",
            "- Now read the graph. Which number was rolled most? Write it... chin",
            "  it... show me.",
            "",
            "DO:",
            "- Teacher does 1 and 2; students count the rest on boards.",
            "- After question 1, cold call: How do you know? Then: Do you agree?",
            "  Add one thing.",
            "- Hands on: one dice per pair; pairs roll 6 more and add to the class",
            "  table before click 3.",
            "",
            "STEM for the cold call: I know it is 4 because ...",
            "",
            "CLICK 1 - the 1s and 2s counted and graphed (teacher).",
            "BEFORE CLICK 2 - boards: the counts for 3, 4, 5 and 6.",
            "CLICK 2 - the rest of the counts and columns.",
            "CLICK 3 - 4 was rolled most, 4 times.",
            "CLICK 4 - 2 more 4s than 6s.",
            "",
            "TEACHER NOTES:",
            "Faded example. Reviews Session 2 (tally, frequency, variation) and",
            "Session 3 (column graphs). With 12 rolls the columns are uneven - that",
            "is variation, not a broken dice.",
        ])


FAIR = [
    ("P", ["red", "blue", "red", "blue"], "red 2, blue 2", "fair"),
    ("Q", ["red", "red", "red", "blue"], "red 3, blue 1", "not fair"),
    ("R", ["red", "blue", "yellow", "green"], "red 1, blue 1", "fair"),
]


def we_do_2(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.15, 0.50,
                "Red player moves on red. Blue player moves on blue. Is it fair?",
                size=19, bold=True, color=CHALK)
        steps = []
        for i, (letter, sectors, count, verdict) in enumerate(FAIR):
            x = 0.80 + i * 4.10
            CD._rect(sl, x, 2.20, 3.70, 2.75, CD.PALE_BLUE, line=BLUE)
            textbox(sl, x + 0.12, 2.26, 0.50, 0.40, letter, size=20, bold=True,
                    color=BLUE)
            CD.spinner(sl, x + 1.85, 3.45, 0.95, sectors, labels=False)
            ink = GREEN if verdict == "fair" else RED
            steps.append(capture(sl, lambda x=x, count=count, verdict=verdict,
                                 ink=ink: [textbox(
                sl, x, 4.45, 3.70, 0.44, "%s: %s" % (count, verdict), size=18,
                bold=True, color=ink, align=PP_ALIGN.CENTER)]))
        steps.append(capture(sl, lambda: V.answer_banner(
            sl, 0.80, 5.25, 11.90,
            "Make Q fair: colour one red part blue. Red 2, blue 2.", size=22,
            h=0.60)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.80, 6.05, 11.90,
            "Fair = each player's colour has the same space.", size=20, h=0.56)))
        return steps

    return built(
        prs, "We Do: Play Fair or Not? Together", "whiteboard", draw,
        [
            "SAY:",
            "- Fair or Not? Red moves on red, blue moves on blue.",
            "- I will do P. Red has 2 parts, blue has 2 parts. Same space. Fair.",
            "- Your turn: Q and R. Fair or not fair? Write it... chin it... show",
            "  me.",
            "- How could we make Q fair? Turn and tell.",
            "",
            "DO:",
            "- Teacher does P; students do Q and R on boards.",
            "- After R, cold call: Yellow and green are on R. Does that make it",
            "  unfair? Then: Do you agree? Add one thing.",
            "- Hands on: pairs spin a paper spinner Q 12 times and tally.",
            "",
            "STEM for the cold call: I know it is fair because ...",
            "",
            "CLICK 1 - P: fair (teacher).",
            "CLICK 2 - Q: not fair.",
            "CLICK 3 - R: fair - red and blue have the same space.",
            "CLICK 4 - how to make Q fair.",
            "CLICK 5 - the rule.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 4 (fair games). R is fair between red and blue even",
            "though most spins land on neither - nobody moves on yellow or green.",
        ])


# ======================================================================================
# Hinge 2 + re-teach - reading the Graph Builder graph
# ======================================================================================

GRAPH_2 = dict(cats=["1", "2", "3", "4", "5", "6"], values=[6, 3, 8, 5, 4, 7])


def hinge_2(prs):
    options = [("A", "2"), ("B", "6"), ("C", "3"), ("D", "4")]

    def draw(sl):
        centres = CD.option_row(sl, options, y=1.62, h=0.72, size=24)
        x, y, w, h = 1.95, 2.45, 6.40, 3.05
        CD.column_graph(sl, x, y, w, h, GRAPH_2["cats"], GRAPH_2["values"], 8, 2,
                        title="Graph Builder: 33 rolls", y_label="Rolls", size=14)

        def read():
            gx = x + 0.95
            slot = (w - 1.05) / 6.0
            y3 = CD.graph_y(y, h, 8, 3)
            return [CD.ring(sl, centres[2][0], centres[2][1], 3.00, 0.92),
                    CD._line(sl, gx, y3, gx + slot * 2.0, y3, color=RED, width=2.5),
                    textbox(sl, gx - 0.62, y3 - 0.18, 0.50, 0.36, "3", size=15,
                            bold=True, color=RED, align=PP_ALIGN.RIGHT)]

        return [
            capture(sl, read),
            capture(sl, lambda: V.answer_banner(
                sl, 8.70, 2.80, 4.10, "C: 3 rolls", size=24, h=0.62)
                + [textbox(sl, 8.70, 3.55, 4.10, 1.40,
                           ["The scale goes up in 2s.", "Halfway between 2 and 4",
                            "is 3."], size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "How many times was 2 rolled?",
        None,
        draw,
        "Counting gridlines, not reading the scale",
        "A and D read the gridline below or above the column. B doubles the 3. "
        "The scale goes up in 2s, so halfway between 2 and 4 is 3.",
        [
            "SAY:",
            "- Another class played Graph Builder. Read the title and the scale.",
            "- How many times was 2 rolled? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and Ds.",
            "",
            "CLICK 1 - the correct option and the line across to the scale.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose C - move to Summarise.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 1. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose C: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know it is 3 because ...",
        ])


def reteach_2(prs):
    def draw(sl):
        from _catch_lib import number_line
        number_line(sl, 1.30, 3.30, 10.60, ["2", "3", "4"], label_size=30)
        textbox(sl, 1.30, 2.30, 10.60, 0.60,
                "One jump on the scale: from 2 to 4.", size=22, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        CD.ring(sl, 6.60, 3.55, 1.10, 1.10, color=RED)
        textbox(sl, 4.80, 4.35, 3.60, 0.50, "halfway", size=22, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.35, 11.45,
                        "Halfway between 2 and 4 is 3.", size=26, h=0.70)

    return reteach(
        prs, "Halfway on a Scale of 2s",
        "When a column stops between two lines, find the number halfway.",
        draw,
        [
            "SAY:",
            "- The scale jumps from 2 to 4. One number sits in between: 3.",
            "- A column that stops halfway between the 2 line and the 4 line",
            "  shows 3.",
            "",
            "DO:",
            "- Hold a ruler across from the top of the column to the scale.",
            "- Try next on boards: halfway between 6 and 8. Expect 7.",
        ])


# ======================================================================================
# Summarise 'You Do' - one Your Turn slide, then the rotation
# ======================================================================================

def _table(sl, x, y, w, h):
    base, late = CD.grid_table(
        sl, x + 0.05, y, [0.85, 0.42, 0.42, 0.42, 0.42, 0.42, 0.42],
        [["Roll", "1", "2", "3", "4", "5", "6"], ["Count", "3", "5", "2", "5", "1",
                                                   "4"]],
        row_h=0.44, size=14, head_fill=CHALK)
    del base, late


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Bag: 2 yellow, 8 red. Pick yellow?", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "2 of 10 is less than half.", size=14,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Say: unlikely. Keep it: 1 of 9 left.",
            size=15, bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Every answer: count first, compare with half, then give a reason.",
    "",
    "DO:",
    "- Your Turn is one rotation station: set it up as round 1 starts.",
    "  At the station, start with the",
    "  students who chose C in Hinge 1.",
    "- Enabling Scaffold: the table, graph axes and chance line drawn. Core",
    "  Worksheet: the Graph Builder board and Lucky Dip record for the games.",
    "- Feedback names the step: You compared yellow with all the counters -",
    "  that is why you said unlikely.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 2 and 4 (5 times each)  (b) 5  (c) 20 rolls.",
    "Core: (d) likely: 6 of 10  (e) dependent: 3 red of 9 now  (f) open - any",
    "spinner where blue has the same space as red, e.g. 2 red, 2 blue.",
    "Extension: (g) no: 7 can be made 6 ways, 2 only 1 way (36 ways in all).",
    "(h) about 50 - 10 of 60 is 1 in 6. Level 5 VC2M5P01, VC2M5P02.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) answered 3 red of 10: the counter was kept, so the bag changed.",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Games Day Maths",
        "First, count what you have.   Next, compare with half or read the "
        "scale.   Then, answer with a reason.",
        enabler=dict(label="Enabler", draw=_table, draw_h=0.95, q_size=16,
                     a_size=15, questions=[
                         ("Graph Builder: which two rolls tie for most?", "2 and 4"),
                         ("How many times was 2 rolled?", "5"),
                         ("How many rolls in all?", "20 rolls"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=15, a_size=15,
                  questions=[
                      ("Lucky Dip: 6 yellow, 4 red. Pick yellow. Which word "
                       "scores?", "likely: 6 of 10"),
                      ("Same bag as (d). You pick 1 red and keep it. How many red of how "
                       "many?", "dependent: 3 red of 9"),
                      ("Design a fair red and blue spinner. Draw it.",
                       "e.g. 2 red, 2 blue"),
                  ]),
        extension=dict(label="Extension", q_size=14, a_size=13, questions=[
            ("Roll 2 dice and add. Is 7 as likely as 2? Prove it.",
             "no: 7 has 6 ways, 2 has 1"),
            ("Graph Builder: 10 sixes in 60 rolls. Estimate sixes in 300.",
             "about 50"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


def rotation(prs):
    return F.rotation_slide(
        prs, "Games Rotation and Check-ins",
        [
            dict(name="Your Turn", icon="gridbook", colour=GREEN_BAND, lines=[
                "Games Day Maths on the Your Turn slide.",
                "Green first, then yellow, then red.",
                "Finished? Play Graph Builder with a partner.",
            ]),
            dict(name="Lucky Dip", icon="materials", colour=ORANGE_BAND, lines=[
                "Groups of 3. Bag: 3 yellow, 7 red.",
                "Say the chance word, pick, keep it.",
                "Record your word and the new bag.",
            ]),
            dict(name="Teacher Table", icon="teacher", colour=BLUE_BAND, lines=[
                "Check-in group: your teacher calls you.",
                "Play one round with the teacher.",
                "Then join your game.",
            ]),
        ],
        [
            "SAY:",
            "- Games rotation. Two rounds of 8 minutes: Your Turn, then Lucky Dip,",
            "  or the other way round. Graph Builder is for early finishers.",
            "- When I call your name, bring your grid book to the teacher table.",
            "",
            "DO:",
            "- Check-in group 1: Session 4 exit ticket Question 2 wrong (chance line),",
            "  then anyone who got Hinge 2 wrong (scale of 2s). Build their",
            "  graph with them and read each column with a ruler.",
            "- Check-in group 2: Hinge 1 wrong today (compare with ALL the",
            "  counters). Play Lucky Dip with them and re-teach with the bar.",
            "- Game boards and the Lucky Dip record are on the Core Worksheet.",
            "",
            "TEACHER NOTES:",
            "Option 2 is Session 5 in the DCE model (games, small-group check-ins, re-teach if",
            "needed). Feedback names the step: You kept the counter and changed",
            "the bag - that is why yellow got less likely.",
        ],
        prompt="Two rounds of 8 minutes. Your teacher calls the check-in groups.")


# ======================================================================================
# Config
# ======================================================================================

HREF, EXTRA = _resources()

SESSION_5B = dict(
    session=5,
    resource_session=5,
    lesson_label="Lesson 5",
    topic="Option 2: Games Day - Chance and Data",
    header_kind="Games Day",
    header_notes=retime([
        "SAY:",
        "- Games day. Three games that use this week's chance and data maths.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 5 of 5 - OPTION 2: games day. Teach this OR",
        "Option 1, not both. The games are modelled (I Do) and played together",
        "(We Do) before the rotation, where the teacher runs check-in groups.",
        "",
        "MATERIALS: per group a bag with 3 yellow and 7 red counters, 1 dice per",
        "pair, paper spinners, the Core Worksheet (game boards), a timer.",
        "",
        "TIMING",
        "",
        "DECISION POINTS: Hinge 1 (chance word for a bag), Hinge 2 (reading a",
        "scale of 2s), Exit Ticket.",
    ], F.dce_timing(friday=True),
        "Short of time: skip the Do Now and run one rotation round."),
    review_focus=S5.SESSION_5["review_focus"],
    review_divider_notes=S5.SESSION_5["review_divider_notes"],
    reviews=S5.SESSION_5["reviews"],
    fluency_focus=S5.FLUENCY_FOCUS,
    fluency_model=S5.FLUENCY_MODEL,
    fluency_turn=None,
    fluency_practice=None,
    launch_title="Prior Knowledge: Games Day",
    launch_materials="Bags of counters, dice, spinners",
    launch_notes=[
        "SAY:",
        "- For the Launch, sit with your games partner.",
        "",
        "DO:",
        "- Set out one bag of counters and one dice per pair before the lesson.",
    ],
    launch=lambda prs: (launch(prs), our_week(prs)),
    intention="We are learning to use chance words and graphs to play and win "
              "games.",
    criteria=["read a table or a graph from a game.",
              "use a chance word and give a reason.",
              "explain if a game is fair."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: good players use the maths, not just luck.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2ST01). The second is VC2M3P01 /",
        "VC2M4P01. The third is VC2M4P02.",
    ],
    word_a="Fair",
    word_b="Scale",
    mini_a=S5.mini_fair,
    mini_b=S5.mini_scale,
    vocab_title_notes=S5.VOCAB_TITLE_NOTES,
    vocab_a=S5.vocab_fair,
    vocab_b=S5.vocab_scale,
    explore_title="Games Day",
    practice_href=HREF,
    explore_links=EXTRA,
    explore_label="Enabling Scaffold",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and a dice for each pair.",
        "",
        "DO:",
        "- Your Turn runs off the slide and the grid book. Printing is optional.",
        "- Enabling Scaffold (two to a page): the Enabler questions with the",
        "  table and chance line drawn; it ends on a Core-style question.",
        "- Core Worksheet: the Graph Builder board and the Lucky Dip record used",
        "  in the rotation - print one per pair.",
        "- Extension (two to a page) for early finishers. Click the links to",
        "  open them.",
    ],
    fluency_fn=X.FLUENCY_FN[5],
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=dict(
        title="Your Turn: Games Day Maths",
        materials="Grid books, dice, bags of counters, game boards",
        steps=["Count what you have.", "Compare with half or read the scale.",
               "Answer with a reason."],
        notes=[
            "SAY:",
            "- Summarise: your turn is one station in the games rotation.",
            "- Read the three steps with me. Everyone, together, on three.",
            "",
            "TEACHER NOTES:",
            "Summarise 'You Do' in the DCE learning model: two 8-minute rotation",
            "rounds - Your Turn, Lucky Dip and the teacher table for check-ins.",
        ]),
    you_do_1=you_do,
    you_do_2=None,
    after_you_do=[rotation],
    exit_prompt="Answer both on your whiteboard. Give a reason.",
    exit_questions=("Graph Builder: the scale goes up in 2s. The 5 column stops "
                    "halfway between 4 and 6. How many 5s?",
                    "Zoe picked the only yellow and kept it. She says yellow is "
                    "still unlikely. Fix her mistake."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=19,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: read the scale. Question 2: find Zoe's mistake and fix it.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: (1) 5. (2) No yellow is left, so yellow is impossible now.",
        "",
        "SORT THE BOARDS:",
        "- Question 1 wrong: reading scales goes into next week's Daily Review.",
        "- Question 2 wrong: dependent events - next week's Do Now.",
    ],
    reflect_criteria=["I can read a table or a graph from a game.",
                      "I can use a chance word and give a reason.",
                      "I can explain if a game is fair."],
    reflect_question="Turn and talk: which maths helped you win? What will you "
                     "do next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: which maths helped you win today? What",
        "  will you do next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Metacognition close: planning (which tool?), monitoring (does my answer",
        "make sense?), evaluating (what will I do next time?).",
    ],
)
