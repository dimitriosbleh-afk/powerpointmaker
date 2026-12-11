"""
DCE MODEL EXAMPLE - Grade 2 Session 4: Legs on the Farm.

An explicitly taught problem-solving lesson: be organised (a table that
changes one thing at a time) to find every possible answer.

Hens have 2 legs, cows have 4. Core: VC2M2N06, VC2M2N05, VC2M2A03 (2s facts).
Floor: VC2M1N06 (equal groups with pictures). Ceiling: VC2M3A03 (4s facts),
VC2M3N08 (formulate with number sentences).
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _dce2 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

DOTS = G.dots_row


# ======================================================================================
# Daily Review - the calendar; Do Now
# ======================================================================================

def _calendar(sl, x, y, w, h):
    G.grid_rows(sl, x, y, ["M", "T", "W", "T", "F", "S", "S"],
                [["3", "4", "5", "6", "7", "8", "9"]], w=w, size=13, row_h=0.36)


def daily_review(prs):
    return G.review(
        prs, "Daily Review: The Calendar",
        "Use the calendar. Answer on your whiteboard.",
        [
            {"q": "Which day comes after Friday?", "a": "Saturday"},
            {"q": "How many days are in a week?", "a": "7 days"},
            {"q": "One week after Monday 3rd?", "a": "Monday 10th",
             "draw": _calendar},
            {"q": "How many days in 2 weeks?", "a": "14 days"},
        ],
        "The calendar: days of the week.",
        ["Monday 9th for one week later: counted the 3rd as day 1. Jump 7",
         "days from the 3rd: 3 + 7 = 10."])


def do_now(prs):
    return G.do_now(
        prs, "This Week",
        [
            {"q": "3 bags of 5 lollies. We eat 4. How many are left?",
             "a": "15, then 11"},
            {"q": "Tom says 24 children at tables of 4 need 20 tables. Fix it.",
             "a": "divide: 24 ÷ 4 = 6"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - step 1: 3 x 5 = 15. Step 2: 15 - 4 = 11.",
            "CLICK 2 - Tom took 4 away. Children sit in groups of 4: divide, 6.",
            "",
            "TEACHER NOTES:",
            "Item 2 is the Session 3 Hinge 1 error.",
        ])


# ======================================================================================
# Number Fluency - division: equal groups
# ======================================================================================

FLUENCY_MODEL = dict(
    title="I Do: 12 in Groups of 3",
    base=G.margins("Division"),
    steps=[
        ("Draw", "Q1: 12 in groups of 3. Draw 12 dots in 2 rows of 6.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 6) + DOTS(3, 1, 6)),
        ("Ring", "Ring groups of 3.",
         [("ring", 2, 1, 2, 3), ("ring", 2, 4, 2, 6), ("ring", 3, 1, 3, 3),
          ("ring", 3, 4, 3, 6)]),
        ("Count", "Count the rings: 4 groups.",
         [("t", 4, 1, "4 groups", {"span": 4, "align": "l", "size": 15,
                                   "color": RED})]),
        ("Write", "Write it: 12 ÷ 3 = 4. Check: 4 x 3 = 12.",
         cells(6, 1, "12÷3=4") + [("box", 6, 6, 6)]
         + [("t", 7, 1, "check 4x3=12", {"span": 7, "align": "l", "size": 15,
                                         "color": GREEN})]),
    ],
    notes=[
        "SAY:",
        "- 12 in groups of 3. I draw 12 dots.",
        "- I ring them in 3s, then count the rings: 4 groups.",
        "- 12 divided by 3 is 4. Check: 4 groups of 3 is 12.",
        "",
        "DO:",
        "- Count the dots in each ring aloud: 1, 2, 3.",
        "",
        "CLICK 1 - draw 12 dots.",
        "CLICK 2 - ring groups of 3.",
        "CLICK 3 - count the rings.",
        "CLICK 4 - write it and check it.",
        "",
        "TEACHER NOTES:",
        "Division as equal grouping (VC2M2N05). The check is the multiplication.",
        "",
        "ANIMATION: 4 clicks reveal the steps in order.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 15 in Groups of 5",
    base=G.margins("Division"),
    steps=[
        ("Draw", "Draw 15 dots in 3 rows of 5.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 5) + DOTS(3, 1, 5) + DOTS(4, 1, 5)),
        ("Ring", "Ring groups of 5.",
         [("ring", 2, 1, 2, 5), ("ring", 3, 1, 3, 5), ("ring", 4, 1, 4, 5)]),
        ("Write", "3 groups. 15 ÷ 5 = 3.", cells(6, 1, "15÷5=3") + [("box", 6, 6, 6)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. 15 in groups of 5 on your whiteboard.",
        "- Draw, ring, count the rings. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - 15 dots.",
        "CLICK 2 - 3 rings of 5.",
        "CLICK 3 - 15 divided by 5 = 3.",
        "",
        "WATCH FOR:",
        "- 5: wrote the size of a group, not the number of groups.",
        "",
        "ANIMATION: 3 clicks reveal the steps in order.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Equal Groups",
    worked_steps=[
        ("", "", DOTS(0, 1, 5) + DOTS(1, 1, 5)),
        ("", "", [("ring", 0, c, 1, c) for c in range(1, 6)]),
        ("", "", cells(3, 1, "10÷2=5") + [("box", 3, 6, 6)]),
    ],
    caption="10 in groups of 2 = 5",
    hints=["Draw the dots.", "Ring the groups. Count the rings.",
           "Check: 5 x 2 = 10."],
    questions=[("6 in groups of 2", "3"), ("10 in groups of 5", "2"),
               ("12 in groups of 4", "3"), ("15 in groups of 3", "5"),
               ("20 in groups of 5", "4"), ("18 in groups of 2", "9")],
    note_lines=[
        "SAY:",
        "- On whiteboards. Draw the dots, ring the groups, count the rings.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 when done.",
        "",
        "CLICK 1 to 6 - the answers, one at a time - the number of groups.",
        "",
        "TEACHER NOTES:",
        "Question 6 is halving (VC2M2A03): 18 in groups of 2 is half of 18.",
    ],
)


# ======================================================================================
# Launch - Farmer Jo's paddock
# ======================================================================================

def launch(prs):
    def draw(sl):
        G.story_card(sl, "Farmer Jo has hens (2 legs) and cows (4 legs). She sees "
                         "3 animals and 10 legs. Which animals?")
        return [
            capture(sl, lambda: G.animal(sl, 1.40, 2.70, "hen", 1.4)
                    + G.animal(sl, 3.60, 2.70, "cow", 1.4)),
            capture(sl, lambda: [textbox(
                sl, 6.20, 2.70, 6.50, 1.40,
                ["Guess: 3 cows?", "4 + 4 + 4 = 12 legs. Too many!"], size=22,
                bold=True, color=RED)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 5.40, 12.15,
                "Guessing is slow. Being organised finds every answer.", size=21,
                h=0.60)),
        ]

    return G.built(
        prs, "Farmer Jo's Paddock", "turntalk", draw,
        [
            "SAY:",
            "- Hens have 2 legs. Cows have 4 legs.",
            "- Farmer Jo sees 3 animals and 10 legs. Turn and tell: which animals",
            "  could they be?",
            "",
            "DO:",
            "- Take one guess from a pair, then test it together.",
            "",
            "CLICK 1 - a hen and a cow.",
            "CLICK 2 - test a guess: 3 cows is 12 legs.",
            "CLICK 3 - today's big idea.",
            "",
            "TEACHER NOTES:",
            "Do not solve it - it is the I Do.",
        ],
        prompt="Hens and cows. Count the legs.")


# ======================================================================================
# Vocabulary - possible, organised
# ======================================================================================

def mini_possible(sl, cx, top, cw, ch):
    G.animal(sl, cx - 1.45, top + 0.30, "cow", 0.9)
    G.animal(sl, cx - 0.45, top + 0.30, "cow", 0.9)
    G.animal(sl, cx + 0.55, top + 0.30, "hen", 0.9)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "it fits every fact", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_organised(sl, cx, top, cw, ch):
    G.grid_rows(sl, cx - 1.30, top + 0.25, ["cows", "hens"],
                [["0", "5"], ["1", "3"], ["2", "1"]], w=2.60, size=13, row_h=0.32)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "one change at a time", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Possible: an answer that fits every fact in the story.",
    "- Organised: change one thing at a time so we do not miss an answer.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "From VC2M2N06: interpret and communicate solutions in terms of the context.",
]


def vocab_possible(prs):
    def example(sl, x, y, w, h):
        G.animal(sl, x + 0.40, y + 0.30, "cow")
        G.animal(sl, x + 1.70, y + 0.30, "cow")
        G.animal(sl, x + 3.00, y + 0.30, "hen")
        textbox(sl, x + 0.30, y + 1.75, 4.80, 0.50, "3 animals, 4 + 4 + 2 = 10",
                size=20, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        for i in range(3):
            G.animal(sl, x + 0.40 + i * 1.30, y + 0.30, "cow")
        textbox(sl, x + 0.30, y + 1.75, 4.80, 0.50, "3 animals, 12 legs: not 10",
                size=20, bold=True, color=RED)

    return G.vocab(
        prs, "Possible",
        "A possible answer fits every fact in the story.",
        ["3 animals and 10 legs.", "Both facts fit."],
        ["3 animals fits,", "but 12 legs does not."],
        example, nonexample,
        ["Possible means it fits every fact.",
         "Example: 2 cows and 1 hen - 3 animals and 10 legs. Non-example: 3",
         "  cows has 12 legs, so it is not possible."],
        "Ask: is 5 hens possible for 10 legs and 3 animals? Thumbs, voices off. "
        "Expect: down - 5 animals.")


def vocab_organised(prs):
    def example(sl, x, y, w, h):
        G.grid_rows(sl, x + 0.50, y + 0.20, ["cows", "hens", "legs"],
                    [["0", "5", "10"], ["1", "3", "10"], ["2", "1", "10"]],
                    w=4.20, size=17, row_h=0.50)

    def nonexample(sl, x, y, w, h):
        for i, guess in enumerate(("3 cows?", "1 hen 4 cows?", "6 hens?",
                                   "2 cows?")):
            textbox(sl, x + 0.30 + (i % 2) * 2.40, y + 0.40 + (i // 2) * 0.90, 2.30,
                    0.60, guess, size=20, bold=True, color=RED)

    return G.vocab(
        prs, "Organised",
        "Being organised means changing one thing at a time, in order.",
        ["0 cows, then 1, then 2.", "We cannot miss one."],
        ["Random guesses.", "We might miss an answer."],
        example, nonexample,
        ["Organised means one change at a time, in order.",
         "Example: 0 cows, 1 cow, 2 cows - every row. Non-example: random",
         "  guesses jump about and miss answers."],
        "Ask: what comes after 2 cows in the table? Fingers, voices off... show "
        "me. Expect 3.")


# ======================================================================================
# I Do - an organised table
# ======================================================================================

ROWS = [["0", "5", "10", "5"], ["1", "3", "10", "4"], ["2", "1", "10", "3"]]


def i_do(prs):
    def draw(sl):
        G.story_card(sl, "10 legs. Hens (2 legs) and cows (4 legs). How many cows "
                         "and hens if there are 3 animals?")
        heads = ["cows", "hens", "legs", "animals"]
        G.grid_rows(sl, 6.80, 2.55, heads, [], w=5.90, size=17, row_h=0.55)

        def row(i):
            cells_ = ROWS[i]
            made = []
            for c, text in enumerate(cells_):
                made.append(G.W._rect(sl, 6.80 + c * 1.475, 3.10 + i * 0.55, 1.475,
                                      0.55, G.WHITE, line=CHALK, line_w=1.0))
                made.append(textbox(sl, 6.80 + c * 1.475, 3.10 + i * 0.55, 1.475,
                                    0.55, text, size=17,
                                    bold=True,
                                    color=GREEN if (i == 2 and c == 3) else BLACK,
                                    align=PP_ALIGN.CENTER,
                                    anchor=G.MSO_ANCHOR.MIDDLE))
            return made

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Start with 0 cows. 10 legs of hens: 5 hens.")
                + row(0)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.40, 2, "1 cow: 4 legs. 6 legs left: 3 hens.") + row(1)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.25, 3, "2 cows: 8 legs. 2 left: 1 hen. 3 animals!")
                + row(2) + [G.W.ring(sl, 9.75, 4.47, 5.95, 0.70, color=GREEN)]),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.10, 4, "3 cows: 12 legs. Too many - stop.")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 6.05, 12.15,
                                                "2 cows and 1 hen: 4 + 4 + 2 = 10 "
                                                "legs.", size=24, h=0.62)),
        ]

    return G.built(
        prs, "I Do: Be Organised", "teacher", draw,
        [
            "SAY:",
            "- Watch me be organised instead of guessing.",
            "- I start with 0 cows. All 10 legs are hens: 2, 4, 6, 8, 10 - 5 hens.",
            "  That is 5 animals. Not 3.",
            "- 1 cow is 4 legs. 6 legs left is 3 hens. 4 animals.",
            "- 2 cows is 8 legs. 2 legs left is 1 hen. 3 animals - that fits!",
            "- 3 cows is 12 legs. Too many, so I stop.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What do I change each row? Just the cows, one more each time.",
            "- How many legs are left for the hens?",
            "- Does this row fit every fact?",
            "",
            "CHECK (mid-model): before click 3 - boards: 2 cows have how many legs?",
            "Write it... chin it... show me. Expect 8.",
            "",
            "CLICK 1 - 0 cows, 5 hens.",
            "CLICK 2 - 1 cow, 3 hens.",
            "CLICK 3 - 2 cows, 1 hen: 3 animals.",
            "CLICK 4 - 3 cows: too many legs.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "Hands on: cow and hen cards (or counters with 4 and 2 pegs) at the",
            "front. Point back to the Our Week questions.",
        ])


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        made = []
        for i in range(2):
            made += G.animal(sl, 1.00 + i * 1.30, 3.30, "cow")
        for i in range(3):
            made += G.animal(sl, 3.70 + i * 1.30, 3.30, "hen")
        made.append(textbox(sl, 8.00, 3.35, 4.60, 1.10,
                            ["Cows: 4 + 4 = 8.", "Hens: 2 + 2 + 2 = 6. 14 legs."],
                            size=20, bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "How many legs?",
        "Farmer Jo has 2 cows and 3 hens. How many legs?",
        ["5", "10", "14", "12"], reveal,
        ("C: 8 cow legs + 6 hen legs = 14 legs.", 4.80),
        "Counting animals, not legs",
        "A counts the animals: 2 + 3 = 5. The question asks about legs. Each cow "
        "has 4 legs and each hen has 2, so count by 4s and 2s.",
        2, "I know it is 14 because ...", "C", "As")


def reteach_1(prs):
    def draw(sl):
        for i in range(2):
            G.animal(sl, 2.20 + i * 1.80, 2.60, "cow", 1.3)
        for i in range(3):
            G.animal(sl, 6.20 + i * 1.80, 2.60, "hen", 1.3)
        textbox(sl, 1.30, 4.50, 10.60, 0.60, "Count the legs: 4, 8 ... then 10, 12, 14.",
                size=22, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "Count legs, not animals: 14 legs.",
                        size=26, h=0.70)

    return G.reteach(
        prs, "Touch Every Leg", "Touch and count every leg.", draw,
        ["Count the cows' legs by 4s: 4, 8.",
         "Keep going with the hens by 2s: 10, 12, 14."],
        ["Hands on: draw the animals and tick each leg as you count.",
         "Try next on boards: 1 cow and 2 hens. Expect 8 legs."])


# ======================================================================================
# We Do - every way to make 12 legs; is 7 legs possible?
# ======================================================================================

WAYS = [["0", "6", "12"], ["1", "4", "12"], ["2", "2", "12"], ["3", "0", "12"]]


def we_do_1(prs):
    def draw(sl):
        G.story_card(sl, "12 legs. Hens and cows. Find every way.")
        G.grid_rows(sl, 3.10, 2.45, ["cows", "hens", "legs"], [], w=7.10, size=19,
                    row_h=0.60)

        def row(i):
            made = []
            for c, text in enumerate(WAYS[i]):
                made.append(G.W._rect(sl, 3.10 + c * 2.3667, 3.05 + i * 0.60, 2.3667,
                                      0.60, G.WHITE, line=CHALK, line_w=1.0))
                made.append(textbox(sl, 3.10 + c * 2.3667, 3.05 + i * 0.60, 2.3667,
                                    0.60, text, size=20, bold=True, color=BLACK,
                                    align=PP_ALIGN.CENTER,
                                    anchor=G.MSO_ANCHOR.MIDDLE))
            return made

        return [capture(sl, lambda i=i: row(i)) for i in range(4)] + [
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.70, 12.15,
                                                "4 ways. The table shows we did not "
                                                "miss one.", size=22, h=0.62))]

    return G.built(
        prs, "We Do: Every Way to Make 12 Legs", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first row: 0 cows, so 12 legs of hens - 6 hens.",
            "- Your turn: 1 cow. How many hens? Write it... chin it... show me.",
            "- Then 2 cows, then 3 cows. Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does row 1; students do rows 2 to 4 on boards.",
            "- After row 3, cold call: How did you know 2 hens? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I know it is ... hens because ...",
            "",
            "CLICK 1 - 0 cows, 6 hens (teacher).",
            "CLICK 2 - 1 cow, 4 hens.",
            "CLICK 3 - 2 cows, 2 hens.",
            "CLICK 4 - 3 cows, 0 hens.",
            "CLICK 5 - 4 ways.",
            "",
            "TEACHER NOTES:",
            "Faded example. 4 cows is 16 legs - too many, so the table stops.",
        ])


def we_do_2(prs):
    def draw(sl):
        G.story_card(sl, "Sam says he saw hens and cows with 7 legs. Is it "
                         "possible?")
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "Hen legs come in 2s. Cow legs come in 4s.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.50, 2, "Count by 2s and 4s: 2, 4, 6, 8 ... always even.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.40, 3, "7 is odd. We can never make 7.")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.60, 12.15,
                                                "Not possible: legs are always even.",
                                                size=24, h=0.62)),
        ]

    return G.built(
        prs, "We Do: Is It Possible?", "whiteboard", draw,
        [
            "SAY:",
            "- Is 7 legs possible? Thumbs up or down, voices off.",
            "- Try to make 7 on your board with hens and cows. Write it... chin",
            "  it... show me.",
            "- What do you notice about all the totals?",
            "",
            "DO:",
            "- Students try; reveal each step after the boards are scanned.",
            "- After step 2, cold call: Why can we never make 7? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is not possible because ...",
            "",
            "CLICK 1 - legs come in 2s and 4s.",
            "CLICK 2 - the totals are always even.",
            "CLICK 3 - 7 is odd.",
            "CLICK 4 - not possible.",
        ])


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        made = []
        for i in range(4):
            made += G.animal(sl, 1.00 + i * 1.30, 3.30, "cow")
        made.append(textbox(sl, 6.50, 3.35, 6.10, 1.10,
                            ["4, 8, 12, 16: 4 cows.", "16 ÷ 4 = 4."], size=20,
                            bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "Only cows",
        "Farmer Jo sees 16 legs. They are all cows. How many cows?",
        ["4", "8", "12", "64"], reveal,
        ("A: count by 4s to 16. 4 cows.", 4.80),
        "Thinking every animal has 2 legs",
        "B halves 16, as if each animal had 2 legs. Cows have 4 legs, so count "
        "by 4s: 4, 8, 12, 16 is 4 cows.",
        3, "I know it is 4 cows because ...", "A", "Bs")


def reteach_2(prs):
    def draw(sl):
        for i in range(4):
            G.animal(sl, 1.80 + i * 2.40, 2.60, "cow", 1.3)
            textbox(sl, 1.60 + i * 2.40, 4.05, 1.60, 0.50, str(4 * (i + 1)), size=28,
                    bold=True, color=RED, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.30, 11.45, "Cows: count by 4s. 16 legs = 4 cows.",
                        size=26, h=0.70)

    return G.reteach(
        prs, "Count by 4s", "Each cow adds 4 legs.", draw,
        ["Each cow brings 4 legs. Count by 4s: 4, 8, 12, 16.",
         "We counted 4 times, so 4 cows."],
        ["Hands on: groups of 4 counters for each cow.",
         "Try next on boards: 12 legs, all cows. Expect 3 cows."])


# ======================================================================================
# Summarise - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    G.animal(sl, x + 0.60, y, "hen", 0.85)
    G.animal(sl, x + 1.80, y, "cow", 0.85)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "2 cows and 1 hen. How many legs?", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Cows: 2 x 4 = 8.  Hen: 2.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "8 + 2 = 10 legs.", size=15, bold=True,
            color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your scrapbook. Start with the green Enabler.",
    "- For (e), make a table: cows, hens, legs. Change one thing at a time.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in Hinge 1.",
    "- Core Template: the cows / hens / legs table, drawn ready.",
    "- Feedback names the step: You changed one cow at a time - that is why",
    "  you found every way.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 6  (b) 8  (c) 8.",
    "Core: (d) 4 + 6 = 10  (e) 3 ways: 4 hens; 1 cow 2 hens; 2 cows  (f) 5.",
    "Extension: (g) 2 cows and 8 hens: 8 + 16 = 24  (h) 16 + 6 = 22.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) stopping at one answer: ask what happens with one more cow.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Legs on the Farm",
        "First, count the legs of each animal.   Next, change one thing at a time.   "
        "Then, check every fact fits.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.95, q_size=16,
                     a_size=15, questions=[
                         ("3 hens. How many legs?", "6 legs"),
                         ("2 cows. How many legs?", "8 legs"),
                         ("4 hens. How many legs?", "8 legs"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[
                      ("1 cow and 3 hens. How many legs?", "10 legs"),
                      ("8 legs. Find every way.", "3 ways"),
                      ("? x 4 = 20", "5"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("10 animals and 24 legs. How many cows and hens?", "2 cows, 8 hens"),
            ("Spiders have 8 legs. 2 spiders and 3 hens: how many legs?",
             "22 legs"),
            ("6 animals and 16 legs. How many cows and hens?", "2 cows, 4 hens"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    resource_key=4,
    lesson_label="Lesson 4",
    topic="Legs on the Farm: Find All the Answers",
    header_notes=[
        "SAY:",
        "- Today we help Farmer Jo count legs, and we find every answer.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 4 of 5. Legs on the Farm from the Grade 2",
        "planner, taught explicitly: the I Do models an organised table.",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (count legs, not animals), Hinge 2 (cows have 4",
        "legs), Exit Ticket.",
    ],
    review_focus="Time: The Calendar",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. The calendar.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of time, then a two-item Do Now from this week.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Division",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Division"),
    launch_title="Prior Knowledge: Farmer Jo's Paddock",
    launch_materials="Animal cards, counters",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- Cow and hen cards (or counters) on every table.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 4)),
    intention="We are learning to find all the possible answers to a problem.",
    criteria=["count the legs of hens and cows.",
              "use a table to find possible answers.",
              "explain how I know I found every answer."],
    li_notes=G.li_notes("counting in 2s and 4s with pictures (Level 1, VC2M1N06)",
                        "finding answers in an organised table (VC2M2N06)",
                        "explaining the answer in the context (VC2M2N06)"),
    word_a="Possible",
    word_b="Organised",
    mini_a=mini_possible,
    mini_b=mini_organised,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_possible,
    vocab_b=vocab_organised,
    explore_title="Legs on the Farm",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Legs on the Farm",
                          "Scrapbooks, animal cards, counters",
                          ["Count the legs of each animal.",
                           "Change one thing at a time.",
                           "Check every fact fits."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Farmer Jo has 3 cows. How many legs?",
                    "Ben says 6 legs means 6 animals. Find his mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "count the legs.", "find Ben's mistake and fix it.",
        "(1) 4 + 4 + 4 = 12 legs. (2) Animals have 2 or 4 legs: 3 hens, or 1 cow",
        "sit with them first in Session 5's You Do (count legs by 4s and 2s).",
        "sit with them first in Session 5's You Do; its Do Now revisits it too."),
    reflect_criteria=["I can count the legs of hens and cows.",
                      "I can use a table to find possible answers.",
                      "I can explain how I know I found every answer."],
    reflect_question="Turn and talk: how did the table help? What will you do "
                     "next time?",
    reflect_notes=G.reflect_notes("Next session: review the week and play games."),
)
SESSION_4["exit_notes"].insert(10, "and 1 hen.")
