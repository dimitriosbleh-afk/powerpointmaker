"""
DCE MODEL EXAMPLE - Grade 1 (Discovery 1) Session 5: the Friday option Games.

The Discovery 1 planner's game day, rebuilt to the one-option Friday: two games
taught in the I Do and We Do, then played in the You Do (Apply). No rotation.

    I Do    Which Way Is It? (finger key: 1 join, 2 take away, 3 equal groups,
            4 share), then Biggest Total Wins (turn two cards, add, bigger total
            keeps them)
    CFU 1   a take-away story: which number sentence is right?
    We Do   a Which Way Is It? round, then a Biggest Total Wins round
    CFU 2   which pair of cards wins?
    You Do  pairs play Biggest Total Wins with playing cards and record each
            round, then the game maths on the one Your Turn slide

Core: VC2M1N04, VC2M1N06. Floor: VC2MFN05, VC2MFN06. Ceiling: VC2M2N04.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Pt

import _catch_frames as F
import _frac_vis as V
import _dce1 as G
import _dce1_s1 as S1
import _dce1_s4 as S4
from _catch_lib import (BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape,
                        capture, textbox)

WAYS = [("1", "join", G.TEAL), ("2", "take away", ORANGE),
        ("3", "equal groups", BLUE), ("4", "share", G.PURPLE)]

# ======================================================================================
# Daily Review - regular and irregular polygons
# ======================================================================================


def _shape(kind, w=1.10, h=1.00):
    def draw(sl, x, y, cw, ch):
        G.shape(sl, kind, x + cw - w - 0.15, y - 0.05, w, h)
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Regular or Irregular?",
        "Regular: all the sides and corners are the same. Answer on your whiteboard.",
        [
            {"q": "Regular or irregular?", "a": "regular pentagon",
             "draw": _shape("pentagon")},
            {"q": "Sides? Regular?", "a": "5 sides: irregular pentagon",
             "draw": _shape("irregular5")},
            {"q": "Sides? Name?", "a": "6 sides: irregular hexagon",
             "draw": _shape("irregular6")},
            {"q": "Regular or irregular?", "a": "regular: a square",
             "draw": _shape("square", 1.00, 1.00)},
        ],
        "Regular and irregular polygons. Count the sides, then check: all the same?",
        ["Calling a shape irregular because it is turned: turn the page - the sides",
         "do not change.",
         "Naming by look, not by sides: count the sides first, then name it."],
        size=22)


def do_now(prs):
    return G.do_now(
        prs, "Sharing",
        [
            {"q": "12 shared between 2 = ?", "a": "6 each"},
            {"q": "Ella shared 15 between 3 and said 3 each. Fix it.",
             "a": "5 each - 3 is the plates"},
        ],
        [
            "SAY:",
            "- Do Now, from earlier this week. Write it... Chin it... Show me.",
            "",
            "CLICK 1 - deal 12 onto 2 plates: 6 each.",
            "CLICK 2 - Ella wrote the number of plates. One plate has 5.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 4's exit ticket error with new numbers. Sit with the",
            "students who got Session 4 Question 2 wrong first in the You Do.",
        ])


# ======================================================================================
# Speedy Number Facts - odd week: + and - facts (Y1-T4W9-S5)
# ======================================================================================

QUICK_FACTS = [
    ("2 + 7", "9"), ("8 - 6", "2"), ("3 + 4", "7"), ("9 - 5", "4"), ("5 + 5", "10"),
    ("10 - 3", "7"), ("6 + 2", "8"), ("7 - 4", "3"), ("4 + 4", "8"), ("10 - 8", "2"),
    ("9 + 9", "18"), ("17 - 8", "9"), ("8 + 7", "15"), ("14 - 6", "8"),
    ("6 + 7", "13"), ("15 - 9", "6"), ("9 + 4", "13"), ("13 - 5", "8"),
    ("7 + 7", "14"), ("16 - 7", "9"),
    ("60 + 40", "100"), ("45 + 5", "50"), ("30 + 20", "50"), ("70 - 30", "40"),
    ("25 + 5", "30"), ("50 - 10", "40"), ("80 + 20", "100"), ("90 - 40", "50"),
    ("35 + 5", "40"), ("100 - 60", "40"),
]


# Whiteboards: all Years 1-2 fluency is on whiteboards, so Speedy Number Facts
# is 10 of the facts above - enough for a mini whiteboard.
SPEEDY_TEN = [
    ("2 + 7", "9"), ("8 - 6", "2"), ("5 + 5", "10"), ("10 - 3", "7"),
    ("9 + 9", "18"), ("17 - 8", "9"), ("8 + 7", "15"), ("14 - 6", "8"),
    ("30 + 20", "50"), ("70 - 30", "40"),
]

FLUENCY_MODEL = dict(
    title="Speedy Number Facts: Week 9",
    facts=SPEEDY_TEN,
    note_lines=[
        "SAY:",
        "- Speedy Number Facts on your whiteboard. Adding and taking away.",
        "- Answers only. 1 to 5 down the left, 6 to 10 down the right.",
        "- Ready... start the timer... go!",
        "",
        "DO:",
        "- Stopwatch counting UP on the board. Stop it at 2:00.",
        "- Students write their time at the bottom when they finish, then tick",
        "  or fix and write their score out of 10.",
        "- Write it... Chin it... Show me: scan the boards for the facts to",
        "  re-teach. Nothing is recorded.",
        "",
        "CLICK 1 - all 10 answers.",
        "",
        "TEACHER NOTES:",
        "Row Y1-T4W9-S5 (Term 4 benchmark). Odd week: + and - facts. 1 to 4 within",
        "10, 5 to 8 within 20, 9 and 10 tens - every student starts at 1.",
    ],
)


# ======================================================================================
# Drawing helpers - playing cards and the finger key
# ======================================================================================

def card(sl, x, y, value, w=0.95, h=1.30, colour=RED):
    box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = WHITE
    box.line.color.rgb = CHALK
    box.line.width = Pt(2.0)
    return [box, textbox(sl, x, y, w, h, str(value), size=int(h * 28), bold=True,
                         color=colour, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)]


def finger_key(sl, x, y, w=12.15, h=0.62, size=20):
    made = []
    cw = (w - 0.36) / 4.0
    for i, (num, word, fill) in enumerate(WAYS):
        made += G.op_chip(sl, x + i * (cw + 0.12), y, num, h, fill=fill)
        made.append(textbox(sl, x + i * (cw + 0.12) + h + 0.08, y, cw - h - 0.10, h,
                            word, size=size, bold=True, color=CHALK,
                            anchor=MSO_ANCHOR.MIDDLE))
    return made


# ======================================================================================
# Launch - the four ways
# ======================================================================================

def launch(prs):
    def draw(sl):
        finger_key(sl, 0.60, 2.20)
        G.story_card(sl, "24 grapes. Tom eats 8. Show me 1, 2, 3 or 4 fingers.",
                     y=3.30)
        return [
            capture(sl, lambda: V.answer_banner(
                sl, 1.60, 4.40, 9.80, "2: take away. Some go - Tom eats them.",
                size=26, h=0.70)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 5.60, 12.15, "The story tells us the way. Then we solve it.",
                size=20, h=0.58)),
        ]

    return G.built(
        prs, "Four Ways to Solve", "thumb", draw,
        G.answer_line("2 - take away") + [
            "SAY:",
            "- All week we asked: is it joining, taking away, equal groups or",
            "  sharing? Today each way has a number. Read them with me. Everyone,",
            "  together, on three.",
            "- 24 grapes. Tom eats 8. Which way? Voices off. Fingers up: 1, 2, 3 or",
            "  4. Show me... now.",
            "",
            "DO:",
            "- SCAN the fingers. 80%+ -> cold call: why 2? Less -> act it out with",
            "  counters: do some go away?",
            "",
            "CLICK 1 - 2, take away.",
            "CLICK 2 - the big idea for today.",
            "",
            "TEACHER NOTES:",
            "The finger key used in Which Way Is It? Leave it on the board all",
            "session. SC2.",
        ],
        prompt="1 join   2 take away   3 equal groups   4 share")


# ======================================================================================
# I Do - teach the two games
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        finger_key(sl, 0.60, 1.55, size=18)
        return [
            capture(sl, lambda: G.story_card(
                sl, "19 kids are on a bus. 6 more get on.", y=2.45, h=0.62)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.25, 1, "More get on - joining. Show 1 finger.", w=10.6)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.95, 2, "Solve it: start at 19, count on 6: 25.", w=10.6)
                + V.answer_banner(sl, 7.60, 3.95, 5.15, "19 + 6 = 25", size=24,
                                  h=0.60)),
            capture(sl, lambda: G.story_card(
                sl, "18 pencils shared between 3 kids.", y=4.85, h=0.62)
                + G.step_line(sl, 0.60, 5.65, 3,
                              "Shared - show 4 fingers. Deal onto 3 plates: 6 each.",
                              w=10.6)),
        ]

    return G.built(
        prs, "I Do: Which Way Is It?", "teacher", draw,
        G.answer_line("1 join, 19 + 6 = 25 | 4 share, 6 each") + [
            "SAY:",
            "- Here is game 1. I read a story. You show the way with fingers. Then",
            "  we solve it.",
            "- 19 kids on a bus, 6 more get on. More come - that is joining. One",
            "  finger. I count on from 19: 25.",
            "- 18 pencils shared between 3 kids. Shared - four fingers. I deal onto",
            "  3 plates: 6 each.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is happening in the story? Do some come, go, make groups, or get",
            "  shared?",
            "- Now which number sentence?",
            "",
            "CHECK (mid-model): before click 4 - fingers: 18 pencils shared between",
            "3 kids. Which way? Voices off, show me... now. Expect: 4.",
            "",
            "CLICK 1 - the bus story.",
            "CLICK 2 - joining: 1 finger.",
            "CLICK 3 - 19 + 6 = 25.",
            "CLICK 4 - the pencil story: share, 6 each.",
            "",
            "TRAP: choosing from a word like 'more' or 'each' without the story.",
            "Fix: act it out - do things come, go, group or share?",
            "EXTENSION: make up a story for 3 equal groups.",
            "HELP: the finger key strip on the table.",
            "",
            "TEACHER NOTES:",
            "Game 1 is the week's anchor question as a game. SC2.",
        ],
        prompt=None)


def i_do_2(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.10, 0.55,
                "Turn over 2 cards each. Add them. The bigger total keeps the cards.",
                size=21, bold=True, color=CHALK)
        return [
            capture(sl, lambda: [textbox(sl, 0.80, 2.30, 2.40, 0.50, "Me", size=24,
                                         bold=True, color=BLUE)]
                    + card(sl, 0.80, 2.90, 9) + card(sl, 1.95, 2.90, 7)),
            capture(sl, lambda: [textbox(sl, 3.30, 3.15, 3.00, 0.70, "9 + 7 = 16",
                                         size=28, bold=True, color=BLACK)]),
            capture(sl, lambda: [textbox(sl, 7.00, 2.30, 2.40, 0.50, "Partner",
                                         size=24, bold=True, color=ORANGE)]
                    + card(sl, 7.00, 2.90, 8, colour=BLACK)
                    + card(sl, 8.15, 2.90, 6, colour=BLACK)
                    + [textbox(sl, 9.50, 3.15, 3.00, 0.70, "8 + 6 = 14", size=28,
                               bold=True, color=BLACK)]),
            capture(sl, lambda: V.answer_banner(
                sl, 1.60, 5.00, 9.80, "16 is bigger than 14. I keep all 4 cards.",
                size=26, h=0.70)),
        ]

    return G.built(
        prs, "I Do: Biggest Total Wins", "teacher", draw,
        G.answer_line("16 beats 14") + [
            "SAY:",
            "- Game 2 is Biggest Total Wins. We each turn over two cards and add.",
            "- I have 9 and 7. I start at 9 and count on 7: 16.",
            "- My partner has 8 and 6: 14. 16 is bigger, so I keep all four cards.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which card is bigger? Start there and count on.",
            "- Which total is bigger? That player keeps the cards.",
            "",
            "CHECK (mid-model): before click 3 - boards: what is 8 + 6? Write it...",
            "Chin it... Show me. Expect: 14.",
            "",
            "CLICK 1 - my cards: 9 and 7.",
            "CLICK 2 - 9 + 7 = 16.",
            "CLICK 3 - partner: 8 + 6 = 14.",
            "CLICK 4 - 16 wins.",
            "",
            "TRAP: the biggest single card wins (a 10 beats 9 and 7). Fix: add both",
            "cards first, then compare totals.",
            "EXTENSION: turn over 3 cards each.",
            "HELP: cards 1 to 5 only, with a number track.",
            "",
            "TEACHER NOTES:",
            "Playing cards: Ace is 1, picture cards out. Uses counting on (Session 1).",
        ])


# ======================================================================================
# CFU 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        return G.hops_picture(sl, 1.20, 4.10, 10.60, 14, 24, 23, 8, back=True)

    return G.hinge(
        prs, "Cherries",
        "23 cherries. 8 get eaten. Which is right?",
        ["23 - 8 = 15", "23 + 8 = 31", "23 - 8 = 16", "8"], reveal,
        ("A: take away. 23 - 8 = 15.", 4.85),
        "Counting the 23 again",
        "C chose take away - right - but counted 23, 22, 21 ... and landed on 16. 23 is "
        "in our head; the first count back is 22. B joined when some were eaten.",
        2, "I know it is A because ...", "A", "Cs",
        teacher=["Decision point 1. Under 80% means the We Do starts with the",
                 "finger key and counters."])


def reteach_1(prs):
    def draw(sl):
        finger_key(sl, 0.60, 2.20)
        textbox(sl, 1.30, 3.20, 10.60, 1.10,
                ["Act it out: do things come, go, make groups, or get shared?",
                 "Cherries get eaten - they go. Take away."], size=22, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.20, 11.45, "23 - 8: 22, 21 ... 15", size=28,
                        h=0.70)

    return G.reteach(
        prs, "Act It Out",
        "23 counters are the cherries. Eat 8.", draw,
        ["I slide 8 cherries away - they are eaten. They go, so it is take away.",
         "Now count back from 23: 22, 21, 20, 19, 18, 17, 16, 15."],
        ["Hands on: 23 counters per pair. Slide 8 away and count what is left.",
         "Try next: 20 birds, 5 fly away. Which way? Expect: 2, take away, 15."])


# ======================================================================================
# We Do - a Which Way Is It? round, a Biggest Total Wins round
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        finger_key(sl, 0.60, 1.55, size=18)
        G.story_card(sl, "4 plates. 5 cakes on each plate.", y=2.45, h=0.62)
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.25, 1, "I start: equal groups - 3 fingers.", w=10.6)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.95, 2, "You solve: 5, 10, 15, 20.", w=10.6)
                + V.answer_banner(sl, 7.60, 3.95, 5.15, "20 cakes", size=24, h=0.60)),
            capture(sl, lambda: G.story_card(
                sl, "30 birds. 10 fly away.", y=4.85, h=0.62)
                + G.step_line(sl, 0.60, 5.65, 3,
                              "You choose and solve: take away, 30 - 10 = 20.",
                              w=10.6)),
        ]

    return G.built(
        prs, "We Do: Which Way Is It?", "whiteboard", draw,
        G.answer_line("3 equal groups, 20 | 2 take away, 20") + [
            "SAY:",
            "- I will do step 1: 4 plates of 5 is equal groups - 3 fingers.",
            "- You solve it on your board. 12 seconds. Write it... Chin it... Show",
            "  me.",
            "- Next story: voices off, fingers for the way... now. Then solve it.",
            "",
            "DO:",
            "- SCAN back row first. 80%+ -> cold call: how do you know it is",
            "  equal groups? Then: do you agree? Add one thing.",
            "  Less -> act it out with plates and counters, re-ask.",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - equal groups (teacher).",
            "CLICK 2 - 20 cakes.",
            "CLICK 3 - birds: take away, 20.",
            "",
            "TRAP: 4 + 5 = 9 for the cakes. Fix: draw the plates, 5 on each.",
            "EXTENSION: tell a sharing story for 20.",
            "HELP: the finger key strip and counters.",
            "",
            "TEACHER NOTES:",
            "Faded: the teacher does the first way only; the class does the second",
            "story alone. SC2.",
        ],
        prompt=None)


def we_do_2(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.10, 0.55, "Who keeps the cards?", size=22,
                bold=True, color=CHALK)
        card(sl, 0.80, 2.30, 8)
        card(sl, 1.95, 2.30, 9)
        card(sl, 7.00, 2.30, 10, colour=BLACK)
        card(sl, 8.15, 2.30, 6, colour=BLACK)
        textbox(sl, 0.80, 3.70, 2.40, 0.45, "Red player", size=20, bold=True,
                color=RED)
        textbox(sl, 7.00, 3.70, 2.60, 0.45, "Black player", size=20, bold=True,
                color=BLACK)
        return [
            capture(sl, lambda: [textbox(sl, 3.30, 2.60, 3.20, 0.70, "8 + 9 = 17",
                                         size=28, bold=True, color=BLACK)]),
            capture(sl, lambda: [textbox(sl, 9.50, 2.60, 3.20, 0.70, "10 + 6 = 16",
                                         size=28, bold=True, color=BLACK)]),
            capture(sl, lambda: V.answer_banner(
                sl, 1.60, 4.60, 9.80, "17 beats 16. Red keeps the cards.", size=26,
                h=0.70)),
        ]

    return G.built(
        prs, "We Do: Biggest Total Wins", "whiteboard", draw,
        G.answer_line("red: 17 beats 16") + [
            "SAY:",
            "- A practice round. Add the red cards and the black cards on your",
            "  board. Who keeps the cards? 15 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- SCAN back row first. 80%+ -> cold call a black-player board: why",
            "  did 10 not win? Less -> add both totals together on the board.",
            "",
            "CLICK 1 - 8 + 9 = 17.",
            "CLICK 2 - 10 + 6 = 16.",
            "CLICK 3 - red wins.",
            "",
            "TRAP: black wins because 10 is the biggest card. Fix: add both cards",
            "first, then compare.",
            "EXTENSION: change one black card so black wins.",
            "HELP: count on from the bigger card on a number track.",
            "",
            "TEACHER NOTES:",
            "Students lead the whole round. SC1.",
        ])


# ======================================================================================
# CFU 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        return (card(sl, 3.80, 3.30, 9, w=0.85, h=1.15)
                + card(sl, 4.80, 3.30, 8, w=0.85, h=1.15)
                + [textbox(sl, 5.90, 3.55, 5.00, 0.70, "9 + 8 = 17, the biggest",
                           size=26, bold=True, color=GREEN)])

    return G.hinge(
        prs, "Biggest Total Wins",
        "Which pair of cards wins?",
        ["7 + 8", "10 + 6", "9 + 8", "9 + 6"], reveal,
        ("C: 9 + 8 = 17. 7 + 8 = 15, 10 + 6 = 16, 9 + 6 = 15.", 4.85),
        "The biggest card wins",
        "B has the biggest card, 10, but 10 + 6 is only 16. We add both cards first, "
        "then compare the totals: 17 is biggest.",
        3, "I know it is C because ...", "C", "Bs",
        teacher=["Decision point 2: before the games. Under the bar: those pairs",
                 "play their first round with the teacher and a number track."])


def reteach_2(prs):
    def draw(sl):
        for i, (a, b) in enumerate(((7, 8), (10, 6), (9, 8))):
            y = 2.30 + i * 1.05
            card(sl, 1.20, y, a, w=0.70, h=0.92)
            card(sl, 2.00, y, b, w=0.70, h=0.92)
            textbox(sl, 3.00, y + 0.18, 4.00, 0.60, "%d + %d = %d" % (a, b, a + b),
                    size=24, bold=True, color=BLACK)
        V.answer_banner(sl, 0.95, 5.60, 11.45, "Add first. 17 is the biggest total.",
                        size=26, h=0.70)

    return G.reteach(
        prs, "Add, Then Compare",
        "Write every total before you choose.", draw,
        ["I add each pair first: 15, 16, 17.",
         "Then I compare the totals, not the cards. 17 wins."],
        ["Hands on: cards and a number track per pair.",
         "Try next: 9 + 9 or 10 + 7? Expect 9 + 9 (18)."])


# ======================================================================================
# You Do (Apply) - play, then the game maths
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    card(sl, x + 0.80, y, 5, w=0.55, h=0.72)
    card(sl, x + 1.45, y, 4, w=0.55, h=0.72)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Me: 9 and 7.  Partner: 8 and 6.", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "9 + 7 = 16.  8 + 6 = 14.", size=15, bold=True,
            color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "16 is bigger - I keep the cards.", size=15,
            bold=True, color=GREEN)


YOU_DO_NOTES = [
    "ANSWER: (a) 9 (b) 6 + 3 (c) 10 (d) 17 (e) 12 + 7 (f) join, 21 (g) 20 (h) any 3",
    "",
    "SAY:",
    "- Game time. Play Biggest Total Wins with your partner. Write each round on",
    "  your Game Board.",
    "- When the timer goes, answer the Your Turn questions in your scrapbook.",
    "  Start with the green Enabler.",
    "",
    "DO:",
    "- Play first: 8 minutes of Biggest Total Wins in pairs (playing cards, Ace",
    "  is 1, picture cards out). Then 6 minutes on the Your Turn questions.",
    "- Circulate: start with the students who got Session 4's exit ticket",
    "  wrong, then those who chose C in CFU 1.",
    "- Fast finishers: play Which Way Is It? in pairs - one tells a story, the",
    "  other shows the fingers and solves it.",
    "- Feedback names the step: You added both cards before you compared -",
    "  that is why you knew who won.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 5 + 4 = 9  (b) 6 + 3 = 9 beats 7 + 1 = 8  (c) 2 + 8 = 10.",
    "Core: (d) 9 + 8 = 17  (e) 12 + 7 = 19 beats 9 + 9 = 18  (f) join: 15 + 6 =",
    "21 birds.",
    "Extension: (g) 8 + 7 + 5 = 20  (h) e.g. 10 + 10, 12 + 8, 13 + 7.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Game Maths",
        "First, turn over the cards.   Next, add them.   Then, compare and write "
        "who wins.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.78, q_size=17,
                     a_size=16, questions=[("5 + 4 = ?", "9"),
                                           ("Who wins: 6 + 3 or 7 + 1?", "6 + 3 (9)"),
                                           ("2 + 8 = ?", "10")]),
        core=dict(label="Core", worked=_worked, ex_h=1.40, q_size=17, a_size=16,
                  questions=[("9 + 8 = ?", "17"),
                             ("Who wins: 12 + 7 or 9 + 9?", "12 + 7 (19)"),
                             ("15 birds. 6 more come. Which way? How many?",
                              "join: 21 birds")]),
        extension=dict(label="Extension", q_size=16, a_size=15, questions=[
            ("3 cards: 8, 7 and 5. Total?", "20"),
            ("Make 20 with 2 cards. Find 3 ways.", "10+10, 12+8, 13+7"),
            ("Who wins: 9 + 6 or 8 + 8?", "8 + 8 (16)")]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_5 = dict(
    session=5,
    lesson_label="Lesson 5",
    topic="Games Day - Which Way Is It? and Biggest Total Wins",
    header_kind="Games",
    header_notes=[
        "SAY:",
        "- Games day. Two games that use all four ways from this week.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 5 of 5 - the Friday option Games. The games are",
        "modelled (I Do) and played together (We Do), then pairs play Biggest",
        "Total Wins and answer the game maths (You Do). No rotation.",
        "",
        "MATERIALS: a pack of playing cards per pair (picture cards out), the",
        "Game Boards record sheet (one per pair), a visible timer, counters.",
        "",
    ] + F.dce_timing(friday=True) + [
        "Short of time: skip the Do Now and play one game only.",
        "",
        "DECISION POINTS: CFU 1 (which way), CFU 2 (add, then compare), Exit",
        "Ticket.",
    ],
    review_focus="Shape: Regular and Irregular Polygons",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Regular and irregular shapes.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier in the term, then a two-item Do Now from",
        "Session 4.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Speedy Number Facts",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=None,
    fluency_practice=None,
    fluency_fn=G.speedy_ten_fn,
    launch_title="Prior Knowledge: Four Ways to Solve",
    launch_materials="Playing cards, counters",
    launch_notes=[
        "SAY:",
        "- For the I Do, sit with your games partner.",
        "",
        "DO:",
        "- A pack of playing cards (picture cards out) and a Game Board per pair.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 5)),
    intention="We are learning to choose adding, taking away, equal groups or "
              "sharing to solve problems.",
    criteria=["solve adding and taking away problems to 30.",
              "tell if a problem is joining, taking away, equal groups or sharing.",
              "explain how I solved a problem."],
    li_notes=G.li_notes("adding and taking away (Foundation to Year 1, VC2M1N04)",
                        "choosing the way (VC2M1N04, VC2M1N06)",
                        "explaining the solution (VC2M2N04)"),
    word_a="Count on",
    word_b="Share equally",
    mini_a=S1.mini_count_on,
    mini_b=S4.mini_share,
    vocab_title_notes=[
        "SAY:",
        "- Two words from this week. Read them with me.",
        "- Count on: start at a number and keep counting forward.",
        "- Share equally: everyone gets the same.",
        "",
        "DO:",
        "- Choral read each word twice: everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Vocabulary review from Sessions 1 and 4 - both games use them.",
    ],
    vocab_a=S1.vocab_count_on,
    vocab_b=S4.vocab_share,
    explore_title="Play It Together",
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Game Maths",
                          "Playing cards, game boards, scrapbooks",
                          ["Turn over the cards.", "Add them.",
                           "Compare and write who wins."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("4 vases. 10 flowers in each vase. Which way? How many flowers?",
                    "Tia says 20 shared between 4 is 16, because 20 - 4 = 16. Find "
                    "her mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "the way and how many.", "find Tia's mistake and fix it.",
        "(1) equal groups: 10, 20, 30, 40 flowers. (2) Tia took away. Shared "
        "means deal onto 4 plates: 5 each.",
        "equal groups go into next week's Daily Review.",
        "sharing goes into next week's Do Now."),
    reflect_criteria=["I can solve adding and taking away problems to 30.",
                      "I can tell if a problem is joining, taking away, equal "
                      "groups or sharing.",
                      "I can explain how I solved a problem."],
    reflect_question="Turn and tell: which way was easiest for you this week? "
                     "Which needs more practice?",
    reflect_notes=G.reflect_notes("End of the week: games day."),
)
