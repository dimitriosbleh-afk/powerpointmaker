"""
DCE MODEL EXAMPLE - Grade 1 (Discovery 1) Session 1: Addition, counting on.

Core: VC2M1N04 (add within 20 using a variety of strategies), extended past 20
as the planner does. Floor: VC2MFN05 (join small collections and count).
Ceiling: VC2M2N04 (two-digit numbers, number sentences).

Critical feature: start at the bigger number, keep it in your head, and say the
NEXT number as the first count.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _dce1 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

DOTS = G.dots_row

# ======================================================================================
# Daily Review - o'clock times
# ======================================================================================


def _clock(hour, minute=0):
    def draw(sl, x, y, w, h):
        G.clock(sl, x + w - 1.30, y - 0.05, 1.20, 1.20, hour, minute)
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: O'clock",
        "Long hand on 12 means o'clock. The short hand tells the hour. Clocks 3 and "
        "4 show 7 o'clock.",
        [
            {"q": "What time is it?", "a": "4 o'clock", "draw": _clock(4)},
            {"q": "What time is it?", "a": "12 o'clock", "draw": _clock(12)},
            {"q": "1 hour later?", "a": "8 o'clock", "draw": _clock(7)},
            {"q": "3 hours earlier?", "a": "4 o'clock", "draw": _clock(7)},
        ],
        "O'clock times. Long hand first, then the short hand.",
        ["Reading the long hand as the hour (12 o'clock for 4 o'clock): finger",
         "on the short hand, say the number it points to.",
         "3 hours earlier: count the short hand BACK 3 numbers - 6, 5, 4."])


# ======================================================================================
# Number Fluency - addition (Y1-T4W9-S1): make ten, doubles, tens and ones
# ======================================================================================

FLUENCY_FOCUS = "Addition"

FLUENCY_MODEL = dict(
    title="I Do: 8 + 7",
    base=G.margins("Addition"),
    steps=[
        ("Draw", "Draw 8 dots in a row. Draw 7 dots under it.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 8) + DOTS(3, 1, 7, ORANGE)),
        ("Make ten", "8 needs 2 more to make 10. Move 2 up: 8 + 2 = 10.",
         DOTS(2, 9, 10, ORANGE) + [("ring", 2, 1, 2, 10, RED),
                                   ("x", 3, 1), ("x", 3, 2)]),
        ("Count", "10 and 5 more: 11, 12, 13, 14, 15.",
         [("t", 4, 1, "10 and 5", {"span": 5, "align": "l", "size": 15,
                                  "color": RED})]),
        ("Write", "Write it: 8 + 7 = 15. Box the answer.",
         cells(6, 1, "8+7=15") + [("box", 6, 5, 6)]),
    ],
    notes=[
        "SAY:",
        "- Watch me add 8 and 7. I draw it, then I write it.",
        "- 8 needs 2 more to make 10. I take 2 from the 7. Now I have 10 and 5.",
        "- 10 and 5 is 15.",
        "",
        "DO:",
        "- Point to each dot you move.",
        "",
        "CLICK 1 - draw 8 and 7.",
        "CLICK 2 - move 2 up to make ten.",
        "CLICK 3 - 10 and 5.",
        "CLICK 4 - write 8 + 7 = 15 and box it.",
        "",
        "TEACHER NOTES:",
        "Make ten is the strategy the scope and sequence row chooses. A double",
        "(7 + 7 + 1) is also right - accept it.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 9 + 6",
    base=G.margins("Addition"),
    steps=[
        ("Draw", "Draw 9 dots. Draw 6 dots under it.",
         [("t", 2, 0, "Q1", SQ)] + DOTS(2, 1, 9) + DOTS(3, 1, 6, ORANGE)),
        ("Make ten", "9 needs 1 more. Move 1 up: 10.",
         DOTS(2, 10, 10, ORANGE) + [("ring", 2, 1, 2, 10, RED), ("x", 3, 1)]),
        ("Count", "10 and 5 more: 15.",
         [("t", 4, 1, "10 and 5", {"span": 5, "align": "l", "size": 15,
                                  "color": RED})]),
        ("Write", "9 + 6 = 15.", cells(6, 1, "9+6=15") + [("box", 6, 5, 6)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. 9 plus 6. Draw it on your whiteboard like mine.",
        "- Make ten first, then count on.",
        "- Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 60 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - 9 and 6 drawn.",
        "CLICK 2 - 1 moved up to make ten.",
        "CLICK 3 - 10 and 5.",
        "CLICK 4 - 9 + 6 = 15.",
        "",
        "WATCH FOR:",
        "- 14: counted the 9 again as the first count.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Make Ten to Add",
    worked_steps=[
        ("", "", DOTS(0, 1, 7) + DOTS(1, 1, 5, ORANGE)),
        ("", "", DOTS(0, 8, 10, ORANGE) + [("ring", 0, 1, 0, 10, RED)]),
        ("", "", cells(3, 1, "7+5=12") + [("box", 3, 5, 6)]),
    ],
    caption="7 + 5 = 12",
    hints=["7 needs 3 to make 10.", "10 and 2 more is 12.",
           "Green Q1-2, yellow Q3-4, red Q5-6."],
    questions=[("6 + 4", "10"), ("3 + 5", "8"), ("7 + 7", "14"),
               ("51 + 8", "59"), ("36 + 27", "63"), ("9 + 9 + 2", "20")],
    note_lines=[
        "SAY:",
        "- On whiteboards, one at a time. Six questions. Pick your colour: green 1 and 2, yellow",
        "  3 and 4, red 5 and 6. Try more than one colour if you can.",
        "",
        "DO:",
        "- 4 minutes. Reveal the answers one at a time. Tick or fix.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Mild 6 + 4, 3 + 5; Core 7 + 7, 51 + 8; Spicy 36 + 27 (row Y1-T4W9-S1)",
        "and 9 + 9 + 2. Choosing a level is the Discovery 1 routine (self-efficacy).",
    ],
)


# ======================================================================================
# Launch - ducks on the pond
# ======================================================================================

def launch(prs):
    def draw(sl):
        G.story_card(sl, "9 ducks are on the pond. 6 more ducks land. How many ducks "
                         "now?")
        first = G.groups(sl, 1.60, 2.70, 1, 9, d=1.70, dot=0.30, colour=BLUE)
        del first
        return [
            capture(sl, lambda: [s for g in G.groups(sl, 4.10, 2.70, 1, 6, d=1.70,
                                                     dot=0.30, colour=ORANGE)
                                 for s in g]
                    + [textbox(sl, 6.20, 3.05, 6.20, 1.00,
                               "Joining: two groups come together.", size=22,
                               bold=True, color=CHALK)]),
            capture(sl, lambda: V.answer_banner(sl, 1.60, 4.90, 9.80,
                                                "9 + 6 = 15 ducks", size=28, h=0.70)),
        ]

    return G.built(
        prs, "Ducks on the Pond", "whiteboard", draw,
        G.answer_line("15 ducks") + [
            "SAY:",
            "- Nine ducks are on the pond. Then six more ducks land.",
            "- How many ducks are on the pond now? 10 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- SCAN boards. 80%+ -> cold call: did you count every dot, or start at",
            "  nine? Less -> count on from nine together on the board track, re-ask.",
            "",
            "CLICK 1 - the 6 ducks land: joining.",
            "CLICK 2 - 9 + 6 = 15.",
            "",
            "TRAP: counting only the new ducks. Fix: hand on both groups, child counts",
            "on from nine.",
            "",
            "TEACHER NOTES:",
            "Joining story that crosses ten, so counting on past 10 has a reason. SC1.",
        ],
        prompt="Is it joining, taking away, equal groups or sharing?")


# ======================================================================================
# Vocabulary - count on, total
# ======================================================================================

def mini_count_on(sl, cx, top, cw, ch):
    G.op_chip(sl, cx - 1.55, top + 0.55, "8", 0.75, fill=G.GREEN_BAND)
    textbox(sl, cx - 0.70, top + 0.60, 2.60, 0.70, "9, 10, 11", size=28, bold=True,
            color=ORANGE)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "start at 8, keep counting",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_total(sl, cx, top, cw, ch):
    for g in G.groups(sl, cx - 1.60, top + 0.40, 2, 4, d=1.00, dot=0.17, gap=0.30,
                      colour=BLUE):
        pass
    textbox(sl, cx + 0.85, top + 0.55, 1.20, 0.70, "= 8", size=30, bold=True,
            color=BLACK)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "how many altogether", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Count on: start at a number and keep counting forward.",
    "- Total: how many altogether.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Both from VC2M1N04 (add using a variety of calculation strategies).",
]


def vocab_count_on(prs):
    def example(sl, x, y, w, h):
        G.hops_picture(sl, x + 0.30, y + 1.50, 4.70, 6, 12, 8, 3)

    def nonexample(sl, x, y, w, h):
        G.track_jumps(sl, x + 0.30, y + 1.50, 4.70, 6, 12, 8, 0)
        textbox(sl, x + 0.20, y + 0.25, 4.90, 0.60, "8, 9, 10 - says 8 again", size=22,
                bold=True, color=RED)

    return G.vocab(
        prs, "Count on",
        "Count on: start at a number and keep counting forward.",
        ["8 + 3: start at 8.", "Say 9, 10, 11. Total 11."],
        ["8, 9, 10 counts 8 twice.", "That gives 10 - one short."],
        example, nonexample,
        ["Count on: start at a number and keep counting forward.",
         "Example: 8 plus 3. 8 is in my head. 9, 10, 11.",
         "Non-example: 8, 9, 10. That counts the 8 again."],
        "Ask: count on from 17 with me, four more. Everyone, together, on three. "
        "Expect: 18, 19, 20, 21.")


def vocab_total(prs):
    def example(sl, x, y, w, h):
        G.groups(sl, x + 0.60, y + 0.60, 1, 9, d=1.60, dot=0.24, colour=BLUE)
        G.groups(sl, x + 2.60, y + 0.60, 1, 6, d=1.60, dot=0.24, colour=ORANGE)

    def nonexample(sl, x, y, w, h):
        G.groups(sl, x + 1.70, y + 0.60, 1, 6, d=1.60, dot=0.24, colour=ORANGE)

    return G.vocab(
        prs, "Total",
        "The total is how many altogether.",
        ["9 ducks and 6 ducks.", "Total: 15 ducks."],
        ["Only the 6 new ducks.", "6 is not the total."],
        example, nonexample,
        ["The total is how many altogether.",
         "Example: 9 ducks and 6 more, 15 altogether.",
         "Non-example: 6. That only counts the new ducks."],
        "Ask: 10 red and 4 blue pencils. What is the total? Write it... Chin it... "
        "Show me. Expect: 14.")


# ======================================================================================
# I Do - 8 + 7, then 6 + 17 (start at the bigger number)
# ======================================================================================

def i_do_1(prs):
    return G.count_slide(
        prs, "I Do: 8 + 7", "teacher", 8, 7, False, 5, 16,
        ["8 is the bigger number. 8 is in my head. Ring it.",
         "Count on, a finger for each jump: 9, 10, 11.",
         "Keep going past 10: 12, 13, 14, 15. That is 7 jumps."],
        "8 + 7 = 15",
        G.answer_line("15") + [
            "SAY:",
            "- Eight is the bigger number, so eight is already in my head.",
            "- I count on seven. Nine, ten, eleven. I keep going past ten.",
            "- Twelve, thirteen, fourteen, fifteen. Seven fingers, seven counts.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which number is bigger? Start there.",
            "- What is the NEXT number? That is my first count.",
            "- Have I got a finger up for every jump?",
            "",
            "CHECK (mid-model): before click 3 - boards: I am at 11. How many more",
            "jumps? Write it... Chin it... Show me. Expect: 4.",
            "",
            "CLICK 1 - 8 ringed: start here.",
            "CLICK 2 - 9, 10, 11.",
            "CLICK 3 - 12, 13, 14, 15.",
            "CLICK 4 - 8 + 7 = 15.",
            "",
            "TRAP: stopping at 10, or saying 8 as the first count. Fix: finger stays",
            "on 8, one finger up per count, child redoes.",
            "EXTENSION: Is 7 + 8 the same answer? Do you need to count again?",
            "HELP: real counters - 8 in a pile, child adds 7 one at a time.",
            "",
            "TEACHER NOTES:",
            "Critical feature: the first count is the number AFTER the start. SC2.",
        ],
        prompt="8 + 7. Start at the bigger number and count on.", split=3)


def i_do_2(prs):
    return G.count_slide(
        prs, "I Do: 6 + 17", "teacher", 17, 6, False, 15, 26,
        ["17 is bigger than 6. Start at 17, not 6. Ring it.",
         "Count on 6: 18, 19, 20.",
         "Keep going: 21, 22, 23."],
        "6 + 17 = 23",
        G.answer_line("23 - start at 17") + [
            "SAY:",
            "- Six plus seventeen. Starting at six means seventeen counts. Too many.",
            "- I start at the bigger number, seventeen. Eighteen, nineteen, twenty,",
            "  twenty-one, twenty-two, twenty-three.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is the bigger number first or second? It does not matter - I start",
            "  at the bigger one.",
            "- How many jumps? 6.",
            "",
            "CHECK (mid-model): before click 1 - boards: which number do I start at?",
            "Write it... Chin it... Show me. Expect: 17.",
            "",
            "CLICK 1 - 17 ringed.",
            "CLICK 2 - 18, 19, 20.",
            "CLICK 3 - 21, 22, 23.",
            "CLICK 4 - 6 + 17 = 23.",
            "",
            "TRAP: always starting at the first number. Fix: circle the bigger number",
            "first, child says it, then counts on.",
            "EXTENSION: Why is starting at 17 faster than starting at 6?",
            "HELP: child circles the bigger number on a card before counting on.",
            "",
            "TEACHER NOTES:",
            "Second model: the bigger number second, the answer past 20. SC2, SC3.",
        ],
        prompt="6 + 17. Which number do we start at?")


# ======================================================================================
# CFU 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        return G.hops_picture(sl, 1.20, 4.10, 10.60, 6, 13, 7, 5)

    return G.hinge(
        prs, "7 + 5. Which count is right?",
        "Three children counted on from 7 to add 5. Which count is right?",
        ["7, 8, 9, 10, 11", "8, 9, 10, 11, 12", "8, 9, 10, 11", "6, 7, 8, 9, 10"],
        reveal, ("B: 8, 9, 10, 11, 12. So 7 + 5 = 12.", 4.85),
        "Saying the start number as the first count",
        "A starts the count at 7, so it lands on 11 - one short. 7 is already in our "
        "head; the first count is the next number, 8.",
        2, "I know it is B because ...", "B", "As",
        teacher=["Decision point 1. Under 80% means the We Do starts with fingers",
                 "held up for each count. C stops one count early; D counts",
                 "backwards."])


def reteach_1(prs):
    def draw(sl):
        G.groups(sl, 1.30, 2.40, 1, 7, d=1.70, dot=0.30, colour=BLUE)
        textbox(sl, 3.20, 2.70, 3.50, 1.00, "7 in my head", size=26, bold=True,
                color=BLUE)
        for i in range(5):
            G.op_chip(sl, 6.70 + i * 1.10, 2.75, str(8 + i), 0.90, fill=ORANGE)
        textbox(sl, 1.30, 4.40, 10.60, 0.60,
                "One counter, one count: 8, 9, 10, 11, 12.", size=22, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "7 + 5 = 12", size=28, h=0.70)

    return G.reteach(
        prs, "Count On With Counters",
        "7 counters in a cup. Add 5 counters, one at a time.", draw,
        ["7 is in the cup. I do not count them again.",
         "I drop in one counter and say 8. Then 9, 10, 11, 12."],
        ["Hands on: a cup with 7 counters and 5 more per pair. Drop and count.",
         "Try next on boards: 9 + 4. Expect 13."])


# ======================================================================================
# We Do - 7 + 8 (teacher starts), 5 + 16 (class leads)
# ======================================================================================

def we_do_1(prs):
    return G.count_slide(
        prs, "We Do: 7 + 8", "whiteboard", 8, 7, False, 6, 17,
        ["I start: 8 is bigger. 8 is in my head.",
         "You count on: 9, 10, 11, 12.",
         "Keep going: 13, 14, 15."],
        "7 + 8 = 15",
        G.answer_line("start at 8. 8 + 7 = 15") + [
            "SAY:",
            "- I will do step 1. Eight is bigger, so I start at eight.",
            "- You count on seven on your number track. How many altogether?",
            "  12 seconds. Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Teacher does step 1; students do the jumps on boards.",
            "- SCAN every board, back row first. 80%+ -> cold call one board: which",
            "  number did you start at? Then: do you agree? Add one thing.",
            "  Less -> count on together on the board track, a finger for each",
            "  count, re-ask.",
            "",
            "STEM for the cold call: I know it is 15 because ...",
            "",
            "CLICK 1 - 9, 10, 11, 12.",
            "CLICK 2 - 13, 14, 15.",
            "CLICK 3 - 7 + 8 = 15.",
            "",
            "TRAP: starting at 7 because it comes first. Fix: ring the bigger",
            "number, child counts on again.",
            "EXTENSION: write the turnaround fact, 8 + 7 = 15.",
            "HELP: the table number track, a finger for each count.",
            "",
            "TEACHER NOTES:",
            "Faded example: the teacher does the first step only. SC2.",
        ],
        prompt="7 + 8. I start, you finish.", split=4, first_click=False)


def we_do_2(prs):
    return G.count_slide(
        prs, "We Do: 5 + 16", "whiteboard", 16, 5, False, 14, 23,
        ["Start at the bigger number: 16.", "Count on 5: 17, 18, 19.",
         "Keep going: 20, 21."],
        "5 + 16 = 21",
        G.answer_line("start at 16. 16 + 5 = 21") + [
            "SAY:",
            "- Your turn to do every step. Which number do you start at?",
            "- Count on. How many altogether? 12 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Students lead; reveal each step after the boards are scanned.",
            "- SCAN back row first. 80%+ -> reveal. Less -> count on together on the",
            "  board track, re-ask.",
            "",
            "CLICK 1 - 16 ringed.",
            "CLICK 2 - 17, 18, 19.",
            "CLICK 3 - 20, 21.",
            "CLICK 4 - 5 + 16 = 21.",
            "",
            "TRAP: losing count past 20. Fix: a finger for each count on the table",
            "track, child counts on again.",
            "EXTENSION: 18 + 6 and 14 + 9 - same way.",
            "HELP: child circles 16 on the track first.",
            "",
            "TEACHER NOTES:",
            "Fully faded. SC2, SC3.",
        ],
        prompt="5 + 16. You do every step.")


# ======================================================================================
# CFU 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        return G.hops_picture(sl, 1.20, 4.10, 10.60, 15, 24, 16, 7)

    return G.hinge(
        prs, "Mia's stickers",
        "Mia has 7 stickers. She gets 16 more. How many stickers now?",
        ["9", "23", "22", "24"], reveal,
        ("B: start at 16, count on 7. 16 + 7 = 23.", 4.85),
        "Counting the 16 again",
        "C counts 16, 17, 18 ... and lands on 22: the 16 is already in our head, so "
        "the first count is 17. A took away (16 - 7); D lost count past 20.",
        3, "I know it is 23 because ...", "B", "Cs",
        teacher=["Decision point 2: before Your Turn. Under the bar: those boards",
                 "work with the teacher on the floor with a number track first."])


def reteach_2(prs):
    def draw(sl):
        G.hops_picture(sl, 1.20, 4.00, 10.60, 15, 24, 16, 7)
        textbox(sl, 1.30, 2.30, 10.60, 0.60,
                "Finger on 16. Seven jumps, seven fingers: 17, 18, 19, 20, 21, 22, 23.",
                size=20, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "16 + 7 = 23", size=28, h=0.70)

    return G.reteach(
        prs, "Finger on the Track",
        "16 + 7 on the number track.", draw,
        ["My finger starts ON 16. I do not count it.",
         "Every jump, one finger goes up. Seven fingers - stop."],
        ["Hands on: a 1-30 number track per child.",
         "Try next on boards: 15 + 6. Expect 21."])


# ======================================================================================
# You Do (Apply) - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    G.track_jumps(sl, x + 0.10, y + 0.45, w - 0.20, 0, 10, 0, 0, label_size=12)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "6 + 17", size=16, bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Start at 17: 18, 19, 20, 21, 22, 23.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "6 + 17 = 23", size=16, bold=True, color=GREEN)


YOU_DO_NOTES = [
    "ANSWER: (a) 12 (b) 18 (c) 13 (d) 21 (e) 23 (f) 24 (g) 33 (h) 19",
    "",
    "SAY:",
    "- Your turn, in your scrapbook. Start with the green Enabler.",
    "- Every question: find the bigger number, start there, count on.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in CFU 1.",
    "- Hands on: number tracks and counters on every table.",
    "- Enabling Scaffold: the tracks drawn. Core Template: a 0-30 track for",
    "  each Core question.",
    "- Early finishers: Roll to 120 (roll a dice, count on, colour).",
    "- Feedback names the step: You started at the bigger number - that is why",
    "  you only needed 5 counts.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 9 + 3 = 12  (b) 14 + 4 = 18  (c) 8 + 5 = 13.",
    "Core: (d) 8 + 13 = 21  (e) 5 + 18 = 23  (f) 15 + 9 = 24 ducks.",
    "Extension: (g) 27 + 6 = 33  (h) 19 (19 + 6 = 25).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) answered 22: counted the 18 again.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Count On",
        "First, find the bigger number.   Next, count on.   Then, write the number "
        "sentence.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.85, q_size=19,
                     a_size=17, questions=[("9 + 3 = ?", "12"), ("14 + 4 = ?", "18"),
                                           ("5 + 8 = ?", "13")]),
        core=dict(label="Core", worked=_worked, ex_h=1.40, q_size=18, a_size=17,
                  questions=[("8 + 13 = ?", "21"), ("5 + 18 = ?", "23"),
                             ("15 ducks. 9 more come. How many now?", "24 ducks")]),
        extension=dict(label="Extension", q_size=18, a_size=17, questions=[
            ("27 + 6 = ?", "33"), ("? + 6 = 25", "19"), ("8 + 9 + 3 = ?", "20")]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Addition: Counting On",
    header_notes=[
        "SAY:",
        "- This week we practise all four ways to work with numbers. Today is",
        "  adding.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 1 of 5. Revision at a harder level: counting on",
        "from the bigger number, past 10 and past 20.",
        "",
        "PRIOR KNOWLEDGE: joining small collections (Foundation). If counting on",
        "feels new to some students, the re-teach slides start from counters.",
        "",
    ] + F.dce_timing() + [
        "Short of time: keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: CFU 1 (the first count), CFU 2 (start at the bigger",
        "number), Exit Ticket.",
    ],
    review_focus="Time: O'clock",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. O'clock times.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier in the term. About 5 minutes.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Addition"),
    launch_title="Prior Knowledge: Ducks on the Pond",
    launch_materials="Number tracks, counters",
    launch_notes=[
        "SAY:",
        "- For the I Do you need your whiteboard. Number tracks on the table.",
        "",
        "DO:",
        "- A 1-30 number track per child; draw a big one on the board.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 1)),
    intention="We are learning to add numbers to 30 by counting on.",
    criteria=["add two numbers to 20 by counting on.",
              "start at the bigger number and count on past 10.",
              "add numbers to 30 and write the number sentence."],
    li_notes=G.li_notes("adding within 20 (Foundation to Year 1, VC2M1N04)",
                        "starting at the bigger number past 10 (VC2M1N04)",
                        "adding to 30 with a number sentence (VC2M2N04)"),
    word_a="Count on",
    word_b="Total",
    mini_a=mini_count_on,
    mini_b=mini_total,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_count_on,
    vocab_b=vocab_total,
    explore_title="Count On to Add",
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Count On",
                          "Scrapbooks, number tracks, counters",
                          ["Find the bigger number.", "Count on.",
                           "Write the number sentence."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("9 frogs. 17 more frogs hop in. How many frogs now?",
                    "Ali did 8 + 5. He counted 8, 9, 10, 11, 12 and said 12. Find "
                    "his mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "how many frogs.", "find Ali's mistake and fix it.",
        "(1) 26 frogs: start at 17, count on 9. (2) Ali counted the 8 again: 9, "
        "10, 11, 12, 13. 8 + 5 = 13.",
        "they start Session 2 on the floor with a number track (Do Now).",
        "Session 2's Do Now has the same mistake with new numbers - sit with them."),
    reflect_criteria=["I can add two numbers to 20 by counting on.",
                      "I can start at the bigger number and count on past 10.",
                      "I can add numbers to 30 and write the number sentence."],
    reflect_question="Turn and tell: why do we start at the bigger number? What "
                     "will you do next time?",
    reflect_notes=G.reflect_notes("Next session: counting back to take away."),
)
