"""Years 1-2 Number Fluency halves for 'Introduction to Slides & Fluency'.

Years 1-2 do ALL Number Fluency on mini whiteboards, never in a book (teachers'
decision, December 2026). The fluency halves teach big, neat whiteboard work and
the Write it... Chin it... Show me routine: get the board ready, draw it at the
top, write it underneath, box the answer, show, then wipe. Speedy Number Facts
is 10 facts, so it fits a whiteboard. The pictures are mini whiteboards: no
grid, no margin, no date, no title.

Scrapbooks start at the main lesson (Your Turn), so the review halves still say
scrapbook (BOOK), and the Your Turn sample is three slides, each with one easy,
one medium and one hard question.

Every operation is drawn first, then written: dots for counting, sticks for
tens, crossing out for take away, rings for 'groups of', plates for 'shared
between', rows of dots for arrays.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _catch_lib as L
import _intro_lib as I
from _intro_common import SPEEDY, check, fluency_div, sets, speedy_setup
from _intro_lib import cells, note_block

LEVEL = "Years 1-2"
OUT_NAME = "Introduction to Slides & Fluency (Years 1-2).pptx"
MIDDLE = False
ORANGE = L.ORANGE

BOOK = "scrapbook"          # Your Turn (main lesson) work goes in the scrapbook
PAPER = "whiteboard"        # every fluency picture is a mini whiteboard
SECTIONS_SLIDE = False      # no grid-book sections or cut-out tabs
LEGEND_REPLACE = {"your Fluency or Math Grid Book": "your maths scrapbook"}
MODEL_RENAME = {"Launch": "I DO", "Explore": "WE DO",
                "Summarise": "YOU DO (Apply)", "Hinge": "CFU"}
FINISH = "One at a time: Write it... Chin it... Show me. Then wipe it clean."

CONTENTS_NOTES = [
    "TEACHER NOTES:",
    "Ten short blocks for the first two weeks. Each session has a Daily Review",
    "(about 5 minutes) that teaches the slide symbols and routines, and a Number",
    "Fluency block (about 5 minutes) that teaches big, neat whiteboard work.",
    "Years 1-2 do ALL fluency on mini whiteboards, never in a book. Scrapbooks",
    "start at the main lesson (Your Turn). Copy each session's slides into the",
    "front of that day's lesson.",
    "Fluency follows the CATCH day pattern: Session 1 and 6 addition, 2 and 7",
    "subtraction, 3 and 8 multiplication, 4 and 9 division, 5 and 10 timed",
    "Speedy Number Facts, 10 facts on whiteboards (Week 1 odd: adding and taking",
    "away; Week 2 even: groups of and doubles). Click a session number to jump to it.",
]

FLUENCY_LABEL = {
    1: "Addition: draw it, then write it", 2: "Subtraction: draw and cross out",
    3: "Multiplication: groups of", 4: "Division: shared between",
    5: SPEEDY + " (timed)", 6: "Addition: tens and ones",
    7: "Subtraction: tens and ones", 8: "Multiplication: rows of (arrays)",
    9: "Division: equal groups", 10: SPEEDY + " (timed)",
}

CONTENTS_FLUENCY = {
    1: "Addition: whiteboard ready, draw then write",
    2: "Subtraction: draw and cross out",
    3: "Multiplication: groups of, neat whiteboard tips",
    4: "Division: shared between, which board is neater?",
    5: SPEEDY + ": set out, timed 10",
    6: "Addition: whiteboard ready, tens and ones",
    7: "Subtraction: tens and ones, cross out",
    8: "Multiplication: arrays, rows of",
    9: "Division: ring equal groups",
    10: SPEEDY + ": groups of and doubles, timed 10",
}

ROUTINE_2 = ("10 − 3 =", "7", "I counted back 3 from 10.")
ROUTINE_6 = ("5 + 5 =", "10", "double 5 is 10.")


def dots(row, first, last, color=None):
    return [("dot", row, c) + ((color,) if color else ()) for c in range(first, last + 1)]


def model(prs, title, steps, notes_, base=(), response="whiteboard"):
    """A worked example on a mini whiteboard."""
    return I.model_slide(prs, title, steps, notes_, base=base, response=response,
                         paper=PAPER)


# ======================================================================================
# Daily Review samples (Your Turn: three slides; whiteboard mistakes)
# ======================================================================================

YOUR_TURN_HOW = ([
    ("First, Next, Then:", "Read the steps at the top."),
    ("Three slides:", "Each one has an easy, a medium and a hard question."),
    ("Choose your level:", "Start where it feels right. Move up when you are ready."),
    ("Check:", "Answers appear one at a time. Tick or fix."),
], note_block(["Your Turn is three slides. Each slide has one easy, one medium and one",
               "hard question. Here is how to use them."],
              clicks=["read First, Next, Then.",
                      "three slides, each with an easy, a medium and a hard question.",
                      "choose your level.", "check answers as they appear."]))


def your_turn_sample(prs):
    F.you_do_three_slides(
        prs, "Your Turn: Groups of",
        "First, read the question.   Next, draw the groups.   "
        "Then, write the answer in your scrapbook.",
        dict(label="Enabler", questions=[("2 groups of 2", "4"), ("2 groups of 5", "10"),
                                         ("3 groups of 1", "3")]),
        dict(label="Core", ex_h=1.35,
             worked=lambda sl, x, y, w, h: L.textbox(
                 sl, x, y, w, h, ["3 groups of 2: draw 3 rings,", "2 dots in each.",
                                  "2, 4, 6. So 6."], size=16, bold=True),
             questions=[("4 groups of 2", "8"), ("3 groups of 5", "15"),
                        ("2 nests. 3 eggs in each nest. How many eggs?", "6 eggs")]),
        dict(label="Extension", questions=[("5 groups of 2", "10"),
                                           ("? groups of 2 = 8", "4"),
                                           ("4 groups of 5", "20")]),
        ["SAY:",
         "- Practice using the slides. Choose your level: easy, medium or hard.",
         "- Do one question in your scrapbook. Draw the groups first.",
         "- Cold call: Which level did you choose? Why?",
         "", "TEACHER NOTES:", "Reveal each answer when most of the room has it."],
        icon_name="gridbook")


SAMPLE_9 = dict(
    li="We are learning to share equally.",
    sc=["draw the dots to share.",
        "draw a ring for each group.",
        "tell a partner how many are in each group."],
    moves=[("Draw groups of", "done"), ("Share equally", "today"),
           ("Check: same in each group?", "coming")],
    exit=["6 shared between 2 =", "Find the mistake and fix it: 5 + 3 = 9"],
    answers=["3 each", "5 + 3 = 8"],
    exit_clicks=["Question 1: 3 each.", "Question 2: 5 + 3 = 8, not 9."],
)


def find_mistakes_base():
    """A messy whiteboard for 4 + 3: dots everywhere, a tiny squashed sum with no
    box, a scribble."""
    return ([("dot", 2, 1), ("dot", 4, 3), ("dot", 2, 5), ("dot", 5, 1),
             ("dot", 3, 8, ORANGE), ("dot", 6, 6, ORANGE), ("dot", 4, 11, ORANGE),
             ("scribble", 8, 1, 3),
             ("t", 9, 10, "4 + 3 = 7", {"span": 4, "align": "l", "size": 11})])


FIND_MISTAKES_SAY = "This whiteboard has three mistakes. Turn & Talk: How many can you find?"
FIND_MISTAKES = [
    ("Fix 1", "Dots all over the board. Draw them in a neat line.",
     [("ring", 1, 0, 7, 12, L.RED)]),
    ("Fix 2", "Tiny, in the corner, no box. Write it big under the dots. Box the answer.",
     [("ring", 9, 10, 9, 13, L.RED)]),
    ("Fix 3", "A scribble. Wipe it clean instead.", [("ring", 8, 1, 8, 3, L.RED)]),
]
FIND_MISTAKES_CLICKS = ["dots all over the board - draw them in a neat line.",
                        "the sum is tiny and squashed in the corner, with no box.",
                        "a scribble - wipe it clean instead."]


# ======================================================================================
# Number Fluency halves - all on whiteboards
# ======================================================================================

def choose3(prs, topic, sets_, notes_, prompt, size=24):
    I.choose3(prs, topic, sets_, notes_, prompt=prompt, size=size, finish=FINISH,
              icon_name="whiteboard")


ROUTINE_DO = "One question at a time: Write it... Chin it... Show me. Scan, then wipe."


def board_ready(prs, check_first=False):
    items = [
        ("Clean:", "Wipe your board clean."),
        ("Marker:", "Lid on until I say Go."),
        ("Eraser:", "Next to your board, not in your hand."),
        ("Flat:", "Board flat on the table. Eyes on me."),
    ]
    if check_first:
        notes_ = note_block(
            ["Is your whiteboard ready? Check each one as it appears.",
             "Thumb up if yours is ready. Hold it on your chest... show me."],
            clicks=["clean board.", "marker lid on.", "eraser beside the board.",
                    "board flat, eyes on me."])
        title = "Is your whiteboard ready?"
    else:
        notes_ = note_block(
            ["Every fluency block starts the same way: get your whiteboard ready.",
             "Do each one as it appears."],
            do=["Model with a real mini whiteboard. Years 1-2 do ALL fluency on",
                "whiteboards; scrapbooks start at the main lesson."],
            clicks=["wipe the board clean.", "marker lid on until Go.",
                    "eraser next to the board.", "board flat, eyes on me."])
        title = "Get your whiteboard ready"
    I.list_reveal(prs, title, items, notes_, response="whiteboard", size=26)


def check_board(prs):
    I.list_reveal(prs, "Check your whiteboard", [
        ("Big:", "big enough to read from the front."),
        ("Neat:", "dots in a neat line, the number sentence underneath."),
        ("Box:", "a box around the answer."),
        ("Wipe:", "wipe it clean after Show me."),
    ], note_block(
        ["Before you show me, check your board.",
         "Look at each one as it appears."],
        clicks=["big enough to read from the front.", "neat: dots in a line, sum underneath.",
                "a box around the answer.", "wipe clean after Show me."],
        teacher=["This is the neat-whiteboard check students use every day. Look for it as",
                 "you scan the boards: big, neat, boxed, wiped."]),
        response="whiteboard", size=26)


def tips_slide(prs):
    I.list_reveal(prs, "Keep your whiteboard neat", [
        ("Big:", "Use the whole board. Write big."),
        ("Top to bottom:", "Draw it at the top. Write it underneath."),
        ("Neat:", "Dots in a neat line. Numbers the right way round."),
        ("Box it:", "Draw a box around the answer."),
        ("Wipe:", "Wipe it clean only after Show me."),
    ], note_block(["Five tips for a whiteboard I can read from the front.",
                   "Turn & Talk: Which tip will help you most? Why?"],
                  clicks=["use the whole board, write big.",
                          "draw it at the top, write it underneath.",
                          "dots in a neat line, numbers the right way round.",
                          "box the answer.", "wipe only after Show me."]),
        response="whiteboard", size=24)


def neater_board(prs):
    """Turn & Talk: a messy and a neat whiteboard; the click rings the neat one."""
    sl = L.white_slide(prs, "Turn & Talk: Which whiteboard is neater? Why?",
                       icon_name="turntalk")
    cell, cols, rows = 0.42, 13, 9
    messy = I.GridBook(sl, 0.60, 1.70, cols, rows, cell, PAPER)
    messy.draw([("dot", 1, 1), ("dot", 3, 3), ("dot", 1, 6), ("dot", 4, 1),
                ("dot", 2, 9, ORANGE), ("dot", 5, 5, ORANGE), ("dot", 3, 11, ORANGE),
                ("scribble", 6, 1, 3),
                ("t", 7, 9, "4 + 3 = 7", {"span": 4, "align": "l", "size": 11})])
    neat = I.GridBook(sl, 7.05, 1.70, cols, rows, cell, PAPER)
    neat.draw(dots(2, 1, 4) + dots(2, 6, 8, ORANGE)
              + [(k, 5, c, t, {"size": 30, "bold": True}) for k, c, t in
                 [("t", 1, "4"), ("t", 2, "+"), ("t", 3, "3"), ("t", 4, "="),
                  ("t", 5, "7")]] + [("box", 5, 5, 5)])
    for x, letter in ((0.60, "A"), (7.05, "B")):
        I.bar(sl, x, 5.70, 0.75, 0.75, letter, I.OPTION_FILLS["AB".index(letter)],
              size=26)
    w, h = cols * cell, rows * cell
    L.click_reveal(sl, [L.capture(sl, lambda: [
        I.ring(sl, 7.05 - 0.12, 1.70 - 0.12, w + 0.24, h + 0.24),
        L.textbox(sl, 7.95, 5.62, 4.9, 1.0,
                  ["Dots in a neat line.", "Big sum underneath. Answer boxed."],
                  size=20, bold=True, color=L.GREEN, align=PP_ALIGN.LEFT)])])
    L.notes(sl, "\n".join(note_block(
        ["Turn & Talk: which whiteboard is neater, A or B? Tell your partner why.",
         "Start with: I think ... because ...",
         "Cold call two pairs: What would you fix on board A?"],
        clicks=["B - dots in a neat line, a big number sentence underneath, the "
                "answer boxed, no scribbles."])))
    return sl


def fluency_1(prs):
    fluency_div(prs, "Addition", whiteboard=True)
    board_ready(prs)
    model(prs, "Draw it, then write it", [
        ("Draw", "Draw 4 dots, a gap, then 3 dots, across the top.",
         dots(2, 1, 4) + dots(2, 6, 8, ORANGE)),
        ("Write", "Count them all. Write it underneath, big and neat.",
         cells(4, 1, "4+3=7")),
        ("Box it", "Draw a box around the answer.", [("box", 4, 5, 5)]),
        ("Show", "Write it... Chin it... Show me. Wipe it clean when I say.", []),
    ], note_block(
        ["Watch how I do addition on my whiteboard. First I draw it, then I write it.",
         "I draw the dots in a neat line, then write the number sentence underneath.",
         "I count all the dots, write the answer and box it. Then I show you."],
        clicks=["4 blue dots and 3 orange dots in a neat line.",
                "count them all: 7. Write 4 + 3 = 7 underneath.",
                "box the answer.",
                "Write it... Chin it... Show me. Wipe on my word."]))
    choose3(prs, "Addition", sets(
        [("2 + 1", "3"), ("3 + 2", "5"), ("4 + 1", "5")],
        [("5 + 3", "8"), ("6 + 4", "10"), ("7 + 2", "9")],
        [("6 + 6", "12"), ("7 + 5", "12"), ("9 + 3", "12")]), note_block(
            ["Choose 3 questions. You can pick from Mild, Warm or Spicy.",
             "One at a time on your whiteboard: draw the dots, write it, box the answer."],
            do=[ROUTINE_DO,
                "Look for dots in a neat line and the answer boxed before you reveal."],
            clicks=[(1, 9, "the answers, one at a time - students tick or fix as each appears.")],
            teacher=["Day 1 runs long (the routine takes time). If short of time, do one",
                     "question today and the other two tomorrow."]),
        prompt="Choose 3. Draw the dots, then write the number sentence.")
    check_board(prs)


def fluency_2(prs):
    fluency_div(prs, "Subtraction", whiteboard=True)
    model(prs, "Draw and cross out", [
        ("Step 1", "7 − 3. Draw 7 dots.", dots(2, 1, 7)),
        ("Step 2", "Take away 3: cross out 3 dots.", [("x", 2, 5), ("x", 2, 6), ("x", 2, 7)]),
        ("Step 3", "Count the dots left: 4. Write it underneath.", cells(4, 1, "7−3=4")),
        ("Box it", "Box the answer. Then Show me.", [("box", 4, 5, 5)]),
    ], note_block(
        ["For take away, I draw the first number, then cross out what goes away.",
         "I count what is left. That is the answer."],
        clicks=["draw 7 dots.", "cross out 3 of them.",
                "count what is left: 4. Write 7 - 3 = 4.", "box the 4, then Show me."]))
    choose3(prs, "Subtraction", sets(
        [("5 − 1", "4"), ("4 − 2", "2"), ("6 − 3", "3")],
        [("9 − 4", "5"), ("10 − 3", "7"), ("8 − 5", "3")],
        [("12 − 5", "7"), ("11 − 3", "8"), ("12 − 6", "6")]), note_block(
            ["Choose 3. Draw the dots, cross out, then write it.",
             "One at a time on your whiteboard, then wipe."],
            do=[ROUTINE_DO, "Look for the crossed-out dots before checking answers."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix.")]),
        prompt="Choose 3. Draw, cross out, then write it.")


def fluency_3(prs):
    fluency_div(prs, "Multiplication", whiteboard=True)
    model(prs, "Groups of", [
        ("Rings", "3 groups of 2. Draw 3 rings.",
         [("ring", 2, 1, 2, 2), ("ring", 2, 4, 2, 5), ("ring", 2, 7, 2, 8)]),
        ("Dots", "Put 2 dots in each ring.", dots(2, 1, 2) + dots(2, 4, 5) + dots(2, 7, 8)),
        ("Count", "Count by 2s: 2, 4, 6.",
         [("t", 3, 2, "2", {"color": L.RED}), ("t", 3, 5, "4", {"color": L.RED}),
          ("t", 3, 8, "6", {"color": L.RED})]),
        ("Write", "Write it: 2 + 2 + 2 = 6. Box the answer.",
         cells(5, 1, "2+2+2=6") + [("box", 5, 7, 7)]),
    ], note_block(
        ["Groups of means the same number in every group.",
         "3 groups of 2: I draw 3 rings and put 2 dots in each ring."],
        clicks=["draw 3 rings.", "2 dots in each ring.",
                "count by 2s: 2, 4, 6.", "write 2 + 2 + 2 = 6 and box it."]))
    tips_slide(prs)
    choose3(prs, "Multiplication", sets(
        [("2 groups of 2", "4"), ("2 groups of 5", "10"), ("3 groups of 1", "3")],
        [("4 groups of 2", "8"), ("2 groups of 4", "8"), ("3 groups of 3", "9")],
        [("5 groups of 2", "10"), ("3 groups of 4", "12"), ("2 groups of 6", "12")]),
        note_block(
            ["Choose 3. Draw the rings and dots first, then count."],
            do=[ROUTINE_DO, "Check every ring has the same number of dots."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix.")]),
        prompt="Choose 3. Draw the groups, then count them.", size=19)


def fluency_4(prs):
    fluency_div(prs, "Division", whiteboard=True)
    neater_board(prs)
    model(prs, "Shared between", [
        ("Plates", "6 shared between 2. Draw 2 plates.",
         [("ring", 2, 2, 2, 4), ("ring", 2, 8, 2, 10)]),
        ("Share", "Share the dots: one for you, one for you, until all 6 are gone.",
         dots(2, 2, 4) + dots(2, 8, 10)),
        ("Count", "Count one plate: 3 each.",
         [("t", 3, 3, "3", {"color": L.RED}), ("t", 3, 9, "3", {"color": L.RED})]),
        ("Write", "Write it and box the answer.",
         [("t", 5, 1, "6 shared between 2 =", {"span": 9, "align": "l", "size": 15}),
          ("t", 5, 10, "3"), ("box", 5, 10, 10)]),
    ], note_block(
        ["Shared between means everyone gets the same.",
         "6 shared between 2: I draw 2 plates and deal the dots out, one at a time."],
        clicks=["draw 2 plates.", "deal the 6 dots out: one each, until they are gone.",
                "count one plate: 3 each.", "write 6 shared between 2 = 3 and box it."]))
    choose3(prs, "Division", sets(
        [("4 shared between 2", "2"), ("6 shared between 3", "2"),
         ("2 shared between 2", "1")],
        [("8 shared between 2", "4"), ("10 shared between 2", "5"),
         ("9 shared between 3", "3")],
        [("12 shared between 3", "4"), ("10 shared between 5", "2"),
         ("12 shared between 2", "6")]), note_block(
            ["Choose 3. Draw the plates, deal out the dots, then count one plate."],
            do=[ROUTINE_DO, "Check every plate ends up with the same number."],
            clicks=[(1, 9, "the answers, one at a time - the number each plate gets.")]),
        prompt="Choose 3. Draw plates and share the dots.", size=17)


# Speedy Number Facts on whiteboards: 10 facts. Q1-4 Mild, Q5-8 Core, Q9-10 Spicy.
WEEK1_FACTS = [
    ("2 + 2", "4"), ("5 + 5", "10"), ("6 + 1", "7"), ("3 + 2", "5"),
    ("8 + 2", "10"), ("7 + 3", "10"), ("10 − 2", "8"), ("9 − 1", "8"),
    ("6 − 3", "3"), ("10 − 4", "6"),
]

WEEK2_FACTS = [
    ("2 groups of 2", "4"), ("double 3", "6"), ("double 5", "10"), ("3 groups of 2", "6"),
    ("2 groups of 5", "10"), ("double 4", "8"), ("2 groups of 10", "20"), ("double 6", "12"),
    ("3 groups of 5", "15"), ("double 10", "20"),
]

SPEEDY_CLICKS = ["wipe the board clean. Answers only.",
                 "answers 1 to 5 down the left side.",
                 "answers 6 to 10 down the right side.",
                 "mark it, write the score out of 10 and the time."]


def speedy_steps(facts):
    """The whiteboard set-out, with this session's answers."""
    left = [a for _, a in facts[:5]]
    right = [a for _, a in facts[5:]]
    label = {"size": 14}
    ans = {"span": 3, "align": "l", "size": 20}  # whole numbers on a whiteboard
    return [
        ("First", "Wipe your board clean. Answers only.", []),
        ("Next", "Answers 1 to 5 down the left side.",
         [item for r, a in enumerate(left)
          for item in [("t", 1 + r, 0, "%d." % (r + 1), label), ("t", 1 + r, 1, a, ans)]]),
        ("Then", "Answers 6 to 10 down the right side.",
         [item for r, a in enumerate(right)
          for item in [("t", 1 + r, 8, "%d." % (r + 6), label), ("t", 1 + r, 9, a, ans)]]),
        ("Last", "Mark it. Write your score and your time.",
         [("t", 8, 0, "Score: 9/10", {"span": 6, "align": "l", "size": 16}),
          ("t", 8, 8, "Time: 1:20", {"span": 6, "align": "l", "size": 16})]),
    ]


def speedy(prs, title, facts, kind, extra):
    for q, a in facts:
        check(q, a)
    I.speedy_ten(prs, title, facts, note_block(
        ["10 %s on your whiteboard. Answers only." % kind,
         "When I say Go, start. When you finish, look at the stopwatch and write "
         "your time.",
         "Ready... Go!"],
        do=["Run a stopwatch counting UP on the board. Stop it at 2:00 - the same "
            "cap every week.",
            "Students write the time showing when they finish. Not finished at 2:00?"
            " Write 2:00.",
            "One click shows all 10 answers. Students tick or fix, then write their "
            "score out of 10.",
            "Write it... Chin it... Show me: scan the boards for the facts to re-teach."],
        clicks=["all 10 answers."],
        teacher=["Years 1-2 do Speedy Number Facts on whiteboards, so it is 10 facts.",
                 "Nothing is recorded: celebrate a better time or score, not the top score."]
        + list(extra)), size=30)


def fluency_5(prs):
    fluency_div(prs, SPEEDY, ["- %s is different. It is timed." % SPEEDY],
                whiteboard=True)
    speedy_setup(prs, SPEEDY + ": Setting out", True, speedy_steps(WEEK1_FACTS),
                 base=[], clicks=SPEEDY_CLICKS, paper=PAPER, response="whiteboard")
    speedy(prs, SPEEDY + ": Adding & Taking Away", WEEK1_FACTS,
           "adding and taking away facts", [
               "Years 1-2: answers only, no drawing - these are facts to know quickly.",
               "Students who are still counting can use fingers; that is fine for now.",
               "The first time runs past 5 minutes with the set-out - expected."])


def fluency_6(prs):
    fluency_div(prs, "Addition", whiteboard=True)
    board_ready(prs, check_first=True)
    model(prs, "Tens and ones", [
        ("23", "23 + 14. Draw 23: 2 tens sticks and 3 dots.",
         [("stick", 2, 1), ("stick", 2, 2)] + dots(2, 3, 5)),
        ("14", "Draw 14 under it: 1 ten stick and 4 dots.",
         [("stick", 3, 1)] + dots(3, 3, 6)),
        ("Count", "Count the tens: 10, 20, 30. Then the ones: 31 ... 37.",
         [("t", 4, 1, "3 tens 7 ones", {"span": 6, "align": "l", "size": 15,
                                        "color": L.RED})]),
        ("Write", "Write it: 23 + 14 = 37. Box it.",
         cells(6, 1, "23+14=37") + [("box", 6, 7, 8)]),
    ], note_block(
        ["Bigger numbers have tens and ones. I draw a stick for each ten and a dot for "
         "each one.",
         "Then I count the tens, and count on the ones."],
        clicks=["draw 23: 2 sticks, 3 dots.", "draw 14: 1 stick, 4 dots.",
                "count: 3 tens and 7 ones.", "write 23 + 14 = 37 and box it."]))
    choose3(prs, "Addition", sets(
        [("10 + 3", "13"), ("10 + 6", "16"), ("20 + 4", "24")],
        [("12 + 5", "17"), ("21 + 6", "27"), ("33 + 5", "38")],
        [("32 + 25", "57"), ("41 + 36", "77"), ("24 + 13", "37")]), note_block(
            ["Choose 3. Draw tens sticks and ones dots, then write it."],
            do=[ROUTINE_DO, "Check a stick for each ten and a dot for each one."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix.")]),
        prompt="Choose 3. Draw tens and ones, then write it.")


def fluency_7(prs):
    fluency_div(prs, "Subtraction", whiteboard=True)
    model(prs, "Take away tens and ones", [
        ("36", "36 − 14. Draw 36: 3 tens sticks and 6 dots.",
         [("stick", 2, 1), ("stick", 2, 2), ("stick", 2, 3)] + dots(2, 4, 9)),
        ("Take", "Take away 14: cross out 1 ten and 4 ones.",
         [("x", 2, 3), ("x", 2, 6), ("x", 2, 7), ("x", 2, 8), ("x", 2, 9)]),
        ("Count", "Count what is left: 2 tens and 2 ones.",
         [("t", 3, 1, "2 tens 2 ones", {"span": 6, "align": "l", "size": 15,
                                        "color": L.RED})]),
        ("Write", "Write it: 36 − 14 = 22. Box it.",
         cells(5, 1, "36−14=22") + [("box", 5, 7, 8)]),
    ], note_block(
        ["Same drawing as addition: sticks for tens, dots for ones.",
         "For take away, I cross out the tens and ones that go away."],
        clicks=["draw 36: 3 sticks, 6 dots.", "cross out 1 stick and 4 dots.",
                "count what is left: 2 tens 2 ones, 22.", "write 36 - 14 = 22 and box it."]))
    choose3(prs, "Subtraction", sets(
        [("15 − 3", "12"), ("18 − 5", "13"), ("19 − 7", "12")],
        [("25 − 4", "21"), ("37 − 5", "32"), ("48 − 6", "42")],
        [("47 − 23", "24"), ("58 − 32", "26"), ("69 − 45", "24")]), note_block(
            ["Choose 3. Draw tens and ones, cross out, then write it."],
            do=[ROUTINE_DO, "Check the crossed-out sticks and dots match the number taken."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix.")]),
        prompt="Choose 3. Draw, cross out, then write it.")


def fluency_8(prs):
    fluency_div(prs, "Multiplication", whiteboard=True)
    model(prs, "Rows of: arrays", [
        ("Row 1", "2 rows of 4. Draw the first row: 4 dots.", dots(2, 1, 4)),
        ("Row 2", "Draw the next row right under it: 4 more dots.", dots(3, 1, 4)),
        ("Count", "Count by 4s, one row at a time: 4, 8.",
         [("t", 2, 6, "4", {"color": L.RED}), ("t", 3, 6, "8", {"color": L.RED})]),
        ("Write", "Write it: 4 + 4 = 8. Box it.", cells(5, 1, "4+4=8") + [("box", 5, 5, 5)]),
    ], note_block(
        ["An array is rows of dots, the same number in every row.",
         "2 rows of 4: I draw 4 dots, then 4 more right underneath."],
        clicks=["the first row of 4.", "the second row of 4.", "count by 4s: 4, 8.",
                "write 4 + 4 = 8 and box it."]))
    choose3(prs, "Multiplication", sets(
        [("2 rows of 2", "4"), ("2 rows of 3", "6"), ("3 rows of 2", "6")],
        [("2 rows of 5", "10"), ("3 rows of 3", "9"), ("4 rows of 2", "8")],
        [("3 rows of 4", "12"), ("4 rows of 5", "20"), ("5 rows of 3", "15")]),
        note_block(
            ["Choose 3. Draw the array, count by rows, then write it."],
            do=[ROUTINE_DO, "Check every row has the same number of dots, lined up."],
            clicks=[(1, 9, "the answers, one at a time - tick or fix.")]),
        prompt="Choose 3. Draw the rows, then count them.", size=20)


def fluency_9(prs):
    fluency_div(prs, "Division", whiteboard=True)
    model(prs, "Equal groups", [
        ("Dots", "8 in groups of 2. Draw 8 dots in 2 rows.",
         [("dot", r, c) for r in (2, 3) for c in (1, 3, 5, 7)]),
        ("Ring", "Ring groups of 2: one ring round each pair.",
         [("ring", 2, c, 3, c) for c in (1, 3, 5, 7)]),
        ("Count", "Count the rings: 4 groups.",
         [("t", 4, 1, "4 groups", {"span": 4, "align": "l", "size": 15, "color": L.RED})]),
        ("Write", "Write it and box the answer.",
         [("t", 6, 1, "8 in groups of 2 =", {"span": 8, "align": "l", "size": 15}),
          ("t", 6, 9, "4"), ("box", 6, 9, 9)]),
    ], note_block(
        ["Another way to share: put the dots into equal groups and count the groups.",
         "8 in groups of 2: I draw 8 dots, then ring them in 2s."],
        clicks=["draw 8 dots.", "ring them in groups of 2.", "count the rings: 4.",
                "write 8 in groups of 2 = 4 and box it."]))
    choose3(prs, "Division", sets(
        [("6 in groups of 2", "3"), ("4 in groups of 2", "2"), ("9 in groups of 3", "3")],
        [("10 in groups of 5", "2"), ("12 in groups of 3", "4"),
         ("8 in groups of 4", "2")],
        [("15 in groups of 5", "3"), ("20 in groups of 4", "5"),
         ("18 in groups of 3", "6")]), note_block(
            ["Choose 3. Draw the dots, ring the groups, count the rings."],
            do=[ROUTINE_DO, "Check each ring has the same number of dots."],
            clicks=[(1, 9, "the answers, one at a time - the number of groups.")]),
        prompt="Choose 3. Draw dots and ring the groups.", size=17)


def fluency_10(prs):
    fluency_div(prs, SPEEDY, ["- %s again. This week: groups of and doubles." % SPEEDY],
                whiteboard=True)
    speedy_setup(prs, SPEEDY + ": Get ready", False, speedy_steps(WEEK2_FACTS),
                 base=[], clicks=SPEEDY_CLICKS, paper=PAPER, response="whiteboard")
    speedy(prs, SPEEDY + ": Groups of & Doubles", WEEK2_FACTS,
           "groups of and doubles facts", [
               "Years 1-2 even-week facts: groups of 2, 5 and 10, and doubles."])


for _q, _a in WEEK1_FACTS + WEEK2_FACTS:
    check(_q, _a)
assert len(WEEK1_FACTS) == len(WEEK2_FACTS) == 10
