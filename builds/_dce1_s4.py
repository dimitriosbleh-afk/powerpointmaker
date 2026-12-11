"""
DCE MODEL EXAMPLE - Grade 1 (Discovery 1) Session 4: Division, sharing equally.

Core: VC2M1N06 (equal sharing with diagrams and materials). Floor: VC2MFN06
(sharing a small collection by dealing out). Ceiling: VC2M2N05.

Critical feature: deal ONE at a time to every plate, keep going until none are
left, then check every plate has the same. The answer is how many ON ONE
plate, not how many plates.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _wp_vis as W
import _dce1 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
from _intro_common import SQ
from _intro_lib import cells

DOTS = G.dots_row

# ======================================================================================
# Daily Review - 2D shapes
# ======================================================================================


def _shape(kind, w=1.10, h=1.00):
    def draw(sl, x, y, cw, ch):
        G.shape(sl, kind, x + cw - w - 0.15, y - 0.05, w, h)
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: 2D Shapes",
        "Count the sides and corners. Name the shape.",
        [
            {"q": "Sides? Corners? Name?", "a": "5 and 5: a pentagon",
             "draw": _shape("pentagon")},
            {"q": "Square or rectangle?", "a": "a rectangle: 2 long, 2 short",
             "draw": _shape("rectangle", 1.40, 0.75)},
            {"q": "Sides? Corners? Name?", "a": "8 and 8: an octagon",
             "draw": _shape("octagon")},
            {"q": "Sides? Corners? Name?", "a": "6 and 6: a hexagon",
             "draw": _shape("hexagon", 1.15, 1.00)},
        ],
        "2D shapes. Count the sides, then the corners, then name it.",
        ["Counting a side twice: put a finger on one corner, count round and stop",
         "when you are back.",
         "Calling every four-sided shape a square: a square has 4 sides the same."],
        size=22)


def do_now(prs):
    return G.do_now(
        prs, "Equal Groups",
        [
            {"q": "5 groups of 2 = ?", "a": "10"},
            {"q": "Ben had 2 groups of 10. He counted 2, 4. Fix it.",
             "a": "10, 20. 2 groups of 10 is 20"},
        ],
        [
            "SAY:",
            "- Do Now, from earlier this week. Write it... Chin it... Show me.",
            "",
            "CLICK 1 - 2, 4, 6, 8, 10.",
            "CLICK 2 - Ben counted by the number of groups. Count by 10s: 20.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 3's exit ticket error with new numbers. Sit with the",
            "students who got Session 3 Question 2 wrong first in the We Do.",
        ])


# ======================================================================================
# Number Fluency - division (Y1-T4W9-S4): sharing and halving
# ======================================================================================

FLUENCY_FOCUS = "Division"

FLUENCY_MODEL = dict(
    title="I Do: Half of 18",
    base=G.margins("Division"),
    steps=[
        ("Draw", "Half means shared between 2. Draw 2 rows: one for each.",
         [("t", 2, 0, "Q1", SQ), ("t", 2, 1, "A", {"color": RED}),
          ("t", 3, 1, "B", {"color": RED})]),
        ("Share", "Deal 18 dots, one to A, one to B, until all 18 are used.",
         DOTS(2, 2, 10) + DOTS(3, 2, 10)),
        ("Count", "Count one row: 9. Half of 18 is 9.",
         [("ring", 2, 2, 2, 10, RED)]),
        ("Write", "Write it: 18 ÷ 2 = 9. Box the answer.",
         cells(5, 1, "18÷2=9") + [("box", 5, 6, 6)]),
    ],
    notes=[
        "SAY:",
        "- Half of 18 means share 18 between 2.",
        "- One for A, one for B, until all 18 are gone. Each row has 9.",
        "- Half of 18 is 9. I write 18 divided by 2 is 9.",
        "",
        "DO:",
        "- Count the dots as you deal: 1, 2 ... 18.",
        "",
        "CLICK 1 - two rows, A and B.",
        "CLICK 2 - 18 dots dealt, 9 in each row.",
        "CLICK 3 - count one row: 9.",
        "CLICK 4 - write 18 divided by 2 = 9 and box it.",
        "",
        "TEACHER NOTES:",
        "Row Y1-T4W9-S4. The divide sign is a Year 2 bridge: say 'shared",
        "between' every time you write it.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 20 ÷ 4",
    base=G.margins("Division"),
    steps=[
        ("Draw", "4 people: draw 4 rows.",
         [("t", 2, 0, "Q1", SQ)] + [("t", 2 + r, 1, "ABCD"[r], {"color": RED})
                                    for r in range(4)]),
        ("Share", "Deal 20, one to each row at a time.",
         [d for r in range(4) for d in DOTS(2 + r, 2, 6)]),
        ("Count", "Count one row: 5.", [("ring", 2, 2, 2, 6, RED)]),
        ("Write", "20 ÷ 4 = 5.", cells(7, 1, "20÷4=5") + [("box", 7, 6, 6)]),
    ],
    notes=[
        "SAY:",
        "- Your turn. Share 20 between 4. Draw it on your whiteboard.",
        "- Deal one at a time, then count one row. Write it... Chin it... Show me.",
        "",
        "DO:",
        "- 60 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - 4 rows.",
        "CLICK 2 - 20 dealt.",
        "CLICK 3 - one row: 5.",
        "CLICK 4 - 20 divided by 4 = 5.",
        "",
        "WATCH FOR:",
        "- 4: wrote the number of rows. Ask: how many does ONE person get?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Share and Halve",
    worked_steps=[
        ("", "", [("t", r, 0, "ABC"[r], {"color": RED}) for r in range(3)]),
        ("", "", [d for r in range(3) for d in DOTS(r, 1, 4)]),
        ("", "", cells(4, 0, "12÷3=4") + [("box", 4, 5, 5)]),
    ],
    caption="12 shared between 3 = 4",
    hints=["Deal one at a time to A, B, C.", "Count one row: 4.",
           "Green Q1-2, yellow Q3-4, red Q5-6."],
    questions=[("Half of 8", "4"), ("Half of 6", "3"), ("24 ÷ 2", "12"),
               ("30 ÷ 10", "3"), ("36 ÷ 4", "9"), ("Half of 30", "15")],
    note_lines=[
        "SAY:",
        "- On whiteboards, one at a time. Six questions. Pick your colour: green 1 and 2, yellow",
        "  3 and 4, red 5 and 6. Draw the rows, deal, count one row.",
        "",
        "DO:",
        "- 4 minutes. Reveal the answers one at a time. Tick or fix.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Mild half of 8, half of 6; Core 24 divided by 2, 30 divided by 10; Spicy",
        "36 divided by 4 (row Y1-T4W9-S4) and half of 30.",
    ],
)


# ======================================================================================
# Dealing onto plates, one round per click
# ======================================================================================

def _plate_dots(x, y, d, k, per_row=3, dot=0.20):
    """Top-left of the k-th counter on a plate at (x, y), diameter d."""
    rows = 3
    col, row = k % per_row, k // per_row
    bw = per_row * dot + (per_row - 1) * 0.07
    bh = rows * dot + (rows - 1) * 0.07
    return (x + (d - bw) / 2.0 + col * (dot + 0.07),
            y + (d - bh) / 2.0 + row * (dot + 0.07))


def share_slide(prs, title, icon_name, total, n, texts, answer, note_lines,
                prompt=None, first_click=True, colour=ORANGE):
    """1 the empty plates, 2 deal the first rounds, 3 the rest, 4 the answer."""
    per = total // n
    d = min(1.55, (11.6 - (n - 1) * 0.35) / n)
    x0 = 0.60 + (12.2 - (n * d + (n - 1) * 0.35)) / 2.0
    half = (per + 1) // 2

    def draw(sl):
        def dealt(r0, r1):
            made = []
            for r in range(r0, r1):
                for p in range(n):
                    px, py = _plate_dots(x0 + p * (d + 0.35), 4.25, d, r)
                    made.append(W._rect(sl, px, py, 0.20, 0.20, colour, line=None,
                                        kind=MSO_SHAPE.OVAL))
            return made

        def one():
            return (G.step_line(sl, 0.60, 2.08, 1, texts[0], w=10.6)
                    + [W._rect(sl, x0 + p * (d + 0.35), 4.25, d, d, G.WHITE,
                               line=CHALK, line_w=1.5, kind=MSO_SHAPE.OVAL)
                       for p in range(n)])

        # Plates first: drawn after the counters they would hide them.
        first = [capture(sl, one)] if first_click else (one() and [])
        steps = [
            capture(sl, lambda: G.step_line(sl, 0.60, 2.73, 2, texts[1], w=10.6)
                    + dealt(0, half)),
            capture(sl, lambda: G.step_line(sl, 0.60, 3.38, 3, texts[2], w=10.6)
                    + dealt(half, per)),
            capture(sl, lambda: V.answer_banner(sl, 3.20, 6.10, 6.90, answer, size=28,
                                                h=0.66)),
        ]
        return first + steps

    return G.built(prs, title, icon_name, draw, note_lines, prompt=prompt,
                   prompt_size=26)


# ======================================================================================
# Launch - The Doorbell Rang
# ======================================================================================

def launch(prs):
    def draw(sl):
        G.story_card(sl, "12 cookies on a tray. The doorbell rings... more friends "
                         "come!")
        steps = []
        for i, (kids, each) in enumerate(((2, 6), (4, 3), (6, 2))):
            y = 2.45 + i * 1.40

            def row(y=y, kids=kids, each=each):
                made = [textbox(sl, 0.60, y + 0.25, 2.40, 0.60, "%d friends" % kids,
                                size=22, bold=True, color=CHALK)]
                for g in G.groups(sl, 3.00, y, kids, each, d=1.05, dot=0.17,
                                  gap=0.18, colour=ORANGE):
                    made += g
                made.append(textbox(sl, 10.40, y + 0.25, 2.40, 0.60, "%d each" % each,
                                    size=24, bold=True, color=GREEN))
                return made
            steps.append(capture(sl, row))
        return steps

    return G.built(
        prs, "The Doorbell Rang", "turntalk", draw,
        G.answer_line("6 each, then 3 each, then 2 each") + [
            "SAY:",
            "- In The Doorbell Rang, 12 cookies are shared - and then the doorbell",
            "  rings and more friends come.",
            "- 2 friends share 12. How many each? Turn and tell your partner.",
            "",
            "DO:",
            "- Read the book aloud if you have it. Stop at each knock and ask: how",
            "  many cookies each now? Turn and tell, partner B first, 20 seconds.",
            "- Cold call one pair each time: how do you know it is fair?",
            "",
            "CLICK 1 - 2 friends: 6 each.",
            "CLICK 2 - 4 friends: 3 each.",
            "CLICK 3 - 6 friends: 2 each.",
            "",
            "TRAP: saying the number of friends (4) as the answer. Fix: point to one",
            "plate - how many cookies on it?",
            "",
            "TEACHER NOTES:",
            "Sharing with a real context: more friends, fewer each. SC1. The book",
            "(Pat Hutchins) is optional - the slide tells the maths.",
        ],
        prompt="Is it joining, taking away, equal groups or sharing?")


# ======================================================================================
# Vocabulary - share equally, each
# ======================================================================================

def mini_share(sl, cx, top, cw, ch):
    G.groups(sl, cx - 1.60, top + 0.50, 3, 4, d=0.95, dot=0.16, gap=0.18,
             colour=BLUE)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "the same on every plate",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_each(sl, cx, top, cw, ch):
    G.groups(sl, cx - 0.60, top + 0.40, 1, 5, d=1.20, dot=0.20, colour=ORANGE)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "how many ONE gets", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two new words today. Read them with me.",
    "- Share equally: give each one the same number, with none left over.",
    "- Each: how many ONE person or plate gets.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Both from VC2M1N06 (equal sharing).",
]


def vocab_share(prs):
    def example(sl, x, y, w, h):
        G.groups(sl, x + 0.55, y + 0.55, 3, 4, d=1.25, dot=0.20, gap=0.30,
                 colour=BLUE)

    def nonexample(sl, x, y, w, h):
        G.groups(sl, x + 0.55, y + 0.55, 1, 5, d=1.25, dot=0.20, colour=BLUE)
        G.groups(sl, x + 2.10, y + 0.55, 1, 4, d=1.25, dot=0.20, colour=BLUE)
        G.groups(sl, x + 3.65, y + 0.55, 1, 3, d=1.25, dot=0.20, colour=BLUE)

    return G.vocab(
        prs, "Share equally",
        "Share equally: give each one the same number, with none left over.",
        ["12 shared between 3:", "4, 4 and 4. Fair."],
        ["12 as 5, 4 and 3.", "Not the same - not fair."],
        example, nonexample,
        ["Share equally: every plate gets the same, none left over.",
         "Example: 4, 4 and 4. Non-example: 5, 4 and 3 - not fair."],
        "Ask: thumbs up if this is fair, voices off: 6 and 6. Expect: thumbs up.")


def vocab_each(prs):
    def example(sl, x, y, w, h):
        plates = G.groups(sl, x + 0.55, y + 0.55, 3, 5, d=1.25, dot=0.20, gap=0.30)
        G.ring_around(sl, plates[0], colour=GREEN)

    def nonexample(sl, x, y, w, h):
        G.groups(sl, x + 0.55, y + 0.55, 3, 5, d=1.25, dot=0.20, gap=0.30)

    return G.vocab(
        prs, "Each",
        "Each: how many ONE person or plate gets.",
        ["15 shared between 3.", "5 each - look at ONE plate."],
        ["15 shared between 3.", "3 each? 3 is the plates."],
        example, nonexample,
        ["Each: how many one person or one plate gets.",
         "Example: 15 shared between 3 is 5 each. Non-example: 3 each - that is",
         "  the number of plates."],
        "Ask: 10 shared between 2. How many each? Write it... Chin it... Show me. "
        "Expect: 5.")


# ======================================================================================
# I Do - share 15 between 3, then 18 between 2
# ======================================================================================

def i_do_1(prs):
    return share_slide(
        prs, "I Do: Share 15 Between 3", "teacher", 15, 3,
        ["Draw 3 plates, one for each friend.",
         "Deal one at a time: one, one, one. Round and round.",
         "Keep going until all 15 are gone. Check: 5, 5, 5."],
        "15 shared between 3 is 5 each",
        G.answer_line("5 each") + [
            "SAY:",
            "- Three friends, so I draw three plates.",
            "- I deal one at a time: one for you, one for you, one for you.",
            "- All fifteen are gone. I check: five, five, five. Fair. Five each.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- How many plates? The number of friends.",
            "- Are there any left? Keep dealing.",
            "- Is every plate the same? Then it is fair.",
            "",
            "CHECK (mid-model): before click 3 - boards: how many have I dealt so",
            "far? Write it... Chin it... Show me. Expect: 9.",
            "",
            "CLICK 1 - 3 empty plates.",
            "CLICK 2 - 3 rounds dealt.",
            "CLICK 3 - 2 more rounds: 5 on each.",
            "CLICK 4 - 15 shared between 3 is 5 each.",
            "",
            "TRAP: giving handfuls, not one at a time. Fix: one counter, one plate,",
            "child deals again.",
            "EXTENSION: 15 shared between 5?",
            "HELP: real paper plates and 15 counters.",
            "",
            "TEACHER NOTES:",
            "Critical feature: one at a time, then check. SC1, SC2.",
        ],
        prompt="Share 15 counters between 3 plates.")


def i_do_2(prs):
    return share_slide(
        prs, "I Do: Share 18 Between 2", "teacher", 18, 2,
        ["Draw 2 plates first.", "Deal one at a time: 5 rounds.",
         "4 more rounds. All 18 gone. Check: 9 and 9."],
        "18 shared between 2 is 9 each",
        G.answer_line("9 each") + [
            "SAY:",
            "- Two plates. I deal one at a time until all eighteen are gone.",
            "- Nine and nine. Fair. Eighteen shared between two is nine each.",
            "- Shared between two is the same as half. Half of 18 is 9.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Draw the plates first, then deal.",
            "- Which double makes 18? 9 and 9.",
            "",
            "CHECK (mid-model): before click 4 - boards: how many on ONE plate?",
            "Write it... Chin it... Show me. Expect: 9.",
            "",
            "CLICK 1 - 2 plates.",
            "CLICK 2 - 5 rounds.",
            "CLICK 3 - 4 more rounds: 9 and 9.",
            "CLICK 4 - 18 shared between 2 is 9 each.",
            "",
            "TRAP: answering 2 (the plates). Fix: point to one plate, count it.",
            "EXTENSION: 18 shared between 3?",
            "HELP: a double: which number doubled makes 18?",
            "",
            "TEACHER NOTES:",
            "Second model: draw the plates first, then deal. SC2, SC3.",
        ],
        prompt="Share 18 counters between 2 plates.", colour=BLUE)


# ======================================================================================
# CFU 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        made = []
        for g in G.groups(sl, 2.60, 3.30, 3, 4, d=1.40, dot=0.22, gap=0.60,
                          colour=BLUE):
            made += g
        return made

    return G.hinge(
        prs, "Share 12 between 3. Which is fair?",
        "12 counters shared between 3 plates. Which plates are fair?",
        ["5, 4 and 3", "6 and 6", "3, 3, 3 and 3", "4, 4 and 4"], reveal,
        ("D: 3 plates, 4 on each. 12 shared between 3 is 4.", 4.85),
        "Not checking each plate is the same",
        "A uses all 12 but the plates are 5, 4 and 3 - not fair. B shares between 2 "
        "and C between 4: we need 3 plates. Fair means the same on every plate.",
        2, "I know it is D because ...", "D", "As",
        teacher=["Decision point 1. Under 80% means the We Do starts with the",
                 "plates drawn first."])


def reteach_1(prs):
    def draw(sl):
        for g in G.groups(sl, 2.20, 2.40, 3, 4, d=1.70, dot=0.26, gap=0.60,
                          colour=BLUE):
            pass
        textbox(sl, 1.30, 4.30, 10.60, 0.60,
                "Deal one at a time. Check: 4, 4 and 4. The same - fair.", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "12 shared between 3 is 4 each",
                        size=28, h=0.70)

    return G.reteach(
        prs, "Deal and Check",
        "12 counters, 3 paper plates.", draw,
        ["One for you, one for you, one for you. Again. Until all 12 are gone.",
         "Now check: count every plate. All the same? Fair."],
        ["Hands on: 3 paper plates and 12 counters per pair.",
         "Try next on boards: share 10 between 2. Expect 5 each."])


# ======================================================================================
# We Do - 16 between 4 (teacher starts), 20 between 5 (class leads)
# ======================================================================================

def we_do_1(prs):
    return share_slide(
        prs, "We Do: Share 16 Between 4", "whiteboard", 16, 4,
        ["I start: 4 plates. I deal the first round.",
         "You deal: round 2.", "Rounds 3 and 4. All 16 gone."],
        "16 shared between 4 is 4 each",
        G.answer_line("4 each") + [
            "SAY:",
            "- I will do step 1: four plates, and I deal the first round.",
            "- You deal the rest on your board. How many each? 15 seconds.",
            "- Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Teacher does step 1; students deal on boards.",
            "- SCAN every board, back row first. 80%+ -> cold call: how do you know",
            "  it is fair? Then: do you agree? Add one thing.",
            "  Less -> deal together with real plates, re-ask.",
            "",
            "STEM for the cold call: I know it is fair because ...",
            "",
            "CLICK 1 - 2 rounds dealt.",
            "CLICK 2 - all 4 rounds: 4 on each.",
            "CLICK 3 - 16 shared between 4 is 4 each.",
            "",
            "TRAP: stopping before all 16 are used. Fix: count what is dealt - 16?",
            "EXTENSION: 16 shared between 2?",
            "HELP: real plates and counters.",
            "",
            "TEACHER NOTES:",
            "Faded example: the teacher does the first step only. SC2, SC3.",
        ],
        prompt="16 shared between 4. I start, you finish.", first_click=False)


def we_do_2(prs):
    return share_slide(
        prs, "We Do: Share 20 Between 5", "whiteboard", 20, 5,
        ["Draw 5 plates.", "Deal one at a time: 2 rounds.", "2 more rounds: all 20."],
        "20 shared between 5 is 4 each",
        G.answer_line("4 each") + [
            "SAY:",
            "- Your turn to do every step. How many plates? Deal, then check.",
            "- How many each? 15 seconds. Write it... Chin it... Show me.",
            "",
            "DO:",
            "- Students lead; reveal each step after the boards are scanned.",
            "- SCAN back row first. 80%+ -> reveal. Less -> deal together, re-ask.",
            "",
            "CLICK 1 - 5 plates.",
            "CLICK 2 - 2 rounds.",
            "CLICK 3 - 2 more rounds: 4 on each.",
            "CLICK 4 - 20 shared between 5 is 4 each.",
            "",
            "TRAP: answering 5 (the plates). Fix: point to one plate.",
            "EXTENSION: share 20 between 4.",
            "HELP: draw the plates first, then dots.",
            "",
            "TEACHER NOTES:",
            "Fully faded. SC2, SC3.",
        ],
        prompt="20 shared between 5. You do every step.", colour=BLUE)


# ======================================================================================
# CFU 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        made = []
        for g in G.groups(sl, 3.30, 3.20, 2, 8, d=1.50, dot=0.20, gap=1.00,
                          colour=G.PURPLE):
            made += g
        return made

    return G.hinge(
        prs, "Sharing grapes",
        "16 grapes shared between 2 friends. How many does each friend get?",
        ["8", "14", "18", "2"], reveal,
        ("A: 8 each. Double 8 is 16.", 4.85),
        "Answering with the number of friends",
        "D says 2 - that is how many friends, not how many grapes ONE friend gets. "
        "B took 2 away (16 - 2); C added.",
        3, "I know it is 8 because ...", "A", "Ds",
        teacher=["Decision point 2: before Your Turn. Under the bar: those boards",
                 "work with the teacher on the floor with plates."])


def reteach_2(prs):
    def draw(sl):
        for g in G.groups(sl, 3.00, 2.40, 2, 8, d=1.80, dot=0.24, gap=1.20,
                          colour=G.PURPLE):
            pass
        textbox(sl, 1.30, 4.40, 10.60, 0.60,
                "Point to ONE plate and count it: 8. That is how many each.",
                size=22, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "16 shared between 2 is 8 each",
                        size=28, h=0.70)

    return G.reteach(
        prs, "One Plate Tells You",
        "16 grapes, 2 plates.", draw,
        ["After dealing, the answer is on ONE plate.",
         "2 is the plates. 8 is how many each."],
        ["Hands on: 2 plates and 16 counters per pair.",
         "Try next on boards: 14 shared between 2. Expect 7 each."])


# ======================================================================================
# You Do (Apply) - Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    G.groups(sl, x + 0.60, y + 0.05, 2, 0, d=0.75, dot=0.14, gap=0.40)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Share 12 between 4", size=16, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "4 plates, deal one at a time: 3, 3, 3, 3.",
            size=15, bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "3 each", size=16, bold=True, color=GREEN)


YOU_DO_NOTES = [
    "ANSWER: (a) 3 (b) 5 (c) 2 (d) 3 (e) 6 (f) 5 (g) 3 (h) 18",
    "",
    "SAY:",
    "- Your turn, in your scrapbook. Draw the plates, deal, check.",
    "- Start with the green Enabler.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in CFU 1.",
    "- Hands on: paper plates and counters on every table.",
    "- Enabling Scaffold: the plates drawn. Core Template: the sharing mat.",
    "- Feedback names the step: You checked every plate was the same - that is",
    "  how you know it is fair.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 6 between 2 = 3  (b) 10 between 2 = 5  (c) 8 between 4 = 2.",
    "Core: (d) 15 between 5 = 3  (e) 18 between 3 = 6  (f) 20 cookies, 4",
    "friends = 5 each.",
    "Extension: (g) 12 between 4 = 3 each  (h) 18 (6 + 6 + 6).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) answered 3: wrote the number of plates.",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Share Equally",
        "First, draw the plates.   Next, deal one at a time.   Then, check and "
        "write each share.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.80, q_size=18,
                     a_size=17, questions=[("6 shared between 2", "3 each"),
                                           ("10 shared between 2", "5 each"),
                                           ("8 shared between 4", "2 each")]),
        core=dict(label="Core", worked=_worked, ex_h=1.40, q_size=18, a_size=17,
                  questions=[("15 shared between 5", "3 each"),
                             ("18 shared between 3", "6 each"),
                             ("20 cookies, 4 friends. How many each?", "5 each")]),
        extension=dict(label="Extension", q_size=16, a_size=16, questions=[
            ("12 cookies, 2 friends. 2 more friends come. How many each now?",
             "3 each"),
            ("? shared between 3 is 6 each", "18"),
            ("24 shared between 4", "6 each")]),
        note_lines=YOU_DO_NOTES,
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Division: Sharing Equally",
    header_notes=[
        "SAY:",
        "- Today we share things equally so everyone gets the same.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 4 of 5. Deal one at a time, check every plate,",
        "say how many each.",
        "",
        "PRIOR KNOWLEDGE: sharing a small collection by dealing out (Foundation).",
        "If this feels new, the re-teach slides deal with real plates.",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: CFU 1 (fair or not), CFU 2 (how many each), Exit Ticket.",
    ],
    review_focus="Shape: 2D Shapes",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. 2D shapes.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from earlier in the term, then a two-item Do Now from",
        "Session 3.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=G.fluency_trio("Division"),
    launch_title="Prior Knowledge: The Doorbell Rang",
    launch_materials="Paper plates, counters",
    launch_notes=[
        "SAY:",
        "- For the I Do you need your whiteboard. Plates and counters on the table.",
        "",
        "DO:",
        "- 4 paper plates and 20 counters per pair. The Doorbell Rang if you have",
        "  it.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 4)),
    intention="We are learning to share a group of objects equally.",
    criteria=["share objects out one at a time.",
              "check that every group has the same number.",
              "share bigger groups and say how many each one gets."],
    li_notes=G.li_notes("dealing out one at a time (Foundation, VC2MFN06)",
                        "checking every share is the same (VC2M1N06)",
                        "naming each share for bigger groups (VC2M1N06)"),
    word_a="Share equally",
    word_b="Each",
    mini_a=mini_share,
    mini_b=mini_each,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_share,
    vocab_b=vocab_each,
    explore_title="Share It Equally",
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Share Equally",
                          "Scrapbooks, paper plates, counters",
                          ["Draw the plates.", "Deal one at a time.",
                           "Check and write each share."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("28 cookies shared between 4 friends. How many does each "
                    "friend get?",
                    "Ella shared 10 between 2 and said 2 each. Find her mistake. "
                    "Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "how many each.", "find Ella's mistake and fix it.",
        "(1) 7 each: deal 28 onto 4 plates. (2) Ella wrote the number of friends. "
        "10 shared between 2 is 5 each.",
        "sit with them first in Session 5's You Do (deal onto plates).",
        "sit with them first in Session 5's You Do; its Do Now revisits it too."),
    reflect_criteria=["I can share objects out one at a time.",
                      "I can check that every group has the same number.",
                      "I can share bigger groups and say how many each one gets."],
    reflect_question="Turn and tell: how do you know a share is fair? What will you "
                     "do next time?",
    reflect_notes=G.reflect_notes("Next session: games that use all four ways."),
)
