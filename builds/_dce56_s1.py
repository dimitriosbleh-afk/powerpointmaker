"""
DCE MODEL EXAMPLE - Grade 5/6 Session 1: Fractions as Decimals.

Core: VC2M5N01 (decimals past two places), VC2M6N03 (equivalence). Floor:
VC2M4N01 (tenths and hundredths). Ceiling: VC2M6N09.

A fraction out of 10, 100 or 1000 is already a decimal: 3/10 = 0.3,
47/100 = 0.47, 125/1000 = 0.125. Any other fraction is renamed first:
3/4 = 75/100 = 0.75.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _pv_vis as PV
import _dce56 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox


# ======================================================================================
# Daily Review - coordinates
# ======================================================================================

def daily_review(prs):
    return G.review(
        prs, "Daily Review: Describe the Move",
        "Describe each move on a grid. Answer on your whiteboard.",
        [
            {"q": "From (2, 5) to (6, 1)?", "a": "4 right, 4 down"},
            {"q": "From (1, 1) to (4, 3)?", "a": "3 right, 2 up"},
            {"q": "From (5, 4) to (2, 4)?", "a": "3 left"},
            {"q": "(3, 2) moves 2 right, 1 up. Where?", "a": "(5, 3)"},
        ],
        "Coordinates, from Week 2.",
        ["Up and down swapped: compare the second numbers - is it bigger (up) or",
         "smaller (down)?"])


# ======================================================================================
# Number Fluency - addition, 4 and 5 digits
# ======================================================================================

HEADS = ["Th", "H", "T", "O"]

FLUENCY_MODEL = dict(
    title="I Do: 4 658 + 2 784",
    icon_name="teacher",
    headers=HEADS,
    top=["4", "6", "5", "8"],
    bottom=["2", "7", "8", "4"],
    steps=[
        {"ring": 3, "ans": (3, "2"), "above": {2: "1"},
         "text": "Ones: 8 + 4 = 12. Rename 10 ones as 1 ten. Write 2."},
        {"ring": 2, "ans": (2, "4"), "above": {1: "1"},
         "text": "Tens: 5 + 8 + 1 = 14. Rename 10 tens as 1 hundred."},
        {"ring": 1, "ans": (1, "4"), "above": {0: "1"},
         "text": "Hundreds: 6 + 7 + 1 = 14. Rename as 1 thousand."},
        {"ring": 0, "ans": (0, "7"), "text": "Thousands: 4 + 2 + 1 = 7.",
         "flag": "10 of a place = 1 of the next place."},
    ],
    answer="4 658 + 2 784 = 7 442",
    check="Estimate: 5 000 + 3 000 = 8 000, close.",
    note_lines=[
        "SAY:",
        "- Watch the set-out. Thousands, hundreds, tens, ones, lined up.",
        "- Ones: 12. I rename 10 ones as 1 ten and write it at the top of the",
        "  tens.",
        "- Tens: 14 tens. 10 tens become 1 hundred.",
        "- Hundreds: 14 hundreds. 10 hundreds become 1 thousand.",
        "- Thousands: 7. The answer is 7 442.",
        "",
        "DO:",
        "- Point to each column heading as you move left.",
        "",
        "CLICK 1 - the ones and the rename.",
        "CLICK 2 - the tens and the rename.",
        "CLICK 3 - the hundreds and the rename.",
        "CLICK 4 - the thousands.",
        "CLICK 5 - the answer and the estimate.",
        "",
        "TEACHER NOTES:",
        "Say rename, never carry.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 3 567 + 4 876",
    icon_name="whiteboard",
    headers=HEADS,
    top=["3", "5", "6", "7"],
    bottom=["4", "8", "7", "6"],
    steps=[
        {"ring": 3, "ans": (3, "3"), "above": {2: "1"},
         "text": "7 + 6 = 13. Rename 10 ones as 1 ten."},
        {"ring": 2, "ans": (2, "4"), "above": {1: "1"},
         "text": "6 + 7 + 1 = 14 tens. Rename 1 hundred."},
        {"ring": 1, "ans": (1, "4"), "above": {0: "1"},
         "text": "5 + 8 + 1 = 14 hundreds. Rename 1 thousand."},
        {"ring": 0, "ans": (0, "8"), "text": "3 + 4 + 1 = 8 thousands."},
    ],
    answer="3 567 + 4 876 = 8 443",
    check="Check: 8 443 - 4 876 = 3 567.",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. Show every rename.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - the ones.",
        "CLICK 2 - the tens.",
        "CLICK 3 - the hundreds.",
        "CLICK 4 - the thousands.",
        "CLICK 5 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- 7 333: renamed digits not added in.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Addition with Renaming",
    worked=dict(
        headers=HEADS,
        top=["2", "3", "4", "5"],
        bottom=["1", "2", "7", "8"],
        answer=["3", "6", "2", "3"],
        above={2: "1", 1: "1"},
        caption="2 345 + 1 278 = 3 623",
        hints=["Ones first: 5 + 8 = 13. Rename 1 ten.",
               "Tens: 4 + 7 + 1 = 12. Rename 1 hundred.",
               "Check by estimating: 2 300 + 1 300."],
    ),
    questions=[("2 314 + 1 452", "3 766"), ("3 528 + 2 341", "5 869"),
               ("4 367 + 2 815", "7 182"), ("5 678 + 2 456", "8 134"),
               ("6 789 + 1 543", "8 332"), ("24 586 + 13 759", "38 345")],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each a little harder.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 when done.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Questions 1 and 2 have no renaming. Question 6 has five digits.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        steps = []
        pairs = [("half a dollar", "$0.50"), ("3 tenths of a metre", "0.3 m"),
                 ("25 hundredths of a kilogram", "0.25 kg")]
        for i, (words, dec) in enumerate(pairs):
            y = 2.20 + i * 1.10
            V.panel(sl, 0.60, y, 12.15, 0.92)
            textbox(sl, 0.85, y, 6.80, 0.92, words, size=24, bold=True, color=BLACK,
                    anchor=G.MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda y=y, dec=dec: [textbox(
                sl, 8.20, y, 4.40, 0.92, dec, size=30, bold=True, color=GREEN,
                anchor=G.MSO_ANCHOR.MIDDLE)]))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.60, 5.70, 12.15, "A fraction of tenths or hundredths is a decimal "
                                   "in disguise.", size=21, h=0.60)))
        return steps

    return G.built(
        prs, "Same Amount, Two Names", "turntalk", draw,
        [
            "SAY:",
            "- Each amount can be said as a fraction or written as a decimal.",
            "- Turn and tell: how would you write half a dollar?",
            "",
            "DO:",
            "- Reveal each after a cold call: How do you know?",
            "",
            "CLICK 1 - $0.50.",
            "CLICK 2 - 0.3 m.",
            "CLICK 3 - 0.25 kg.",
            "CLICK 4 - today's big idea.",
            "",
            "TEACHER NOTES:",
            "Money and measures are where students already meet decimals.",
        ],
        prompt="Say it as a fraction. Write it as a decimal.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_decimal(sl, cx, top, cw, ch):
    G.big_text(sl, cx - 1.60, top + 0.50, 3.20, "0.47", size=40)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "a point shows the ones place",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_equiv(sl, cx, top, cw, ch):
    G.big_text(sl, cx - 2.00, top + 0.50, 4.00, "3/4 = 75/100", size=30)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "same amount, new name", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Decimal: a number with a point that shows tenths, hundredths and more.",
    "- Equivalent: worth the same amount, with a different name.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "Decimal from VC2M4N01 / VC2M5N01; equivalent from VC2M6N03.",
]


def vocab_decimal(prs):
    def example(sl, x, y, w, h):
        PV.hundredths_grid(sl, x + 0.40, y + 0.10, 2.20, shaded_tenths=4,
                           shaded_hundredths=7)
        G.big_text(sl, x + 2.85, y + 0.70, 2.30, "0.47", size=34, color=GREEN)

    def nonexample(sl, x, y, w, h):
        PV.hundredths_grid(sl, x + 0.40, y + 0.10, 2.20, shaded_tenths=4,
                           shaded_hundredths=7)
        G.big_text(sl, x + 2.85, y + 0.70, 2.30, "47", size=34, color=RED)

    return G.vocab(
        prs, "Decimal",
        "A decimal uses a point. The first place after it is tenths, then "
        "hundredths, then thousandths.",
        ["4 tenths 7 hundredths: 0.47"], ["No point: 47 means 47 wholes."],
        example, nonexample,
        ["A decimal has a point after the ones.",
         "Example: 4 tenths and 7 hundredths is 0.47. Non-example: 47 has no",
         "  point, so it means 47 wholes - far more than the grid."],
        "Ask: 2 tenths and 5 hundredths? Boards. Write it... chin it... show me. "
        "Expect 0.25.")


def vocab_equiv(prs):
    def example(sl, x, y, w, h):
        V.frac_bar(sl, x + 0.40, y + 0.30, 4.40, 0.50, 4, 3, label=None)
        V.frac_bar(sl, x + 0.40, y + 1.00, 4.40, 0.50, 8, 6, label=None)
        textbox(sl, x + 0.40, y + 1.70, 4.60, 0.50, "3/4 = 6/8 = 75/100 = 0.75", size=20,
                bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        V.frac_bar(sl, x + 0.40, y + 0.30, 4.40, 0.50, 4, 3, label=None)
        V.frac_bar(sl, x + 0.40, y + 1.00, 4.40, 0.50, 10, 3, label=None)
        textbox(sl, x + 0.40, y + 1.70, 4.60, 0.50, "3/4 is not 0.34 or 0.3",
                size=20, bold=True, color=RED)

    return G.vocab(
        prs, "Equivalent",
        "Equivalent fractions and decimals are worth the same amount.",
        ["The bars line up: same amount."], ["The bars do not line up."],
        example, nonexample,
        ["Equivalent means the same amount with a different name.",
         "Example: 3 quarters is the same as 75 hundredths, 0.75.",
         "Non-example: 0.34 just copies the digits. It is a smaller amount."],
        "Ask: is 1/2 equivalent to 0.5? Thumbs, voices off. Expect up.")


# ======================================================================================
# I Do
# ======================================================================================

def i_do(prs):
    def draw(sl):
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 1.65, 1, "3/10: 3 tenths. Write 3 in the tenths: 0.3.")
                + PV.tenths_bar(sl, 7.00, 1.70, 5.60, 0.55, 3)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.75, 2, "47/100: 47 hundredths = 4 tenths, 7 hundredths: "
                "0.47.") + PV.hundredths_grid(sl, 7.00, 2.55, 1.80, 4, 7)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.00, 3, "125/1000: 125 thousandths. Three places: 0.125.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.85, 4, "3/4 is not out of 10 or 100. Rename: x 25 top and "
                "bottom. 75/100 = 0.75.") + V.frac_bar(sl, 9.20, 2.90, 3.40, 0.50, 4,
                                                       3, label=None)),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 6.10, 12.15, "Out of 10, 100 or 1000? Write it. If not, "
                "rename first.", size=22, h=0.62)),
        ]

    return G.built(
        prs, "I Do: Fractions as Decimals", "teacher", draw,
        [
            "SAY:",
            "- 3 tenths: the denominator is 10, so the 3 goes in the tenths place.",
            "  0.3.",
            "- 47 hundredths: 4 tenths and 7 hundredths. 0.47.",
            "- 125 thousandths: three places after the point. 0.125.",
            "- 3 quarters is not out of 10 or 100. I rename: times 25 top and",
            "  bottom is 75 hundredths. 0.75.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is the denominator? Tenths, hundredths, thousandths?",
            "- If not, what can I multiply by to make 10, 100 or 1000?",
            "- Is my decimal the same size as the fraction?",
            "",
            "CHECK (mid-model): before click 4 - boards: 9/100 as a decimal? Write",
            "it... chin it... show me. Expect 0.09.",
            "",
            "CLICK 1 - tenths.",
            "CLICK 2 - hundredths, with the grid.",
            "CLICK 3 - thousandths.",
            "CLICK 4 - rename 3/4 first.",
            "CLICK 5 - the rule.",
            "",
            "TEACHER NOTES:",
            "Point back to the Our Week questions: out of how many? rename it.",
        ])


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        return PV.hundredths_grid(sl, 1.20, 3.10, 1.70, 0, 7) + [textbox(
            sl, 3.30, 3.30, 9.30, 1.10,
            ["7 hundredths: no whole tenths.", "0 in the tenths, 7 in the hundredths."],
            size=20, bold=True, color=CHALK)]

    return G.hinge(
        prs, "Which decimal is 7/100?", None,
        ["0.7", "7.100", "0.07", "0.700"], reveal,
        ("C: 0.07 - seven hundredths.", 4.95),
        "Putting every digit in the tenths",
        "A writes 7 straight after the point, which is 7 tenths - ten times too "
        "big. 7 hundredths has no tenths, so the tenths place holds a 0.",
        1, "I know it is 0.07 because ...", "C", "As")


def reteach_1(prs):
    def draw(sl):
        PV.pv_chart(sl, 3.30, 2.55, ["O", ".", "t", "h"], rows=1,
                    values=[["0", ".", "0", "7"]])
        V.answer_banner(sl, 0.95, 5.20, 11.45, "7/100 = 0.07", size=28, h=0.70)

    return G.reteach(
        prs, "Use the Place-Value Chart", "Put each digit under its place.", draw,
        ["7 hundredths: the 7 goes under h. Nothing in the tenths, so write 0.",
         "No wholes, so 0 in the ones too: 0.07."],
        ["Give every student a printed O . t h strip.",
         "Try next on boards: 3/100. Expect 0.03."])


# ======================================================================================
# We Do
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.15, 0.50, "Rename to tenths or hundredths, then "
                "write the decimal.", size=19, bold=True, color=CHALK)
        rows = [("2/5", "x 2: 4/10", "0.4"), ("9/20", "x 5: 45/100", "0.45"),
                ("1/4", "x 25: 25/100", "0.25"), ("3/50", "x 2: 6/100", "0.06")]
        steps = []
        for i, (f, r, d) in enumerate(rows):
            y = 2.20 + i * 1.00
            V.panel(sl, 0.60, y, 12.15, 0.86)
            G.big_text(sl, 0.80, y + 0.08, 2.00, f, size=28, h=0.70)
            steps.append(capture(sl, lambda y=y, r=r, d=d: [
                G.big_text(sl, 3.20, y + 0.08, 5.00, r, size=24, color=BLUE, h=0.70),
                G.big_text(sl, 9.00, y + 0.08, 3.00, d, size=28, color=GREEN,
                           h=0.70)]))
        return steps

    return G.built(
        prs, "We Do: Rename, Then Write", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first: 2 fifths. Times 2 makes tenths: 4 tenths, 0.4.",
            "- Your turn: 9 twentieths. Write it... chin it... show me.",
            "- Then 1 quarter and 3 fiftieths. Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does row 1; students do rows 2 to 4.",
            "- After row 4, cold call: Why is it 0.06, not 0.6? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is 0.06 because ...",
            "",
            "CLICK 1 - 2/5 = 0.4 (teacher).",
            "CLICK 2 - 9/20 = 0.45.",
            "CLICK 3 - 1/4 = 0.25.",
            "CLICK 4 - 3/50 = 0.06.",
        ])


def we_do_2(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.15, 0.50, "Thousandths and mixed numbers.", size=19,
                bold=True, color=CHALK)
        rows = [("125/1000", "0.125"), ("1 3/10", "1.3"), ("2 7/100", "2.07"),
                ("45/1000", "0.045")]
        steps = []
        for i, (f, d) in enumerate(rows):
            y = 2.20 + i * 1.00
            V.panel(sl, 0.60, y, 12.15, 0.86)
            G.big_text(sl, 0.80, y + 0.08, 4.00, f, size=28, h=0.70)
            steps.append(capture(sl, lambda y=y, d=d: [G.big_text(
                sl, 8.00, y + 0.08, 4.00, d, size=30, color=GREEN, h=0.70)]))
        return steps

    return G.built(
        prs, "We Do: Thousandths and Wholes", "whiteboard", draw,
        [
            "SAY:",
            "- Thousandths use three places. Whole numbers go before the point.",
            "- Write each one. Write it... chin it... show me.",
            "",
            "DO:",
            "- Students do every row; reveal each after the boards are scanned.",
            "- After row 4, cold call: How many zeros, and why? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I know it is 0.045 because ...",
            "",
            "CLICK 1 - 0.125.",
            "CLICK 2 - 1.3.",
            "CLICK 3 - 2.07.",
            "CLICK 4 - 0.045.",
            "",
            "TEACHER NOTES:",
            "Fully faded. VC2M5N01: more than 2 places, and numbers greater than 1.",
        ])


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        return (V.frac_bar(sl, 1.20, 3.30, 5.00, 0.50, 4, 3, label="3/4")
                + PV.hundredths_grid(sl, 9.00, 2.95, 1.60, 7, 5)
                + [textbox(sl, 1.20, 4.00, 7.40, 0.50,
                           "3/4 = 75/100 = 0.75", size=22, bold=True, color=CHALK)])

    return G.hinge(
        prs, "Which decimal is 3/4?", None,
        ["0.34", "3.4", "0.75", "0.43"], reveal,
        ("C: 3/4 = 75/100 = 0.75.", 4.85),
        "Copying the digits",
        "A writes the numerator and denominator side by side. 0.34 is less than "
        "half, but 3/4 is more than half. Rename to hundredths first: 75/100.",
        3, "I know it is 0.75 because ...", "C", "As")


def reteach_2(prs):
    def draw(sl):
        V.frac_bar(sl, 1.60, 2.70, 10.10, 0.70, 4, 3)
        PV.tenths_bar(sl, 1.60, 3.60, 10.10, 0.50, 7)
        textbox(sl, 1.30, 4.30, 10.60, 0.60, "3 quarters reaches past 7 tenths: "
                "0.75.", size=22, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.30, 11.45, "Rename first: 3/4 = 75/100 = 0.75.",
                        size=26, h=0.70)

    return G.reteach(
        prs, "Line Up the Bars", "Compare 3 quarters with tenths.", draw,
        ["The quarter bar and the tenths bar are the same whole.",
         "3 quarters stops halfway through the 8th tenth: 0.75."],
        ["Use fraction strips or a fraction wall.",
         "Try next on boards: 1/2 as a decimal. Expect 0.5."])


# ======================================================================================
# Your Turn
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    PV.tenths_bar(sl, x + 0.20, y + 0.10, 3.20, 0.45, 4)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Write 3/5 as a decimal.", size=15, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Rename: x 2 top and bottom = 6/10.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "6 tenths = 0.6", size=15, bold=True,
            color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Out of 10, 100 or 1000? Write it. If not, rename first.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in Hinge 1.",
    "- Enabling Scaffold: tenths bars, hundred grids and an O . t h chart.",
    "- Feedback names the step: You renamed to hundredths first - that is why",
    "  0.25 is right.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 0.4  (b) 0.8  (c) 6/10.",
    "Core: (d) 0.7  (e) 2.07 (the whole number before the point)  (f) 0.25.",
    "Extension: (g) 7/20 = 35/100 = 0.35  (h) 0.9: 9/100 is 0.09.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Fractions as Decimals",
        "First, look at the denominator.   Next, rename to 10, 100 or 1000 if you "
        "need to.   Then, write the decimal.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.70, q_size=16,
                     a_size=15, questions=[
                         ("The bar: 4/10 as a decimal?", "0.4"),
                         ("8/10 = ?", "0.8"),
                         ("0.6 as a fraction?", "6/10"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=17, a_size=16,
                  questions=[("7/10 = ?", "0.7"), ("2 7/100 = ?", "2.07"),
                             ("1/4 = ?", "0.25")]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Write 7/20 as a decimal.", "0.35"),
            ("Which is closer to 1: 0.9 or 9/100? Why?", "0.9"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


SESSION_1 = dict(
    session=1,
    resource_key=1,
    lesson_label="Lesson 1",
    topic="Fractions as Decimals",
    header_notes=[
        "SAY:",
        "- This week: three names for part of a whole. Today, fractions and",
        "  decimals.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 1 of 5. Renaming fractions as decimals is the",
        "foundation for percentages (Session 2) and ordering (Session 3).",
        "",
        "PRIOR KNOWLEDGE: tenths and hundredths (Level 4, VC2M4N01). If this",
        "feels new to some students, the re-teach slides start from the chart.",
        "",
    ] + F.dce_timing() + [
        "Short of time: keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (hundredths place), Hinge 2 (rename first),",
        "Exit Ticket.",
    ],
    review_focus="Coordinates: Describe the Move",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Coordinates.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from Week 2. About 5 minutes.",
    ],
    reviews=[daily_review],
    fluency_focus="Addition",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=F.add_fluency,
    launch_title="Prior Knowledge: Same Amount, Two Names",
    launch_materials="Fraction strips, hundred grids",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- Fraction strips and an O . t h chart on every table.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 1)),
    intention="We are learning to write fractions as decimals.",
    criteria=["write tenths and hundredths as decimals.",
              "write thousandths and mixed numbers as decimals.",
              "rename a fraction to tenths or hundredths to find its decimal."],
    li_notes=G.li_notes("tenths and hundredths (Level 4, VC2M4N01)",
                        "more than 2 places and numbers above 1 (VC2M5N01)",
                        "renaming with equivalence (VC2M6N03)"),
    word_a="Decimal",
    word_b="Equivalent",
    mini_a=mini_decimal,
    mini_b=mini_equiv,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_decimal,
    vocab_b=vocab_equiv,
    explore_title="Fractions as Decimals",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Fractions as Decimals",
                          "Grid books, fraction strips",
                          ["Look at the denominator.",
                           "Rename to 10, 100 or 1000 if you need to.",
                           "Write the decimal."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Write 39/100 as a decimal.",
                    "Kai wrote 3/10 = 0.03. Find his mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=G.exit_notes(
        "the decimal.", "find Kai's mistake and fix it.",
        "(1) 0.39. (2) 3 tenths goes in the tenths place: 0.3.",
        "Session 2's Do Now revisits hundredths - sit with them then.",
        "they join the check-in group at the Session 2 We Do (place-value chart)."),
    reflect_criteria=["I can write tenths and hundredths as decimals.",
                      "I can write thousandths and mixed numbers as decimals.",
                      "I can rename a fraction to find its decimal."],
    reflect_question="Turn and talk: what do you check first? What will you do "
                     "next time?",
    reflect_notes=G.reflect_notes("Next session: the third name - percent."),
)
