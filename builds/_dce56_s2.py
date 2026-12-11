"""
DCE MODEL EXAMPLE - Grade 5/6 Session 2: Percentages - Three Names.

Core: VC2M5N04 (100% is the whole; connect percentages to decimal and fraction
equivalents). Floor: VC2M4N01 (hundredths). Ceiling: VC2M6N09.

Percent means out of 100: 35/100 = 0.35 = 35%. Rename any fraction to
hundredths to find its percentage.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _pv_vis as PV
import _dce56 as G
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Angles",
        "Find the missing angle. Answer on your whiteboard.",
        [
            {"q": "Complementary: 28° and ?", "a": "62°"},
            {"q": "Supplementary: 110° and ?", "a": "70°"},
            {"q": "Complementary: 45° and ?", "a": "45°"},
            {"q": "Name an angle of 135°.", "a": "obtuse"},
        ],
        "Angles, from Week 1.",
        ["152 for question 1: used 180. Complementary angles make 90, a right",
         "angle; supplementary make 180, a straight line."])


def do_now(prs):
    return G.do_now(
        prs, "Fractions as Decimals",
        [
            {"q": "Write 9/100 as a decimal.", "a": "0.09"},
            {"q": "Kai wrote 2/5 = 0.25. Fix it.", "a": "2/5 = 4/10 = 0.4"},
        ],
        [
            "SAY:",
            "- Do Now, from earlier this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - 9 hundredths: 0.09.",
            "CLICK 2 - Kai copied the digits. Rename: 2/5 = 4/10 = 0.4.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 1's Hinge 2 error (copying the digits).",
        ])


HEADS = ["Th", "H", "T", "O"]

FLUENCY_MODEL = dict(
    title="I Do: 6 352 - 2 784",
    icon_name="teacher",
    headers=HEADS,
    top=["6", "3", "5", "2"],
    bottom=["2", "7", "8", "4"],
    steps=[
        {"ring": 3, "above": {2: "4", 3: "12"}, "strike": [2, 3], "ans": (3, "8"),
         "text": "Ones: 2 - 4? Rename 1 ten as 10 ones. 12 - 4 = 8."},
        {"ring": 2, "above": {2: (1, "14"), 1: "2"}, "strike": [1],
         "astrike": [(2, 0)], "ans": (2, "6"),
         "text": "Tens: 4 - 8? Rename 1 hundred as 10 tens. 14 - 8 = 6."},
        {"ring": 1, "above": {1: (1, "12"), 0: "5"}, "strike": [0],
         "astrike": [(1, 0)], "ans": (1, "5"),
         "text": "Hundreds: 2 - 7? Rename 1 thousand. 12 - 7 = 5."},
        {"ring": 0, "ans": (0, "3"), "text": "Thousands: 5 - 2 = 3.",
         "flag": "1 of a place = 10 of the next place."},
    ],
    answer="6 352 - 2 784 = 3 568",
    check="Check: 3 568 + 2 784 = 6 352.",
    note_lines=[
        "SAY:",
        "- Ones first. 2 take away 4? Not enough. I rename 1 ten as 10 ones:",
        "  12 take away 4 is 8.",
        "- Tens: now 4 tens take away 8. Rename 1 hundred as 10 tens: 14 - 8 = 6.",
        "- Hundreds: 2 take away 7. Rename 1 thousand: 12 - 7 = 5.",
        "- Thousands: 5 - 2 = 3. 3 568.",
        "",
        "DO:",
        "- Point to each column heading as you move left.",
        "",
        "CLICK 1 - the ones, renaming a ten.",
        "CLICK 2 - the tens, renaming a hundred.",
        "CLICK 3 - the hundreds, renaming a thousand.",
        "CLICK 4 - the thousands.",
        "CLICK 5 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, not borrow. The digit does not move - it changes unit.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 5 241 - 1 863",
    icon_name="whiteboard",
    headers=HEADS,
    top=["5", "2", "4", "1"],
    bottom=["1", "8", "6", "3"],
    steps=[
        {"ring": 3, "above": {2: "3", 3: "11"}, "strike": [2, 3], "ans": (3, "8"),
         "text": "1 - 3? Rename 1 ten. 11 - 3 = 8."},
        {"ring": 2, "above": {2: (1, "13"), 1: "1"}, "strike": [1],
         "astrike": [(2, 0)], "ans": (2, "7"),
         "text": "3 - 6? Rename 1 hundred. 13 - 6 = 7."},
        {"ring": 1, "above": {1: (1, "11"), 0: "4"}, "strike": [0],
         "astrike": [(1, 0)], "ans": (1, "3"),
         "text": "1 - 8? Rename 1 thousand. 11 - 8 = 3."},
        {"ring": 0, "ans": (0, "3"), "text": "4 - 1 = 3."},
    ],
    answer="5 241 - 1 863 = 3 378",
    check="Check: 3 378 + 1 863 = 5 241.",
    note_lines=[
        "SAY:",
        "- Your turn on your whiteboard. Show every rename.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 2 minutes, then scan the boards before you click.",
        "",
        "CLICK 1 - the ones.",
        "CLICK 2 - the tens.",
        "CLICK 3 - the hundreds.",
        "CLICK 4 - the thousands.",
        "CLICK 5 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- 4 622: took the smaller digit from the bigger in every column.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Subtraction with Renaming",
    worked=dict(
        headers=HEADS,
        top=["4", "3", "5", "2"],
        bottom=["1", "7", "2", "6"],
        answer=["2", "6", "2", "6"],
        above={2: "4", 3: "12", 0: "3", 1: "13"},
        strikes=(0, 1, 2, 3),
        caption="4 352 - 1 726 = 2 626",
        hints=["Ones: 2 - 6? Rename 1 ten.", "Hundreds: 3 - 7? Rename 1 thousand.",
               "Check: 2 626 + 1 726 = 4 352."],
    ),
    questions=[("4 785 - 2 341", "2 444"), ("6 452 - 3 128", "3 324"),
               ("7 305 - 2 168", "5 137"), ("8 214 - 3 657", "4 557"),
               ("6 003 - 2 748", "3 255"), ("52 416 - 27 589", "24 827")],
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
        "Question 5 renames across zeros. Question 6 has five digits.",
    ],
)


def launch(prs):
    def draw(sl):
        items = [("Phone battery", "50%"), ("Sale: 25% off", "25%"),
                 ("Test score", "90%")]
        steps = []
        for i, (label, pct) in enumerate(items):
            x = 0.60 + i * 4.15
            V.panel(sl, x, 2.10, 3.90, 3.00)
            textbox(sl, x, 2.20, 3.90, 0.50, label, size=22, bold=True, color=CHALK,
                    align=PP_ALIGN.CENTER)
            G.big_text(sl, x, 2.90, 3.90, pct, size=44, color=BLUE, h=0.90)
            steps.append(capture(sl, lambda x=x, i=i: [textbox(
                sl, x + 0.10, 4.05, 3.70, 0.90,
                ("half the battery", "25 of every 100 cents off",
                 "90 out of 100")[i], size=18, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER)]))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.60, 5.50, 12.15, "Percent means out of 100.", size=22, h=0.60)))
        return steps

    return G.built(
        prs, "Where Do You See Percentages?", "turntalk", draw,
        [
            "SAY:",
            "- Percentages are everywhere. Turn and tell: what does 50% battery",
            "  mean?",
            "",
            "DO:",
            "- Cold call a pair for each card.",
            "",
            "CLICK 1 - half the battery.",
            "CLICK 2 - 25 out of every 100.",
            "CLICK 3 - 90 out of 100.",
            "CLICK 4 - today's big idea.",
        ],
        prompt="What does each percentage mean?")


def mini_percent(sl, cx, top, cw, ch):
    PV.hundredths_grid(sl, cx - 0.65, top + 0.25, 1.30, 3, 5)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "35 out of 100 = 35%", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_whole(sl, cx, top, cw, ch):
    PV.hundredths_grid(sl, cx - 0.65, top + 0.25, 1.30, 10, 0)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "100% = the whole", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Percent: out of 100. The sign is %.",
    "- Whole: all of it. The whole is 100%.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "Both from VC2M5N04: 100% represents the complete whole.",
]


def vocab_percent(prs):
    def example(sl, x, y, w, h):
        PV.hundredths_grid(sl, x + 0.40, y + 0.10, 2.20, 3, 5)
        G.big_text(sl, x + 2.85, y + 0.70, 2.30, "35%", size=36, color=GREEN)

    def nonexample(sl, x, y, w, h):
        PV.tenths_bar(sl, x + 0.30, y + 0.70, 3.00, 0.55, 3)
        G.big_text(sl, x + 3.35, y + 0.60, 1.90, "3%?", size=36, color=RED)

    return G.vocab(
        prs, "Percent",
        "Percent means out of 100. 35% is 35 out of 100.",
        ["35 of 100 squares: 35%."], ["3 tenths is 30 of 100: 30%, not 3%."],
        example, nonexample,
        ["Percent means out of 100.",
         "Example: 35 of 100 squares is 35%. Non-example: 3 tenths is not 3%.",
         "  3 tenths is 30 hundredths, so 30%."],
        "Ask: 0.4 as a percent? Boards. Write it... chin it... show me. Expect 40%.")


def vocab_whole(prs):
    def example(sl, x, y, w, h):
        PV.hundredths_grid(sl, x + 0.40, y + 0.10, 2.20, 10, 0)
        G.big_text(sl, x + 2.85, y + 0.70, 2.30, "100%", size=36, color=GREEN)

    def nonexample(sl, x, y, w, h):
        PV.hundredths_grid(sl, x + 0.40, y + 0.10, 2.20, 10, 0)
        G.big_text(sl, x + 2.85, y + 0.70, 2.30, "1%?", size=36, color=RED)

    return G.vocab(
        prs, "Whole",
        "The whole is all of it. The whole is 100%, which is 1.",
        ["All 100 squares: 100%."], ["The whole is 100%, not 1%."],
        example, nonexample,
        ["The whole is 100%. As a decimal, it is 1.",
         "Non-example: calling the whole 1% mixes up 1 whole and 1 percent."],
        "Ask: 70% shaded - what percent is not? Boards. Write it... chin it... show "
        "me. Expect 30%.")


def i_do(prs):
    def draw(sl):
        base, late = G.three_names(sl, 5.60, 2.30, 7.10, "35/100", "0.35", "35%",
                                   hide=("decimal", "percent"))
        del base
        grid = PV.hundredths_grid(sl, 0.80, 2.00, 2.60, 3, 5)
        del grid
        b2, l2 = G.three_names(sl, 5.60, 3.80, 7.10, "1/2", "0.5", "50%",
                               hide=("decimal", "percent"), size=26)
        b3, l3 = G.three_names(sl, 5.60, 5.15, 7.10, "3/10", "0.3", "30%",
                               hide=("decimal", "percent"), size=26)
        del b2, b3
        return [
            late["decimal"], late["percent"],
            l2["decimal"] + l2["percent"] + [textbox(
                sl, 0.80, 4.80, 4.40, 0.80, ["1/2 = 50/100"], size=20, bold=True,
                color=BLUE)],
            l3["decimal"] + l3["percent"] + [textbox(
                sl, 0.80, 5.40, 4.40, 0.80, ["3/10 = 30/100"], size=20, bold=True,
                color=BLUE)],
        ]

    return G.built(
        prs, "I Do: Three Names for One Amount", "teacher", draw,
        [
            "SAY:",
            "- 35 of the 100 squares are shaded. As a fraction, 35/100.",
            "- As a decimal: 35 hundredths is 0.35.",
            "- As a percent: out of 100, so 35%.",
            "- One half: I rename to hundredths, 50/100. 0.5, and 50%.",
            "- 3 tenths: 30 hundredths. 0.3, and 30%.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is it out of 100 yet? If not, rename to hundredths.",
            "- Does each name show the same amount?",
            "",
            "CHECK (mid-model): before click 3 - boards: 1/2 as hundredths? Write",
            "it... chin it... show me. Expect 50/100.",
            "",
            "CLICK 1 - 0.35.",
            "CLICK 2 - 35%.",
            "CLICK 3 - one half: 0.5 and 50%.",
            "CLICK 4 - three tenths: 0.3 and 30%.",
            "",
            "TEACHER NOTES:",
            "Point back to the Our Week question: out of how many?",
        ],
        prompt="One amount. Three names.")


def hinge_1(prs):
    def reveal(sl):
        return PV.hundredths_grid(sl, 1.20, 3.10, 1.70, 0, 7) + [textbox(
            sl, 3.30, 3.30, 9.30, 1.10, ["7% = 7 out of 100 = 7/100.",
                                         "7 hundredths = 0.07."], size=20,
            bold=True, color=CHALK)]

    return G.hinge(
        prs, "7% as a decimal?", None,
        ["0.7", "0.07", "7.0", "0.007"], reveal,
        ("B: 7% = 7/100 = 0.07.", 4.95),
        "Seven straight after the point",
        "A writes 0.7, which is 7 tenths - 70%. 7% is only 7 hundredths, so the "
        "tenths place holds a 0.",
        2, "I know it is 0.07 because ...", "B", "As")


def reteach_1(prs):
    def draw(sl):
        PV.hundredths_grid(sl, 1.80, 2.45, 2.60, 0, 7)
        PV.hundredths_grid(sl, 8.80, 2.45, 2.60, 7, 0)
        textbox(sl, 1.20, 5.10, 3.80, 0.45, "7 squares: 7% = 0.07", size=20, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, 8.20, 5.10, 3.80, 0.45, "7 columns: 70% = 0.7", size=20, bold=True,
                color=RED, align=PP_ALIGN.CENTER)

    return G.reteach(
        prs, "Squares or Columns?", "Shade 7% on a hundred grid.", draw,
        ["7% is 7 small squares, not 7 columns.",
         "7 columns is 70 squares: that is 70%, or 0.7."],
        ["Hand out hundred grids. Students shade 7%, then 70%.",
         "Try next on boards: 4% as a decimal. Expect 0.04."])


def we_do_1(prs):
    def draw(sl):
        rows = [("1/4", "25/100", "0.25", "25%"), ("0.6", "60/100", "0.6", "60%"),
                ("9/20", "45/100", "0.45", "45%"), ("40%", "40/100 = 2/5", "0.4",
                                                    "40%")]
        G.grid_rows(sl, 0.80, 1.65, ["start", "out of 100", "decimal", "percent"], [],
                    w=11.70, size=19, row_h=0.62)
        steps = []
        for i, row in enumerate(rows):
            y = 2.27 + i * 0.85
            for c in range(4):
                G.G.W._rect(sl, 0.80 + c * 2.925, y, 2.925, 0.85, G.WHITE,
                            line=CHALK, line_w=1.0)
            textbox(sl, 0.80, y, 2.925, 0.85, row[0], size=24, bold=True, color=BLACK,
                    align=PP_ALIGN.CENTER, anchor=G.MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda y=y, row=row: [textbox(
                sl, 0.80 + c * 2.925, y, 2.925, 0.85, row[c], size=24, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER, anchor=G.MSO_ANCHOR.MIDDLE)
                for c in (1, 2, 3)]))
        return steps

    return G.built(
        prs, "We Do: Switch the Name", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first: a quarter is 25 hundredths, 0.25, 25%.",
            "- Your turn: 0.6. Write it... chin it... show me.",
            "- Then 9/20 and 40%. Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does row 1; students do rows 2 to 4.",
            "- After row 3, cold call: How did you rename 9/20? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I know it is 45% because ...",
            "",
            "CLICK 1 - 1/4 (teacher).",
            "CLICK 2 - 0.6.",
            "CLICK 3 - 9/20.",
            "CLICK 4 - 40%.",
            "",
            "TEACHER NOTES:",
            "Faded example. Row 4 goes backwards, from percent to fraction.",
        ])


def we_do_2(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.15, 0.50, "Shade it, then name it three ways.",
                size=19, bold=True, color=CHALK)
        steps = []
        for i, (t, h, names) in enumerate(((4, 0, "40/100 = 0.4 = 40%"),
                                           (6, 5, "65/100 = 0.65 = 65%"),
                                           (0, 8, "8/100 = 0.08 = 8%"))):
            x = 0.80 + i * 4.10
            steps.append(capture(sl, lambda x=x, t=t, h=h, names=names: (
                PV.hundredths_grid(sl, x + 0.55, 2.20, 2.60, t, h)
                + [textbox(sl, x, 5.00, 3.70, 0.50, names, size=19, bold=True,
                           color=GREEN, align=PP_ALIGN.CENTER)])))
        return steps

    return G.built(
        prs, "We Do: Shade and Name", "whiteboard", draw,
        [
            "SAY:",
            "- Shade 40% on your hundred grid, then name it three ways. Write it...",
            "  chin it... show me.",
            "- Then 65%, then 8%.",
            "",
            "DO:",
            "- Hands on: printed hundred grids on every table.",
            "- After 8%, cold call: Why is it 0.08 and not 0.8? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is 0.08 because ...",
            "",
            "CLICK 1 - 40%.",
            "CLICK 2 - 65%.",
            "CLICK 3 - 8%.",
            "",
            "TEACHER NOTES:",
            "Fully faded. VC2M5N04: connect familiar percentages to decimals and",
            "fractions.",
        ])


def hinge_2(prs):
    def reveal(sl):
        return PV.hundredths_grid(sl, 1.20, 3.10, 1.70, 1, 5) + [textbox(
            sl, 3.30, 3.30, 9.30, 1.10, ["3/20: x 5 top and bottom = 15/100.",
                                         "15/100 = 15%."], size=20, bold=True,
            color=CHALK)]

    return G.hinge(
        prs, "Write 3/20 as a percentage", None,
        ["3%", "60%", "23%", "15%"], reveal,
        ("D: 3/20 = 15/100 = 15%.", 4.95),
        "Using the numerator as the percent",
        "A takes the top number as the percent. But 3/20 is not out of 100. "
        "Rename first: x 5 makes 15/100, so 15%.",
        3, "I know it is 15% because ...", "D", "As")


def reteach_2(prs):
    def draw(sl):
        V.rename_pair(sl, 4.40, 2.60, 3, 20, 15, 100, "x 5", size=40)
        V.answer_banner(sl, 0.95, 5.30, 11.45, "Rename to hundredths, then read the "
                        "percent: 15%.", size=24, h=0.70)

    return G.reteach(
        prs, "Make It Out of 100", "What turns 20 into 100?", draw,
        ["20 times 5 is 100. Do the same to the top: 3 times 5 is 15.",
         "15 out of 100 is 15%."],
        ["Give students a times-to-100 card: 2 x 50, 4 x 25, 5 x 20, 10 x 10,",
         "20 x 5, 25 x 4, 50 x 2. Try next on boards: 7/25. Expect 28%."])


def _enabler_pic(sl, x, y, w, h):
    PV.hundredths_grid(sl, x + 1.20, y, 0.95, 5, 0)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Write 3/5 as a percentage.", size=15, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "x 20 top and bottom: 60/100.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "60/100 = 0.6 = 60%", size=15, bold=True,
            color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Rename to hundredths, then name it three ways.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in Hinge 2.",
    "- Enabling Scaffold: hundred grids drawn. Core Template: the three-names",
    "  frame (fraction, decimal, percent) with hundred grids.",
    "- Feedback names the step: You made it out of 100 first - that is why",
    "  your percent is right.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 50%  (b) 50%  (c) 10%.",
    "Core: (d) 25%  (e) 80%  (f) 85%.",
    "Extension: (g) 1.5  (h) 0.4 (40% is more than 38%).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Three Names",
        "First, make it out of 100.   Next, write the decimal.   "
        "Then, write the percent.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.95, q_size=16,
                     a_size=15, questions=[
                         ("The grid: what percent is shaded?", "50%"),
                         ("0.5 = ?%", "50%"),
                         ("10/100 = ?%", "10%"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=17, a_size=16,
                  questions=[("1/4 = ?%", "25%"), ("0.8 = ?%", "80%"),
                             ("17/20 = ?%", "85%")]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Write 150% as a decimal.", "1.5"),
            ("Which is bigger: 0.4 or 38%? Prove it.", "0.4 = 40%"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


SESSION_2 = dict(
    session=2,
    resource_key=2,
    lesson_label="Lesson 2",
    topic="Percentages: Three Names for One Amount",
    header_notes=[
        "SAY:",
        "- Last session: fractions and decimals. Today the third name: percent.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 2 of 5. Percent means out of 100, so",
        "hundredths link all three names.",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (7% = 0.07), Hinge 2 (rename to 100 first),",
        "Exit Ticket.",
    ],
    review_focus="Angles: Complementary and Supplementary",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Angles.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from Week 1, then a two-item Do Now from Session 1.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Subtraction",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    fluency_fn=F.fluency,
    launch_title="Prior Knowledge: Where Do You See %?",
    launch_materials="Hundred grids, coloured pencils",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- Printed hundred grids on every table.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 2)),
    intention="We are learning to show one amount as a fraction, a decimal and a "
              "percentage.",
    criteria=["read a percentage from a hundred grid.",
              "write hundredths as a decimal and a percentage.",
              "rename a fraction to hundredths to find its percentage."],
    li_notes=G.li_notes("reading hundredths on a grid (Level 4, VC2M4N01)",
                        "connecting hundredths to percent (VC2M5N04)",
                        "renaming with equivalence (VC2M6N03)"),
    word_a="Percent",
    word_b="Whole",
    mini_a=mini_percent,
    mini_b=mini_whole,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_percent,
    vocab_b=vocab_whole,
    explore_title="Percentages",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Three Names", "Grid books, hundred grids",
                          ["Make it out of 100.", "Write the decimal.",
                           "Write the percent."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Write 0.09 as a percentage.",
                    "Ana says 0.5 = 5%. Find her mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=G.exit_notes(
        "the percent.", "find Ana's mistake and fix it.",
        "(1) 9%. (2) 0.5 is 5 tenths = 50 hundredths = 50%.",
        "Session 3's Do Now revisits it - sit with them then.",
        "they shade 0.5 on a hundred grid at the Session 3 We Do."),
    reflect_criteria=["I can read a percentage from a hundred grid.",
                      "I can write hundredths as a decimal and a percentage.",
                      "I can rename a fraction to find its percentage."],
    reflect_question="Turn and talk: what do you do if it is not out of 100?",
    reflect_notes=G.reflect_notes("Next session: compare and order all three."),
)
