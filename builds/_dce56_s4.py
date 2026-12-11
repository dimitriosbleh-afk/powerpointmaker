"""
DCE MODEL EXAMPLE - Grade 5/6 Session 4: Percentage of an Amount.

Core: VC2M6N07 (a familiar fraction, decimal or percentage of a quantity,
including discounts), VC2M5N04. Floor: VC2M4N01. Ceiling: VC2M6N09.

Build from 10%: divide by 10. 20% = 2 x 10%; 5% = half of 10%;
25% = a quarter; 50% = a half.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _pv_vis as PV
import _dce56 as G
import _cd_s4 as DIV
from _cd_common import bus_fluency
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Chance as a Number",
        "Write each chance. Answer on your whiteboard.",
        [
            {"q": "Coin: chance of heads as a fraction?", "a": "1/2"},
            {"q": "Coin: chance of heads as a percent?", "a": "50%"},
            {"q": "Dice: chance of rolling a 6?", "a": "1/6"},
            {"q": "4 equal parts, 1 red: % chance of red?", "a": "25%"},
        ],
        "Chance, from Term 3.",
        ["1/4 written as 4%: rename to hundredths first - 25/100, 25%."])


def do_now(prs):
    return G.do_now(
        prs, "Compare and Order",
        [
            {"q": "Order from smallest: 0.7, 2/3, 68%", "a": "2/3, 68%, 0.7"},
            {"q": "Sam says 0.35 > 0.5. Fix it.", "a": "0.5 = 50% > 35%"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - 2/3 is about 67%, then 68%, then 70%.",
            "CLICK 2 - 0.5 is 50 hundredths: bigger than 35 hundredths.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 3's exit ticket error with new numbers.",
        ])


def launch(prs):
    def draw(sl):
        V.panel(sl, 3.20, 2.05, 6.90, 2.20)
        G.big_text(sl, 3.20, 2.15, 6.90, "Video game: $40", size=36, h=0.80)
        G.big_text(sl, 3.20, 3.05, 6.90, "HALF PRICE: 50% off", size=32, color=RED,
                   h=0.80)
        return [
            capture(sl, lambda: [textbox(sl, 0.80, 4.50, 11.80, 0.60,
                                         "How much do you save? What do you pay?",
                                         size=24, bold=True, color=BLACK)]),
            capture(sl, lambda: [textbox(sl, 0.80, 5.10, 11.80, 0.60,
                                         "50% = half. Save $20, pay $20.", size=24,
                                         bold=True, color=GREEN)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 5.95, 12.15, "Today: find any percentage of an amount.",
                size=21, h=0.60)),
        ]

    return G.built(
        prs, "Half Price!", "turntalk", draw,
        [
            "SAY:",
            "- A $40 game is half price. Turn and tell: what do you save, and what",
            "  do you pay?",
            "",
            "DO:",
            "- Cold call two pairs.",
            "",
            "CLICK 1 - the question.",
            "CLICK 2 - save $20, pay $20.",
            "CLICK 3 - today's job.",
        ],
        prompt="A sale.")


def mini_discount(sl, cx, top, cw, ch):
    G.big_text(sl, cx - 2.00, top + 0.50, 4.00, "$40 - $10 = $30", size=26)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "the amount taken off", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_of(sl, cx, top, cw, ch):
    G.big_text(sl, cx - 2.00, top + 0.50, 4.00, "10% of 50 = 5", size=28)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "part of an amount", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Discount: the amount taken off a price.",
    "- Percentage of: that many hundredths of an amount.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "Both from VC2M6N07 (percentage of a quantity, including discounts).",
]


def vocab_discount(prs):
    def example(sl, x, y, w, h):
        G.big_text(sl, x + 0.20, y + 0.30, 4.90, "$40, 25% off", size=28)
        G.big_text(sl, x + 0.20, y + 1.20, 4.90, "discount $10, pay $30", size=24,
                   color=GREEN)

    def nonexample(sl, x, y, w, h):
        G.big_text(sl, x + 0.20, y + 0.30, 4.90, "$40, 25% off", size=28)
        G.big_text(sl, x + 0.20, y + 1.20, 4.90, "pay $15? (40 - 25)", size=24,
                   color=RED)

    return G.vocab(
        prs, "Discount",
        "A discount is the amount taken off a price.",
        ["25% of $40 is $10 off."], ["Taking 25 dollars off is not 25%."],
        example, nonexample,
        ["A discount is the amount taken off.",
         "Example: 25% of $40 is $10, so you pay $30. Non-example: taking $25",
         "  off mixes up percent and dollars."],
        "Ask: 10% off $60 - what is the discount? Boards. Write it... chin it... "
        "show me. Expect $6.")


def vocab_of(prs):
    def example(sl, x, y, w, h):
        V.frac_bar(sl, x + 0.30, y + 0.40, 4.70, 0.60, 10, 1, label=None)
        G.big_text(sl, x + 0.20, y + 1.30, 4.90, "10% of 50 = 5", size=26,
                   color=GREEN)

    def nonexample(sl, x, y, w, h):
        G.big_text(sl, x + 0.20, y + 0.70, 4.90, "10% of 50 = 500?", size=26,
                   color=RED)

    return G.vocab(
        prs, "Percentage of",
        "A percentage of an amount is that many hundredths of it.",
        ["One tenth of 50 is 5."], ["10% of an amount is smaller than it."],
        example, nonexample,
        ["10% of 50 is one tenth of 50: 5.",
         "Non-example: 500 is bigger than 50. A part cannot be bigger than the",
         "  whole while the percent is under 100."],
        "Ask: 10% of 80? Boards. Write it... chin it... show me. Expect 8.")


def i_do(prs):
    def draw(sl):
        G.story_card(sl, "Find 10%, 20%, 5% and 25% of 60.", size=24)
        rows = [("10%", "60 ÷ 10", "6"), ("20%", "2 x 10% = 2 x 6", "12"),
                ("5%", "half of 10% = half of 6", "3"), ("25%", "a quarter: 60 ÷ 4",
                                                          "15")]
        steps = []
        for i, (p, how, ans) in enumerate(rows):
            y = 2.45 + i * 0.85
            steps.append(capture(sl, lambda y=y, p=p, how=how, ans=ans: [
                G.big_text(sl, 0.80, y, 1.60, p, size=26, color=ORANGE, h=0.70),
                G.big_text(sl, 2.60, y, 6.80, how, size=24, h=0.70),
                G.big_text(sl, 9.60, y, 2.80, ans, size=28, color=GREEN, h=0.70)]))
        steps.append(capture(sl, lambda: V.answer_banner(
            sl, 0.60, 6.10, 12.15, "Find 10% first. Build the rest from it.",
            size=24, h=0.62)))
        return steps

    return G.built(
        prs, "I Do: Build From 10%", "teacher", draw,
        [
            "SAY:",
            "- 10% is one tenth. 60 divided by 10 is 6.",
            "- 20% is two lots of 10%: 12.",
            "- 5% is half of 10%: 3.",
            "- 25% is a quarter: 60 divided by 4 is 15.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is 10%? Divide by 10.",
            "- How is this percent made from 10%, 5%, 25% or 50%?",
            "- Is my answer smaller than the whole? It should be.",
            "",
            "CHECK (mid-model): before click 3 - boards: 30% of 60? Write it... chin",
            "it... show me. Expect 18.",
            "",
            "CLICK 1 - 10%.",
            "CLICK 2 - 20%.",
            "CLICK 3 - 5%.",
            "CLICK 4 - 25%.",
            "CLICK 5 - the rule.",
            "",
            "TEACHER NOTES:",
            "VC2M6N07 elaborations: 10%, 25%, 50% via fraction and decimal",
            "equivalents.",
        ])


def hinge_1(prs):
    def reveal(sl):
        return (V.frac_bar(sl, 1.20, 3.25, 7.00, 0.55, 10, 1, label="35")
                + [textbox(sl, 1.20, 4.00, 11.00, 0.50,
                           "10% is one tenth: 350 ÷ 10 = 35.", size=22, bold=True,
                           color=CHALK)])

    return G.hinge(
        prs, "What is 10% of 350?", None,
        ["3.5", "35", "340", "3500"], reveal,
        ("B: 350 ÷ 10 = 35.", 4.80),
        "Multiplying instead of dividing",
        "D multiplies by 10. But 10% is a part of 350, so it must be smaller: "
        "divide by 10. C takes away 10.",
        2, "I know it is 35 because ...", "B", "Ds")


def reteach_1(prs):
    def draw(sl):
        V.frac_bar(sl, 1.30, 2.60, 10.60, 0.80, 10, 1,
                   part_labels=["35"] + [""] * 9)
        textbox(sl, 1.30, 3.60, 10.60, 0.60, "350 cut into 10 equal parts: each is 35.",
                size=22, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.30, 11.45, "10% of 350 = 35.", size=26, h=0.70)

    return G.reteach(
        prs, "Ten Equal Parts", "10% is one part of 10.", draw,
        ["Cut 350 into 10 equal parts. Each part is 35.",
         "10% is one part, so 35."],
        ["Hands on: $350 in play money split into 10 piles.",
         "Try next on boards: 10% of 240. Expect 24."])


def we_do_1(prs):
    rows = [("50% of 86", "half", "43"), ("25% of 120", "a quarter", "30"),
            ("30% of 70", "3 x 10% = 3 x 7", "21"), ("15% of 60", "10% + 5% = 6 + 3",
                                                    "9")]

    def draw(sl):
        steps = []
        for i, (q, how, ans) in enumerate(rows):
            y = 1.70 + i * 1.10
            V.panel(sl, 0.60, y, 12.15, 0.95)
            G.big_text(sl, 0.80, y + 0.12, 3.40, q, size=24, h=0.70)
            steps.append(capture(sl, lambda y=y, how=how, ans=ans: [
                G.big_text(sl, 4.30, y + 0.12, 5.40, how, size=22, color=BLUE, h=0.70),
                G.big_text(sl, 9.80, y + 0.12, 2.60, ans, size=28, color=GREEN,
                           h=0.70)]))
        return steps

    return G.built(
        prs, "We Do: Percentage of an Amount", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first: 50% is half. Half of 86 is 43.",
            "- Your turn: 25% of 120. Write it... chin it... show me.",
            "- Then 30% of 70 and 15% of 60. Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does row 1; students do rows 2 to 4.",
            "- After row 4, cold call: How did you build 15%? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I built it from ... because ...",
            "",
            "CLICK 1 - 43 (teacher).",
            "CLICK 2 - 30.",
            "CLICK 3 - 21.",
            "CLICK 4 - 9.",
        ])


def we_do_2(prs):
    def draw(sl):
        G.story_card(sl, "Shoes cost $80. They are 25% off. What do you pay?",
                     size=22)
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "Discount: 25% of $80 = a quarter = $20.")),
            capture(sl, lambda: V.frac_bar(sl, 7.20, 2.60, 5.40, 0.60, 4, 1,
                                           part_labels=["$20", "$20", "$20", "$20"])),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.55, 2, "Pay: $80 - $20 = $60.")),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 5.00, 12.15, "You pay $60. Check: $60 + $20 = $80.",
                size=24, h=0.62)),
        ]

    return G.built(
        prs, "We Do: The Sale Price", "whiteboard", draw,
        [
            "SAY:",
            "- Two steps: find the discount, then take it off.",
            "- Step 1 on your board. Write it... chin it... show me.",
            "- Step 2. Write it... chin it... show me.",
            "",
            "DO:",
            "- Students do both steps; reveal after the boards are scanned.",
            "- After step 2, cold call: Why take it away? Then: Do you agree? Add",
            "  one thing.",
            "",
            "STEM for the cold call: I know I pay $60 because ...",
            "",
            "CLICK 1 - the discount: $20.",
            "CLICK 2 - the bar in quarters.",
            "CLICK 3 - pay $60.",
            "CLICK 4 - the answer and the check.",
        ])


def hinge_2(prs):
    def reveal(sl):
        return [textbox(sl, 1.20, 3.30, 11.40, 1.20,
                        ["10% of 60 = 6, so 30% = 18.",
                         "5% = 3. 30% + 5% = 18 + 3 = 21."], size=22, bold=True,
                        color=CHALK)]

    return G.hinge(
        prs, "What is 35% of 60?", None,
        ["21", "35", "25", "95"], reveal,
        ("A: 30% + 5% = 18 + 3 = 21.", 4.80),
        "Taking the percent away",
        "C works out 60 - 35. But 35% is a part of 60, built from 10% and 5%: "
        "18 + 3 = 21.",
        3, "I know it is 21 because ...", "A", "Cs")


def reteach_2(prs):
    def draw(sl):
        G.grid_rows(sl, 2.20, 2.50, ["10%", "30%", "5%", "35%"],
                    [["6", "18", "3", "21"]], w=8.80, size=24, row_h=0.80)
        V.answer_banner(sl, 0.95, 5.20, 11.45, "35% = 30% + 5% = 21.", size=26,
                        h=0.70)

    return G.reteach(
        prs, "Build It Up", "Make 35% from pieces you know.", draw,
        ["10% of 60 is 6. Three of them make 30%: 18.",
         "Half of 10% is 5%: 3. 18 and 3 is 21."],
        ["A 10% / 5% / 25% / 50% build-it card on every table.",
         "Try next on boards: 15% of 40. Expect 6."])


def _enabler_pic(sl, x, y, w, h):
    V.frac_bar(sl, x + 0.20, y, 3.20, 0.45, 2, 1, part_labels=["10", "10"])


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "30% of 80?", size=15, bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "10% = 80 ÷ 10 = 8.", size=15, bold=True,
            color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "30% = 3 x 8 = 24.", size=15, bold=True,
            color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Find 10% first, then build. For a discount, take it off at the end.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose C in Hinge 2.",
    "- Enabling Scaffold: bars cut into halves, quarters and tenths.",
    "- Where to start (f): pick an easy discount like 50%, then ask what",
    "  price halves to $48. Then try 25% or 20%.",
    "- Feedback names the step: You found 10% first and built 30% from it -",
    "  that is why it is right.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 10  (b) 4  (c) 15.",
    "Core: (d) 9  (e) 12  (f) open - e.g. $60 with 20% off, $96 with 50%",
    "off, $64 with 25% off; check each discount comes off to leave $48.",
    "Extension: (g) $12 off, pay $68  (h) 30% off ($15 is more than $12).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Percentage of an Amount",
        "First, find 10% (or a half or a quarter).   Next, build the percent.   "
        "Then, take off any discount.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.60, q_size=16,
                     a_size=15, questions=[
                         ("50% of 20 = ?", "10"),
                         ("10% of 40 = ?", "4"),
                         ("1/2 of 30 = ?", "15"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[("10% of 90 = ?", "9"), ("25% of 48 = ?", "12"),
                             ("Choose a price and a discount so you pay $48. "
                              "Find 2 ways.", "e.g. $60, 20% off")]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("$80 jacket, 15% off. What do you pay?", "$68"),
            ("Better deal on $50: 30% off or $12 off?", "30% off ($15)"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


SESSION_4 = dict(
    session=4,
    resource_key=4,
    lesson_label="Lesson 4",
    topic="Percentage of an Amount",
    header_notes=[
        "SAY:",
        "- Today: how much is 25% off? We find a percentage of an amount.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 4 of 5. Build every percent from 10%, 5%, 25% and",
        "50% (VC2M6N07).",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (divide by 10), Hinge 2 (build 35%), Exit",
        "Ticket.",
    ],
    review_focus="Chance as a Fraction and a Percentage",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Chance.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from Term 3, then a two-item Do Now from this week.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Division",
    fluency_model=DIV.FLUENCY_MODEL,
    fluency_turn=DIV.FLUENCY_TURN,
    fluency_practice=DIV.FLUENCY_PRACTICE,
    fluency_fn=bus_fluency,
    launch_title="Prior Knowledge: Half Price!",
    launch_materials="Play money, bar strips",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- Play money on every table.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 4)),
    intention="We are learning to find a percentage of an amount.",
    criteria=["find 50% and 10% of an amount.",
              "build other percentages from 10%, 5% and 25%.",
              "work out a discount and the sale price."],
    li_notes=G.li_notes("halves and tenths of an amount (Level 4)",
                        "building percentages (VC2M5N04, VC2M6N07)",
                        "discounts (VC2M6N07)"),
    word_a="Discount",
    word_b="Percentage of",
    mini_a=mini_discount,
    mini_b=mini_of,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_discount,
    vocab_b=vocab_of,
    explore_title="Percentage of an Amount",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Percentage of an Amount",
                          "Grid books, play money",
                          ["Find 10% (or a half or a quarter).",
                           "Build the percent.", "Take off any discount."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("What is 20% of 45?",
                    "Mia says 10% of 300 = 3000. Find her mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=22,
    exit_notes=G.exit_notes(
        "20% of 45.", "find Mia's mistake and fix it.",
        "(1) 10% = 4.5, so 20% = 9. (2) Divide by 10, not multiply: 30.",
        "sit with them first in Session 5's You Do (build from 10%).",
        "sit with them first in Session 5's You Do; its Do Now revisits it too."),
    reflect_criteria=["I can find 50% and 10% of an amount.",
                      "I can build other percentages from 10%, 5% and 25%.",
                      "I can work out a discount and the sale price."],
    reflect_question="Turn and talk: which percent do you find first, and why?",
    reflect_notes=G.reflect_notes("Next session: a sale day, and games."),
)
