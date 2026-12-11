"""
DCE MODEL EXAMPLE - Grade 5/6 Session 5, OPTION 1: Review and Apply - Sale Day.

No new content: the I Do, We Do and hinges revisit the week's wobbles inside a
shopping sale, Your Turn applies the week with open problems, and the
Summarise ends with a rotation (Your Turn, the Order Up! game, the teacher
table for check-ins and re-teaching).

Core: VC2M6N07, VC2M5N04, VC2M6N03. Floor: VC2M4N01. Ceiling: VC2M6N09
(financial modelling, justifying choices).

Fluency: Speedy Number Facts; Week 6 is even, so multiplication facts.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _pv_vis as PV
import _dce56 as G
import _dce56_s2 as S2
import _dce56_s4 as S4
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Perimeter and Area",
        "Answer on your whiteboard.",
        [
            {"q": "Perimeter of a 7 m by 3 m rectangle?", "a": "20 m"},
            {"q": "Area of a 7 m by 3 m rectangle?", "a": "21 m²"},
            {"q": "A square has perimeter 24 cm. Side?", "a": "6 cm"},
            {"q": "Area 36 m², one side 4 m. Other side?", "a": "9 m"},
        ],
        "Perimeter and area, from Term 3.",
        ["Area and perimeter swapped: perimeter is the edge (add the sides),",
         "area is the squares inside (multiply)."])


def do_now(prs):
    return G.do_now(
        prs, "Percentages",
        [
            {"q": "What is 25% of 36?", "a": "9"},
            {"q": "Raj says 10% of 450 = 4500. Fix it.", "a": "450 ÷ 10 = 45"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - a quarter of 36: 9.",
            "CLICK 2 - 10% is a part, so divide by 10: 45.",
            "",
            "TEACHER NOTES:",
            "Item 2 is the Session 4 exit ticket error with new numbers. Students who",
            "got Session 4 Question 1 or 2 wrong: sit with them first in the You Do.",
        ])


QUICK_FACTS = [
    ("6 x 7", "42"), ("8 x 6", "48"), ("7 x 7", "49"), ("9 x 6", "54"),
    ("8 x 8", "64"), ("7 x 8", "56"), ("9 x 7", "63"), ("6 x 6", "36"),
    ("9 x 9", "81"), ("8 x 9", "72"),
    ("4 x 7", "28"), ("3 x 8", "24"), ("6 x 4", "24"), ("7 x 3", "21"),
    ("9 x 4", "36"), ("5 x 8", "40"), ("6 x 9", "54"), ("7 x 6", "42"),
    ("8 x 4", "32"), ("12 x 3", "36"),
    ("11 x 6", "66"), ("12 x 5", "60"), ("7 x 9", "63"), ("8 x 7", "56"),
    ("9 x 8", "72"), ("6 x 8", "48"), ("4 x 9", "36"), ("7 x 4", "28"),
    ("12 x 4", "48"), ("11 x 8", "88"),
]

FLUENCY_MODEL = dict(
    title="Speedy Number Facts: Week 6",
    facts=QUICK_FACTS,
    note_lines=[
        "SAY:",
        "- Speedy Number Facts. Multiplication facts this week.",
        "- Answers only, in your fluency book. Q1 to 15 down the left half, Q16",
        "  to 30 down the right half.",
        "- Ready... start the timer... go!",
        "",
        "DO:",
        "- Stopwatch counting UP on the board. Stop it at 4:00 - the same cap",
        "  every week.",
        "- Students write their time, tick each column as it appears and write",
        "  their score out of 30.",
        "",
        "CLICK 1 - answers 1 to 10.",
        "CLICK 2 - answers 11 to 20.",
        "CLICK 3 - answers 21 to 30.",
        "",
        "TEACHER NOTES:",
        "Even week: multiplication facts. Same layout every week so scores and",
        "times compare.",
        "",
        "WATCH FOR:",
        "- Skip counting from 0 for 7s and 8s. Name the fact: 7 x 8 is 56.",
    ],
)


PRICES = [("Headphones", "$80", "25% off"), ("Book", "$30", "10% off"),
          ("Sneakers", "$120", "1/3 off"), ("Game", "$60", "$15 off")]


def price_tags(sl, x, y, w=2.85, h=1.70):
    made = []
    for i, (item, price, off) in enumerate(PRICES):
        cx = x + i * (w + 0.18)
        made.append(V.panel(sl, cx, y, w, h))
        made.append(textbox(sl, cx, y + 0.08, w, 0.42, item, size=19, bold=True,
                            color=CHALK, align=PP_ALIGN.CENTER))
        made.append(G.big_text(sl, cx, y + 0.50, w, price, size=28, h=0.55))
        made.append(G.big_text(sl, cx, y + 1.08, w, off, size=22, color=RED, h=0.50))
    return made


def launch(prs):
    def draw(sl):
        price_tags(sl, 0.60, 2.05)
        return [
            capture(sl, lambda: [textbox(sl, 0.60, 4.00, 12.15, 0.60,
                                         "Which item has the biggest discount in "
                                         "dollars? Turn and tell.", size=22,
                                         bold=True, color=BLACK)]),
            capture(sl, lambda: [textbox(sl, 0.60, 4.60, 12.15, 0.60,
                                         "$20, $3, $40, $15: the sneakers.", size=22,
                                         bold=True, color=GREEN)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 5.60, 12.15, "Today: use the whole week to shop the sale.",
                size=21, h=0.60)),
        ]

    return G.built(
        prs, "Sale Day!", "turntalk", draw,
        [
            "SAY:",
            "- A sale. Four items, four kinds of discount.",
            "- Turn and tell: which has the biggest discount in dollars?",
            "",
            "DO:",
            "- Cold call two pairs: how did you work it out?",
            "",
            "CLICK 1 - the question.",
            "CLICK 2 - $20, $3, $40, $15.",
            "CLICK 3 - today's job.",
            "",
            "TEACHER NOTES:",
            "Review and application. The price tags return in the I Do and Your",
            "Turn.",
        ],
        prompt="Our class sale.")


def i_do(prs):
    def draw(sl):
        G.story_card(sl, "Headphones: $80. Shop A: 25% off. Shop B: $18 off. Which "
                         "is cheaper?", size=22)
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Shop A: 25% is a quarter. $80 ÷ 4 = $20 off. "
                "Pay $60.", w=10.5)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.45, 2, "Shop B: $80 - $18 = $62.", w=10.5)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.35, 3, "Compare: $60 < $62. Does it make sense? 25% "
                "of $80 is more than $18.", w=10.5)),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 5.70, 12.15, "Shop A is cheaper by $2.", size=26, h=0.66)),
        ]

    return G.built(
        prs, "I Do: Which Deal Is Better?", "teacher", draw,
        [
            "SAY:",
            "- Two shops, two kinds of discount. I need the same kind of number to",
            "  compare: the price I pay.",
            "- Shop A: 25% is a quarter. A quarter of $80 is $20, so I pay $60.",
            "- Shop B: $18 off. $80 take away $18 is $62.",
            "- $60 is less than $62, so Shop A is cheaper.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is the question asking? The cheaper price.",
            "- How do I make the two deals comparable?",
            "- Does my answer make sense?",
            "",
            "CHECK (mid-model): before click 2 - boards: what do I pay at Shop A?",
            "Write it... chin it... show me. Expect $60.",
            "",
            "CLICK 1 - Shop A.",
            "CLICK 2 - Shop B.",
            "CLICK 3 - compare and check.",
            "CLICK 4 - the answer.",
            "",
            "TEACHER NOTES:",
            "Reviews Sessions 3 (compare) and 4 (discounts).",
        ])


def hinge_1(prs):
    def reveal(sl):
        return PV.hundredths_grid(sl, 1.20, 3.10, 1.70, 3, 0) + [textbox(
            sl, 3.30, 3.30, 9.30, 1.10, ["0.3 = 3 tenths = 30 hundredths.",
                                         "30 out of 100 = 30%."], size=20, bold=True,
            color=CHALK)]

    return G.hinge(
        prs, "0.3 off! What percent is that?", None,
        ["3%", "0.3%", "30%", "300%"], reveal,
        ("C: 0.3 = 30/100 = 30%.", 4.95),
        "Reading the tenths digit as the percent",
        "A copies the 3. But 0.3 is 3 tenths, which is 30 hundredths. Percent is "
        "out of 100, so 30%.",
        1, "I know it is 30% because ...", "C", "As")


def reteach_1(prs):
    S2.reteach_1(prs)


def we_do_1(prs):
    def draw(sl):
        G.story_card(sl, "Order the discounts from smallest: 1/4 off, 0.2 off, "
                         "30% off", size=22)
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "Same name: 25%, 20%, 30%.", w=10.5)),
            capture(sl, lambda: G.line01(sl, 1.00, 4.30, 11.30, 0.1, 0.4, 0.05,
                                         labels=["10%", "15%", "20%", "25%", "30%",
                                                 "35%", "40%"], size=14)
                    + G.pointer(sl, 1.00, 11.30, 4.30, 0.1, 0.4, 0.20, "0.2",
                                color=BLUE)
                    + G.pointer(sl, 1.00, 11.30, 4.30, 0.1, 0.4, 0.25, "1/4")
                    + G.pointer(sl, 1.00, 11.30, 4.30, 0.1, 0.4, 0.30, "30%",
                                color=ORANGE)),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 5.60, 12.15, "0.2, 1/4, 30%", size=26, h=0.62)),
        ]

    return G.built(
        prs, "We Do: Order the Discounts", "whiteboard", draw,
        [
            "SAY:",
            "- I will do step 1: all as percents. 25%, 20%, 30%.",
            "- Your turn: order them, smallest first. Write it... chin it... show",
            "  me.",
            "",
            "DO:",
            "- Teacher does step 1; students order on boards.",
            "- After click 2, cold call: Where does 0.2 go and why? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know 0.2 is smallest because ...",
            "",
            "CLICK 1 - same name (teacher).",
            "CLICK 2 - the number line.",
            "CLICK 3 - the order.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 3.",
        ])


def we_do_2(prs):
    def draw(sl):
        price_tags(sl, 0.60, 1.55, w=2.85, h=1.70)
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.55, 1, "Book: 10% of $30 = $3 off. Pay $27.", w=10.5)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.40, 2, "Headphones: 25% of $80 = $20 off. Pay $60.",
                w=10.5)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.25, 3, "Both: $27 + $60 = $87.", w=10.5)),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 6.15, 12.15, "Book and headphones: $87.", size=24,
                h=0.62)),
        ]

    return G.built(
        prs, "We Do: Buy Two Things", "whiteboard", draw,
        [
            "SAY:",
            "- Buy the book and the headphones. What do you pay altogether?",
            "- Each step on your board. Write it... chin it... show me.",
            "",
            "DO:",
            "- Students do every step; reveal after the boards are scanned.",
            "- After step 2, cold call: How did you find 25%? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I found the discount by ...",
            "",
            "CLICK 1 - the book.",
            "CLICK 2 - the headphones.",
            "CLICK 3 - the total.",
            "CLICK 4 - the answer.",
            "",
            "TEACHER NOTES:",
            "Fully faded. Reviews Session 4.",
        ])


def hinge_2(prs):
    def reveal(sl):
        return [textbox(sl, 1.20, 3.30, 11.40, 1.20,
                        ["10% of $40 = $4. 5% = $2.", "15% = $4 + $2 = $6 off."],
                        size=22, bold=True, color=CHALK)]

    return G.hinge(
        prs, "15% off $40: the discount?", None,
        ["$6", "$25", "$34", "$60"], reveal,
        ("A: 10% + 5% = $4 + $2 = $6.", 4.80),
        "Taking the percent away as dollars",
        "B works out 40 - 15. But 15% is a part of $40, built from 10% and 5%: "
        "$6. ($34 is the price you pay, not the discount.)",
        3, "I know it is $6 because ...", "A", "Bs")


def reteach_2(prs):
    S4.reteach_2(prs)


def _enabler_pic(sl, x, y, w, h):
    V.frac_bar(sl, x + 0.20, y, 3.20, 0.45, 2, 1, part_labels=["$15", "$15"])


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "$60 with 25% off. What do you pay?", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "25% = a quarter: $60 ÷ 4 = $15 off.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Pay $60 - $15 = $45.", size=15, bold=True,
            color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn: shop the sale in your grid book. Start with the green Enabler.",
    "- Some Core and Extension problems have more than one right answer. Prove",
    "  yours.",
    "",
    "DO:",
    "- 16 minutes. Circulate: start with the students who got Session 4's exit ticket wrong,",
    "  then those who chose A in Hinge 1.",
    "- Where to start (d): find the sale price of each item first.",
    "- Enabling Scaffold: bars in halves, quarters and tenths. Core Template:",
    "  the price / discount / pay table.",
    "- Feedback names the step: You found every sale price before choosing -",
    "  that is why your plan stays under $100.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) $15  (b) $7  (c) 50%.",
    "Core: (d) open - sale prices are $60, $27, $80, $45; e.g. book + sneakers =",
    "$107 is over, book + game = $72  (e) 1/3 off ($30 vs $27)  (f) 1/3, 34%,",
    "0.35.",
    "Extension: (g) no: $100 up 10% is $110, down 10% is $99  (h) open - check",
    "the total and the reason.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Sale Day Problems",
        "First, give each price the same kind of number.   Next, work out each "
        "discount.   Then, choose and justify.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.60, q_size=16,
                     a_size=15, questions=[
                         ("50% of $30 = ?", "$15"),
                         ("10% of $70 = ?", "$7"),
                         ("1/2 as a percent?", "50%"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=15, a_size=14,
                  questions=[
                      ("Use the sale tags. Spend under $100 on 2 items.",
                       "e.g. book + game = $72"),
                      ("$90 coat: 1/3 off or 30% off. Which saves more?",
                       "1/3 off ($30)"),
                      ("Order: 0.35, 1/3, 34%", "1/3, 34%, 0.35"),
                  ]),
        extension=dict(label="Extension", q_size=14, a_size=13, questions=[
            ("A price rises 10%, then drops 10%. Back to the start? Try $100.",
             "no: $110, then $99"),
            ("Plan: 3 items for under $150. Justify.", "check total + reason"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


def rotation(prs):
    return F.rotation_slide(
        prs, "Rotation: Apply, Play, Check In",
        [
            dict(name="Your Turn", icon="gridbook", colour=G.GREEN_BAND, lines=[
                "Sale Day problems on the Your Turn slide.",
                "Green first, then yellow, then red.",
                "Justify every choice.",
            ]),
            dict(name="Game: Order Up!", icon="materials", colour=ORANGE, lines=[
                "Groups of 3. Deal 4 cards each.",
                "Race to put yours in order, smallest first.",
                "Prove it: same name for every card.",
            ]),
            dict(name="Teacher Table", icon="teacher", colour=BLUE, lines=[
                "Check-in group: your teacher calls you.",
                "We fix one thing from this week together.",
                "Then join your game.",
            ]),
        ],
        [
            "SAY:",
            "- Rotation. Two rounds of 8 minutes: Your Turn, then Order Up!,",
            "  or the other way round.",
            "- When I call your name, come to the teacher table.",
            "",
            "DO:",
            "- Check-in group 1: Session 4 exit ticket Question 1 or 2 wrong (10% of",
            "  an amount). Re-teach with the ten-equal-parts bar.",
            "- Check-in group 2: Hinge 1 wrong today (0.3 is 30%). Shade a hundred",
            "  grid together.",
            "- Order Up! uses the Game Cards sheet (linked on the Explore slide):",
            "  print and cut one set per group of 3 before the lesson.",
            "",
            "TEACHER NOTES:",
            "Option 1 is Session 5 in the DCE model (challenging task, games, small-group",
            "check-ins, re-teach if needed). Feedback names the step: You changed",
            "every card to a percent - that is why your order was right.",
        ],
        prompt="Two rounds of 8 minutes. Your teacher calls the check-in groups.")


SESSION_5 = dict(
    session=5,
    resource_key=5,
    lesson_label="Lesson 5",
    topic="Challenging Task - Sale Day",
    header_kind="Challenging Task",
    header_notes=[
        "SAY:",
        "- This week: fractions, decimals, percentages and discounts.",
        "- Today we use all of it at a sale.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 5 of 5 - the Friday option Challenging Task.",
        "The I Do models where to start an open problem; the You Do is open",
        "sale day problems, several with more than one right answer.",
        "",
        "MATERIALS: a visible timer, play money, FDP cards.",
        "",
    ] + F.dce_timing(friday=True) + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (0.3 = 30%), Hinge 2 (15% of $40), Exit Ticket.",
    ],
    review_focus="Perimeter and Area",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Perimeter and area.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from Term 3, then a two-item Do Now from this week.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Speedy Number Facts",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=None,
    fluency_practice=None,
    fluency_fn=G.quick_facts_fn,
    launch_title="Prior Knowledge: Sale Day",
    launch_materials="Play money, FDP cards",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- FDP cards (one set per group of 3) for ordering in Your Turn (f).",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 5)),
    intention="We are learning to use fractions, decimals and percentages to make "
              "good choices in a sale.",
    criteria=["find 50% and 10% of a price.",
              "work out and compare discounts.",
              "choose the best deal and justify it."],
    li_notes=G.li_notes("halves and tenths of a price (Level 4)",
                        "discounts and comparing (VC2M6N07, VC2M6N03)",
                        "financial choices, justified (VC2M6N09)"),
    word_a="Discount",
    word_b="Percent",
    mini_a=S4.mini_discount,
    mini_b=S2.mini_percent,
    vocab_title_notes=[
        "SAY:",
        "- Two words from this week. Read them with me.",
        "- Discount: the amount taken off a price.",
        "- Percent: out of 100.",
        "",
        "DO:",
        "- Choral read each word twice: everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Vocabulary review: spaced retrieval of Sessions 2 and 4 words.",
    ],
    vocab_a=S4.vocab_discount,
    vocab_b=S2.vocab_percent,
    explore_title="Sale Day Problems",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Sale Day Problems",
                          "Grid books, play money, FDP cards",
                          ["Give each price the same kind of number.",
                           "Work out each discount.", "Choose and justify."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("A $50 bag is 20% off. What do you pay?",
                    "Sam says 1/4 off is less than 20% off. Find his mistake. "
                    "Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "the sale price.", "find Sam's mistake and fix it.",
        "(1) 20% of $50 = $10 off, pay $40. (2) 1/4 = 25%, more than 20%.",
        "discounts go into next week's Daily Review.",
        "comparing fractions and percents goes into next week's Do Now."),
    reflect_criteria=["I can find 50% and 10% of a price.",
                      "I can work out and compare discounts.",
                      "I can choose the best deal and justify it."],
    reflect_question="Turn and talk: what was tricky this week? What will you do "
                     "next time?",
    reflect_notes=G.reflect_notes("End of the week: fractions, decimals and "
                                  "percentages applied."),
)
