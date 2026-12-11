"""
DCE MODEL EXAMPLE - Grade 5/6 Session 3: Compare and Order.

Core: VC2M5N01 (order decimals, number line), VC2M5N03 (compare unit
fractions), VC2M6N03 (compare and order with equivalence, justify the order).
Floor: VC2M4N04 (halves and quarters on number lines). Ceiling: VC2M6N09.

Convert every number to the same name (usually percent or hundredths), then
order. The number line shows the order.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _pv_vis as PV
import _dce56 as G
import _cd_s2 as MULT
from _cd_common import mult_fluency
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Area",
        "Find the area. Answer on your whiteboard.",
        [
            {"q": "Rectangle 6 m by 4 m. Area?", "a": "24 m²"},
            {"q": "Square with 5 cm sides. Area?", "a": "25 cm²"},
            {"q": "L-shape: a 6 x 4 and a 2 x 3 rectangle.", "a": "24 + 6 = 30 m²"},
            {"q": "Perimeter of a 6 m by 4 m rectangle?", "a": "20 m"},
        ],
        "Area and perimeter, from Term 3.",
        ["Area and perimeter mixed up: area counts squares inside, perimeter",
         "walks around the edge."])


def do_now(prs):
    return G.do_now(
        prs, "This Week",
        [
            {"q": "Write 0.45 as a percentage.", "a": "45%"},
            {"q": "Ana says 0.5 = 5%. Fix it.", "a": "50%"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - 45 hundredths: 45%.",
            "CLICK 2 - 0.5 is 5 tenths, 50 hundredths: 50%.",
            "",
            "TEACHER NOTES:",
            "Item 2 is Session 2's exit ticket error.",
        ])


def launch(prs):
    def draw(sl):
        cards = ["3/5", "0.55", "58%"]
        for i, text in enumerate(cards):
            V.panel(sl, 1.20 + i * 3.80, 2.10, 3.30, 1.40)
            G.big_text(sl, 1.20 + i * 3.80, 2.30, 3.30, text, size=44, h=1.00)
        return [
            capture(sl, lambda: [textbox(sl, 0.80, 3.80, 11.80, 0.60,
                                         "Which is the biggest? Turn and tell.",
                                         size=24, bold=True, color=BLACK)]),
            capture(sl, lambda: [G.big_text(sl, 1.20 + i * 3.80, 4.45, 3.30, t,
                                            size=28, color=BLUE, h=0.60)
                                 for i, t in enumerate(("60%", "55%", "58%"))]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 5.50, 12.15, "Give them all the same name, then compare.",
                size=21, h=0.60)),
        ]

    return G.built(
        prs, "Which Is the Biggest?", "turntalk", draw,
        [
            "SAY:",
            "- Three numbers with three different names. Which is biggest?",
            "- Turn and tell your partner.",
            "",
            "DO:",
            "- Cold call two pairs: how did you decide?",
            "",
            "CLICK 1 - the question.",
            "CLICK 2 - all three as percents.",
            "CLICK 3 - today's big idea.",
            "",
            "TEACHER NOTES:",
            "Many students pick 58% because 58 is the biggest number they see.",
            "3/5 = 60% is the largest.",
        ],
        prompt="Three names. One question.")


def mini_compare(sl, cx, top, cw, ch):
    G.big_text(sl, cx - 2.00, top + 0.50, 4.00, "0.6 > 55%", size=32)
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "which is bigger?", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_bench(sl, cx, top, cw, ch):
    parts = PV.number_line(sl, cx - 1.70, top + 0.90, 3.40, 0, 1, 0.5,
                           labels=["0", "1/2", "1"], label_size=14)
    del parts
    textbox(sl, cx - 2.10, top + 1.90, 4.20, 0.40, "a number we know well", size=15,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Compare: decide which is bigger or smaller.",
    "- Benchmark: a number we know well, like a half, to compare against.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "",
    "TEACHER NOTES:",
    "From VC2M5N03 / VC2M6N03: compare, order and justify the order.",
]


def vocab_compare(prs):
    def example(sl, x, y, w, h):
        G.big_text(sl, x + 0.20, y + 0.30, 4.90, "0.6 vs 55%", size=30)
        G.big_text(sl, x + 0.20, y + 1.20, 4.90, "60% > 55%", size=30, color=GREEN)

    def nonexample(sl, x, y, w, h):
        G.big_text(sl, x + 0.20, y + 0.30, 4.90, "0.6 vs 55%", size=30)
        G.big_text(sl, x + 0.20, y + 1.20, 4.90, "55 > 6, so 55%?", size=30,
                   color=RED)

    return G.vocab(
        prs, "Compare",
        "To compare, give both numbers the same name, then decide which is bigger.",
        ["0.6 = 60%, and 60% > 55%."], ["Comparing 55 with 6 ignores the names."],
        example, nonexample,
        ["Compare means decide which is bigger, after giving both the same name.",
         "Non-example: 55 is bigger than 6, but 0.6 is 60%."],
        "Ask: 0.3 or 25%? Fingers, voices off: 1 for 0.3, 2 for 25%. Expect 1.")


def vocab_bench(prs):
    def example(sl, x, y, w, h):
        parts = PV.number_line(sl, x + 0.40, y + 1.20, 4.50, 0, 1, 0.5,
                               labels=["0", "1/2", "1"], label_size=18)
        del parts
        PV.line_pointer(sl, x + 0.40, 4.50, y + 1.20, 0, 1, 0.6, label="3/5")
        PV.line_pointer(sl, x + 0.40, 4.50, y + 1.20, 0, 1, 0.4, label="0.4",
                        color=BLUE)

    def nonexample(sl, x, y, w, h):
        G.big_text(sl, x + 0.20, y + 0.70, 4.90, "3/5 vs 0.4: guess?", size=28,
                   color=RED)

    return G.vocab(
        prs, "Benchmark",
        "A benchmark is a number we know well, like 1/2, used to compare.",
        ["3/5 is more than a half;", "0.4 is less."], ["Guessing without a benchmark."],
        example, nonexample,
        ["A benchmark is a number we know well, like a half.",
         "Example: 3/5 is more than a half and 0.4 is less, so 3/5 is bigger."],
        "Ask: is 0.48 more or less than a half? Thumbs, voices off. Expect down.")


def i_do(prs):
    def draw(sl):
        G.story_card(sl, "Order from smallest: 2/5, 0.45, 42%", size=24)

        def line():
            made = G.line01(sl, 1.00, 4.70, 11.30, 0.3, 0.5, 0.05,
                            labels=["30%", "35%", "40%", "45%", "50%"], size=15)
            made += G.pointer(sl, 1.00, 11.30, 4.70, 0.3, 0.5, 0.40, "2/5")
            made += G.pointer(sl, 1.00, 11.30, 4.70, 0.3, 0.5, 0.42, "42%",
                              color=ORANGE)
            made += G.pointer(sl, 1.00, 11.30, 4.70, 0.3, 0.5, 0.45, "0.45",
                              color=BLUE)
            return made

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.45, 1, "Same name: 2/5 = 40/100 = 40%.", w=10.0)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.05, 2, "0.45 = 45/100 = 45%. 42% stays.", w=10.0)),
            capture(sl, line),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 6.10, 12.15, "2/5, 42%, 0.45 (40%, 42%, 45%)", size=24,
                h=0.62)),
        ]

    return G.built(
        prs, "I Do: Same Name, Then Order", "teacher", draw,
        [
            "SAY:",
            "- Three names. I give them all the same name: percent.",
            "- 2/5 is 40/100, 40%. 0.45 is 45 hundredths, 45%. 42% stays.",
            "- On the number line: 40, 42, 45. Smallest first: 2/5, 42%, 0.45.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which name is easiest to compare? Percent.",
            "- Did I rename each one to the same amount?",
            "- Does the number line agree with my order?",
            "",
            "CHECK (mid-model): before click 3 - boards: 2/5 as a percent? Write",
            "it... chin it... show me. Expect 40%.",
            "",
            "CLICK 1 - 2/5 = 40%.",
            "CLICK 2 - 0.45 = 45%.",
            "CLICK 3 - the number line.",
            "CLICK 4 - the order.",
            "",
            "TEACHER NOTES:",
            "The order is written with the original names - the question's names.",
        ])


def hinge_1(prs):
    def reveal(sl):
        return [textbox(sl, 1.20, 3.30, 11.40, 1.20,
                        ["As percents: 70%, 75%, 72%, 69%.",
                         "3/4 = 75/100 = 75% is the largest."], size=22, bold=True,
                        color=CHALK)]

    return G.hinge(
        prs, "Which is the largest?", None,
        ["0.7", "0.69", "72%", "3/4"], reveal,
        ("D: 3/4 = 75%, larger than 72%, 70% and 69%.", 4.80),
        "More digits means bigger",
        "B picks 0.69 because 69 looks bigger than 7. But 0.7 is 70 hundredths. "
        "Compare with the same name: 3/4 is 75%.",
        2, "I know it is 3/4 because ...", "D", "Bs")


def reteach_1(prs):
    def draw(sl):
        PV.pv_chart(sl, 3.30, 2.40, ["O", ".", "t", "h"], rows=2,
                    values=[["0", ".", "7", "0"], ["0", ".", "6", "9"]])
        V.answer_banner(sl, 0.95, 5.40, 11.45, "Line up the places: 0.70 > 0.69.",
                        size=26, h=0.70)

    return G.reteach(
        prs, "Line Up the Places", "Write both in the chart. Fill the gap with 0.",
        draw,
        ["0.7 is 0.70. Compare tenths first: 7 tenths beats 6 tenths.",
         "So 0.7 is bigger than 0.69, even though 69 has more digits."],
        ["O . t h strips on every table.",
         "Try next on boards: 0.5 or 0.48? Expect 0.5."])


def we_do_1(prs):
    sets = [("0.6, 3/4, 65%", "60%, 75%, 65%", "0.6, 65%, 3/4"),
            ("1/2, 0.48, 52%", "50%, 48%, 52%", "0.48, 1/2, 52%"),
            ("1/4, 0.3, 28%", "25%, 30%, 28%", "1/4, 28%, 0.3")]

    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.15, 0.50, "Order from smallest. Same name first.",
                size=19, bold=True, color=CHALK)
        steps = []
        for i, (q, same, order) in enumerate(sets):
            y = 2.20 + i * 1.25
            V.panel(sl, 0.60, y, 12.15, 1.10)
            G.big_text(sl, 0.80, y + 0.18, 3.60, q, size=24, h=0.70)
            steps.append(capture(sl, lambda y=y, same=same, order=order: [
                G.big_text(sl, 4.50, y + 0.18, 3.80, same, size=22, color=BLUE,
                           h=0.70),
                G.big_text(sl, 8.40, y + 0.18, 4.20, order, size=24, color=GREEN,
                           h=0.70)]))
        return steps

    return G.built(
        prs, "We Do: Order Them", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first: 60%, 75%, 65%. Smallest first: 0.6, 65%, 3/4.",
            "- Your turn: set 2. Write it... chin it... show me.",
            "- Then set 3. Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does set 1; students do sets 2 and 3.",
            "- After set 2, cold call: How did you place 1/2? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I know ... is smallest because ...",
            "",
            "CLICK 1 - set 1 (teacher).",
            "CLICK 2 - set 2.",
            "CLICK 3 - set 3.",
        ])


def we_do_2(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.55, 12.15, 0.50, "Place each one on the number line.",
                size=19, bold=True, color=CHALK)
        G.line01(sl, 1.00, 3.80, 11.30, 0, 1, 0.1, size=15)
        items = [(0.25, "1/4", RED), (0.5, "50%", ORANGE), (0.8, "0.8", BLUE),
                 (0.35, "35%", G.PURPLE)]
        steps = [capture(sl, lambda v=v, t=t, c=c: G.pointer(
            sl, 1.00, 11.30, 3.80, 0, 1, v, t, color=c)) for v, t, c in items]
        steps.append(capture(sl, lambda: V.answer_banner(
            sl, 0.60, 5.20, 12.15, "Order: 1/4, 35%, 50%, 0.8", size=24, h=0.62)))
        return steps

    return G.built(
        prs, "We Do: On the Number Line", "whiteboard", draw,
        [
            "SAY:",
            "- Where does 1/4 go? Point on your board's line. Write it... chin",
            "  it... show me.",
            "- Then 50%, 0.8 and 35%.",
            "",
            "DO:",
            "- Students place each; reveal after the boards are scanned.",
            "- After 35%, cold call: Why between 0.3 and 0.4? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I know it goes here because ...",
            "",
            "CLICK 1 - 1/4.",
            "CLICK 2 - 50%.",
            "CLICK 3 - 0.8.",
            "CLICK 4 - 35%.",
            "CLICK 5 - the order.",
            "",
            "TEACHER NOTES:",
            "VC2M6N03: on the same number line, and justify the order.",
        ])


def hinge_2(prs):
    def reveal(sl):
        made = G.line01(sl, 1.20, 3.90, 7.00, 0, 0.5, 0.1, size=14)
        made += G.pointer(sl, 1.20, 7.00, 3.90, 0, 0.5, 0.25, "1/4")
        made += G.pointer(sl, 1.20, 7.00, 3.90, 0, 0.5, 0.30, "30%", color=ORANGE)
        made += G.pointer(sl, 1.20, 7.00, 3.90, 0, 0.5, 0.40, "0.4", color=BLUE)
        made.append(textbox(sl, 8.70, 3.30, 4.00, 1.00, ["25%, 30%, 40%"], size=22,
                            bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "Order from smallest: 0.4, 1/4, 30%", None,
        ["0.4, 1/4, 30%", "1/4, 30%, 0.4", "30%, 1/4, 0.4", "1/4, 0.4, 30%"], reveal,
        ("B: 25%, 30%, 40%.", 4.75),
        "Reading 0.4 as 4%",
        "D puts 0.4 before 30% as if 0.4 were 4%. 0.4 is 4 tenths: 40%. With "
        "every number as a percent, the order is 25%, 30%, 40%.",
        3, "I know the order because ...", "B", "Ds", option_size=18)


def reteach_2(prs):
    def draw(sl):
        G.three_names(sl, 1.60, 2.60, 10.00, "4/10", "0.4", "40%", size=30)
        V.answer_banner(sl, 0.95, 5.20, 11.45, "0.4 is 40%, not 4%.", size=26, h=0.70)

    return G.reteach(
        prs, "Tenths Are Tens of Percent", "0.4 is 4 tenths.", draw,
        ["4 tenths is 40 hundredths, so 40 percent.",
         "Every tenth is worth 10 percent."],
        ["Shade 4 columns of a hundred grid: count 40 squares.",
         "Try next on boards: 0.7 as a percent. Expect 70%."])


def _enabler_pic(sl, x, y, w, h):
    PV.tenths_bar(sl, x + 0.10, y, 3.30, 0.40, 3)
    PV.tenths_bar(sl, x + 0.10, y + 0.50, 3.30, 0.40, 7)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Order: 2/5, 0.45, 42%", size=15, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Same name: 40%, 45%, 42%.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Smallest first: 2/5, 42%, 0.45", size=15,
            bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Same name first, then order. Write the order with the original names.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose D in Hinge 1.",
    "- Enabling Scaffold: tenths bars and a 0 to 1 number line drawn.",
    "- Feedback names the step: You changed them all to percents first - that",
    "  is why your order is right.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 0.7  (b) 1/2  (c) 0.6.",
    "Core: (d) 0.6, 65%, 3/4  (e) 0.48, 1/2, 52%  (f) 0.3 > 1/4.",
    "Extension: (g) 0.85, 86%, 7/8 (7/8 = 87.5%)  (h) e.g. 0.32 (1/3 = 0.333...).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Compare and Order",
        "First, give every number the same name.   Next, compare.   "
        "Then, write the order with the original names.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.95, q_size=16,
                     a_size=15, questions=[
                         ("Bigger: 0.3 or 0.7?", "0.7"),
                         ("Bigger: 1/2 or 0.4?", "1/2"),
                         ("Bigger: 50% or 0.6?", "0.6"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[("Order: 0.6, 3/4, 65%", "0.6, 65%, 3/4"),
                             ("Order: 1/2, 0.48, 52%", "0.48, 1/2, 52%"),
                             ("> or <: 0.3 ? 1/4", "0.3 > 1/4")]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Order: 7/8, 0.85, 86%", "0.85, 86%, 7/8"),
            ("Find a number between 0.31 and 1/3.", "e.g. 0.32"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


SESSION_3 = dict(
    session=3,
    resource_key=3,
    lesson_label="Lesson 3",
    topic="Compare and Order Fractions, Decimals and Percentages",
    header_notes=[
        "SAY:",
        "- Today we compare and order all three names.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 3 of 5. Same name first, then order; the number",
        "line justifies the order (VC2M6N03).",
        "",
    ] + F.dce_timing() + [
        "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core.",
        "",
        "DECISION POINTS: Hinge 1 (more digits is not bigger), Hinge 2 (0.4 is",
        "40%), Exit Ticket.",
    ],
    review_focus="Area of Rectangles and Composite Shapes",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Area.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval from Term 3, then a two-item Do Now from this week.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Multiplication",
    fluency_model=MULT.FLUENCY_MODEL,
    fluency_turn=MULT.FLUENCY_TURN,
    fluency_practice=MULT.FLUENCY_PRACTICE,
    fluency_fn=mult_fluency,
    launch_title="Prior Knowledge: Which Is the Biggest?",
    launch_materials="Number lines, O . t h strips",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- A 0 to 1 number line drawn on every whiteboard.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 3)),
    intention="We are learning to compare and order fractions, decimals and "
              "percentages.",
    criteria=["compare two decimals or two fractions with a benchmark.",
              "give numbers the same name and order them.",
              "place them on a number line and justify the order."],
    li_notes=G.li_notes("benchmarks on a number line (Level 4, VC2M4N04)",
                        "ordering decimals and fractions (VC2M5N01, VC2M5N03)",
                        "justifying the order on one number line (VC2M6N03)"),
    word_a="Compare",
    word_b="Benchmark",
    mini_a=mini_compare,
    mini_b=mini_bench,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_compare,
    vocab_b=vocab_bench,
    explore_title="Compare and Order",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Compare and Order",
                          "Grid books, number lines",
                          ["Give every number the same name.", "Compare.",
                           "Write the order with the original names."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Order from smallest: 0.25, 1/5, 30%",
                    "Leo says 0.45 > 0.6 because 45 > 6. Find his mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "the order.", "find Leo's mistake and fix it.",
        "(1) 1/5, 0.25, 30% (20%, 25%, 30%). (2) 0.6 = 0.60 = 60% > 45%.",
        "Session 4's Do Now revisits ordering - sit with them then.",
        "Session 4's Do Now has the same error - work with them then."),
    reflect_criteria=["I can compare two numbers with a benchmark.",
                      "I can give numbers the same name and order them.",
                      "I can justify the order on a number line."],
    reflect_question="Turn and talk: which name do you like to compare in, and "
                     "why?",
    reflect_notes=G.reflect_notes("Next session: a percentage of an amount."),
)
