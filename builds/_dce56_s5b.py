"""
DCE MODEL EXAMPLE - Grade 5/6 Session 5, OPTION 2: Games Day.

Three games, taught before they are played:
    FDP Match      memory pairs of equivalent fraction / decimal / percent cards
    Order Up!      race to order four cards, smallest first
    Discount Dash  roll a discount, find the sale price; lowest bill wins

Launch 'I Do' models an FDP Match turn; the We Do plays Order Up! and
Discount Dash with the class; the Summarise is the rotation with the teacher
table for check-ins. Core: VC2M5N04, VC2M6N03, VC2M6N07. Floor: VC2M4N01.
Ceiling: VC2M6N09.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _pv_vis as PV
import _dce56 as G
import _dce56_s2 as S2
import _dce56_s3 as S3
import _dce56_s4 as S4
import _dce56_s5 as S5
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox


def card(sl, x, y, text, w=1.80, h=1.10, colour=BLUE, size=26, face_up=True):
    box = G.G.W._rect(sl, x, y, w, h, G.WHITE if face_up else colour, line=colour,
                      line_w=2.5, kind=G.G.MSO_SHAPE.ROUNDED_RECTANGLE)
    if not face_up:
        return [box]
    return [box, G.big_text(sl, x, y + 0.10, w, text, size=size, h=h - 0.20)]


GAMES = [("FDP Match", "Find equal pairs."), ("Order Up!", "Race to order 4 cards."),
         ("Discount Dash", "Roll a discount. Lowest bill wins.")]


def launch(prs):
    def draw(sl):
        xs = [0.60 + i * 4.15 for i in range(3)]
        for x, (name, line) in zip(xs, GAMES):
            V.panel(sl, x, 2.05, 3.90, 3.30)
            textbox(sl, x, 2.12, 3.90, 0.46, name, size=24, bold=True, color=CHALK,
                    align=PP_ALIGN.CENTER)
            textbox(sl, x + 0.10, 4.70, 3.70, 0.55, line, size=16, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)
        card(sl, xs[0] + 0.15, 2.95, "3/4", w=1.70, h=1.30)
        card(sl, xs[0] + 2.05, 2.95, "75%", w=1.70, h=1.30, colour=ORANGE)
        for i, t in enumerate(("0.6", "1/4", "45%")):
            card(sl, xs[1] + 0.20 + i * 1.20, 3.05, t, w=1.10, h=1.00, size=20)
        G.big_text(sl, xs[2], 3.05, 3.90, "$60, 25% off", size=26, h=0.60)
        G.big_text(sl, xs[2], 3.65, 3.90, "pay $45", size=24, color=GREEN, h=0.60)

        def tag(i, text, fill):
            return lambda: [
                G.G.W._rect(sl, xs[i] + 0.55, 5.45, 2.80, 0.52, fill, line=None,
                            kind=G.G.MSO_SHAPE.ROUNDED_RECTANGLE),
                G.G.W._label(sl, xs[i] + 0.55, 5.45, 2.80, 0.52, text, 17,
                             color=G.WHITE)]

        return [
            capture(sl, tag(0, "equivalence", G.TEAL)),
            capture(sl, tag(1, "compare and order", ORANGE)),
            capture(sl, tag(2, "percent of", G.GREEN_BAND)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.15, 12.15, "Win by using the maths, not by luck alone.",
                size=20, h=0.58)),
        ]

    return G.built(
        prs, "Games Day!", "turntalk", draw,
        [
            "SAY:",
            "- Games day! Three games, each uses this week's maths.",
            "- Turn and tell: which game needs equivalent names?",
            "",
            "DO:",
            "- Cold call two pairs.",
            "",
            "CLICK 1 - FDP Match: equivalence.",
            "CLICK 2 - Order Up!: compare and order.",
            "CLICK 3 - Discount Dash: percent of an amount.",
            "CLICK 4 - today's goal.",
            "",
            "TEACHER NOTES:",
            "OPTION 2 (games day). The games are taught before they are played.",
        ],
        prompt="Three games that use our maths.")


def our_week(prs):
    return G.organiser(prs, 5, today="use the week's maths to play three games")


def i_do(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.50, 12.15, 0.50, "FDP Match: cards face down. Turn 2. "
                "Keep them if they are worth the same.", size=19, bold=True,
                color=CHALK)
        for r in range(2):
            for c in range(4):
                card(sl, 6.60 + c * 1.55, 2.20 + r * 1.30, "", w=1.35, h=1.10,
                     colour=G.PURPLE, face_up=False)
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.25, 1, "Turn 2 cards: 2/5 and 40%.", w=4.6)
                + card(sl, 6.60, 2.20, "2/5", w=1.35, h=1.10, size=24)
                + card(sl, 8.15, 2.20, "40%", w=1.35, h=1.10, colour=ORANGE,
                       size=24)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.20, 2, "Same name: 2/5 = 4/10 = 40/100 = 40%.", w=4.6)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.15, 3, "A match! Keep the pair. Say: 2/5 = 40%.", w=4.6)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.10, 4, "Next turn: 0.3 and 3%. Not a match: 0.3 = 30%.",
                w=4.6) + card(sl, 6.60, 4.80, "0.3", w=1.35, h=1.10, size=24)
                + card(sl, 8.15, 4.80, "3%", w=1.35, h=1.10, colour=ORANGE,
                       size=24)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.25, 12.15, "Most pairs at the end wins.", size=20,
                h=0.56)),
        ]

    return G.built(
        prs, "I Do: Play FDP Match", "teacher", draw,
        [
            "SAY:",
            "- Watch me play FDP Match. I turn over 2/5 and 40%.",
            "- Are they worth the same? I rename: 2/5 is 4/10, 40/100, 40%. Match!",
            "- Next turn: 0.3 and 3%. 0.3 is 30%, not 3%. No match - I turn them",
            "  back.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is each card out of 100?",
            "- Are they the same amount?",
            "- Did I prove it out loud?",
            "",
            "CHECK (mid-model): before click 4 - boards: 0.3 as a percent? Write",
            "it... chin it... show me. Expect 30%.",
            "",
            "CLICK 1 - turn 2/5 and 40%.",
            "CLICK 2 - same name.",
            "CLICK 3 - a match.",
            "CLICK 4 - 0.3 and 3%: no match.",
            "CLICK 5 - how to win.",
            "",
            "TEACHER NOTES:",
            "Reviews Sessions 1 and 2. Cards are on the Game Cards sheet.",
        ])


def hinge_1(prs):
    def reveal(sl):
        return PV.hundredths_grid(sl, 1.20, 3.10, 1.70, 2, 5) + [textbox(
            sl, 3.30, 3.30, 9.30, 1.10, ["1/4 = 25/100 = 0.25 = 25%."], size=22,
            bold=True, color=CHALK)]

    return G.hinge(
        prs, "FDP Match: which card matches 1/4?", None,
        ["0.4", "14%", "25%", "0.14"], reveal,
        ("C: 1/4 = 25/100 = 25%.", 4.95),
        "Copying the digits",
        "A and D copy the 1 and the 4. Rename to hundredths first: x 25 makes "
        "25/100, so 25%.",
        2, "I know it is 25% because ...", "C", "As and Ds")


def reteach_1(prs):
    S2.reteach_2(prs)


ORDER = [("0.6", "60%"), ("3/5", "60%"), ("0.55", "55%"), ("7/10", "70%")]


def we_do_1(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.50, 12.15, 0.50, "Order Up! The class's 4 cards: order "
                "them, smallest first.", size=19, bold=True, color=CHALK)
        for i, t in enumerate(("0.65", "3/5", "0.55", "7/10")):
            card(sl, 1.20 + i * 2.80, 2.20, t, w=2.30, h=1.20, size=30)
        names = ("65%", "60%", "55%", "70%")
        return [
            capture(sl, lambda: [G.big_text(sl, 1.20 + i * 2.80, 3.55, 2.30, n,
                                            size=24, color=BLUE, h=0.50)
                                 for i, n in enumerate(names)]),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 4.40, 12.15, "0.55, 3/5, 0.65, 7/10", size=28, h=0.66)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 5.40, 12.15, "Point if you are first AND you can prove it.",
                size=20, h=0.56)),
        ]

    return G.built(
        prs, "We Do: Play Order Up! Together", "whiteboard", draw,
        [
            "SAY:",
            "- Order Up! Here are the class's 4 cards.",
            "- Give them all the same name on your board. Write it... chin it...",
            "  show me.",
            "- Now the order. Write it... chin it... show me.",
            "",
            "DO:",
            "- Students do both steps; reveal after the boards are scanned.",
            "- After click 2, cold call: Why is 0.55 first? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I know ... is smallest because ...",
            "",
            "CLICK 1 - all as percents.",
            "CLICK 2 - the order.",
            "CLICK 3 - the scoring rule.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 3.",
        ])


def we_do_2(prs):
    def draw(sl):
        textbox(sl, 0.60, 1.40, 12.15, 0.70, ["Discount Dash on a $40 item. Roll: "
                "1 = 10% off, 2 = 20%, 3 = 25%, 4 = 50%,", "5 = 5% off, 6 = no "
                "discount."], size=17, bold=True, color=CHALK)
        V.panel(sl, 0.60, 2.20, 5.95, 3.40)
        V.panel(sl, 6.80, 2.20, 5.95, 3.40)
        textbox(sl, 0.75, 2.25, 5.60, 0.45, "Teacher rolls 3: 25% off", size=20,
                bold=True, color=BLUE)
        textbox(sl, 6.95, 2.25, 5.60, 0.45, "Class rolls 2: 20% off", size=20,
                bold=True, color=ORANGE)
        return [
            capture(sl, lambda: [textbox(sl, 0.75, 2.90, 5.60, 1.40,
                                         ["25% of $40 = $10 off.", "Pay $30."],
                                         size=24, bold=True, color=GREEN)]),
            capture(sl, lambda: [textbox(sl, 6.95, 2.90, 5.60, 1.40,
                                         ["20% of $40 = $8 off.", "Pay $32."],
                                         size=24, bold=True, color=GREEN)]),
            capture(sl, lambda: V.answer_banner(
                sl, 0.60, 5.85, 12.15, "Teacher pays less: $30 < $32. Teacher wins.",
                size=22, h=0.62)),
        ]

    return G.built(
        prs, "We Do: Play Discount Dash Together", "whiteboard", draw,
        [
            "SAY:",
            "- I rolled 3: 25% off $40. A quarter of $40 is $10. I pay $30.",
            "- The class rolled 2: 20% off. Work it out on your board. Write it...",
            "  chin it... show me.",
            "- Who pays less? Turn and tell.",
            "",
            "DO:",
            "- Teacher does the first roll; students do the second.",
            "- Hands on: 1 dice per pair; pairs play one round before click 3.",
            "- After click 2, cold call: How did you find 20%? Then: Do you agree?",
            "  Add one thing.",
            "",
            "STEM for the cold call: I found 20% by ...",
            "",
            "CLICK 1 - 25% off: pay $30 (teacher).",
            "CLICK 2 - 20% off: pay $32.",
            "CLICK 3 - who wins.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 4.",
        ])


def hinge_2(prs):
    def reveal(sl):
        return (V.frac_bar(sl, 1.20, 3.25, 6.80, 0.60, 4, 1,
                           part_labels=["$15 off", "$15", "$15", "$15"])
                + [textbox(sl, 8.30, 3.20, 4.40, 1.10,
                           ["25% of $60 = $15 off.", "Pay $60 - $15 = $45."],
                           size=20, bold=True, color=CHALK)])

    return G.hinge(
        prs, "Discount Dash: what do you pay?",
        "A $60 item. You roll 25% off.",
        ["$15", "$35", "$45", "$75"], reveal,
        ("C: $15 comes off, so you pay $45.", 4.80),
        "Giving the discount, not the price",
        "A gives $15 - that is the discount, the amount taken off. You pay what is "
        "left: $60 - $15 = $45. B takes 25 dollars off; D adds the discount on.",
        3, "I know I pay $45 because ...", "C", "As")


def reteach_2(prs):
    def draw(sl):
        V.frac_bar(sl, 1.30, 2.60, 10.60, 0.85, 4, 1,
                   part_labels=["discount $15", "you pay", "you pay", "you pay"])
        textbox(sl, 1.30, 3.65, 10.60, 0.60,
                "The shaded part comes off. The rest is what you pay: $45.", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.30, 11.45,
                        "Find the discount, then take it off the price.", size=26,
                        h=0.70)

    return G.reteach(
        prs, "Discount or Price?", "$60 with 25% off, as a bar.", draw,
        ["The bar is the whole price, $60. 25% is one quarter: $15.",
         "That quarter comes off. The other three quarters, $45, is what you pay."],
        ["Shade the discount on a paper bar; write the price on the rest.",
         "Try next on boards: $40 with 25% off. Expect pay $30."])


def _enabler_pic(sl, x, y, w, h):
    for i, t in enumerate(("1/2", "50%")):
        card(sl, x + 0.40 + i * 1.60, y, t, w=1.30, h=0.70, size=20)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Cards 3/5 and 60%: a match?", size=15, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "3/5 = 6/10 = 60/100 = 60%.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Yes - a match.", size=15, bold=True,
            color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn: game maths in your grid book. Start with the green Enabler.",
    "",
    "DO:",
    "- Your Turn is one rotation station: set it up as round 1 starts.",
    "  At the station, start with the students who",
    "  chose A or D in Hinge 1.",
    "- Enabling Scaffold: hundred grids and bars drawn. Game Cards: one set",
    "  per group, cut before the lesson.",
    "- Feedback names the step: You renamed both cards to percents - that is",
    "  how you proved the match.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) yes  (b) 50%  (c) 10%.",
    "Core: (d) yes: 0.7 = 70%  (e) 0.3, 1/3, 35%  (f) $20 off, pay $60.",
    "Extension: (g) 4 (50%): $40  (h) 3/8 = 37.5%.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Games Day Maths",
        "First, give every card the same name.   Next, compare or calculate.   "
        "Then, prove it.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.75, q_size=16,
                     a_size=15, questions=[
                         ("Do 1/2 and 50% match?", "yes"),
                         ("0.5 = ?%", "50%"),
                         ("1/10 = ?%", "10%"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[("Do 0.7 and 70% match?", "yes: 0.7 = 70%"),
                             ("Order Up!: 1/3, 0.3, 35%", "0.3, 1/3, 35%"),
                             ("Dash: $80, 25% off. Pay?", "$20 off, pay $60")]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Dash on $80: which roll beats $45?", "4 (50%): $40"),
            ("Make an FDP card to match 3/8.", "37.5% or 0.375"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


def rotation(prs):
    return F.rotation_slide(
        prs, "Games Rotation and Check-ins",
        [
            dict(name="Your Turn", icon="gridbook", colour=G.GREEN_BAND, lines=[
                "Games Day Maths on the Your Turn slide.",
                "Green first, then yellow, then red.",
                "Finished? Play Discount Dash (rules on the We Do slide) with a partner.",
            ]),
            dict(name="FDP Match", icon="materials", colour=G.TEAL, lines=[
                "Groups of 3. Cards face down.",
                "Turn 2. Prove the match out loud.",
                "Most pairs wins.",
            ]),
            dict(name="Teacher Table", icon="teacher", colour=BLUE, lines=[
                "Check-in group: your teacher calls you.",
                "Play one round with the teacher.",
                "Then join your game.",
            ]),
        ],
        [
            "SAY:",
            "- Games rotation. Two rounds of 8 minutes: Your Turn, then FDP Match,",
            "  or the other way round. Discount Dash is for early finishers.",
            "- When I call your name, bring your grid book to the teacher table.",
            "",
            "DO:",
            "- Check-in group 1: Session 4 exit ticket Question 1 or 2 wrong (10% of",
            "  an amount). Play Discount Dash with the ten-equal-parts bar.",
            "- Check-in group 2: Hinge 1 wrong today (copying digits). Play FDP",
            "  Match with hundred grids beside the cards.",
            "",
            "TEACHER NOTES:",
            "Option 2 is Session 5 in the DCE model (games, small-group check-ins, re-teach if",
            "needed). Feedback names the step: You found 10% first - that is how",
            "you got 20% so quickly.",
        ],
        prompt="Two rounds of 8 minutes. Your teacher calls the check-in groups.")


SESSION_5B = dict(
    session=5,
    resource_key="5b",
    lesson_label="Lesson 5",
    topic="Option 2: Games Day - Fractions, Decimals and Percentages",
    header_kind="Games Day",
    header_notes=[
        "SAY:",
        "- Games day. Three games that use this week's maths.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 5 of 5 - OPTION 2: games day. Teach this OR",
        "Option 1, not both. The games are modelled (I Do) and played together",
        "(We Do) before the rotation, where the teacher runs check-in groups.",
        "",
        "MATERIALS: Game Cards cut into sets (one per group of 3), 1 dice per",
        "pair, a timer.",
        "",
    ] + F.dce_timing(friday=True) + [
        "Short of time: skip the Do Now and run one rotation round.",
        "",
        "DECISION POINTS: Hinge 1 (1/4 = 25%), Hinge 2 (discount vs price), Exit",
        "Ticket.",
    ],
    review_focus="Perimeter and Area",
    review_divider_notes=S5.SESSION_5["review_divider_notes"],
    reviews=S5.SESSION_5["reviews"],
    fluency_focus="Speedy Number Facts",
    fluency_model=S5.FLUENCY_MODEL,
    fluency_turn=None,
    fluency_practice=None,
    fluency_fn=G.quick_facts_fn,
    launch_title="Prior Knowledge: Games Day",
    launch_materials="Game cards, dice",
    launch_notes=[
        "SAY:",
        "- For the Launch, sit with your games group.",
        "",
        "DO:",
        "- A set of Game Cards and a dice per group before the lesson.",
    ],
    launch=lambda prs: (launch(prs), our_week(prs)),
    intention="We are learning to use fractions, decimals and percentages to play "
              "maths games.",
    criteria=["match a fraction, a decimal and a percent that are equal.",
              "order cards by giving them the same name.",
              "find a discount and prove who wins."],
    li_notes=G.li_notes("tenths and hundredths (Level 4, VC2M4N01)",
                        "equivalence and ordering (VC2M5N04, VC2M6N03)",
                        "percentage of an amount (VC2M6N07)"),
    word_a="Compare",
    word_b="Percent",
    mini_a=S3.mini_compare,
    mini_b=S2.mini_percent,
    vocab_title_notes=[
        "SAY:",
        "- Two words from this week. Read them with me.",
        "- Compare: decide which is bigger, after giving both the same name.",
        "- Percent: out of 100.",
        "",
        "DO:",
        "- Choral read each word twice: everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Vocabulary review from Sessions 2 and 3 - every game uses them.",
    ],
    vocab_a=S3.vocab_compare,
    vocab_b=S2.vocab_percent,
    explore_title="Games Day",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Games Day Maths",
                          "Grid books, game cards, dice",
                          ["Give every card the same name.",
                           "Compare or calculate.", "Prove it."]),
    you_do_1=you_do,
    you_do_2=None,
    after_you_do=[rotation],
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("FDP Match: which percent matches 0.45?",
                    "Jo says 30% off $50 means pay $20. Find her mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "the matching percent.", "find Jo's mistake and fix it.",
        "(1) 45%. (2) 30% of $50 is $15 off, so pay $35 (Jo took $30 off).",
        "matching names goes into next week's Daily Review.",
        "discounts go into next week's Do Now."),
    reflect_criteria=["I can match a fraction, a decimal and a percent.",
                      "I can order cards by giving them the same name.",
                      "I can find a discount and prove who wins."],
    reflect_question="Turn and talk: which maths helped you win? What will you do "
                     "next time?",
    reflect_notes=G.reflect_notes("End of the week: games day."),
)
