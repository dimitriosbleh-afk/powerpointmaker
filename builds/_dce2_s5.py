"""
DCE MODEL EXAMPLE - Grade 2 Session 5, OPTION 1: Review and Apply - Market Day.

No new content. The I Do, We Do and hinges revisit the week's wobbles inside
one money context (a class market stall), the Your Turn applies the week, and
the Summarise ends with a rotation: Your Turn, the Groups Of game and the
teacher table for check-ins and re-teaching (the DCE model's Friday).

Core: VC2M2N06 (money transactions), VC2M2N05, VC2M2A03. Floor: VC2M1N06.
Ceiling: VC2M3N08 (financial contexts), VC2M3A03.

Fluency: Session 5 is the timed 30-question Speedy Number Facts; Week 9 is
odd, so addition and subtraction facts.
"""

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _dce2 as G
import _dce2_s1 as S1
import _dce2_s2 as S2
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, add_shape, capture, textbox


# ======================================================================================
# Daily Review - 2D shapes; Do Now
# ======================================================================================

SHAPES = [(MSO_SHAPE.ISOSCELES_TRIANGLE, "triangle: 3 sides"),
          (MSO_SHAPE.REGULAR_PENTAGON, "pentagon: 5 sides"),
          (MSO_SHAPE.HEXAGON, "hexagon: 6 sides"),
          (MSO_SHAPE.RECTANGLE, "rectangle: 4 sides")]


def _shape(kind):
    def draw(sl, x, y, w, h):
        s = add_shape(sl, kind, x + 0.60, y + 0.02, 1.30 if kind ==
                      MSO_SHAPE.RECTANGLE else 1.05, 0.95)
        s.fill.solid()
        s.fill.fore_color.rgb = G.PALE_BLUE
        s.line.color.rgb = BLUE
        s.line.width = G.Pt(2.0)
    return draw


def daily_review(prs):
    return G.review(
        prs, "Daily Review: Name the Shape",
        "Name each shape and count its sides. Answer on your whiteboard.",
        [{"q": "Name it. How many sides?", "a": a, "draw": _shape(k)}
         for k, a in SHAPES],
        "2D shapes.",
        ["Counting corners twice on the hexagon: put a finger on one side and",
         "count round until you get back to it."], size=22)


def do_now(prs):
    return G.do_now(
        prs, "Legs and Steps",
        [
            {"q": "1 cow and 2 hens. How many legs?", "a": "4 + 4 = 8 legs"},
            {"q": "Kim says 8 legs means 8 animals. Fix it.",
             "a": "e.g. 4 hens, or 2 cows"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - cow 4, hens 2 and 2: 8 legs.",
            "CLICK 2 - animals have 2 or 4 legs: 4 hens, 2 cows, or 1 cow and 2 hens.",
            "",
            "TEACHER NOTES:",
            "Item 2 is the Session 4 exit ticket error with new numbers. Students who",
            "got Session 4 Question 1 or 2 wrong: sit with them first in the You Do.",
        ])


# ======================================================================================
# Speedy Number Facts - odd week: addition and subtraction facts
# ======================================================================================

QUICK_FACTS = [
    ("7 + 3", "10"), ("6 + 4", "10"), ("2 + 8", "10"), ("10 - 4", "6"),
    ("10 - 7", "3"), ("5 + 5", "10"), ("9 + 1", "10"), ("10 - 2", "8"),
    ("3 + 7", "10"), ("10 - 5", "5"),
    ("2 + 2", "4"), ("3 + 3", "6"), ("4 + 4", "8"), ("6 + 6", "12"),
    ("7 + 7", "14"), ("8 + 8", "16"), ("9 + 9", "18"), ("10 + 10", "20"),
    ("12 - 6", "6"), ("14 - 7", "7"),
    ("13 + 7", "20"), ("15 + 5", "20"), ("20 - 6", "14"), ("2 + 2 + 2", "6"),
    ("5 + 5 + 5", "15"), ("10 + 10 + 10", "30"), ("12 + 3", "15"), ("18 - 3", "15"),
    ("3 + 3 + 3", "9"), ("16 - 4", "12"),
]


# Whiteboards: all Years 1-2 fluency is on whiteboards, so Speedy Number Facts
# is 10 of the facts above - enough for a mini whiteboard.
SPEEDY_TEN = [
    ("7 + 3", "10"), ("10 - 4", "6"), ("6 + 4", "10"), ("10 - 7", "3"),
    ("6 + 6", "12"), ("8 + 8", "16"), ("14 - 7", "7"), ("13 + 7", "20"),
    ("20 - 6", "14"), ("5 + 5 + 5", "15"),
]

FLUENCY_MODEL = dict(
    title="Speedy Number Facts: Week 9",
    facts=SPEEDY_TEN,
    note_lines=[
        "SAY:",
        "- Speedy Number Facts on your whiteboard. Friends of 10 and 20, doubles,",
        "  repeated addition.",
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
        "Odd week: addition and subtraction facts. Same 10-question layout every",
        "week.",
    ],
)


# ======================================================================================
# Launch - market day
# ======================================================================================

PRICES = [("Lemonade", "$2"), ("Cookie", "$5"), ("Badge", "$10")]


def price_cards(sl, x, y, w=3.80, h=1.40, size=26):
    made = []
    for i, (item, price) in enumerate(PRICES):
        cx = x + i * (w + 0.20)
        made.append(V.panel(sl, cx, y, w, h))
        made.append(textbox(sl, cx, y + 0.10, w, 0.55, item, size=size - 4, bold=True,
                            color=CHALK, align=PP_ALIGN.CENTER))
        made += G.op_chip(sl, cx + w / 2.0 - 0.40, y + 0.62, price, 0.75,
                          fill=G.GREEN_BAND, size=18)
    return made


def launch(prs):
    def draw(sl):
        price_cards(sl, 0.75, 2.10)
        return [
            capture(sl, lambda: [textbox(
                sl, 0.75, 3.80, 11.80, 0.60,
                "Mia buys 2 lemonades. How much does she pay?", size=24, bold=True,
                color=BLACK)]),
            capture(sl, lambda: [textbox(
                sl, 0.75, 4.45, 11.80, 0.60,
                "Equal groups: 2 x $2 = $4. Or double $2.", size=24, bold=True,
                color=GREEN)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.75, 5.60, 11.80,
                "Today: use everything from this week at our market stall.", size=21,
                h=0.60)),
        ]

    return G.built(
        prs, "Market Day!", "turntalk", draw,
        [
            "SAY:",
            "- Our class is running a market stall. Here are the prices.",
            "- Mia buys 2 lemonades. Turn and tell: what does she pay?",
            "",
            "DO:",
            "- Cold call two pairs: how do you know?",
            "",
            "CLICK 1 - the question.",
            "CLICK 2 - 2 x $2 = $4.",
            "CLICK 3 - today's job.",
            "",
            "TEACHER NOTES:",
            "Review and application: every problem today uses a move from Sessions",
            "1 to 4. Play money on every table.",
        ],
        prompt="Our class market stall.")


# ======================================================================================
# I Do - a two-step money problem
# ======================================================================================

def i_do(prs):
    def draw(sl):
        price_cards(sl, 6.20, 2.45, w=2.05, h=1.25, size=20)
        G.story_card(sl, "Mia buys 2 lemonades and 1 cookie. How much does she pay?")
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "What is happening? Two kinds of things.",
                w=4.20)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.40, 2, "Step 1: 2 lemonades. 2 x $2 = $4.", w=4.20)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.25, 3, "Step 2: add the cookie. $4 + $5 = $9.", w=4.20)),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.10, 4, "Check: $9 - $5 = $4. Yes!", w=4.20)),
            capture(sl, lambda: V.answer_banner(sl, 6.20, 4.20, 6.55,
                                                "Mia pays $9.", size=26, h=0.66)),
        ]

    return G.built(
        prs, "I Do: Two Steps at the Stall", "teacher", draw,
        [
            "SAY:",
            "- Watch me solve a market problem.",
            "- What is happening? Mia buys two kinds of things.",
            "- Step 1: 2 lemonades at $2 each is equal groups. 2 times 2 is $4.",
            "- Step 2: she also buys a cookie. Joining, so add. $4 and $5 is $9.",
            "- Check: $9 take away $5 gives back $4.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is happening? Is there a hidden number?",
            "- Which operation for each step?",
            "- Does my answer make sense?",
            "",
            "CHECK (mid-model): before click 3 - boards: what did step 1 find?",
            "Write it... chin it... show me. Expect $4.",
            "",
            "CLICK 1 - what is happening.",
            "CLICK 2 - step 1: $4.",
            "CLICK 3 - step 2: $9.",
            "CLICK 4 - check.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "Reviews Sessions 1 and 2. Point to the Our Week questions.",
        ])


# ======================================================================================
# Hinge 1 + re-teach - choose the operation (Session 1 wobble)
# ======================================================================================

def hinge_1(prs):
    def reveal(sl):
        parts = G.W.ppw(sl, 1.20, 3.40, 6.60, 20, 5, 15, hide=None, h=0.50, size=20,
                        a_label="spent", b_label="left")
        return G.W.ppw_shapes(parts) + [textbox(
            sl, 8.20, 3.35, 4.40, 1.10, ["$5 goes away.", "Take away: $15 left."],
            size=20, bold=True, color=CHALK)]

    return G.hinge(
        prs, "Money left",
        "The stall had $20 of change. We gave out $5. How much is left?",
        ["20 + 5", "20 - 5", "20 ÷ 5", "5 x 4"], reveal,
        ("B: $5 went away. $20 - $5 = $15.", 4.75),
        "Picking a fact we know",
        "C uses 20 and 5 because 20 divided by 5 is a known fact. But nothing is "
        "shared - $5 went away. Some go away means take away.",
        2, "I know it is take away because ...", "B", "Cs")


def reteach_1(prs):
    def draw(sl):
        parts = G.W.ppw(sl, 1.30, 2.60, 10.60, 20, 5, 15, hide="b", h=0.70, size=26,
                        a_label="given out", b_label="left", whole_label="$20 of change")
        del parts
        textbox(sl, 1.30, 4.40, 10.60, 0.60,
                "We know the whole ($20) and the part that went ($5). Take away.",
                size=21, bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "$20 - $5 = $15 left.", size=26,
                        h=0.70)

    return G.reteach(
        prs, "Act It Out With Money", "Count out $20. Hand $5 to a customer.", draw,
        ["Count out $20 of play money. Give $5 to a customer.",
         "The $5 went away. What is left? That is take away."],
        ["Hands on: play money at every table.",
         "Try next on boards: $10, spend $3. Expect $7."])


# ======================================================================================
# We Do - badges (two steps); every way to make $10
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        G.story_card(sl, "4 packs of 5 badges. We sell 6 badges. How many are left?")
        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.60, 1, "Step 1: 4 packs of 5. 4 x 5 = 20 badges.")
                + [s for g in G.groups(sl, 7.20, 2.70, 4, 5, d=1.05, dot=0.17,
                                        gap=0.20, colour=G.PURPLE) for s in g]),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.55, 2, "Step 2: 6 are sold. 20 - 6 = 14.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.50, 3, "Check: 14 + 6 = 20. Yes!")),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.60, 12.15,
                                                "14 badges are left.", size=26,
                                                h=0.62)),
        ]

    return G.built(
        prs, "We Do: Badges", "whiteboard", draw,
        [
            "SAY:",
            "- I will do step 1: 4 packs of 5 is 20 badges.",
            "- Your turn: step 2 and the check on your board. Write it... chin",
            "  it... show me.",
            "",
            "DO:",
            "- Teacher does step 1; students do step 2 and the check.",
            "- After step 2, cold call: Why take away? Then: Do you agree? Add one",
            "  thing.",
            "",
            "STEM for the cold call: I know it is 14 because ...",
            "",
            "CLICK 1 - step 1 (teacher).",
            "CLICK 2 - step 2: 14.",
            "CLICK 3 - the check.",
            "CLICK 4 - the answer.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 2 (two steps).",
        ])


TEN = [["0", "5", "$10"], ["1", "-", "no: $5 left is odd"], ["2", "0", "$10"]]


def we_do_2(prs):
    def draw(sl):
        G.story_card(sl, "Make $10 with $2 coins and $5 notes. Find every way.")
        G.grid_rows(sl, 1.60, 2.45, ["$5 notes", "$2 coins", "total"], [], w=10.20,
                    size=19, row_h=0.62)

        def row(i):
            made = []
            for c, text in enumerate(TEN[i]):
                made.append(G.W._rect(sl, 1.60 + c * 3.40, 3.07 + i * 0.62, 3.40,
                                      0.62, G.WHITE, line=CHALK, line_w=1.0))
                made.append(textbox(sl, 1.60 + c * 3.40, 3.07 + i * 0.62, 3.40, 0.62,
                                    text, size=19, bold=True,
                                    color=RED if text.startswith("no") else BLACK,
                                    align=PP_ALIGN.CENTER,
                                    anchor=G.MSO_ANCHOR.MIDDLE))
            return made

        return [capture(sl, lambda i=i: row(i)) for i in range(3)] + [
            capture(sl, lambda: V.answer_banner(sl, 0.60, 5.30, 12.15,
                                                "2 ways: five $2 coins, or two $5 "
                                                "notes.", size=22, h=0.62))]

    return G.built(
        prs, "We Do: Every Way to Make $10", "whiteboard", draw,
        [
            "SAY:",
            "- Be organised, like Farmer Jo. Change the $5 notes one at a time.",
            "- I will do row 1: no $5 notes, so $10 of $2 coins - five of them.",
            "- Your turn: one $5 note. Can $2 coins make the rest? Write it... chin",
            "  it... show me.",
            "- Two $5 notes? Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does row 1; students do rows 2 and 3.",
            "- After row 2, cold call: Why does one $5 note not work? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it does not work because ...",
            "",
            "CLICK 1 - no $5 notes: five $2 coins (teacher).",
            "CLICK 2 - one $5 note: $5 left cannot be made with $2 coins.",
            "CLICK 3 - two $5 notes: done.",
            "CLICK 4 - 2 ways.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 4 (organised tables) and Session 4's even-legs idea.",
        ])


# ======================================================================================
# Hinge 2 + re-teach - two each means double (Session 3 wobble)
# ======================================================================================

def hinge_2(prs):
    def reveal(sl):
        a = G.tens_ones(sl, 1.30, 3.35, 1, 5, unit=0.32)
        b = G.tens_ones(sl, 3.60, 3.35, 1, 5, unit=0.32)
        return (a["tens"] + a["ones"] + b["tens"] + b["ones"]
                + [textbox(sl, 6.40, 3.35, 6.20, 1.10,
                           ["15 cups at $2 each:", "double 15 = $30."], size=20,
                           bold=True, color=CHALK)])

    return G.hinge(
        prs, "Lemonade sales",
        "We sold 15 cups of lemonade at $2 each. How much money?",
        ["$17", "$30", "$13", "$7"], reveal,
        ("B: 15 groups of $2 is double 15 = $30.", 4.65),
        "Adding the price once",
        "A adds $2 to 15. But every cup brings in $2, so it is 15 lots of $2. Two "
        "each means double.",
        3, "I know it is $30 because ...", "B", "As")


def reteach_2(prs):
    import _dce2_s3 as S3
    S3.reteach_2(prs)


# ======================================================================================
# Summarise - Your Turn, then the rotation
# ======================================================================================

def _enabler_pic(sl, x, y, w, h):
    for i in range(3):
        G.op_chip(sl, x + 0.30 + i * 0.85, y, "$2", 0.70, fill=G.GREEN_BAND, size=15)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "2 lemonades ($2) and 1 cookie ($5).", size=15,
            bold=True, color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Step 1: 2 x $2 = $4.  Step 2: $4 + $5 = $9.",
            size=15, bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "Check: $9 - $5 = $4. She pays $9.", size=15,
            bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn: market stall problems in your scrapbook. Start green.",
    "- Some Core problems have more than one right answer. Prove yours.",
    "",
    "DO:",
    "- Your Turn is one rotation station: set it up as round 1 starts.",
    "  At the station, start with the",
    "  students who chose C in Hinge 1.",
    "- Where to start (f): pick one thing, then see what money is left.",
    "- Enabling Scaffold: coins, notes and part-part-whole bars drawn.",
    "- Feedback names the step: You found step 1 first - that is why your",
    "  total was right.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) $6  (b) 5  (c) $7.",
    "Core: (d) 3 x $5 = $15  (e) $0 change  (f) open - any total of $12, e.g.",
    "a badge and a lemonade, 6 lemonades, or 2 cookies and a lemonade.",
    "Extension: (g) 3 ways: ten $2 coins; two $5 notes and five $2 coins; four $5 notes  (h) 8.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_one_slide(
        prs, "Your Turn: Market Stall Problems",
        "First, ask what is happening.   Next, find any hidden number.   "
        "Then, solve and check it makes sense.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.78, q_size=16,
                     a_size=15, questions=[
                         ("$2 + $2 + $2 = ?", "$6"),
                         ("10 badges shared by 2 kids. How many each?", "5 each"),
                         ("$10 - $3 = ?", "$7"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[
                      ("3 cookies at $5. How much?", "$15"),
                      ("We pay $20 for 2 badges. Change?", "$0"),
                      ("Spend exactly $12. What could you buy?",
                       "e.g. badge + lemonade"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Make $20 with $2 coins and $5 notes. Find every way.", "3 ways"),
            ("? x 4 = 32", "8"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


def rotation(prs):
    return F.rotation_slide(
        prs, "Rotation: Apply, Play, Check In",
        [
            dict(name="Your Turn", icon="gridbook", colour=G.GREEN_BAND, lines=[
                "Market stall problems on the Your Turn slide.",
                "Green first, then yellow, then red.",
                "Check every answer.",
            ]),
            dict(name="Game: Groups Of", icon="materials", colour=ORANGE, lines=[
                "Pairs. Roll: that many groups.",
                "Roll again: that many in each group.",
                "Draw it, write it. Bigger total wins a point.",
            ]),
            dict(name="Teacher Table", icon="teacher", colour=BLUE, lines=[
                "Check-in group: your teacher calls you.",
                "We fix one thing from this week together.",
                "Then join your game.",
            ]),
        ],
        [
            "SAY:",
            "- Rotation. Two rounds of 8 minutes: Your Turn, then Groups Of,",
            "  or the other way round.",
            "- When I call your name, come to the teacher table.",
            "",
            "DO:",
            "- Check-in group 1: Session 4 exit ticket Question 1 or 2 wrong (legs).",
            "  Re-teach with animal cards: count by 4s and 2s.",
            "- Check-in group 2: Hinge 1 wrong today (choosing the operation). Act",
            "  it out with play money, then the bar.",
            "- Groups Of needs 1 dice per pair and the scrapbook.",
            "",
            "TEACHER NOTES:",
            "Option 1 is Session 5 in the DCE model (challenging task, games, small-group",
            "check-ins, re-teach if needed). Feedback names the step: You drew",
            "the groups first - that is how you knew 3 groups of 4 is 12.",
        ],
        prompt="Two rounds of 8 minutes. Your teacher calls the check-in groups.")


# ======================================================================================
# Config
# ======================================================================================

SESSION_5 = dict(
    session=5,
    resource_key=5,
    lesson_label="Lesson 5",
    topic="Option 1: Review and Apply - Market Day",
    header_kind="Review, Apply and Games",
    header_notes=[
        "SAY:",
        "- This week: choosing the operation, two steps, the party and the farm.",
        "- Today we use all of it at our class market stall.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 5 of 5 - OPTION 1: review and apply, then a",
        "games and check-in rotation. Option 2 (games day) follows this lesson",
        "in the deck: teach one or the other.",
        "",
        "MATERIALS: a visible timer, play money, 1 dice per pair.",
        "",
    ] + F.dce_timing(friday=True) + [
        "Short of time: skip the Do Now and run one rotation round.",
        "",
        "DECISION POINTS: Hinge 1 (choose the operation), Hinge 2 (two each means",
        "double), Exit Ticket.",
    ],
    review_focus="2D Shapes",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. 2D shapes.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of 2D shapes, then a two-item Do Now from this week.",
    ],
    reviews=[daily_review, do_now],
    fluency_focus="Speedy Number Facts",
    fluency_model=FLUENCY_MODEL,
    fluency_turn=None,
    fluency_practice=None,
    fluency_fn=G.speedy_ten_fn,
    launch_title="Prior Knowledge: Market Day",
    launch_materials="Play money, dice, whiteboards",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard. Play money on the table.",
        "",
        "DO:",
        "- Set out play money ($2, $5, $10) and one dice per pair.",
    ],
    launch=lambda prs: (launch(prs), G.organiser(prs, 5)),
    intention="We are learning to choose and use the right operation to solve "
              "money problems.",
    criteria=["solve a one-step money problem with a picture.",
              "choose the operation for each step.",
              "check my answer makes sense."],
    li_notes=G.li_notes("one step with a picture (Level 1, VC2M1N06)",
                        "choosing the operation for each step (VC2M2N06)",
                        "checking the answer makes sense in the context (VC2M2N06)"),
    word_a="Operation",
    word_b="Total",
    mini_a=S1.mini_operation,
    mini_b=S2.mini_total,
    vocab_title_notes=[
        "SAY:",
        "- Two words from this week. Read them with me.",
        "- Operation: what we do to the numbers.",
        "- Total: how many altogether.",
        "",
        "DO:",
        "- Choral read each word twice: everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Vocabulary review: spaced retrieval of Session 1 and Session 2 words.",
    ],
    vocab_a=S1.vocab_operation,
    vocab_b=S2.vocab_total,
    explore_title="Market Day Problems",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Market Stall Problems",
                          "Scrapbooks, play money, dice",
                          ["Ask what is happening.", "Find any hidden number.",
                           "Solve and check it makes sense."]),
    you_do_1=you_do,
    you_do_2=None,
    after_you_do=[rotation],
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("We have $10. We buy 2 lemonades at $2. How much change?",
                    "Zac says 3 cookies at $5 cost $8. Find his mistake. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "two steps.", "find Zac's mistake and fix it.",
        "(1) 2 x $2 = $4, $10 - $4 = $6. (2) Zac added. 3 lots of $5: 3 x $5 = $15.",
        "two-step money problems go into next week's Daily Review.",
        "equal groups of money go into next week's Do Now."),
    reflect_criteria=["I can solve a one-step money problem with a picture.",
                      "I can choose the operation for each step.",
                      "I can check my answer makes sense."],
    reflect_question="Turn and talk: what was tricky this week? What will you do "
                     "next time?",
    reflect_notes=G.reflect_notes("End of the week: four operations reviewed and "
                                  "applied."),
)
