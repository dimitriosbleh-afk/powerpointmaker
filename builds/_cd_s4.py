"""
Session 4 - Our Class Investigation (Year 3/4, Term 4 Week 9). Review and
application: no new main-lesson content.

Core: VC2M3ST03 / VC2M4ST03 - a whole-class statistical investigation: pose and
narrow a question ("most popular ... among Year 3/4 students in our class"),
collect survey responses, record them, display them and interpret them; with
the week's chance work folded in (VC2M3P01, VC2M4P02 - is this game fair?).

The I Do, We Do and hinges revisit the week: the investigation cycle with a
frequency table (Sessions 2-3), chance words on a spinner game (Sessions 1-2),
two displays of one data set (Session 3), and the pictograph key (Session 3,
the move students wobbled on).

Floor: VC2M2ST01 - collect, sort and count in a table. Ceiling: VC2M5P01 /
VC2M5ST03 - is the dice-difference game fair, and a survey question with
balanced choices.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, textbox
import _frac_vis as V
import _cd_vis as CD
from _cd_vis import ring
from _cd_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)


# ======================================================================================
# Daily Review - fractions and decimals on a metre
# ======================================================================================

def _metre(parts, shaded):
    def draw(sl, x, y, w, h):
        CD.metre_strip(sl, x + 0.35, y + 0.12, w - 0.70, parts, shaded, h=0.44,
                       size=13)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Fractions of a Metre",
        "Write each as a decimal of a metre and in centimetres.",
        [
            {"q": "1/4 of a metre", "a": "0.25 m = 25 cm", "draw": _metre(4, 1)},
            {"q": "1/10 of a metre", "a": "0.1 m = 10 cm", "draw": _metre(10, 1)},
            {"q": "1/2 of a metre", "a": "0.5 m = 50 cm", "draw": _metre(2, 1)},
            {"q": "3/4 of a metre", "a": "0.75 m = 75 cm", "draw": _metre(4, 3)},
        ],
        [
            "SAY:",
            "- Daily Review. Fractions of a metre.",
            "- A metre is 100 centimetres. One quarter of 100 is 25, so one quarter",
            "  of a metre is 25 centimetres, or 0.25 of a metre.",
            "- Write the decimal and the centimetres. Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "- Hold up a metre ruler and point to 25, 10, 50 and 75 cm.",
            "",
            "CLICK 1 - 0.25 m, 25 cm.",
            "CLICK 2 - 0.1 m, 10 cm.",
            "CLICK 3 - 0.5 m, 50 cm.",
            "CLICK 4 - 0.75 m, 75 cm.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of fractions and decimals. Keep it brisk - about 4",
            "minutes.",
            "",
            "WATCH FOR:",
            "- 1/4 written as 0.4: the student copied the 4. One quarter of 100 is",
            "  25, so 0.25.",
        ],
        question_size=22,
        answer_size=22,
    )


def do_now_1(prs):
    return do_now(
        prs, "Keys and Coins",
        [
            {"q": "Key: 1 picture = 5. Sam says 3 pictures = 3. Fix it.",
             "a": "15: count 5, 10, 15"},
            {"q": "After 3 heads, Kim says tails is more likely. True?",
             "a": "No: same chance - independent"},
        ],
        [
            "SAY:",
            "- Do Now, from this week. Write it... chin it... show me.",
            "",
            "CLICK 1 - 15. Sam counted pictures and did not read the key.",
            "CLICK 2 - no: the coin has the same 2 sides every toss. Independent.",
            "",
            "TEACHER NOTES:",
            "Item 1 is the error from the Session 3 exit ticket. Item 2 is Session 2",
            "exit Question 2 - sit with those students.",
        ])


# ======================================================================================
# Number Fluency - the bus stop with remainders
# ======================================================================================

FLUENCY_FOCUS = "Division: Bus Stop Remainders"

FLUENCY_MODEL = dict(
    title="I Do: 359 ÷ 2",
    icon_name="teacher",
    divisor="2",
    digits=["3", "5", "9"],
    quotient=[],
    steps=[
        {"q": (0, "1"), "rn": (1, "1"),
         "text": "3 hundreds shared by 2 is 1 hundred, with 1 hundred left.",
         "flag": "1 hundred = 10 tens"},
        {"q": (1, "7"), "rn": (2, "1"),
         "text": "15 tens shared by 2 is 7 tens, with 1 ten left.",
         "flag": "1 ten = 10 ones"},
        {"q": (2, "9"), "rem": (3, "1"),
         "text": "19 ones shared by 2 is 9, with 1 left over. That is the "
                 "remainder."},
    ],
    answer="359 ÷ 2 = 179 r 1",
    check="Check: 179 x 2 = 358, and 358 + 1 = 359.",
    note_lines=[
        "SAY:",
        "- Watch me share 359 between 2.",
        "- 3 hundreds shared by 2 is 1 hundred each, 1 hundred left. Rename it:",
        "  1 hundred becomes 10 tens, so 15 tens.",
        "- 15 tens shared by 2 is 7 tens each, 1 ten left. Rename: 19 ones.",
        "- 19 ones shared by 2 is 9 each, and 1 is left over. I cannot share it,",
        "  so it is the remainder. 179 r 1.",
        "",
        "THINK ALOUD:",
        "- Is the remainder smaller than 2? Yes. If it were not, I could share",
        "  more.",
        "",
        "CHECK (mid-model): before click 3 - boards: how many ones do we share",
        "now? Write it... chin it... show me. Expect 19.",
        "",
        "CLICK 1 - the hundreds, and the rename.",
        "CLICK 2 - the tens, and the rename.",
        "CLICK 3 - the ones, and the remainder.",
        "CLICK 4 - the answer and the check.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 247 ÷ 3",
    icon_name="whiteboard",
    divisor="3",
    digits=["2", "4", "7"],
    quotient=[],
    steps=[
        {"rn": (1, "2"),
         "text": "2 hundreds shared by 3? Not enough. Leave the hundreds blank.",
         "flag": "2 hundreds = 20 tens"},
        {"q": (1, "8"),
         "text": "24 tens shared by 3 is 8 tens. None left."},
        {"q": (2, "2"), "rem": (3, "1"),
         "text": "7 ones shared by 3 is 2, with 1 left over."},
    ],
    answer="247 ÷ 3 = 82 r 1",
    check="Check: 82 x 3 = 246, and 246 + 1 = 247.",
    note_lines=[
        "SAY:",
        "- Your turn. 247 shared by 3. Set it out on your whiteboard.",
        "- Look at the hundreds first. Is there enough to share?",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 2 minutes. Scan every board before you click.",
        "",
        "CLICK 1 - the hundreds: not enough, rename all 2.",
        "CLICK 2 - the tens.",
        "CLICK 3 - the ones, and the remainder.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- 0 8 2 is fine; 82 is better.",
        "- 8 r 1 or 8 r 7: the student stopped after the tens and did not share",
        "  the 7 ones. Point to the ones column: is there anything left to share?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Remainders",
    worked=dict(
        divisor="3",
        digits=["4", "3", "7"],
        quotient=["1", "4", "5"],
        renames={1: "1", 2: "1"},
        remainder="2",
        answer="437 ÷ 3 = 145 r 2",
        hints=["First, 4 hundreds by 3 is 1, 1 left. RENAME: 13 tens.",
               "Next, 13 tens by 3 is 4, 1 left. RENAME: 17 ones.",
               "Then, 17 ones by 3 is 5, with 2 left over.",
               "The remainder is always less than 3."],
    ),
    hint_size=12,
    questions=[
        ("49 ÷ 2", "24 r 1"),
        ("85 ÷ 3", "28 r 1"),
        ("468 ÷ 4", "117"),
        ("527 ÷ 5", "105 r 2"),
        ("619 ÷ 6", "103 r 1"),
        ("853 ÷ 7", "121 r 6"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Some share out evenly and some have a remainder. Check the remainder",
        "  is smaller than the number you share by.",
        "",
        "DO:",
        "- 5 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Q3 has no remainder - a check that students do not invent one. Q4 and",
        "Q5 have a zero in the tens.",
    ],
)


# ======================================================================================
# Launch - the investigation cycle
# ======================================================================================

CYCLE = [
    ("1. Ask", "What should our class do for our end-of-year party?", CD.TEAL),
    ("2. Collect", "Survey everyone: 4 choices and other.", CD.ORANGE),
    ("3. Record", "Tally the votes in a frequency table.", BLUE),
    ("4. Show", "Draw a column graph or a pictograph.", CD.PURPLE),
    ("5. Answer", "What does the data tell us? Decide.", GREEN),
]


def launch(prs):
    def draw(sl):
        steps = []
        for i, (head, text, fill) in enumerate(CYCLE):
            x = 0.55 + i * 2.48

            def box(x=x, head=head, text=text, fill=fill, i=i):
                made = [CD._rect(sl, x, 2.20, 2.25, 0.62, fill, line=None,
                                 kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                        CD._label(sl, x, 2.20, 2.25, 0.62, head, 21, color=CD.WHITE)]
                made.append(V.panel(sl, x, 2.90, 2.25, 2.10))
                made.append(textbox(sl, x + 0.10, 3.00, 2.05, 1.90, text, size=17,
                                    bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                                    anchor=CD.MSO_ANCHOR.MIDDLE))
                if i < 4:
                    made.append(CD._line(sl, x + 2.27, 2.51, x + 2.46, 2.51,
                                         color=CHALK, width=2.5, arrow=True))
                return made
            steps.append(capture(sl, box))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.55, 5.40, 12.15,
            "Today we use everything from this week to run our own investigation.",
            size=20, h=0.66)))
        return steps

    return built(
        prs, "How an Investigation Works", "turntalk", draw,
        [
            "SAY:",
            "- Scientists, councils and schools all answer questions with data.",
            "- They ask a question. They collect answers. They record them. They",
            "  show them in a graph. Then they use the data to answer the question.",
            "- Turn and tell: which part did we do in Session 2? Which part did we",
            "  do in Session 3?",
            "",
            "DO:",
            "- After turn and tell, cold call two pairs. Expect: record (tables) on",
            "  Session 2, show (graphs) in Session 3.",
            "",
            "CLICK 1 - ask.",
            "CLICK 2 - collect.",
            "CLICK 3 - record.",
            "CLICK 4 - show.",
            "CLICK 5 - answer.",
            "CLICK 6 - today's job.",
            "",
            "TEACHER NOTES:",
            "The VC2M3ST03 elaboration suggests a poster or flow chart of the",
            "investigation process - this is it. The end-of-year party is the",
            "class question used later; swap in your own real decision if you have",
            "one (VC2M3ST03: deciding as a class).",
        ],
        prompt="Every investigation has five steps.",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_survey(sl, cx, top, cw, ch):
    CD.card(sl, cx - 1.90, top + 0.30, 3.80, 0.80, "Favourite sport?", size=20)
    CD.tally(sl, cx - 1.00, top + 1.30, 7, h=0.45)
    textbox(sl, cx - 2.10, top + 1.92, 4.20, 0.40, "ask a question, tally answers",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_data(sl, cx, top, cw, ch):
    CD.grid_table(sl, cx - 1.30, top + 0.25, [1.50, 1.10],
                  [["Sport", "Votes"], ["soccer", "9"], ["footy", "7"]],
                  row_h=0.42, size=15, head_fill=CHALK)
    textbox(sl, cx - 2.10, top + 1.92, 4.20, 0.40, "information we collect",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Survey. Asking people a question to collect answers.",
    "- Data. The information we collect, like votes, counts or results.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the picture as you say the word.",
    "",
    "TEACHER NOTES:",
    "Both words come from VC2M4ST03: collecting data through survey responses.",
]


def vocab_survey(prs):
    def example(sl, x, y, w, h):
        CD.card(sl, x + 0.20, y + 0.25, 4.90, 1.30,
                "What is your favourite sport: soccer, footy, netball, basketball "
                "or other?", size=17, line=GREEN)

    def nonexample(sl, x, y, w, h):
        CD.card(sl, x + 0.20, y + 0.25, 4.90, 1.30,
                "Soccer is the best sport, isn't it?", size=20, line=RED)

    return vocab_card(
        prs, "Survey",
        "A survey asks people a question so we can collect data.",
        ["Fair choices, plus other.", "Every answer can be tallied."],
        ["It pushes people to say yes.", "It is not a fair question."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Survey. Say it with me.",
            "- A good survey question gives everyone a fair set of choices, and",
            "  other for anyone who does not fit.",
            "- Non-example: soccer is the best, isn't it? That pushes people to say",
            "  yes. The data would not be fair.",
            "",
            "DO:",
            "- Ask: how could we fix the non-example? Turn and tell, then cold",
            "  call. Expect: ask what is your favourite sport, with choices.",
            "",
            "WATCH FOR:",
            "- Yes / no questions that cannot answer which is most popular.",
        ])


def vocab_data(prs):
    def example(sl, x, y, w, h):
        CD.grid_table(sl, x + 0.90, y + 0.20, [2.00, 1.40],
                      [["Sport", "Votes"], ["soccer", "9"], ["footy", "7"],
                       ["netball", "4"]],
                      row_h=0.50, size=17, head_fill=CHALK)

    def nonexample(sl, x, y, w, h):
        CD.card(sl, x + 0.30, y + 0.45, 4.70, 1.20,
                "\"I think everyone likes soccer.\"", size=21, line=RED)

    return vocab_card(
        prs, "Data",
        "Data is information we collect, like answers, counts or results.",
        ["Votes we collected and", "counted. That is data."],
        ["A guess, not collected.", "That is not data."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Data. Say it with me.",
            "- These votes were collected from real people and counted. That is",
            "  data.",
            "- Non-example: I think everyone likes soccer. Nobody was asked. That is",
            "  a guess, not data.",
            "",
            "DO:",
            "- Ask: how could we find out if everyone likes soccer? Boards. Write",
            "  it... chin it... show me. Expect: do a survey.",
        ])


# ======================================================================================
# I Do - the cycle with our class question
# ======================================================================================

SPORT = [("soccer", 9), ("footy", 7), ("netball", 4), ("basketball", 5),
         ("other", 3)]


def i_do_1(prs):
    def draw(sl):
        def ask():
            return [textbox(sl, 0.60, 1.95, 6.40, 0.40, "1. Ask: too big", size=18,
                            bold=True, color=RED),
                    textbox(sl, 0.60, 2.35, 6.40, 0.50,
                            "\"What is the most popular sport?\"", size=19,
                            bold=True, color=BLACK)]

        def narrow():
            return [textbox(sl, 0.60, 3.00, 6.40, 0.40, "Narrow it", size=18,
                            bold=True, color=GREEN),
                    textbox(sl, 0.60, 3.40, 6.40, 0.80,
                            "\"What is the most popular sport for Year 3/4 "
                            "students in our class?\"", size=19, bold=True,
                            color=BLACK)]

        def choices():
            return [textbox(sl, 0.60, 4.40, 6.40, 0.40, "2. Collect: give choices",
                            size=18, bold=True, color=CD.ORANGE),
                    textbox(sl, 0.60, 4.80, 6.40, 0.80,
                            "soccer, footy, netball, basketball or other", size=19,
                            bold=True, color=BLACK)]

        def table():
            base, _ = CD.grid_table(
                sl, 7.40, 1.95, [2.00, 2.20, 1.20],
                [["Sport", "Tally", "Votes"]]
                + [[k, ("tally", v), str(v)] for k, v in SPORT]
                + [["Total", "", "28"]],
                row_h=0.56, size=18, head_fill=CHALK, tally_h=0.36)
            return base + [textbox(sl, 7.40, 5.95, 5.40, 0.36, "3. Record",
                                   size=16, bold=True, color=BLUE)]

        return [
            capture(sl, ask),
            capture(sl, narrow),
            capture(sl, choices),
            capture(sl, table),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.35, 12.20,
                "5. Answer: soccer is most popular in our class - 9 of 28 votes.",
                size=20, h=0.58)),
        ]

    return built(
        prs, "I Do: Plan Our Investigation", "teacher", draw,
        [
            "SAY:",
            "- Watch me plan an investigation.",
            "- My first question: what is the most popular sport? Most popular",
            "  where? In Australia? In the world? It is too big to answer.",
            "- I narrow it: the most popular sport for Year 3/4 students in our",
            "  class. Now I know exactly who to ask.",
            "- I give fair choices, and other, so everyone has an answer.",
            "- Here are the results, tallied. 28 votes in total - one for each",
            "  student.",
            "- Answer: soccer is most popular in our class, with 9 of 28 votes.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Who exactly am I asking? Can I really ask them?",
            "- Can every person pick one answer?",
            "- Does my total match the number of people?",
            "",
            "CHECK (mid-model): before click 4 - boards: why do we add other?",
            "Write it... chin it... show me. Expect: so everyone has an answer.",
            "",
            "CLICK 1 - the question that is too big.",
            "CLICK 2 - the narrowed question.",
            "CLICK 3 - the choices.",
            "CLICK 4 - the tally table.",
            "CLICK 5 - the answer to our question.",
            "",
            "TEACHER NOTES:",
            "Review of Sessions 2 and 3 inside the VC2M3ST03 elaboration: narrow",
            "'most popular breakfast cereal' to 'among Year 3/4 students in our",
            "class'. Step 4 (show) is the next two slides.",
        ],
        prompt=None,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "Do you like sport?"),
               ("B", "What is your favourite sport: soccer, footy, netball or other?"),
               ("C", "Sport is the best, isn't it?"),
               ("D", "How good are you at sport?")]

    def draw(sl):
        centres = []
        for i, (letter, value) in enumerate(options):
            x = 0.95 + (i % 2) * 5.80
            y = 2.15 + (i // 2) * 1.00
            CD._rect(sl, x, y, 5.55, 0.86, CD.PALE_BLUE, line=BLUE)
            textbox(sl, x + 0.10, y + 0.05, 0.45, 0.40, letter, size=18, bold=True,
                    color=BLUE)
            textbox(sl, x + 0.50, y, 4.95, 0.86, value, size=17, bold=True,
                    color=CHALK, anchor=CD.MSO_ANCHOR.MIDDLE)
            centres.append((x + 2.775, y + 0.43))

        def tables():
            made = [ring(sl, centres[1][0], centres[1][1], 5.85, 1.05)]
            a, _ = CD.grid_table(sl, 0.95, 4.30, [1.60, 1.10],
                                 [["A gives", "Votes"], ["yes", "25"], ["no", "3"]],
                                 row_h=0.40, size=15, head_fill=GREY_HEAD)
            b, _ = CD.grid_table(sl, 4.20, 4.30, [1.60, 1.10],
                                 [["B gives", "Votes"], ["soccer", "9"],
                                  ["footy", "7"]],
                                 row_h=0.40, size=15, head_fill=CHALK)
            made += a + b
            made.append(textbox(sl, 7.30, 4.30, 5.20, 1.20,
                                ["Only B tells us which", "sport is most popular."],
                                size=19, bold=True, color=GREEN))
            return made

        return [capture(sl, tables)]

    return hinge(
        prs, "Which is the best survey question?",
        None,
        draw,
        "Any question gives useful data",
        "A only gets yes or no, so it cannot show which sport is most popular. C "
        "pushes people to say yes. A good survey question gives fair choices.",
        [
            "SAY:",
            "- We want to know the most popular sport in our class.",
            "- Which survey question is best? Write A, B, C or D.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option and the data each question gives.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 1. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know B is best because ...",
            "",
            "TEACHER NOTES:",
            "D asks about skill, not favourites - it answers a different question.",
        ],
    )


GREY_HEAD = CD.RGBColor(0x8A, 0x8A, 0x8A)


def reteach_1(prs):
    def draw(sl):
        CD.card(sl, 0.95, 2.20, 5.40, 0.90, "How do you get to school?", size=22)
        for i, (cat, fill) in enumerate((("walk", CD.TEAL), ("car", CD.ORANGE),
                                         ("bus", BLUE), ("other", CD.PURPLE))):
            x = 0.95 + i * 1.38
            CD._rect(sl, x, 3.35, 1.25, 0.62, fill, line=None,
                     kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE)
            CD._label(sl, x, 3.35, 1.25, 0.62, cat, 18, color=CD.WHITE)
        textbox(sl, 7.00, 2.20, 5.60, 2.00,
                ["First, the question.", "Next, the choices.",
                 "Then, other for everyone else."], size=22, bold=True,
                color=CHALK, space_after=8)
        V.answer_banner(sl, 0.95, 5.30, 11.45,
                        "Every person can pick exactly one answer.", size=24,
                        h=0.70)

    return reteach(
        prs, "Choices Make Data",
        "A good survey question comes with choices.",
        draw,
        [
            "SAY:",
            "- How do you get to school? I give choices: walk, car, bus - and",
            "  other, for bikes, scooters and anything else.",
            "- Now every person can pick one answer, and I can tally them.",
            "",
            "DO:",
            "- Run it with the class: hands are not needed - students stand under",
            "  a sign for their choice, then count each group.",
            "- Try next on boards: write choices for 'What is your favourite",
            "  fruit?' Expect 3 or 4 fruits and other.",
        ],
    )


# ======================================================================================
# We Do - is this game fair? Then, which display?
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        CD.spinner(sl, 1.95, 3.25, 1.15, ["red", "red", "red", "blue"], size=15)
        textbox(sl, 0.55, 4.55, 3.00, 0.90,
                ["Red player: moves on red.", "Blue player: moves on blue."],
                size=15, bold=True, color=CHALK)

        def words():
            return [CD._rect(sl, 3.60, 2.10, 2.20, 0.52, CD.CHANCE_FILL["likely"],
                             line=None, kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                    CD._label(sl, 3.60, 2.10, 2.20, 0.52, "red: likely", 18,
                              color=CD.WHITE),
                    CD._rect(sl, 3.60, 2.72, 2.20, 0.52, CD.CHANCE_FILL["unlikely"],
                             line=None, kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                    CD._label(sl, 3.60, 2.72, 2.20, 0.52, "blue: unlikely", 18,
                              color=CD.WHITE)]

        def results():
            base, _ = CD.grid_table(sl, 3.60, 3.55, [1.20, 1.00],
                                    [["20 spins", ""], ["red", "14"], ["blue", "6"]],
                                    row_h=0.46, size=16, head_fill=CHALK)
            g = CD.column_graph(sl, 6.30, 2.00, 6.40, 3.70, ["red", "blue"],
                                [14, 6], 16, 2, title="20 spins",
                                y_label="Spins", size=14,
                                fills=[CD.COLOURS["red"], CD.COLOURS["blue"]])
            return base + g["frame"] + [s for b in g["bars"] for s in b]

        return [
            capture(sl, words),
            capture(sl, results),
            capture(sl, lambda: V.answer_banner(
                sl, 0.55, 5.85, 6.00, "Not fair: red is 3 parts of 4.", size=20,
                h=0.60)),
            capture(sl, lambda: CD.spinner(sl, 7.50, 6.38, 0.45,
                                           ["red", "blue", "red", "blue"],
                                           labels=False)
                    + [textbox(sl, 8.10, 6.05, 4.70, 0.70,
                               "Fair: 2 red parts, 2 blue parts.", size=19,
                               bold=True, color=GREEN,
                               anchor=CD.MSO_ANCHOR.MIDDLE)]),
        ]

    return built(
        prs, "We Do: Is This Game Fair?", "whiteboard", draw,
        [
            "SAY:",
            "- A race game. The red player moves when the spinner lands on red.",
            "  The blue player moves on blue.",
            "- I will start. Red is 3 parts of 4, so red is likely. Blue is",
            "  unlikely.",
            "- Here are 20 spins in a table and a column graph.",
            "- Your turn: is the game fair? Write yes or no and why.",
            "  Write it... chin it... show me.",
            "- How could we make it fair? Write it... chin it... show me.",
            "",
            "DO:",
            "- Teacher does the chance words; students do fair and fix it.",
            "- After click 3, cold call: How do you know it is not fair? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is not fair because ...",
            "",
            "CLICK 1 - chance words for each colour (teacher).",
            "CLICK 2 - the results: table and column graph.",
            "BEFORE CLICK 3 - boards: is the game fair?",
            "CLICK 3 - not fair.",
            "BEFORE CLICK 4 - boards: how to make it fair.",
            "CLICK 4 - a fair spinner.",
            "",
            "TEACHER NOTES:",
            "Revisits Session 1 (chance words), Session 2 (repeated trials) and",
            "Session 3 (column graph). 14 and 6 is not proof on its own - results",
            "vary - but with the spinner it confirms red is more likely.",
        ],
        prompt="Red moves on red. Blue moves on blue. Is it fair?",
    )


PARTY = ["movie", "sport games", "picnic", "disco", "other"]


def class_vote(prs):
    """The live part of the investigation: the class collects, records and
    reads its own data. No fixed answers - the numbers are the class's."""
    def draw(sl):
        CD.card(sl, 0.60, 1.95, 12.15, 0.70,
                "Our question: What should our class do for our end-of-year party?",
                size=22, line=CD.TEAL)
        steps = []

        def choices():
            made = [textbox(sl, 0.60, 2.85, 2.40, 0.40, "Choices:", size=18,
                            bold=True, color=CD.ORANGE)]
            for i, word in enumerate(PARTY):
                x = 2.20 + i * 2.12
                made += [CD._rect(sl, x, 2.82, 1.95, 0.50, CD.ORANGE, line=None,
                                  kind=CD.MSO_SHAPE.ROUNDED_RECTANGLE),
                         CD._label(sl, x, 2.82, 1.95, 0.50, word, 17, color=CD.WHITE)]
            return made

        def table():
            base, _ = CD.grid_table(
                sl, 0.60, 3.55, [2.10, 3.30, 1.40],
                [["Party", "Tally", "Votes"]] + [[w, "", ""] for w in PARTY]
                + [["Total", "", ""]],
                row_h=0.44, size=16, head_fill=CHALK)
            return base

        steps.append(capture(sl, choices))
        steps.append(capture(sl, table) + capture(sl, lambda: CD.step_at(
            sl, 7.80, 3.60, 1, "Collect: stand under your choice. Count each group.",
            w=3.50, size=16)))
        steps.append(capture(sl, lambda: CD.step_at(
            sl, 7.80, 4.55, 2, "Show: the teacher draws a column graph.", w=3.50,
            size=16)))
        steps.append(capture(sl, lambda: CD.step_at(
            sl, 7.80, 5.50, 3, "Answer: tell your partner what our data shows.",
            w=3.50, size=16)))
        return steps

    return built(
        prs, "We Do: Our Class Vote", "whiteboard", draw,
        [
            "SAY:",
            "- Now we run a real investigation on our own question.",
            "- Here are the choices. Everyone votes once.",
            "- Stand under the sign for your choice. Voices off.",
            "- Count each group with me. I write each number in the table.",
            "- Does the total match the number of students here?",
            "- Now I draw a column graph on the board: title, labels, scale. Tell",
            "  me how tall each column goes. Choral: everyone, together, on three.",
            "- Turn and tell: what does our data tell us? Use a sentence stem:",
            "  The most popular choice was ... with ... votes.",
            "",
            "DO:",
            "- 8 minutes. Put the five choices on signs around the room before",
            "  the lesson. Students do not copy the table or graph - the teacher",
            "  records on the whiteboard.",
            "- Cold call two students for their sentence. Then: Do you agree? Add",
            "  one thing.",
            "",
            "CLICK 1 - the choices.",
            "CLICK 2 - the empty table: collect and record live.",
            "CLICK 3 - show it in a column graph.",
            "CLICK 4 - answer the question in a sentence.",
            "",
            "TEACHER NOTES:",
            "This is the live class investigation (VC2M3ST03, VC2M4ST03). Swap the",
            "question for a real class decision if you have one. Students may use",
            "these class numbers for Your Turn (e) instead of the slide's.",
        ],
        prompt=None,
    )


CANTEEN = [("Mon", 10), ("Tue", 14), ("Wed", 8), ("Thu", 16)]


def we_do_2(prs):
    def draw(sl):
        CD.pictograph(sl, 0.55, 1.95, [k for k, _ in CANTEEN],
                      [v for _, v in CANTEEN], 4, label_w=0.90, d=0.48, gap=0.12,
                      row_h=0.66, size=16, key_text="4 pies",
                      title="Pies sold: pictograph")
        CD.column_graph(sl, 5.55, 1.95, 3.85, 3.70, [k for k, _ in CANTEEN],
                        [v for _, v in CANTEEN], 16, 2,
                        title="Pies sold: column graph", y_label=None, size=13)
        qs = [("Which day sold the most?", "Thursday: 16"),
              ("How many more Thu than Wed?", "16 - 8 = 8"),
              ("Which display shows exact numbers more easily? Why?",
               "Column graph: read the scale")]
        steps = []
        for i, (q, a) in enumerate(qs):
            y = 1.95 + i * 1.30
            textbox(sl, 9.60, y, 3.30, 0.70, "%d. %s" % (i + 1, q), size=15,
                    bold=True, color=BLACK)
            steps.append(capture(sl, lambda y=y, a=a: textbox(
                sl, 9.60, y + 0.72, 3.30, 0.50, a, size=15, bold=True,
                color=GREEN)))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.55, 6.10, 12.30,
            "Same data, two displays. Choose the one that answers your question.",
            size=19, h=0.62)))
        return steps

    return built(
        prs, "We Do: Which Display?", "turntalk", draw,
        [
            "SAY:",
            "- The same canteen data, shown two ways.",
            "- Question 1. Which day sold the most? Write it... chin it... show me.",
            "- Question 2. How many more on Thursday than Wednesday? Read the key",
            "  first. Write it... chin it... show me.",
            "- Question 3. Turn and tell: which display shows exact numbers more",
            "  easily? Why?",
            "",
            "DO:",
            "- Cold call after question 3: I think ... because ... Then: Do you",
            "  agree? Add one thing. Accept the pictograph with a reason (pictures",
            "  are quick to compare).",
            "",
            "CLICK 1 - Thursday, 16.",
            "CLICK 2 - 8 more.",
            "CLICK 3 - one answer: the column graph.",
            "CLICK 4 - choose the display for the question.",
            "",
            "TEACHER NOTES:",
            "VC2M4ST02: the effectiveness of different displays. Revisits the",
            "Session 3 key reading (Mon 2 and a half pictures = 10).",
        ],
        prompt=None,
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "11"), ("B", "5½"), ("C", "22"), ("D", "5")]

    def draw(sl):
        centres = CD.option_row(sl, options, y=2.20, h=0.95, size=30)

        def row():
            made = [ring(sl, centres[1][0], centres[1][1], 3.00, 1.18)]
            p = CD.pictograph(sl, 0.95, 3.75, ["soccer"], [11], 2, label_w=1.40,
                              d=0.62, gap=0.20, row_h=0.80, size=19,
                              key_text="2 votes")
            made += p["frame"] + p["key"]
            sx = 0.95 + 1.40 + 0.20
            for i, label in enumerate(("2", "4", "6", "8", "10", "11")):
                made.append(textbox(sl, sx + i * 0.82 - 0.10, 3.36, 0.82, 0.36,
                                    label, size=16, bold=True, color=RED,
                                    align=PP_ALIGN.CENTER))
            return made

        return [
            capture(sl, row),
            capture(sl, lambda: V.answer_banner(
                sl, 7.80, 3.75, 4.60, "B: 5 and a half pictures", size=22,
                h=0.62) + [textbox(sl, 7.80, 4.45, 4.60, 0.70,
                                   "11 is 5 twos and 1 more.", size=17, bold=True,
                                   color=CHALK)]),
        ]

    return hinge(
        prs, "How many pictures for soccer?",
        "Key: 1 picture = 2 votes. Soccer got 11 votes. How many pictures?",
        draw,
        "Times by the key instead of sharing",
        "C multiplies 11 by 2. To find the pictures, share the votes into groups of "
        "2. A draws one picture per vote, and D drops the half.",
        [
            "SAY:",
            "- This time we go the other way: from the votes to the pictures.",
            "- One picture is 2 votes. Soccer got 11 votes. How many pictures?",
            "- Write A, B, C or D. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct option and the row, counted by 2s.",
            "CLICK 2 - the answer and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "The half picture was the wobble on yesterday's exit ticket. This is",
            "the review of it, drawn the other way round.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.20, 6.00, 0.55, "7 votes, key 1 picture = 2", size=24,
                bold=True, color=BLACK)
        for i, label in enumerate(("2", "4", "6")):
            CD.symbol(sl, 1.10 + i * 1.10, 3.05, 0.85)
            textbox(sl, 1.05 + i * 1.10, 3.95, 0.95, 0.45, label, size=22,
                    bold=True, color=RED, align=PP_ALIGN.CENTER)
        CD.symbol(sl, 1.10 + 3 * 1.10, 3.05, 0.85, half=True)
        textbox(sl, 1.05 + 3 * 1.10, 3.95, 0.95, 0.45, "7", size=22, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, 7.20, 2.30, 5.40, 2.20,
                ["Count by 2s until you", "get close: 2, 4, 6.",
                 "1 more is half a picture."], size=22, bold=True, color=CHALK,
                space_after=6)
        V.answer_banner(sl, 0.95, 5.30, 11.45, "7 votes = 3 and a half pictures",
                        size=26, h=0.70)

    return reteach(
        prs, "Votes into Pictures",
        "Draw one picture for every 2 votes.",
        draw,
        [
            "SAY:",
            "- 7 votes. Each picture is 2 votes.",
            "- One picture, 2. Two pictures, 4. Three pictures, 6.",
            "- 1 vote is left. That is half of a picture.",
            "- 3 and a half pictures.",
            "",
            "DO:",
            "- Use counters in pairs: each pair is one picture, a single counter is",
            "  half.",
            "- Try next on boards: 5 votes, key 2. Expect 2 and a half pictures.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_list(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.30, "cat dog dog cat dog", size=13, bold=True,
            color=BLACK)
    CD.grid_table(sl, x + 0.05, y + 0.32, [0.80, 1.20, 0.60],
                  [["dog", ("tally", 3), "3"], ["cat", ("tally", 2), "2"]],
                  row_h=0.30, size=12, head_fill=None, tally_h=0.20,
                  colours={(0, 2): GREEN, (1, 2): GREEN})


def _ex_plan(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.62,
            ["Fav. drink: milk, water,", "juice or other?"], size=13, bold=True,
            color=BLUE)
    textbox(sl, x, y + 0.66, w, 0.30, "Choices + other = fair", size=13,
            bold=True, color=GREEN)


def _ex_fair(sl, x, y, w, h):
    CD.spinner(sl, x + 0.45, y + 0.48, 0.42, ["red", "blue", "red", "blue"],
               labels=False)
    textbox(sl, x + 1.00, y + 0.04, w - 1.00, 0.62, ["Equal parts:", "fair game"],
            size=13, bold=True, color=GREEN)
    textbox(sl, x + 1.00, y + 0.66, w - 1.00, 0.30, "Results still vary.", size=12,
            bold=True, color=CHALK)


PART = {"ex_h": 1.40, "q_size": 13, "a_size": 13, "a_dy": 0.44, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, read the votes.", "Next, tally them in a table.",
                "Then, count each one."],
         worked=_ex_list,
         questions=[("dog dog cat fish dog cat dog. Dogs?", "4 dogs"),
                    ("Which pet is most popular? Least?", "dog most, fish least"),
                    ("How many votes in all?", "7 votes")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, write a fair question.", "Next, read the votes.",
                "Then, show and explain."],
         worked=_ex_plan,
         questions=[("Write a lunch survey question.",
                     "e.g. sushi, pasta, wraps or other?"),
                    ("sushi 6, pasta 9, wraps 4, other 3. Most?",
                     "pasta most (other least)"),
                    ("Key: 1 picture = 2 votes. Pasta?",
                     "4 and a half pictures")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, look at the parts.", "Next, use a chance word.",
                "Then, say fair or not, and why."],
         worked=_ex_fair,
         questions=[("3 green, 1 yellow. Colour race: fair?",
                     "not fair: green is likely"),
                    ("Fair spinner, 20 spins: red 12, blue 8. Broken?",
                     "no: results vary"),
                    ("What do the lunch votes tell us?",
                     "Pasta is most popular: 9 of 22.")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Investigate", YOU_DO_PARTS,
        top_line="Grid book. Use tables, graphs and chance words. Start with Part 1.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- You choose the tool: a tally table, a graph or a chance word.",
            "- Part 2 asks for your own survey question - there is more than one",
            "  right answer.",
            "",
            "DO:",
            "- 11 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose C in Hinge 2.",
            "- Optional: let pairs actually run their Part 2 survey on the class",
            "  and graph it (VC2M3ST03 in full).",
            "- Feedback names the step: You narrowed your question to our class -",
            "  that is why every answer can be counted.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 4 dogs  (b) dog most, fish least  (c) 7 votes.",
            "Part 2: (d) open - check it has 3 or 4 choices and other  (e) pasta",
            "most, other least  (f) 4 and a half pictures.",
            "Part 3: (g) not fair - green is 3 parts of 4  (h) no - 20 spins vary",
            "(i) pasta is most popular, 9 of 22 votes.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (h) answered yes, red came up more. That is Hinge 1 from Session 2:",
            "  look at the spinner, not the small set of results.",
        ],
    )


DIFFS = [[abs(a - b) for b in range(1, 7)] for a in range(1, 7)]


def _ex_extension(sl, x, y, w, h):
    rows = [["-"] + [str(n) for n in range(1, 7)]]
    colours = {}
    for r in range(6):
        rows.append([str(r + 1)] + [str(d) for d in DIFFS[r]])
        for c in range(6):
            colours[(r + 1, c + 1)] = GREEN if DIFFS[r][c] <= 1 else RED
    CD.grid_table(sl, x + 0.05, y, [0.36] * 7, rows, row_h=0.32, size=12,
                  head_fill=CHALK, colours=colours)
    textbox(sl, x + 2.70, y + 0.05, w - 2.70, 1.30,
            ["Difference of 2 dice.", "36 outcomes."], size=14, bold=True,
            color=BLACK)
    textbox(sl, x + 2.70, y + 0.80, w - 2.70, 1.40,
            ["0 or 1: 16", "2, 3, 4 or 5: 20", "Not fair!"], size=15, bold=True,
            color=GREEN)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, list every outcome in a table.",
         "Next, count the outcomes for each player.",
         "Then, decide if it is fair, and fix it."],
        _ex_extension,
        [
            ("Roll 2 dice. Runner A moves on a difference of 0, 1 or 2. Runner B "
             "on 3, 4 or 5. Count each runner's outcomes. Fair?",
             "A 24, B 12. Not fair - A is twice as likely."),
            ("Change the rules to make it fair. Which differences does each runner "
             "get? Prove it.",
             "e.g. A: 1 or 2 (18). B: 0, 3, 4 or 5 (18)."),
            ("Write a fair survey question for 'Which day is best for our picnic?' "
             "with balanced choices.",
             "e.g. Which day suits you best: Mon to Fri?"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- A fair game gives each player the same number of outcomes.",
            "- The table on the left lists every way 2 dice can land - 36 of them.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "- Have 2 dice per pair so they can test their fair rules.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) differences 0, 1, 2 come up 6 + 10 + 8 = 24",
            "times; 3, 4, 5 come up 6 + 4 + 2 = 12. Not fair. (k) any split of",
            "18 and 18, e.g. A: 1 or 2 (10 + 8); B: 0, 3, 4, 5 (6 + 6 + 4 + 2).",
            "(l) open - choices that do not push one answer. Level 5: VC2M5P01",
            "(the dice-difference race game is its elaboration) and VC2M5ST03",
            "(balanced, unbiased survey questions).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (j), students who count the six differences 0 to 5 and say 3 each",
            "  is fair. Ask: how many ways can you get a difference of 5?",
        ],
        blurb="Level 5: is it fair?",
        worked_heading="Worked example - list every outcome",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Data: Our Class Investigation",
    header_notes=[
        "SAY:",
        "- This week: chance words, chance experiments, and graphs.",
        "- Today we use all of it to run our own investigation.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 4 of 4 - review and application. No new content:",
        "the I Do, We Do and hinges revisit the week, and Your Turn asks students",
        "to choose the tool.",
        "",
        "TIMING (about 59 of 60 min): Review + Do Now 5, Fluency 8, Launch + Our",
        "Week 5, LI/SC + vocab 4, I Do 5, Hinge 3, Class Vote 8, Fair Game 4,",
        "Hinge 3, Your Turn 11, Exit + Reflect 3. Short of time: skip the Do Now",
        "and keep Your Turn to Parts 1 and 2.",
        "",
        "DECISION POINTS: Hinge 1 (a good survey question), Hinge 2 (votes into",
        "pictures), Exit Ticket.",
    ],
    review_focus="Fractions and Decimals of a Metre",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Fractions and decimals of a metre.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of fractions and decimals, then a two-item Do Now.",
    ],
    reviews=[daily_review, do_now_1],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: How Investigations Work",
    launch_materials="Whiteboards, 2 dice per pair",
    launch_notes=[
        "SAY:",
        "- For the Launch, whiteboards out.",
        "",
        "DO:",
        "- Have 2 dice per pair ready for the Extension.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 4)),
    intention="We are learning to plan and carry out a data investigation and "
              "explain what the data tells us.",
    criteria=["collect and tally answers to a survey question.",
              "show data in a table and a graph and say what it shows.",
              "use data and chance words to answer a question."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: data helps us make fair decisions as a class.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2ST01), in reach for everyone. The",
        "second and third are VC2M3ST03 and VC2M4ST03 with the week's chance",
        "work.",
    ],
    word_a="Survey",
    word_b="Data",
    mini_a=mini_survey,
    mini_b=mini_data,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_survey,
    vocab_b=vocab_data,
    explore_title="Our Class Investigation",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) for students who need the",
        "  table and graph drawn. The Extension is optional paper for early",
        "  finishers. Click the links to open them.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[class_vote, we_do_1],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Key: 1 picture = 4. Show 14 votes as pictures.",
                    "Spinner: 3 green parts, 1 yellow. Order green, yellow and "
                    "purple from least to most likely."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: draw the pictures. Question 2: write the order.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: (1) 3 and a half pictures (4, 8, 12, then half is 2).",
        "(2) purple (impossible), yellow (unlikely), green (likely).",
        "",
        "SORT THE BOARDS:",
        "- Question 1 wrong: note for the next statistics unit - keys and half",
        "  symbols.",
        "- Question 2 wrong: revisit the chance line in next week's Daily Review.",
    ],
    reflect_criteria=["I can collect and tally survey answers.",
                      "I can show data in a table and a graph.",
                      "I can use data and chance words to answer a question."],
    reflect_question="Turn and talk: what question would you investigate next? "
                     "How would you collect the data?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: what question would you investigate",
        "  next? How would you collect the data?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: a narrowed question, fair choices, and a plan to tally",
        "and graph. End of the week's chance and data.",
    ],
)
