"""
Session 1 - Add or Subtract? Draw the Bar (Year 3/4, Term 4 Week 8).

Core: VC2M4N09 / VC2M3N08 - model additive problems with a part-part-whole
bar, write the number sentence "based on whether a part or the whole is
missing" (the VC2M4N09 elaboration), and interpret the answer in context;
VC2M3N04 / VC2M4N06 - solve in columns; VC2M4A01 - unknowns such as
248 + box = 615.

Floor: VC2M2N04 / VC2M2N06 - two-digit stories with a bar model ("I used
subtraction as I knew the total and one of the parts"). Ceiling: VC2M5N08 /
VC2M5N09 - two-step money problems, estimating to check reasonableness.

Hinge 1 checks the decision (which number sentence); Hinge 2 checks the
calculation inside a story.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, textbox
import _frac_vis as V
import _sh_vis as SH
import _wp_vis as WP
from _wp_vis import BOX, mini_cols, option_row, ring, sentence
from _wp_common import (
    built, hinge, organiser, reteach, review_slide, vocab_card, you_do_extension,
    you_do_parts,
)


# ======================================================================================
# Daily Review - shape: use 2D shapes to describe the faces of 3D objects
# ======================================================================================

def _object(name):
    def draw(sl, x, y, w, h):
        SH.draw_object(sl, name, x + w - 1.75, y - 0.02, 1.45, h + 0.02)
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Faces of 3D Objects",
        "Look at each object. Answer on your whiteboard.",
        [
            {"q": "How many faces? What shape?", "a": "6 faces, all squares",
             "draw": _object("cube")},
            {"q": "What 2D shapes are its faces?", "a": "2 triangles, 3 rectangles",
             "draw": _object("triangular prism")},
            {"q": "How many faces? What shapes?", "a": "5 faces: 1 square, 4 triangles",
             "draw": _object("square pyramid")},
            {"q": "What shape are its flat faces?", "a": "2 circles (and 1 curved surface)",
             "draw": _object("cylinder")},
        ],
        [
            "SAY:",
            "- Daily Review. Shape from Week 5.",
            "- A face is a flat surface. Use your 2D shape names to describe each one.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "- Hold up a real cube, prism, pyramid and cylinder if you have them.",
            "",
            "CLICK 1 - the cube: 6 square faces.",
            "CLICK 2 - the triangular prism: 2 triangles and 3 rectangles.",
            "CLICK 3 - the square pyramid: 1 square and 4 triangles.",
            "CLICK 4 - the cylinder: 2 circles and 1 curved surface.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval from the Week 5 shape unit: applying 2D shape knowledge",
            "to describe 3D objects. Recall, not new teaching - keep it brisk.",
            "",
            "WATCH FOR:",
            "- Boards counting the curved surface of a cylinder as a face. It is a",
            "  surface, but not flat, so it is not a face.",
        ],
        question_size=21,
        answer_size=20,
    )


# ======================================================================================
# Number Fluency - rounding to the nearest 10
# ======================================================================================

FLUENCY_FOCUS = "Rounding to the Nearest 10"

FLUENCY_MODEL = dict(
    title="I Do: Round to the Nearest 10",
    icon_name="teacher",
    value=47, place=10,
    prompt="Round 47 to the nearest 10. Which ten is it closer to?",
    steps=[
        "Rounding to tens. 47 is between 40 and 50.",
        "Halfway between 40 and 50 is 45.",
        "Look at the ones digit: 7. 7 is 5 or more, so round up.",
        "47 is closer to 50.",
    ],
    rule="47 rounds to 50",
    note_lines=[
        "SAY:",
        "- Watch me round 47 to the nearest ten.",
        "- The tens digit is 4, so 47 sits between 40 and 50.",
        "- Halfway between 40 and 50 is 45.",
        "- The digit to the right of the tens is the ones digit, 7. 7 is 5 or",
        "  more, so 47 is past halfway. It rounds up to 50.",
        "",
        "THINK ALOUD:",
        "- Which place am I rounding to? Tens. So the next place, the ones,",
        "  decides.",
        "",
        "CHECK (mid-model): before click 3 - boards: is 47 before or after",
        "halfway? Write it... chin it... show me. Expect after.",
        "",
        "CLICK 1 - the tens digit and the two tens either side.",
        "CLICK 2 - halfway, 45.",
        "CLICK 3 - the ones digit, and the 5-or-more rule.",
        "CLICK 4 - the arrow to the nearer ten.",
        "CLICK 5 - the answer.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: Round to the Nearest 10",
    items=[(63, 10), (235, 10), (85, 10)],
    note_lines=[
        "SAY:",
        "- Your turn. Round each number to the nearest ten on your whiteboard.",
        "- Find the two tens either side first. Then look at the ones digit.",
        "- Write all three. Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds. Scan boards for 60, 240 and 90.",
        "",
        "CLICK 1 - 63 rounds to 60.",
        "CLICK 2 - 235 rounds to 240. Between 230 and 240; 5 rounds up.",
        "CLICK 3 - 85 rounds to 90. Exactly halfway rounds up.",
        "",
        "WATCH FOR:",
        "- 235 rounded to 200 or 300. That student rounded to the hundreds.",
        "  Ask: which place are we rounding to?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Nearest 10",
    worked=dict(
        value=168, place=10, caption="168 rounds to 170",
        hints=[
            "First, find the tens either side: 160 and 170.",
            "Next, look at the ones digit: 8.",
            "Then, 5 or more rounds up: 170.",
        ],
    ),
    questions=[
        ("34 to the nearest 10", "30"),
        ("76 to the nearest 10", "80"),
        ("125 to the nearest 10", "130"),
        ("452 to the nearest 10", "450"),
        ("698 to the nearest 10", "700"),
        ("995 to the nearest 10", "1000"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Find the two tens either side, then look at the ones digit.",
        "",
        "DO:",
        "- 4 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Numbers 5 and 6 cross a hundred or a thousand: 698 is between 690 and",
        "700, and 995 is between 990 and 1000.",
    ],
)


# ======================================================================================
# Launch - two stories, one bar
# ======================================================================================

def launch(prs):
    def story(sl, x, text, whole, a, b, hide, a_label, b_label):
        return ([textbox(sl, x, 2.15, 5.55, 0.95, text, size=20, bold=True,
                         color=BLACK)]
                + WP.ppw_shapes(WP.ppw(sl, x + 0.15, 3.30, 5.20, whole, a, b,
                                       hide=hide, h=0.55, size=22, a_label=a_label,
                                       b_label=b_label)))

    def draw(sl):
        return [
            capture(sl, lambda: story(sl, 0.80, "Ana has 35 stickers. Ben has 48. "
                                      "How many altogether?", 83, 35, 48, "whole",
                                      "Ana", "Ben")),
            capture(sl, lambda: [sentence(sl, 0.95, 4.80, 5.20, "35 + 48 = 83",
                                          size=28),
                                 textbox(sl, 0.95, 5.36, 5.20, 0.40,
                                         "The whole is missing: add.", size=18,
                                         bold=True, color=GREEN)]),
            capture(sl, lambda: story(sl, 6.95, "There were 83 stickers. 35 were "
                                      "given away. How many are left?", 83, 35, 48,
                                      "b", "given away", "left")),
            capture(sl, lambda: [sentence(sl, 7.10, 4.80, 5.20, "83 - 35 = 48",
                                          size=28),
                                 textbox(sl, 7.10, 5.36, 5.20, 0.40,
                                         "A part is missing: subtract.", size=18,
                                         bold=True, color=GREEN)]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.80, 6.05, 11.90,
                "Same bar, same numbers. What is missing decides + or -.", size=20,
                h=0.66)),
        ]

    return built(
        prs, "Two Stories, One Bar", "turntalk", draw,
        [
            "SAY:",
            "- Ana has 35 stickers. Ben has 48. How many altogether?",
            "- I draw a bar. The two parts are 35 and 48. The whole is missing.",
            "- When the whole is missing, we add. 35 plus 48 is 83.",
            "- Now a new story. 83 stickers. 35 given away. How many are left?",
            "- Same bar! But now the whole is 83 and a part is missing.",
            "- Turn and tell: what do we do when a part is missing?",
            "",
            "DO:",
            "- After turn and tell, cold call two pairs: what did your partner say?",
            "- Expect: subtract. 83 take away 35 is 48.",
            "",
            "CLICK 1 - story 1 and its bar.",
            "CLICK 2 - the number sentence: whole missing, add.",
            "CLICK 3 - story 2 and its bar.",
            "CLICK 4 - the number sentence: part missing, subtract.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Level 2 numbers (VC2M2N04) so everyone can join in: the bar is the new",
            "tool, not the calculation. The VC2M2N04 elaborations name First Nations",
            "stories and dances that show the balance between adding and taking",
            "away. A local example from a respected source (ask your Koorie",
            "Engagement Support Officer) can open the lesson instead.",
        ],
        prompt="Two stories. Watch the bar. What is missing each time?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_ppw(sl, cx, top, cw, ch):
    parts = WP.ppw(sl, cx - 1.75, top + 0.42, 3.50, 83, 35, 48, h=0.48, size=20,
                   a_label="part", b_label="part")
    del parts
    textbox(sl, cx - 1.75, top + 0.06, 3.50, 0.34, "whole", size=15, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 1.92, 4.20, 0.36, "two parts make the whole",
            size=15, bold=True, color=BLUE, align=PP_ALIGN.CENTER)


def mini_sentence(sl, cx, top, cw, ch):
    textbox(sl, cx - 2.10, top + 0.50, 4.20, 0.70, "35 + 48 = 83", size=34,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, top + 1.35, 4.20, 0.70,
            ["numbers and symbols", "that tell the story"], size=15, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Part-part-whole. Two parts join to make the whole.",
    "- Number sentence. Numbers and symbols that tell what happens in the story.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word so the picture sticks.",
    "",
    "TEACHER NOTES:",
    "Both words come straight from the descriptors: part-part-whole reasoning",
    "(VC2M2N04) and formulating problems using number sentences (VC2M4N09).",
]


def vocab_ppw(prs):
    def example(sl, x, y, w, h):
        WP.ppw(sl, x + 0.30, y + 0.30, 4.60, 615, 248, 367, hide="b", h=0.52,
               size=22, a_label="top paddock", b_label="bottom paddock")
        sentence(sl, x + 0.30, y + 1.85, 4.60, "615 - 248 = %s" % BOX, size=28)

    def nonexample(sl, x, y, w, h):
        WP.ppw(sl, x + 0.30, y + 0.30, 4.60, BOX, 615, 248, hide="whole", h=0.52,
               size=22)
        sentence(sl, x + 0.30, y + 1.85, 4.60, "615 + 248 = 863", size=28, color=RED)

    return vocab_card(
        prs, "Part-Part-Whole",
        "Two parts join to make the whole. Whole missing: add. Part missing: subtract.",
        ["615 sheep is the whole.", "A part is missing, so subtract."],
        ["615 was drawn as a part.", "863 sheep is more than the farm has."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Part-part-whole. Say it with me.",
            "- A farm has 615 sheep. 248 are in the top paddock. How many are in",
            "  the bottom paddock?",
            "- 615 is all the sheep, so it is the whole. One part is missing.",
            "  We subtract: 615 take away 248.",
            "- Non-example: this student drew 615 as a part and added. 863 sheep",
            "  is more than the whole farm. That cannot be right.",
            "",
            "DO:",
            "- Ask: how do we know 615 is the whole? Turn and tell, then cold call.",
            "",
            "WATCH FOR:",
            "- Students who add every number they see in a story.",
        ])


def vocab_sentence(prs):
    def example(sl, x, y, w, h):
        textbox(sl, x + 0.15, y + 0.15, 5.00, 1.10,
                ["348 sausages sold on Saturday.", "276 sold on Sunday.",
                 "How many altogether?"], size=18, color=CHALK)
        sentence(sl, x + 0.15, y + 1.55, 5.00, "348 + 276 = %s" % BOX, size=30)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.15, y + 0.15, 5.00, 1.10,
                ["348 sausages sold on Saturday.", "276 sold on Sunday.",
                 "How many altogether?"], size=18, color=CHALK)
        sentence(sl, x + 0.15, y + 1.55, 5.00, "348 - 276 = %s" % BOX, size=30,
                 color=RED)

    return vocab_card(
        prs, "Number Sentence",
        "Numbers and symbols that tell what happens in the story.",
        ["Altogether: the parts join.", "So the sentence adds."],
        ["The story joins, but the", "sentence takes away."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Number sentence. Say it with me.",
            "- A number sentence tells the story with numbers and symbols.",
            "- Saturday and Sunday join together, so the sentence adds.",
            "- Non-example: this student took away because 348 is bigger. The",
            "  story does not take anything away.",
            "",
            "DO:",
            "- Ask: what does each number in the sentence stand for? Cold call:",
            "  I know 348 is ... because ...",
            "",
            "WATCH FOR:",
            "- Students who choose the operation from the size of the numbers",
            "  instead of from the story.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    return WP.problem_slide(
        prs, "I Do: The Fete Sausages", "teacher",
        "The fete sold 348 sausages on Saturday and 276 on Sunday. "
        "How many sausages were sold altogether?",
        lambda sl: WP.ppw_shapes(WP.ppw(sl, 0.75, 2.42, 5.20, 624, 348, 276,
                                        hide="whole", h=0.46, size=20,
                                        a_label="Saturday", b_label="Sunday")),
        "348 + 276 = %s" % BOX,
        dict(kind="cols", top=348, bottom=276, op="+"),
        [
            {"ring": 2, "ans": (2, "4"), "above": {1: "1"},
             "flag": "10 ones = 1 ten",
             "text": "Solve it. Ones: 8 + 6 = 14. Write 4. Rename 10 ones as 1 ten."},
            {"ring": 1, "ans": (1, "2"), "above": {0: "1"},
             "flag": "10 tens = 1 hundred",
             "text": "Tens: 1 + 4 + 7 = 12 tens. Write 2. Rename 1 hundred."},
            {"ring": 0, "ans": (0, "6"),
             "text": "Hundreds: 1 + 3 + 2 = 6. Check: 350 + 280 = 630. Close!"},
        ],
        "Answer it: 624 sausages were sold.",
        [
            "SAY:",
            "- Watch me use our five steps. Read it with me.",
            "- Draw it. Saturday is one part, Sunday is the other part.",
            "  Altogether means the whole, and the whole is missing.",
            "- Write it. Whole missing, so I add: 348 plus 276 equals box.",
            "- Solve it in columns. Ones: 8 and 6 is 14. Write 4, rename 1 ten.",
            "- Tens: 1 and 4 and 7 is 12 tens. Write 2, rename 1 hundred.",
            "- Hundreds: 1 and 3 and 2 is 6. 624.",
            "- Answer it in a sentence: 624 sausages were sold.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What is the question asking for? All the sausages - the whole.",
            "- What do I know? Both parts. So the whole is missing: add.",
            "- Does 624 make sense? About 350 and 280 is 630. Yes.",
            "",
            "CHECK (mid-model): before click 2 - boards: is the whole or a part",
            "missing? Write it... chin it... show me. Expect the whole.",
            "",
            "CLICK 1 - draw it: the bar, whole missing.",
            "CLICK 2 - write it: the number sentence and the columns.",
            "CLICK 3 - the ones, rename 1 ten.",
            "CLICK 4 - the tens, rename 1 hundred.",
            "CLICK 5 - the hundreds and the estimate check.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2: the whole is missing, so add. Point to the five",
            "steps on the Our Week slide as you go.",
        ],
    )


def i_do_2(prs):
    return WP.problem_slide(
        prs, "I Do: The Sheep Paddocks", "teacher",
        "A farm has 615 sheep. 248 are in the top paddock. The rest are in the "
        "bottom paddock. How many are in the bottom paddock?",
        lambda sl: WP.ppw_shapes(WP.ppw(sl, 0.75, 2.42, 5.20, 615, 248, 367,
                                        hide="b", h=0.46, size=20,
                                        a_label="top", b_label="bottom")),
        "248 + %s = 615, so 615 - 248 = %s" % (BOX, BOX),
        dict(kind="cols", top=615, bottom=248, op="-"),
        [
            {"ring": 2, "strike": [1], "above": {1: "0", 2: "15"}, "ans": (2, "7"),
             "flag": "1 ten = 10 ones",
             "text": "Ones: 5 - 8? Not enough. Rename 1 ten as 10 ones. 15 - 8 = 7."},
            {"ring": 1, "strike": [0], "astrike": [(1, 0)],
             "above": {1: (1, "10"), 0: "5"}, "ans": (1, "6"),
             "flag": "1 hundred = 10 tens",
             "text": "Tens: 0 - 4? Rename 1 hundred as 10 tens. 10 - 4 = 6."},
            {"ring": 0, "ans": (0, "3"),
             "text": "Hundreds: 5 - 2 = 3. Check: 248 + 367 = 615."},
        ],
        "Answer it: 367 sheep are in the bottom paddock.",
        [
            "SAY:",
            "- Read it with me. A farm has 615 sheep...",
            "- Draw it. All the sheep, 615, is the whole. The top paddock is one",
            "  part. The bottom paddock is the part that is missing.",
            "- Write it. 248 plus box equals 615. To find a missing part, I",
            "  subtract: 615 take away 248.",
            "- Ones: 5 take away 8? Not enough. Rename 1 ten: 15 take away 8 is 7.",
            "- Tens: now 0 tens. Rename 1 hundred as 10 tens. 10 take away 4 is 6.",
            "- Hundreds: 5 take away 2 is 3. 367.",
            "- Check by adding: 248 plus 367 is 615. It works.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which number is the whole? The biggest group - all the sheep.",
            "- Which number goes on top in the columns? Always the whole.",
            "",
            "CHECK (mid-model): before click 3 - turn and tell: why does the ones",
            "column need a rename? Expect 5 ones is less than 8 ones.",
            "",
            "CLICK 1 - draw it: the bar, a part missing.",
            "CLICK 2 - write it: both number sentences and the columns.",
            "CLICK 3 - the ones, rename 1 ten.",
            "CLICK 4 - the tens, rename 1 hundred.",
            "CLICK 5 - the hundreds and the check by adding.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "248 + box = 615 is the VC2M4A01 move: an unknown in a number sentence,",
            "solved with the inverse. Success criteria 2 and 3.",
        ],
        sentence_size=21,
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "432 + 175 = %s" % BOX), ("B", "432 - 175 = %s" % BOX),
               ("C", "175 - 432 = %s" % BOX), ("D", "%s - 175 = 432" % BOX)]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=21)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + WP.ppw_shapes(WP.ppw(sl, 0.95, 3.55, 5.80, 432, 175, 257,
                                           hide="b", h=0.46, size=20,
                                           a_label="given away", b_label="left"))),
            capture(sl, lambda: V.answer_banner(sl, 7.30, 3.50, 5.10,
                                                "B: 432 - 175 = 257", size=24, h=0.62)
                    + [textbox(sl, 7.30, 4.22, 5.10, 0.80,
                               ["432 is the whole. A part is missing,",
                                "so subtract. 257 marbles are left."],
                               size=17, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which number sentence matches?",
        "Mia had 432 marbles. She gave away 175. How many are left? "
        "Show me A, B, C or D.",
        draw,
        "Adding every number in the story",
        "Students who choose A see two numbers and add them. But 432 is all the "
        "marbles - the whole - and the marbles left are a part. A part is missing, "
        "so subtract. Draw the bar before choosing the operation.",
        [
            "SAY:",
            "- Mia had 432 marbles. She gave away 175. How many are left?",
            "- Which number sentence matches the story? Draw the bar on your board",
            "  first, then choose.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct option and the bar model.",
            "CLICK 2 - the number sentence and why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose B - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "STEM: I know it is ... because the ... is missing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        WP.ppw(sl, 0.95, 2.45, 6.20, 64, 28, 36, hide="b", h=0.62, size=26,
               a_label="given away", b_label="left")
        mini_cols(sl, 9.40, 2.20, 64, 28, "-", answer=36, above={0: "5", 1: "14"},
                  strikes=(0,), scale=0.66, heads=["T", "O"])
        textbox(sl, 0.95, 4.35, 7.80, 1.60,
                ["64 cards is the whole. 28 is one part.",
                 "The cards left are the missing part.",
                 "A part is missing, so subtract: 64 - 28 = 36."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "Tom has 36 cards left.", size=26,
                        h=0.66)

    return reteach(
        prs, "Whole or Part?",
        "Tom had 64 cards. He gave 28 away. How many are left?",
        draw,
        [
            "SAY:",
            "- Tom had 64 cards. That is all of them, so 64 is the whole.",
            "- He gave 28 away. That is one part. The cards left are the other part.",
            "- A part is missing, so we subtract. 64 take away 28.",
            "- 4 ones take away 8? Rename 1 ten. 14 take away 8 is 6. 5 tens take",
            "  away 2 tens is 3 tens. 36.",
            "",
            "DO:",
            "- Students act it out with 64 counters if needed, then draw the bar.",
            "- Try next on boards: 53 children, 26 are girls. How many boys?",
            "  Expect 53 - 26 = 27.",
        ],
    )


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    return WP.problem_slide(
        prs, "We Do: Walking to School", "turntalk",
        "A school has 456 students. 189 walk to school. The rest come by bus or "
        "car. How many students do not walk?",
        lambda sl: WP.ppw_shapes(WP.ppw(sl, 0.75, 2.42, 5.20, 456, 189, 267,
                                        hide="b", h=0.46, size=20,
                                        a_label="walk", b_label="bus or car")),
        "456 - 189 = %s" % BOX,
        dict(kind="cols", top=456, bottom=189, op="-"),
        [
            {"ring": 2, "strike": [1], "above": {1: "4", 2: "16"}, "ans": (2, "7"),
             "flag": "1 ten = 10 ones",
             "text": "Boards: the ones. 6 - 9? Rename 1 ten. 16 - 9 = 7."},
            {"ring": 1, "strike": [0], "astrike": [(1, 0)],
             "above": {1: (1, "14"), 0: "3"}, "ans": (1, "6"),
             "flag": "1 hundred = 10 tens",
             "text": "Boards: the tens. 4 - 8? Rename 1 hundred. 14 - 8 = 6."},
            {"ring": 0, "ans": (0, "2"),
             "text": "Hundreds: 3 - 1 = 2. Check: 189 + 267 = 456."},
        ],
        "Answer it: 267 students do not walk.",
        [
            "SAY:",
            "- Read it with me. A school has 456 students...",
            "- I will draw it. 456 is the whole. 189 walk. The rest is the missing",
            "  part.",
            "- Your turn: write the number sentence on your board.",
            "  Write it... chin it... show me.",
            "- Now solve the ones. Write it... chin it... show me.",
            "- Now the tens. Write it... chin it... show me.",
            "- Who can answer it in a sentence? Turn and tell first.",
            "",
            "DO:",
            "- Students copy the set-out on their boards as you go.",
            "- After the tens, cold call: How do you know it is 14 tens? Then: Do",
            "  you agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... tens because ...",
            "",
            "CLICK 1 - the teacher draws the bar.",
            "BEFORE CLICK 2 - boards: the number sentence. Expect 456 - 189 = box.",
            "CLICK 2 - the number sentence and the columns.",
            "BEFORE CLICK 3 - boards: the ones.",
            "CLICK 3 - the ones, rename 1 ten.",
            "BEFORE CLICK 4 - boards: the tens.",
            "CLICK 4 - the tens, rename 1 hundred.",
            "CLICK 5 - the hundreds and the check.",
            "CLICK 6 - answer it in a sentence.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher draws, students write and solve.",
            "If boards show 456 + 189, return to the bar: is 456 a part or the whole?",
        ],
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "$187"), ("B", "$213"), ("C", "$557"), ("D", "$287")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=30)
        return [
            capture(sl, lambda: [ring(sl, centres[0][0], centres[0][1], 3.00, 1.22)]
                    + WP.ppw_shapes(WP.ppw(sl, 0.95, 3.55, 5.80, 372, 185, 187,
                                           hide="b", h=0.46, size=20,
                                           a_label="saved", b_label="still needs"))),
            capture(sl, lambda: mini_cols(
                sl, 7.75, 3.38, 372, 185, "-", answer=187,
                above={2: "12", 1: "16", 0: "2"}, strikes=(0, 1),
                scale=0.55)
                + V.answer_banner(sl, 9.95, 3.70, 2.55, "A: $187", size=24, h=0.62)
                + [textbox(sl, 9.95, 4.42, 2.55, 0.80,
                           ["Check:", "185 + 187 = 372"], size=16, bold=True,
                           color=CHALK)]),
        ]

    return hinge(
        prs, "How much more does Sam need?",
        "A bike costs $372. Sam has saved $185. Show me A, B, C or D.",
        draw,
        "Taking the smaller digit from the bigger",
        "Students who choose B work each column as big take away small: 5 - 2, "
        "8 - 7, 3 - 1. They never rename. The top number is the whole - always "
        "take away from the top, and rename when the top digit is too small.",
        [
            "SAY:",
            "- A bike costs 372 dollars. Sam has saved 185 dollars. How much more",
            "  does he need?",
            "- Draw the bar. Write the number sentence. Solve it in columns.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs and the Ds.",
            "",
            "CLICK 1 - the correct option and the bar.",
            "CLICK 2 - the set-out with both renames, and the check.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more choose A - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose A: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "",
            "TEACHER NOTES:",
            "C added the two amounts. D renamed both times but did not take the",
            "renamed hundred away from the 3 hundreds.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        WP.ppw(sl, 0.95, 2.45, 6.20, 52, 27, 25, hide="b", h=0.62, size=26,
               a_label="has", b_label="needs")
        mini_cols(sl, 9.40, 2.20, 52, 27, "-", answer=25, above={0: "4", 1: "12"},
                  strikes=(0,), scale=0.66, heads=["T", "O"])
        textbox(sl, 0.95, 4.35, 7.80, 1.60,
                ["The top number is the whole: 52.",
                 "Ones: 2 - 7? Too small. Rename 1 ten: 12 - 7 = 5.",
                 "Tens: 4 - 2 = 2. The answer is 25."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "Sam needs $25 more.", size=26,
                        h=0.66)

    return reteach(
        prs, "Take Away From the Top",
        "A game costs $52. Sam has $27. How much more does he need?",
        draw,
        [
            "SAY:",
            "- 52 dollars is the whole. Sam has 27 of it. The missing part is what",
            "  he still needs.",
            "- 52 take away 27. Ones: 2 take away 7? Not enough, so we rename",
            "  1 ten as 10 ones. 12 take away 7 is 5.",
            "- Tens: 4 take away 2 is 2. 25 dollars.",
            "- We never swap the digits. The top number is always the whole.",
            "",
            "DO:",
            "- Use MAB: show 5 tens and 2 ones, trade a ten for 10 ones.",
            "- Try next on boards: 81 - 36. Expect 45.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _example(bar, sentence_text, answer_text, cols):
    """bar = (whole, a, b, hide); cols = dict for mini_cols."""
    def draw(sl, x, y, w, h):
        whole, a, b, hide = bar
        WP.ppw(sl, x + 0.02, y + 0.0, 2.05, whole, a, b, hide=hide, h=0.20,
               size=11)
        textbox(sl, x, y + 0.44, 2.30, 0.22, sentence_text, size=13, bold=True,
                color=BLUE)
        textbox(sl, x, y + 0.65, 2.30, 0.22, answer_text, size=12, bold=True,
                color=GREEN)
        heads = cols.get("heads", WP.HEADS)
        mini_cols(sl, x + w - WP.cols_size(0.27, heads)[0] + 0.17, y - 0.04,
                  cols["top"], cols["bottom"], cols["op"], answer=cols["answer"],
                  above=cols.get("above"), strikes=cols.get("strikes", ()),
                  astrikes=cols.get("astrikes", ()), scale=0.27, heads=heads)
    return draw


PART = {"ex_h": 1.30, "q_size": 13, "a_size": 14, "a_dy": 0.42, "a_dx": 0.48}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, draw the bar.", "Next, whole or part missing?",
                "Then, solve. Write a sentence."],
         worked=_example((83, 35, 48, "whole"), "35 + 48 = 83", "83 stickers",
                         dict(top=35, bottom=48, op="+", answer=83, above={0: "1"},
                              heads=["T", "O"])),
         questions=[("Jo has 46 stickers. Kim has 38. How many in all?",
                     "46 + 38 = 84"),
                    ("72 people are on a bus. 35 get off. How many are left?",
                     "72 - 35 = 37"),
                    ("A book has 63 pages. Max read 27. How many to go?",
                     "63 - 27 = 36")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, draw the bar.", "Next, write the sentence.",
                "Then, solve in columns."],
         worked=_example((432, 175, 257, "b"), "432 - 175 = 257", "257 left",
                         dict(top=432, bottom=175, op="-", answer=257,
                              above={2: "12", 1: "12", 0: "3"}, strikes=(0, 1))),
         questions=[("A shop sold 267 pies, then 158 more. How many pies?",
                     "267 + 158 = 425"),
                    ("A tank holds 540 L. 265 L is used. How much is left?",
                     "540 - 265 = 275"),
                    ("A hall has 813 seats. 476 are full. How many are empty?",
                     "813 - 476 = 337")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, find the whole.", "Next, add or subtract.",
                "Then, check it fits."],
         worked=_example((615, 248, 367, "b"), "248 + %s = 615" % BOX,
                         "%s = 367" % BOX,
                         dict(top=615, bottom=248, op="-", answer=367,
                              above={2: "15", 1: "10", 0: "5"}, strikes=(0, 1))),
         questions=[("%s + 238 = 615" % BOX, "%s = 377" % BOX),
                    ("524 - %s = 286" % BOX, "%s = 238" % BOX),
                    ("Lee gave away 147 cards. He has 285 left. How many at the "
                     "start?", "147 + 285 = 432")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Draw, Write, Solve", YOU_DO_PARTS,
        top_line="Grid book. For each one: draw the bar, write the sentence, solve "
                 "it, answer it.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every question: draw the bar, decide if the whole or a part is",
            "  missing, write the number sentence, then solve it.",
            "- Part 3 has a box in the sentence. Find the whole first.",
            "",
            "DO:",
            "- 12 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 1.",
            "- Print the Enabling Scaffold for anyone who needs the bars drawn.",
            "- Feedback names the step: You found the whole first - that is why",
            "  you knew to subtract.",
            "",
            "TEACHER NOTES:",
            "Reveal each answer when most of the room has it.",
            "Part 1: (a) 84  (b) 37  (c) 36 - (c) is a missing part: 63 - 27.",
            "Part 2: (d) 425  (e) 275  (f) 337 - (f) renames across the 1 ten.",
            "Part 3: (g) 377  (h) 238  (i) 432 - (i) is a whole missing: add.",
            "Answers in sentences: (a) 84 stickers, (e) 275 L left, (f) 337 empty",
            "seats, (i) Lee started with 432.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (h) 524 - box = 286: students who add 524 and 286. Ask: which is the",
            "  whole? 524. So the box is a part: 524 - 286.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.60, ["Zoe has $350. Shoes $145, a hat $38.",
                                "How much is left?"], size=15, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.62, w, 0.30, "Estimate: 350 - 150 - 40 = 160", size=14,
            bold=True, color=BLUE)
    textbox(sl, x, y + 0.98, 2.30, 0.30, "Step 1: spent", size=13, bold=True,
            color=CHALK)
    mini_cols(sl, x + 0.35, y + 1.26, 145, 38, "+", answer=183, above={1: "1"},
              scale=0.40)
    textbox(sl, x + 2.60, y + 0.98, 2.30, 0.30, "Step 2: left", size=13, bold=True,
            color=CHALK)
    mini_cols(sl, x + 2.95, y + 1.26, 350, 183, "-", answer=167,
              above={2: "10", 1: "14", 0: "2"}, strikes=(0, 1),
              scale=0.40)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, estimate the answer.",
         "Next, solve one step at a time.",
         "Then, compare. Is it close? $167 is close to $160."],
        _ex_extension,
        [
            ("Ava has $460. A bike is $268 and a helmet is $47. How much is "
             "left? Estimate first.",
             "$268 + $47 = $315,  $460 - $315 = $145"),
            ("Leo says 742 - 386 = 456. Estimate to check. Is he right? Fix it.",
             "No. About 740 - 390 = 350. It is 356."),
            ("Two classes have 1365 cans. Class A has 728. How many more cans "
             "does Class A have than Class B?",
             "B: 1365 - 728 = 637.  728 - 637 = 91 more"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- These have two steps. Estimate first, then solve one step at a time.",
            "- If your answer is far from your estimate, something went wrong.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 145 dollars; estimate 460 - 270 - 50 = 140.",
            "(k) No. Leo did not take the renamed hundred off the 7 hundreds. The",
            "answer is 356. (l) Class B has 637, so Class A has 91 more.",
            "Level 5 descriptors VC2M5N08 (reasonableness by estimating) and",
            "VC2M5N09 (multi-step financial problems).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (l), students who stop at 637. Ask: what did the question ask?",
        ],
        blurb="Level 5: two steps",
        worked_heading="Worked example - estimate, then two steps",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Number: Add or Subtract? Draw the Bar",
    header_notes=[
        "SAY:",
        "- This week is all about word problems.",
        "- Today: is the whole missing or a part? That tells us to add or",
        "  subtract.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 8, Session 1 of 4. This is the foundation for the week -",
        "the bar model and the number sentence carry into multiplying (Session 2)",
        "and dividing (Session 3).",
        "",
        "PRIOR KNOWLEDGE: column addition and subtraction with renaming (Week 4).",
        "If the columns are shaky, the re-teach slides drop to 2-digit numbers.",
        "",
        "TIMING (about 58 of 60 min): Review 4, Fluency 7, Launch + Our Week 5,",
        "LI/SC + vocab 5, I Do 6, Hinge 3, I Do + We Do 9, Hinge 3, Your Turn 12,",
        "Exit + Reflect 4. Short of time: take the vocab cards in 1 minute each",
        "and keep Your Turn to Parts 1 and 2.",
        "",
        "DECISION POINTS: Hinge 1 (which sentence), Hinge 2 (solve in a story),",
        "Exit Ticket.",
    ],
    review_focus="Shape: Faces of 3D Objects",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Shape from Week 5.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval of 3D objects. Keep it brisk - about 4 minutes.",
    ],
    reviews=[daily_review],
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Two Stories, One Bar",
    launch_materials="Whiteboards and markers",
    launch_notes=[
        "SAY:",
        "- For the Launch, whiteboards out. We will draw two stories.",
        "",
        "DO:",
        "- Have 83 counters or stickers ready if you want to act the stories out.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 1)),
    intention="We are learning to solve add and subtract word problems by drawing "
              "a bar and solving in columns.",
    criteria=["draw a bar model for a story, like 35 + 48.",
              "tell if the whole or a part is missing, and write the sentence.",
              "solve it in columns and answer in a sentence."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: word problems are how maths turns up in real life.",
        "- Now the success criteria. Read each I can statement with me.",
        "- By the end you will check yourself against all three.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (two-digit stories), so it is in reach for",
        "everyone. The second is today's new move: deciding from the bar. The",
        "third is the Week 4 column method used inside a story.",
    ],
    word_a="Part-part-whole",
    word_b="Number sentence",
    mini_a=mini_ppw,
    mini_b=mini_sentence,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_ppw,
    vocab_b=vocab_sentence,
    explore_title="Add or Subtract? Draw the Bar",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slides and the grid book. There is no practice",
        "  sheet to print.",
        "- Print the Enabling Scaffold (two to a page) before the lesson for",
        "  students who need the bars drawn. The Extension is optional paper for",
        "  early finishers. Click the links to open them.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Draw the bar first.",
    exit_questions=("A cafe made 423 muffins. 158 were sold. How many are left?",
                    "278 birds sat in a tree. 156 flew away. Kai wrote "
                    "156 + 278. Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: draw the bar, write the sentence, solve it.",
        "- Question 2: find Kai's mistake and fix it.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 423 - 158 = 265 muffins (two renames). Kai added, but 278 is",
        "the whole and the birds left are a part: 278 - 156 = 122 birds.",
        "",
        "SORT THE BOARDS:",
        "- Question 2 wrong (added): sit with these students for the Session 2",
        "  Do Now - its second item is the same error.",
        "- Question 1 wrong (columns): note them for a Session 4 teacher table,",
        "  where the double rename comes back.",
    ],
    reflect_criteria=["I can draw a bar model for a story.",
                      "I can tell if the whole or a part is missing.",
                      "I can solve it in columns and answer in a sentence."],
    reflect_question="Turn and talk: how did the bar help you choose? What will you "
                     "do first next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner: how did the bar help you choose add",
        "  or subtract? What will you do first next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: whole missing means add, part missing means subtract.",
        "Tomorrow the bar is cut into equal groups.",
    ],
)
