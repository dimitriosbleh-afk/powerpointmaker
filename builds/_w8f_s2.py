"""Week 8, Session 2 - Comparing Related-Denominator Fractions (Year 6)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, icon, rename_flag, step_chip,
    textbox, vocab_card,
)
import _frac_vis as V
from _w8f_common import (
    array_grid, built, column_answer, column_frame, column_rename, hinge, reteach,
)

SESSION = 2


# ======================================================================================
# Daily Review - the four operations
# ======================================================================================

def dr_model(prs):
    x, y = 3.60, 2.65

    def draw(sl):
        column_frame(sl, x, y, ["H", "T", "O"], ["6", "0", "0"], ["2", "4", "7"], "-")
        return [
            capture(sl, lambda: (
                column_rename(sl, x, y, 0, "5"),
                column_rename(sl, x, y, 1, "9"),
                column_rename(sl, x, y, 2, "10"),
                rename_flag(sl, 2.90, 5.35,
                            "1 hundred becomes 10 tens, then 1 ten becomes 10 ones",
                            w=5.20),
                textbox(sl, 7.60, 2.20, 5.10, 1.10,
                        "0 ones take 7 ones is not enough, and there are no tens to "
                        "take from. Rename 1 hundred as 10 tens, then 1 of those "
                        "tens as 10 ones.", size=18, color=BLACK),
            )),
            capture(sl, lambda: (
                column_answer(sl, x, y, 2, "3"),
                textbox(sl, 7.60, 3.45, 5.10, 0.44,
                        "10 ones take 7 ones is 3 ones.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                column_answer(sl, x, y, 1, "5"),
                textbox(sl, 7.60, 4.00, 5.10, 0.44,
                        "9 tens take 4 tens is 5 tens.", size=19, color=BLACK),
            )),
            capture(sl, lambda: (
                column_answer(sl, x, y, 0, "3"),
                textbox(sl, 7.60, 4.55, 5.10, 0.44,
                        "5 hundreds take 2 hundreds is 3 hundreds.", size=19,
                        color=BLACK),
            )),
            capture(sl, lambda: V.answer_banner(sl, 7.60, 5.25, 5.10,
                                                "600 - 247 = 353", size=28)),
        ]

    return built(prs, "Daily Review: 600 - 247", "teacher", draw, [
        "SAY:",
        "- Daily Review. Subtraction across two zeros - the tricky one.",
        "- I cannot take 7 ones from 0 ones, and the tens column is empty too.",
        "- So I rename a hundred into tens first, then a ten into ones.",
        "",
        "DO:",
        "- Talk each rename through as it appears.",
        "",
        "CLICK 1 - both renames, and why they are needed.",
        "CLICK 2 - ones: 10 take 7 is 3.",
        "CLICK 3 - tens: 9 take 4 is 5.",
        "CLICK 4 - hundreds: 5 take 2 is 3.",
        "CLICK 5 - the answer.",
        "",
        "TEACHER NOTES:",
        "Say rename, not borrow and not carry.",
    ], prompt="No ones and no tens to take from. Rename twice.")


def dr_turn_a(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                array_grid(sl, 1.60, 2.25, 6, 10, cell=0.30, split_after=9),
                textbox(sl, 0.70, 2.25, 0.80, 2.70, "10", size=24, bold=True,
                        color=ORANGE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE),
                textbox(sl, 1.60, 1.90, 1.80, 0.32, "6 in each row", size=15,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER),
            )),
            capture(sl, lambda: textbox(
                sl, 4.40, 2.40, 8.10, 0.60, "10 rows of 6  =  60", size=28, bold=True,
                color=ORANGE)),
            capture(sl, lambda: textbox(
                sl, 4.40, 3.30, 8.10, 0.60, "take away 1 row of 6  =  6", size=28,
                bold=True, color=BLUE)),
            capture(sl, lambda: V.answer_banner(sl, 4.40, 4.30, 6.60,
                                                "60 - 6 = 54,  so 9 x 6 = 54",
                                                size=26)),
        ]

    return built(prs, "Your turn: 9 x 6", "whiteboard", draw, [
        "SAY:",
        "- Your turn. 9 times 6.",
        "- If the fact does not come straight away, do 10 sixes then take one off.",
        "",
        "DO:",
        "- 45 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - ten rows of six.",
        "CLICK 2 - that is 60.",
        "CLICK 3 - one row too many, so take 6 off.",
        "CLICK 4 - 54.",
        "",
        "WATCH FOR:",
        "- Students who take 1 off instead of 6. Point at the extra row.",
    ], prompt="Do 10 sixes first, then take one row away.")


DR_TURN_B = dict(
    title="Your turn: 132 divided by 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["1", "3", "2"],
    headers=["H", "T", "O"],
    quotient=["0", "3", "3"],
    steps=[
        dict(q=(0, "0"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="1 hundred divided by 4 is 0 hundreds. Rename the 1 hundred as "
                  "10 tens, so the tens column holds 13."),
        dict(q=(1, "3"),
             text="13 tens divided by 4 is 3 tens. There is 1 ten left over."),
        dict(rn=(2, "1"), flag="1 ten becomes 10 ones",
             text="Rename the 1 ten as 10 ones. 10 ones and 2 ones is 12 ones."),
        dict(q=(2, "3"), text="12 ones divided by 4 is 3 ones."),
    ],
    answer="132 ÷ 4 = 33",
    check="Check: 33 x 4 = 132",
    note_lines=[
        "SAY:",
        "- Your turn. 132 shared into 4 equal groups.",
        "- Start in the hundreds column and rename whatever is left over.",
        "",
        "DO:",
        "- 90 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - 1 hundred will not share into 4, so rename it as 10 tens.",
        "CLICK 2 - 13 tens divided by 4 is 3 tens, 1 ten left.",
        "CLICK 3 - rename 1 ten as 10 ones, so the ones column holds 12.",
        "CLICK 4 - 12 ones divided by 4 is 3 ones.",
        "CLICK 5 - the answer, 33.",
        "",
        "TEACHER NOTES:",
        "The leading 0 is fine to write. Read the answer as 33.",
    ],
)


# ======================================================================================
# Number Fluency - decimal division
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 6.4 ÷ 4",
    icon_name="teacher",
    divisor="4",
    digits=["6", ".", "4"],
    headers=["O", "", "t"],
    quotient=["1", ".", "6"],
    steps=[
        dict(q=(1, "."), text="Point straight up first, above the point below."),
        dict(q=(0, "1"),
             text="6 ones divided by 4 is 1 one. There are 2 ones left over."),
        dict(rn=(2, "2"), flag="2 ones become 20 tenths",
             text="Rename the 2 ones as 20 tenths. 20 tenths and 4 tenths is "
                  "24 tenths."),
        dict(q=(2, "6"), text="24 tenths divided by 4 is 6 tenths."),
    ],
    answer="6.4 ÷ 4 = 1.6",
    check="Check: 1.6 x 4 = 6.4",
    note_lines=[
        "SAY:",
        "- Watch me. 6 point 4 divided by 4.",
        "- Point straight up, divide the ones, then rename what is left.",
        "- This time TWO ones are left over, so that is 20 tenths.",
        "",
        "CLICK 1 - the point.",
        "CLICK 2 - 6 ones divided by 4 is 1 one, 2 ones left.",
        "CLICK 3 - rename 2 ones as 20 tenths, so tenths holds 24.",
        "CLICK 4 - 24 tenths divided by 4 is 6 tenths.",
        "CLICK 5 - the answer, 1 point 6.",
        "",
        "TEACHER NOTES:",
        "Stress that 2 ones is 20 tenths, not 2 tenths.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 8.1 ÷ 3",
    icon_name="whiteboard",
    divisor="3",
    digits=["8", ".", "1"],
    headers=["O", "", "t"],
    quotient=["2", ".", "7"],
    steps=[
        dict(q=(1, "."), text="Point straight up first."),
        dict(q=(0, "2"),
             text="8 ones divided by 3 is 2 ones. There are 2 ones left over."),
        dict(rn=(2, "2"), flag="2 ones become 20 tenths",
             text="Rename the 2 ones as 20 tenths. 20 and 1 is 21 tenths."),
        dict(q=(2, "7"), text="21 tenths divided by 3 is 7 tenths."),
    ],
    answer="8.1 ÷ 3 = 2.7",
    check="Check: 2.7 x 3 = 8.1",
    note_lines=[
        "SAY:",
        "- Your turn in your fluency book. 8 point 1 divided by 3.",
        "",
        "DO:",
        "- 90 seconds. Walk and check the renaming is written in.",
        "",
        "CLICK 1 - the point.",
        "CLICK 2 - 8 ones divided by 3 is 2 ones, 2 left over.",
        "CLICK 3 - rename 2 ones as 20 tenths, so tenths holds 21.",
        "CLICK 4 - 21 tenths divided by 3 is 7 tenths.",
        "CLICK 5 - the answer, 2 point 7.",
        "",
        "WATCH FOR:",
        "- Students who write 2.1 - they renamed 2 ones as 2 tenths.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="6",
        digits=["7", ".", "8"],
        headers=["O", "", "t"],
        quotient=["1", ".", "3"],
        renames={2: "1"},
        answer="7.8 ÷ 6 = 1.3",
        hints=["Point straight up first.",
               "7 ones divided by 6 is 1 one, 1 one left over.",
               "Rename 1 one as 10 tenths, so tenths holds 18."],
    ),
    questions=[
        ("9.2 ÷ 4", "2.3"),
        ("8.5 ÷ 5", "1.7"),
        ("7.2 ÷ 6", "1.2"),
        ("11.2 ÷ 7", "1.6"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- The last one has a two-digit start, so you will rename twice.",
        "",
        "DO:",
        "- 5 to 6 minutes. Circulate.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Question 4: 1 ten will not share into 7, so it renames into ones first.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.frac_line(sl, 2.60, 2.90, 8.00, 2,
                            labels={0: "0", 1: "1/2", 2: "1"},
                            marks=[(1, "1/2", ORANGE)])["line"],
                V.frac_line(sl, 2.60, 2.90, 8.00, 2, labels={},
                            marks=[(1, "1/2", ORANGE)])["marks"],
            )),
            capture(sl, lambda: (
                V.frac_line(sl, 2.60, 4.40, 8.00, 4,
                            labels={0: "0", 1: "1/4", 2: "2/4", 3: "3/4", 4: "1"},
                            marks=[(2, "2/4", BLUE)])["line"],
                V.frac_line(sl, 2.60, 4.40, 8.00, 4, labels={},
                            marks=[(2, "2/4", BLUE)])["marks"],
            )),
            capture(sl, lambda: textbox(
                sl, 2.60, 5.10, 8.00, 0.50,
                "1/2 and 2/4 land on exactly the same point.", size=24, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)),
            capture(sl, lambda: V.rule_banner(
                sl, 2.60, 5.80, 8.00,
                "Same amount, two different names. That is an equivalent fraction.")),
        ]

    return built(prs, "Some fractions share a point", "choral", draw, [
        "SAY:",
        "- Here is a line from 0 to 1, cut into halves. One half sits in the middle.",
        "- Now the same line cut into quarters. Watch where two quarters lands.",
        "- Exactly the same point. Same amount, two different names.",
        "- Today we use that to compare fractions with different bottom numbers.",
        "",
        "DO:",
        "- Run a finger down from the 1/2 mark to the 2/4 mark.",
        "- Choral response: are 1/2 and 2/4 the same amount?",
        "",
        "CLICK 1 - the halves line.",
        "CLICK 2 - the quarters line.",
        "CLICK 3 - they land on the same point.",
        "CLICK 4 - the word for it: equivalent.",
        "",
        "WATCH FOR:",
        "- Students who expect 2/4 to be bigger because both numbers are bigger.",
    ], prompt="Two lines, same length. Watch where each fraction lands.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_equivalent(sl, cx, cy, cw, ch):
    V.frac_bar(sl, cx - 2.05, cy + 0.35, 4.05, 0.52, 2, 1)
    textbox(sl, cx - 2.05, cy + 0.95, 4.05, 0.34, "1/2", size=17, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 2.05, cy + 1.35, 4.05, 0.52, 4, 2, fill=BLUE)
    textbox(sl, cx - 2.05, cy + 1.95, 4.05, 0.34, "2/4  -  same length", size=17,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)


def mini_related(sl, cx, cy, cw, ch):
    V.frac_bar(sl, cx - 2.05, cy + 0.40, 4.05, 0.52, 3, 1)
    textbox(sl, cx - 2.05, cy + 1.00, 4.05, 0.32, "thirds", size=16, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, cx - 2.05, cy + 1.38, 4.05, 0.52, 6, 2, fill=BLUE)
    textbox(sl, cx - 2.05, cy + 1.98, 4.05, 0.32, "sixths - the cuts line up",
            size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words for today.",
    "- Equivalent fractions are different names for the same amount.",
    "- Related denominators means one bottom number is a multiple of the other.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Point to the two bars, then to the 3 and the 6.",
]


def vocab_equivalent(prs):
    def example(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 2, 1, label="1/2",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 4, 2, label="2/4",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "The shaded lengths match exactly.", size=15, color=CHALK,
                align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 2, 1, label="1/2",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 4, 1, label="1/4",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34,
                "Different lengths, so not equivalent.", size=15, color=CHALK,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Equivalent fractions",
        "Different names for exactly the same amount.",
        ["1/2 and 2/4 cover the same", "length of the whole."],
        ["1/2 and 1/4 do not.", "One is twice the other."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Equivalent. Say it with me.",
            "- Equivalent fractions look different but cover the same amount.",
            "- Half and two quarters are the same length of the bar.",
            "",
            "DO:",
            "- Point along both shaded lengths so students can see they match.",
            "",
            "WATCH FOR:",
            "- Students who think a fraction with bigger numbers must be bigger.",
        ])


def vocab_related(prs):
    def example(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 3, 1, label="thirds",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 6, 2, label="sixths",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34, "3 x 2 = 6, so the cuts line up",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        V.frac_bar(sl, x + 0.10, y + 0.15, 4.90, 0.52, 3, 1, label="thirds",
                   label_side="bottom", label_size=15)
        V.frac_bar(sl, x + 0.10, y + 1.15, 4.90, 0.52, 7, 1, label="sevenths",
                   label_side="bottom", label_size=15, fill=BLUE)
        textbox(sl, x + 0.10, y + 1.90, 4.90, 0.34, "7 is not a multiple of 3",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Related denominators",
        "One bottom number is a multiple of the other, so one can be renamed into "
        "the other.",
        ["3 and 6 are related:", "3 x 2 = 6."],
        ["3 and 7 are not related.", "Session 3 handles those."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Related denominators. Say it with me.",
            "- Related means one bottom number divides into the other exactly.",
            "- Three and six are related, because three twos make six.",
            "- Three and seven are not. We will deal with those next session.",
            "",
            "DO:",
            "- Ask for a partner for 4. Take 8, 12, 16 as choral responses.",
            "",
            "WATCH FOR:",
            "- Students who try to rename 1/3 into sevenths.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def _compare_by_renaming(prs, title, prompt, from_pair, to_pair, factor, other,
                         common_den, answer_text, rule_text, step_texts, note_lines,
                         icon_name="teacher"):
    """Rename one fraction into the other's unit, then compare the two bars."""
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.10, "Step 1"),
                textbox(sl, 2.45, 2.17, 4.10, 0.62, step_texts[0], size=19,
                        color=BLACK),
                V.rename_pair(sl, 7.40, 2.70, from_pair[0], from_pair[1],
                              to_pair[0], to_pair[1], factor, size=28),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.05, "Step 2"),
                textbox(sl, 2.45, 3.12, 4.10, 0.62, step_texts[1], size=19,
                        color=BLACK),
                V.frac_bar(sl, 6.90, 4.75, 5.40, 0.52, common_den, to_pair[0],
                           label="%d/%d  (that is %d/%d)"
                                 % (to_pair[0], to_pair[1], from_pair[0],
                                    from_pair[1]),
                           label_side="bottom", label_size=15),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 4.00, "Step 3"),
                textbox(sl, 2.45, 4.07, 4.10, 0.62, step_texts[2], size=19,
                        color=BLACK),
                V.frac_bar(sl, 6.90, 5.75, 5.40, 0.52, common_den, other[0],
                           label="%d/%d" % (other[0], other[1]),
                           label_side="bottom", label_size=15, fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 0.95, 4.95, 5.30, answer_text, size=28),
                V.rule_banner(sl, 0.95, 5.82, 5.30, rule_text, size=17),
            )),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def i_do_1(prs):
    return _compare_by_renaming(
        prs, "Watch me: compare 1/2 and 3/8",
        "8 is a multiple of 2, so these bottom numbers are related.",
        (1, 2), (4, 8), "x 4", (3, 8), 8,
        "1/2  >  3/8",
        "Rename first, then compare the tops.",
        ["8 is a multiple of 2. Rename 1/2 into eighths.",
         "Multiply top and bottom by 4, so 1/2 becomes 4/8.",
         "4 eighths beats 3 eighths, so 1/2 is larger."],
        [
            "SAY:",
            "- Watch me compare one half and three eighths.",
            "- The bottom numbers are different, so I cannot compare them yet.",
            "- Eight is a multiple of two, so I can rename one half into eighths.",
            "- Whatever I do to the bottom, I do to the top. Two times four is",
            "  eight, so one times four is four. One half is four eighths.",
            "- Four eighths is more than three eighths, so one half is larger.",
            "",
            "DO:",
            "- Point at the two arrows on the renaming as you say times four.",
            "",
            "CLICK 1 - rename 1/2 into eighths.",
            "CLICK 2 - the 4/8 bar.",
            "CLICK 3 - the 3/8 bar underneath it.",
            "CLICK 4 - the answer and the rule.",
            "",
            "MISCONCEPTION:",
            "Students who compare 1 with 3 and say 3/8 is bigger have not renamed.",
            "The pieces have to match before the tops can be counted.",
        ])


def i_do_2(prs):
    return _compare_by_renaming(
        prs, "Watch me: compare 2/3 and 5/6",
        "6 is double 3, so these bottom numbers are related.",
        (2, 3), (4, 6), "x 2", (5, 6), 6,
        "5/6  >  2/3",
        "Whatever you do to the bottom, do to the top.",
        ["6 is double 3. Rename 2/3 into sixths.",
         "Multiply top and bottom by 2, so 2/3 becomes 4/6.",
         "5 sixths beats 4 sixths, so 5/6 is larger."],
        [
            "SAY:",
            "- Now two thirds and five sixths.",
            "- Six is double three, so I rename two thirds into sixths.",
            "- Two times two is four on the top, three times two is six on the",
            "  bottom. Two thirds is four sixths.",
            "- Five sixths is more than four sixths, so five sixths is larger.",
            "",
            "DO:",
            "- Say the golden rule together: whatever you do to the bottom, do to",
            "  the top.",
            "",
            "CLICK 1 - rename 2/3 into sixths.",
            "CLICK 2 - the 4/6 bar.",
            "CLICK 3 - the 5/6 bar underneath it.",
            "CLICK 4 - the answer and the rule.",
            "",
            "MISCONCEPTION:",
            "Doubling only the bottom gives 2/6, which is a different amount.",
            "Show it on the bar if anyone offers it.",
        ])


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                textbox(sl, 1.20, 2.12, 4.60, 0.34,
                        "8 is a multiple of 4, so rename 3/4.",
                        size=17, bold=True, color=RED, align=PP_ALIGN.CENTER),
                V.rename_pair(sl, 1.90, 3.15, 3, 4, 6, 8, "x 2", size=30),
            )),
            capture(sl, lambda: (
                V.frac_bar(sl, 6.20, 2.30, 5.80, 0.52, 8, 6,
                           label="6/8  (that is 3/4)", label_side="bottom",
                           label_size=15),
                V.frac_bar(sl, 6.20, 3.30, 5.80, 0.52, 8, 7, label="7/8",
                           label_side="bottom", label_size=15, fill=BLUE),
            )),
            capture(sl, lambda: (
                V.answer_banner(sl, 6.20, 4.45, 5.10, "7/8 is larger", size=28,
                                h=0.68),
                icon(sl, "tick", 11.55, 4.42, 0.66),
            )),
        ]

    return hinge(
        prs,
        "Which is larger, 3/4 or 7/8?",
        "The bottom numbers are related. Rename one of them first.",
        draw,
        "Choosing 3/4 because quarters are bigger pieces than eighths",
        "One quarter really is bigger than one eighth, so the reasoning sounds "
        "right. But we are not comparing one piece against one piece: 3/4 is three "
        "of the bigger pieces and 7/8 is seven of the smaller ones. Rename so the "
        "pieces match, then count the tops.",
        [
            "SAY:",
            "- Whiteboards. Which is larger, three quarters or seven eighths?",
            "- The bottom numbers are related, so rename one of them first.",
            "",
            "DO:",
            "- Say: show me on three, two, one. Scan before you click.",
            "",
            "CLICK 1 - rename 3/4 into eighths.",
            "CLICK 2 - the two bars, both in eighths.",
            "CLICK 3 - the answer.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 7/8.",
            "PIVOT if students compare without renaming - use the optional",
            "re-teach slide that follows, then re-check with 2/3 and 5/6.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.rename_pair(sl, 1.55, 2.90, 1, 2, 2, 4, "x 2", size=30)
        V.rename_pair(sl, 5.55, 2.90, 1, 2, 4, 8, "x 4", size=30)
        V.rename_pair(sl, 9.55, 2.90, 3, 4, 6, 8, "x 2", size=30)
        V.rule_banner(sl, 1.30, 5.20, 10.70,
                      "Whatever you do to the bottom, do the same to the top.")
        textbox(sl, 1.30, 5.92, 10.70, 0.40,
                "The amount never changes - only the name for it changes.",
                size=20, color=BLACK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 6.45, 11.40, 0.42,
                "Re-check together: rename 2/5 into tenths.", size=21, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Rename to match the pieces",
                   "Multiply the top and the bottom by the same number.", draw, [
                       "SAY:",
                       "- To rename a fraction, multiply the top and the bottom by the",
                       "  same number.",
                       "- One half times two on both is two quarters. Same amount.",
                       "- One half times four on both is four eighths. Still the same amount.",
                       "- Three quarters times two on both is six eighths.",
                       "",
                       "DO:",
                       "- Trace both red arrows on each pair as you say the times fact.",
                       "- Re-check by renaming 2/5 into tenths together.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_chip(sl, 0.95, 2.10, "Step 1"),
                textbox(sl, 2.45, 2.17, 4.10, 0.80,
                        "Eighths is the unit all three can rename into.", size=19,
                        color=BLACK),
                V.rename_pair(sl, 7.30, 2.75, 1, 2, 4, 8, "x 4", size=26),
                V.rename_pair(sl, 10.20, 2.75, 3, 4, 6, 8, "x 2", size=26),
            )),
            capture(sl, lambda: (
                step_chip(sl, 0.95, 3.05, "Step 2"),
                textbox(sl, 2.45, 3.12, 4.10, 0.80,
                        "Now they are all eighths: 4/8, 5/8 and 6/8.", size=19,
                        color=BLACK),
                V.frac_bar(sl, 6.90, 4.55, 5.40, 0.46, 8, 4, label="1/2 = 4/8",
                           label_side="bottom", label_size=14),
                V.frac_bar(sl, 6.90, 5.30, 5.40, 0.46, 8, 5, label="5/8",
                           label_side="bottom", label_size=14, fill=BLUE),
                V.frac_bar(sl, 6.90, 6.05, 5.40, 0.46, 8, 6, label="3/4 = 6/8",
                           label_side="bottom", label_size=14),
            )),
            capture(sl, lambda: V.answer_banner(
                sl, 0.95, 4.30, 5.30, "1/2  <  5/8  <  3/4", size=26)),
        ]

    return built(prs, "Together: order 1/2, 3/4 and 5/8", "whiteboard", draw, [
        "SAY:",
        "- Your turn with me. Put one half, three quarters and five eighths in",
        "  order, smallest first.",
        "- Talk with your partner: which unit can all three rename into?",
        "",
        "DO:",
        "- 2 minutes with a partner. Take an answer before you click.",
        "",
        "CLICK 1 - eighths is the shared unit, and the two renamings.",
        "CLICK 2 - all three as eighths, with the bars.",
        "CLICK 3 - the order, smallest first.",
        "",
        "WATCH FOR:",
        "- Pairs who rename the tops but not the bottoms, or the other way round.",
    ], prompt="With your partner: rename them all into the same unit first.",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.frac_row(sl, 1.55, 2.30, [(1, 5), "=", (2, 10)], size=26)[0],
                V.frac_row(sl, 5.45, 2.30, [(3, 10), "=", (3, 10)], size=26)[0],
                V.frac_row(sl, 9.35, 2.30, [(1, 2), "=", (5, 10)], size=26)[0],
            )),
            capture(sl, lambda: (
                V.frac_line(sl, 2.20, 4.30, 8.90, 10,
                            labels={0: "0", 2: "2/10", 3: "3/10", 5: "5/10",
                                    10: "1"},
                            marks=[(2, "1/5", ORANGE), (3, "3/10", BLUE),
                                   (5, "1/2", GREEN)])["line"],
                V.frac_line(sl, 2.20, 4.30, 8.90, 10, labels={},
                            marks=[(2, "1/5", ORANGE), (3, "3/10", BLUE),
                                   (5, "1/2", GREEN)])["marks"],
            )),
            capture(sl, lambda: V.answer_banner(
                sl, 2.20, 4.92, 8.90, "1/5  <  3/10  <  1/2", size=26, h=0.55)),
        ]

    return hinge(
        prs,
        "Put these on one line: 1/5, 3/10, 1/2",
        "Rename them all into tenths so they sit on the same line.",
        draw,
        "Ordering 1/2 first because 2 is the smallest bottom number",
        "Students sort by the denominator and put 1/2 at the front. The "
        "denominator tells you the size of the piece, not the size of the "
        "fraction, and here the numerators differ too. Renaming everything into "
        "tenths removes the guesswork: 2/10, 3/10 and 5/10 can only be read one "
        "way.",
        [
            "SAY:",
            "- Whiteboards. Put one fifth, three tenths and one half in order,",
            "  smallest first.",
            "- Tenths is the unit that fits all three.",
            "",
            "DO:",
            "- 90 seconds. Show me on three, two, one.",
            "",
            "CLICK 1 - all three renamed into tenths.",
            "CLICK 2 - the three points on one tenths line.",
            "CLICK 3 - the order.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more order them correctly.",
            "PIVOT if students order by the bottom numbers - use the optional",
            "re-teach slide that follows, then re-check with 1/4, 3/8 and 1/2.",
        ])


def reteach_2(prs):
    def draw(sl):
        V.frac_line(sl, 1.90, 3.30, 9.60, 10,
                    labels={0: "0", 1: "1/10", 2: "2/10", 3: "3/10", 4: "4/10",
                            5: "5/10", 6: "6/10", 7: "7/10", 8: "8/10", 9: "9/10",
                            10: "1"}, label_size=12,
                    marks=[(2, "1/5", ORANGE), (5, "1/2", GREEN)])
        textbox(sl, 1.90, 4.10, 9.60, 0.44,
                "Every fifth and every half has a tenths name.", size=21,
                color=BLACK, align=PP_ALIGN.CENTER)
        V.frac_row(sl, 3.40, 4.85, [(1, 5), "=", (2, 10)], size=26)
        V.frac_row(sl, 7.60, 4.85, [(1, 2), "=", (5, 10)], size=26)
        textbox(sl, 0.95, 6.20, 11.40, 0.42,
                "Re-check together: what is 3/5 in tenths?", size=21, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "One line, one unit",
                   "Rename everything into tenths, then read the line left to right.",
                   draw, [
                       "SAY:",
                       "- If the fractions are all on one line in one unit, ordering is easy.",
                       "- One fifth is two tenths. One half is five tenths.",
                       "- Now just read the line from left to right.",
                       "",
                       "DO:",
                       "- Point to each mark and read its tenths name.",
                       "- Re-check with three fifths.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    """Fits the 4.45in x 3.75in space inside the You Do worked-example panel."""
    row = [(1, 2), "=", (4, 8)]
    textbox(sl, x + 0.25, y, 4.45, 0.34, "Which is larger: 1/2 or 3/8?", size=18,
            bold=True, color=BLACK)
    textbox(sl, x + 0.25, y + 0.36, 4.45, 0.28,
            "8 is a multiple of 2, so rename first.", size=13, color=RED)
    V.frac_row(sl, x + 0.25 + (4.45 - V.frac_row_w(row, size=20)) / 2.0, y + 0.68,
               row, size=20)
    textbox(sl, x + 0.25, y + 1.24, 4.45, 0.28, "multiply top and bottom by 4",
            size=12, bold=True, color=RED, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, x + 0.35, y + 1.66, 4.20, 0.38, 8, 4)
    textbox(sl, x + 0.35, y + 2.09, 4.20, 0.30, "4/8  (that is 1/2)", size=13,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    V.frac_bar(sl, x + 0.35, y + 2.46, 4.20, 0.38, 8, 3, fill=BLUE)
    textbox(sl, x + 0.35, y + 2.89, 4.20, 0.30, "3/8", size=13, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    V.answer_banner(sl, x + 0.25, y + 3.28, 4.45, "1/2  >  3/8", size=22, h=0.44)


SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Fractions: Comparing Related-Denominator Fractions",
    header_notes=[
        "SAY:",
        "- Yesterday we compared fractions that shared a bottom number.",
        "- Today the bottom numbers are different, but related, so we rename one",
        "  fraction first and then compare.",
        "",
        "TEACHER NOTES:",
        "Week 8 Session 2 of 4. If this feels new, that is okay - the launch",
        "rebuilds the idea from the number line.",
    ],
    review_focus="The Four Operations",
    review_divider_notes=[
        "SAY:",
        "- Daily Review. The four operations. Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "The subtraction needs renaming across two zeros. Take it slowly.",
    ],
    reviews=[dr_model, dr_turn_a, lambda prs: _dr_turn_b(prs)],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Fractions on a Line",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard and the printed number line.",
        "",
        "DO:",
        "- Hand out the number line before you start.",
    ],
    launch=launch,
    intention="We are learning to compare and order fractions with related "
              "denominators by renaming one of them.",
    criteria=["I can rename a fraction to an equal fraction, such as 1/2 = 2/4.",
              "I can compare two fractions with related denominators.",
              "I can put a set of related fractions in order and explain why."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "Criterion 1 is reachable for everyone. Criterion 2 is today's threshold.",
    ],
    word_a="Equivalent",
    word_b="Related denominators",
    mini_a=mini_equivalent,
    mini_b=mini_related,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_equivalent,
    vocab_b=vocab_related,
    explore_title="Renaming to Compare Fractions",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, your grid book and the sheet.",
        "",
        "DO:",
        "- Print the practice sheet before the lesson. Click the link to open it.",
    ],
    i_do=[i_do_1, i_do_2],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_title="Your turn: renaming to compare",
    you_do_steps=["First: check the bottom numbers are related.",
                  "Next: rename one fraction.",
                  "Then: compare or order, and explain."],
    you_do_columns=[
        ("mild", "Mild", ["1/2 or 3/8", "1/2 or 3/4", "2/3 or 5/6"],
         "Enabling Scaffold - the renaming is started for you."),
        ("warm", "Warm", ["3/4 or 7/8", "2/5 or 3/10", "Order 1/2, 5/8, 3/4"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Order 1/5, 3/10, 1/2", "Is 5/6 > 3/4?",
                            "Find a fraction between 1/2 and 3/4"],
         "Extension - ordering and justifying."),
    ],
    you_do_callout="Rename first, then compare the tops!",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own. Start on the sheet for your colour.",
        "- Copy the set-out from the worked example on the left.",
        "- Show the renaming, not just the answer.",
        "",
        "DO:",
        "- Hand out the sheets. Circulate and check the top AND bottom were",
        "  multiplied.",
        "",
        "WATCH FOR:",
        "- Students who change only the bottom number.",
    ],
    exit_prompt="Answer both on your whiteboard. Show the renaming.",
    exit_questions=("Which is larger, 5/6 or 2/3?",
                    "Order smallest first: 1/2, 3/8, 3/4"),
    exit_blanks=["Renamed: ____", "Answer: ____"],
    exit_size=24,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard. Show the renaming before the answer.",
        "",
        "DO:",
        "- 3 minutes, silent and independent.",
        "- Hold the boards up so you can scan the room.",
        "",
        "TEACHER NOTES:",
        "Answers: 2/3 renames to 4/6, so 5/6 is larger. In eighths the order is",
        "3/8, 4/8, 6/8, so 3/8, then 1/2, then 3/4.",
        "",
        "WATCH FOR:",
        "- Students who order 1/2, 3/8, 3/4 by the bottom numbers.",
    ],
    reflect_criteria=["I can rename a fraction to an equal fraction, such as "
                      "1/2 = 2/4.",
                      "I can compare two fractions with related denominators.",
                      "I can put a set of related fractions in order and explain why."],
    reflect_question="Turn and talk: how do you know if two bottom numbers are "
                     "related?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner how you spot related bottom numbers.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
    ],
)


def _dr_turn_b(prs):
    from _catch_lib import division_slide
    return division_slide(prs, **DR_TURN_B)
