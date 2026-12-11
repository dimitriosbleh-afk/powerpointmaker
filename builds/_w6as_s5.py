"""Week 6, Session 5 - Choosing a Strategy and Checking Your Answer (Year 3/4)."""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, add_shape, capture, icon, numbox,
    step_chip, textbox, vocab_card,
)
import _w6as_vis as V
from _w6as_common import built, hinge, reteach

SESSION = 5

HEADS = ["H", "T", "O"]
STEP_X, TEXT_X, TEXT_W = 5.90, 7.40, 5.05


def step_row(sl, label, text, y):
    return [step_chip(sl, STEP_X, y, label),
            textbox(sl, TEXT_X, y - 0.04, TEXT_W, 0.90, text, size=19, color=BLACK)]


# ======================================================================================
# Daily Review - money: estimate to check
# ======================================================================================

def _estimate_review(prs, title, icon_name, pairs, rough, total_text, prompt,
                     note_lines):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.estimate_row(sl, 1.40, 2.60, 5.25, pairs),
                textbox(sl, 7.20, 2.60, 5.30, 0.90,
                        "Round each amount to the nearest whole dollar.", size=21,
                        color=BLACK),
            )),
            capture(sl, lambda: textbox(
                sl, 7.20, 3.70, 5.30, 0.90, rough, size=26, bold=True, color=ORANGE)),
            capture(sl, lambda: V.answer_banner(sl, 2.60, 5.10, 8.10, total_text,
                                                size=30, h=0.85)),
        ]

    return built(prs, title, icon_name, draw, note_lines, prompt=prompt)


def dr_model(prs):
    return _estimate_review(
        prs, "Daily Review: about how much?", "teacher",
        [("$4.95", "$5"), ("$2.10", "$2")],
        "About $5 + about $2",
        "The total should be near $7",
        "A basket has items for $4.95 and $2.10. About how much altogether?",
        [
            "SAY:",
            "- Daily Review. Estimating with money.",
            "- $4.95 is nearly $5. $2.10 is close to $2.",
            "- About $5 plus about $2 is about $7.",
            "- So the real total should land near seven dollars.",
            "",
            "DO:",
            "- Point to each rounded amount as it appears.",
            "",
            "CLICK 1 - round each amount.",
            "CLICK 2 - add the rounded amounts.",
            "CLICK 3 - what the real total should be near.",
            "",
            "TEACHER NOTES:",
            "An estimate is not a guess. It is a quick calculation with easier numbers.",
        ])


def dr_turn(prs):
    return _estimate_review(
        prs, "Your turn: about how much?", "whiteboard",
        [("$3.90", "$4"), ("$6.15", "$6")],
        "About $4 + about $6",
        "The total should be near $10",
        "Estimate $3.90 + $6.15. About how much altogether?",
        [
            "SAY:",
            "- Your turn on whiteboards. Estimate $3.90 plus $6.15.",
            "- Round each one first, then add the easy numbers.",
            "",
            "DO:",
            "- 45 seconds, then chin it. Scan before you click.",
            "",
            "CLICK 1 - round each amount.",
            "CLICK 2 - add the rounded amounts.",
            "CLICK 3 - the estimate: near $10.",
            "",
            "WATCH FOR:",
            "- Students who calculate exactly instead of estimating. Ask for the",
            "  rounded numbers first.",
        ])


# ======================================================================================
# Number Fluency - short division with renaming
# ======================================================================================

FLUENCY_MODEL = dict(
    title="Division with renaming: 845 divided by 6",
    icon_name="teacher",
    divisor="6",
    digits=["8", "4", "5"],
    quotient=["1", "4", "0"],
    steps=[
        dict(q=(0, "1"), rn=(1, "2"), flag="2 hundreds become 20 tens",
             text="8 hundreds / 6 is 1 hundred, 2 hundreds left over. Rename them "
                  "as 20 tens: the tens now hold 24."),
        dict(q=(1, "4"),
             text="24 tens / 6 is 4 tens exactly. Nothing is left over this time."),
        dict(q=(2, "0"), rem=(3, "5"),
             text="5 ones / 6 is 0 ones, with 5 left over. Write the zero - it "
                  "holds the ones column."),
    ],
    answer="845 divided by 6 = 140 r 5",
    check="Check: 6 x 140 = 840, and 840 + 5 = 845",
    note_lines=[
        "SAY:",
        "- Watch me. 845 shared into 6 equal groups.",
        "- Careful with the last column: 5 ones will not make a whole group of 6.",
        "- We still write a zero there, because the ones column needs a digit.",
        "",
        "DO:",
        "- Point at the zero and ask what would happen if we left it out.",
        "",
        "CLICK 1 - hundreds: 1, with 2 hundreds renamed as 20 tens.",
        "CLICK 2 - tens: 4, with nothing left over.",
        "CLICK 3 - ones: 0, with 5 left over.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Without the zero the answer reads 14, which is ten times too small.",
    ],
)

FLUENCY_TURN = dict(
    title="Your turn: 527 divided by 4",
    icon_name="whiteboard",
    divisor="4",
    digits=["5", "2", "7"],
    quotient=["1", "3", "1"],
    steps=[
        dict(q=(0, "1"), rn=(1, "1"), flag="1 hundred becomes 10 tens",
             text="5 hundreds / 4 is 1 hundred, 1 hundred left over. Rename it as "
                  "10 tens: the tens now hold 12."),
        dict(q=(1, "3"),
             text="12 tens / 4 is 3 tens exactly. Nothing left over."),
        dict(q=(2, "1"), rem=(3, "3"),
             text="7 ones / 4 is 1 one, with 3 ones left over."),
    ],
    answer="527 divided by 4 = 131 r 3",
    check="Check: 4 x 131 = 524, and 524 + 3 = 527",
    note_lines=[
        "SAY:",
        "- Your turn in your fluency book. 527 shared into 4 groups.",
        "- Bracket first, then work left to right.",
        "",
        "DO:",
        "- 90 seconds. Walk the room and check the columns line up.",
        "",
        "CLICK 1 - hundreds, and the rename into the tens.",
        "CLICK 2 - tens, with nothing left over.",
        "CLICK 3 - ones, with the remainder.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- Students who rename again after the tens even though nothing was left.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency practice: your turn in your book",
    worked=dict(
        divisor="6",
        digits=["7", "3", "8"],
        quotient=["1", "2", "3"],
        renames={1: "1", 2: "1"},
        answer="738 divided by 6 = 123",
        hints=["7 hundreds / 6 is 1 hundred, 1 hundred left over.",
               "Rename it as 10 tens, so the tens hold 13. 13 / 6 is 2, 1 ten left.",
               "Rename that 1 ten as 10 ones, so the ones hold 18. 18 / 6 is 3."],
    ),
    questions=[
        ("693 / 3", "231"),
        ("584 / 4", "146"),
        ("836 / 8", "104 r 4"),
        ("915 / 7", "130 r 5"),
    ],
    note_lines=[
        "SAY:",
        "- Four in your fluency book. Each one is a little harder than the last.",
        "- Copy the set-out from the worked example on the left.",
        "",
        "DO:",
        "- 5 to 6 minutes. Circulate and check for the small renamed digits.",
        "",
        "CLICK 1 to 4 - the answers, one at a time, for tick and fix.",
        "",
        "WATCH FOR:",
        "- Questions 3 and 4 both need a zero in the answer. A two-digit answer",
        "  means the zero was dropped.",
    ],
)


# ======================================================================================
# Launch
# ======================================================================================

def launch(prs):
    def draw(sl):
        def habit_one():
            made = [V.panel(sl, 0.95, 2.25, 5.55, 3.05)]
            made.append(textbox(sl, 1.15, 2.42, 5.15, 0.45, "1.  ESTIMATE first",
                                size=24, bold=True, color=ORANGE))
            made.append(textbox(sl, 1.15, 2.92, 5.15, 0.40,
                                "Round the numbers and do the easy sum.", size=17,
                                color=CHALK))
            made += V.round_line(sl, 1.60, 4.05, 4.20, 300, 400, 386,
                                 note="386 rounds to 400")
            return made

        def habit_two():
            made = [V.panel(sl, 6.85, 2.25, 5.55, 3.05)]
            made.append(textbox(sl, 7.05, 2.42, 5.15, 0.45,
                                "2.  CHECK with the inverse", size=24, bold=True,
                                color=BLUE))
            made.append(textbox(sl, 7.05, 2.92, 5.15, 0.40,
                                "Undo your work to test it.", size=17, color=CHALK))
            made += V.check_row(sl, 7.10, 3.50, 5.05, "386 + 247 = 633", ok=True)
            made.append(textbox(sl, 7.10, 4.20, 5.05, 0.40, "so, undoing it...",
                                size=16, color=CHALK, align=PP_ALIGN.CENTER))
            made += V.check_row(sl, 7.10, 4.60, 5.05, "633 - 247 = 386", ok=True)
            return made

        return [
            capture(sl, habit_one),
            capture(sl, habit_two),
            capture(sl, lambda: V.rule_banner(
                sl, 0.95, 5.60, 11.45,
                "Good mathematicians estimate before, and check after.")),
        ]

    return built(prs, "Two habits of a good mathematician", "choral", draw, [
        "SAY:",
        "- We know lots of strategies now. Today we learn to choose and to check.",
        "- Habit one: estimate first, so you know roughly how big the answer is.",
        "- Habit two: check with the inverse - undo your work and see if you get",
        "  back to where you started.",
        "",
        "DO:",
        "- Ask: if a subtraction answer is bigger than the number we started with,",
        "  is that reasonable?",
        "",
        "CLICK 1 - habit one: estimate.",
        "CLICK 2 - habit two: check with the inverse.",
        "CLICK 3 - the big idea for today.",
        "",
        "TEACHER NOTES:",
        "Inverse means opposite. Addition and subtraction undo each other.",
    ], prompt="Two things good mathematicians always do. Neither of them is the sum.")


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_estimate(sl, cx, cy, cw, ch):
    textbox(sl, cx - 2.10, cy + 0.14, 4.20, 0.36, "386 rounds to 400", size=17,
            bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    V.round_line(sl, cx - 1.95, cy + 1.15, 3.90, 300, 400, 386,
                 note="past halfway, so round up", label_size=15)


def mini_inverse(sl, cx, cy, cw, ch):
    w = 3.80
    V.whole_bar(sl, cx - w / 2.0, cy + 0.30, w, "540", h=0.52, size=20)
    V.part_bars(sl, cx - w / 2.0, cy + 0.98, w, 360, 180, h=0.52, size=20)
    textbox(sl, cx - 2.10, cy + 1.66, 4.20, 0.34, "360 + 180 = 540", size=16,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 2.10, cy + 2.04, 4.20, 0.34, "540 - 180 = 360", size=16,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words we need before we start.",
    "- To estimate is to round the numbers and do a quick, easier sum.",
    "- Inverse means opposite. Adding and subtracting undo each other.",
    "",
    "DO:",
    "- Choral response on each word, twice.",
    "- Point to the number line, then to the bar, as you say each word.",
]


def vocab_estimate(prs):
    def example(sl, x, y):
        textbox(sl, x + 0.20, y, 5.10, 0.36, "386 + 247", size=22, bold=True,
                color=BLACK, align=PP_ALIGN.CENTER)
        V.estimate_row(sl, x + 0.55, y + 0.40, 5.10, [("386", "400"), ("247", "250")],
                       size=20, h=0.56, gap=0.12, box_w=1.40)
        textbox(sl, x + 0.20, y + 1.80, 5.10, 0.40, "about 400 + 250 = about 650",
                size=19, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.30, 5.10, 0.60, "386 + 247 = 700?", size=30,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.10, 5.10, 0.90,
                "A wild guess with no rounding. An estimate uses easier numbers, "
                "not no numbers.", size=18, color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Estimate",
        "Round the numbers to something easy, then do the quick sum in your head.",
        ["Round both, then add.", "About 650."],
        ["A guess with no rounding", "behind it."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Estimate. Say it with me.",
            "- To estimate, round each number to something easy, then do that sum.",
            "- An estimate is not a guess. There is real thinking behind it.",
            "- It tells us roughly how big the real answer should be.",
            "",
            "DO:",
            "- Ask for the rounded numbers as a choral response before the sum.",
            "",
            "WATCH FOR:",
            "- Students who work out the exact answer and then round that.",
        ])


def vocab_inverse(prs):
    def example(sl, x, y):
        V.whole_bar(sl, x + 0.35, y + 0.15, 4.60, "540", h=0.52, size=22)
        V.part_bars(sl, x + 0.35, y + 0.82, 4.60, 360, 180, h=0.52, size=22)
        V.fact_list(sl, x + 0.50, y + 1.50,
                    4.40, ["360 + 180 = 540", "540 - 180 = 360"], size=19,
                    color=GREEN, gap=0.38)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.30, 5.10, 0.60, "540 + 180 = 720", size=28,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.10, 5.10, 0.90,
                "That adds the whole to a part. The inverse adds the two PARTS "
                "to get back to the whole.", size=18, color=CHALK,
                align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Inverse",
        "The opposite operation. Adding and subtracting undo each other.",
        ["The two parts add back", "to the whole."],
        ["Adding the whole to a part", "does not undo anything."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Inverse. Say it with me.",
            "- Inverse means opposite. Addition and subtraction are inverses.",
            "- If I take 180 away from 540 and get 360, then 360 plus 180 must",
            "  bring me back to 540.",
            "",
            "DO:",
            "- Point to the whole, then the two parts, then read both facts.",
            "",
            "WATCH FOR:",
            "- Students who add the whole and a part. Send them back to the bar.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                step_row(sl, "Step 1",
                         "Round the first number. 386 is past halfway, so it rounds "
                         "to 400.", 2.20),
                V.round_line(sl, 1.20, 3.15, 4.10, 300, 400, 386,
                             note="386 rounds to 400"),
            )),
            capture(sl, lambda: (
                step_row(sl, "Step 2",
                         "Round the second number. 247 is close to 250.", 3.20),
                V.round_line(sl, 1.20, 5.05, 4.10, 200, 300, 247,
                             note="247 rounds to 250"),
            )),
            capture(sl, lambda: (
                step_row(sl, "Step 3",
                         "Now do the easy sum: 400 plus 250 is 650.", 4.20),
                V.answer_banner(sl, 5.90, 5.20, 6.55,
                                "Estimate: about 650", size=30),
            )),
            capture(sl, lambda: textbox(
                sl, 5.90, 6.10, 6.55, 0.45,
                "So the real answer should land near 650.", size=20, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)),
        ]

    return built(prs, "Watch me: estimate before you calculate", "teacher", draw, [
        "SAY:",
        "- Watch me. 386 plus 247. Before I calculate anything, I estimate.",
        "- 386 is past halfway to 400, so I round it to 400.",
        "- 247 is close to 250, so I round it to 250.",
        "- 400 plus 250 is 650. My real answer should land near 650.",
        "",
        "DO:",
        "- Trace the number line with a finger and find halfway each time.",
        "",
        "CLICK 1 - round 386.",
        "CLICK 2 - round 247.",
        "CLICK 3 - the estimate.",
        "CLICK 4 - what that estimate is for.",
        "",
        "TEACHER NOTES:",
        "The estimate does not have to be exact. It has to be quick and close.",
    ], prompt="386 + 247. Do not calculate yet. Estimate first.")


def i_do_2(prs):
    def draw(sl):
        V.alg_set_out(sl, 2.05, 2.20, HEADS, ["3", "8", "6"], ["2", "4", "7"], "+",
                      above={1: "1", 0: "1"}, answer=["6", "3", "3"], scale=0.80)
        return [
            capture(sl, lambda: step_row(
                sl, "Step 1",
                "Now calculate it properly with the written method: 386 + 247 = 633.",
                2.20)),
            capture(sl, lambda: (
                step_row(sl, "Step 2",
                         "First check: is 633 close to my estimate of 650? Yes.",
                         3.20),
                V.check_row(sl, 5.90, 4.10, 6.55,
                            "633 is near the estimate of 650", ok=True),
            )),
            capture(sl, lambda: (
                step_row(sl, "Step 3",
                         "Second check: undo it. 633 take away 247 should give me "
                         "386 back.", 4.90),
                V.check_row(sl, 5.90, 5.85, 6.55, "633 - 247 = 386", ok=True),
            )),
            capture(sl, lambda: V.rule_banner(
                sl, 0.95, 5.85, 4.65, "Two checks agree. I am confident.", size=18)),
        ]

    return built(prs, "Watch me: solve, then check it two ways", "teacher", draw, [
        "SAY:",
        "- Now I calculate. 386 plus 247 is 633.",
        "- First check: my estimate was about 650, and 633 is close. Good.",
        "- Second check: I undo it. 633 take away 247 gives me back 386.",
        "- Two different checks agree, so I am confident.",
        "",
        "DO:",
        "- Model both checks in your book, not just in your head.",
        "",
        "CLICK 1 - the calculation.",
        "CLICK 2 - the estimate check.",
        "CLICK 3 - the inverse check.",
        "CLICK 4 - why two checks matter.",
        "",
        "WATCH FOR:",
        "- Students who skip checking because they feel sure. Sure is not checked.",
    ], prompt="The estimate said about 650. Now solve it, and check it two ways.")


# ======================================================================================
# Hinge 1 + re-teach
# ======================================================================================

def hinge_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                textbox(sl, 1.20, 2.20, 4.60, 0.40, "Round 524", size=22, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER),
                V.round_line(sl, 1.20, 3.15, 4.60, 500, 600, 524,
                             note="524 rounds to 500"),
            )),
            capture(sl, lambda: (
                textbox(sl, 7.20, 2.20, 4.60, 0.40, "Round 297", size=22, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER),
                V.round_line(sl, 7.20, 3.15, 4.60, 200, 300, 297,
                             note="297 rounds to 300"),
            )),
            capture(sl, lambda: (
                textbox(sl, 0.95, 4.50, 11.45, 0.36,
                        "The real answer is 227 - close to 200, so it is reasonable.",
                        size=19, color=BLACK, align=PP_ALIGN.CENTER),
                V.answer_banner(sl, 2.20, 4.92, 8.95,
                                "About 500 - 300 = about 200", size=28, h=0.60),
            )),
        ]

    return hinge(
        prs,
        "Estimate first: 524 - 297",
        "Round both numbers to the nearest hundred, then subtract the easy numbers.",
        draw,
        "Rounding 297 down to 200 because it starts with a 2",
        "Students look at the first digit instead of finding halfway. 297 sits almost "
        "at the top of the 200s, so it rounds up to 300. Rounding it down turns the "
        "estimate into 300, which is nowhere near the real answer of 227. Send them "
        "to the number line and ask where halfway is.",
        [
            "SAY:",
            "- Whiteboards. Estimate 524 take away 297.",
            "- Round both numbers to the nearest hundred first.",
            "",
            "DO:",
            "- Say: show me your estimate on three, two, one. Scan before clicking.",
            "",
            "CLICK 1 - 524 on the number line: closer to 500.",
            "CLICK 2 - 297 on the number line: closer to 300.",
            "CLICK 3 - the estimate, and how close the real answer is.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more estimate near 200.",
            "PIVOT if boards show 300 - they rounded 297 the wrong way - use the",
            "optional re-teach slide that follows, then re-check with 412 and 388.",
        ])


def reteach_1(prs):
    def draw(sl):
        V.round_line(sl, 2.00, 3.40, 9.00, 200, 300, 297,
                     note="297 is past halfway, so it rounds UP to 300",
                     label_size=22)
        textbox(sl, 2.00, 2.35, 9.00, 0.45,
                "Halfway between 200 and 300 is 250.", size=22, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        V.rule_banner(sl, 2.00, 4.80, 9.00,
                      "Past halfway, round up. Before halfway, round down.")
        textbox(sl, 2.00, 5.60, 9.00, 0.45,
                "Find halfway first, every time. Do not just look at the first digit.",
                size=20, color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 6.35, 11.40, 0.45,
                "Re-check together: round 412, then round 388.", size=21, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "Rounding on a number line",
                   "Put the number on the line and ask: which end is it closer to?",
                   draw, [
                       "SAY:",
                       "- Let us put 297 on a number line between 200 and 300.",
                       "- Halfway is 250. Where does 297 sit? Well past halfway.",
                       "- So 297 rounds up to 300.",
                       "",
                       "DO:",
                       "- Mark halfway first, then the number, then decide.",
                       "- Re-check with 412 and 388 before moving on.",
                   ])


# ======================================================================================
# We Do
# ======================================================================================

def we_do(prs):
    def draw(sl):
        return [
            capture(sl, lambda: (
                V.estimate_row(sl, 1.20, 2.30, 5.25, [("612", "600"), ("145", "100")]),
                textbox(sl, 7.00, 2.35, 5.40, 1.20,
                        "So the answer should be near 500. 567 already looks too "
                        "big.", size=21, color=BLACK),
            )),
            capture(sl, lambda: V.check_row(
                sl, 1.20, 4.15, 11.10,
                "Inverse check: 567 + 145 = 712, not 612", ok=False)),
            capture(sl, lambda: V.check_row(
                sl, 1.20, 5.00, 11.10,
                "The correct answer: 612 - 145 = 467.  Check: 467 + 145 = 612",
                ok=True)),
            capture(sl, lambda: V.rule_banner(
                sl, 1.20, 5.90, 11.10,
                "The estimate says roughly. The inverse says exactly.")),
        ]

    return built(prs, "Together: is 612 - 145 = 567 reasonable?", "whiteboard", draw, [
        "SAY:",
        "- A student says 612 take away 145 is 567. Let us test it together.",
        "- First, estimate. Round both numbers to the nearest hundred.",
        "- About 600 take away about 100 is about 500. So 567 looks too big.",
        "- Now the inverse. If 567 is right, then 567 plus 145 must give 612.",
        "- It gives 712. So the answer is wrong.",
        "",
        "DO:",
        "- 2 minutes of partner talk on the estimate before the first click.",
        "- Work the inverse check together on the board.",
        "",
        "CLICK 1 - the estimate.",
        "CLICK 2 - the inverse check fails.",
        "CLICK 3 - the correct answer, and its inverse check.",
        "CLICK 4 - what each check is for.",
        "",
        "WATCH FOR:",
        "- Pairs who say it looks fine. Ask them what the inverse check gives.",
    ], prompt="With your partner: estimate first, then check with the inverse.",
        extra_icons=("turntalk",))


# ======================================================================================
# Hinge 2 + re-teach
# ======================================================================================

def hinge_2(prs):
    def draw(sl):
        V.option_card(sl, 1.20, 2.15, 5.20, 0.95, "A")
        textbox(sl, 1.95, 2.15, 4.35, 0.95, "360 + 180 = 540", size=26, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
        V.option_card(sl, 6.90, 2.15, 5.20, 0.95, "B")
        textbox(sl, 7.65, 2.15, 4.35, 0.95, "540 + 180 = 720", size=26, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: (
                V.whole_bar(sl, 3.60, 3.35, 6.20, "540", h=0.50, size=22,
                            label="the whole"),
                V.part_bars(sl, 3.60, 3.97, 6.20, 360, 180, h=0.50, size=22,
                            a_label="one part", b_label="the other part"),
            )),
            capture(sl, lambda: (
                icon(sl, "tick", 0.20, 2.25, 0.72),
                icon(sl, "cross", 12.25, 2.25, 0.72),
                V.answer_banner(sl, 2.20, 4.90, 8.95,
                                "A - the two parts add back to the whole", size=26,
                                h=0.55),
            )),
        ]

    return hinge(
        prs,
        "Which fact checks 540 - 180 = 360?",
        "Hold up A or B on three. Think about the whole and the two parts.",
        draw,
        "Choosing B because it also uses all three numbers",
        "Option B looks right because 540, 180 and 360 all appear somewhere. But B "
        "adds the WHOLE to a part, which lands past the whole at 720. The inverse of "
        "a subtraction adds the two PARTS. Send students to the bar model: point to "
        "the whole, then to the two pieces that make it.",
        [
            "SAY:",
            "- Finger vote. Which fact checks 540 take away 180 is 360?",
            "- A is 360 plus 180 equals 540. B is 540 plus 180 equals 720.",
            "",
            "DO:",
            "- Hold up A or B on three, two, one. Scan the room before you click.",
            "",
            "CLICK 1 - the bar model: one whole, two parts.",
            "CLICK 2 - the answer, A.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose A.",
            "PIVOT if a group chooses B - use the optional re-teach slide that",
            "follows, then re-check with whole 700, parts 250 and 450.",
        ],
        icon_name="thumb")


def reteach_2(prs):
    def draw(sl):
        V.whole_bar(sl, 5.20, 2.45, 6.80, "540", h=0.62, label="the whole")
        V.part_bars(sl, 5.20, 3.25, 6.80, 360, 180, a_label="one part",
                    b_label="the other part")
        V.fact_list(sl, 0.95, 2.45, 4.00,
                    ["360 + 180 = 540", "180 + 360 = 540", "540 - 180 = 360",
                     "540 - 360 = 180"], size=23, gap=0.50)
        V.rule_banner(sl, 0.95, 4.90, 11.40,
                      "One whole and two parts make a family of four facts.")
        textbox(sl, 0.95, 5.70, 11.40, 0.45,
                "Any of the adds can check any of the subtracts.", size=20,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 0.95, 6.35, 11.40, 0.45,
                "Re-check together: whole 700, parts 250 and 450.", size=21,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return reteach(prs, "One bar, four facts",
                   "One whole and two parts give you four different number facts.",
                   draw, [
                       "SAY:",
                       "- Here is one whole, 540, and its two parts, 360 and 180.",
                       "- From that one bar I can write four facts. Read them with me.",
                       "- Two adds and two subtracts, all from the same three numbers.",
                       "- That is why an addition can check a subtraction.",
                       "",
                       "DO:",
                       "- Point to the bar as you read each fact.",
                       "- Build the family for whole 700, parts 250 and 450 together.",
                   ])


# ======================================================================================
# You Do
# ======================================================================================

def you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.40, "Estimate, solve, check: 386 + 247",
            size=18, bold=True, color=BLACK)
    textbox(sl, x + 0.25, y + 0.42, 4.45, 0.34,
            "1.  Estimate: 400 + 250 = about 650", size=15, bold=True, color=RED)
    V.alg_set_out(sl, x + 1.83, y + 0.86, HEADS, ["3", "8", "6"], ["2", "4", "7"],
                  "+", above={1: "1", 0: "1"}, answer=["6", "3", "3"], scale=0.52)
    V.answer_banner(sl, x + 0.25, y + 2.72, 4.45, "2.  386 + 247 = 633", size=20,
                    h=0.55)
    textbox(sl, x + 0.25, y + 3.36, 4.45, 0.34,
            "3.  Check: 633 - 247 = 386", size=16, bold=True, color=BLUE,
            align=PP_ALIGN.CENTER)


YOU_DO = dict(
    you_do_title="Your turn: estimate, solve, check",
    you_do_steps=["First: estimate by rounding.",
                  "Next: choose a strategy and solve.",
                  "Then: check with the inverse."],
    you_do_columns=[
        ("mild", "Mild", ["Round to 100s", "236 + 141", "375 - 142"],
         "Enabling Scaffold - the rounding is started for you."),
        ("warm", "Warm", ["357 + 286", "603 - 248", "Word problem"],
         "Practice Sheet - the core set for today."),
        ("spicy", "Spicy", ["Best strategy?", "Justify it", "Spot the error"],
         "Extension - choose, justify and explain."),
    ],
    you_do_callout="Estimate before. Check after. Every time.",
    you_do_worked=you_do_worked,
    you_do_notes=[
        "SAY:",
        "- Your turn on your own sheet. Start on the colour I gave you.",
        "- Three steps every question: estimate, solve, check.",
        "- Copy the set-out from the worked example on the left.",
        "",
        "DO:",
        "- Hand out the sheets. Circulate and ask: is your answer close to your",
        "  estimate? Does the inverse check work?",
        "- Cold call two students to explain one check each.",
        "",
        "WATCH FOR:",
        "- Students who write the estimate after they calculate. The estimate has",
        "  to come first, or it is not protecting anything.",
    ],
)


SESSION_5 = dict(
    session=SESSION,
    lesson_label="Lesson 5",
    topic="Number: Choosing a Strategy and Checking",
    header_notes=[
        "SAY:",
        "- We have a lot of strategies now. Today we learn to choose, and to check.",
        "- Estimate before you start, and use the inverse to test your answer.",
        "",
        "TEACHER NOTES:",
        "Week 6 Session 5. Consolidation: estimation, the inverse check, and fact",
        "families. No new written method today.",
    ],
    review_focus="Money: Estimating to Check",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Estimating with money.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval, and it sets up the estimating we do all lesson.",
    ],
    reviews=[dr_model, dr_turn],
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Rounding and Opposites",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your whiteboard.",
        "",
        "DO:",
        "- Have the number line poster visible if your room has one.",
    ],
    launch=launch,
    intention="We are learning to estimate an answer, check it with the inverse, "
              "and choose an efficient strategy.",
    criteria=["I can round a number to the nearest hundred.",
              "I can estimate an answer and say whether a result is reasonable.",
              "I can check an answer with the inverse operation."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three.",
        "",
        "TEACHER NOTES:",
        "The first criterion is reachable for everyone. The third is today's",
        "threshold and is what the exit ticket assesses.",
    ],
    word_a="Estimate",
    word_b="Inverse",
    mini_a=mini_estimate,
    mini_b=mini_inverse,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_estimate,
    vocab_b=vocab_inverse,
    explore_title="Choosing a Strategy and Checking",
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
    exit_prompt="Both on your whiteboard. Estimate first, then solve, then check "
                "with the inverse.",
    exit_questions=("408 + 295", "731 - 256"),
    exit_blanks=["Estimate: ____", "Answer: ____", "Inverse check: ____"],
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Three things for each question: estimate, answer, check.",
        "",
        "DO:",
        "- 4 minutes, silent and independent.",
        "- Walk the room and photograph the boards, or have students hold them up.",
        "",
        "TEACHER NOTES:",
        "Answers: 408 + 295 = 703 (estimate about 400 + 300 = 700).",
        "731 - 256 = 475 (check: 475 + 256 = 731).",
        "",
        "WATCH FOR:",
        "- Boards with an answer but no estimate. That is the habit to build next.",
    ],
    reflect_criteria=["I can round a number to the nearest hundred.",
                      "I can estimate an answer and say whether a result is "
                      "reasonable.",
                      "I can check an answer with the inverse operation."],
    reflect_question="Turn and talk: name two different ways to check an answer.",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Now turn and tell your partner two ways to check an answer.",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Take two partner answers before you finish.",
    ],
    **YOU_DO
)
