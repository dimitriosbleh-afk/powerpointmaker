"""
EXAMPLE WEEK Session 2 - Chance Experiments.

The delivered Week 9 Session 2 (`_cd_s2`) with the new rules applied:
subtraction fluency (Session 2 is always subtraction) and one Your Turn slide.
"""

from _catch_lib import BLACK, CHALK, GREEN, textbox
from _catch_frames import you_do_one_slide
import _cd_vis as CD
import _cd_s2 as BASE
from _cdx_common import organiser, swap_lines


# ======================================================================================
# Number Fluency - subtraction, 3 digits with renaming
# ======================================================================================

FLUENCY_FOCUS = "Subtraction"

FLUENCY_MODEL = dict(
    title="I Do: 532 - 268",
    icon_name="teacher",
    headers=["H", "T", "O"],
    top=["5", "3", "2"],
    bottom=["2", "6", "8"],
    steps=[
        {"ring": 2, "above": {1: "2", 2: "12"}, "strike": [1, 2], "ans": (2, "4"),
         "text": "Ones: 2 take away 8? Not enough. Rename 1 ten as 10 ones. "
                 "12 - 8 = 4."},
        {"ring": 1, "above": {1: (1, "12"), 0: "4"}, "strike": [0],
         "astrike": [(1, 0)], "ans": (1, "6"),
         "text": "Tens: 2 take away 6? Rename 1 hundred as 10 tens. 12 - 6 = 6."},
        {"ring": 0, "ans": (0, "2"),
         "text": "Hundreds: 4 - 2 = 2.",
         "flag": "1 ten = 10 ones.  1 hundred = 10 tens."},
    ],
    answer="532 - 268 = 264",
    check="Check: 264 + 268 = 532.",
    note_lines=[
        "SAY:",
        "- Watch how I set this out. Hundreds, tens and ones, lined up.",
        "- Ones first. 2 take away 8? Not enough ones.",
        "- I rename 1 ten as 10 ones. 3 tens become 2 tens, 2 ones become 12.",
        "- 12 take away 8 is 4.",
        "- Tens: 2 take away 6? Not enough. I rename 1 hundred as 10 tens.",
        "  12 tens take away 6 tens is 6 tens.",
        "",
        "DO:",
        "- Point to the column heading each time you move left.",
        "",
        "CLICK 1 - the ones, renaming a ten.",
        "CLICK 2 - the tens, renaming a hundred.",
        "CLICK 3 - the hundreds.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, not borrow. The digit does not move - it changes unit.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 645 - 278",
    icon_name="whiteboard",
    headers=["H", "T", "O"],
    top=["6", "4", "5"],
    bottom=["2", "7", "8"],
    steps=[
        {"ring": 2, "above": {1: "3", 2: "15"}, "strike": [1, 2], "ans": (2, "7"),
         "text": "Rename 1 ten as 10 ones. 15 - 8 = 7."},
        {"ring": 1, "above": {1: (1, "13"), 0: "5"}, "strike": [0],
         "astrike": [(1, 0)], "ans": (1, "6"),
         "text": "Rename 1 hundred as 10 tens. 13 - 7 = 6."},
        {"ring": 0, "ans": (0, "3"), "text": "5 - 2 = 3 hundreds."},
    ],
    answer="645 - 278 = 367",
    check="Check: 367 + 278 = 645.",
    note_lines=[
        "SAY:",
        "- Your turn. Set it out on your whiteboard the same way I did.",
        "- Ones first. Show every rename above the column.",
        "- Write it... chin it... show me.",
        "",
        "DO:",
        "- 90 seconds, then scan the boards before you click.",
        "",
        "CLICK 1 - the ones and the rename.",
        "CLICK 2 - the tens and the rename.",
        "CLICK 3 - the hundreds.",
        "CLICK 4 - the answer and the check.",
        "",
        "WATCH FOR:",
        "- 8 - 5 = 3 in the ones: taking the smaller from the bigger. Ask: which",
        "  number is on top?",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Subtraction with Renaming",
    worked=dict(
        headers=["H", "T", "O"],
        top=["4", "6", "3"],
        bottom=["1", "2", "8"],
        answer=["3", "3", "5"],
        above={1: "5", 2: "13"},
        strikes=(1, 2),
        caption="463 - 128 = 335",
        hints=[
            "Ones: 3 take away 8? Rename 1 ten as 10 ones.",
            "13 - 8 = 5. Then the tens: 5 - 2 = 3.",
            "Check by adding: 335 + 128 = 463.",
        ],
    ),
    questions=[
        ("58 - 24", "34"),
        ("62 - 27", "35"),
        ("382 - 147", "235"),
        ("451 - 136", "315"),
        ("523 - 178", "345"),
        ("704 - 358", "346"),
    ],
    note_lines=[
        "SAY:",
        "- Fluency books. Six questions, each one a little harder.",
        "- Copy the set-out from the worked example on the left.",
        "- Number 1 has no renaming. Everyone can start there.",
        "",
        "DO:",
        "- 5 minutes. Questions 1 to 4 for everyone; 5 and 6 for early finishers.",
        "- Reveal the answers one at a time and mark.",
        "",
        "CLICK 1 to 6 - the answers, one at a time.",
        "",
        "TEACHER NOTES:",
        "Q6 has a zero in the tens: rename 1 hundred as 10 tens first, then 1",
        "ten as 10 ones (6 hundreds, 9 tens, 14 ones).",
    ],
)


# ======================================================================================
# Your Turn - one slide
# ======================================================================================

def _worked(sl, x, y, w, h):
    CD.grid_table(sl, x + 0.02, y + 0.06, [0.70, 0.58, 0.62, 0.74],
                  [["Spin", "red", "blue", "green"], ["Times", "6", "3", "1"]],
                  row_h=0.36, size=12, head_fill=CHALK)
    textbox(sl, x + 2.80, y, w - 2.80, 0.90,
            ["6 + 3 + 1 = 10", "Most: red", "Next? Not for sure."],
            size=13, bold=True, color=GREEN)


def _spins(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.34, "Spins:  R B R G R B R G R R", size=16, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.30, "R = red, B = blue, G = green", size=12,
            color=CHALK)


def _dice_table(sl, x, y, w, h):
    CD.grid_table(sl, x + 0.02, y, [0.80] + [0.52] * 6,
                  [["Face", "1", "2", "3", "4", "5", "6"],
                   ["Times", "4", "6", "5", "3", "7", "5"]],
                  row_h=0.30, size=13, head_fill=CHALK)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Enabler: rule up a tally table - outcome, tally, frequency.",
    "- Core: read the dice table. Explain with I know ... because ...",
    "",
    "DO:",
    "- 11 minutes. Circulate: start with the students who chose A in Hinge 2.",
    "- Enabling Scaffold: tally table drawn. Core Worksheet: the dice table",
    "  and a tally table to fill.",
    "- Point back to the Our Week slide: what did we get?",
    "- Feedback names the step: You checked your total against the number",
    "  of spins - that is how you knew none were missed.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 6 red  (b) 2 blue, 2 green  (c) 10 spins - it matches.",
    "Core: (d) 4 + 6 + 5 + 3 + 7 + 5 = 30  (e) 5 came up most (7 times); no -",
    "each face has the same chance, results just vary  (f) dependent.",
    "Extension: (g) probably red - 120 out of 200 is more than half.  (h) about",
    "20 - 1 is on 2 of the 6 faces, 1 in 3, and 60 is 3 lots of 20.",
    "Level 5 VC2M5P02.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (e) answered yes, 5 is hot. Ask: did the dice change?",
]


def you_do(prs):
    return you_do_one_slide(
        prs, "Your Turn: Record and Explain",
        "First, tally each result.   Next, count the frequency.   "
        "Then, answer with a reason.",
        enabler=dict(label="Enabler", draw=_spins, draw_h=0.66, q_size=16,
                     a_size=15, questions=[
                         ("How many red?", "6 red"),
                         ("How many blue? How many green?", "2 blue, 2 green"),
                         ("Total spins? Does it match the list?",
                          "10 spins: it matches"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.32, draw=_dice_table,
                  draw_h=0.64, q_size=15, a_size=15, questions=[
                      ("Dice table: how many rolls in total?", "30 rolls"),
                      ("Which face came up most? More likely next roll?",
                       "5 (7 times). No: same chance."),
                      ("Take a lolly, eat it, take another. Independent or "
                       "dependent?", "dependent: 1 less lolly"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("A hidden spinner: red 120, blue 80 of 200 spins. Which colour "
             "probably has more space?", "probably red: more than half"),
            ("A dice has faces 1, 1, 2, 3, 4, 5. Roll it 60 times. About how many "
             "1s?", "about 20: 2 of 6 faces"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


HEADER_NOTES = swap_lines(
    swap_lines(BASE.SESSION_2["header_notes"],
               ["Term 4 Week 9, Session 2 of 4. The frequency table here becomes the"],
               ["Term 4 Week 9, Session 2 of 5 (example week). The table here becomes the"]),
    ["Turn to Parts 1 and 2."], ["Turn to the Enabler and Core."])

SESSION_2 = dict(
    BASE.SESSION_2,
    header_notes=HEADER_NOTES,
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch=lambda prs: (BASE.launch(prs), organiser(prs, 2)),
    you_do_1=you_do,
    you_do_2=None,
)
