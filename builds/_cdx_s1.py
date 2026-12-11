"""
EXAMPLE WEEK Session 1 - How Likely Is It?

The delivered Week 9 Session 1 (`_cd_s1`) with the new rules applied:
addition fluency (Session 1 is always addition) and one Your Turn slide.
Everything else is the delivered lesson.
"""

from pptx.enum.text import PP_ALIGN

from _catch_lib import BLACK, BLUE, CHALK, GREEN, textbox
from _catch_frames import you_do_one_slide
import _cd_vis as CD
import _cd_s1 as BASE
from _cdx_common import organiser, swap_lines


# ======================================================================================
# Number Fluency - addition, 3 digits with renaming
# ======================================================================================

FLUENCY_FOCUS = "Addition"

FLUENCY_MODEL = dict(
    title="I Do: 358 + 274",
    icon_name="teacher",
    headers=["H", "T", "O"],
    top=["3", "5", "8"],
    bottom=["2", "7", "4"],
    steps=[
        {"ring": 2, "ans": (2, "2"), "above": {1: "1"},
         "text": "Ones first. 8 + 4 = 12 ones. Rename 10 ones as 1 ten. Write 2."},
        {"ring": 1, "ans": (1, "3"), "above": {0: "1"},
         "text": "Tens. 5 + 7 + 1 = 13 tens. Rename 10 tens as 1 hundred. Write 3."},
        {"ring": 0, "ans": (0, "6"),
         "text": "Hundreds. 3 + 2 + 1 = 6 hundreds.",
         "flag": "10 ones = 1 ten.  10 tens = 1 hundred."},
    ],
    answer="358 + 274 = 632",
    check="Check: 632 - 274 = 358.",
    note_lines=[
        "SAY:",
        "- Watch how I set this out. Hundreds, tens and ones, lined up.",
        "- Ones first. 8 and 4 is 12 ones. That is 1 ten and 2 ones.",
        "- I rename 10 ones as 1 ten and write the 1 at the top of the tens.",
        "- Tens: 5 and 7 is 12, and the renamed ten makes 13 tens.",
        "- 10 tens become 1 hundred. I write 3 and put 1 at the top of the",
        "  hundreds.",
        "",
        "DO:",
        "- Point to each column heading as you move left.",
        "",
        "CLICK 1 - the ones, and the rename into the tens.",
        "CLICK 2 - the tens, and the rename into the hundreds.",
        "CLICK 3 - the hundreds.",
        "CLICK 4 - the answer and the check.",
        "",
        "TEACHER NOTES:",
        "Say rename, not carry. The 1 above the tens is 1 ten, not 1.",
    ],
)

FLUENCY_TURN = dict(
    title="Your Turn: 467 + 285",
    icon_name="whiteboard",
    headers=["H", "T", "O"],
    top=["4", "6", "7"],
    bottom=["2", "8", "5"],
    steps=[
        {"ring": 2, "ans": (2, "2"), "above": {1: "1"},
         "text": "7 + 5 = 12 ones. Rename 10 ones as 1 ten."},
        {"ring": 1, "ans": (1, "5"), "above": {0: "1"},
         "text": "6 + 8 + 1 = 15 tens. Rename 10 tens as 1 hundred."},
        {"ring": 0, "ans": (0, "7"), "text": "4 + 2 + 1 = 7 hundreds."},
    ],
    answer="467 + 285 = 752",
    check="Check: 752 - 285 = 467.",
    note_lines=[
        "SAY:",
        "- Your turn. Set it out on your whiteboard the same way I did.",
        "- Ones first. Show every rename at the top of the next column.",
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
        "- 7 hundreds written as 6: the renamed hundred was not added.",
    ],
)

FLUENCY_PRACTICE = dict(
    title="Fluency Practice: Addition with Renaming",
    worked=dict(
        headers=["H", "T", "O"],
        top=["2", "4", "6"],
        bottom=["1", "3", "8"],
        answer=["3", "8", "4"],
        above={1: "1"},
        caption="246 + 138 = 384",
        hints=[
            "Ones first: 6 + 8 = 14. Rename 10 ones as 1 ten.",
            "Add the renamed ten into the tens.",
            "Check by taking away: 384 - 138 = 246.",
        ],
    ),
    questions=[
        ("34 + 25", "59"),
        ("47 + 36", "83"),
        ("325 + 148", "473"),
        ("263 + 184", "447"),
        ("476 + 259", "735"),
        ("587 + 365", "952"),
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
        "Q2 and Q3 rename the ones, Q4 renames the tens, Q5 and Q6 rename both.",
    ],
)


# ======================================================================================
# Your Turn - one slide
# ======================================================================================

def _worked(sl, x, y, w, h):
    CD.spinner(sl, x + 0.50, y + 0.48, 0.44, ["red", "red", "red", "blue"],
               labels=False)
    textbox(sl, x + 1.10, y + 0.0, w - 1.10, 0.32, "Land on red?", size=15,
            bold=True, color=BLACK)
    textbox(sl, x + 1.10, y + 0.32, w - 1.10, 0.32,
            "It can happen: 3 of 4 parts.", size=14, bold=True, color=CHALK)
    textbox(sl, x + 1.10, y + 0.64, w - 1.10, 0.32,
            "More than half, so: likely", size=15, bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Every answer needs a chance word and a reason: I know it is ...",
    "  because ...",
    "- The Core worked example shows the set-out: can it happen, then more or",
    "  less than half.",
    "",
    "DO:",
    "- 14 minutes. Circulate: start with the students who chose A in Hinge 1.",
    "- Enabling Scaffold: sorting table and chance line drawn. Core Worksheet:",
    "  the Core questions with the bags drawn.",
    "- Point back to the Our Week slide: what could happen? how likely is it?",
    "- Feedback names the step: You checked if it can happen first - that",
    "  is why you knew it was unlikely, not impossible.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) will happen  (b) won't happen  (c) might happen - unlikely,",
    "1 face of 6.",
    "Core: (d) unlikely, 2 of 10  (e) certain  (f) B, A, C.",
    "Extension: (g) red; not equally likely - red is half.  (h) a red card -",
    "26 of 52 cards are red, only 13 are hearts (hearts are red too).",
    "Level 5 VC2M5P01.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (d) written as impossible. Ask: are there any blue balls in the bag?",
]


def you_do(prs):
    return you_do_one_slide(
        prs, "Your Turn: How Likely?",
        "First, ask: can it happen?   Next, is it more or less than half?   "
        "Then, write the chance word and why.",
        enabler=dict(label="Enabler", q_size=16, a_size=15, questions=[
            ("Tomorrow will come after today. Will, might or won't happen?",
             "will happen"),
            ("A pig will fly to school.", "won't happen"),
            ("Roll a dice. Get a 6? Is it likely or unlikely?",
             "might happen: unlikely"),
        ]),
        core=dict(label="Core", worked=_worked, ex_h=1.40, q_size=16, a_size=15,
                  questions=[
                      ("Bag: 8 red, 2 blue. Pick blue?", "unlikely: only 2 of 10"),
                      ("Roll a dice. Get 1, 2, 3, 4, 5 or 6?",
                       "certain: every face"),
                      ("Order for red, least likely first. Bag A: 2 of 10 red. "
                       "Bag B: 0 of 10. Bag C: 9 of 10.", "B, A, C"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Spinner: half red, a quarter blue, a quarter green. Most likely? "
             "Equally likely?", "red; no - red is half"),
            ("One card from a full pack. Is a red card or a heart more likely? "
             "Prove it.", "red: 26 of 52, hearts 13"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


HEADER_NOTES = swap_lines(
    swap_lines(BASE.SESSION_1["header_notes"],
               ["Term 4 Week 9, Session 1 of 4. The chance words carry into the chance",
                "experiments of Session 2 and the class investigation of Session 4."],
               ["Term 4 Week 9, Session 1 of 5 (example week). The chance words carry",
                "into Session 2's experiments and Session 5's fete day problems."]),
    ["and keep Your Turn to Parts 1 and 2."],
    ["and keep Your Turn to the Enabler and Core."])

SESSION_1 = dict(
    BASE.SESSION_1,
    header_notes=HEADER_NOTES,
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch=lambda prs: (BASE.launch(prs), organiser(prs, 1)),
    you_do_1=you_do,
    you_do_2=None,
)
