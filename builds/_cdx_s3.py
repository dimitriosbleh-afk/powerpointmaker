"""
EXAMPLE WEEK Session 3 - Show the Data.

The delivered Week 9 Session 3 (`_cd_s3`) with the new rules applied:
multiplication fluency (Session 3 is always multiplication - the delivered
2-digit x 1-digit trio from `_cd_s1`) and one Your Turn slide. This session
also gets a Reading Prompt: the vote data and pictograph its questions use.
"""

from _catch_lib import BLACK, GREEN, textbox
from _catch_frames import you_do_one_slide
import _cd_vis as CD
import _cd_s1
import _cd_s3 as BASE
from _cdx_common import organiser, swap_lines


# ======================================================================================
# Number Fluency - multiplication (the delivered trio, notes made week-neutral)
# ======================================================================================

FLUENCY_FOCUS = "Multiplication"
FLUENCY_MODEL = _cd_s1.FLUENCY_MODEL
FLUENCY_TURN = _cd_s1.FLUENCY_TURN
FLUENCY_PRACTICE = dict(
    _cd_s1.FLUENCY_PRACTICE,
    note_lines=swap_lines(
        _cd_s1.FLUENCY_PRACTICE["note_lines"],
        ["Q1 has no rename (a confidence start). Q6 previews tomorrow: 34 x 20 is",
         "34 x 2 x 10, so the magic zero holds the ones place."],
        ["Q1 has no rename (a confidence start). Q6 is times 20: 34 x 20 is",
         "34 x 2 x 10, so the magic zero holds the ones place."]))


# ======================================================================================
# Your Turn - one slide
# ======================================================================================

def _worked(sl, x, y, w, h):
    CD.column_graph(sl, x + 0.10, y - 0.06, 2.50, 1.10, ["A", "B"], [6, 4], 6, 2,
                    y_label=None, size=9)
    textbox(sl, x + 2.70, y, w - 2.70, 1.00,
            ["1. Title and labels.", "2. Even scale: 0, 2, 4, 6.",
             "3. Draw each column."], size=13, bold=True, color=GREEN)


def _pets(sl, x, y, w, h):
    CD.pictograph(sl, x, y, ["dogs", "cats", "fish"], [5, 3, 2], 1, label_w=0.85,
                  d=0.30, gap=0.07, row_h=0.38, size=13, key_text="1 pet")


def _votes(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Favourite colour:  red 6,  blue 9,  green 4,  "
            "yellow 7", size=14, bold=True, color=BLACK)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- Core: rule up your column graph like the worked example. Title and",
    "  labels first, then the scale.",
    "- Read the key before you count.",
    "",
    "DO:",
    "- 10 minutes. Circulate: start with the students who chose A or D in",
    "  Hinge 2.",
    "- Enabling Scaffold: pictures and axes drawn. Core Worksheet: axes and",
    "  a pictograph drawn. Reading Prompt: the vote data and pictograph.",
    "- Point back to the Our Week slide: how can we show it?",
    "- Feedback names the step: You read the key first - that is why your",
    "  count went up in 2s.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 5 dogs  (b) 2 more  (c) 10 pets.",
    "Core: (d) 4 columns, scale 0 to 10 by 2s, title and labels  (e) 9 - 6 =",
    "3 more  (f) 5 players.",
    "Extension: (g) two modes, cat and bird (9 each); then cat alone (11)",
    "(h) mode 4 - it came",
    "up 4 times. Level 5 VC2M5ST01.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (d) scales that jump unevenly (0, 2, 5, 10). Ask: does each line go up",
    "  by the same amount?",
]


def you_do(prs):
    return you_do_one_slide(
        prs, "Your Turn: Show and Read Data",
        "First, read the title and the key.   Next, choose an even scale.   "
        "Then, draw or count and answer.",
        enabler=dict(label="Enabler", draw=_pets, draw_h=1.72, q_size=16,
                     a_size=15, questions=[
                         ("How many dogs?", "5 dogs"),
                         ("How many more dogs than cats?", "2 more"),
                         ("How many pets in all?", "10 pets"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.42, draw=_votes,
                  draw_h=0.36, q_size=16, a_size=15, questions=[
                      ("Draw a column graph of the votes. Use a scale of 2.",
                       "title, labels, 4 columns, 0 to 10"),
                      ("How many more chose blue than red?", "9 - 6 = 3 more"),
                      ("Key: 1 picture = 2. Netball has 2 and a half pictures. "
                       "How many players?", "5 players"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Pets: dog 6, cat 9, fish 4, bird 9. Mode? Then 2 more pick cat. "
             "Mode now?", "cat and bird; then cat"),
            ("Ratings: 4, 5, 3, 4, 4, 5, 2, 4, 5. Make a table. What is the mode?",
             "4 (came up 4 times)"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


HEADER_NOTES = swap_lines(
    swap_lines(BASE.SESSION_3["header_notes"],
               ["Term 4 Week 9, Session 3 of 4. The many-to-one pictograph is the"],
               ["Term 4 Week 9, Session 3 of 5 (example week). The pictograph is the"]),
    ["Turn to Parts 1 and 3."], ["Turn to the Enabler and Core."])

SESSION_3 = dict(
    BASE.SESSION_3,
    header_notes=HEADER_NOTES,
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch=lambda prs: (BASE.launch(prs), organiser(prs, 3)),
    you_do_1=you_do,
    you_do_2=None,
)
