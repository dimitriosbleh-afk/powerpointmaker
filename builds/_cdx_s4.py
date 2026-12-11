"""
EXAMPLE WEEK Session 4 - Our Class Investigation.

The delivered Week 9 Session 4 (`_cd_s4`) with the new rules applied:
division fluency (Session 4 is always division - the delivered bus stop trio
from `_cd_s3`) and one Your Turn slide. In a five-session week this lesson is
the investigation itself; Session 5 is now the review / application lesson.
"""

from _catch_lib import BLUE, CHALK, GREEN, textbox
from _catch_frames import you_do_one_slide
import _cd_vis as CD
import _cd_s3
import _cd_s4 as BASE
from _cdx_common import organiser, swap_lines


# ======================================================================================
# Number Fluency - division (the delivered trio, notes made week-neutral)
# ======================================================================================

FLUENCY_FOCUS = "Division"
FLUENCY_MODEL = _cd_s3.FLUENCY_MODEL
FLUENCY_TURN = _cd_s3.FLUENCY_TURN
FLUENCY_PRACTICE = dict(
    _cd_s3.FLUENCY_PRACTICE,
    note_lines=swap_lines(
        _cd_s3.FLUENCY_PRACTICE["note_lines"],
        ["- Number 6 does not share out evenly. Write what is left as r and the",
         "  number - we practise that tomorrow."],
        ["- Number 6 does not share out evenly. Write what is left as r and the",
         "  number: 21 r 3."]))


# ======================================================================================
# Your Turn - one slide
# ======================================================================================

def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Ask: Favourite drink: milk, water, juice or other?",
            size=14, bold=True, color=BLUE)
    CD.grid_table(sl, x + 0.05, y + 0.38, [0.80, 1.20, 0.60],
                  [["milk", ("tally", 3), "3"], ["water", ("tally", 5), "5"]],
                  row_h=0.30, size=12, head_fill=None, tally_h=0.20,
                  colours={(0, 2): GREEN, (1, 2): GREEN})
    textbox(sl, x + 2.85, y + 0.36, w - 2.85, 0.66,
            ["Fair choices + other.", "Water is most popular."], size=13,
            bold=True, color=GREEN)


def _votes(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.62, ["Votes:  dog  dog  cat  fish", "dog  cat  dog"],
            size=15, bold=True, color=CHALK)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn, in your grid book. Start with the green Enabler.",
    "- You choose the tool: a tally table, a graph or a chance word.",
    "- Core (d) asks for your own survey question - there is more than one",
    "  right answer.",
    "",
    "DO:",
    "- 11 minutes. Circulate: start with the students who chose C in Hinge 2.",
    "- Enabling Scaffold: table and picture rows drawn. Core Worksheet: a",
    "  question frame, a tally table and a pictograph row to fill.",
    "- Optional: let pairs actually run their (d) survey on the class and",
    "  graph it (VC2M3ST03 in full).",
    "- Feedback names the step: You gave fair choices and other - that is",
    "  why every answer can be counted.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 4 dogs  (b) dog most, fish least  (c) 2 pictures.",
    "Core: (d) open - check it has 3 or 4 choices and other  (e) pasta, 22",
    "votes  (f) 4 and a half pictures.",
    "Extension: (g) A has 6 + 10 + 8 = 24 outcomes, B has 6 + 4 + 2 = 12 -",
    "not fair  (h) open - e.g. Which day suits you best: Monday to Friday?",
    "Level 5 VC2M5P01, VC2M5ST03.",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
    "",
    "WATCH FOR:",
    "- (f) answered 18: times by the key instead of sharing into groups of 2.",
]


def you_do(prs):
    return you_do_one_slide(
        prs, "Your Turn: Investigate",
        "First, ask a fair question.   Next, tally and count the votes.   "
        "Then, show it and say what it tells us.",
        enabler=dict(label="Enabler", draw=_votes, draw_h=0.64, q_size=16,
                     a_size=15, questions=[
                         ("How many dogs?", "4 dogs"),
                         ("Which pet is most popular? Least?",
                          "dog most, fish least"),
                         ("Key: 1 picture = 2 votes. How many pictures for dog?",
                          "2 pictures"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[
                      ("Write a lunch survey question with fair choices.",
                       "e.g. sushi, pasta, wraps or other?"),
                      ("Votes: sushi 6, pasta 9, wraps 4, other 3. Most popular? "
                       "Total votes?", "pasta; 22 votes"),
                      ("Key: 1 picture = 2 votes. How many pictures for pasta?",
                       "4 and a half"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("Roll 2 dice. A moves on a difference of 0, 1 or 2. B on 3, 4 or 5. "
             "Is it fair?", "no: A 24 ways, B 12"),
            ("Write a fair survey question: which day is best for our picnic?",
             "e.g. Mon, Tue, Wed, Thu or Fri?"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


HEADER_NOTES = swap_lines(
    swap_lines(BASE.SESSION_4["header_notes"],
               ["Term 4 Week 9, Session 4 of 4 - review and application. No new content:",
                "the I Do, We Do and hinges revisit the week, and Your Turn asks students",
                "to choose the tool."],
               ["Term 4 Week 9, Session 4 of 5 (example week): the class investigation.",
                "The I Do, We Do and hinges use the week's tools; Session 5 is the",
                "review and application lesson."]),
    ["and keep Your Turn to Parts 1 and 2."],
    ["and keep Your Turn to the Enabler and Core."])

SESSION_4 = dict(
    BASE.SESSION_4,
    header_notes=HEADER_NOTES,
    fluency_focus=FLUENCY_FOCUS,
    fluency_model=FLUENCY_MODEL,
    fluency_turn=FLUENCY_TURN,
    fluency_practice=FLUENCY_PRACTICE,
    launch=lambda prs: (BASE.launch(prs), organiser(prs, 4)),
    exit_notes=swap_lines(
        BASE.SESSION_4["exit_notes"],
        ["- Question 1 wrong: note for the next statistics unit - keys and half",
         "  symbols.",
         "- Question 2 wrong: revisit the chance line in next week's Daily Review."],
        ["- Question 1 wrong: Session 5's Do Now picks up keys and half symbols -",
         "  sit with these students then.",
         "- Question 2 wrong: Session 5's Do Now and I Do revisit ordering."]),
    reflect_notes=swap_lines(
        BASE.SESSION_4["reflect_notes"],
        ["and graph. End of the week's chance and data."],
        ["and graph. Session 5 reviews the week through fete day problems."]),
    you_do_1=you_do,
    you_do_2=None,
)
