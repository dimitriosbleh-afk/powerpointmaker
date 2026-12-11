"""
DCE MODEL EXAMPLE - Grade 3/4, Term 4 Week 9 Chance and Data.

The December 2026 Example Week (`_cdx_*`) rebuilt so every row of the planner
review table is met. The Example Week itself is left as it was. What this
module changes:

    - every session runs in the Diamond Creek East learning model order with
      the model's own labels: Launch 'I Do', Explore 'We Do', Summarise
      'You Do' (`F.session_dce`), and a DCE TIMING line in the header notes
    - Session 4's exit ticket gains its find-the-mistake item
    - Session 5 is the Friday option Explicit Review (fete day problems):
      the I Do, We Do and CFUs revisit the week's moves, no rotation
"""

from pptx.dml.color import RGBColor

import _catch_frames as F
import _cdx_common as X
import _cdx_s1
import _cdx_s2
import _cdx_s3
import _cdx_s4
import _cdx_s5
from _cdx_common import swap_lines

GREEN_BAND = RGBColor(0x46, 0x99, 0x47)
ORANGE_BAND = RGBColor(0xE8, 0x71, 0x1C)
BLUE_BAND = RGBColor(0x1F, 0x77, 0xB4)


def retime(lines, timing, short=None):
    """Swap the header's TIMING paragraph for the DCE-model one."""
    out = list(lines)
    start = next(i for i, line in enumerate(out) if line.startswith("TIMING"))
    end = start
    while end < len(out) and out[end] != "":
        end += 1
    new = list(timing)
    if short:
        new.append(short)
    out[start:end] = new
    return out


SHORT = "Short of time: skip the Do Now and keep Your Turn to the Enabler and Core."

SUMMARISE = {
    1: ("Your Turn: How Likely?", "Whiteboards, grid books, a bag of counters",
        ["Ask: can it happen?", "Is it more or less than half?",
         "Write the chance word and why."]),
    2: ("Your Turn: Record and Explain", "Grid books, a coin each pair",
        ["Tally each result.", "Count the frequency.", "Answer with a reason."]),
    3: ("Your Turn: Show and Read Data", "Grid books, rulers",
        ["Read the title and the key.", "Choose an even scale.",
         "Draw or count, and answer."]),
    4: ("Your Turn: Investigate", "Grid books, 2 dice each pair",
        ["Ask a fair question.", "Tally and count the votes.",
         "Show it and say what it tells us."]),
    5: ("Your Turn: Fete Day Problems", "Grid books, a spinner and counters",
        ["Read the problem.", "Choose the tool: chance words, a table or a graph.",
         "Answer in a sentence."]),
}


def summarise(session):
    title, materials, steps = SUMMARISE[session]
    return dict(title=title, materials=materials, steps=steps, notes=[
        "SAY:",
        "- Summarise: your turn. Read the three steps with me. Everyone,",
        "  together, on three.",
        "- Start with the green Enabler. Move to yellow when green is done.",
        "",
        "DO:",
        "- Point to the Our Week questions: we use them on every problem.",
        "",
        "TEACHER NOTES:",
        "Summarise 'You Do' in the DCE learning model: about 15 to 20 minutes",
        "with the exit ticket and reflection. The same First / Next / Then is on",
        "the Your Turn slide.",
    ])


def session(prs, cfg):
    if "practice_href" in cfg:  # Option 2 carries its own sheets
        return F.session_dce(prs, cfg)
    href, extra = X.resource_links(cfg["resource_session"])
    return F.session_dce(prs, dict(
        cfg, practice_href=href, explore_links=extra,
        explore_label="Enabling Scaffold",
        explore_notes=X.explore_notes(cfg["session"]),
        fluency_fn=X.FLUENCY_FN[cfg["session"]]))


# The scope-and-sequence row each session's fluency teaches: its skill is the
# divider text and the title in the example book.
FLUENCY_ROWS = {1: "Y34-T2W7-S1", 2: "Y34-T2W7-S2", 3: "Y34-T2W9-S3", 4: "Y34-T4W1-S4",
                5: "Y34-T4W9-S5"}


FLUENCY_TITLES = {1: "Addition 3-digit", 2: "Subtraction 3-digit",
                  3: "Vertical Multiplication", 4: "Short Division", 5: "Speedy Facts"}


def _dce(cfg, timing, number=None, short=SHORT):
    number = number or cfg["session"]
    return dict(cfg, resource_session=number, fluency_row=FLUENCY_ROWS[number],
                fluency_title=FLUENCY_TITLES[number],
                header_notes=retime(cfg["header_notes"], timing, short),
                summarise=summarise(number))


SESSION_1 = _dce(_cdx_s1.SESSION_1, F.dce_timing())
def _ido_first(cfg):
    """The delivered Sessions 2 and 3 model a second move after Hinge 1. In the
    DCE order all modelling belongs to Launch 'I Do', so that slide joins the
    I Do block and Hinge 1 checks both models before the Explore."""
    return dict(cfg, i_do=list(cfg["i_do"]) + list(cfg["we_do"][:1]),
                we_do=list(cfg["we_do"][1:]))


SESSION_2 = _dce(_ido_first(_cdx_s2.SESSION_2), F.dce_timing())
SESSION_3 = _dce(_ido_first(_cdx_s3.SESSION_3), F.dce_timing())
SESSION_4 = _dce(dict(
    _cdx_s4.SESSION_4,
    exit_questions=("Key: 1 picture = 4. Show 14 votes as pictures.",
                    "Leo says a spinner with 3 green parts and 1 yellow makes "
                    "yellow impossible. Find his mistake. Fix it."),
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1: draw the pictures. Question 2: find Leo's mistake and fix",
        "  it.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: (1) 3 and a half pictures (4, 8, 12, then half is 2).",
        "(2) Yellow is on the spinner, so it can happen: unlikely, not",
        "impossible.",
        "",
        "SORT THE BOARDS:",
        "- Question 1 wrong: Session 5's Do Now picks up keys and half symbols -",
        "  sit with these students then.",
        "- Question 2 wrong: Session 5's Do Now and I Do revisit the chance line;",
        "  sit with them first in Session 5's You Do.",
    ]), F.dce_timing())


# --------------------------------------------------------------------------------------
# Session 5 Option 1 - review and apply, then a games and check-in rotation
# --------------------------------------------------------------------------------------

def rotation_1(prs):
    return F.rotation_slide(
        prs, "Rotation: Apply, Play, Check In",
        [
            dict(name="Your Turn", icon="gridbook", colour=GREEN_BAND, lines=[
                "Fete Day Problems from the Your Turn slide.",
                "Green first, then yellow, then red.",
                "Write each answer in a sentence.",
            ]),
            dict(name="Game: Fair or Not?", icon="materials", colour=ORANGE_BAND,
                 lines=[
                     "Pairs. Use the spinner on the Reading Prompt.",
                     "Red player moves on red, blue on blue. Tally every spin.",
                     "First to 8 points wins. Is the game fair? Say why.",
                 ]),
            dict(name="Teacher Table", icon="teacher", colour=BLUE_BAND, lines=[
                "Check-in group: your teacher calls you.",
                "We fix one thing from this week together.",
                "Then join your game.",
            ]),
        ],
        [
            "SAY:",
            "- Rotation. Two rounds of 8 minutes: Your Turn, then Fair or Not?, or the",
            "  other way round.",
            "- When I call your name, come to the teacher table with your grid",
            "  book.",
            "",
            "DO:",
            "- Two rounds of 8 minutes. Swap the Your Turn and game groups at the",
            "  bell.",
            "- Check-in group 1: the Session 4 exit ticket Question 2 wrong (chance",
            "  line). Re-teach with Hinge 2's reteach slide and a real spinner.",
            "- Check-in group 2: Hinge 1 wrong today (reading a scale). Re-teach",
            "  with the ruler across from the column.",
            "- Game: the 6-part spinner on the Session 5 Reading Prompt (4 red,",
            "  2 blue), with a paperclip and pencil. Expect: red wins most games -",
            "  red has twice the space, so it is not fair. Print the Reading Prompt",
            "  today (one per pair): the game needs it.",
            "",
            "TEACHER NOTES:",
            "Option 1 is Session 5 in the DCE model (challenging task, games, small-group check",
            "ins, re-teach if needed). Feedback names the step: You tallied every",
            "spin, so you could prove red wins more often.",
        ],
        prompt="Two rounds of 8 minutes. Your teacher calls the check-in groups.")


_YT = _cdx_s5.YOU_DO_NOTES
_i = _YT.index("- 12 minutes. Circulate: start with the students who chose C in Hinge 2.")
_YT[_i:_i + 1] = ["- 16 minutes. Circulate: start with the students who got Session 4's exit ticket wrong,",
                  "  then those who chose C in Hinge 2."]
S5_1 = dict(_cdx_s5.SESSION_5)
SESSION_5 = _dce(dict(
    S5_1,
    lesson_label="Lesson 5",
    topic="Explicit Review - Fete Day Problems",
    header_kind="Explicit Review",
    header_notes=swap_lines(
        S5_1["header_notes"],
        ["Term 4 Week 9, Session 5 of 5 (example week) - review and application."],
        ["Term 4 Week 9, Session 5 of 5 - the Friday option Explicit Review:",
         "explicit teaching of all the skills taught this week."]),
), F.dce_timing(friday=True))


TITLE_NOTES = [line.replace("timer for quick facts", "timer for Speedy Number "
                            "Facts").replace("timed quick facts", "timed Speedy Number Facts")
               for line in X.TITLE_NOTES] + [
    "",
    "DCE MODEL EXAMPLE: every session runs Review, Fluency, Launch 'I Do',",
    "Hinge, Explore 'We Do', Hinge, Summarise 'You Do', the order on hidden",
    "slide 4. Session 5 is the Friday option Explicit Review (fete day",
    "problems).",
]


# Session 5 is review and games in both options; Session 1's line reads cleanly.
X.CARDS[4] = ("Review the week", 5)
X.TODAY[1] = "chance words - how likely is it"


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), X.TERM_LINE)
    F.set_runs(F.one(title, "734"), "Sessions 1 to 5 - Chance and Data (DCE model)")
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, X.CURRICULUM, X.CURRICULUM_NOTES, desc_size=7,
                       col_weights=[0.80, 1.20, 1.25, 1.25])
    rows = [list(row) for row in X.WEEKLY_OVERVIEW]
    rows[2][5] = "Speedy Number Facts (timed, 30): + and - facts"
    rows[3][5] = "Explicit review: fete day problems"
    rows[4][5] = "Scaffold, Core Worksheet, Reading Prompt, Extension, Answer Key"
    F.overview_slide(prs, rows, 5, [line.replace("quick facts", "Speedy Number Facts")
                                    for line in X.OVERVIEW_NOTES],
                     focus_row_height=1.25)
