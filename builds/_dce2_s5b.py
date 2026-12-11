"""
DCE MODEL EXAMPLE - Grade 2 Session 5, the Friday option Games.

The three games from the Grade 2 planner's games day (Array Capture, Groups
Of, Beat the Teacher), taught before they are played:

    Launch 'I Do'      the three games; the teacher models an Array Capture turn
    Hinge 1            which array do the dice make?
    Explore 'We Do'    Beat the Teacher, then a Groups Of round, with the class
    Hinge 2            Groups Of total
    Summarise 'You Do' pairs play Array Capture, then the game maths on the
                       one Your Turn slide

Core: VC2M2N05 (arrays, equal grouping), VC2M2A04, VC2M2A03. Floor: VC2M1N06.
Ceiling: VC2M3A03 (3, 4, 5 and 10 facts), VC2M3N05.
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
import _frac_vis as V
import _dce2 as G
import _dce2_s1 as S1
import _dce2_s3 as S3
import _dce2_s5 as S5
from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox

GAMES = [("Array Capture", "Roll 2 dice. Draw the array."),
         ("Groups Of", "Roll groups, roll how many in each."),
         ("Beat the Teacher", "Solve it before the teacher.")]


def _grid(sl, x, y, cols, rows, cell, filled=()):
    made = []
    for r in range(rows):
        for c in range(cols):
            fill = None
            for (r0, c0, r1, c1, colour) in filled:
                if r0 <= r <= r1 and c0 <= c <= c1:
                    fill = colour
            made.append(G.W._rect(sl, x + c * cell, y + r * cell, cell, cell,
                                  fill or G.WHITE, line=G.GREY, line_w=0.75))
    return made


def launch(prs):
    def draw(sl):
        xs = [0.60 + i * 4.15 for i in range(3)]
        for x, (name, line) in zip(xs, GAMES):
            V.panel(sl, x, 2.05, 3.90, 3.30)
            textbox(sl, x, 2.12, 3.90, 0.46, name, size=24, bold=True, color=CHALK,
                    align=PP_ALIGN.CENTER)
            textbox(sl, x + 0.10, 4.70, 3.70, 0.55, line, size=16, bold=True,
                    color=BLACK, align=PP_ALIGN.CENTER)
        _grid(sl, xs[0] + 0.75, 2.70, 8, 6, 0.30,
              filled=[(0, 0, 2, 3, ORANGE), (3, 4, 4, 7, BLUE)])
        for g in G.groups(sl, xs[1] + 0.35, 3.05, 3, 4, d=0.95, dot=0.16, gap=0.15):
            pass
        G.op_chip(sl, xs[2] + 1.40, 2.80, "?", 1.10, fill=G.PURPLE)

        def tag(i, text, fill):
            return lambda: [
                G.W._rect(sl, xs[i] + 0.55, 5.45, 2.80, 0.52, fill, line=None,
                          kind=G.MSO_SHAPE.ROUNDED_RECTANGLE),
                G.W._label(sl, xs[i] + 0.55, 5.45, 2.80, 0.52, text, 17,
                           color=G.WHITE)]

        return [
            capture(sl, tag(0, "arrays: x", ORANGE)),
            capture(sl, tag(1, "equal groups", BLUE)),
            capture(sl, tag(2, "all four", G.GREEN_BAND)),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.15, 12.15, "Win by using the maths, not by luck alone.",
                size=20, h=0.58)),
        ]

    return G.built(
        prs, "Games Day!", "turntalk", draw,
        [
            "SAY:",
            "- Games day! Three games, and every one uses this week's maths.",
            "- Turn and tell: which game uses arrays? Which uses equal groups?",
            "",
            "DO:",
            "- Cold call two pairs.",
            "",
            "CLICK 1 - Array Capture: arrays.",
            "CLICK 2 - Groups Of: equal groups.",
            "CLICK 3 - Beat the Teacher: all four operations.",
            "CLICK 4 - today's goal.",
            "",
            "TEACHER NOTES:",
            "Friday option: Games. The games are taught before they are played.",
        ],
        prompt="Three games that use our maths.")


def our_week(prs):
    return G.organiser(prs, 5, today="use the week's maths to play three games")


# ======================================================================================
# I Do - an Array Capture turn
# ======================================================================================

def i_do(prs):
    def draw(sl):
        G.story_card(sl, "Array Capture: roll 2 dice. One is the rows, one is how many "
                         "in each row. Draw it on the grid in your colour.")

        def dice():
            import _cd_vis as CD
            return CD.dice(sl, 7.20, 2.55, 0.80, 3) + CD.dice(sl, 8.20, 2.55, 0.80, 4)

        def array():
            made = _grid(sl, 7.20, 3.55, 10, 5, 0.32, filled=[(0, 0, 2, 3, ORANGE)])
            made.append(textbox(sl, 7.20, 3.60, 1.28, 0.90, "3x4", size=18, bold=True,
                                color=G.WHITE, align=PP_ALIGN.CENTER,
                                anchor=G.MSO_ANCHOR.MIDDLE))
            return made

        return [
            capture(sl, lambda: G.step_line(
                sl, 0.60, 2.55, 1, "Roll: 3 and 4. 3 rows of 4.") + dice()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 3.40, 2, "Draw 3 rows of 4 squares on the grid.") + array()),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 4.25, 3, "Count by the row: 4, 8, 12. Write 3 x 4 inside.")),
            capture(sl, lambda: G.step_line(
                sl, 0.60, 5.10, 4, "Check: 4 + 4 + 4 = 12. I captured 12 squares.")),
            capture(sl, lambda: V.rule_banner(
                sl, 0.60, 6.15, 12.15, "When the grid is full, most squares wins.",
                size=20, h=0.56)),
        ]

    return G.built(
        prs, "I Do: Play Array Capture", "teacher", draw,
        [
            "SAY:",
            "- Watch me take an Array Capture turn.",
            "- I roll 3 and 4. That is 3 rows with 4 in each row.",
            "- I draw 3 rows of 4 squares in my colour.",
            "- I count by the row: 4, 8, 12, and write 3 x 4 inside.",
            "- Check by adding: 4 plus 4 plus 4 is 12.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- How many rows? How many in each row?",
            "- Does it fit on the grid?",
            "- Does my count match the times fact?",
            "",
            "CHECK (mid-model): before click 3 - boards: how many squares? Write",
            "it... chin it... show me. Expect 12.",
            "",
            "CLICK 1 - roll 3 and 4.",
            "CLICK 2 - draw the array.",
            "CLICK 3 - count and write 3 x 4.",
            "CLICK 4 - check.",
            "CLICK 5 - how to win.",
            "",
            "TEACHER NOTES:",
            "Reviews Session 3 (arrays). The Game Boards sheet has the 10 x 10",
            "grid.",
        ])


def hinge_1(prs):
    def reveal(sl):
        made = _grid(sl, 1.20, 3.30, 5, 2, 0.45, filled=[(0, 0, 1, 4, ORANGE)])
        made.append(textbox(sl, 4.00, 3.35, 8.60, 1.10,
                            ["2 rows of 5: count by 5s.", "5, 10. 10 squares."],
                            size=20, bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "Which array?",
        "Array Capture: you roll 2 and 5. How many squares do you capture?",
        ["2 + 5 = 7", "2 rows of 5 = 10", "5 rows of 5 = 25", "52"], reveal,
        ("B: 2 rows of 5 is 10 squares.", 4.70),
        "Adding the dice",
        "A adds 2 and 5. But the dice make rows: 2 rows with 5 in each. That is "
        "equal groups, so 5 + 5 = 10.",
        2, "I know it is 10 because ...", "B", "As")


def reteach_1(prs):
    def draw(sl):
        _grid(sl, 3.40, 2.55, 5, 2, 0.70, filled=[(0, 0, 1, 4, ORANGE)])
        textbox(sl, 1.30, 4.20, 10.60, 0.60,
                "Roll 2 and 5: 2 rows, 5 in each row. Count by 5s: 5, 10.", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.30, 11.45, "The dice make rows, not a sum: 10.",
                        size=26, h=0.70)

    return G.reteach(
        prs, "Rows, Not a Sum", "Build the array one row at a time.", draw,
        ["The first dice says how many rows. The second says how many in each row.",
         "2 rows of 5: one row of 5, then another. 10 squares."],
        ["Hands on: build it with square tiles on a 10 x 10 board.",
         "Try next on boards: roll 3 and 2. Expect 6 squares."])


# ======================================================================================
# We Do - Beat the Teacher, then a Groups Of round
# ======================================================================================

BEAT = [("5 bags of 2 lollies. How many?", "10"),
        ("16 - 9 = ?", "7"),
        ("12 shared by 3. How many each?", "4"),
        ("3 rows of 4, then 2 more. How many?", "14")]


def we_do_1(prs):
    def draw(sl):
        steps = []
        for i, (q, a) in enumerate(BEAT):
            y = 2.10 + i * 1.00
            V.panel(sl, 0.60, y, 12.15, 0.86)
            textbox(sl, 0.80, y, 8.50, 0.86, "%d.  %s" % (i + 1, q), size=22,
                    bold=True, color=BLACK, anchor=G.MSO_ANCHOR.MIDDLE)
            steps.append(capture(sl, lambda y=y, a=a: [textbox(
                sl, 9.60, y, 3.00, 0.86, a, size=28, bold=True, color=GREEN,
                anchor=G.MSO_ANCHOR.MIDDLE)]))
        steps.append(capture(sl, lambda: V.rule_banner(
            sl, 0.60, 6.20, 12.15, "Class point if most boards are right before the "
                                   "teacher finishes.", size=19, h=0.56)))
        return steps

    return G.built(
        prs, "We Do: Beat the Teacher", "whiteboard", draw,
        [
            "SAY:",
            "- Beat the Teacher. I solve it on the board while you solve it on",
            "  yours. Ask: what is happening?",
            "- Write it... chin it... show me - before I finish!",
            "",
            "DO:",
            "- Teacher works slowly out loud on the board for question 1 (modelling",
            "  the five steps); students race on the rest.",
            "- After question 4, cold call: What were the two steps? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: First I ... then I ...",
            "",
            "CLICK 1 - 10 (equal groups).",
            "CLICK 2 - 7 (take away).",
            "CLICK 3 - 4 (share).",
            "CLICK 4 - 14 (two steps: 12, then 14).",
            "CLICK 5 - the scoring rule.",
            "",
            "TEACHER NOTES:",
            "Reviews Sessions 1 and 2. Keep score on the board: class vs teacher.",
        ])


def we_do_2(prs):
    def draw(sl):
        import _cd_vis as CD
        textbox(sl, 0.60, 1.55, 12.15, 0.50,
                "Groups Of: roll for the number of groups, roll again for how many "
                "in each.", size=19, bold=True, color=CHALK)
        V.panel(sl, 0.60, 2.15, 5.95, 3.70)
        V.panel(sl, 6.80, 2.15, 5.95, 3.70)
        textbox(sl, 0.75, 2.20, 5.60, 0.45, "Teacher: rolls 4, then 3", size=19,
                bold=True, color=BLUE)
        textbox(sl, 6.95, 2.20, 5.60, 0.45, "Class: rolls 2, then 6", size=19,
                bold=True, color=ORANGE)
        return [
            capture(sl, lambda: [s for g in G.groups(sl, 0.85, 2.85, 4, 3, d=1.20,
                                                      dot=0.20, gap=0.20,
                                                      colour=BLUE) for s in g]
                    + [textbox(sl, 0.75, 4.30, 5.60, 0.50, "4 groups of 3 = 12",
                               size=22, bold=True, color=GREEN)]),
            capture(sl, lambda: [s for g in G.groups(sl, 7.40, 2.85, 2, 6, d=1.40,
                                                      dot=0.20, gap=0.40,
                                                      colour=ORANGE) for s in g]
                    + [textbox(sl, 6.95, 4.30, 5.60, 0.50, "2 groups of 6 = 12",
                               size=22, bold=True, color=GREEN)]),
            capture(sl, lambda: V.answer_banner(sl, 0.60, 6.05, 12.15,
                                                "A tie! 4 x 3 and 2 x 6 both make 12.",
                                                size=22, h=0.62)),
        ]

    return G.built(
        prs, "We Do: Play Groups Of Together", "whiteboard", draw,
        [
            "SAY:",
            "- I rolled 4 and 3. I draw 4 groups with 3 in each: 12.",
            "- The class rolled 2 and 6. Draw it on your board. Write it... chin",
            "  it... show me.",
            "- Who wins? Turn and tell.",
            "",
            "DO:",
            "- Teacher does the first roll; students draw the second.",
            "- Hands on: one dice per pair; pairs play one round before click 3.",
            "- After click 2, cold call: How do you know it is 12? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is 12 because ...",
            "",
            "CLICK 1 - 4 groups of 3 (teacher).",
            "CLICK 2 - 2 groups of 6.",
            "CLICK 3 - a tie.",
        ])


def hinge_2(prs):
    def reveal(sl):
        made = []
        for g in G.groups(sl, 1.20, 3.30, 3, 5, d=1.10, dot=0.17, gap=0.25,
                          colour=BLUE):
            made += g
        made.append(textbox(sl, 5.60, 3.35, 7.00, 1.10,
                            ["3 groups of 5: 5, 10, 15.", "3 x 5 = 15."], size=20,
                            bold=True, color=CHALK))
        return made

    return G.hinge(
        prs, "Groups Of total",
        "You roll 3 groups, then 5 in each group. What is your total?",
        ["8", "15", "35", "53"], reveal,
        ("B: 3 groups of 5 is 15.", 4.65),
        "Adding the two rolls",
        "A adds 3 and 5. But the first roll is how many groups and the second is "
        "how many in EACH group. Count by 5s three times: 15.",
        3, "I know it is 15 because ...", "B", "As")


def reteach_2(prs):
    def draw(sl):
        for g in G.groups(sl, 2.70, 2.55, 3, 5, d=1.70, dot=0.26, gap=0.60,
                          colour=BLUE):
            pass
        textbox(sl, 1.30, 4.50, 10.60, 0.60,
                "Draw every group. Put 5 in each. Count by 5s: 5, 10, 15.", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        V.answer_banner(sl, 0.95, 5.40, 11.45, "3 groups of 5 = 15.", size=26,
                        h=0.70)

    return G.reteach(
        prs, "Draw Every Group", "Roll 3, then 5: 3 groups with 5 in each.", draw,
        ["The first roll is how many circles. Draw 3.",
         "The second roll is how many in EACH circle. Put 5 in each, then count."],
        ["Hands on: 3 cups and counters.",
         "Try next on boards: 2 groups of 4. Expect 8."])


def _enabler_pic(sl, x, y, w, h):
    G.array(sl, x + 0.50, y + 0.05, 2, 3, dot=0.30, gap=0.14, colour=ORANGE)


def _worked(sl, x, y, w, h):
    textbox(sl, x, y, w, 0.32, "Roll 4 and 2: 4 rows of 2.", size=15, bold=True,
            color=BLACK)
    textbox(sl, x, y + 0.34, w, 0.32, "Count by the row: 2, 4, 6, 8.", size=15,
            bold=True, color=CHALK)
    textbox(sl, x, y + 0.66, w, 0.32, "4 x 2 = 8 squares captured.", size=15,
            bold=True, color=GREEN)


YOU_DO_NOTES = [
    "SAY:",
    "- Your turn: game maths in your scrapbook. Start with the green Enabler.",
    "",
    "DO:",
    "- Play first: 8 minutes of Array Capture in pairs on the Game Boards.",
    "  Then the Your Turn questions in scrapbooks. Circulate: start with",
    "  the students who got Session 4's exit ticket wrong, then those who chose A in Hinge 1.",
    "- Enabling Scaffold: arrays and groups drawn. Game Boards: the 10 x 10",
    "  Array Capture grid and the Groups Of record, one per pair.",
    "- Feedback names the step: You counted by the row - that is why your",
    "  total was right.",
    "",
    "TEACHER NOTES:",
    "Reveal each answer when most of the room has it.",
    "Enabler: (a) 6  (b) 6  (c) 10.",
    "Core: (d) 15  (e) 12  (f) 4 x 3 = 12 beats 2 x 5 = 10.",
    "Extension: (g) yes: 6 x 5 = 30  (h) 2 and 6, 3 and 4 (either order).",
    "",
    "CLICK 1 to 8 - the answers, one at a time, (a) to (h).",
]


def you_do(prs):
    return F.you_do_three_slides(
        prs, "Your Turn: Games Day Maths",
        "First, read the rolls.   Next, draw the array or the groups.   "
        "Then, count and write the fact.",
        enabler=dict(label="Enabler", draw=_enabler_pic, draw_h=0.80, q_size=16,
                     a_size=15, questions=[
                         ("2 rows of 3. How many?", "6"),
                         ("3 groups of 2. How many?", "6"),
                         ("5 + 5 = ?", "10"),
                     ]),
        core=dict(label="Core", worked=_worked, ex_h=1.36, q_size=16, a_size=15,
                  questions=[
                      ("Array Capture: roll 3 and 5. Squares?", "15"),
                      ("Groups Of: 6 groups of 2. Total?", "12"),
                      ("Which wins: 4 x 3 or 2 x 5?", "4 x 3 (12)"),
                  ]),
        extension=dict(label="Extension", q_size=15, a_size=14, questions=[
            ("30 squares are left. Can a 6 x 5 array fit?", "yes: 30"),
            ("Which two dice make 12 squares? Find them all.", "2 and 6, 3 and 4"),
            ("Which wins: 5 x 4 or 3 x 6?", "5 x 4 (20)"),
        ]),
        note_lines=YOU_DO_NOTES,
    )


def rotation(prs):
    return F.rotation_slide(
        prs, "Games Rotation and Check-ins",
        [
            dict(name="Your Turn", icon="gridbook", colour=G.GREEN_BAND, lines=[
                "Games Day Maths on the Your Turn slide.",
                "Green first, then yellow, then red.",
                "Finished? Play Groups Of with a partner.",
            ]),
            dict(name="Array Capture", icon="materials", colour=ORANGE, lines=[
                "Pairs. Roll 2 dice each turn.",
                "Draw the array in your colour. Write the fact inside.",
                "Grid full? Most squares wins.",
            ]),
            dict(name="Teacher Table", icon="teacher", colour=BLUE, lines=[
                "Check-in group: your teacher calls you.",
                "Play one round with the teacher.",
                "Then join your game.",
            ]),
        ],
        [
            "SAY:",
            "- Games rotation. Two rounds of 8 minutes: Your Turn, then Array Capture,",
            "  or the other way round.",
            "- When I call your name, bring your scrapbook to the teacher table.",
            "",
            "DO:",
            "- Check-in group 1: Session 4 exit ticket Question 1 or 2 wrong (legs).",
            "  Count by 4s and 2s with animal cards.",
            "- Check-in group 2: Hinge 1 or 2 wrong today (adding the dice). Play",
            "  Groups Of with counters in cups.",
            "",
            "TEACHER NOTES:",
            "Option 2 is Session 5 in the DCE model (games, small-group check-ins, re-teach if",
            "needed). Feedback names the step: You drew rows of the same size -",
            "that is what makes it an array.",
        ],
        prompt="Two rounds of 8 minutes. Your teacher calls the check-in groups.")


SESSION_5B = dict(
    session=5,
    resource_key="5b",
    lesson_label="Lesson 5",
    topic="Games Day - Multiply, Divide, Add, Subtract",
    header_kind="Games",
    header_notes=[
        "SAY:",
        "- Games day. Three games that use this week's maths.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 9, Session 5 of 5 - the Friday option Games. The games",
        "are modelled (I Do) and played together (We Do), then pairs play",
        "Array Capture and answer the game maths (You Do). No rotation.",
        "",
        "MATERIALS: 2 dice per pair, Game Boards (one per pair), coloured",
        "pencils, a timer.",
        "",
    ] + F.dce_timing(friday=True) + [
        "Short of time: skip the Do Now and play one game only.",
        "",
        "DECISION POINTS: Hinge 1 (dice make rows), Hinge 2 (groups of),",
        "Exit Ticket.",
    ],
    review_focus="2D Shapes",
    review_divider_notes=S5.SESSION_5["review_divider_notes"],
    reviews=S5.SESSION_5["reviews"],
    fluency_focus="Speedy Number Facts",
    fluency_model=S5.FLUENCY_MODEL,
    fluency_turn=None,
    fluency_practice=None,
    fluency_fn=G.speedy_ten_fn,
    launch_title="Prior Knowledge: Games Day",
    launch_materials="Dice, game boards, pencils",
    launch_notes=[
        "SAY:",
        "- For the Launch, sit with your games partner.",
        "",
        "DO:",
        "- 2 dice and a Game Board per pair before the lesson.",
    ],
    launch=lambda prs: (launch(prs), our_week(prs)),
    intention="We are learning to use arrays and equal groups to play maths games.",
    criteria=["draw an array or equal groups from a roll.",
              "write the times fact for my picture.",
              "explain which roll wins and why."],
    li_notes=G.li_notes("drawing equal groups (Level 1, VC2M1N06)",
                        "writing the multiplication fact (VC2M2N05)",
                        "comparing and explaining (VC2M2N06)"),
    word_a="Array",
    word_b="Equal groups",
    mini_a=S3.mini_array,
    mini_b=S1.mini_groups,
    vocab_title_notes=[
        "SAY:",
        "- Two words from this week. Read them with me.",
        "- Array: rows with the same number in every row.",
        "- Equal groups: the same number in every group.",
        "",
        "DO:",
        "- Choral read each word twice: everyone, together, on three.",
        "",
        "TEACHER NOTES:",
        "Vocabulary review from Sessions 1 and 3 - both games use them.",
    ],
    vocab_a=S3.vocab_array,
    vocab_b=S1.vocab_groups,
    explore_title="Games Day",
    i_do=[i_do],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    summarise=G.summarise("Your Turn: Games Day Maths",
                          "Scrapbooks, dice, game boards",
                          ["Read the rolls.", "Draw the array or the groups.",
                           "Count and write the fact."]),
    you_do_1=you_do,
    you_do_2=None,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("Groups Of: 4 groups of 5. What is the total?",
                    "Jo rolled 3 and 4 and coloured 7 squares. Find her mistake. "
                    "Fix it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=G.exit_notes(
        "the total.", "find Jo's mistake and fix it.",
        "(1) 20. (2) Jo added the dice. 3 rows of 4 is 12 squares.",
        "groups of 5 go into next week's Daily Review.",
        "arrays go into next week's Do Now."),
    reflect_criteria=["I can draw an array or equal groups from a roll.",
                      "I can write the times fact for my picture.",
                      "I can explain which roll wins and why."],
    reflect_question="Turn and talk: which maths helped you win? What will you do "
                     "next time?",
    reflect_notes=G.reflect_notes("End of the week: games day."),
)
