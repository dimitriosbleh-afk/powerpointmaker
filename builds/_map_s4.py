"""
Session 4 - Use it: Plan the School Fair (Year 3/4, Term 4 Week 6).
Review / open-ended / application lesson - no new main concept.

The explicit teaching revisits the three moves students wobbled on this week:
letter first (Session 2), count the jumps not the start square (Session 3) and
north is up the map (Session 3). The core activity applies the whole week on
one map: find places, place new stalls by rule, and write routes that avoid the
pond - students choose which of the week's strategies each problem needs.

Core: VC2M3SP02, VC2M4SP03. Floor: VC2M2SP02. Ceiling: VC2M5SP02 (construct a
shape from coordinates; describe a move with coordinates).
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import _map_vis as M
from _map_vis import (
    BLACK, BLUE, CHALK, GREEN, RED, WHITE, answer_banner, capture, option_row,
    ring, rule_banner, step_at, textbox,
)
from _map_common import (
    built, do_now_map, exit_grids, hinge, organiser, reteach, review_slide, vocab_card, you_do_extension,
    you_do_map,
)

STEP_X = 6.75
COMPASS_AT = (5.95, 2.95, 0.30)

M.check(M.ref("fair", "Raffle") == "B4", "I Do 1 raffle")
M.check(M.walk("fair", "B1", [("E", 3)]) == "E1", "I Do 2 info 3 east")
M.check(M.at("fair", "E1") == "Stage", "I Do 2 stage")
M.check(M.walk("fair", "A3", [("N", 2)]) == "A1", "I Do 3")
M.check(M.at("fair", "A1") == "Gate", "I Do 3 gate")
M.check(M.at("fair", "A5") == "Bike park", "I Do 3 wrong answer")
M.check(M.at("fair", "E2") == "Cakes", "hinge 1")
M.check(M.at("fair", "B5") == "Plants", "hinge 1 swap")
M.check(M.walk("fair", "D4", [("W", 1)]) == "C4" and M.at("fair", "C4") is None,
        "we do bins")
M.check(M.walk("fair", "B1", [("E", 1)]) == "C1" and M.at("fair", "C1") is None,
        "we do lost property")
M.check(M.walk("fair", "E1", [("S", 2)]) == "E3" and M.at("fair", "E3") is None,
        "we do lucky dip")
M.check(M.walk("fair", "A1", [("S", 4), ("E", 4)]) == "E5", "route 1")
M.check(M.walk("fair", "A1", [("E", 4), ("S", 4)]) == "E5", "route 2")
M.check(M.at("fair", "E5") == "Book stall", "book stall")
M.check(M.walk("fair", "A1", [("S", 3), ("E", 3)]) == "D4", "hinge 2 B")
M.check(M.at("fair", "D4") == "Sausages", "hinge 2 sausages")
for _bad in ([("E", 3), ("S", 3)], [("E", 2), ("S", 3), ("E", 1)]):
    try:
        M.walk("fair", "A1", _bad)
        raise AssertionError("hinge 2 distractor should cross the pond")
    except ValueError:
        pass


def fair(sl, x=1.00, y=2.55, cell=0.70, compass=COMPASS_AT, **kw):
    return M.grid_map(sl, "fair", x, y, cell, compass=compass, **kw)


# ======================================================================================
# Daily Review - multiplicative thinking: facts to 10 x 10 and related division
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Multiplication and Division Facts",
        "Use a fact you know. Multiply, or divide.",
        [
            {"q": "6 x 7 = ?", "a": "42"},
            {"q": "8 x 4 = ?", "a": "32"},
            {"q": "56 ÷ 8 = ?", "a": "7 (because 7 x 8 = 56)"},
            {"q": "9 x □ = 54", "a": "6"},
        ],
        [
            "SAY:",
            "- Daily Review. Multiplication and division facts.",
            "- Division undoes multiplication: 56 divided by 8 asks 8 times what",
            "  is 56?",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 30 seconds per question, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of facts to 10 x 10 and related division facts.",
            "Recall, not new teaching - keep it to 4 minutes.",
            "",
            "WATCH FOR:",
            "- Number 4: boards showing 45 or 63. Ask: 9 times what makes 54? Count",
            "  on from 9 x 5 = 45 by one more 9.",
        ],
        question_size=26,
        answer_size=24,
    )


# ======================================================================================
# Do Now - Session 3 content, one item with an error to fix
# ======================================================================================

M.check(M.at("gardens", "E3") == "Sundial", "do now 1")
M.check(M.walk("gardens", "B2", [("E", 2)]) == "D2", "do now 2")


def do_now(prs):
    return do_now_map(
        prs, "Paths on a Grid", "gardens",
        [("What is in square E3?", "The Sundial."),
         ("Sam says: from the Fountain (B2), 2 east is C2. Fix it.",
          "D2, the Cafe. Count the jumps, not the start square.")],
        [
            "SAY:",
            "- Do Now. The Botanic Gardens from Session 3. Answer on your",
            "  whiteboard.",
            "- Number 2 has a mistake. Find it, then fix it.",
            "- Write it... chin it... show me.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the fix for number 2.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Sessions 2 and 3 (VTLM 2.0 Do Now): a grid",
            "reference, and counting jumps. About 3 minutes.",
        ],
        compass=True)


# ======================================================================================
# Launch - what makes a map helpful?
# ======================================================================================

def launch(prs):
    def draw(sl):
        def helpful():
            d = M.grid_map(sl, "fair", 1.35, 2.55, 0.58, compass=(5.50, 2.95, 0.28))
            textbox(sl, 1.00, 5.55, 4.60, 0.40, "Map A", size=20, bold=True,
                    color=GREEN, align=PP_ALIGN.CENTER)
            return d

        def messy():
            M.grid_map(sl, "fair", 7.45, 2.55, 0.58, grid=False, labels=False)
            for qx, qy in ((8.30, 2.80), (10.05, 3.40), (9.00, 4.40)):
                textbox(sl, qx, qy, 0.50, 0.55, "?", size=34, bold=True, color=RED,
                        align=PP_ALIGN.CENTER)
            textbox(sl, 7.20, 5.55, 4.60, 0.40, "Map B", size=20, bold=True,
                    color=RED, align=PP_ALIGN.CENTER)

        return [
            capture(sl, helpful),
            capture(sl, messy),
            capture(sl, lambda: rule_banner(
                sl, 0.95, 6.15, 11.40, "Helpful maps: from above, with labels or a "
                "key, a grid and a compass.", size=18, h=0.62)),
        ]

    return built(
        prs, "What Makes a Map Helpful?", "turntalk", draw,
        [
            "SAY:",
            "- Two maps of our School Fair. Map A and Map B.",
            "- ASK: Turn and tell. Which map would help you find the Cakes? What",
            "  makes it helpful? What makes the other one confusing? 30 sec.",
            "  STEM: Map ... is more helpful because ...",
            "",
            "DO:",
            "- Cold call three pairs. Collect the features on the board: labels,",
            "  a grid, a compass, drawn from above.",
            "",
            "CLICK 1 - Map A.",
            "CLICK 2 - Map B.",
            "CLICK 3 - what helpful maps have.",
            "",
            "TEACHER NOTES:",
            "Giving feedback about what was helpful and what was confusing on a",
            "map is the VC2M3SP02 elaboration. This sets up the fair planning task.",
        ],
        prompt="Which map helps you find the Cakes? Why?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_key(sl, cx, top, cw, ch):
    M.box(sl, cx - 1.05, top + 0.25, 2.10, 1.70, fill=WHITE, edge=CHALK)
    textbox(sl, cx - 0.95, top + 0.28, 1.90, 0.32, "Key", size=15, bold=True,
            color=CHALK)
    for i, (label, picture, colour) in enumerate((("Cakes", "cookie", "8A5A2B"),
                                                  ("Stage", "music", "6B4F9E"),
                                                  ("Games", "game", "6B4F9E"))):
        M.pic(sl, picture, colour, cx - 0.90, top + 0.66 + i * 0.42, 0.36)
        textbox(sl, cx - 0.45, top + 0.66 + i * 0.42, 1.40, 0.36, label, size=14,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
    textbox(sl, cx - 2.10, top + 2.08, 4.20, 0.40, "what each picture means",
            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_symbol(sl, cx, top, cw, ch):
    M.pic(sl, "books", "6B4F9E", cx - 0.55, top + 0.40, 1.10)
    textbox(sl, cx - 2.10, top + 2.08, 4.20, 0.40, "stands for the Book stall",
            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words for planning our own map. Read them with me.",
    "- Key. The box that tells you what each picture means.",
    "- Symbol. A small picture that stands for a real thing.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word.",
    "",
    "TEACHER NOTES:",
    "Session 1 used a key on the classroom map; today students make their own.",
]


def vocab_key(prs):
    def example(sl, x, y, w, h):
        mini_key(sl, x + 2.65, y + 0.05, 0, 0)

    def nonexample(sl, x, y, w, h):
        M.box(sl, x + 0.80, y + 0.70, 3.70, 0.90, fill=WHITE, edge=CHALK)
        textbox(sl, x + 0.80, y + 0.70, 3.70, 0.90, "School Fair", size=30,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE)

    return vocab_card(
        prs, "Key",
        "A box on a map that tells you what each symbol means.",
        ["Each picture has its name.", "Now we can read the map."],
        ["The title names the map,", "but not the pictures."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Key. Say it with me.",
            "- A key unlocks the map: it tells you what each picture means.",
            "- Non-example: the title. It tells you which map it is, but not what",
            "  the pictures mean.",
            "",
            "DO:",
            "- Point back to the classroom key from Session 1.",
        ])


def vocab_symbol(prs):
    def example(sl, x, y, w, h):
        M.pic(sl, "books", "6B4F9E", x + 1.20, y + 0.45, 1.30)
        textbox(sl, x + 2.70, y + 0.80, 2.40, 0.60, "= Book stall", size=24,
                bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        M.pic(sl, "star", "D35400", x + 1.20, y + 0.45, 1.30)
        textbox(sl, x + 2.70, y + 0.55, 2.40, 1.10, ["= Fireworks?", "= Prizes?"],
                size=22, bold=True, color=RED)

    return vocab_card(
        prs, "Symbol",
        "A small picture on a map that stands for a real thing.",
        ["Books stand for the Book", "stall. Easy to guess."],
        ["A star could be lots of", "things. It needs a key."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Symbol. Say it with me.",
            "- A symbol is a small, simple picture that stands for a real thing.",
            "- Non-example: a star with no key. It could mean fireworks or prizes.",
            "  We would have to guess.",
            "",
            "ASK: What symbol would you draw for the canteen? 10 sec. Draw it on",
            "your board. Write it... chin it... show me.",
        ])


# ======================================================================================
# I Do - fix the three mistakes from this week
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        d = fair(sl)
        info_path = M.path_segments(sl, d, "B1", [("E", 3)])
        ice_path = M.path_segments(sl, d, "A3", [("N", 2)])
        return [
            [M.cell_ring(sl, d, "B4", color=GREEN)]
            + step_at(sl, STEP_X, 2.20, 1, "Mia: the Raffle is in 4B. Fix: letter "
                      "first, B4.", w=4.80),
            info_path[0] + [M.cell_ring(sl, d, "E1", color=GREEN)]
            + step_at(sl, STEP_X, 3.25, 2, "Leo: Info, 3 east is D1. Fix: count "
                      "jumps, not the start. E1, the Stage.", w=4.80),
            ice_path[0] + [M.cell_ring(sl, d, "A1", color=GREEN)]
            + step_at(sl, STEP_X, 4.45, 3, "Ava: Ice cream, 2 north is A5. Fix: "
                      "north is up. A1, the Gate.", w=4.80),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.35, 11.60, "Check: letter first. Count the jumps. "
                "North is up the map.", size=19, h=0.60)),
        ]

    return built(
        prs, "I Do: Fix the Mistakes", "teacher", draw,
        [
            "SAY:",
            "- Three students made three mistakes we saw this week. Watch me fix",
            "  each one.",
            "- Mia wrote 4B. Right square, wrong order. Letter first: B4.",
            "- Leo started on the Info, B1, went 3 east and said D1. He counted the",
            "  start square. Jumps: C1, D1, E1. The Stage.",
            "- Ava started at the Ice cream, A3, went 2 north and said A5. North is",
            "  up the map: A2, A1. The Gate.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which mistake is it? The order, the counting, or the direction?",
            "",
            "CHECK (mid-model): before click 3 - boards: Ice cream, 2 north?",
            "Write it... chin it... show me. Expect A1.",
            "",
            "CLICK 1 - Mia, letter first.",
            "CLICK 2 - Leo, count the jumps.",
            "CLICK 3 - Ava, north is up.",
            "CLICK 4 - the three checks.",
            "",
            "TEACHER NOTES:",
            "Review session: explicit teaching revisits the moves students wobbled",
            "on. Use your Session 2 and 3 exit tickets to stress the one your class",
            "missed most.",
        ],
        prompt="Three answers. Three mistakes. Let us fix them.",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_map(sl):
    return fair(sl, x=1.05, y=2.10, cell=0.64, compass=(5.55, 2.50, 0.28))


def hinge_prompt(sl):
    textbox(sl, 6.15, 1.62, 6.10, 0.45, "Show me A, B, C or D on your whiteboard.",
            size=19, color=BLACK)


def hinge_1(prs):
    options = [("A", "Stage"), ("B", "Cakes"), ("C", "Plants"), ("D", "Drinks")]

    def draw(sl):
        hinge_prompt(sl)
        d = hinge_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=24, x0=6.35,
                         step=3.00, w=2.85)
        option_row(sl, options[2:], y=3.20, h=0.80, size=24, x0=6.35, step=3.00,
                   w=2.85)
        return [
            capture(sl, lambda: [ring(sl, top[1][0], top[1][1], 3.05, 0.98)]
                    + answer_banner(sl, 6.35, 4.15, 5.85, "B - the Cakes", size=24,
                                    h=0.62)),
            capture(sl, lambda: [M.column_band(sl, d, "E"), M.row_band(sl, d, 2),
                                 M.cell_ring(sl, d, "E2")]
                    + [textbox(sl, 6.35, 4.85, 5.85, 0.80,
                               ["Along the top to E. Down the side to 2.",
                                "Where they meet: the Cakes."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "What is in square E2?",
        None,
        draw,
        "Reading the number as the column",
        "Students who choose C swap the order: they go 2 along, then down to the "
        "5th row (E is the 5th letter), and land on B5, the Plants. Letter first.",
        [
            "SAY:",
            "- What is in square E2?",
            "- Letter first: along the top. Then the number: down the side.",
            "- Write the letter of your answer. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the column, the row and the square.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "A (Stage, E1) and D (Drinks, F2) slipped one square - keep a finger in",
            "the row and the column.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        d = fair(sl, x=1.00, y=2.55, cell=0.70)
        M.column_band(sl, d, "E")
        M.row_band(sl, d, 2)
        M.cell_ring(sl, d, "E2")
        textbox(sl, 6.60, 2.30, 6.10, 2.80,
                ["1. One finger along the top to E.",
                 "2. Slide it down column E.",
                 "3. Stop at row 2.",
                 "That square is E2: the Cakes."],
                size=21, bold=True, color=CHALK, space_after=12)
        answer_banner(sl, 6.60, 5.40, 6.10, "Along the top, then down: E2",
                      size=24, h=0.66)

    return reteach(
        prs, "Along the Top, Then Down",
        "Find the letter first. Then go down to the number.",
        draw,
        [
            "SAY:",
            "- Finger along the top to E. Slide down column E. Stop at row 2.",
            "- The square is E2. The Cakes.",
            "",
            "DO:",
            "- Students trace on the scaffold map with a finger.",
            "- Try next: B5. Expect the Plants. Then F3. Expect the First aid.",
        ],
    )


# ======================================================================================
# We Do - plan the fair; which path is shorter?
# ======================================================================================

def _stall(sl, d, ref_, picture, colour):
    x, y = d.corner(ref_)
    s = d.cell * 0.52
    return [M.pic(sl, picture, colour, x + (d.cell - s) / 2, y + 0.08, s),
            M.cell_ring(sl, d, ref_, color=GREEN)]


def we_do_1(prs):
    def draw(sl):
        d = fair(sl)
        return [
            capture(sl, lambda: _stall(sl, d, "C4", "recycle", "2F7D4F"))
            + step_at(sl, STEP_X, 2.20, 1, "I do: Bins go 1 square west of the "
                      "Sausages. That is C4.", w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: Lost property goes 1 square "
                    "east of the Info. Where?", w=4.80),
            capture(sl, lambda: _stall(sl, d, "C1", "backpack", "8A5A2B"))
            + step_at(sl, STEP_X, 3.90, 3, "C1.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: the Lucky dip goes 2 squares "
                    "south of the Stage. Where?", w=4.80),
            capture(sl, lambda: _stall(sl, d, "E3", "star", "D35400"))
            + step_at(sl, STEP_X, 5.60, 5, "E3. Check: the square must be "
                      "empty.", w=4.80),
        ]

    return built(
        prs, "We Do: Plan the Fair", "whiteboard", draw,
        [
            "SAY:",
            "- The fair needs three new stalls. Each has a rule.",
            "- I do: Bins go 1 square west of the Sausages. Sausages are D4. West is",
            "  left: C4. It is empty, so the Bins fit.",
            "- ASK: Lost property goes 1 square east of the Info. Where? 15 sec.",
            "  Write it... chin it... show me. EXPECT: C1.",
            "- ASK: The Lucky dip goes 2 squares south of the Stage. Where? 15 sec.",
            "  Write it... chin it... show me. EXPECT: E3.",
            "",
            "DO:",
            "- Cold call after E3: How do you know? Then bounce: Do you agree? Add",
            "  one thing.",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - the Bins, done by the teacher.",
            "CLICK 2 - students place Lost property.",
            "CLICK 3 - C1.",
            "CLICK 4 - students place the Lucky dip.",
            "CLICK 5 - E3.",
            "",
            "TEACHER NOTES:",
            "Application of the week: a landmark, a direction, a distance, then a",
            "grid reference. Designing the layout of a space is the VC2M3SP02",
            "elaboration.",
        ],
        prompt="New stalls for the School Fair. Where does each one go?",
    )


def we_do_2(prs):
    def draw(sl):
        d = fair(sl)
        return [
            capture(sl, lambda: [M.cell_ring(sl, d, "A1", color=GREEN),
                                 M.cell_ring(sl, d, "E5", color=M.PURPLE)])
            + step_at(sl, STEP_X, 2.20, 1, "Ella: the Gate, A1, to the Book stall, "
                      "E5.", w=4.80),
            capture(sl, lambda: [s for seg in M.path_segments(
                sl, d, "A1", [("S", 4), ("E", 4)], numbers=False) for s in seg])
            + step_at(sl, STEP_X, 3.05, 2, "Path 1: 4 south, 4 east. 8 jumps.",
                      w=4.80),
            capture(sl, lambda: [s for seg in M.path_segments(
                sl, d, "A1", [("E", 4), ("S", 4)], color=BLUE, numbers=False)
                for s in seg])
            + step_at(sl, STEP_X, 3.90, 3, "Path 2: 4 east, 4 south. 8 jumps.",
                      w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: which path is shorter? Why?",
                    w=4.80),
            step_at(sl, STEP_X, 5.60, 5, "The same! Both are 8 jumps: 4 east and "
                    "4 south, in any order.", w=4.80),
        ]

    return built(
        prs, "We Do: Which Path Is Shorter?", "whiteboard", draw,
        [
            "SAY:",
            "- Ella wants to go from the Gate to the Book stall.",
            "- Path 1: 4 south, then 4 east. 8 jumps.",
            "- Path 2: 4 east, then 4 south. Also 8 jumps.",
            "- ASK: Which path is shorter? Why? 30 sec. Write it... chin it...",
            "  show me.",
            "  EXPECT: the same - both are 8 jumps.",
            "  STEM: I know ... because ...",
            "",
            "DO:",
            "- Cold call one student to explain. Stretch: Can you find a path that",
            "  is longer? Why is it longer?",
            "",
            "CLICK 1 - the start and the stop.",
            "CLICK 2 - path 1.",
            "CLICK 3 - path 2.",
            "CLICK 4 - students decide.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "Open-ended reasoning: any path that only goes east and south has 4",
            "east jumps and 4 south jumps, so it is always 8. Paths that go back",
            "the other way are longer.",
        ],
        prompt="Two paths for Ella. Which one is shorter?",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def _blocked(sl, d, start, moves, stop_ref):
    """A route drawn in red up to the square where it hits the pond, then an X."""
    made = [s for seg in M.path_segments(sl, d, start, moves, color=RED,
                                         numbers=False) for s in seg]
    cx, cy = d.centre(stop_ref)
    made.append(textbox(sl, cx - 0.30, cy - 0.30, 0.60, 0.60, "X", size=30,
                        bold=True, color=RED, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE))
    return made


def hinge_2(prs):
    options = [("A", "3 east, 3 south"), ("B", "3 south, 3 east"),
               ("C", "2 east, 3 south, 1 east"), ("D", "3 east, 2 south")]

    def draw(sl):
        hinge_prompt(sl)
        d = hinge_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=17, x0=6.35,
                         step=3.00, w=2.85)
        option_row(sl, options[2:], y=3.20, h=0.80, size=15, x0=6.35, step=3.00,
                   w=2.85)
        return [
            capture(sl, lambda: [ring(sl, top[1][0], top[1][1], 3.05, 0.98)]
                    + answer_banner(sl, 6.35, 4.15, 5.85, "B - 3 south, 3 east",
                                    size=24, h=0.62)),
            capture(sl, lambda: [s for seg in M.path_segments(
                sl, d, "A1", [("S", 3), ("E", 3)], color=GREEN) for s in seg]
                + _blocked(sl, d, "A1", [("E", 3), ("S", 1)], "D2")
                + [textbox(sl, 6.35, 4.85, 5.85, 0.80,
                           ["A walks into the pond at D2.",
                            "B goes around it."],
                           size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Gate to Sausages: which path works?",
        None,
        draw,
        "Counting jumps but not checking the map",
        "Students who choose A count the right number of jumps but never look at "
        "the map. That path walks into the pond at D2. Trace every path first.",
        [
            "SAY:",
            "- Which path takes us from the Gate, A1, to the Sausages, D4?",
            "- Trace each path with your finger. Is anything in the way?",
            "- Write the letter of your answer. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the path that works, and the one that hits the pond.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criteria 2 and 3. Thumbs up, sideways or",
            "down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "C walks into the pond at C2. D stops in the pond at D3.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        d = fair(sl)
        _blocked(sl, d, "A1", [("E", 3), ("S", 1)], "D2")
        M.path_segments(sl, d, "A1", [("S", 3), ("E", 3)], color=GREEN)
        textbox(sl, 6.60, 2.30, 6.10, 2.80,
                ["1. Trace the path with your finger.",
                 "2. Is anything in the way?",
                 "3. Yes? Go around it.",
                 "South first, then east: it works."],
                size=21, bold=True, color=CHALK, space_after=12)
        answer_banner(sl, 6.60, 5.40, 6.10, "Trace it before you trust it",
                      size=24, h=0.66)

    return reteach(
        prs, "Check the Path",
        "A path only works if you can really walk it.",
        draw,
        [
            "SAY:",
            "- The red path walks into the pond. The green path goes around it.",
            "- Before you write a path, trace it with your finger and check.",
            "",
            "DO:",
            "- Students trace both paths on the scaffold map.",
            "- Try next: the Gate to the Book stall, E5. Expect 4 south, 4 east.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

YOU_DO_PARTS = [
    dict(tier="mild", label="Part 1", blurb="Find it",
         steps=["First, find the square.", "Next, look at it.",
                "Then, name the place."],
         example=["What is in E1?", "The Stage."],
         questions=[("What is in F2?", "Drinks"),
                    ("Gate, 1 east?", "Info"),
                    ("Book stall, 1 east?", "Car park")]),
    dict(tier="warm", label="Part 2", blurb="New stalls", q_size=14,
         steps=["First, find the place.", "Next, move the squares.",
                "Then, draw its symbol."],
         example=["Lemonade: 1 east of", "the Stage. F1."],
         questions=[("Popcorn: 1 south of Face paint?", "B3"),
                    ("Fairy floss: 1 west of Games?", "E4"),
                    ("Bubbles: 2 east of Bike park?", "C5")]),
    dict(tier="warm", label="Part 3", blurb="Routes",
         steps=["First, find both places.", "Next, check the pond.",
                "Then, write the path."],
         example=["Gate to Face paint:", "1 east, 1 south."],
         questions=[("Bike park to Sausages?", "3 east, 1 north"),
                    ("Ice cream to First aid?", "1 south, 5 east, 1 north"),
                    ("Drinks to Cakes to Stage?", "1 west, then 1 north")]),
]

M.check(M.at("fair", "F2") == "Drinks", "a")
M.check(M.at("fair", M.walk("fair", "A1", [("E", 1)])) == "Info", "b")
M.check(M.at("fair", M.walk("fair", "E5", [("E", 1)])) == "Car park", "c")
M.check(M.walk("fair", "E1", [("E", 1)]) == "F1" and M.at("fair", "F1") is None,
        "ex lemonade")
M.check(M.walk("fair", "B2", [("S", 1)]) == "B3" and M.at("fair", "B3") is None, "d")
M.check(M.walk("fair", "F4", [("W", 1)]) == "E4" and M.at("fair", "E4") is None, "e")
M.check(M.walk("fair", "A5", [("E", 2)]) == "C5" and M.at("fair", "C5") is None, "f")
M.check(M.walk("fair", "A1", [("E", 1), ("S", 1)]) == "B2", "ex route")
M.check(M.walk("fair", "A5", [("E", 3), ("N", 1)]) == "D4", "g")
M.check(M.walk("fair", "A3", [("S", 1), ("E", 5), ("N", 1)]) == "F3", "h")
M.check(M.at("fair", "F3") == "First aid", "h place")
M.check(M.walk("fair", "F2", [("W", 1)]) == "E2" and
        M.walk("fair", "E2", [("N", 1)]) == "E1", "i")


def you_do_1(prs):
    return you_do_map(
        prs, "Your Turn (1 of 2): Plan the School Fair", "fair", YOU_DO_PARTS,
        grid=True, compass=True,
        top_line="Use the map. Work in your grid book. Start with Part 1.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every question uses the School Fair map. You choose the move: find a",
            "  square, place a stall, or write a route.",
            "- Part 2: you are the planner. Draw your own symbol for each new stall",
            "  and add it to a key in your grid book.",
            "- Part 3: check every route for the pond before you write it.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose C in Hinge 1, or A in Hinge 2.",
            "- Print the Enabling Scaffold for students who need the map on paper",
            "  with a fill-in route frame.",
            "- Feedback names the step: You traced it first - that is how you",
            "  spotted the pond.",
            "",
            "TEACHER NOTES:",
            "Part 1: (a) Drinks (b) Info (c) Car park.",
            "Part 2: (d) Popcorn B3 (e) Fairy floss E4 (f) Bubbles C5 - each must be",
            "an empty square. Each",
            "student also draws their own symbol for each stall and adds it to a",
            "key in the grid book - accept any clear symbol (VC2M3SP02 create).",
            "Part 3: (g) 3 east, 1 north - or 1 north, 3 east. (h) 1 south, 5 east,",
            "1 north (the pond blocks 5 east). (i) 1 west to the Cakes, then 1",
            "north to the Stage. Accept any route that works.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (h) answered 5 east: ask them to trace it. Where do they get wet?",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    cell = 0.42
    g = M.coord_grid(sl, x + 0.45, y + 0.30, 5, cell, size=12)
    ox, oy = g["origin"]
    corners = [(1, 1), (1, 3), (4, 3), (4, 1)]
    for (ax, ay), (bx, by) in zip(corners, corners[1:] + corners[:1]):
        M.line(sl, ox + ax * cell, oy - ay * cell, ox + bx * cell, oy - by * cell,
               color=M.PATH, width=3.0)
    for px, py in corners:
        M.coord_point(sl, ox, oy, cell, px, py, None, M.RED)
    textbox(sl, x + 2.95, y + 0.20, 2.30, 2.60,
            ["Stage corners:", "(1, 1), (1, 3),", "(4, 3), (4, 1).",
             "Join in order.", "4 - 1 = 3 wide."],
            size=14, bold=True, color=CHALK, space_after=3)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, plot each point: across, then up.",
         "Next, join the points in order.",
         "Then, count how far each side goes."],
        _ex_extension,
        [
            ("Plot (2, 1), (2, 4), (5, 4), (5, 1). Join them. What shape? How "
             "wide and how tall?",
             "a square: 3 wide and 3 tall"),
            ("The flag is at (3, 6). You are at (3, 2). Describe your move.",
             "4 up (north)"),
            ("Write coordinates for a triangle tent for a partner to draw. Swap "
             "and check.",
             "e.g. (6, 1), (8, 1), (7, 3)"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Fair planners use coordinates to draw stalls exactly.",
            "- Look at the worked example: four corners, joined in order, make the",
            "  stage. From across 1 to across 4 is 3 wide.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) a square, 3 wide (2 to 5) and 3 tall (1 to 4).",
            "(k) 4 up, or 4 north - the across number stays 3. (l) Open: any 3",
            "points not in a line; the partner's drawing must match.",
            "Level 5 descriptor VC2M5SP02: construct with coordinates and describe",
            "movement; re-create a drawing from a list of coordinates.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- (j) called a rectangle: yes - a special one. All sides are 3, so",
            "  it is a square.",
        ],
        blurb="Level 5: coordinates",
        worked_heading="Worked example - draw it from coordinates",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Space: Plan the School Fair",
    header_notes=[
        "SAY:",
        "- This week we read maps, used grid references and followed paths.",
        "- Today we use all of it to plan a School Fair.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 4 of 4: the review and application session. No",
        "new concept. The I Do and hinges revisit the week's three wobbles:",
        "letter first, count the jumps, north is up. The core task is",
        "application on one map.",
        "Next week: the Camp Mapping CAT uses the same grid conventions.",
        "There is no number fluency this week (PLC fluency skipped).",
        "",
        "DECISION POINTS: Hinge 1 (letter first), Hinge 2 (check the path),",
        "Exit Ticket.",
    ],
    review_focus="Multiplication and Division Facts to 10 x 10",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Multiplication and division facts.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk - about 4 minutes.",
    ],
    reviews=[daily_review, do_now],
    launch_title="Prior Knowledge: A Helpful Map",
    launch_materials="Whiteboards and grid books",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and a partner.",
        "",
        "DO:",
        "- Pairs sit together for the turn and tell.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 4)),
    intention="We are learning to use maps, grid references and directions "
              "together to plan and solve problems.",
    criteria=["find places on a map and follow a short path.",
              "use grid references and compass directions to say where things "
              "are.",
              "plan a stall or route, and check it works."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: planners use maps like this for fairs, camps and",
        "  shows - including our camp next week.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2SP02), so it is in reach for",
        "everyone.",
    ],
    word_a="Key",
    word_b="Symbol",
    mini_a=mini_key,
    mini_b=mini_symbol,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_key,
    vocab_b=vocab_symbol,
    explore_title="Plan the School Fair",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slide and the grid book - no printing needed.",
        "- Print the Enabling Scaffold for students who need the map on paper.",
        "  The Extension is optional.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[we_do_1, we_do_2],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Use the grid.",
    exit_draw=exit_grids(0),
    exit_questions=("Mai is at B4. She walks 4 squares east, then 1 square north. "
                    "Where is she?",
                    "Write one tip that makes a map easy to read."),
    exit_blanks=["My answer: ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 1. F3 (east to F4, then north to F3). 2. e.g. draw it from",
        "above; add a key; letters across and numbers down; add a compass.",
        "",
        "WATCH FOR:",
        "- Question 1 is the one to sort by: F5 means north and south swapped;",
        "  E3 means a counting slip.",
        "",
        "USE THE BOARDS for next week's Camp Mapping CAT:",
        "- Note students who still swap the order or the direction. Give them a",
        "  quick warm-up with the Session 2 and 3 scaffolds before the CAT.",
    ],
    reflect_criteria=["I can find places and follow a path.",
                      "I can use grid references and directions.",
                      "I can plan a stall or route and check it."],
    reflect_question="Turn and talk: which map skill helped you most today? What "
                     "will you do next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: which map skill helped you most today?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: letter first, count the jumps, north is up, trace the path.",
        "Next week's camp CAT uses all of these.",
    ],
)
