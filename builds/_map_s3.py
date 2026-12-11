"""
Session 3 - Move it: Pathways and Directions (Year 3/4, Term 4 Week 6).

Core: VC2M4SP03 - use grid references and directions to locate and describe
positions and pathways; VC2M3SP02 - landmarks relative to each other.
Floor: VC2M2SP02 - move positions by following directions and pathways (count
jumps on a grid mat; quarter turns).
Ceiling: VC2M5SP02 - use coordinates and directional language to describe
movement.

The session turns on two things: count the jumps, not the start square, and
north is up the map (so the row number gets smaller going north). Hinge 1 checks
counting jumps; Hinge 2 checks north and south.
"""

from pptx.enum.shapes import MSO_SHAPE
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

M.check(M.walk("gardens", "A5", [("N", 3), ("E", 3)]) == "D2", "I Do path")
M.check(M.at("gardens", "D2") == "Cafe", "I Do cafe")
M.check(M.at("gardens", "C4") == "Lake", "east first hits the lake")
M.check(M.walk("gardens", "B2", [("E", 2)]) == "D2", "hinge 1")
M.check(M.at("gardens", "B4") == "Playground", "hinge 1 option C")
M.check(M.walk("gardens", "A1", [("E", 2)]) == "C1", "we do 1 teacher")
M.check(M.at("gardens", "C1") == "Cactuses", "we do 1 cactus")
M.check(M.walk("gardens", "D2", [("E", 1), ("S", 1)]) == "E3", "we do 1 cafe")
M.check(M.at("gardens", "E3") == "Sundial", "sundial")
M.check(M.walk("gardens", "F2", [("S", 2)]) == "F4", "we do 1 herb")
M.check(M.at("gardens", "F4") == "Picnic area", "picnic")
M.check(M.walk("gardens", "B4", [("S", 1), ("E", 3), ("N", 2)]) == "E3", "we do 2")
M.check(M.walk("gardens", "B4", [("N", 2), ("E", 3), ("S", 1)]) == "E3", "we do 2b")
M.check(M.walk("gardens", "A5", [("E", 1), ("N", 3)]) == "B2", "hinge 2")
M.check(M.walk("mat", "A4", [("R", 3)]) == "D4", "reteach 1")


# ======================================================================================
# Daily Review - algebra: number patterns using multiplication
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Number Patterns",
        "Continue each pattern, or say its rule.",
        [
            {"q": "5, 10, 15, 20, __, __", "a": "25, 30"},
            {"q": "Rule? 3, 6, 9, 12", "a": "x 3: 3 x 1, 3 x 2, 3 x 3..."},
            {"q": "1 bike, 2 wheels. 7 bikes?", "a": "14 wheels (7 x 2)"},
            {"q": "Make one: first 4 multiples of 4", "a": "4, 8, 12, 16"},
        ],
        [
            "SAY:",
            "- Daily Review. Algebra: number patterns.",
            "- Find what happens each time. Then keep it going.",
            "- Number 3: each bike adds 2 wheels. 7 groups of 2.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- About 40 seconds per question, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of repeating patterns using multiplication. Recall,",
            "not new teaching - keep it to 4 minutes.",
            "",
            "WATCH FOR:",
            "- Number 4 is a create task: 4 x 1, 4 x 2, 4 x 3, 4 x 4. Boards",
            "  showing 4, 5, 6, 7 counted on by ones - ask: what do we multiply by?",
        ],
        question_size=24,
        answer_size=22,
    )


# ======================================================================================
# Do Now - Session 2 content, one item with an error to fix
# ======================================================================================

M.check(M.ref("show", "Games") == "E3" and M.ref("show", "Rides") == "F2", "do now")


def do_now(prs):
    return do_now_map(
        prs, "Grid References", "show",
        [("What is the grid reference for the Games?", "E3."),
         ("Ali says the Rides are in 2F. Fix it.",
          "F2. Letter first, then number.")],
        [
            "SAY:",
            "- Do Now. Show Day from Session 2. Answer on your whiteboard.",
            "- Number 2 has a mistake. Find it, then fix it.",
            "- Write it... chin it... show me.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the fix for number 2.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of this week's Session 2 (VTLM 2.0 Do Now): letter",
            "first, then number. About 3 minutes.",
        ])


# ======================================================================================
# Launch - which way is right?
# ======================================================================================

def robot(sl, cx, cy, facing, d=0.95):
    """A round robot with a pointer showing the way it faces (0 = up the map)."""
    body = M.box(sl, cx - d / 2, cy - d / 2, d, d, fill=M.RGBColor(0x45, 0x7B, 0x9D),
                 edge=CHALK, kind=MSO_SHAPE.OVAL)
    nose = M.box(sl, cx - 0.17, cy - d / 2 - 0.02, 0.34, 0.36, fill=M.PATH,
                 edge=None, kind=MSO_SHAPE.ISOSCELES_TRIANGLE)
    # rotate the nose round the robot's centre
    import math
    a = math.radians(facing)
    nx = cx + math.sin(a) * (d / 2 - 0.16)
    ny = cy - math.cos(a) * (d / 2 - 0.16)
    nose.left = M.Inches(nx - 0.17)
    nose.top = M.Inches(ny - 0.18)
    nose.rotation = facing
    return [body, nose]


def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: robot(sl, 2.40, 3.40, 0)
                    + [M.line(sl, 2.95, 3.40, 4.20, 3.40, color=GREEN, width=4.0,
                              arrow=True),
                       textbox(sl, 1.10, 4.20, 3.60, 0.90,
                               ["Facing up the map.", "Turn right: this way."],
                               size=18, bold=True, color=CHALK,
                               align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: robot(sl, 10.60, 3.40, 180)
                    + [M.line(sl, 10.05, 3.40, 8.80, 3.40, color=RED, width=4.0,
                              arrow=True),
                       textbox(sl, 8.80, 4.20, 3.60, 0.90,
                               ["Facing down the map.", "Turn right: THIS way!"],
                               size=18, bold=True, color=CHALK,
                               align=PP_ALIGN.CENTER)]),
            M.compass_rose(sl, 6.55, 3.40, r=0.62, size=20, gap=0.22),
            capture(sl, lambda: rule_banner(
                sl, 0.95, 5.90, 11.40,
                "North, east, south and west stay the same, whichever way you face.",
                size=19, h=0.62)),
        ]

    return built(
        prs, "Which Way Is Right?", "materials", draw,
        [
            "SAY:",
            "- This robot faces up the map. I tell it: turn right. It goes this way.",
            "- This robot faces down the map. Turn right - and it goes the other",
            "  way!",
            "- Right and left change when you turn around. So map makers use a",
            "  compass: north, east, south and west never change.",
            "- ASK: Turn and tell. Why could 'turn right' send a friend the wrong",
            "  way? 20 sec.",
            "",
            "DO:",
            "- Stand two students back to back. Both turn right - they point",
            "  opposite ways.",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - the robot facing up.",
            "CLICK 2 - the robot facing down.",
            "CLICK 3 - the compass.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Giving and following movement instructions with turns (quarter turn",
            "right, clockwise) is the Level 2 VC2M2SP02 elaboration. Compass",
            "directions are the Level 4 'directions' in VC2M4SP03.",
        ],
        prompt="Two robots hear 'turn right'. Do they go the same way?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_compass(sl, cx, top, cw, ch):
    M.compass_rose(sl, cx, top + 0.98, r=0.52, size=18, gap=0.20)
    textbox(sl, cx - 2.10, top + 2.15, 4.20, 0.40, "north is at the top", size=15,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


def _mini_path(sl, x, y, cell):
    M.mini_grid(sl, x, y, 4, 3, cell, size=12)
    M.line(sl, x + cell * 0.5, y + cell * 2.5, x + cell * 0.5, y + cell * 0.62,
           color=M.PATH, width=3.5, arrow=True)
    M.line(sl, x + cell * 0.5, y + cell * 0.5, x + cell * 3.38, y + cell * 0.5,
           color=M.PATH, width=3.5, arrow=True)
    M.box(sl, x + 0.05, y + cell * 2 + 0.05, cell - 0.10, cell - 0.10, fill=None,
          edge=GREEN, width=3.0)


def mini_pathway(sl, cx, top, cw, ch):
    _mini_path(sl, cx - 0.95, top + 0.45, 0.48)
    textbox(sl, cx - 2.10, top + 2.15, 4.20, 0.40, "start, which way, how far",
            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Compass. It shows north, east, south and west.",
    "- Pathway. The way you travel from one place to another.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word.",
    "",
    "TEACHER NOTES:",
    "Clockwise from the top: North, East, South, West - Never Eat Soggy",
    "Weet-Bix.",
]


def vocab_compass(prs):
    return vocab_card(
        prs, "Compass",
        "Shows north, east, south and west. On our maps, north is at the top.",
        ["North is up the map.", "East is to the right."],
        ["Left and right change", "when you turn around."],
        example_draw=lambda sl, x, y, w, h: M.compass_rose(
            sl, x + 2.65, y + 1.30, r=0.85, size=22, gap=0.25),
        nonexample_draw=lambda sl, x, y, w, h: (
            robot(sl, x + 1.55, y + 1.20, 0) + robot(sl, x + 3.85, y + 1.20, 180)
            + [M.line(sl, x + 1.55, y + 1.85, x + 2.35, y + 1.85, color=RED,
                      width=3.0, arrow=True),
               M.line(sl, x + 3.85, y + 1.85, x + 3.05, y + 1.85, color=RED,
                      width=3.0, arrow=True),
               textbox(sl, x + 0.55, y + 2.10, 4.20, 0.40, "both 'turn right'",
                       size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)]),
        note_lines=[
            "SAY:",
            "- Compass. Say it with me.",
            "- A compass shows four directions. North is at the top of our maps,",
            "  east to the right, south at the bottom, west to the left.",
            "- Non-example: left and right. They change when you turn around.",
            "",
            "DO:",
            "- Point north (to the front of the room). Point east, south, west.",
            "  Call them out quickly and students point.",
        ])


def vocab_pathway(prs):
    def example(sl, x, y, w, h):
        _mini_path(sl, x + 1.50, y + 0.40, 0.75)

    def nonexample(sl, x, y, w, h):
        M.mini_grid(sl, x + 1.50, y + 0.40, 4, 3, 0.75, size=12)
        M.box(sl, x + 1.50 + 0.75 + 0.06, y + 0.40 + 0.75 + 0.06, 1.38, 0.63,
              fill=M.WATER, edge=M.WATER_EDGE, kind=MSO_SHAPE.ROUNDED_RECTANGLE)
        textbox(sl, x + 2.25, y + 1.27, 1.50, 0.40, "lake", size=14, bold=True,
                italic=True, color=M.WATER_INK, align=PP_ALIGN.CENTER)
        M.line(sl, x + 1.50 + 0.375, y + 0.40 + 1.875, x + 1.50 + 2.80,
               y + 0.40 + 0.60, color=RED, width=3.5, arrow=True)

    return vocab_card(
        prs, "Pathway",
        "The way you travel from one place to another: start, which way, how far, "
        "stop.",
        ["North 2, then east 3.", "It goes around things."],
        ["It cuts across the lake.", "No one can walk there!"],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Pathway. Say it with me.",
            "- A pathway has a start, a direction, a distance and a stop.",
            "- Non-example: a line straight through the lake. A real path goes",
            "  around things in the way.",
            "",
            "ASK: What is a pathway you take at school? 10 sec. Turn and tell.",
            "EXPECT: from the classroom to the canteen, past the library.",
        ])


# ======================================================================================
# I Do - describe a path
# ======================================================================================

def gardens(sl, x=1.00, y=2.55, cell=0.70, **kw):
    return M.grid_map(sl, "gardens", x, y, cell, compass="cell", **kw)


def i_do_1(prs):
    def draw(sl):
        d = gardens(sl)
        segs = M.path_segments(sl, d, "A5", [("N", 3), ("E", 3)])
        return [
            [M.cell_ring(sl, d, "A5", color=GREEN)]
            + step_at(sl, STEP_X, 2.20, 1, "Start: the Main gate, A5.", w=4.80),
            segs[0] + step_at(sl, STEP_X, 3.05, 2, "Go 3 squares north. Count the "
                              "jumps: 1, 2, 3. Now in A2.", w=4.80),
            segs[1] + step_at(sl, STEP_X, 3.90, 3, "Go 3 squares east: B2, C2, "
                              "D2.", w=4.80),
            [M.cell_ring(sl, d, "D2")]
            + step_at(sl, STEP_X, 4.75, 4, "Stop: the Cafe, D2.", w=4.80),
            step_at(sl, STEP_X, 5.60, 5, "Why not east first? The lake is in the "
                    "way.", w=4.80),
            capture(sl, lambda: rule_banner(
                sl, 1.00, 6.40, 11.60, "A path: start, which way, how far, stop. "
                "Check it misses the lake!", size=18, h=0.58)),
        ]

    return built(
        prs, "I Do: Describe a Path", "teacher", draw,
        [
            "SAY:",
            "- Watch me describe the path from the Main gate to the Cafe.",
            "- I start at the Main gate, A5.",
            "- I go north - up the map. I count the jumps: 1, 2, 3. I am in A2.",
            "- Then east - to the right, past the Fountain. 1, 2, 3. B2, C2, D2.",
            "  The Cafe.",
            "- So: 3 north, then 3 east.",
            "- Why not go east first? Watch - D4 and D3 are the lake.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which way is north? Up the map. The row numbers get smaller.",
            "- Did I count the start square? No - only the jumps.",
            "",
            "CHECK (mid-model): before click 3 - boards: where am I after 3 north?",
            "Write it... chin it... show me. Expect A2.",
            "",
            "CLICK 1 - the start.",
            "CLICK 2 - 3 north.",
            "CLICK 3 - 3 east.",
            "CLICK 4 - the stop.",
            "CLICK 5 - why not east first.",
            "CLICK 6 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. The jump counters on the map are the strategy",
            "students copy: count the jumps, never the start square.",
        ],
        prompt="How do we get from the Main gate to the Cafe?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_map(sl):
    return gardens(sl, x=1.05, y=2.10, cell=0.64)


def hinge_prompt(sl):
    textbox(sl, 6.15, 1.62, 6.10, 0.45, "Show me A, B, C or D on your whiteboard.",
            size=19, color=BLACK)


def hinge_1(prs):
    options = [("A", "C2"), ("B", "D2 - Cafe"), ("C", "B4 - Playground"),
               ("D", "E2")]

    def draw(sl):
        hinge_prompt(sl)
        d = hinge_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=20, x0=6.15,
                         step=3.10, w=2.95)
        option_row(sl, options[2:], y=3.20, h=0.80, size=20, x0=6.15, step=3.10,
                   w=2.95)
        return [
            capture(sl, lambda: [ring(sl, top[1][0], top[1][1], 3.15, 0.98)]
                    + answer_banner(sl, 6.15, 4.15, 6.05, "B - D2, the Cafe",
                                    size=24, h=0.62)),
            capture(sl, lambda: [M.cell_ring(sl, d, "B2", color=GREEN)]
                    + [s for seg in M.path_segments(sl, d, "B2", [("E", 2)])
                       for s in seg]
                    + [textbox(sl, 6.15, 4.85, 6.05, 0.80,
                               ["Jump 1 lands on C2. Jump 2 lands on D2.",
                                "The start square is not a jump."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "From B2, go 2 squares east. Where?",
        None,
        draw,
        "Counting the start square",
        "Students who choose A count the square they start on as 1. Count the "
        "jumps, not the squares: jump 1 lands on C2, jump 2 lands on D2.",
        [
            "SAY:",
            "- Start at B2, the Fountain. Go 2 squares east. Where are you?",
            "- Finger on B2. Count the jumps.",
            "- Write the letter of your answer. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the two jumps on the map.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the We Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criteria 1 and 2. Thumbs up, sideways or",
            "down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "C (B4): moved south 2, not east - the direction is the mistake.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        d = M.grid_map(sl, "mat", 1.55, 2.60, 0.95)
        M.path_segments(sl, d, "A4", [("R", 3)])
        M.cell_ring(sl, d, "D4", color=GREEN)
        textbox(sl, 6.40, 2.30, 6.30, 2.70,
                ["Your finger starts on the star.",
                 "That is not a jump.",
                 "Jump 1, jump 2, jump 3.",
                 "You land on D4."],
                size=21, bold=True, color=CHALK, space_after=12)
        answer_banner(sl, 6.40, 5.30, 6.30, "3 jumps east: D4", size=26, h=0.66)

    return reteach(
        prs, "Count the Jumps",
        "Hop your finger along. Say each jump out loud.",
        draw,
        [
            "SAY:",
            "- Put your finger on the star. You are standing still - that is not a",
            "  jump.",
            "- Hop: 1, 2, 3. Each hop lands in a new square. We stop on D4.",
            "",
            "DO:",
            "- On the floor grid, a student stands on the start and hops while the",
            "  class counts.",
            "- Try next: start on the star, 2 jumps up. Expect A2.",
        ],
    )


# ======================================================================================
# We Do - follow the path; write the path
# ======================================================================================

def we_do_1(prs):
    def draw(sl):
        d = gardens(sl)
        return [
            capture(sl, lambda: [s for seg in M.path_segments(sl, d, "A1", [("E", 2)])
                                 for s in seg] + [M.cell_ring(sl, d, "C1", color=GREEN)])
            + step_at(sl, STEP_X, 2.20, 1, "I do: Roses, 2 east. The "
                      "Cactuses, C1.", w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: Cafe, 1 east, then 1 south. "
                    "Where?", w=4.80),
            capture(sl, lambda: [s for seg in M.path_segments(
                sl, d, "D2", [("E", 1), ("S", 1)]) for s in seg]
                + [M.cell_ring(sl, d, "E3", color=GREEN)])
            + step_at(sl, STEP_X, 3.90, 3, "E3, the Sundial.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: Herbs, 2 south. Where?",
                    w=4.80),
            capture(sl, lambda: [s for seg in M.path_segments(sl, d, "F2", [("S", 2)])
                                 for s in seg] + [M.cell_ring(sl, d, "F4", color=GREEN)])
            + step_at(sl, STEP_X, 5.60, 5, "F4, the Picnic area.", w=4.80),
        ]

    return built(
        prs, "We Do: Follow the Path", "whiteboard", draw,
        [
            "SAY:",
            "- I will do the first one. Roses, 2 east: jump 1, jump 2. The",
            "  Cactuses, C1.",
            "- ASK: Start at the Cafe. 1 east, then 1 south. Where are you? 15 sec.",
            "  Write it... chin it... show me.",
            "  EXPECT: E3, the Sundial.",
            "- ASK: Start at the Herbs. 2 south. Where? 15 sec.",
            "  Write it... chin it... show me. EXPECT: F4, the Picnic area.",
            "",
            "DO:",
            "- Cold call after the Sundial: How do you know? Then bounce: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - the Roses path, done by the teacher.",
            "CLICK 2 - students follow the Cafe path.",
            "CLICK 3 - the Sundial.",
            "CLICK 4 - students follow the Herbs path.",
            "CLICK 5 - the Picnic area.",
            "",
            "TEACHER NOTES:",
            "Faded worked example. Feedback names the strategy: You counted the",
            "jumps, not the start square.",
        ],
        prompt="Botanic Gardens. Follow each path. Where do you stop?",
    )


def we_do_2(prs):
    def draw(sl):
        d = gardens(sl)
        x1, y1 = d.centre("B4")
        x2, y2 = d.centre("C4")
        return [
            capture(sl, lambda: [M.cell_ring(sl, d, "B4", color=GREEN),
                                 M.cell_ring(sl, d, "E3", color=M.PURPLE)])
            + step_at(sl, STEP_X, 2.20, 1, "Start: Playground, B4. Stop: Sundial, "
                      "E3.", w=4.80),
            capture(sl, lambda: [M.line(sl, x1 + 0.15, y1, x2, y2, color=RED,
                                        width=4.0, arrow=True),
                                 textbox(sl, x2 - 0.30, y2 - 0.30, 0.60, 0.60, "X",
                                         size=30, bold=True, color=RED,
                                         align=PP_ALIGN.CENTER,
                                         anchor=MSO_ANCHOR.MIDDLE)])
            + step_at(sl, STEP_X, 3.05, 2, "3 east, 1 north? No - C4 is the lake!",
                      w=4.80),
            step_at(sl, STEP_X, 3.90, 3, "Boards: write a path that goes around "
                    "the lake.", w=4.80),
            capture(sl, lambda: [s for seg in M.path_segments(
                sl, d, "B4", [("S", 1), ("E", 3), ("N", 2)], numbers=False)
                for s in seg])
            + step_at(sl, STEP_X, 4.75, 4, "e.g. 1 south, 3 east, 2 north.", w=4.80),
            capture(sl, lambda: [s for seg in M.path_segments(
                sl, d, "B4", [("N", 2), ("E", 3), ("S", 1)], color=BLUE,
                numbers=False) for s in seg])
            + step_at(sl, STEP_X, 5.60, 5, "Or 2 north, 3 east, 1 south. More than "
                      "one path works!", w=4.80),
        ]

    return built(
        prs, "We Do: Write the Path", "whiteboard", draw,
        [
            "SAY:",
            "- Start at the Playground, B4. We want the Sundial, E3.",
            "- Could I go 3 east, then 1 north? Watch: the first jump lands in the",
            "  lake. That path does not work.",
            "- ASK: Write a path that goes around the lake. 30 sec.",
            "  Write it... chin it... show me.",
            "  EXPECT: 1 south, 3 east, 2 north.",
            "  ACCEPT: 2 north, 3 east, 1 south - any path that misses the lake.",
            "",
            "DO:",
            "- Partners swap boards and test each other's path with a finger.",
            "- Cold call a pair with a different path: How do you know it works?",
            "",
            "CLICK 1 - the start and the stop.",
            "CLICK 2 - the path into the lake.",
            "CLICK 3 - students write a path.",
            "CLICK 4 - one path that works.",
            "CLICK 5 - another path that works.",
            "",
            "TEACHER NOTES:",
            "Writing directions with grid references for a friend to follow is the",
            "VC2M4SP03 elaboration. Success criterion 3.",
        ],
        prompt="Write the path from the Playground to the Sundial.",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "1 east, 3 north"), ("B", "1 east, 3 south"),
               ("C", "3 north, 1 west"), ("D", "2 east, 4 north")]

    def draw(sl):
        hinge_prompt(sl)
        d = hinge_map(sl)
        top = option_row(sl, options[:2], y=2.30, h=0.80, size=19, x0=6.15,
                         step=3.10, w=2.95)
        option_row(sl, options[2:], y=3.20, h=0.80, size=19, x0=6.15, step=3.10,
                   w=2.95)
        return [
            capture(sl, lambda: [ring(sl, top[0][0], top[0][1], 3.15, 0.98)]
                    + answer_banner(sl, 6.15, 4.15, 6.05, "A - 1 east, 3 north",
                                    size=24, h=0.62)),
            capture(sl, lambda: [s for seg in M.path_segments(
                sl, d, "A5", [("E", 1), ("N", 3)]) for s in seg]
                + [M.cell_ring(sl, d, "B2", color=GREEN)]
                + [textbox(sl, 6.15, 4.85, 6.05, 0.80,
                           ["North is up the map.",
                            "Going north, the numbers get smaller: 5, 4, 3, 2."],
                           size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which path: Main gate to Fountain?",
        None,
        draw,
        "Mixing up north and south",
        "Students who choose B go up the map but call it south, because the row "
        "numbers get smaller. North is always up the map, whatever the numbers do.",
        [
            "SAY:",
            "- Which path goes from the Main gate, A5, to the Fountain, B2?",
            "- Test each one with your finger on the map.",
            "- Write the letter of your answer. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs and Ds.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the path on the map.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose A: How do you know? Then the",
            "class: Do you agree? Add one thing.",
            "D counts the start square (2 east, 4 north). C goes west - off the map.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        M.compass_rose(sl, 3.30, 4.20, r=1.20, size=30, gap=0.32)
        textbox(sl, 6.40, 2.30, 6.30, 2.80,
                ["North is at the top of the map.",
                 "Clockwise: North, East, South, West.",
                 "Never Eat Soggy Weet-Bix.",
                 "Going north, the numbers count down: 5, 4, 3.",
                 "Still north!"],
                size=21, bold=True, color=CHALK, space_after=12)
        answer_banner(sl, 6.40, 5.45, 6.30, "North: up the map", size=26, h=0.66)

    return reteach(
        prs, "North, East, South, West",
        "Say them clockwise, starting at the top.",
        draw,
        [
            "SAY:",
            "- North is at the top of the map. Say it with me: North, East, South,",
            "  West - Never Eat Soggy Weet-Bix.",
            "- Stand and face north. Make a quarter turn clockwise. Now you face",
            "  east. Another quarter turn: south.",
            "",
            "DO:",
            "- Whole class stands and turns on your call.",
            "- Going north the row numbers get smaller - 5, 4, 3 - but it is still",
            "  north: up the map.",
            "- Try next: Main gate A5, 2 north. Expect A3.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

YOU_DO_PARTS = [
    dict(tier="mild", label="Part 1", blurb="One move",
         steps=["First, find the start.", "Next, count the jumps.",
                "Then, name the place."],
         example=["Gate, 1 east:", "the Cafe."],
         questions=[("Cafe, 1 north?", "Petting zoo"),
                    ("Farmyard, 1 south?", "Playground"),
                    ("Aviary, 2 east?", "Picnic area")]),
    dict(tier="warm", label="Part 2", blurb="Two moves",
         steps=["First, do move 1.", "Next, do move 2.",
                "Then, write the square."],
         example=["Gate: 1 east, 3 north:", "B2, Butterflies."],
         questions=[("Cafe: 2 east, 3 north?", "D2, Aquarium"),
                    ("Car park: 2 north, 1 west?", "E3, Big cats"),
                    ("Lookout: 2 east, 2 south?", "C3, Picnic area")]),
    dict(tier="warm", label="Part 3", blurb="Write it",
         steps=["First, find both places.", "Next, count east/west.",
                "Then, count north/south."],
         example=["Cafe to Farmyard:", "2 east, 1 north."],
         questions=[("Gate to Aviary?", "2 north"),
                    ("Petting zoo to Big cats?", "3 east, 1 north"),
                    ("Aquarium to Horses?", "1 east, 1 north")]),
]


def _zoo(start, moves):
    return M.at("zoo", M.walk("zoo", M.ref("zoo", start), moves))


M.check(_zoo("Gate", [("E", 1)]) == "Cafe", "ex 1")
M.check(_zoo("Cafe", [("N", 1)]) == "Petting zoo", "a")
M.check(_zoo("Farmyard", [("S", 1)]) == "Playground", "b")
M.check(_zoo("Aviary", [("E", 2)]) == "Picnic area", "c")
M.check(_zoo("Gate", [("E", 1), ("N", 3)]) == "Butterflies", "ex 2")
M.check(M.walk("zoo", "B5", [("E", 2), ("N", 3)]) == "D2", "d")
M.check(_zoo("Cafe", [("E", 2), ("N", 3)]) == "Aquarium", "d place")
M.check(M.walk("zoo", "F5", [("N", 2), ("W", 1)]) == "E3", "e")
M.check(_zoo("Car park", [("N", 2), ("W", 1)]) == "Big cats", "e place")
M.check(M.walk("zoo", "A1", [("E", 2), ("S", 2)]) == "C3", "f")
M.check(_zoo("Lookout", [("E", 2), ("S", 2)]) == "Picnic area", "f place")
M.check(_zoo("Cafe", [("E", 2), ("N", 1)]) == "Farmyard", "ex 3")
M.check(_zoo("Gate", [("N", 2)]) == "Aviary", "g")
M.check(_zoo("Petting zoo", [("E", 3), ("N", 1)]) == "Big cats", "h")
M.check(_zoo("Aquarium", [("E", 1), ("N", 1)]) == "Horses", "i")


def you_do_1(prs):
    return you_do_map(
        prs, "Your Turn (1 of 2): City Zoo", "zoo", YOU_DO_PARTS,
        grid=True, compass=True,
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Every question uses the City Zoo map. North is up the map.",
            "- Count the jumps, never the start square.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 1, or B in Hinge 2.",
            "- Print the Enabling Scaffold for students who need the jumps drawn",
            "  for them.",
            "- Feedback names the step: You counted the jumps - that is why you",
            "  landed on the right square.",
            "",
            "TEACHER NOTES:",
            "Part 1: (a) Petting zoo (b) Playground (c) Picnic area.",
            "Part 2: (d) D2, Aquarium (e) E3, Big cats (f) C3, Picnic area.",
            "Part 3: (g) 2 north (h) 3 east, 1 north - or 1 north, 3 east",
            "(i) 1 east, 1 north - or 1 north, 1 east. Accept any path that works.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- North and south swapped in Part 3: ask which way is up the map.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    g = M.coord_grid(sl, x + 0.45, y + 0.30, 5, 0.42,
                     points=[(1, 2, "start", M.GREEN), (4, 2, "stop", M.RED)],
                     size=12)
    ox, oy = g["origin"]
    M.line(sl, ox + 0.42 + 0.08, oy - 0.84, ox + 4 * 0.42 - 0.08, oy - 0.84,
           color=M.PATH, width=3.0, arrow=True)
    textbox(sl, x + 2.95, y + 0.20, 2.30, 2.60,
            ["(1, 2) to (4, 2).", "Across: 1 to 4,", "so 3 right (east).",
             "Up stays 2."],
            size=14, bold=True, color=CHALK, space_after=3)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, look at the across number.",
         "Next, look at the up number.",
         "Then, say how far each one changes."],
        _ex_extension,
        [
            ("Start at (2, 1). Move 3 right, then 2 up. Where are you?",
             "(5, 3)"),
            ("You move from (5, 4) to (1, 4). Describe the move.",
             "4 left (west)"),
            ("A path visits (1, 1), (1, 4), (4, 4), (4, 1), then back. What shape? "
             "How long is each side?",
             "a square - each side is 3"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- On a coordinate grid, a move right changes the across number. A move",
            "  up changes the up number.",
            "- Look at the worked example: (1, 2) to (4, 2) is 3 right.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) (5, 3). (k) 4 left, or 4 west - the up number",
            "stays 4. (l) A square; each side is 3 (1 to 4).",
            "Level 5 descriptor VC2M5SP02: use coordinates and directional language",
            "to describe position and movement.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- (j) written (3, 5): the order swapped. Across first, then up.",
        ],
        blurb="Level 5: coordinates",
        worked_heading="Worked example - a move on a grid",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Space: Pathways and Directions",
    header_notes=[
        "SAY:",
        "- We can name any square with a grid reference.",
        "- Today we move along the grid with compass directions.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 6, Session 3 of 4. The hardest move of the week: direction",
        "plus distance plus grid references, in order. Session 4 applies it all.",
        "Optional: the 4 x 4 floor grid again for the re-teach.",
        "There is no number fluency this week (PLC fluency skipped).",
        "",
        "PRIOR KNOWLEDGE: grid references, letter first. If shaky, start the",
        "Mild group on the floor grid.",
        "",
        "DECISION POINTS: Hinge 1 (count jumps), Hinge 2 (north and south),",
        "Exit Ticket.",
    ],
    review_focus="Number Patterns Using Multiplication",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Algebra: number patterns.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk - about 4 minutes.",
    ],
    reviews=[daily_review, do_now],
    launch_title="Prior Knowledge: Which Way?",
    launch_materials="Whiteboards; optional: the 4 x 4 floor grid",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and some space to turn around.",
        "",
        "DO:",
        "- Decide which wall of the classroom is north before class.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 3)),
    intention="We are learning to describe and follow paths on a grid map, using "
              "directions and grid references.",
    criteria=["follow a path on a grid, like 2 squares up and 1 square right.",
              "describe a path with compass directions and grid references.",
              "write directions to get a friend from one place to another."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: directions get people where they need to go - at a",
        "  zoo, a park, or school camp next week.",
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
    word_a="Compass",
    word_b="Pathway",
    mini_a=mini_compass,
    mini_b=mini_pathway,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_compass,
    vocab_b=vocab_pathway,
    explore_title="Pathways and Directions",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard and your grid book.",
        "",
        "DO:",
        "- Your Turn runs off the slide and the grid book - no printing needed.",
        "- Print the Enabling Scaffold for students who need the jumps drawn.",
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
    exit_draw=exit_grids(0, 1),
    exit_questions=("Start at C3. Go 2 squares north, then 1 square east. Where "
                    "are you?",
                    "Write directions from A1 to C2 using compass words."),
    exit_blanks=["My answer: ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard. Use the grid on the slide.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 1. D1 (north takes C3 to C1, then east to D1).",
        "2. 2 east, 1 south (or 1 south, 2 east).",
        "",
        "WATCH FOR:",
        "- Question 1 is the one to sort by: D5 means north and south swapped.",
        "",
        "SORT THE BOARDS for Session 4:",
        "- Both right: ready for the fair application tasks.",
        "- D5 or wrong direction words: re-teach north is up the map.",
        "- Off by one square: re-teach count the jumps.",
        "- Neither: Part 1 with the Enabling Scaffold tomorrow.",
    ],
    reflect_criteria=["I can follow a path on a grid.",
                      "I can describe a path with directions.",
                      "I can write directions for a friend."],
    reflect_question="Turn and talk: how do you check a path works? What will you "
                     "do next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how do you check a path works?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: count the jumps, north is up, check nothing is in the way.",
        "Tomorrow we use everything to plan a school fair.",
    ],
)
