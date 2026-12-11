"""
Session 3 - Design a Cubby House (Year 3/4, Term 4 Week 5). The week's review /
open-ended / application session.

Students design a cubby house from familiar 3D objects, name each object and its
properties, and explain why each object suits its job (stacks, rolls, sheds rain,
stands firm). No new concept: the I Do and hinges revisit naming objects from
their faces (Session 1) and reasoning about features (Sessions 1-2).

Core: VC2M4SP02 - represent and approximate composite objects using familiar
objects; VC2M3SP01 - explain why features suit their uses (the taller the tower,
the less stable, unless the base is wider); VC2M4SP01 - properties.
Floor: VC2M2SP01 - a house drawn from 2D shapes; curved and straight.
Ceiling: VC2M5SP01 - design nets for the parts, including an open box.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
import _ang_vis as AN
import _sh_vis as SH
from _sh_vis import label, prop_row
from _va_vis import option_row, ring, step_at
from _sh_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)

STEP_X = 6.55
TOWER_CELLS = [(0, i, 0) for i in range(4)]
WIDE_CELLS = [(0, 0, 0), (1, 0, 0), (2, 0, 0), (0, 1, 0), (1, 1, 0), (0, 2, 0)]


# ======================================================================================
# Daily Review - angles: classify them
# ======================================================================================

def _angle(base, size):
    def draw(sl, x, y, w, h):
        radius, cx, cy = AN.fit_figure(x + w * 0.56, y - 0.05, w * 0.42, h + 0.45,
                                       base, size)
        AN.angle_figure(sl, cx, cy, min(radius, 1.30), base, size,
                        square=abs(size - 90) < 0.5,
                        arc_r=min(0.34, radius * 0.42))
    return draw


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Name the Angle",
        "Acute, right, obtuse, straight, reflex or revolution? Write it on your "
        "whiteboard.",
        [
            {"q": "Angle 1", "a": "acute", "draw": _angle(0, 45)},
            {"q": "Angle 2", "a": "obtuse", "draw": _angle(0, 130)},
            {"q": "Angle 3", "a": "right angle", "draw": _angle(0, 90)},
            {"q": "Angle 4", "a": "reflex", "draw": _angle(0, 250)},
            {"q": "Angle 5", "a": "straight angle", "draw": _angle(0, 180)},
            {"q": "Angle 6", "a": "revolution", "draw": _angle(0, 359.5)},
        ],
        [
            "SAY:",
            "- Daily Review. Angles from earlier this term.",
            "- Compare each angle with a right angle and a straight angle.",
            "- Write the name. Write it... chin it... show me.",
            "",
            "DO:",
            "- About 30 seconds per angle, then reveal.",
            "",
            "CLICK 1 - the answer to number 1.",
            "CLICK 2 - the answer to number 2.",
            "CLICK 3 - the answer to number 3.",
            "CLICK 4 - the answer to number 4.",
            "CLICK 5 - the answer to number 5.",
            "CLICK 6 - the answer to number 6.",
            "",
            "TEACHER NOTES:",
            "Acute is less than a right angle; obtuse is between a right angle and a",
            "straight angle; reflex is more than a straight angle; a revolution is a",
            "full turn.",
            "",
            "WATCH FOR:",
            "- Angle 4 called obtuse: look at the shaded turn, not the small gap.",
        ],
        question_size=20,
        answer_size=20,
        columns=3,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Nets and Properties",
        [
            {"q": "How many squares in a cube's net?", "a": "6 squares"},
            {"q": "Fix it: a triangular prism has 5 vertices.",
             "a": "It has 5 faces but 6 vertices."},
        ],
        [
            "SAY:",
            "- Do Now. Nets and properties from this week.",
            "- Number 2 has a mistake. Find it, then fix it.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- 2 minutes. Scan boards before each click.",
            "",
            "CLICK 1 - 6 squares.",
            "CLICK 2 - the fix.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Sessions 1 and 2. Skip it if time is short - the",
            "project needs the time.",
        ],
    )


# ======================================================================================
# Launch - what is it made of?
# ======================================================================================

def launch(prs):
    def draw(sl):
        parts = {}

        def house():
            parts["h"] = SH.cubby(sl, 0.90, 2.15, 4.60, 3.90)
        shapes = capture(sl, house)
        h = parts["h"]
        return [
            shapes,
            capture(sl, lambda: [label(sl, 5.70, 2.40, 3.20, "cylinder chimney",
                                       size=18, color=SH.TEAL)]),
            capture(sl, lambda: [label(sl, 5.70, 3.30, 3.20, "triangular prism roof",
                                       size=18, color=GREEN)]),
            capture(sl, lambda: [label(sl, 5.70, 4.60, 3.40, "rectangular prism walls",
                                       size=18, color=BLUE)]),
            capture(sl, lambda: SH.rule_banner(
                sl, 0.90, 6.25, 11.60,
                "Big objects are often made of familiar 3D objects put together.",
                size=20, h=0.60)),
        ]

    return built(
        prs, "What Is It Made Of?", "materials", draw,
        [
            "SAY:",
            "- Here is a cubby house. What 3D objects can you see in it?",
            "- Turn and tell your partner. Name as many as you can.",
            "- The chimney is a cylinder. The roof is a triangular prism. The walls",
            "  are a rectangular prism.",
            "- Today you will design your own cubby from 3D objects - and explain",
            "  why each shape suits its job.",
            "",
            "DO:",
            "- Cold call three pairs, one object each, before you click.",
            "- Build the cubby from blocks or the nets students made yesterday.",
            "",
            "CLICK 1 - the cubby.",
            "CLICK 2 - the chimney.",
            "CLICK 3 - the roof.",
            "CLICK 4 - the walls.",
            "CLICK 5 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Representing composite objects with familiar objects is VC2M4SP02.",
            "The VC2M3SP01 elaborations suggest First Nations dwellings oriented to",
            "suit the climate. If your school has a local example from a respected",
            "source (ask your Koorie Engagement Support Officer), it can open this",
            "Launch.",
        ],
        prompt="What 3D objects make up this cubby house?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_composite(sl, cx, top, cw, ch):
    SH.cubby(sl, cx - 1.05, top + 0.10, 2.10, 1.95, chimney=False)
    label(sl, cx - 2.10, top + 2.12, 4.20, "2 objects joined", color=RED)


def mini_stable(sl, cx, top, cw, ch):
    SH.cube_stack(sl, WIDE_CELLS, cx - 1.05, top + 0.15, 2.10, 1.85)
    label(sl, cx - 2.10, top + 2.12, 4.20, "a wide base stands firm", color=RED)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Composite. Made of two or more shapes or objects joined together.",
    "- Stable. Steady - it will not tip over or roll away.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
]


def vocab_composite(prs):
    def example(sl, x, y, w, h):
        SH.cubby(sl, x + 1.20, y + 0.05, 2.90, 2.30, chimney=False)

    def nonexample(sl, x, y, w, h):
        SH.draw_object(sl, "cube", x + 1.50, y + 0.15, 2.30, 2.10)

    return vocab_card(
        prs, "Composite",
        "Made of two or more shapes or objects joined together.",
        ["A rectangular prism and a", "triangular prism: a house."],
        ["One cube on its own", "is not composite."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Composite. Say it with me.",
            "- A composite object is made of two or more objects joined together.",
            "- This house is a rectangular prism with a triangular prism on top.",
            "- Non-example: one cube on its own. Nothing is joined.",
            "",
            "DO:",
            "- Ask: name a composite object in our classroom. Turn and tell.",
        ])


def vocab_stable(prs):
    def example(sl, x, y, w, h):
        SH.cube_stack(sl, WIDE_CELLS, x + 1.25, y + 0.05, 2.80, 2.30)

    def nonexample(sl, x, y, w, h):
        SH.draw_object(sl, "sphere", x + 1.75, y + 0.30, 1.80, 1.80)

    return vocab_card(
        prs, "Stable",
        "Steady: it stays still and will not tip over or roll away.",
        ["Flat faces and a wide", "base: it stands firm."],
        ["A sphere has a curved", "surface. It rolls away."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Stable. Say it with me.",
            "- A stable object stays still. Flat faces and a wide base help.",
            "- Non-example: a ball. Its curved surface rolls, so it is not stable.",
            "",
            "DO:",
            "- Put a ball and a block on a tilted book. Which stays? Thumbs, voices",
            "  off.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        parts = {}

        def house():
            parts["h"] = SH.cubby(sl, 0.90, 2.15, 4.40, 3.70)
        capture(sl, house)
        return [
            step_at(sl, STEP_X, 2.20, 1, "Look at each part. Name the 3D object.",
                    w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Walls: rectangular prism. 6, 12, 8.",
                      w=4.80),
            step_at(sl, STEP_X, 3.90, 3, "Roof: triangular prism. 5 faces, 9 "
                    "edges, 6 vertices.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Chimney: cylinder. 2 flat faces, 1 "
                    "curved surface.", w=4.80),
            step_at(sl, STEP_X, 5.60, 5, "Why? Flat walls stand firm. A sloped "
                    "roof lets rain run off.", w=4.80),
        ]

    return built(
        prs, "I Do: Break It into Objects", "teacher", draw,
        [
            "SAY:",
            "- Watch me break this cubby into objects.",
            "- The walls are a rectangular prism: 6 faces, 12 edges, 8 vertices.",
            "- The roof is a triangular prism: 2 triangles and 3 rectangles - 5",
            "  faces, 9 edges, 6 vertices.",
            "- The chimney is a cylinder: 2 flat circle faces and 1 curved surface.",
            "- And why these shapes? Flat faces stack and stand firm. A sloped roof",
            "  lets the rain run off.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What shape is this face? A triangle at each end - so it is a prism.",
            "- Why this shape for this job? What would happen with a different one?",
            "",
            "CHECK (mid-model): before click 3 - boards: how many vertices on the",
            "roof? Write it... chin it... show me. Expect 6.",
            "",
            "CLICK 1 - name each part.",
            "CLICK 2 - the walls.",
            "CLICK 3 - the roof.",
            "CLICK 4 - the chimney.",
            "CLICK 5 - why each shape suits its job.",
            "",
            "TEACHER NOTES:",
            "Review of Sessions 1 and 2 inside a composite object (VC2M4SP02), plus",
            "the new question: why does it suit its use (VC2M3SP01)? Fill in the",
            "table on the board as you go.",
        ],
        prompt="This cubby is made of 3 objects. What are they?",
    )


def i_do_2(prs):
    def draw(sl):
        SH.cube_stack(sl, TOWER_CELLS, 0.95, 2.30, 1.20, 3.40)
        SH.cube_stack(sl, WIDE_CELLS, 2.80, 3.05, 3.20, 2.65)
        label(sl, 0.55, 5.85, 2.00, "tall and thin")
        label(sl, 3.00, 5.85, 2.80, "wide base")
        return [
            step_at(sl, STEP_X, 2.20, 1, "Two towers of cubes. Which is more "
                    "stable?", w=4.80),
            capture(sl, lambda: [textbox(sl, 0.60, 6.20, 1.90, 0.40, "wobbles",
                                         size=16, bold=True, color=RED,
                                         align=PP_ALIGN.CENTER)])
            + step_at(sl, STEP_X, 3.05, 2, "Tall and thin: a small base. It tips "
                      "over easily.", w=4.80),
            capture(sl, lambda: [textbox(sl, 3.00, 6.20, 2.80, 0.40, "stands firm",
                                         size=16, bold=True, color=GREEN,
                                         align=PP_ALIGN.CENTER)])
            + step_at(sl, STEP_X, 3.90, 3, "Wide base: steady. The taller it is, "
                      "the wider the base must be.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Flat faces stack. Curved surfaces "
                    "roll.", w=4.80),
            step_at(sl, STEP_X, 5.60, 5, "So: walls and bases need flat faces "
                    "and a wide base.", w=4.80),
        ]

    return built(
        prs, "I Do: Why This Shape?", "teacher", draw,
        [
            "SAY:",
            "- Two towers. Same cubes. Which one will stand up in the wind?",
            "- The tall thin tower has a small base. Bump it and it falls.",
            "- The wide one has a big base. It stands firm.",
            "- The taller you build, the wider the base must be.",
            "- And flat faces stack. Curved surfaces roll.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What job does this part do? Hold things up - so it needs a wide,",
            "  flat base.",
            "",
            "DO:",
            "- Build both towers from connecting cubes on the front table and give",
            "  each a gentle push.",
            "",
            "CLICK 1 - the question.",
            "CLICK 2 - the tall tower.",
            "CLICK 3 - the wide base.",
            "CLICK 4 - flat and curved.",
            "CLICK 5 - the rule for our cubbies.",
            "",
            "TEACHER NOTES:",
            "Building towers from cubes and noticing that taller is less stable unless",
            "the base is wider is the VC2M3SP01 elaboration. Success criterion 3.",
        ],
        prompt="Which tower will stand firm?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "cylinder + cone"), ("B", "cylinder + pyramid"),
               ("C", "cube + cone"), ("D", "rectangle + triangle")]

    def draw(sl):
        parts = {}

        def tw():
            parts["t"] = SH.tower(sl, 10.40, 3.35, 1.05, 2.00)
        tower_shapes = capture(sl, tw)
        centres = option_row(sl, options, y=2.20, h=0.90, size=17, x0=0.80,
                             step=2.40, w=2.25)
        return [
            capture(sl, lambda: [ring(sl, centres[0][0], centres[0][1], 2.45, 1.12)]
                    + SH.answer_banner(sl, 0.80, 3.40, 6.40, "A - cylinder + cone",
                                       size=24, h=0.62)),
            capture(sl, lambda: [textbox(sl, 0.80, 4.20, 6.40, 0.90,
                                         ["Curved body, 2 circle faces: cylinder.",
                                          "Curved top with a point: cone."],
                                         size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which 3D objects make this tower?",
        "Look at the picture on the right. Show me A, B, C or D.",
        draw,
        "Naming the 2D outline, not the 3D object",
        "Students who choose D name what the outline looks like from the front - a "
        "rectangle and a triangle. Those are flat 2D shapes. The tower is solid: "
        "its body has curved surfaces (a cylinder) and its top comes to a point "
        "over a circle (a cone).",
        [
            "SAY:",
            "- Look at the tower. Which 3D objects is it made of?",
            "- Think about the curved surfaces.",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Ds.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - why.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 1. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose A: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        SH.rect(sl, 1.20, 3.40, 2.40, 1.80, fill=SH.FACE_COLOURS["rectangle"])
        SH.poly(sl, [(1.00, 3.40), (3.80, 3.40), (2.40, 2.30)],
                fill=SH.FACE_COLOURS["triangle"])
        SH.rect(sl, 2.10, 4.30, 0.60, 0.90, fill=SH.FACE_COLOURS["square"])
        label(sl, 0.80, 5.35, 3.20, "a house picture: 2D", size=17, color=BLACK)
        SH.cubby(sl, 4.60, 2.20, 3.00, 3.00, chimney=False)
        label(sl, 4.50, 5.35, 3.20, "a cubby: 3D", size=17, color=BLACK)
        textbox(sl, 8.10, 2.30, 4.40, 3.00,
                ["2D: triangle (3 sides),", "rectangle (4 sides).", "",
                 "3D: triangular prism,", "rectangular prism."],
                size=19, bold=True, color=CHALK)
        SH.answer_banner(sl, 1.00, 6.05, 11.40, "A flat picture has shapes. A solid "
                         "model has objects.", size=22, h=0.62)

    return reteach(
        prs, "Flat Shapes or Solid Objects?",
        "A drawing of a house uses 2D shapes. A model uses 3D objects.",
        draw,
        [
            "SAY:",
            "- This flat picture is made of a rectangle, a triangle and a square.",
            "  Count the sides with me.",
            "- The solid cubby is made of a rectangular prism and a triangular prism.",
            "- 2D shapes are flat. 3D objects are solid - you can hold them.",
            "",
            "DO:",
            "- Hold up a paper triangle and a triangular prism block. Which is solid?",
            "- Try next: a can. Expect cylinder (3D), not rectangle.",
        ],
    )


# ======================================================================================
# We Do - choose the roof
# ======================================================================================

def we_do(prs):
    def draw(sl):
        SH.draw_object(sl, "rectangular prism", 0.90, 3.60, 2.40, 1.70)
        label(sl, 0.80, 5.40, 2.60, "walls")
        choices = [("triangular prism", 3.40), ("square pyramid", 4.95)]
        for name, x in choices:
            SH.draw_object(sl, name, x, 2.30, 1.30, 1.15)
            label(sl, x - 0.20, 3.50, 1.70, name.split()[0], size=13)
        SH.draw_object(sl, "sphere", 3.65, 4.15, 0.85, 0.85)
        label(sl, 3.40, 5.10, 1.40, "sphere", size=13)
        SH.draw_object(sl, "cube", 5.15, 4.10, 0.95, 0.95)
        label(sl, 5.00, 5.10, 1.30, "cube", size=13)
        return [
            step_at(sl, STEP_X, 2.20, 1, "I do the walls: a rectangular prism. "
                    "Flat faces, wide base: stable.", w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: which roof would you choose? "
                    "Why?", w=4.80),
            capture(sl, lambda: [ring(sl, 4.05, 2.85, 1.55, 1.25, color=GREEN),
                                 ring(sl, 5.60, 2.85, 1.55, 1.25, color=GREEN)])
            + step_at(sl, STEP_X, 3.90, 3, "Prism or pyramid: sloped faces let "
                      "rain run off.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: why not the sphere?", w=4.80),
            capture(sl, lambda: [ring(sl, 4.08, 4.57, 1.15, 0.98, color=RED)])
            + step_at(sl, STEP_X, 5.60, 5, "A sphere has no flat face to sit on. "
                      "It rolls off.", w=4.80),
        ]

    return built(
        prs, "We Do: Choose the Roof", "turntalk", draw,
        [
            "SAY:",
            "- Let's design a cubby together. I will choose the walls: a",
            "  rectangular prism. Flat faces, a wide base - it is stable.",
            "- Your turn: which roof would you choose, and why? Write it... chin",
            "  it... show me.",
            "- Use the stem: I chose ... because ...",
            "- A triangular prism or a pyramid both work: their sloped faces let",
            "  the rain run off.",
            "- Now: why not the sphere? Write it... chin it... show me.",
            "",
            "DO:",
            "- Cold call after the roof: How do you know it will shed rain? Then:",
            "  Do you agree? Add one thing.",
            "",
            "STEM for the cold call: I chose ... because ...",
            "",
            "CLICK 1 - the walls, chosen by the teacher.",
            "CLICK 2 - students choose a roof.",
            "CLICK 3 - the roofs that work.",
            "CLICK 4 - students explain the sphere.",
            "CLICK 5 - why the sphere does not work.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher chooses the walls, students choose",
            "and justify the roof. More than one answer is right - the reason is",
            "what you are checking. A flat cube roof is acceptable if they say rain",
            "would sit on it.",
        ],
        prompt="Walls first. Then choose a roof. Which objects would work?",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "sphere"), ("B", "tall thin box on its end"),
               ("C", "wide rectangular prism"), ("D", "cylinder on its side")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=0.90, size=17, x0=0.80,
                             step=2.97, w=2.80)
        return [
            capture(sl, lambda: [ring(sl, centres[2][0], centres[2][1], 3.00, 1.12)]
                    + SH.answer_banner(sl, 0.80, 3.40, 6.40, "C - wide rect. prism",
                                       size=24, h=0.62)),
            capture(sl, lambda: SH.draw_object(sl, "rectangular prism", 8.70, 3.40,
                                               2.80, 1.70)
                    + [textbox(sl, 0.80, 4.20, 6.40, 0.90,
                               ["Flat faces and a wide, flat base.",
                                "It stays still under a heavy load."],
                               size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Best base for a tall tower?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Flat faces, so it must be stable",
        "Students who choose B see flat faces and stop. But a tall thin box on its "
        "end has a tiny base - one bump and it tips over. A base needs flat faces AND "
        "a wide base. A and D have curved surfaces and roll.",
        [
            "SAY:",
            "- Which object is the best base for a tall tower?",
            "- Think: flat or curved? Wide or narrow?",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Bs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - why it works.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose C: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        V = SH
        V.panel(sl, 0.95, 2.25, 5.50, 2.45, line=GREEN, line_w=1.5)
        V.panel(sl, 6.85, 2.25, 5.50, 2.45, line=RED, line_w=1.5)
        textbox(sl, 0.95, 2.30, 5.50, 0.44, "Stacks: flat faces", size=20, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl, 6.85, 2.30, 5.50, 0.44, "Rolls: curved surface", size=20,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        for i, name in enumerate(["cube", "rectangular prism", "triangular prism"]):
            SH.draw_object(sl, name, 1.15 + i * 1.75, 3.05, 1.45, 1.35)
        for i, name in enumerate(["sphere", "cylinder", "cone"]):
            SH.draw_object(sl, name, 7.10 + i * 1.75, 3.05, 1.40, 1.35)
        textbox(sl, 0.95, 4.95, 11.40, 0.90,
                "Straight edges and flat faces sit still. Curved surfaces roll.",
                size=20, color=BLACK, align=PP_ALIGN.CENTER)
        SH.answer_banner(sl, 0.95, 6.05, 11.40, "A base needs a flat face to sit on",
                         size=24, h=0.62)

    return reteach(
        prs, "Stack or Roll?",
        "Sort the objects: flat faces or curved surfaces?",
        draw,
        [
            "SAY:",
            "- These objects have flat faces and straight edges. They stack.",
            "- These have curved surfaces. They roll.",
            "- A base must not roll, so it needs a flat face.",
            "",
            "DO:",
            "- Students sort the real objects from the tub into stack and roll.",
            "- Try next: a can. Expect: it rolls on its side, stacks on its end.",
        ],
    )


# ======================================================================================
# Your Turn - the project, two slides
# ======================================================================================

def _ex_parts(sl, x, y, w, h):
    SH.cubby(sl, x + 0.02, y - 0.02, 0.95, 0.90, chimney=False)
    textbox(sl, x + 0.95, y + 0.02, 1.30, h, ["Walls: rect.", "prism. Roof:",
                                              "tri. prism."],
            size=11, bold=True, color=CHALK)
    textbox(sl, x + 2.25, y - 0.04, 1.30, 0.26, "(a)-(c): this", size=11,
            bold=True, color=RED)
    SH.cubby(sl, x + 2.45, y + 0.20, 0.85, 0.78, roof="square pyramid",
             chimney=False)


def _ex_design(sl, x, y, w, h):
    SH.cubby(sl, x + 0.05, y - 0.04, 1.15, 1.02)
    textbox(sl, x + 1.30, y + 0.02, w - 1.30, h, ["Rect. prism 6, 12, 8",
                                                  "Tri. prism 5, 9, 6",
                                                  "Cylinder: 2 faces"],
            size=12, bold=True, color=CHALK)


def _ex_why(sl, x, y, w, h):
    textbox(sl, x, y + 0.02, w, h, ["Walls: rect. prism - flat, wide,",
                                    "stable. Chimney: cylinder - it",
                                    "stands on its flat circle face."],
            size=12, bold=True, color=CHALK)


PART = {"ex_h": 1.40, "q_size": 14, "a_size": 13, "a_dy": 0.44}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, look at the cubby.", "Next, name each object.",
                "Then, count the roof's faces."],
         worked=_ex_parts,
         questions=[("The bottom object?", "a cube"),
                    ("The roof object?", "a square pyramid"),
                    ("Faces on the roof?",
                     "5: 1 square, 4 triangles")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, choose 3 or more objects.", "Next, draw your cubby.",
                "Then, label each object."],
         worked=_ex_design,
         questions=[("Draw a cubby: 3+ 3D objects.",
                     "Many answers: label every part"),
                    ("Faces, edges, vertices of each?",
                     "Like: tri. prism 5, 9, 6"),
                    ("Your base object? Why?",
                     "Like: rect. prism - flat, wide, stable")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, check each part's job.", "Next, explain each choice.",
                "Then, improve one part."],
         worked=_ex_why,
         questions=[("Why does your roof suit it?",
                     "Like: sloped faces let rain run off"),
                    ("Which would roll as a wall?",
                     "a sphere or a cylinder on its side"),
                    ("Swap one object. Better? Why?",
                     "Like: a cone roof leaves gaps on a box")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Design a Cubby", YOU_DO_PARTS,
        top_line="Mild: start at Part 1. Core: start at Part 2. Draw and write in "
                 "your grid book.",
        note_lines=[
            "SAY:",
            "- Your turn. Design your own cubby house from 3D objects.",
            "- Part 1 names the parts of a cubby I made. Part 2: draw and label your",
            "  own. Part 3: explain why each part suits its job.",
            "- Use the objects on your table and the ones you built yesterday.",
            "",
            "DO:",
            "- 18 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose D in Hinge 1 or B in Hinge 2.",
            "- The Cubby Design Planner has a frame to draw in and a properties",
            "  table - print it if your class needs paper.",
            "- Feedback names the step: You chose a wide flat base - that is why",
            "  your tower will stand.",
            "",
            "TEACHER NOTES:",
            "Part 1 has fixed answers: (a) cube  (b) square pyramid  (c) 5 faces.",
            "Parts 2 and 3 are open. Check each design:",
            "- 3 or more 3D objects, each named correctly with its properties",
            "- a flat, wide base",
            "- a reason for each part that uses a property (flat, curved, sloped,",
            "  wide)",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- 2D names for 3D parts (triangle for the roof). Ask: is it flat or",
            "  solid?",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    SH.draw_net(sl, "open tray", x + 0.10, y + 0.25, 2.20, 1.60)
    textbox(sl, x + 0.05, y + 2.05, 2.30, 0.40, "open tray: 5 rectangles", size=13,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)
    SH.cube_stack(sl, [(0, 0, 0), (0, 1, 0)], x + 3.25, y + 0.05, 1.20, 1.95)
    textbox(sl, x + 2.45, y + 2.05, 2.80, 0.70, ["2 cubes: 6 + 6 = 12, minus",
                                                  "2 glued = 10 outside faces"],
            size=13, bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, picture each part as a net.",
         "Next, leave out faces that are joined.",
         "Then, count and check by folding."],
        _ex_extension,
        [
            ("Sketch a net for a cube cubby with no roof (an open box). How many "
             "squares?",
             "5 squares (a cross with no top square)"),
            ("A cube with a square pyramid roof. How many outside faces?",
             "6 + 5 - 2 = 9 faces"),
            ("A can chimney is a cylinder. Which 2D shapes make its net?",
             "2 circles and 1 rectangle"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Builders make each part from a flat net. When two parts are glued",
            "  together, the faces that touch are hidden.",
            "- Look at the worked example: 2 cubes have 12 faces. Glue them and the",
            "  2 touching faces disappear: 10 outside faces.",
            "",
            "DO:",
            "- Grid paper and scissors so students can test their nets.",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 5 squares. (k) 9 faces: 5 squares and 4",
            "triangles show. (l) 2 circles and a rectangle that wraps round.",
            "Designing nets for packaging is the VC2M5SP01 elaboration.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who add 6 + 5 = 11 and forget the hidden faces.",
        ],
        blurb="Level 5: nets for the parts",
        worked_heading="Worked example - nets and hidden faces",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_3 = dict(
    session=3,
    lesson_label="Lesson 3",
    topic="Shape: Design a Cubby House",
    header_notes=[
        "SAY:",
        "- This week we described 3D objects and built them from nets.",
        "- Today we use everything to design a cubby house.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 5, Session 3 of 3: review and application as an open-ended",
        "project. No new concept: the I Do and hinges revisit naming objects and",
        "their properties, inside composite objects.",
        "The object tubs again, the nets students built yesterday, connecting",
        "cubes, and paper for drawing.",
        "",
        "DECISION POINTS: Hinge 1 (naming the objects in a composite object),",
        "Hinge 2 (which object suits a job), Exit Ticket.",
    ],
    review_focus="Classify Angles",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Angles from earlier this term.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "About 4 minutes. Skip the Do Now today unless you are ahead - the project",
        "needs the time.",
    ],
    reviews=[daily_review, do_now_slide],
    launch_title="Prior Knowledge: What Is It Made Of?",
    launch_materials="Object tubs, connecting cubes, yesterday's folded nets",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your table's object tub.",
        "",
        "DO:",
        "- A cubby model from blocks or nets at the front if you have time.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 3)),
    intention="We are learning to design a model from 3D objects and explain why "
              "each object suits its job.",
    criteria=["name the 2D shapes and 3D objects in a model.",
              "build or draw a model from 3D objects and list their properties.",
              "explain why each object suits its job."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: builders and designers choose shapes for a reason.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (naming shapes, VC2M2SP01), so it is in",
        "reach for everyone.",
    ],
    word_a="Composite",
    word_b="Stable",
    mini_a=mini_composite,
    mini_b=mini_stable,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_composite,
    vocab_b=vocab_stable,
    explore_title="Design a Cubby House",
    explore_label="Cubby Design Planner",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your grid book, a pencil and your partner.",
        "",
        "DO:",
        "- The Cubby Design Planner has a drawing frame, an object bank and a",
        "  properties table. Print it only if your class needs paper. Click the",
        "  link to open it.",
        "- Print the Enabling Scaffold for students who need the cubby drawn.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard.",
    exit_questions=("A cubby roof is a triangular prism. Write 2 of its "
                    "properties.",
                    "Jo says a sphere is a good base for a tower. Is she right?"),
    exit_blanks=["Answer: ____", "I know because ____"],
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
        "Answers: any 2 of 5 faces (2 triangles, 3 rectangles), 9 edges, 6",
        "vertices. Jo is wrong: a sphere's curved surface rolls; a base needs a",
        "wide flat face.",
        "",
        "SORT THE BOARDS for next week's Do Now:",
        "- Both right: properties and reasoning secure.",
        "- Question 1 right only: re-teach stable and curved with real objects.",
        "- Question 2 right only: revisit faces, edges and vertices of prisms.",
        "- Neither: Session 1 re-teach slides with real objects first.",
    ],
    reflect_criteria=["I can name the 2D shapes and 3D objects in a model.",
                      "I can draw a model and list its properties.",
                      "I can explain why each object suits its job."],
    reflect_question="Turn and talk: which object did you choose for your base, "
                     "and why? What would you change next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: which object did you choose for your base,",
        "  and why? What would you change next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call three partners. Display the cubby designs.",
        "",
        "TEACHER NOTES:",
        "The week's reflection (VTLM 2.0 planning, monitoring and evaluating).",
    ],
)
