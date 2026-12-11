"""
Session 2 - Build It from a Net (Year 3/4, Term 4 Week 5). The lesson the brief
asked for: making 3D shapes from nets and listing their properties.

Core: VC2M3SP01 - make objects and identify their key features; VC2M4SP01 -
recognise the 2D shapes that are the faces of prisms and pyramids, and explain
their properties.

Floor: VC2M2SP01 - name the 2D shapes in a net and count their sides.
Ceiling: VC2M5SP01 - build objects from nets, and predict which nets will fold
(visualising folding, justifying from the number and position of faces).

The session turns on what happens in the fold: flat corners join up into fewer
vertices, and the faces must land in the right places. Hinge 1 checks matching
a net to its object; Hinge 2 checks counting vertices after folding.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import BLACK, BLUE, CHALK, GREEN, ORANGE, RED, capture, textbox
import _sh_vis as SH
from _sh_vis import label, prop_row
from _va_vis import option_row, ring, step_at
from _alg_vis import arrow
from _sh_common import (
    built, do_now, hinge, organiser, reteach, review_slide, vocab_card,
    you_do_extension, you_do_parts,
)

STEP_X = 6.55
LINE_ROW = [(0, 0), (1, 0), (2, 0), (3, 0), (4, 0), (5, 0)]     # 6 in a row
BLOCK = [(0, 0), (1, 0), (2, 0), (0, 1), (1, 1), (2, 1)]        # 2 x 3 block


def net_shapes(made, count):
    """draw_net returns faces then labels; split them."""
    return made[:count], made[count:]


# ======================================================================================
# Daily Review - algebra: unknowns in equivalent number sentences
# ======================================================================================

BOX = "□"


def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Make Both Sides the Same",
        "Find the number in the box. Both sides of = must be the same amount.",
        [
            {"q": "8 + 7 = %s + 10" % BOX, "a": "%s = 5, because 15 = 5 + 10" % BOX},
            {"q": "12 + 9 = 10 + %s" % BOX, "a": "%s = 11, because 21 = 10 + 11" % BOX},
            {"q": "30 + 25 = %s + 35" % BOX, "a": "%s = 20, because 55 = 20 + 35" % BOX},
            {"q": "46 + 18 = 50 + %s" % BOX, "a": "%s = 14, because 64 = 50 + 14" % BOX},
        ],
        [
            "SAY:",
            "- Daily Review. Algebra: the equals sign means the same as.",
            "- Work out the side you can, then make the other side match.",
            "- Write the box. Write it... chin it... show me.",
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
            "Spaced retrieval of VC2M4A01. Partitioning helps: 46 + 18 = 50 + 14,",
            "because 4 of the 18 makes 46 into 50.",
            "",
            "WATCH FOR:",
            "- Boards showing 15 for number 1: the left side was worked out but not",
            "  balanced. Ask: is 15 + 10 the same as 15?",
        ],
        question_size=26,
        answer_size=21,
    )


def do_now_slide(prs):
    return do_now(
        prs, "Faces, Edges, Vertices",
        [
            {"q": "Rectangular prism: faces, edges, vertices?",
             "a": "6 faces, 12 edges, 8 vertices"},
            {"q": "Fix it: a cone has 2 vertices.", "a": "No - 1 vertex, the apex."},
        ],
        [
            "SAY:",
            "- Do Now. Yesterday's shape words.",
            "- Number 2 has a mistake. Find it, then fix it.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- 2 minutes. Scan boards before each click.",
            "",
            "CLICK 1 - the prism.",
            "CLICK 2 - the fix.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Session 1. A cone's base edge is curved; its only",
            "corner is the apex.",
        ],
    )


# ======================================================================================
# Launch - unfold the box
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: SH.draw_object(sl, "cube", 0.90, 2.40, 3.00, 2.70)
                    + [label(sl, 0.90, 5.20, 3.00, "a box", size=20, color=BLACK)]),
            capture(sl, lambda: [arrow(sl, 4.30, 3.55, 1.60, h=0.46),
                                 textbox(sl, 4.00, 2.85, 2.20, 0.60,
                                         ["cut some edges,", "lay it flat"], size=15,
                                         bold=True, color=ORANGE,
                                         align=PP_ALIGN.CENTER)]),
            capture(sl, lambda: SH.draw_net(sl, "cube", 6.40, 2.05, 3.30, 3.90,
                                            numbers=True, size=16)
                    + [label(sl, 9.90, 3.70, 2.70, "6 squares", size=22,
                             color=BLACK)]),
            capture(sl, lambda: SH.rule_banner(
                sl, 0.90, 6.25, 11.60,
                "A net is a flat pattern that folds up into a 3D object.",
                size=20, h=0.60)),
        ]

    return built(
        prs, "Unfold the Box", "materials", draw,
        [
            "SAY:",
            "- Here is a box shaped like a cube.",
            "- If I cut along some of its edges, I can lay it flat.",
            "- This flat pattern is called a net. Count the squares with me: 6.",
            "- Fold it back up and it makes the cube again.",
            "- Turn and tell: why 6 squares?",
            "",
            "DO:",
            "- Cut open a real tissue box or small box in front of the class and lay",
            "  it flat. Then fold it back up.",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - the box.",
            "CLICK 2 - cut and flatten.",
            "CLICK 3 - the net.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Making objects (VC2M3SP01) and connecting objects to their nets",
            "(VC2M5SP01). Today students fold nets they are given; predicting new",
            "nets is the Extension.",
        ],
        prompt="What happens if we cut a box open and lay it flat?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_net(sl, cx, top, cw, ch):
    SH.draw_net(sl, "cube", cx - 0.90, top + 0.12, 1.80, 1.95)
    label(sl, cx - 2.10, top + 2.12, 4.20, "folds into a cube", color=RED)


def mini_properties(sl, cx, top, cw, ch):
    SH.draw_object(sl, "cube", cx - 1.90, top + 0.40, 1.40, 1.30)
    textbox(sl, cx - 0.35, top + 0.35, 2.30, 1.50,
            ["6 faces", "12 edges", "8 vertices"], size=19, bold=True,
            color=RED, space_after=4)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Net. A flat pattern that folds into a 3D object.",
    "- Properties. The things that describe an object's shape: its faces,",
    "  edges and vertices.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
]


def vocab_net(prs):
    def example(sl, x, y, w, h):
        SH.draw_net(sl, "cube", x + 1.55, y + 0.05, 2.20, 2.40)

    def nonexample(sl, x, y, w, h):
        SH.draw_net(sl, LINE_ROW, x + 0.30, y + 0.85, 4.70, 0.80)

    return vocab_card(
        prs, "Net",
        "A flat pattern of 2D shapes that folds up into a 3D object.",
        ["6 squares in a cross:", "it folds into a cube."],
        ["6 squares in a row:", "they overlap. No cube."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Net. Say it with me.",
            "- A net is flat. When you fold it, it makes a 3D object.",
            "- This cross of 6 squares folds into a cube.",
            "- Non-example: 6 squares in a row. Roll it up - the ends land on the",
            "  same side and two faces are missing.",
            "",
            "DO:",
            "- Ask: thumbs up or down, voices off - is every set of 6 squares a",
            "  cube net? Expect down.",
        ])


def vocab_properties(prs):
    def example(sl, x, y, w, h):
        SH.draw_object(sl, "cube", x + 0.30, y + 0.30, 2.00, 1.90)
        textbox(sl, x + 2.60, y + 0.35, 2.60, 1.80,
                ["6 square faces", "12 edges", "8 vertices"], size=20, bold=True,
                color=GREEN, space_after=6)

    def nonexample(sl, x, y, w, h):
        SH.draw_object(sl, "cube", x + 0.30, y + 0.30, 2.00, 1.90,
                       colour=SH.RGBColor(0xE0, 0x3C, 0x31))
        textbox(sl, x + 2.60, y + 0.35, 2.60, 1.80,
                ["It is red.", "It is big.", "It is heavy."], size=20, bold=True,
                color=RED, space_after=6)

    return vocab_card(
        prs, "Properties",
        "The features that describe an object's shape: faces, edges, vertices.",
        ["These stay the same", "for every cube."],
        ["Colour and size are not", "shape properties."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Properties. Say it with me.",
            "- The properties of a shape are its faces, edges and vertices.",
            "- Every cube has 6 square faces, 12 edges and 8 vertices - big or",
            "  small, red or blue.",
            "- Non-example: red, big, heavy. Those describe this cube, but not the",
            "  shape of every cube.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        faces = SH.draw_net(sl, "cube", 0.90, 2.15, 3.10, 3.70)
        return [
            capture(sl, lambda: SH.draw_net(sl, "cube", 0.90, 2.15, 3.10, 3.70,
                                            numbers=True, size=16, fills=False)[6:])
            + step_at(sl, STEP_X, 2.20, 1, "Count the faces in the net: 6 squares.",
                      w=4.80),
            capture(sl, lambda: [SH.poly(sl, _outline(faces[2]), fill=None,
                                         line=RED, width=4.0)])
            + step_at(sl, STEP_X, 3.05, 2, "Square 3 is the base. It stays flat on "
                      "the table.", w=4.80),
            capture(sl, lambda: [textbox(sl, 4.15, 2.90, 2.10, 0.80,
                                         ["fold the 4", "sides up"], size=15,
                                         bold=True, color=ORANGE,
                                         align=PP_ALIGN.CENTER)])
            + step_at(sl, STEP_X, 3.90, 3, "Fold squares 1, 2, 4 and 5 up around "
                      "the base. They make the sides.", w=4.80),
            capture(sl, lambda: SH.draw_object(sl, "cube", 4.25, 3.90, 2.00, 1.80))
            + step_at(sl, STEP_X, 4.75, 4, "Fold square 6 over as the lid. A cube!",
                      w=4.80),
            capture(sl, lambda: prop_row(sl, STEP_X, 5.62, 6.25,
                                         ["Object", "Faces", "Edges", "Vertices"],
                                         head=True, h=0.46, size=15)
                    + prop_row(sl, STEP_X, 6.08, 6.25, ["Cube", "6", "12", "8"],
                               h=0.46, size=15)),
        ]

    return built(
        prs, "I Do: Fold a Cube", "teacher", draw,
        [
            "SAY:",
            "- Watch me build a cube from its net.",
            "- First I count the faces: 6 squares. A cube has 6 faces.",
            "- Square 3 is my base. It stays flat on the table.",
            "- I fold squares 1, 2, 4 and 5 up around it. They stand up as sides.",
            "- Square 6 folds over the top as the lid. Now it is a cube.",
            "- Properties: 6 faces, 12 edges, 8 vertices.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Does every face have its own place? 1 base, 4 sides, 1 lid. Yes.",
            "- Did any two squares land on the same side? No - so it closes.",
            "",
            "CHECK (mid-model): before click 4 - boards: which square becomes the",
            "lid? Write it... chin it... show me. Expect 6.",
            "",
            "DO:",
            "- Fold a real cube net under the visualiser as each step appears.",
            "",
            "CLICK 1 - number the faces.",
            "CLICK 2 - the base.",
            "CLICK 3 - fold the sides up.",
            "CLICK 4 - the lid, and the cube.",
            "CLICK 5 - the properties.",
            "",
            "TEACHER NOTES:",
            "Making objects from nets and listing their properties - the lesson the",
            "brief asked for. Success criterion 2.",
        ],
        prompt="This net has 6 squares. Watch it become a cube.",
    )


def _outline(face):
    """The four corners of a net square, read back from its freeform."""
    x, y = face.left / 914400.0, face.top / 914400.0
    w, h = face.width / 914400.0, face.height / 914400.0
    return [(x, y), (x + w, y), (x + w, y + h), (x, y + h)]


def i_do_2(prs):
    def draw(sl):
        SH.draw_net(sl, "square pyramid", 0.85, 2.15, 3.30, 3.30)
        pyr = SH.square_pyramid()
        holder = {}

        def show_pyramid():
            holder["d"] = SH.draw_solid(sl, pyr, 4.35, 3.10, 1.95, 1.80)
        return [
            step_at(sl, STEP_X, 2.20, 1, "1 square base and 4 triangles: 5 faces.",
                    w=4.80),
            capture(sl, lambda: [textbox(sl, 0.85, 5.50, 3.30, 0.40,
                                         "fold each triangle up", size=15,
                                         bold=True, color=ORANGE,
                                         align=PP_ALIGN.CENTER)])
            + step_at(sl, STEP_X, 3.05, 2, "Fold each triangle up from a side of "
                      "the square.", w=4.80),
            capture(sl, show_pyramid)
            + step_at(sl, STEP_X, 3.90, 3, "The 4 tips meet at one point: the apex.",
                      w=4.80),
            capture(sl, lambda: SH.vertex_dots(sl, pyr, holder["d"], numbers=True,
                                               r=0.07))
            + step_at(sl, STEP_X, 4.75, 4, "8 edges, 5 vertices. Corners in the net "
                      "join up when you fold.", w=4.80),
            capture(sl, lambda: prop_row(sl, STEP_X, 5.62, 6.25,
                                         ["Object", "Faces", "Edges", "Vertices"],
                                         head=True, h=0.46, size=15)
                    + prop_row(sl, STEP_X, 6.08, 6.25, ["Sq. pyramid", "5", "8", "5"],
                               h=0.46, size=15)),
        ]

    return built(
        prs, "I Do: Fold a Pyramid", "teacher", draw,
        [
            "SAY:",
            "- This net has 1 square and 4 triangles. That is 5 faces.",
            "- The square is the base. Each triangle folds up from one side of it.",
            "- The 4 tips meet at one point at the top - the apex.",
            "- Edges: 4 round the base, 4 up to the apex. 8.",
            "- Vertices: 4 round the base and the apex. 5.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- The flat net has lots of corners. Why only 5 vertices? Because when I",
            "  fold, the corners of the triangles join together at the apex.",
            "- Prism or pyramid? The faces meet at an apex: pyramid.",
            "",
            "CHECK (mid-model): before click 4 - boards: how many vertices will the",
            "pyramid have? Write it... chin it... show me. Expect 5.",
            "",
            "CLICK 1 - the faces in the net.",
            "CLICK 2 - fold the triangles.",
            "CLICK 3 - the pyramid and its apex.",
            "CLICK 4 - the vertices.",
            "CLICK 5 - the properties.",
            "",
            "TEACHER NOTES:",
            "Recognising 2D shapes as the faces of pyramids (VC2M4SP01). Success",
            "criteria 2 and 3.",
        ],
        prompt="1 square and 4 triangles. What will this net make?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def _net_card(name):
    def draw(sl, x, y):
        SH.draw_net(sl, name, x + 0.62, y + 0.15, 2.05, 1.80)
    return draw


def hinge_1(prs):
    names = ["triangular prism", "square pyramid", "cube", "broken triangular prism"]

    def draw(sl):
        for i, name in enumerate(names):
            SH.option_card(sl, 0.80 + i * 2.97, 2.05, 2.80, 2.10, "ABCD"[i],
                           draw=_net_card(name))
        return [
            capture(sl, lambda: [ring(sl, 0.80 + 1.40, 3.10, 3.05, 2.40)]
                    + SH.answer_banner(sl, 0.80, 4.30, 5.40, "A - 2 triangles, "
                                       "3 rectangles", size=20, h=0.58)),
            capture(sl, lambda: SH.draw_object(sl, "triangular prism", 6.60, 4.25,
                                               1.70, 0.95)
                    + [textbox(sl, 8.45, 4.30, 4.00, 0.80,
                               ["Same triangle at both ends,", "3 rectangles round."],
                               size=16, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which net folds into a triangular prism?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Forgetting a prism needs the shape at both ends",
        "Students who choose D see triangles and rectangles and stop checking. A "
        "triangular prism has a triangle at BOTH ends, so its net needs 2 triangles "
        "and 3 rectangles. D has only 1 triangle - one end would be open.",
        [
            "SAY:",
            "- Which net folds into a triangular prism?",
            "- Count the shapes in each net. Picture it folding.",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Ds.",
            "",
            "CLICK 1 - the correct net.",
            "CLICK 2 - the prism it makes.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 3. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose A: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        SH.draw_net(sl, "triangular prism", 1.00, 2.20, 3.40, 3.70, numbers=True,
                    size=16)
        textbox(sl, 5.00, 2.30, 7.50, 2.80,
                ["Triangles: 2 (faces 4 and 5) - one for each end.",
                 "Rectangles: 3 (faces 1, 2 and 3) - they wrap round.",
                 "2 + 3 = 5 faces.",
                 "Same shape at both ends: a prism."],
                size=21, bold=True, color=CHALK, space_after=10)
        SH.answer_banner(sl, 1.00, 6.15, 11.40, "Count each shape. Then picture it "
                         "folding.", size=24, h=0.62)

    return reteach(
        prs, "Count the Shapes in a Net",
        "Name each 2D shape and count how many.",
        draw,
        [
            "SAY:",
            "- Name each shape in this net with me: rectangle, rectangle, rectangle,",
            "  triangle, triangle.",
            "- 3 rectangles wrap round. 2 triangles close the ends.",
            "- Same triangle at both ends - that makes a prism.",
            "",
            "DO:",
            "- Students colour the triangles one colour and the rectangles another",
            "  on a Prism Net sheet, then fold.",
            "- Try next: the square pyramid net. Expect 1 square, 4 triangles.",
        ],
    )


# ======================================================================================
# We Do - the cereal box
# ======================================================================================

def we_do(prs):
    def draw(sl):
        SH.draw_net(sl, "rectangular prism", 0.80, 2.15, 3.40, 3.90, numbers=True,
                    size=16)
        return [
            step_at(sl, STEP_X, 2.20, 1, "I do: 6 rectangles. Matching pairs are "
                    "the same size.", w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: which face folds opposite "
                    "face 2?", w=4.80),
            capture(sl, lambda: [textbox(sl, 4.30, 2.30, 2.10, 1.40,
                                         ["2 and 4:", "front, back", "1 and 3:",
                                          "top, bottom"], size=14, bold=True,
                                         color=GREEN)])
            + step_at(sl, STEP_X, 3.90, 3, "Face 4. Faces 2 and 4 are the front "
                      "and back.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: edges and vertices of the box?",
                    w=4.80),
            capture(sl, lambda: list(SH.draw_solid(
                sl, SH.box(1.4, 2.0, 0.6), 4.40, 3.70, 1.70, 2.30)["faces"].values()))
            + step_at(sl, STEP_X, 5.60, 5, "12 edges, 8 vertices - like a cube.",
                      w=4.80),
        ]

    return built(
        prs, "We Do: The Cereal Box", "turntalk", draw,
        [
            "SAY:",
            "- This is the net of a cereal box: a rectangular prism.",
            "- I will start: it has 6 rectangles, and they come in matching pairs.",
            "- Your turn: which face folds up opposite face 2? Write it... chin",
            "  it... show me.",
            "- Now the edges and vertices of the box. Write it... chin it... show me.",
            "",
            "DO:",
            "- Cut open a real cereal box along its edges and lay it next to the",
            "  screen.",
            "- Cold call after face 4: How do you know? Then: Do you agree? Add one",
            "  thing.",
            "",
            "STEM for the cold call: I know it is face ... because ...",
            "",
            "CLICK 1 - the teacher names the faces.",
            "CLICK 2 - students find the face opposite face 2.",
            "CLICK 3 - face 4.",
            "CLICK 4 - students count edges and vertices.",
            "CLICK 5 - the box.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher names the faces, students do the",
            "folding in their heads. Opposite faces of a rectangular prism match.",
        ],
        prompt="A cereal box, cut open and laid flat. What will it fold into?",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "4"), ("B", "5"), ("C", "8"), ("D", "16")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=36)
        pyr = SH.square_pyramid()
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + SH.answer_banner(sl, 0.80, 3.50, 6.40, "B - 5 vertices",
                                       size=24, h=0.62)),
            capture(sl, lambda: SH.vertex_dots(sl, pyr, SH.draw_solid(
                sl, pyr, 8.80, 3.55, 2.70, 1.55), numbers=True)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["The tips of the 4 triangles meet at 1 apex.",
                            "4 base corners + 1 apex = 5."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Pyramid net: how many vertices?",
        "1 square and 4 triangles, folded. Show me A, B, C or D.",
        draw,
        "Counting the points of the flat net",
        "Students who choose C count the points on the flat net: 4 square corners and "
        "4 triangle tips makes 8. But when the net folds, corners join up. All 4 "
        "triangle tips meet at one apex, so the pyramid has only 5 vertices.",
        [
            "SAY:",
            "- A net has 1 square and 4 triangles. When it is folded, how many",
            "  vertices will the object have?",
            "- Picture it folding. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the Cs.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the pyramid with its vertices numbered.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        SH.draw_net(sl, "square pyramid", 1.00, 2.20, 3.20, 3.20)
        SH.draw_object(sl, "square pyramid", 4.60, 2.70, 2.40, 2.20)
        textbox(sl, 7.40, 2.30, 5.10, 3.00,
                ["Flat net: 8 points (4 corners, 4 tips).",
                 "Fold it: the 4 tips meet at the apex.",
                 "Each base corner joins 2 triangles and the square.",
                 "Folded: 5 vertices."],
                size=20, bold=True, color=CHALK, space_after=10)
        SH.answer_banner(sl, 1.00, 6.15, 11.40, "Corners join up when you fold",
                         size=24, h=0.62)

    return reteach(
        prs, "Corners Join When You Fold",
        "Fold a real pyramid net. Hold the tips together.",
        draw,
        [
            "SAY:",
            "- On the flat net I can count lots of corners.",
            "- Watch: I fold the triangles up and the 4 tips meet in one point.",
            "- So the folded pyramid has 4 base corners and 1 apex: 5 vertices.",
            "",
            "DO:",
            "- Students fold a pyramid from a spare Pyramid Net sheet and put one",
            "  sticky dot on each vertex.",
            "- Try next: the cube net. Expect 8 vertices.",
        ],
    )


# ======================================================================================
# Your Turn - build the nets, two slides
# ======================================================================================

def _ex_tray(sl, x, y, w, h):
    SH.draw_net(sl, "rectangular prism", x + 0.05, y - 0.02, 0.95, 1.00)
    textbox(sl, x + 1.15, y + 0.02, w - 1.15, h, ["Box net: 6 rectangles,",
                                                  "4 sides each. Opposite",
                                                  "faces match in size."],
            size=13, bold=True, color=CHALK)


def _ex_tetra(sl, x, y, w, h):
    SH.draw_object(sl, "triangular pyramid", x + 0.05, y + 0.02, 1.20, 0.90)
    textbox(sl, x + 1.45, y + 0.02, w - 1.45, h, ["Triangular pyramid:",
                                                  "4 triangle faces,",
                                                  "6 edges, 4 vertices."],
            size=13, bold=True, color=CHALK)


def _ex_prism_pyramid(sl, x, y, w, h):
    textbox(sl, x, y + 0.02, w, h, ["Pyramid: faces meet at an apex.",
                                    "Prism: the same shape at both",
                                    "ends, joined by rectangles."],
            size=13, bold=True, color=CHALK)


PART = {"ex_h": 1.40, "q_size": 15, "a_size": 14}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, look at the cube net.", "Next, name each shape.",
                "Then, build it and find opposites."],
         worked=_ex_tray,
         questions=[("Shape of each face?", "a square"),
                    ("Sides on one face?", "4 straight sides"),
                    ("Built: what is opposite the base?", "the top (the lid)")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, build the pyramid net.", "Next, name each face shape.",
                "Then, count edges, vertices."],
         worked=_ex_tetra,
         questions=[("Faces? What shapes?", "5: 1 square, 4 triangles"),
                    ("Edges?", "8"), ("Vertices?", "5")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, build the prism net.", "Next, list its properties.",
                "Then, prism or pyramid? Why?"],
         worked=_ex_prism_pyramid,
         questions=[("Faces? What shapes?", "5: 2 triangles, 3 rectangles"),
                    ("Edges and vertices?", "9 edges, 6 vertices"),
                    ("Prism or pyramid? Why?",
                     "prism: a triangle at both ends")]),
]


def you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Build and Describe", YOU_DO_PARTS,
        top_line="Mild: build the cube. Core: build the pyramid and the prism. "
                 "Answer in your grid book.",
        note_lines=[
            "SAY:",
            "- Your turn. Build each object from its net, then describe it in your",
            "  grid book.",
            "- Mild pairs: Part 1, and build the cube. Core pairs: build the square",
            "  pyramid (Part 2) and the triangular prism (Part 3).",
            "- No printed net? Draw the cube net on grid paper with each face 5",
            "  squares by 5 squares, and cut it out.",
            "",
            "DO:",
            "- 22 minutes across both Your Turn slides (cutting takes time).",
            "  Circulate: start with the students who chose D in Hinge 1 or C in",
            "  Hinge 2.",
            "- Core pairs: one partner folds the pyramid, one the prism, then swap",
            "  to count both. Mild pairs who finish move to Part 2 with a spare",
            "  Pyramid Net.",
            "- Print the Cube net for Mild pairs and the Pyramid and Prism nets for",
            "  Core pairs. Scissors and tape on every table.",
            "- Print the Enabling Scaffold for students who need the cube net drawn",
            "  and numbered.",
            "- Feedback names the step: You turned your pyramid to count the base",
            "  - that is why you found 5 faces.",
            "",
            "TEACHER NOTES:",
            "Part 1: (a) square  (b) 4 straight sides  (c) the top (the lid).",
            "Part 2: (d) 5: 1 square, 4 triangles  (e) 8  (f) 5.",
            "Part 3: (g) 5: 2 triangles, 3 rectangles  (h) 9 edges, 6 vertices",
            "(i) prism - the same triangle at both ends.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- Counting the corners of the net instead of the folded object.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    SH.draw_net(sl, "cube", x + 0.20, y + 0.05, 1.80, 2.10)
    SH.draw_net(sl, BLOCK, x + 2.80, y + 0.45, 2.10, 1.40)
    textbox(sl, x + 0.10, y + 2.25, 2.10, 0.40, "Cube net", size=15, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)
    textbox(sl, x + 2.70, y + 2.25, 2.40, 0.40, "Not a cube net", size=15,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, choose a base square.",
         "Next, fold the others up in your head.",
         "Then, check no two land on the same side."],
        _ex_extension,
        [
            ("Draw a different net for a cube (not the cross). Test it by folding.",
             "Many answers: 11 nets work. Test by folding."),
            ("5 squares in a row with 1 square on top. Will it fold into a cube? "
             "Why?",
             "No. The 1st and 5th squares land on the same side."),
            ("Design a net for a box to hold 3 tennis balls in a row. Label it.",
             "2 square ends, 4 long rectangles"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Not every set of 6 squares is a cube net. In the worked example the",
            "  2 by 3 block cannot fold: some squares land on top of each other.",
            "- Pick a base square, fold the rest up in your head, and check that",
            "  every side of the cube gets exactly one square.",
            "",
            "DO:",
            "- Grid paper and scissors so students can test their nets.",
            "- Print the Extension sheet for students who want the nets drawn.",
            "",
            "TEACHER NOTES:",
            "There are 11 different cube nets. (j) any of them except the cross.",
            "(k) no - 5 in a row overlaps. (l) a long box: 2 square ends and 4",
            "long rectangles (designing packaging is the VC2M5SP01 elaboration).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- Nets with a 2 by 2 block of squares: they never fold into a cube.",
        ],
        blurb="Level 5: will it fold?",
        worked_heading="Worked example - will it fold into a cube?",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_2 = dict(
    session=2,
    lesson_label="Lesson 2",
    topic="Shape: Build It from a Net",
    header_notes=[
        "SAY:",
        "- Yesterday we described 3D objects. Today we build them from nets.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 5, Session 2 of 3 - the lesson the brief asked for: making",
        "3D shapes from nets and listing their properties.",
        "Print the nets (Cube for Mild pairs; Pyramid and Prism for Core pairs)",
        "and have scissors and tape ready. A small box to cut open for the Launch,",
        "a cereal box for the We Do, and a cut-out cube net to fold under the",
        "visualiser in the I Do. Print about 6 spare Pyramid Nets for the re-teach and",
        "early finishers. Sticky dots for the re-teach.",
        "",
        "PRIOR KNOWLEDGE: faces, edges and vertices from Session 1. Use the",
        "Session 1 exit ticket sort to choose who starts at Part 1.",
        "",
        "DECISION POINTS: Hinge 1 (matching a net), Hinge 2 (vertices after",
        "folding), Exit Ticket.",
    ],
    review_focus="Make Both Sides of the Equals Sign the Same",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Algebra: equivalence.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. About 4 minutes - no Do Now today: the building needs",
        "the time.",
    ],
    reviews=[daily_review],
    launch_title="Prior Knowledge: Unfold the Box",
    launch_materials="A small box to cut open, and scissors",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes. I need a box and scissors.",
        "",
        "DO:",
        "- A tissue box or small cube box at the front, ready to cut open.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 2)),
    intention="We are learning to build 3D objects from nets and list their "
              "properties.",
    criteria=["name the 2D shapes in a net, like 6 squares.",
              "fold a net into a 3D object and count its faces, edges and vertices.",
              "explain which object a net makes, and compare prisms and pyramids."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: every box and package starts as a flat net.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (naming 2D shapes, VC2M2SP01), so it is",
        "in reach for everyone.",
    ],
    word_a="Net",
    word_b="Properties",
    mini_a=mini_net,
    mini_b=mini_properties,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_net,
    vocab_b=vocab_properties,
    explore_title="Build It from a Net",
    explore_label="Cube Net (Nets to Build)",
    explore_links=[("Pyramid Net", "Resources/Session 2 Pyramid Net.pdf"),
                   ("Prism Net", "Resources/Session 2 Prism Net.pdf")],
    explore_notes=[
        "SAY:",
        "- For the Explore you need scissors, tape, your grid book and a partner.",
        "",
        "DO:",
        "- Three full-page nets with tabs, each linked here: the Cube Net for Mild",
        "  pairs, the Pyramid Net and Prism Net for Core pairs. Click to open.",
        "- Print the Enabling Scaffold for students who need the cube net drawn",
        "  and numbered.",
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
    exit_questions=("A net has 2 triangles and 3 rectangles. Name the object. How "
                    "many vertices?",
                    "Sam says 6 squares in a row will fold into a cube. Is he "
                    "right?"),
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
        "Answers: a triangular prism, 6 vertices. Sam is wrong: in a row the end",
        "squares land on the same side and two sides are left open.",
        "",
        "WATCH FOR:",
        "- Question 1 answered 5 vertices: faces and vertices mixed up again.",
        "",
        "SORT THE BOARDS for Session 3:",
        "- Both right: ready for the cubby project at Part 2.",
        "- Question 1 right only: show a cube net that does not fold, with paper.",
        "- Question 2 right only: re-teach counting vertices on a folded prism.",
        "- Neither: Part 1 with the Enabling Scaffold and real objects.",
    ],
    reflect_criteria=["I can name the 2D shapes in a net.",
                      "I can fold a net and count its properties.",
                      "I can explain which object a net makes."],
    reflect_question="Turn and talk: how can you tell what a net will make before "
                     "you fold it?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how can you tell what a net will make",
        "  before you fold it?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners. Keep the built objects for Session 3.",
        "",
        "TEACHER NOTES:",
        "Looking for: count each shape; a prism has the same shape at both ends;",
        "a pyramid has triangles meeting at an apex. Tomorrow students design a",
        "cubby house from these objects.",
    ],
)
