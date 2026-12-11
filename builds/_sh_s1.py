"""
Session 1 - Faces, Edges and Vertices (Year 3/4, Term 4 Week 5).

Core: VC2M3SP01 - classify objects (prisms, pyramids, cylinders, cones, spheres)
by the shape and number of faces, surfaces, edges and vertices; VC2M4SP01 -
compare 2D shapes with 3D objects and name the 2D faces of 3D objects.

Floor: VC2M2SP01 - name 2D shapes and count their sides, curved and straight.
Ceiling: VC2M5SP01 - connect an object to its net.

The session turns on hidden parts: a 3D object has faces, edges and vertices you
cannot see from one side. Hinge 1 checks hidden faces; Hinge 2 checks faces
versus vertices.
"""

from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import BLACK, BLUE, CHALK, GREEN, RED, capture, textbox
import _sh_vis as SH
from _sh_vis import label, prop_row
from _va_vis import option_row, ring, step_at
from _sh_common import (
    built, hinge, organiser, reteach, review_slide, vocab_card, you_do_extension,
    you_do_parts,
)

STEP_X = 6.55


def highlight_face(sl, solid, drawn, index, color=RED, width=4.0):
    pts = drawn["pts"]
    return SH.poly(sl, [pts[i] for i in solid.faces[index][1]], fill=None,
                   line=color, width=width)


def front_face(solid):
    """Index of the visible face that points most towards the viewer."""
    best, best_z = None, 1e9
    for i, (_, _, n) in enumerate(solid.faces):
        if solid.visible(i) and n[2] < best_z:
            best, best_z = i, n[2]
    return best


# ======================================================================================
# Daily Review - place value: partition into tens of thousands and beyond
# ======================================================================================

def daily_review(prs):
    return review_slide(
        prs,
        "Daily Review: Partition Big Numbers",
        "Write each number in parts, or put the parts back together.",
        [
            {"q": "Partition 34 567", "a": "30 000 + 4000 + 500 + 60 + 7"},
            {"q": "The value of the 6 in 62 135?", "a": "60 000"},
            {"q": "50 000 + 3000 + 40 + 9 = ?", "a": "53 049"},
            {"q": "48 206 = __ thousands + 206", "a": "48 thousands"},
        ],
        [
            "SAY:",
            "- Daily Review. Place value: big numbers.",
            "- Partition means split the number into the value of each digit.",
            "- Number 3 has no hundreds. Number 4 renames: 48 thousands.",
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
            "Spaced retrieval of place value to tens of thousands and beyond. Recall,",
            "not new teaching - keep it to 4 minutes.",
            "",
            "WATCH FOR:",
            "- Number 3: boards showing 5349. The zero holds the hundreds place.",
        ],
        question_size=24,
        answer_size=21,
    )


# ======================================================================================
# Launch - flat or solid?
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: [
                SH.rect(sl, 1.60, 2.35, 2.30, 2.30, fill=SH.FACE_COLOURS["square"]),
                label(sl, 0.85, 4.80, 3.80, "a square", size=22, color=BLACK),
            ]),
            capture(sl, lambda: list(SH.draw_solid(
                sl, SH.cube(), 7.30, 2.10, 3.20, 2.70)["faces"].values())
                + [label(sl, 6.90, 4.80, 4.00, "a cube", size=22, color=BLACK)]),
            capture(sl, lambda: [
                textbox(sl, 0.85, 5.25, 4.80, 0.90,
                        ["2D: flat.", "Sides and corners."], size=20, bold=True,
                        color=BLUE, align=PP_ALIGN.CENTER),
                textbox(sl, 6.40, 5.25, 4.90, 0.90,
                        ["3D: solid.", "Faces, edges and vertices."], size=20,
                        bold=True, color=GREEN, align=PP_ALIGN.CENTER),
            ]),
            capture(sl, lambda: SH.rule_banner(
                sl, 0.85, 6.30, 11.60,
                "The faces of a 3D object are 2D shapes. A cube has 6 square faces.",
                size=19, h=0.60)),
        ]

    return built(
        prs, "Flat or Solid?", "materials", draw,
        [
            "SAY:",
            "- Here is a square. It is flat - it has length and width. We call it 2D.",
            "- Here is a cube. It is solid - it has length, width and height. 3D.",
            "- A square has sides and corners. A cube has faces, edges and vertices.",
            "- Turn and tell: what 2D shape are the faces of the cube?",
            "",
            "DO:",
            "- Hold up a real cube (a die or a block) and a paper square.",
            "- Press the cube onto paper and trace one face: a square.",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - the square.",
            "CLICK 2 - the cube.",
            "CLICK 3 - 2D and 3D words.",
            "CLICK 4 - the big idea.",
            "",
            "TEACHER NOTES:",
            "Describing the similarities and differences between 2D shapes and 3D",
            "objects is the VC2M4SP01 elaboration. Some students may remember faces",
            "and corners from earlier years; if this feels new, that is okay.",
        ],
        prompt="One is flat. One is solid. What is the difference?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_face(sl, cx, top, cw, ch):
    solid = SH.cube()
    drawn = SH.draw_solid(sl, solid, cx - 1.05, top + 0.20, 2.10, 1.75)
    highlight_face(sl, solid, drawn, front_face(solid))
    label(sl, cx - 2.10, top + 2.10, 4.20, "a flat face", color=RED)


def mini_vertex(sl, cx, top, cw, ch):
    solid = SH.cube()
    drawn = SH.draw_solid(sl, solid, cx - 1.05, top + 0.20, 2.10, 1.75)
    SH.vertex_dots(sl, solid, drawn, r=0.08)
    label(sl, cx - 2.10, top + 2.10, 4.20, "8 vertices", color=RED)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two words today. Read them with me.",
    "- Face. A flat surface of a 3D object.",
    "- Vertex. A corner, where edges meet. More than one vertex: vertices.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three.",
    "- Point to the diagram as you say the word.",
    "",
    "TEACHER NOTES:",
    "Edge (where two faces meet) is taught in the I Do with the cube.",
]


def vocab_face(prs):
    def example(sl, x, y, w, h):
        solid = SH.cube()
        drawn = SH.draw_solid(sl, solid, x + 1.30, y + 0.05, 2.60, 2.20)
        highlight_face(sl, solid, drawn, front_face(solid))

    def nonexample(sl, x, y, w, h):
        parts = SH.cylinder(sl, x + 1.85, y + 0.05, 1.60, 2.20)
        parts["body"].line.color.rgb = RED          # the curved side, not a face
        parts["body"].line.width = SH.Pt(3.5)

    return vocab_card(
        prs, "Face",
        "A flat surface of a 3D object. Every face is a 2D shape.",
        ["The front of a cube is a face.", "It is a square."],
        ["The curved side of a can", "is not flat, so not a face."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Face. Say it with me.",
            "- A face is flat. Lay your hand on the front of a box - flat. A face.",
            "- Non-example: the curved side of a can. It is not flat, so we call it",
            "  a curved surface, not a face.",
            "",
            "DO:",
            "- Each pair puts a hand flat on one face of an object from the tub.",
            "",
            "WATCH FOR:",
            "- Students who call the curved side of a cylinder a face.",
        ])


def vocab_vertex(prs):
    def example(sl, x, y, w, h):
        solid = SH.cube()
        drawn = SH.draw_solid(sl, solid, x + 1.30, y + 0.05, 2.60, 2.20)
        SH.vertex_dots(sl, solid, drawn)

    def nonexample(sl, x, y, w, h):
        solid = SH.cube()
        drawn = SH.draw_solid(sl, solid, x + 1.30, y + 0.05, 2.60, 2.20)
        pts = drawn["pts"]
        mx = (pts[0][0] + pts[1][0]) / 2.0
        my = (pts[0][1] + pts[1][1]) / 2.0
        SH.dot(sl, mx, my, r=0.11, color=RED)

    return vocab_card(
        prs, "Vertex",
        "A corner of a 3D object, where edges meet. More than one: vertices.",
        ["Corners where 3 edges meet.", "A cube has 8 vertices."],
        ["The middle of an edge", "is not a vertex."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Vertex. Say it with me. More than one vertex: vertices.",
            "- A vertex is a corner, where edges meet. Touch one on your object.",
            "- Non-example: the middle of an edge is not a corner, so it is not a",
            "  vertex.",
            "",
            "DO:",
            "- Pairs touch and count every vertex on a box from the tub.",
        ])


# ======================================================================================
# I Do
# ======================================================================================

def i_do_1(prs):
    def draw(sl):
        solid = SH.cube()
        drawn = SH.draw_solid(sl, solid, 1.00, 2.50, 4.40, 4.00)
        return [
            capture(sl, lambda: SH.face_numbers(sl, solid, drawn, size=22))
            + step_at(sl, STEP_X, 2.20, 1, "Faces: 3 I can see, 3 hidden. "
                      "6 faces, all squares.", w=4.80),
            capture(sl, lambda: SH.edge_lines(sl, solid, drawn))
            + step_at(sl, STEP_X, 3.05, 2, "Edges, where 2 faces meet: 4 on top, "
                      "4 on the bottom, 4 up the sides. 12.", w=4.80),
            capture(sl, lambda: SH.vertex_dots(sl, solid, drawn, numbers=True))
            + step_at(sl, STEP_X, 3.90, 3, "Vertices, where edges meet: 4 on top, "
                      "4 on the bottom. 8.", w=4.80),
            capture(sl, lambda: prop_row(sl, STEP_X, 5.00, 6.25,
                                         ["Object", "Faces", "Edges", "Vertices"],
                                         head=True)
                    + prop_row(sl, STEP_X, 5.52, 6.25, ["Cube", "6", "12", "8"])),
        ]

    return built(
        prs, "I Do: A Cube", "teacher", draw,
        [
            "SAY:",
            "- Watch me describe a cube.",
            "- Faces first. I can see 3: the front, the top and the side. But 3 are",
            "  hidden: the back, the bottom and the other side. 6 faces, all squares.",
            "- Edges are where two faces meet. 4 round the top, 4 round the bottom,",
            "  4 going up. 12 edges.",
            "- Vertices are where edges meet. 4 on top, 4 on the bottom. 8.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- What can I not see? The dashed lines show the hidden edges.",
            "- Did I count each one once? I count in groups: top, bottom, sides.",
            "",
            "CHECK (mid-model): before click 3 - boards: how many vertices does a",
            "cube have? Write it... chin it... show me. Expect 8.",
            "",
            "DO:",
            "- Hold a real cube. Turn it to show the hidden faces as you count.",
            "",
            "CLICK 1 - the faces.",
            "CLICK 2 - the edges.",
            "CLICK 3 - the vertices.",
            "CLICK 4 - the properties table.",
            "",
            "TEACHER NOTES:",
            "Success criterion 2. Count in groups (top, bottom, sides) so nothing is",
            "counted twice - that is the strategy students copy.",
        ],
        prompt="How many faces, edges and vertices does a cube have?",
    )


def i_do_2(prs):
    def draw(sl):
        box_ = SH.box(1.5, 0.9, 1.0)
        pyr = SH.square_pyramid()
        d1 = SH.draw_solid(sl, box_, 0.80, 2.15, 2.70, 1.90)
        d2 = SH.draw_solid(sl, pyr, 3.70, 2.05, 2.50, 2.10)
        label(sl, 0.80, 4.10, 2.70, "rectangular prism")
        label(sl, 3.70, 4.10, 2.50, "square pyramid")
        return [
            capture(sl, lambda: SH.vertex_dots(sl, box_, d1, r=0.07))
            + step_at(sl, STEP_X, 2.20, 1, "Rectangular prism: 6 rectangle faces, "
                      "12 edges, 8 vertices - like a cube.", w=4.80),
            capture(sl, lambda: SH.face_numbers(sl, pyr, d2, size=18))
            + step_at(sl, STEP_X, 3.05, 2, "Square pyramid: 1 square and 4 "
                      "triangles. 5 faces.", w=4.80),
            capture(sl, lambda: SH.vertex_dots(sl, pyr, d2, r=0.07))
            + step_at(sl, STEP_X, 3.90, 3, "8 edges: 4 round the base, 4 up. "
                      "5 vertices: 4 + the apex.", w=4.80),
            capture(sl, lambda: prop_row(sl, 0.80, 4.60, 5.40,
                                         ["Object", "Faces", "Edges", "Vertices"],
                                         head=True, size=15)
                    + prop_row(sl, 0.80, 5.12, 5.40, ["Rect. prism", "6", "12", "8"],
                               size=15)
                    + prop_row(sl, 0.80, 5.64, 5.40, ["Sq. pyramid", "5", "8", "5"],
                               size=15))
            + step_at(sl, STEP_X, 4.75, 4, "Record each object in a table.", w=4.80),
            step_at(sl, STEP_X, 5.60, 5, "Prism: same shape at both ends. "
                    "Pyramid: faces meet at an apex.", w=4.80),
        ]

    return built(
        prs, "I Do: Prism or Pyramid?", "teacher", draw,
        [
            "SAY:",
            "- A rectangular prism, like a cereal box: 6 rectangle faces, 12 edges,",
            "  8 vertices - the same counts as a cube.",
            "- A square pyramid: a square base and 4 triangles. 5 faces.",
            "- Edges: 4 round the base and 4 going up to the top. 8 edges.",
            "- Vertices: 4 on the base and 1 at the top - the apex. 5 vertices.",
            "- A prism has the same shape at both ends. A pyramid's faces meet at",
            "  one point, the apex.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Is there a hidden face? Yes - the square base underneath.",
            "- Prism or pyramid? Do the faces meet at a point? Yes: pyramid.",
            "",
            "CHECK (mid-model): before click 3 - boards: how many vertices on the",
            "pyramid? Write it... chin it... show me. Expect 5.",
            "",
            "CLICK 1 - the prism's vertices.",
            "CLICK 2 - the pyramid's faces.",
            "CLICK 3 - the pyramid's vertices.",
            "CLICK 4 - the table.",
            "CLICK 5 - prism or pyramid.",
            "",
            "TEACHER NOTES:",
            "Classifying prisms and pyramids by faces, edges and vertices is the",
            "VC2M3SP01 elaboration. Success criteria 2 and 3.",
        ],
        prompt="Two objects. How are they the same? How are they different?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "3"), ("B", "5"), ("C", "6"), ("D", "9")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=36)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + SH.answer_banner(sl, 0.80, 3.50, 6.40, "B - 5 faces", size=26,
                                       h=0.62)),
            capture(sl, lambda: (lambda solid, drawn: SH.face_numbers(
                sl, solid, drawn, size=16) + list(drawn["faces"].values())
                + drawn["hidden"])(*(lambda s: (s, SH.draw_solid(
                    sl, s, 8.30, 3.40, 3.60, 1.90)))(SH.tri_prism()))
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["2 triangles + 3 rectangles = 5 faces.",
                            "You can only see some of them at once."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Triangular prism: how many faces?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Counting only the faces you can see",
        "Students who choose A count only the faces they can see from the front "
        "and stop. A 3D "
        "object has faces at the back and underneath too. Turn a real prism and "
        "count every face: 2 triangles at the ends, 3 rectangles round the sides.",
        [
            "SAY:",
            "- How many faces does a triangular prism have?",
            "- Think about the faces you cannot see.",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the prism with its faces.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        items = [(3, "triangle", "3 sides"), (4, "square", "4 sides"),
                 (5, "pentagon", "5 sides"), (6, "hexagon", "6 sides")]
        for i, (n, name, sides) in enumerate(items):
            cx = 1.70 + i * 2.35
            rot = 45 if n == 4 else 90
            SH.regular(sl, cx, 3.05, 0.78, n, rotation=rot,
                       fill=SH.FACE_COLOURS["triangle" if n == 3 else
                                            "square" if n == 4 else "other"])
            label(sl, cx - 1.10, 3.95, 2.20, name, size=18, color=BLACK)
            label(sl, cx - 1.10, 4.32, 2.20, sides, size=16, color=BLUE)
        SH.circle(sl, 11.10, 3.05, 0.72, fill=SH.FACE_COLOURS["circle"])
        label(sl, 10.00, 3.95, 2.20, "circle", size=18, color=BLACK)
        label(sl, 10.00, 4.32, 2.20, "1 curved side", size=16, color=BLUE)
        textbox(sl, 0.95, 4.95, 11.40, 1.00,
                ["Every face is a 2D shape. Name it and count its straight sides.",
                 "Trace one face of a box on paper. What shape do you get?"],
                size=20, color=BLACK, space_after=6)
        SH.answer_banner(sl, 0.95, 6.15, 11.40, "A cube's faces are squares: 4 sides",
                         size=24, h=0.62)

    return reteach(
        prs, "Faces Are 2D Shapes",
        "Name each shape and count its sides.",
        draw,
        [
            "SAY:",
            "- Each face of a 3D object is a flat, 2D shape.",
            "- Name each one with me and count the straight sides.",
            "- A circle has one curved side and no corners.",
            "",
            "DO:",
            "- Students trace a face of a box and a can on paper and name the shape.",
            "- Try next: a die. Expect square, 4 sides, 6 faces.",
        ],
    )


# ======================================================================================
# We Do - curved surfaces
# ======================================================================================

def we_do(prs):
    def draw(sl):
        cyl = SH.cylinder(sl, 0.90, 2.25, 1.55, 2.10)
        cn = SH.cone(sl, 2.85, 2.25, 1.60, 2.10)
        sph = SH.sphere(sl, 4.75, 2.55, 1.60)
        label(sl, 0.60, 4.50, 2.10, "cylinder")
        label(sl, 2.60, 4.50, 2.10, "cone")
        label(sl, 4.50, 4.50, 2.10, "sphere")
        return [
            capture(sl, lambda: SH.curved_edge(sl, cyl["edges"][0])
                    + SH.curved_edge(sl, cyl["edges"][1]))
            + step_at(sl, STEP_X, 2.20, 1, "I do the cylinder: 2 flat faces, 1 "
                      "curved surface, 2 curved edges, 0 vertices.", w=4.80),
            step_at(sl, STEP_X, 3.05, 2, "Boards: the cone. Faces? Curved "
                    "surface? Edges? Vertices?", w=4.80),
            capture(sl, lambda: SH.curved_edge(sl, cn["base"])
                    + [SH.dot(sl, cn["apex"][0], cn["apex"][1], r=0.10)])
            + step_at(sl, STEP_X, 3.90, 3, "Cone: 1 flat face, 1 curved surface, "
                      "1 curved edge, 1 vertex.", w=4.80),
            step_at(sl, STEP_X, 4.75, 4, "Boards: the sphere.", w=4.80),
            step_at(sl, STEP_X, 5.60, 5, "Sphere: 1 curved surface. No flat "
                    "faces, edges or vertices.", w=4.80)
            + SH.rule_banner(sl, 0.80, 5.15, 5.50, "Curved surfaces roll. "
                             "Flat faces stack.", size=18, h=0.60),
        ]

    return built(
        prs, "We Do: Curved Surfaces", "turntalk", draw,
        [
            "SAY:",
            "- Some objects have curved surfaces.",
            "- I will do the cylinder: 2 flat faces - circles - and 1 curved",
            "  surface. 2 curved edges where they meet. No corners, so 0 vertices.",
            "- Your turn: the cone. Faces, curved surface, edges, vertices.",
            "  Write it... chin it... show me.",
            "- Now the sphere. Write it... chin it... show me.",
            "",
            "DO:",
            "- Pass a can, a party hat and a ball round each table as you go.",
            "- Cold call after the cone: How do you know the point is a vertex?",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - the cylinder, done by the teacher.",
            "CLICK 2 - students describe the cone.",
            "CLICK 3 - the cone.",
            "CLICK 4 - students describe the sphere.",
            "CLICK 5 - the sphere, and the big idea.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher does the first object, students do",
            "the rest. Year 3/4 convention: a curved surface is not a face; a cone's",
            "point counts as a vertex.",
        ],
        prompt="A can, a party hat and a ball. Describe each one.",
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "cube"), ("B", "square pyramid"), ("C", "triangular prism"),
               ("D", "cone")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=20)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + SH.answer_banner(sl, 0.80, 3.50, 6.40, "B - square pyramid",
                                       size=24, h=0.62)),
            capture(sl, lambda: (lambda solid: (lambda drawn: list(
                drawn["faces"].values()) + drawn["hidden"] + SH.vertex_dots(
                sl, solid, drawn, numbers=True))(SH.draw_solid(
                    sl, solid, 8.90, 3.45, 2.50, 1.45)))(SH.square_pyramid())
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["4 vertices round the base + 1 apex = 5.",
                            "Cube 8, triangular prism 6, cone 1."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which object has 5 vertices?",
        "Show me A, B, C or D on your whiteboard.",
        draw,
        "Mixing up faces and vertices",
        "Students who choose C remember the number 5 from the triangular prism - "
        "but it has 5 faces, not 5 vertices. Faces are flat surfaces; vertices are "
        "the corners where edges meet. A triangular prism has 6 vertices.",
        [
            "SAY:",
            "- Which object has 5 vertices? Vertices - the corners.",
            "- Picture each object, or hold it, and count the corners.",
            "- Write the letter. Write it... chin it... show me.",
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
        solid = SH.cube()
        drawn = SH.draw_solid(sl, solid, 1.00, 2.20, 3.60, 3.40)
        SH.vertex_dots(sl, solid, drawn, numbers=True)
        textbox(sl, 5.30, 2.30, 7.20, 2.60,
                ["Face: a flat surface.",
                 "Edge: where 2 faces meet - a line.",
                 "Vertex: where edges meet - a corner.",
                 "Count corners in groups: 4 on top, 4 underneath = 8."],
                size=22, bold=True, color=CHALK, space_after=10)
        SH.answer_banner(sl, 1.00, 6.05, 11.40, "A cube has 6 faces but 8 vertices",
                         size=24, h=0.62)

    return reteach(
        prs, "Faces or Vertices?",
        "Touch and count the corners. Each corner is one vertex.",
        draw,
        [
            "SAY:",
            "- A face is flat. A vertex is a corner. They are not the same thing.",
            "- Put a sticker on each corner of a box as you count: 4 on top, 4 under.",
            "- 8 vertices. But only 6 faces.",
            "",
            "DO:",
            "- Pairs put a sticky dot on each vertex of a box, then count.",
            "- Try next: a square pyramid. Expect 5 vertices, 5 faces.",
        ],
    )


# ======================================================================================
# Your Turn - two slides
# ======================================================================================

def _ex_end_face(sl, x, y, w, h):
    SH.draw_object(sl, "triangular prism", x + 0.05, y + 0.02, 1.30, 0.90)
    textbox(sl, x + 1.45, y + 0.05, w - 1.45, h, ["Triangular prism.",
                                                  "End face: triangle,",
                                                  "3 sides."],
            size=13, bold=True, color=CHALK)


def _ex_cube_counts(sl, x, y, w, h):
    solid = SH.cube()
    drawn = SH.draw_solid(sl, solid, x + 0.10, y + 0.02, 1.10, 0.92)
    SH.vertex_dots(sl, solid, drawn, r=0.04)
    textbox(sl, x + 1.45, y + 0.05, w - 1.45, h, ["Cube: 6 faces,", "12 edges,",
                                                  "8 vertices."],
            size=13, bold=True, color=CHALK)


def _ex_compare(sl, x, y, w, h):
    SH.rect(sl, x + 0.10, y + 0.20, 0.55, 0.55, fill=SH.FACE_COLOURS["square"])
    SH.draw_object(sl, "cube", x + 0.80, y + 0.05, 0.85, 0.85)
    textbox(sl, x + 1.80, y + 0.02, w - 1.80, h, ["Same: squares.",
                                                  "Different: the cube",
                                                  "is solid, 6 faces."],
            size=13, bold=True, color=CHALK)


PART = {"ex_h": 1.40, "q_size": 15, "a_size": 14}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, look at the object.", "Next, name the face shape.",
                "Then, count its sides."],
         worked=_ex_end_face,
         questions=[("A face of a cube?", "square, 4 sides"),
                    ("A side face of a square pyramid?", "triangle, 3 sides"),
                    ("The top of a cylinder?", "circle, 1 curved side")]),
    dict(PART, tier="warm", label="Part 2", a_size=13,
         steps=["First, count the faces.", "Next, count the edges.",
                "Then, count the vertices."],
         worked=_ex_cube_counts,
         questions=[("Triangular pyramid?", "4 faces, 6 edges, 4 vertices"),
                    ("Triangular prism?", "5 faces, 9 edges, 6 vertices"),
                    ("Pentagonal prism?", "7 faces, 15 edges, 10 vertices")]),
    dict(PART, tier="warm", label="Part 3", q_size=13, a_size=13, a_dy=0.44,
         steps=["First, look at both objects.", "Next, find what is the same.",
                "Then, find what is different."],
         worked=_ex_compare,
         questions=[("Which have curved surfaces: cube, cylinder, cone, pyramid?",
                     "cylinder and cone"),
                    ("2 triangles and 3 rectangles: prism or pyramid?",
                     "prism: same triangle at both ends"),
                    ("A triangle and a triangular pyramid: what is different?",
                     "triangle: flat, 2D. Pyramid: solid, 3D")]),
]


PART_2_OBJECTS = ["triangular pyramid", "triangular prism", "pentagonal prism"]


def you_do_1(prs):
    sl = _you_do_1(prs)
    # Part 2 objects drawn beside each question, so a class without the sheet can count.
    x, qy = 0.45 + 4.05 + 0.17, 1.82 + 1.42 + PART["ex_h"] + 0.10
    row_h = (1.82 + 5.12 - 0.06 - qy) / 3.0
    for i, name in enumerate(PART_2_OBJECTS):
        SH.draw_object(sl, name, x + 3.42, qy + i * row_h + 0.06, 0.52, 0.58)
    return sl


def _you_do_1(prs):
    return you_do_parts(
        prs, "Your Turn (1 of 2): Describe 3D Objects", YOU_DO_PARTS,
        top_line="Use the objects on your table. Work in your grid book.",
        note_lines=[
            "SAY:",
            "- Your turn, in your grid book. Start with Part 1.",
            "- Use the real objects on your table - pick them up and turn them.",
            "- Part 2: make a table like mine: object, faces, edges, vertices.",
            "",
            "DO:",
            "- 15 minutes across both Your Turn slides. Circulate: start with the",
            "  students who chose A in Hinge 1 or C in Hinge 2.",
            "- Print the Enabling Scaffold for students who need the objects drawn",
            "  with the faces and corners marked.",
            "- Feedback names the step: You counted the hidden faces too - that is",
            "  why your prism has 5.",
            "",
            "TEACHER NOTES:",
            "These are the same questions as the Practice sheet, in the same order.",
            "Part 1: (a) square, 4  (b) triangle, 3  (c) circle, 1 curved side.",
            "Part 2: (d) triangular pyramid 4, 6, 4  (e) triangular prism 5, 9, 6",
            "(f) pentagonal prism 7, 15, 10 (2 pentagons + 5 rectangles; 5 edges",
            "round each end + 5 up; 5 vertices on each end).",
            "Part 3: (g) cylinder, cone  (h) prism  (i) the triangle is flat (2D)",
            "with 3 sides; the pyramid is solid (3D) with 4 triangle faces.",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- (e) answered 5, 9, 5: the student counted faces, then copied 5 for",
            "  vertices. Ask them to put a finger on each corner.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    SH.draw_net(sl, "square pyramid", x + 0.05, y + 0.05, 2.40, 2.40)
    SH.draw_object(sl, "square pyramid", x + 3.00, y + 0.55, 1.90, 1.60)
    textbox(sl, x + 2.55, y + 2.30, 2.60, 0.50, "folds into", size=14, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def you_do_2(prs):
    return you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, count each shape in the net.",
         "Next, picture the faces folding up.",
         "Then, name the object and its properties."],
        _ex_extension,
        [
            ("6 squares in a row, or 6 squares in a cross: which folds into a "
             "cube?",
             "the cross - in a row two squares overlap"),
            ("A net has 1 hexagon and 6 triangles. Name the object. How many "
             "vertices?",
             "a hexagonal pyramid, 7 vertices"),
            ("Sketch a net for a triangular prism. How many of each shape?",
             "2 triangles and 3 rectangles"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- A net is a flat pattern that folds into an object. Tomorrow we build",
            "  them; today we picture them.",
            "- Look at the worked example: a square and 4 triangles fold up into a",
            "  square pyramid.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) the cross (in a row, two squares land on the",
            "same side). (k) hexagonal pyramid, 7 vertices (6 round the base + 1",
            "on top). (l) 2 triangles and 3",
            "rectangles - 3 rectangles side by side with a triangle above and below.",
            "Level 5 descriptor VC2M5SP01: connect objects to their nets.",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (l), both triangles drawn on the same side. Ask: where are the 2",
            "  ends of the prism?",
        ],
        blurb="Level 5: nets",
        worked_heading="Worked example - from net to object",
    )


# ======================================================================================
# Config
# ======================================================================================

SESSION_1 = dict(
    session=1,
    lesson_label="Lesson 1",
    topic="Shape: Faces, Edges and Vertices",
    header_notes=[
        "SAY:",
        "- This week is all about 3D objects.",
        "- Today: faces, edges and vertices.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 5, Session 1 of 3. The foundation for the week: the words",
        "and the counting strategy (top, bottom, sides) that Sessions 2 and 3 use.",
        "A tub of real objects per table: boxes, cans, balls, party hats, dice.",
        "Sticky dots for the re-teach (vertices).",
        "There is no number fluency this week (as briefed).",
        "",
        "PRIOR KNOWLEDGE: names of 2D shapes and counting sides. If shaky, use the",
        "re-teach slides and the real objects.",
        "",
        "DECISION POINTS: Hinge 1 (hidden faces), Hinge 2 (faces vs vertices),",
        "Exit Ticket.",
    ],
    review_focus="Partition Numbers into Tens of Thousands and Beyond",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value: big numbers.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "Spaced retrieval. Keep it brisk - about 4 minutes.",
    ],
    reviews=[daily_review],
    launch_title="Prior Knowledge: Flat or Solid?",
    launch_materials="A tub of real objects per table: boxes, cans, balls, dice",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your eyes and your table's object tub.",
        "",
        "DO:",
        "- One tub per table before the lesson. A paper square and a die at the",
        "  front.",
    ],
    launch=lambda prs: (launch(prs), organiser(prs, 1)),
    intention="We are learning to describe 3D objects by their faces, edges and "
              "vertices.",
    criteria=["name 2D shapes and count their sides, like a square has 4 sides.",
              "count the faces, edges and vertices of a 3D object.",
              "compare 3D objects, and a 2D shape with a 3D object."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: builders, packers and designers all need to know how",
        "  many faces and corners an object has.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (VC2M2SP01), so it is in reach for",
        "everyone.",
    ],
    word_a="Face",
    word_b="Vertex",
    mini_a=mini_face,
    mini_b=mini_vertex,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_face,
    vocab_b=vocab_vertex,
    explore_title="Faces, Edges and Vertices",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, your grid book and your",
        "  table's object tub.",
        "",
        "DO:",
        "- The Practice sheet has the same questions as the first Your Turn",
        "  slide, with the objects drawn. Print it only if your class needs",
        "  paper. Click the link to open it.",
        "- Print the Enabling Scaffold for students who need the faces and",
        "  corners marked.",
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
    exit_questions=("A hexagonal prism has 2 hexagons and 6 rectangles. Faces, "
                    "edges, vertices?",
                    "Ali says a cylinder has 3 faces and 2 vertices. Fix it."),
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
        "Answers: 8 faces, 18 edges (6 + 6 + 6), 12 vertices (6 + 6).",
        "Ali counted the curved surface as a face and the edges as vertices:",
        "a cylinder has 2 flat faces and 1",
        "curved surface, 2 curved edges and 0 vertices.",
        "",
        "WATCH FOR:",
        "- Question 2 is the one to sort by.",
        "",
        "SORT THE BOARDS for Session 2:",
        "- Both right: start Your Turn at Part 2.",
        "- Question 1 right only: re-teach curved surfaces with a can first.",
        "- Question 2 right only: re-teach counting hidden parts with a real box.",
        "- Neither: Part 1 with the Enabling Scaffold and real objects.",
    ],
    reflect_criteria=["I can name 2D shapes and count their sides.",
                      "I can count faces, edges and vertices.",
                      "I can compare 3D objects and 2D shapes."],
    reflect_question="Turn and talk: how do you make sure you count the hidden "
                     "faces? What will you do next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: how do you make sure you count the hidden",
        "  faces? What will you do next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call two partners before you finish.",
        "",
        "TEACHER NOTES:",
        "Looking for: turn the object, count in groups (top, bottom, sides).",
        "Tomorrow we build these objects from nets.",
    ],
)
