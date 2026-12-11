"""
Term 4 Week 5, 2026 - Space: Shape (Year 3/4). This unit's own content: the
curriculum table, the weekly overview, the topic and resource names, the
advance organiser and the Do Now.

Everything that is the same for every CATCH unit lives in _catch_frames.py and
is re-exported here so the session modules can import from one place.

Three sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief. Number fluency is "none" all week, so no fluency block is built.

    Session 1  faces, edges and vertices: describe and   VC2M3SP01, VC2M4SP01
               classify 3D objects; 2D faces vs 3D objects
    Session 2  build it from a net: fold nets into a     VC2M3SP01, VC2M4SP01
               cube, pyramid and prism; list properties  (VC2M5SP01 at Spicy)
    Session 3  project - design a cubby house from 3D    VC2M4SP02, VC2M3SP01,
               objects, explain why each suits its job   VC2M4SP01

Level 2 (VC2M2SP01) is the floor - Mild sets, enabling scaffolds and every
re-teach slide. Level 5 (VC2M5SP01) is the ceiling - the Extension slides and
sheets.
"""

from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, ROOT, built, hinge, link_overview, reteach, review_slide,
    vocab_card, vocab_title, you_do_extension, you_do_parts,
)
import _sh_vis as SH

TERM_LINE = "Challenge     Week 5, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 3 - Space: Shape"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Faces, Edges and Vertices",
    2: "Build It from a Net",
    3: "Design a Cubby House",
}

# Must match PRACTICE_NAME in builds/build_catch_shape_resources.js.
PRACTICE_NAME = {
    1: "Session 1 Faces Edges Vertices Practice",
    2: "Session 2 Nets to Build",
    3: "Session 3 Cubby Design Planner",
}


def practice_link(session):
    return "Resources/%s.pdf" % PRACTICE_NAME[session]


CURRICULUM = [
    ("Level 2", [
        "VC2M2SP01: recognise, compare and classify shapes, referencing the "
        "number of sides and using spatial terms such as 'opposite', "
        "'parallel', 'curved' and 'straight'.",
    ], [
        "I can name 2D shapes and count their sides.",
        "I can say which sides are opposite or parallel.",
        "I can sort shapes by curved and straight sides.",
    ]),
    ("Level 3", [
        "VC2M3SP01: make, compare and classify objects, identifying key "
        "features and explaining why these features make them suited to their "
        "uses.",
    ], [
        "I can count faces, edges and vertices.",
        "I can make a 3D object from a net.",
        "I can say why a shape suits its job.",
    ]),
    ("Level 4", [
        "VC2M4SP01: explain and compare the geometric properties of "
        "two-dimensional shapes and three-dimensional objects.",
        "VC2M4SP02: represent and approximate composite shapes and objects in "
        "the environment, using combinations of familiar shapes and objects.",
    ], [
        "I can compare a 2D shape with a 3D object.",
        "I can name the 2D faces of a 3D object.",
        "I can build a model from familiar 3D objects.",
    ]),
    ("Level 5", [
        "VC2M5SP01: connect objects to their nets and build objects from their "
        "nets using spatial and geometric reasoning.",
    ], [
        "I can match an object to its net.",
        "I can predict if a net will fold into an object.",
        "I can design a net for a package.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3"],
    ["DAILY REVIEW",
     "Place value: partition numbers into tens of thousands, thousands, "
     "hundreds, tens and ones",
     "Algebra: find unknowns in equivalent number sentences (6 + 8 = □ + 10)",
     "Angles: acute, right, obtuse, straight, reflex and revolution"],
    ["FLUENCY (PLC)", "None this week", "None this week", "None this week"],
    ["LESSON FOCUS",
     "Faces, edges and vertices: describe and classify 3D objects; 2D faces of "
     "3D objects",
     "Build it from a net: fold nets into 3D objects and list their properties",
     "Project: design a cubby house from 3D objects and explain each choice"],
    ["RESOURCES", "Practice\nScaffold\nExtension\nAnswer Key",
     "Cube Net\nPyramid Net\nPrism Net\nScaffold\nExtension\nAnswer Key",
     "Planner\nScaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Three sessions this week, all about 3D objects.",
    "- We describe them, build them from nets, then design a cubby house.",
    "",
    "DO:",
    "- Collect a tub of real objects per table before Session 1: boxes, cans,",
    "  balls, party hats, dice, a Toblerone-style box.",
    "- Session 2: print the nets - Cube (Nets to Build) for Mild pairs, Pyramid",
    "  Net and Prism Net for Core pairs. Scissors and tape on every table.",
    "- Session 3: the objects tub again, plus paper for drawing.",
    "",
    "TEACHER NOTES:",
    "There is no number fluency this week (as briefed).",
    "Some students may remember faces and corners from earlier years; if this",
    "feels new, that is okay - every session starts with real objects.",
    "Year 3/4 counting convention used all week: a face is flat; a curved",
    "surface is not called a face; edges are where two surfaces meet; a vertex",
    "is where edges meet (a cone's point counts as a vertex).",
    "Slides 4 to 7 are hidden reference slides: learning model and icon legends.",
    "Reveals are on-slide animations. Click to step through each worked example.",
    "",
    "DECISION POINTS each session: Hinge 1, Hinge 2 and the Exit Ticket.",
]

CURRICULUM_NOTES = [
    "TEACHER NOTES:",
    "Victorian Curriculum 2.0 content descriptors for this week, Levels 2 to 5.",
    "Row 2 is the content descriptor. Row 3 is the matching I can progression.",
    "Year 3/4 sits across the Level 3 and Level 4 columns, and those two carry",
    "the I Do, We Do and hinge questions.",
    "Level 2 is the floor: the Mild sets, the enabling scaffolds and every",
    "re-teach slide are pitched there (2D shapes, sides, curved and straight).",
    "Level 5 is the ceiling: predicting and designing nets appear on the",
    "Extension slides and sheets.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that lesson.",
    "Session 1 builds the language: faces, edges, vertices. Session 2 uses it",
    "on objects students fold from nets (the lesson requested in the brief).",
    "Session 3 is the review project: a cubby house from 3D objects.",
    "There is no number fluency this week.",
]


def front_matter(prs):
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 3, OVERVIEW_NOTES,
                     focus_row_height=1.25)
    # Every resource name in the overview links to its sheet.
    table = next(s for s in prs.slides[2].shapes if s.has_table).table
    common = {"Scaffold": "Enabling Scaffold", "Extension": "Extension",
              "Answer Key": "Answer Key"}
    own = {1: {"Practice": PRACTICE_NAME[1]},
           2: {"Cube Net": "Session 2 Nets to Build",
               "Pyramid Net": "Session 2 Pyramid Net",
               "Prism Net": "Session 2 Prism Net"},
           3: {"Planner": PRACTICE_NAME[3]}}
    for n in (1, 2, 3):
        for para in table.cell(4, n).text_frame.paragraphs:
            for run in para.runs:
                name = own[n].get(run.text) or (
                    "Session %d %s" % (n, common[run.text])
                    if run.text in common else None)
                if name:
                    run.hyperlink.address = "Resources/%s.pdf" % name


def _no_fluency(prs, *args):
    """Number fluency is 'none' this week, as briefed."""
    return None


def session(prs, cfg):
    return F.session(prs, dict(cfg, practice_href=practice_link(cfg["session"]),
                               fluency_fn=_no_fluency, fluency_focus=None,
                               fluency_model=None, fluency_turn=None,
                               fluency_practice=None))


# --------------------------------------------------------------------------------------
# Advance organiser and Do Now
# --------------------------------------------------------------------------------------

ROUTINE = ["1. Faces?", "2. Edges?", "3. Vertices?", "4. Why this shape?"]


def routine_strip(sl, x, y, w, h=0.58, size=18, gap=0.14):
    chip_w = (w - gap * 3) / 4.0
    made = []
    for index, text in enumerate(ROUTINE):
        band = F.add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE,
                           x + index * (chip_w + gap), y, chip_w, h)
        band.fill.solid()
        band.fill.fore_color.rgb = (SH.ORANGE, SH.BLUE, SH.TEAL, SH.GREEN)[index]
        band.line.fill.background()
        made += [band, F.textbox(sl, x + index * (chip_w + gap), y, chip_w, h, text,
                                 size=size, bold=True, color=SH.WHITE,
                                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)]
    return made


MOVES = [("Describe", "Session 1", "faces, edges, vertices"),
         ("Build", "Session 2", "fold a net into an object"),
         ("Design", "Session 3", "a cubby from 3D objects")]

GREY_FILL = SH.RGBColor(0xEE, 0xEE, 0xEE)
GREY_LINE = SH.RGBColor(0xA6, 0xA6, 0xA6)


def move_cards(sl, states, y=2.10, h=3.50):
    out = []
    for index, ((title, when, caption), state) in enumerate(zip(MOVES, states)):
        x = 0.70 + index * 4.07
        before = set(s.shape_id for s in sl.shapes)
        live = state != "next"
        card = F.add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, 3.80, h)
        card.fill.solid()
        card.fill.fore_color.rgb = SH.PALE_BLUE if live else GREY_FILL
        card.line.color.rgb = SH.BLUE if state == "now" else GREY_LINE
        card.line.width = Pt(3.0 if state == "now" else 1.25)
        F.textbox(sl, x + 0.10, y + 0.07, 3.60, 0.44, title, size=21, bold=True,
                  color=SH.CHALK if live else GREY_LINE, align=PP_ALIGN.CENTER)
        colour = None if live else SH.RGBColor(0xDD, 0xDD, 0xDD)
        if index == 0:
            solid = SH.cube()
            drawn = SH.draw_solid(sl, solid, x + 1.05, y + 0.62, 1.70, 1.70,
                                  colour=colour)
            if live:
                SH.vertex_dots(sl, solid, drawn, r=0.06)
        elif index == 1:
            SH.draw_net(sl, "cube", x + 1.15, y + 0.60, 1.50, 1.80, colour=colour)
        else:
            base = SH.box(1.6, 0.9, 1.0, "rectangular prism")
            place = SH.fit(SH.box(1.6, 1.8, 1.0), x + 0.85, y + 0.60, 2.10, 1.80)
            SH.draw_solid(sl, base, 0, 0, 0, 0, colour=colour, place=place)
            SH.draw_solid(sl, SH.tri_prism(1.6, 0.9, 1.0), 0, 0, 0, 0,
                          colour=colour, place=place, offset=(0, 0.9, 0))
        F.textbox(sl, x + 0.10, y + 2.50, 3.60, 0.40, caption, size=16, bold=True,
                  color=SH.RED if live else GREY_LINE, align=PP_ALIGN.CENTER)
        tag = {"done": "Done", "now": "Today", "next": "Coming: " + when}[state]
        F.textbox(sl, x + 0.10, y + h - 0.46, 3.60, 0.40, tag, size=16, bold=True,
                  color={"done": SH.GREEN, "now": SH.BLUE, "next": GREY_LINE}[state],
                  align=PP_ALIGN.CENTER)
        out.append([s for s in sl.shapes if s.shape_id not in before])
    return out


ORGANISER_STATES = {1: ["now", "next", "next"], 2: ["done", "now", "next"],
                    3: ["done", "done", "now"]}
TODAY = {1: "describe 3D objects by their faces, edges and vertices",
         2: "build 3D objects from nets",
         3: "use what we know to design a cubby house"}


def organiser(prs, session):
    def draw(sl):
        return [
            [s for card in move_cards(sl, ORGANISER_STATES[session]) for s in card],
            F.capture(sl, lambda: routine_strip(sl, 0.70, 5.90, 11.94)),
        ]

    return built(
        prs, "Our Week: Three Shape Moves", "teacher", draw,
        [
            "SAY:",
            ("- This week we learn three shape moves." if session == 1 else
             "- This week we are learning three shape moves."),
            "- Today is the card with the blue border: we %s." % TODAY[session],
            "- Whatever the object, we ask the same four questions.",
            "- Read them with me, on three. Faces? Edges? Vertices? Why this shape?",
            "",
            "DO:",
            "- Choral read the four questions. Point back to them in the I Do,",
            "  the We Do and Your Turn.",
            "",
            "CLICK 1 - the three moves, today's one highlighted.",
            "CLICK 2 - the four questions we ask ourselves.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done, so students see the week build.",
        ],
        prompt="Three ways to work with 3D objects. Today is the blue one.",
    )


def do_now(prs, title, questions, note_lines):
    sl = review_slide(prs, "Do Now: " + title,
                      "From earlier this week. Answer on your whiteboard.",
                      questions, ["OPTIONAL: skip this Do Now if the Daily Review ran "
                                  "past 5 minutes.", ""] + note_lines,
                      question_size=24, answer_size=22)
    F.optional_icon(sl, 10.80, 0.18, 1.05)
    F.textbox(sl, 0.60, 4.70, 12.20, 0.44, "Ask yourself:", size=18, bold=True,
              color=F.CHALK)
    routine_strip(sl, 0.60, 5.20, 12.20)
    return sl
