"""
Term 4 Week 6, 2026 - Space: grids, maps and locations (Year 3/4). This unit's
own content: the curriculum table, the weekly overview, the topic and resource
names, the advance organiser and the map-based Your Turn frame.

Everything that is the same for every CATCH unit lives in _catch_frames.py and
is re-exported here so the session modules can import from one place.

Four sessions, planned from the Victorian Curriculum 2.0 descriptors in the
weekly brief. Number fluency (PLC) is skipped this week, as instructed.

    Session 1  Map it: maps from a bird's-eye view;      VC2M3SP02
               landmarks relative to each other
    Session 2  Grid it: grid references, letter then     VC2M4SP03
               number
    Session 3  Move it: pathways with compass directions VC2M4SP03, VC2M3SP02
               and grid references
    Session 4  Use it: review and application - plan a   VC2M3SP02, VC2M4SP03
               school fair, solve route problems

Level 2 (VC2M2SP02) is the floor - Mild sets, enabling scaffolds and every
re-teach slide. Level 5 (VC2M5SP02) is the ceiling - the Extension slides and
sheets (coordinates: lines numbered from 0, across then up).
"""

from pptx.enum.text import PP_ALIGN

import _catch_frames as F
from _catch_frames import (  # noqa: F401  (the session modules import these)
    BAND, ROOT, band_panel, built, hinge, link_overview, reteach, review_slide,
    vocab_card, vocab_title, you_do_extension,
)
from _catch_lib import capture, click_note, click_reveal, notes, white_slide
import _map_vis as M
from _map_vis import BLACK, BLUE, CHALK, GREEN, RED, WHITE, textbox

TERM_LINE = "Challenge     Week 6, Term 4, 2026"
UNIT_LINE = "Sessions 1 to 4 - Space: Grids, Maps and Locations"
YEAR_LEVEL = "Year 3/4"

TOPIC = {
    1: "Maps from Above",
    2: "Grid References",
    3: "Pathways and Directions",
    4: "Plan the School Fair",
}


def scaffold_link(session):
    return "Resources/Session %d Enabling Scaffold.pdf" % session


def extension_link(session):
    return "Resources/Session %d Extension.pdf" % session


CURRICULUM = [
    ("Level 2", [
        "VC2M2SP02: locate positions in two-dimensional representations of a "
        "familiar space; move positions by following directions and pathways",
    ], [
        "I can find places on a map of a space I know.",
        "I can follow directions like 2 forward, 1 right.",
        "I can give directions to a friend.",
    ]),
    ("Level 3", [
        "VC2M3SP02: interpret and create two-dimensional representations of "
        "familiar environments, locating key landmarks and objects relative to "
        "each other",
    ], [
        "I can read a map drawn from a bird's-eye view.",
        "I can say where landmarks are, using next to and between.",
        "I can draw a map of a space I know, with a key.",
    ]),
    ("Level 4", [
        "VC2M4SP03: create and interpret grid reference systems using grid "
        "references and directions to locate and describe positions and pathways",
    ], [
        "I can name a square with a grid reference, like B3.",
        "I can find a place from its grid reference.",
        "I can describe a path with directions and grid references.",
    ]),
    ("Level 5", [
        "VC2M5SP02: construct a grid coordinate system that uses coordinates to "
        "locate positions within a space; use coordinates and directional "
        "language to describe position and movement",
    ], [
        "I can plot a point from its coordinates, like (3, 2).",
        "I can say how a grid reference and a coordinate are different.",
        "I can describe a move on a coordinate grid.",
    ]),
]

WEEKLY_OVERVIEW = [
    ["*Click a session to jump to that lesson", "Session 1", "Session 2",
     "Session 3", "Session 4"],
    ["DAILY REVIEW",
     "Place value: expanded (factor) form; order numbers to 10 000",
     "Algebra: find unknowns in equivalent number sentences (6 + 8 = □ + 10)",
     "Algebra: continue and create number patterns using multiplication",
     "Multiplicative thinking: facts to 10 x 10 and related division facts"],
    ["FLUENCY (PLC)", "None this week", "None this week", "None this week",
     "None this week"],
    ["LESSON FOCUS",
     "Map it: read and draw maps from a bird's-eye view; say where landmarks are",
     "Grid it: name and find places with grid references - letter, then number",
     "Move it: follow and describe paths with compass directions and grid "
     "references",
     "Use it (review and application): plan a school fair map and solve route "
     "problems"],
    ["RESOURCES", "Scaffold\nExtension\nAnswer Key", "Scaffold\nExtension\nAnswer Key",
     "Scaffold\nExtension\nAnswer Key", "Scaffold\nExtension\nAnswer Key"],
]

TITLE_NOTES = [
    "SAY:",
    "- Four sessions this week, all about maps and grids.",
    "- We read maps from above, use grid references, follow paths, then plan a",
    "  school fair.",
    "",
    "DO:",
    "- Whiteboards and grid books every session.",
    "- Sessions 2 and 3: masking tape for a 4 x 4 floor grid (optional, for",
    "  the re-teaches and the Mild group).",
    "",
    "TEACHER NOTES:",
    "There is no number fluency this week (PLC fluency skipped, as instructed).",
    "Grid conventions all week match the Week 7 Camp Mapping CAT: letters across",
    "the top, numbers down the side, letter first (B3), north at the top.",
    "Some students may remember maps from earlier years; if this feels new, that",
    "is okay - Session 1 starts from a classroom map.",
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
    "re-teach slide (find places, follow simple moves).",
    "Level 5 is the ceiling: coordinates (lines numbered from 0, across then up)",
    "appear on the Extension slides and sheets.",
]

OVERVIEW_NOTES = [
    "SAY:",
    "- Here is the shape of the week.",
    "",
    "TEACHER NOTES:",
    "Click a Session heading to jump straight to that session.",
    "Session 1 maps from above. Session 2 puts a grid on the map. Session 3",
    "moves along the grid with directions. Session 4 is the review and",
    "application session: plan a school fair and solve route problems.",
    "There is no number fluency this week.",
]


def front_matter(prs):
    M.ensure_icons()
    title = prs.slides[0]
    F.set_runs(F.one(title, "731"), TERM_LINE)
    F.set_runs(F.one(title, "734"), UNIT_LINE)
    F.notes(title, "\n".join(TITLE_NOTES))
    F.curriculum_slide(prs, CURRICULUM, CURRICULUM_NOTES)
    F.overview_slide(prs, WEEKLY_OVERVIEW, 4, OVERVIEW_NOTES,
                     focus_row_height=1.25)
    table = next(s for s in prs.slides[2].shapes if s.has_table).table
    names = {"Scaffold": "Enabling Scaffold", "Extension": "Extension",
             "Answer Key": "Answer Key"}
    for n in (1, 2, 3, 4):
        for para in table.cell(4, n).text_frame.paragraphs:
            for run in para.runs:
                if run.text in names:
                    run.hyperlink.address = "Resources/Session %d %s.pdf" % (
                        n, names[run.text])


def _no_fluency(prs, *args):
    """Number fluency (PLC) is skipped this week, as instructed."""
    return None


def session(prs, cfg):
    n = cfg["session"]
    return F.session(prs, dict(
        cfg, practice_href=scaffold_link(n), explore_label="Enabling Scaffold",
        explore_links=[("Extension", extension_link(n))],
        fluency_fn=_no_fluency, fluency_focus=None, fluency_model=None,
        fluency_turn=None, fluency_practice=None))


# --------------------------------------------------------------------------------------
# Advance organiser - the four moves of the week
# --------------------------------------------------------------------------------------

ROUTINE = ["1. Look from above", "2. Use the key", "3. Letter, then number",
           "4. Which way? How far?"]
ROUTINE_COLOURS = (M.ORANGE, BLUE, M.RGBColor(0x1B, 0x8A, 0x8F), GREEN)


def routine_strip(sl, x, y, w, h=0.58, size=17, gap=0.14):
    chip_w = (w - gap * 3) / 4.0
    made = []
    for index, text in enumerate(ROUTINE):
        made.append(M.chip(sl, x + index * (chip_w + gap), y, chip_w, h, text,
                           fill=ROUTINE_COLOURS[index], size=size))
    return made


MOVES = [("Map it", "Session 1", "a map from above"),
         ("Grid it", "Session 2", "letter, then number"),
         ("Move it", "Session 3", "which way, how far"),
         ("Use it", "Session 4", "plan a school fair")]

GREY_FILL = M.RGBColor(0xEE, 0xEE, 0xEE)
GREY_LINE = M.RGBColor(0xA6, 0xA6, 0xA6)


def _mini_grid(sl, x, y, cell, live):
    ink = BLUE if live else GREY_LINE
    made = []
    for i in range(4):
        made.append(M.line(sl, x + i * cell, y, x + i * cell, y + 3 * cell,
                           color=ink, width=1.5))
        made.append(M.line(sl, x, y + i * cell, x + 3 * cell, y + i * cell,
                           color=ink, width=1.5))
    for i in range(3):
        made.append(textbox(sl, x + i * cell, y - 0.30, cell, 0.28, "ABC"[i],
                            size=13, bold=True, color=ink, align=PP_ALIGN.CENTER))
        made.append(textbox(sl, x - 0.30, y + i * cell + cell / 2 - 0.14, 0.26,
                            0.28, str(i + 1), size=13, bold=True, color=ink,
                            align=PP_ALIGN.CENTER))
    made.append(M.box(sl, x + cell + 0.04, y + 2 * cell + 0.04, cell - 0.08,
                      cell - 0.08, fill=None, edge=RED if live else GREY_LINE,
                      width=3.0))
    return made


def move_cards(sl, states, y=2.10, h=3.50):
    for index, ((title, when, caption), state) in enumerate(zip(MOVES, states)):
        x = 0.70 + index * 3.02
        live = state != "next"
        M.box(sl, x, y, 2.85, h,
              fill=M.RGBColor(0xDC, 0xE6, 0xF1) if live else GREY_FILL,
              edge=BLUE if state == "now" else GREY_LINE,
              width=3.0 if state == "now" else 1.25)
        textbox(sl, x + 0.10, y + 0.07, 2.65, 0.44, title, size=21, bold=True,
                color=CHALK if live else GREY_LINE, align=PP_ALIGN.CENTER)
        if index == 1:
            _mini_grid(sl, x + 0.95, y + 0.95, 0.42, live)
        else:
            name, colour = {0: ("map", "1F77B4"), 2: ("compass", "2F6B4F"),
                            3: ("draw", "C0392B")}[index]
            M.pic(sl, name, colour, x + 0.82, y + 0.70, 1.20)
            if not live:
                # A faded card: grey wash over the picture.
                wash = M.box(sl, x + 0.80, y + 0.68, 1.24, 1.24, fill=GREY_FILL,
                             edge=None)
                _transparent(wash, 35)
        textbox(sl, x + 0.10, y + 2.30, 2.65, 0.40, caption, size=16, bold=True,
                color=RED if live else GREY_LINE, align=PP_ALIGN.CENTER)
        tag = {"done": "Done", "now": "Today", "next": "Coming: " + when}[state]
        textbox(sl, x + 0.10, y + h - 0.50, 2.65, 0.40, tag, size=16, bold=True,
                color={"done": GREEN, "now": BLUE, "next": GREY_LINE}[state],
                align=PP_ALIGN.CENTER)


def _transparent(shape, keep_percent):
    """Let `keep_percent` of what is underneath show through a filled shape."""
    from lxml import etree
    srgb = shape.fill._xPr.find(
        ".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
    alpha = etree.SubElement(
        srgb, "{http://schemas.openxmlformats.org/drawingml/2006/main}alpha")
    alpha.set("val", str((100 - keep_percent) * 1000))


ORGANISER_STATES = {1: ["now", "next", "next", "next"],
                    2: ["done", "now", "next", "next"],
                    3: ["done", "done", "now", "next"],
                    4: ["done", "done", "done", "now"]}
TODAY = {1: "read and draw maps from a bird's-eye view",
         2: "name squares with grid references",
         3: "follow and describe paths",
         4: "use all of it to plan a school fair"}


def organiser(prs, session):
    def draw(sl):
        cards = capture(sl, lambda: move_cards(sl, ORGANISER_STATES[session]))
        return [cards, capture(sl, lambda: routine_strip(sl, 0.70, 5.90, 11.94))]

    return built(
        prs, "Our Week: Four Map Moves", "teacher", draw,
        [
            "SAY:",
            ("- This week we learn four map moves." if session == 1 else
             "- This week we are learning four map moves."),
            "- Today is the card with the thick blue border: we %s." % TODAY[session],
            "- Whatever the map, we ask ourselves the same four things.",
            "- Read them with me. Everyone, together, on three.",
            "",
            "DO:",
            "- Choral read the four chips. Point back to them in the I Do, the",
            "  We Do and Your Turn.",
            "",
            "CLICK 1 - the four moves, today's one highlighted.",
            "CLICK 2 - the four things we ask ourselves.",
            "",
            "TEACHER NOTES:",
            "Advance organiser (VTLM 2.0 Focus the learning). The same slide returns",
            "each session with one more card done, so students see the week build.",
        ],
        prompt="Four ways to work with maps. Today has the thick blue border.",
    )


# --------------------------------------------------------------------------------------
# Your Turn (1 of 2) - the map on the left, Parts 1 to 3 stacked on the right
# --------------------------------------------------------------------------------------

def map_panel(sl, key, x, y, w, h, grid=True, compass=False):
    """Fit a map inside a box, leaving room for grid labels and a compass."""
    mp = M.MAPS[key]
    pad = 0.44 if grid else 0.0
    in_cell = compass and "compass_cell" in mp
    side = 1.20 if compass and not in_cell else 0.0
    cell = min((w - pad - side) / mp["cols"], (h - pad) / mp["rows"])
    mw, mh = mp["cols"] * cell, mp["rows"] * cell
    mx = x + pad + (w - pad - side - mw) / 2.0
    my = y + pad + (h - pad - mh) / 2.0
    d = M.grid_map(sl, key, mx, my, cell, grid=grid,
                   compass="cell" if in_cell else (
                       (mx + mw + 0.62, my + 0.50, 0.25) if compass else None))
    return d


def you_do_map(prs, title, key, parts, note_lines, grid=True, compass=False,
               top_line="Use the map. Work in your grid book. Start with Part 1."):
    """Your Turn slide 1 for a map lesson.

    The map every question refers to sits on the left, so the task can be done
    from the screen alone. Parts 1 to 3 stack on the right, each with its
    First / Next / Then steps and a worked example on the left of its band and
    three questions on the right. Every answer is its own click.

    parts: dicts with tier, label, blurb, steps (3 short lines), example (1-2
    lines), questions [(question, answer)].
    """
    sl = white_slide(prs, title, icon_name="gridbook")
    textbox(sl, 0.40, 1.30, 6.15, 0.40, top_line, size=16, bold=True, color=CHALK)
    map_panel(sl, key, 0.30, 1.75, 6.30, 5.25, grid=grid, compass=compass)

    x, w, h, gap = 6.68, 6.25, 1.88, 0.05
    left_w = 2.42
    qx = x + left_w + 0.22
    reveal = []
    for index, part in enumerate(parts):
        y = 1.30 + index * (h + gap)
        band_panel(sl, x, y, w, h, part["tier"], part["label"],
                   blurb=part.get("blurb"), head_h=0.38)
        textbox(sl, x + 0.10, y + 0.43, left_w, 0.68, part["steps"], size=13,
                bold=True, color=CHALK)
        M.box(sl, x + 0.10, y + 1.13, left_w, 0.69, fill=WHITE, edge=CHALK,
              width=1.0)
        textbox(sl, x + 0.15, y + 1.14, 0.60, 0.20, "e.g.", size=10, bold=True,
                color=M.RGBColor(0x7C, 0x87, 0x83))
        textbox(sl, x + 0.15, y + 1.32, left_w - 0.10, 0.48, list(part["example"]),
                size=13, bold=True, color=M.RGBColor(0x1B, 0x55, 0xA0))
        for q_index, (question, answer) in enumerate(part["questions"]):
            qy = y + 0.41 + q_index * 0.49
            tag = "abcdefghi"[index * 3 + q_index]
            textbox(sl, qx, qy + 0.03, 0.40, 0.28, "(%s)" % tag, size=14,
                    bold=True, color=CHALK, wrap=False)
            textbox(sl, qx + 0.40, qy, x + w - qx - 0.45, 0.30, question,
                    size=part.get("q_size", 16),
                    bold=True, color=BLACK, wrap=False)
            reveal.append(capture(sl, lambda qy=qy, answer=answer: textbox(
                sl, qx + 0.40, qy + 0.27, x + w - qx - 0.45, 0.24, answer, size=14,
                bold=True, color=GREEN, wrap=False)))

    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


# --------------------------------------------------------------------------------------
# Do Now - two items from earlier this week, on a map, one with an error to fix
# --------------------------------------------------------------------------------------

def do_now_map(prs, title, key, items, note_lines, grid=True, compass=False):
    """items: [(question, answer)] - two of them, each answer its own click."""
    sl = white_slide(prs, "Do Now: " + title, icon_name="whiteboard")
    F.optional_icon(sl, 10.80, 0.18, 1.05)
    textbox(sl, 0.40, 1.30, 6.15, 0.40, "From earlier this week. Use the map.",
            size=16, bold=True, color=CHALK)
    map_panel(sl, key, 0.30, 1.75, 6.30, 5.25, grid=grid, compass=compass)
    reveal = []
    for index, (question, answer) in enumerate(items):
        y = 1.40 + index * 2.80
        M.panel(sl, 6.85, y, 6.05, 2.60)
        textbox(sl, 7.00, y + 0.15, 5.75, 1.30, "%d.  %s" % (index + 1, question),
                size=22, bold=True, color=BLACK)
        reveal.append(capture(sl, lambda y=y, answer=answer: textbox(
            sl, 7.00, y + 1.55, 5.75, 0.95, answer, size=20, bold=True,
            color=GREEN)))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(["OPTIONAL: skip this Do Now if the Daily Review ran past "
                         "5 minutes.", ""] + note_lines
                        + ["", click_note(len(reveal))]))
    return sl


def exit_grids(*panels):
    """A small blank lettered grid with a north arrow in the named exit-ticket
    panels (0 = Question 1, 1 = Question 2), so students reason on the same
    grid as the week's maps rather than one they picture."""
    def draw(sl):
        for index in panels:
            x = 3.55 + index * 6.10
            M.mini_grid(sl, x, 4.42, 6, 5, 0.27, size=14)
            M.line(sl, x + 1.85, 4.95, x + 1.85, 4.40, color=RED, width=2.5,
                   arrow=True)
            textbox(sl, x + 1.70, 4.98, 0.30, 0.28, "N", size=14, bold=True,
                    color=RED, align=PP_ALIGN.CENTER, wrap=False)
    return draw
