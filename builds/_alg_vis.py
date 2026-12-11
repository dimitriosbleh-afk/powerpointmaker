"""
Algebra visuals for CATCH slides (Term 4 Week 3, Year 3/4).

    seq_row      a number sequence as boxes with "+3" jumps above them; a None
                 item is a red blank box students fill in (multiples fluency)
    seq_fill     write a blank's answer in, for a click reveal
    ppw_bar      part-part-whole bar where any of the three can be the unknown
    balance      a level balance with an expression on each pan - "=" means
                 "the same as"
    array        rows and columns of dots, optionally split into two colours
                 (the distributive move 6 x 7 = 6 x 2 + 6 x 5)
    fact_lines   a column of number sentences, one per line

Everything returns the shapes it made (grouped where a lesson needs to reveal a
piece at a time), in the house style of _pv_vis / _w6as_vis.
"""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, step_chip,
    textbox,
)

PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
PALE_RED = RGBColor(0xFB, 0xE9, 0xE6)
PALE_GREEN = RGBColor(0xEA, 0xF4, 0xE6)
TEAL = RGBColor(0x1B, 0x8A, 0x8F)
PURPLE = RGBColor(0x7A, 0x4E, 0xA8)
BEAM = RGBColor(0x5D, 0x68, 0x64)

BOX = "□"       # the empty box students read as "the unknown"


def _box(sl, x, y, w, h, text, size, fill=WHITE, line=BLACK, color=BLACK,
         line_w=1.5):
    box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.color.rgb = line
    box.line.width = Pt(line_w)
    if text is None:
        return [box]
    return [box, textbox(sl, x, y, w, h, str(text), size=size, bold=True,
                         color=color, align=PP_ALIGN.CENTER,
                         anchor=MSO_ANCHOR.MIDDLE, wrap=False)]


# --------------------------------------------------------------------------------------
# Number sequences - skip counting by 3, 4, 6, 7
# --------------------------------------------------------------------------------------

def seq_x(x, index, box_w=0.95, gap=0.22):
    return x + index * (box_w + gap)


def seq_row(sl, x, y, items, step_text, box_w=0.95, box_h=0.80, gap=0.22,
            size=28, jump_size=16):
    """Boxes left to right with a jump arrow above each gap.

    items: numbers / strings, or None for a blank the class fills in.
    Returns dict(boxes=[shapes per item], jumps=[shapes per gap]).
    """
    parts = {"boxes": [], "jumps": []}
    for index, item in enumerate(items):
        bx = seq_x(x, index, box_w, gap)
        if item is None:
            parts["boxes"].append(_box(sl, bx, y, box_w, box_h, None, size,
                                       line=RED, line_w=2.0))
        else:
            parts["boxes"].append(_box(sl, bx, y, box_w, box_h, item, size))
    for index in range(len(items) - 1):
        left = seq_x(x, index, box_w, gap) + box_w * 0.5
        arc = add_shape(sl, MSO_SHAPE.CURVED_DOWN_ARROW, left, y - 0.42,
                        box_w + gap, 0.38)
        arc.fill.solid()
        arc.fill.fore_color.rgb = ORANGE
        arc.line.fill.background()
        label = textbox(sl, left, y - 0.80, box_w + gap, 0.36, step_text,
                        size=jump_size, bold=True, color=RED,
                        align=PP_ALIGN.CENTER, wrap=False)
        parts["jumps"].append([arc, label])
    return parts


def seq_fill(sl, x, y, index, text, box_w=0.95, box_h=0.80, gap=0.22, size=28):
    return textbox(sl, seq_x(x, index, box_w, gap), y, box_w, box_h, str(text),
                   size=size, bold=True, color=GREEN, align=PP_ALIGN.CENTER,
                   anchor=MSO_ANCHOR.MIDDLE, wrap=False)


# --------------------------------------------------------------------------------------
# Part-part-whole bar with an unknown
# --------------------------------------------------------------------------------------

def ppw_bar(sl, x, y, w, whole, part_a, part_b, hide=None, h=0.62, gap=0.12,
            size=24, a_label=None, b_label=None, whole_label=None):
    """Whole bar above two proportional parts. `hide` names the unknown:
    "whole", "a" or "b" - it prints as a red box instead of the number.

    Returns dict(whole=[...], parts=[...], labels=[...]).
    """
    out = {"whole": [], "parts": [], "labels": []}

    def face(value, key):
        return BOX if hide == key else str(value)

    def ink(key):
        return RED if hide == key else WHITE

    bar = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = CHALK
    bar.line.color.rgb = BLACK
    bar.line.width = Pt(1.25)
    out["whole"] += [bar, textbox(sl, x, y, w, h, face(whole, "whole"), size=size,
                                  bold=True, color=ink("whole") if hide != "whole"
                                  else YELLOWISH, align=PP_ALIGN.CENTER,
                                  anchor=MSO_ANCHOR.MIDDLE, wrap=False)]
    if whole_label:
        out["labels"].append(textbox(sl, x, y - 0.36, w, 0.32, whole_label,
                                     size=14, bold=True, color=CHALK,
                                     align=PP_ALIGN.CENTER))

    a_w = w * float(part_a) / (float(part_a) + float(part_b))
    py = y + h + gap
    for bx, bw, value, key, fill, label in (
            (x, a_w, part_a, "a", ORANGE, a_label),
            (x + a_w, w - a_w, part_b, "b", BLUE, b_label)):
        part = add_shape(sl, MSO_SHAPE.RECTANGLE, bx, py, bw, h)
        part.fill.solid()
        part.fill.fore_color.rgb = fill
        part.line.color.rgb = BLACK
        part.line.width = Pt(1.25)
        out["parts"] += [part, textbox(sl, bx, py, bw, h, face(value, key),
                                       size=size, bold=True,
                                       color=YELLOWISH if hide == key else WHITE,
                                       align=PP_ALIGN.CENTER,
                                       anchor=MSO_ANCHOR.MIDDLE, wrap=False)]
        if label:
            out["labels"].append(textbox(sl, bx, py + h + 0.04, bw, 0.32, label,
                                         size=14, bold=True, color=CHALK,
                                         align=PP_ALIGN.CENTER))
    return out


# The unknown box sits on a dark or coloured bar, so it prints in a pale yellow
# that reads against both.
YELLOWISH = RGBColor(0xFF, 0xF2, 0x9E)


def ppw_shapes(parts):
    return parts["whole"] + parts["parts"] + parts["labels"]


def equal_bars(sl, x, y, w, rows, h=0.36, gap=0.08, size=16, total=None):
    """Two (or more) bars of the same length, each split into two parts, so
    both sides of an equation can be seen to be the same amount.

    rows: (a, b, a_text, b_text); widths use a and b, faces use the texts.
    `total` prints at the right, against a bracket line.
    """
    made = []
    for index, (a, b, a_text, b_text) in enumerate(rows):
        ry = y + index * (h + gap)
        a_w = w * float(a) / (float(a) + float(b))
        for bx, bw, text, fill in ((x, a_w, a_text, ORANGE),
                                   (x + a_w, w - a_w, b_text, BLUE)):
            part = add_shape(sl, MSO_SHAPE.RECTANGLE, bx, ry, bw, h)
            part.fill.solid()
            part.fill.fore_color.rgb = fill
            part.line.color.rgb = BLACK
            part.line.width = Pt(1.0)
            made += [part, textbox(sl, bx, ry, bw, h, str(text), size=size,
                                   bold=True, color=WHITE, align=PP_ALIGN.CENTER,
                                   anchor=MSO_ANCHOR.MIDDLE, wrap=False)]
    if total is not None:
        span = len(rows) * h + (len(rows) - 1) * gap
        made.append(textbox(sl, x + w + 0.06, y, 0.70, span, str(total),
                            size=size + 2, bold=True, color=CHALK,
                            anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    return made


def option_grid(sl, options, y=2.15, h=0.78, size=26, x0=0.80, w=5.75, gap=0.20):
    """Four long options (whole number sentences) as a 2 x 2 grid."""
    centres = []
    for index, (letter, value) in enumerate(options):
        x = x0 + (index % 2) * (w + gap)
        cy = y + (index // 2) * (h + 0.14)
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, cy, w, h)
        box.fill.solid()
        box.fill.fore_color.rgb = PALE_BLUE
        box.line.color.rgb = BLUE
        box.line.width = Pt(1.25)
        textbox(sl, x + 0.12, cy, 0.50, h, letter, size=20, bold=True,
                color=BLUE, anchor=MSO_ANCHOR.MIDDLE)
        textbox(sl, x + 0.50, cy, w - 0.60, h, value, size=size, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        centres.append((x + w / 2.0, cy + h / 2.0))
    return centres


# --------------------------------------------------------------------------------------
# Balance - "=" means "the same as"
# --------------------------------------------------------------------------------------

def balance(sl, cx, y, w, left, right, size=28, pan_text_h=0.78,
            left_color=BLACK, right_color=BLACK):
    """A level beam on a stand, an expression box sitting on each pan.

    `y` is the top of the expression boxes. Total height is about 2.0 in.
    Returns dict(frame=[...], left=[...], right=[...]).
    """
    out = {"frame": [], "left": [], "right": []}
    box_w = w * 0.40
    beam_y = y + pan_text_h + 0.22

    for side, bx, text, colour in (("left", cx - w / 2.0, left, left_color),
                                   ("right", cx + w / 2.0 - box_w, right,
                                    right_color)):
        out[side] += _box(sl, bx, y, box_w, pan_text_h, text, size,
                          fill=PALE_BLUE, line=BLUE, color=colour)
        pan = add_shape(sl, MSO_SHAPE.TRAPEZOID, bx - 0.10, y + pan_text_h + 0.02,
                        box_w + 0.20, 0.20)
        pan.rotation = 180
        pan.fill.solid()
        pan.fill.fore_color.rgb = BEAM
        pan.line.fill.background()
        out["frame"].append(pan)

    beam = add_shape(sl, MSO_SHAPE.RECTANGLE, cx - w / 2.0, beam_y, w, 0.12)
    beam.fill.solid()
    beam.fill.fore_color.rgb = BEAM
    beam.line.fill.background()
    post = add_shape(sl, MSO_SHAPE.ISOSCELES_TRIANGLE, cx - 0.45, beam_y + 0.12,
                     0.90, 0.80)
    post.fill.solid()
    post.fill.fore_color.rgb = BEAM
    post.line.fill.background()
    foot = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx - 0.85, beam_y + 0.92,
                     1.70, 0.14)
    foot.fill.solid()
    foot.fill.fore_color.rgb = BEAM
    foot.line.fill.background()
    out["frame"] += [beam, post, foot]
    return out


def balance_shapes(parts):
    return parts["frame"] + parts["left"] + parts["right"]


# --------------------------------------------------------------------------------------
# Arrays
# --------------------------------------------------------------------------------------

def array(sl, x, y, rows, cols, dot=0.30, gap=0.10, colour=ORANGE,
          split=None, split_colour=BLUE, split_gap=0.20):
    """Rows x cols dots. `split` = column index where a second colour starts,
    with a little extra space, for 6 x 7 = 6 x 2 + 6 x 5.

    Returns a list of row lists, so rows can be revealed one at a time.
    """
    made = []
    for r in range(rows):
        row = []
        for c in range(cols):
            extra = split_gap if split is not None and c >= split else 0.0
            d = add_shape(sl, MSO_SHAPE.OVAL, x + c * (dot + gap) + extra,
                          y + r * (dot + gap), dot, dot)
            d.fill.solid()
            d.fill.fore_color.rgb = (split_colour if split is not None and c >= split
                                     else colour)
            d.line.fill.background()
            row.append(d)
        made.append(row)
    return made


def array_w(cols, dot=0.30, gap=0.10, split=None, split_gap=0.20):
    return cols * dot + (cols - 1) * gap + (split_gap if split is not None else 0)


def array_h(rows, dot=0.30, gap=0.10):
    return rows * dot + (rows - 1) * gap


def flat(rows):
    return [shape for row in rows for shape in row]


# --------------------------------------------------------------------------------------
# Text helpers
# --------------------------------------------------------------------------------------

def fact_lines(sl, x, y, w, facts, size=22, color=BLACK, gap=0.46):
    return [textbox(sl, x, y + i * gap, w, gap, fact, size=size, bold=True,
                    color=color) for i, fact in enumerate(facts)]


def option_row(sl, options, y=2.20, h=1.00, size=28, x0=0.80, step=2.85, w=2.65):
    """Four lettered option cards for a hinge question; returns their centres."""
    centres = []
    for index, (letter, value) in enumerate(options):
        x = x0 + index * step
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
        box.fill.solid()
        box.fill.fore_color.rgb = PALE_BLUE
        box.line.color.rgb = BLUE
        box.line.width = Pt(1.25)
        textbox(sl, x + 0.10, y + 0.05, 0.45, 0.40, letter, size=18, bold=True,
                color=BLUE)
        textbox(sl, x + 0.10, y, w - 0.20, h, value, size=size, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        centres.append((x + w / 2.0, y + h / 2.0))
    return centres


def _text_frames(shapes):
    for shape in shapes:
        if shape.shape_type == 6:          # group
            yield from _text_frames(shape.shapes)
        elif getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    yield cell.text_frame
        elif shape.has_text_frame:
            yield shape.text_frame


def enlarge_boxes(prs, factor=1.55):
    """Arial draws the empty box glyph at about half the height of a digit, so
    an unknown reads as a speck. Split every run that holds one and print the
    box itself `factor` times larger. Returns (enlarged, skipped) counts."""
    import copy
    done = skipped = 0
    for slide in prs.slides:
        for tf in _text_frames(slide.shapes):
            for para in tf.paragraphs:
                for run in list(para.runs):
                    if BOX not in run.text:
                        continue
                    size = run.font.size
                    if size is None:
                        skipped += 1
                        continue
                    pieces = [p for p in run.text.replace(BOX, "\0" + BOX + "\0")
                              .split("\0") if p]
                    anchor = run._r
                    for piece in pieces:
                        element = copy.deepcopy(run._r)
                        anchor.addnext(element)
                        anchor = element
                        element.find(
                            "{http://schemas.openxmlformats.org/drawingml/2006/"
                            "main}t").text = piece
                        if piece == BOX:
                            element.get_or_add_rPr().set(
                                "sz", str(int(size.pt * factor * 100)))
                            done += 1
                    run._r.getparent().remove(run._r)
    return done, skipped


def ring(sl, cx, cy, w, h, color=GREEN, line_w=3.0):
    band = add_shape(sl, MSO_SHAPE.OVAL, cx - w / 2.0, cy - h / 2.0, w, h)
    band.fill.background()
    band.line.color.rgb = color
    band.line.width = Pt(line_w)
    return band


# --------------------------------------------------------------------------------------
# Teaching-slide helpers shared by the session modules
# --------------------------------------------------------------------------------------

def step_at(sl, x, y, number, text, w=4.45, size=18):
    """An orange Step chip with its instruction beside it."""
    return [step_chip(sl, x, y, "Step %d" % number),
            textbox(sl, x + 1.48, y - 0.04, w, 0.80, text, size=size,
                    color=BLACK)]


def arrow(sl, x, y, w, h=0.42, left=False, colour=ORANGE):
    shape = add_shape(sl, MSO_SHAPE.LEFT_ARROW if left else MSO_SHAPE.RIGHT_ARROW,
                      x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = colour
    shape.line.fill.background()
    return shape


def big(sl, x, y, w, text, size=34, color=CHALK, h=0.62, align=PP_ALIGN.LEFT):
    return textbox(sl, x, y, w, h, text, size=size, bold=True, color=color,
                   align=align, anchor=MSO_ANCHOR.MIDDLE)


# --------------------------------------------------------------------------------------
# The week's organiser: three moves, and the four questions students ask themselves
# --------------------------------------------------------------------------------------

SELF_QUESTIONS = ["1. Where is the box?", "2. What do I know?", "3. What undoes it?",
                  "4. Check it."]
GREY_FILL = RGBColor(0xEE, 0xEE, 0xEE)
GREY_LINE = RGBColor(0xA6, 0xA6, 0xA6)


def self_question_strip(sl, x, y, w, h=0.58, size=18, gap=0.14):
    """The self-questioning routine, as four chips left to right."""
    chip_w = (w - gap * 3) / 4.0
    made = []
    for index, text in enumerate(SELF_QUESTIONS):
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + index * (chip_w + gap),
                         y, chip_w, h)
        band.fill.solid()
        band.fill.fore_color.rgb = (ORANGE, BLUE, TEAL, GREEN)[index]
        band.line.fill.background()
        made += [band, textbox(sl, x + index * (chip_w + gap), y, chip_w, h, text,
                               size=size, bold=True, color=WHITE,
                               align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)]
    return made


MOVES = [
    ("A missing part", "Session 1"),
    ("A balance", "Session 2"),
    ("A missing factor", "Session 3"),
]


def move_cards(sl, states, y=2.15, h=3.45):
    """The three moves of the week as cards. states: "done" / "now" / "next" per
    card. Returns one shape list per card, so each can have its own click."""
    out = []
    for index, ((title, when), state) in enumerate(zip(MOVES, states)):
        x = 0.70 + index * 4.07
        before = set(s.shape_id for s in sl.shapes)
        live = state != "next"
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, 3.80, h)
        box.fill.solid()
        box.fill.fore_color.rgb = PALE_BLUE if live else GREY_FILL
        box.line.color.rgb = BLUE if state == "now" else GREY_LINE
        box.line.width = Pt(3.0 if state == "now" else 1.25)
        textbox(sl, x + 0.10, y + 0.07, 3.60, 0.44, title, size=19, bold=True,
                color=CHALK if live else GREY_LINE, align=PP_ALIGN.CENTER)
        tag = {"done": "Done", "now": "Today", "next": "Coming: " + when}[state]
        textbox(sl, x + 0.10, y + h - 0.48, 3.60, 0.40, tag, size=16, bold=True,
                color={"done": GREEN, "now": BLUE, "next": GREY_LINE}[state],
                align=PP_ALIGN.CENTER)
        if index == 0:
            ppw_bar(sl, x + 0.25, y + 0.70, 3.30, 50, 30, 20, hide="b", h=0.42,
                    size=18)
            textbox(sl, x + 0.10, y + 1.95, 3.60, 0.90,
                    ["30 + %s = 50" % BOX, "Undo it: 50 - 30"], size=19,
                    bold=True, color=GREEN if live else GREY_LINE,
                    align=PP_ALIGN.CENTER)
        elif index == 1:
            balance(sl, x + 1.90, y + 0.70, 3.30, "9 + 6", "%s + 5" % BOX,
                    size=18, pan_text_h=0.52)
            textbox(sl, x + 0.10, y + 2.55, 3.60, 0.40,
                    "Make both sides the same", size=17, bold=True,
                    color=GREEN if live else GREY_LINE, align=PP_ALIGN.CENTER)
        else:
            array(sl, x + 1.01, y + 0.70, 3, 6, dot=0.24, gap=0.08,
                  colour=ORANGE if live else GREY_LINE)
            textbox(sl, x + 0.10, y + 1.95, 3.60, 0.90,
                    ["%s × 6 = 18" % BOX, "Undo it: 18 ÷ 6"], size=19,
                    bold=True, color=GREEN if live else GREY_LINE,
                    align=PP_ALIGN.CENTER)
        out.append([s for s in sl.shapes if s.shape_id not in before])
    return out
