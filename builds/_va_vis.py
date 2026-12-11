"""
Vertical-algorithm visuals for the Term 4 Week 4 CATCH deck (python-pptx,
13.333 x 7.5).

The column set-out itself comes from _w6as_vis.py (alg_frame and its pieces), so
the board looks the same as it did in Term 3 Week 6. This module adds what that
unit did not need:

- `alg_slide`      a column calculation built one click per step, each step with
                   its own orange Step chip and instruction (+, - or x)
- `mab`            base-ten blocks laid out by place: hundreds flats, tens rods,
                   ones cubes, returned by place so each can have its own click
- `area_model`     the split rectangle behind 16 x 4 = 40 + 24
- `ext_set_out`    the extended multiplication set-out (partial products)
- `move_cards`     the week's advance organiser: add, subtract, multiply
- `routine_strip`  the four questions students ask themselves every column sum

Renaming language only: 1 ten becomes 10 ones, 10 ones become 1 ten. Never
"carry" or "borrow".
"""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture,
    click_note, click_reveal, notes, step_chip, textbox, white_slide,
)
import _w6as_vis as A
import _frac_vis as V

PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
TEAL = RGBColor(0x1B, 0x8A, 0x8F)
GREY_FILL = RGBColor(0xEE, 0xEE, 0xEE)
GREY_LINE = RGBColor(0xA6, 0xA6, 0xA6)
FLAT = RGBColor(0x2E, 0x8B, 0x57)

HEADS = ["H", "T", "O"]


def digits(number, width=3):
    """'47' -> ['', '4', '7'] so a number sits right-aligned in its columns."""
    text = str(number)
    return [""] * (width - len(text)) + list(text)


# --------------------------------------------------------------------------------------
# A column calculation, one click per step
# --------------------------------------------------------------------------------------

STEP_X, TEXT_X, TEXT_W = 6.15, 7.62, 5.15


def alg_slide(prs, title, icon_name, top, bottom, op, steps, answer, note_lines,
              prompt=None, headers=HEADS, x=1.75, y=2.20, scale=0.95,
              step_y=2.20, pitch=0.80, extra=None, answer_size=24):
    """steps: dicts with optional keys (as `sub_slide` in _catch_frames)
        ring   = column index to ring
        above  = {index: text} or {index: (level, text)}   renamed digits
        strike = [index, ...]   top digits crossed out (subtraction)
        ans    = (index, digit) or a list of them
        flag   = red rename banner under the set-out
        text   = the instruction beside this step's chip
    answer: the green banner revealed last (with the check folded in).
    extra(sl) may draw static pieces (a bar model, a caption) before the steps.
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.60, 1.40, 12.20, 0.52, prompt, size=20, bold=True,
                color=CHALK)
    A.alg_frame(sl, x, y, headers, top, bottom, op, scale=scale)
    if extra:
        extra(sl)

    flag_y = [y + A.frame_h(scale) + 0.16]
    reveal = []
    for number, step in enumerate(steps, 1):
        def draw(step=step, ly=step_y + (number - 1) * pitch, number=number):
            made = []
            if step.get("ring") is not None:
                made.append(A.alg_column_ring(sl, x, y, step["ring"], scale=scale))
            for index, text in (step.get("above") or {}).items():
                level, value = text if isinstance(text, tuple) else (0, text)
                made.append(A.alg_above(sl, x, y, index, value, scale=scale,
                                        level=level))
            for index in step.get("strike") or ():
                made.append(A.alg_strike(sl, x, y, index, scale=scale))
            for index, level in step.get("astrike") or ():
                made.append(A.alg_above_strike(sl, x, y, index, level=level,
                                               scale=scale))
            answers = step.get("ans")
            if answers:
                if not isinstance(answers, list):
                    answers = [answers]
                for index, digit in answers:
                    made.append(A.alg_answer(sl, x, y, index, digit, scale=scale))
            if step.get("flag"):
                made += V.rule_banner(sl, x - 0.85, flag_y[0], 4.75, step["flag"],
                                      size=16, h=0.52, colour=RED)
                flag_y[0] += 0.60
            made.append(step_chip(sl, STEP_X, ly, "Step %d" % number))
            made.append(textbox(sl, TEXT_X, ly - 0.06, TEXT_W, 0.78, step["text"],
                                size=18, color=BLACK))
            return made
        reveal.append(capture(sl, draw))

    end = step_y + len(steps) * pitch
    reveal.append(capture(sl, lambda: V.answer_banner(
        sl, STEP_X, min(end + 0.05, 6.30), 6.62, answer, size=answer_size,
        h=0.62)))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def mini_set_out(sl, x, y, top, bottom, op, answer=None, above=None, strikes=(),
                 scale=0.45, headers=HEADS, answer_color=GREEN):
    """A finished set-out at small scale, for worked-example boxes."""
    return A.alg_set_out(sl, x, y, headers, top, bottom, op, answer=answer,
                         above=above, strikes=strikes, scale=scale,
                         answer_color=answer_color)


def set_out_size(scale, headers=HEADS):
    """(width including the operator gutter, height) of a set-out at `scale`."""
    return A.frame_w(headers, scale) + 0.70 * scale, A.frame_h(scale)


# --------------------------------------------------------------------------------------
# Base-ten blocks, by place
# --------------------------------------------------------------------------------------

def flat(sl, x, y, size=0.80, fill=FLAT):
    """A hundreds flat: a square ruled 10 x 10."""
    made = []
    sq = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, size, size)
    sq.fill.solid()
    sq.fill.fore_color.rgb = fill
    sq.line.color.rgb = BLACK
    sq.line.width = Pt(1.25)
    made.append(sq)
    step = size / 10.0
    for i in range(1, 10):
        for x1, y1, x2, y2 in ((x + i * step, y, x + i * step, y + size),
                               (x, y + i * step, x + size, y + i * step)):
            line = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2),
                                           Inches(y2))
            line.line.color.rgb = WHITE
            line.line.width = Pt(0.5)
            made.append(line)
    return made


def rod(sl, x, y, cell=0.08, length=None, fill=BLUE):
    """A tens rod standing upright, ten segments, so the ten-ness shows."""
    length = length or cell * 10
    seg = length / 10.0
    w = max(cell, 0.14)
    made = []
    for i in range(10):
        part = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y + i * seg, w, seg)
        part.fill.solid()
        part.fill.fore_color.rgb = fill
        part.line.color.rgb = WHITE
        part.line.width = Pt(0.75)
        made.append(part)
    edge = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, length)
    edge.fill.background()
    edge.line.color.rgb = BLACK
    edge.line.width = Pt(1.25)
    made.append(edge)
    return made


def cubes(sl, x, y, count, cell=0.16, gap=0.04, per_col=5, fill=ORANGE):
    """`count` ones cubes in columns of five, so 7 reads as 5 and 2."""
    made = []
    for i in range(count):
        cx = x + (i // per_col) * (cell + gap)
        cy = y + (i % per_col) * (cell + gap)
        cube = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, cy, cell, cell)
        cube.fill.solid()
        cube.fill.fore_color.rgb = fill
        cube.line.color.rgb = BLACK
        cube.line.width = Pt(0.75)
        made.append(cube)
    return made


def mab(sl, x, y, hundreds, tens, ones, unit=1.10, gap=0.12, label=None,
        label_size=16):
    """Blocks for one number, left to right by place. Returns dict(h, t, o, label)
    and the width used under key `w`. `unit` is the side of a flat; a rod is the
    same length, a cube a fifth of it."""
    parts = {"h": [], "t": [], "o": [], "label": []}
    cx = x
    for _ in range(hundreds):
        parts["h"] += flat(sl, cx, y, unit)
        cx += unit + gap
    if hundreds:
        cx += gap
    rod_w = max(unit / 10.0, 0.14)
    for _ in range(tens):
        parts["t"] += rod(sl, cx, y, length=unit)
        cx += rod_w + 0.06
    if tens:
        cx += gap
    cell = (unit - 0.16) / 5.0
    parts["o"] += cubes(sl, cx, y, ones, cell=cell, gap=0.04)
    cx += (-(-ones // 5)) * (cell + 0.04) if ones else 0
    parts["w"] = cx - x
    if label:
        parts["label"].append(textbox(sl, x, y + unit + 0.06, max(parts["w"], 3.6),
                                      0.36, label, size=label_size, bold=True,
                                      color=CHALK))
    return parts


def mab_w(hundreds, tens, ones, unit=1.10, gap=0.12):
    w = hundreds * (unit + gap) + (gap if hundreds else 0)
    w += tens * (max(unit / 10.0, 0.14) + 0.06) + (gap if tens else 0)
    cell = (unit - 0.16) / 5.0
    w += (-(-ones // 5)) * (cell + 0.04) if ones else 0
    return w


def place_mat(sl, x, y, w, h, heads=("Hundreds", "Tens", "Ones"), size=16):
    """Three labelled columns to put blocks in."""
    made = []
    col = w / float(len(heads))
    for i, head in enumerate(heads):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * col, y, col, 0.42)
        cell.fill.solid()
        cell.fill.fore_color.rgb = BLUE
        cell.line.color.rgb = WHITE
        made.append(cell)
        made.append(textbox(sl, x + i * col, y, col, 0.42, head, size=size, bold=True,
                            color=WHITE, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
        body = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * col, y + 0.42, col, h - 0.42)
        body.fill.solid()
        body.fill.fore_color.rgb = PALE_BLUE
        body.line.color.rgb = WHITE
        body.line.width = Pt(1.5)
        made.append(body)
    return made


# --------------------------------------------------------------------------------------
# Multiplication: area model and the extended set-out
# --------------------------------------------------------------------------------------

def area_model(sl, x, y, w, h, tens, ones, by, size=20, show_products=True):
    """The rectangle for (tens + ones) x by, split in proportion.

    Returns dict(frame, labels, products) so the split, the side labels and the
    two products can each be revealed on their own click.
    """
    parts = {"frame": [], "labels": [], "products": []}
    total = float(tens + ones)
    # In proportion, but the ones part never too thin to hold its product.
    tw = min(max(w * tens / total, w * 0.55), w * 0.62)
    ow = w - tw
    for bx, bw, fill in ((x, tw, PALE_BLUE), (x + tw, ow, RGBColor(0xFF, 0xE8, 0xD6))):
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, bx, y, bw, h)
        box.fill.solid()
        box.fill.fore_color.rgb = fill
        box.line.color.rgb = BLACK
        box.line.width = Pt(1.5)
        parts["frame"].append(box)
    parts["labels"].append(textbox(sl, x, y - 0.42, tw, 0.38, str(tens), size=size,
                                   bold=True, color=BLUE, align=PP_ALIGN.CENTER))
    parts["labels"].append(textbox(sl, x + tw, y - 0.42, ow, 0.38, str(ones),
                                   size=size, bold=True, color=ORANGE,
                                   align=PP_ALIGN.CENTER))
    parts["labels"].append(textbox(sl, x - 0.62, y, 0.55, h, str(by), size=size,
                                   bold=True, color=CHALK, align=PP_ALIGN.RIGHT,
                                   anchor=MSO_ANCHOR.MIDDLE))
    if show_products:
        for bx, bw, a in ((x, tw, tens), (x + tw, ow, ones)):
            parts["products"].append(textbox(
                sl, bx, y, bw, h, ["%d × %d" % (a, by), "= %d" % (a * by)],
                size=size - 2, bold=True, color=BLACK, align=PP_ALIGN.CENTER,
                anchor=MSO_ANCHOR.MIDDLE))
    return parts


def ext_set_out(sl, x, y, top, by, scale=0.80, labels=True, answer=True,
                headers=HEADS):
    """Extended multiplication: the number, x by, a rule, the ones product, the
    tens product, a second rule, the total.

    Returns dict(frame, ones_row, tens_row, total) for separate clicks.
    """
    col, row_h = A.COL_W * scale, A.ROW_H * scale
    n = len(headers)
    parts = {"frame": [], "ones_row": [], "tens_row": [], "total": []}
    parts["frame"] += A.alg_frame(sl, x, y, headers, digits(top, n), digits(by, n),
                                  "×", scale=scale)
    tens, ones = (top // 10) * 10, top % 10
    first_y = A.rule_y(y, scale) + 0.08 * scale

    def row(ry, value, label, colour):
        made = []
        for i, d in enumerate(digits(value, n)):
            if d:
                made.append(textbox(sl, x + i * col, ry, col, row_h, d,
                                    size=A.DIGIT_PT * scale, bold=True, color=colour,
                                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
        if labels and label:
            made.append(textbox(sl, x + n * col + 0.10, ry, 1.80, row_h, label,
                                size=max(13, int(20 * scale)), bold=True,
                                color=colour, anchor=MSO_ANCHOR.MIDDLE,
                                wrap=False))
        return made

    parts["ones_row"] = row(first_y, ones * by, "%d × %d" % (ones, by), ORANGE)
    parts["tens_row"] = row(first_y + row_h, tens * by, "%d × %d" % (tens, by), BLUE)
    if answer:
        ry = first_y + 2 * row_h + 0.06 * scale
        line = sl.shapes.add_connector(1, Inches(x - 0.70 * scale), Inches(ry),
                                       Inches(x + n * col), Inches(ry))
        line.line.color.rgb = BLACK
        line.line.width = Pt(2.5 * scale)
        parts["total"].append(line)
        parts["total"] += row(ry + 0.08 * scale, top * by, None, GREEN)
    return parts


def ext_h(scale=0.80):
    """Height of an extended set-out, headers to the total row."""
    return (A.HEAD_H + A.GAP_H + 5 * A.ROW_H + 0.30) * scale


# --------------------------------------------------------------------------------------
# The week's organiser and the self-questioning routine
# --------------------------------------------------------------------------------------

ROUTINE = ["1. Line up", "2. Ones first", "3. Rename?", "4. Check it"]


def routine_strip(sl, x, y, w, h=0.58, size=18, gap=0.14):
    """The four questions, as chips left to right."""
    chip_w = (w - gap * 3) / 4.0
    made = []
    for index, text in enumerate(ROUTINE):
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
    ("Add", "Session 1", ["3", "4", "7"], ["1", "3", "6"], "+",
     {1: "1"}, ["4", "8", "3"], "10 ones become 1 ten"),
    ("Subtract", "Session 2", ["4", "5", "3"], ["1", "2", "8"], "-",
     {1: "4", 2: "13"}, ["3", "2", "5"], "1 ten becomes 10 ones"),
    ("Multiply", "Session 3", ["", "4", "7"], ["", "", "6"], "×",
     {1: "4"}, ["2", "8", "2"], "40 ones become 4 tens"),
]


def move_cards(sl, states, y=2.10, h=3.50):
    """The three moves of the week. states: "done" / "now" / "next" per card.
    Returns one shape list per card, so each can have its own click."""
    out = []
    for index, ((title, when, top, bottom, op, above, answer, rule), state) in \
            enumerate(zip(MOVES, states)):
        x = 0.70 + index * 4.07
        before = set(s.shape_id for s in sl.shapes)
        live = state != "next"
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, 3.80, h)
        box.fill.solid()
        box.fill.fore_color.rgb = PALE_BLUE if live else GREY_FILL
        box.line.color.rgb = BLUE if state == "now" else GREY_LINE
        box.line.width = Pt(3.0 if state == "now" else 1.25)
        textbox(sl, x + 0.10, y + 0.07, 3.60, 0.44, title, size=21, bold=True,
                color=CHALK if live else GREY_LINE, align=PP_ALIGN.CENTER)
        scale = 0.52
        sw, sh = set_out_size(scale)
        sx = x + (3.80 - sw) / 2.0 + 0.70 * scale
        strikes = (1,) if op == "-" else ()
        above_draw = above if live else {}
        mini_set_out(sl, sx, y + 0.55, top, bottom, op,
                     answer=answer if live else None, above=above_draw,
                     strikes=strikes if live else (), scale=scale)
        textbox(sl, x + 0.10, y + 0.60 + sh, 3.60, 0.36, rule, size=15, bold=True,
                color=RED if live else GREY_LINE, align=PP_ALIGN.CENTER)
        tag = {"done": "Done", "now": "Today", "next": "Coming: " + when}[state]
        textbox(sl, x + 0.10, y + h - 0.46, 3.60, 0.40, tag, size=16, bold=True,
                color={"done": GREEN, "now": BLUE, "next": GREY_LINE}[state],
                align=PP_ALIGN.CENTER)
        out.append([s for s in sl.shapes if s.shape_id not in before])
    return out


# --------------------------------------------------------------------------------------
# Small helpers shared by the session modules
# --------------------------------------------------------------------------------------

def step_at(sl, x, y, number, text, w=4.55, size=18):
    """An orange Step chip with its instruction beside it."""
    return [step_chip(sl, x, y, "Step %d" % number),
            textbox(sl, x + 1.48, y - 0.04, w, 0.80, text, size=size, color=BLACK)]


def big(sl, x, y, w, text, size=32, color=CHALK, h=0.62, align=PP_ALIGN.LEFT):
    return textbox(sl, x, y, w, h, text, size=size, bold=True, color=color,
                   align=align, anchor=MSO_ANCHOR.MIDDLE)


def ring(sl, cx, cy, w, h, color=GREEN, line_w=3.0):
    band = add_shape(sl, MSO_SHAPE.OVAL, cx - w / 2.0, cy - h / 2.0, w, h)
    band.fill.background()
    band.line.color.rgb = color
    band.line.width = Pt(line_w)
    return band


def option_row(sl, options, y=2.20, h=1.00, size=30, x0=0.80, step=2.95, w=2.75):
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
        textbox(sl, x + 0.30, y, w - 0.40, h, value, size=size, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        centres.append((x + w / 2.0, y + h / 2.0))
    return centres


def word_bar(sl, x, y, w, whole, part_a, part_b, hide=None, h=0.50, size=20,
             a_label=None, b_label=None, whole_label=None):
    """Part-part-whole bar for a word problem. hide = "whole", "a" or "b" puts a
    red ? in that piece. Returns the shapes."""
    made = []
    wtxt = "?" if hide == "whole" else str(whole)
    bar = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = CHALK
    bar.line.color.rgb = BLACK
    made.append(bar)
    made.append(textbox(sl, x, y, w, h, wtxt, size=size, bold=True,
                        color=RGBColor(0xFF, 0xD7, 0x00) if hide == "whole" else WHITE,
                        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    if whole_label:
        made.append(textbox(sl, x, y - 0.34, w, 0.32, whole_label, size=14, bold=True,
                            color=CHALK, align=PP_ALIGN.CENTER))
    total = float(part_a) + float(part_b)
    aw = w * part_a / total
    for bx, bw, value, fill, key, label in (
            (x, aw, part_a, ORANGE, "a", a_label),
            (x + aw, w - aw, part_b, BLUE, "b", b_label)):
        piece = add_shape(sl, MSO_SHAPE.RECTANGLE, bx, y + h + 0.08, bw, h)
        piece.fill.solid()
        piece.fill.fore_color.rgb = fill
        piece.line.color.rgb = BLACK
        made.append(piece)
        made.append(textbox(sl, bx, y + h + 0.08, bw, h,
                            "?" if hide == key else str(value), size=size, bold=True,
                            color=WHITE, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
        if label:
            made.append(textbox(sl, bx, y + 2 * h + 0.12, bw, 0.32, label, size=14,
                                bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    return made
