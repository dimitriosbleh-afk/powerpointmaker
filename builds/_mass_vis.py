"""
Mass / measurement visuals for the Week 8 CATCH deck (python-pptx, 13.333 x 7.5).

Everything returns the shapes it drew (or a dict of groups) so a caller can hand
each piece to its own click in `click_reveal`.

Unit-specific, so it lives beside the build script rather than in _catch_lib.py.
The generic banners (answer, rule, misconception, option card, panel) are
re-exported from _frac_vis - they were never fraction-specific.
"""

import math

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

from _catch_lib import (
    BLACK, WHITE, RED, GREEN, CHALK, ORANGE, BLUE, LIGHTBLUE, FONT,
    add_shape, textbox,
)
from _frac_vis import (  # noqa: F401  (re-exported for the session modules)
    GREY, PALE_GREEN, PALE_RED, panel, answer_banner, rule_banner, misconception,
    option_card,
)

STEEL = RGBColor(0x6B, 0x74, 0x7C)      # balance beam / stand
PAN = RGBColor(0xB8, 0xC0, 0xC6)        # balance pans
PALE_BLUE = RGBColor(0xE8, 0xF1, 0xF8)
KRAFT = RGBColor(0xD9, 0xB3, 0x7A)      # food packet body


def _line(sl, x1, y1, x2, y2, color=CHALK, width=2.5):
    """A plain rule. The template's connector style carries a drop shadow that
    smears every tick mark, so strip p:style the way add_shape does."""
    conn = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    element = conn._element
    for style in element.findall(qn("p:style")):
        element.remove(style)
    conn.shadow.inherit = False
    conn.line.color.rgb = color
    conn.line.width = Pt(width)
    return conn


def _fmt(value, decimals=0):
    if decimals:
        return ("%%.%df" % decimals) % value
    return "%d" % int(round(value))


# --------------------------------------------------------------------------------------
# Straight labelled scale - the hero visual for reading marked and unmarked units
# --------------------------------------------------------------------------------------

def scale_strip(sl, x, y, w, lo, hi, major, minor=0, unit=None, pointer=None,
                pointer_label=None, decimals=0, label_size=15, color=CHALK,
                pointer_color=RED, tick_up=0.22, minor_up=0.12):
    """A horizontal scale: axis at height y, ticks above it, labels below it.

    lo/hi/major set the labelled marks; `minor` is the number of small gaps
    between two labelled marks (5 draws 4 unmarked ticks between each pair).
    Returns dict(base=[...], minor=[...], pointer=[...]) so each group can take
    its own click.
    """
    parts = {"base": [], "minor": [], "pointer": []}
    span = float(hi - lo)

    def vx(value):
        return x + (value - lo) / span * w

    parts["base"].append(_line(sl, x, y, x + w, y, color=color, width=3.0))

    steps = int(round(span / major))
    label_w = min(1.10, w / steps * 0.98)
    for i in range(steps + 1):
        value = lo + i * major
        tx = vx(value)
        parts["base"].append(_line(sl, tx, y - tick_up, tx, y, color=color, width=3.0))
        parts["base"].append(textbox(
            sl, tx - label_w / 2.0, y + 0.06, label_w, 0.30, _fmt(value, decimals),
            size=label_size, bold=True, color=BLACK, align=PP_ALIGN.CENTER))

    if minor and minor > 1:
        for i in range(steps):
            base_value = lo + i * major
            for j in range(1, minor):
                tx = vx(base_value + major * j / float(minor))
                parts["minor"].append(
                    _line(sl, tx, y - minor_up, tx, y, color=color, width=2.0))

    if unit:
        parts["base"].append(textbox(
            sl, x - 0.78, y - 0.44, 0.66, 0.42, unit, size=20, bold=True, color=BLUE,
            align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE))

    if pointer is not None:
        px = vx(pointer)
        arrow = add_shape(sl, MSO_SHAPE.DOWN_ARROW, px - 0.15, y - 0.94, 0.30, 0.62)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = pointer_color
        arrow.line.fill.background()
        parts["pointer"].append(arrow)
        if pointer_label:
            parts["pointer"].append(textbox(
                sl, px - 1.00, y - 1.34, 2.00, 0.36, pointer_label, size=17, bold=True,
                color=pointer_color, align=PP_ALIGN.CENTER))
    return parts


def strip_x(x, w, lo, hi, value):
    """Where `value` sits along a scale_strip, for placing extra marks."""
    return x + (value - lo) / float(hi - lo) * w


def hops(sl, x, y, w, lo, hi, step, from_value=None, to_value=None, color=BLUE,
         label_fmt=None, size=13, arrow_h=0.24, arrow_y=0.44):
    """Skip-counting hops drawn above a scale_strip, one shape list per hop.

    Block arrows rather than arcs: the same treatment `_catch_lib.number_line`
    uses, which survives the trip through Google Slides.
    """
    made = []
    start = lo if from_value is None else from_value
    stop = hi if to_value is None else to_value
    count = int(round((stop - start) / float(step)))
    for i in range(count):
        x1 = strip_x(x, w, lo, hi, start + i * step)
        x2 = strip_x(x, w, lo, hi, start + (i + 1) * step)
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, x1 + 0.02, y - arrow_y,
                          x2 - x1 - 0.04, arrow_h)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = color
        arrow.line.fill.background()
        shapes = [arrow]
        if label_fmt:
            shapes.append(textbox(sl, x1 - 0.20, y - arrow_y - 0.34, x2 - x1 + 0.40,
                                  0.30, label_fmt(start + (i + 1) * step), size=size,
                                  bold=True, color=color, align=PP_ALIGN.CENTER))
        made.append(shapes)
    return made


def gap_brace(sl, x, y, w, lo, hi, low_value, high_value, text, color=ORANGE,
              size=14, depth=0.30):
    """A square brace under the strip marking one gap, with its value."""
    x1 = strip_x(x, w, lo, hi, low_value)
    x2 = strip_x(x, w, lo, hi, high_value)
    made = [
        _line(sl, x1, y, x1, y + depth, color=color, width=2.0),
        _line(sl, x2, y, x2, y + depth, color=color, width=2.0),
        _line(sl, x1, y + depth, x2, y + depth, color=color, width=2.0),
        textbox(sl, x1 - 0.30, y + depth + 0.02, (x2 - x1) + 0.60, 0.28, text,
                size=size, bold=True, color=color, align=PP_ALIGN.CENTER),
    ]
    return made


# --------------------------------------------------------------------------------------
# Round kitchen-scale dial
# --------------------------------------------------------------------------------------

def _dial_point(cx, cy, radius, degrees):
    """Point on a dial. degrees measured clockwise from 12 o'clock."""
    angle = math.radians(degrees - 90)
    return cx + radius * math.cos(angle), cy + radius * math.sin(angle)


def dial(sl, cx, cy, r, lo, hi, major, value=None, unit=None, minor=0,
         start=210.0, sweep=300.0, decimals=0, label_size=15,
         needle_color=RED, face=WHITE):
    """A round scale dial: 0 at the lower left, sweeping clockwise to `hi`.

    Returns dict(face=[...], minor=[...], needle=[...]).
    """
    parts = {"face": [], "minor": [], "needle": []}
    span = float(hi - lo)
    steps = int(round(span / major))

    body = add_shape(sl, MSO_SHAPE.OVAL, cx - r, cy - r, r * 2, r * 2)
    body.fill.solid()
    body.fill.fore_color.rgb = face
    body.line.color.rgb = CHALK
    body.line.width = Pt(2.5)
    parts["face"].append(body)

    for i in range(steps + 1):
        deg = start + sweep * i / float(steps)
        x1, y1 = _dial_point(cx, cy, r * 0.78, deg)
        x2, y2 = _dial_point(cx, cy, r * 0.96, deg)
        parts["face"].append(_line(sl, x1, y1, x2, y2, color=CHALK, width=2.5))
        lx, ly = _dial_point(cx, cy, r * 0.72, deg)
        parts["face"].append(textbox(
            sl, lx - 0.42, ly - 0.16, 0.84, 0.32, _fmt(lo + i * major, decimals),
            size=label_size, bold=True, color=BLACK, align=PP_ALIGN.CENTER,
            anchor=MSO_ANCHOR.MIDDLE, wrap=False))

    if minor and minor > 1:
        for i in range(steps):
            for j in range(1, minor):
                deg = start + sweep * (i + j / float(minor)) / float(steps)
                x1, y1 = _dial_point(cx, cy, r * 0.89, deg)
                x2, y2 = _dial_point(cx, cy, r * 0.96, deg)
                parts["minor"].append(_line(sl, x1, y1, x2, y2, color=CHALK, width=1.5))

    if unit:
        parts["face"].append(textbox(
            sl, cx - 0.80, cy + r * 0.26, 1.60, 0.34, unit, size=16, bold=True,
            color=BLUE, align=PP_ALIGN.CENTER, wrap=False))

    if value is not None:
        deg = start + sweep * (value - lo) / span
        nx, ny = _dial_point(cx, cy, r * 0.50, deg)
        parts["needle"].append(_line(sl, cx, cy, nx, ny, color=needle_color, width=4.0))
        hub = add_shape(sl, MSO_SHAPE.OVAL, cx - 0.09, cy - 0.09, 0.18, 0.18)
        hub.fill.solid()
        hub.fill.fore_color.rgb = needle_color
        hub.line.fill.background()
        parts["needle"].append(hub)
    return parts


# --------------------------------------------------------------------------------------
# Beam balance
# --------------------------------------------------------------------------------------

def balance(sl, cx, y, w=3.20, tilt="level", left_label=None, right_label=None,
            left_fill=ORANGE, right_fill=BLUE, label_size=14, angle=11.0,
            col_h=1.18, base_w=1.70):
    """A beam balance drawn from its top edge down.

    tilt: "left" | "right" | "level" - the side that is DOWN (heavier).
    Occupies w + 1.20 wide (the pans overhang the beam) and 0.79 + col_h tall.
    Shorten col_h for the compact version used inside vocabulary cells.
    Returns every shape drawn.
    """
    made = []
    deg = {"left": -angle, "right": angle, "level": 0.0}[tilt]
    rad = math.radians(deg)
    px, py = cx, y + 0.55                       # pivot

    beam = add_shape(sl, MSO_SHAPE.RECTANGLE, cx - w / 2.0, py - 0.06, w, 0.12)
    beam.fill.solid()
    beam.fill.fore_color.rgb = STEEL
    beam.line.fill.background()
    beam.rotation = deg
    made.append(beam)

    column = add_shape(sl, MSO_SHAPE.RECTANGLE, cx - 0.09, py, 0.18, col_h)
    column.fill.solid()
    column.fill.fore_color.rgb = STEEL
    column.line.fill.background()
    made.append(column)

    base = add_shape(sl, MSO_SHAPE.TRAPEZOID, cx - base_w / 2.0, py + col_h,
                     base_w, 0.24)
    base.fill.solid()
    base.fill.fore_color.rgb = STEEL
    base.line.fill.background()
    made.append(base)

    pan_w, arm = 1.20, w / 2.0
    for side in (-1, 1):
        ex = px + side * arm * math.cos(rad)
        ey = py + side * arm * math.sin(rad)
        made.append(_line(sl, ex, ey, ex, ey + 0.34, color=STEEL, width=2.0))
        pan = add_shape(sl, MSO_SHAPE.TRAPEZOID, ex - pan_w / 2.0, ey + 0.34,
                        pan_w, 0.20)
        pan.fill.solid()
        pan.fill.fore_color.rgb = PAN
        pan.line.color.rgb = STEEL
        pan.line.width = Pt(1.0)
        pan.rotation = 180
        made.append(pan)

        label = left_label if side < 0 else right_label
        if label:
            fill = left_fill if side < 0 else right_fill
            box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, ex - 0.52, ey - 0.10,
                            1.04, 0.44)
            box.fill.solid()
            box.fill.fore_color.rgb = fill
            box.line.fill.background()
            tf = box.text_frame
            tf.word_wrap = False
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            para = tf.paragraphs[0]
            para.alignment = PP_ALIGN.CENTER
            run = para.add_run()
            run.text = label
            run.font.size = Pt(label_size)
            run.font.bold = True
            run.font.name = FONT
            run.font.color.rgb = WHITE
            made.append(box)
    return made


def balance_caption(sl, cx, y, w, text, size=16, color=CHALK):
    return textbox(sl, cx - w / 2.0, y, w, 0.34, text, size=size, bold=True,
                   color=color, align=PP_ALIGN.CENTER)


# --------------------------------------------------------------------------------------
# Informal units
# --------------------------------------------------------------------------------------

def cubes_row(sl, x, y, count, cell=0.30, per_row=6, fill=ORANGE, gap=0.05):
    """A block of unit cubes, wrapped every `per_row`. Returns the shapes."""
    made = []
    for i in range(count):
        col, row = i % per_row, i // per_row
        cube = add_shape(sl, MSO_SHAPE.RECTANGLE, x + col * (cell + gap),
                         y + row * (cell + gap), cell, cell)
        cube.fill.solid()
        cube.fill.fore_color.rgb = fill
        cube.line.color.rgb = WHITE
        cube.line.width = Pt(1.25)
        made.append(cube)
    return made


def cubes_width(count, cell=0.30, per_row=6, gap=0.05):
    return min(count, per_row) * (cell + gap) - gap


def ring(sl, cx, cy, w, h, color=RED, line_w=2.5):
    """An open highlight ring - 'look at THIS bit' on a scale or a label."""
    oval = add_shape(sl, MSO_SHAPE.OVAL, cx - w / 2.0, cy - h / 2.0, w, h)
    oval.fill.background()
    oval.line.color.rgb = color
    oval.line.width = Pt(line_w)
    return oval


def paperclip(sl, x, y, w=0.62, h=0.30, color=BLUE, line_w=2.5):
    """One recognisable paperclip: two nested open loops."""
    made = []
    for inset in (0.0, 0.07):
        loop = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + inset, y + inset,
                         w - inset * 2, h - inset * 2)
        loop.fill.background()
        loop.line.color.rgb = color
        loop.line.width = Pt(line_w)
        made.append(loop)
    return made


def clips_row(sl, x, y, count, per_row=6, w=0.30, h=0.16, fill=BLUE, gap=0.07):
    """Paperclip-sized units: the same idea as cubes, but a smaller unit."""
    made = []
    for i in range(count):
        col, row = i % per_row, i // per_row
        clip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + col * (w + gap),
                         y + row * (h + gap), w, h)
        clip.fill.solid()
        clip.fill.fore_color.rgb = fill
        clip.line.color.rgb = WHITE
        clip.line.width = Pt(1.0)
        made.append(clip)
    return made


# --------------------------------------------------------------------------------------
# Everyday objects: packets, cards, benchmark tiles
# --------------------------------------------------------------------------------------

def packet(sl, x, y, w, h, name, mass, body=KRAFT, badge=BLUE, name_size=14,
           mass_size=20):
    """A supermarket packet with the mass printed on the front."""
    made = []
    box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = body
    box.line.color.rgb = CHALK
    box.line.width = Pt(1.5)
    made.append(box)
    made.append(textbox(sl, x + 0.06, y + 0.14, w - 0.12, 0.62, name, size=name_size,
                        bold=True, color=BLACK, align=PP_ALIGN.CENTER))
    tag = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + w * 0.14, y + h - 0.62,
                    w * 0.72, 0.46)
    tag.fill.solid()
    tag.fill.fore_color.rgb = badge
    tag.line.fill.background()
    tf = tag.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = mass
    run.font.size = Pt(mass_size)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE
    made.append(tag)
    return made


def object_card(sl, x, y, w, h, label, sub=None, fill=PALE_BLUE, line=BLUE,
                label_size=17, sub_size=13):
    """A plain labelled card standing in for a classroom object."""
    made = [panel(sl, x, y, w, h, fill=fill, line=line, line_w=1.5)]
    made.append(textbox(sl, x + 0.06, y + (0.12 if sub else (h - 0.34) / 2.0),
                        w - 0.12, 0.36, label, size=label_size, bold=True,
                        color=BLACK, align=PP_ALIGN.CENTER))
    if sub:
        made.append(textbox(sl, x + 0.06, y + h - 0.42, w - 0.12, 0.34, sub,
                            size=sub_size, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def benchmark_tile(sl, x, y, w, h, title, mass, note=None):
    """The 'I already know this one' reference mass."""
    made = [panel(sl, x, y, w, h, fill=PALE_GREEN, line=GREEN, line_w=1.5)]
    made.append(textbox(sl, x + 0.08, y + 0.10, w - 0.16, 0.32, title, size=14,
                        bold=True, color=GREEN, align=PP_ALIGN.CENTER))
    made.append(textbox(sl, x + 0.08, y + 0.44, w - 0.16, 0.52, mass, size=28,
                        bold=True, color=BLACK, align=PP_ALIGN.CENTER))
    if note:
        made.append(textbox(sl, x + 0.08, y + h - 0.42, w - 0.16, 0.34, note,
                            size=13, color=CHALK, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Ordering and sorting
# --------------------------------------------------------------------------------------

def order_row(sl, x, y, w, items, h=0.78, arrow="<", size=17, fills=None,
              ends=None):
    """Least to most, laid out left to right with < between each card.

    `ends` overrides the two captions, e.g. ("least", "most") for capacity.
    """
    opts = {"ends": ends}
    made = []
    n = len(items)
    gap = 0.52
    card_w = (w - gap * (n - 1)) / float(n)
    fills = fills or [PALE_BLUE] * n
    for i, item in enumerate(items):
        cx = x + i * (card_w + gap)
        label, sub = item if isinstance(item, (tuple, list)) else (item, None)
        made += object_card(sl, cx, y, card_w, h, label, sub=sub, fill=fills[i],
                            label_size=size)
        if i < n - 1:
            made.append(textbox(sl, cx + card_w, y + h / 2.0 - 0.22, gap, 0.44, arrow,
                                size=26, bold=True, color=ORANGE,
                                align=PP_ALIGN.CENTER))
    # Capacity orders run least-to-most rather than lightest-to-heaviest.
    ends = opts.get("ends") if isinstance(opts, dict) else None
    low, high = ends or ("lightest", "heaviest")
    made.append(textbox(sl, x, y + h + 0.08, w / 2.0, 0.30, low, size=14,
                        bold=True, color=CHALK, align=PP_ALIGN.LEFT))
    made.append(textbox(sl, x + w / 2.0, y + h + 0.08, w / 2.0, 0.30, high,
                        size=14, bold=True, color=CHALK, align=PP_ALIGN.RIGHT))
    return made


def sort_box(sl, x, y, w, h, title, lines, tint=PALE_BLUE, edge=BLUE, size=16,
             title_size=17):
    """One labelled sorting box: coloured header bar over a tinted panel."""
    made = [panel(sl, x, y, w, h, fill=tint, line=edge, line_w=1.5)]
    head = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.14, y + 0.12,
                     w - 0.28, 0.50)
    head.fill.solid()
    head.fill.fore_color.rgb = edge
    head.line.fill.background()
    tf = head.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = title
    run.font.size = Pt(title_size)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE
    made.append(head)
    made.append(textbox(sl, x + 0.18, y + 0.76, w - 0.36, h - 0.88, lines,
                        size=size, color=BLACK, space_after=5))
    return made


def sort_boxes(sl, x, y, w, h, left_title, left_lines, right_title, right_lines,
               gap=0.50, size=16):
    """Two labelled sorting boxes - grams on the left, kilograms on the right."""
    box_w = (w - gap) / 2.0
    made = sort_box(sl, x, y, box_w, h, left_title, left_lines, PALE_BLUE, BLUE,
                    size=size)
    made += sort_box(sl, x + box_w + gap, y, box_w, h, right_title, right_lines,
                     PALE_GREEN, GREEN, size=size)
    return made


def compare_line(sl, x, y, w, marks, left_label="lighter", right_label="heavier",
                 label_w=1.90):
    """A lighter-to-heavier line with one or more marks placed along it.

    marks: list of (fraction 0-1, label, colour). Labels print under the line,
    so keep the fractions at least label_w/w apart.
    """
    made = [_line(sl, x, y, x + w, y, color=CHALK, width=3.0)]
    made.append(textbox(sl, x, y - 0.46, 2.20, 0.32, left_label, size=16, bold=True,
                        color=BLUE, align=PP_ALIGN.LEFT))
    made.append(textbox(sl, x + w - 2.20, y - 0.46, 2.20, 0.32, right_label,
                        size=16, bold=True, color=ORANGE, align=PP_ALIGN.RIGHT))
    for fraction, label, colour in marks:
        mx = x + w * fraction
        made.append(_line(sl, mx, y - 0.18, mx, y + 0.18, color=colour, width=3.5))
        made.append(textbox(sl, mx - label_w / 2.0, y + 0.24, label_w, 0.32, label,
                            size=15, bold=True, color=colour,
                            align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Small helpers used inside worked-example panels
# --------------------------------------------------------------------------------------

def step_line(sl, x, y, w, text, size=15, color=BLACK):
    return textbox(sl, x, y, w, 0.34, text, size=size, color=color)


def share_sentence(sl, x, y, w, text, size=20, color=RED):
    """The 'share the 100 between 5 gaps' division statement."""
    return textbox(sl, x, y, w, 0.40, text, size=size, bold=True, color=color,
                   align=PP_ALIGN.CENTER)


# --------------------------------------------------------------------------------------
# Converting between units: place-value movement and the unit ladder
# --------------------------------------------------------------------------------------

def place_arrow(sl, x, y, w, text, direction="left", color=RED, size=17, h=0.40):
    """A wide arrow under a place-value chart: which way the digits moved, and why.

    Used with _catch_lib.pv_columns - draw the chart, then hand this arrow and the
    second digit row to the same click.
    """
    kind = MSO_SHAPE.LEFT_ARROW if direction == "left" else MSO_SHAPE.RIGHT_ARROW
    arrow = add_shape(sl, kind, x, y, w, h)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = color
    arrow.line.fill.background()
    label = textbox(sl, x, y + h + 0.04, w, 0.34, text, size=size, bold=True,
                    color=color, align=PP_ALIGN.CENTER)
    return [arrow, label]


def unit_step(sl, x, y, w, lower, upper, factor="x 1000", h=0.62, size=20):
    """One rung of the mass ladder: a smaller unit, both arrows, a bigger unit.

    Returns dict(lower, upper, up, down) so the multiply and divide directions can
    be revealed on separate clicks.
    """
    box_w = (w - 3.30) / 2.0
    made = {"lower": [], "upper": [], "up": [], "down": []}

    for key, label, cx in (("lower", lower, x), ("upper", upper, x + box_w + 3.30)):
        box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx, y, box_w, h)
        box.fill.solid()
        box.fill.fore_color.rgb = PALE_BLUE
        box.line.color.rgb = BLUE
        box.line.width = Pt(1.5)
        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = label
        run.font.size = Pt(size)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK
        made[key].append(box)

    ax = x + box_w + 0.16
    aw = 2.98
    # Small unit up to big unit is a divide; big down to small is a multiply.
    down = add_shape(sl, MSO_SHAPE.LEFT_ARROW, ax, y - 0.02, aw, 0.30)
    down.fill.solid()
    down.fill.fore_color.rgb = ORANGE
    down.line.fill.background()
    made["down"] = [down, textbox(sl, ax, y - 0.42, aw, 0.32, factor, size=15,
                                  bold=True, color=ORANGE, align=PP_ALIGN.CENTER)]

    up = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, ax, y + h - 0.28, aw, 0.30)
    up.fill.solid()
    up.fill.fore_color.rgb = GREEN
    up.line.fill.background()
    made["up"] = [up, textbox(sl, ax, y + h + 0.02, aw, 0.32,
                              factor.replace("x", "div"), size=15, bold=True,
                              color=GREEN, align=PP_ALIGN.CENTER)]
    return made


# --------------------------------------------------------------------------------------
# Thermometer - the same "read to the nearest marking" skill turned vertical
# --------------------------------------------------------------------------------------

MERCURY = RGBColor(0xD8, 0x32, 0x1F)
GLASS_TUBE = RGBColor(0x6B, 0x74, 0x7C)


def thermo_y(y, h, lo, hi, value):
    """Screen y of `value` on a thermometer whose column runs y .. y + h."""
    return y + h - (value - lo) / float(hi - lo) * h


def thermometer(sl, x, y, h, lo, hi, major, minor=0, value=None, w=0.42,
                unit="degrees C", labels=True, label_size=14, reading=None,
                pointer=False, decimals=0, body=True, ticks=True):
    """A vertical thermometer: bulb, tube, scale on the left, red column.

    Returns dict(body, scale, minor, column, pointer) so the read can be built
    across clicks - empty tube, then the scale, then the temperature.

    A slide that reveals those three groups on separate clicks cannot use the
    returned dict, because `capture` only sees shapes drawn inside its own
    call. Call this three times instead, turning off the parts already on
    screen: `ticks=False, labels=False` for the bare tube, then `body=False`
    for the scale, then `body=False, ticks=False, labels=False` with a value
    for the column alone.
    """
    parts = {"body": [], "scale": [], "minor": [], "column": [], "pointer": []}
    steps = int(round((hi - lo) / float(major)))
    bulb = w * 1.55

    if value is not None:
        top = thermo_y(y, h, lo, hi, value)
        col = add_shape(sl, MSO_SHAPE.RECTANGLE, x + w * 0.28, top, w * 0.44,
                        y + h - top + 0.06)
        col.fill.solid()
        col.fill.fore_color.rgb = MERCURY
        col.line.fill.background()
        parts["column"].append(col)

    if body:
        tube = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y - 0.10, w,
                         h + 0.24)
        tube.fill.background()
        tube.line.color.rgb = GLASS_TUBE
        tube.line.width = Pt(2.5)
        parts["body"].append(tube)

        ball = add_shape(sl, MSO_SHAPE.OVAL, x + w / 2.0 - bulb / 2.0,
                         y + h + 0.02, bulb, bulb)
        ball.fill.solid()
        ball.fill.fore_color.rgb = MERCURY
        ball.line.color.rgb = GLASS_TUBE
        ball.line.width = Pt(2.0)
        parts["body"].append(ball)

    if minor and minor > 1 and ticks:
        for i in range(steps):
            for j in range(1, minor):
                ty = thermo_y(y, h, lo, hi, lo + major * (i + j / float(minor)))
                parts["minor"].append(
                    _line(sl, x + w, ty, x + w + 0.14, ty, color=GLASS_TUBE,
                          width=1.5))

    for i in range(steps + 1):
        value_at = lo + i * major
        ty = thermo_y(y, h, lo, hi, value_at)
        if ticks:
            parts["scale"].append(
                _line(sl, x + w, ty, x + w + 0.26, ty, color=GLASS_TUBE,
                      width=2.5))
        if labels:
            parts["scale"].append(textbox(
                sl, x + w + 0.32, ty - 0.16, 0.88, 0.32, _fmt(value_at, decimals),
                size=label_size, bold=True, color=BLACK, align=PP_ALIGN.LEFT,
                anchor=MSO_ANCHOR.MIDDLE, wrap=False))

    if unit:
        parts["scale"].append(textbox(
            sl, x - 0.30, y - 0.62, w + 1.60, 0.36, unit, size=label_size,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER))

    if value is not None and (pointer or reading):
        ty = thermo_y(y, h, lo, hi, value)
        if pointer:
            arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, x - 0.86, ty - 0.13,
                              0.62, 0.26)
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = RED
            arrow.line.fill.background()
            parts["pointer"].append(arrow)
        if reading:
            parts["pointer"].append(textbox(
                sl, x - 2.75, ty - 0.20, 1.80, 0.40, reading, size=19, bold=True,
                color=RED, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE))
    return parts
