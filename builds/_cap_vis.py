"""
Capacity visuals for the Week 9 CATCH deck (python-pptx, 13.333 x 7.5).

A measuring jug is a vertical number line with water in it, so this module is a
thin layer over _mass_vis: the jug, the vessels students compare it against, and
the tenths bar for 0.5 L. Everything else - scale strips, banners, sort boxes,
compare lines, benchmark tiles - is re-exported from _mass_vis unchanged.

Every helper returns the shapes it drew (or a dict of groups) so a caller can
hand each piece to its own click in `click_reveal`.
"""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, WHITE, RED, GREEN, CHALK, ORANGE, BLUE, LIGHTBLUE, FONT,
    add_shape, textbox,
)
from _mass_vis import (  # noqa: F401  (re-exported for the session modules)
    GREY, PALE_GREEN, PALE_RED, PALE_BLUE, STEEL, KRAFT,
    panel, answer_banner, rule_banner, misconception, option_card,
    scale_strip, strip_x, gap_brace, hops, dial, balance, cubes_row, clips_row,
    paperclip, packet, object_card, benchmark_tile, order_row, compare_line,
    sort_box, sort_boxes, ring, step_line, share_sentence, _line,
)

WATER = RGBColor(0xBF, 0xE3, 0xF2)      # jug fill
WATER_EDGE = RGBColor(0x4F, 0xA8, 0xC8)
GLASS = RGBColor(0x5A, 0x62, 0x5F)      # jug outline


def _fmt(value, decimals=0):
    if decimals:
        return ("%%.%df" % decimals) % value
    return "%d" % int(round(value))


# --------------------------------------------------------------------------------------
# The measuring jug
# --------------------------------------------------------------------------------------

TOP_INSET = 0.22
BASE_INSET = 0.16


def jug_y(y, h, lo, hi, value):
    """Where `value` sits up the inside of a jug drawn at (y, h)."""
    usable = h - TOP_INSET - BASE_INSET
    return y + h - BASE_INSET - (value - lo) / float(hi - lo) * usable


def jug(sl, x, y, w, h, hi, major, lo=0, minor=0, level=None, unit=None,
        labels=True, label_size=13, level_label=None, decimals=0, handle=True,
        pointer=False):
    """A measuring jug: water first, then the glass, then the scale on top.

    Returns dict(body=[...], scale=[...], minor=[...], water=[...],
    pointer=[...]) so the jug can be built across clicks - empty jug, then the
    scale, then the water.
    """
    parts = {"body": [], "scale": [], "minor": [], "water": [], "pointer": []}
    steps = int(round((hi - lo) / float(major)))

    # Water goes down first so the glass outline draws over its top edge.
    if level is not None and level > lo:
        top = jug_y(y, h, lo, hi, level)
        base = y + h - BASE_INSET
        fill = add_shape(sl, MSO_SHAPE.RECTANGLE, x + 0.05, top, w - 0.10,
                         base - top)
        fill.fill.solid()
        fill.fill.fore_color.rgb = WATER
        fill.line.color.rgb = WATER_EDGE
        fill.line.width = Pt(1.5)
        parts["water"].append(fill)

    body = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    body.fill.background()
    body.line.color.rgb = GLASS
    body.line.width = Pt(2.5)
    parts["body"].append(body)

    if handle:
        grip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + w - 0.06,
                         y + h * 0.18, 0.36, h * 0.44)
        grip.fill.background()
        grip.line.color.rgb = GLASS
        grip.line.width = Pt(2.5)
        parts["body"].append(grip)

    if minor and minor > 1:
        for i in range(steps):
            for j in range(1, minor):
                ty = jug_y(y, h, lo, hi, lo + major * (i + j / float(minor)))
                parts["minor"].append(
                    _line(sl, x + 0.05, ty, x + 0.05 + w * 0.32, ty,
                          color=GLASS, width=1.5))

    for i in range(steps + 1):
        value = lo + i * major
        ty = jug_y(y, h, lo, hi, value)
        parts["scale"].append(
            _line(sl, x + 0.05, ty, x + 0.05 + w * 0.52, ty, color=GLASS,
                  width=2.5))
        if labels:
            parts["scale"].append(textbox(
                sl, x - 0.92, ty - 0.16, 0.82, 0.32, _fmt(value, decimals),
                size=label_size, bold=True, color=BLACK, align=PP_ALIGN.RIGHT,
                anchor=MSO_ANCHOR.MIDDLE, wrap=False))

    if unit:
        parts["scale"].append(textbox(
            sl, x, y + h + 0.06, w, 0.32, unit, size=label_size,
            bold=True, color=BLUE, align=PP_ALIGN.CENTER))

    if level is not None and (pointer or level_label):
        ty = jug_y(y, h, lo, hi, level)
        if pointer:
            arrow = add_shape(sl, MSO_SHAPE.LEFT_ARROW, x + w + 0.42, ty - 0.13,
                              0.44, 0.26)
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = RED
            arrow.line.fill.background()
            parts["pointer"].append(arrow)
        if level_label:
            parts["pointer"].append(textbox(
                sl, x + w + (0.94 if pointer else 0.48), ty - 0.18, 1.55, 0.36,
                level_label, size=18, bold=True, color=RED,
                anchor=MSO_ANCHOR.MIDDLE))
    return parts


def jug_brace(sl, x, y, w, h, lo, hi, a, b, text, color=ORANGE, size=14,
              reach=0.26, label_pos="middle"):
    """A square brace to the RIGHT of a jug marking one space, with its value.

    The scale labels own the left of a jug, so the brace lives past the handle.
    Occupies from x + w + 0.42 out to about x + w + 2.4.

    label_pos "top" lifts the label above the upper arm instead of centring it,
    so a wide brace and a narrow one can be drawn on the same jug without their
    labels stacking.
    """
    y1 = jug_y(y, h, lo, hi, a)
    y2 = jug_y(y, h, lo, hi, b)
    bx = x + w + 0.46
    label_y = (min(y1, y2) - 0.34 if label_pos == "top"
               else (y1 + y2) / 2.0 - 0.17)
    made = [
        _line(sl, bx - reach, y1, bx, y1, color=color, width=2.0),
        _line(sl, bx - reach, y2, bx, y2, color=color, width=2.0),
        _line(sl, bx, y1, bx, y2, color=color, width=2.0),
        textbox(sl, bx + 0.08, label_y, 1.55, 0.34, text,
                size=size, bold=True, color=color, align=PP_ALIGN.LEFT,
                anchor=MSO_ANCHOR.MIDDLE),
    ]
    return made


def jug_count(sl, x, y, w, h, lo, hi, values, color=BLUE, size=13,
              offset=1.02):
    """Running-total labels beside the scale, one per step, for counting on.

    The default offset clears a pointer arrow; drop it to 0.52 on a jug drawn
    without one. Returns one shape list per label so each count can take its
    own click.
    """
    made = []
    for value in values:
        ty = jug_y(y, h, lo, hi, value)
        made.append([textbox(sl, x + w + offset, ty - 0.16, 1.30, 0.32,
                             _fmt(value), size=size, bold=True, color=color,
                             anchor=MSO_ANCHOR.MIDDLE)])
    return made


# --------------------------------------------------------------------------------------
# Everyday vessels, for benchmarks and comparisons
# --------------------------------------------------------------------------------------

def bottle(sl, x, y, w, h, label=None, cap=None, body=LIGHTBLUE, size=14):
    """A drink-bottle silhouette: neck, cap and body."""
    made = []
    neck_w = w * 0.34
    lid = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + (w - neck_w) / 2.0, y,
                    neck_w, h * 0.11)
    lid.fill.solid()
    lid.fill.fore_color.rgb = BLUE
    lid.line.fill.background()
    made.append(lid)

    neck = add_shape(sl, MSO_SHAPE.RECTANGLE, x + (w - neck_w * 0.78) / 2.0,
                     y + h * 0.10, neck_w * 0.78, h * 0.12)
    neck.fill.solid()
    neck.fill.fore_color.rgb = body
    neck.line.color.rgb = GLASS
    neck.line.width = Pt(1.5)
    made.append(neck)

    barrel = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + h * 0.20, w,
                       h * 0.80)
    barrel.fill.solid()
    barrel.fill.fore_color.rgb = body
    barrel.line.color.rgb = GLASS
    barrel.line.width = Pt(1.5)
    made.append(barrel)

    if cap:
        made.append(textbox(sl, x, y + h * 0.44, w, 0.34, cap, size=size + 3,
                            bold=True, color=BLACK, align=PP_ALIGN.CENTER))
    if label:
        made.append(textbox(sl, x - 0.40, y + h + 0.06, w + 0.80, 0.32, label,
                            size=size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


def carton(sl, x, y, w, h, label=None, cap=None, body=None, size=14):
    """A milk-carton silhouette: gabled top over a box."""
    made = []
    fill = body or RGBColor(0xE8, 0xEE, 0xF2)
    roof = add_shape(sl, MSO_SHAPE.TRAPEZOID, x + w * 0.12, y, w * 0.76,
                     h * 0.18)
    roof.fill.solid()
    roof.fill.fore_color.rgb = fill
    roof.line.color.rgb = GLASS
    roof.line.width = Pt(1.5)
    made.append(roof)

    box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y + h * 0.17, w, h * 0.83)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.color.rgb = GLASS
    box.line.width = Pt(1.5)
    made.append(box)

    if cap:
        made.append(textbox(sl, x, y + h * 0.44, w, 0.36, cap, size=size + 4,
                            bold=True, color=BLACK, align=PP_ALIGN.CENTER))
    if label:
        made.append(textbox(sl, x - 0.40, y + h + 0.06, w + 0.80, 0.32, label,
                            size=size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


def bucket(sl, x, y, w, h, label=None, cap=None, size=14):
    """A bucket: a trapezoid, wider at the top."""
    made = []
    body = add_shape(sl, MSO_SHAPE.TRAPEZOID, x, y, w, h)
    body.fill.solid()
    body.fill.fore_color.rgb = RGBColor(0xD8, 0xE4, 0xEA)
    body.line.color.rgb = GLASS
    body.line.width = Pt(1.5)
    body.rotation = 180
    made.append(body)
    made.append(_line(sl, x, y + 0.02, x + w, y + 0.02, color=GLASS, width=2.5))
    if cap:
        made.append(textbox(sl, x, y + h * 0.36, w, 0.36, cap, size=size + 3,
                            bold=True, color=BLACK, align=PP_ALIGN.CENTER))
    if label:
        made.append(textbox(sl, x - 0.40, y + h + 0.06, w + 0.80, 0.32, label,
                            size=size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


def spoon(sl, cx, cy, w, label=None, size=13):
    """A teaspoon: an oval bowl with a handle, for the 5 mL benchmark."""
    made = []
    bowl = add_shape(sl, MSO_SHAPE.OVAL, cx - w * 0.30, cy - w * 0.16,
                     w * 0.46, w * 0.32)
    bowl.fill.solid()
    bowl.fill.fore_color.rgb = RGBColor(0xC9, 0xD2, 0xD8)
    bowl.line.color.rgb = GLASS
    bowl.line.width = Pt(1.5)
    made.append(bowl)
    handle = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx + w * 0.13,
                       cy - w * 0.045, w * 0.42, w * 0.09)
    handle.fill.solid()
    handle.fill.fore_color.rgb = RGBColor(0xC9, 0xD2, 0xD8)
    handle.line.color.rgb = GLASS
    handle.line.width = Pt(1.5)
    made.append(handle)
    if label:
        made.append(textbox(sl, cx - w * 0.55, cy + w * 0.22, w * 1.10, 0.32,
                            label, size=size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


def cup(sl, x, y, w, h, label=None, cap=None, size=13):
    """A medicine cup: a small tapered beaker, for the 20 mL benchmark."""
    made = []
    body = add_shape(sl, MSO_SHAPE.TRAPEZOID, x, y, w, h)
    body.fill.solid()
    body.fill.fore_color.rgb = RGBColor(0xE8, 0xEE, 0xF2)
    body.line.color.rgb = GLASS
    body.line.width = Pt(1.5)
    body.rotation = 180
    made.append(body)
    if cap:
        made.append(textbox(sl, x - 0.20, y + h * 0.30, w + 0.40, 0.32, cap,
                            size=size + 2, bold=True, color=BLACK,
                            align=PP_ALIGN.CENTER))
    if label:
        made.append(textbox(sl, x - 0.40, y + h + 0.06, w + 0.80, 0.32, label,
                            size=size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# The tenths bar, for 0.5 L = 500 mL
# --------------------------------------------------------------------------------------

def tenths_bar(sl, x, y, w, h, shaded, fill=WATER, edge=WATER_EDGE,
               label=None, label_size=15):
    """One litre cut into ten strips of 100 mL, with `shaded` of them filled."""
    made = []
    part = w / 10.0
    for i in range(10):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * part, y, part, h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill if i < shaded else WHITE
        cell.line.color.rgb = edge
        cell.line.width = Pt(1.25)
        made.append(cell)
    if label:
        made.append(textbox(sl, x, y + h + 0.06, w, 0.34, label,
                            size=label_size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


def equals_row(sl, x, y, w, left, right, size=26, color=BLACK, gap=0.70):
    """`1 L 500 mL  =  1.5 L` as one centred row. Returns the shapes."""
    half = (w - gap) / 2.0
    return [
        textbox(sl, x, y, half, 0.50, left, size=size, bold=True, color=color,
                align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE),
        textbox(sl, x + half, y, gap, 0.50, "=", size=size, bold=True,
                color=ORANGE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE),
        textbox(sl, x + half + gap, y, half, 0.50, right, size=size, bold=True,
                color=color, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE),
    ]
