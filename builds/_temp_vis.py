"""
Temperature visuals for the Week 10 CATCH deck (python-pptx, 13.333 x 7.5).

A thermometer is a vertical number line, so this module is a thin layer over
_mass_vis, which already draws the instrument itself. What is added here is
everything the "read between the marks" lesson needs around it: the brace that
values one small space, the pair of thermometers students compare, the digital
readout, the benchmark strip and the difference line.

Everything else - panels, banners, misconception bands, option cards, scale
strips, sort boxes, order rows, benchmark tiles - is re-exported from _mass_vis
and _frac_vis unchanged.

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
    GREY, PALE_GREEN, PALE_RED, PALE_BLUE, STEEL, KRAFT, MERCURY, GLASS_TUBE,
    panel, answer_banner, rule_banner, misconception, option_card,
    scale_strip, strip_x, gap_brace, hops, dial, cubes_row, ring, step_line,
    share_sentence, object_card, benchmark_tile, order_row, compare_line,
    sort_box, sort_boxes, thermometer, thermo_y, _line, _fmt,
)

COLD = RGBColor(0x2E, 0x75, 0xB6)       # cold end of a temperature scale
WARM = RGBColor(0xE8, 0x71, 0x1C)       # warm end
DIGITAL_BG = RGBColor(0x22, 0x2B, 0x28)  # digital readout body
DIGITAL_INK = RGBColor(0x7C, 0xF5, 0x9A)  # digital readout figures


# --------------------------------------------------------------------------------------
# Around the thermometer
# --------------------------------------------------------------------------------------

def thermo_brace(sl, x, y, h, lo, hi, a, b, text, w=0.42, color=ORANGE, size=14,
                 reach=0.24, label_pos="middle", gutter=1.30):
    """A square brace marking one space on a thermometer, with its value.

    The scale numbers own the strip immediately right of the tube (about
    0.26 + 0.88 wide), so the brace starts past them. `gutter` is how far right
    of the tube the brace's spine sits; widen it if the labels are large.

    `label_pos` "top" lifts the label above the upper arm so a wide brace and a
    narrow one can share a thermometer without their labels stacking.
    """
    y1 = thermo_y(y, h, lo, hi, a)
    y2 = thermo_y(y, h, lo, hi, b)
    bx = x + w + gutter
    label_y = (min(y1, y2) - 0.34 if label_pos == "top"
               else (y1 + y2) / 2.0 - 0.17)
    return [
        _line(sl, bx - reach, y1, bx, y1, color=color, width=2.0),
        _line(sl, bx - reach, y2, bx, y2, color=color, width=2.0),
        _line(sl, bx, y1, bx, y2, color=color, width=2.0),
        textbox(sl, bx + 0.08, label_y, 1.90, 0.34, text, size=size, bold=True,
                color=color, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.MIDDLE),
    ]


def thermo_count(sl, x, y, h, lo, hi, values, w=0.42, color=BLUE, size=13,
                 gutter=1.30, decimals=0):
    """Counting-on labels up the side of a thermometer, one shape list each.

    Sits in the same right-hand gutter as `thermo_brace`, so use one or the
    other on a given instrument, never both.
    """
    made = []
    for value in values:
        ty = thermo_y(y, h, lo, hi, value)
        made.append([textbox(sl, x + w + gutter, ty - 0.16, 1.40, 0.32,
                             _fmt(value, decimals), size=size, bold=True,
                             color=color, anchor=MSO_ANCHOR.MIDDLE)])
    return made


def thermo_tick_marker(sl, x, y, h, lo, hi, value, w=0.42, color=RED,
                       label=None, size=16):
    """A short red rule across the tube at `value`, for "the column stops here".

    Used when the column itself is hidden and students have to place the level.
    """
    ty = thermo_y(y, h, lo, hi, value)
    made = [_line(sl, x - 0.16, ty, x + w + 0.16, ty, color=color, width=3.0)]
    if label:
        made.append(textbox(sl, x - 2.65, ty - 0.20, 2.35, 0.40, label, size=size,
                            bold=True, color=color, align=PP_ALIGN.RIGHT,
                            anchor=MSO_ANCHOR.MIDDLE))
    return made


def thermo_card(sl, x, y, w, h, title, value, lo, hi, major, minor=0,
                reading=None, pointer=False, tube_h=None, labels=True,
                label_size=13, fill=None, line=None, decimals=0, unit=None,
                title_size=17):
    """A titled panel with one thermometer inside it, drawn to fit.

    Returns dict(panel, body, scale, minor, column, pointer) so the card can be
    revealed as a whole or built up piece by piece.
    """
    parts = {"panel": [panel(sl, x, y, w, h, fill=fill or PALE_BLUE,
                             line=line or BLUE, line_w=1.5)]}
    parts["panel"].append(textbox(sl, x + 0.08, y + 0.10, w - 0.16, 0.40, title,
                                  size=title_size, bold=True, color=CHALK,
                                  align=PP_ALIGN.CENTER))
    # The tube starts 0.10 above y + 0.62 and the bulb hangs 0.67 below the
    # column, so the column itself gets what is left after the title strip and
    # the bulb - not the full card height.
    column_h = tube_h if tube_h is not None else h - 1.45
    tube_w = 0.40
    # The scale numbers hang to the right of the tube, so the tube sits left of
    # centre inside the card and the numbers use the space it leaves.
    tx = x + w / 2.0 - tube_w - 0.34
    made = thermometer(sl, tx, y + 0.62, column_h, lo, hi, major, minor=minor,
                       value=value, w=tube_w, unit=unit, labels=labels,
                       label_size=label_size, reading=reading, pointer=pointer,
                       decimals=decimals)
    parts.update(made)
    return parts


def digital_readout(sl, x, y, w, h, text, size=30, label=None, label_size=13):
    """A digital thermometer's display: pale figures on a dark body."""
    body = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    body.fill.solid()
    body.fill.fore_color.rgb = DIGITAL_BG
    body.line.color.rgb = STEEL
    body.line.width = Pt(2.0)
    made = [body, textbox(sl, x + 0.06, y, w - 0.12, h, text, size=size,
                          bold=True, color=DIGITAL_INK, align=PP_ALIGN.CENTER,
                          anchor=MSO_ANCHOR.MIDDLE)]
    if label:
        made.append(textbox(sl, x - 0.30, y + h + 0.06, w + 0.60, 0.32, label,
                            size=label_size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Benchmarks and comparison
# --------------------------------------------------------------------------------------

def benchmark_strip(sl, x, y, w, h, items, size=15, value_size=24):
    """The reference temperatures, cold on the left, hot on the right.

    items: list of (value label, caption), left to right. The tile fill runs
    from cold blue to warm orange so the ordering is visible before it is read.
    """
    made = []
    n = len(items)
    gap = 0.18
    tile_w = (w - gap * (n - 1)) / float(n)
    for i, (value, caption) in enumerate(items):
        cx = x + i * (tile_w + gap)
        share = i / float(max(n - 1, 1))
        tint = RGBColor(int(0xDC + (0xFB - 0xDC) * share),
                        int(0xEA + (0xE4 - 0xEA) * share),
                        int(0xF6 + (0xDC - 0xF6) * share))
        edge = COLD if share < 0.5 else WARM
        made.append(panel(sl, cx, y, tile_w, h, fill=tint, line=edge, line_w=1.5))
        made.append(textbox(sl, cx + 0.04, y + 0.12, tile_w - 0.08, 0.48, value,
                            size=value_size, bold=True, color=BLACK,
                            align=PP_ALIGN.CENTER))
        made.append(textbox(sl, cx + 0.04, y + 0.66, tile_w - 0.08, h - 0.74,
                            caption, size=size, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


def temp_line(sl, x, y, w, marks, left_label="colder", right_label="hotter",
              label_w=1.90):
    """A colder-to-hotter line with marks placed along it."""
    return compare_line(sl, x, y, w, marks, left_label=left_label,
                        right_label=right_label, label_w=label_w)


def degree_line(sl, x, y, w, lo, hi, major=5, marks=(), decimals=0,
                label_size=15):
    """A horizontal degree line, with the readings being compared marked on it.

    `marks` is a list of values; the first is drawn cold-blue and the rest
    warm-orange, which is enough for the two-reading change questions.
    """
    parts = scale_strip(sl, x, y, w, lo, hi, major, unit=None,
                        decimals=decimals, label_size=label_size)
    made = list(parts["base"])
    for index, value in enumerate(marks):
        vx = strip_x(x, w, lo, hi, value)
        made.append(_line(sl, vx, y - 0.34, vx, y + 0.04,
                          color=COLD if index == 0 else WARM, width=3.5))
    return made


def degree_jump(sl, x, y, w, lo, hi, start, finish, label, color=ORANGE,
                size=16):
    """The labelled arrow from one reading to the other, drawn above the line.

    Occupies from y - 1.30 up to the line itself, so nothing else can sit in
    that band.
    """
    x1 = strip_x(x, w, lo, hi, min(start, finish))
    x2 = strip_x(x, w, lo, hi, max(start, finish))
    arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, x1 + 0.02, y - 0.86,
                      max(x2 - x1 - 0.04, 0.30), 0.30)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = color
    arrow.line.fill.background()
    return [arrow,
            textbox(sl, x1 - 0.60, y - 1.30, (x2 - x1) + 1.20, 0.36, label,
                    size=size, bold=True, color=color, align=PP_ALIGN.CENTER)]


def difference_line(sl, x, y, w, lo, hi, start, finish, label, major=5,
                    color=ORANGE, size=16, decimals=0):
    """Line and jump together, for the panels that reveal them on one click.

    A slide that reveals the line and then the jump must call `degree_line` and
    `degree_jump` separately - `capture` only sees shapes drawn inside its own
    call, so handing it a pre-drawn list gives an empty click step.
    """
    made = degree_line(sl, x, y, w, lo, hi, major=major,
                       marks=(start, finish), decimals=decimals)
    jump = degree_jump(sl, x, y, w, lo, hi, start, finish, label, color=color,
                       size=size)
    return {"line": made, "jump": jump}


def weather_card(sl, x, y, w, h, place, temp, note=None, tint=None, edge=None,
                 place_size=17, temp_size=30):
    """A city / day card carrying one temperature, for compare-and-order tasks."""
    made = [panel(sl, x, y, w, h, fill=tint or PALE_BLUE, line=edge or BLUE,
                  line_w=1.5)]
    made.append(textbox(sl, x + 0.06, y + 0.10, w - 0.12, 0.36, place,
                        size=place_size, bold=True, color=CHALK,
                        align=PP_ALIGN.CENTER))
    made.append(textbox(sl, x + 0.06, y + 0.50, w - 0.12, 0.56, temp,
                        size=temp_size, bold=True, color=BLACK,
                        align=PP_ALIGN.CENTER))
    if note:
        made.append(textbox(sl, x + 0.06, y + h - 0.40, w - 0.12, 0.34, note,
                            size=13, color=CHALK, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# The "what is one space worth?" working, shown as three written steps
# --------------------------------------------------------------------------------------

def space_working(major, spaces, unit="degrees"):
    """The three written lines that value one small space on a scale.

    Returns the strings, not shapes - the caller draws each one inside its own
    `capture` so that each line gets its own click.
    """
    value = major / float(spaces)
    text = _fmt(value, 0 if abs(value - round(value)) < 1e-9 else 1)
    return [
        "The gap between two numbers is %d %s." % (major, unit),
        "There are %d small spaces in that gap." % spaces,
        "%d divided by %d = %s, so one space is %s %s."
        % (major, spaces, text, text, unit),
    ]


def steps_strip(sl, x, y, w, steps, size=15, h=0.46, gap=0.10, colour=None):
    """First / Next / Then, one chip per step, stacked down the panel."""
    made = []
    for i, text in enumerate(steps):
        ty = y + i * (h + gap)
        chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, ty, 0.86, h)
        chip.fill.solid()
        chip.fill.fore_color.rgb = colour or BLUE
        chip.line.fill.background()
        made.append(chip)
        made.append(textbox(sl, x, ty, 0.86, h, ["First", "Next", "Then",
                                                 "Last"][min(i, 3)],
                            size=13, bold=True, color=WHITE,
                            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
        made.append(textbox(sl, x + 0.98, ty, w - 0.98, h, text, size=size,
                            color=BLACK, anchor=MSO_ANCHOR.MIDDLE))
    return made
