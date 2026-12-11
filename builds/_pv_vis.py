"""
Place-value visuals for the Term 4 Week 2 CATCH deck (python-pptx, 13.333 x 7.5).

The unit runs from renaming whole numbers, out past 10 000, through odd and even,
and then right of the decimal point - so the spine of the module is one thing
drawn four ways: a place-value chart, base-ten blocks, a partition row and a
number line, each of which can be built across clicks.

Everything returns the shapes it drew (or a dict of named groups) so a caller can
hand each piece to its own click in `click_reveal`.

The generic banners (panel / answer / rule / misconception / option card) already
exist in _frac_vis.py and are not fraction-specific, so they are re-exported here
rather than copied, exactly as _w6as_vis.py and _ang_vis.py do.
"""

import math

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, FONT, GREEN, LIGHTBLUE, ORANGE, RED, WHITE,
    add_shape, numbox, textbox,
)
from _frac_vis import (  # noqa: F401  (generic, re-exported for the session modules)
    GREY, PALE_GREEN, PALE_RED, answer_banner, misconception, option_card, panel,
    rule_banner,
)

# --------------------------------------------------------------------------------------
# Palette
# --------------------------------------------------------------------------------------

PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
PURPLE = RGBColor(0x7A, 0x4E, 0xA8)
TEAL = RGBColor(0x1B, 0x8A, 0x8F)

# One colour per place, used consistently on charts, blocks and partition cards so
# a student can track a value from one representation to the next.
PLACE_COLOUR = {
    "TTh": RGBColor(0x4A, 0x37, 0x7A),
    "Th": PURPLE,
    "H": RGBColor(0x1F, 0x77, 0xB4),
    "T": RGBColor(0x2E, 0x8B, 0x57),
    "O": ORANGE,
    "t": RGBColor(0xC1, 0x5C, 0x0B),
    "h": RGBColor(0x8A, 0x3F, 0x0B),
    "th": RGBColor(0x5E, 0x2B, 0x08),
}

PLACE_NAME = {
    "TTh": "tens of thousands", "Th": "thousands", "H": "hundreds",
    "T": "tens", "O": "ones", "t": "tenths", "h": "hundredths",
    "th": "thousandths",
}


def place_colour(head):
    return PLACE_COLOUR.get(head, CHALK)


# --------------------------------------------------------------------------------------
# Place-value chart
# --------------------------------------------------------------------------------------

COL_W = 1.00
POINT_W = 0.32
HEAD_H = 0.50
ROW_H = 0.82


def chart_widths(headers, col_w=COL_W, point_w=POINT_W):
    return [point_w if h == "." else col_w for h in headers]


def chart_w(headers, col_w=COL_W, point_w=POINT_W):
    return sum(chart_widths(headers, col_w, point_w))


def chart_x(x, headers, index, col_w=COL_W, point_w=POINT_W):
    """Left edge of column `index`."""
    return x + sum(chart_widths(headers, col_w, point_w)[:index])


def pv_chart(sl, x, y, headers, rows=1, values=None, col_w=COL_W, head_h=HEAD_H,
             row_h=ROW_H, size=32, head_size=19, colour_heads=True,
             row_colors=None, fill=WHITE):
    """A place-value chart. `headers` may contain "." for the decimal point column.

    `values` is a list of rows, each a list of strings the same length as
    `headers` (use "" for an empty cell, and "." lines up under the point).
    Returns dict(heads, cells) where `cells` is a list of rows of shapes, so the
    headings and each row can take their own click.
    """
    parts = {"heads": [], "cells": []}
    widths = chart_widths(headers, col_w)

    cx = x
    for index, head in enumerate(headers):
        w = widths[index]
        if head == ".":
            cx += w
            continue
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, y, w, head_h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = place_colour(head) if colour_heads else BLUE
        cell.line.color.rgb = WHITE
        cell.line.width = Pt(1.0)
        tf = cell.text_frame
        tf.word_wrap = False
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = 0
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = head
        run.font.size = Pt(head_size)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        parts["heads"].append(cell)
        cx += w

    row_colors = row_colors or [BLACK] * rows
    for r in range(rows):
        made = []
        ry = y + head_h + r * row_h
        cx = x
        for index, head in enumerate(headers):
            w = widths[index]
            text = ""
            if values and r < len(values) and index < len(values[r]):
                text = values[r][index]
            if head == ".":
                if text:
                    made.append(textbox(sl, cx, ry, w, row_h, text, size=size,
                                        bold=True, color=row_colors[r],
                                        align=PP_ALIGN.CENTER,
                                        anchor=MSO_ANCHOR.MIDDLE))
                cx += w
                continue
            made.append(numbox(sl, cx, ry, text, w=w, h=row_h, size=size,
                               color=row_colors[r], line_w=1.25, fill=fill))
            cx += w
        parts["cells"].append(made)
    return parts


def chart_shapes(parts):
    """Flatten a pv_chart dict into one list of shapes."""
    return parts["heads"] + [s for row in parts["cells"] for s in row]


def group_shapes(parts):
    """Flatten a block_group dict into one list of shapes (its `width` entry is
    a number, not shapes, so it is skipped)."""
    return [s for key, group in parts.items() if isinstance(group, list)
            for s in group]


def chart_fill(sl, x, y, headers, row, index, text, col_w=COL_W, head_h=HEAD_H,
               row_h=ROW_H, size=32, color=GREEN):
    """Write into one cell of an existing chart, for a click-revealed answer."""
    widths = chart_widths(headers, col_w)
    return numbox(sl, chart_x(x, headers, index, col_w), y + head_h + row * row_h,
                  text, w=widths[index], h=row_h, size=size, color=color,
                  line=color, line_w=1.5)


def chart_ring(sl, x, y, headers, index, rows=1, col_w=COL_W, head_h=HEAD_H,
               row_h=ROW_H, color=RED):
    """A ring around one whole column of a chart."""
    widths = chart_widths(headers, col_w)
    ring = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE,
                     chart_x(x, headers, index, col_w) - 0.04, y - 0.04,
                     widths[index] + 0.08, head_h + rows * row_h + 0.08)
    ring.fill.background()
    ring.line.color.rgb = color
    ring.line.width = Pt(2.5)
    return ring


def rename_arrow(sl, x, y, w, text, direction="left", color=RED, size=15,
                 h=0.30):
    """A curved-feel arrow between two places, captioned with the rename."""
    shape = (MSO_SHAPE.LEFT_ARROW if direction == "left"
             else MSO_SHAPE.RIGHT_ARROW)
    arrow = add_shape(sl, shape, x, y, w, h)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = color
    arrow.line.fill.background()
    caption = textbox(sl, x - 0.55, y + h + 0.04, w + 1.10, 0.34, text,
                      size=size, bold=True, color=color, align=PP_ALIGN.CENTER)
    return [arrow, caption]


# --------------------------------------------------------------------------------------
# Base ten blocks
# --------------------------------------------------------------------------------------

CELL = 0.115


def _block_cell(sl, x, y, cell, fill, edge=WHITE, line_w=0.75):
    box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, cell, cell)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.color.rgb = edge
    box.line.width = Pt(line_w)
    return box


def ones_block(sl, x, y, cell=CELL, fill=None):
    """A single unit cube."""
    return [_block_cell(sl, x, y, cell, fill or PLACE_COLOUR["O"], edge=CHALK,
                        line_w=1.0)]


def ten_block(sl, x, y, cell=CELL, fill=None, horizontal=False):
    """A rod of ten, drawn as ten joined segments so the ten-ness is visible."""
    made = []
    for i in range(10):
        bx = x + (i * cell if horizontal else 0)
        by = y + (0 if horizontal else i * cell)
        made.append(_block_cell(sl, bx, by, cell, fill or PLACE_COLOUR["T"]))
    outline = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y,
                        cell * 10 if horizontal else cell,
                        cell if horizontal else cell * 10)
    outline.fill.background()
    outline.line.color.rgb = CHALK
    outline.line.width = Pt(1.25)
    made.append(outline)
    return made


def hundred_block(sl, x, y, cell=CELL, fill=None):
    """A flat of one hundred: a ten by ten grid."""
    made = []
    for r in range(10):
        for c in range(10):
            made.append(_block_cell(sl, x + c * cell, y + r * cell, cell,
                                    fill or PLACE_COLOUR["H"]))
    outline = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, cell * 10, cell * 10)
    outline.fill.background()
    outline.line.color.rgb = CHALK
    outline.line.width = Pt(1.5)
    made.append(outline)
    return made


def thousand_block(sl, x, y, cell=CELL, fill=None):
    """A cube of one thousand, drawn as a flat with a depth edge."""
    depth = cell * 2.4
    colour = fill or PLACE_COLOUR["Th"]
    made = []
    top = add_shape(sl, MSO_SHAPE.PARALLELOGRAM, x, y, cell * 10, depth)
    top.fill.solid()
    top.fill.fore_color.rgb = colour
    top.line.color.rgb = CHALK
    top.line.width = Pt(1.0)
    made.append(top)
    side = add_shape(sl, MSO_SHAPE.RECTANGLE, x + cell * 10 - depth * 0.55,
                     y + depth * 0.55, depth * 0.55, cell * 10)
    side.fill.solid()
    side.fill.fore_color.rgb = colour
    side.line.color.rgb = CHALK
    side.line.width = Pt(1.0)
    made.append(side)
    made += hundred_block(sl, x, y + depth * 0.55, cell, fill=colour)
    return made


def block_group(sl, x, y, counts, cell=CELL, gap=0.22, label=True,
                label_size=14, per_row=None):
    """Blocks for a number: counts is a dict like {"Th": 1, "H": 5, "T": 7, "O": 4}.

    Laid out left to right, largest place first. A place with more blocks than
    `per_row` wraps onto another line rather than running off the slide - 24
    hundreds is a normal thing to want to show, and in one row it is over a
    metre wide.
    Returns dict keyed by place so each place can take its own click, plus
    `width` and `height` for the whole group.
    """
    rows_of = {"Th": 3, "H": 5, "T": 10, "O": 5}
    if per_row:
        rows_of = dict(rows_of, **per_row)

    parts = {}
    cx = x
    tallest = 0.0
    for head in ("Th", "H", "T", "O"):
        n = counts.get(head, 0)
        if not n:
            continue
        made = []
        wrap = max(1, rows_of[head])
        if head == "Th":
            step_x, step_y = cell * 10 + 0.16, cell * 12.4 + 0.16
            for i in range(n):
                made += thousand_block(sl, cx + (i % wrap) * step_x,
                                       y + (i // wrap) * step_y, cell)
            top_pad = 0.0
        elif head == "H":
            step_x, step_y = cell * 10 + 0.10, cell * 10 + 0.12
            for i in range(n):
                made += hundred_block(sl, cx + (i % wrap) * step_x,
                                      y + cell * 2.4 + (i // wrap) * step_y,
                                      cell)
            top_pad = cell * 2.4
        elif head == "T":
            step_x, step_y = cell + 0.07, cell * 10 + 0.12
            for i in range(n):
                made += ten_block(sl, cx + (i % wrap) * step_x,
                                  y + cell * 2.4 + (i // wrap) * step_y, cell)
            top_pad = cell * 2.4
        else:
            step_x = step_y = cell + 0.05
            for i in range(n):
                made += ones_block(sl, cx + (i % wrap) * step_x,
                                   y + cell * 2.4 + (i // wrap) * step_y, cell)
            top_pad = cell * 2.4

        used = min(n, wrap)
        width = used * step_x - (step_x - (cell * 10 if head in ("Th", "H")
                                          else cell))
        lines = -(-n // wrap)
        height = top_pad + lines * step_y
        tallest = max(tallest, height)

        if label:
            made.append(textbox(sl, cx - 0.20, y + height + 0.08,
                                width + 0.40, 0.34,
                                "%d %s" % (n, PLACE_NAME[head][:-1]
                                           if n == 1 else PLACE_NAME[head]),
                                size=label_size, bold=True,
                                color=place_colour(head),
                                align=PP_ALIGN.CENTER))
        parts[head] = made
        cx += width + gap
    parts["width"] = cx - gap - x
    parts["height"] = tallest
    return parts


def block_ring(sl, x, y, w, h, text=None, color=RED):
    """A ring around a group of blocks, with an optional caption underneath."""
    made = []
    ring = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x - 0.07, y - 0.07,
                     w + 0.14, h + 0.14)
    ring.fill.background()
    ring.line.color.rgb = color
    ring.line.width = Pt(2.5)
    made.append(ring)
    if text:
        made.append(textbox(sl, x - 0.50, y + h + 0.16, w + 1.00, 0.34, text,
                            size=15, bold=True, color=color,
                            align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Numerals, partitioning and expanders
# --------------------------------------------------------------------------------------

def numeral(sl, x, y, digits, size=54, gap=0.06, colours=True, headers=None,
            group_gap=0.20):
    """A numeral drawn digit by digit, optionally coloured by place.

    `headers` names each digit's place (["Th","H","T","O"]) so the digits can be
    coloured and, where a thousands group ends, spaced the way the convention
    asks for (425 000, not 425000).
    Returns dict(digits=[...], labels=[...]).
    """
    parts = {"digits": [], "labels": [], "xs": []}
    # Arial advances a digit at about 0.55 em; a little over that leaves the
    # numeral airy without opening gaps inside a thousands group.
    width = size * 0.0145
    parts["digit_w"] = width
    cx = x
    n = len(digits)
    # The convention only asks for a space from five digits up: 4736, but
    # 54 736. Grouping a four-digit number would put a gap after its first digit.
    grouped = headers is not None and n >= 5
    for i, digit in enumerate(digits):
        head = headers[i] if headers else None
        colour = place_colour(head) if (colours and head) else BLACK
        parts["xs"].append(cx)
        parts["digits"].append(
            textbox(sl, cx, y, width, size * 0.020, str(digit), size=size,
                    bold=True, color=colour, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE, wrap=False))
        if head:
            parts["labels"].append(
                textbox(sl, cx - 0.30, y + size * 0.020 + 0.04, width + 0.60,
                        0.32, head, size=15, bold=True, color=colour,
                        align=PP_ALIGN.CENTER, wrap=False))
        cx += width + gap
        # A space every three digits from the right, as the naming convention asks.
        if grouped and (n - 1 - i) % 3 == 0 and i < n - 1:
            cx += group_gap
    parts["width"] = cx - gap - x
    return parts


def expander(sl, x, y, parts_list, size=26, box_w=1.30, box_h=0.76, gap=0.42,
             colours=None):
    """500 + 40 + 3 style expansion, one card per place."""
    made = []
    cx = x
    for i, value in enumerate(parts_list):
        if i:
            made.append(textbox(sl, cx, y, gap, box_h, "+", size=size, bold=True,
                                color=CHALK, align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE))
            cx += gap
        colour = colours[i] if colours else BLACK
        made.append(numbox(sl, cx, y, value, w=box_w, h=box_h, size=size,
                           color=colour, line=colour, line_w=1.25))
        cx += box_w
    return made


def rename_row(sl, x, y, pairs, size=22, box_w=2.35, box_h=0.66, gap=0.16,
               tint=PALE_BLUE, edge=BLUE):
    """Rows of "24 tens and 5 ones" style renamings, one per line."""
    made = []
    for i, text in enumerate(pairs):
        ry = y + i * (box_h + gap)
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, ry, box_w, box_h)
        band.fill.solid()
        band.fill.fore_color.rgb = tint
        band.line.color.rgb = edge
        band.line.width = Pt(1.25)
        made.append(band)
        made.append(textbox(sl, x, ry, box_w, box_h, text, size=size, bold=True,
                            color=CHALK, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
    return made


def word_card(sl, x, y, w, text, size=22, h=0.72, colour=TEAL):
    """The number written in words, e.g. four hundred and twenty-five thousand."""
    band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    band.fill.solid()
    band.fill.fore_color.rgb = PALE_BLUE
    band.line.color.rgb = colour
    band.line.width = Pt(1.25)
    label = textbox(sl, x + 0.10, y, w - 0.20, h, text, size=size, bold=True,
                    color=colour, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return [band, label]


# --------------------------------------------------------------------------------------
# Number lines
# --------------------------------------------------------------------------------------

def _line(sl, x1, y1, x2, y2, color=CHALK, width=2.5):
    conn = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2),
                                   Inches(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width)
    return conn


def _fmt(value, decimals=0):
    if decimals:
        return ("%." + str(decimals) + "f") % value
    return "%d" % int(round(value))


def number_line(sl, x, y, w, lo, hi, step, labels=None, decimals=0,
                label_size=16, minor=0, tick_h=0.20, color=CHALK):
    """A number line from lo to hi with a mark every `step`.

    `labels` may be a list the same length as the marks, with None for a mark
    that is deliberately left blank for students to fill in - the Level 2
    elaboration about missing numbers on a number line.
    Returns dict(axis, marks, blanks) so the answers can be revealed later.
    """
    parts = {"axis": [], "marks": [], "blanks": []}
    count = int(round((hi - lo) / float(step)))
    parts["axis"].append(_line(sl, x, y, x + w, y, color=color, width=3.0))

    for i in range(count + 1):
        value = lo + i * step
        tx = x + (value - lo) / float(hi - lo) * w
        parts["axis"].append(_line(sl, tx, y - tick_h / 2.0, tx, y + tick_h / 2.0,
                                   color=color, width=3.0))
        text = _fmt(value, decimals)
        if labels is not None and i < len(labels):
            text = labels[i]
        if text is None:
            box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, tx - 0.46,
                            y + 0.18, 0.92, 0.42)
            box.fill.solid()
            box.fill.fore_color.rgb = WHITE
            box.line.color.rgb = RED
            box.line.width = Pt(1.5)
            parts["blanks"].append((tx, box))
            parts["marks"].append(box)
        else:
            parts["marks"].append(
                textbox(sl, tx - 0.62, y + 0.18, 1.24, 0.40, text,
                        size=label_size, bold=True, color=BLACK,
                        align=PP_ALIGN.CENTER, wrap=False))

    if minor and minor > 1:
        for i in range(count):
            base = lo + i * step
            for j in range(1, minor):
                value = base + step * j / float(minor)
                tx = x + (value - lo) / float(hi - lo) * w
                parts["axis"].append(_line(sl, tx, y - tick_h / 4.0, tx,
                                           y + tick_h / 4.0, color=GREY,
                                           width=1.5))
    return parts


def line_x(x, w, lo, hi, value):
    return x + (value - lo) / float(hi - lo) * w


def line_fill(sl, x, w, y, lo, hi, value, text, decimals=0, color=GREEN,
              size=17):
    """Write a blank number-line label in, for a click-revealed answer."""
    tx = line_x(x, w, lo, hi, value)
    return textbox(sl, tx - 0.62, y + 0.22, 1.24, 0.36, text, size=size,
                   bold=True, color=color, align=PP_ALIGN.CENTER, wrap=False)


def line_pointer(sl, x, w, y, lo, hi, value, label=None, color=RED):
    """A marker above a number line at `value`."""
    made = []
    tx = line_x(x, w, lo, hi, value)
    arrow = add_shape(sl, MSO_SHAPE.DOWN_ARROW, tx - 0.13, y - 0.78, 0.26, 0.56)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = color
    arrow.line.fill.background()
    made.append(arrow)
    if label:
        made.append(textbox(sl, tx - 1.00, y - 1.16, 2.00, 0.38, label, size=17,
                            bold=True, color=color, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Odd and even
# --------------------------------------------------------------------------------------

def pair_dots(sl, x, y, n, dot=0.26, gap=0.09, per_row=6, colour=None,
              odd_colour=None):
    """`n` counters paired into twos, so a leftover is impossible to miss.

    Pairs are drawn as two touching dots inside a rounded capsule; an unpaired
    counter is drawn in red on its own. Returns dict(pairs, leftover).
    """
    parts = {"pairs": [], "leftover": []}
    colour = colour or PLACE_COLOUR["T"]
    odd_colour = odd_colour or RED
    pairs = n // 2
    capsule_w = dot * 2 + gap * 2
    for i in range(pairs):
        cx = x + (i % per_row) * (capsule_w + gap)
        cy = y + (i // per_row) * (dot + gap * 3)
        made = []
        shell = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, capsule_w,
                          dot + gap)
        shell.fill.background()
        shell.line.color.rgb = colour
        shell.line.width = Pt(1.25)
        made.append(shell)
        for k in range(2):
            d = add_shape(sl, MSO_SHAPE.OVAL, cx + gap * 0.5 + k * (dot + gap),
                          cy + gap / 2.0, dot, dot)
            d.fill.solid()
            d.fill.fore_color.rgb = colour
            d.line.fill.background()
            made.append(d)
        parts["pairs"].append(made)

    if n % 2:
        i = pairs
        cx = x + (i % per_row) * (capsule_w + gap)
        cy = y + (i // per_row) * (dot + gap * 3)
        shell = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, cx, cy, capsule_w,
                          dot + gap)
        shell.fill.background()
        shell.line.color.rgb = odd_colour
        shell.line.width = Pt(1.5)
        d = add_shape(sl, MSO_SHAPE.OVAL, cx + gap * 0.5, cy + gap / 2.0, dot,
                      dot)
        d.fill.solid()
        d.fill.fore_color.rgb = odd_colour
        d.line.fill.background()
        parts["leftover"] = [shell, d]
    return parts


def odd_even_card(sl, x, y, w, h, number, is_even, dot=None, per_row=None,
                  title=None):
    """A bordered card: the number, its counters paired up, and the verdict.

    The counters are sized and wrapped to the card rather than the other way
    round, so a card can be as narrow as the layout needs without the pairs
    running out over its border.
    """
    made = [panel(sl, x, y, w, h, fill=PALE_GREEN if is_even else PALE_RED,
                  line=GREEN if is_even else RED, line_w=1.25)]
    made.append(textbox(sl, x, y + 0.08, w, 0.48, title or str(number), size=26,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER))

    usable_w = w - 0.50
    usable_h = h - 1.20
    capsules = -(-number // 2)
    dot = dot or 0.24
    gap = 0.08
    for _ in range(8):
        capsule = dot * 2 + gap * 2
        cols = max(1, int(usable_w // (capsule + gap)))
        rows = -(-capsules // cols)
        if rows * (dot + gap * 3) <= usable_h:
            break
        dot -= 0.02
    per_row = per_row or cols
    parts = pair_dots(sl, x + 0.25, y + 0.66, number, dot=dot, gap=gap,
                      per_row=per_row)
    made += [s for group in parts["pairs"] for s in group] + parts["leftover"]
    made.append(textbox(sl, x, y + h - 0.44, w, 0.38,
                        "EVEN" if is_even else "ODD", size=20, bold=True,
                        color=GREEN if is_even else RED, align=PP_ALIGN.CENTER))
    return made


def digit_strip(sl, x, y, digits, title, colour, w=4.60, h=0.66, size=24):
    """The 0 2 4 6 8 / 1 3 5 7 9 ones-digit reference band."""
    made = []
    band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    band.fill.solid()
    band.fill.fore_color.rgb = PALE_GREEN if colour == GREEN else PALE_RED
    band.line.color.rgb = colour
    band.line.width = Pt(1.5)
    made.append(band)
    made.append(textbox(sl, x + 0.12, y, 1.44, h, title, size=16, bold=True,
                        color=colour, anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    made.append(textbox(sl, x + 1.58, y, w - 1.70, h, "  ".join(digits),
                        size=size, bold=True, color=CHALK,
                        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                        wrap=False))
    return made


def flow_box(sl, x, y, w, h, text, kind="step", size=16):
    """One box of the odd / even decision flow chart."""
    shape = {"step": MSO_SHAPE.ROUNDED_RECTANGLE,
             "decision": MSO_SHAPE.DIAMOND,
             "end": MSO_SHAPE.OVAL}[kind]
    fill = {"step": PALE_BLUE, "decision": RGBColor(0xFF, 0xF2, 0xCC),
            "end": PALE_GREEN}[kind]
    edge = {"step": BLUE, "decision": ORANGE, "end": GREEN}[kind]
    box = add_shape(sl, shape, x, y, w, h)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.color.rgb = edge
    box.line.width = Pt(1.5)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.06)
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = CHALK
    return box


def flow_arrow(sl, x1, y1, x2, y2, label=None, color=CHALK):
    """A connector between two flow-chart boxes, with an optional yes / no."""
    made = [_line(sl, x1, y1, x2, y2, color=color, width=2.0)]
    head = add_shape(sl, MSO_SHAPE.ISOSCELES_TRIANGLE, x2 - 0.09, y2 - 0.16,
                     0.18, 0.18)
    head.fill.solid()
    head.fill.fore_color.rgb = color
    head.line.fill.background()
    head.rotation = 180 if y2 > y1 else (90 if x2 > x1 else 270)
    made.append(head)
    if label:
        # Sit the yes / no beside a vertical arrow and above a horizontal one,
        # so it never lands inside the box the arrow points at.
        if abs(x2 - x1) < 0.05:
            lx, ly, align = x2 + 0.10, (y1 + y2) / 2.0 - 0.16, PP_ALIGN.LEFT
        else:
            lx, ly, align = (x1 + x2) / 2.0 - 0.42, y1 - 0.40, PP_ALIGN.CENTER
        made.append(textbox(sl, lx, ly, 0.84, 0.32, label, size=14, bold=True,
                            color=color, align=align, wrap=False))
    return made


# --------------------------------------------------------------------------------------
# Decimals
# --------------------------------------------------------------------------------------

def tenths_bar(sl, x, y, w, h, shaded, fill=None, label=None, edge=CHALK,
               label_size=15):
    """A whole bar cut into ten equal pieces, with `shaded` of them filled."""
    made = []
    part = w / 10.0
    colour = fill or PLACE_COLOUR["t"]
    for i in range(10):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * part, y, part, h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = colour if i < shaded else WHITE
        cell.line.color.rgb = edge
        cell.line.width = Pt(1.25)
        made.append(cell)
    if label:
        made.append(textbox(sl, x, y + h + 0.08, w, 0.36, label, size=label_size,
                            bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def hundredths_grid(sl, x, y, size, shaded_tenths=0, shaded_hundredths=0,
                    label=None, tenth_fill=None, hundredth_fill=None,
                    label_size=15):
    """A ten by ten grid: whole columns are tenths, single cells are hundredths."""
    made = []
    cell = size / 10.0
    t_fill = tenth_fill or PLACE_COLOUR["t"]
    h_fill = hundredth_fill or PLACE_COLOUR["h"]
    filled = 0
    for c in range(10):
        for r in range(10):
            box = add_shape(sl, MSO_SHAPE.RECTANGLE, x + c * cell, y + r * cell,
                            cell, cell)
            if c < shaded_tenths:
                colour = t_fill
            elif filled < shaded_hundredths and c == shaded_tenths:
                colour = h_fill
                filled += 1
            else:
                colour = WHITE
            box.fill.solid()
            box.fill.fore_color.rgb = colour
            box.line.color.rgb = GREY
            box.line.width = Pt(0.6)
            made.append(box)
    outline = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, size, size)
    outline.fill.background()
    outline.line.color.rgb = CHALK
    outline.line.width = Pt(1.75)
    made.append(outline)
    if label:
        made.append(textbox(sl, x - 0.40, y + size + 0.08, size + 0.80, 0.36,
                            label, size=label_size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER))
    return made


def money_row(sl, x, y, dollars, cents, size=30, box_w=1.45, box_h=0.76):
    """$2.75 shown as dollars and cents, for the money elaboration."""
    made = [numbox(sl, x, y, "$" + str(dollars), w=box_w, h=box_h, size=size,
                   color=PLACE_COLOUR["O"], line=PLACE_COLOUR["O"], line_w=1.25)]
    made.append(textbox(sl, x + box_w, y, 0.36, box_h, ".", size=size + 6,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE))
    made.append(numbox(sl, x + box_w + 0.36, y, "%02d" % cents, w=box_w, h=box_h,
                       size=size, color=PLACE_COLOUR["h"],
                       line=PLACE_COLOUR["h"], line_w=1.25))
    made.append(textbox(sl, x, y + box_h + 0.06, box_w, 0.34, "dollars",
                        size=14, bold=True, color=PLACE_COLOUR["O"],
                        align=PP_ALIGN.CENTER))
    made.append(textbox(sl, x + box_w + 0.36, y + box_h + 0.06, box_w, 0.34,
                        "cents", size=14, bold=True, color=PLACE_COLOUR["h"],
                        align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Estimation
# --------------------------------------------------------------------------------------

def scatter(sl, x, y, w, h, count, dot=0.13, colour=None, seed=7):
    """A pseudo-random scatter of counters to estimate, laid out from a fixed
    seed so the picture is identical every build."""
    made = []
    colour = colour or PLACE_COLOUR["O"]
    state = seed
    for _ in range(count):
        state = (state * 1103515245 + 12345) % 2147483648
        fx = (state / 2147483648.0)
        state = (state * 1103515245 + 12345) % 2147483648
        fy = (state / 2147483648.0)
        d = add_shape(sl, MSO_SHAPE.OVAL, x + fx * (w - dot),
                      y + fy * (h - dot), dot, dot)
        d.fill.solid()
        d.fill.fore_color.rgb = colour
        d.line.fill.background()
        made.append(d)
    return made


def estimate_frame(sl, x, y, w, h, label=None, colour=BLUE):
    """A dashed sample box laid over a scatter: count this, then multiply."""
    box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    box.fill.background()
    box.line.color.rgb = colour
    box.line.width = Pt(2.0)
    box.line.dash_style = 4
    made = [box]
    if label:
        made.append(textbox(sl, x - 0.30, y + h + 0.04, w + 0.60, 0.34, label,
                            size=14, bold=True, color=colour,
                            align=PP_ALIGN.CENTER))
    return made


def rounding_line(sl, x, y, w, low, high, value, note=None, label_size=18,
                  decimals=0):
    """A short line from `low` to `high` with `value` marked, for rounding and
    for choosing which place to estimate to."""
    made = [_line(sl, x, y, x + w, y, color=CHALK, width=3.0)]
    span = float(high) - float(low)
    mid = (float(low) + float(high)) / 2.0
    for stop, strong in ((low, True), (mid, False), (high, True)):
        tx = x + w * (float(stop) - float(low)) / span
        made.append(_line(sl, tx, y - 0.18, tx, y + 0.18, color=CHALK,
                          width=3.0 if strong else 1.5))
        made.append(textbox(sl, tx - 0.85, y + 0.24, 1.70, 0.40,
                            _fmt(stop, decimals),
                            size=label_size if strong else label_size - 3,
                            bold=strong, color=BLACK if strong else CHALK,
                            align=PP_ALIGN.CENTER))
    vx = x + w * (float(value) - float(low)) / span
    dot = add_shape(sl, MSO_SHAPE.OVAL, vx - 0.11, y - 0.11, 0.22, 0.22)
    dot.fill.solid()
    dot.fill.fore_color.rgb = RED
    dot.line.fill.background()
    made.append(dot)
    made.append(textbox(sl, vx - 0.85, y - 0.72, 1.70, 0.40, _fmt(value, decimals),
                        size=20, bold=True, color=RED, align=PP_ALIGN.CENTER))
    if note:
        made.append(textbox(sl, x, y + 0.80, w, 0.40, note, size=17, bold=True,
                            color=ORANGE, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Comparing and ordering
# --------------------------------------------------------------------------------------

def compare_row(sl, x, y, w, items, h=0.76, size=24, gap=0.52, symbol="<",
                fills=None):
    """`smallest -> largest` ordering strip."""
    made = []
    step = w / float(len(items))
    fills = fills or [PALE_BLUE] * len(items)
    for i, text in enumerate(items):
        cell = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + i * step, y,
                         step - gap, h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = fills[i]
        cell.line.color.rgb = BLUE
        cell.line.width = Pt(1.25)
        made.append(cell)
        made.append(textbox(sl, x + i * step, y, step - gap, h, text, size=size,
                            bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
        if i < len(items) - 1:
            made.append(textbox(sl, x + (i + 1) * step - gap, y, gap, h, symbol,
                                size=size + 4, bold=True, color=RED,
                                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return made


def ring(sl, cx, cy, w, h, color=RED, line_w=2.5):
    band = add_shape(sl, MSO_SHAPE.OVAL, cx - w / 2.0, cy - h / 2.0, w, h)
    band.fill.background()
    band.line.color.rgb = color
    band.line.width = Pt(line_w)
    return band


def object_card(sl, x, y, w, h, label, sub=None, fill=PALE_BLUE, line=BLUE,
                size=16, sub_size=13):
    """A small labelled card for a number or an object in a sorting task."""
    made = [panel(sl, x, y, w, h, fill=fill, line=line, line_w=1.25)]
    made.append(textbox(sl, x + 0.06, y + (0.10 if sub else 0), w - 0.12,
                        h - (0.42 if sub else 0), label, size=size, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE))
    if sub:
        made.append(textbox(sl, x + 0.06, y + h - 0.38, w - 0.12, 0.32, sub,
                            size=sub_size, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def sort_box(sl, x, y, w, h, title, tint=PALE_BLUE, edge=BLUE, title_size=17):
    """An empty sorting bin; the caller drops number cards inside it."""
    made = [panel(sl, x, y, w, h, fill=tint, line=edge, line_w=1.5)]
    head = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, 0.48)
    head.fill.solid()
    head.fill.fore_color.rgb = edge
    head.line.fill.background()
    made.append(head)
    made.append(textbox(sl, x, y, w, 0.48, title, size=title_size, bold=True,
                        color=WHITE, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE))
    return made


def step_line(sl, x, y, w, text, size=18, color=BLACK):
    return textbox(sl, x, y, w, 0.46, text, size=size, color=color)
