"""
Written-algorithm visuals for the Week 6 CATCH deck (python-pptx, 13.333 x 7.5).

The column set-out is the spine of this unit, so it is drawn in pieces - headers,
each digit row, each renamed digit, each answer digit - and every piece is returned
so the caller can hand it to its own click in `click_reveal`.

Renaming language only: 1 hundred becomes 10 tens, 1 ten becomes 10 ones. Never
"carry". The strip between the H/T/O headers and the top number is where every
renamed digit is written, which is where a child writes it on paper.

The generic banners (answer / rule / misconception / option card) already exist in
_frac_vis.py and are not fraction-specific, so they are re-exported here rather than
copied.
"""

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
# Column set-out metrics
# --------------------------------------------------------------------------------------

COL_W = 1.05
HEAD_H = 0.52
GAP_H = 0.62      # the strip where renamed digits are written (two levels)
ROW_H = 0.72
RULE_DROP = 0.06
DIGIT_PT = 34
HEAD_PT = 20


def frame_h(scale=1.0):
    return (HEAD_H + GAP_H + 2 * ROW_H + RULE_DROP + ROW_H) * scale


def frame_w(headers, scale=1.0):
    return len(headers) * COL_W * scale


def row_y(y, row, scale=1.0):
    """Top of digit row 0 (the first number), 1 (the second) or 2 (the rule)."""
    return y + (HEAD_H + GAP_H + row * ROW_H) * scale


def rule_y(y, scale=1.0):
    return row_y(y, 2, scale) + RULE_DROP * scale


def alg_frame(sl, x, y, headers, top, bottom, op, scale=1.0):
    """H/T/O headers, the two numbers, the operator and the rule underneath.

    top / bottom are lists of single-character strings, one per column.
    """
    col, head_h, row_h = COL_W * scale, HEAD_H * scale, ROW_H * scale
    made = []
    for i, head in enumerate(headers):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * col, y, col, head_h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = BLUE
        cell.line.color.rgb = WHITE
        cell.line.width = Pt(1.0)
        tf = cell.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = 0
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = head
        run.font.size = Pt(HEAD_PT * scale)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        made.append(cell)

    for row, digits in enumerate((top, bottom)):
        ry = row_y(y, row, scale)
        for i, digit in enumerate(digits):
            made.append(textbox(sl, x + i * col, ry, col, row_h, digit,
                                size=DIGIT_PT * scale, color=BLACK,
                                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))

    made.append(textbox(sl, x - 0.70 * scale, row_y(y, 1, scale), 0.60 * scale, row_h,
                        op, size=DIGIT_PT * scale, bold=True, color=BLACK,
                        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))

    ry = rule_y(y, scale)
    line = sl.shapes.add_connector(1, Inches(x - 0.70 * scale), Inches(ry),
                                   Inches(x + len(headers) * col), Inches(ry))
    line.line.color.rgb = BLACK
    line.line.width = Pt(2.5 * scale)
    made.append(line)
    return made


def alg_answer(sl, x, y, index, digit, color=GREEN, scale=1.0):
    """One digit written under the rule."""
    return textbox(sl, x + index * COL_W * scale, rule_y(y, scale) + 0.08 * scale,
                   COL_W * scale, ROW_H * scale, digit, size=DIGIT_PT * scale,
                   bold=True, color=color, align=PP_ALIGN.CENTER,
                   anchor=MSO_ANCHOR.MIDDLE)


LEVEL_H = 0.30


def above_y(y, level=0, scale=1.0):
    """Level 0 sits just above the top number; level 1 is the second rename."""
    drop = GAP_H - LEVEL_H * (level + 1)
    return y + (HEAD_H + drop) * scale


def alg_above(sl, x, y, index, text, color=RED, scale=1.0, size=None, level=0):
    """A renamed digit written in the strip above the first number.

    A column that is renamed twice writes the first value at level 0 and the
    second, larger value at level 1, exactly as a child stacks them on paper.
    """
    return textbox(sl, x + index * COL_W * scale, above_y(y, level, scale),
                   COL_W * scale, LEVEL_H * scale, text,
                   size=(size or 19) * scale, bold=True, color=color,
                   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def alg_above_strike(sl, x, y, index, level=0, color=RED, scale=1.0):
    """Cross out an annotation that has itself been renamed again."""
    ay = above_y(y, level, scale)
    col = COL_W * scale
    line = sl.shapes.add_connector(
        1, Inches(x + index * col + 0.30 * scale), Inches(ay + 0.22 * scale),
        Inches(x + (index + 1) * col - 0.30 * scale), Inches(ay + 0.08 * scale))
    line.line.color.rgb = color
    line.line.width = Pt(2.0 * scale)
    return line


def alg_strike(sl, x, y, index, row=0, color=RED, scale=1.0):
    """The line through a digit that has been renamed down (subtraction)."""
    ry = row_y(y, row, scale)
    col, row_h = COL_W * scale, ROW_H * scale
    line = sl.shapes.add_connector(
        1, Inches(x + index * col + 0.22 * scale), Inches(ry + 0.16 * scale),
        Inches(x + (index + 1) * col - 0.22 * scale),
        Inches(ry + row_h - 0.16 * scale))
    line.line.color.rgb = color
    line.line.width = Pt(2.5 * scale)
    return line


def alg_column_ring(sl, x, y, index, color=ORANGE, scale=1.0):
    """A ring around one whole column, for 'look at the ones'."""
    col = COL_W * scale
    ring = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + index * col + 0.03,
                     y + (HEAD_H + 0.02) * scale, col - 0.06,
                     (GAP_H + 2 * ROW_H + RULE_DROP + ROW_H) * scale)
    ring.fill.background()
    ring.line.color.rgb = color
    ring.line.width = Pt(2.5)
    return ring


def alg_set_out(sl, x, y, headers, top, bottom, op, answer=None, above=None,
                strikes=(), scale=1.0, answer_color=GREEN):
    """A complete static set-out - used in vocab cards and worked-example panels."""
    made = list(alg_frame(sl, x, y, headers, top, bottom, op, scale=scale))
    for index, text in (above or {}).items():
        level, value = text if isinstance(text, tuple) else (0, text)
        made.append(alg_above(sl, x, y, index, value, scale=scale, level=level))
    for index in strikes:
        made.append(alg_strike(sl, x, y, index, scale=scale))
    for index, digit in enumerate(answer or []):
        if digit:
            made.append(alg_answer(sl, x, y, index, digit, color=answer_color,
                                   scale=scale))
    return made


# --------------------------------------------------------------------------------------
# Base ten blocks
# --------------------------------------------------------------------------------------

CUBE = 0.30


def ones_blocks(sl, x, y, count, per_row=10, cell=CUBE, fill=ORANGE, gap=0.04):
    """`count` unit cubes, laid out in rows of `per_row`."""
    made = []
    for i in range(count):
        cx = x + (i % per_row) * (cell + gap)
        cy = y + (i // per_row) * (cell + gap)
        cube = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, cy, cell, cell)
        cube.fill.solid()
        cube.fill.fore_color.rgb = fill
        cube.line.color.rgb = WHITE
        cube.line.width = Pt(1.0)
        made.append(cube)
    return made


def ones_width(count, per_row=10, cell=CUBE, gap=0.04):
    return min(count, per_row) * (cell + gap) - gap


def ten_rod(sl, x, y, cell=CUBE, fill=BLUE, gap=0.0):
    """One rod of ten, drawn as ten joined segments so the ten-ness is visible."""
    made = []
    for i in range(10):
        seg = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * cell, y, cell, cell)
        seg.fill.solid()
        seg.fill.fore_color.rgb = fill
        seg.line.color.rgb = WHITE
        seg.line.width = Pt(1.0)
        made.append(seg)
    outline = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, cell * 10, cell)
    outline.fill.background()
    outline.line.color.rgb = BLACK
    outline.line.width = Pt(2.0)
    made.append(outline)
    return made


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
        made.append(textbox(sl, x - 0.40, y + h + 0.14, w + 0.80, 0.34, text, size=15,
                            bold=True, color=color, align=PP_ALIGN.CENTER))
    return made


def trade_arrow(sl, x, y, w, text, color=RED, size=16):
    """A right arrow with a caption above it, for '10 ones become 1 ten'."""
    arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, x, y, w, 0.30)
    arrow.fill.solid()
    arrow.fill.fore_color.rgb = color
    arrow.line.fill.background()
    label = textbox(sl, x - 0.20, y - 0.42, w + 0.40, 0.38, text, size=size, bold=True,
                    color=color, align=PP_ALIGN.CENTER)
    return [arrow, label]


# --------------------------------------------------------------------------------------
# Part-part-whole bar model (fact families, checking with the inverse)
# --------------------------------------------------------------------------------------

def whole_bar(sl, x, y, w, value, h=0.62, label=None, fill=CHALK, size=24):
    """The whole of a part-part-whole model."""
    bar = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = fill
    bar.line.color.rgb = BLACK
    bar.line.width = Pt(1.25)
    made = [bar, textbox(sl, x, y, w, h, str(value), size=size, bold=True, color=WHITE,
                         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)]
    if label:
        made.append(textbox(sl, x - 1.95, y, 1.80, h, label, size=17, bold=True,
                            color=CHALK, align=PP_ALIGN.RIGHT,
                            anchor=MSO_ANCHOR.MIDDLE))
    return made


def part_bars(sl, x, y, w, part_a, part_b, h=0.62, a_text=None, b_text=None,
              a_label=None, b_label=None, size=24, fills=(ORANGE, BLUE)):
    """The two parts, drawn in proportion. a_text / b_text override the labels."""
    total = float(part_a) + float(part_b)
    a_w = w * (float(part_a) / total) if total else w / 2.0
    made = []
    for bx, bw, value, fill in ((x, a_w, a_text or part_a, fills[0]),
                                (x + a_w, w - a_w, b_text or part_b, fills[1])):
        part = add_shape(sl, MSO_SHAPE.RECTANGLE, bx, y, bw, h)
        part.fill.solid()
        part.fill.fore_color.rgb = fill
        part.line.color.rgb = BLACK
        part.line.width = Pt(1.25)
        made.append(part)
        made.append(textbox(sl, bx, y, bw, h, str(value), size=size, bold=True,
                            color=WHITE, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
    for bx, bw, label in ((x, a_w, a_label), (x + a_w, w - a_w, b_label)):
        if label:
            made.append(textbox(sl, bx, y + h + 0.06, bw, 0.34, label, size=15,
                                bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def bar_model(sl, x, y, w, whole, part_a, part_b, h=0.62, gap=0.16,
              whole_label=None, a_label=None, b_label=None, size=24):
    """Whole bar above, two proportional part bars below. Returns the shapes."""
    made = whole_bar(sl, x, y, w, whole, h=h, label=whole_label, size=size)
    made += part_bars(sl, x, y + h + gap, w, part_a, part_b, h=h, a_label=a_label,
                      b_label=b_label, size=size)
    return made


def fact_list(sl, x, y, w, facts, size=21, color=BLACK, gap=0.44):
    """The four facts of a family, one per line."""
    return [textbox(sl, x, y + i * gap, w, gap, fact, size=size, bold=True,
                    color=color) for i, fact in enumerate(facts)]


# --------------------------------------------------------------------------------------
# Rounding number line
# --------------------------------------------------------------------------------------

def round_line(sl, x, y, w, low, high, value, note=None, label_size=18):
    """A short line from `low` to `high` with `value` marked, for rounding."""
    made = []
    axis = sl.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y))
    axis.line.color.rgb = CHALK
    axis.line.width = Pt(2.5)
    made.append(axis)

    span = float(high) - float(low)
    mid = (float(low) + float(high)) / 2.0
    for stop, bold_it in ((low, True), (mid, False), (high, True)):
        tx = x + w * (float(stop) - float(low)) / span
        tick = sl.shapes.add_connector(1, Inches(tx), Inches(y - 0.16),
                                       Inches(tx), Inches(y + 0.16))
        tick.line.color.rgb = CHALK
        tick.line.width = Pt(2.5 if bold_it else 1.25)
        made.append(tick)
        made.append(textbox(sl, tx - 0.70, y + 0.22, 1.40, 0.40,
                            str(int(stop)) if float(stop) == int(stop) else str(stop),
                            size=label_size if bold_it else label_size - 3,
                            bold=bold_it, color=BLACK if bold_it else CHALK,
                            align=PP_ALIGN.CENTER))

    vx = x + w * (float(value) - float(low)) / span
    dot = add_shape(sl, MSO_SHAPE.OVAL, vx - 0.11, y - 0.11, 0.22, 0.22)
    dot.fill.solid()
    dot.fill.fore_color.rgb = RED
    dot.line.fill.background()
    made.append(dot)
    made.append(textbox(sl, vx - 0.80, y - 0.68, 1.60, 0.40, str(value), size=20,
                        bold=True, color=RED, align=PP_ALIGN.CENTER))

    if note:
        made.append(textbox(sl, x, y + 0.76, w, 0.40, note, size=17, bold=True,
                            color=ORANGE, align=PP_ALIGN.CENTER))
    return made


def estimate_row(sl, x, y, w, pairs, arrow="rounds to", size=26, h=0.70, gap=0.16,
                 box_w=1.55):
    """`386  ->  400` rows, one per pair, for the estimate-first step."""
    made = []
    for i, (raw, rounded) in enumerate(pairs):
        ry = y + i * (h + gap)
        made.append(numbox(sl, x, ry, raw, w=box_w, h=h, size=size))
        made.append(textbox(sl, x + box_w + 0.15, ry, 1.90, h, arrow, size=15,
                            bold=True, color=RED, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
        made.append(numbox(sl, x + box_w + 2.15, ry, rounded, w=box_w, h=h, size=size,
                           color=RED, line=RED))
    return made


def check_row(sl, x, y, w, text, ok=True, size=21):
    """A tick / cross row for the two checks in Session 5."""
    made = []
    band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, 0.62)
    band.fill.solid()
    band.fill.fore_color.rgb = PALE_GREEN if ok else PALE_RED
    band.line.color.rgb = GREEN if ok else RED
    band.line.width = Pt(1.5)
    made.append(band)
    made.append(textbox(sl, x + 0.16, y, w - 0.90, 0.62, text, size=size, bold=True,
                        color=GREEN if ok else RED, anchor=MSO_ANCHOR.MIDDLE))
    made.append(textbox(sl, x + w - 0.72, y, 0.60, 0.62, "OK" if ok else "X", size=22,
                        bold=True, color=GREEN if ok else RED, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE))
    return made
