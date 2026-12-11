"""
Fraction visuals for the Week 8 CATCH deck (python-pptx, 13.333 x 7.5 canvas).

Everything returns the shapes it drew (or a dict of groups) so a caller can hand
each piece to its own click in `click_reveal`.

Unit-specific, so it lives beside the build script rather than in _catch_lib.py.
"""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, WHITE, RED, GREEN, CHALK, ORANGE, BLUE, LIGHTBLUE, FONT,
    add_shape, textbox,
)

GREY = RGBColor(0x9A, 0x9A, 0x9A)
PURPLE = RGBColor(0x7A, 0x4E, 0xA8)
PALE_GREEN = RGBColor(0xEA, 0xF4, 0xE6)
PALE_RED = RGBColor(0xFB, 0xE9, 0xE6)
BAR_FILL = ORANGE
BAR_FILL_B = BLUE


# --------------------------------------------------------------------------------------
# The fraction glyph itself
# --------------------------------------------------------------------------------------

def frac_w(size=32):
    """Width of a `frac` glyph at this size, for laying out a row."""
    return max(0.62, size * 0.026)


def frac_h(size=32):
    return max(0.92, size * 0.040)


def frac(sl, x, y, num, den, size=32, color=BLACK, w=None, h=None, bold=True):
    """A stacked fraction: numerator over a rule over denominator.

    x, y is the top-left of the glyph box. Returns the shapes drawn.
    """
    w = frac_w(size) if w is None else w
    h = frac_h(size) if h is None else h
    half = h / 2.0
    made = [
        textbox(sl, x, y, w, half, str(num), size=size, bold=bold, color=color,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM, wrap=False),
        textbox(sl, x, y + half + 0.03, w, half, str(den), size=size, bold=bold,
                color=color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.TOP, wrap=False),
    ]
    bar = sl.shapes.add_connector(
        1, Inches(x + w * 0.14), Inches(y + half + 0.02),
        Inches(x + w * 0.86), Inches(y + half + 0.02))
    bar.line.color.rgb = color
    bar.line.width = Pt(max(1.8, size * 0.075))
    made.append(bar)
    return made


def frac_row(sl, x, y, items, size=32, gap=0.24, color=BLACK):
    """Mixed row of glyphs and plain strings: [(1, 2), '+', (1, 4), '=', (3, 4)].

    A tuple may carry a third element for its colour. Returns (shapes, right edge).
    """
    made = []
    cx = x
    fw, fh = frac_w(size), frac_h(size)
    for item in items:
        if isinstance(item, tuple):
            colour = item[2] if len(item) > 2 else color
            made += frac(sl, cx, y, item[0], item[1], size=size, color=colour,
                         w=fw, h=fh)
            cx += fw + gap
        else:
            text = str(item)
            tw = 0.30 + 0.30 * len(text) * (size / 32.0)
            made.append(textbox(sl, cx, y, tw, fh, text, size=size, bold=True,
                                color=color, align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE, wrap=False))
            cx += tw + gap
    return made, cx - gap


def frac_row_w(items, size=32, gap=0.24):
    """Width `frac_row` will occupy, for centring it."""
    total = 0.0
    for item in items:
        total += frac_w(size) if isinstance(item, tuple) else (
            0.30 + 0.30 * len(str(item)) * (size / 32.0))
        total += gap
    return total - gap


# --------------------------------------------------------------------------------------
# Bars and the fraction wall
# --------------------------------------------------------------------------------------

def frac_bar(sl, x, y, w, h, den, shaded, fill=BAR_FILL, label=None,
             label_size=17, label_color=CHALK, label_side="right",
             outline=BLACK, line_w=1.25, part_labels=None):
    """A bar cut into `den` equal parts with the first `shaded` parts filled."""
    made = []
    part = w / float(den)
    for i in range(den):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * part, y, part, h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill if i < shaded else WHITE
        cell.line.color.rgb = outline
        cell.line.width = Pt(line_w)
        made.append(cell)
    if part_labels:
        for i, text in enumerate(part_labels):
            if not text:
                continue
            made.append(textbox(sl, x + i * part, y + h / 2 - 0.15, part, 0.30, text,
                                size=max(9, int(h * 20)), bold=True,
                                color=WHITE if i < shaded else CHALK,
                                align=PP_ALIGN.CENTER, wrap=False))
    if label:
        if label_side == "right":
            made.append(textbox(sl, x + w + 0.14, y + h / 2 - 0.21, 2.20, 0.42, label,
                                size=label_size, bold=True, color=label_color,
                                anchor=MSO_ANCHOR.MIDDLE, wrap=False))
        elif label_side == "left":
            made.append(textbox(sl, x - 2.34, y + h / 2 - 0.21, 2.20, 0.42, label,
                                size=label_size, bold=True, color=label_color,
                                align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE,
                                wrap=False))
        else:
            made.append(textbox(sl, x, y + h + 0.05, w, 0.38, label, size=label_size,
                                bold=True, color=label_color, align=PP_ALIGN.CENTER))
    return made


def frac_wall(sl, x, y, w, rows, row_h=0.56, gap=0.10, label_size=17,
              label_side="left"):
    """Stacked equal-width bars. rows = [(den, shaded, label[, fill])].

    Returns a list of shape lists, one per row, so each bar can get its own click.
    """
    out = []
    for i, row in enumerate(rows):
        den, shaded, label = row[0], row[1], row[2]
        fill = row[3] if len(row) > 3 else BAR_FILL
        out.append(frac_bar(sl, x, y + i * (row_h + gap), w, row_h, den, shaded,
                            fill=fill, label=label, label_size=label_size,
                            label_side=label_side))
    return out


def whole_bracket(sl, x, y, w, text="1 whole", size=15):
    """A thin span above a wall marking the whole."""
    bar = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y + 0.22, w, 0.05)
    bar.fill.solid()
    bar.fill.fore_color.rgb = CHALK
    bar.line.fill.background()
    return [bar, textbox(sl, x, y - 0.10, w, 0.32, text, size=size, bold=True,
                         color=CHALK, align=PP_ALIGN.CENTER)]


# --------------------------------------------------------------------------------------
# Fraction number line
# --------------------------------------------------------------------------------------

def frac_line(sl, x, y, w, den, labels=None, label_size=14, marks=None,
              line_color=CHALK):
    """0 to 1 number line cut into `den` steps.

    labels: dict {index: text}; pass {} for an unlabelled line. Default labels
            every step as a/den with 0 and 1 at the ends.
    marks:  list of (index, caption[, colour]) drawn as a dot with a caption above.
    Returns dict with 'line' and 'marks' (a list per mark).
    """
    parts = {"line": [], "marks": []}
    step = w / float(den)

    axis = sl.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y))
    axis.line.color.rgb = line_color
    axis.line.width = Pt(2.5)
    parts["line"].append(axis)

    for i in range(den + 1):
        tx = x + i * step
        major = i in (0, den)
        tick = sl.shapes.add_connector(
            1, Inches(tx), Inches(y - (0.16 if major else 0.10)),
            Inches(tx), Inches(y + (0.16 if major else 0.10)))
        tick.line.color.rgb = line_color
        tick.line.width = Pt(2.5 if major else 1.6)
        parts["line"].append(tick)

        if labels is None:
            text = "0" if i == 0 else ("1" if i == den else "%d/%d" % (i, den))
        else:
            text = labels.get(i)
        if text:
            parts["line"].append(
                textbox(sl, tx - 0.50, y + 0.20, 1.00, 0.36, text, size=label_size,
                        bold=True, color=BLACK, align=PP_ALIGN.CENTER, wrap=False))

    for mark in (marks or []):
        index, caption = mark[0], mark[1]
        colour = mark[2] if len(mark) > 2 else RED
        mx = x + index * step
        dot = add_shape(sl, MSO_SHAPE.OVAL, mx - 0.11, y - 0.11, 0.22, 0.22)
        dot.fill.solid()
        dot.fill.fore_color.rgb = colour
        dot.line.color.rgb = WHITE
        dot.line.width = Pt(1.0)
        group = [dot]
        if caption:
            group.append(textbox(sl, mx - 0.95, y - 0.74, 1.90, 0.42, caption,
                                 size=label_size + 2, bold=True, color=colour,
                                 align=PP_ALIGN.CENTER, wrap=False))
        parts["marks"].append(group)
    return parts


# --------------------------------------------------------------------------------------
# Renaming (equivalent fractions)
# --------------------------------------------------------------------------------------

def rename_pair(sl, x, y, num1, den1, num2, den2, factor, size=34, note=None,
                colour=BLUE):
    """a/b  =  (a x k)/(b x k), with the x k marker drawn on the top and bottom."""
    made = []
    fw, fh = frac_w(size), frac_h(size)
    made += frac(sl, x, y, num1, den1, size=size, w=fw, h=fh)
    made.append(textbox(sl, x + fw + 0.08, y, 0.56, fh, "=", size=size, bold=True,
                        color=BLACK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                        wrap=False))
    x2 = x + fw + 0.72
    made += frac(sl, x2, y, num2, den2, size=size, color=colour, w=fw, h=fh)

    # The x k marker sits outside the glyphs: label above the top arrow, label
    # below the bottom arrow, so neither can land on a numeral.
    span_x = x + fw * 0.5
    span_w = (x2 + fw * 0.5) - span_x
    for arrow_y, label_y in ((y - 0.34, y - 0.66), (y + fh + 0.10, y + fh + 0.32)):
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, span_x, arrow_y, span_w, 0.20)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = RED
        arrow.line.fill.background()
        made.append(arrow)
        made.append(textbox(sl, span_x - 0.35, label_y, span_w + 0.70, 0.30, factor,
                            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER,
                            wrap=False))
    if note:
        made.append(textbox(sl, x, y + fh + 0.68, 5.80, 0.40, note, size=17,
                            color=CHALK))
    return made


def rename_width(size=34):
    return frac_w(size) * 2 + 0.72


def rename_top(y):
    """Top edge of the block `rename_pair` occupies, given its glyph y."""
    return y - 0.66


def rename_bottom(y, size=34):
    return y + frac_h(size) + 0.62


# --------------------------------------------------------------------------------------
# Panels and banners
# --------------------------------------------------------------------------------------

def panel(sl, x, y, w, h, fill=None, line=GREY, line_w=1.0):
    box = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    if fill is None:
        box.fill.background()
    else:
        box.fill.solid()
        box.fill.fore_color.rgb = fill
    box.line.color.rgb = line
    box.line.width = Pt(line_w)
    return box


def answer_banner(sl, x, y, w, text, size=30, h=0.72, color=GREEN):
    band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    band.fill.solid()
    band.fill.fore_color.rgb = PALE_GREEN
    band.line.color.rgb = color
    band.line.width = Pt(1.5)
    label = textbox(sl, x + 0.12, y + 0.04, w - 0.24, h - 0.08, text, size=size,
                    bold=True, color=color, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE)
    return [band, label]


def rule_banner(sl, x, y, w, text, size=20, h=0.56, colour=ORANGE):
    band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    band.fill.solid()
    band.fill.fore_color.rgb = colour
    band.line.fill.background()
    tf = band.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE
    return [band]


def misconception(sl, x, y, w, heading, body, h=1.00, size=15, head_size=18,
                  tag_size=15):
    """The last reveal on every hinge: what the wrong option was thinking.

    `size` / `head_size` exist because the band is read off a projector at the
    back of a classroom; the defaults are the ones the earlier units shipped
    with, so raising them is opt-in per unit.
    """
    band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    band.fill.solid()
    band.fill.fore_color.rgb = PALE_RED
    band.line.color.rgb = RED
    band.line.width = Pt(1.5)

    tag = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.14, y + 0.12, 2.60, 0.38)
    tag.fill.solid()
    tag.fill.fore_color.rgb = RED
    tag.line.fill.background()
    tf = tag.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = "Common misconception"
    run.font.size = Pt(tag_size)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE

    head = textbox(sl, x + 2.88, y + 0.10, w - 3.06, 0.42, heading, size=head_size,
                   bold=True, color=RED, anchor=MSO_ANCHOR.MIDDLE)
    text = textbox(sl, x + 0.16, y + 0.56, w - 0.32, h - 0.66, body, size=size,
                   color=BLACK)
    return [band, tag, head, text]


def option_card(sl, x, y, w, h, label, draw=None, fill=None):
    """A lettered option box for a hinge question."""
    made = [panel(sl, x, y, w, h, fill=fill or LIGHTBLUE, line=BLUE, line_w=1.25)]
    chip = add_shape(sl, MSO_SHAPE.OVAL, x + 0.12, y + 0.12, 0.46, 0.46)
    chip.fill.solid()
    chip.fill.fore_color.rgb = BLUE
    chip.line.fill.background()
    tf = chip.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = label
    run.font.size = Pt(18)
    run.font.bold = True
    run.font.name = FONT
    run.font.color.rgb = WHITE
    made.append(chip)
    if draw:
        made += list(draw(sl, x, y) or [])
    return made
