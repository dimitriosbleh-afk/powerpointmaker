"""
Chance and Data visuals for the Term 4 Week 9 CATCH deck (python-pptx,
13.333 x 7.5).

Main lesson:
- `chance_line`    impossible - unlikely - likely - certain, with `chance_x`
                   giving the x of each word so event cards can be dropped on it
- `spinner`        equal or unequal sectors (drawn freeforms), optional pointer
- `coin`, `dice`   a coin face and a dice face with pips
- `bag`            a bag of coloured marbles, or a bag with its counts printed
- `tally`          tally marks in gates of five
- `grid_table`     a drawn table whose cells can be revealed one by one
- `column_graph`   axes, scale, gridlines and bars returned per category
- `pictograph`     rows of symbols with half symbols and a key

Number Fluency:
- `mult_frame` / `mult_slide` / `mult_practice_slide` / `mult_fluency`
  vertical multiplication, 2-digit x 1-digit and 2-digit x 2-digit with the
  magic zero, one click per step, renames written above the top number.

Daily Review:
- `money_bar`      the change bar (paid = cost + change)
- `metre_strip`    a metre cut into equal parts with one part shaded

Renaming language only: 10 ones become 1 ten. Never "carry".
"""

import math

from lxml import etree
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

from _catch_lib import (
    BLACK, BLUE, CHALK, FONT, GREEN, ORANGE, RED, WHITE, add_shape, capture,
    click_note, click_reveal, notes, step_chip, textbox, white_slide,
    worked_panel,
)
import _frac_vis as V

GREY = RGBColor(0x9A, 0x9A, 0x9A)
PALE = RGBColor(0xF4, 0xF4, 0xF4)
PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
GOLD = RGBColor(0xE0, 0xA8, 0x1E)
PURPLE = RGBColor(0x6B, 0x4F, 0x9E)
TEAL = RGBColor(0x1B, 0x8A, 0x8F)

COLOURS = {
    "red": RGBColor(0xD8, 0x32, 0x1F),
    "blue": RGBColor(0x1F, 0x77, 0xB4),
    "yellow": RGBColor(0xFF, 0xC8, 0x00),
    "green": RGBColor(0x46, 0x99, 0x47),
    "purple": PURPLE,
    "white": WHITE,
    "orange": ORANGE,
}
DARK_INK = ("yellow", "white")

BOX = "□"
TIMES = "×"


def _rect(sl, x, y, w, h, fill, line=BLACK, line_w=1.25, kind=MSO_SHAPE.RECTANGLE):
    box = add_shape(sl, kind, x, y, w, h)
    if fill is None:
        box.fill.background()
    else:
        box.fill.solid()
        box.fill.fore_color.rgb = fill
    if line is None:
        box.line.fill.background()
    else:
        box.line.color.rgb = line
        box.line.width = Pt(line_w)
    return box


def _label(sl, x, y, w, h, text, size, color=BLACK, bold=True,
           align=PP_ALIGN.CENTER):
    return textbox(sl, x, y, w, h, text, size=size, bold=bold, color=color,
                   align=align, anchor=MSO_ANCHOR.MIDDLE, wrap=False)


def _line(sl, x1, y1, x2, y2, color=BLACK, width=1.5, arrow=False):
    line = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    line.line.color.rgb = color
    line.line.width = Pt(width)
    if arrow:
        ln = line.line._get_or_add_ln()
        tail = etree.SubElement(ln, qn("a:tailEnd"))
        tail.set("type", "triangle")
        tail.set("w", "med")
        tail.set("len", "med")
    return line


def ring(sl, cx, cy, w, h, color=GREEN, line_w=3.0):
    band = add_shape(sl, MSO_SHAPE.OVAL, cx - w / 2.0, cy - h / 2.0, w, h)
    band.fill.background()
    band.line.color.rgb = color
    band.line.width = Pt(line_w)
    return band


def step_at(sl, x, y, number, text, w=4.55, size=17):
    return [step_chip(sl, x, y, "Step %d" % number),
            textbox(sl, x + 1.45, y - 0.03, w, 0.80, text, size=size, color=BLACK)]


def option_row(sl, options, y=2.20, h=1.00, size=26, x0=0.80, step=2.95, w=2.75):
    """Four lettered option cards for a hinge; returns their centres."""
    centres = []
    for index, (letter, value) in enumerate(options):
        x = x0 + index * step
        _rect(sl, x, y, w, h, PALE_BLUE, line=BLUE)
        textbox(sl, x + 0.10, y + 0.05, 0.45, 0.40, letter, size=18, bold=True,
                color=BLUE)
        textbox(sl, x + 0.36, y, w - 0.46, h, value, size=size, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        centres.append((x + w / 2.0, y + h / 2.0))
    return centres


def card(sl, x, y, w, h, text, size=18, fill=WHITE, line=CHALK, color=BLACK):
    """An event card: a white rounded box with its words centred."""
    return [_rect(sl, x, y, w, h, fill, line=line, line_w=1.5,
                  kind=MSO_SHAPE.ROUNDED_RECTANGLE),
            textbox(sl, x + 0.08, y, w - 0.16, h, text, size=size, bold=True,
                    color=color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)]


# --------------------------------------------------------------------------------------
# The chance line
# --------------------------------------------------------------------------------------

CHANCE_WORDS = ["impossible", "unlikely", "likely", "certain"]
CHANCE_POS = {"impossible": 0.0, "unlikely": 0.30, "likely": 0.70, "certain": 1.0}
CHANCE_FILL = {
    "impossible": RGBColor(0xD8, 0x32, 0x1F),
    "unlikely": RGBColor(0xE8, 0x71, 0x1C),
    "likely": RGBColor(0x1F, 0x77, 0xB4),
    "certain": RGBColor(0x46, 0x99, 0x47),
}


def chance_x(x, w, word):
    return x + w * CHANCE_POS[word]


def chance_line(sl, x, y, w, words=None, size=18, chip_w=1.75, chip_h=0.50,
                ends=True):
    """A thick line with a dot and a coloured word chip at each chance word.

    Returns dict(line=[...], words={word: [...]}) so the words can arrive one
    click at a time. `ends` prints "less likely" / "more likely" under the
    arrow.
    """
    out = {"line": [], "words": {}}
    out["line"].append(_line(sl, x - 0.10, y, x + w + 0.10, y, color=CHALK, width=4.0))
    if ends:
        out["line"].append(textbox(sl, x - 0.20, y + 0.78, 2.40, 0.34,
                                   "less likely", size=14, bold=True, color=GREY))
        out["line"].append(textbox(sl, x + w - 2.20, y + 0.78, 2.40, 0.34,
                                   "more likely", size=14, bold=True, color=GREY,
                                   align=PP_ALIGN.RIGHT))
    for word in words or CHANCE_WORDS:
        cx = chance_x(x, w, word)
        made = [_rect(sl, cx - 0.11, y - 0.11, 0.22, 0.22, CHANCE_FILL[word],
                      line=WHITE, line_w=1.0, kind=MSO_SHAPE.OVAL)]
        made.append(_rect(sl, cx - chip_w / 2.0, y + 0.22, chip_w, chip_h,
                          CHANCE_FILL[word], line=None,
                          kind=MSO_SHAPE.ROUNDED_RECTANGLE))
        made.append(_label(sl, cx - chip_w / 2.0, y + 0.22, chip_w, chip_h, word,
                           size, color=WHITE))
        out["words"][word] = made
    return out


def chance_shapes(parts, words=None):
    made = list(parts["line"])
    for word in words or CHANCE_WORDS:
        made += parts["words"].get(word, [])
    return made


def drop_card(sl, x, w, line_y, word, text, row=0, card_w=2.30, card_h=0.78,
              size=15, offset=0.0):
    """An event card above the line with a pointer down to its chance word."""
    cx = chance_x(x, w, word) + offset
    left = max(0.45, min(12.90 - card_w, cx - card_w / 2.0))
    top = line_y - 0.62 - card_h - row * (card_h + 0.18)
    made = card(sl, left, top, card_w, card_h, text, size=size,
                line=CHANCE_FILL[word])
    made.append(_line(sl, cx, top + card_h, chance_x(x, w, word), line_y - 0.14,
                      color=CHANCE_FILL[word], width=2.0, arrow=True))
    return made


# --------------------------------------------------------------------------------------
# Spinners, coins, dice, bags
# --------------------------------------------------------------------------------------

def _strip_style(shape):
    element = shape._element
    for style in element.findall(qn("p:style")):
        element.remove(style)
    return shape


def _sector(sl, cx, cy, r, start, end, fill, line=BLACK):
    """A pie slice from `start` to `end` degrees, clockwise from 12 o'clock."""
    points = [(cx, cy)]
    steps = max(2, int(abs(end - start) / 6.0))
    for i in range(steps + 1):
        a = math.radians(start + (end - start) * i / float(steps))
        points.append((cx + r * math.sin(a), cy - r * math.cos(a)))
    # Local coordinates are stored as integers, so work in EMU, not inches,
    # or every vertex snaps to a whole inch and the slice becomes a square.
    emu = [(int(round(px * 914400)), int(round(py * 914400))) for px, py in points]
    builder = sl.shapes.build_freeform(emu[0][0], emu[0][1], scale=1.0)
    builder.add_line_segments(emu[1:], close=True)
    shape = _strip_style(builder.convert_to_shape(0, 0))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line
    shape.line.width = Pt(1.5)
    return shape


def spinner(sl, cx, cy, r, sectors, labels=True, pointer=None, size=None):
    """sectors: list of colour names (equal parts) or (colour, fraction) pairs.

    pointer: angle in degrees (clockwise from 12) for the arrow, or None.
    Returns the shapes.
    """
    if sectors and not isinstance(sectors[0], tuple):
        sectors = [(name, 1.0 / len(sectors)) for name in sectors]
    made = []
    angle = 0.0
    size = size or max(10, int(r * 14))
    for name, frac in sectors:
        sweep = 360.0 * frac
        if sweep >= 359.9:
            disc = _rect(sl, cx - r, cy - r, 2 * r, 2 * r, COLOURS[name],
                         line=BLACK, line_w=1.5, kind=MSO_SHAPE.OVAL)
            made.append(disc)
        else:
            made.append(_sector(sl, cx, cy, r, angle, angle + sweep, COLOURS[name]))
        if labels:
            mid = math.radians(angle + sweep / 2.0)
            lr = r * 0.55 if sweep >= 359.9 else r * 0.60
            if sweep >= 359.9:
                mid = math.radians(180)
            lx = cx + lr * math.sin(mid)
            ly = cy - lr * math.cos(mid)
            made.append(_label(sl, lx - 0.50, ly - 0.18, 1.00, 0.36, name, size,
                               color=BLACK if name in DARK_INK else WHITE))
        angle += sweep
    if pointer is not None:
        a = math.radians(pointer)
        made.append(_line(sl, cx, cy, cx + 0.78 * r * math.sin(a),
                          cy - 0.78 * r * math.cos(a), color=BLACK,
                          width=max(2.0, r * 3.0), arrow=True))
        made.append(_rect(sl, cx - 0.06, cy - 0.06, 0.12, 0.12, BLACK, line=None,
                          kind=MSO_SHAPE.OVAL))
    return made


def coin(sl, x, y, d, face="H", size=None):
    return [_rect(sl, x, y, d, d, GOLD, line=RGBColor(0x9C, 0x72, 0x0E), line_w=2.0,
                  kind=MSO_SHAPE.OVAL),
            _label(sl, x, y, d, d, face, size or int(d * 34), color=WHITE)]


PIPS = {
    1: [(0.5, 0.5)],
    2: [(0.25, 0.25), (0.75, 0.75)],
    3: [(0.25, 0.25), (0.5, 0.5), (0.75, 0.75)],
    4: [(0.25, 0.25), (0.75, 0.25), (0.25, 0.75), (0.75, 0.75)],
    5: [(0.25, 0.25), (0.75, 0.25), (0.5, 0.5), (0.25, 0.75), (0.75, 0.75)],
    6: [(0.27, 0.22), (0.73, 0.22), (0.27, 0.5), (0.73, 0.5), (0.27, 0.78),
        (0.73, 0.78)],
}


def dice(sl, x, y, s, n):
    made = [_rect(sl, x, y, s, s, WHITE, line=CHALK, line_w=2.0,
                  kind=MSO_SHAPE.ROUNDED_RECTANGLE)]
    pip = s * 0.17
    for px, py in PIPS[n]:
        made.append(_rect(sl, x + px * s - pip / 2.0, y + py * s - pip / 2.0, pip,
                          pip, CHALK, line=None, kind=MSO_SHAPE.OVAL))
    return made


def bag(sl, x, y, w, h, counts, ball=None, label=None, size=16, per_row=None):
    """A bag holding coloured marbles. counts: [(colour, n), ...] in order.

    When the marbles will not fit at `ball` size the counts are printed
    instead ("10 red, 5 white").
    """
    made = []
    neck_w = w * 0.38
    made.append(_rect(sl, x + (w - neck_w) / 2.0, y, neck_w, 0.22,
                      RGBColor(0xC9, 0xA2, 0x6B), line=RGBColor(0x8A, 0x65, 0x2E),
                      kind=MSO_SHAPE.ROUNDED_RECTANGLE))
    body = _rect(sl, x, y + 0.16, w, h - 0.16, RGBColor(0xF3, 0xE3, 0xC6),
                 line=RGBColor(0x8A, 0x65, 0x2E), line_w=2.0,
                 kind=MSO_SHAPE.ROUNDED_RECTANGLE)
    made.append(body)
    total = sum(n for _, n in counts)
    inner_w, inner_h = w - 0.30, h - 0.46
    if ball is None:
        per_row = per_row or max(1, int(math.ceil(math.sqrt(total * inner_w /
                                                            max(inner_h, 0.1)))))
        rows = int(math.ceil(total / float(per_row)))
        ball = min(inner_w / per_row, inner_h / max(rows, 1)) * 0.82
    per_row = per_row or max(1, int(inner_w // (ball * 1.18)))
    rows = int(math.ceil(total / float(per_row)))
    if ball < 0.10 or rows * ball * 1.18 > inner_h + 0.01:
        text = ", ".join("%d %s" % (n, c) for c, n in counts)
        made.append(textbox(sl, x + 0.10, y + 0.30, w - 0.20, h - 0.40, text,
                            size=size, bold=True, color=CHALK, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
    else:
        pitch = ball * 1.18
        grid_w = min(total, per_row) * pitch - (pitch - ball)
        ox = x + (w - grid_w) / 2.0
        oy = y + 0.30 + (inner_h - (rows * pitch - (pitch - ball))) / 2.0
        i = 0
        for colour, n in counts:
            for _ in range(n):
                bx = ox + (i % per_row) * pitch
                by = oy + (i // per_row) * pitch
                made.append(_rect(sl, bx, by, ball, ball, COLOURS[colour],
                                  line=CHALK, line_w=0.75, kind=MSO_SHAPE.OVAL))
                i += 1
    if label:
        made.append(textbox(sl, x - 0.30, y + h + 0.04, w + 0.60, 0.34, label,
                            size=size, bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def ratio_bar(sl, x, y, w, counts, h=0.42, size=14):
    """One bar split in proportion to the counts - the picture behind 'which bag
    gives the better chance'."""
    total = float(sum(n for _, n in counts))
    made = []
    cx = x
    for colour, n in counts:
        seg = w * n / total
        made.append(_rect(sl, cx, y, seg, h, COLOURS[colour], line=CHALK,
                          line_w=1.0))
        made.append(_label(sl, cx, y, seg, h, str(n), size,
                           color=BLACK if colour in DARK_INK else WHITE))
        cx += seg
    return made


# --------------------------------------------------------------------------------------
# Tally marks and tables
# --------------------------------------------------------------------------------------

def tally_w(n, h=0.40):
    g = h * 0.22
    groups, rest = divmod(n, 5)
    gw = 4 * g + h * 0.10
    width = groups * (gw + h * 0.30)
    if rest:
        width += rest * g
    return max(width, 0.01)


def tally(sl, x, y, n, h=0.40, color=CHALK, width=2.0):
    """Tally marks in gates of five, top-left at (x, y)."""
    made = []
    g = h * 0.22
    cx = x
    groups, rest = divmod(n, 5)
    for _ in range(groups):
        for i in range(4):
            lx = cx + i * g + g / 2.0
            made.append(_line(sl, lx, y, lx, y + h, color=color, width=width))
        made.append(_line(sl, cx - h * 0.05, y + h * 0.80, cx + 4 * g + h * 0.05,
                          y + h * 0.20, color=color, width=width))
        cx += 4 * g + h * 0.10 + h * 0.30
    for i in range(rest):
        lx = cx + i * g + g / 2.0
        made.append(_line(sl, lx, y, lx, y + h, color=color, width=width))
    return made


def grid_table(sl, x, y, col_ws, rows, row_h=0.52, size=18, head_fill=BLUE,
               hide=(), tally_h=None, colours=None, align=None):
    """Draw a table cell by cell.

    rows: list of lists; a cell is text, or ("tally", n) for tally marks.
    hide: (row, col) cells whose contents are returned, not part of the base.
    colours: {(row, col): RGBColor} for the text of a cell.
    Returns (base_shapes, {(row, col): content_shapes}).
    """
    base, late = [], {}
    tally_h = tally_h or row_h * 0.62
    colours = colours or {}
    for r, row in enumerate(rows):
        cy = y + r * row_h
        cx = x
        for c, value in enumerate(row):
            w = col_ws[c]
            head = r == 0 and head_fill is not None
            base.append(_rect(sl, cx, cy, w, row_h, head_fill if head else WHITE,
                              line=CHALK, line_w=1.0))
            if isinstance(value, tuple) and value[0] == "tally":
                content = tally(sl, cx + 0.14, cy + (row_h - tally_h) / 2.0,
                                value[1], h=tally_h)
            else:
                ink = WHITE if head else colours.get((r, c), BLACK)
                al = (align or {}).get(c, PP_ALIGN.CENTER)
                content = [textbox(sl, cx + 0.06, cy, w - 0.12, row_h, str(value),
                                   size=size, bold=head or c == 0 or (r, c) in colours,
                                   color=ink, align=al, anchor=MSO_ANCHOR.MIDDLE)]
            if (r, c) in hide:
                late[(r, c)] = content
            else:
                base += content
            cx += w
    return base, late


# --------------------------------------------------------------------------------------
# Column graphs and pictographs
# --------------------------------------------------------------------------------------

BAR_FILLS = [RGBColor(0x1F, 0x77, 0xB4), ORANGE, RGBColor(0x46, 0x99, 0x47),
             PURPLE, TEAL, RGBColor(0xD8, 0x32, 0x1F)]


def column_graph(sl, x, y, w, h, cats, values, top, step, title=None,
                 y_label="Number of students", x_label=None, size=15,
                 fills=None, value_labels=False, gridlines=True, cat_size=None):
    """A column graph inside the box (x, y, w, h).

    Returns dict(frame=[...], bars=[[...] per category]) so the bars can be
    added one click at a time. `top` is the top of the scale, `step` its jump.
    """
    out = {"frame": [], "bars": []}
    cat_size = cat_size or size
    title_h = 0.40 if title else 0.0
    gx = x + 0.95            # left of the plot area
    gy = y + title_h + 0.10  # top of the plot area
    gw = w - 1.05
    gh = h - title_h - 0.10 - 0.52 - (0.34 if x_label else 0.0)
    if title:
        out["frame"].append(textbox(sl, x, y, w, 0.40, title, size=size + 2,
                                    bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    ticks = int(round(top / float(step)))
    for i in range(ticks + 1):
        ty = gy + gh - gh * i / float(ticks)
        if gridlines and i:
            out["frame"].append(_line(sl, gx, ty, gx + gw, ty, color=RGBColor(
                0xD0, 0xD0, 0xD0), width=0.75))
        value = step * i
        text = str(int(value)) if float(value).is_integer() else str(value)
        out["frame"].append(_label(sl, gx - 0.55, ty - 0.16, 0.48, 0.32, text,
                                   size - 1, color=BLACK, bold=False,
                                   align=PP_ALIGN.RIGHT))
    out["frame"].append(_line(sl, gx, gy - 0.05, gx, gy + gh, color=BLACK, width=2.0))
    out["frame"].append(_line(sl, gx, gy + gh, gx + gw, gy + gh, color=BLACK,
                              width=2.0))
    if y_label:
        # Rotated y-axis title, centred on x + 0.14. The unrotated box is gh
        # wide, so keep the graph's x at 1.9 or more or the bounds check trips.
        yt = textbox(sl, x + 0.14 - gh / 2.0, gy + gh / 2.0 - 0.17, gh, 0.34,
                     y_label, size=size - 2, bold=True, color=CHALK,
                     align=PP_ALIGN.CENTER, wrap=False)
        yt.rotation = 270
        out["frame"].append(yt)
    slot = gw / float(len(cats))
    bw = slot * 0.62
    fills = fills or BAR_FILLS
    for i, (cat, value) in enumerate(zip(cats, values)):
        bx = gx + i * slot + (slot - bw) / 2.0
        out["frame"].append(textbox(sl, gx + i * slot, gy + gh + 0.06, slot, 0.46,
                                    cat, size=cat_size, bold=True, color=BLACK,
                                    align=PP_ALIGN.CENTER))
        bh = gh * value / float(top)
        made = []
        if value:
            made.append(_rect(sl, bx, gy + gh - bh, bw, bh, fills[i % len(fills)],
                              line=BLACK, line_w=1.0))
        if value_labels:
            made.append(_label(sl, bx - 0.20, gy + gh - bh - 0.34, bw + 0.40, 0.32,
                               str(value), size, color=CHALK))
        out["bars"].append(made)
    if x_label:
        out["frame"].append(textbox(sl, gx, y + h - 0.34, gw, 0.34, x_label,
                                    size=size - 2, bold=True, color=CHALK,
                                    align=PP_ALIGN.CENTER))
    return out


def graph_y(y, h, top, value, title=True, x_label=None):
    """y of `value` on a column_graph drawn with the same arguments."""
    title_h = 0.40 if title else 0.0
    gy = y + title_h + 0.10
    gh = h - title_h - 0.10 - 0.52 - (0.34 if x_label else 0.0)
    return gy + gh - gh * value / float(top)


def symbol(sl, x, y, d, fill=ORANGE, half=False):
    """One pictograph symbol: a smiley-free plain circle, or its left half."""
    if not half:
        return [_rect(sl, x, y, d, d, fill, line=CHALK, line_w=1.0,
                      kind=MSO_SHAPE.OVAL)]
    shape = _rect(sl, x, y, d / 2.0, d, fill, line=CHALK, line_w=1.0,
                  kind=MSO_SHAPE.FLOWCHART_DELAY)
    shape.rotation = 180
    return [shape]


def pictograph(sl, x, y, cats, values, key, label_w=1.70, d=0.44, gap=0.12,
               row_h=0.62, size=17, fill=ORANGE, title=None, key_text=None,
               reveal_rows=False):
    """A many-to-one pictograph. values are the real counts; each symbol is
    worth `key`. A remainder of key / 2 draws a half symbol.

    Returns dict(frame=[...], rows=[[...]], key=[...]).
    """
    out = {"frame": [], "rows": [], "key": []}
    ty = y
    if title:
        out["frame"].append(textbox(sl, x, y, label_w + 6.0, 0.40, title,
                                    size=size + 1, bold=True, color=CHALK))
        ty += 0.46
    longest = max(int(math.ceil(v / float(key))) for v in values)
    width = label_w + 0.20 + longest * (d + gap) + 0.10
    for r, (cat, value) in enumerate(zip(cats, values)):
        ry = ty + r * row_h
        out["frame"].append(_rect(sl, x, ry, width, row_h, WHITE, line=GREY,
                                  line_w=0.75))
        out["frame"].append(textbox(sl, x + 0.08, ry, label_w - 0.10, row_h, cat,
                                    size=size, bold=True, color=BLACK,
                                    anchor=MSO_ANCHOR.MIDDLE))
        made = []
        whole, rest = divmod(value, key)
        for i in range(int(whole)):
            made += symbol(sl, x + label_w + 0.20 + i * (d + gap),
                           ry + (row_h - d) / 2.0, d, fill=fill)
        if rest:
            made += symbol(sl, x + label_w + 0.20 + int(whole) * (d + gap),
                           ry + (row_h - d) / 2.0, d, fill=fill, half=True)
        out["rows"].append(made)
    out["frame"].append(_line(sl, x + label_w, ty, x + label_w,
                              ty + len(cats) * row_h, color=GREY, width=0.75))
    ky = ty + len(cats) * row_h + 0.14
    kw = 0.20 + size * 0.028
    out["key"] += symbol(sl, x + kw, ky + 0.02, d * 0.9, fill=fill)
    out["key"].append(textbox(sl, x + 0.04, ky, kw, d, "Key:", size=size,
                              bold=True, color=BLUE, anchor=MSO_ANCHOR.MIDDLE,
                              wrap=False))
    out["key"].append(textbox(sl, x + kw + d * 0.9 + 0.08, ky, 5.0, d,
                              "= %s" % (key_text or str(key)), size=size, bold=True,
                              color=BLUE, anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    if not reveal_rows:
        for row in out["rows"]:
            out["frame"] += row
    return out


def pict_h(n_rows, row_h=0.62, title=False, d=0.44):
    return (0.46 if title else 0.0) + n_rows * row_h + 0.14 + d


# --------------------------------------------------------------------------------------
# Vertical multiplication: 2-digit x 1-digit and 2-digit x 2-digit
# --------------------------------------------------------------------------------------

M_COL, M_HEAD, M_GAP, M_ROW, M_DROP, M_LEVEL = 0.95, 0.48, 0.60, 0.66, 0.10, 0.30
M_HEADS = ["Th", "H", "T", "O"]


def _mrow_y(y, row, scale):
    """Top of digit row 0 (top), 1 (x), 2 (partial / answer), 3, 4 (total)."""
    drop = M_DROP * (1 if row >= 2 else 0) + M_DROP * (1 if row >= 4 else 0)
    return y + (M_HEAD + M_GAP + row * M_ROW + drop) * scale


def mult_h(rows=2, scale=1.0):
    last = 4 if rows == 2 else 2
    return _mrow_y(0, last, scale) + M_ROW * scale


def mult_w(heads=M_HEADS, scale=1.0):
    return len(heads) * M_COL * scale


def _mdigits(number, width):
    text = str(number)
    return [""] * (width - len(text)) + list(text)


def mult_frame(sl, x, y, top, bottom, rows=2, heads=M_HEADS, scale=1.0):
    """Headers, the two numbers, the x sign and the rule(s). rows=1 for
    2-digit x 1-digit (one answer row), rows=2 for 2-digit x 2-digit (two
    partial rows, a + sign and the total)."""
    col = M_COL * scale
    n = len(heads)
    made = []
    for i, head in enumerate(heads):
        cell = _rect(sl, x + i * col, y, col, M_HEAD * scale, BLUE, line=WHITE,
                     line_w=1.0)
        tf = cell.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = tf.margin_right = 0
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = head
        run.font.size = Pt(18 * scale)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        made.append(cell)
    for row, number in ((0, top), (1, bottom)):
        for i, digit in enumerate(_mdigits(number, n)):
            if digit:
                made.append(mult_digit(sl, x, y, row, i, digit, color=BLACK,
                                       scale=scale, bold=False))
    made.append(_label(sl, x - 0.62 * scale, _mrow_y(y, 1, scale), 0.55 * scale,
                       M_ROW * scale, TIMES, 32 * scale))
    rule1 = _mrow_y(y, 2, scale) - M_DROP * scale / 2.0
    made.append(_line(sl, x - 0.62 * scale, rule1, x + n * col, rule1, width=2.5 * scale))
    if rows == 2:
        made.append(_label(sl, x - 0.62 * scale, _mrow_y(y, 3, scale), 0.55 * scale,
                           M_ROW * scale, "+", 32 * scale))
        rule2 = _mrow_y(y, 4, scale) - M_DROP * scale / 2.0
        made.append(_line(sl, x - 0.62 * scale, rule2, x + n * col, rule2,
                          width=2.5 * scale))
    return made


def mult_digit(sl, x, y, row, col, digit, color=GREEN, scale=1.0, bold=True):
    return textbox(sl, x + col * M_COL * scale, _mrow_y(y, row, scale),
                   M_COL * scale, M_ROW * scale, digit, size=32 * scale, bold=bold,
                   color=color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def mult_above(sl, x, y, col, text, level=0, color=RED, scale=1.0):
    ay = y + (M_HEAD + M_GAP - M_LEVEL * (level + 1)) * scale
    return textbox(sl, x + col * M_COL * scale, ay, M_COL * scale, M_LEVEL * scale,
                   text, size=17 * scale, bold=True, color=color,
                   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def mult_above_strike(sl, x, y, col, level=0, scale=1.0):
    ay = y + (M_HEAD + M_GAP - M_LEVEL * (level + 1)) * scale
    c = M_COL * scale
    return _line(sl, x + col * c + 0.32 * scale, ay + 0.24 * scale,
                 x + (col + 1) * c - 0.32 * scale, ay + 0.06 * scale, color=RED,
                 width=2.0 * scale)


def mult_ring(sl, x, y, row, col, scale=1.0, color=ORANGE):
    c = M_COL * scale
    return ring(sl, x + (col + 0.5) * c, _mrow_y(y, row, scale) + M_ROW * scale / 2.0,
                c * 0.82, M_ROW * scale * 0.92, color=color, line_w=2.5)


def mult_set_out(sl, x, y, top, bottom, rows, answers, above=None, strikes=(),
                 heads=M_HEADS, scale=0.6, magic=None):
    """A finished set-out for worked-example panels.

    answers: {row: number} - row 2 (and 3, 4 for two rows).
    above: {col: (level, text)}; strikes: [(col, level)]; magic: (row, col) of
    the magic zero, drawn in purple.
    """
    made = list(mult_frame(sl, x, y, top, bottom, rows=rows, heads=heads,
                           scale=scale))
    n = len(heads)
    for row, number in answers.items():
        for i, digit in enumerate(_mdigits(number, n)):
            if digit:
                colour = PURPLE if magic == (row, i) else GREEN
                made.append(mult_digit(sl, x, y, row, i, digit, color=colour,
                                       scale=scale))
    for col, (level, text) in (above or {}).items():
        made.append(mult_above(sl, x, y, col, text, level=level,
                               color=RED if level == 0 else BLUE, scale=scale))
    for col, level in strikes:
        made.append(mult_above_strike(sl, x, y, col, level=level, scale=scale))
    return made


M_STEP_X, M_TEXT_X, M_TEXT_W = 6.15, 7.60, 5.20


def mult_slide(prs, title, icon_name, top, bottom, steps, answer, note_lines,
               rows=2, prompt=None, x=1.75, y=1.98, scale=0.92, step_y=1.98,
               pitch=0.74, answer_size=24, heads=M_HEADS):
    """A vertical multiplication built one click per step.

    steps: dicts with optional keys
        hl     = [(row, col), ...]     ring the digits being multiplied
        above  = {col: (level, text)}  renamed digits over the top number
        strike = [(col, level), ...]   cross out a used rename
        put    = [(row, col, digit), ...]  answer digits (green)
        magic  = (row, col)            the magic zero (purple)
        text   = the instruction
        flag   = the red rename flag printed under the instruction
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.60, 1.38, 12.20, 0.50, prompt, size=19, bold=True,
                color=CHALK)
    mult_frame(sl, x, y, top, bottom, rows=rows, heads=heads, scale=scale)

    reveal = []
    for number, step in enumerate(steps, 1):
        def draw(step=step, ly=step_y + (number - 1) * pitch, number=number):
            made = []
            for row, col in step.get("hl", ()):
                made.append(mult_ring(sl, x, y, row, col, scale=scale))
            for col, (level, text) in (step.get("above") or {}).items():
                made.append(mult_above(sl, x, y, col, text, level=level,
                                       color=RED if level == 0 else BLUE,
                                       scale=scale))
            for col, level in step.get("strike", ()):
                made.append(mult_above_strike(sl, x, y, col, level=level,
                                              scale=scale))
            if step.get("magic"):
                row, col = step["magic"]
                made.append(mult_digit(sl, x, y, row, col, "0", color=PURPLE,
                                       scale=scale))
            for row, col, digit in step.get("put", ()):
                made.append(mult_digit(sl, x, y, row, col, digit, scale=scale))
            made.append(step_chip(sl, M_STEP_X, ly, "Step %d" % number))
            lines = [step["text"]]
            box = textbox(sl, M_TEXT_X, ly - 0.06, M_TEXT_W, pitch, lines,
                          size=16, color=BLACK)
            if step.get("flag"):
                para = box.text_frame.add_paragraph()
                run = para.add_run()
                run.text = step["flag"]
                run.font.size = Pt(15)
                run.font.bold = True
                run.font.name = FONT
                run.font.color.rgb = RED
            made.append(box)
            return made
        reveal.append(capture(sl, draw))

    end = step_y + len(steps) * pitch
    reveal.append(capture(sl, lambda: V.answer_banner(
        sl, M_STEP_X, min(end + 0.02, 6.36), 6.62, answer, size=answer_size,
        h=0.58)))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def mult_practice_slide(prs, title, worked, questions, note_lines,
                        instruction="Solve these in your fluency book. Each one is "
                                    "a little harder than the last.",
                        footer="Ones first. Rename 10 ones as 1 ten."):
    """Worked example plus a graded set, each answer on its own click.

    worked: dict(top, bottom, rows, answers, above, strikes, magic, caption,
                 hints)
    """
    sl = white_slide(prs, title, icon_name="gridbook")

    def draw_worked(sl_, px, py):
        scale = 0.62 if worked["rows"] == 2 else 0.72
        heads = worked.get("heads", M_HEADS)
        wx = px + (5.05 - mult_w(heads, scale=scale)) / 2.0 + 0.20
        mult_set_out(sl_, wx, py + 0.02, worked["top"], worked["bottom"],
                     worked["rows"], worked["answers"], heads=heads,
                     above=worked.get("above"),
                     strikes=worked.get("strikes", ()), scale=scale,
                     magic=worked.get("magic"))
        hy = py + mult_h(worked["rows"], scale) + 0.08
        textbox(sl_, px + 0.22, hy, 4.60, 0.42, worked["caption"], size=20,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl_, px + 0.22, hy + 0.46, 4.60, 1.40, worked["hints"], size=13,
                color=CHALK, space_after=3)

    worked_panel(sl, 0.55, 1.45, 5.05, 5.45, "Worked example - copy this method",
                 draw_worked)
    textbox(sl, 5.90, 1.52, 6.90, 0.80, instruction, size=18, bold=True,
            color=CHALK)

    reveal = []
    for index, (prompt, answer) in enumerate(questions):
        cx = 5.90 + (index % 2) * 3.55
        cy = 2.44 + (index // 2) * 1.42
        V.panel(sl, cx, cy, 3.35, 1.26)
        textbox(sl, cx + 0.16, cy + 0.14, 3.00, 0.46, "%d.   %s" % (index + 1, prompt),
                size=22, bold=True, color=BLACK)
        reveal.append(capture(sl, lambda cx=cx, cy=cy, answer=answer: textbox(
            sl, cx + 0.16, cy + 0.68, 3.00, 0.48, answer, size=24, bold=True,
            color=GREEN)))

    textbox(sl, 5.90, 6.72, 6.90, 0.40, footer, size=16, color=CHALK)
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


# --------------------------------------------------------------------------------------
# Daily Review pictures
# --------------------------------------------------------------------------------------

def money(cents):
    return "$%d.%02d" % divmod(int(cents), 100) if cents % 100 else "$%d" % (cents // 100)


def money_bar(sl, x, y, w, paid, cost, h=0.40, size=15, hide=True):
    """Paid on top; the cost and the change underneath (change as a box)."""
    made = [_rect(sl, x, y, w, h, CHALK, line=BLACK),
            _label(sl, x, y, w, h, "paid " + money(paid), size, color=WHITE)]
    cw = w * cost / float(paid)
    made.append(_rect(sl, x, y + h + 0.06, cw, h, ORANGE, line=BLACK))
    made.append(_label(sl, x, y + h + 0.06, cw, h, "cost " + money(cost), size,
                       color=WHITE))
    made.append(_rect(sl, x + cw, y + h + 0.06, w - cw, h, BLUE, line=BLACK))
    made.append(_label(sl, x + cw, y + h + 0.06, w - cw, h,
                       BOX if hide else money(paid - cost), size,
                       color=RGBColor(0xFF, 0xF2, 0x9E)))
    return made


def metre_strip(sl, x, y, w, parts, shaded, h=0.42, size=13, show_cm=True):
    """A one-metre strip cut into `parts` equal parts, `shaded` of them orange,
    with 0 m and 1 m under the ends."""
    made = []
    pw = w / float(parts)
    for i in range(parts):
        made.append(_rect(sl, x + i * pw, y, pw, h, ORANGE if i < shaded else WHITE,
                          line=CHALK, line_w=1.0))
    made.append(_label(sl, x - 0.40, y + h + 0.02, 0.80, 0.28, "0 m", size,
                       color=CHALK))
    made.append(_label(sl, x + w - 0.70, y + h + 0.02, 1.40, 0.28,
                       "1 m = 100 cm" if show_cm else "1 m", size, color=CHALK))
    return made
