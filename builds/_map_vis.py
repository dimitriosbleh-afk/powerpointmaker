"""
Map visuals for the Term 4 Week 6 CATCH deck: Space - grids, maps and locations
(python-pptx, 13.333 x 7.5 canvas).

Every map lives in _map_data.json, shared with the PDF twin
(_catch_map_ws_vis.js), so a grid reference on a slide and on a worksheet can
never disagree. Conventions match the Week 7 Camp CAT: letters across the top
(A = west), numbers down the side (1 = north, at the top), north up the page.

Everything returns the shapes it drew (or a dict of groups) so a caller can hand
each piece to its own click in `click_reveal`. `ref` / `at` / `walk` work the
grid out from the data, and the session modules assert their printed answers
against them.
"""

import json
import os
import subprocess

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

from _catch_lib import (  # noqa: F401  (re-exported for the session modules)
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture, textbox,
)
from _frac_vis import (  # noqa: F401
    answer_banner, misconception, panel, rule_banner,
)
from _va_vis import option_row, ring, step_at  # noqa: F401

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
ICON_DIR = os.path.join(ROOT, "assets", "map_icons")

with open(os.path.join(HERE, "_map_data.json")) as handle:
    MAPS = json.load(handle)

LETTERS = "ABCDEFGH"
GRID_INK = RGBColor(0x58, 0x65, 0x6D)
WATER = RGBColor(0xBF, 0xE0, 0xF2)
WATER_EDGE = RGBColor(0x5B, 0x9C, 0xC4)
WATER_INK = RGBColor(0x1D, 0x5F, 0x86)
OVAL = RGBColor(0xBF, 0xDD, 0xA0)
OVAL_EDGE = RGBColor(0x7F, 0xB0, 0x69)
PATH = RGBColor(0xD9, 0x4F, 0x00)     # route arrows
PURPLE = RGBColor(0x7A, 0x4E, 0xA8)
PALE_YELLOW = RGBColor(0xFF, 0xF4, 0xC2)

EXTRA_ICONS = [("map", "1F77B4"), ("compass", "2F6B4F"), ("draw", "C0392B"),
               ("eye", "1F77B4"), ("flag", "C0392B"), ("dog", "8A5A2B"),
               ("car", "C0392B"), ("cup", "C0392B"), ("book", "1F77B4"),
               ("person", "C0392B"), ("star", "D35400"), ("bed", "6B4F9E"),
               ("tv", "1F77B4"), ("plant", "3F7D2B"), ("pencil", "B9770E"),
               ("lightbulb", "B9770E"), ("backpack", "8A5A2B"),
               ("question", "C0392B")]


def _hex(colour):
    return RGBColor.from_string(colour)


# --------------------------------------------------------------------------------------
# Pictograms - rendered once by node, cached as PNG files
# --------------------------------------------------------------------------------------

def ensure_icons():
    pairs = set(EXTRA_ICONS)
    for mp in MAPS.values():
        if isinstance(mp, dict):
            for _, _, _, name, colour in mp.get("places", []):
                pairs.add((name, colour))
    missing = [p for p in sorted(pairs) if not os.path.exists(icon_path(*p))]
    if not missing:
        return
    tmp = os.path.join(ICON_DIR, "_wanted.json")
    os.makedirs(ICON_DIR, exist_ok=True)
    with open(tmp, "w") as handle:
        json.dump(missing, handle)
    subprocess.check_call(["node", os.path.join(HERE, "_map_icons.js"), tmp])
    os.remove(tmp)


def icon_path(name, colour):
    return os.path.join(ICON_DIR, "%s_%s.png" % (name, colour.upper()))


def pic(sl, name, colour, x, y, size):
    return sl.shapes.add_picture(icon_path(name, colour), Inches(x), Inches(y),
                                 height=Inches(size))


# --------------------------------------------------------------------------------------
# Grid arithmetic - the answers are worked out, never typed twice
# --------------------------------------------------------------------------------------

def ref_of(col, row):
    return "%s%d" % (LETTERS[col], row + 1)


def cell_of(ref):
    return LETTERS.index(ref[0]), int(ref[1:]) - 1


def place(key, name):
    for pname, col, row, _, _ in MAPS[key]["places"]:
        if pname == name:
            return col, row
    raise KeyError("%s has no place %r" % (key, name))


def ref(key, name):
    return ref_of(*place(key, name))


def at(key, grid_ref):
    col, row = cell_of(grid_ref)
    for pname, c, r, _, _ in MAPS[key]["places"]:
        if (c, r) == (col, row):
            return pname
    for kind, c, r, w, h, label in MAPS[key]["features"]:
        if c <= col < c + w and r <= row < r + h:
            return label
    return None


STEP = {"E": (1, 0), "W": (-1, 0), "N": (0, -1), "S": (0, 1),
        "R": (1, 0), "L": (-1, 0), "U": (0, -1), "D": (0, 1)}


def walk(key, start, moves):
    """Follow moves [(dir, n), ...] from a grid reference. Raises if the path
    leaves the map or crosses water. Returns the finishing grid reference."""
    mp = MAPS[key]
    col, row = cell_of(start) if isinstance(start, str) else start
    for direction, n in moves:
        dx, dy = STEP[direction]
        for _ in range(n):
            col, row = col + dx, row + dy
            if not (0 <= col < mp["cols"] and 0 <= row < mp["rows"]):
                raise ValueError("%s: path leaves the map" % key)
            for kind, c, r, w, h, label in mp["features"]:
                if kind == "water" and c <= col < c + w and r <= row < r + h:
                    raise ValueError("%s: path crosses the %s at %s"
                                     % (key, label, ref_of(col, row)))
    return ref_of(col, row)


def check(condition, message):
    if not condition:
        raise AssertionError("map answer check failed: " + message)


# --------------------------------------------------------------------------------------
# Low-level drawing
# --------------------------------------------------------------------------------------

def line(sl, x1, y1, x2, y2, color=GRID_INK, width=1.0, arrow=False, dash=False):
    conn = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    for style in conn._element.findall(qn("p:style")):
        conn._element.remove(style)
    conn.line.color.rgb = color
    conn.line.width = Pt(width)
    if dash:
        ln = conn.line._get_or_add_ln()
        ln.append(etree.fromstring(
            '<a:prstDash xmlns:a="http://schemas.openxmlformats.org/drawingml/'
            '2006/main" val="dash"/>'))
    if arrow:
        ln = conn.line._get_or_add_ln()
        ln.append(etree.fromstring(
            '<a:tailEnd xmlns:a="http://schemas.openxmlformats.org/drawingml/'
            '2006/main" type="triangle" w="med" len="med"/>'))
    return conn


def box(sl, x, y, w, h, fill=None, edge=CHALK, width=1.25, kind=MSO_SHAPE.RECTANGLE):
    shape = add_shape(sl, kind, x, y, w, h)
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    if edge is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = edge
        shape.line.width = Pt(width)
    return shape


def chip(sl, x, y, w, h, text, fill=BLUE, ink=WHITE, size=16):
    shape = box(sl, x, y, w, h, fill=fill, edge=None, kind=MSO_SHAPE.ROUNDED_RECTANGLE)
    tf = shape.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = True
    run.font.name = "Arial"
    run.font.color.rgb = ink
    return shape


def dot_label(sl, cx, cy, text, fill=PATH, d=0.30, size=12):
    """A small numbered circle - the jump counter on a path."""
    shape = box(sl, cx - d / 2, cy - d / 2, d, d, fill=fill, edge=WHITE, width=1.0,
                kind=MSO_SHAPE.OVAL)
    tf = shape.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = True
    run.font.name = "Arial"
    run.font.color.rgb = WHITE
    return shape


def compass_rose(sl, cx, cy, r=0.42, size=14, gap=0.17):
    made = [box(sl, cx - r, cy - r, 2 * r, 2 * r, fill=WHITE, edge=GRID_INK,
                width=1.0, kind=MSO_SHAPE.OVAL)]
    for dx, dy, letter in ((0, -1, "N"), (1, 0, "E"), (0, 1, "S"), (-1, 0, "W")):
        made.append(line(sl, cx, cy, cx + dx * r * 0.92, cy + dy * r * 0.92,
                         color=RED if letter == "N" else CHALK,
                         width=2.25 if letter == "N" else 1.5, arrow=letter == "N"))
        made.append(textbox(sl, cx + dx * (r + gap) - 0.17,
                            cy + dy * (r + gap) - 0.15, 0.34, 0.30, letter,
                            size=size, bold=True,
                            color=RED if letter == "N" else CHALK,
                            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                            wrap=False))
    return made


# --------------------------------------------------------------------------------------
# The map
# --------------------------------------------------------------------------------------

class Drawn(object):
    """Where a map landed, so later clicks can point at its cells."""

    def __init__(self, key, x, y, cell):
        self.key, self.x, self.y, self.cell = key, x, y, cell
        self.cols, self.rows = MAPS[key]["cols"], MAPS[key]["rows"]
        self.w, self.h = self.cols * cell, self.rows * cell
        self.base, self.grid, self.compass = [], [], []
        self.places = {}
        self.labels = []

    def centre(self, col, row=None):
        if isinstance(col, str):
            col, row = cell_of(col)
        return (self.x + (col + 0.5) * self.cell, self.y + (row + 0.5) * self.cell)

    def corner(self, col, row=None):
        if isinstance(col, str):
            col, row = cell_of(col)
        return self.x + col * self.cell, self.y + row * self.cell


def grid_map(sl, key, x, y, cell, grid=True, labels=True, compass=None,
             label_size=None, icon_frac=0.52, hide=(), title=False):
    """Draw a map from _map_data.json with its top-left corner at (x, y).

    grid      draw the grid lines, letters across the top and numbers down the
              side (returned separately in .grid, so it can arrive on a click)
    labels    print each place's name under its picture
    compass   (cx, cy) for a compass rose, or None
    hide      place names to leave off (the answer a click will add)
    """
    mp = MAPS[key]
    d = Drawn(key, x, y, cell)
    label_size = label_size or max(10, min(14, int(cell * 13.5)))

    d.base.append(box(sl, x, y, d.w, d.h, fill=_hex(mp["bg"]), edge=None))
    for kind, c, r, w, h, label in mp["features"]:
        fx, fy = x + c * cell, y + r * cell
        if kind == "water":
            d.base.append(box(sl, fx + 0.07, fy + 0.07, w * cell - 0.14,
                              h * cell - 0.14, fill=WATER, edge=WATER_EDGE,
                              width=1.5, kind=MSO_SHAPE.ROUNDED_RECTANGLE))
            d.base.append(textbox(sl, fx, fy + h * cell / 2 - 0.22, w * cell, 0.44,
                                  label, size=label_size + 4, bold=True,
                                  italic=True, color=WATER_INK,
                                  align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
        elif kind == "oval":
            d.base.append(box(sl, fx + 0.10, fy + 0.10, w * cell - 0.20,
                              h * cell - 0.20, fill=OVAL, edge=OVAL_EDGE, width=1.5,
                              kind=MSO_SHAPE.OVAL))
            d.base.append(textbox(sl, fx, fy + h * cell / 2 - 0.22, w * cell, 0.44,
                                  label, size=label_size + 4, bold=True,
                                  color=RGBColor(0x3B, 0x6E, 0x2A),
                                  align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
        elif kind == "board":
            d.base.append(box(sl, fx + 0.08, fy - 0.07, w * cell - 0.16, 0.14,
                              fill=CHALK, edge=None))
            d.base.append(textbox(sl, fx, fy - 0.42, w * cell, 0.30, label,
                                  size=label_size, bold=True, color=CHALK,
                                  align=PP_ALIGN.CENTER, wrap=False))

    lab_h = label_size / 72.0 * 1.25 if labels else 0
    for name, c, r, picture, colour in mp["places"]:
        if name in hide:
            continue
        s = cell * icon_frac
        cx = x + (c + 0.5) * cell
        top = y + r * cell + (cell - s - lab_h) / 2.0
        made = [pic(sl, picture, colour, cx - s / 2, top, s)]
        if labels:
            lab = name_label(sl, cx, top + s, name, label_size, mp["bg"],
                             max_w=cell - 0.02)
            d.labels.append(lab)
            made.append(lab)
        d.places[(c, r)] = made
        d.base += made

    d.base.append(box(sl, x, y, d.w, d.h, fill=None, edge=CHALK,
                      width=3.0 if mp.get("walls") else 1.75))

    if grid:
        for c in range(1, d.cols):
            d.grid.append(line(sl, x + c * cell, y, x + c * cell, y + d.h))
        for r in range(1, d.rows):
            d.grid.append(line(sl, x, y + r * cell, x + d.w, y + r * cell))
        head = max(14, min(20, int(cell * 19)))
        for c in range(d.cols):
            d.grid.append(textbox(sl, x + c * cell, y - 0.40, cell, 0.36,
                                  LETTERS[c], size=head, bold=True, color=BLUE,
                                  align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
        for r in range(d.rows):
            d.grid.append(textbox(sl, x - 0.42, y + r * cell + cell / 2 - 0.18,
                                  0.36, 0.36, str(r + 1), size=head, bold=True,
                                  color=BLUE, align=PP_ALIGN.CENTER,
                                  anchor=MSO_ANCHOR.MIDDLE))
    if compass == "cell":
        cx, cy = d.centre(*mp["compass_cell"])
        r = cell * 0.27
        d.compass = compass_rose(sl, cx, cy, r=r, size=max(10, int(cell * 15)),
                                 gap=0.12)
    elif compass:
        r = compass[2] if len(compass) > 2 else 0.42
        d.compass = compass_rose(sl, compass[0], compass[1], r=r,
                                 size=min(14, max(11, int(r * 40))),
                                 gap=max(0.12, r * 0.42))
    if title:
        d.base.append(textbox(sl, x, y + d.h + 0.04, d.w, 0.32, mp["title"],
                              size=13, bold=True, color=CHALK,
                              align=PP_ALIGN.RIGHT, italic=True))
    return d


def name_label(sl, cx, y, name, size, bg, max_w=None):
    """A place name on a patch of the map's own colour, sized to the text, so a
    route drawn later can be slid underneath it (see labels_to_front). With
    max_w (the cell width) the type shrinks until the name fits its own square,
    so neighbouring names never cover each other."""
    if max_w:
        while size > 8 and len(name) * size * 0.60 / 72.0 + 0.08 > max_w:
            size -= 1
    w = len(name) * size * 0.64 / 72.0 + 0.16
    if max_w:
        w = min(w, max_w)
    lab = textbox(sl, cx - w / 2, y, w, size / 72.0 * 1.25, name, size=size,
                  bold=True, color=CHALK, align=PP_ALIGN.CENTER, wrap=False)
    lab.fill.solid()
    lab.fill.fore_color.rgb = _hex(bg)
    lab.text_frame.margin_left = lab.text_frame.margin_right = 0
    return lab


def labels_to_front(sl, d):
    """Move the map's place names to the top of the drawing order, so routes
    and rings pass under them instead of crossing the words."""
    tree = sl.shapes._spTree
    for lab in d.labels:
        tree.remove(lab._element)
        tree.append(lab._element)


def place_shapes(sl, d, name):
    """Draw one place that was hidden with `hide` - the answer arriving on a click."""
    mp = MAPS[d.key]
    for pname, c, r, picture, colour in mp["places"]:
        if pname == name:
            label_size = max(10, min(14, int(d.cell * 13.5)))
            lab_h = label_size / 72.0 * 1.25
            s = d.cell * 0.52
            cx = d.x + (c + 0.5) * d.cell
            top = d.y + r * d.cell + (d.cell - s - lab_h) / 2.0
            return [pic(sl, picture, colour, cx - s / 2, top, s),
                    textbox(sl, d.x + c * d.cell - 0.10, top + s, d.cell + 0.20,
                            lab_h, name, size=label_size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER, wrap=False)]
    raise KeyError(name)


# --------------------------------------------------------------------------------------
# Pointing at the map
# --------------------------------------------------------------------------------------

def cell_ring(sl, d, col, row=None, color=RED, width=4.0):
    x, y = d.corner(col, row)
    return box(sl, x + 0.03, y + 0.03, d.cell - 0.06, d.cell - 0.06, fill=None,
               edge=color, width=width)


def column_band(sl, d, col, color=BLUE, width=3.5):
    """Outline a whole column, letter included."""
    if isinstance(col, str):
        col = LETTERS.index(col)
    x = d.x + col * d.cell
    return box(sl, x + 0.02, d.y - 0.42, d.cell - 0.04, d.h + 0.42, fill=None,
               edge=color, width=width)


def row_band(sl, d, row, color=GREEN, width=3.5):
    """Outline a whole row, number included (rows are 1-based here)."""
    y = d.y + (row - 1) * d.cell
    return box(sl, d.x - 0.44, y + 0.02, d.w + 0.44, d.cell - 0.04, fill=None,
               edge=color, width=width)


def path_segments(sl, d, start, moves, color=PATH, width=4.5, numbers=True,
                  number_from=1):
    """Arrows along a route, one shape list per move so each move can be a click.

    The route runs in a lane near each square's top-left corner, clear of the
    picture (centre) and the name (bottom). Each square the walker lands on gets
    a numbered jump counter on the lane, so students count jumps, not squares -
    the start square is never counted.
    """
    col, row = cell_of(start) if isinstance(start, str) else start

    def lane(c, r):
        return d.x + c * d.cell + d.cell * 0.13, d.y + r * d.cell + d.cell * 0.13

    out = []
    for direction, n in moves:
        dx, dy = STEP[direction]
        x1, y1 = lane(col, row)
        dots = []
        for k in range(1, n + 1):
            col, row = col + dx, row + dy
            dots.append((lane(col, row), str(k)))
        x2, y2 = lane(col, row)
        made = [line(sl, x1, y1, x2 - dx * 0.17, y2 - dy * 0.17, color=color,
                     width=width, arrow=True)]
        if numbers:
            made += [dot_label(sl, px, py, text, fill=color, d=0.26, size=11)
                     for (px, py), text in dots]
        out.append(made)
    # Jump counters above every arrow, so a turn never runs a line through one.
    tree = sl.shapes._spTree
    for made in out:
        for shape in made[1:]:
            tree.remove(shape._element)
            tree.append(shape._element)
    labels_to_front(sl, d)
    return out


def start_flag(sl, d, ref_, text="Start", color=GREEN):
    x, y = d.corner(ref_)
    return [chip(sl, x + 0.04, y + 0.04, min(0.80, d.cell - 0.08), 0.26, text,
                 fill=color, size=10)]


# --------------------------------------------------------------------------------------
# Coordinate grid (Level 5): lines numbered from 0, points where lines cross
# --------------------------------------------------------------------------------------

def coord_grid(sl, x, y, n, cell, points=(), size=13, axis_labels=True):
    """First-quadrant coordinate grid with its origin at the bottom-left.

    points: [(px, py, label, colour)]. Returns dict(base, points, origin).
    """
    base = []
    oy = y + n * cell
    for i in range(n + 1):
        base.append(line(sl, x + i * cell, y, x + i * cell, oy,
                         color=RGBColor(0xA9, 0xB4, 0xAD), width=0.75))
        base.append(line(sl, x, y + i * cell, x + n * cell, y + i * cell,
                         color=RGBColor(0xA9, 0xB4, 0xAD), width=0.75))
    base.append(line(sl, x, oy, x + n * cell + 0.25, oy, color=CHALK, width=2.0,
                     arrow=True))
    base.append(line(sl, x, oy, x, y - 0.25, color=CHALK, width=2.0, arrow=True))
    for i in range(n + 1):
        base.append(textbox(sl, x + i * cell - 0.18, oy + 0.04, 0.36, 0.28, str(i),
                            size=size, bold=True, color=CHALK,
                            align=PP_ALIGN.CENTER, wrap=False))
        if i:
            base.append(textbox(sl, x - 0.40, oy - i * cell - 0.14, 0.32, 0.28,
                                str(i), size=size, bold=True, color=CHALK,
                                align=PP_ALIGN.RIGHT, wrap=False))
    made = []
    for px, py, label, colour in points:
        made.append(coord_point(sl, x, oy, cell, px, py, label, colour, size))
    return dict(base=base, points=made, origin=(x, oy), cell=cell)


def coord_point(sl, ox, oy, cell, px, py, label, colour=RED, size=13):
    cx, cy = ox + px * cell, oy - py * cell
    shapes = [box(sl, cx - 0.08, cy - 0.08, 0.16, 0.16, fill=colour, edge=None,
                  kind=MSO_SHAPE.OVAL)]
    if label:
        shapes.append(textbox(sl, cx + 0.06, cy - 0.36, 0.95, 0.30, label,
                              size=size, bold=True, color=colour, wrap=False))
    return shapes


def map_key(sl, key, x, y, w, row_h=0.38, size=14):
    """The map's key: one row per kind of picture (Table 1 to 4 share a row)."""
    seen, rows = set(), []
    for name, _, _, picture, colour in MAPS[key]["places"]:
        label = name.rstrip(" 0123456789")
        if (picture, label) in seen:
            continue
        seen.add((picture, label))
        rows.append((label, picture, colour))
    h = 0.46 + row_h * len(rows)
    made = [box(sl, x, y, w, h, fill=WHITE, edge=CHALK, width=1.25),
            textbox(sl, x + 0.12, y + 0.06, w - 0.24, 0.34, "Key", size=size + 2,
                    bold=True, color=CHALK)]
    for i, (label, picture, colour) in enumerate(rows):
        ry = y + 0.44 + i * row_h
        made.append(pic(sl, picture, colour, x + 0.14, ry, row_h - 0.06))
        made.append(textbox(sl, x + 0.14 + row_h + 0.06, ry, w - row_h - 0.34,
                            row_h - 0.04, label, size=size, color=BLACK,
                            anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    return made


def mini_grid(sl, x, y, cols, rows, cell, col_band=None, row_band=None,
              ring_cell=None, size=14):
    """A small lettered grid for vocabulary and re-teach slides."""
    made = []
    for c in range(cols + 1):
        made.append(line(sl, x + c * cell, y, x + c * cell, y + rows * cell,
                         color=CHALK, width=1.5))
    for r in range(rows + 1):
        made.append(line(sl, x, y + r * cell, x + cols * cell, y + r * cell,
                         color=CHALK, width=1.5))
    for c in range(cols):
        made.append(textbox(sl, x + c * cell, y - 0.32, cell, 0.30, LETTERS[c],
                            size=size, bold=True, color=BLUE, align=PP_ALIGN.CENTER,
                            wrap=False))
    for r in range(rows):
        made.append(textbox(sl, x - 0.34, y + r * cell + cell / 2 - 0.15, 0.30,
                            0.30, str(r + 1), size=size, bold=True, color=BLUE,
                            align=PP_ALIGN.CENTER, wrap=False))
    if col_band is not None:
        made.append(box(sl, x + col_band * cell + 0.02, y - 0.34, cell - 0.04,
                        rows * cell + 0.34, fill=None, edge=BLUE, width=3.5))
    if row_band is not None:
        made.append(box(sl, x - 0.36, y + row_band * cell + 0.02,
                        cols * cell + 0.36, cell - 0.04, fill=None, edge=GREEN,
                        width=3.5))
    if ring_cell is not None:
        c, r = ring_cell
        made.append(box(sl, x + c * cell + 0.04, y + r * cell + 0.04, cell - 0.08,
                        cell - 0.08, fill=None, edge=RED, width=4.0))
    return made
