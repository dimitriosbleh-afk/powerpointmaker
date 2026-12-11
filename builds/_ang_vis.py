"""
Angle visuals for the Term 4 Week 1 CATCH deck (python-pptx, 13.333 x 7.5 canvas).

Angles are the whole unit, so the figure itself is the teaching object: a vertex,
two rays, a shaded sector and - where it helps - a right-angle square. Everything
returns the shapes it drew (or a dict of named groups) so a caller can hand each
piece to its own click in `click_reveal`.

Angle convention used everywhere in this module:

    `base`  is the direction of the first ray, in degrees anticlockwise from east
            (0 = pointing right, 90 = pointing up).
    `size`  is how far the second ray is opened, anticlockwise, from the first.

Wedges and arcs are drawn as freeform paths rather than the pie / arc / blockArc
presets. A preset carries the bounding box of its whole circle, so a wedge placed
anywhere near a slide edge reports as out of bounds even when nothing visible
leaves the slide - which would either fail the bounds gate or force every angle
into the middle of the canvas.

The generic banners (panel / answer / rule / misconception / option card) already
exist in _frac_vis.py and are not fraction-specific, so they are re-exported here
rather than copied, exactly as _w6as_vis.py does.
"""

import math

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, FONT, GREEN, LIGHTBLUE, ORANGE, RED, WHITE,
    add_shape, textbox,
)
from _frac_vis import (  # noqa: F401  (generic, re-exported for the session modules)
    GREY, PALE_GREEN, PALE_RED, answer_banner, misconception, option_card, panel,
    rule_banner,
)

# --------------------------------------------------------------------------------------
# Palette
# --------------------------------------------------------------------------------------

ARM = RGBColor(0x2E, 0x3A, 0x36)          # the rays of an angle
SECTOR = RGBColor(0xF4, 0xC4, 0x8A)       # the shaded turn
SECTOR_EDGE = RGBColor(0xE8, 0x71, 0x1C)
RIGHT_MARK = RGBColor(0xD8, 0x32, 0x1F)   # the right-angle square
PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
PURPLE = RGBColor(0x7A, 0x4E, 0xA8)
KRAFT = RGBColor(0xE7, 0xD7, 0xB8)

# Named angle families, used by the vocabulary and sorting slides.
ANGLE_NAMES = [
    ("acute", "smaller than a right angle"),
    ("right", "exactly a right angle"),
    ("obtuse", "bigger than a right angle, smaller than a straight angle"),
    ("straight", "a half turn"),
    ("reflex", "bigger than a straight angle"),
    ("revolution", "a full turn"),
]


# --------------------------------------------------------------------------------------
# Geometry
# --------------------------------------------------------------------------------------

def point(cx, cy, r, deg):
    """Point `r` inches from (cx, cy) at `deg` anticlockwise from east."""
    a = math.radians(deg)
    return cx + r * math.cos(a), cy - r * math.sin(a)


def figure_bounds(base, size):
    """Bounding box of a unit-radius angle figure, as (minx, miny, maxx, maxy).

    The vertex, both ray tips and any compass point the sweep passes through are
    all candidates, so a reflex angle reports the full circle it really occupies
    instead of being cropped by the card it is drawn in.
    """
    xs, ys = [0.0], [0.0]
    for deg in (base, base + size):
        a = math.radians(deg)
        xs.append(math.cos(a))
        ys.append(-math.sin(a))
    for card in (0, 90, 180, 270):
        if (card - base) % 360 <= size:
            a = math.radians(card)
            xs.append(math.cos(a))
            ys.append(-math.sin(a))
    return min(xs), min(ys), max(xs), max(ys)


def fit_figure(x, y, w, h, base, size):
    """Largest radius and vertex position that fits the figure inside a box."""
    x0, y0, x1, y1 = figure_bounds(base, size)
    span_x, span_y = max(x1 - x0, 0.20), max(y1 - y0, 0.20)
    r = min(w / span_x, h / span_y)
    cx = x + (w - span_x * r) / 2.0 - x0 * r
    cy = y + (h - span_y * r) / 2.0 - y0 * r
    return r, cx, cy


def _inside(poly, x, y):
    """Point-in-polygon, used to pick a shape's interior angle over its exterior."""
    inside = False
    j = len(poly) - 1
    for i in range(len(poly)):
        xi, yi = poly[i]
        xj, yj = poly[j]
        if (yi > y) != (yj > y):
            if x < (xj - xi) * (y - yi) / float(yj - yi) + xi:
                inside = not inside
        j = i
    return inside


ARC_SEGMENTS = 48


def _arc_points(cx, cy, r, base, size, segments=None):
    """Points along an arc, dense enough that the straight segments do not show."""
    count = segments or max(8, int(ARC_SEGMENTS * min(abs(size), 360) / 360.0) + 4)
    return [point(cx, cy, r, base + size * i / float(count))
            for i in range(count + 1)]


def _freeform(sl, points, close=True):
    """A custom-geometry shape through `points`.

    Preset pie / arc / block-arc shapes carry the bounding box of their whole
    circle, so a wedge drawn anywhere near an edge reports as out of bounds even
    though nothing visible leaves the slide. A freeform's box is the ink itself,
    which keeps `check_bounds` honest and lets an angle sit wherever the layout
    wants it.
    """
    builder = sl.shapes.build_freeform(Inches(points[0][0]), Inches(points[0][1]))
    builder.add_line_segments([(Inches(x), Inches(y)) for x, y in points[1:]],
                              close=close)
    shape = builder.convert_to_shape()
    # The theme's shape style carries a drop shadow that smears every arc.
    for style in shape._element.findall(
            "{http://schemas.openxmlformats.org/presentationml/2006/main}style"):
        shape._element.remove(style)
    shape.shadow.inherit = False
    return shape


def _ray(sl, cx, cy, r, deg, color=ARM, width=4.0):
    px, py = point(cx, cy, r, deg)
    line = sl.shapes.add_connector(1, Inches(cx), Inches(cy), Inches(px), Inches(py))
    line.line.color.rgb = color
    line.line.width = Pt(width)
    return line


A_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def sector(sl, cx, cy, r, base, size, fill=SECTOR, edge=None, opacity=None):
    """The shaded wedge between the two rays.

    `opacity` below 1 lets a wedge laid over another one - the right-angle
    tester on an angle - show what is underneath it either way round.
    """
    wedge = _freeform(sl, [(cx, cy)] + _arc_points(cx, cy, r, base, size),
                      close=True)
    wedge.fill.solid()
    wedge.fill.fore_color.rgb = fill
    if opacity is not None:
        srgb = wedge.fill._xPr.find(A_NS + "solidFill")[0]
        alpha = srgb.makeelement(A_NS + "alpha", {})
        alpha.set("val", str(int(opacity * 100000)))
        srgb.append(alpha)
    if edge:
        wedge.line.color.rgb = edge
        wedge.line.width = Pt(1.5)
    else:
        wedge.line.fill.background()
    return wedge


def annulus(sl, cx, cy, r, base, size, band, fill=RED):
    """A curved band - the body of a turn arrow."""
    outer = _arc_points(cx, cy, r, base, size)
    inner = _arc_points(cx, cy, r - band, base + size, -size)
    shape = _freeform(sl, outer + inner, close=True)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    return shape


def arc_marker(sl, cx, cy, r, base, size, color=SECTOR_EDGE, width=2.5):
    """The thin curve drawn near the vertex to show which opening we mean."""
    curve = _freeform(sl, _arc_points(cx, cy, r, base, size), close=False)
    curve.fill.background()
    curve.line.color.rgb = color
    curve.line.width = Pt(width)
    return curve


def right_angle_square(sl, cx, cy, base, size=0.34, color=RIGHT_MARK, width=2.5):
    """The little square drawn in the corner of a right angle."""
    ax, ay = point(cx, cy, size, base)
    bx, by = point(cx, cy, size, base + 90)
    corner = (ax + bx - cx, ay + by - cy)
    made = []
    for (x1, y1), (x2, y2) in (((ax, ay), corner), (corner, (bx, by))):
        line = sl.shapes.add_connector(1, Inches(x1), Inches(y1),
                                       Inches(x2), Inches(y2))
        line.line.color.rgb = color
        line.line.width = Pt(width)
        made.append(line)
    return made


def vertex_dot(sl, cx, cy, r=0.09, color=ARM):
    dot = add_shape(sl, MSO_SHAPE.OVAL, cx - r, cy - r, 2 * r, 2 * r)
    dot.fill.solid()
    dot.fill.fore_color.rgb = color
    dot.line.fill.background()
    return dot


def angle_figure(sl, cx, cy, r, base, size, label=None, label_size=19,
                 label_color=SECTOR_EDGE, shade=True, arc=True, square=False,
                 arm_color=ARM, arm_width=4.0, fill=SECTOR, arc_r=None,
                 label_r=None, dot=True, arm_labels=None):
    """One angle at a vertex. Returns dict(fill, arms, mark, label).

    `square` draws the right-angle corner instead of the curved arc marker.
    `arm_labels` is (first, second) short captions written beyond each ray tip.
    """
    parts = {"fill": [], "arms": [], "mark": [], "label": []}

    if shade:
        parts["fill"].append(sector(sl, cx, cy, r, base, size, fill=fill))

    parts["arms"].append(_ray(sl, cx, cy, r, base, color=arm_color, width=arm_width))
    parts["arms"].append(_ray(sl, cx, cy, r, base + size, color=arm_color,
                              width=arm_width))
    if dot:
        parts["arms"].append(vertex_dot(sl, cx, cy, color=arm_color))

    if square:
        parts["mark"] += right_angle_square(sl, cx, cy, base)
    elif arc:
        parts["mark"].append(arc_marker(sl, cx, cy, arc_r or max(0.34, r * 0.30),
                                        base, size))

    if label:
        lr = label_r if label_r is not None else max(0.62, r * 0.52)
        lx, ly = point(cx, cy, lr, base + size / 2.0)
        parts["label"].append(
            textbox(sl, lx - 0.85, ly - 0.22, 1.70, 0.44, label, size=label_size,
                    bold=True, color=label_color, align=PP_ALIGN.CENTER,
                    anchor=MSO_ANCHOR.MIDDLE, wrap=False))

    for index, caption in enumerate(arm_labels or ()):
        if not caption:
            continue
        tx, ty = point(cx, cy, r + 0.30, base + index * size)
        parts["label"].append(
            textbox(sl, tx - 0.80, ty - 0.18, 1.60, 0.36, caption, size=14, bold=True,
                    color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                    wrap=False))
    return parts


def angle_shapes(parts):
    """Flatten an angle_figure dict into one list of shapes."""
    return parts["fill"] + parts["arms"] + parts["mark"] + parts["label"]


# --------------------------------------------------------------------------------------
# Turns: the Level 2 floor. A dial, a start ray, and a curved arrow around to the end.
# --------------------------------------------------------------------------------------

TURNS = {
    "quarter": 0.25,
    "half": 0.5,
    "three-quarter": 0.75,
    "full": 1.0,
}


def turn_arrow(sl, cx, cy, r, base, size, color=RED, band=0.20, head=0.30,
               clockwise=True):
    """A curved band from `base` sweeping `size` degrees, with an arrowhead.

    Drawn as a curved band plus a rotated triangle, because the preset circular
    arrow's five adjustments do not survive a Google Slides round trip cleanly.
    """
    made = []
    span = min(abs(size), 350)
    end = base - span if clockwise else base + span
    lo, hi = (end, base) if clockwise else (base, end)

    made.append(annulus(sl, cx, cy, r, lo, hi - lo, band, fill=color))

    mid_r = r - band / 2.0
    hx, hy = point(cx, cy, mid_r, end)
    tip = add_shape(sl, MSO_SHAPE.ISOSCELES_TRIANGLE, hx - head / 2.0,
                    hy - head / 2.0, head, head)
    tip.fill.solid()
    tip.fill.fore_color.rgb = color
    tip.line.fill.background()
    # The triangle points up at 0 rotation; rotation is clockwise in degrees.
    tip.rotation = (90 - end + (90 if clockwise else -90)) % 360
    made.append(tip)
    return made


def turn_dial(sl, cx, cy, r, fraction, label=None, start=90, clockwise=True,
              face=WHITE, label_size=20, marks=True, start_label=True):
    """A dial with a fixed start ray and a turn arrow around to the finish.

    Returns dict(face, start, arrow, finish, label) so a lesson can reveal the
    turn one piece at a time.
    """
    parts = {"face": [], "start": [], "arrow": [], "finish": [], "label": []}

    rim = add_shape(sl, MSO_SHAPE.OVAL, cx - r, cy - r, 2 * r, 2 * r)
    rim.fill.solid()
    rim.fill.fore_color.rgb = face
    rim.line.color.rgb = CHALK
    rim.line.width = Pt(2.5)
    parts["face"].append(rim)

    if marks:
        for deg in (0, 90, 180, 270):
            x1, y1 = point(cx, cy, r * 0.90, deg)
            x2, y2 = point(cx, cy, r, deg)
            tick = sl.shapes.add_connector(1, Inches(x1), Inches(y1),
                                           Inches(x2), Inches(y2))
            tick.line.color.rgb = GREY
            tick.line.width = Pt(1.5)
            parts["face"].append(tick)

    parts["start"].append(_ray(sl, cx, cy, r, start, color=CHALK, width=4.5))
    parts["start"].append(vertex_dot(sl, cx, cy, color=CHALK))
    if start_label:
        sx, sy = point(cx, cy, r + 0.26, start)
        parts["start"].append(
            textbox(sl, sx - 0.60, sy - 0.34, 1.20, 0.34, "start", size=14,
                    bold=True, color=CHALK, align=PP_ALIGN.CENTER, wrap=False))

    span = 360 * fraction
    finish = start - span if clockwise else start + span
    if span < 1:
        # Nothing has turned yet - the start ray is the whole picture.
        pass
    elif fraction < 1:
        parts["arrow"] += turn_arrow(sl, cx, cy, r * 0.72, start, span,
                                     clockwise=clockwise)
        parts["finish"].append(_ray(sl, cx, cy, r, finish, color=RED, width=4.5))
    else:
        parts["arrow"] += turn_arrow(sl, cx, cy, r * 0.72, start, 330,
                                     clockwise=clockwise)
        parts["finish"].append(_ray(sl, cx, cy, r, start, color=RED, width=4.5))

    if label:
        parts["label"].append(
            textbox(sl, cx - 1.85, cy + r + 0.34, 3.70, 0.44, label, size=label_size,
                    bold=True, color=RED, align=PP_ALIGN.CENTER))
    return parts


def turn_card(sl, x, y, w, h, title, fraction, caption=None, start=90,
              tint=None, edge=None):
    """A bordered card holding one turn dial, for the four-turn reference row."""
    made = [panel(sl, x, y, w, h, fill=tint or PALE_BLUE, line=edge or BLUE,
                  line_w=1.25)]
    made.append(textbox(sl, x + 0.08, y + 0.10, w - 0.16, 0.40, title, size=18,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    r = min((w - 0.70) / 2.0, (h - 1.35) / 2.0)
    dial = turn_dial(sl, x + w / 2.0, y + 0.66 + r, r, fraction, start=start,
                     marks=False, start_label=False)
    made += dial["face"] + dial["start"] + dial["arrow"] + dial["finish"]
    if caption:
        made.append(textbox(sl, x + 0.08, y + h - 0.46, w - 0.16, 0.40, caption,
                            size=15, bold=True, color=RED, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# The right-angle tester: a double-folded piece of paper (Level 4 elaboration)
# --------------------------------------------------------------------------------------

def right_angle_tester(sl, x, y, size=1.35, label=None, color=KRAFT,
                       corner=RIGHT_MARK):
    """The folded-paper corner students make and hold against an angle."""
    made = []
    sheet = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, size, size)
    sheet.fill.solid()
    sheet.fill.fore_color.rgb = color
    sheet.line.color.rgb = CHALK
    sheet.line.width = Pt(1.5)
    made.append(sheet)

    for x1, y1, x2, y2 in ((x, y + size / 2.0, x + size, y + size / 2.0),
                           (x + size / 2.0, y, x + size / 2.0, y + size)):
        fold = sl.shapes.add_connector(1, Inches(x1), Inches(y1),
                                       Inches(x2), Inches(y2))
        fold.line.color.rgb = GREY
        fold.line.width = Pt(1.0)
        fold.line.dash_style = 4  # dashed fold line
        made.append(fold)

    made += right_angle_square(sl, x, y + size, 0, size=size * 0.26, color=corner)
    if label:
        made.append(textbox(sl, x - 0.35, y + size + 0.10, size + 0.70, 0.36, label,
                            size=14, bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def tester_on_angle(sl, cx, cy, r, base, size, verdict=None, tester=None,
                    verdict_y=None):
    """The right-angle tester laid into an angle, with its corner on the vertex.

    Drawn as a 90 degree kraft wedge starting on the angle's first ray, so no
    rotation maths is involved and the corner always lands exactly on the vertex.
    Returns the shapes, so the verdict can land on its own click.
    """
    reach = tester if tester is not None else r * 0.82
    made = [sector(sl, cx, cy, reach, base, 90, fill=KRAFT, edge=CHALK,
                   opacity=0.58)]
    made += right_angle_square(sl, cx, cy, base, size=reach * 0.30)
    tx, ty = point(cx, cy, reach * 0.64, base + 45)
    made.append(textbox(sl, tx - 0.55, ty - 0.16, 1.10, 0.34, "tester", size=12,
                        bold=True, color=CHALK, align=PP_ALIGN.CENTER, wrap=False))
    if verdict:
        # A figure near the left edge would push its caption off the canvas.
        vx = min(max(cx - 2.10, 0.15), 13.333 - 0.15 - 4.20)
        made.append(textbox(sl, vx,
                            verdict_y if verdict_y is not None else cy + r + 0.26,
                            4.20, 0.42, verdict, size=17, bold=True,
                            color=RIGHT_MARK, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Angle cards: a bordered tile with one angle drawn inside it
# --------------------------------------------------------------------------------------

def angle_tile(sl, x, y, w, h, base, size, title=None, caption=None, r=None,
               square=None, tint=None, edge=None, shade=True, label=None,
               title_size=17, caption_size=14, caption_color=CHALK, pad=0.16):
    """One angle inside its own bordered card. Returns dict(card, figure, caption).

    The figure is fitted to whatever space the title and caption leave, using the
    real bounding box of the sweep - so a reflex angle is scaled down to fit
    rather than spilling over the card border.
    """
    parts = {"card": [], "figure": [], "caption": []}
    parts["card"].append(panel(sl, x, y, w, h, fill=tint, line=edge or GREY,
                               line_w=1.25))
    top = y + 0.08
    if title:
        parts["card"].append(
            textbox(sl, x + 0.06, top, w - 0.12, 0.38, title, size=title_size,
                    bold=True, color=CHALK, align=PP_ALIGN.CENTER))
        top += 0.44

    bottom = y + h - (0.44 if caption else 0.10)
    box_x, box_w = x + pad, w - 2 * pad
    box_y, box_h = top + 0.04, max(bottom - top - 0.08, 0.40)

    radius, cx, cy = fit_figure(box_x, box_y, box_w, box_h, base, size)
    if r is not None:
        radius = min(radius, r)
    if square is None:
        square = abs(size - 90) < 0.5
    figure = angle_figure(sl, cx, cy, radius, base, size, square=square,
                          shade=shade, label=label,
                          arc_r=min(0.34, radius * 0.42))
    parts["figure"] = angle_shapes(figure)

    if caption:
        parts["caption"].append(
            textbox(sl, x + 0.06, y + h - 0.40, w - 0.12, 0.36, caption,
                    size=caption_size, bold=True, color=caption_color,
                    align=PP_ALIGN.CENTER))
    return parts


def tile_shapes(parts):
    return parts["card"] + parts["figure"] + parts["caption"]


# --------------------------------------------------------------------------------------
# Protractor (the Level 5 ceiling)
# --------------------------------------------------------------------------------------

def protractor(sl, cx, cy, r, reading=None, arm=None, show_scale=True,
               arm_len=1.22):
    """A half-circle protractor sitting on its baseline, centre at (cx, cy).

    The scale reads 0 at the LEFT end, so `arm` degrees is drawn up from the left
    baseline - the way a child lines a protractor up on the page.
    Returns dict(tool, scale, arm, reading).
    """
    parts = {"tool": [], "scale": [], "arm": [], "reading": []}

    body = sector(sl, cx, cy, r, 0, 180, fill=PALE_BLUE, edge=BLUE)
    parts["tool"].append(body)

    baseline = sl.shapes.add_connector(1, Inches(cx - r), Inches(cy),
                                       Inches(cx + r), Inches(cy))
    baseline.line.color.rgb = BLUE
    baseline.line.width = Pt(2.5)
    parts["tool"].append(baseline)

    # The measured arm goes down before the scale, so a number the arm passes
    # through - 90 on a right angle, most obviously - stays readable on top of it.
    if arm is not None:
        parts["arm"].append(_ray(sl, cx, cy, r * arm_len, 180, color=ARM,
                                 width=4.0))
        parts["arm"].append(_ray(sl, cx, cy, r * arm_len, 180 - arm, color=RED,
                                 width=4.0))
        parts["arm"].append(arc_marker(sl, cx, cy, r * 1.10, 180 - arm, arm,
                                       color=RED, width=2.0))

    if show_scale:
        # A small protractor cannot carry seven numbers without them touching,
        # so it keeps only the three a student reads off. Every pad is laid
        # down before any number, or a later pad clips the one beside it.
        # Seven numbers only clear each other on a big protractor: at 30
        # degree spacing the gap between two labels is 2 * 0.68r * sin(15deg),
        # which has to beat the 0.52in pad behind each one.
        step = 90 if r < 1.55 else 30
        labelled = []
        for deg in range(0, 181, 5):
            major = deg % 30 == 0
            x1, y1 = point(cx, cy, r * (0.84 if major else 0.92), deg)
            x2, y2 = point(cx, cy, r * 0.985, deg)
            tick = sl.shapes.add_connector(1, Inches(x1), Inches(y1),
                                           Inches(x2), Inches(y2))
            tick.line.color.rgb = BLUE if major else GREY
            tick.line.width = Pt(1.75 if major else 0.9)
            parts["scale"].append(tick)
            if deg % step == 0:
                lx, ly = point(cx, cy, r * 0.68, deg)
                # A label near either end would sit on the baseline.
                lift = 0.22 if deg in (0, 180) else 0.0
                labelled.append((lx, ly - lift, str(180 - deg)))

        for lx, ly, _ in labelled:
            # The measured arm is drawn underneath, so each number needs a pad.
            pad = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, lx - 0.26,
                            ly - 0.16, 0.52, 0.32)
            pad.fill.solid()
            pad.fill.fore_color.rgb = PALE_BLUE
            pad.line.fill.background()
            parts["scale"].append(pad)
        for lx, ly, text in labelled:
            parts["scale"].append(
                textbox(sl, lx - 0.36, ly - 0.16, 0.72, 0.32, text,
                        size=max(11, int(r * 8)), bold=True, color=BLUE,
                        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                        wrap=False))

    parts["tool"].append(vertex_dot(sl, cx, cy, r=0.07,
                                    color=RED if arm is not None else BLUE))
    if reading:
        parts["reading"].append(
            textbox(sl, cx - 1.90, cy + 0.34, 3.80, 0.52, reading, size=24,
                    bold=True, color=GREEN, align=PP_ALIGN.CENTER))
    return parts


def degree_strip(sl, x, y, w, stops, h=0.62, size=17):
    """0 - 90 - 180 - 360 reference band linking names to degrees."""
    made = []
    step = w / float(len(stops))
    for i, (label, deg, colour) in enumerate(stops):
        cell = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * step, y, step, h)
        cell.fill.solid()
        cell.fill.fore_color.rgb = colour
        cell.line.color.rgb = WHITE
        cell.line.width = Pt(1.25)
        made.append(cell)
        made.append(textbox(sl, x + i * step, y, step, h, label, size=size, bold=True,
                            color=WHITE, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
        made.append(textbox(sl, x + i * step, y + h + 0.06, step, 0.34, deg, size=14,
                            bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Everyday contexts drawn from the elaborations: doors, taps, shapes, compass paths
# --------------------------------------------------------------------------------------

def door_swing(sl, x, y, w, h, opening, label=None, frame_color=CHALK):
    """A door on its hinge, opened `opening` degrees from the closed wall line."""
    made = []
    wall = sl.shapes.add_connector(1, Inches(x), Inches(y + h), Inches(x + w),
                                   Inches(y + h))
    wall.line.color.rgb = frame_color
    wall.line.width = Pt(5.0)
    made.append(wall)

    hinge_x, hinge_y = x + 0.15, y + h
    reach = min(w - 0.30, h - 0.20)
    figure = angle_figure(sl, hinge_x, hinge_y, reach, 0, opening,
                          square=(opening == 90), fill=SECTOR)
    made += angle_shapes(figure)

    px, py = point(hinge_x, hinge_y, reach, opening)
    knob = add_shape(sl, MSO_SHAPE.OVAL, px - 0.07, py - 0.07, 0.14, 0.14)
    knob.fill.solid()
    knob.fill.fore_color.rgb = BLUE
    knob.line.fill.background()
    made.append(knob)

    if label:
        made.append(textbox(sl, x, y + h + 0.12, w, 0.38, label, size=15, bold=True,
                            color=CHALK, align=PP_ALIGN.CENTER))
    return made


def tap_handle(sl, cx, cy, r, turned, label=None):
    """A tap or dial with a pointer turned `turned` degrees clockwise from up."""
    made = []
    body = add_shape(sl, MSO_SHAPE.OVAL, cx - r, cy - r, 2 * r, 2 * r)
    body.fill.solid()
    body.fill.fore_color.rgb = PALE_BLUE
    body.line.color.rgb = BLUE
    body.line.width = Pt(2.0)
    made.append(body)
    made += turn_arrow(sl, cx, cy, r * 0.70, 90, turned, clockwise=True, band=0.16,
                       head=0.24)
    made.append(_ray(sl, cx, cy, r * 0.92, 90, color=GREY, width=3.0))
    made.append(_ray(sl, cx, cy, r * 0.92, 90 - turned, color=RED, width=4.0))
    made.append(vertex_dot(sl, cx, cy, r=0.08, color=BLUE))
    if label:
        made.append(textbox(sl, cx - 1.40, cy + r + 0.14, 2.80, 0.36, label, size=15,
                            bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def polygon_angles(sl, points, marked=None, edge=BLUE, label=None, arc_r=0.34,
                   name_size=15, fill=None, label_gap=0.44):
    """A closed shape drawn from `points`, with an arc at each marked vertex.

    points: list of (x, y) in inches, in order (either winding).
    marked: {index: caption} - the vertices to arc and name.
    The arc always takes the INTERIOR opening: the candidate sweep is tested with
    a point-in-polygon check on its bisector, so the winding order of the points
    list does not matter.
    Returns dict(shape, marks) so the names can be revealed one at a time.
    """
    parts = {"shape": [], "marks": []}
    n = len(points)

    for i in range(n):
        x1, y1 = points[i]
        x2, y2 = points[(i + 1) % n]
        side = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2),
                                       Inches(y2))
        side.line.color.rgb = edge
        side.line.width = Pt(4.0)
        parts["shape"].append(side)

    for index, caption in sorted((marked or {}).items()):
        px, py = points[index]
        ax, ay = points[(index - 1) % n]
        bx, by = points[(index + 1) % n]
        a_deg = math.degrees(math.atan2(-(ay - py), ax - px)) % 360
        b_deg = math.degrees(math.atan2(-(by - py), bx - px)) % 360

        start, span = b_deg, (a_deg - b_deg) % 360
        mx, my = point(px, py, 0.10, start + span / 2.0)
        if not _inside(points, mx, my):
            start, span = a_deg, 360 - span

        # A right angle gets the square only - an arc drawn over it just reads
        # as a smudge at this size.
        if abs(span - 90) < 1.5:
            group = right_angle_square(sl, px, py, start, size=arc_r)
        else:
            group = [arc_marker(sl, px, py, arc_r, start, span)]
        if caption:
            lx, ly = point(px, py, arc_r + label_gap, start + span / 2.0)
            # A narrow box: two vertex captions on the same shape sit close
            # enough that a wide one overlaps its neighbour.
            group.append(textbox(sl, lx - 0.55, ly - 0.20, 1.10, 0.40, caption,
                                 size=name_size, bold=True, color=SECTOR_EDGE,
                                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                                 wrap=False))
        parts["marks"].append(group)

    if label:
        xs = [q[0] for q in points]
        ys = [q[1] for q in points]
        # Kept to the shape's own width, so shapes drawn side by side cannot
        # have their names run into each other.
        parts["shape"].append(
            textbox(sl, min(xs) - 0.15, max(ys) + 0.16, max(xs) - min(xs) + 0.30,
                    0.38, label, size=16, bold=True, color=CHALK,
                    align=PP_ALIGN.CENTER, wrap=False))
    return parts


def polygon_shapes(parts):
    """Flatten a polygon_angles dict into one list of shapes."""
    return parts["shape"] + [s for group in parts["marks"] for s in group]


def path_grid(sl, x, y, cols, rows, cell=0.52, start=None, steps=None, label=None):
    """A square grid with a robot path drawn on it, for the turn-instruction task.

    steps: list of ((col, row), (col, row), turn_caption or None) segments.
    """
    made = []
    for c in range(cols + 1):
        line = sl.shapes.add_connector(1, Inches(x + c * cell), Inches(y),
                                       Inches(x + c * cell), Inches(y + rows * cell))
        line.line.color.rgb = GREY
        line.line.width = Pt(0.9)
        made.append(line)
    for r in range(rows + 1):
        line = sl.shapes.add_connector(1, Inches(x), Inches(y + r * cell),
                                       Inches(x + cols * cell), Inches(y + r * cell))
        line.line.color.rgb = GREY
        line.line.width = Pt(0.9)
        made.append(line)

    if start:
        sx = x + (start[0] + 0.5) * cell
        sy = y + (start[1] + 0.5) * cell
        dot = add_shape(sl, MSO_SHAPE.OVAL, sx - 0.13, sy - 0.13, 0.26, 0.26)
        dot.fill.solid()
        dot.fill.fore_color.rgb = GREEN
        dot.line.fill.background()
        made.append(dot)

    for (c1, r1), (c2, r2), caption in (steps or []):
        x1 = x + (c1 + 0.5) * cell
        y1 = y + (r1 + 0.5) * cell
        x2 = x + (c2 + 0.5) * cell
        y2 = y + (r2 + 0.5) * cell
        leg = sl.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2),
                                      Inches(y2))
        leg.line.color.rgb = RED
        leg.line.width = Pt(3.5)
        made.append(leg)
        if caption:
            # Offset the caption off the leg it belongs to: above a horizontal
            # run, out to the right of a vertical one. The boxes are kept narrow
            # and hard against their leg so two captions cannot collide.
            if abs(y2 - y1) < 0.01:
                lx, ly = (x1 + x2) / 2.0 - 0.62, min(y1, y2) - 0.40
                align = PP_ALIGN.CENTER
            else:
                lx, ly = max(x1, x2) + 0.10, (y1 + y2) / 2.0 - 0.17
                align = PP_ALIGN.LEFT
            made.append(textbox(sl, lx, ly, 1.24, 0.34, caption, size=13,
                                bold=True, color=RED, align=align, wrap=False))

    if label:
        made.append(textbox(sl, x - 0.40, y + rows * cell + 0.12,
                            cols * cell + 0.80, 0.36, label, size=15, bold=True,
                            color=CHALK, align=PP_ALIGN.CENTER))
    return made


# --------------------------------------------------------------------------------------
# Sorting and comparing frames
# --------------------------------------------------------------------------------------

def sort_box(sl, x, y, w, h, title, tint=PALE_BLUE, edge=BLUE, title_size=17):
    """An empty sorting bin; the caller draws angle tiles inside it."""
    made = [panel(sl, x, y, w, h, fill=tint, line=edge, line_w=1.5)]
    head = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, 0.48)
    head.fill.solid()
    head.fill.fore_color.rgb = edge
    head.line.fill.background()
    made.append(head)
    made.append(textbox(sl, x, y, w, 0.48, title, size=title_size, bold=True,
                        color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return made


def compare_row(sl, x, y, w, items, h=0.72, size=18, fills=None, gap=0.44):
    """`smallest -> largest` ordering strip used in the review session."""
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
            made.append(textbox(sl, x + (i + 1) * step - gap, y, gap, h, "<",
                                size=size + 4, bold=True, color=RED,
                                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return made


def ring(sl, cx, cy, w, h, color=RED, line_w=2.5):
    """A ring drawn around something already on the slide."""
    band = add_shape(sl, MSO_SHAPE.OVAL, cx - w / 2.0, cy - h / 2.0, w, h)
    band.fill.background()
    band.line.color.rgb = color
    band.line.width = Pt(line_w)
    return band


def object_card(sl, x, y, w, h, label, sub=None, fill=PALE_BLUE, line=BLUE,
                size=16, sub_size=13):
    """A small labelled card for an everyday object in a sorting task."""
    made = [panel(sl, x, y, w, h, fill=fill, line=line, line_w=1.25)]
    made.append(textbox(sl, x + 0.06, y + (0.10 if sub else 0), w - 0.12,
                        h - (0.42 if sub else 0), label, size=size, bold=True,
                        color=CHALK, align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE))
    if sub:
        made.append(textbox(sl, x + 0.06, y + h - 0.38, w - 0.12, 0.32, sub,
                            size=sub_size, color=CHALK, align=PP_ALIGN.CENTER))
    return made


def step_line(sl, x, y, w, text, size=18, color=BLACK):
    return textbox(sl, x, y, w, 0.46, text, size=size, color=color)
