"""
Shape visuals for the Term 4 Week 5 CATCH deck: 3D objects, their nets and 2D
shapes (python-pptx, 13.333 x 7.5 canvas).

3D objects with flat faces are real solids - a list of vertices and faces - drawn
in oblique projection (depth runs up and to the right). Each face's outward
normal decides whether it can be seen, so visible faces are shaded by which way
they point and edges that only touch hidden faces are dashed. That is what lets a
slide count faces, edges and vertices honestly, hidden ones included.

Curved objects (cylinder, cone, sphere) are drawn from ellipses instead.

Nets are flat arrangements of squares, rectangles and triangles; every face is
returned on its own so a slide can number, shade or reveal it.

Everything returns the shapes it drew (or a dict of named groups) so a caller can
hand each piece to its own click in `click_reveal`.
"""

import math

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, textbox,
)
from _frac_vis import (  # noqa: F401  (generic, re-exported for the session modules)
    answer_banner, misconception, option_card, panel, rule_banner,
)

EDGE = RGBColor(0x2E, 0x3A, 0x36)
HIDDEN = RGBColor(0x7C, 0x87, 0x83)
TEAL = RGBColor(0x1B, 0x8A, 0x8F)
PURPLE = RGBColor(0x7A, 0x4E, 0xA8)
PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)

# Depth axis: a unit of depth moves this far right and up on screen.
DEPTH_X = 0.5 * math.cos(math.radians(35))
DEPTH_Y = 0.5 * math.sin(math.radians(35))
VIEW = (-DEPTH_X, -DEPTH_Y, 1.0)      # points along this line project together

# Face colour families: square / rectangle / triangle / other polygon.
FACE_COLOURS = {
    "square": RGBColor(0xF4, 0xA2, 0x61),
    "rectangle": RGBColor(0x7F, 0xB3, 0xD5),
    "triangle": RGBColor(0x8B, 0xC3, 0x4A),
    "circle": RGBColor(0xF6, 0xD3, 0x65),
    "other": RGBColor(0xC3, 0x9B, 0xD3),
}


# --------------------------------------------------------------------------------------
# Low-level drawing
# --------------------------------------------------------------------------------------

def _clean(shape):
    for style in shape._element.findall(
            "{http://schemas.openxmlformats.org/presentationml/2006/main}style"):
        shape._element.remove(style)
    shape.shadow.inherit = False
    return shape


def poly(sl, points, fill=None, line=EDGE, width=1.75, dash=False, close=True):
    """A freeform through `points` (inches). fill None = no fill."""
    builder = sl.shapes.build_freeform(Inches(points[0][0]), Inches(points[0][1]))
    builder.add_line_segments([(Inches(x), Inches(y)) for x, y in points[1:]],
                              close=close)
    shape = _clean(builder.convert_to_shape())
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = line
        shape.line.width = Pt(width)
        if dash:
            shape.line.dash_style = 4
    return shape


def seg(sl, a, b, color=EDGE, width=1.75, dash=False):
    line = sl.shapes.add_connector(1, Inches(a[0]), Inches(a[1]), Inches(b[0]),
                                   Inches(b[1]))
    line.line.color.rgb = color
    line.line.width = Pt(width)
    if dash:
        line.line.dash_style = 4
    return line


def dot(sl, x, y, r=0.08, color=RED, hollow=False):
    d = add_shape(sl, MSO_SHAPE.OVAL, x - r, y - r, 2 * r, 2 * r)
    if hollow:
        d.fill.solid()
        d.fill.fore_color.rgb = WHITE
        d.line.color.rgb = color
        d.line.width = Pt(2.0)
    else:
        d.fill.solid()
        d.fill.fore_color.rgb = color
        d.line.fill.background()
    return d


def tint(colour, amount):
    """Mix `colour` with white; amount 0 = colour, 1 = white."""
    r, g, b = colour[0], colour[1], colour[2]
    return RGBColor(int(r + (255 - r) * amount), int(g + (255 - g) * amount),
                    int(b + (255 - b) * amount))


# --------------------------------------------------------------------------------------
# Solids with flat faces
# --------------------------------------------------------------------------------------

def _sub(a, b):
    return (a[0] - b[0], a[1] - b[1], a[2] - b[2])


def _cross(a, b):
    return (a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2],
            a[0] * b[1] - a[1] * b[0])


def _dot3(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def _centroid(points):
    n = float(len(points))
    return tuple(sum(p[i] for p in points) / n for i in range(3))


class Solid(object):
    """vertices: [(x, y, z)]; faces: [(kind, [vertex indices])]. Face winding is
    fixed here so every normal points outwards."""

    def __init__(self, name, vertices, faces):
        self.name = name
        self.vertices = vertices
        centre = _centroid(vertices)
        self.faces = []
        for kind, idx in faces:
            pts = [vertices[i] for i in idx]
            n = _cross(_sub(pts[1], pts[0]), _sub(pts[2], pts[0]))
            if _dot3(n, _sub(_centroid(pts), centre)) < 0:
                idx = list(reversed(idx))
                n = (-n[0], -n[1], -n[2])
            self.faces.append((kind, list(idx), n))
        edges = set()
        for _, idx, _ in self.faces:
            for a, b in zip(idx, idx[1:] + idx[:1]):
                edges.add((min(a, b), max(a, b)))
        self.edges = sorted(edges)

    def visible(self, face_index):
        return _dot3(self.faces[face_index][2], VIEW) < 0


def box(w=1.0, h=1.0, d=1.0, name=None):
    v = [(0, 0, 0), (w, 0, 0), (w, h, 0), (0, h, 0),
         (0, 0, d), (w, 0, d), (w, h, d), (0, h, d)]

    def kind(a, b):
        return "square" if abs(a - b) < 1e-6 else "rectangle"
    faces = [(kind(w, h), [0, 1, 2, 3]), (kind(w, h), [4, 5, 6, 7]),
             (kind(w, d), [0, 1, 5, 4]), (kind(w, d), [3, 2, 6, 7]),
             (kind(h, d), [0, 3, 7, 4]), (kind(h, d), [1, 2, 6, 5])]
    if name is None:
        name = "cube" if kind(w, h) == kind(w, d) == "square" else \
            "rectangular prism"
    return Solid(name, v, faces)


def cube(size=1.0):
    return box(size, size, size, "cube")


def tri_prism(w=1.2, h=1.0, d=1.6):
    """A tent: a triangle at the front and the back, joined by three rectangles.
    Drawn the textbook way - the front triangle and one sloping side in view."""
    v = [(0, 0, 0), (w, 0, 0), (w / 2.0, h, 0),
         (0, 0, d), (w, 0, d), (w / 2.0, h, d)]
    faces = [("triangle", [0, 1, 2]), ("triangle", [3, 4, 5]),
             ("rectangle", [0, 1, 4, 3]), ("rectangle", [1, 2, 5, 4]),
             ("rectangle", [2, 0, 3, 5])]
    return Solid("triangular prism", v, faces)


def square_pyramid(base=1.2, h=1.1):
    v = [(0, 0, 0), (base, 0, 0), (base, 0, base), (0, 0, base),
         (base / 2.0, h, base / 2.0)]
    faces = [("square", [0, 1, 2, 3]), ("triangle", [0, 1, 4]),
             ("triangle", [1, 2, 4]), ("triangle", [2, 3, 4]),
             ("triangle", [3, 0, 4])]
    return Solid("square pyramid", v, faces)


def tri_pyramid(base=1.3, h=1.1):
    v = [(0, 0, base * 0.25), (base, 0, 0), (base * 0.7, 0, base * 0.95),
         (base * 0.55, h, base * 0.4)]
    faces = [("triangle", [0, 1, 2]), ("triangle", [0, 1, 3]),
             ("triangle", [1, 2, 3]), ("triangle", [2, 0, 3])]
    return Solid("triangular pyramid", v, faces)


def pent_prism(r=0.75, h=1.1):
    """An upright prism with a regular pentagon top and bottom."""
    import math as _m
    ring = [(r + r * _m.cos(_m.radians(90 + 72 * i)), r + r * _m.sin(_m.radians(90 + 72 * i)))
            for i in range(5)]
    v = [(px, 0, pz) for px, pz in ring] + [(px, h, pz) for px, pz in ring]
    faces = [("other", [0, 1, 2, 3, 4]), ("other", [5, 6, 7, 8, 9])]
    faces += [("rectangle", [i, (i + 1) % 5, 5 + (i + 1) % 5, 5 + i]) for i in range(5)]
    return Solid("pentagonal prism", v, faces)


SOLIDS = {
    "cube": cube,
    "rectangular prism": lambda: box(1.5, 0.9, 1.0),
    "triangular prism": tri_prism,
    "square pyramid": square_pyramid,
    "triangular pyramid": tri_pyramid,
    "pentagonal prism": pent_prism,
}


def _project(p):
    return (p[0] + p[2] * DEPTH_X, p[1] + p[2] * DEPTH_Y)


def solid_extent(solid):
    pts = [_project(p) for p in solid.vertices]
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    return min(xs), max(xs), min(ys), max(ys)


def fit(solid, x, y, w, h):
    """Scale and origin that centre `solid` in the box (x, y, w, h)."""
    x0, x1, y0, y1 = solid_extent(solid)
    scale = min(w / (x1 - x0), h / (y1 - y0))
    ox = x + (w - (x1 - x0) * scale) / 2.0 - x0 * scale
    oy = y + (h - (y1 - y0) * scale) / 2.0 + y1 * scale
    return scale, ox, oy


def screen(p, scale, ox, oy, offset=(0, 0, 0)):
    q = _project((p[0] + offset[0], p[1] + offset[1], p[2] + offset[2]))
    return (ox + q[0] * scale, oy - q[1] * scale)


def draw_solid(sl, solid, x, y, w, h, colour=None, hidden=True, width=1.75,
               place=None, offset=(0, 0, 0)):
    """Draw `solid` fitted into the box, or at `place` = (scale, ox, oy).

    Returns dict(faces={index: shape}, edges=[...], hidden=[...], place, pts):
    `pts` are the screen points of every vertex, for dots and labels.
    """
    scale, ox, oy = place or fit(solid, x, y, w, h)
    pts = [screen(p, scale, ox, oy, offset) for p in solid.vertices]
    out = {"faces": {}, "edges": [], "hidden": [], "place": (scale, ox, oy),
           "pts": pts}

    seen_edges = set()
    for index, (kind, idx, n) in enumerate(solid.faces):
        if not solid.visible(index):
            continue
        base = colour or FACE_COLOURS.get(kind, FACE_COLOURS["other"])
        unit = math.sqrt(_dot3(n, n)) or 1.0
        up = n[1] / unit
        fill = tint(base, 0.35) if up > 0.5 else (base if n[2] < 0 else
                                                  tint(base, 0.15))
        out["faces"][index] = poly(sl, [pts[i] for i in idx], fill=fill,
                                   line=EDGE, width=width)
        for a, b in zip(idx, idx[1:] + idx[:1]):
            seen_edges.add((min(a, b), max(a, b)))

    if hidden:
        for a, b in solid.edges:
            if (a, b) not in seen_edges:
                out["hidden"].append(seg(sl, pts[a], pts[b], color=HIDDEN,
                                         width=1.25, dash=True))
    return out


def edge_lines(sl, solid, drawn, color=RED, width=3.5):
    """Every edge redrawn thick, hidden ones dashed. Returns the shapes."""
    pts = drawn["pts"]
    seen = set()
    for index, (_, idx, _) in enumerate(solid.faces):
        if solid.visible(index):
            for a, b in zip(idx, idx[1:] + idx[:1]):
                seen.add((min(a, b), max(a, b)))
    return [seg(sl, pts[a], pts[b], color=color, width=width,
                dash=(a, b) not in seen) for a, b in solid.edges]


def vertex_dots(sl, solid, drawn, color=RED, r=0.09, numbers=False, size=13):
    """A dot on every vertex (hidden ones hollow), optionally numbered."""
    pts = drawn["pts"]
    shown = set(i for f, (_, idx, _) in enumerate(solid.faces)
                if solid.visible(f) for i in idx)
    made = []
    for i, (px, py) in enumerate(pts):
        made.append(dot(sl, px, py, r=r, color=color, hollow=i not in shown))
        if numbers:
            made.append(textbox(sl, px - 0.36, py - 0.42, 0.36, 0.32, str(i + 1),
                                size=size, bold=True, color=color,
                                align=PP_ALIGN.CENTER))
    return made


def face_numbers(sl, solid, drawn, size=16, color=BLACK):
    """A number on each visible face, at its centre."""
    pts = drawn["pts"]
    made = []
    number = 0
    for index, (_, idx, _) in enumerate(solid.faces):
        if not solid.visible(index):
            continue
        number += 1
        cx = sum(pts[i][0] for i in idx) / float(len(idx))
        cy = sum(pts[i][1] for i in idx) / float(len(idx))
        made.append(textbox(sl, cx - 0.25, cy - 0.18, 0.50, 0.36, str(number),
                            size=size, bold=True, color=color,
                            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return made


def counts(solid):
    """(faces, edges, vertices) of a flat-faced solid."""
    return len(solid.faces), len(solid.edges), len(solid.vertices)


# --------------------------------------------------------------------------------------
# Curved objects
# --------------------------------------------------------------------------------------

def _ellipse(cx, cy, rx, ry, a0, a1, n=24):
    return [(cx + rx * math.cos(math.radians(a0 + (a1 - a0) * i / float(n))),
             cy + ry * math.sin(math.radians(a0 + (a1 - a0) * i / float(n))))
            for i in range(n + 1)]


def cylinder(sl, x, y, w, h, colour=None):
    """An upright cylinder filling the box. Returns dict(body, top, back, parts)."""
    colour = colour or FACE_COLOURS["circle"]
    rx = w / 2.0
    ry = rx * 0.32
    cx, top, bottom = x + rx, y + ry, y + h - ry
    front_bottom = _ellipse(cx, bottom, rx, ry, 180, 0)    # left -> right, front
    front_top = _ellipse(cx, top, rx, ry, 0, 180)          # right -> left, front
    body = poly(sl, [(cx - rx, top)] + front_bottom + front_top[0:1] +
                front_top, fill=tint(colour, 0.15))
    back = poly(sl, _ellipse(cx, bottom, rx, ry, 180, 360), fill=None,
                line=HIDDEN, width=1.25, dash=True, close=False)
    lid = add_shape(sl, MSO_SHAPE.OVAL, cx - rx, top - ry, 2 * rx, 2 * ry)
    lid.fill.solid()
    lid.fill.fore_color.rgb = tint(colour, 0.45)
    lid.line.color.rgb = EDGE
    lid.line.width = Pt(1.75)
    return {"body": body, "top": lid, "back": back,
            "edges": [(cx, top, rx, ry), (cx, bottom, rx, ry)]}


def cone(sl, x, y, w, h, colour=None):
    """A cone, apex up, filling the box. Returns dict(body, back, apex, base)."""
    colour = colour or FACE_COLOURS["circle"]
    rx = w / 2.0
    ry = rx * 0.32
    cx, apex_y, base_y = x + rx, y, y + h - ry
    front = _ellipse(cx, base_y, rx, ry, 180, 0)
    body = poly(sl, [(cx, apex_y)] + front, fill=tint(colour, 0.15))
    back = poly(sl, _ellipse(cx, base_y, rx, ry, 180, 360), fill=None, line=HIDDEN,
                width=1.25, dash=True, close=False)
    return {"body": body, "back": back, "apex": (cx, apex_y),
            "base": (cx, base_y, rx, ry)}


def sphere(sl, x, y, d, colour=None):
    colour = colour or FACE_COLOURS["circle"]
    ball = add_shape(sl, MSO_SHAPE.OVAL, x, y, d, d)
    ball.fill.solid()
    ball.fill.fore_color.rgb = tint(colour, 0.15)
    ball.line.color.rgb = EDGE
    ball.line.width = Pt(1.75)
    r = d / 2.0
    front = poly(sl, _ellipse(x + r, y + r, r, r * 0.28, 0, 180), fill=None,
                 line=EDGE, width=1.25, close=False)
    back = poly(sl, _ellipse(x + r, y + r, r, r * 0.28, 180, 360), fill=None,
                line=HIDDEN, width=1.0, dash=True, close=False)
    return {"ball": ball, "lines": [front, back]}


def curved_edge(sl, ellipse, color=RED, width=3.5):
    """Re-trace a circular edge of a cylinder or cone: front solid, back dashed."""
    cx, cy, rx, ry = ellipse
    return [poly(sl, _ellipse(cx, cy, rx, ry, 0, 180), fill=None, line=color,
                 width=width, close=False),
            poly(sl, _ellipse(cx, cy, rx, ry, 180, 360), fill=None, line=color,
                 width=width * 0.6, dash=True, close=False)]


def draw_object(sl, name, x, y, w, h, colour=None):
    """Any object by name, fitted into the box. Returns the shapes drawn."""
    if name in SOLIDS:
        solid = SOLIDS[name]()
        drawn = draw_solid(sl, solid, x, y, w, h, colour=colour)
        return list(drawn["faces"].values()) + drawn["hidden"]
    if name == "cylinder":
        cw = min(w, h * 0.75)
        parts = cylinder(sl, x + (w - cw) / 2.0, y, cw, h, colour)
        return [parts["body"], parts["top"], parts["back"]]
    if name == "cone":
        cw = min(w, h * 0.85)
        parts = cone(sl, x + (w - cw) / 2.0, y, cw, h, colour)
        return [parts["body"], parts["back"]]
    if name == "sphere":
        d = min(w, h)
        parts = sphere(sl, x + (w - d) / 2.0, y + (h - d) / 2.0, d, colour)
        return [parts["ball"]] + parts["lines"]
    raise KeyError(name)


# Properties as Year 3/4 count them (curved surfaces are not faces).
PROPERTIES = {
    "cube": ("6 faces: all squares", 6, 12, 8),
    "rectangular prism": ("6 faces: rectangles", 6, 12, 8),
    "triangular prism": ("5 faces: 2 triangles, 3 rectangles", 5, 9, 6),
    "square pyramid": ("5 faces: 1 square, 4 triangles", 5, 8, 5),
    "triangular pyramid": ("4 faces: all triangles", 4, 6, 4),
    "cylinder": ("2 flat faces (circles), 1 curved surface", 2, 2, 0),
    "cone": ("1 flat face (circle), 1 curved surface", 1, 1, 1),
    "sphere": ("1 curved surface", 0, 0, 0),
}


# --------------------------------------------------------------------------------------
# 2D shapes
# --------------------------------------------------------------------------------------

def regular(sl, cx, cy, r, sides, rotation=90, fill=None, line=EDGE, width=2.0):
    pts = [(cx + r * math.cos(math.radians(rotation + 360.0 * i / sides)),
            cy - r * math.sin(math.radians(rotation + 360.0 * i / sides)))
           for i in range(sides)]
    return poly(sl, pts, fill=fill, line=line, width=width)


def rect(sl, x, y, w, h, fill=None, line=EDGE, width=2.0):
    return poly(sl, [(x, y), (x + w, y), (x + w, y + h), (x, y + h)], fill=fill,
                line=line, width=width)


def circle(sl, cx, cy, r, fill=None, line=EDGE, width=2.0):
    c = add_shape(sl, MSO_SHAPE.OVAL, cx - r, cy - r, 2 * r, 2 * r)
    if fill is None:
        c.fill.background()
    else:
        c.fill.solid()
        c.fill.fore_color.rgb = fill
    c.line.color.rgb = line
    c.line.width = Pt(width)
    return c


# --------------------------------------------------------------------------------------
# Nets
# --------------------------------------------------------------------------------------

def _tri(base_a, base_b, apex_dir, height):
    """Triangle on segment a-b, apex `height` away along unit vector apex_dir."""
    mx, my = (base_a[0] + base_b[0]) / 2.0, (base_a[1] + base_b[1]) / 2.0
    return [base_a, base_b, (mx + apex_dir[0] * height, my + apex_dir[1] * height)]


def net_faces(name, cell=1.0):
    """The faces of a net as (kind, [(x, y)...]) in a unit layout, top-left at 0.

    cube        the cross: 4 down the middle, one each side of the second
    rectangular prism  a cereal box: 4 bands down the middle, ends at the side
    triangular prism   3 rectangles side by side, triangles above and below
    square pyramid     a square with a triangle on every side
    triangular pyramid a big triangle cut into 4
    """
    c = cell
    faces = []
    if name == "cube":
        for col, row in ((1, 0), (0, 1), (1, 1), (2, 1), (1, 2), (1, 3)):
            x, y = col * c, row * c
            faces.append(("square", [(x, y), (x + c, y), (x + c, y + c), (x, y + c)]))
    elif name == "rectangular prism":
        w, h, d = 1.4 * c, 2.0 * c, 0.6 * c        # front 1.4 x 2.0, thin box
        y = 0.0
        for _, band in [(0, d), (0, h), (0, d), (0, h)]:
            faces.append(("rectangle", [(d, y), (d + w, y), (d + w, y + band),
                                        (d, y + band)]))
            y += band
        faces.append(("rectangle", [(0, d), (d, d), (d, d + h), (0, d + h)]))
        faces.append(("rectangle", [(d + w, d), (d + w + d, d), (d + w + d, d + h),
                                    (d + w, d + h)]))
    elif name in ("triangular prism", "broken triangular prism"):
        s, length = c, 1.6 * c
        th = s * math.sqrt(3) / 2.0
        for i in range(3):
            x = i * s
            faces.append(("rectangle", [(x, th), (x + s, th), (x + s, th + length),
                                        (x, th + length)]))
        faces.append(("triangle", _tri((s, th), (2 * s, th), (0, -1), th)))
        if name == "triangular prism":
            faces.append(("triangle", _tri((s, th + length), (2 * s, th + length),
                                           (0, 1), th)))
    elif name == "square pyramid":
        b = c
        th = 0.95 * c
        x0, y0 = th, th
        sq = [(x0, y0), (x0 + b, y0), (x0 + b, y0 + b), (x0, y0 + b)]
        faces.append(("square", sq))
        faces.append(("triangle", _tri(sq[0], sq[1], (0, -1), th)))
        faces.append(("triangle", _tri(sq[1], sq[2], (1, 0), th)))
        faces.append(("triangle", _tri(sq[2], sq[3], (0, 1), th)))
        faces.append(("triangle", _tri(sq[3], sq[0], (-1, 0), th)))
    elif name == "triangular pyramid":
        s = 2 * c
        h = s * math.sqrt(3) / 2.0
        a, b, t = (0, h), (s, h), (s / 2.0, 0)
        mab = (s / 2.0, h)
        mat = (s / 4.0, h / 2.0)
        mbt = (3 * s / 4.0, h / 2.0)
        faces += [("triangle", [a, mab, mat]), ("triangle", [mab, b, mbt]),
                  ("triangle", [mat, mbt, t]), ("triangle", [mat, mab, mbt])]
    elif name == "open tray":                    # a box with no lid, not a cube
        w, d, t = 1.5 * c, 1.0 * c, 0.45 * c
        faces.append(("rectangle", [(t, t), (t + w, t), (t + w, t + d), (t, t + d)]))
        faces.append(("rectangle", [(t, 0), (t + w, 0), (t + w, t), (t, t)]))
        faces.append(("rectangle", [(t, t + d), (t + w, t + d), (t + w, 2 * t + d),
                                    (t, 2 * t + d)]))
        faces.append(("rectangle", [(0, t), (t, t), (t, t + d), (0, t + d)]))
        faces.append(("rectangle", [(t + w, t), (2 * t + w, t), (2 * t + w, t + d),
                                    (t + w, t + d)]))
    elif isinstance(name, (list, tuple)):        # a custom square net: cells
        for col, row in name:
            x, y = col * c, row * c
            faces.append(("square", [(x, y), (x + c, y), (x + c, y + c), (x, y + c)]))
    else:
        raise KeyError(name)
    return faces


def net_size(name, cell=1.0):
    pts = [p for _, face in net_faces(name, cell) for p in face]
    return (max(p[0] for p in pts) - min(p[0] for p in pts),
            max(p[1] for p in pts) - min(p[1] for p in pts))


def draw_net(sl, name, x, y, w, h, colour=None, numbers=False, size=14,
             width=1.75, fills=True):
    """A net fitted into the box. Returns a list of face shapes (and number labels
    after them, if asked)."""
    unit_w, unit_h = net_size(name, 1.0)
    cell = min(w / unit_w, h / unit_h)
    faces = net_faces(name, cell)
    pts = [p for _, face in faces for p in face]
    minx, miny = min(p[0] for p in pts), min(p[1] for p in pts)
    ox = x + (w - unit_w * cell) / 2.0 - minx
    oy = y + (h - unit_h * cell) / 2.0 - miny
    made, labels = [], []
    for i, (kind, face) in enumerate(faces):
        fill = None
        if fills:
            fill = tint(colour or FACE_COLOURS.get(kind, FACE_COLOURS["other"]), 0.25)
        made.append(poly(sl, [(ox + px, oy + py) for px, py in face], fill=fill,
                         width=width))
        if numbers:
            cx = ox + sum(p[0] for p in face) / len(face)
            cy = oy + sum(p[1] for p in face) / len(face)
            labels.append(textbox(sl, cx - 0.25, cy - 0.17, 0.50, 0.34, str(i + 1),
                                  size=size, bold=True, color=BLACK,
                                  align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE))
    return made + labels


# --------------------------------------------------------------------------------------
# Small layout helpers shared by the session modules
# --------------------------------------------------------------------------------------

def label(sl, x, y, w, text, size=15, color=CHALK, bold=True):
    return textbox(sl, x, y, w, 0.36, text, size=size, bold=bold, color=color,
                   align=PP_ALIGN.CENTER)


def prop_row(sl, x, y, w, cells, h=0.52, size=17, head=False):
    """One row of a properties table: object | faces | edges | vertices."""
    widths = [0.40, 0.20, 0.20, 0.20]
    made = []
    cx = x
    for frac, text in zip(widths, cells):
        cw = w * frac
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, y, cw, h)
        box.fill.solid()
        box.fill.fore_color.rgb = BLUE if head else WHITE
        box.line.color.rgb = BLUE
        box.line.width = Pt(1.0)
        made.append(box)
        made.append(textbox(sl, cx, y, cw, h, text, size=size, bold=True,
                            color=WHITE if head else BLACK, align=PP_ALIGN.CENTER,
                            anchor=MSO_ANCHOR.MIDDLE))
        cx += cw
    return made


# --------------------------------------------------------------------------------------
# Composite objects: a cubby house, a tower, stacks of cubes
# --------------------------------------------------------------------------------------

def cubby(sl, x, y, w, h, roof="triangular prism", chimney=True, colour=None):
    """A cubby house fitted into the box: rectangular prism walls, a roof, and an
    optional cylinder chimney. Returns dict(walls, roof, chimney) shape lists."""
    pyramid_roof = roof == "square pyramid"
    W = 1.0 if pyramid_roof else 1.6            # a pyramid roof sits on a cube
    walls = cube(1.0) if pyramid_roof else box(1.6, 0.9, 1.0, "rectangular prism")
    wall_h = 1.0 if pyramid_roof else 0.9
    place = fit(box(W, wall_h + 0.95, 1.0), x, y + (0.25 * h if chimney else 0),
                w, h * (0.75 if chimney else 1.0))
    out = {}
    d = draw_solid(sl, walls, 0, 0, 0, 0, colour=colour, place=place)
    out["walls"] = list(d["faces"].values()) + d["hidden"]
    if roof == "square pyramid":
        top = Solid("square pyramid", [(0, 0, 0), (1.0, 0, 0), (1.0, 0, 1.0),
                                       (0, 0, 1.0), (0.5, 0.95, 0.5)],
                    [("square", [0, 1, 2, 3]), ("triangle", [0, 1, 4]),
                     ("triangle", [1, 2, 4]), ("triangle", [2, 3, 4]),
                     ("triangle", [3, 0, 4])])
    else:
        top = tri_prism(1.6, 0.95, 1.0)
    d = draw_solid(sl, top, 0, 0, 0, 0, colour=colour, place=place,
                   offset=(0, wall_h, 0))
    out["roof"] = list(d["faces"].values()) + d["hidden"]
    out["chimney"] = []
    if chimney:
        scale = place[0]
        bx, by = screen((1.15, 1.35, 0.5), *place)
        cw, ch = 0.22 * scale, 0.55 * scale
        parts = cylinder(sl, bx - cw / 2.0, by - ch, cw, ch, colour)
        out["chimney"] = [parts["body"], parts["top"], parts["back"]]
    out["place"] = place
    return out


def tower(sl, x, y, w, h, colour=None):
    """A castle tower: a cylinder with a cone on top. Returns dict(body, top)."""
    body_h = h * 0.62
    body = cylinder(sl, x, y + h - body_h, w, body_h, colour)
    rx = w / 2.0
    cap = cone(sl, x - 0.06 * w, y, w * 1.12, h - body_h + rx * 0.32 * 1.12, colour)
    return {"body": [body["body"], body["top"], body["back"]],
            "top": [cap["body"], cap["back"]]}


def cube_stack(sl, cells, x, y, w, h, colour=None):
    """Unit cubes at integer (col, row, depth) cells, drawn back-to-front so
    they overlap correctly. Returns all shapes."""
    xs = [c[0] for c in cells]
    ys = [c[1] for c in cells]
    zs = [c[2] for c in cells]
    frame = box(max(xs) + 1, max(ys) + 1, max(zs) + 1)
    place = fit(frame, x, y, w, h)
    made = []
    for cx, cy, cz in sorted(cells, key=lambda c: (-c[2], c[1], c[0])):
        d = draw_solid(sl, cube(), 0, 0, 0, 0, colour=colour, place=place,
                       offset=(cx, cy, cz), hidden=False)
        made += list(d["faces"].values())
    return made
