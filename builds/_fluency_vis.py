"""Small drawn pictures of the manipulatives used in the early-years fluency plans
(Foundation, Year 1). Each row of _fluency_ssF_data / _fluency_ss1_data may carry a `vis`
spec; render(spec) returns PNG bytes that the scope-and-sequence builder places in the row.

Specs (all numbers are counts):
    ("tf", red, yellow=0)        ten frame (a double ten frame when the total passes 10)
    ("ff", n)                    five frame
    ("dots", n)                  dice / standard dot pattern, 1-10
    ("dom", a, b)                domino
    ("track", start, end, [marked])        number track
    ("line", start, end, [(from, to), ...]) number line with jumps
    ("ppw", whole, part, part)   part-part-whole mat; use "?" for the unknown
    ("plates", groups, per)      equal groups on plates
    ("array", rows, cols)        array of counters
    ("rek", top, bottom)         rekenrek: beads pushed across on each row of 10
    ("tens", tens, ones)         tens sticks and ones dots
    ("coins", n)                 $1 coins
    ("pattern", "ABAB")          repeating pattern of coloured shapes (? = missing)
    ("cubes", a, b)              two cube towers to compare
"""

import io

from PIL import Image, ImageChops, ImageDraw, ImageFont

W, H = 360, 180
RED, YEL, BLUE, GREEN, GREY, INK = "#D8321F", "#F2C200", "#1F77B4", "#469947", "#B9B9B9", "#333333"
SHAPES = {"A": ("circle", RED), "B": ("square", BLUE), "C": ("triangle", GREEN),
          "D": ("circle", YEL)}


def _font(size):
    for name in ("arialbd.ttf", "arial.ttf", "DejaVuSans-Bold.ttf"):
        try:
            return ImageFont.truetype(name, size)
        except OSError:
            continue
    return ImageFont.load_default()


def _text(d, xy, s, size=22, fill=INK, anchor="mm"):
    d.text(xy, str(s), font=_font(size), fill=fill, anchor=anchor)


def _dot(d, cx, cy, r, fill):
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=fill, outline=INK, width=2)


def _frame(d, x, y, cols, rows, cell, fills):
    for i in range(cols * rows):
        r, c = divmod(i, cols)
        x0, y0 = x + c * cell, y + r * cell
        d.rectangle([x0, y0, x0 + cell, y0 + cell], outline=INK, width=3)
        if i < len(fills) and fills[i]:
            _dot(d, x0 + cell / 2, y0 + cell / 2, cell * 0.34, fills[i])


def _tf(d, red, yellow=0):
    fills = [RED] * red + [YEL] * yellow
    if len(fills) <= 10:
        cell = 60
        _frame(d, (W - 5 * cell) / 2, (H - 2 * cell) / 2, 5, 2, cell, fills)
    else:
        cell = 34
        _frame(d, 10, (H - 2 * cell) / 2, 5, 2, cell, fills[:10])
        _frame(d, W - 10 - 5 * cell, (H - 2 * cell) / 2, 5, 2, cell, fills[10:])


def _ff(d, n):
    cell = 62
    _frame(d, (W - 5 * cell) / 2, (H - cell) / 2, 5, 1, cell, [RED] * n)


PIPS = {1: [(1, 1)], 2: [(0, 0), (2, 2)], 3: [(0, 0), (1, 1), (2, 2)],
        4: [(0, 0), (2, 0), (0, 2), (2, 2)], 5: [(0, 0), (2, 0), (1, 1), (0, 2), (2, 2)],
        6: [(0, 0), (2, 0), (0, 1), (2, 1), (0, 2), (2, 2)]}


def _die(d, x, y, size, n, colour=RED):
    d.rounded_rectangle([x, y, x + size, y + size], radius=14, outline=INK, width=3, fill="white")
    step = size / 4
    for gx, gy in PIPS[n]:
        _dot(d, x + step * (gx + 1), y + step * (gy + 1), size * 0.09, colour)


def _dots(d, n):
    if n <= 6:
        _die(d, (W - 130) / 2, (H - 130) / 2, 130, n) if n else None
    else:
        a = 5 if n > 5 else n
        _die(d, 40, 30, 120, a)
        _die(d, 200, 30, 120, n - a, BLUE)


def _dom(d, a, b):
    x, y, w, h = 40, 40, 280, 100
    d.rounded_rectangle([x, y, x + w, y + h], radius=16, outline=INK, width=3, fill="white")
    d.line([x + w / 2, y + 10, x + w / 2, y + h - 10], fill=INK, width=3)
    for n, x0 in ((a, x), (b, x + w / 2)):
        step = 100 / 4
        for gx, gy in PIPS.get(n, []):
            _dot(d, x0 + 20 + step * (gx + 1), y + step * (gy + 0.5) + 12, 9, INK)


def _track(d, start, end, marked=()):
    n = end - start + 1
    cell = min(60, (W - 20) / n)
    x = (W - cell * n) / 2
    y = (H - cell) / 2
    for i in range(n):
        v = start + i
        x0 = x + i * cell
        fill = YEL if v in marked else "white"
        d.rectangle([x0, y, x0 + cell, y + cell], outline=INK, width=2, fill=fill)
        _text(d, (x0 + cell / 2, y + cell / 2), v, size=int(cell * 0.45))


def _line(d, start, end, hops=()):
    y = 130
    x0, x1 = 20, W - 20
    d.line([x0, y, x1, y], fill=INK, width=3)
    span = end - start
    label = 1 if span <= 10 else (2 if span <= 20 else (5 if span <= 50 else 10))
    tick = 1 if span <= 30 else label
    pos = lambda v: x0 + (v - start) / span * (x1 - x0)
    for v in range(start, end + 1):
        if (v - start) % tick:
            continue
        tall = (v - start) % label == 0
        d.line([pos(v), y - (10 if tall else 5), pos(v), y + (10 if tall else 5)], fill=INK, width=2)
        if tall:
            _text(d, (pos(v), y + 26), v, size=18)
    for a, b in hops:
        xa, xb = pos(a), pos(b)
        top = y - 40 - min(40, abs(xb - xa) / 3)
        d.arc([min(xa, xb), top, max(xa, xb), y + (y - top) - 60], 180, 360, fill=RED, width=4)
        tip = xb
        d.polygon([(tip, y - 6), (tip - 7 if xb > xa else tip + 7, y - 20),
                   (tip + 7 if xb > xa else tip - 7, y - 16)], fill=RED)
        _text(d, ((xa + xb) / 2, top - 8), ("+" if b > a else "−") + str(abs(b - a)), size=18,
              fill=RED)


def _ppw(d, whole, a, b):
    d.rounded_rectangle([100, 10, 260, 70], radius=12, outline=INK, width=3, fill="#EAF2FB")
    _text(d, (180, 40), whole, size=30)
    for x, v in ((30, a), (200, b)):
        d.rounded_rectangle([x, 100, x + 130, 170], radius=12, outline=INK, width=3,
                            fill="#FFF8DC")
        _text(d, (x + 65, 135), v, size=30)
    d.line([150, 70, 95, 100], fill=INK, width=3)
    d.line([210, 70, 265, 100], fill=INK, width=3)


def _plates(d, groups, per):
    groups = max(1, groups)
    size = min(110, (W - 20) / groups - 10)
    gap = (W - groups * size) / (groups + 1)
    for g in range(groups):
        x = gap + g * (size + gap)
        y = (H - size) / 2
        d.ellipse([x, y, x + size, y + size], outline=INK, width=3, fill="#F4F4F4")
        cols = 2 if per <= 4 else 3
        r = size * (0.12 if per <= 4 else 0.09)
        for i in range(per):
            rr, cc = divmod(i, cols)
            rows = (per + cols - 1) // cols
            cx = x + size / 2 + (cc - (cols - 1) / 2) * r * 2.6
            cy = y + size / 2 + (rr - (rows - 1) / 2) * r * 2.6
            _dot(d, cx, cy, r, RED)


def _array(d, rows, cols):
    r = min(14, 70 / max(rows, cols))
    step = r * 2.8
    x0 = (W - step * (cols - 1)) / 2
    y0 = (H - step * (rows - 1)) / 2
    for i in range(rows):
        for j in range(cols):
            _dot(d, x0 + j * step, y0 + i * step, r, RED)


def _rek(d, top, bottom):
    for row, n in ((0, top), (1, bottom)):
        y = 60 + row * 60
        d.line([10, y, W - 10, y], fill=INK, width=3)
        for i in range(10):  # beads pushed left (the count) sit together on the left
            colour = RED if i < 5 else "white"
            x = 28 + i * 22 if i < n else W - 28 - (9 - i) * 22
            _dot(d, x, y, 10, colour)
    d.rectangle([5, 30, W - 5, 150], outline=INK, width=3)


def _tens(d, tens, ones):
    x = 20
    for _ in range(tens):
        d.rectangle([x, 25, x + 18, 155], outline=INK, width=2, fill=BLUE)
        for k in range(1, 10):
            d.line([x, 25 + k * 13, x + 18, 25 + k * 13], fill="white", width=1)
        x += 28
    x += 10
    for i in range(ones):
        rr, cc = divmod(i, 2)
        _dot(d, x + cc * 28 + 12, 40 + rr * 28, 11, RED)


def _coins(d, n):
    per_row = 5
    for i in range(n):
        rr, cc = divmod(i, per_row)
        cx, cy = 50 + cc * 65, 50 + rr * 70
        d.ellipse([cx - 28, cy - 28, cx + 28, cy + 28], outline="#8A6D00", width=3, fill="#E8C547")
        _text(d, (cx, cy), "$1", size=18)


def _pattern(d, seq):
    n = len(seq)
    step = min(60, (W - 20) / n)
    x = (W - step * n) / 2 + step / 2
    for ch in seq:
        cy = H / 2
        if ch == "?":
            d.rectangle([x - 22, cy - 22, x + 22, cy + 22], outline=INK, width=3)
            _text(d, (x, cy), "?", size=26)
        else:
            shape, colour = SHAPES[ch]
            if shape == "circle":
                d.ellipse([x - 20, cy - 20, x + 20, cy + 20], fill=colour, outline=INK, width=2)
            elif shape == "square":
                d.rectangle([x - 19, cy - 19, x + 19, cy + 19], fill=colour, outline=INK, width=2)
            else:
                d.polygon([(x, cy - 22), (x - 21, cy + 18), (x + 21, cy + 18)], fill=colour,
                          outline=INK)
        x += step


def _cubes(d, a, b):
    size = min(26, 150 / max(a, b, 1))
    for col, (n, colour) in enumerate(((a, RED), (b, BLUE))):
        x = 110 + col * 100
        for i in range(n):
            y = 165 - (i + 1) * size
            d.rectangle([x, y, x + size * 1.6, y + size], fill=colour, outline=INK, width=2)
        _text(d, (x + size * 0.8, 172), n, size=16)


DRAW = {"tf": _tf, "ff": _ff, "dots": _dots, "dom": _dom, "track": _track, "line": _line,
        "ppw": _ppw, "plates": _plates, "array": _array, "rek": _rek, "tens": _tens,
        "coins": _coins, "pattern": _pattern, "cubes": _cubes}


def render(spec, crop=True):
    kind, *args = spec
    img = Image.new("RGB", (W, H), "white")
    DRAW[kind](ImageDraw.Draw(img), *args)
    if crop:  # trim the white margin so the drawing fills the space it is given
        box = ImageChops.difference(img, Image.new("RGB", img.size, "white")).getbbox()
        if box:
            pad = 8
            img = img.crop((max(0, box[0] - pad), max(0, box[1] - pad),
                            min(W, box[2] + pad), min(H, box[3] + pad)))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    return buf


if __name__ == "__main__":  # contact sheet for checking the drawings
    import sys
    specs = [("tf", 7), ("tf", 8, 5), ("ff", 3), ("dots", 5), ("dots", 8), ("dom", 3, 4),
             ("track", 1, 10, [4, 7]), ("line", 0, 20, [(8, 10), (10, 13)]),
             ("ppw", 7, 4, "?"), ("plates", 3, 4), ("array", 2, 5), ("rek", 7, 3),
             ("tens", 2, 6), ("coins", 7), ("pattern", "ABAB?"), ("cubes", 6, 4),
             ("line", 0, 100, [(34, 54)]), ("plates", 4, 2)]
    sheet = Image.new("RGB", (W * 3 + 40, (H + 20) * 6 + 20), "#DDDDDD")
    for i, s in enumerate(specs):
        im = Image.open(render(s, crop=False))
        sheet.paste(im, (10 + (i % 3) * (W + 10), 10 + (i // 3) * (H + 20)))
    sheet.save(sys.argv[1])


def describe(spec):
    """The picture in words, for the scope and sequence embedded in the CATCH prompt: the
    slide builder draws it from this, the same way render() draws it in the Word document."""
    kind, *a = spec
    if kind == "tf":
        red, yellow = a[0], (a[1] if len(a) > 1 else 0)
        frame = "double ten frame" if red + yellow > 10 else "ten frame"
        return f"{frame}, {red} red" + (f" and {yellow} yellow" if yellow else "") + " counters"
    if kind == "ff":
        return f"five frame, {a[0]} red counters"
    if kind == "dots":
        n = a[0]
        return (f"dice showing {n}" if n <= 6 else
                f"two dice, {5 if n > 5 else n} red and {n - (5 if n > 5 else n)} blue ({n} dots)")
    if kind == "dom":
        return f"domino with {a[0]} and {a[1]}"
    if kind == "track":
        marked = a[2] if len(a) > 2 else []
        return (f"number track {a[0]} to {a[1]}"
                + (", " + " and ".join(map(str, marked)) + " shaded" if marked else ""))
    if kind == "line":
        hops = a[2] if len(a) > 2 else []
        return (f"number line {a[0]} to {a[1]}" + ("" if not hops else ", jumps " + ", ".join(
            f"{x} to {y} ({'+' if y > x else '-'}{abs(y - x)})" for x, y in hops)))
    if kind == "ppw":
        return f"part-part-whole mat: whole {a[0]}, parts {a[1]} and {a[2]}"
    if kind == "plates":
        return f"{a[0]} plates with {a[1]} counters on each"
    if kind == "array":
        return f"array of counters, {a[0]} rows of {a[1]}"
    if kind == "rek":
        return f"rekenrek, {a[0]} beads on the top row and {a[1]} on the bottom"
    if kind == "tens":
        return f"{a[0]} tens sticks and {a[1]} ones"
    if kind == "coins":
        return f"{a[0]} $1 coins"
    if kind == "pattern":
        names = {k: f"{c} {s}" for k, (s, c) in
                 {"A": ("circle", "red"), "B": ("square", "blue"), "C": ("triangle", "green"),
                  "D": ("circle", "yellow")}.items()}
        return "repeating pattern: " + ", ".join(names.get(ch, "blank box with ?") for ch in a[0])
    if kind == "cubes":
        return f"two cube towers, {a[0]} red and {a[1]} blue"
    raise ValueError(f"no description for picture kind {kind!r}")
