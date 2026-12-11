"""Build the shape-poem lesson assets in assets/shape/.

Two jobs:

1. Crop the six mentor shape poems out of the supplied "Shape Poem Examples.docx"
   images (two of the source images hold two poems side by side).
2. Render the supplied "Shape Poem.pdf" publishing template to PNG, and render a
   second copy with a worked raindrop poem written around a teardrop outline -- the
   "one I published earlier" model used in Session 14.

Run once. The PNGs are checked in; this script exists so they can be rebuilt.
    python builds/_shape_assets.py <folder holding the extracted docx media>
"""

import math
import os
import sys

import fitz
from PIL import Image, ImageDraw, ImageFont

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "assets", "shape")
SHEET_PDF = os.path.join(OUT, "Shape Poem.pdf")

FONT = "C:/Windows/Fonts/comic.ttf"
FONT_BOLD = "C:/Windows/Fonts/comicbd.ttf"
INK = (25, 35, 60)

POEM = ("cold and clear,  fat and heavy,  it slides down the glass,  "
        "racing the others - splat - gone.")
TITLE = "Raindrop"

# Teardrop outline: a circle of radius R with two tangent lines running up to a tip
# H above its centre.
R, H = 320, 620


# ------------------------------------------------------------------ mentor poems

def flatten(path):
    """Composite the transparent source PNG onto white."""
    image = Image.open(path).convert("RGBA")
    backing = Image.new("RGBA", image.size, (255, 255, 255, 255))
    return Image.alpha_composite(backing, image).convert("RGB")


def trim(image, pad=8):
    """Crop away the white margin the docx export left around each poem."""
    import numpy as np
    data = 255 - np.asarray(image).astype(int)
    ink = data.sum(axis=2)
    rows = np.where(ink.sum(axis=1) > ink.max() * 0.6)[0]
    cols = np.where(ink.sum(axis=0) > ink.max() * 0.6)[0]
    if not len(rows) or not len(cols):
        return image
    return image.crop((max(cols[0] - pad, 0), max(rows[0] - pad, 0),
                       min(cols[-1] + pad, image.width),
                       min(rows[-1] + pad, image.height)))


def save(image, name, scale=2):
    image = image.resize((image.width * scale, image.height * scale), Image.LANCZOS)
    image.save(os.path.join(OUT, name))
    print("wrote %s %s" % (name, image.size))


def clean_artefacts():
    """Paint out the clipart fragments the source document left in two poems.

    The rain poem carries a green leaf sliver down its left edge; the twist poem
    carries a pale block in its bottom corner. Neither belongs to the poem.
    """
    import numpy as np

    rain_path = os.path.join(OUT, "shape_rain.png")
    rain = np.asarray(Image.open(rain_path).convert("RGB")).copy()
    red, green, blue = (rain[..., i].astype(int) for i in range(3))
    rain[(green > red + 25) & (green > blue + 25)] = (229, 255, 254)
    image = Image.fromarray(rain)
    ImageDraw.Draw(image).rectangle((0, 480, 44, 710), fill=(229, 255, 254))
    image.save(rain_path)

    twist_path = os.path.join(OUT, "shape_twist.png")
    twist = np.asarray(Image.open(twist_path).convert("RGB")).copy()
    block = np.abs(twist.astype(int) - np.array([229, 255, 254])).sum(axis=2) < 12
    twist[block] = (255, 255, 255)
    Image.fromarray(twist).save(twist_path)


def mentor_poems(media):
    first = flatten(os.path.join(media, "image1.png"))
    save(trim(first.crop((0, 0, 381, first.height))), "shape_icecream.png")
    save(trim(first.crop((381, 0, 640, first.height))), "shape_oaktree.png")

    save(trim(flatten(os.path.join(media, "image2.png"))), "shape_rain.png")
    save(trim(flatten(os.path.join(media, "image3.png"))), "shape_twist.png")

    clean_artefacts()

    fourth = flatten(os.path.join(media, "image4.png"))
    love = trim(fourth.crop((20, 0, 340, fourth.height)))
    love = love.resize((love.width * 2, love.height * 2), Image.LANCZOS)
    # The source image overlaps a stray "Tuesday" label into the heart's top corner.
    ImageDraw.Draw(love).rectangle((470, 0, love.width, 50), fill=(255, 255, 255))
    love.save(os.path.join(OUT, "shape_love.png"))
    print("wrote shape_love.png %s" % (love.size,))
    save(trim(fourth.crop((340, 0, fourth.width, fourth.height))), "shape_rainbow.png")


# --------------------------------------------------------------- publishing sheet

def teardrop(cx, cy, steps=3000):
    """Raindrop outline, clockwise from the tip, as image-space points."""
    py = R * R / H                       # tangent points sit at (+-px, py)
    px = math.sqrt(R * R - py * py)
    start = math.atan2(py, px)
    sweep = math.pi + 2 * start          # clockwise the long way to the mirror point

    points = [(0.0, H)]
    for i in range(1, steps + 1):        # tip down the right tangent
        t = i / steps
        points.append((px * t, H + (py - H) * t))
    for i in range(1, steps + 1):        # round the circle
        angle = start - sweep * i / steps
        points.append((R * math.cos(angle), R * math.sin(angle)))
    for i in range(1, steps + 1):        # left tangent back to the tip
        t = i / steps
        points.append((-px + px * t, py + (H - py) * t))
    return [(cx + x, cy - y) for x, y in points]


def arc_lengths(points):
    lengths = [0.0]
    for (x0, y0), (x1, y1) in zip(points, points[1:]):
        lengths.append(lengths[-1] + math.hypot(x1 - x0, y1 - y0))
    return lengths


def sample(points, lengths, distance):
    """Point and tangent angle at an arc distance along the outline."""
    low, high = 0, len(lengths) - 1
    while low < high - 1:
        mid = (low + high) // 2
        if lengths[mid] <= distance:
            low = mid
        else:
            high = mid
    (x0, y0), (x1, y1) = points[low], points[min(low + 1, len(points) - 1)]
    return x0, y0, math.degrees(math.atan2(-(y1 - y0), x1 - x0))


def publishing_sheet():
    page = fitz.open(SHEET_PDF)[0].get_pixmap(dpi=150)
    blank = Image.frombytes("RGB", (page.width, page.height), page.samples)
    blank.save(os.path.join(OUT, "publishing_sheet.png"))
    print("wrote publishing_sheet.png %s" % (blank.size,))

    cx, cy = blank.width // 2, 900
    points = teardrop(cx, cy)
    lengths = arc_lengths(points)
    total = lengths[-1]

    # Largest size that still leaves a clear gap at the tip, where the two tangent
    # lines converge and glyphs from both sides would otherwise collide.
    size, font, width = 20, ImageFont.truetype(FONT, 20), 0
    for candidate in range(20, 90):
        trial = ImageFont.truetype(FONT, candidate)
        measured = sum(trial.getlength(ch) for ch in POEM)
        if measured > total * 0.88:
            break
        size, font, width = candidate, trial, measured

    sheet = blank.copy()
    pen = (total - width) / 2
    for character in POEM:
        advance = font.getlength(character)
        x, y, angle = sample(points, lengths, pen + advance / 2)
        if character != " ":
            pad = 14
            tile = Image.new("RGBA", (int(advance) + pad * 2, size + pad * 2),
                             (0, 0, 0, 0))
            ImageDraw.Draw(tile).text((pad, pad), character, font=font,
                                      fill=INK + (255,))
            tile = tile.rotate(angle, resample=Image.BICUBIC, expand=True)
            sheet.paste(tile, (int(x - tile.width / 2), int(y - tile.height / 2)), tile)
        pen += advance

    ImageDraw.Draw(sheet).text((cx, cy + R + 120), TITLE,
                               font=ImageFont.truetype(FONT_BOLD, 58),
                               fill=INK, anchor="mm")
    sheet.save(os.path.join(OUT, "publishing_sheet_example.png"))
    print("wrote publishing_sheet_example.png %s" % (sheet.size,))


if __name__ == "__main__":
    os.makedirs(OUT, exist_ok=True)
    if len(sys.argv) > 1:
        mentor_poems(sys.argv[1])
    publishing_sheet()
