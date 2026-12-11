"""Shared frames for the CATCH 'Introduction to Slides & Fluency' deck.

Ten short Daily Review + Number Fluency blocks that teach students what the CATCH
symbols mean and how to set out the Fluency grid book. Built on the CATCH template
through _catch_lib / _catch_frames, modelled on the school's own Week 3 intro deck
(photos of a ruled grid book and two whiteboards live in assets/catch/intro).

Every reveal is an on-slide Appear click; notes carry CLICK n blocks and the
closing ANIMATION line that scripts/check_catch_deck.py checks.
"""

import os

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

import _catch_lib as L
import _catch_frames as F
from _catch_lib import (
    BLACK, CHALK, GREEN, WHITE, add_shape, capture, click_note, click_reveal,
    clone_slide, icon, notes, one, set_runs, textbox, white_slide,
)

INTRO = os.path.join(L.ICONS, "intro")

NAVY = RGBColor(0x0B, 0x1F, 0x3A)
BLUE = RGBColor(0x2E, 0x75, 0xB6)
PURPLE = RGBColor(0x5E, 0x50, 0xA8)
OPTION_FILLS = [NAVY, BLUE, PURPLE, RGBColor(0x1E, 0x6B, 0x52)]
CREAM = RGBColor(0xFF, 0xF2, 0xCC)
CREAM_LINE = RGBColor(0x40, 0x40, 0x40)
GRID = RGBColor(0xB4, 0xC2, 0xCC)
MARGIN = RGBColor(0xD3, 0x2F, 0x2F)
PENCIL = RGBColor(0x40, 0x40, 0x40)
RENAME = RGBColor(0xC0, 0x39, 0x2B)
TICK_GREEN = RGBColor(0x2E, 0x8B, 0x3E)
TIER_NAME = {"mild": "Mild", "warm": "Warm", "spicy": "Spicy"}


# --------------------------------------------------------------------------------------
# Small pieces
# --------------------------------------------------------------------------------------

def any_icon(sl, name, x, y, size):
    """A CATCH icon by name; 'optional' is drawn, the rest are PNGs."""
    if name == "optional":
        L.optional_icon(sl, x, y, size)
        return None
    return icon(sl, name, x, y, size)


def centred_icon(sl, name, cx, y, size):
    """An icon centred on cx - the gauges are twice as wide as they are tall."""
    pic = any_icon(sl, name, cx - size / 2.0, y, size)
    if pic is not None:
        pic.left = int(cx * 914400 - pic.width / 2)
    return pic


def photo(sl, name, x, y, h, w=None):
    """A school photo fitted inside a w x h box (centred across the box width)."""
    pic = sl.shapes.add_picture(os.path.join(INTRO, name), Inches(x), Inches(y),
                                height=Inches(h))
    if w is not None and pic.width > Inches(w):
        ratio = Inches(w) / float(pic.width)
        pic.width, pic.height = Inches(w), int(pic.height * ratio)
    if w is not None:
        pic.left = int(Inches(x) + (Inches(w) - pic.width) / 2)
    return pic


def bar(sl, x, y, w, h, text, fill, size=24, color=WHITE, bold=True):
    """A filled rounded bar with centred text (option bars, chips, cards)."""
    shape = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.08)
    para = tf.paragraphs[0]
    para.alignment = PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = L.FONT
    run.font.color.rgb = color
    return shape


def ring(sl, x, y, w, h, color=GREEN, width=5.0):
    """An unfilled outline - the 'this one' highlight used on every reveal."""
    shape = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    shape.fill.background()
    shape.line.color.rgb = color
    shape.line.width = Pt(width)
    return shape


def cream_box(sl, x, y, w, h, lines, size=28):
    """The yellow 'do it now' action box from the school's intro deck."""
    shape = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = CREAM
    shape.line.color.rgb = CREAM_LINE
    shape.line.width = Pt(1.5)
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    if isinstance(lines, str):
        lines = [lines]
    for i, line in enumerate(lines):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = True
        run.font.name = L.FONT
        run.font.color.rgb = BLACK
    return shape


def note_block(say, do=None, clicks=(), teacher=None, count=True):
    """CATCH speaker notes: SAY / DO / CLICK n / ANIMATION / TEACHER NOTES.

    clicks: one line per click, numbered here. A tuple (first, last, text)
    writes a range block "CLICK a to b - text" for identical reveals.
    count=False leaves the closing ANIMATION line to a frame that adds its own.
    """
    lines = ["SAY:"] + ["- " + s for s in say]
    if do:
        lines += ["", "DO:"] + ["- " + d for d in do]
    total = 0
    if clicks:
        lines.append("")
        for item in clicks:
            if isinstance(item, tuple):
                first, last, text = item
                lines.append("CLICK %d to %d - %s" % (first, last, text))
                total = last
            else:
                total += 1
                lines.append("CLICK %d - %s" % (total, item))
    if teacher:
        lines += ["", "TEACHER NOTES:"] + teacher
    if clicks and count:
        lines += ["", click_note(total)]
    return lines


# --------------------------------------------------------------------------------------
# Grid book page - squared paper with the school's red margins
# --------------------------------------------------------------------------------------

def _line(sl, x1, y1, x2, y2, color, width):
    conn = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                   Inches(x2), Inches(y2))
    conn.line.color.rgb = color
    conn.line.width = Pt(width)
    return conn


class GridBook(object):
    """A page of the Fluency grid book drawn as squared paper.

    Items (drawn now, or handed to step() to become one click):
      ("t", row, col, text, opts)   writing in a cell; opts: span, size, color,
                                     align ("c" or "l"), small (renamed digit
                                     written small at the top of the box)
      ("v", col)                     a red margin line down the left of col
      ("h", row, c0, c1, color)      a line along the top of row, cols c0..c1
      ("vs", col, r0, r1, color)     a short vertical line (division bracket)
      ("box", row, c0, c1, color)    a box round an answer
      ("x", row, col)                a cross-out stroke through a digit
      ("dot", row, col, color)       a drawn counter in one box
      ("stick", row, col, color)     a ten drawn as a stick in one box
      ("ring", r0, c0, r1, c1, color)  a loop round a group of boxes
    """

    def __init__(self, sl, x, y, cols, rows, cell, paper="grid"):
        self.sl, self.x, self.y = sl, x, y
        self.cols, self.rows, self.cell = cols, rows, cell
        w, h = cols * cell, rows * cell
        page = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
        page.fill.solid()
        page.fill.fore_color.rgb = WHITE
        page.line.color.rgb = GRID
        if paper == "whiteboard":
            # a mini whiteboard (Years 1-2 fluency): a thick grey frame, no lines
            page.line.color.rgb = RGBColor(0x59, 0x59, 0x59)
            page.line.width = Pt(6.0)
            return
        if paper == "blank":
            # a blank scrapbook page (Years 1-2): no squares; the cell grid
            # only places the drawing and writing
            page.line.width = Pt(2.0)
            return
        for c in range(cols + 1):
            _line(sl, x + c * cell, y, x + c * cell, y + h, GRID, 0.75)
        for r in range(rows + 1):
            _line(sl, x, y + r * cell, x + w, y + r * cell, GRID, 0.75)

    def draw(self, items):
        sl, cell = self.sl, self.cell
        made = []
        for item in items:
            kind = item[0]
            if kind == "t":
                _, r, c, text, opts = (item + ({},))[:5]
                span = opts.get("span", 1)
                size = opts.get("size", cell * 72 * 0.62)
                cx, cy = self.x + c * cell, self.y + r * cell
                if opts.get("corner"):
                    made.append(textbox(
                        sl, cx + 0.01, cy - 0.02, cell * 0.5, cell * 0.5, text,
                        size=size * 0.58, bold=True, color=opts.get("color", RENAME),
                        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, wrap=False))
                elif opts.get("small"):
                    made.append(textbox(
                        sl, cx, cy - cell * 0.30, cell * span, cell * 0.45, text,
                        size=size * 0.62, bold=True, color=opts.get("color", RENAME),
                        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, wrap=False))
                else:
                    made.append(textbox(
                        sl, cx, cy, cell * span, cell, text, size=size,
                        bold=opts.get("bold", False), color=opts.get("color", PENCIL),
                        align=PP_ALIGN.LEFT if opts.get("align") == "l"
                        else PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.MIDDLE, wrap=False))
            elif kind == "v":
                x = self.x + item[1] * cell
                made.append(_line(sl, x, self.y, x, self.y + self.rows * cell,
                                  MARGIN, 2.25))
            elif kind == "h":
                _, r, c0, c1 = item[:4]
                color = item[4] if len(item) > 4 else PENCIL
                width = item[5] if len(item) > 5 else 2.25
                y = self.y + r * cell
                made.append(_line(sl, self.x + c0 * cell, y, self.x + (c1 + 1) * cell,
                                  y, color, width))
            elif kind == "vs":
                _, c, r0, r1 = item[:4]
                color = item[4] if len(item) > 4 else PENCIL
                x = self.x + c * cell
                made.append(_line(sl, x, self.y + r0 * cell, x,
                                  self.y + (r1 + 1) * cell, color, 2.25))
            elif kind == "box":
                _, r, c0, c1 = item[:4]
                color = item[4] if len(item) > 4 else TICK_GREEN
                shape = add_shape(sl, MSO_SHAPE.RECTANGLE,
                                  self.x + c0 * cell + 0.03, self.y + r * cell + 0.03,
                                  (c1 - c0 + 1) * cell - 0.06, cell - 0.06)
                shape.fill.background()
                shape.line.color.rgb = color
                shape.line.width = Pt(2.5)
                made.append(shape)
            elif kind == "x":
                _, r, c = item
                cx, cy = self.x + c * cell, self.y + r * cell
                made.append(_line(sl, cx + cell * 0.2, cy + cell * 0.8,
                                  cx + cell * 0.8, cy + cell * 0.2, RENAME, 2.0))
            elif kind == "dot":
                # a drawn counter in one box (Years 1-2 draw, then write)
                _, r, c = item[:3]
                color = item[3] if len(item) > 3 else BLUE
                d = cell * 0.62
                shape = add_shape(sl, MSO_SHAPE.OVAL,
                                  self.x + c * cell + (cell - d) / 2,
                                  self.y + r * cell + (cell - d) / 2, d, d)
                shape.fill.solid()
                shape.fill.fore_color.rgb = color
                shape.line.fill.background()
                made.append(shape)
            elif kind == "stick":
                # a ten drawn as a tall stick filling one box
                _, r, c = item[:3]
                shape = add_shape(sl, MSO_SHAPE.RECTANGLE,
                                  self.x + c * cell + cell * 0.36,
                                  self.y + r * cell + cell * 0.08,
                                  cell * 0.28, cell * 0.84)
                shape.fill.solid()
                shape.fill.fore_color.rgb = item[3] if len(item) > 3 else PURPLE
                shape.line.fill.background()
                made.append(shape)
            elif kind == "ring":
                # a loop drawn round a group of boxes (groups of / shared between)
                _, r0, c0, r1, c1 = item[:5]
                shape = add_shape(sl, MSO_SHAPE.OVAL,
                                  self.x + c0 * cell - cell * 0.10,
                                  self.y + r0 * cell - cell * 0.10,
                                  (c1 - c0 + 1) * cell + cell * 0.20,
                                  (r1 - r0 + 1) * cell + cell * 0.20)
                shape.fill.background()
                shape.line.color.rgb = item[5] if len(item) > 5 else PENCIL
                shape.line.width = Pt(2.25)
                made.append(shape)
            elif kind == "scribble":
                # a messy scribble over a mistake (the 'find the mistakes' page)
                _, r, c0, c1 = item[:4]
                x0, x1 = self.x + c0 * cell, self.x + (c1 + 1) * cell
                top, bottom = self.y + r * cell + cell * 0.2, self.y + r * cell + cell * 0.8
                n = 2 * (c1 - c0 + 1) + 2
                for k in range(n):
                    xa = x0 + (x1 - x0) * k / float(n)
                    xb = x0 + (x1 - x0) * (k + 1) / float(n)
                    ya, yb = (top, bottom) if k % 2 else (bottom, top)
                    made.append(_line(sl, xa, ya, xb, yb, PENCIL, 1.75))
            else:
                raise ValueError("unknown grid item %r" % (kind,))
        return made


def cells(row, col, text, **opts):
    """One grid item per character, so every digit sits in its own box."""
    return [("t", row, col + i, ch, dict(opts)) for i, ch in enumerate(text)
            if ch != " "]


# --------------------------------------------------------------------------------------
# Daily Review frames
# --------------------------------------------------------------------------------------

LEGEND_ROWS = {
    # template slide: rows of shape ids, top to bottom, one click each
    5: [("779", "782"), ("781", "783"), ("784", "785"), ("780", "786")],
    6: [("794", "795", "796", "799"), ("797", "800"), ("798", "801")],
    7: [("813", "814"), ("812", "815"), ("809", "816")],
}


def legend(prs, base, note_lines):
    """The template's icon legend, now visible, one symbol row per click."""
    sl = clone_slide(prs, base)
    steps = [[one(sl, sid) for sid in row] for row in LEGEND_ROWS[base]]
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines))
    return sl


def choice(prs, title, options, correct, note_lines, shown=None,
           option_icons=None, response="whiteboard", prompt=None):
    """'What does this symbol mean?' - a big symbol, A/B/C bars, click = answer.

    shown: icon name drawn large in the middle. option_icons: an icon above
    each bar instead (the 'which symbol would you see?' form).
    """
    sl = white_slide(prs, title, icon_name=response)
    if prompt:
        textbox(sl, 0.85, 1.45, 11.0, 0.55, prompt, size=22, bold=True, color=CHALK)
    n = len(options)
    bw, gap = (3.6, 0.6) if n <= 3 else (2.8, 0.35)
    left = (13.333 - (n * bw + (n - 1) * gap)) / 2.0
    if shown:
        size = 3.2 if shown not in ("mild", "warm", "spicy") else 2.6
        centred_icon(sl, shown, 13.333 / 2.0, 2.10, size)
        bar_y = 5.55
    else:
        bar_y = 5.0
    reveal = []
    for i, text in enumerate(options):
        x = left + i * (bw + gap)
        if option_icons:
            isize = 1.9
            centred_icon(sl, option_icons[i], x + bw / 2.0, 2.55, isize)
        bar(sl, x, bar_y, bw, 0.95, "%s   %s" % ("ABCD"[i], text) if text else "ABCD"[i],
            OPTION_FILLS[i], size=24)
        if i == correct:
            reveal = capture(sl, lambda x=x: [
                ring(sl, x - 0.10, bar_y - 0.10, bw + 0.20, 1.15),
                icon(sl, "tick", x + bw - 0.55, bar_y - 0.62, 0.62)])
    click_reveal(sl, [reveal])
    notes(sl, "\n".join(note_lines))
    return sl


def match_slide(prs, title, rows, note_lines, response="whiteboard", prompt=None,
                icon_h=0.95):
    """Symbols down the left (mixed order); each click writes what it means.

    rows: [(icon name, answer text)]. Answers sit in their own column.
    """
    sl = white_slide(prs, title, icon_name=response)
    if prompt:
        textbox(sl, 0.85, 1.45, 11.0, 0.55, prompt, size=22, bold=True, color=CHALK)
    top = 2.15 if prompt else 1.75
    step_h = min(1.25, (6.85 - top) / float(len(rows)))
    steps = []
    for i, (name, answer) in enumerate(rows):
        y = top + i * step_h
        any_icon(sl, name, 1.35, y, icon_h)
        textbox(sl, 3.35, y, 0.60, icon_h, "%d." % (i + 1), size=24, bold=True,
                color=CHALK, anchor=MSO_ANCHOR.MIDDLE)
        steps.append(capture(sl, lambda y=y, answer=answer: textbox(
            sl, 4.05, y, 8.6, icon_h, answer, size=24, bold=True, color=GREEN,
            anchor=MSO_ANCHOR.MIDDLE)))
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines))
    return sl


def list_reveal(prs, title, items, note_lines, response="teacher", heading=None,
                photo_name=None, size=22, chip_fill=None):
    """Numbered points revealed one per click, with an optional photo on the right.

    items: [(bold lead, rest)] or [(bold lead, rest, icon name)].
    """
    sl = white_slide(prs, title, icon_name=response)
    width = 6.4 if photo_name else 11.6
    top = 1.55
    if heading:
        textbox(sl, 0.85, top, width, 0.60, heading, size=26, bold=True, color=BLACK)
        top += 0.75
    if photo_name:
        photo(sl, photo_name, 7.75, 1.50, 5.40, w=5.15)
    step_h = min(1.45, (6.95 - top) / float(len(items)))
    steps = []
    for i, item in enumerate(items):
        lead, rest = item[0], item[1]
        y = top + i * step_h

        def draw(y=y, lead=lead, rest=rest, item=item, i=i):
            made = [bar(sl, 0.85, y + 0.08, 0.62, 0.62, str(i + 1),
                        chip_fill or L.ORANGE, size=22)]
            x = 1.65
            if len(item) > 2:
                any_icon(sl, item[2], x, y + 0.02, 0.74)
                x += 1.05
            box = textbox(sl, x, y, 0.85 + width - x, step_h - 0.05, "", size=size)
            para = box.text_frame.paragraphs[0]
            for text, bold in ((lead + " ", True), (rest, False)):
                run = para.add_run()
                run.text = text
                run.font.size = Pt(size)
                run.font.bold = bold
                run.font.name = L.FONT
                run.font.color.rgb = BLACK
            made.append(box)
            return made
        steps.append(capture(sl, draw))
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines))
    return sl


def sequence_slide(prs, title, cards, order, note_lines, response="turntalk",
                   prompt=None):
    """Cards shown in a mixed order; each click numbers the next one in sequence.

    cards: [(text, icon name)] in the MIXED order shown. order: card indexes in
    the correct sequence (kept here and in the notes, never on the slide face).
    """
    sl = white_slide(prs, title, icon_name=response)
    if prompt:
        textbox(sl, 0.85, 1.45, 11.0, 0.55, prompt, size=22, bold=True, color=CHALK)
    cw, ch, gx, gy = 3.70, 1.95, 0.35, 0.40
    spots = []
    for i, (text, name) in enumerate(cards):
        x = 0.85 + (i % 3) * (cw + gx)
        y = 2.35 + (i // 3) * (ch + gy)
        card = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, cw, ch)
        card.fill.solid()
        card.fill.fore_color.rgb = L.LIGHTBLUE
        card.line.color.rgb = BLUE
        card.line.width = Pt(1.5)
        any_icon(sl, name, x + 0.25, y + 0.50, 0.95)
        textbox(sl, x + 1.35, y + 0.15, cw - 1.45, ch - 0.30, text, size=24,
                bold=True, color=BLACK, anchor=MSO_ANCHOR.MIDDLE)
        spots.append((x, y))
    steps = []
    for place, index in enumerate(order):
        x, y = spots[index]
        steps.append(capture(sl, lambda x=x, y=y, place=place: [
            bar(sl, x + cw - 0.55, y - 0.25, 0.75, 0.75, str(place + 1), GREEN,
                size=26)]))
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines))
    return sl


def whiteboard_compare(prs, note_lines):
    """Turn & Talk: two real whiteboards side by side; the click rings the neat one."""
    sl = white_slide(prs, "Turn & Talk: Which whiteboard is better? Why?",
                     icon_name="turntalk")
    photo(sl, "whiteboard_messy.png", 0.60, 1.80, 3.70, w=5.6)
    neat = photo(sl, "whiteboard_neat.png", 7.10, 1.80, 3.70, w=5.6)
    for x, letter in ((0.60, "A"), (7.10, "B")):
        bar(sl, x, 5.90, 0.75, 0.75, letter, OPTION_FILLS["AB".index(letter)], size=26)
    nx, ny = neat.left / 914400.0, neat.top / 914400.0
    nw, nh = neat.width / 914400.0, neat.height / 914400.0
    reveal = capture(sl, lambda: [
        ring(sl, nx - 0.12, ny - 0.12, nw + 0.24, nh + 0.24),
        textbox(sl, 8.00, 5.85, 5.0, 1.0,
                ["One answer. Big and neat.", "Easy to read from the front."],
                size=20, bold=True, color=GREEN)])
    click_reveal(sl, [reveal])
    notes(sl, "\n".join(note_lines))
    return sl


def routine_slide(prs, title, question, answer, note_lines):
    """Whiteboard routine practice: the question, the three cue chips, the answer."""
    sl = white_slide(prs, title, icon_name="whiteboard")
    textbox(sl, 0.85, 1.75, 11.6, 1.40, question, size=60, bold=True, color=BLACK,
            align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    steps = []
    for i, cue in enumerate(("Write it...", "Chin it...", "Show me!")):
        x = 1.35 + i * 3.75
        steps.append(capture(sl, lambda x=x, cue=cue, i=i: [
            bar(sl, x, 3.65, 3.25, 1.05, cue, OPTION_FILLS[i], size=30)]))
    steps.append(capture(sl, lambda: [
        textbox(sl, 0.85, 5.15, 11.6, 1.30, answer, size=54, bold=True, color=GREEN,
                align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)]))
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines))
    return sl


def bands_slide(prs, title, rows, note_lines, response="teacher"):
    """Mild / Warm / Spicy explained, one band per click (same bands as Your Turn)."""
    sl = white_slide(prs, title, icon_name=response)
    steps = []
    y = 1.60
    for tier, label, lines in rows:
        steps.append(F.band_panel(sl, 0.60, y, 12.15, 1.62, tier, label, lines=lines,
                                  line_size=22, show_tier=False))
        y += 1.78
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines))
    return sl


# --------------------------------------------------------------------------------------
# Number Fluency frames
# --------------------------------------------------------------------------------------

def photo_step(prs, step, instruction, action, photo_name, note_lines,
               title="Setting out your Maths Book"):
    """One set-up step: the instruction, the yellow 'do it now' box, the photo."""
    sl = white_slide(prs, title, icon_name="gridbook")
    box = textbox(sl, 0.85, 1.75, 6.30, 2.10, "", size=28)
    para = box.text_frame.paragraphs[0]
    for text, bold in ((step + ": ", True), (instruction, False)):
        run = para.add_run()
        run.text = text
        run.font.size = Pt(28)
        run.font.bold = bold
        run.font.name = L.FONT
        run.font.color.rgb = BLACK
    photo(sl, photo_name, 7.75, 1.50, 5.40, w=5.15)
    action_box = capture(sl, lambda: [cream_box(sl, 0.85, 4.25, 5.90, 2.10, action)])
    click_reveal(sl, [action_box])
    notes(sl, "\n".join(note_lines))
    return sl


def model_slide(prs, title, steps, note_lines, grid=(15, 11, 0.42), base=(),
                response="gridbook", topic=None, text_size=20, paper="grid"):
    """A worked set-out: step chips on the left, the grid book page on the right.

    steps: [(chip label, instruction, grid items)] - each is one click, the
    instruction and its marks on the page appearing together.
    """
    sl = white_slide(prs, title, icon_name=response)
    cols, rows, cell = grid
    gx = 13.333 - 0.45 - cols * cell
    gy = 1.55
    page = GridBook(sl, gx, gy, cols, rows, cell, paper)
    page.draw(list(base))
    left_w = gx - 0.85 - 0.30
    top = 1.60
    if topic:
        bar(sl, 0.85, top, left_w, 0.70, topic, CREAM, size=26, color=BLACK)
        top += 0.90
    step_h = min(1.10, (6.95 - top) / float(len(steps)))
    clicks = []
    for i, (label, text, items) in enumerate(steps):
        y = top + i * step_h

        def draw(y=y, label=label, text=text, items=items):
            made = [bar(sl, 0.85, y + 0.04, 1.30, 0.52, label, L.ORANGE, size=16)]
            made.append(textbox(sl, 2.25, y, left_w - 1.40, step_h - 0.04, text,
                                size=text_size, color=BLACK))
            made += page.draw(items)
            return made
        clicks.append(capture(sl, draw))
    click_reveal(sl, clicks)
    notes(sl, "\n".join(note_lines))
    return sl


def choose3(prs, topic, sets, note_lines, prompt="Choose 3 questions. Set them out "
            "in your book.", size=24,
            finish="When you finish: tick or fix each answer as it appears. "
            "Then rule off.", icon_name="gridbook"):
    """Choose 3 questions: Mild / Warm / Spicy columns, answers one per click."""
    sl = white_slide(prs, "Number Fluency: " + topic, icon_name=icon_name)
    textbox(sl, 0.85, 1.50, 11.0, 0.55, prompt, size=22, bold=True, color=CHALK)
    col_w = 4.0
    clicks = []
    for c, (tier, questions) in enumerate(sets):
        x = 0.75 + c * (col_w + 0.15)
        icon(sl, tier, x, 2.25, 0.72)
        textbox(sl, x + 1.55, 2.25, 2.3, 0.72, TIER_NAME[tier], size=22, bold=True,
                color=F.BAND[tier][1], anchor=MSO_ANCHOR.MIDDLE)
        # One answer x per column, so the answers line up under each other.
        longest = max(len("Q1:  %s =" % q) for q, _ in questions)
        ax = x + longest * size * 0.0078 + 0.10
        for r, (q, a) in enumerate(questions):
            y = 3.25 + r * 0.95
            text = "Q%d:  %s =" % (r + 1, q)
            textbox(sl, x, y, col_w, 0.60, text, size=size, bold=True, color=BLACK,
                    wrap=False)
            clicks.append(capture(sl, lambda ax=ax, y=y, a=a, x=x: textbox(
                sl, ax, y, x + col_w - ax, 0.60, a, size=size, bold=True,
                color=GREEN, wrap=False)))
    bar(sl, 0.75, 6.15, 12.15, 0.75, finish, L.CALLOUT, size=21)
    click_reveal(sl, clicks)
    notes(sl, "\n".join(note_lines))
    return sl


def quick_facts(prs, title, facts, note_lines, size=24):
    """Timed quick facts: 30 questions in 3 columns of 10, answers one per click."""
    assert len(facts) == 30, "quick facts are always 30 questions"
    sl = white_slide(prs, title, icon_name="gridbook")
    textbox(sl, 0.75, 1.42, 6.2, 0.50, "Answers only. Be quick!", size=22,
            bold=True, color=CHALK)
    bar(sl, 7.30, 1.40, 2.55, 0.55, "Score: ___ / 30", CREAM, size=20, color=BLACK)
    bar(sl, 10.05, 1.40, 2.55, 0.55, "Time: _______", CREAM, size=20, color=BLACK)
    col_w = 4.0
    # Wide enough for the longest answer (1000, 0.55) so none of them wrap.
    ans_w = max(0.70, max(len(a) for _, a in facts) * size * 0.0095 + 0.12)
    clicks = []
    for i, (q, a) in enumerate(facts):
        c, r = i // 10, i % 10
        # One answer x per column, sized so the longest sum in the column
        # (e.g. 3 + 3 + 3 + 3 =) still leaves its answer on one line.
        longest = max(len("%s =" % fq) for fq, _ in facts[c * 10:c * 10 + 10])
        csize = min(size, (col_w - 0.78 - 0.12 - ans_w) / (longest * 0.0076))
        x = 0.75 + c * (col_w + 0.15)
        y = 2.05 + r * 0.485
        textbox(sl, x, y, 0.70, 0.44, "%d." % (i + 1), size=size - 3, color=CHALK,
                anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)
        text = "%s =" % q
        textbox(sl, x + 0.78, y, 2.6, 0.44, text, size=csize, bold=True, color=BLACK,
                anchor=MSO_ANCHOR.MIDDLE, wrap=False)
        ax = x + 0.78 + longest * csize * 0.0076 + 0.12
        clicks.append(capture(sl, lambda ax=ax, y=y, a=a, csize=csize: textbox(
            sl, ax, y, ans_w, 0.44, a, size=csize, bold=True, color=GREEN,
            anchor=MSO_ANCHOR.MIDDLE, wrap=False)))
    # One click per column: all 10 answers in that column appear together.
    click_reveal(sl, [sum(clicks[c * 10:c * 10 + 10], []) for c in range(3)])
    notes(sl, "\n".join(note_lines))
    return sl


def speedy_ten(prs, title, facts, note_lines, size=34):
    """Speedy Number Facts on whiteboards (Years 1-2): 10 facts in two
    columns of 5, big; one click shows all 10 answers."""
    assert len(facts) == 10, "whiteboard Speedy Number Facts are always 10 questions"
    sl = white_slide(prs, title, icon_name="whiteboard")
    textbox(sl, 0.75, 1.42, 6.2, 0.50, "Answers only. Be quick!", size=22,
            bold=True, color=CHALK)
    bar(sl, 7.30, 1.40, 2.55, 0.55, "Score: ___ / 10", CREAM, size=20, color=BLACK)
    bar(sl, 10.05, 1.40, 2.55, 0.55, "Time: _______", CREAM, size=20, color=BLACK)
    col_w = 6.0
    longest = max(len("%s =" % q) for q, _ in facts)
    answers = []
    for i, (q, a) in enumerate(facts):
        c, r = i // 5, i % 5
        x, y = 0.75 + c * (col_w + 0.10), 2.25 + r * 0.92
        textbox(sl, x, y, 0.85, 0.80, "%d." % (i + 1), size=size - 8, color=CHALK,
                anchor=MSO_ANCHOR.MIDDLE, align=PP_ALIGN.RIGHT)
        textbox(sl, x + 0.95, y, 4.2, 0.80, "%s =" % q, size=size, bold=True,
                color=BLACK, anchor=MSO_ANCHOR.MIDDLE, wrap=False)
        ax = x + 0.95 + longest * size * 0.0076 + 0.15
        answers.append(lambda ax=ax, y=y, a=a: textbox(
            sl, ax, y, 1.3, 0.80, a, size=size, bold=True, color=GREEN,
            anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    click_reveal(sl, [capture(sl, lambda: [make() for make in answers])])
    if not any(line.startswith("ANIMATION:") for line in note_lines):
        note_lines = list(note_lines) + ["", L.click_note(1)]
    notes(sl, "\n".join(note_lines))
    return sl


def contents_slide(prs, rows, book_lines=None):
    """The 10-session map. Session cells are linked to their headers afterwards."""
    sl = white_slide(prs, "Introduction to Slides & Fluency: 10 Sessions",
                     icon_name="teacher")
    shape = sl.shapes.add_table(len(rows) + 1, 3, Inches(0.60), Inches(1.55),
                                Inches(12.15), Inches(0.42 * (len(rows) + 1)))
    table = shape.table
    for col, width in enumerate((1.65, 5.25, 5.25)):
        table.columns[col].width = Inches(width)
    head = ("Session", "Daily Review (5 min): Using the Slides",
            "Number Fluency (5 min): Using your Book")
    for r, values in enumerate([head] + list(rows)):
        table.rows[r].height = Inches(0.42)
        for c, value in enumerate(values):
            cell = table.cell(r, c)
            cell.text = value
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            para = cell.text_frame.paragraphs[0]
            for run in para.runs:
                run.font.size = Pt(15 if r else 16)
                run.font.bold = r == 0 or c == 0
                run.font.name = L.FONT
                run.font.color.rgb = WHITE if r == 0 else BLACK
            cell.fill.solid()
            cell.fill.fore_color.rgb = (CHALK if r == 0 else
                                        (L.LIGHTBLUE if r % 2 else WHITE))
    notes(sl, "\n".join(book_lines or [
        "TEACHER NOTES:",
        "Ten short blocks for the first two weeks. Each session has a Daily Review",
        "(about 5 minutes) that teaches the slide symbols and routines, and a Number",
        "Fluency block (about 5 minutes) that teaches students to set out their",
        "grid book. Copy each session's slides into the front of that day's lesson.",
        "Fluency follows the CATCH day pattern: Session 1 and 6 addition, 2 and 7",
        "subtraction, 3 and 8 multiplication, 4 and 9 division, 5 and 10 timed",
        "Speedy Number Facts (Week 1 odd: addition and subtraction facts; Week 2",
        "even: multiplication facts). Each operation has its own section of the",
        "grid book - set the sections up first (slide 2). Click a session number",
        "to jump to it.",
    ]))
    return sl, table


def our_week_slide(prs, title, moves, questions, note_lines):
    """A sample Our Week organiser: done / today / coming cards, then the
    self-questioning strip. One click per card, one for the strip."""
    sl = white_slide(prs, title, icon_name="teacher")
    states = {"done": ("Done", GREEN), "today": ("Today", BLUE),
              "coming": ("Coming", RGBColor(0x8C, 0x8C, 0x8C))}
    steps = []
    for i, (text, state) in enumerate(moves):
        x = 0.85 + i * 4.0
        label, colour = states[state]

        def draw(x=x, text=text, label=label, colour=colour, state=state):
            card = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.95, 3.65, 2.45)
            card.fill.solid()
            card.fill.fore_color.rgb = L.LIGHTBLUE if state == "today" else WHITE
            card.line.color.rgb = colour
            card.line.width = Pt(4.5 if state == "today" else 1.5)
            made = [card, bar(sl, x + 0.25, 1.70, 1.70, 0.55, label, colour, size=20)]
            made.append(textbox(sl, x + 0.20, 2.45, 3.25, 1.80, text, size=26,
                                bold=True, color=BLACK, align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE))
            if state == "done":
                made.append(icon(sl, "tick", x + 2.95, 1.62, 0.62))
            return made
        steps.append(capture(sl, draw))

    def strip():
        panel = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.85, 4.85, 11.65, 1.95)
        panel.fill.solid()
        panel.fill.fore_color.rgb = CREAM
        panel.line.color.rgb = CREAM_LINE
        return [panel,
                textbox(sl, 1.10, 4.95, 11.2, 0.50, "Ask yourself:", size=22,
                        bold=True, color=CHALK),
                textbox(sl, 1.10, 5.45, 11.2, 1.30, questions, size=22, bold=True,
                        color=BLACK, space_after=2)]
    steps.append(capture(sl, strip))
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines))
    return sl
