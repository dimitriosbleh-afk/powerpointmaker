"""
Slide frames and small visuals for the Term 4 Week 3 Algebra (B) unit that the
shared CATCH frames do not already provide.

    reveal_slide   a white slide that builds across clicks, with the CLICK n
                   lines of the teacher notes written from the same list as the
                   clicks, so the two can never drift apart
    step_slide     a worked example: the visual on the left, and on the right an
                   orange Step chip plus its written instruction for every click
    equation       a number sentence as separate tokens, the unknown a red box
                   that a later click can write into (fill)
    cubes          a two-colour connecting-cube train
    chain          a "think of a number" chain: boxes joined by operation arrows
    jump_line      an empty number line with its jumps, one click per jump

All coordinates are inches on the 13.333 x 7.5 template canvas.
"""

from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture,
    click_note, click_reveal, icon, notes, number_line, step_chip, textbox,
    white_slide,
)
import _frac_vis as V

PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
PALE_RED = RGBColor(0xFB, 0xE9, 0xE6)
BOX = "□"


def _notes(say, clicks, tail):
    lines = list(say) + [""]
    lines += ["CLICK %d - %s" % (i + 1, label) for i, label in enumerate(clicks)]
    if tail:
        lines += [""] + list(tail)
    lines += ["", click_note(len(clicks))]
    return "\n".join(lines)


def reveal_slide(prs, title, icon_name, draw, say, clicks, tail=(), prompt=None,
                 extra_icons=(), prompt_size=21):
    """draw(sl) returns the click steps; `clicks` labels them for the notes."""
    sl = white_slide(prs, title, icon_name=icon_name)
    for index, name in enumerate(extra_icons):
        icon(sl, name, 10.75 - index * 1.15, 0.20, 1.05)
    if prompt:
        textbox(sl, 0.95, 1.42, 10.85, 0.52, prompt, size=prompt_size, bold=True,
                color=CHALK)
    steps = draw(sl)
    if len(steps) != len(clicks):
        raise ValueError("%s: %d click steps but %d click labels"
                         % (title, len(steps), len(clicks)))
    click_reveal(sl, steps)
    notes(sl, _notes(say, clicks, tail))
    return sl


STEP_X, STEP_TEXT_X, STEP_TEXT_W = 6.95, 8.42, 4.45


def step_slide(prs, title, icon_name, base, steps, say, tail=(), prompt=None,
               final=None, final_label="the answer and the check", extra_icons=(),
               step_y=2.12, step_dy=0.92, text_size=18):
    """A worked example revealed one step per click.

    base(sl) draws what is on screen from the start (the question).
    steps: dicts with `text` (the instruction beside the chip), `label` (for
    the notes) and an optional `draw(sl)` that adds this step's part of the
    visual on the left.
    final: (text, size) answer banner, revealed as the last click.
    """
    def draw(sl):
        base(sl)
        made = []
        for number, step in enumerate(steps, 1):
            y = step_y + (number - 1) * step_dy

            def one(step=step, y=y, number=number):
                if step.get("draw"):
                    step["draw"](sl)
                step_chip(sl, STEP_X, y + 0.08, "Step %d" % number)
                textbox(sl, STEP_TEXT_X, y, STEP_TEXT_W, step_dy - 0.06,
                        step["text"], size=text_size, color=BLACK,
                        anchor=MSO_ANCHOR.MIDDLE)
            made.append(capture(sl, one))
        if final:
            text, size = final
            fy = step_y + len(steps) * step_dy + 0.06
            made.append(capture(sl, lambda: V.answer_banner(
                sl, STEP_X, fy, 12.85 - STEP_X, text, size=size, h=0.72)))
        return made

    clicks = [step["label"] for step in steps] + ([final_label] if final else [])
    return reveal_slide(prs, title, icon_name, draw, say, clicks, tail,
                        prompt=prompt, extra_icons=extra_icons)


# --------------------------------------------------------------------------------------
# Number sentences
# --------------------------------------------------------------------------------------

def token_w(token, size, box_w):
    if token is None:
        return box_w
    return max(0.40, len(str(token)) * size * 0.0090) + 0.10


def equation_w(tokens, size=30, box_w=1.00, gap=0.10):
    return sum(token_w(t, size, box_w) for t in tokens) + gap * (len(tokens) - 1)


def equation(sl, x, y, tokens, size=30, box_w=1.00, h=0.80, gap=0.10,
             color=BLACK, centre_w=None):
    """tokens: strings, or None for the unknown. With `centre_w` the sentence is
    centred in a band that wide starting at x. Returns dict(shapes, slots) where
    each slot is the (x, y, w, h) of an unknown box, for `fill`."""
    if centre_w:
        x += (centre_w - equation_w(tokens, size, box_w, gap)) / 2.0
    out = {"shapes": [], "slots": []}
    cx = x
    for token in tokens:
        w = token_w(token, size, box_w)
        if token is None:
            box = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, y + 0.04, w, h - 0.08)
            box.fill.solid()
            box.fill.fore_color.rgb = WHITE
            box.line.color.rgb = RED
            box.line.width = Pt(2.25)
            out["shapes"].append(box)
            out["slots"].append((cx, y, w, h))
        else:
            out["shapes"].append(textbox(sl, cx, y, w, h, str(token), size=size,
                                         bold=True, color=color,
                                         align=PP_ALIGN.CENTER,
                                         anchor=MSO_ANCHOR.MIDDLE, wrap=False))
        cx += w + gap
    out["right"] = cx - gap
    return out


def fill(sl, slot, text, size=28, color=GREEN):
    x, y, w, h = slot
    return textbox(sl, x, y, w, h, str(text), size=size, bold=True, color=color,
                   align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, wrap=False)


# --------------------------------------------------------------------------------------
# Connecting cubes
# --------------------------------------------------------------------------------------

def cubes(sl, x, y, counts, colours=(ORANGE, BLUE), cell=0.34, gap=0.0):
    """A cube train: counts = (8, 7) draws 8 of one colour then 7 of the next.
    Returns a list of shape lists, one per colour run."""
    runs = []
    cx = x
    for count, colour in zip(counts, colours):
        run = []
        for _ in range(count):
            cube = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, y, cell, cell)
            cube.fill.solid()
            cube.fill.fore_color.rgb = colour
            cube.line.color.rgb = WHITE
            cube.line.width = Pt(1.0)
            run.append(cube)
            cx += cell + gap
        runs.append(run)
    return runs


# --------------------------------------------------------------------------------------
# Think-of-a-number chains
# --------------------------------------------------------------------------------------

def chain(sl, x, y, values, ops, box_w=1.05, arrow_w=1.15, h=0.72, size=24,
          op_size=17, op_color=RED, direction="right"):
    """[v0] --op0--> [v1] --op1--> [v2] ...  A None value is a red unknown box.
    direction="left" draws the arrows pointing back, for the undo row.
    Returns dict(boxes=[[shapes] per value], arrows=[[shapes] per op])."""
    out = {"boxes": [], "arrows": []}
    cx = x
    for index, value in enumerate(values):
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, y, box_w, h)
        box.fill.solid()
        box.fill.fore_color.rgb = WHITE
        box.line.color.rgb = RED if value is None else BLACK
        box.line.width = Pt(2.0 if value is None else 1.5)
        made = [box]
        if value is not None:
            made.append(textbox(sl, cx, y, box_w, h, str(value), size=size,
                                bold=True, color=BLACK, align=PP_ALIGN.CENTER,
                                anchor=MSO_ANCHOR.MIDDLE, wrap=False))
        out["boxes"].append(made)
        cx += box_w
        if index < len(ops):
            kind = MSO_SHAPE.RIGHT_ARROW if direction == "right" else MSO_SHAPE.LEFT_ARROW
            arrow = add_shape(sl, kind, cx + 0.08, y + h / 2.0 - 0.13,
                              arrow_w - 0.16, 0.26)
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = ORANGE
            arrow.line.fill.background()
            label = textbox(sl, cx, y - 0.36, arrow_w, 0.34, ops[index],
                            size=op_size, bold=True, color=op_color,
                            align=PP_ALIGN.CENTER, wrap=False)
            out["arrows"].append([arrow, label])
            cx += arrow_w
    out["width"] = cx - x
    return out


def chain_slot(x, index, box_w=1.05, arrow_w=1.15):
    return x + index * (box_w + arrow_w)


# --------------------------------------------------------------------------------------
# Empty number line with jumps
# --------------------------------------------------------------------------------------

def jump_line(sl, x, y, w, labels, jumps=None, label_size=18):
    """labels: landing points left to right; jumps: (from, to, caption).
    Returns dict(line=[...], jumps=[[...] per jump])."""
    return number_line(sl, x, y, w, labels, jumps=jumps, label_size=label_size)


def jump(sl, x, y, w, n_labels, start, end, caption, size=16):
    """One jump on a jump_line drawn separately, so it can take its own click.
    Same geometry as _catch_lib.number_line."""
    step = w / float(n_labels - 1)
    left = x + min(start, end) * step
    right = x + max(start, end) * step
    arc = add_shape(sl, MSO_SHAPE.RIGHT_ARROW if end > start else MSO_SHAPE.LEFT_ARROW,
                    left, y - 0.58, right - left, 0.30)
    arc.fill.solid()
    arc.fill.fore_color.rgb = ORANGE
    arc.line.fill.background()
    cap = textbox(sl, left - 0.10, y - 1.02, right - left + 0.20, 0.40, caption,
                  size=size, bold=True, color=RED, align=PP_ALIGN.CENTER,
                  wrap=False)
    return [arc, cap]


def mini_jumps(sl, x, y, w, labels, captions, size=12):
    """A small jump line that fits a 1.15in-tall worked-example box:
    captions on top, arrows, the line, then labels. About 1.10in tall."""
    made = []
    step = w / float(len(labels) - 1)
    line_y = y + 0.70
    axis = sl.shapes.add_connector(1, *(int(v * 914400) for v in
                                        (x, line_y, x + w, line_y)))
    axis.line.color.rgb = CHALK
    axis.line.width = Pt(2.0)
    made.append(axis)
    for i, label in enumerate(labels):
        tx = x + i * step
        tick = sl.shapes.add_connector(1, *(int(v * 914400) for v in
                                            (tx, line_y - 0.07, tx, line_y + 0.07)))
        tick.line.color.rgb = CHALK
        tick.line.width = Pt(2.0)
        made.append(tick)
        made.append(textbox(sl, tx - 0.40, line_y + 0.08, 0.80, 0.30, label,
                            size=size, bold=True, color=BLACK,
                            align=PP_ALIGN.CENTER, wrap=False))
    for i, caption in enumerate(captions):
        left = x + i * step
        arc = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, left + 0.04, line_y - 0.34,
                        step - 0.08, 0.20)
        arc.fill.solid()
        arc.fill.fore_color.rgb = ORANGE
        arc.line.fill.background()
        made.append(arc)
        made.append(textbox(sl, left, line_y - 0.66, step, 0.30, caption,
                            size=size, bold=True, color=RED,
                            align=PP_ALIGN.CENTER, wrap=False))
    return made


def groups(sl, x, y, n, per, ring_w=1.55, ring_h=1.25, gap=0.25, dot=0.26,
           colour=ORANGE, sizes=None):
    """n rings, each holding `per` dots (or sizes[i] dots, for unequal groups).
    Returns a list of shape lists, one per ring."""
    made = []
    for g in range(n):
        count = sizes[g] if sizes else per
        gx = x + g * (ring_w + gap)
        ring = add_shape(sl, MSO_SHAPE.OVAL, gx, y, ring_w, ring_h)
        ring.fill.background()
        ring.line.color.rgb = CHALK
        ring.line.width = Pt(2.0)
        shapes = [ring]
        cols = 3 if count > 4 else 2
        rows = -(-count // cols)
        span_w = cols * dot + (cols - 1) * 0.10
        span_h = rows * dot + (rows - 1) * 0.10
        for i in range(count):
            r, c = divmod(i, cols)
            d = add_shape(sl, MSO_SHAPE.OVAL,
                          gx + (ring_w - span_w) / 2.0 + c * (dot + 0.10),
                          y + (ring_h - span_h) / 2.0 + r * (dot + 0.10), dot, dot)
            d.fill.solid()
            d.fill.fore_color.rgb = colour
            d.line.fill.background()
            shapes.append(d)
        made.append(shapes)
    return made


def equal_bar(sl, x, y, w, total, n, part=None, h=0.52, size=22, gap=0.10):
    """A total bar above n equal parts. `part` None prints the unknown box.
    Returns dict(total=[...], parts=[...], slots=[(x, y, w, h)...])."""
    out = {"total": [], "parts": [], "slots": []}
    bar = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = CHALK
    bar.line.color.rgb = BLACK
    bar.line.width = Pt(1.25)
    out["total"] += [bar, textbox(sl, x, y, w, h, str(total), size=size, bold=True,
                                  color=WHITE, align=PP_ALIGN.CENTER,
                                  anchor=MSO_ANCHOR.MIDDLE, wrap=False)]
    pw = w / float(n)
    py = y + h + gap
    for i in range(n):
        box = add_shape(sl, MSO_SHAPE.RECTANGLE, x + i * pw, py, pw, h)
        box.fill.solid()
        box.fill.fore_color.rgb = BLUE
        box.line.color.rgb = WHITE
        box.line.width = Pt(1.5)
        out["parts"].append(box)
        out["slots"].append((x + i * pw, py, pw, h))
        if part is None:
            out["parts"].append(textbox(sl, x + i * pw, py, pw, h, BOX,
                                        size=size, bold=True,
                                        color=RGBColor(0xFF, 0xF2, 0x9E),
                                        align=PP_ALIGN.CENTER,
                                        anchor=MSO_ANCHOR.MIDDLE, wrap=False))
        else:
            out["parts"].append(textbox(sl, x + i * pw, py, pw, h, str(part),
                                        size=size, bold=True, color=WHITE,
                                        align=PP_ALIGN.CENTER,
                                        anchor=MSO_ANCHOR.MIDDLE, wrap=False))
    return out


def pair_bars(sl, x, y, unit, rows, h=0.50, gap=0.16, size=20, label_w=0.0,
              labels=None):
    """Proportional bars, one per row, each split into two coloured parts:
    rows = [(7, 8), (6, 9)]. Equal totals give equal lengths, which is the
    picture of an equals sign. Returns a list of shape lists, one per row."""
    made = []
    for r, (a, b) in enumerate(rows):
        ry = y + r * (h + gap)
        shapes = []
        if labels:
            shapes.append(textbox(sl, x, ry, label_w, h, labels[r], size=size - 2,
                                  bold=True, color=CHALK, align=PP_ALIGN.RIGHT,
                                  anchor=MSO_ANCHOR.MIDDLE, wrap=False))
        cx = x + label_w + (0.12 if labels else 0.0)
        for value, colour in ((a, ORANGE), (b, BLUE)):
            bw = unit * value
            box = add_shape(sl, MSO_SHAPE.RECTANGLE, cx, ry, bw, h)
            box.fill.solid()
            box.fill.fore_color.rgb = colour
            box.line.color.rgb = WHITE
            box.line.width = Pt(1.5)
            shapes += [box, textbox(sl, cx, ry, bw, h, str(value), size=size,
                                    bold=True, color=WHITE, align=PP_ALIGN.CENTER,
                                    anchor=MSO_ANCHOR.MIDDLE, wrap=False)]
            cx += bw
        made.append(shapes)
    return made


def verdict(sl, x, y, w, ok, reason, h=0.62, size=18):
    """A TRUE / FALSE chip with its one-line reason."""
    chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y + (h - 0.48) / 2.0, 1.25,
                     0.48)
    chip.fill.solid()
    chip.fill.fore_color.rgb = GREEN if ok else RED
    chip.line.fill.background()
    return [chip,
            textbox(sl, x, y + (h - 0.48) / 2.0, 1.25, 0.48,
                    "TRUE" if ok else "FALSE", size=17, bold=True, color=WHITE,
                    align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, wrap=False),
            textbox(sl, x + 1.40, y, w - 1.40, h, reason, size=size, bold=True,
                    color=CHALK, anchor=MSO_ANCHOR.MIDDLE)]


def flat(groups):
    return [shape for group in groups for shape in group]
