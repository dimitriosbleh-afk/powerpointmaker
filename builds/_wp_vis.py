"""
Worded-problem visuals for the Term 4 Week 8 CATCH deck (python-pptx,
13.333 x 7.5): Number - worded problems and vertical algorithms.

The column set-out comes from _w6as_vis.py and the division bracket from
_catch_lib.py, so the board looks the same as Week 4. This module adds what a
word-problem week needs:

- `routine_strip`   the five-step routine: Read it, Draw it, Write it, Solve it,
                    Answer it
- `group_bar`       a whole split into equal groups (multiply and divide)
- `groups_unknown`  a whole cut into groups of a known size, count unknown
- `compare_bars`    "times as many": one bar, then n copies of it
- `problem_slide`   a word problem worked one click per step: draw the bar,
                    write the number sentence, solve in columns (or in the
                    division bracket), answer in a sentence
- `round_line` and the rounding fluency trio (`round_model_slide`,
  `round_turn_slide`, `round_practice_slide`, `round_fluency`)

Renaming language only: 10 ones become 1 ten, 1 ten becomes 10 ones. Never
"carry" or "borrow".
"""

from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, WHITE, add_shape, capture,
    click_note, click_reveal, div_frame, div_quotient, div_rename, divider_fluency,
    notes, step_chip, textbox, white_slide, worked_panel,
)
import _frac_vis as V
import _w6as_vis as A
from _map_vis import line as _line

PALE_BLUE = RGBColor(0xDC, 0xE6, 0xF1)
PALE_ORANGE = RGBColor(0xFF, 0xE8, 0xD6)
TEAL = RGBColor(0x1B, 0x8A, 0x8F)
PURPLE = RGBColor(0x6B, 0x4F, 0x9E)
YELLOWISH = RGBColor(0xFF, 0xF2, 0x9E)
GREY = RGBColor(0x9A, 0x9A, 0x9A)

HEADS = ["H", "T", "O"]
BOX = "□"


def digits(number, width=3):
    """'47' -> ['', '4', '7'] so a number sits right-aligned in its columns."""
    text = str(number)
    return [""] * (width - len(text)) + list(text)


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


def _label(sl, x, y, w, h, text, size, color=WHITE, bold=True,
           align=PP_ALIGN.CENTER):
    return textbox(sl, x, y, w, h, text, size=size, bold=bold, color=color,
                   align=align, anchor=MSO_ANCHOR.MIDDLE, wrap=False)


# --------------------------------------------------------------------------------------
# The routine students run on every problem
# --------------------------------------------------------------------------------------

ROUTINE = ["1. Read it", "2. Draw it", "3. Write it", "4. Solve it", "5. Answer it"]
ROUTINE_FILL = (TEAL, ORANGE, BLUE, PURPLE, GREEN)


def routine_strip(sl, x, y, w, h=0.56, size=17, gap=0.12, highlight=None):
    """The five steps as chips, left to right. `highlight` greys out every chip
    but that index (0-4), for a slide that is about one step."""
    chip_w = (w - gap * 4) / 5.0
    made = []
    for index, text in enumerate(ROUTINE):
        fill = ROUTINE_FILL[index]
        if highlight is not None and index != highlight:
            fill = GREY
        cx = x + index * (chip_w + gap)
        made.append(_rect(sl, cx, y, chip_w, h, fill, line=None,
                          kind=MSO_SHAPE.ROUNDED_RECTANGLE))
        made.append(_label(sl, cx, y, chip_w, h, text, size))
    return made


# --------------------------------------------------------------------------------------
# Bar models for multiplication and division
# --------------------------------------------------------------------------------------

def group_bar(sl, x, y, w, groups, each, total, hide=None, h=0.50, size=20,
              whole_label=None, each_label=None, gap=0.08):
    """The whole on top, cut into `groups` equal parts underneath.

    hide = "total" or "each" prints a red unknown box in place of that number.
    Returns dict(whole=[...], parts=[...], labels=[...]) so the whole and the
    parts can arrive on different clicks.
    """
    out = {"whole": [], "parts": [], "labels": []}
    total_text = BOX if hide == "total" else str(total)
    each_text = BOX if hide == "each" else str(each)
    out["whole"].append(_rect(sl, x, y, w, h, CHALK))
    out["whole"].append(_label(sl, x, y, w, h, total_text, size,
                               color=YELLOWISH if hide == "total" else WHITE))
    if whole_label:
        out["labels"].append(textbox(sl, x, y - 0.34, w, 0.32, whole_label, size=14,
                                     bold=True, color=CHALK, align=PP_ALIGN.CENTER))
    pw = w / float(groups)
    py = y + h + gap
    part_size = size if pw > 0.75 else max(12, size - 6)
    for i in range(groups):
        fill = ORANGE if i % 2 == 0 else BLUE
        out["parts"].append(_rect(sl, x + i * pw, py, pw, h, fill))
        out["parts"].append(_label(sl, x + i * pw, py, pw, h, each_text, part_size,
                                   color=YELLOWISH if hide == "each" else WHITE))
    if each_label:
        out["labels"].append(textbox(sl, x, py + h + 0.04, w, 0.32, each_label,
                                     size=14, bold=True, color=CHALK,
                                     align=PP_ALIGN.CENTER))
    return out


def groups_unknown(sl, x, y, w, total, each, shown=3, h=0.50, size=20,
                   each_label=None):
    """`total` on top; underneath, the first few groups of `each`, then a dashed
    gap marked "? groups" - the count is the unknown."""
    out = {"whole": [], "parts": [], "labels": []}
    out["whole"].append(_rect(sl, x, y, w, h, CHALK))
    out["whole"].append(_label(sl, x, y, w, h, str(total), size))
    pw = w * each / float(total)
    py = y + h + 0.08
    for i in range(shown):
        fill = ORANGE if i % 2 == 0 else BLUE
        out["parts"].append(_rect(sl, x + i * pw, py, pw, h, fill))
        out["parts"].append(_label(sl, x + i * pw, py, pw, h, str(each),
                                   size if pw > 0.55 else size - 4))
    rest_x = x + shown * pw
    rest = _rect(sl, rest_x, py, w - shown * pw, h, None, line=CHALK, line_w=1.5)
    rest.line.dash_style = 4
    out["parts"].append(rest)
    out["parts"].append(_label(sl, rest_x, py, w - shown * pw, h,
                               "how many groups of %d?" % each, size - 4,
                               color=RED))
    if each_label:
        out["labels"].append(textbox(sl, x, py + h + 0.04, w, 0.32, each_label,
                                     size=14, bold=True, color=CHALK,
                                     align=PP_ALIGN.CENTER))
    return out


def compare_bars(sl, x, y, w, small_name, big_name, value, times, hide="total",
                 h=0.50, size=20, name_w=1.35):
    """'Times as many': the first bar is one box, the second is `times` boxes
    the same size, with the total bracketed at the right.

    Returns dict(small=[...], big=[...], total=[...]) for separate clicks.
    """
    out = {"small": [], "big": [], "total": []}
    bx = x + name_w
    box_w = (w - name_w - 1.05) / float(times)
    for row, name in ((0, small_name), (1, big_name)):
        out["small" if row == 0 else "big"].append(textbox(
            sl, x, y + row * (h + 0.22), name_w - 0.08, h, name, size=16, bold=True,
            color=CHALK, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE))
    out["small"].append(_rect(sl, bx, y, box_w, h, ORANGE))
    out["small"].append(_label(sl, bx, y, box_w, h, str(value), size))
    by = y + h + 0.22
    for i in range(times):
        out["big"].append(_rect(sl, bx + i * box_w, by, box_w, h, ORANGE))
        out["big"].append(_label(sl, bx + i * box_w, by, box_w, h, str(value),
                                 size if box_w > 0.6 else size - 4))
    end = bx + times * box_w
    out["total"].append(_line(sl, end + 0.10, by, end + 0.10, by + h, color=CHALK,
                              width=2.0))
    total_text = BOX if hide == "total" else str(value * times)
    out["total"].append(_label(sl, end + 0.16, by, 0.90, h, total_text, size + 2,
                               color=RED if hide == "total" else GREEN,
                               align=PP_ALIGN.LEFT))
    return out


def ppw(sl, x, y, w, whole, part_a, part_b, hide=None, h=0.50, size=20,
        a_label=None, b_label=None, whole_label=None):
    """Part-part-whole bar (whole on top, two parts below) with the unknown as a
    box. A thin wrapper so every bar this week looks the same."""
    import _alg_vis as AL
    parts = AL.ppw_bar(sl, x, y, w, whole, part_a, part_b, hide=hide, h=h,
                       gap=0.08, size=size, a_label=a_label, b_label=b_label,
                       whole_label=whole_label)
    return parts


def ppw_shapes(parts):
    return parts["whole"] + parts["parts"] + parts["labels"]


def bar_shapes(parts):
    return [s for key in parts for s in parts[key]]


# --------------------------------------------------------------------------------------
# One word problem, one click per step
# --------------------------------------------------------------------------------------

STEP_X, TEXT_X, TEXT_W = 6.30, 7.70, 5.10


def nb(text):
    """Keep a number sentence on one line: non-breaking spaces round operators."""
    for op in ("+", "=", "×", "÷"):
        text = text.replace(" %s " % op, " %s " % op)
    # A hyphen is a line-break point even beside a non-breaking space; the
    # minus sign is not.
    text = text.replace(" - ", " − ")
    return text


def problem_slide(prs, title, icon_name, prompt, model, sentence, solve, steps,
                  answer, note_lines, sentence_size=26, prompt_size=20,
                  model_text="Draw it: a bar model. What is missing?",
                  sentence_text="Write it: the number sentence."):
    """A worded problem taken through the routine.

    model(sl)  draws the bar model and returns its shapes - click 1
    sentence   the number sentence (string or list of lines) - click 2, with
               the empty set-out
    solve      dict(kind="cols", top, bottom, op) or
               dict(kind="div", divisor, dividend)
    steps      the solving steps, one click each, as dicts:
                 cols: ring / above / strike / astrike / ans / flag / text
                 div:  q=(i, d) / rn=(i, d) / flag / text
    answer     the green answer sentence - the last click
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.60, 1.34, 12.20, 0.95, prompt, size=prompt_size, bold=True,
            color=CHALK)

    n = len(steps) + 2
    pitch = min(0.78, (6.32 - 2.40) / float(n))
    reveal = []

    def chip(number, text):
        ly = 2.40 + (number - 1) * pitch
        return [step_chip(sl, STEP_X, ly, "Step %d" % number),
                textbox(sl, TEXT_X, ly - 0.03, TEXT_W, pitch, nb(text), size=17,
                        color=BLACK)]

    reveal.append(capture(sl, lambda: model(sl) + chip(1, model_text)))

    if solve["kind"] == "cols":
        heads = solve.get("heads", HEADS)
        sx, sy, scale = solve.get("x", 1.55), 4.50, 0.62
        top = digits(solve["top"], len(heads))
        bottom = digits(solve["bottom"], len(heads))
    else:
        dd = list(str(solve["dividend"]))
        heads = solve.get("heads", HEADS[-len(dd):])
        sx, sy = solve.get("x", 1.10), 5.50

    def write_it():
        made = [textbox(sl, 0.60, 3.80, 5.55, 0.62, sentence, size=sentence_size,
                        bold=True, color=BLUE)]
        if solve["kind"] == "cols":
            made += A.alg_frame(sl, sx, sy, heads, top, bottom, solve["op"],
                                scale=scale)
        else:
            made += div_frame(sl, sx, sy, str(solve["divisor"]), dd, headers=heads,
                              size=34)
        return made + chip(2, sentence_text)

    reveal.append(capture(sl, write_it))

    flag_y = [4.62]
    for number, step in enumerate(steps, 3):
        def draw(step=step, number=number):
            made = []
            if solve["kind"] == "cols":
                if step.get("ring") is not None:
                    made.append(A.alg_column_ring(sl, sx, sy, step["ring"],
                                                  scale=scale))
                for index, text in (step.get("above") or {}).items():
                    level, value = text if isinstance(text, tuple) else (0, text)
                    made.append(A.alg_above(sl, sx, sy, index, value, scale=scale,
                                            level=level))
                for index in step.get("strike") or ():
                    made.append(A.alg_strike(sl, sx, sy, index, scale=scale))
                for index, level in step.get("astrike") or ():
                    made.append(A.alg_above_strike(sl, sx, sy, index, level=level,
                                                   scale=scale))
                answers = step.get("ans")
                if answers:
                    if not isinstance(answers, list):
                        answers = [answers]
                    for index, digit in answers:
                        made.append(A.alg_answer(sl, sx, sy, index, digit,
                                                 scale=scale))
            else:
                if step.get("q"):
                    made.append(div_quotient(sl, sx, sy, step["q"][0], step["q"][1],
                                             size=34))
                if step.get("rn"):
                    made.append(div_rename(sl, sx, sy, step["rn"][0], step["rn"][1]))
            if step.get("flag"):
                fx = solve.get("flag_x", 3.90 if solve["kind"] == "cols" else 3.95)
                made += V.rule_banner(sl, fx, flag_y[0], 2.25, step["flag"], size=14,
                                      h=0.62, colour=RED)
                flag_y[0] += 0.70
            return made + chip(number, step["text"])
        reveal.append(capture(sl, draw))

    end = 2.40 + n * pitch
    reveal.append(capture(sl, lambda: V.answer_banner(
        sl, STEP_X, min(end + 0.04, 6.38), 6.55, answer,
        size=22 if len(answer) <= 36 else 19, h=0.62)))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def mini_cols(sl, x, y, top, bottom, op, answer=None, above=None, strikes=(),
              scale=0.45, heads=HEADS, answer_color=GREEN, astrikes=()):
    """A finished column set-out at small scale, for examples and reveals.
    astrikes: [(index, level)] renamed digits that were renamed again."""
    made = A.alg_set_out(sl, x, y, heads, digits(top, len(heads)),
                         digits(bottom, len(heads)), op,
                         answer=digits(answer, len(heads)) if answer else None,
                         above=above, strikes=strikes, scale=scale,
                         answer_color=answer_color)
    for index, level in astrikes:
        made.append(A.alg_above_strike(sl, x, y, index, level=level, scale=scale))
    return made


def cols_size(scale, heads=HEADS):
    """(width including the operator gutter, height) of a set-out at `scale`."""
    return A.frame_w(heads, scale) + 0.70 * scale, A.frame_h(scale)


# A compact division bracket for examples and reveals, drawn from primitives so
# it can be any size (div_frame in _catch_lib is fixed at full size).

def mini_div(sl, x, y, divisor, dividend, quotient=None, renames=None, size=22,
             heads=None, rem=None):
    """Divisor, bracket, dividend, quotient on top. Returns the shapes and the
    height used under key `h`."""
    cw = size / 40.0 * 0.85
    made = []
    dd = str(dividend)
    top = y + size / 72.0 * 1.3 + (0.30 if heads else 0)
    if heads:
        for i, head in enumerate(heads):
            made.append(_label(sl, x + 0.62 * size / 40 * 1.3 + i * cw, y, cw, 0.28,
                               head, 13, color=BLUE))
    bx = x + 0.62 * size / 40 * 1.3
    if quotient is not None:
        for i, d in enumerate(digits(quotient, len(dd))):
            if d:
                made.append(_label(sl, bx + i * cw, top - size / 72.0 * 1.25, cw,
                                   size / 72.0 * 1.2, d, size, color=GREEN))
    if rem:
        made.append(_label(sl, bx + len(dd) * cw + 0.05, top - size / 72.0 * 1.25,
                           1.0, size / 72.0 * 1.2, "r " + str(rem), size - 4,
                           color=RED, align=PP_ALIGN.LEFT))
    made.append(_line(sl, bx - 0.06, top, bx + len(dd) * cw + 0.08, top,
                      color=BLACK, width=2.0))
    made.append(_line(sl, bx - 0.06, top, bx - 0.06, top + size / 72.0 * 1.45,
                      color=BLACK, width=2.0))
    made.append(_label(sl, x - 0.10, top + 0.04, bx - x - 0.02, size / 72.0 * 1.3,
                       str(divisor), size, color=BLACK, align=PP_ALIGN.RIGHT))
    for i, d in enumerate(dd):
        made.append(_label(sl, bx + i * cw, top + 0.04, cw, size / 72.0 * 1.3, d,
                           size, color=BLACK))
    for i, text in (renames or {}).items():
        made.append(_label(sl, bx + i * cw - 0.15, top + 0.0, 0.26, 0.24, text,
                           max(11, int(size * 0.45)), color=RED))
    return made


def mini_div_w(dividend, size=22):
    return 0.62 * size / 40 * 1.3 + len(str(dividend)) * size / 40.0 * 0.85 + 0.10


def mini_div_h(size=22, heads=False):
    return size / 72.0 * 1.3 + size / 72.0 * 1.45 + (0.30 if heads else 0)


# --------------------------------------------------------------------------------------
# Rounding
# --------------------------------------------------------------------------------------

PLACE_NAME = {10: "ten", 100: "hundred", 1000: "thousand"}


def rounding(value, place):
    """(low, high, mid, rounded) for `value` to the nearest `place`; 5 rounds up."""
    low = value // place * place
    high = low + place
    mid = low + place // 2
    return low, high, mid, (high if value >= mid else low)


def round_line(sl, x, y, w, value, place, label_size=20, value_size=22,
               halfway_word=True):
    """The line between the two benchmarks, with the halfway mark and `value`.

    Returns dict(ends, mid, dot, arrow, answer) so each part can be its own
    click. The arrow runs from the dot to the nearer benchmark.
    """
    low, high, mid, rounded = rounding(value, place)
    span = float(high - low)
    out = {"ends": [], "mid": [], "dot": [], "arrow": []}
    out["ends"].append(_line(sl, x, y, x + w, y, color=CHALK, width=3.0))
    for stop in (low, high):
        tx = x + w * (stop - low) / span
        out["ends"].append(_line(sl, tx, y - 0.22, tx, y + 0.22, color=CHALK,
                                 width=3.0))
        out["ends"].append(_label(sl, tx - 0.80, y + 0.28, 1.60, 0.42, str(stop),
                                  label_size, color=BLACK))
    mx = x + w / 2.0
    out["mid"].append(_line(sl, mx, y - 0.14, mx, y + 0.14, color=ORANGE, width=2.5))
    out["mid"].append(_label(sl, mx - 0.80, y + 0.28, 1.60, 0.40, str(mid),
                             label_size - 3, color=ORANGE))
    if halfway_word:
        out["mid"].append(_label(sl, mx - 0.80, y + 0.62, 1.60, 0.30, "halfway", 12,
                                 color=ORANGE, bold=False))
    vx = x + w * (value - low) / span
    dot = add_shape(sl, MSO_SHAPE.OVAL, vx - 0.12, y - 0.12, 0.24, 0.24)
    dot.fill.solid()
    dot.fill.fore_color.rgb = RED
    dot.line.fill.background()
    out["dot"].append(dot)
    out["dot"].append(_label(sl, vx - 0.80, y - 0.72, 1.60, 0.44, str(value),
                             value_size, color=RED))
    tx = x + w * (rounded - low) / span
    if abs(tx - vx) > 0.15:
        out["arrow"].append(_line(sl, vx, y - 0.30, tx, y - 0.30, color=GREEN,
                                  width=3.0, arrow=True))
    ring = add_shape(sl, MSO_SHAPE.OVAL, tx - 0.62, y + 0.24, 1.24, 0.50)
    ring.fill.background()
    ring.line.color.rgb = GREEN
    ring.line.width = Pt(2.5)
    out["arrow"].append(ring)
    return out


def _pv_digits(sl, x, y, value, place, cell=0.85, size=34):
    """The number in a small place-value chart. Returns (shapes, x of the
    rounding place, x of the deciding digit, heads)."""
    text = str(value)
    heads = ["Th", "H", "T", "O"][-len(text):]
    made = []
    for i, (head, d) in enumerate(zip(heads, text)):
        made.append(_rect(sl, x + i * cell, y, cell, 0.46, BLUE, line=WHITE))
        made.append(_label(sl, x + i * cell, y, cell, 0.46, head, 17))
        made.append(_rect(sl, x + i * cell, y + 0.46, cell, 0.78, WHITE, line=GREY))
        made.append(_label(sl, x + i * cell, y + 0.46, cell, 0.78, d, size,
                           color=BLACK))
    order = {1000: "Th", 100: "H", 10: "T"}
    place_i = heads.index(order[place])
    return made, place_i, place_i + 1, heads


def round_model_slide(prs, title, icon_name, value, place, steps, rule,
                      note_lines, prompt=None):
    """Round one number, one click per step, each step with its chip.

    steps: four instruction lines, in this order -
      1 the rounding place and the two benchmarks
      2 halfway
      3 the deciding digit (ringed, with the 5-or-more flag)
      4 which benchmark is nearer (the arrow)
    rule: the green answer banner, last click.
    """
    low, high, mid, rounded = rounding(value, place)
    sl = white_slide(prs, title, icon_name=icon_name)
    if prompt:
        textbox(sl, 0.60, 1.36, 12.20, 0.46, prompt, size=20, bold=True,
                color=CHALK)
    cell = 0.85
    pv, place_i, decide_i, heads = _pv_digits(sl, 0.90, 2.05, value, place, cell)
    line = round_line(sl, 0.95, 5.10, 5.10, value, place)
    # The line and its labels arrive on the clicks; pull them out of the base.
    reveal = []
    pitch = 0.92

    def chip(number, text):
        ly = 2.05 + (number - 1) * pitch
        return [step_chip(sl, 6.55, ly, "Step %d" % number),
                textbox(sl, 8.00, ly - 0.04, 4.80, 0.86, text, size=18,
                        color=BLACK)]

    def ring_digit(i, colour):
        r = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.90 + i * cell + 0.04,
                      2.05 + 0.04, cell - 0.08, 1.16)
        r.fill.background()
        r.line.color.rgb = colour
        r.line.width = Pt(3.5)
        return r

    reveal.append(capture(sl, lambda: [ring_digit(place_i, BLUE)]
                          + chip(1, steps[0])) + line["ends"])
    reveal.append(capture(sl, lambda: chip(2, steps[1])) + line["mid"])
    up = value >= mid
    flag = "5 or more: round up" if up else "4 or less: round down"
    reveal.append(capture(sl, lambda: [ring_digit(decide_i, RED)]
                          + V.rule_banner(sl, 0.90, 3.50, 4.20, flag, size=17, h=0.54,
                                          colour=RED if up else BLUE)
                          + chip(3, steps[2])) + line["dot"])
    reveal.append(capture(sl, lambda: chip(4, steps[3])) + line["arrow"])
    reveal.append(capture(sl, lambda: V.answer_banner(
        sl, 6.55, 5.85, 6.25, rule, size=24, h=0.66)))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def round_turn_slide(prs, title, items, note_lines, prompt=None,
                     icon_name="whiteboard"):
    """Three numbers to round on whiteboards. Each row shows the number and
    which place; one click reveals that row's line, arrow and answer."""
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.60, 1.36, 12.20, 0.46,
            prompt or "Round each number on your whiteboard. Then check.", size=20,
            bold=True, color=CHALK)
    reveal = []
    for index, (value, place) in enumerate(items):
        y = 2.05 + index * 1.62
        V.panel(sl, 0.60, y, 12.15, 1.48)
        textbox(sl, 0.80, y + 0.14, 4.20, 0.50, "%d.  Round %d" % (index + 1, value),
                size=26, bold=True, color=BLACK)
        textbox(sl, 0.80, y + 0.74, 4.20, 0.46,
                "to the nearest %s" % PLACE_NAME[place], size=19, color=CHALK)
        low, high, mid, rounded = rounding(value, place)

        def draw(value=value, place=place, y=y, rounded=rounded):
            line = round_line(sl, 5.05, y + 0.80, 4.70, value, place, label_size=16,
                              value_size=18, halfway_word=False)
            return (bar_shapes(line)
                    + V.answer_banner(sl, 10.15, y + 0.42, 2.40, str(rounded),
                                      size=26, h=0.64))
        reveal.append(capture(sl, draw))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


def round_practice_slide(prs, title, worked, questions, note_lines):
    """Worked example plus a graded set for the fluency book, answers one click
    each. worked: dict(value, place, caption, hints)."""
    sl = white_slide(prs, title, icon_name="gridbook")

    def draw_worked(sl_, px, py):
        textbox(sl_, px + 0.20, py + 0.12, 4.70, 0.46,
                "Round %d to the nearest %s." % (worked["value"],
                                                PLACE_NAME[worked["place"]]),
                size=18, bold=True, color=BLACK)
        line = round_line(sl_, px + 0.55, py + 1.30, 3.90, worked["value"],
                          worked["place"], label_size=16, value_size=18)
        del line
        textbox(sl_, px + 0.20, py + 2.30, 4.70, 0.46, worked["caption"], size=21,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)
        textbox(sl_, px + 0.20, py + 2.84, 4.70, 1.40, worked["hints"], size=15,
                color=CHALK, space_after=4)

    worked_panel(sl, 0.55, 1.45, 5.05, 5.25, "Worked example - copy this method",
                 draw_worked)
    textbox(sl, 5.90, 1.52, 6.90, 0.80,
            "Write these in your fluency book. Each one is a little harder than "
            "the last.", size=18, bold=True, color=CHALK)
    reveal = []
    for index, (prompt, answer) in enumerate(questions):
        cx = 5.90 + (index % 2) * 3.55
        cy = 2.44 + (index // 2) * 1.42
        V.panel(sl, cx, cy, 3.35, 1.26)
        textbox(sl, cx + 0.12, cy + 0.10, 3.14, 0.60, "%d.  %s" % (index + 1, prompt),
                size=17, bold=True, color=BLACK)
        reveal.append(capture(sl, lambda cx=cx, cy=cy, answer=answer: textbox(
            sl, cx + 0.16, cy + 0.74, 3.05, 0.44, answer, size=21, bold=True,
            color=GREEN)))
    textbox(sl, 5.90, 6.72, 6.90, 0.46,
            "Find the two benchmarks. Look at the digit to the right.", size=17,
            color=CHALK)
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl


ROUND_FLUENCY_NOTE = [
    "SAY:",
    "- Number fluency next. Rounding.",
    "- We find the two benchmarks either side, then ask: which one is closer?",
    "- The digit just to the right of the rounding place decides.",
    "- 5 or more rounds up. 4 or less rounds down.",
    "",
    "DO:",
    "- Fluency books open. Whiteboards out for the second slide.",
    "",
    "TEACHER NOTES:",
    "Rounding feeds the lesson: every word problem today starts with an",
    "estimate, and the estimate is how students check the column answer.",
    "Point to the place-value chart every time - the deciding digit is a",
    "place, not just the next number along.",
]


def round_fluency(prs, divider_focus, model, turn, practice):
    divider_fluency(prs, divider_focus, ROUND_FLUENCY_NOTE)
    round_model_slide(prs, **model)
    round_turn_slide(prs, **turn)
    round_practice_slide(prs, **practice)


# --------------------------------------------------------------------------------------
# Small shared helpers
# --------------------------------------------------------------------------------------

def step_at(sl, x, y, number, text, w=4.55, size=17):
    """An orange Step chip with its instruction beside it."""
    return [step_chip(sl, x, y, "Step %d" % number),
            textbox(sl, x + 1.45, y - 0.03, w, 0.80, text, size=size, color=BLACK)]


def ring(sl, cx, cy, w, h, color=GREEN, line_w=3.0):
    band = add_shape(sl, MSO_SHAPE.OVAL, cx - w / 2.0, cy - h / 2.0, w, h)
    band.fill.background()
    band.line.color.rgb = color
    band.line.width = Pt(line_w)
    return band


def option_row(sl, options, y=2.20, h=1.00, size=28, x0=0.80, step=2.95, w=2.75):
    """Four lettered option cards for a hinge question; returns their centres."""
    centres = []
    for index, (letter, value) in enumerate(options):
        x = x0 + index * step
        _rect(sl, x, y, w, h, PALE_BLUE, line=BLUE)
        textbox(sl, x + 0.10, y + 0.05, 0.45, 0.40, letter, size=18, bold=True,
                color=BLUE)
        textbox(sl, x + 0.30, y, w - 0.40, h, value, size=size, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        centres.append((x + w / 2.0, y + h / 2.0))
    return centres


def sentence(sl, x, y, w, text, size=24, color=BLUE, h=0.56,
             align=PP_ALIGN.LEFT):
    return textbox(sl, x, y, w, h, text, size=size, bold=True, color=color,
                   align=align, anchor=MSO_ANCHOR.MIDDLE)


def circles(sl, x, y, groups, per, d=0.95, dot=0.16, gap=0.18, colour=ORANGE,
            per_row=None):
    """`groups` circles with `per` dots in each - sharing and grouping pictures.
    Returns one shape list per circle so each group can arrive on a click."""
    out = []
    per_row = per_row or min(per, 3)
    for g in range(groups):
        cx = x + g * (d + gap)
        made = [_rect(sl, cx, y, d, d, WHITE, line=CHALK, line_w=1.5,
                      kind=MSO_SHAPE.OVAL)]
        rows = -(-per // per_row)
        block_w = per_row * dot + (per_row - 1) * 0.06
        block_h = rows * dot + (rows - 1) * 0.06
        ox = cx + (d - block_w) / 2.0
        oy = y + (d - block_h) / 2.0
        for i in range(per):
            dx = ox + (i % per_row) * (dot + 0.06)
            dy = oy + (i // per_row) * (dot + 0.06)
            made.append(_rect(sl, dx, dy, dot, dot, colour, line=None,
                              kind=MSO_SHAPE.OVAL))
        out.append(made)
    return out


# --------------------------------------------------------------------------------------
# A two-step word problem
# --------------------------------------------------------------------------------------

def two_step_slide(prs, title, icon_name, prompt, blocks, texts, answer,
                   note_lines, prompt_size=20):
    """Two steps, each with its own bar and its own set-out, one click each.

    blocks: [(draw_bar(sl, x, y), draw_calc(sl, x, y)), ...] for step 1 and 2.
    texts:  five instruction lines - draw step 1, solve step 1, draw step 2,
            solve step 2, estimate check. The answer banner is the last click.
    """
    sl = white_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.60, 1.34, 12.20, 0.95, prompt, size=prompt_size, bold=True,
            color=CHALK)
    reveal = []
    pitch = 0.78

    def chip(number, text):
        ly = 2.40 + (number - 1) * pitch
        return [step_chip(sl, STEP_X, ly, "Step %d" % number),
                textbox(sl, TEXT_X, ly - 0.03, TEXT_W, pitch, nb(text), size=17,
                        color=BLACK)]

    for index, (bar, calc) in enumerate(blocks):
        y = 2.42 + index * 1.92
        reveal.append(capture(sl, lambda bar=bar, y=y, index=index: (
            [textbox(sl, 0.60, y - 0.08, 0.40, 0.40, str(index + 1), size=20,
                     bold=True, color=ORANGE)]
            + bar(sl, 1.00, y) + chip(2 * index + 1, texts[2 * index]))))
        reveal.append(capture(sl, lambda calc=calc, y=y, index=index: (
            calc(sl, 4.45, y - 0.10) + chip(2 * index + 2, texts[2 * index + 1]))))
    reveal.append(capture(sl, lambda: chip(5, texts[4])))
    reveal.append(capture(sl, lambda: V.answer_banner(
        sl, STEP_X, 6.38, 6.55, answer, size=22 if len(answer) <= 36 else 19,
        h=0.62)))
    click_reveal(sl, reveal)
    notes(sl, "\n".join(note_lines + ["", click_note(len(reveal))]))
    return sl
