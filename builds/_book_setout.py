"""
Book set-out slides for the You Do (Apply) part of a CATCH session.

Students do the You Do (Apply) in their maths book. The book is not the same
for every year level:
  Years 1-2: a blank scrapbook. No margin. A neat page: date and title at the
             top, a letter for each question, big spaces, and a ruled line at
             the bottom when the work is done.
  Years 3-6: a grid book (not the fluency book). A margin ruled down the left
             (no middle margin), the date in the margin, the title at the top,
             question letters in the margin, and a rule-off under the work.

`add(prs, cfg, at, you_do)` builds three slides and moves them to slide index
`at` (straight after the You Do (Apply) divider, before the Your Turn):
  1. I Do: Set Out Your Book - the teacher models today's page, using the
     session's Core questions, First / Next / Then on clicks.
  2. We Do: Set Up Your Page - students set up their page now, step by step,
     then check it against the neat-page list.
  3. I Do: Gluing In a Sheet - how an A5 (half page) sheet and an A4 (whole
     page) sheet go into the book.

`you_do` is what the Your Turn builder recorded: title, enabler, core and
whether the Your Turn ran over three slides (Years 1-2, letters b, e, h for
the Core) or one (Core letters follow the Enabler's).
"""

import re

from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Pt

from pptx.util import Inches

from _catch_lib import (BLACK, CHALK, ORANGE, WHITE, add_shape, capture,
                        click_note, click_reveal, icon, notes, one, set_runs, textbox,
                        white_slide)
from _intro_lib import GRID, MARGIN, PENCIL, GridBook, _line

SCRAP_LEVELS = ("1", "2")
GLUE = RGBColor(0x5B, 0x9B, 0xD5)
SHEET_LINE = RGBColor(0xBF, 0xBF, 0xBF)
STEP_WORDS = ("First", "Next", "Then")

TEXT = {
    "scrap": dict(
        book="Scrapbook",
        steps=[
            "Turn to the next clean page. Write the date and the title at the top.",
            "Write the letter for each question. Leave a big space between "
            "questions.",
            "When you finish, use a ruler to draw a line at the bottom.",
        ],
        set_up=[
            "Open to the next clean page.",
            "Write the date and today's title at the top.",
            "Write the letter of your first question, ready to start.",
        ],
        neat=["Next clean page", "Date and title at the top",
              "A letter for each question", "Big spaces, neat writing",
              "Ruler line at the bottom"],
        working="draw it, then write it",
    ),
    "grid": dict(
        book="Grid Book",
        steps=[
            "Rule a margin on the left. Date in the margin, title at the top.",
            "Question letters in the margin. One digit in each square. Skip a "
            "line.",
            "When you finish, rule off under your work with a ruler.",
        ],
        set_up=[
            "Rule your margin down the left with a ruler.",
            "Write the date in the margin and today's title at the top.",
            "Write the letter of your first question in the margin.",
        ],
        neat=["Margin ruled down the left", "Date in the margin, title at the top",
              "Question letters in the margin", "One digit in each square",
              "Rule off under your work"],
        working="working out",
    ),
}

GLUE_TEXT = {
    "scrap": {
        "A5": ["Cut along the line.",
               "Turn it over. Glue the corners and the edges.",
               "Stick it under your title. Press it flat."],
        "A4": ["Keep it whole. It fits on one page.",
               "Turn it over. Glue the corners and the edges.",
               "Stick it on a clean page. Press it flat."],
    },
    "grid": {
        "A5": ["Cut along the line.",
               "Glue the corners and the edges on the back.",
               "Stick it right of the margin, under your title."],
        "A4": ["Trim a thin strip off the edges so it fits.",
               "Glue the corners and the edges on the back.",
               "Stick it on a new page, right of the margin."],
    },
}


def _slide(prs, title, icon_name, prompt):
    """A white slide with the title high (like the Your Turn) and a prompt line."""
    sl = white_slide(prs, title, icon_name=icon_name)
    head = one(sl, "1530")
    head.top, head.height = Inches(0.20), Inches(0.62)
    set_runs(head, title, size=28)
    textbox(sl, 0.45, 0.92, 11.20, 0.45, prompt, size=18, bold=True, color=CHALK)
    return sl


def _kind(cfg):
    return "scrap" if cfg.get("fluency_level") in SCRAP_LEVELS else "grid"


def _core_items(you_do):
    """[(letter, question)] for the Core questions, lettered as on the Your Turn."""
    core = you_do["core"]["questions"]
    if you_do["three"]:
        letters = "beh"
    else:
        start = len(you_do["enabler"]["questions"])
        letters = "abcdefghijklmnop"[start:start + len(core)]
    return [(letter, q) for letter, (q, _) in zip(letters, core)]


def _page_line(question, room):
    """What the page shows for a question: the number sentence with a gap for
    the answer, or None when it is a worded question (working goes there)."""
    if "=" in question or len(question) <= min(room, 20):
        text = re.sub(r"\?", "____", question)
        if "=" not in text and len(text) <= room - 4:
            text += " = ____"
        return text if len(text) <= room else None
    return None


def _title_of(you_do):
    return re.sub(r"^Your Turn:\s*", "", you_do["title"])


def _steps_column(sl, x, y, w, lines, size=18, gap=0.16):
    """First / Next / Then down a column; returns one shape list per step."""
    out = []
    for word, line in zip(STEP_WORDS, lines):
        def draw(y=y, word=word, line=line):
            chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, 1.05, 0.46)
            chip.fill.solid()
            chip.fill.fore_color.rgb = ORANGE
            chip.line.fill.background()
            tf = chip.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            run = tf.paragraphs[0].add_run()
            run.text = word
            run.font.size = Pt(16)
            run.font.bold = True
            run.font.color.rgb = WHITE
            tf.paragraphs[0].alignment = PP_ALIGN.CENTER
            textbox(sl, x + 1.15, y - 0.02, w - 1.15, 1.30, line, size=size,
                    color=BLACK)
        out.append(capture(sl, draw))
        y += 1.30 + gap
    return out


# --------------------------------------------------------------------------------------
# 1. I Do: Set Out Your Book
# --------------------------------------------------------------------------------------

def i_do_setout(prs, cfg, you_do):
    kind = _kind(cfg)
    text = TEXT[kind]
    title = _title_of(you_do)
    sl = _slide(prs, "I Do: Set Out Your %s" % text["book"], "teacher",
                "Watch me set out today's page: %s" % title)

    cols, rows, cell = 20, 11 if kind == "scrap" else 12, 0.40
    page = GridBook(sl, 0.45, 1.60, cols, rows, cell,
                    paper="blank" if kind == "scrap" else "grid")
    left = 1 if kind == "scrap" else 3          # the work starts at left + 1
    room = cols - left - 1

    first = []
    if kind == "grid":
        first.append(("v", 3))
        first.append(("t", 0, 0, "Date", {"span": 3, "size": 13, "color": PENCIL}))
        first.append(("t", 0, 4, title, {"span": cols - 5, "align": "l",
                                         "bold": True, "size": 17}))
    else:
        first.append(("t", 0, 0, "Date", {"span": 3, "size": 14, "color": PENCIL}))
        first.append(("t", 0, 4, title, {"span": cols - 5, "align": "l",
                                         "bold": True, "size": 18}))

    second, row = [], 2
    for letter, question in _core_items(you_do):
        col = 0 if kind == "scrap" else 1
        second.append(("t", row, col, "(%s)" % letter,
                       {"span": 2, "size": 15, "bold": True}))
        line = _page_line(question, room)
        if line:
            second.append(("t", row, left + 1, line,
                           {"span": room, "align": "l", "size": 15}))
        else:
            second.append(("t", row, left + 1, text["working"],
                           {"span": room, "align": "l", "size": 13,
                            "color": GRID}))
            second.append(("t", row + 1, left + 1, "Answer: ____",
                           {"span": room, "align": "l", "size": 15}))
        row += 3
    third = [("h", row - 1, 0, cols - 1, PENCIL, 3.0)]

    steps = _steps_column(sl, 8.75, 1.70, 4.25, text["steps"])
    reveal = [steps[0] + page.draw(first), steps[1] + page.draw(second),
              steps[2] + page.draw(third)]
    click_reveal(sl, reveal)

    if kind == "scrap":
        say = [
            "- Before you start, watch how I set out my scrapbook page.",
            "- First, I turn to the next clean page. I write the date and the",
            "  title at the top.",
            "- Next, I write the letter for each question and leave a big space.",
            "- Then, when I finish, I use a ruler to draw a line at the bottom.",
        ]
        do = ["- Model on the board or under the visualiser, one click a step.",
              "- Ruler: hold it flat with a starfish hand, pencil along the edge.",
              "- No margin in the scrapbook."]
    else:
        say = [
            "- Before you start, watch how I set out my grid book page.",
            "- First, I rule a margin down the left with a ruler. The date goes",
            "  in the margin, the title at the top.",
            "- Next, each question letter goes in the margin. One digit in each",
            "  square, and I skip a line between questions.",
            "- Then, when I finish, I rule off under my work.",
        ]
        do = ["- Model on the board or under the visualiser, one click a step.",
              "- One margin on the left only: no middle margin in this book.",
              "- This is the maths grid book, not the fluency book."]
    notes(sl, "\n".join(
        ["SAY:"] + say + ["", "DO:"] + do + [
            "",
            "TEACHER NOTES:",
            "You Do (Apply) set-out, about 1 minute. The page uses today's Core",
            "questions so students see exactly where their work goes.",
            "",
            "CLICK 1 - First: date and title%s." % (
                "" if kind == "scrap" else ", margin"),
            "CLICK 2 - Next: the Core questions set out.",
            "CLICK 3 - Then: the %s." % (
                "ruled line at the bottom" if kind == "scrap" else "rule-off"),
            "",
            click_note(len(reveal)),
        ]))
    return sl


# --------------------------------------------------------------------------------------
# 2. We Do: Set Up Your Page
# --------------------------------------------------------------------------------------

def we_do_setup(prs, cfg, you_do):
    kind = _kind(cfg)
    text = TEXT[kind]
    title = _title_of(you_do)
    sl = _slide(prs, "We Do: Set Up Your Page", "gridbook",
                "Set up your %s page with me, one step at a time."
                % text["book"].lower())

    cols, rows, cell = 14, 8, 0.40
    page = GridBook(sl, 0.45, 1.70, cols, rows, cell,
                    paper="blank" if kind == "scrap" else "grid")
    first_letter = "a"
    if kind == "grid":
        items = [[("v", 3)],
                 [("t", 0, 0, "Date", {"span": 3, "size": 13, "color": PENCIL}),
                  ("t", 0, 4, title, {"span": cols - 5, "align": "l", "bold": True,
                                      "size": 16})],
                 [("t", 2, 1, "(%s)" % first_letter,
                   {"span": 2, "size": 15, "bold": True})]]
    else:
        items = [[],
                 [("t", 0, 0, "Date", {"span": 3, "size": 14, "color": PENCIL}),
                  ("t", 0, 4, title, {"span": cols - 5, "align": "l", "bold": True,
                                      "size": 16})],
                 [("t", 2, 0, "(%s)" % first_letter,
                   {"span": 2, "size": 15, "bold": True})]]

    steps = _steps_column(sl, 6.35, 1.75, 3.55, text["set_up"], size=18, gap=0.10)
    # The check list students hold their page against.
    box = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 10.15, 1.75, 2.85, 4.30)
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(0xEC, 0xF5, 0xEC)
    box.line.fill.background()
    textbox(sl, 10.25, 1.82, 2.65, 0.40, "A neat page", size=17, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    for k, line in enumerate(text["neat"]):
        icon(sl, "tick", 10.27, 2.32 + k * 0.72, 0.38)
        textbox(sl, 10.85, 2.30 + k * 0.72, 2.10, 0.70, line, size=14, color=BLACK)
    textbox(sl, 0.45, 5.10, 5.60, 0.95,
            "Check with your partner: is your page set up like this?", size=16,
            bold=True, color=CHALK)
    reveal = [steps[k] + page.draw(items[k]) for k in range(3)]
    click_reveal(sl, reveal)

    if kind == "scrap":
        say = ["- Scrapbooks out. We set up the page together.",
               "- First, open to the next clean page. Show me... thumbs up when "
               "you are there.",
               "- Next, write the date and today's title at the top.",
               "- Then, write the letter of your first question, ready to start."]
    else:
        say = ["- Grid books out. We set up the page together.",
               "- First, rule your margin down the left with a ruler.",
               "- Next, the date in the margin and today's title at the top.",
               "- Then, the letter of your first question in the margin."]
    notes(sl, "\n".join(
        ["SAY:"] + say + [
            "- Turn to your partner. Check your page against A neat page.",
            "",
            "DO:",
            "- One click a step: students do each step as it appears.",
            "- SCAN the books: 80%+ -> start the Your Turn. Less -> show one",
            "  neat page under the visualiser, those students redo the step.",
            "",
            "TEACHER NOTES:",
            "About 2 minutes. The first letter shown is (a); a student starting",
            "at Core or Extension writes their own first letter.",
            "",
            "CLICK 1 - First: %s." % (
                "the next clean page" if kind == "scrap" else "the margin"),
            "CLICK 2 - Next: date and title.",
            "CLICK 3 - Then: the first question letter.",
            "",
            click_note(len(reveal)),
        ]))
    return sl


# --------------------------------------------------------------------------------------
# 3. I Do: Gluing In a Sheet (A5 and A4)
# --------------------------------------------------------------------------------------

def _sheet(sl, x, y, w, h, dashed=False):
    """A worksheet: a white page with grey lines of print."""
    page = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
    page.fill.solid()
    page.fill.fore_color.rgb = WHITE
    page.line.color.rgb = PENCIL
    page.line.width = Pt(1.5)
    if dashed:
        page.line.dash_style = MSO_LINE.DASH
    made = [page]
    lines = max(2, int((h - 0.20) / 0.18))
    for k in range(lines):
        ly = y + 0.14 + k * (h - 0.24) / lines
        made.append(_line(sl, x + 0.10, ly, x + w - 0.10 - (0.3 if k % 3 == 2 else 0),
                          ly, SHEET_LINE, 2.0))
    return made


def _glue_dots(sl, x, y, w, h):
    made = []
    d = 0.13
    points = [(0, 0), (0.5, 0), (1, 0), (0, 0.5), (1, 0.5), (0, 1), (0.5, 1), (1, 1)]
    for fx, fy in points:
        dot = add_shape(sl, MSO_SHAPE.OVAL, x + 0.05 + fx * (w - 0.10) - d / 2,
                        y + 0.05 + fy * (h - 0.10) - d / 2, d, d)
        dot.fill.solid()
        dot.fill.fore_color.rgb = GLUE
        dot.line.fill.background()
        made.append(dot)
    return made


def _book_page(sl, x, y, w, h, kind):
    """A small book page: blank scrapbook or grid book with a left margin."""
    if kind == "scrap":
        page = add_shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h)
        page.fill.solid()
        page.fill.fore_color.rgb = WHITE
        page.line.color.rgb = PENCIL
        page.line.width = Pt(2.0)
        gutter = 0.0
        right, bottom = x + w, y + h
    else:
        cell = 0.16
        cols, rows = int(w / cell), int(h / cell)
        book = GridBook(sl, x, y, cols, rows, cell)
        book.draw([("v", 2)])
        gutter = 2 * cell
        right, bottom = x + cols * cell, y + rows * cell
    # the date and the title, written at the top
    _line(sl, x + 0.08, y + 0.17, x + gutter + 0.02 if gutter else x + 0.38,
          y + 0.17, PENCIL, 2.5)
    _line(sl, x + gutter + 0.20 if gutter else x + 0.50, y + 0.17,
          x + w * 0.75, y + 0.17, PENCIL, 3.5)
    return gutter, right, bottom


def glue_slide(prs, cfg):
    kind = _kind(cfg)
    book = TEXT[kind]["book"].lower()
    sl = _slide(prs, "I Do: Gluing In a Sheet", "teacher",
                "Some days there is a sheet to glue into your %s." % book)
    reveal = []
    for p, (size, label) in enumerate((("A5", "A5 sheet: half a page"),
                                       ("A4", "A4 sheet: a whole page"))):
        x = 0.45 + p * 6.30
        panel = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, 1.60, 6.05, 5.55)
        panel.adjustments[0] = 0.04
        panel.fill.solid()
        panel.fill.fore_color.rgb = RGBColor(0xF4, 0xF6, 0xF8)
        panel.line.fill.background()
        textbox(sl, x + 0.15, 1.66, 5.75, 0.42, label, size=19, bold=True,
                color=CHALK)

        # The loose sheet, glue dots on the back.
        if size == "A5":
            sw, sh = 2.05, 1.45
        else:
            sw, sh = 1.55, 2.20
        sy = 2.20 + (2.20 - sh) / 2.0
        _sheet(sl, x + 0.25, sy, sw, sh, dashed=(size == "A5"))
        if size == "A5":
            textbox(sl, x + 0.25, sy + sh + 0.02, sw, 0.30, "cut on the line",
                    size=12, italic=True, color=CHALK, align=PP_ALIGN.CENTER)
        glue = capture(sl, lambda x=x, sy=sy, sw=sw, sh=sh: _glue_dots(
            sl, x + 0.25, sy, sw, sh))
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, x + 2.45, 3.05, 0.55, 0.40)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = ORANGE
        arrow.line.fill.background()

        # The book page it goes into.
        bx, by, bw, bh = x + 3.25, 2.20, 2.55, 2.20 if kind == "grid" else 2.30
        if kind == "scrap":
            bw = 1.70
            bx = x + 3.55
        gutter, right, bottom = _book_page(sl, bx, by, bw, bh, kind)
        inner_x = bx + gutter + 0.06
        inner_w = right - inner_x - 0.06
        if size == "A5":
            stuck = capture(sl, lambda: _sheet(sl, inner_x, by + 0.34, inner_w,
                                                min(inner_w * 0.70, bh * 0.48)))
        else:
            stuck = capture(sl, lambda: _sheet(sl, inner_x, by + 0.34, inner_w,
                                                bottom - by - 0.42))
        lines = GLUE_TEXT[kind][size]
        ty = 4.62
        steps = []
        for word, line in zip(STEP_WORDS, lines):
            steps.append(capture(sl, lambda ty=ty, word=word, line=line: textbox(
                sl, x + 0.20, ty, 5.70, 0.80, "%s: %s" % (word, line), size=17,
                color=BLACK)))
            ty += 0.80
        reveal += [steps[0], steps[1] + glue, steps[2] + stuck]
    click_reveal(sl, reveal)

    if kind == "scrap":
        say = ["- Some days you glue a sheet into your scrapbook. Watch me.",
               "- A small sheet: first, cut along the line. Next, glue the corners "
               "and edges.",
               "  Then, stick it under your title and press it flat.",
               "- A big sheet fits on one page. Glue the corners and edges and press "
               "it flat."]
    else:
        say = ["- Some days you glue a sheet into your grid book. Watch me.",
               "- A5, half a page: first, cut along the line. Next, glue the corners",
               "  and edges. Then, stick it right of the margin, under your title.",
               "- A4, a whole page: trim a thin strip off the edges so it fits right",
               "  of the margin, glue it, and stick it on a new page."]
    notes(sl, "\n".join(
        ["SAY:"] + say + [
            "",
            "DO:",
            "- Model with a real sheet and glue stick under the visualiser.",
            "- Glue on the corners and the edges, not a big blob in the middle.",
            "- No sheet today? Show this slide once and move on.",
            "",
            "TEACHER NOTES:",
            "About 1 minute. Same steps every time, so gluing in becomes a routine.",
            "",
            "CLICK 1 to 3 - A5: First, Next (glue), Then (stuck in).",
            "CLICK 4 to 6 - A4: First, Next (glue), Then (stuck in).",
            "",
            click_note(len(reveal)),
        ]))
    return sl


def add(prs, cfg, at, you_do):
    """Build the three set-out slides and move them to index `at`."""
    i_do_setout(prs, cfg, you_do)
    we_do_setup(prs, cfg, you_do)
    glue_slide(prs, cfg)
    lst = prs.slides._sldIdLst
    made = list(lst)[-3:]
    for element in made:
        lst.remove(element)
    for k, element in enumerate(made):
        lst.insert(at + k, element)
