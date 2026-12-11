"""Shared pieces for the three 'Introduction to Slides & Fluency' decks
(Years 1-2, Years 3-4, Years 5-6).

The Daily Review halves (symbols, routines, lesson structure) are identical in
every deck; only the Number Fluency halves change with the year level. This
module holds what both halves and every level share: answer checking, the
ruled page, dividers, the Speedy Number Facts set-out and quiz, and the
teacher's grid-book sections slide.
"""

import math
import re

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

import _catch_lib as L
import _intro_lib as I
from _intro_lib import cells, note_block

SQ = {"size": 11}          # Q labels in the one-box margin
HDR = {"size": 13, "bold": True, "color": I.BLUE}   # place-value column headers
RED = L.RED

SPEEDY = "Speedy Number Facts"

# One colour per grid-book section - the same on the slide and the cut-out tabs.
SECTIONS = [
    ("Addition", "+", RGBColor(0x1F, 0x77, 0xB4)),
    ("Subtraction", "−", RGBColor(0xD8, 0x32, 0x1F)),
    ("Multiplication", "×", RGBColor(0x46, 0x99, 0x47)),
    ("Division", "÷", RGBColor(0x6B, 0x4F, 0x9E)),
    (SPEEDY, None, RGBColor(0xE8, 0x71, 0x1C)),   # drawn: a white lightning bolt
]

BOOKS = (48, 64)   # the school's grid books, in pages (one side = one page)


def section_pages(total):
    """Equal pages per section; whatever does not divide evenly is spare.

    The page count per section is kept EVEN so every section starts on a
    right-hand (odd) page - a tab on a left-hand page would sit in the
    binding instead of sticking out of the book.
    """
    each = total // len(SECTIONS)
    each -= each % 2
    ranges = [(i * each + 1, (i + 1) * each) for i in range(len(SECTIONS))]
    spare = (each * len(SECTIONS) + 1, total)
    return each, ranges, spare


# --------------------------------------------------------------------------------------
# Answer checking - every printed answer is worked out before it reaches a slide
# --------------------------------------------------------------------------------------

# Longest first: "in groups of" must be read before "groups of".
WORDS = [(" in groups of ", "/"), (" shared between ", "/"), (" groups of ", "*"),
         (" rows of ", "*")]


def check(q, a):
    expr = q.replace("×", "*").replace("÷", "/").replace("−", "-")
    for word, op in WORDS:
        expr = expr.replace(word, op)
    expr = re.sub(r"(?<=\d) (?=\d{3})", "", expr)          # 1 234 -> 1234
    if expr.startswith("double "):
        expr = "2*" + expr[len("double "):]
    if expr.startswith("half of "):
        expr = expr[len("half of "):] + "/2"
    answer = re.sub(r"(?<=\d) (?=\d{3})", "", a)
    if " r " in answer:
        quotient, remainder = [int(v) for v in answer.split()[0::2]]
        top, bottom = [int(v) for v in expr.split("/")]
        assert (top // bottom, top % bottom) == (quotient, remainder), (q, a)
        return
    value = eval(expr)  # noqa: S307 - our own arithmetic strings
    want = float(answer.split()[0])
    assert math.isclose(value, want, abs_tol=1e-9), "%s = %s, not %s" % (q, value, a)


def sets(mild, warm, spicy):
    out = [("mild", mild), ("warm", warm), ("spicy", spicy)]
    for _, qs in out:
        for q, a in qs:
            check(q, a)
    return out


def margins(title, date="3/2", middle=True, size=20):
    """The ruled page every model starts from: margin(s), date and title."""
    lines = [("v", 1), ("v", 8), ("v", 9)] if middle else [("v", 1)]
    return lines + [("t", 0, 0, date, {"size": 10}),
                    ("t", 0, 1, title, {"span": 7, "align": "l", "size": size}),
                    ("h", 1, 1, 7)]


def choice_notes(ask, routine, expect, why, cold=None):
    say = [ask, routine]
    if cold:
        say.append(cold)
    return note_block(say, clicks=["the answer: %s %s" % (expect, why)])


# --------------------------------------------------------------------------------------
# Session furniture
# --------------------------------------------------------------------------------------

def header(prs, n, review, fluency):
    sl = L.section_header(prs, "Session %d" % n, "Introduction to Slides & Fluency",
                          ["Session %d: Daily Review - %s. Number Fluency - %s."
                           % (n, review, fluency)])
    L.set_para(L.one(sl, "969"), 2, "Daily Review + Number Fluency")
    return sl


def review_div(prs, focus):
    L.divider_review(prs, focus, [
        "SAY:",
        "- Daily Review. Today we are learning how our maths slides work: %s."
        % focus.split(": ", 1)[-1],
        "",
        "TEACHER NOTES:",
        "About 5 minutes. Keep it brisk - one line of feedback for a correct answer.",
    ])


def fluency_div(prs, title, extra=None, whiteboard=False):
    section = title if title in [s[0] for s in SECTIONS] else None
    open_line = ("- Number Fluency. Grid books open at your %s section, on the next "
                 "clean page." % section if section else
                 "- Number Fluency. Grid books open to a new page.")
    goal = "About 5 minutes. The goal these two weeks is a neat, ruled set-out every time."
    if whiteboard:
        # Years 1-2: all fluency is on mini whiteboards, never in a book
        open_line = "- Number Fluency. Whiteboards and markers out, boards wiped clean."
        goal = ("About 5 minutes. Years 1-2 do all fluency on whiteboards. The goal "
                "these two weeks is big, neat whiteboard work and the Write it, Chin "
                "it, Show me routine.")
    L.divider_fluency(prs, title, [
        "SAY:",
        open_line,
        "- Our fluency title today is %s. That is the title you will write." % title,
    ] + (extra or []) + [
        "",
        "TEACHER NOTES:",
        goal,
    ])


def tips_slide(prs, boxes_tip, photo_name="book_tips.jpg"):
    """Five tips for a neat book; the first (boxes) changes with the year level."""
    I.list_reveal(prs, "Tips for a neat book", [
        boxes_tip,
        ("Skip a row", "between questions."),
        ("Box answers:", "Box your final answer so it is easy to find."),
        ("Pencil:", "Use a pencil so you can rub out."),
        ("Rule off:", "Rule a line under your work when you finish."),
    ], note_block(["Five tips for a book you can be proud of.",
                   "Turn & Talk: Which tip will help you most? Why?"],
                  clicks=[boxes_tip[1][0].lower() + boxes_tip[1][1:],
                          "skip a row.", "box answers.", "use a pencil.", "rule off."]),
        response="gridbook", photo_name=photo_name)


# --------------------------------------------------------------------------------------
# Speedy Number Facts - the same set-out and timed slide at every level
# --------------------------------------------------------------------------------------

def speedy_steps(first_left, first_right, middle=True):
    """Set-out steps. first_left / first_right: four sample answers each."""
    right_col = 9 if middle else 8
    return [
        ("First", "Date in the margin. Title: %s." % SPEEDY,
         [("t", 0, 0, "3/2", {"size": 10}),
          ("t", 0, 1, SPEEDY, {"span": 7, "align": "l", "size": 17}),
          ("h", 1, 1, 7)]),
        ("Next", "Answers only. Q1 to Q15 go down the left. No skipped rows.",
         [item for r, a in enumerate(first_left)
          for item in [("t", 2 + r, 0, "Q%d" % (r + 1), SQ)] + cells(2 + r, 1, a)]),
        ("Then", ("Q16 to Q30 go down the right side." if middle else
                  "Q16 to Q30 start again at the top, halfway across."),
         [item for r, a in enumerate(first_right)
          for item in [("t", 2 + r, right_col - 1, "Q%d" % (r + 16), {"size": 9})]
          + cells(2 + r, right_col, a)]),
        ("Last", "Mark it. Write your score and time. Rule off.",
         [("t", 9, 1, "Score: 28/30", {"span": 6, "align": "l", "size": 16}),
          ("t", 9, 9, "Time: 2:45", {"span": 6, "align": "l", "size": 16}),
          ("h", 10, 0, 14, RED)]),
    ]


def facts_steps(facts, middle=True):
    """Set-out steps whose sample answers are this session's Q1-4 and Q16-19."""
    return speedy_steps([a for _, a in facts[:4]], [a for _, a in facts[15:19]],
                        middle)


def speedy_setup(prs, title, first, steps, middle=True, base=None, clicks=None,
                 paper="grid", response="gridbook"):
    say = ["%s is a race against yourself. Answers only, as fast as you can." % SPEEDY]
    if first:
        say += ["Here is how to set it out. It is the same every week."]
    else:
        say += ["Same set-out as last week. Check yours against mine."]
    I.model_slide(prs, title, steps, note_block(
        say + ["You will compare your score and time each week."],
        clicks=clicks or ["date and the title %s." % SPEEDY,
                "answers only, Q1 to Q15 down the left - no skipped rows.",
                ("Q16 to Q30 down the right side." if middle else
                 "Q16 to Q30 start again at the top, halfway across the page."),
                "mark it, write score out of 30 and time, rule off."]),
        base=base if base is not None else
        ([("v", 1), ("v", 8), ("v", 9)] if middle else [("v", 1)]), paper=paper,
        response=response)


def speedy_quiz(prs, title, facts, kind, extra=(), book="grid book"):
    for q, a in facts:
        check(q, a)
    I.quick_facts(prs, title, facts, note_block(
        ["30 %s. Answers only, in your %s." % (kind, book),
         "When I say Go, start. When you finish, look at the stopwatch and write "
         "your time.",
         "Ready... Go!"],
        do=["Run a stopwatch counting UP on the board. Stop it at 4:00 - the same "
            "cap every week.",
            "Students write the time showing when they finish. Not finished at 4:00?"
            " Write 4:00.",
            "Reveal the answers one column at a time. Students tick or fix, then "
            "write Score out of 30.",
            "Click 2 (answers 11 to 20): Q11 to Q15 are at the bottom of the first "
            "column in the book."],
        clicks=["answers 1 to 10.", "answers 11 to 20.", "answers 21 to 30."],
        teacher=["Scores and times go in the book each week so students can see",
                 "their own growth. Celebrate a better time or score, not the top score."]
        + list(extra)))


# --------------------------------------------------------------------------------------
# Slide 2 - the teacher sets up the grid-book sections (one per operation)
# --------------------------------------------------------------------------------------

TABS_PDF = "Resources/Grid Book Section Tabs.pdf"
TABS_DOCX = "Resources/Grid Book Section Tabs.docx"


def _cell(cell, text, size=14, bold=False, color=None, fill=None, align=None):
    cell.text = ""
    cell.margin_left = cell.margin_right = Inches(0.06)
    cell.margin_top = cell.margin_bottom = Inches(0.02)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = cell.text_frame.paragraphs[0]
    para.alignment = align or PP_ALIGN.CENTER
    run = para.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = L.FONT
    run.font.color.rgb = color or L.BLACK
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill or I.WHITE


def _link(sl, x, y, w, text, href):
    box = L.textbox(sl, x, y, w, 0.40, "", size=15)
    run = box.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(15)
    run.font.bold = True
    run.font.underline = True
    run.font.name = L.FONT
    run.font.color.rgb = RGBColor(0x1B, 0x55, 0xA0)
    run.hyperlink.address = href
    return box


def book_sections_slide(prs, middle=True, level="Years 3-4"):
    """Teacher instructions: split the grid book into one equal section per
    operation, and glue a coloured tab on the first page of each."""
    sl = L.white_slide(prs, "Teacher: Set up the grid book sections",
                       icon_name="teacher")
    steps = [
        "1.  Count the pages (one side = one page) and find the first page of "
        "each section in the table.",
        "2.  Split the book into 5 equal sections - see the table.",
        "3.  Cut out the coloured tab for each section. Glue the strip across the "
        "top of the section's first page, with the thin spine down the right edge. "
        "The tab sticks out past the edge.",
        "4.  Each tab sits lower than the one before, so all five can be seen.",
        "5.  Spare pages at the back stay spare (re-dos, notes).",
    ]
    box = L.textbox(sl, 0.55, 1.45, 6.05, 4.40, steps, size=17, color=L.BLACK,
                    space_after=9)
    del box
    L.textbox(sl, 0.55, 6.00, 6.05, 0.40, "Print the tabs (one A4 page, 5 tabs):",
              size=14, color=L.CHALK)
    _link(sl, 0.55, 6.38, 2.60, "Tabs - PDF", TABS_PDF)
    _link(sl, 3.10, 6.38, 3.40, "Tabs - Word (editable)", TABS_DOCX)

    rows = len(SECTIONS) + 2
    shape = sl.shapes.add_table(rows, 3, Inches(6.85), Inches(1.45), Inches(6.00),
                                Inches(0.40 * rows))
    table = shape.table
    for col, width in enumerate((2.70, 1.65, 1.65)):
        table.columns[col].width = Inches(width)
    for r in range(rows):
        table.rows[r].height = Inches(0.40)
    _cell(table.cell(0, 0), "Section", 14, True, I.WHITE, L.CHALK)
    for c, total in enumerate(BOOKS, 1):
        _cell(table.cell(0, c), "%d-page book" % total, 14, True, I.WHITE, L.CHALK)
    splits = [section_pages(total) for total in BOOKS]
    for i, (name, _, colour) in enumerate(SECTIONS):
        _cell(table.cell(i + 1, 0), name, 14, True, I.WHITE, colour,
              align=PP_ALIGN.LEFT)
        for c, (each, ranges, _) in enumerate(splits, 1):
            first, last = ranges[i]
            _cell(table.cell(i + 1, c), "pages %d-%d" % (first, last), 14)
    _cell(table.cell(rows - 1, 0), "Spare", 14, True, L.BLACK, L.LIGHTBLUE,
          align=PP_ALIGN.LEFT)
    for c, (each, _, (first, last)) in enumerate(splits, 1):
        _cell(table.cell(rows - 1, c), "pages %d-%d" % (first, last), 14,
              fill=L.LIGHTBLUE)
    L.textbox(sl, 6.85, 1.45 + 0.40 * rows + 0.05, 6.00, 0.36,
              "%d pages each in a 48-page book, %d pages each in a 64-page book."
              % (splits[0][0], splits[1][0]), size=13, color=L.CHALK)

    # The closed book from the side: five coloured tabs, each one lower.
    bx, by, bw, bh = 8.10, 4.75, 3.20, 2.35
    page = L.add_shape(sl, MSO_SHAPE.RECTANGLE, bx, by, bw, bh)
    page.fill.solid()
    page.fill.fore_color.rgb = I.WHITE
    page.line.color.rgb = I.GRID
    page.line.width = Pt(1.5)
    for i, (name, symbol, colour) in enumerate(SECTIONS):
        ty = by + 0.12 + i * 0.44
        tab = L.add_shape(sl, MSO_SHAPE.RECTANGLE, bx + bw, ty, 0.55, 0.38)
        tab.fill.solid()
        tab.fill.fore_color.rgb = colour
        tab.line.fill.background()
        if symbol:
            L.textbox(sl, bx + bw, ty, 0.55, 0.38, symbol, size=16, bold=True,
                      color=I.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        else:
            bolt = L.add_shape(sl, MSO_SHAPE.LIGHTNING_BOLT, bx + bw + 0.16, ty + 0.05,
                               0.24, 0.28)
            bolt.fill.solid()
            bolt.fill.fore_color.rgb = I.WHITE
            bolt.line.fill.background()
    strip = L.add_shape(sl, MSO_SHAPE.RECTANGLE, bx + 0.70, by, bw - 0.70, 0.32)
    strip.fill.solid()
    strip.fill.fore_color.rgb = SECTIONS[0][2]
    strip.line.fill.background()
    L.textbox(sl, bx + 0.70, by, bw - 0.70, 0.32, "Addition", size=12, bold=True,
              color=I.WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    L.textbox(sl, 6.85, 5.10, 1.20, 1.60, ["Tabs stick", "out the", "side."],
              size=13, bold=True, color=L.CHALK, align=PP_ALIGN.RIGHT)

    e48, e64 = splits[0][0], splits[1][0]
    L.notes(sl, "\n".join([
        "TEACHER NOTES:",
        "Do this once, before or during Session 1 - a teacher slide, not taught as a lesson.",
        "Each operation has its own section of the Fluency grid book, so a student",
        "always knows where to turn: Session 1 addition, 2 subtraction, 3",
        "multiplication, 4 division, 5 %s - every week." % SPEEDY,
        "Equal sections: %d pages each in a 48-page book (%d spare pages at the back),"
        % (e48, 48 - 5 * e48),
        "%d pages each in a 64-page book (%d spare). A page is one side of a sheet."
        % (e64, 64 - 5 * e64),
        "Each section has an even number of pages, so every section starts on a",
        "right-hand page and its tab can stick out of the side of the book.",
        "Tabs: print 'Grid Book Section Tabs' (PDF, or the Word file to edit) in colour,",
        "one page per student. Each tab is cut out as one piece: the title strip goes",
        "across the top of the section's first page and the thin spine runs down the",
        "right edge, so the small tab sticks out past the page. The tabs are already",
        "staggered (each one lower), so they do not cover each other when the book is",
        "closed. Clear tape over each tab makes it last the year.",
        ("Set the books up before the first lesson - the tabs are fiddly for Years 1-2."
         if not middle else
         "%s: the teacher prints the tabs before Session 1; students count, cut and "
         "glue their own at the start of Session 1." % level),
        "When a section fills up, start a new book - the sections stay in the same order.",
    ] + ([] if middle else [
        "Years 1-2 rule only the left margin (no middle margin).",
    ])))
    return sl


def move_slide(prs, slide, index):
    """Move `slide` to position `index` (0-based) in the deck."""
    ids = prs.slides._sldIdLst
    for entry in list(ids):
        if prs.slides.part.related_part(entry.rId) is slide.part:
            ids.remove(entry)
            ids.insert(index, entry)
            return
    raise ValueError("slide not found")
