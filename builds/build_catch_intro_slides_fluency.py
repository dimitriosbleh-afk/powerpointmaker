"""CATCH - Introduction to Slides & Fluency (10 sessions, first two weeks).

Each session is a ~5 minute Daily Review that teaches the CATCH slide symbols and
routines, then a ~5 minute Number Fluency block that teaches the grid book set-out.
Modelled on the school's Week 3 intro deck. Fluency follows the CATCH day pattern:
S1/S6 addition, S2/S7 subtraction, S3/S8 multiplication, S4/S9 division, S5/S10
timed Speedy Number Facts (Week 1 odd: addition & subtraction facts, Week 2 even:
multiplication facts).

Three decks share every Daily Review slide (symbols, routines, lesson structure);
only the Number Fluency halves and the maths inside the review samples change:

    python builds/build_catch_intro_slides_fluency.py          # Years 3-4
    python builds/build_catch_intro_slides_fluency.py 12       # Years 1-2
    python builds/build_catch_intro_slides_fluency.py 56       # Years 5-6
    python builds/build_catch_intro_slides_fluency.py all
"""

import importlib
import os
import sys

from pptx import Presentation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import _catch_frames as F  # noqa: E402
import _catch_lib as L  # noqa: E402
import _intro_lib as I  # noqa: E402
from _intro_common import (  # noqa: E402
    book_sections_slide, choice_notes, header, move_slide, review_div,
)
from _intro_lib import note_block  # noqa: E402

OUT_DIR = os.path.join(L.ROOT, "output", "CATCH_Intro_Slides_and_Fluency")
LEVELS = {"34": "_intro_fl_34", "12": "_intro_fl_12", "56": "_intro_fl_56"}


def book(lv):
    """Where Number Fluency work goes: a grid book (Years 3-6) or, in Years 1-2,
    a blank scrapbook (no grid, no margins, no section tabs)."""
    return getattr(lv, "BOOK", "grid book")


# ======================================================================================
# Daily Review halves - identical in every deck
# ======================================================================================

def review_1(prs, lv):
    review_div(prs, "Using the Slides: Student Icons")
    I.legend(prs, 5, note_block(
        ["Every slide has a symbol in the top corner. It tells you HOW to answer.",
         "Let's learn the four student symbols."],
        clicks=["Answer out loud - the whole class says the answer together, nice and clear.",
                "Turn & Talk - face your partner, take turns, both people talk.",
                "Thumbs - thumb up for yes or true, thumb down for no or false.",
                "AUSLAN - answer by signing. I will show you the sign first."]))
    I.choice(prs, "What does this symbol mean?", ["Use whiteboard", "Answer out loud"],
             1, choice_notes(
                 "What does this symbol mean? Look at the top corner too.",
                 "Everyone, together, on three: A or B? One, two, three.",
                 "B, answer out loud.",
                 "The same symbol is in the corner, so we answered out loud."),
             shown="choral", response="choral")
    I.choice(prs, "True or False?", ["True", "False"], 0, choice_notes(
        "True or false: this symbol means Turn & Talk.",
        "Thumb up for true, thumb down for false. Hold it on your chest... show me.",
        "A, true.", "Two faces talking to each other means Turn & Talk."),
        shown="turntalk", response="thumb", prompt="This symbol means Turn & Talk.")
    I.choice(prs, "What does this symbol mean?",
             ["Answer in AUSLAN", "Teacher speaking"], 0, choice_notes(
                 "What does this symbol mean? It has a hand in it.",
                 "Everyone, together, on three: A or B? One, two, three.",
                 "A, answer in AUSLAN.",
                 "When we see it, I model the sign and you sign the answer."),
             shown="auslan", response="choral")


def review_2(prs, lv):
    review_div(prs, "Using the Slides: Written Icons")
    I.legend(prs, 6, note_block(
        ["These symbols tell you WHERE to write your answer, and how hard the task is."],
        clicks=["the three gauges - Mild, Warm and Spicy show how hard an activity is.",
                "whiteboard - write it on your mini whiteboard, chin it, then show me.",
                "grid book - this work goes in your Fluency or Maths grid book."
                if book(lv) == "grid book" else
                "book - this work goes in your maths %s." % book(lv)]))
    question, answer, strategy = lv.ROUTINE_2
    I.routine_slide(prs, "Whiteboard practice", question, answer, note_block(
        ["When you see the whiteboard symbol we use the same three steps every time.",
         "Write it... Chin it... Show me."],
        do=["Reset if boards go up early: Boards down. Wait for Show me. Again."],
        clicks=["Write it - students write the answer.",
                "Chin it - board face down against the chin, so nobody copies.",
                "Show me - boards out, scan the room.",
                "the answer %s. Name the strategy: %s" % (answer, strategy)]))
    I.whiteboard_compare(prs, note_block(
        ["Turn & Talk: which whiteboard is better, A or B? Tell your partner why.",
         "Start with: I think ... because ...",
         "Cold call two pairs: How do you know?"],
        clicks=["B - one answer, big and neat, easy to read from the front."]))
    I.match_slide(prs, "Match these symbols to their difficulty.",
                  [("warm", "Warm: medium"), ("mild", "Mild: easy"),
                   ("spicy", "Spicy: hard")],
                  note_block(["Look at each gauge. Is it Mild, Warm or Spicy?",
                              "Write it... Chin it... Show me."],
                             clicks=["gauge 1: Warm - medium, the needle is in the middle.",
                                     "gauge 2: Mild - easy, only a little bit is coloured.",
                                     "gauge 3: Spicy - hard, the gauge is full and red."]),
                  prompt="Write Mild, Warm or Spicy for each one.")


def review_3(prs, lv):
    review_div(prs, "Using the Slides: Teacher Icons")
    I.legend(prs, 7, note_block(
        ["These symbols tell you what I am doing, or what we are using."],
        clicks=["teacher speaking - eyes on me, listen.",
                "hands-on materials - we will use things like blocks or counters.",
                "optional - I may decide to skip this slide."]))
    I.choice(prs, "What does this symbol mean?", ["Teacher speaking", "Answer in AUSLAN"],
             0, choice_notes(
                 "What does this symbol mean?",
                 "Everyone, together, on three: A or B? One, two, three.",
                 "A, teacher speaking.", "When you see it, eyes on me and listen."),
             shown="teacher", response="choral")
    I.choice(prs, "Which symbol means hands-on materials?", ["", "", ""], 1,
             choice_notes("Which symbol means we use hands-on materials like blocks?",
                          "Write the letter. Write it... Chin it... Show me.",
                          "B.", "The blue square with blocks means hands-on materials.",
                          "Cold call: What does symbol A mean?"),
             option_icons=["gridbook", "materials", "thumb"], response="whiteboard")
    I.choice(prs, "True or False?", ["True", "False"], 0, choice_notes(
        "True or false: this symbol means your teacher may skip this slide.",
        "Thumb up for true, thumb down for false. Hold it on your chest... show me.",
        "A, true.", "The orange circle means optional."),
        shown="optional", response="thumb",
        prompt="This symbol means your teacher may skip this slide.")


def review_4(prs, lv):
    review_div(prs, "Using the Slides: Mild, Warm, Spicy")
    I.choice(prs, "Which difficulty is this?", ["Mild", "Warm", "Spicy"], 2,
             choice_notes("Which difficulty is this gauge?",
                          "Write the letter. Write it... Chin it... Show me.",
                          "C, Spicy.", "It is full and red - the hardest."),
             shown="spicy", response="whiteboard")
    I.bands_slide(prs, "Your Turn: three tables", [
        ("mild", "Mild - Enabler", ["Start here if it feels new.",
                                    "The questions help you get going."]),
        ("warm", "Warm - Core", ["Most of us work here.",
                                 "Use the worked example to help you."]),
        ("spicy", "Spicy - Extension", ["Go here when the Core is done.",
                                        "A real challenge!"]),
    ], note_block(
        ["In Your Turn, every slide has three tables: Mild, Warm and Spicy.",
         "You choose where to start. Everyone moves up when they are ready."],
        clicks=["Mild - the Enabler. Start here if it feels new.",
                "Warm - the Core. Most of us work here.",
                "Spicy - the Extension, for when the Core is done."]))
    I.choice(prs, "Turn & Talk: Where next?", ["Mild again", "Warm: Core", "Stop"], 1,
             choice_notes("Mia finished the Mild questions. They were easy. Where next?",
                          "Turn & Talk. Start with: I think ... because ...",
                          "B, the Warm Core table.",
                          "Mild was easy, so she moves up one table.",
                          "Cold call: Why not Spicy straight away?"),
             response="turntalk",
             prompt="Mia finished the Mild questions. They were easy. Where should she go next?")


def review_5(prs, lv):
    review_div(prs, "Using the Slides: How a Lesson Flows")
    I.sequence_slide(prs, "Put our maths lesson in order", [
        ("Your Turn", "gridbook"), ("Daily Review", "whiteboard"),
        ("I Do and We Do", "teacher"), ("Exit Ticket", "whiteboard"),
        ("Number Fluency", "gridbook"), ("CATCH Today", "teacher"),
    ], [5, 1, 4, 2, 0, 3], note_block(
        ["These are the parts of every maths lesson, but they are mixed up.",
         "Turn & Talk: What comes first? What comes last?",
         "Cold call: Why does Exit Ticket come last?"],
        clicks=["1 - CATCH Today: what we are learning and how we will know.",
                "2 - Daily Review.", "3 - Number Fluency.",
                "4 - I Do and We Do. Our Week, new words and hinge questions come here too.",
                "5 - Your Turn.", "6 - Exit Ticket."]),
        prompt="Turn & Talk: What comes first? What comes next?")
    I.list_reveal(prs, "Who does the work?", [
        ("I Do:", "The teacher shows you. You watch and listen.", "teacher"),
        ("We Do:", "We solve it together on whiteboards.", "whiteboard"),
        ("Your Turn:", "You work by yourself in your %s." % book(lv), "gridbook"),
    ], note_block(["In every lesson the work moves from me, to us, to you.",
                   "Everyone, together, on three: who does the work in I Do? One, two, three."],
                  clicks=["I Do - I show you.", "We Do - we do it together.",
                          "Your Turn - you do it by yourself."]),
        response="choral", size=26)


def review_6(prs, lv):
    review_div(prs, "Using the Slides: Icon Quick Quiz")
    I.match_slide(prs, "What does each symbol mean?", [
        ("whiteboard", "Write it on your whiteboard. Chin it. Show me."),
        ("turntalk", "Turn & Talk with your partner."),
        ("teacher", "Listen to your teacher."),
        ("spicy", "Spicy: the hardest table, the Extension."),
    ], note_block(["Some of you may remember these. If one feels new, that's okay.",
                   "For each symbol: Everyone, together, on three - what does it mean?",
                   "CFU CHECKPOINT: most say all four -> move on. Two or more shaky ->",
                   "re-show the Session 1-3 legend slides at the start of tomorrow."],
                  clicks=["whiteboard - write it, chin it, show me.",
                          "Turn & Talk with your partner.", "teacher speaking - listen.",
                          "Spicy - the hardest table, the Extension."]),
        response="choral")
    I.choice(prs, "True or False?", ["True", "False"], 1, choice_notes(
        "True or false: this symbol means work in your %s." % book(lv),
        "Thumb up for true, thumb down for false. Hold it on your chest... show me.",
        "B, false.", "It is the whiteboard symbol. The %s symbol is yellow." % book(lv)),
        shown="whiteboard", response="thumb",
        prompt="This symbol means work in your %s." % book(lv))
    question, answer, strategy = lv.ROUTINE_6
    I.routine_slide(prs, "Whiteboard practice", question, answer, note_block(
        ["Whiteboard routine, by yourself this time.", "Write it... Chin it... Show me."],
        do=["Reset if boards go up early: Boards down. Wait for Show me. Again."],
        clicks=["Write it.", "Chin it.", "Show me - scan the room.",
                "%s. Name the strategy: %s" % (answer, strategy)]))


def counters_hinge(prs):
    """The hinge sample used in Years 1-2 and 3-4: 10 - 4 with counters."""
    def draw(sl):
        made = []
        for i, text in enumerate(("14", "6", "4", "5")):
            I.bar(sl, 1.05 + i * 2.95, 2.55, 2.55, 1.05, "%s   %s" % ("ABCD"[i], text),
                  I.OPTION_FILLS[i], size=30)

        def answer():
            out = [I.ring(sl, 3.90, 2.45, 2.75, 1.25),
                   L.textbox(sl, 1.05, 3.85, 11.3, 0.60, "B. 10 take away 4 is 6.",
                             size=26, bold=True, color=L.GREEN)]
            for k in range(10):
                cx = 1.15 + k * 0.72
                dot = L.add_shape(sl, I.MSO_SHAPE.OVAL, cx, 4.60, 0.52, 0.52)
                dot.fill.solid()
                dot.fill.fore_color.rgb = I.BLUE
                dot.line.fill.background()
                out.append(dot)
                if k >= 6:
                    out.append(I._line(sl, cx - 0.04, 5.16, cx + 0.56, 4.56, L.RED, 3.0))
            return out
        made.append(L.capture(sl, answer))
        return made

    F.hinge(prs, "Hinge: 10 − 4 = ?",
            "Write the letter on your whiteboard. Wait for Show me.", draw,
            "Common mistake: A (14)",
            "Adding instead of taking away. Read the sign before you start.",
            note_block(
                ["This is a hinge question. Everyone answers, then I decide what we do next.",
                 "Write the letter. Write it... Chin it... Show me.",
                 "Cold call: How do you know it is B?",
                 "CFU CHECKPOINT: 80%+ B -> move on. Many A -> point at the minus sign,",
                 "re-ask 10 - 3 on boards before moving on."],
                clicks=["the answer B, 6, with 10 counters and 4 crossed out."], count=False))


def review_7(prs, lv):
    review_div(prs, "Using the Slides: Hinge Questions")
    getattr(lv, "hinge_sample", counters_hinge)(prs)
    I.choice(prs, "True or False?", ["True", "False"], 1, choice_notes(
        "True or false: on a hinge slide, I hold up my board straight away.",
        "Thumb up for true, thumb down for false. Hold it on your chest... show me.",
        "B, false.", "We wait for Show me, so everyone has time to think."),
        shown="whiteboard", response="thumb",
        prompt="On a hinge slide, I hold up my whiteboard straight away.")


def review_8(prs, lv):
    review_div(prs, "Using the Slides: Your Turn")
    items, notes_ = getattr(lv, "YOUR_TURN_HOW", ([
        ("First, Next, Then:", "Read the steps at the top."),
        ("Worked example:", "Look at it in the Core table. Copy the set-out."),
        ("Choose your table:", "Mild, Warm or Spicy. Start where it feels right."),
        ("Check:", "Answers appear one at a time. Tick or fix."),
    ], note_block(["Your Turn is one slide with three tables. Here is how to use it."],
                  clicks=["read First, Next, Then.", "find the worked example in Core.",
                          "choose your table.", "check answers as they appear."])))
    I.list_reveal(prs, "Your Turn: how it works", items, notes_)
    lv.your_turn_sample(prs)


def review_9(prs, lv):
    sample = lv.SAMPLE_9
    review_div(prs, "Using the Slides: CATCH Today, Our Week & Exit Ticket")
    L.li_sc_slide(prs, sample["li"], sample["sc"], [
        "SAY:",
        "- This slide tells us what we want to CATCH today. Read it with me.",
        "- The success criteria are how we know we got there.",
        "- Thumb up if you can already do the first one. Thumb on your chest... show me.",
        "",
        "TEACHER NOTES:",
        "This is a sample. Every lesson starts with this slide, straight after the",
        "lesson title and before the Daily Review.",
    ])
    I.our_week_slide(prs, "Our Week: a sample", sample["moves"],
                     ["What do I know?  What do I do first?", "Does my answer make sense?"],
                     note_block(
                         ["Every lesson has an Our Week slide. It shows the week's moves.",
                          "Done means we learnt it. Today is the one with the thick blue "
                          "border.",
                          "Coming is later in the week.",
                          "Point to today's move. Everyone, together, on three - what is it?",
                          "The questions at the bottom are what we ask ourselves all week."],
                         clicks=["Done - a move we already learnt.", "Today - today's move.",
                                 "Coming - a move later this week.",
                                 "Ask yourself - the questions we use all week. Choral "
                                 "read them."]))
    ticket = L.exit_slide(
        prs, "Complete on your whiteboard. Wait for Show me.", sample["exit"],
        ["Answer: ____________"], note_block(
            ["The Exit Ticket comes at the end of every lesson.",
             "It shows me what you know. Do it by yourself, on your whiteboard.",
             "Write it... Chin it... Show me."],
            clicks=sample["exit_clicks"]),
        title="Exit Ticket: Show what you know", icon_name="whiteboard",
        question_size=26)
    L.click_reveal(ticket, [
        L.capture(ticket, lambda x=x, a=a: L.textbox(
            ticket, x - 0.20, 5.00, 4.60, 0.60, a, size=26, bold=True, color=L.GREEN))
        for x, a in zip((1.30, 7.40), sample["answers"])])


def review_10(prs, lv):
    review_div(prs, "Using the Slides: Show What You Know")
    I.match_slide(prs, "What does each symbol mean?", [
        ("thumb", "Thumb up or thumb down."),
        ("gridbook", "Work in your %s." % book(lv)),
        ("choral", "Answer out loud, nice and clear."),
        ("materials", "Use hands-on materials."),
        ("auslan", "Answer in AUSLAN."),
        ("optional", "Optional: your teacher may skip this slide."),
    ], note_block(["Last icon check. For each symbol:",
                   "Everyone, together, on three - what does it mean? One, two, three.",
                   "CFU CHECKPOINT: re-teach any symbol fewer than 80% say clearly;",
                   "note those students for a quick re-check next week."],
                  clicks=["thumbs.", book(lv) + ".", "answer out loud.",
                          "hands-on materials.", "AUSLAN.", "optional."]),
        response="choral", icon_h=0.70)
    I.model_slide(prs, "Find the mistakes", lv.FIND_MISTAKES, note_block(
        [getattr(lv, "FIND_MISTAKES_SAY",
                 "This book has four mistakes. Turn & Talk: How many can you find?"),
         "Cold call: What should they do instead?"],
        clicks=lv.FIND_MISTAKES_CLICKS),
        base=lv.find_mistakes_base(), response="turntalk",
        paper=getattr(lv, "PAPER", "grid"))


REVIEW = [
    (review_1, "Student Icons"), (review_2, "Written Icons"),
    (review_3, "Teacher Icons"), (review_4, "Mild, Warm, Spicy"),
    (review_5, "How a Lesson Flows"), (review_6, "Icon Quick Quiz"),
    (review_7, "Hinge Questions"), (review_8, "Your Turn Slides"),
    (review_9, "CATCH Today, Our Week & Exit Ticket"), (review_10, "Show What You Know"),
]

CONTENTS_REVIEW = [
    "Student icons", "Written icons, whiteboard routine", "Teacher icons",
    "Mild, Warm, Spicy", "How a lesson flows", "Icon quick quiz", "Hinge questions",
    "Your Turn slides", "CATCH today, Our Week, Exit Ticket", "Show what you know",
]


def build(code):
    lv = importlib.import_module(LEVELS[code])
    prs = Presentation(L.TEMPLATE)
    title = prs.slides[0]
    L.set_runs(L.one(title, "731"), "Introduction to Slides & Fluency")
    L.set_runs(L.one(title, "734"),
               "%s  |  Sessions 1-10" % lv.LEVEL)
    L.notes(title, "Introduction to Slides & Fluency (%s): ten short Daily Review and "
                   "Number Fluency blocks for the first two weeks of the year." % lv.LEVEL)

    sections = getattr(lv, "SECTIONS_SLIDE", True)
    setup = book_sections_slide(prs, middle=lv.MIDDLE, level=lv.LEVEL) if sections else None
    contents, table = I.contents_slide(prs, [
        ("Session %d" % n, CONTENTS_REVIEW[n - 1], lv.CONTENTS_FLUENCY[n])
        for n in range(1, 11)], getattr(lv, "CONTENTS_NOTES", None))
    heads = []
    for n, (review, review_name) in enumerate(REVIEW, 1):
        head = header(prs, n, review_name, lv.FLUENCY_LABEL[n])
        review(prs, lv)
        getattr(lv, "fluency_%d" % n)(prs)
        heads.append(head)
    for row, head in enumerate(heads, 1):
        L.link_cell_to_slide(table.cell(row, 0), contents, head)

    # Template slides 2-3 (curriculum, weekly overview) and the template's own
    # lesson slides go; the hidden learning-model and legend slides (4-7) stay.
    L.delete_slides(prs, [2, 3] + list(range(L.FIRST_LESSON_SLIDE,
                                             L.LAST_LESSON_SLIDE + 1)))
    if setup is not None:
        move_slide(prs, setup, 1)      # slide 2: set up the grid-book sections
    replace = getattr(lv, "LEGEND_REPLACE", {})
    hits = 0
    for slide in prs.slides:
        L.set_fade(slide)
        # Years 1-2: the template's legend text names the grid book (hidden
        # legend slides and their visible clones alike)
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        for old, new in replace.items():
                            if old in run.text:
                                run.text = run.text.replace(old, new)
                                hits += 1
    assert hits or not replace, "legend text to replace not found"
    # Years 1-2: the learning-model slide names the phases I Do / We Do /
    # You Do (Apply) / CFU instead of Launch / Explore / Summarise / Hinge
    rename = getattr(lv, "MODEL_RENAME", {})
    renamed = 0
    for slide in prs.slides:
        texts = [sh.text_frame.text for sh in slide.shapes if sh.has_text_frame]
        if not any("Numeracy Learning Model" in t for t in texts):
            continue
        for shape in slide.shapes:
            if shape.has_text_frame:
                for run in (r for p in shape.text_frame.paragraphs for r in p.runs):
                    if run.text.strip() in rename:
                        run.text = rename[run.text.strip()]
                        renamed += 1
    assert renamed >= len(rename) or not rename, "learning-model labels not found"
    problems = L.check_bounds(prs) + L.check_animation(prs)
    for line in problems:
        print("WARN", line)
    os.makedirs(OUT_DIR, exist_ok=True)
    path = os.path.join(OUT_DIR, lv.OUT_NAME)
    prs.save(path)
    print("Wrote %s (%d slides)" % (path, len(prs.slides._sldIdLst)))
    return 1 if problems else 0


def main():
    arg = sys.argv[1] if len(sys.argv) > 1 else "34"
    codes = list(LEVELS) if arg == "all" else [arg]
    return max(build(code) for code in codes)


if __name__ == "__main__":
    sys.exit(main())
