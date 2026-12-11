

# ======================================================================================
# SESSION 1 - Units of time and how they fit together
# ======================================================================================

def s1_launch(prs):
    sl = white_slide(prs, "Seconds, minutes, hours - which one fits?",
                     icon_name="teacher")
    events = [("A blink", "seconds", 2.30), ("Play lunch", "minutes", 3.55),
              ("A night of sleep", "hours", 4.80)]
    for label, unit, y in events:
        chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, y, 3.90, 0.85)
        chip.fill.solid()
        chip.fill.fore_color.rgb = LIGHTBLUE
        chip.line.fill.background()
        tf = chip.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = label
        run.font.size = Pt(24)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK

    steps = []
    for i, (label, unit, y) in enumerate(events):
        steps.append(capture(sl, lambda y=y, unit=unit: (
            shift_arrow(sl, 5.15, y + 0.12, 0.60, 0.58, "", color=ORANGE),
            textbox(sl, 6.05, y + 0.16, 3.20, 0.60, unit, size=28, bold=True,
                    color=GREEN),
        )))
    steps.append(capture(sl, lambda: textbox(
        sl, 0.95, 6.00, 11.40, 0.75,
        "We pick the unit that gives a sensible-sized number.", size=26, bold=True,
        color=ORANGE)))

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- How long does each of these take? Do not give me a number yet - give me a unit.",
        "",
        "CLICK 1 - a blink: seconds. Far too short for minutes.",
        "CLICK 2 - play lunch: minutes. We would never say 1200 seconds.",
        "CLICK 3 - a night of sleep: hours.",
        "",
        "CLICK 4 - name the idea:",
        "- We pick the unit that gives a sensible-sized number.",
        "",
        "DO:",
        "- Take a couple of student examples for each unit before you click.",
        "",
        click_note(4),
    ]))
    return sl


def s1_i_do_1(prs):
    sl = white_slide(prs, "Watch me: building the units of time", icon_name="teacher")
    rows = [("1 minute", "60 seconds"), ("1 hour", "60 minutes"),
            ("1 day", "24 hours")]
    steps = []
    for i, row in enumerate(rows):
        steps.append(capture(sl, lambda i=i, row=row: (
            unit_ladder(sl, 1.10, 1.95 + i * 0.90, [row], w=5.40, row_h=0.74),
            step_chip(sl, 7.20, 2.00 + i * 0.90, "Step %d" % (i + 1)),
            textbox(sl, 8.75, 2.08 + i * 0.90, 3.80, 0.70,
                    ["Count 60 seconds and you have a minute.",
                     "Count 60 minutes and you have an hour.",
                     "Count 24 hours and you have a whole day."][i], size=17,
                    color=BLACK),
        )))
    steps.append(capture(sl, lambda: (
        textbox(sl, 1.10, 4.90, 11.20, 0.60,
                "Each unit is built from the one below it.", size=26, bold=True,
                color=ORANGE),
        textbox(sl, 1.10, 5.65, 11.20, 0.90,
                ["To go DOWN a unit (bigger number), multiply.",
                 "To go UP a unit (smaller number), divide."], size=21, color=BLACK,
                space_after=6),
    )))

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me build the units of time from the smallest up.",
        "",
        "CLICK 1 - seconds to minutes: 60 seconds make 1 minute.",
        "CLICK 2 - minutes to hours: 60 minutes make 1 hour.",
        "CLICK 3 - hours to days: 24 hours make 1 day.",
        "",
        "CLICK 4 - the rule:",
        "- Going down a unit makes the number bigger, so we multiply.",
        "- Going up a unit makes the number smaller, so we divide.",
        "",
        "WATCH FOR:",
        "- Students who think 100 seconds make a minute. It is 60.",
        "",
        click_note(4),
    ]))
    return sl


def s1_i_do_2(prs):
    sl = white_slide(prs, "Watch me: which is longer, 2 minutes or 100 seconds?",
                     icon_name="teacher")
    textbox(sl, 0.95, 1.58, 11.40, 0.50,
            "Different units. I cannot compare them yet.", size=22, bold=True,
            color=RED)

    steps = [
        capture(sl, lambda: (
            step_chip(sl, 0.95, 2.25, "Step 1"),
            textbox(sl, 2.50, 2.33, 9.60, 0.55,
                    "Change both to the SAME unit. Seconds is easiest here.",
                    size=21, color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 3.05, "Step 2"),
            textbox(sl, 2.50, 3.13, 9.60, 0.55,
                    "2 minutes = 2 x 60 = 120 seconds.", size=21, color=BLACK),
            unit_ladder(sl, 2.50, 3.80, [("2 minutes", "120 seconds")], w=5.00,
                        row_h=0.72),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 4.75, "Step 3"),
            textbox(sl, 2.50, 4.83, 9.60, 0.55,
                    "Now compare: 120 seconds against 100 seconds.", size=21,
                    color=BLACK),
        )),
        capture(sl, lambda: (
            textbox(sl, 0.95, 5.60, 11.40, 0.75,
                    "2 minutes is longer than 100 seconds.", size=32, bold=True,
                    color=GREEN),
            textbox(sl, 0.95, 6.35, 11.40, 0.50,
                    "Same unit first, then compare. Always.", size=22, bold=True,
                    color=ORANGE),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Which is longer, 2 minutes or 100 seconds?",
        "- I cannot tell yet, because the units are different.",
        "",
        "CLICK 1 - Step 1: change both to the same unit.",
        "CLICK 2 - Step 2: 2 minutes is 2 lots of 60, so 120 seconds.",
        "CLICK 3 - Step 3: now compare 120 with 100.",
        "CLICK 4 - the answer: 2 minutes is longer.",
        "",
        "WATCH FOR:",
        "- Students who compare 2 with 100 and say 100 seconds is longer.",
        "",
        click_note(4),
    ]))
    return sl


def s1_hinge_1(prs):
    sl = hinge_slide(prs, "Which is longer:  1 hour or 75 minutes?",
                     icon_name="whiteboard")
    textbox(sl, 7.00, 1.85, 4.90, 1.00,
            "Change to the SAME unit first, then compare.", size=21, color=BLACK)
    textbox(sl, 1.10, 1.85, 5.60, 0.60, "1 hour   or   75 minutes", size=30,
            bold=True, color=BLACK)

    steps = [
        capture(sl, lambda: (
            unit_ladder(sl, 1.10, 2.70, [("1 hour", "60 minutes")], w=5.00,
                        row_h=0.74),
            textbox(sl, 7.00, 3.05, 4.90, 0.55, "1 hour is 60 minutes.", size=20,
                    bold=True, color=ORANGE),
        )),
        capture(sl, lambda: (
            textbox(sl, 1.10, 3.65, 5.60, 0.55, "60 minutes  or  75 minutes",
                    size=26, bold=True, color=BLUE),
        )),
        capture(sl, lambda: (
            textbox(sl, 1.10, 4.45, 6.20, 0.75, "75 minutes is longer.", size=32,
                    bold=True, color=GREEN),
            gap_bar(sl, 7.00, 4.35, 1.60, "0", "60", box_w=0.72, box_h=0.48, size=14,
                    label="1 hour"),
            gap_bar(sl, 7.00, 5.30, 2.00, "0", "75", box_w=0.72, box_h=0.48, size=14,
                    label="75 minutes"),
            icon(sl, "tick", 11.10, 4.70, 0.90),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Your turn on whiteboards. Which is longer, 1 hour or 75 minutes?",
        "- Change to the same unit first.",
        "",
        "DO:",
        "- Say 'Show me on three, two, one.' Scan before you click.",
        "",
        "CLICK 1 - convert: 1 hour is 60 minutes.",
        "CLICK 2 - now both are in minutes: 60 or 75.",
        "CLICK 3 - the answer and the picture: the 75 bar is longer.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more say 75 minutes.",
        "PIVOT if students compare 1 with 75 without converting.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s1_reteach_line_up(prs):
    sl = white_slide(prs, "Line the units up to compare")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "Every 1 minute sits above 60 seconds. Match the units, then compare.",
            size=21, bold=True, color=CHALK)

    for i, (minutes, seconds) in enumerate((("1 min", "60 s"), ("2 min", "120 s"),
                                            ("3 min", "180 s"))):
        x = 1.30 + i * 3.60
        numbox(sl, x, 2.45, minutes, w=2.40, h=0.80, size=24, color=BLUE)
        shift_arrow(sl, x + 1.05, 3.35, 0.30, 0.55, "x 60")
        numbox(sl, x, 4.15, seconds, w=2.40, h=0.80, size=24, color=ORANGE)

    textbox(sl, 0.95, 5.25, 11.40, 0.70,
            "Once both rows are in the same unit, the bigger number is the longer time.",
            size=22, color=BLACK)
    textbox(sl, 0.95, 6.05, 11.40, 0.55, "Re-check together:  90 seconds or 2 minutes?",
            size=22, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Let us line the units up so they are easy to compare.",
        "- Every 1 minute sits above 60 seconds. Two minutes above 120 seconds.",
        "- Once both rows are the same unit, the bigger number is the longer time.",
        "",
        "DO:",
        "- Point to the matching pairs. Re-check with 90 seconds or 2 minutes.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s1_we_do(prs):
    sl = white_slide(prs, "Together: 3 minutes = ? seconds", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)
    textbox(sl, 0.95, 1.60, 9.40, 0.50,
            "With your partner: we are going DOWN a unit, so the number gets bigger.",
            size=21, color=BLACK)

    steps = [
        capture(sl, lambda: (
            step_chip(sl, 0.95, 2.30, "Step 1"),
            textbox(sl, 2.50, 2.38, 9.60, 0.55,
                    "1 minute = 60 seconds, so we multiply by 60.", size=21,
                    color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 3.20, "Step 2"),
            textbox(sl, 2.50, 3.28, 9.60, 0.55, "3 x 60 = 180.", size=21,
                    color=BLACK),
            unit_ladder(sl, 2.50, 3.95, [("3 minutes", "180 seconds")], w=5.20,
                        row_h=0.76),
        )),
        capture(sl, lambda: (
            textbox(sl, 0.95, 5.05, 11.40, 0.80, "3 minutes = 180 seconds", size=34,
                    bold=True, color=GREEN),
            textbox(sl, 0.95, 5.95, 11.40, 0.55,
                    "Check it makes sense: more seconds than minutes, so the number grew.",
                    size=20, color=CHALK),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Together now. 3 minutes is how many seconds?",
        "- We are going down a unit, so the number gets bigger.",
        "",
        "DO:",
        "- Turn and talk for 30 seconds, then work it on whiteboards.",
        "",
        "CLICK 1 - Step 1: 1 minute is 60 seconds, so we multiply by 60.",
        "CLICK 2 - Step 2: 3 times 60 is 180.",
        "CLICK 3 - the answer, and the sense check.",
        "",
        "WATCH FOR:",
        "- Partners who divide by 60 and get a smaller number.",
        "",
        click_note(3),
    ]))
    return sl


def s1_hinge_2(prs):
    sl = hinge_slide(prs, "Choose the best unit:  boiling a kettle", icon_name="thumb")
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    def option(x, letter, answer):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.12, 5.10, 1.60)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        badge = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.22, 2.30, 0.85, 0.70)
        badge.fill.solid()
        badge.fill.fore_color.rgb = RGBColor(0x6F, 0xBF, 0x52)
        badge.line.fill.background()
        tf = badge.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = letter
        run.font.size = Pt(28)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 1.28, 2.42, 3.60, 0.70, answer, size=24, bold=True,
                color=CHALK)

    option(0.90, "A", "about 3 minutes")
    option(7.00, "B", "about 3 hours")

    steps = [
        capture(sl, lambda: (
            icon(sl, "tick", 1.05, 3.90, 0.80),
            icon(sl, "cross", 7.15, 3.90, 0.80),
        )),
        capture(sl, lambda: textbox(
            sl, 2.05, 3.98, 3.90, 0.90,
            ["Minutes gives a sensible number.", "You wait a few minutes."], size=19,
            bold=True, color=GREEN, space_after=2)),
        capture(sl, lambda: (
            textbox(sl, 8.15, 3.98, 3.90, 0.90,
                    ["3 hours is most of an afternoon.", "Far too long for a kettle."],
                    size=19, bold=True, color=RED, space_after=2),
            textbox(sl, 0.90, 5.35, 11.40, 0.70,
                    "Picture the event first, then pick the unit that fits it.",
                    size=26, bold=True, color=ORANGE, align=PP_ALIGN.CENTER),
        )),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Finger vote. Which unit fits boiling a kettle?",
        "- Hold up one finger for A or two fingers for B on three.",
        "",
        "DO:",
        "- Scan the room before you click. The answer is A.",
        "",
        "CLICK 1 - the verdict.",
        "CLICK 2 - why A works: minutes gives a sensible-sized number.",
        "CLICK 3 - why B does not: 3 hours is most of an afternoon.",
        "",
        "CFU CHECKPOINT:",
        "PROCEED if about 80 percent or more choose A.",
        "PIVOT if students are guessing rather than picturing the event.",
        "- If you pivot, use the optional re-teach slide that follows.",
        "",
        click_note(3),
    ]))
    return sl


def s1_reteach_picture(prs):
    sl = white_slide(prs, "Picture the event, then pick the unit")
    optional_icon(sl, 11.95, 0.18, 1.05)
    panels = [
        ("SECONDS", "very quick", ["a clap", "a jump", "a blink"], ORANGE),
        ("MINUTES", "you could sit through it", ["brushing teeth", "play lunch",
                                                 "a song"], BLUE),
        ("HOURS", "a big part of the day", ["a night of sleep", "a school day",
                                            "a long drive"], CHALK),
    ]
    x = 0.85
    for heading, gist, examples, colour in panels:
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 1.85, 3.75, 4.20)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.20, 2.02, 3.35, 0.62)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = heading
        run.font.size = Pt(21)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 0.25, 2.85, 3.25, 0.50, gist, size=17, italic=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.35, 3.55, 3.05, 2.00, examples, size=20, color=BLACK,
                space_after=10)
        x += 3.90

    textbox(sl, 0.85, 6.20, 11.60, 0.55,
            "Re-check together:  how long to eat your lunch?", size=22, bold=True,
            color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Before you choose a unit, picture the event happening.",
        "- Seconds are for things that are over almost straight away.",
        "- Minutes are for things you could sit through.",
        "- Hours are for a big part of the day.",
        "",
        "DO:",
        "- Take one class example for each column. Re-check with eating lunch.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s1_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "4 minutes = ? seconds", size=22, bold=True,
            color=BLACK)
    textbox(sl, x + 0.25, y + 0.55, 4.45, 0.42, "Going DOWN a unit, so multiply.",
            size=17, color=RED)
    unit_ladder(sl, x + 0.35, y + 1.05, [("1 minute", "60 seconds")], w=4.25,
                row_h=0.62)
    textbox(sl, x + 0.25, y + 1.85, 4.45, 0.50, "4 x 60 = 240", size=24, bold=True,
            color=BLUE)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "4 minutes = 240 seconds", size=22,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def s1_vocab_duration(prs):
    def example(sl, x, y):
        gap_bar(sl, x + 0.20, y + 0.35, 2.60, "start", "finish", box_w=1.05,
                box_h=0.70, size=17, label="how long it lasted")

    def nonexample(sl, x, y):
        clock_face(sl, x + 2.40, y + 0.78, 0.78, hour=3, minute=0, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.68, 5.00, 0.40, "3 o'clock is a moment, not a length",
                size=15, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Duration",
        "How long something lasts, from the start to the finish.",
        ["The bar shows the whole stretch of time."],
        ["A time on a clock is a point in the day,", "not how long something took."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Duration means how long something lasts.",
            "- The bar shows the whole stretch from start to finish. That is a duration.",
            "- A clock showing 3 o'clock tells you a moment, not how long.",
            "",
            "DO:",
            "- Say the word duration together. Ask for the duration of play lunch.",
        ])


def s1_vocab_convert(prs):
    def example(sl, x, y):
        unit_ladder(sl, x + 0.30, y + 0.15, [("2 minutes", "120 seconds")], w=4.90,
                    row_h=0.70)
        textbox(sl, x + 0.30, y + 1.05, 4.90, 0.45, "x 60 to go down a unit", size=17,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        unit_ladder(sl, x + 0.30, y + 0.15, [("2 minutes", "2 seconds")], w=4.90,
                    row_h=0.70)
        textbox(sl, x + 0.30, y + 1.05, 4.90, 0.45, "the number was never changed",
                size=17, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Convert",
        "Change a time into a different unit, keeping the same length.",
        ["2 minutes and 120 seconds are", "the same length of time."],
        ["Swapping the word without changing", "the number is not converting."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Convert means change into a different unit without changing the length.",
            "- 2 minutes and 120 seconds are the same amount of time, written two ways.",
            "- On the right the word changed but the number did not. That is not converting.",
            "",
            "DO:",
            "- Say the word convert together.",
            "",
            "WATCH FOR:",
            "- Students who change the unit but leave the number alone.",
        ])
