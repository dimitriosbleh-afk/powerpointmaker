

# ======================================================================================
# Shared clock-reading frames (Sessions 2 and 3)
# ======================================================================================

def clock_teach(prs, title, icon_name, hour, minute, lines, digital, note_lines,
                minute_numbers=False, marks="minutes", prompt=None, hinge=False,
                numbers=True):
    """Clock on the left, reasoning revealed line by line on the right.

    lines: list of (text, colour) revealed one click each.
    digital: the digital time revealed on the final click, with a tick if hinge.
    """
    if hinge:
        sl = hinge_slide(prs, title, icon_name=icon_name)
        top = 1.80
    else:
        sl = white_slide(prs, title, icon_name=icon_name)
        top = 1.62
        if prompt:
            textbox(sl, 0.95, top, 11.20, 0.48, prompt, size=21, bold=True,
                    color=CHALK)
            top += 0.62

    clock_face(sl, 3.45, 4.30, 1.90, hour=hour, minute=minute, marks=marks,
               numbers=numbers, minute_numbers=minute_numbers)

    steps = []
    y = top + 0.30
    for text, colour in lines:
        steps.append(capture(sl, lambda y=y, text=text, colour=colour: textbox(
            sl, 6.85, y, 5.55, 0.80, text, size=21, bold=(colour is not BLACK),
            color=colour)))
        y += 0.86

    steps.append(capture(sl, lambda y=y: (
        digital_box(sl, 6.85, y + 0.15, 2.60, 0.85, digital),
        textbox(sl, 9.70, y + 0.30, 2.70, 0.55, "the time", size=19, color=CHALK),
    ) + ((icon(sl, "tick", 11.20, 5.85, 0.85),) if hinge else ())))

    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(len(steps))]))
    return sl


# ======================================================================================
# SESSION 2 - Reading clocks to the nearest minute
# ======================================================================================

def s2_launch(prs):
    sl = white_slide(prs, "Two hands on the clock", icon_name="teacher")
    clock_face(sl, 3.45, 4.20, 1.90, hour=3, minute=0, marks="minutes")

    steps = [
        capture(sl, lambda: (
            textbox(sl, 6.85, 2.05, 5.55, 0.80,
                    "The SHORT hand tells you the hour.", size=24, bold=True,
                    color=CHALK),
        )),
        capture(sl, lambda: (
            textbox(sl, 6.85, 2.95, 5.55, 0.80,
                    "The LONG hand tells you the minutes.", size=24, bold=True,
                    color=RED),
        )),
        capture(sl, lambda: textbox(
            sl, 6.85, 3.95, 5.55, 1.00,
            "Both hands go around the same face, but they mean different things.",
            size=21, color=BLACK)),
        capture(sl, lambda: textbox(
            sl, 6.85, 5.10, 5.55, 0.90, "Always read the short hand first.", size=26,
            bold=True, color=ORANGE)),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Here is a clock. It has two hands and they do different jobs.",
        "",
        "CLICK 1 - the short hand tells you the hour.",
        "CLICK 2 - the long hand tells you the minutes.",
        "CLICK 3 - both go around the same face, so it is easy to mix them up.",
        "CLICK 4 - the habit: always read the short hand first.",
        "",
        "DO:",
        "- Have students hold up a short arm and a long arm and show you 3 o'clock.",
        "",
        click_note(4),
    ]))
    return sl


def s2_i_do_1(prs):
    sl = white_slide(prs, "Watch me: each number is 5 minutes", icon_name="teacher")
    parts = clock_face(sl, 3.45, 4.25, 1.90, hour=12, minute=0, marks="minutes",
                       minute_numbers=True)
    for shape in parts["minute_numbers"]:
        shape._element.getparent().remove(shape._element)

    steps = [
        capture(sl, lambda: (
            clock_face(sl, 3.45, 4.25, 1.90, marks=None, numbers=False,
                       minute_numbers=True)["minute_numbers"],
            textbox(sl, 6.85, 2.00, 5.55, 0.85,
                    "Count the little marks between two numbers. There are 5.",
                    size=21, color=BLACK),
        )),
        capture(sl, lambda: textbox(
            sl, 6.85, 2.95, 5.55, 0.85,
            "So every number the long hand passes is 5 more minutes.", size=21,
            color=BLACK)),
        capture(sl, lambda: textbox(
            sl, 6.85, 3.90, 5.55, 0.85,
            "The red numbers are the minutes: 5, 10, 15, 20 ...", size=21, bold=True,
            color=RED)),
        capture(sl, lambda: textbox(
            sl, 6.85, 4.95, 5.55, 1.00,
            "Count by 5s around the clock to read the long hand.", size=26, bold=True,
            color=ORANGE)),
    ]

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- The numbers on a clock do two jobs. Watch.",
        "",
        "CLICK 1 - the minute numbers appear outside the face.",
        "- Count the little marks between two numbers with me. There are 5.",
        "CLICK 2 - so every number the long hand passes is 5 more minutes.",
        "CLICK 3 - read the red numbers: 5, 10, 15, 20 and so on.",
        "CLICK 4 - the habit: count by 5s to read the long hand.",
        "",
        "DO:",
        "- Count around the red numbers together, twice.",
        "",
        "WATCH FOR:",
        "- Students reading the long hand on 5 as five minutes instead of 25.",
        "",
        click_note(4),
    ]))
    return sl


def s2_i_do_2(prs):
    return clock_teach(
        prs, "Watch me: reading 7:25", "teacher", 7, 25,
        [("Short hand is just past 7, so the hour is 7.", CHALK),
         ("Long hand is on 5. Count by 5s: 5, 10, 15, 20, 25.", RED),
         ("7 hours and 25 minutes.", BLACK)],
        "7:25",
        [
            "SAY:",
            "- Watch me read this clock.",
            "",
            "CLICK 1 - the hour: the short hand is just past 7, so the hour is 7.",
            "- Not 8. We take the number it has already passed.",
            "CLICK 2 - the minutes: the long hand is on 5. Count by 5s to 25.",
            "CLICK 3 - put them together: 7 hours and 25 minutes.",
            "CLICK 4 - write it: 7:25.",
            "",
            "WATCH FOR:",
            "- Students rounding the hour up to 8 because the hand is close to it.",
        ],
        minute_numbers=True, prompt="Short hand first, then count the minutes by 5s.")


def s2_i_do_3(prs):
    return clock_teach(
        prs, "Watch me: reading the exact minute, 7:23", "teacher", 7, 23,
        [("Long hand is between 4 and 5.", RED),
         ("The 4 is 20 minutes. Land there first.", CHALK),
         ("Now count the little marks on: 21, 22, 23.", RED),
         ("Short hand is still just past 7.", CHALK)],
        "7:23",
        [
            "SAY:",
            "- This time the long hand is not on a number. Watch what I do.",
            "",
            "CLICK 1 - the long hand is between 4 and 5.",
            "CLICK 2 - land on the number BEFORE it. The 4 is 20 minutes.",
            "CLICK 3 - now count the little marks on from there: 21, 22, 23.",
            "CLICK 4 - check the hour: still just past 7.",
            "CLICK 5 - write it: 7:23.",
            "",
            "DO:",
            "- Point at the marks as you count them on.",
            "",
            "WATCH FOR:",
            "- Students who land on the number AFTER and count backwards by mistake.",
        ],
        minute_numbers=True,
        prompt="Land on the number before, then count the little marks on.")


def s2_hinge_1(prs):
    return clock_teach(
        prs, "What time is this clock?", "whiteboard", 4, 40,
        [("Short hand is past 4, so the hour is 4.", CHALK),
         ("Long hand is on 8. Count by 5s to 40.", RED),
         ("4 hours and 40 minutes.", BLACK)],
        "4:40",
        [
            "SAY:",
            "- Your turn on whiteboards. Read this clock and write the digital time.",
            "- Short hand for the hour, long hand for the minutes.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan for 4:40 before you click.",
            "",
            "CLICK 1 - the hour is 4.",
            "CLICK 2 - the long hand is on 8, so 40 minutes.",
            "CLICK 3 - 4 hours and 40 minutes.",
            "CLICK 4 - the digital time: 4:40.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 4:40.",
            "PIVOT if students write 4:08 - they read the number, not the minutes.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        minute_numbers=True, hinge=True)


def s2_reteach_minutes(prs):
    sl = white_slide(prs, "Use the minute numbers, and the smaller hour")
    optional_icon(sl, 11.95, 0.18, 1.05)
    clock_face(sl, 3.45, 4.25, 1.85, hour=4, minute=40, marks="minutes",
               minute_numbers=True)
    textbox(sl, 6.85, 1.95, 5.55, 0.85, "Two steps, every time:", size=24, bold=True,
            color=CHALK)
    for i, (label, text) in enumerate((
            ("Step 1", "Count by 5s around the RED numbers to the long hand."),
            ("Step 2", "Take the SMALLER hour - the number the short hand has "
                       "already passed."))):
        step_chip(sl, 6.85, 2.85 + i * 1.15, label)
        textbox(sl, 8.40, 2.93 + i * 1.15, 4.05, 1.00, text, size=19, color=BLACK)
    textbox(sl, 6.85, 5.25, 5.55, 0.80, "Minutes first is fine. The hour is the trap.",
            size=22, bold=True, color=ORANGE)
    textbox(sl, 6.85, 6.10, 5.55, 0.50, "Re-check together:  the clock above.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- Two steps every time you read a clock.",
        "- Step 1: count by 5s around the red numbers to the long hand.",
        "- Step 2: take the smaller hour - the number the short hand has gone past.",
        "- The minutes are usually fine. The hour is where the mistakes happen.",
        "",
        "DO:",
        "- Read the clock on this slide together using the two steps.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s2_we_do(prs):
    return clock_teach(
        prs, "Read it together", "whiteboard", 2, 15,
        [("Long hand on 3. Count by 5s: 5, 10, 15.", RED),
         ("Short hand just past 2, so the hour is 2.", CHALK),
         ("2 hours and 15 minutes. This one is quarter past.", BLACK)],
        "2:15",
        [
            "SAY:",
            "- Together now. Read this clock with your partner.",
            "",
            "DO:",
            "- Turn and talk for 30 seconds, then work it on whiteboards.",
            "- Take each step from the class before you click.",
            "",
            "CLICK 1 - the minutes: long hand on 3, so 15 minutes.",
            "CLICK 2 - the hour: just past 2.",
            "CLICK 3 - 2 hours and 15 minutes, also called quarter past 2.",
            "CLICK 4 - the digital time: 2:15.",
            "",
            "WATCH FOR:",
            "- Partners who write 3:15 because the long hand is on the 3.",
        ],
        minute_numbers=True, prompt="With your partner: short hand first.")


def s2_hinge_2(prs):
    return clock_teach(
        prs, "Read to the exact minute", "whiteboard", 9, 23,
        [("Long hand is between 4 and 5.", RED),
         ("Land on 4 first: that is 20 minutes.", CHALK),
         ("Count the marks on: 21, 22, 23.", RED),
         ("Short hand is just past 9.", CHALK)],
        "9:23",
        [
            "SAY:",
            "- Your turn on whiteboards. Read this one to the exact minute.",
            "- Land on the nearest number below, then count the little marks on.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan for 9:23 before you click.",
            "",
            "CLICK 1 - the long hand sits between 4 and 5.",
            "CLICK 2 - land on 4: that is 20 minutes.",
            "CLICK 3 - count on: 21, 22, 23.",
            "CLICK 4 - the hour is 9.",
            "CLICK 5 - the digital time: 9:23.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 9:23.",
            "PIVOT if students stop at 9:20 without counting the marks.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        minute_numbers=True, hinge=True)


def s2_reteach_past_to(prs):
    sl = white_slide(prs, "Past and to")
    optional_icon(sl, 11.95, 0.18, 1.05)
    clock_face(sl, 3.45, 4.25, 1.85, hour=8, minute=50, marks="minutes",
               minute_numbers=True)
    textbox(sl, 6.85, 1.95, 5.55, 0.85, "The long hand tells you which words to use:",
            size=22, bold=True, color=CHALK)
    for i, (side, text, colour) in enumerate((
            ("RIGHT side", "count minutes PAST the hour", BLUE),
            ("LEFT side", "count minutes TO the next hour", ORANGE))):
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 6.85, 2.85 + i * 1.05,
                         5.55, 0.80)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = "%s  -  %s" % (side, text)
        run.font.size = Pt(17)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
    textbox(sl, 6.85, 5.10, 5.55, 0.90,
            "This clock is 10 to 9, which is also 8:50.", size=24, bold=True,
            color=GREEN)
    textbox(sl, 6.85, 6.10, 5.55, 0.50, "Re-check together:  25 to 6.", size=20,
            bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- The long hand also tells you which words to use.",
        "- On the right side of the clock we count minutes PAST the hour.",
        "- On the left side we count minutes TO the next hour.",
        "- This clock is 10 to 9. On a digital clock that is 8:50.",
        "",
        "DO:",
        "- Say both forms together. Re-check with 25 to 6.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
        "The digital form is the one they write. Past and to is how we speak.",
    ]))
    return sl


def s2_you_do_worked(sl, x, y):
    clock_face(sl, x + 2.45, y + 1.20, 1.05, hour=2, minute=15, marks="minutes",
               minute_numbers=True)
    textbox(sl, x + 0.25, y + 2.45, 4.45, 0.42, "Short hand just past 2  ->  hour 2",
            size=16, bold=True, color=CHALK)
    textbox(sl, x + 0.25, y + 2.85, 4.45, 0.42, "Long hand on 3  ->  15 minutes",
            size=16, bold=True, color=RED)
    digital_box(sl, x + 1.65, y + 3.30, 1.65, 0.55, "2:15", size=24)


def s2_vocab_hour_hand(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.85, 0.85, hour=3, minute=0, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.80, 5.00, 0.40, "the SHORT hand", size=16,
                bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.85, 0.85, hour=12, minute=15, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.80, 5.00, 0.40, "that is the LONG hand", size=16,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Hour Hand",
        "The short hand. It tells you the hour.",
        ["Short and fat. It moves slowly,", "once around in 12 hours."],
        ["The long thin hand is the minute", "hand, not the hour hand."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- The hour hand is the SHORT one. It tells you the hour.",
            "- It moves slowly - once around the whole clock in 12 hours.",
            "- The long thin hand is the minute hand, not the hour hand.",
            "",
            "DO:",
            "- Say the words hour hand together. Point to it on the class clock.",
        ])


def s2_vocab_minute_hand(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.85, 0.85, hour=12, minute=25, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.80, 5.00, 0.40, "the LONG hand, on 5 = 25 minutes",
                size=15, bold=True, color=RED, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.55, 5.00, 0.60, "long hand on 5", size=22,
                bold=True, color=BLACK, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.25, 5.00, 0.60, "so 5 minutes", size=22,
                bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Minute Hand",
        "The long hand. Every number it passes is 5 minutes.",
        ["On the 5 means 5 fives,", "which is 25 minutes."],
        ["Reading the number itself gives", "5 minutes, which is wrong."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- The minute hand is the LONG one. Every number it passes is 5 minutes.",
            "- On the 5 means five lots of five, which is 25 minutes.",
            "- Reading the number itself gives 5 minutes. That is the trap.",
            "",
            "DO:",
            "- Say the words minute hand together, then count around by 5s.",
            "",
            "WATCH FOR:",
            "- This is the main error in the lesson.",
        ])
