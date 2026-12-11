

# ======================================================================================
# SESSION 4 - Using am and pm
# ======================================================================================

def s4_launch(prs):
    sl = white_slide(prs, "7 o'clock ... twice a day!", icon_name="teacher")
    clock_face(sl, 3.00, 3.55, 1.35, hour=7, minute=0, marks="fives")
    clock_face(sl, 6.60, 3.55, 1.35, hour=7, minute=0, marks="fives")
    textbox(sl, 1.65, 5.05, 2.70, 0.45, "breakfast", size=20, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)
    textbox(sl, 5.25, 5.05, 2.70, 0.45, "dinner", size=20, bold=True, color=CHALK,
            align=PP_ALIGN.CENTER)

    steps = [
        capture(sl, lambda: textbox(
            sl, 9.10, 2.40, 3.40, 1.20,
            "Two clocks. Exactly the same hands. Very different times of day.",
            size=21, color=BLACK)),
        capture(sl, lambda: day_bar(sl, 1.30, 6.05, 10.40)["bar"]),
        capture(sl, lambda: textbox(
            sl, 9.10, 3.85, 3.40, 1.30,
            "The clock face only goes to 12, so every hour happens twice a day.",
            size=21, color=BLACK)),
        capture(sl, lambda: textbox(
            sl, 9.10, 5.25, 3.40, 0.80, "We need am and pm.", size=26, bold=True,
            color=ORANGE)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Look at these two clocks. The hands are in exactly the same place.",
        "- One is breakfast time. One is dinner time.",
        "",
        "CLICK 1 - same hands, very different times of day.",
        "CLICK 2 - here is the whole day as a bar, midnight to midnight.",
        "CLICK 3 - the clock face only goes to 12, so every hour happens twice.",
        "CLICK 4 - that is why we need am and pm.",
        "",
        click_note(4),
    ]))
    return sl


def s4_i_do_1(prs):
    sl = white_slide(prs, "Watch me: one whole day", icon_name="teacher")
    steps = [
        capture(sl, lambda: (
            day_bar(sl, 1.20, 3.20, 10.60, h=0.80)["bar"],
            step_chip(sl, 0.95, 2.30, "Step 1"),
            textbox(sl, 2.50, 2.38, 9.60, 0.55,
                    "A day starts and ends at midnight.", size=21, color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 4.65, "Step 2"),
            textbox(sl, 2.50, 4.73, 9.60, 0.55,
                    "Midnight to midday is the morning half. We call it am.", size=21,
                    color=BLACK),
        )),
        capture(sl, lambda: (
            step_chip(sl, 0.95, 5.40, "Step 3"),
            textbox(sl, 2.50, 5.48, 9.60, 0.55,
                    "Midday to midnight is the afternoon and night half. That is pm.",
                    size=21, color=BLACK),
        )),
        capture(sl, lambda: textbox(
            sl, 0.95, 6.20, 11.40, 0.60,
            "Every time in the day sits in one half or the other.", size=26,
            bold=True, color=ORANGE)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me lay out one whole day.",
        "",
        "CLICK 1 - Step 1: a day starts and ends at midnight.",
        "CLICK 2 - Step 2: midnight to midday is the morning half. That is am.",
        "CLICK 3 - Step 3: midday to midnight is the afternoon and night. That is pm.",
        "CLICK 4 - every time in the day sits in one half or the other.",
        "",
        "TEACHER NOTES:",
        "am is ante meridiem, before midday. pm is post meridiem, after midday.",
        "Students do not need the Latin, but it helps some to hear it once.",
        "",
        click_note(4),
    ]))
    return sl


def s4_i_do_2(prs):
    sl = white_slide(prs, "Watch me: adding am or pm", icon_name="teacher")
    rows = [("School starts at 9 in the MORNING.", "9 am", BLUE),
            ("Dinner is at 6 at NIGHT.", "6 pm", CHALK)]
    steps = []
    for i, (sentence, answer, colour) in enumerate(rows):
        steps.append(capture(sl, lambda i=i, sentence=sentence: (
            step_chip(sl, 0.95, 2.20 + i * 1.55, "Step %d" % (i + 1)),
            textbox(sl, 2.50, 2.28 + i * 1.55, 6.20, 0.60, sentence, size=21,
                    color=BLACK),
        )))
        steps.append(capture(sl, lambda i=i, answer=answer, colour=colour: (
            shift_arrow(sl, 4.40, 2.90 + i * 1.55, 0.34, 0.50, ""),
            textbox(sl, 5.20, 2.92 + i * 1.55, 3.40, 0.55, answer, size=30, bold=True,
                    color=GREEN),
        )))
    steps.append(capture(sl, lambda: (
        textbox(sl, 0.95, 5.45, 11.40, 0.60,
                "Ask yourself: morning, or afternoon and night?", size=26, bold=True,
                color=ORANGE),
        textbox(sl, 0.95, 6.15, 11.40, 0.55,
                "Morning is am. Everything after midday is pm.", size=21,
                color=BLACK),
    )))
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Watch me put am or pm onto a time.",
        "",
        "CLICK 1 - school starts at 9 in the morning.",
        "CLICK 2 - morning is am, so 9 am.",
        "CLICK 3 - dinner is at 6 at night.",
        "CLICK 4 - night is after midday, so 6 pm.",
        "CLICK 5 - the question to ask every time: morning, or after midday?",
        "",
        "WATCH FOR:",
        "- Students who guess. Make them say which half of the day it is in.",
        "",
        click_note(5),
    ]))
    return sl


def s4_hinge_1(prs):
    return two_option_hinge(
        prs, "Breakfast at 7 o'clock - am or pm?", "7 am", "7 pm",
        ["Breakfast is in the morning.", "Morning is am."],
        ["7 pm is dinner time,", "not breakfast."],
        [
            "SAY:",
            "- Finger vote. Breakfast at 7 o'clock - is that am or pm?",
            "- Hold up one finger for A or two fingers for B on three.",
            "",
            "DO:",
            "- Scan the room before you click. The answer is A.",
            "",
            "CLICK 1 - the verdict.",
            "CLICK 2 - why A works: breakfast is in the morning, and morning is am.",
            "CLICK 3 - why B does not: 7 pm is dinner time.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose A.",
            "PIVOT if students cannot say which half of the day an event sits in.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ])


def s4_reteach_halves(prs):
    sl = white_slide(prs, "am = morning,  pm = afternoon and night")
    optional_icon(sl, 11.95, 0.18, 1.05)
    day_bar(sl, 1.20, 2.60, 10.60, h=0.90,
            events=[(0.29, "7 am  breakfast", BLUE), (0.79, "7 pm  dinner", ORANGE)])
    for i, (heading, examples, colour) in enumerate((
            ("am - the sun comes up, the day begins",
             "waking up, breakfast, school starts, play lunch", BLUE),
            ("pm - afternoon, evening and night",
             "lunch, home time, dinner, bedtime", ORANGE))):
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 1.20, 4.55 + i * 1.05,
                         10.60, 0.72)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = heading
        run.font.size = Pt(20)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, 1.20, 5.32 + i * 1.05, 10.60, 0.42, examples, size=18,
                color=BLACK, align=PP_ALIGN.CENTER)
    textbox(sl, 1.20, 6.55, 10.60, 0.45, "Re-check together:  bedtime at 8 o'clock.",
            size=20, bold=True, color=CHALK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- Put every event on the day bar before you choose am or pm.",
        "- am is the morning: waking up, breakfast, school starting, play lunch.",
        "- pm is afternoon, evening and night: lunch, home time, dinner, bedtime.",
        "",
        "DO:",
        "- Point to where each class event sits on the bar. Re-check with bedtime.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s4_we_do(prs):
    sl = white_slide(prs, "Label these with am or pm", icon_name="whiteboard")
    icon(sl, "turntalk", 10.75, 0.20, 1.05)
    textbox(sl, 0.95, 1.60, 9.40, 0.48,
            "With your partner: which half of the day is each one in?", size=21,
            color=BLACK)

    items = [("Waking up, 7 o'clock", "7 am"),
             ("Soccer training, 5 o'clock, after school", "5 pm"),
             ("Play lunch, 11 o'clock", "11 am"),
             ("Watching a movie, 8 o'clock at night", "8 pm")]
    steps = []
    for i, (event, answer) in enumerate(items):
        y = 2.30 + i * 1.00
        chip = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, 0.95, y, 7.20, 0.78)
        chip.fill.solid()
        chip.fill.fore_color.rgb = LIGHTBLUE
        chip.line.fill.background()
        tf = chip.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = event
        run.font.size = Pt(19)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = CHALK
        steps.append(capture(sl, lambda y=y, answer=answer: textbox(
            sl, 8.55, y + 0.10, 3.60, 0.58, answer, size=28, bold=True, color=GREEN)))

    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Together now. Label each one with am or pm.",
        "- Say which half of the day it is in before you answer.",
        "",
        "DO:",
        "- Turn and talk, then take each answer from the class before you click.",
        "",
        "CLICK 1 - waking up is morning, so 7 am.",
        "CLICK 2 - after school is afternoon, so 5 pm.",
        "CLICK 3 - play lunch is morning, so 11 am.",
        "CLICK 4 - at night, so 8 pm.",
        "",
        click_note(4),
    ]))
    return sl


def s4_hinge_2(prs):
    return two_option_hinge(
        prs, "Which is earlier in the day?", "10 am", "10 pm",
        ["am is the morning half,", "so 10 am comes first."],
        ["10 pm is at night,", "near the end of the day."],
        [
            "SAY:",
            "- Finger vote. Which is earlier in the day, 10 am or 10 pm?",
            "- Hold up one finger for A or two fingers for B on three.",
            "",
            "DO:",
            "- Scan the room before you click. The answer is A.",
            "",
            "CLICK 1 - the verdict.",
            "CLICK 2 - why A works: am is the morning half, so it comes first.",
            "CLICK 3 - why B does not: 10 pm is at night, near the end of the day.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose A.",
            "PIVOT if students order by the number and ignore am and pm.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ])


def s4_reteach_twelves(prs):
    sl = white_slide(prs, "The tricky 12s")
    optional_icon(sl, 11.95, 0.18, 1.05)
    day_bar(sl, 1.20, 2.55, 10.60, h=0.90)
    for i, (heading, text, colour) in enumerate((
            ("12 in the middle of the DAY", "midday  =  12 pm", ORANGE),
            ("12 in the middle of the NIGHT", "midnight  =  12 am", BLUE))):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, 0.95 + i * 6.05, 4.55, 5.45, 1.65)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        textbox(sl, 1.15 + i * 6.05, 4.72, 5.05, 0.50, heading, size=18, bold=True,
                color=CHALK, align=PP_ALIGN.CENTER)
        textbox(sl, 1.15 + i * 6.05, 5.35, 5.05, 0.65, text, size=28, bold=True,
                color=colour, align=PP_ALIGN.CENTER)
    textbox(sl, 0.95, 6.40, 11.60, 0.50,
            "Re-check together:  is lunchtime 12 am or 12 pm?", size=20, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    notes(sl, "\n".join([
        "SAY:",
        "- The two 12s are the tricky ones, so learn them as a pair.",
        "- 12 in the middle of the day is midday, and we write 12 pm.",
        "- 12 in the middle of the night is midnight, and we write 12 am.",
        "",
        "DO:",
        "- Point to both 12s on the day bar. Re-check with lunchtime.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
        "Many adults get these two wrong, so it is worth naming that.",
    ]))
    return sl


def s4_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "Soccer at 5 o'clock, after school", size=19,
            bold=True, color=BLACK)
    textbox(sl, x + 0.25, y + 0.62, 4.45, 0.42, "After school is the afternoon.",
            size=17, color=RED)
    day_bar(sl, x + 0.35, y + 1.20, 4.25, h=0.55)
    textbox(sl, x + 0.25, y + 2.35, 4.45, 0.42, "Afternoon sits in the pm half.",
            size=17, color=CHALK)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "5 pm", size=28, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)


def s4_vocab_am(prs):
    def example(sl, x, y):
        day_bar(sl, x + 0.25, y + 0.30, 4.90, h=0.55,
                events=[(0.29, "7 am", BLUE)])

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.50, 5.00, 0.60, "dinner at 6 am", size=24,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.25, 5.00, 0.60, "6 am is before school", size=20,
                color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "am",
        "From midnight to midday - the morning half of the day.",
        ["Breakfast at 7 am sits in", "the first half of the day."],
        ["Dinner is not in the morning,", "so 6 am is wrong."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- am means from midnight to midday. That is the morning half.",
            "- Breakfast at 7 am sits in the first half of the day.",
            "- Dinner at 6 am would be before school. That cannot be right.",
            "",
            "DO:",
            "- Say am together. Ask for one am event from their own morning.",
        ])


def s4_vocab_pm(prs):
    def example(sl, x, y):
        day_bar(sl, x + 0.25, y + 0.30, 4.90, h=0.55,
                events=[(0.79, "7 pm", ORANGE)])

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.50, 5.00, 0.60, "waking up at 7 pm", size=24,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.25, 5.00, 0.60, "7 pm is after dinner", size=20,
                color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "pm",
        "From midday to midnight - the afternoon and night half of the day.",
        ["Dinner at 7 pm sits in", "the second half of the day."],
        ["Waking up at 7 pm would be", "the wrong half of the day."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- pm means from midday to midnight. Afternoon, evening and night.",
            "- Dinner at 7 pm sits in the second half of the day.",
            "- Waking up at 7 pm would be the wrong half.",
            "",
            "DO:",
            "- Say pm together. Ask for one pm event from their own evening.",
        ])


# ======================================================================================
# SESSION 5 - How long between two times (elapsed time)
# ======================================================================================

def _elapsed(prs, title, icon_name, labels, jumps, answer, lines, note_lines,
             prompt=None, hinge=False, extra=None):
    if hinge:
        sl = hinge_slide(prs, title, icon_name=icon_name)
        top = 1.80
    else:
        sl = white_slide(prs, title, icon_name=icon_name)
        top = 1.60
    if prompt:
        textbox(sl, 0.95, top, 11.20, 0.48, prompt, size=21, bold=True, color=CHALK)

    parts = number_line(sl, 1.40, 4.20, 10.00, labels, jumps)
    steps = [parts["line"]] + parts["jumps"]
    for i, text in enumerate(lines):
        steps.append(capture(sl, lambda i=i, text=text: textbox(
            sl, 0.95, 4.90 + i * 0.62, 11.40, 0.58, text, size=21, color=BLACK)))
    steps.append(capture(sl, lambda: (
        textbox(sl, 0.95, 4.90 + len(lines) * 0.62, 11.40, 0.75, answer, size=32,
                bold=True, color=GREEN),
    ) + ((icon(sl, "tick", 11.30, 2.35, 0.85),) if hinge else ())))

    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(len(steps))]))
    return sl


def s5_launch(prs):
    return _elapsed(
        prs, "How long was the movie?", "teacher",
        ["2:00", "3:00", "3:30"], [(0, 1, "1 hour"), (1, 2, "30 min")],
        "The movie went for 1 hour and 30 minutes.",
        ["The movie starts at 2:00 and ends at 3:30.",
         "We COUNT ON from the start time to the finish time."],
        [
            "SAY:",
            "- A movie starts at 2 o'clock and finishes at half past 3.",
            "- How long did it go for? We do not take away - we count on.",
            "",
            "CLICK 1 - the line, from the start time to the finish time.",
            "CLICK 2 - jump one whole hour to 3:00.",
            "CLICK 3 - jump 30 minutes to 3:30.",
            "CLICK 4, 5 - read the two sentences with the class.",
            "CLICK 6 - add the jumps: 1 hour and 30 minutes.",
            "",
            "TEACHER NOTES:",
            "Counting on is the strategy for the whole session.",
        ],
        prompt="Count ON from the start time to the finish time.")


def s5_i_do_1(prs):
    return _elapsed(
        prs, "Watch me: counting on in whole hours", "teacher",
        ["9:00", "10:00", "11:00", "12:00"],
        [(0, 1, "1 hour"), (1, 2, "1 hour"), (2, 3, "1 hour")],
        "9:00 to 12:00 is 3 hours.",
        ["Start at 9:00. Finish at 12:00.",
         "Count the hour jumps: 1, 2, 3."],
        [
            "SAY:",
            "- Watch me. Start at 9 o'clock, finish at 12 o'clock.",
            "",
            "CLICK 1 - the line with the o'clock times marked.",
            "CLICK 2, 3, 4 - jump one whole hour at a time.",
            "CLICK 5, 6 - read the steps.",
            "CLICK 7 - count the jumps: 3 hours.",
            "",
            "DO:",
            "- Count the jumps aloud with the class as you point.",
            "",
            "WATCH FOR:",
            "- Students who subtract 9 from 12 without thinking. Here it works, but",
            "  it will not when the minutes are uneven.",
        ],
        prompt="Whole hours first. Count the jumps.")


def s5_i_do_2(prs):
    return _elapsed(
        prs, "Watch me: hours, then minutes", "teacher",
        ["9:15", "10:15", "10:45"], [(0, 1, "1 hour"), (1, 2, "30 min")],
        "9:15 to 10:45 is 1 hour and 30 minutes.",
        ["Jump the whole hour first: 9:15 to 10:15.",
         "Then jump the minutes: 10:15 to 10:45 is 30 minutes."],
        [
            "SAY:",
            "- This one does not start on an o'clock. Watch the order I use.",
            "",
            "CLICK 1 - the line.",
            "CLICK 2 - jump the whole hour first: 9:15 to 10:15.",
            "CLICK 3 - then jump the minutes: 10:15 to 10:45 is 30 minutes.",
            "CLICK 4, 5 - read the steps.",
            "CLICK 6 - add the jumps: 1 hour and 30 minutes.",
            "",
            "TEACHER NOTES:",
            "Hours first, then minutes. Keeps the numbers small and tidy.",
        ],
        prompt="Big jumps first: whole hours, then the minutes.")


def s5_hinge_1(prs):
    return _elapsed(
        prs, "How long is the bus trip?", "whiteboard",
        ["8:00", "9:00", "9:30"], [(0, 1, "1 hour"), (1, 2, "30 min")],
        "The bus trip is 1 hour and 30 minutes.",
        ["The bus leaves at 8:00 am and arrives at 9:30 am."],
        [
            "SAY:",
            "- Your turn on whiteboards. The bus leaves at 8:00 am, arrives 9:30 am.",
            "- Draw the line and count on.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan before you click.",
            "",
            "CLICK 1 - the line.  CLICK 2 - one whole hour to 9:00.",
            "CLICK 3 - 30 minutes to 9:30.  CLICK 4 - the sentence.",
            "CLICK 5 - the answer: 1 hour and 30 minutes.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more have 1 hour 30 minutes.",
            "PIVOT if students take 8 from 9:30 and answer 1:30 as a time.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        hinge=True)


def s5_reteach_next_oclock(prs):
    sl = white_slide(prs, "Jump to the next o'clock first")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "Small tidy jumps are easier to add up. Try 8:40 to 11:10.", size=22,
            bold=True, color=CHALK)
    number_line(sl, 1.40, 4.15, 10.00, ["8:40", "9:00", "11:00", "11:10"],
                [(0, 1, "20 min"), (1, 2, "2 hours"), (2, 3, "10 min")])
    textbox(sl, 0.95, 4.95, 11.40, 0.55,
            "Get to the next o'clock, then jump the whole hours, then finish the minutes.",
            size=21, color=BLACK)
    textbox(sl, 0.95, 5.60, 11.40, 0.70,
            "20 min + 2 hours + 10 min = 2 hours 30 minutes", size=30, bold=True,
            color=GREEN)
    textbox(sl, 0.95, 6.40, 11.40, 0.50, "Re-check together:  9:50 to 11:20.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- When the start time is awkward, get to the next o'clock first.",
        "- 8:40 to 9:00 is 20 minutes. Now the numbers are tidy.",
        "- Then jump the whole hours: 9:00 to 11:00 is 2 hours.",
        "- Then finish the minutes: 11:00 to 11:10 is 10 minutes.",
        "- Add them up: 2 hours and 30 minutes.",
        "",
        "DO:",
        "- Re-check together with 9:50 to 11:20.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s5_we_do(prs):
    return _elapsed(
        prs, "Swimming: 3:00 to 5:15", "whiteboard",
        ["3:00", "4:00", "5:00", "5:15"],
        [(0, 1, "1 hour"), (1, 2, "1 hour"), (2, 3, "15 min")],
        "The swimming lesson is 2 hours and 15 minutes.",
        ["Whole hours first: 3:00 to 5:00 is 2 hours.",
         "Then the minutes: 5:00 to 5:15 is 15 minutes."],
        [
            "SAY:",
            "- Together now. Swimming starts at 3:00 and finishes at 5:15.",
            "",
            "DO:",
            "- Turn and talk for 30 seconds, then work it on whiteboards.",
            "",
            "CLICK 1 - the line.  CLICK 2, 3 - the two whole hours.",
            "CLICK 4 - the 15 minutes.  CLICK 5, 6 - the steps.",
            "CLICK 7 - the answer: 2 hours and 15 minutes.",
            "",
            "WATCH FOR:",
            "- Partners who write 2:15. That looks like a time, not a duration.",
        ],
        prompt="With your partner: whole hours first, then the minutes.")


def s5_hinge_2(prs):
    return _elapsed(
        prs, "School start to lunch", "whiteboard",
        ["9:00 am", "12:00 pm", "12:30 pm"],
        [(0, 1, "3 hours"), (1, 2, "30 min")],
        "School start to lunch is 3 hours and 30 minutes.",
        ["School starts at 9:00 am. Lunch is at 12:30 pm.",
         "This one crosses midday, so keep counting straight through 12."],
        [
            "SAY:",
            "- Your turn on whiteboards. School starts 9:00 am, lunch is 12:30 pm.",
            "- Careful - this one crosses midday.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan before you click.",
            "",
            "CLICK 1 - the line.  CLICK 2 - 3 whole hours to midday.",
            "CLICK 3 - 30 minutes past midday.  CLICK 4, 5 - the steps.",
            "CLICK 6 - the answer: 3 hours and 30 minutes.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more have 3 hours 30 minutes.",
            "PIVOT if students stop counting at 12 or restart from 1.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        hinge=True)


def s5_reteach_two_ways(prs):
    sl = white_slide(prs, "Two ways to write the answer")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "60 minutes = 1 hour. Use it to swap between the two forms.", size=22,
            bold=True, color=CHALK)
    pairs = [("90 minutes", "1 hour 30 minutes"), ("135 minutes", "2 hours 15 minutes"),
             ("180 minutes", "3 hours")]
    for i, (left, right) in enumerate(pairs):
        y = 2.45 + i * 1.05
        numbox(sl, 1.40, y, left, w=3.60, h=0.78, size=22, color=BLUE)
        shift_arrow(sl, 5.35, y + 0.10, 0.34, 0.55, "")
        numbox(sl, 6.35, y, right, w=4.90, h=0.78, size=22, color=GREEN)
    textbox(sl, 0.95, 5.80, 11.40, 0.60,
            "Both are correct. Hours and minutes is usually easier to picture.",
            size=22, bold=True, color=ORANGE)
    textbox(sl, 0.95, 6.45, 11.40, 0.50, "Re-check together:  105 minutes.", size=20,
            bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- An elapsed time can be written two ways, and both are correct.",
        "- 90 minutes is the same as 1 hour and 30 minutes.",
        "- Use 60 minutes = 1 hour to swap between them.",
        "- Hours and minutes is usually easier to picture.",
        "",
        "DO:",
        "- Re-check together with 105 minutes.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s5_you_do_worked(sl, x, y):
    textbox(sl, x + 0.25, y, 4.45, 0.45, "2:00 to 3:30", size=22, bold=True,
            color=BLACK)
    textbox(sl, x + 0.25, y + 0.55, 4.45, 0.42, "Count ON from the start.", size=17,
            color=RED)
    number_line(sl, x + 0.40, y + 1.85, 4.10, ["2:00", "3:00", "3:30"],
                [(0, 1, "1 hr"), (1, 2, "30 min")], label_size=13)
    textbox(sl, x + 0.25, y + 2.35, 4.45, 0.42, "Add the jumps.", size=17,
            color=CHALK)
    textbox(sl, x + 0.25, y + 2.90, 4.45, 0.55, "1 hour 30 minutes", size=22,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def s5_vocab_elapsed(prs):
    def example(sl, x, y):
        number_line(sl, x + 0.35, y + 1.15, 4.60, ["2:00", "3:30"],
                    [(0, 1, "1 hr 30 min")], label_size=15)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "the time in between", size=16,
                bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.78, 0.78, hour=3, minute=30, marks="fives",
                   numbers=False)
        textbox(sl, x + 0.20, y + 1.68, 5.00, 0.40, "3:30 is when, not how long",
                size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Elapsed Time",
        "How much time has passed between a start time and a finish time.",
        ["From 2:00 to 3:30 is", "1 hour and 30 minutes."],
        ["3:30 tells you WHEN,", "not how long it took."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Elapsed time is how much time has passed between two times.",
            "- From 2 o'clock to half past 3 is 1 hour and 30 minutes. That is elapsed.",
            "- 3:30 on its own tells you when, not how long.",
            "",
            "DO:",
            "- Say elapsed time together.",
            "",
            "WATCH FOR:",
            "- Answers written as 1:30, which looks like a time on a clock.",
        ])


def s5_vocab_count_on(prs):
    def example(sl, x, y):
        number_line(sl, x + 0.35, y + 1.20, 4.60, ["9:00", "10:00", "10:45"],
                    [(0, 1, "1 hr"), (1, 2, "45 min")], label_size=14)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.55, 5.00, 0.60, "10:45 - 9:00", size=26,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.30, 5.00, 0.60, "written like column subtraction",
                size=18, color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Count On",
        "Jump forward from the start time until you reach the finish time.",
        ["Hours first, then minutes.", "Add the jumps to get the answer."],
        ["Time does not subtract in columns.", "60 minutes make an hour, not 100."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Count on means jump forward from the start until you reach the finish.",
            "- Whole hours first, then the minutes. Then add your jumps.",
            "- Setting it out like column subtraction does not work, because 60",
            "  minutes make an hour, not 100.",
            "",
            "DO:",
            "- Say count on together.",
        ])
