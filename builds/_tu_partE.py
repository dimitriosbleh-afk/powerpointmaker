

# ======================================================================================
# Shared two-option hinge (A / B finger vote)
# ======================================================================================

def two_option_hinge(prs, title, option_a, option_b, verdict_a, verdict_b,
                     note_lines, draw_a=None, draw_b=None, panel_h=1.60,
                     icon_name="thumb"):
    sl = hinge_slide(prs, title, icon_name=icon_name)
    textbox(sl, 0.90, 1.62, 10.80, 0.45,
            "Hold up 1 finger for A, or 2 fingers for B.", size=21, bold=True,
            color=CHALK)

    for x, letter, caption in ((0.90, "A", option_a), (7.00, "B", option_b)):
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.12, 5.10, panel_h)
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
        textbox(sl, x + 1.28, 2.40, 3.60, 0.90, caption, size=23, bold=True,
                color=CHALK)

    if draw_a:
        draw_a(sl, 0.90, 2.12 + panel_h)
    if draw_b:
        draw_b(sl, 7.00, 2.12 + panel_h)

    verdict_y = 2.12 + panel_h + (1.65 if (draw_a or draw_b) else 0.20)
    steps = [
        capture(sl, lambda: (
            icon(sl, "tick", 1.05, verdict_y, 0.80),
            icon(sl, "cross", 7.15, verdict_y, 0.80),
        )),
        capture(sl, lambda: textbox(
            sl, 2.05, verdict_y + 0.08, 3.90, 0.90, verdict_a, size=19, bold=True,
            color=GREEN, space_after=2)),
        capture(sl, lambda: textbox(
            sl, 8.15, verdict_y + 0.08, 3.90, 0.90, verdict_b, size=19, bold=True,
            color=RED, space_after=2)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join(note_lines + ["", click_note(3)]))
    return sl


# ======================================================================================
# SESSION 3 - Clocks with no marks, and estimating time
# ======================================================================================

def s3_launch(prs):
    sl = white_slide(prs, "Same clock, fewer clues", icon_name="teacher")
    textbox(sl, 1.30, 1.72, 4.20, 0.45, "WITH marks", size=22, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    clock_face(sl, 3.40, 4.05, 1.70, hour=3, minute=40, marks="minutes",
               minute_numbers=False)
    textbox(sl, 7.20, 1.72, 4.20, 0.45, "NO marks", size=22, bold=True, color=RED,
            align=PP_ALIGN.CENTER)
    clock_face(sl, 9.30, 4.05, 1.70, hour=3, minute=40, marks=None)

    steps = [
        capture(sl, lambda: textbox(
            sl, 0.95, 6.00, 11.40, 0.55,
            "Both clocks show exactly the same time.", size=26, bold=True,
            color=BLACK, align=PP_ALIGN.CENTER)),
        capture(sl, lambda: textbox(
            sl, 0.95, 6.55, 11.40, 0.55,
            "When the little marks are gone, the numbers become our scale.",
            size=24, bold=True, color=ORANGE, align=PP_ALIGN.CENTER)),
    ]
    click_reveal(sl, steps)
    notes(sl, "\n".join([
        "SAY:",
        "- Here are two clocks. Look carefully at the difference.",
        "- The one on the right has no little minute marks.",
        "",
        "CLICK 1 - they show exactly the same time.",
        "CLICK 2 - when the marks are gone, the numbers become our scale.",
        "",
        "DO:",
        "- Ask which clock is easier to read, and why.",
        "",
        click_note(2),
    ]))
    return sl


def s3_i_do_1(prs):
    return clock_teach(
        prs, "Watch me: reading an unmarked clock", "teacher", 3, 40, marks=None,
        lines=[("No little marks, so I use the numbers.", CHALK),
               ("Long hand points at 8. Count by 5s: 5, 10, 15, 20, 25, 30, 35, 40.",
                RED),
               ("Short hand is past 3, so the hour is 3.", CHALK)],
        digital="3:40",
        note_lines=[
            "SAY:",
            "- Watch me read a clock with no minute marks.",
            "",
            "CLICK 1 - the marks are gone, so the numbers are my scale.",
            "CLICK 2 - the long hand points at 8. Count by 5s all the way to 40.",
            "CLICK 3 - the short hand is past 3, so the hour is 3.",
            "CLICK 4 - the time is 3:40.",
            "",
            "DO:",
            "- Count the 5s aloud together as you point.",
        ],
        prompt="No marks? Use the numbers as your scale.")


def s3_i_do_2(prs):
    return clock_teach(
        prs, "Watch me: estimating between the numbers", "teacher", 6, 13, marks=None,
        lines=[("Long hand is BETWEEN 2 and 3.", RED),
               ("2 is 10 minutes. 3 is 15 minutes.", CHALK),
               ("It is closer to the 2, so a bit past 10.", RED),
               ("A good estimate is about 13 minutes.", BLACK)],
        digital="about 6:13",
        note_lines=[
            "SAY:",
            "- This time the long hand is not on a number at all.",
            "",
            "CLICK 1 - it sits between 2 and 3.",
            "CLICK 2 - the 2 is 10 minutes and the 3 is 15 minutes.",
            "CLICK 3 - it is closer to the 2, so it is a bit past 10.",
            "CLICK 4 - a good estimate is about 13 minutes.",
            "CLICK 5 - so about 6:13.",
            "",
            "TEACHER NOTES:",
            "Estimating is the skill here. Anything from 12 to 14 is a good answer.",
            "",
            "WATCH FOR:",
            "- Students who want one exact answer. Praise a sensible close answer.",
        ],
        prompt="Between two numbers? Work out which one it is closer to.")


def s3_hinge_1(prs):
    return clock_teach(
        prs, "Read this clock (no marks)", "whiteboard", 10, 25, marks=None,
        lines=[("Long hand on 5. Count by 5s to 25.", RED),
               ("Short hand is past 10, so the hour is 10.", CHALK)],
        digital="10:25",
        note_lines=[
            "SAY:",
            "- Your turn on whiteboards. Use the numbers as your scale.",
            "",
            "DO:",
            "- Say 'Show me on three, two, one.' Scan for 10:25 before you click.",
            "",
            "CLICK 1 - the minutes: long hand on 5, so 25 minutes.",
            "CLICK 2 - the hour is 10.",
            "CLICK 3 - the time is 10:25.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more write 10:25.",
            "PIVOT if students cannot count on without the little marks.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ],
        hinge=True)


def s3_reteach_imagine(prs):
    sl = white_slide(prs, "Imagine the little marks back on")
    optional_icon(sl, 11.95, 0.18, 1.05)
    clock_face(sl, 3.45, 4.25, 1.85, hour=10, minute=25, marks="minutes",
               minute_numbers=True)
    textbox(sl, 6.85, 1.95, 5.55, 0.90,
            "Picture the marks back on the face:", size=24, bold=True, color=CHALK)
    for i, text in enumerate(("Between each number there are 5 little marks.",
                              "Each little mark is 1 minute.",
                              "Land on the number first, then count on.")):
        textbox(sl, 6.85, 2.85 + i * 0.85, 5.55, 0.75, text, size=20, color=BLACK)
    textbox(sl, 6.85, 5.45, 5.55, 0.80, "The numbers never move. Trust them.",
            size=24, bold=True, color=ORANGE)
    textbox(sl, 6.85, 6.25, 5.55, 0.50, "Re-check together:  the clock above.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- If the marks are missing, picture them back on.",
        "- Between each number there are 5 little marks, and each one is 1 minute.",
        "- Land on the number first, then count on from there.",
        "- The numbers never move, so you can always trust them.",
        "",
        "DO:",
        "- Read the clock on this slide together.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s3_we_do(prs):
    return clock_teach(
        prs, "Read it together (no marks)", "whiteboard", 7, 50, marks=None,
        lines=[("Long hand on 10. Count by 5s to 50.", RED),
               ("Short hand is past 7, nearly at 8.", CHALK),
               ("Take the smaller hour: 7.", BLACK)],
        digital="7:50",
        note_lines=[
            "SAY:",
            "- Together now. Read this clock with your partner.",
            "",
            "DO:",
            "- Turn and talk for 30 seconds, then work it on whiteboards.",
            "",
            "CLICK 1 - the minutes: long hand on 10, so 50 minutes.",
            "CLICK 2 - the short hand is nearly at 8.",
            "CLICK 3 - but we take the SMALLER hour, so 7.",
            "CLICK 4 - the time is 7:50.",
            "",
            "WATCH FOR:",
            "- Partners who write 8:50. The hour has not arrived yet.",
        ],
        prompt="With your partner: watch the hour carefully on this one.")


def s3_hinge_2(prs):
    return two_option_hinge(
        prs, "How long to read ONE page of our class book?",
        "about 2 minutes", "about 2 hours",
        ["Minutes fits a page.", "You could time it in class."],
        ["2 hours is a whole morning.", "Far too long for one page."],
        [
            "SAY:",
            "- Finger vote. How long to read one page of our class book?",
            "- Hold up one finger for A or two fingers for B on three.",
            "",
            "DO:",
            "- Scan the room before you click. The answer is A.",
            "",
            "CLICK 1 - the verdict.",
            "CLICK 2 - why A works: a page takes a couple of minutes.",
            "CLICK 3 - why B does not: 2 hours is a whole morning.",
            "",
            "DO:",
            "- If there is time, actually time one page and compare.",
            "",
            "CFU CHECKPOINT:",
            "PROCEED if about 80 percent or more choose A.",
            "PIVOT if students have no reference times to compare against.",
            "- If you pivot, use the optional re-teach slide that follows.",
        ])


def s3_reteach_known(prs):
    sl = white_slide(prs, "Use times you already know")
    optional_icon(sl, 11.95, 0.18, 1.05)
    textbox(sl, 0.95, 1.60, 11.40, 0.50,
            "Compare a new event with something you have already timed.", size=22,
            bold=True, color=CHALK)
    anchors = [("About 1 minute", ["brushing one side of your teeth", "reading a page"],
                BLUE),
               ("About 10 minutes", ["packing up the classroom", "walking to the oval"],
                ORANGE),
               ("About 1 hour", ["a maths lesson", "a swimming lesson"], CHALK)]
    x = 0.85
    for heading, examples, colour in anchors:
        panel = add_shape(sl, MSO_SHAPE.RECTANGLE, x, 2.30, 3.75, 3.30)
        panel.fill.background()
        panel.line.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
        panel.line.width = Pt(1.0)
        band = add_shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x + 0.20, 2.48, 3.35, 0.62)
        band.fill.solid()
        band.fill.fore_color.rgb = colour
        band.line.fill.background()
        tf = band.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        para = tf.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        run = para.add_run()
        run.text = heading
        run.font.size = Pt(19)
        run.font.bold = True
        run.font.name = FONT
        run.font.color.rgb = WHITE
        textbox(sl, x + 0.30, 3.35, 3.15, 1.90, examples, size=18, color=BLACK,
                space_after=12)
        x += 3.90
    textbox(sl, 0.85, 5.90, 11.60, 0.55,
            "Ask: is the new thing longer or shorter than one of these?", size=22,
            bold=True, color=ORANGE)
    textbox(sl, 0.85, 6.45, 11.60, 0.50, "Re-check together:  eating your lunch.",
            size=20, bold=True, color=CHALK)
    notes(sl, "\n".join([
        "SAY:",
        "- The trick with estimating is to compare with something you already know.",
        "- You know roughly how long brushing your teeth takes. Use it.",
        "- Ask yourself: is this new thing longer or shorter than that?",
        "",
        "DO:",
        "- Build the class list of anchor times and keep it on the wall.",
        "",
        "TEACHER NOTES:",
        "Skip this slide if about 80 percent or more were correct on the check.",
    ]))
    return sl


def s3_you_do_worked(sl, x, y):
    clock_face(sl, x + 2.45, y + 1.15, 1.00, hour=3, minute=40, marks=None)
    textbox(sl, x + 0.25, y + 2.35, 4.45, 0.42, "No marks - use the numbers.",
            size=16, bold=True, color=RED)
    textbox(sl, x + 0.25, y + 2.75, 4.45, 0.42, "Long hand on 8: count 5s to 40.",
            size=16, bold=True, color=CHALK)
    digital_box(sl, x + 1.65, y + 3.20, 1.65, 0.55, "3:40", size=24)


def s3_vocab_estimate(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.80, 0.80, hour=6, minute=13, marks=None)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "about 13 minutes past 6",
                size=16, bold=True, color=GREEN, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        textbox(sl, x + 0.20, y + 0.55, 5.00, 0.60, "I do not know.", size=24,
                bold=True, color=RED, align=PP_ALIGN.CENTER)
        textbox(sl, x + 0.20, y + 1.30, 5.00, 0.60, "There are no marks.", size=20,
                color=CHALK, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Estimate",
        "A smart, close answer using what you already know.",
        ["About 13 minutes past 6.", "Close is good enough here."],
        ["Giving up is not estimating.", "Use the numbers you can see."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- An estimate is a smart, close answer - not a guess and not a giveaway.",
            "- About 13 minutes past 6 is a great estimate.",
            "- Saying I do not know is not estimating. Use the numbers you can see.",
            "",
            "DO:",
            "- Say the word estimate together.",
        ])


def s3_vocab_scale(prs):
    def example(sl, x, y):
        clock_face(sl, x + 2.55, y + 0.80, 0.80, hour=12, minute=0, marks=None)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "the numbers are the scale",
                size=16, bold=True, color=CHALK, align=PP_ALIGN.CENTER)

    def nonexample(sl, x, y):
        circle = add_shape(sl, MSO_SHAPE.OVAL, x + 1.75, y, 1.60, 1.60)
        circle.fill.solid()
        circle.fill.fore_color.rgb = WHITE
        circle.line.color.rgb = CHALK
        circle.line.width = Pt(2.5)
        textbox(sl, x + 0.20, y + 1.72, 5.00, 0.40, "no numbers, nothing to count",
                size=16, bold=True, color=RED, align=PP_ALIGN.CENTER)

    return vocab_card(
        prs, "Scale",
        "The marks or numbers you count along to read a measurement.",
        ["The clock numbers are the scale.", "Each one is 5 minutes."],
        ["With nothing marked at all,", "there is nothing to count along."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- A scale is what you count along to read a measurement.",
            "- On a clock the numbers are the scale, and each one is 5 minutes.",
            "- A face with nothing on it gives you nothing to count.",
            "",
            "DO:",
            "- Say the word scale together. Point to the scale on a ruler too.",
        ])
