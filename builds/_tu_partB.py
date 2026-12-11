

# ======================================================================================
# Daily Review content, session by session
# ======================================================================================

def _jump_review(question, labels, jumps, answer, note_lines):
    """Shared frame for the Session 1 jump-strategy reviews."""
    def draw(sl):
        parts = number_line(sl, 1.40, 4.05, 10.00, labels, jumps)
        steps = [parts["line"]] + parts["jumps"]
        steps.append(capture(sl, lambda: textbox(
            sl, 1.40, 5.05, 10.00, 0.75, answer, size=34, bold=True, color=GREEN,
            align=PP_ALIGN.CENTER)))
        return steps
    return draw, note_lines


def s1_dr_model(prs):
    draw, note_lines = _jump_review(
        "48 + 35", ["48", "78", "83"], [(0, 1, "+30"), (1, 2, "+5")], "48 + 35 = 83",
        [
            "SAY:",
            "- Warm up with the jump strategy. Keep the first number whole.",
            "- 35 is 30 and 5, so that is two jumps.",
            "",
            "CLICK 1 - the line: start on 48.",
            "CLICK 2 - jump the tens: 48 plus 30 lands on 78.",
            "CLICK 3 - jump the ones: 78 plus 5 lands on 83.",
            "CLICK 4 - the answer: 48 plus 35 is 83.",
        ])
    return review_slide(prs, "Jump strategy: 48 + 35", "teacher", draw, note_lines,
                        prompt="Keep the first number whole. Jump the tens, then the ones.")


def s1_dr_turn_a(prs):
    draw, note_lines = _jump_review(
        "156 + 27", ["156", "176", "183"], [(0, 1, "+20"), (1, 2, "+7")],
        "156 + 27 = 183",
        [
            "SAY:",
            "- Your turn. 156 plus 27. Jump the tens first, then the ones.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it. Scan before you click.",
            "",
            "CLICK 1 - the line.  CLICK 2 - plus 20 to 176.",
            "CLICK 3 - plus 7 to 183.  CLICK 4 - the answer.",
        ])
    return review_slide(prs, "Your turn: 156 + 27", "whiteboard", draw, note_lines,
                        prompt="Jump the tens first, then the ones. Show your jumps.")


def s1_dr_turn_b(prs):
    draw, note_lines = _jump_review(
        "83 - 26", ["57", "63", "83"], [(2, 1, "-20"), (1, 0, "-6")], "83 - 26 = 57",
        [
            "SAY:",
            "- Your turn. 83 take away 26. Subtraction jumps go LEFT.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1 - the line.  CLICK 2 - back 20 to 63.",
            "CLICK 3 - back 6 to 57.  CLICK 4 - the answer.",
            "",
            "WATCH FOR:",
            "- Students jumping right. Ask: is the answer bigger or smaller than 83?",
        ])
    return review_slide(prs, "Your turn: 83 - 26", "whiteboard", draw, note_lines,
                        prompt="Jump BACK by tens first, then the ones.")


def _partition_review(a, b, op, parts_a, parts_b, sums, answer, note_lines):
    def draw(sl):
        textbox(sl, 0.95, 2.10, 6.00, 0.60, "%s %s %s" % (a, op, b), size=30,
                bold=True, color=BLACK)
        rows = []
        rows.append(capture(sl, lambda: (
            textbox(sl, 0.95, 2.95, 1.25, 0.62, "%s =" % a, size=21, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, 2.30, 2.95, parts_a, box_w=1.00, gap=0.36, size=22,
                          box_h=0.62),
            textbox(sl, 0.95, 3.75, 1.25, 0.62, "%s =" % b, size=21, bold=True,
                    color=BLACK, anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, 2.30, 3.75, parts_b, box_w=1.00, gap=0.36, size=22,
                          box_h=0.62),
        )))
        rows.append(capture(sl, lambda: (
            textbox(sl, 0.95, 4.65, 1.25, 0.62, op, size=21, bold=True, color=RED,
                    anchor=MSO_ANCHOR.MIDDLE),
            partition_row(sl, 2.30, 4.65, sums, box_w=1.00, gap=0.36, size=22,
                          box_h=0.62, color=BLUE),
        )))
        rows.append(capture(sl, lambda: textbox(
            sl, 0.95, 5.60, 8.00, 0.70, answer, size=32, bold=True, color=GREEN)))
        return rows
    return draw, note_lines


def s2_dr_model(prs):
    draw, note_lines = _partition_review(
        "234", "152", "+", ["200", "30", "4"], ["100", "50", "2"],
        ["300", "80", "6"], "234 + 152 = 386",
        [
            "SAY:",
            "- Warm up. Split each number into hundreds, tens and ones.",
            "",
            "CLICK 1 - partition both numbers.",
            "CLICK 2 - add the matching parts: 300, 80 and 6.",
            "CLICK 3 - put them back together: 386.",
        ])
    return review_slide(prs, "Partition to add: 234 + 152", "teacher", draw, note_lines,
                        prompt="Split each number, add the matching parts, then recombine.")


def s2_dr_turn_a(prs):
    draw, note_lines = _partition_review(
        "367", "215", "+", ["300", "60", "7"], ["200", "10", "5"],
        ["500", "70", "12"], "367 + 215 = 582",
        [
            "SAY:",
            "- Your turn. 367 plus 215. Split into hundreds, tens and ones.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1 - the two partitions.",
            "CLICK 2 - the matching parts: 500, 70 and 12.",
            "CLICK 3 - 500 and 70 and 12 makes 582.",
            "",
            "WATCH FOR:",
            "- The ones make 12, so this one needs renaming when recombining.",
        ])
    return review_slide(prs, "Your turn: 367 + 215", "whiteboard", draw, note_lines,
                        prompt="Split into hundreds, tens and ones. Add each part.")


def s2_dr_turn_b(prs):
    draw, note_lines = _partition_review(
        "285", "143", "-", ["200", "80", "5"], ["100", "40", "3"],
        ["100", "40", "2"], "285 - 143 = 142",
        [
            "SAY:",
            "- Your turn. 285 take away 143. Subtract each part.",
            "",
            "DO:",
            "- 60 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1 - the two partitions.",
            "CLICK 2 - subtract each column: 100, 40 and 2.",
            "CLICK 3 - the answer is 142.",
        ])
    return review_slide(prs, "Your turn: 285 - 143", "whiteboard", draw, note_lines,
                        prompt="Subtract the hundreds, then the tens, then the ones.")


def s3_dr_model(prs):
    def draw(sl):
        strip_tenths(sl, 1.20, 2.35, 8.20, 10, h=0.70)
        textbox(sl, 1.20, 3.20, 8.20, 0.45, "one whole, cut into 10 equal parts",
                size=18, color=CHALK, align=PP_ALIGN.CENTER)
        return [
            capture(sl, lambda: textbox(
                sl, 1.20, 3.95, 10.60, 0.60, "Each part is one tenth.", size=24,
                bold=True, color=BLACK)),
            capture(sl, lambda: textbox(
                sl, 1.20, 4.70, 10.60, 0.60, "10 tenths make 1 whole.", size=24,
                bold=True, color=ORANGE)),
            capture(sl, lambda: textbox(
                sl, 1.20, 5.50, 10.60, 0.70, "1 = 10 tenths = 1.0", size=32,
                bold=True, color=GREEN)),
        ]
    return review_slide(prs, "1 whole = ten tenths", "teacher", draw, [
        "SAY:",
        "- Warm up on tenths. Here is one whole strip cut into 10 equal parts.",
        "",
        "CLICK 1 - name the part: each one is a tenth.",
        "CLICK 2 - count them: 10 tenths make 1 whole.",
        "CLICK 3 - write it: 1 = 10 tenths = 1.0",
    ], prompt="Count the equal parts with me.")


def s3_dr_turn_a(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.30, 5.60, 0.60, "How many TENTHS in 1 whole?", size=24,
                bold=True, color=BLACK)
        textbox(sl, 0.95, 4.10, 5.60, 0.60, "How many HUNDREDTHS in 1 tenth?",
                size=24, bold=True, color=BLACK)
        return [
            capture(sl, lambda: textbox(sl, 7.20, 2.30, 5.00, 0.70, "10 tenths",
                                        size=32, bold=True, color=GREEN)),
            capture(sl, lambda: textbox(sl, 7.20, 4.10, 5.00, 0.70, "10 hundredths",
                                        size=32, bold=True, color=GREEN)),
            capture(sl, lambda: textbox(
                sl, 0.95, 5.35, 11.40, 0.70,
                "Each part splits into 10 smaller parts every time.", size=24,
                bold=True, color=ORANGE)),
        ]
    return review_slide(prs, "Your turn: tenths and hundredths", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Two questions on your whiteboard.",
        "",
        "DO:",
        "- 45 seconds, then chin it.",
        "",
        "CLICK 1 - ten tenths in one whole.",
        "CLICK 2 - ten hundredths in one tenth.",
        "CLICK 3 - the pattern: each part splits into 10 smaller parts.",
    ], prompt="Answer both on your whiteboard.")


def s3_dr_turn_b(prs):
    def draw(sl):
        textbox(sl, 0.95, 2.35, 7.60, 0.70, "0.1  is the same as  ____ hundredths",
                size=28, bold=True, color=BLACK)
        return [
            capture(sl, lambda: hundredths_grid(sl, 8.90, 2.20, 2.60, 10)),
            capture(sl, lambda: textbox(
                sl, 0.95, 3.40, 7.60, 0.60,
                "One tenth is one whole column of the hundred square.", size=21,
                color=BLACK)),
            capture(sl, lambda: textbox(
                sl, 0.95, 4.35, 7.60, 0.75, "0.1 = 10 hundredths", size=32, bold=True,
                color=GREEN)),
        ]
    return review_slide(prs, "Your turn: finish the sentence", "whiteboard", draw, [
        "SAY:",
        "- Your turn. Think of one tenth split into 10 little parts.",
        "",
        "DO:",
        "- 45 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the hundred square with one column shaded.",
        "CLICK 2 - that column is one tenth.",
        "CLICK 3 - so 0.1 is 10 hundredths.",
    ], prompt="Think: one tenth split into 10 little parts.")


def _rename_decimal_review(number, tenths, hundredths, note_lines, prompt):
    total = tenths * 10 + hundredths

    def draw(sl):
        textbox(sl, 0.95, 2.30, 3.20, 0.90, number, size=48, bold=True, color=BLACK)
        return [
            capture(sl, lambda: hundredths_grid(sl, 8.30, 2.05, 3.10, total)),
            capture(sl, lambda: textbox(
                sl, 0.95, 3.40, 7.00, 0.60,
                "%d tenths and %d hundredths" % (tenths, hundredths), size=26,
                bold=True, color=BLUE)),
            capture(sl, lambda: textbox(
                sl, 0.95, 4.25, 7.00, 0.60,
                "%d tenths = %d hundredths" % (tenths, tenths * 10), size=24,
                bold=True, color=ORANGE)),
            capture(sl, lambda: textbox(
                sl, 0.95, 5.15, 7.00, 0.80,
                "%s = %d hundredths" % (number, total), size=34, bold=True,
                color=GREEN)),
        ]
    return draw, note_lines, prompt


def s4_dr_model(prs):
    draw, note_lines, prompt = _rename_decimal_review("0.25", 2, 5, [
        "SAY:",
        "- Warm up on renaming decimals. Read 0.25 as tenths and hundredths.",
        "",
        "CLICK 1 - the hundred square with 25 shaded.",
        "CLICK 2 - that is 2 whole columns and 5 more: 2 tenths and 5 hundredths.",
        "CLICK 3 - 2 tenths is the same as 20 hundredths.",
        "CLICK 4 - so 0.25 is 25 hundredths altogether.",
    ], "Read it as tenths and hundredths, then as hundredths altogether.")
    return review_slide(prs, "Rename 0.25", "teacher", draw, note_lines, prompt=prompt)


def s4_dr_turn_a(prs):
    draw, note_lines, prompt = _rename_decimal_review("0.40", 4, 0, [
        "SAY:",
        "- Your turn. How many tenths? How many hundredths altogether?",
        "",
        "DO:",
        "- 45 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the shaded square.  CLICK 2 - 4 tenths, 0 hundredths.",
        "CLICK 3 - 4 tenths is 40 hundredths.  CLICK 4 - 0.40 = 40 hundredths.",
        "",
        "WATCH FOR:",
        "- Students reading 0.40 as forty. It is forty hundredths, less than one.",
    ], "How many tenths?  How many hundredths altogether?")
    return review_slide(prs, "Your turn: rename 0.40", "whiteboard", draw, note_lines,
                        prompt=prompt)


def s4_dr_turn_b(prs):
    draw, note_lines, prompt = _rename_decimal_review("0.18", 1, 8, [
        "SAY:",
        "- Your turn. Write it as tenths and hundredths, then total the hundredths.",
        "",
        "DO:",
        "- 45 seconds on whiteboards, then chin it.",
        "",
        "CLICK 1 - the shaded square.  CLICK 2 - 1 tenth and 8 hundredths.",
        "CLICK 3 - 1 tenth is 10 hundredths.  CLICK 4 - 0.18 = 18 hundredths.",
    ], "Write it as tenths and hundredths, then total the hundredths.")
    return review_slide(prs, "Your turn: rename 0.18", "whiteboard", draw, note_lines,
                        prompt=prompt)


def _count_review(sequence, revealed, closing, note_lines, prompt):
    def draw(sl):
        textbox(sl, 0.95, 2.45, 11.40, 0.90, "   ".join(sequence), size=32, bold=True,
                color=BLACK)
        steps = []
        for i, term in enumerate(revealed):
            steps.append(capture(sl, lambda term=term, i=i: textbox(
                sl, 0.95 + i * 3.70, 3.75, 3.50, 0.80, term, size=34, bold=True,
                color=GREEN, align=PP_ALIGN.CENTER)))
        steps.append(capture(sl, lambda: textbox(
            sl, 0.95, 5.15, 11.40, 0.80, closing, size=26, bold=True, color=ORANGE)))
        return steps
    return draw, note_lines, prompt


def s5_dr_model(prs):
    draw, note_lines, prompt = _count_review(
        ["1/4", "2/4", "3/4", "1", "1 1/4", "___", "___", "___"],
        ["1 2/4", "1 3/4", "2"],
        "Four quarters make one whole, then the count starts again.",
        [
            "SAY:",
            "- Count by quarters with me: one quarter, two quarters, three quarters, one.",
            "- Keep going past one.",
            "",
            "CLICK 1, 2, 3 - the next three terms, one at a time.",
            "CLICK 4 - the pattern: four quarters make a whole.",
        ], "Count with me, then work out the next three terms.")
    return review_slide(prs, "Count by quarters", "choral", draw, note_lines,
                        prompt=prompt)


def s5_dr_turn_a(prs):
    draw, note_lines, prompt = _count_review(
        ["1/3", "2/3", "1", "___", "___", "___"],
        ["1 1/3", "1 2/3", "2"],
        "Three thirds make one whole.",
        [
            "SAY:",
            "- Your turn. Keep counting by thirds. Write the next three terms.",
            "",
            "DO:",
            "- 45 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1, 2, 3 - the three terms.  CLICK 4 - three thirds make a whole.",
        ], "Write the next three terms.")
    return review_slide(prs, "Your turn: count by thirds", "whiteboard", draw,
                        note_lines, prompt=prompt)


def s5_dr_turn_b(prs):
    draw, note_lines, prompt = _count_review(
        ["1/2", "1", "1 1/2", "___", "___", "___", "___"],
        ["2", "2 1/2", "3"],
        "Two halves make one whole. Say the mixed numbers out loud.",
        [
            "SAY:",
            "- Your turn. Count by halves. Include the mixed numbers.",
            "",
            "DO:",
            "- 45 seconds on whiteboards, then chin it.",
            "",
            "CLICK 1, 2, 3 - the terms.  CLICK 4 - two halves make a whole.",
            "",
            "TEACHER NOTES:",
            "The fourth term is 3 and a half - say it if the class needs it.",
        ], "Include the mixed numbers. Write the next four terms.")
    return review_slide(prs, "Your turn: count by halves", "whiteboard", draw,
                        note_lines, prompt=prompt)
