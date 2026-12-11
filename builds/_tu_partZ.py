

# ======================================================================================
# Vocabulary title diagrams
# ======================================================================================

def mini_duration(sl, cx, row_top):
    gap_bar(sl, cx - 1.15, row_top + 0.22, 1.10, "start", "end", box_w=0.60,
            box_h=0.44, size=11, label="how long")


def mini_convert(sl, cx, row_top):
    textbox(sl, cx - 1.30, row_top + 0.16, 2.60, 0.34, "2 min", size=15, bold=True,
            color=CHALK, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 1.30, row_top + 0.48, 2.60, 0.30, "x 60", size=12, bold=True,
            color=RED, align=PP_ALIGN.CENTER)
    textbox(sl, cx - 1.30, row_top + 0.74, 2.60, 0.34, "120 s", size=15, bold=True,
            color=GREEN, align=PP_ALIGN.CENTER)



def mini_hour_hand(sl, cx, row_top):
    clock_face(sl, cx, row_top + 0.50, 0.42, hour=3, minute=0, marks=None,
               numbers=False)


def mini_minute_hand(sl, cx, row_top):
    clock_face(sl, cx, row_top + 0.50, 0.42, hour=12, minute=25, marks=None,
               numbers=False)


def mini_estimate(sl, cx, row_top):
    clock_face(sl, cx, row_top + 0.46, 0.38, hour=6, minute=13, marks=None,
               numbers=False)
    textbox(sl, cx - 1.20, row_top + 0.86, 2.40, 0.30, "about 13 past", size=12,
            bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def mini_scale(sl, cx, row_top):
    number_line(sl, cx - 1.05, row_top + 0.52, 2.10, ["0", "5", "10"], None,
                tick_h=0.12, label_size=11)


def mini_am(sl, cx, row_top):
    day_bar(sl, cx - 1.25, row_top + 0.16, 2.50, h=0.34)


def mini_pm(sl, cx, row_top):
    day_bar(sl, cx - 1.25, row_top + 0.16, 2.50, h=0.34)


def mini_elapsed(sl, cx, row_top):
    number_line(sl, cx - 1.10, row_top + 0.56, 2.20, ["2:00", "3:30"], None,
                tick_h=0.12, label_size=11)
    textbox(sl, cx - 1.20, row_top + 0.12, 2.40, 0.30, "1 hr 30 min", size=12,
            bold=True, color=RED, align=PP_ALIGN.CENTER)


def mini_count_on(sl, cx, row_top):
    number_line(sl, cx - 1.10, row_top + 0.56, 2.20, ["9:00", "10:00", "10:45"],
                [(0, 1, "")], tick_h=0.12, label_size=10)

FLUENCY_NOTE_TIME = [
    "SAY:",
    "- Number fluency next. Short division, three digits shared by one digit.",
    "- When a column has something left over we RENAME it into the next column.",
    "- 1 hundred becomes 10 tens. 1 ten becomes 10 ones.",
    "",
    "DO:",
    "- Fluency books open and ruled up.",
    "",
    "TEACHER NOTES:",
    "Say rename, not carry, all week. The digit does not move - it changes unit.",
]


def _turn_notes(question, steps):
    return [
        "SAY:",
        "- Your turn. %s. Name the columns first: hundreds, tens, ones." % question,
        "- Rename any leftover into the next column.",
        "",
        "DO:",
        "- 90 seconds on whiteboards, then chin it. Scan before you click.",
    ] + steps + [
        "",
        "WATCH FOR:",
        "- Anyone saying carry. Recast it as renaming.",
    ]


FLUENCY_PRACTICE_TAIL = [
    "",
    "DO:",
    "- Students rule up and copy the method from the left before they start.",
    "- Circulate while they work. Click each answer only once the class is ready.",
    "",
    "WATCH FOR:",
    "- Answers with no renaming shown. The working is the point, not the answer.",
]


# ======================================================================================
# Session assembly
# ======================================================================================

def session(prs, cfg):
    divider_review(prs, cfg["review_focus"], cfg["review_divider_notes"])
    for builder in cfg["reviews"]:
        builder(prs)

    divider_fluency(prs, "Renaming Across Columns", FLUENCY_NOTE_TIME)
    division_slide(prs, **cfg["fluency_model"])
    division_slide(prs, **cfg["fluency_turn"])
    fluency_practice_slide(prs, **cfg["fluency_practice"])

    needs_launch(prs, cfg["launch_title"], cfg["launch_notes"])
    cfg["launch"](prs)

    section_header(prs, cfg["lesson_label"], cfg["topic"], cfg["header_notes"])
    li_sc_slide(prs, cfg["intention"], cfg["criteria"], cfg["li_notes"])
    vocab_title_slide(prs, cfg["word_a"], cfg["word_b"], cfg["mini_a"], cfg["mini_b"],
                      cfg["vocab_title_notes"])
    cfg["vocab_a"](prs)
    cfg["vocab_b"](prs)

    needs_explore(prs, cfg["explore_title"], practice_link(cfg["session"]),
                  cfg["explore_notes"])
    for builder in cfg["i_do"]:
        builder(prs)

    cfg["hinge_1"](prs)
    cfg["reteach_1"](prs)
    for builder in cfg["we_do"]:
        builder(prs)
    cfg["hinge_2"](prs)
    cfg["reteach_2"](prs)

    you_do_slide(prs, cfg["you_do_title"], cfg["you_do_steps"], cfg["you_do_columns"],
                 cfg["you_do_callout"], cfg["you_do_notes"],
                 worked_draw=cfg["you_do_worked"])
    exit_slide(prs, cfg["exit_prompt"], cfg["exit_questions"], cfg["exit_blanks"],
               cfg["exit_notes"])

    summarise_slide(prs, cfg["topic_short"], cfg["materials"], cfg["instructions"],
                    cfg["summarise_notes"])
    reflect_slide(prs, cfg["reflect_criteria"], cfg["reflect_question"],
                  cfg["reflect_notes"])
    matrix_slide(prs)


def build():
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)

    for cfg in SESSIONS:
        print("Building Session %d..." % cfg["session"])
        session(prs, cfg)

    out_path = finish(prs, OUT_DIR, OUT_NAME, FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)
    copy_resources(OUT_DIR, resource_map())
    return out_path


if __name__ == "__main__":
    build()
