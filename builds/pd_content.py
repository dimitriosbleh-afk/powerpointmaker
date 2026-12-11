"""Per-grade content for the planning-day walkthrough decks."""


def cap(lead, rest):
    return [[(lead + " ", True), (rest, False)]]


V_REVIEW = "Supported application: Revisit and review materials; Vary practice"
V_LAUNCH = "Explicit teaching: Focus the learning; Explicit explanation and modelling"
V_HINGE = "Explicit teaching: Monitor progress  |  Planning: Multi-Tiered System of Supports"
V_EXPLORE = "Explicit teaching: Scaffold practice  |  Enabling learning: Inclusive learning"
V_SUM = "Supported application: Apply learning and build mastery  |  Enabling learning: Inclusive learning"

COMMON_REVIEW = [
    "SAY: Every lesson opens with about 12 minutes of retrieval before anything new.",
    "Daily Review revisits an earlier unit, never this week's new content. Four questions, whiteboards, "
    "one click reveals each answer. Routine: Write it... chin it... show me.",
    "Fluency is a fixed operation each day (Session 1 addition, then subtraction, multiplication, "
    "division, and a timed Speedy Number Facts on Friday). Three slides: I Do model, Your Turn, "
    "then a practice set (questions 1-4 for all, 5-6 for early finishers).",
    "EVIDENCE: DCE model - Review 5 min then Fluency 5 min open every day. VTLM 2.0 Supported "
    "application - revisit and review materials; vary practice.",
]
COMMON_LAUNCH = [
    "SAY: The Launch states the goal, then the teacher models. Students watch and listen; no practice yet.",
    "Order: Launch divider (materials), LI and three success criteria, a short hook, Our Week "
    "(five sessions, today highlighted), one to three vocabulary cards with example and non-example, "
    "then the I Do.",
    "I Do slides build one step per click. Read the THINK ALOUD lines in the notes as you click. "
    "Success criterion 1 is pitched so almost every student can meet it.",
    "EVIDENCE: DCE model - Launch 'I Do' 5-10 min (Session 1: 10 min, with a KEEP TO TIME split in "
    "the header notes). VTLM 2.0 Explicit teaching - focus the learning (clear learning objectives); "
    "explicit explanation and modelling.",
]
COMMON_HINGE = [
    "SAY: A hinge question is the decision point between stages. It takes about two minutes.",
    "Students write A, B, C or D on whiteboards. Scan every board BEFORE clicking. Click 1 circles "
    "the answer, click 2 shows why, click 3 names the common misconception.",
    "The notes give the rule: about 80 percent or more correct, move on. Fewer, teach the Optional "
    "Reteach slide that follows (a different representation), then re-ask. Otherwise skip it.",
    "Hinge 1 comes after the I Do (before Explore); Hinge 2 after the We Do (before Summarise).",
    "EVIDENCE: DCE model - Hinge after Launch and after Explore. VTLM 2.0 Explicit teaching - monitor "
    "progress (formative assessment); Planning - multi-tiered system of supports (reteach for the "
    "students who need it, in class).",
]
COMMON_EXPLORE = [
    "SAY: Explore is the We Do. We share the work, then hand it over.",
    "The Explore divider lists materials and links the session's sheets: Enabling Scaffold, "
    "Extension and Answer Key (plus a Core sheet where the session uses one).",
    "On each We Do slide the teacher does the first step; students do the rest on whiteboards, one "
    "click per step. The second We Do gives students more of the work.",
    "EVIDENCE: DCE model - Explore 'We Do' 20-25 min (Session 1: 20). VTLM 2.0 Explicit teaching - "
    "scaffold practice (worked examples fade); Enabling learning - inclusive learning (the scaffold "
    "changes the form of the task, not only the wording).",
]
COMMON_SUM = [
    "SAY: Summarise is the You Do: students work on their own, then show what they know.",
    "Your Turn has three bands: green Enabler, yellow Core, red Extension. Everyone starts green "
    "and moves on when it is done. First / Next / Then steps sit at the top. Answers are click reveals.",
    "Exit Ticket: two questions on whiteboards, one of them a find-the-mistake. Sort the boards: the "
    "notes say which students the next session's Do Now picks up, and Friday's check-in groups come "
    "from Thursday's exit ticket. No printed exit tickets.",
    "Review and Reflect: students rate themselves against the three success criteria.",
    "EVIDENCE: DCE model - Summarise 'You Do' 15-20 min (Session 1: 18). VTLM 2.0 Supported "
    "application - apply learning and build mastery; Enabling learning - inclusive learning and "
    "student self-regulation (reflect against success criteria).",
]


def stages(d, review, launch, hinge, explore, summ):
    return [
        dict(stage="Review and Fluency", title="Review and Fluency: retrieval before anything new",
             images=review, vtlm=V_REVIEW, notes=COMMON_REVIEW),
        dict(stage="Launch 'I Do'", title="Launch 'I Do': share the goal, then model each step",
             images=launch, vtlm=V_LAUNCH, notes=COMMON_LAUNCH),
        dict(stage="Hinge", title="Hinge questions decide who moves on or is retaught",
             images=hinge, vtlm=V_HINGE, notes=COMMON_HINGE),
        dict(stage="Explore 'We Do'", title="Explore 'We Do': the teacher starts, the class finishes",
             images=explore, vtlm=V_EXPLORE, notes=COMMON_EXPLORE),
        dict(stage="Summarise 'You Do'", title="Summarise 'You Do': three levels, then an exit ticket",
             images=summ, vtlm=V_SUM, notes=COMMON_SUM),
    ]


def friday_notes(game1, game2):
    return [
        "SAY: Friday follows the model's Friday column: challenging task, games, small-group check-ins, "
        "reteach if needed. Your deck has both versions of Session 5. Teach one.",
        "Option 1: Review and Apply. The usual stages, applied to open problems, and the Summarise "
        "becomes a rotation: two rounds of 8 minutes.",
        "Option 2: Games Day. The I Do and We Do teach the games (%s), then the same rotation." % game2,
        "Rotation stations: Your Turn, the game (%s in Option 1), and the Teacher Table. Check-in "
        "group 1 is the students who got Thursday's exit ticket question wrong; the notes name them. "
        "The rotation slide comes before the Your Turn slide so answers stay hidden until both rounds "
        "are done." % game1,
        "Click Option 1 or Option 2 in the Weekly Overview's Session 5 column to jump to either.",
        "EVIDENCE: DCE model Friday - challenging task, games, small group check ins, reteach if needed. "
        "VTLM 2.0 Planning - enact a multi-tiered system of supports (Teacher Table); Supported "
        "application - apply learning and build mastery.",
    ]


GRADES = [
    dict(
        file="Grade 2 Maths - How a CATCH Session Runs.pptx",
        dir="g1", title="Grade 2 Maths: How a CATCH Session Runs",
        session="Week 9, Session 1: Choose the Operation",
        week="Term 4, Week 9 - Four Operations",
        stages=stages(None,
            review=[("s010.jpg", cap("Daily Review:", "4 questions from an earlier unit on whiteboards. Click to reveal each answer.")),
                    ("s012.jpg", cap("Fluency:", "same operation all day. Model 27 + 15 with sticks and dots, then Your Turn."))],
            launch=[("s016.jpg", cap("LI and success criteria", "open every Launch. Criterion 1 is one almost everyone can meet.")),
                    ("s023.jpg", cap("I Do:", "one step per click: read, choose, draw, write, check. Read the think-aloud in the notes."))],
            hinge=[("s024.jpg", cap("Hinge 1:", "A to D on whiteboards. Scan every board before you click.")),
                   ("s025.jpg", cap("Fewer than 80% right?", "Teach the Optional Reteach (act it out), then ask again."))],
            explore=[("s026.jpg", cap("Explore divider:", "materials and the session's sheets: Scaffold, Core Template, Extension, Answer Key.")),
                     ("s027.jpg", cap("We Do:", "you do step 1, students do the rest on boards. Click each step."))],
            summ=[("s032.jpg", cap("Your Turn:", "green Enabler, yellow Core, red Extension. Everyone starts on green.")),
                  ("s033.jpg", cap("Exit Ticket on whiteboards:", "sort the boards. The notes say who the next Do Now picks up."))]),
        rotation="s138.jpg",
        opt1="Market Day problems, then a rotation.",
        opt2="Array Capture, Groups Of and Beat the Teacher.",
        friday_notes=friday_notes("Groups Of", "Array Capture, Groups Of, Beat the Teacher"),
    ),
    dict(
        file="Grade 3-4 Maths - How a CATCH Session Runs.pptx",
        dir="g2", title="Grade 3/4 Maths: How a CATCH Session Runs",
        session="Week 9, Session 1: Chance - How Likely Is It?",
        week="Term 4, Week 9 - Chance and Data",
        stages=stages(None,
            review=[("s010.jpg", cap("Daily Review:", "4 money questions from an earlier unit on whiteboards. Click to reveal each answer.")),
                    ("s012.jpg", cap("Fluency:", "same operation all day. Model 358 + 274 in columns, then Your Turn."))],
            launch=[("s016.jpg", cap("LI and success criteria", "open every Launch. Criterion 1 is one almost everyone can meet.")),
                    ("s022.jpg", cap("I Do:", "build the chance line one click at a time. Read the think-aloud in the notes."))],
            hinge=[("s023.jpg", cap("Hinge 1:", "A to D on whiteboards. Scan every board before you click.")),
                   ("s024.jpg", cap("Fewer than 80% right?", "Teach the Optional Reteach (can it happen?), then ask again."))],
            explore=[("s025.jpg", cap("Explore divider:", "materials and the session's sheets: Scaffold, Core Worksheet, Extension, Answer Key.")),
                     ("s026.jpg", cap("We Do:", "you name spinner Q, students do the rest on boards. Click each step."))],
            summ=[("s031.jpg", cap("Your Turn:", "green Enabler, yellow Core, red Extension. Everyone starts on green.")),
                  ("s032.jpg", cap("Exit Ticket on whiteboards:", "sort the boards. The notes say who the next Do Now picks up."))]),
        rotation="s137.jpg",
        opt1="Fete Day problems, then a rotation.",
        opt2="Lucky Dip, Graph Builder and Fair or Not?",
        friday_notes=friday_notes("Fair or Not?", "Lucky Dip, Graph Builder, Fair or Not?"),
    ),
    dict(
        file="Grade 5-6 Maths - How a CATCH Session Runs.pptx",
        dir="g3", title="Grade 5/6 Maths: How a CATCH Session Runs",
        session="Week 6, Session 1: Fractions as Decimals",
        week="Term 4, Week 6 - Fractions, Decimals and Percentages",
        stages=stages(None,
            review=[("s010.jpg", cap("Daily Review:", "4 coordinate questions from an earlier unit on whiteboards. Click to reveal each answer.")),
                    ("s012.jpg", cap("Fluency:", "same operation all day. Model 4 658 + 2 784 in columns, then Your Turn."))],
            launch=[("s016.jpg", cap("LI and success criteria", "open every Launch. Criterion 1 is one almost everyone can meet.")),
                    ("s022.jpg", cap("I Do:", "one step per click: tenths, hundredths, thousandths, then rename. Read the think-aloud."))],
            hinge=[("s023.jpg", cap("Hinge 1:", "A to D on whiteboards. Scan every board before you click.")),
                   ("s024.jpg", cap("Fewer than 80% right?", "Teach the Optional Reteach (place-value chart), then ask again."))],
            explore=[("s025.jpg", cap("Explore divider:", "materials and the session's sheets: Scaffold, Extension, Answer Key.")),
                     ("s026.jpg", cap("We Do:", "you rename the first fraction, students finish each row on boards."))],
            summ=[("s031.jpg", cap("Your Turn:", "green Enabler, yellow Core, red Extension. Everyone starts on green.")),
                  ("s032.jpg", cap("Exit Ticket on whiteboards:", "sort the boards. The notes say who the next Do Now picks up."))]),
        rotation="s137.jpg",
        opt1="Sale Day problems, then a rotation.",
        opt2="FDP Match, Order Up! and Discount Dash.",
        friday_notes=friday_notes("Order Up!", "FDP Match, Order Up!, Discount Dash"),
    ),
]
