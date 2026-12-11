"""
Session 4 - Market Day Project (Year 3/4, Term 4 Week 4). Replaces the earlier
word-problem review (_va_s4.py, kept for reference) with an open-ended project.

Imagine the class runs a Market Day. Each pair runs one stall with a $200 stock
budget, buying up to 9 packs of each product from a supplier price list; each
table of three pairs aims for $600 profit. Every step of the plan needs one of
the week's three column moves:

    multiply   packs x price (cost); packs x money from one pack (takings)
    add        total cost, total takings, the table total
    subtract   profit = takings - cost; budget left is counted on to $200

Choices differ, so answers differ - the task is open, and every step is checked
with an estimate. The price list gives "money from one pack", so every
multiplication stays 2-digit x 1-digit (Session 3), and anything with zeros in
the top number (200 - 153) is counted on rather than set out.

Core: VC2M4N09 / VC2M3N08 - model practical additive and multiplicative
situations, including financial contexts; VC2M4N06 - written strategies.
Floor: VC2M2N06 - money in whole dollars, choosing the operation; VC2M2N05 /
VC2M2A03 - repeated addition and doubling (the Mild part and the scaffold).
Ceiling: VC2M5N09 - simple financial planning; VC2M5N07 - division with a
remainder interpreted in context; VC2M5N08 - reasonableness.

The Daily Review and Number Fluency are the briefed ones, unchanged from the
earlier Session 4 module.
"""

import os

from pptx.util import Inches
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from _catch_lib import (
    BLACK, BLUE, CHALK, GREEN, ORANGE, RED, ROOT, WHITE, add_shape, capture,
    number_line, textbox, white_slide, notes,
)
import _frac_vis as V
import _va_vis as VA
from _va_vis import mini_set_out, option_row, ring, step_at, word_bar
from _va_common import (
    built, do_now, hinge, organiser, reteach, vocab_card, you_do_extension,
    you_do_parts,
)
import _va_s4 as OLD

MARKET = os.path.join(ROOT, "assets", "catch", "market")


def pic(sl, name, x, y, size):
    return sl.shapes.add_picture(os.path.join(MARKET, "icon_%s.png" % name),
                                 Inches(x), Inches(y), height=Inches(size))


def flat_line(parts):
    """number_line() returns dict(line=[...], jumps=[[...], ...]); flatten it."""
    return [s for part in parts.values() for g in part
            for s in (g if isinstance(g, list) else [g])]


# ======================================================================================
# Do Now - one item is a worked example with an error to fix
# ======================================================================================

def do_now_slide(prs):
    return do_now(
        prs, "Subtract and Multiply",
        [
            {"q": "Fix it: 734 - 358 = 424", "a": "No renames were done. It is 376."},
            {"q": "46 × 3", "a": "138"},
        ],
        [
            "SAY:",
            "- Do Now. One take away and one times from this week.",
            "- Number 1 has a mistake. Find it, then fix it.",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- 3 minutes. Scan boards before each click.",
            "",
            "CLICK 1 - the fix: 376.",
            "CLICK 2 - 138.",
            "",
            "TEACHER NOTES:",
            "Spaced retrieval of Sessions 2 and 3. 424 is the smaller-digit-from-the-",
            "bigger error (4, 2, 4) - the same error as Hinge 2 and the exit ticket.",
            "Skip this slide today if the Daily Review ran long: the project needs",
            "the time.",
        ],
    )


# ======================================================================================
# The price list - shown in the Launch and again before Your Turn
# ======================================================================================

# key, name, what one pack is, unit word, cost, sell price, money from one pack
PRODUCTS = [
    ("cookies", "Cookies", "Pack of 12 cookies", "pack", 18, "$3 each", 36),
    ("lemonade", "Lemonade", "1 bottle makes 24 cups", "bottle", 15, "$2 a cup", 48),
    ("plants", "Plants", "Tray of 15 seedlings", "tray", 45, "$5 each", 75),
    ("badges", "Star Badges", "Kit makes 25 badges", "kit", 35, "$3 each", 75),
    ("bookmarks", "Bookmarks", "Kit makes 30 bookmarks", "kit", 26, "$2 each", 60),
    ("giftbags", "Gift Bags", "Kit makes 10 bags", "kit", 9, "$2 each", 20),
]


def price_list(prs, again=False):
    sl = white_slide(prs, "Market Day Price List", icon_name="gridbook")
    textbox(sl, 0.60, 1.38, 12.20, 0.46,
            ("Copy only the prices of the products you choose into your grid book."
             if again else
             "Keep this on screen. Look at what one pack costs and brings in."),
            size=18, bold=True, color=CHALK)
    for i, (key, name, pack, unit, cost, sell, takings) in enumerate(PRODUCTS):
        x = 0.55 + (i % 3) * 4.13
        y = 1.95 + (i // 3) * 2.22
        V.panel(sl, x, y, 3.95, 2.10, line=CHALK, line_w=1.25)
        pic(sl, key, x + 0.16, y + 0.45, 1.05)
        textbox(sl, x + 1.35, y + 0.08, 2.55, 0.46, name, size=21, bold=True,
                color=CHALK)
        textbox(sl, x + 1.35, y + 0.54, 2.55, 1.10,
                [pack, "Cost: $%d a %s" % (cost, unit), "Sell: %s" % sell],
                size=14, color=BLACK, space_after=2)
        textbox(sl, x + 1.35, y + 1.62, 2.55, 0.40,
                "One %s brings in $%d" % (unit, takings), size=14, bold=True,
                color=GREEN)
    V.rule_banner(sl, 0.55, 6.46, 12.21,
                  "Budget $200 a stall. Up to 9 packs of each. Table goal: $600.",
                  size=20, h=0.54)
    notes(sl, "\n".join([
        "SAY:",
        ("- Here is the price list again. Copy only the products you choose."
         if again else
         "- This is our supplier's price list. It stays on screen - no copying yet."),
        "- Each product comes in packs. You pay for the pack, then sell each item.",
        "- Read one with me: cookies. A pack of 12 costs 18 dollars. We sell each",
        "  cookie for 3 dollars, so one pack brings in 36 dollars.",
        "",
        "DO:",
        ("- Leave this slide up while pairs plan." if again else
         "- 2 minutes. Read two cards together; point at the green line."),
        "",
        "TEACHER NOTES:",
        "The green line (money from one pack) keeps every takings calculation to",
        "2-digit x 1-digit, the Session 3 move. Up to 9 packs of each keeps the",
        "multiplier to one digit. Every pack makes a profit, so any sensible plan",
        "works.",
    ]))
    return sl


# ======================================================================================
# Launch - the Market Day brief
# ======================================================================================

def launch(prs):
    def draw(sl):
        return [
            capture(sl, lambda: [
                V.panel(sl, 0.80, 2.15, 4.20, 2.90, line=RED, line_w=2.0),
                pic(sl, "goal", 1.05, 2.35, 1.25),
                textbox(sl, 2.45, 2.35, 2.45, 1.25, "$600", size=48, bold=True,
                        color=RED, anchor=MSO_ANCHOR.MIDDLE),
                textbox(sl, 1.00, 3.75, 3.85, 1.20,
                        ["Each table's goal:", "three stalls, $600 profit."],
                        size=19, bold=True, color=CHALK),
            ]),
            capture(sl, lambda: [
                V.panel(sl, 5.30, 2.15, 7.25, 2.90),
                pic(sl, "shop", 5.50, 2.35, 0.95),
                textbox(sl, 6.65, 2.25, 5.80, 2.75,
                        ["Each pair runs one stall.",
                         "Spend up to $200 on stock.",
                         "Sell everything you buy.",
                         "Profit = money in - money spent."],
                        size=21, bold=True, color=BLACK, space_after=8),
            ]),
            capture(sl, lambda: [
                textbox(sl, 0.80, 5.25, 3.80, 0.50, "×  cost and takings", size=20,
                        bold=True, color=ORANGE),
                textbox(sl, 4.75, 5.25, 3.80, 0.50, "+  total cost, total takings",
                        size=20, bold=True, color=BLUE),
                textbox(sl, 8.70, 5.25, 3.90, 0.50, "-  profit", size=20,
                        bold=True, color=VA.TEAL),
            ]),
            capture(sl, lambda: V.rule_banner(
                sl, 0.80, 6.05, 11.75,
                "What will your stall sell, and how much profit can you make?",
                size=20, h=0.62)),
        ]

    return built(
        prs, "Market Day!", "materials", draw,
        [
            "SAY:",
            "- Imagine our class runs a Market Day.",
            "- Each pair runs one stall. You can spend up to 200 dollars on stock.",
            "- Each table of three pairs is aiming for 600 dollars profit.",
            "- Profit is the money that comes in, take away the money you spent.",
            "- To plan your stall you need all three column moves from this week.",
            "- Turn and tell: what would you sell, and why?",
            "",
            "DO:",
            "- Cold call two pairs after turn and tell.",
            "",
            "CLICK 1 - the table goal.",
            "CLICK 2 - the stall rules.",
            "CLICK 3 - the three column moves.",
            "CLICK 4 - the big question.",
            "",
            "TEACHER NOTES:",
            "This is a paper project. If your class does run a real Market Day,",
            "follow the school's usual approval for fundraising and selling food,",
            "including the allergy plan (cookies are on the list).",
            "Planning a budget and a profit is VC2M4N09 / VC2M5N09 (financial",
            "contexts and simple financial planning).",
        ],
        prompt="Imagine our class runs a Market Day. Can your table make $600?",
    )


# ======================================================================================
# Vocabulary
# ======================================================================================

def mini_budget(sl, cx, top, cw, ch):
    word_bar(sl, cx - 1.90, top + 0.55, 3.80, 200, 153, 47, h=0.48, size=18,
             a_label="spent", b_label="left", whole_label="budget $200")
    textbox(sl, cx - 2.10, top + 2.05, 4.20, 0.40, "$153 + $47 = $200",
            size=18, bold=True, color=GREEN, align=PP_ALIGN.CENTER)


def mini_profit(sl, cx, top, cw, ch):
    word_bar(sl, cx - 1.90, top + 0.55, 3.80, 360, 153, 207, h=0.48, size=18,
             a_label="cost", b_label="profit", whole_label="takings $360")
    textbox(sl, cx - 2.10, top + 2.05, 4.20, 0.40, "$360 - $153 = $207",
            size=18, bold=True, color=GREEN, align=PP_ALIGN.CENTER)


VOCAB_TITLE_NOTES = [
    "SAY:",
    "- Two money words today. Read them with me.",
    "- Budget. The most money you can spend.",
    "- Profit. The money you keep after paying for your stock.",
    "",
    "DO:",
    "- Choral read each word twice: everyone, together, on three. Keep it brisk.",
    "",
    "TEACHER NOTES:",
    "Takings (money in) is used in the notes and on the slides as well. Both",
    "bars are part-part-whole: the whole is the budget or the takings.",
]


def vocab_budget(prs):
    def example(sl, x, y, w, h):
        word_bar(sl, x + 0.40, y + 0.45, 4.50, 200, 153, 47, h=0.52, size=20,
                 a_label="spent", b_label="left", whole_label="budget $200")
        textbox(sl, x + 0.10, y + 2.08, 5.10, 0.46, "Spend $153. Count on: $47 left.",
                size=19, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.30, 5.10, 1.30,
                ["Budget $200.", "Spend $230?"], size=30, bold=True, color=RED)
        textbox(sl, x + 0.10, y + 1.55, 5.10, 0.80,
                ["$230 is more than $200.", "That is over budget."], size=18,
                color=CHALK)

    return vocab_card(
        prs, "Budget",
        "The most money you are allowed to spend.",
        ["Under budget: you have", "money left over."],
        ["Over budget: you spent", "more than you had."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Budget. Say it with me.",
            "- Our budget is 200 dollars. We can spend up to 200, not more.",
            "- Spend 153 and count on to 200: 47 is left. That is under budget.",
            "- Non-example: spending 230 dollars is over budget. We cannot do it.",
            "",
            "DO:",
            "- Ask: is $199 under budget? Thumbs up or down, voices off. Expect up.",
        ])


def vocab_profit(prs):
    def example(sl, x, y, w, h):
        word_bar(sl, x + 0.40, y + 0.45, 4.50, 360, 153, 207, h=0.52, size=20,
                 a_label="cost", b_label="profit", whole_label="takings $360")
        textbox(sl, x + 0.10, y + 2.08, 5.10, 0.46, "Profit: $360 - $153 = $207",
                size=19, bold=True, color=GREEN)

    def nonexample(sl, x, y, w, h):
        textbox(sl, x + 0.10, y + 0.30, 5.10, 0.70, "Profit = $360?", size=32,
                bold=True, color=RED)
        textbox(sl, x + 0.10, y + 1.15, 5.10, 1.00,
                ["$360 is all the money in.", "$153 of it paid for the stock."],
                size=18, color=CHALK)

    return vocab_card(
        prs, "Profit",
        "The money you keep: takings take away cost.",
        ["Takings $360, cost $153.", "We keep $207."],
        ["The takings are not the", "profit - pay the cost first."],
        example_draw=example, nonexample_draw=nonexample,
        note_lines=[
            "SAY:",
            "- Profit. Say it with me.",
            "- We took 360 dollars. But 153 of it paid for our stock.",
            "- What we keep is 360 take away 153: 207 dollars. That is the profit.",
            "- Non-example: the takings are not the profit. We must pay back the",
            "  cost first.",
            "",
            "DO:",
            "- Ask: takings $50, cost $20. Profit? Write it... chin it... show me.",
            "  Expect $30.",
        ])


# ======================================================================================
# I Do - cost, then takings and profit (the week's moves inside one plan)
# ======================================================================================

def _label(sl, x, y, text, w=2.40):
    return textbox(sl, x, y, w, 0.34, text, size=14, bold=True, color=CHALK,
                   align=PP_ALIGN.CENTER)


def i_do_1(prs):
    def draw(sl):
        return [
            capture(sl, lambda: mini_set_out(
                sl, 1.40, 2.10, ["", "1", "8"], ["", "", "6"], "×", above={1: "4"},
                answer=["1", "0", "8"], scale=0.50)
                + [_label(sl, 0.75, 3.80, "6 packs of cookies")])
            + step_at(sl, 6.65, 2.20, 1, "Cookies: 6 packs × $18 = $108. "
                      "48 ones: rename 4 tens."),
            capture(sl, lambda: mini_set_out(
                sl, 4.20, 2.10, ["", "1", "5"], ["", "", "3"], "×", above={1: "1"},
                answer=["", "4", "5"], scale=0.50)
                + [_label(sl, 3.55, 3.80, "3 bottles of lemonade")])
            + step_at(sl, 6.65, 3.05, 2, "Lemonade: 3 bottles × $15 = $45."),
            capture(sl, lambda: mini_set_out(
                sl, 1.40, 4.25, ["1", "0", "8"], ["", "4", "5"], "+", above={1: "1"},
                answer=["1", "5", "3"], scale=0.50)
                + [_label(sl, 0.75, 5.95, "total cost")])
            + step_at(sl, 6.65, 3.90, 3, "Total cost: $108 + $45 = $153."),
            capture(sl, lambda: flat_line(number_line(
                sl, 3.65, 5.70, 2.35, ["$153", "$160", "$200"],
                jumps=[(0, 1, "+7"), (1, 2, "+40")]))
                + [_label(sl, 3.65, 6.20, "count on: $47 left", w=2.35)])
            + step_at(sl, 6.65, 4.75, 4, "Budget left: count on from $153 to "
                      "$200. 7 + 40 = $47."),
            V.answer_banner(sl, 6.65, 5.80, 6.05, "Cost $153. Under budget!",
                            size=24, h=0.62),
        ]

    return built(
        prs, "I Do: What Will It Cost?", "teacher", draw,
        [
            "SAY:",
            "- Watch me plan a stall. I will sell cookies and lemonade.",
            "- 6 packs of cookies at 18 dollars. 8 times 6 is 48 ones: write 8,",
            "  rename 4 tens. 1 ten times 6 is 6 tens, and 4 more is 10 tens.",
            "  10 tens become 1 hundred: 108.",
            "- 3 bottles of lemonade at 15 dollars: 15 ones, write 5, rename 1 ten.",
            "  3 tens and 1 more is 4 tens: 45.",
            "- Total cost: 108 add 45. 13 ones: write 3, rename 1 ten. 153.",
            "- Budget left: I count on from 153. 7 to 160, then 40 to 200. 47 left.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Which move? Lots of the same pack: multiply. Two costs: add.",
            "- Is 153 under 200? Yes. About 110 + 50 = 160, so 153 makes sense.",
            "",
            "CHECK (mid-model): before click 3 - boards: which move joins the two",
            "costs? Write it... chin it... show me. Expect add.",
            "",
            "CLICK 1 - the cookie cost.",
            "CLICK 2 - the lemonade cost.",
            "CLICK 3 - the total cost.",
            "CLICK 4 - the budget left, counting on.",
            "CLICK 5 - the answer.",
            "",
            "TEACHER NOTES:",
            "Review of Session 3 (renamed tens added after multiplying) and Session 1",
            "(adding). 200 - 153 is counted on, not set out: zeros in the top number",
            "were not taught this week. Two zeros on top (200, 300)? Count on.",
        ],
        prompt="My stall: 6 packs of cookies and 3 bottles of lemonade. Budget $200.",
        prompt_size=20,
    )


def i_do_2(prs):
    def draw(sl):
        return [
            step_at(sl, 6.65, 2.20, 1, "One pack brings in: cookies 12 × $3 = "
                    "$36, lemonade 24 × $2 = $48."),
            capture(sl, lambda: mini_set_out(
                sl, 1.40, 2.10, ["", "3", "6"], ["", "", "6"], "×", above={1: "3"},
                answer=["2", "1", "6"], scale=0.50)
                + [_label(sl, 0.75, 3.80, "6 packs at $36")])
            + step_at(sl, 6.65, 3.05, 2, "Cookie takings: 6 packs × $36 = $216."),
            capture(sl, lambda: mini_set_out(
                sl, 4.20, 2.10, ["", "4", "8"], ["", "", "3"], "×", above={1: "2"},
                answer=["1", "4", "4"], scale=0.50)
                + [_label(sl, 3.55, 3.80, "3 bottles at $48")])
            + step_at(sl, 6.65, 3.90, 3, "Lemonade takings: 3 bottles × $48 = $144."),
            capture(sl, lambda: mini_set_out(
                sl, 1.40, 4.25, ["2", "1", "6"], ["1", "4", "4"], "+", above={1: "1"},
                answer=["3", "6", "0"], scale=0.50)
                + [_label(sl, 0.75, 5.95, "total takings")])
            + step_at(sl, 6.65, 4.75, 4, "Total takings: $216 + $144 = $360."),
            capture(sl, lambda: mini_set_out(
                sl, 4.20, 4.25, ["3", "6", "0"], ["1", "5", "3"], "-",
                above={1: "5", 2: "10"}, strikes=(1,), answer=["2", "0", "7"],
                scale=0.50)
                + [_label(sl, 3.55, 5.95, "profit")])
            + step_at(sl, 6.65, 5.60, 5, "Profit: $360 - $153 = $207. Estimate: "
                      "360 - 150 = 210."),
            V.answer_banner(sl, 6.65, 6.42, 6.05, "Profit: $207", size=24, h=0.56),
        ]

    return built(
        prs, "I Do: Takings and Profit", "teacher", draw,
        [
            "SAY:",
            "- Now what comes in. One pack of cookies is 12 cookies at 3 dollars:",
            "  36 dollars. One bottle of lemonade is 24 cups at 2 dollars: 48.",
            "- Cookies: 6 packs times 36. 6 times 6 is 36 ones: write 6, rename 3",
            "  tens. 3 tens times 6 is 18 tens, and 3 more is 21 tens. 216.",
            "- Lemonade: 3 bottles times 48. 24 ones: write 4, rename 2 tens.",
            "  12 tens and 2 more is 14 tens. 144.",
            "- Total takings: 216 add 144. 10 ones: write 0, rename 1 ten. 360.",
            "- Profit: 360 take away 153. 0 take away 3? Rename 1 ten: 10 take 3",
            "  is 7. 5 take 5 is 0. 3 take 1 is 2. 207 dollars.",
            "",
            "THINK ALOUD - ask yourself out loud:",
            "- Profit is not what comes in. It is what is left after paying.",
            "- Which number goes on top? The takings, 360. Check: 207 + 153 = 360.",
            "",
            "CHECK (mid-model): before click 5 - boards: which move finds the profit?",
            "Write it... chin it... show me. Expect take away.",
            "",
            "CLICK 1 - money from one pack.",
            "CLICK 2 - cookie takings.",
            "CLICK 3 - lemonade takings.",
            "CLICK 4 - total takings.",
            "CLICK 5 - profit and the estimate.",
            "CLICK 6 - the answer.",
            "",
            "TEACHER NOTES:",
            "Money from one pack keeps every takings calculation to 2-digit x 1-digit",
            "(Session 3). This plan uses x, + and - with renaming (Sessions 1-3).",
        ],
        prompt="Same stall. What comes in, and what do we keep?",
    )


# ======================================================================================
# Hinge 1 and re-teach
# ======================================================================================

def hinge_1(prs):
    options = [("A", "$284 + $167"), ("B", "$284 - $167"), ("C", "$167 - $284"),
               ("D", "$284 × $167")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=22)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40,
                                      "B - $284 - $167 = $117", size=24, h=0.62)),
            capture(sl, lambda: word_bar(sl, 7.70, 3.80, 4.70, 284, 167, 117,
                                         hide="b", a_label="cost", b_label="profit",
                                         whole_label="takings", size=17, h=0.40)
                    + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                               ["Takings are the whole. The cost is one part.",
                                "Whole take away part = profit."],
                               size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Which finds the profit?",
        "Takings were $284. The stock cost $167. Show me A, B, C or D.",
        draw,
        "Adding because profit sounds like more money",
        "Students who choose A think profit means extra, so they add. But the $284 "
        "already includes the $167 we spent. Profit is what is left after paying "
        "the cost back: takings take away cost. C puts the smaller number first.",
        [
            "SAY:",
            "- Takings were 284 dollars. The stock cost 167. Which finds the profit?",
            "- Think about the bar: what is the whole?",
            "- Write the letter. Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Cs.",
            "",
            "CLICK 1 - the correct number sentence.",
            "CLICK 2 - the bar: takings are the whole.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move on to the next I Do.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 1. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Use the",
            "stem: I know it is take away because ... Then: Do you agree?",
        ],
    )


def reteach_1(prs):
    def draw(sl):
        word_bar(sl, 1.00, 2.70, 5.40, 20, 8, 12, hide="b", a_label="cost",
                 b_label="profit", whole_label="Takings: $20", size=24, h=0.62)
        pic(sl, "coins", 7.10, 2.40, 1.20)
        textbox(sl, 8.50, 2.40, 4.00, 1.40,
                ["We took $20.", "We spent $8 on lemons."], size=22, bold=True,
                color=CHALK, space_after=6)
        textbox(sl, 1.00, 4.45, 11.40, 1.30,
                ["Pay back the $8 first. What is left is ours.",
                 "$20 - $8 = $12 profit."],
                size=22, color=BLACK, space_after=8)
        V.answer_banner(sl, 1.00, 6.05, 11.40, "Profit = takings take away cost",
                        size=26, h=0.66)

    return reteach(
        prs, "Profit Is What We Keep",
        "A lemonade stall took $20. The lemons cost $8.",
        draw,
        [
            "SAY:",
            "- We took 20 dollars. But 8 dollars paid for the lemons.",
            "- Give the 8 back. What is left is ours: 12 dollars. That is profit.",
            "",
            "DO:",
            "- Act it out with 20 play-money dollars: hand 8 back to the 'shop'.",
            "- Try next: took $30, cost $11. Expect $19.",
        ],
    )


# ======================================================================================
# We Do - the plant stall, faded to the profit step
# ======================================================================================

def we_do(prs):
    pitch = 0.72

    def chip(n, text):
        return step_at(sl_ref[0], 6.65, 2.20 + (n - 1) * pitch, n, text)

    sl_ref = [None]

    def draw(sl):
        sl_ref[0] = sl
        return [
            capture(sl, lambda: mini_set_out(
                sl, 1.40, 2.10, ["", "4", "5"], ["", "", "4"], "×", above={1: "2"},
                answer=["1", "8", "0"], scale=0.50)
                + [pic(sl, "plants", 4.30, 2.30, 1.20),
                   _label(sl, 0.75, 3.80, "4 trays at $45")])
            + chip(1, "I do the cost: 4 trays × $45 = $180. Under $200."),
            chip(2, "Boards: what does one tray bring in? 15 seedlings at $5."),
            capture(sl, lambda: [textbox(sl, 1.00, 4.20, 5.40, 0.50,
                                         "15 × $5 = $75 a tray", size=24, bold=True,
                                         color=GREEN)])
            + chip(3, "15 × $5 = $75 a tray."),
            chip(4, "Boards: takings for 4 trays. 4 × $75."),
            capture(sl, lambda: [textbox(sl, 1.00, 4.75, 5.40, 0.50,
                                         "4 × $75 = $300 takings", size=24,
                                         bold=True, color=GREEN)])
            + chip(5, "4 × $75 = $300 takings."),
            chip(6, "Boards: profit. 300 has two zeros, so count on from $180."),
            capture(sl, lambda: flat_line(number_line(
                sl, 1.40, 6.40, 4.40, ["$180", "$200", "$300"],
                jumps=[(0, 1, "+20"), (1, 2, "+100")]))
                + V.answer_banner(sl, 6.65, 6.55, 6.05, "Profit: $20 + $100 = $120",
                                  size=22, h=0.52)),
        ]

    return built(
        prs, "We Do: The Plant Stall", "turntalk", draw,
        [
            "SAY:",
            "- Let's plan the plant stall together: 4 trays of seedlings.",
            "- I will do the cost. 5 times 4 is 20 ones: write 0, rename 2 tens.",
            "  4 times 4 is 16 tens, and 2 more is 18. 180 dollars. Under 200.",
            "- Your turn: what does one tray bring in? 15 seedlings at 5 dollars.",
            "  Write it... chin it... show me.",
            "- Now the takings for 4 trays: 4 times 75. Write it... chin it...",
            "  show me.",
            "- Now the profit. 300 has two zeros, so count on from 180.",
            "  Write it... chin it... show me.",
            "",
            "DO:",
            "- Cold call after the profit: How do you know it is 120? Then: Do you",
            "  agree? Add one thing.",
            "",
            "STEM for the cold call: I know it is ... because ...",
            "",
            "CLICK 1 - the cost, done by the teacher.",
            "CLICK 2 - students find what one tray brings in.",
            "CLICK 3 - $75 a tray.",
            "CLICK 4 - students find the takings.",
            "CLICK 5 - $300 takings.",
            "CLICK 6 - students find the profit by counting on.",
            "CLICK 7 - the count-on and the profit.",
            "",
            "TEACHER NOTES:",
            "Faded worked example: the teacher does the first move, students do the",
            "rest, ending with the session's key move - profit. 4 x 75: 20 ones, write",
            "0, rename 2 tens; 28 tens and 2 more is 30 tens: 300.",
        ],
        prompt="Plant stall: 4 trays of 15 seedlings. A tray costs $45. Sell each "
               "seedling for $5.",
        prompt_size=19,
    )


# ======================================================================================
# Hinge 2 and re-teach
# ======================================================================================

def hinge_2(prs):
    options = [("A", "$244"), ("B", "$156"), ("C", "$528"), ("D", "$166")]

    def draw(sl):
        centres = option_row(sl, options, y=2.20, h=1.00, size=32)
        return [
            capture(sl, lambda: [ring(sl, centres[1][0], centres[1][1], 3.00, 1.22)]
                    + V.answer_banner(sl, 0.80, 3.50, 6.40, "B - $342 - $186 = $156",
                                      size=24, h=0.62)),
            capture(sl, lambda: mini_set_out(
                sl, 9.30, 3.40, ["3", "4", "2"], ["1", "8", "6"], "-",
                above={2: "12", 1: "13", 0: "2"}, strikes=(0, 1),
                answer=["1", "5", "6"], scale=0.55)
                + [textbox(sl, 0.80, 4.30, 6.40, 0.90,
                           ["12 - 6 = 6.  13 - 8 = 5.  2 - 1 = 1.",
                            "Check: 156 + 186 = 342."],
                           size=18, bold=True, color=CHALK)]),
        ]

    return hinge(
        prs, "Takings $342. Cost $186. Profit?",
        "Set it out in columns. Show me A, B, C or D on your whiteboard.",
        draw,
        "Taking the smaller digit from the bigger",
        "Students who choose A do 6 - 2, 8 - 4 and 3 - 1 because the bigger digit "
        "feels like it should go first. But we take the cost away from the takings, "
        "so 2 - 6 needs a rename. D renames but forgets the 4 tens became 3. C adds.",
        [
            "SAY:",
            "- Takings 342 dollars, cost 186. What is the profit?",
            "- Set it out in columns. How many renames?",
            "- Write it... chin it... show me.",
            "",
            "DO:",
            "- Scan every board before you click. Count the As and the Ds.",
            "",
            "CLICK 1 - the correct answer.",
            "CLICK 2 - the set-out, with both renames and the check.",
            "",
            "CFU CHECKPOINT:",
            "About 80 percent or more correct - move to Your Turn.",
            "Fewer than that - teach the re-teach slide next.",
            "",
            "SC CHECK: That was success criterion 2. Thumbs up, sideways or down.",
            "COLD CALL: ask a non-volunteer who chose B: How do you know? Then the",
            "class: Do you agree? Add one thing.",
        ],
    )


def reteach_2(prs):
    def draw(sl):
        VA.mab(sl, 0.95, 2.45, 0, 6, 4, label="$64: 6 tens, 4 ones")
        arrow = add_shape(sl, MSO_SHAPE.RIGHT_ARROW, 3.30, 2.85, 1.00, 0.34)
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = RED
        arrow.line.fill.background()
        textbox(sl, 2.85, 2.38, 1.90, 0.36, "rename 1 ten", size=15, bold=True,
                color=RED, align=PP_ALIGN.CENTER)
        VA.mab(sl, 4.60, 2.45, 0, 5, 14, label="5 tens, 14 ones")
        mini_set_out(sl, 9.30, 2.15, ["", "6", "4"], ["", "2", "8"], "-",
                     above={1: "5", 2: "14"}, strikes=(1,), answer=["", "3", "6"],
                     scale=0.62)
        textbox(sl, 0.95, 4.25, 7.80, 1.60,
                ["Takings $64, cost $28. 4 ones take away 8? Not enough.",
                 "Rename 1 ten: 5 tens and 14 ones. Still 64.",
                 "14 - 8 = 6 ones.  5 - 2 = 3 tens."],
                size=21, color=BLACK, space_after=8)
        V.answer_banner(sl, 0.95, 6.05, 11.40, "$64 - $28 = $36 profit", size=26,
                        h=0.66)

    return reteach(
        prs, "Take Away the Cost",
        "Use blocks. When there are not enough ones, rename 1 ten as 10 ones.",
        draw,
        [
            "SAY:",
            "- Takings 64 dollars, cost 28. Profit is 64 take away 28.",
            "- 4 ones take away 8? Not enough. Swap 1 ten for 10 ones: 14 ones.",
            "- 14 take away 8 is 6. 5 tens take away 2 tens is 3 tens. 36 dollars.",
            "",
            "DO:",
            "- Every student builds 64 with MAB and makes the swap.",
            "- Try next on boards: $73 - $46. Expect $27.",
        ],
    )


# ======================================================================================
# Your Turn - the project, two slides, plus the table report
# ======================================================================================

def _ex_lines(lines):
    def draw(sl, x, y, w, h):
        textbox(sl, x, y + 0.02, w, h, lines, size=12, bold=True, color=CHALK,
                space_after=1)
    return draw


def _ex_profit(sl, x, y, w, h):
    mini_set_out(sl, x + 0.26, y - 0.04, ["3", "6", "0"], ["1", "5", "3"], "-",
                 above={1: "5", 2: "10"}, strikes=(1,), answer=["2", "0", "7"],
                 scale=0.27)
    textbox(sl, x + 1.25, y + 0.02, w - 1.25, h,
            ["Cookies 6 × $36 = $216", "Lemonade 3 × $48 = $144",
             "Takings $360", "Profit $207"], size=12, bold=True, color=CHALK,
            space_after=1)


PART = {"ex_h": 1.30, "q_size": 14, "a_size": 15, "a_dy": 0.46}

YOU_DO_PARTS = [
    dict(PART, tier="mild", label="Part 1",
         steps=["First, packs × price = cost.", "Next, find how many to sell.",
                "Then, profit = takings - cost."],
         worked=_ex_lines(["Gift bags: 2 kits × $9 = $18 cost.",
                           "2 × 10 = 20 bags to sell.",
                           "20 × $2 = $40 takings.",
                           "Profit: $40 - $18 = $22."]),
         questions=[("Lemonade: 2 bottles at $15 each. Cost?", "2 × $15 = $30"),
                    ("A bottle makes 24 cups. How many cups from 2 bottles?",
                     "2 × 24 = 48 cups"),
                    ("Sell 48 cups at $2. Takings? Profit?",
                     "$96.  Profit: $96 - $30 = $66")]),
    dict(PART, tier="warm", label="Part 2",
         steps=["First, choose 2 products.", "Next, packs × price for each.",
                "Then, add. Count on to $200."],
         worked=_ex_lines(["Cookies: 6 × $18 = $108",
                           "Lemonade: 3 × $15 = $45",
                           "Total: $108 + $45 = $153",
                           "Count on to $200: $47 left"]),
         questions=[("Product 1: how many packs (up to 9)? Cost?",
                     "Like: 4 badge kits, 4 × $35 = $140"),
                    ("Product 2: how many packs? Cost?",
                     "Like: 3 lemonade, 3 × $15 = $45"),
                    ("Total cost? Count on: how much is left?",
                     "Like: $185 total, $15 left")]),
    dict(PART, tier="warm", label="Part 3",
         steps=["First, money from one pack.", "Next, packs × that money. Add.",
                "Then, profit. Estimate it."],
         worked=_ex_profit,
         questions=[("Product 1 takings: packs × money from one pack?",
                     "Like: 4 × $75 = $300"),
                    ("Product 2 takings? Total takings?",
                     "Like: 3 × $48 = $144. Total $444"),
                    ("Profit = takings - cost. Estimate it.",
                     "Like: $444 - $185 = $259 (est. 250)")]),
]


def you_do_1(prs):
    price_list(prs, again=True)
    return you_do_parts(
        prs, "Your Turn (1 of 2): Plan Your Stall", YOU_DO_PARTS,
        top_line="Mild: start at Part 1. Core: start at Part 2. Plan in your grid book.",
        note_lines=[
            "SAY:",
            "- Your turn. With your partner, plan your stall in your grid book.",
            "- Part 1 is a lemonade stall to warm up - start there if you are Mild.",
            "  Core pairs start at Part 2: your own costs. Part 3 is your takings",
            "  and profit.",
            "- You choose the products, so your numbers will be different from",
            "  everyone else's. Every step still uses this week's column moves.",
            "- Two zeros on top, like 200 or 300? Count on, like we did.",
            "",
            "DO:",
            "- 17 minutes across both Your Turn slides. Circulate: start with the",
            "  pairs who chose A in either hinge.",
            "- Mild pairs use the Enabling Scaffold: the lemonade stall, then a",
            "  small stall of their own.",
            "- The Market Day Planner sheet has these questions with columns drawn -",
            "  print it if your class needs paper.",
            "- Feedback names the step: You multiplied packs by the price - that",
            "  is why your cost is right.",
            "",
            "TEACHER NOTES:",
            "Part 1 has fixed answers: (a) $30  (b) 48 cups  (c) $96, profit $66.",
            "Parts 2 and 3 are open. The answers revealed are one example plan",
            "(4 badge kits and 3 lemonade bottles): (i) $444 - $185 = $259, estimate",
            "440 - 190 = 250. Check each pair's plan step by step:",
            "- cost = packs x price; up to 9 packs; total under $200",
            "- takings = packs x money from one pack (green line on the price list)",
            "- profit = takings - cost, close to their estimate",
            "",
            "CLICK 1 to 9 - the answers, one at a time, (a) to (i).",
            "",
            "WATCH FOR:",
            "- Over budget: the total cost is more than $200. Ask: what could you",
            "  buy less of?",
            "- Profit bigger than the takings: they added instead of taking away.",
        ],
    )


def _ex_extension(sl, x, y, w, h):
    pic(sl, "lemonade", x + 0.05, y + 0.05, 0.55)
    pic(sl, "badges", x + 0.05, y + 0.72, 0.55)
    textbox(sl, x + 0.72, y + 0.02, w - 0.72, 1.40,
            ["Lemonade: $48 - $15 = $33 a bottle.",
             "Badges: $75 - $35 = $40 a kit.",
             "Per dollar, lemonade wins: $33 for $15."],
            size=14, bold=True, color=CHALK, space_after=4)
    textbox(sl, x, y + 1.50, w, 1.30,
            ["How many bottles with $50?",
             "$15 × 3 = $45. $15 × 4 = $60 - too much.",
             "So 3 bottles, and $5 is left over."],
            size=14, bold=True, color=GREEN, space_after=4)


def you_do_2(prs):
    sl = you_do_extension(
        prs, "Your Turn (2 of 2): Extension",
        ["First, find the profit for one pack.",
         "Next, compare, or share your money.",
         "Then, say what the leftover means."],
        _ex_extension,
        [
            ("You have $75 left. Gift bag kits cost $9. How many kits can you buy? "
             "How much money is left?",
             "75 ÷ 9 = 8 r 3. 8 kits, $3 left."),
            ("You have $90. Buy 5 packs of cookies or 2 trays of plants. Which "
             "makes more profit?",
             "Cookies: $90 profit. Plants: $60. Cookies."),
            ("Plan $200 (up to 9 packs each) for the most profit you can. Why does "
             "it beat one other plan?",
             "Best: 9 lemonade, 2 bookmark, 1 gift kit: $376 profit"),
        ],
        [
            "SAY:",
            "- Move here when Parts 1 to 3 are done.",
            "- Smart sellers plan which pack earns the most for each dollar. The",
            "  worked example finds the profit on one pack, then shares money into",
            "  packs.",
            "- When money is left over, say what it means: you cannot buy part of",
            "  a kit.",
            "",
            "DO:",
            "- Print the Extension sheet for students who want these problems on paper.",
            "",
            "TEACHER NOTES:",
            "Extension answers: (j) 8 kits, $3 left (9 x 8 = 72). (k) cookies: 5 x $36",
            "= $180 takings, $90 profit; plants: 2 x $75 = $150, $60 profit.",
            "(l) open. Lemonade earns the most per dollar ($33 for $15), so the best",
            "plan buys 9 bottles ($135, $297 profit), 2 bookmark kits ($52, $68) and",
            "1 gift bag kit ($9, $11): $196 cost, $376 profit - the most possible.",
            "Accept any plan under $200 with a reason.",
            "Level 5 descriptors VC2M5N09 (simple financial planning), VC2M5N07",
            "(remainder in context) and VC2M5N08 (estimate to check).",
            "",
            "CLICK 1 to 3 - the answers, one at a time.",
            "",
            "WATCH FOR:",
            "- In (k), students who compare the takings, not the profit. Ask: what",
            "  do we keep?",
        ],
        blurb="Level 5: plan smart",
        worked_heading="Worked example - which pack earns more?",
    )
    table_report(prs)
    return sl


def table_report(prs):
    sl = white_slide(prs, "Table Report: Did Our Table Make $600?",
                     icon_name="whiteboard")
    textbox(sl, 0.60, 1.38, 12.20, 0.46,
            "Each table adds its three stall profits on one whiteboard.",
            size=18, bold=True, color=CHALK)
    V.panel(sl, 0.60, 1.95, 6.90, 4.95)
    textbox(sl, 0.80, 2.05, 3.40, 0.42, "Stall", size=20, bold=True, color=BLUE)
    textbox(sl, 4.60, 2.05, 2.70, 0.42, "Profit", size=20, bold=True, color=BLUE)
    for i, name in enumerate(["Pair 1", "Pair 2", "Pair 3"]):
        y = 2.75 + i * 0.85
        textbox(sl, 0.80, y, 1.20, 0.50, name, size=18, bold=True, color=CHALK)
        line = sl.shapes.add_connector(1, Inches(2.00), Inches(y + 0.46),
                                       Inches(4.30), Inches(y + 0.46))
        line.line.color.rgb = CHALK
        textbox(sl, 4.55, y, 0.40, 0.50, "$", size=20, bold=True, color=CHALK)
        line = sl.shapes.add_connector(1, Inches(4.95), Inches(y + 0.46),
                                       Inches(7.25), Inches(y + 0.46))
        line.line.color.rgb = CHALK
    V.rule_banner(sl, 0.80, 5.45, 6.50, "Table total: $ ________", size=22, h=0.62,
                  colour=GREEN)
    textbox(sl, 0.80, 6.20, 6.50, 0.50, "Add two profits, then add the third.",
            size=17, color=CHALK)

    V.panel(sl, 7.80, 1.95, 4.95, 2.35, line=RED, line_w=2.0)
    pic(sl, "goal", 8.00, 2.15, 1.15)
    textbox(sl, 9.30, 2.10, 3.30, 0.80, "Goal: $600", size=30, bold=True, color=RED,
            anchor=MSO_ANCHOR.MIDDLE)
    textbox(sl, 9.30, 2.95, 3.30, 1.25, ["Did your table", "make it? By how much?"],
            size=17, bold=True, color=CHALK, space_after=4)
    textbox(sl, 7.80, 4.45, 4.95, 1.60,
            ["Compare with $600: take away, or count on.",
             "Share: We chose ___ because ___."],
            size=17, color=BLACK, space_after=8)
    VA.routine_strip(sl, 7.80, 6.30, 4.95, h=0.50, size=13)
    notes(sl, "\n".join([
        "SAY:",
        "- Table report. On one whiteboard, write your table's three profits.",
        "- Add two of them in columns, then add the third. Is it 600 or more?",
        "- Then share one choice. Use the stem: We chose ... because ...",
        "",
        "DO:",
        "- 4 minutes. Circulate and check the column adding.",
        "- Hands down: on three, every table holds up its board. Count the tables",
        "  that made $600 and note the biggest total.",
        "",
        "TEACHER NOTES:",
        "Mild pairs bring their own-stall profit (Enabling Scaffold, part d).",
        "Three profits of about $150 to $260 total $450 to $780, so many tables",
        "reach $600; a table with a Mild pair may not. Falling short is fine -",
        "count on from the total to 600 to see by how much.",
    ]))
    return sl


# ======================================================================================
# Config
# ======================================================================================

SESSION_4 = dict(
    session=4,
    lesson_label="Lesson 4",
    topic="Number: Market Day Project",
    header_notes=[
        "SAY:",
        "- This week we added, subtracted and multiplied in columns.",
        "- Today we use all three to plan a Market Day stall.",
        "",
        "TEACHER NOTES:",
        "Term 4 Week 4, Session 4 of 4: review and application as an open-ended",
        "project. No new method. The I Do and hinges revisit renaming in x and -,",
        "the moves that wobble most, inside the stall context.",
        "TIMING (about 60 min): Daily Review 4 (skip the Do Now today), Fluency 6",
        "(practice Q1-4 only), Launch and price list 4, LI and vocab 3, two I Dos",
        "8, Hinge 1 2, We Do 5, Hinge 2 2, Your Turn 17, Table Report 4, Exit 3,",
        "Reflect 2.",
        "",
        "DECISION POINTS: Hinge 1 (choosing the operation), Hinge 2 (profit with",
        "two renames), Exit Ticket.",
    ],
    review_focus="Odd and Even Numbers",
    review_divider_notes=[
        "SAY:",
        "- Daily Review first. Place value: odd and even.",
        "- Whiteboards out.",
        "",
        "TEACHER NOTES:",
        "About 4 minutes. Skip the Do Now today unless you are ahead - the project",
        "needs the time.",
    ],
    reviews=[OLD.daily_review, do_now_slide],
    fluency_focus=OLD.FLUENCY_FOCUS,
    fluency_model=OLD.FLUENCY_MODEL,
    fluency_turn=OLD.FLUENCY_TURN,
    fluency_practice=OLD.FLUENCY_PRACTICE,
    launch_title="Prior Knowledge: Market Day",
    launch_materials="Grid books, whiteboards; play money optional",
    launch_notes=[
        "SAY:",
        "- For the Launch you need your partner and your grid book.",
        "",
        "DO:",
        "- Seat pairs in tables of three pairs - each table is a team.",
    ],
    launch=lambda prs: (launch(prs), price_list(prs), organiser(prs, 4)),
    intention="We are learning to use adding, taking away and multiplying in "
              "columns to plan a market stall.",
    criteria=["choose add, take away or times for each step of my plan.",
              "work out cost, takings and profit in columns.",
              "check my plan with estimates and explain my choices."],
    li_notes=[
        "SAY:",
        "- Read the learning intention with me.",
        "- Why it matters: real plans need the right move at each step, and",
        "  money has to add up.",
        "- Now the success criteria. Read each I can statement with me.",
        "",
        "DO:",
        "- Choral read all three: everyone, together, on three.",
        "- Turn and tell: which one looks trickiest, and why? Cold call two",
        "  pairs. We come back to these at each hinge and at the end.",
        "",
        "TEACHER NOTES:",
        "The first criterion is Level 2 (choosing the operation in a money",
        "context, VC2M2N06), so it is in reach for everyone.",
    ],
    word_a="Budget",
    word_b="Profit",
    mini_a=mini_budget,
    mini_b=mini_profit,
    vocab_title_notes=VOCAB_TITLE_NOTES,
    vocab_a=vocab_budget,
    vocab_b=vocab_profit,
    explore_title="Market Day Project",
    explore_label="Market Day Planner",
    explore_notes=[
        "SAY:",
        "- For the Explore you need your whiteboard, your grid book and your",
        "  partner.",
        "",
        "DO:",
        "- The Market Day Planner sheet has the price list and the Your Turn",
        "  questions with the columns drawn. Print it only if your class needs",
        "  paper. Click the link to open it.",
        "- Print the Enabling Scaffold for Mild pairs: the lemonade stall set out,",
        "  then a small stall of their own.",
    ],
    i_do=[i_do_1],
    hinge_1=hinge_1,
    reteach_1=reteach_1,
    we_do=[i_do_2, we_do],
    hinge_2=hinge_2,
    reteach_2=reteach_2,
    you_do_1=you_do_1,
    you_do_2=you_do_2,
    exit_prompt="Answer both on your whiteboard. Show your number sentences.",
    exit_questions=("Badge stall: 3 kits at $35. They sell all 75 badges at $3. "
                    "Profit?",
                    "Mia's plan: cost $164, takings $250, profit $114. Check it."),
    exit_blanks=["Answer: ____", "I know because ____"],
    exit_size=20,
    exit_notes=[
        "SAY:",
        "- Last task, on your whiteboard.",
        "- Question 1 has three steps. Question 2: check Mia's plan.",
        "- Hold your board up and show me before you go.",
        "",
        "DO:",
        "- 3 minutes, silent and independent. Scan the boards.",
        "",
        "TEACHER NOTES:",
        "Answers: 3 x 35 = 105 cost, 75 x 3 = 225 takings, profit 120 dollars.",
        "Mia is wrong: 250 - 164 = 86 (count on from 164). She took the smaller",
        "digit from the bigger.",
        "",
        "WATCH FOR:",
        "- Question 1 stopped at 225: the takings, not the profit.",
        "",
        "SORT THE BOARDS for next week's Do Now and problem-solving warm-ups:",
        "- Both right: two-step and open problems.",
        "- Question 1 right only: subtraction with renaming.",
        "- Question 2 right only: the cost, takings, profit chain.",
        "- Neither: re-teach cost, takings and profit with play money first.",
    ],
    reflect_criteria=["I can choose add, take away or times.",
                      "I can work out cost, takings and profit in columns.",
                      "I can check my plan with an estimate."],
    reflect_question="Turn and talk: which column move did your plan use most? "
                     "What would you change next time?",
    reflect_notes=[
        "SAY:",
        "- Thumbs up, sideways or down for each goal.",
        "- Turn and tell your partner: which column move did your plan use most?",
        "  What would you change to make more profit next time?",
        "",
        "DO:",
        "- Read each goal, pause, scan the thumbs.",
        "- Cold call three partners. Note the trickiest move for next week's",
        "  daily review.",
        "",
        "TEACHER NOTES:",
        "The week's reflection (VTLM 2.0 planning, monitoring and evaluating).",
    ],
)
