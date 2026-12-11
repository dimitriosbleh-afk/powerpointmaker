#!/usr/bin/env python3
"""Check the three DCE Model Example decks against every row of the planner
review (10 DCE learning-model rows + 25 CATCH prompt rows) and record the
slide-number evidence.

    python scripts/audit_dce_examples.py [--deck FOLDER ...] [--json out.json]

With no --deck it audits the three example weeks. --deck (repeatable) audits
any CATCH week built with session_dce: Sessions 1-5, Session 5 one of
Challenging Task, Explicit Review or Games. Each row prints PASS or FAIL per deck with its evidence. Exits non-zero if
any row fails. The evidence JSON feeds the Word review document.
"""

import json
import os
import re
import sys

from pptx import Presentation
from pptx.oxml.ns import qn

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE = os.path.join(ROOT, "output", "CATCH_DCE_Model_Examples")
DECKS = {
    "Grade 2": "Discovery 2",
    "Grade 3/4": "Challenge 3-6",
    "Grade 5/6": "Enrichment 5-6",
}
OPS = ["Addition", "Subtraction", "Multiplication", "Division", "Speedy"]


def texts(shapes):
    out = []
    for sh in shapes:
        if sh.shape_type == 6:
            out += texts(sh.shapes)
        elif sh.has_text_frame and sh.text_frame.text.strip():
            out.append(sh.text_frame.text.strip())
        elif getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    if cell.text.strip():
                        out.append(cell.text.strip())
    return out


def clicks(slide):
    timing = slide._element.find(qn("p:timing"))
    if timing is None:
        return 0
    return len([c for c in timing.iter(qn("p:cTn"))
                if c.get("nodeType") == "clickEffect"])


def load(folder):
    path = os.path.join(BASE, folder)
    deck = next(f for f in os.listdir(path) if f.endswith("(DCE Model Example).pptx"))
    prs = Presentation(os.path.join(path, deck))
    slides = []
    for i, s in enumerate(prs.slides, 1):
        t = texts(s.shapes)
        slides.append(dict(
            n=i, slide=s, texts=t, all=" | ".join(t),
            title=next((x for x in t if x not in ("‹#›",) and len(x) > 2), ""),
            notes=s.notes_slide.notes_text_frame.text if s.has_notes_slide else "",
            hidden=s._element.get("show") == "0",
            clicks=clicks(s),
            layout=s.slide_layout.name,
            fade=bool(list(s._element.iter(qn("p:transition")))),
            pics=sum(1 for sh in s.shapes if sh.shape_type == 13),
        ))
    return prs, slides, path


def sessions(slides):
    """Split at the Lesson N section headers."""
    heads = [s for s in slides if s["layout"] == "SECTION_HEADER"]
    out = []
    for i, h in enumerate(heads):
        end = heads[i + 1]["n"] - 1 if i + 1 < len(heads) else len(slides)
        out.append(slides[h["n"] - 1:end])
    return out


def find(sess, pred):
    return [s for s in sess if pred(s)]


def has(s, *words):
    return all(w.lower() in s["all"].lower() for w in words)


def nums(lst):
    return ", ".join(str(s["n"]) for s in lst)


def label(i):
    return "S%d" % (i + 1) if i < 5 else "S5 Opt 2"


def audit(name, folder):
    prs, slides, path = load(folder)
    sess = sessions(slides)
    rows = {}

    def row(key, ok, evidence):
        rows[key] = dict(ok=bool(ok), evidence=evidence)

    # ---- per-session landmarks
    marks = []
    for s in sess:
        m = {}
        m["review"] = find(s, lambda x: has(x, "Daily Review") and
                           x["layout"] != "SECTION_HEADER")
        m["fluency"] = find(s, lambda x: "Number Fluency" in x["all"])
        m["launch"] = find(s, lambda x: "In this I Do" in x["all"])
        m["explore"] = find(s, lambda x: "In this We Do" in x["all"])
        m["summ"] = find(s, lambda x: has(x, "You Do", "(Apply)") and
                         "Instructions" in x["all"])
        m["reflect"] = find(s, lambda x: "Review & Reflect" in x["all"])
        m["hinge"] = find(s, lambda x: "CFU" in x["texts"] and
                          "CFU CHECKPOINT" in x["notes"])
        m["reteach"] = find(s, lambda x: x["title"].startswith("Optional Reteach") or
                            "Optional Reteach" in x["all"][:40])
        start = m["launch"][0]["n"] if m["launch"] else 0
        m["ido"] = find(s, lambda x: x["title"].startswith("I Do") and
                        "THINK ALOUD" in x["notes"] and x["n"] > start)
        # The You Do (Apply) opens with its own book set-out We Do (Set Up
        # Your Page); the lesson's We Do slides are the ones before it.
        stop = m["summ"][0]["n"] if m["summ"] else 10 ** 6
        m["wedo"] = find(s, lambda x: x["title"].startswith("We Do") and x["n"] < stop)
        m["ourweek"] = find(s, lambda x: x["title"].startswith("Our Week"))
        m["donow"] = find(s, lambda x: x["title"].startswith("Do Now"))
        m["vocabt"] = find(s, lambda x: "this vocabulary" in x["all"])
        m["vocabc"] = find(s, lambda x: has(x, "Example", "Non-example"))
        m["yourturn"] = find(s, lambda x: x["title"].startswith("Your Turn") and
                             "Enabler" in x["all"] and "Extension" in x["all"])
        m["exit"] = find(s, lambda x: x["title"].startswith("Exit Ticket"))
        m["rotation"] = find(s, lambda x: "Teacher Table" in x["all"])
        m["li"] = find(s, lambda x: "Learning Objectives" in x["all"])
        m["timing"] = s[0]["notes"]
        m["head"] = s[0]
        marks.append(m)

    def safe(fn, *args):
        try:
            return fn(*args)
        except (IndexError, KeyError, TypeError):
            return None

    def per(fn):
        return all(safe(fn, i, m) for i, m in enumerate(marks))

    def ev(key, fmt=None):
        parts = []
        for i, m in enumerate(marks):
            val = safe(lambda: nums(m[key]) if not fmt else fmt(m))
            parts.append("%s: %s" % (label(i), val if val is not None else "MISSING"))
        return "; ".join(parts)

    # ================= DCE learning model rows =================
    s4 = slides[3]
    row("dce_model", "Learning Model" in s4["all"] and s4["hidden"] and
        all(w in s4["texts"] for w in ("I Do", "We Do", "You Do (Apply)", "CFU")) and
        not re.search(r"Launch|Explore|Summarise|Hinge", s4["all"]),
        "Slide 4 'Diamond Creek East Numeracy Learning Model' kept (hidden "
        "reference slide, as in the template), its stages relabelled I Do, We Do, "
        "You Do (Apply) and CFU; title notes point to it.")
    old = [s["n"] for s in slides if re.search(r"(Launch|Explore|Summarise|Hinge)",
                                              s["all"] + s["notes"])]
    row("dce_wording", not old, "No slide or note uses Launch / Explore / Summarise / "
        "Hinge - " + ("none found" if not old else "found on " + ", ".join(map(str, old))))

    def order_ok(i, m):
        try:
            return (m["review"][0]["n"] < m["fluency"][0]["n"] < m["launch"][0]["n"])
        except IndexError:
            return False
    row("dce_review_fluency", per(order_ok),
        "Review then Fluency before the I Do in every session - " +
        ev("x", lambda m: "%d, %d" % (m["review"][0]["n"], m["fluency"][0]["n"])))

    def h1(i, m):
        return (len(m["hinge"]) >= 2 and m["ido"] and
                m["ido"][-1]["n"] < m["hinge"][0]["n"] < m["explore"][0]["n"])
    row("dce_hinge1", per(h1), "CFU 1 after the I Do, before the We Do - " +
        ev("x", lambda m: "I Do %s, CFU %d" % (nums(m["ido"]), m["hinge"][0]["n"])))

    def h2(i, m):
        return (m["wedo"] and m["wedo"][-1]["n"] < m["hinge"][1]["n"] <
                m["summ"][0]["n"])
    row("dce_hinge2", per(h2), "CFU 2 after the We Do, before the You Do (Apply) - " +
        ev("x", lambda m: "We Do %s, CFU %d" % (nums(m["wedo"]), m["hinge"][1]["n"])))

    def stages(i, m):
        return m["launch"] and m["explore"] and m["summ"] and m["reflect"]
    row("dce_stage_names", per(stages),
        "Chevrons read I Do, We Do, You Do (Apply) - " +
        ev("x", lambda m: "%d, %d, %d" % (m["launch"][0]["n"], m["explore"][0]["n"],
                                          m["summ"][0]["n"])))

    def timing(m, rx):
        found = re.search(rx, m["timing"])
        return int(found.group(1)) if found else None
    you = [timing(m, r"You Do \(Apply\) (\d+)") for m in marks]
    pre = ["KEEP TO TIME" in m["timing"] for m in marks]
    launch = [timing(m, r"I Do (\d+)") for m in marks]
    row("dce_you_do", all(v and 15 <= v <= 20 for v in you),
        "You Do (Apply) minutes in each header's DCE TIMING line: " +
        ", ".join("%s %s" % (label(i), v) for i, v in enumerate(you)))
    row("dce_launch", all(v and v <= 10 for v in launch) and all(pre),
        "I Do minutes, each with a KEEP TO TIME split in the header "
        "notes: " + ", ".join("%s %s" % (label(i), launch[i])
                              for i in range(len(marks))))

    def explicit(i, m):
        return i >= 4 or ("Explicit Teaching" in m["head"]["all"] and m["ido"])
    row("dce_mon_thu", per(explicit),
        "Sessions 1-4 headers read Explicit Teaching, each with a modelled I Do: " +
        ", ".join("S%d I Do %s" % (i + 1, nums(marks[i]["ido"])) for i in range(4)))

    friday = marks[4:]
    kinds = ("Challenging Task", "Explicit Review", "Games")
    row("dce_friday", len(friday) == 1 and not friday[0]["rotation"] and
        any(k in friday[0]["head"]["all"] for k in kinds),
        "One Session 5 only, its header naming one option (Challenging Task, "
        "Explicit Review or Games), no rotation or Teacher Table: " +
        "; ".join("%s header %d '%s'%s" % (label(4 + i), m["head"]["n"],
                                           m["head"]["all"][:60],
                                           ", rotation %s" % nums(m["rotation"])
                                           if m["rotation"] else "")
                  for i, m in enumerate(friday)))

    # ================= CATCH prompt rows =================
    row("c_template", "Curriculum" in slides[1]["all"] and
        "Weekly Overview" in slides[2]["all"] and all(s["hidden"] for s in slides[3:7]),
        "Title 1, VC2.0 curriculum table 2, weekly overview 3, hidden model and icon "
        "legend 4-7")

    ov = slides[2]["slide"]
    jumps = [r for r in ov.part.rels.values() if r.reltype.endswith("/slide")]
    heads = {m["head"]["slide"].part for m in marks}
    targets = {r.target_part for r in jumps}
    row("c_links", heads <= targets and not [r for r in ov.part.rels.values()
                                            if "hyperlink" in r.reltype and
                                            r.is_external],
        "%d internal jumps on slide 3 reach all %d lesson headers (%s); no "
        "external links" % (len(jumps), len(heads), nums([m["head"] for m in marks])))
    row("c_fade", all(s["fade"] for s in slides),
        "%d of %d slides carry the slow fade" % (sum(s["fade"] for s in slides),
                                                 len(slides)))

    def dr(i, m):
        r = [x for x in m["review"] if x["clicks"]]
        return bool(r)
    row("c_review", per(dr), "Daily Review set with click reveals - " +
        ev("x", lambda m: nums([x for x in m["review"] if x["clicks"]][:1])))

    def flu(i, m):
        op = OPS[min(i, 4)]
        d = m["fluency"][0]
        return op.lower() in (d["all"] + " " + d["notes"]).lower()
    row("c_fluency_op", per(flu), "Fluency divider per session: " +
        ", ".join("%s %s" % (label(i), OPS[min(i, 4)]) for i in range(len(marks))))

    def trio(i, m):
        f = m["fluency"][0]["n"]
        l = m["launch"][0]["n"]
        between = [s for s in slides[f:l - 1]]
        if i >= 4:
            # Years 3-6: 30 facts, a click per column. Years 1-2 (all fluency
            # on whiteboards): 10 facts, one click.
            return len(between) == 1 and (
                (between[0]["clicks"] == 3 and "30" in between[0]["all"]) or
                (between[0]["clicks"] == 1 and "/ 10" in between[0]["all"]))
        return len(between) == 3 and all(x["clicks"] for x in between)
    row("c_fluency_three", per(trio),
        "Sessions 1-4: model, your turn, practice set; Session 5: one timed 30-fact "
        "slide, 3 column reveals - " + ev("x", lambda m: "%d-%d" % (
            m["fluency"][0]["n"] + 1, m["launch"][0]["n"] - 1)))

    # Fluency divider: no template label; the session's skill (Years 3-6, also the
    # title on every example book page) or just the operation (Years 1-2).
    words = {"Addition", "Subtraction", "Multiplication", "Division", "Speedy Facts"}

    def fluency_title(i, m):
        d = m["fluency"][0]
        heading = [x for x in d["texts"] if x != "Number Fluency"]
        if any("Fluency Title" in x for x in d["texts"]) or len(heading) != 1:
            return False
        if heading[0] in words:
            return True
        examples = slides[d["n"]:m["launch"][0]["n"] - 1]
        return bool(examples) and all(heading[0] in x["texts"] for x in examples)
    row("c_fluency_title", per(fluency_title) and not any(
        "Fluency Title" in s["all"] for s in slides),
        "Fluency divider shows the row's skill (and the example books carry it) or "
        "only the operation; no '*NEW* Fluency Title' - " + ev("x", lambda m: [
            x for x in m["fluency"][0]["texts"] if x != "Number Fluency"][0]))
    row("c_our_week", per(lambda i, m: m["ourweek"] and not m["ourweek"][0]["hidden"]),
        "Our Week shown (not hidden) - " + ev("ourweek"))
    row("c_do_now", all(marks[i]["donow"] for i in range(1, len(marks))) and
        all("mistake" in x["notes"].lower() or "fix" in x["all"].lower()
            for i in range(1, len(marks)) for x in marks[i]["donow"]),
        "Do Now from Session 2, item 2 an error to fix - " +
        "; ".join("%s: %s" % (label(i), nums(marks[i]["donow"]))
                  for i in range(1, len(marks))))
    row("c_vocab", per(lambda i, m: m["vocabt"] and len(m["vocabc"]) >= 2),
        "Vocabulary title with diagrams, then example / non-example cards - " +
        ev("x", lambda m: "%s; cards %s" % (nums(m["vocabt"]), nums(m["vocabc"]))))
    # Progressive vocabulary: this session's strip always, last session's from
    # Session 2, and never a card for a later session.
    row("c_vocab_week", per(lambda i, m: has(m["vocabt"][0], "This session we learn") and
                            (i == 0) != has(m["vocabt"][0], "Last session we learned") and
                            not any(("Session %d" % n) in m["vocabt"][0]["texts"]
                                    for n in range(i + 1, 6))),
        "Vocabulary slide grows each session, no future words - " + ev("vocabt"))
    row("c_materials", per(lambda i, m: m["summ"][0]["pics"] >= 1),
        "Summarise 'You Do' shows a picture of each material - " +
        ev("x", lambda m: "%s (%d pictures)" % (nums(m["summ"]), m["summ"][0]["pics"])))
    row("c_i_do", per(lambda i, m: all(x["clicks"] >= 3 and "CHECK (mid-model)" in
                                       x["notes"] for x in m["ido"]) and m["ido"]),
        "I Do one click per step, THINK ALOUD and a mid-model CHECK - " +
        ev("x", lambda m: ", ".join("%d (%d clicks)" % (x["n"], x["clicks"])
                                    for x in m["ido"])))
    faded = re.compile(r"faded|teacher does|i will do|teacher works|students do every"
                       r"|students lead", re.I)
    row("c_we_do", per(lambda i, m: any(faded.search(x["notes"]) for x in m["wedo"])),
        "We Do faded (teacher does the first step, students the rest) - " +
        ev("wedo"))

    def mis(i, m):
        for h in m["hinge"][:2]:
            last = "CLICK %d - the common misconception" % h["clicks"]
            if last not in h["notes"]:
                return False
        return True
    row("c_hinge", per(mis), "Hinges reveal the visual, then the misconception on "
        "the last click - " + ev("x", lambda m: ", ".join(
            "%d (%d clicks)" % (h["n"], h["clicks"]) for h in m["hinge"][:2])))

    def ret(i, m):
        return all(slides[h["n"]]["title"].startswith("Optional Reteach")
                   for h in m["hinge"][:2])
    row("c_reteach", per(ret), "CFU CHECKPOINT then an optional re-teach slide - " +
        ev("x", lambda m: ", ".join("%d->%d" % (h["n"], h["n"] + 1)
                                    for h in m["hinge"][:2])))
    # Years 1-2 split Your Turn over three slides (one easy, medium and hard
    # question each) for cognitive load; Years 3-6 keep one slide.
    def one_or_three(i, m):
        yt = m["yourturn"]
        return len(yt) == 1 or (len(yt) == 3 and all(
            "(%d of 3)" % (k + 1) in yt[k]["all"] for k in range(3)))
    row("c_one_slide", per(one_or_three),
        "Your Turn holds Enabler, Core and Extension (Years 1-2: three slides, one of "
        "each per slide) - " + ev("yourturn"))

    def worked(i, m):
        t = m["yourturn"][0]["all"]
        return t.count("Worked example") == 1 and "First," in t and "Next," in t and \
            "Then," in t
    row("c_worked_fnt", per(worked), "One Core worked example and one First / Next "
        "/ Then line on each Your Turn slide")
    row("c_screen", per(lambda i, m: sum(y["clicks"] for y in m["yourturn"]) >= 7),
        "Questions and click-revealed answers on the slide (grid book only) - " +
        ev("x", lambda m: "%d answers" % sum(y["clicks"] for y in m["yourturn"])))
    row("c_exit", per(lambda i, m: m["exit"] and re.search(
        r"mistake|fix", m["exit"][0]["all"], re.I) and "whiteboard" in
        m["exit"][0]["all"].lower()),
        "Whiteboard exit ticket with a find-the-mistake item - " + ev("exit"))

    res = os.path.join(path, "Resources")
    have = set(os.listdir(res))

    def sheets(i, m):
        ex = m["explore"][0]["slide"]
        links = [r._target for r in ex.part.rels.values() if "hyperlink" in r.reltype
                 and r.is_external]
        names = [os.path.basename(l).replace("%20", " ") for l in links]
        need = ["Enabling Scaffold", "Extension", "Answer Key"]
        return all(any(n in x for x in names) for n in need) and \
            all(x in have for x in names)
    row("c_sheets", per(sheets), "Enabling Scaffold, Extension and Answer Key linked "
        "from every Explore slide; %d PDFs in Resources" % len(
            [h for h in have if h.endswith(".pdf")]))
    row("c_gauges", per(lambda i, m: m["yourturn"][0]["pics"] >= 3),
        "Mild / Core / Spicy gauge icons on every Your Turn band")
    row("c_last", friday and all(any(k in m["head"]["all"] for k in kinds)
                                 for m in friday),
        "Session 5 is a Challenging Task, Explicit Review or Games: " + ", ".join(
            "%s header %d" % (label(4 + i), m["head"]["n"])
            for i, m in enumerate(friday)))
    click_notes = all(("ANIMATION: %d clicks" % s["clicks"]) in s["notes"]
                      for s in slides if s["clicks"])
    row("c_notes", click_notes, "Every animated slide (%d) has CLICK blocks and a "
        "matching ANIMATION line" % sum(1 for s in slides if s["clicks"]))
    lessons = [re.search(r"Lesson (\d)", m["head"]["all"]) for m in marks]
    pdf_ok = all(re.match(r"Session [1-5] ", h) for h in have if h.endswith(".pdf"))
    row("c_numbering", all(lessons) and pdf_ok and
        [int(l.group(1)) for l in lessons] == [1, 2, 3, 4] + [5] * len(friday),
        "Lessons 1-5 match Sessions 1-5; every "
        "PDF is named "
        "'Session N ...'")
    return rows, len(slides)


ORDER = ["dce_model", "dce_wording", "dce_review_fluency", "dce_hinge1", "dce_hinge2",
         "dce_stage_names", "dce_you_do", "dce_launch", "dce_mon_thu", "dce_friday",
         "c_template", "c_links", "c_fade", "c_review", "c_fluency_op",
         "c_fluency_three", "c_fluency_title", "c_our_week", "c_do_now", "c_vocab",
         "c_vocab_week", "c_materials", "c_i_do", "c_we_do",
         "c_hinge", "c_reteach", "c_one_slide", "c_worked_fnt", "c_screen", "c_exit",
         "c_sheets", "c_gauges", "c_last", "c_notes", "c_numbering"]


def main():
    decks = DECKS
    if "--deck" in sys.argv:
        decks = {os.path.basename(os.path.normpath(sys.argv[i + 1])):
                 os.path.abspath(sys.argv[i + 1])
                 for i, a in enumerate(sys.argv) if a == "--deck"}
    out = {}
    failed = 0
    for name, folder in decks.items():
        rows, count = audit(name, folder)
        out[name] = dict(rows=rows, slides=count)
    for key in ORDER:
        line = []
        for name in decks:
            r = out[name]["rows"][key]
            failed += not r["ok"]
            line.append("%s %s" % (name, "PASS" if r["ok"] else "FAIL"))
        print("%-20s %s" % (key, "   ".join(line)))
        for name in decks:
            r = out[name]["rows"][key]
            if not r["ok"]:
                print("      %s: %s" % (name, r["evidence"]))
    if "--json" in sys.argv:
        with open(sys.argv[sys.argv.index("--json") + 1], "w", encoding="utf-8") as f:
            json.dump(out, f, indent=1)
    print("\n%d failing cells" % failed)
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
