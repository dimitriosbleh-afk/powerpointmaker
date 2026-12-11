"""CATCH Number Fluency tracker - what each class has been taught from the scope and sequence.

The scope and sequence (the appendix of IMPORTANT/CATCH MATH LESSON PROMPT.md, generated from
builds/_fluency_ss<level>_data.py) is a QUEUE per session number, not a calendar. A class
always takes the next row it has not been taught, so a short week or a teacher override
never skips content: the row simply waits for the next week that has that session.

The log lives in IMPORTANT/CATCH Fluency Tracker.json and is kept for as long as the prompt
is used, across classes, teachers and years. Use class codes, never student names.

    python scripts/fluency_tracker.py next   --class "2027 Y34 34A" --level 34 --term 1 --week 3 [--sessions 1,2,3,5]
    python scripts/fluency_tracker.py record --class "2027 Y34 34A" --level 34 --term 1 --week 3 --session 1 --status taught
    python scripts/fluency_tracker.py record ... --session 4 --status override --suggestion "PLC: bridging to 10"
    python scripts/fluency_tracker.py record ... --session 4 --status not_held
    python scripts/fluency_tracker.py status --class "2027 Y34 34A"
    python scripts/fluency_tracker.py report            # writes IMPORTANT/CATCH Fluency Tracker Report.md

Statuses: taught (the scope-and-sequence row was delivered, the queue moves on);
override (a teacher suggestion was taught instead, the row stays next); not_held (the
week had no such session, the row stays next).
"""

import argparse
import datetime
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "builds"))
from _fluency_ss_common import LEVEL_MODULES, OPERATIONS, load, rows  # noqa: E402
from _fluency_vis import describe as describe_picture  # noqa: E402

# CATCH_FLUENCY_TRACKER points the log somewhere else (tests); the report sits beside it.
LOG = os.environ.get("CATCH_FLUENCY_TRACKER",
                     os.path.join(ROOT, "IMPORTANT", "CATCH Fluency Tracker.json"))
REPORT = os.path.join(os.path.dirname(LOG), "CATCH Fluency Tracker Report.md")
STATUSES = ("taught", "override", "not_held")


# --------------------------------------------------------------------------------------
# Storage
# --------------------------------------------------------------------------------------
def read_log():
    if not os.path.exists(LOG):
        return {"about": "CATCH Number Fluency tracker. Written by scripts/fluency_tracker.py; "
                         "do not edit by hand. One entry per class per fluency session.",
                "classes": {}}
    with open(LOG, encoding="utf-8") as f:
        return json.load(f)


def write_log(log):
    tmp = LOG + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        json.dump(log, f, indent=1, ensure_ascii=False)
        f.write("\n")
    os.replace(tmp, LOG)


def get_class(log, key, level, create=False):
    c = log["classes"].get(key)
    if c is None:
        if not create:
            sys.exit(f"No class '{key}' in the tracker yet. Its first 'record' creates it.")
        c = log["classes"][key] = {"level": level, "created": str(datetime.date.today()),
                                   "entries": []}
    elif level and c["level"] != level:
        sys.exit(f"Class '{key}' is level {c['level']}, not {level}. Check the class code.")
    return c


# --------------------------------------------------------------------------------------
# The queue
# --------------------------------------------------------------------------------------
def taught_ids(entries, skip_term=None, skip_week=None):
    """Rows taught, ignoring any entries for the week being planned (so a re-plan is stable)."""
    return {e["row"] for e in entries
            if e["status"] == "taught" and e.get("row")
            and not (e["term"] == skip_term and e["week"] == skip_week)}


def next_row(level, done, session, week):
    """First untaught row for this session number; Speedy also matches the week's kind."""
    want_kind = None
    if session == 5:
        want_kind = "add-sub" if week % 2 else "mult"
    for r in rows(level):
        if r["session"] != session or r["id"] in done:
            continue
        if want_kind and r["kind"] != want_kind:
            continue
        return r
    return None


def describe(r, detail=True):
    lines = [f"  {r['id']}  {r['operation']}: {r['goal']}"]
    if detail:
        if not r["speedy"]:
            lines += [f"      I Do:  {r['i_do']}", f"      We Do: {r['we_do']}"]
        tag = ("Col 1", "Col 2", "Col 3") if r["speedy"] else ("Q1-2", "Q3-4", "Q5-6")
        lines += [f"      Mild ({tag[0]}):  {r['mild']}", f"      Core ({tag[1]}):  {r['core']}",
                  f"      Spicy ({tag[2]}): {r['spicy']}", f"      Links: {r['links']}"]
        if r.get("mat"):
            lines.append(f"      Materials: {r['mat']}. Picture: {describe_picture(r['vis'])}")
    return "\n".join(lines)


# --------------------------------------------------------------------------------------
# Commands
# --------------------------------------------------------------------------------------
def cmd_next(a):
    log = read_log()
    c = log["classes"].get(a.cls)
    if c and c["level"] != a.level:
        sys.exit(f"Class '{a.cls}' is level {c['level']}, not {a.level}.")
    entries = c["entries"] if c else []
    done = taught_ids(entries, a.term, a.week)
    print(f"{a.cls} ({load(a.level).YEAR}) - Term {a.term} Week {a.week}"
          + ("" if c else "  [new class: starting from the first row]"))
    for s in a.sessions:
        r = next_row(a.level, done, s, a.week)
        print(f"Session {s}:")
        print(describe(r, not a.brief) if r else "  (every row for this session is taught)")
        if r and (r["term"], r["week"]) != (a.term, a.week):
            print(f"      Note: planned for Term {r['term']} Week {r['week']}"
                  f" - the class is {'behind' if (r['term'], r['week']) < (a.term, a.week) else 'ahead of'} the plan.")


def cmd_record(a):
    log = read_log()
    c = get_class(log, a.cls, a.level, create=True)
    done = taught_ids(c["entries"], a.term, a.week)
    r = next_row(a.level, done, a.session, a.week)
    if a.status == "taught":
        if a.row and r and a.row != r["id"]:
            sys.exit(f"Session {a.session}'s next row is {r['id']}, not {a.row}. The queue never "
                     "skips; record the override/not_held, or pass the next row.")
        if r is None:
            sys.exit(f"Every Session {a.session} row is already taught for this class.")
    if a.status == "override" and not a.suggestion:
        sys.exit("An override needs --suggestion: what the teacher asked for.")
    entry = {"recorded": str(datetime.date.today()), "term": a.term, "week": a.week,
             "session": a.session, "operation": OPERATIONS[a.session - 1],
             "status": a.status,
             "row": r["id"] if (r and a.status == "taught") else None,
             "pending_row": r["id"] if (r and a.status != "taught") else None,
             "skill": a.suggestion if a.status == "override" else (r["goal"] if r else None),
             "note": a.note}
    before = len(c["entries"])
    c["entries"] = [e for e in c["entries"]
                    if (e["term"], e["week"], e["session"]) != (a.term, a.week, a.session)]
    c["entries"].append(entry)
    c["entries"].sort(key=lambda e: (e["term"], e["week"], e["session"]))
    write_log(log)
    replaced = " (replaced the earlier record for that session)" if len(c["entries"]) == before else ""
    print(f"Recorded {a.cls} T{a.term} W{a.week} S{a.session}: {a.status}"
          f" {entry['row'] or entry['pending_row'] or ''}{replaced}")


def cmd_status(a):
    log = read_log()
    c = get_class(log, a.cls, None)
    level = c["level"]
    print(f"{a.cls} - {load(level).YEAR}, created {c['created']}, {len(c['entries'])} sessions logged")
    for e in c["entries"]:
        what = e["row"] or f"(pending {e['pending_row']})"
        print(f"  T{e['term']} W{e['week']} S{e['session']} {e['status']:<8} {what}  {e['skill'] or ''}")
    done = taught_ids(c["entries"])
    last = max(((e["term"], e["week"]) for e in c["entries"]), default=(1, 1))
    print("Next rows:")
    for s in range(1, 6):
        r = next_row(level, done, s, last[1] + 1)
        print(f"  S{s} {r['id'] + '  ' + r['goal'] if r else '(all taught)'}")


def cmd_report(a):
    log = read_log()
    out = ["# CATCH Fluency Tracker Report", "",
           f"Generated {datetime.date.today()} from `IMPORTANT/CATCH Fluency Tracker.json` by "
           "`scripts/fluency_tracker.py report`. Use it to adjust the scope and sequence: rows "
           "classes rarely reach, rows teachers often override, and what they taught instead.",
           ""]
    for level in LEVEL_MODULES:
        classes = {k: v for k, v in log["classes"].items() if v["level"] == level}
        if not classes:
            continue
        D = load(level)
        out += [f"## {D.YEAR}", "", f"Classes: {', '.join(sorted(classes))}", "",
                "### Pace", "", "| Class | Sessions logged | Taught | Overrides | Not held | "
                "Last week logged | Next Session 1 row (planned week) |",
                "|---|---|---|---|---|---|---|"]
        for key, c in sorted(classes.items()):
            es = c["entries"]
            count = {s: sum(e["status"] == s for e in es) for s in STATUSES}
            last = max(((e["term"], e["week"]) for e in es), default=None)
            nxt = next_row(level, taught_ids(es), 1, 1)
            out.append(f"| {key} | {len(es)} | {count['taught']} | {count['override']} | "
                       f"{count['not_held']} | {'T%dW%d' % last if last else '-'} | "
                       f"{nxt['id'] if nxt else 'all taught'} |")
        out += ["", "### Row by row", "",
                "| Row | Skill | Taught by | Overridden while pending | Not reached by |",
                "|---|---|---|---|---|"]
        for r in rows(level):
            taught = [k for k, c in classes.items() if r["id"] in taught_ids(c["entries"])]
            over = [k for k, c in classes.items()
                    if any(e["status"] == "override" and e.get("pending_row") == r["id"]
                           for e in c["entries"])]
            out.append(f"| {r['id']} | {r['goal']} | {len(taught)}/{len(classes)} | "
                       f"{len(over)} | {', '.join(sorted(set(classes) - set(taught))) or '-'} |")
        overrides = [(k, e) for k, c in sorted(classes.items()) for e in c["entries"]
                     if e["status"] == "override"]
        out += ["", "### Teacher suggestions taught instead", ""]
        out += ([f"- {k}, T{e['term']} W{e['week']} S{e['session']} ({e['operation']}): "
                 f"{e['skill']} - pending {e['pending_row']}" for k, e in overrides]
                or ["- none"])
        out.append("")
    if len(out) == 4:
        out.append("No classes logged yet.")
    with open(REPORT, "w", encoding="utf-8", newline="\n") as f:
        f.write("\n".join(out) + "\n")
    print("Wrote", REPORT)


def main():
    p = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    sub = p.add_subparsers(dest="cmd", required=True)

    def common(sp, level=True, when=True):
        sp.add_argument("--class", dest="cls", required=True,
                        help='class code, e.g. "2027 Y34 34A" (never student names)')
        if level:
            sp.add_argument("--level", required=True, choices=list(LEVEL_MODULES))
        if when:
            sp.add_argument("--term", type=int, required=True, choices=range(1, 5))
            sp.add_argument("--week", type=int, required=True)

    sp = sub.add_parser("next", help="the next row for each session in a week")
    common(sp)
    sp.add_argument("--sessions", default="1,2,3,4,5",
                    type=lambda s: [int(x) for x in s.split(",")])
    sp.add_argument("--brief", action="store_true", help="skill names only")
    sp.set_defaults(func=cmd_next)

    sp = sub.add_parser("record", help="log what one fluency session delivered")
    common(sp)
    sp.add_argument("--session", type=int, required=True, choices=range(1, 6))
    sp.add_argument("--status", required=True, choices=STATUSES)
    sp.add_argument("--row", help="optional check: the row id you expect to be taught")
    sp.add_argument("--suggestion", help="override only: the teacher's skill or PLC focus")
    sp.add_argument("--note", help="anything worth keeping (e.g. 'induction deck')")
    sp.set_defaults(func=cmd_record)

    sp = sub.add_parser("status", help="a class's log and next rows")
    common(sp, level=False, when=False)
    sp.set_defaults(func=cmd_status)

    sp = sub.add_parser("report", help="write the report for adjusting the scope and sequence")
    sp.set_defaults(func=cmd_report)

    a = p.parse_args()
    a.func(a)


if __name__ == "__main__":
    main()
