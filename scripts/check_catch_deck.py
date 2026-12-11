#!/usr/bin/env python3
"""Automated gates for a built CATCH deck + its Resources folder.

    python scripts/check_catch_deck.py "output/<UnitFolder>/<deck>.pptx"

Gates, all of which must pass:

  1. bounds       no shape falls off the 13.333 x 7.5 canvas
  2. fade         every slide carries the template's slow fade transition
  3. animation    every animated shape exists on its slide and is hit once
  4. clicks       a slide's click count matches its notes:
                    - a "CLICK n -" block per click (or one "CLICK a to b -"
                      range where the reveals are identical), numbered from 1
                    - a closing "ANIMATION: N clicks" line agreeing with both
  5. notes ascii  speaker notes contain no non-ASCII characters
  6. resources    every Resources/*.pdf hyperlink resolves to a file on disk
  7. markitdown   the deck round-trips through markitdown without error

Exits non-zero if any gate fails.
"""

import os
import re
import subprocess
import sys
import zipfile

from pptx import Presentation
from pptx.oxml.ns import qn

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                "..", "builds"))
from _catch_lib import check_animation, check_bounds  # noqa: E402


def notes_of(slide):
    if not slide.has_notes_slide:
        return ""
    return slide.notes_slide.notes_text_frame.text or ""


def check_fades(prs):
    bad = []
    for index, slide in enumerate(prs.slides, 1):
        sld = slide._element
        # The template stores the fade inside mc:AlternateContent, so look
        # anywhere in the slide element rather than for a direct child.
        if not list(sld.iter(qn("p:transition"))):
            bad.append("  slide %d has no transition" % index)
    return bad


def click_count(slide):
    """Number of user-click steps in the slide's timing tree."""
    timing = slide._element.find(qn("p:timing"))
    if timing is None:
        return 0
    # One clickEffect node per click. Shapes revealed together with an
    # earlier shape are withEffect siblings and do not add a click.
    return len([el for el in timing.iter(qn("p:cTn"))
                if el.get("nodeType") == "clickEffect"])


def click_blocks(text):
    """Click numbers the notes account for.

    Either one block per click ("CLICK 1 - ...") or, where the reveals are
    identical and describing them one by one would be padding, a single range
    block ("CLICK 1 to 4 - the answers, one at a time").
    """
    found = []
    for line in text.splitlines():
        m = re.match(r"CLICK (\d+)(?:\s+to\s+(\d+))?\s*-", line.strip())
        if m:
            first = int(m.group(1))
            last = int(m.group(2) or m.group(1))
            found.extend(range(first, last + 1))
    return found


def check_clicks(prs):
    bad = []
    for index, slide in enumerate(prs.slides, 1):
        text = notes_of(slide)
        clicks = click_count(slide)
        blocks = click_blocks(text)
        declared = re.search(r"ANIMATION:\s*(\d+)\s*click", text)

        if clicks == 0:
            if blocks or declared:
                bad.append("  slide %d: notes describe clicks, slide has none"
                           % index)
            continue

        if not blocks:
            bad.append("  slide %d: %d clicks but no CLICK n blocks in notes"
                       % (index, clicks))
            continue
        if blocks != list(range(1, len(blocks) + 1)):
            bad.append("  slide %d: CLICK blocks not numbered 1..n (%s)"
                       % (index, ",".join(str(b) for b in blocks)))
        if len(blocks) != clicks:
            bad.append("  slide %d: %d clicks but %d CLICK blocks"
                       % (index, clicks, len(blocks)))
        if declared is None:
            bad.append("  slide %d: no closing ANIMATION: N clicks line" % index)
        elif int(declared.group(1)) != clicks:
            bad.append("  slide %d: ANIMATION says %s, slide has %d"
                       % (index, declared.group(1), clicks))
    return bad


def check_ascii(prs):
    bad = []
    for index, slide in enumerate(prs.slides, 1):
        for ch in notes_of(slide):
            if ord(ch) > 127:
                bad.append("  slide %d: non-ASCII %r in notes" % (index, ch))
                break
    return bad


def check_resources(path):
    """Scan slide .rels for relative PDF targets and confirm each exists."""
    bad = []
    seen = set()
    root = os.path.dirname(os.path.abspath(path))
    with zipfile.ZipFile(path) as zf:
        for name in zf.namelist():
            if not re.match(r"ppt/slides/_rels/slide\d+\.xml\.rels$", name):
                continue
            for target in re.findall(r'Target="([^"]+\.pdf)"',
                                     zf.read(name).decode("utf-8")):
                if target.startswith("http"):
                    continue
                seen.add(target.replace("%20", " "))
    for target in sorted(seen):
        if not os.path.isfile(os.path.join(root, target)):
            bad.append("  missing resource: %s" % target)
    return bad, sorted(seen)


def check_markitdown(path):
    try:
        out = subprocess.run([sys.executable, "-m", "markitdown", path],
                             capture_output=True, text=True, timeout=600)
    except Exception as err:                       # noqa: BLE001
        return ["  markitdown could not run: %s" % err], 0
    if out.returncode != 0:
        return ["  markitdown exited %d: %s"
                % (out.returncode, out.stderr.strip()[:400])], 0
    return [], len(out.stdout.splitlines())


def main():
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    path = sys.argv[1]
    prs = Presentation(path)

    md_bad, md_lines = check_markitdown(path)
    res_bad, res_seen = check_resources(path)

    gates = [
        ("bounds", check_bounds(prs)),
        ("fade", check_fades(prs)),
        ("animation", check_animation(prs)),
        ("clicks", check_clicks(prs)),
        ("notes ascii", check_ascii(prs)),
        ("resources", res_bad),
        ("markitdown", md_bad),
    ]

    animated = sum(1 for s in prs.slides
                   if s._element.find(qn("p:timing")) is not None)
    print("%s" % os.path.basename(path))
    print("  %d slides, %d animated, %d linked resources, markitdown %d lines"
          % (len(prs.slides._sldIdLst), animated, len(res_seen), md_lines))
    print("")

    failed = 0
    for label, problems in gates:
        if problems:
            failed += 1
            print("FAIL  %-12s (%d)" % (label, len(problems)))
            for line in problems[:25]:
                print(line)
            if len(problems) > 25:
                print("  ... %d more" % (len(problems) - 25))
        else:
            print("pass  %s" % label)

    print("")
    if failed:
        print("%d gate(s) failed" % failed)
        return 1
    print("all gates passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())
