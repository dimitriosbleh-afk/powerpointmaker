"""
EXAMPLE WEEK - Term 4 Week 9 Chance and Data rebuilt to the December 2026
CATCH rules (five sessions, fixed fluency days, one-slide Your Turn, sheets by
strand, Our Week shown). Built so the team can decide whether to use the new
shape next year. The delivered Week 9 unit is not changed.

    Session 1  how likely is it?             fluency: addition
    Session 2  chance experiments            fluency: subtraction
    Session 3  show the data                 fluency: multiplication
    Session 4  our class investigation       fluency: division
    Session 5  review: fete day problems     fluency: timed quick facts (+ / -)

Companion PDFs: build_catch_example_week_resources.js.

Usage:  python builds/build_catch_example_week_chance_data.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish
from _cd_common import link_overview
from _cdx_common import front_matter, session

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Example_Week_Chance_and_Data")
OUT_NAME = "Sessions 1-5, Week 9 - Chance and Data (Example Week).pptx"

MODULES = [("_cdx_s1", 1), ("_cdx_s2", 2), ("_cdx_s3", 3), ("_cdx_s4", 4),
           ("_cdx_s5", 5)]


def sessions(wanted=None):
    every = []
    for module, number in MODULES:
        try:
            every.append(getattr(__import__(module), "SESSION_%d" % number))
        except ImportError as err:
            if module not in str(err):
                raise
    return [cfg for cfg in every if not wanted or cfg["session"] in wanted]


def build(configs, out_name):
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)
    headers = []
    for cfg in configs:
        print("Building Session %d..." % cfg["session"])
        headers.append(session(prs, cfg))
    if len(configs) == 5:
        link_overview(prs, headers)
    return finish(prs, OUT_DIR, out_name, FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE)


if __name__ == "__main__":
    wanted = [int(arg) for arg in sys.argv[1:]]
    if wanted:
        build(sessions(wanted), "_draft sessions %s.pptx"
              % "-".join(str(n) for n in wanted))
    else:
        build(sessions(), OUT_NAME)
