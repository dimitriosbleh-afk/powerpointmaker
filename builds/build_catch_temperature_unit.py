"""
Term 3 Week 10, 2026 - Measurement: Temperature, Sessions 1 to 3 (Year 3/4).

New lesson content, planned from the Victorian Curriculum 2.0 descriptors in
the weekly brief and authored into the Diamond Creek East "CATCH" template:

    Session 1  reading a thermometer on the labelled marks   (VC2M3M02)
    Session 2  reading between the marks, unmarked and part
               units, including half degrees                 (VC2M4M01)
    Session 3  review and application of the whole week

House style, as for the Week 9 Capacity and Term 4 Week 1 Angles units:

  - question and answer live on ONE slide with click-to-reveal (Appear) animation
  - Number Fluency is three slides: model, whiteboard turn, then a book practice
    set with its own worked example and answers revealed one click each
  - short division uses renaming language in place-value terms, never "carry"
  - worked examples reveal step by step, each step with its own written instruction
  - hinge reveals include a visual, and close with the common misconception
  - vocabulary words carry a diagram beside them, large and centred
  - Your Turn is two slides, both completable from the screen and the grid book

Shared machinery lives in builds/_catch_lib.py and builds/_catch_frames.py;
temperature visuals in _temp_vis.py (itself a layer over _mass_vis.py); this
unit's front matter and topic names in _temp_common.py; one module per session.

Companion PDFs are built separately by build_catch_temperature_resources.js.

Usage:  python builds/build_catch_temperature_unit.py [session numbers...]
"""

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from pptx import Presentation

from _catch_lib import (
    FIRST_LESSON_SLIDE, LAST_LESSON_SLIDE, ROOT, TEMPLATE, finish,
)
from _temp_common import front_matter, link_overview, session

OUT_DIR = os.path.join(ROOT, "output", "CATCH_Week10_Measurement_Temperature")
OUT_NAME = "Sessions 1-3, Week 10 -  Measurement_ Temperature.pptx"


def sessions(wanted=None):
    from _temp_s1 import SESSION_1
    from _temp_s2 import SESSION_2
    from _temp_s3 import SESSION_3
    every = [SESSION_1, SESSION_2, SESSION_3]
    if not wanted:
        return every
    return [cfg for cfg in every if cfg["session"] in wanted]


def build(configs=None, out_name=None):
    configs = sessions() if configs is None else configs
    print("Loading template: %s" % TEMPLATE)
    prs = Presentation(TEMPLATE)
    front_matter(prs)

    headers = []
    for cfg in configs:
        print("Building Session %d..." % cfg["session"])
        headers.append(session(prs, cfg))

    link_overview(prs, headers)
    return finish(prs, OUT_DIR, out_name or OUT_NAME, FIRST_LESSON_SLIDE,
                  LAST_LESSON_SLIDE)


if __name__ == "__main__":
    wanted = [int(arg) for arg in sys.argv[1:]]
    if wanted:
        build(sessions(wanted), out_name="_draft sessions %s.pptx"
              % "-".join(str(n) for n in wanted))
    else:
        build()
