/**
 * Term 4 Week 1 - Measurement: Angles (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Term4_Week1_Measurement_Angles/
 *              "Sessions 1-4, Week 1 -  Measurement_ Angles.pptx"
 *
 * Every sheet IS that session's "Your Turn" (You Do) task, lifted from the two
 * Your Turn slides and their green / yellow / red bands.
 *
 * Four sheets per session:
 *
 *   Session N ... Practice         Core   the Your Turn slides' yellow band,
 *                                         but longer: more questions, real
 *                                         working space, and a third part the
 *                                         slide has no room for
 *   Session N Enabling Scaffold    Mild   pitched on the Level 2 descriptor
 *                                         (VC2M2M05, turns), models pre-drawn,
 *                                         two-up
 *   Session N Extension            Spicy  pitched on the Level 5 descriptor
 *                                         (VC2M5M04, degrees and the
 *                                         protractor), two-up, working in the
 *                                         grid book
 *   Session N Answer Key           teacher, all three tiers plus Watch for
 *
 * Session 4 also carries a collectable summative assessment (Level 4,
 * VC2M4M04, 6 questions, 21 marks) and its marking rubric. The practice and
 * assessment content lives in _catch_angles_core.js.
 *
 * Usage:  node builds/build_catch_angles_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const V = require("./_catch_ang_ws_vis.js");
const CORE = require("./_catch_angles_core.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";

// Two-up bands: each half starts here and must finish before the cut.
const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;   // content height available in one half

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Term4_Week1_Measurement_Angles", "Resources");

const warnings = [];

function guard(y, label) {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
  return y;
}

function guardHalf(top, y, label) {
  if (y - top > HALF_LIMIT) {
    warnings.push("HALF OVERFLOW " + label + " -> " + (y - top).toFixed(1) +
      "pt used of " + HALF_LIMIT);
  }
  return y;
}

function guardCallout(y, label) {
  guard(y, label);
  if (y > 770) {
    warnings.push("CALLOUT CLASH " + label + " -> content ends y=" +
      y.toFixed(1));
  }
  return y;
}

// -- page furniture ---------------------------------------------------------

const SHEET_LABEL = { core: "Practice Sheet", mild: "Enabling Scaffold",
  spicy: "Extension", key: "Answer Key" };

// Must match PRACTICE_NAME in builds/_ang_common.py - the deck's Explore slide
// hyperlinks to these filenames.
const PRACTICE_NAME = {
  1: "Angles as Turns Practice",
  2: "The Right Angle Practice",
  3: "Naming Angles Practice",
  4: "Review and Apply Practice",
};

function pageTop(doc, S, tier, subtitle) {
  let y = L.header(doc, {
    title: "Session " + S.n + "   |   " + S.topic,
    subtitle: subtitle, tier: tier,
  });
  if (tier !== "key") y = L.nameDate(doc, M, y, CW);
  return y + 8;
}

function pageBottom(doc, S, tier) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " +
    SHEET_LABEL[tier] + "  |  " + YEAR + "  |  CATCH");
}

function halfTop(doc, S, tier, subtitle, top) {
  let y = L.header(doc, {
    title: "Session " + S.n + " - " + S.topic,
    subtitle: subtitle, tier: tier, compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  return y + 15;
}

/** Stack lines, measuring each so a wrapped line cannot collide. */
function flowLines(doc, lines, x, y, w, size, gap) {
  let cy = y;
  lines.forEach((line) => {
    const h = L.measure(doc, line, w, { size: size });
    L.txt(doc, line, x, cy, w, { size: size });
    cy += h + (gap == null ? 4 : gap);
  });
  return cy;
}

/** A numbered problem with a short answer slot beside it. */
function qSlot(doc, tag, prompt, x, y, w, o) {
  const opt = o || {};
  L.bold(doc, tag, x, y, 18, { size: 9.5 });
  const h = L.measure(doc, prompt, w - 20, { size: 9.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 20, y, w - 20, { size: 9.5 });
  const ay = y + h + 3;
  V.answerRule(doc, x + 20, ay, opt.slotW || w - 40, opt.label || "Answer:",
    { labelW: 46, size: 8.5 });
  return ay + 18;
}

/** A numbered problem with ruled lines for an explanation. */
function qLines(doc, tag, prompt, x, y, w, lines, gap) {
  L.bold(doc, tag, x, y, 18, { size: 9.5 });
  const h = L.measure(doc, prompt, w - 20, { size: 9.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 20, y, w - 20, { size: 9.5 });
  return L.writingLines(doc, x + 20, y + h + 1, w - 20, lines, gap || 18);
}

/** The green "Like this:" model row every scaffold opens with. */
function modelBox(doc, x, y, w, h, draw) {
  L.rrect(doc, x, y, w, h, 4, V.PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", x + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  draw(doc, x + 8, y + 17, w - 16, h - 24);
  return y + h;
}

// ===========================================================================
// Session 1 : Angles as Turns
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Angles as Turns",
  steps: ["First: find the grey start line.", "Next: follow the red arrow.",
    "Then: write the name of the turn."],
  callout: "Quarter turn.   Half turn.   Three-quarter turn.   Full turn.",
  watchFor: "Students who name the turn from how much red they can see rather " +
    "than where the pointer finished. Send them back to the finish line: a " +
    "half turn ends facing the opposite way to the start.",
  mildAnswers: ["(a) quarter turn", "(b) half turn", "(c) three-quarter turn",
    "(d) the drawn dial should show a half turn - the red line pointing " +
    "straight down"],
  coreAnswers: ["Part 1: (a) quarter turn  (b) half turn  (c) full turn  " +
    "(d) three-quarter turn",
    "Part 2: (c) a half turn  (d) a half turn. (a) and (b) are drawings.",
    "Part 3: (e) south  (f) two quarter turns  (g) a half turn"],
  spicyAnswers: ["1. 270 degrees - three lots of 90.",
    "2. A three-quarter turn, which is 270 degrees.",
    "3. West. Going clockwise from north, 270 degrees passes east and south.",
    "4. You finish facing the same way, but a turn did happen. A full turn is " +
    "360 degrees, not 0."],
};

S1.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S1, "mild",
    "Your Turn (Mild) - the first turn is named for you", top);
  y = V.stepsStrip(doc, M, y, CW, S1.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 74, (d, ix, iy, iw) => {
    V.turnDial(d, ix + 34, iy + 26, 24, 0.25);
    L.txt(d, "The pointer started at the top and swung a quarter of the way " +
      "round.", ix + 78, iy + 6, iw - 92, { size: 8.5 });
    L.bold(d, "It is a quarter turn.", ix + 78, iy + 32, iw - 92,
      { size: 10, color: C.ANSWER });
  }) + 6;

  y = V.wordBank(doc, M, y, CW,
    ["quarter turn", "half turn", "three-quarter turn", "full turn"],
    { h: 21 }) + 6;

  L.bold(doc, "a)  Write the name of each turn.   d)  Draw a half turn on the " +
    "blank dial.", M, y, CW, { size: 9 });
  y += 12;

  const cell = CW / 4;
  [0.25, 0.5, 0.75].forEach((fraction, i) => {
    V.turnDial(doc, M + cell * i + cell / 2, y + 26, 23, fraction);
    L.bold(doc, "(" + "abc"[i] + ")", M + cell * i + 4, y + 54, 20,
      { size: 8.5 });
    L.rule(doc, M + cell * i + 26, y + 62, cell - 34, "#5A625F");
  });
  V.turnDial(doc, M + cell * 3 + cell / 2, y + 26, 23, 0, { blank: true });
  L.bold(doc, "(d)", M + cell * 3 + 4, y + 54, 24, { size: 8.5 });
  L.bold(doc, "draw it", M + cell * 3 + 28, y + 54, cell - 34,
    { size: 8, color: C.MILD });
  y += 72;

  L.txt(doc, "Remember: a quarter turn is also called a right angle.",
    M, y, CW, { size: 8.5, color: C.CHALK_MID });
  return guardHalf(top, y + 12, "S1 scaffold half");
};

S1.scaffold = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S1.scaffoldHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S1, "mild");
  guard(last, "S1 scaffold");
};

S1.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S1, "spicy",
    "Extension (Spicy) - turns measured in degrees", top);

  L.rrect(doc, M, y, CW, 66, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: a quarter turn is 90 degrees.", M + 8, y + 5, CW - 16,
    { size: 9, color: C.BLUE });
  const cell = (CW - 16) / 4;
  [["quarter", 0.25, "90"], ["half", 0.5, "180"],
    ["three-quarter", 0.75, "270"], ["full", 1.0, "360"]].forEach((row, i) => {
    const cx = M + 8 + cell * i + cell / 2;
    V.turnDial(doc, cx, y + 34, 13, row[1]);
    L.bold(doc, row[0], M + 8 + cell * i, y + 49, cell,
      { size: 6.5, align: "center" });
    L.bold(doc, row[2] + " degrees", M + 8 + cell * i, y + 57, cell,
      { size: 7.5, color: C.ANSWER, align: "center" });
  });
  y += 74;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "A quarter turn is 90 degrees. How many degrees is a " +
    "three-quarter turn? Show how you worked it out.", M, y, CW);
  y = qSlot(doc, "2.", "A skater does a half turn, then a quarter turn the " +
    "same way. Name the whole turn and give its size in degrees.", M, y, CW);
  y = qSlot(doc, "3.", "A robot faces north. It makes a 270 degree turn " +
    "clockwise. Which way is it facing now?", M, y, CW, { label: "Facing:" });
  y = qLines(doc, "4.", "Is a full turn the same as no turn at all? Explain " +
    "your answer.", M, y, CW, 2, 16);

  return guardHalf(top, y + 4, "S1 extension half");
};

S1.extension = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S1.extensionHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S1, "spicy");
  guard(last, "S1 extension");
};

// ===========================================================================
// Session 2 : The Right Angle as our Benchmark
// ===========================================================================

const S2 = {
  n: 2,
  topic: "The Right Angle as our Benchmark",
  steps: ["First: corner of the tester on the vertex.",
    "Next: one edge along an arm.",
    "Then: smaller, the same, or bigger?"],
  callout: "Smaller than.   The same as.   Bigger than a right angle.",
  watchFor: "Students who put the tester's edge on the vertex instead of its " +
    "corner. Every answer comes out wrong the same way, so check the hold " +
    "before you check the answers.",
  mildAnswers: ["(a) smaller than a right angle", "(b) the same as a right angle",
    "(c) bigger than a right angle", "(d) the same as a right angle - it is " +
    "tilted, but the turn has not changed",
    "(e) the drawn dial should show a quarter turn"],
  coreAnswers: ["Part 1: (a) smaller  (b) the same  (c) bigger  (d) the same",
    "Part 2: any three right angles in the room, plus two smaller and two " +
    "bigger, each sketched and labelled.",
    "Part 3: the rectangle has 4 right angles, the triangle has 1, the L " +
    "shape has 5 right angles and one reflex corner."],
  spicyAnswers: ["1. A book corner is 90 degrees. Accept any sensible estimate " +
    "for the door and the scissors that is then checked with a protractor.",
    "2. A correctly constructed 90 degree angle and 45 degree angle, both " +
    "labelled.",
    "3. Any four-sided shape that is not a rectangle or a square - a kite, a " +
    "trapezium or an arrowhead.",
    "4. No. Two right angles already use 180 degrees, so the third angle " +
    "would be nothing at all and the sides would never meet."],
};

S2.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S2, "mild",
    "Your Turn (Mild) - the tester is already on each angle", top);
  y = V.stepsStrip(doc, M, y, CW, S2.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 78, (d, ix, iy, iw) => {
    V.angleFigure(d, ix + 30, iy + 44, 34, 12, 122);
    V.testerOn(d, ix + 30, iy + 44, 34, 12, { reach: 25 });
    L.txt(d, "The tester's corner is on the vertex. The angle is wider than " +
      "the tester.", ix + 92, iy + 4, iw - 104, { size: 8.5 });
    L.bold(d, "It is bigger than a right angle.", ix + 92, iy + 30, iw - 104,
      { size: 10, color: C.ANSWER });
  }) + 6;

  L.bold(doc, "a)  Circle the answer for each angle. The tester is already " +
    "in place.", M, y, CW, { size: 9 });
  y += 12;

  const cell = CW / 4;
  [[10, 45], [30, 90], [5, 130], [55, 90]].forEach((a, i) => {
    const cx = M + cell * i;
    V.angleBox(doc, cx + 2, y, cell - 6, 84, a[0], a[1],
      { title: "(" + "abcd"[i] + ")", tester: true, shade: true });
    L.bold(doc, "smaller   same   bigger", cx + 2, y + 88, cell - 6,
      { size: 6.8, color: C.BLUE, align: "center", nowrap: true });
  });
  y += 104;

  L.bold(doc, "b)  A right angle is a quarter turn. Draw a quarter turn on " +
    "this dial.", M, y, CW, { size: 9 });
  V.turnDial(doc, M + 40, y + 40, 22, 0, { blank: true });
  L.txt(doc, "Start at the grey line. Draw the arrow round, then draw the " +
    "finish line.", M + 80, y + 24, CW - 90, { size: 8.5 });
  y += 72;

  return guardHalf(top, y, "S2 scaffold half");
};

S2.scaffold = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S2.scaffoldHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S2, "mild");
  guard(last, "S2 scaffold");
};

S2.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S2, "spicy",
    "Extension (Spicy) - degrees and the protractor", top);

  L.rrect(doc, M, y, CW, 76, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: measuring an angle in degrees.", M + 8, y + 5,
    CW - 16, { size: 9, color: C.BLUE });
  V.protractor(doc, M + 74, y + 62, 34, { arm: 90, reading: null });
  flowLines(doc, [
    "1.  Put the middle of the protractor exactly on the vertex.",
    "2.  Lay one arm along the zero line.",
    "3.  Read the number the other arm points to.",
    "A right angle reads 90 degrees.",
  ], M + 132, y + 20, CW - 144, 8.5, 3);
  y += 84;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Estimate each of these in degrees, then check with a " +
    "protractor: a half-open door, a book corner, open scissors.", M, y, CW);
  y = qSlot(doc, "2.", "Use a ruler and a protractor to construct an angle of " +
    "90 degrees and one of 45 degrees. Label each one.", M, y, CW,
    { label: "Done:" });
  y = qLines(doc, "3.", "Ari says every four-sided shape has four right " +
    "angles. Draw a shape that proves Ari wrong and explain it.", M, y, CW, 2,
    16);
  y = qLines(doc, "4.", "Can a triangle have two right angles? Draw your " +
    "attempt and explain what goes wrong.", M, y, CW, 2, 16);

  return guardHalf(top, y + 4, "S2 extension half");
};

S2.extension = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S2.extensionHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S2, "spicy");
  guard(last, "S2 extension");
};

// ===========================================================================
// Session 3 : Naming Angles
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Naming Angles",
  steps: ["First: compare it to a right angle.",
    "Next: is it a straight line yet?",
    "Then: write the name."],
  callout: "acute   <   right   <   obtuse   <   straight   <   reflex   <   " +
    "revolution",
  watchFor: "Students naming the reflex side of a pair of arms instead of the " +
    "shaded side. Ask them to trace the arc with a finger before they choose " +
    "a name.",
  mildAnswers: ["(a) acute", "(b) right", "(c) obtuse", "(d) straight",
    "(e) the drawn angle should be clearly narrower than a right angle"],
  coreAnswers: ["Part 1: (a) acute  (b) right  (c) obtuse  (d) acute",
    "Part 2: (e) straight  (f) reflex  (g) revolution  (h) right",
    "Part 3: rectangle - four right angles. Triangle - two acute and one " +
    "obtuse at the top. Dart - three acute angles and one reflex."],
  spicyAnswers: ["1. Accept any estimate within about 15 degrees of the true " +
    "size, checked with a protractor afterwards.",
    "2. A correctly constructed 40 degree angle (acute) and 150 degree angle " +
    "(obtuse), both named.",
    "3. No. Two obtuse angles already total more than 180 degrees, so there " +
    "would be nothing left for the third angle.",
    "4. Reflex - 200 degrees is more than a straight angle (180) and less " +
    "than a full turn (360)."],
};

S3.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S3, "mild",
    "Your Turn (Mild) - the comparison is started for you", top);
  y = V.stepsStrip(doc, M, y, CW, S3.steps, { size: 7, h: 14 }) + 5;
  y = V.nameStrip(doc, M, y, CW, { h: 42 }) + 6;

  y = modelBox(doc, M, y, CW, 56, (d, ix, iy, iw) => {
    V.angleFigure(d, ix + 24, iy + 30, 24, 12, 125);
    L.txt(d, "Bigger than a right angle?  YES.   Arms in a straight line?  NO.",
      ix + 70, iy + 2, iw - 82, { size: 8.5 });
    L.bold(d, "So it is obtuse.", ix + 70, iy + 20, iw - 82,
      { size: 10, color: C.ANSWER });
  }) + 6;

  L.bold(doc, "a)  Circle YES or NO, then write the name from the strip above.",
    M, y, CW, { size: 9 });
  y += 12;

  const cell = CW / 4;
  [[12, 42], [30, 90], [8, 132], [0, 180]].forEach((a, i) => {
    const cx = M + cell * i;
    V.angleBox(doc, cx + 2, y, cell - 6, 64, a[0], a[1],
      { title: "(" + "abcd"[i] + ")" });
    L.bold(doc, "Bigger than a right angle?", cx + 2, y + 67, cell - 6,
      { size: 6.2, align: "center", nowrap: true });
    L.bold(doc, "YES      NO", cx + 2, y + 76, cell - 6,
      { size: 7.5, color: C.BLUE, align: "center", nowrap: true });
    L.bold(doc, "Name:", cx + 4, y + 87, 30, { size: 7.5, nowrap: true });
    L.rule(doc, cx + 34, y + 96, cell - 42, "#5A625F");
  });
  y += 106;

  L.bold(doc, "b)  Draw an acute angle in this box.", M, y, CW, { size: 9 });
  L.workingBox(doc, M, y + 12, CW * 0.42, 32, "smaller than a right angle");
  return guardHalf(top, y + 47, "S3 scaffold half");
};

S3.scaffold = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S3.scaffoldHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S3, "mild");
  guard(last, "S3 scaffold");
};

S3.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S3, "spicy",
    "Extension (Spicy) - names and degrees", top);

  L.rrect(doc, M, y, CW, 74, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: every name has a size in degrees.", M + 8, y + 5,
    CW - 16, { size: 9, color: C.BLUE });
  V.protractor(doc, M + 70, y + 62, 32, { arm: 125, reading: null });
  flowLines(doc, [
    "acute is under 90.   right is exactly 90.",
    "obtuse is between 90 and 180.   straight is exactly 180.",
    "reflex is between 180 and 360.   a revolution is 360.",
    "The angle on the protractor reads 125, so it is obtuse.",
  ], M + 126, y + 18, CW - 138, 8.5, 3);
  y += 82;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Estimate each angle on your Your Turn slide in " +
    "degrees, then check it with a protractor. How close were you?", M, y, CW);
  y = qSlot(doc, "2.", "Construct an angle of 40 degrees and one of 150 " +
    "degrees. Name each one.", M, y, CW, { label: "Names:" });
  y = qLines(doc, "3.", "Can a triangle have two obtuse angles? Draw your " +
    "attempt and explain what goes wrong.", M, y, CW, 2, 16);
  y = qSlot(doc, "4.", "An angle measures 200 degrees. Which name fits it, and " +
    "how do you know?", M, y, CW, { label: "Name:" });

  return guardHalf(top, y + 4, "S3 extension half");
};

S3.extension = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S3.extensionHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S3, "spicy");
  guard(last, "S3 extension");
};

// ===========================================================================
// Session 4 : Review and Apply
// ===========================================================================

const S4 = {
  n: 4,
  topic: "Angles: Review and Apply",
  steps: ["First: draw it.", "Next: name every angle.",
    "Then: say how you know."],
  callout: "Turn.   Right angle.   Name.   Then say how you know.",
  watchFor: "Answers with a drawing but no reasoning. The justification is the " +
    "part being assessed today, so push every student for a because.",
  mildAnswers: ["(a) a half turn", "(b) a quarter turn, which is a right angle",
    "(c) the drawn dial should show a full turn",
    "(d) the marked corners are the two square ones on the left of the shape"],
  coreAnswers: ["Part 1: (a) a half turn, a straight angle.  (b) a half turn.  " +
    "(c) a quarter turn, a right angle.",
    "Part 2: (d) north  (e) any path with one 90 degree turn and one that is " +
    "not  (f) an obtuse angle",
    "Part 3: (g) any quadrilateral with one square corner marked.  (h) any " +
    "three-turn path with every turn and angle named.  (i) two angles with " +
    "the same opening and different arm lengths."],
  spicyAnswers: ["1. Correctly constructed 35 degree (acute), 90 degree " +
    "(right) and 140 degree (obtuse) angles, each named.",
    "2. No. Two right angles already use 180 degrees, so the third angle " +
    "would be nothing and the sides would never meet.",
    "3. The four angles of a four-sided shape must total 360 degrees, so any " +
    "acute, acute, obtuse and reflex set that adds to 360 works.",
    "4. A full turn is 360 degrees. You finish facing the same way, but the " +
    "turn still happened."],
};

S4.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S4, "mild",
    "Your Turn (Mild) - the first problem is done for you", top);
  y = V.stepsStrip(doc, M, y, CW, S4.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 64, (d, ix, iy, iw) => {
    V.turnDial(d, ix + 30, iy + 22, 20, 0.5);
    L.txt(d, "You face the front, then turn until you face the back wall.",
      ix + 72, iy + 2, iw - 84, { size: 8.5 });
    L.bold(d, "That is a half turn. The angle is a straight angle.",
      ix + 72, iy + 22, iw - 84, { size: 9.5, color: C.ANSWER });
  }) + 6;

  y = V.wordBank(doc, M, y, CW,
    ["quarter turn", "half turn", "full turn", "right angle"], { h: 21 }) + 6;

  L.bold(doc, "a)  Draw the turn on the dial, then write its name.", M, y, CW,
    { size: 9 });
  y += 12;

  const cell = CW / 3;
  const prompts = [
    "You face north, then face south.",
    "The minute hand goes from 12 to 3.",
    "A spinner goes all the way round.",
  ];
  prompts.forEach((prompt, i) => {
    const cx = M + cell * i;
    L.bold(doc, "(" + "abc"[i] + ")  " + prompt, cx + 2, y, cell - 8,
      { size: 8 });
    V.turnDial(doc, cx + cell / 2, y + 46, 21, 0, { blank: true });
    L.bold(doc, "Name:", cx + 4, y + 72, 30, { size: 7.5, nowrap: true });
    L.rule(doc, cx + 34, y + 81, cell - 42, "#5A625F");
  });
  y += 92;

  L.bold(doc, "b)  Mark every right angle on this shape with a small square.",
    M, y, CW, { size: 9 });
  V.polygon(doc, [[M + 30, y + 20], [M + 110, y + 20], [M + 140, y + 66],
    [M + 30, y + 66]], { lw: 1.6 });
  L.txt(doc, "Use your paper tester on each corner before you mark it.",
    M + 165, y + 34, CW - 175, { size: 8.5 });
  return guardHalf(top, y + 78, "S4 scaffold half");
};

S4.scaffold = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S4.scaffoldHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S4, "mild");
  guard(last, "S4 scaffold");
};

S4.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S4, "spicy",
    "Extension (Spicy) - construct, measure and justify", top);

  L.rrect(doc, M, y, CW, 74, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: construct an angle, then justify its name.",
    M + 8, y + 5, CW - 16, { size: 9, color: C.BLUE });
  V.protractor(doc, M + 70, y + 62, 32, { arm: 140, reading: null });
  flowLines(doc, [
    "To construct: draw one arm, put the middle of the protractor on the",
    "vertex, mark the degrees, then join the mark to the vertex.",
    "To justify: say what you compared it to.",
    "This one reads 140, which is between 90 and 180, so it is obtuse.",
  ], M + 126, y + 18, CW - 138, 8.5, 3);
  y += 82;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Construct angles of 35, 90 and 140 degrees. Name each " +
    "one and say how you know.", M, y, CW, { label: "Names:" });
  y = qLines(doc, "2.", "Can a triangle have two right angles? Draw your " +
    "attempt and explain what goes wrong.", M, y, CW, 2, 16);
  y = qSlot(doc, "3.", "Design a four-sided shape with angles that are acute, " +
    "acute, obtuse and reflex. Measure them to prove it.", M, y, CW,
    { label: "Total:" });
  y = qLines(doc, "4.", "Is a full turn the same as no turn at all? Explain " +
    "your answer.", M, y, CW, 2, 16);

  return guardHalf(top, y + 4, "S4 extension half");
};

S4.extension = function (doc) {
  let last = 0;
  HALF_TOPS.forEach((top) => { last = S4.extensionHalf(doc, top); });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S4, "spicy");
  guard(last, "S4 extension");
};

// ===========================================================================
// Answer key - all three tiers on one page, plus the teacher's Watch for
// ===========================================================================

function tierBlock(doc, y, label, color, answers) {
  let cy = L.section(doc, label, M, y, CW, color);
  cy += 2;
  answers.forEach((line) => {
    const h = L.measure(doc, line, CW - 16, { size: 9.5 });
    L.txt(doc, line, M + 12, cy, CW - 16, { size: 9.5 });
    cy += h + 5;
  });
  return cy + 8;
}

function answerKey(doc, S) {
  let y = pageTop(doc, S, "key", "Answers for the Mild, Core and Spicy sets");

  y = tierBlock(doc, y, "Mild - Enabling Scaffold  (Level 2)", C.MILD,
    S.mildAnswers);
  y = tierBlock(doc, y, "Core - the Your Turn slides  (Levels 3 and 4)", C.CORE,
    S.coreAnswers);
  y = tierBlock(doc, y, "Spicy - Extension  (Level 5)", C.SPICY, S.spicyAnswers);

  const wfH = L.measure(doc, S.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24,
    { size: 10, color: C.SPICY });
  L.txt(doc, S.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;

  L.txt(doc, "The Core answers above cover both the Your Turn slides and " +
    "the printed Practice sheet - the sheet carries the same task with more " +
    "questions and more working space.", M, y, CW,
    { size: 8.5, color: C.CHALK_MID });
  y += 28;

  L.callout(doc, S.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S, "key");
  guardCallout(y, "S" + S.n + " answer key");
}

// ===========================================================================
// Build
// ===========================================================================

const ASSESS = CORE.attach({
  S1: S1, S2: S2, S3: S3, S4: S4, pageTop: pageTop, pageBottom: pageBottom,
  qSlot: qSlot, qLines: qLines, flowLines: flowLines,
  guardCallout: guardCallout, CALLOUT_Y: CALLOUT_Y,
});

const JOBS = [];
[S1, S2, S3, S4].forEach((S) => {
  JOBS.push(["Session " + S.n + " " + PRACTICE_NAME[S.n] + ".pdf",
    (d) => S.practice(d)]);
  JOBS.push(["Session " + S.n + " Enabling Scaffold.pdf", (d) => S.scaffold(d)]);
  JOBS.push(["Session " + S.n + " Extension.pdf", (d) => S.extension(d)]);
  JOBS.push(["Session " + S.n + " Answer Key.pdf", (d) => answerKey(d, S)]);
});
// The assessment runs to two pages by design; the rubric is one.
JOBS.push(["Session 4 Angles Assessment.pdf", (d) => ASSESS.build(d), 2]);
JOBS.push(["Session 4 Assessment Rubric.pdf", (d) => ASSESS.rubric(d)]);

(async () => {
  for (const [name, fn, expected] of JOBS) {
    const doc = L.newDoc(name.replace(".pdf", ""));
    fn(doc);
    const pages = doc.bufferedPageRange().count;
    const want = expected || 1;
    if (pages !== want) {
      warnings.push("PAGE COUNT in " + name + " -> " + pages + ", expected " +
        want);
    }
    try {
      await L.writeDoc(doc, path.join(OUT, name));
      console.log("  " + name + (pages === want ? "" : "   [" + pages + " pages]"));
    } catch (err) {
      if (err && err.code === "EBUSY") {
        warnings.push("LOCKED, not rewritten: " + name + " (close it and re-run)");
        console.log("  " + name + "   [LOCKED - skipped]");
      } else { throw err; }
    }
  }
  if (warnings.length) {
    console.log("\nLAYOUT WARNINGS:");
    warnings.forEach((w) => console.log("  " + w));
    process.exitCode = 1;
  } else {
    console.log("\n" + JOBS.length + " PDFs written to " + OUT);
  }
})();
