/**
 * Week 9 - Measurement: Capacity (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Week9_Measurement_Capacity/
 *              "Sessions 1-3, Week 9 -  Measurement_ Capacity.pptx"
 *
 * Every sheet IS that session's "Your turn" (You Do) task, lifted from the
 * slide, using its own mild / warm / spicy split:
 *
 *   Session 1  litres, millilitres and the jug scale
 *     mild  choose mL or L, then read jugs that sit on a labelled line
 *     warm  five unit choices, four readings, one benchmark estimate
 *     spicy justify each unit choice, find and explain a reading error
 *   Session 2  reading between the marks
 *     mild  the spaces are numbered and the counting on is started
 *     warm  three interval questions, four readings, one halfway
 *     spicy spaces of 250 mL, and write the method out for a Year 3
 *   Session 3  litres and millilitres together
 *     mild  write three jugs both ways, then order three
 *     warm  four both-ways, one comparison, order four
 *     spicy order mixed units, and a multi-step problem
 *
 * The Session 1 and 3 scaffolds print two-up: the models are pre-drawn and the
 * answers are short, so a half page still leaves room to write. The Session 2
 * scaffold stays full page - the numbered spaces and the counting-on need the
 * height of a full jug.
 *
 * Usage:  node builds/build_catch_capacity_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const V = require("./_catch_cap_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Week9_Measurement_Capacity", "Resources");

const warnings = [];

/** Content must stay on the page. */
function guard(y, label) {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
  return y;
}

/**
 * For a sheet that ends in a callout bar: the bar is pushed down to clear the
 * content, so the content has to finish early enough that the bar still lands
 * above the footer rule.
 */
function guardCallout(y, label) {
  guard(y, label);
  if (y > 770) {
    warnings.push("CALLOUT CLASH " + label + " -> content ends y=" +
      y.toFixed(1) + ", callout would run into the footer");
  }
  return y;
}

// -- page furniture ---------------------------------------------------------

const SHEET_LABEL = { core: "Practice Sheet", mild: "Enabling Scaffold",
  spicy: "Extension", key: "Answer Key" };

function pageTop(doc, S, tier, subtitle) {
  let y = L.header(doc, {
    title: "Session " + S.n + "   |   " + S.topic,
    subtitle: subtitle, tier: tier,
  });
  // The answer key is the teacher's copy, so it needs no name rule.
  if (tier !== "key") y = L.nameDate(doc, M, y, CW);
  return y + 8;
}

function pageBottom(doc, S, tier) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " +
    SHEET_LABEL[tier] + "  |  " + YEAR + "  |  CATCH");
}

/** Stack explanation lines, measuring each so a wrapped line cannot collide. */
function flowLines(doc, lines, x, y, w, size, gap) {
  let cy = y;
  lines.forEach((line) => {
    const h = L.measure(doc, line, w, { size: size });
    L.txt(doc, line, x, cy, w, { size: size });
    cy += h + (gap == null ? 4 : gap);
  });
  return cy;
}

/** A numbered prompt with ruled lines under it. */
function qLines(doc, tag, prompt, x, y, w, lines, gap) {
  L.bold(doc, tag, x, y, 20, { size: 10 });
  const h = L.measure(doc, prompt, w - 20, { size: 10, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 20, y, w - 20, { size: 10 });
  return L.writingLines(doc, x + 20, y + h + 1, w - 20, lines, gap || 20);
}

/** A numbered prompt with an open working box under it. */
function qBox(doc, tag, prompt, x, y, w, boxH, boxLabel) {
  L.bold(doc, tag, x, y, 20, { size: 10 });
  const h = L.measure(doc, prompt, w - 20, { size: 10, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 20, y, w - 20, { size: 10 });
  L.workingBox(doc, x + 20, y + h + 5, w - 20, boxH,
    boxLabel || "Show your working here");
  return y + h + 9 + boxH;
}

// ===========================================================================
// Session 1 : litres, millilitres and the jug scale
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Litres, Millilitres and Jugs",
  practiceName: "Litres Millilitres and Jugs Practice",
  steps: ["First: choose mL or L.", "Next: read each jug.",
    "Then: write the unit every time."],
  callout: "Small = mL.   Large = L.   1 L = 1000 mL.",
  watchFor: "Readings written with no unit - ask '400 what?'. Also students " +
    "who choose the unit by how important the item sounds rather than how " +
    "much it holds: medicine gets litres, a bucket gets millilitres.",
};

S1.worked = function (doc, x, y, w) {
  V.jug(doc, x + 52, y + 2, 46, 92, { hi: 1000, major: 200, level: 400,
    unit: "mL", labelSize: 7, pointer: true });
  L.bold(doc, "Read the jug", x + 175, y + 2, w - 175, { size: 10.5 });
  const ey = flowLines(doc, [
    "1.  Stand it on a flat table.",
    "2.  Get your eyes level with the water.",
    "3.  Trace the water across to the number.",
  ], x + 175, y + 20, w - 175, 9);
  L.bold(doc, "400 mL", x + 175, ey + 4, w - 175,
    { size: 13, color: C.ANSWER });
  return y + 122;
};

S1.units = [["1.", "a teaspoon of medicine", "mL"], ["2.", "a full bathtub", "L"],
  ["3.", "a can of soft drink", "mL"], ["4.", "a watering can", "L"],
  ["5.", "one drop from an eye dropper", "mL"]];

S1.readings = [["1.", 200], ["2.", 600], ["3.", 800], ["4.", 400]];

S1.practice = function (doc) {
  let y = pageTop(doc, S1, "core", "Your Turn - choose the unit, then read the jug");
  y = V.stepsStrip(doc, M, y, CW, S1.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 138, (d, ix, iy, iw) => S1.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Choose the unit", M, y, CW, C.CORE);
  y = L.instruction(doc, "Circle mL or L for each one. Think about how much it " +
    "holds, not how important it sounds.", M, y, CW);
  y += 4;
  S1.units.forEach((q, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const cx = M + col * (CW / 2);
    const ry = y + row * 22;
    L.bold(doc, q[0] + "  " + q[1], cx, ry, CW / 2 - 70, { size: 9.5 });
    L.bold(doc, "mL      L", cx + CW / 2 - 66, ry, 58,
      { size: 10.5, color: C.BLUE, nowrap: true });
  });
  y += 76;

  y = L.section(doc, "Part 2 - Read each jug", M, y, CW, C.CORE);
  y = L.instruction(doc, "Every water level sits on a labelled line. Write the " +
    "reading with its unit.", M, y, CW);
  y += 6;
  S1.readings.forEach((q, i) => {
    const cx = M + i * (CW / 4);
    L.bold(doc, q[0], cx, y, 16, { size: 10 });
    V.jug(doc, cx + 46, y + 4, 40, 92, { hi: 1000, major: 200, level: q[1],
      labelSize: 6.5, handle: false });
    L.bold(doc, "Reading:", cx + 8, y + 102, 60, { size: 8.5, nowrap: true });
    L.rule(doc, cx + 8, y + 118, CW / 4 - 26, "#5A625F");
  });
  y += 132;

  y = L.section(doc, "Part 3 - Estimate with the benchmark", M, y, CW, C.CORE);
  V.bottle(doc, M + 6, y + 6, 40, 66, "our benchmark", "600 mL");
  y = qLines(doc, "6.", "About how much does a lunchbox drink bottle hold? " +
    "Name the benchmark you compared it to.", M + 70, y, CW - 70, 2);

  L.callout(doc, S1.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S1, "core");
  guardCallout(y, "S1 practice");
};

S1.scaffoldHalf = function (doc, top) {
  let y = L.header(doc, {
    title: "Session 1 - " + S1.topic,
    subtitle: "Your Turn (Mild) - the first jug is read for you",
    tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  y += 15;
  y = V.stepsStrip(doc, M, y, CW, S1.steps, { size: 7, h: 14 }) + 6;

  // "Like this:" model - filled in, green, above the identical blank rows.
  const modelH = 96;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  V.jug(doc, M + 96, y + 12, 38, 74, { hi: 1000, major: 200, level: 400,
    labelSize: 6.5, handle: false, pointer: true });
  L.txt(doc, "Trace the water across to the number beside it.", M + 176, y + 24,
    CW - 190, { size: 8.5 });
  L.bold(doc, "It reads 400 mL.", M + 176, y + 48, CW - 190,
    { size: 10, color: C.ANSWER });
  y += modelH + 8;

  L.bold(doc, "a)  Circle the unit.", M, y, CW, { size: 9 });
  y += 13;
  [["a teaspoon", "mL      L"], ["a bucket", "mL      L"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    L.bold(doc, q[0], cx + 10, y, 120, { size: 9 });
    L.bold(doc, q[1], cx + 130, y, 70,
      { size: 10, color: C.BLUE, nowrap: true });
  });
  y += 22;

  L.bold(doc, "b)  Read each jug. Write the unit too.", M, y, CW, { size: 9 });
  y += 12;
  [200, 600].forEach((level, i) => {
    const cx = M + i * (CW / 2);
    V.jug(doc, cx + 48, y, 38, 78, { hi: 1000, major: 200, level: level,
      labelSize: 6.5, handle: false, pointer: true });
    L.bold(doc, "Reading:", cx + 130, y + 28, 54, { size: 8.5, nowrap: true });
    L.rule(doc, cx + 130, y + 46, CW / 2 - 152, "#5A625F");
  });
  return y + 92;
};

S1.scaffold = function (doc) {
  let last = 0;
  [24, 428].forEach((top) => { last = S1.scaffoldHalf(doc, top); });
  L.cutLine(doc, 416);
  pageBottom(doc, S1, "mild");
  guard(last, "S1 scaffold");
};

S1.extension = function (doc) {
  let y = pageTop(doc, S1, "spicy",
    "Your Turn (Spicy) - justify the unit and find the error");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: read what is actually there.", "Next: check it against a benchmark.",
      "Then: explain what went wrong."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 138, (d, ix, iy, iw) => {
    V.jug(d, ix + 52, iy + 2, 46, 92, { hi: 1000, major: 200, level: 600,
      unit: "mL", labelSize: 7, pointer: true });
    L.bold(d, "Someone read this jug as 800 mL", ix + 175, iy + 2, iw - 175,
      { size: 10.5 });
    const ey = flowLines(d, [
      "The water sits on the 600 line, not the 800 line.",
      "They read the label above the water instead of the one it touches.",
      "Trace straight across from the top of the water.",
    ], ix + 175, iy + 20, iw - 175, 9);
    L.bold(d, "It reads 600 mL.", ix + 175, ey + 4, iw - 175,
      { size: 12, color: C.ANSWER });
  }, "Worked example - find the reading error") + 12;

  y = L.section(doc, "Part 1 - Justify the unit", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Choose mL or L, then name a benchmark that makes your " +
    "choice sensible.", M, y, CW);
  y += 6;
  [["1.", "a bottle of medicine"], ["2.", "a fish tank"],
    ["3.", "a mug of tea"]].forEach((q) => {
    L.bold(doc, q[0] + "  " + q[1], M, y, 170, { size: 9.5 });
    L.bold(doc, "mL      L", M + 176, y, 62,
      { size: 10.5, color: C.BLUE, nowrap: true });
    L.bold(doc, "benchmark:", M + 252, y, 58, { size: 9, nowrap: true });
    L.rule(doc, M + 314, y + 12, CW - 320, "#5A625F");
    y += 26;
  });

  y = L.section(doc, "Part 2 - Find the error", M, y + 4, CW, C.SPICY);
  V.jug(doc, M + 20, y + 8, 42, 92, { hi: 1000, major: 200, level: 300,
    labelSize: 6.5, handle: false, pointer: true });
  y = qLines(doc, "4.", "Kai says this jug reads 400 mL. What has Kai done " +
    "wrong, and what does it really read?", M + 120, y, CW - 120, 3);
  y += 12;

  y = L.section(doc, "Part 3 - A problem to solve", M, y, CW, C.SPICY);
  y = qBox(doc, "5.", "A recipe needs 1 litre 500 millilitres of water. You only " +
    "have a 500 mL jug. How many full jugs will you need? Show how you know.",
  M, y, CW, 74, "Show your working here");

  L.callout(doc, "Read the water, not the nearest number.", M,
    Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S1, "spicy");
  guardCallout(y, "S1 extension");
};

S1.answers = {
  mild: ["a)  a teaspoon = mL     a bucket = L",
    "b)  200 mL     600 mL"],
  core: ["Part 1:  1. mL    2. L    3. mL    4. L    5. mL",
    "Part 2:  1. 200 mL    2. 600 mL    3. 800 mL    4. 400 mL",
    "Part 3:  6. About 600 mL. Accept 500 to 750 mL with a named benchmark - " +
      "the 600 mL bottle on the front bench is the one to look for."],
  spicy: ["Part 1:  1. mL - a bottle of medicine is smaller than one drink " +
      "bottle, so a few hundred millilitres.",
    "         2. L - a fish tank is many buckets, so tens of litres.",
    "         3. mL - a mug is less than a drink bottle, about 250 mL.",
    "Part 2:  4. Kai read the label ABOVE the water instead of the line the " +
      "water touches. It really reads 300 mL.",
    "Part 3:  5. Three full jugs. 1 L 500 mL is 1500 mL, and 1500 shared into " +
      "500s is 3. A student who answers 4 has probably rounded up out of " +
      "habit - send them back to count 500, 1000, 1500."],
};

// ===========================================================================
// Session 2 : reading between the marks
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Reading Between the Marks",
  practiceName: "Reading Between the Marks Practice",
  steps: ["First: count the spaces in one jump.",
    "Next: share to find one space.", "Then: start below and count on."],
  callout: "Count the SPACES. Share. Then count on.",
  watchFor: "Students who count each small line as 1 and read 300 mL as 201, " +
    "and students who grab the nearest big label. Insist the value of one " +
    "space is written down before any reading is made.",
};

S2.worked = function (doc, x, y, w) {
  // No pointer here - the brace on the counted space is the marker, and an
  // arrow in the same gutter would sit on top of it.
  V.jug(doc, x + 52, y + 2, 46, 92, { hi: 600, major: 200, minor: 2,
    level: 300, unit: "mL", labelSize: 7 });
  V.jugBrace(doc, x + 52, y + 2, 46, 92, 0, 600, 200, 300, "1 space = 100 mL",
    { size: 7 });
  L.bold(doc, "What does this jug read?", x + 195, y + 2, w - 195,
    { size: 10.5 });
  const ey = flowLines(doc, [
    "1.  One big jump (200 to 400) is split into 2 spaces.",
    "2.  Share it: 200 divided by 2 = 100 mL per space.",
    "3.  Start at the label below (200) and count on one space.",
  ], x + 195, y + 20, w - 195, 9);
  L.bold(doc, "300 mL", x + 195, ey + 4, w - 195,
    { size: 13, color: C.ANSWER });
  return y + 110;
};

S2.intervals = [
  ["a)", { hi: 400, major: 200, minor: 2 }, "2 spaces", "100 mL"],
  ["b)", { hi: 1000, major: 500, minor: 5 }, "5 spaces", "100 mL"],
  ["c)", { hi: 400, major: 200, minor: 4 }, "4 spaces", "50 mL"],
];

S2.readings = [
  ["1.", { hi: 1000, major: 200, minor: 2, level: 500 }, "500 mL"],
  ["2.", { hi: 1000, major: 200, minor: 2, level: 700 }, "700 mL"],
  ["3.", { hi: 1000, major: 500, minor: 5, level: 800 }, "800 mL"],
  ["4.", { hi: 400, major: 200, minor: 4, level: 250 }, "250 mL"],
];

S2.practice = function (doc) {
  let y = pageTop(doc, S2, "core", "Your Turn - read between the marks");
  y = V.stepsStrip(doc, M, y, CW, S2.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 138, (d, ix, iy, iw) => S2.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - What is one small space worth?", M, y, CW, C.CORE);
  y = L.instruction(doc, "Count the spaces inside one big jump, then share the " +
    "jump between them.", M, y, CW);
  y += 6;
  S2.intervals.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, q[0], cx, y, 16, { size: 10 });
    V.jug(doc, cx + 42, y + 4, 38, 84, Object.assign({ labelSize: 6.5,
      handle: false }, q[1]));
    L.bold(doc, "Spaces: ____", cx + 94, y + 22, 76, { size: 8.5, nowrap: true });
    L.bold(doc, "One space =", cx + 94, y + 44, 76, { size: 8.5, nowrap: true });
    L.rule(doc, cx + 94, y + 62, CW / 3 - 108, "#5A625F");
  });
  y += 102;

  y = L.section(doc, "Part 2 - Read each jug", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write the space value first, then the reading. Do not " +
    "do it in your head.", M, y, CW);
  y += 6;
  S2.readings.forEach((q, i) => {
    const cx = M + i * (CW / 4);
    L.bold(doc, q[0], cx, y, 16, { size: 10 });
    V.jug(doc, cx + 40, y + 4, 38, 88, Object.assign({ labelSize: 6.5,
      handle: false, pointer: true }, q[1]));
    L.bold(doc, "One space:", cx + 6, y + 100, 70, { size: 8, nowrap: true });
    L.rule(doc, cx + 62, y + 112, CW / 4 - 78, "#5A625F");
    L.bold(doc, "Reading:", cx + 6, y + 118, 70, { size: 8, nowrap: true });
    L.rule(doc, cx + 55, y + 130, CW / 4 - 71, "#5A625F");
  });
  y += 146;

  y = L.section(doc, "Part 3 - Explain it", M, y, CW, C.CORE);
  y = qLines(doc, "5.", "How do you work out what one small space on a jug is " +
    "worth?", M, y, CW, 2);

  L.callout(doc, S2.callout, M, Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S2, "core");
  guardCallout(y, "S2 practice");
};

S2.scaffold = function (doc) {
  let y = pageTop(doc, S2, "mild",
    "Your Turn (Mild) - the spaces are numbered for you");
  y = V.stepsStrip(doc, M, y, CW, S2.steps) + 9;

  // A 0-600 scale so one space is tall enough to brace and number legibly.
  // No pointers on this sheet - the numbered braces sit in the same gutter.
  const JH = 110;
  const modelH = JH + 24;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 10, y + 7, 70, { size: 9.5, color: C.ANSWER });
  V.jug(doc, M + 96, y + 12, 42, JH, { hi: 600, major: 200, minor: 2,
    level: 300, labelSize: 7, handle: false });
  V.jugBrace(doc, M + 96, y + 12, 42, JH, 0, 600, 200, 300, "1",
    { size: 8, handle: false });
  V.jugBrace(doc, M + 96, y + 12, 42, JH, 0, 600, 300, 400, "2",
    { size: 8, handle: false });
  flowLines(doc, [
    "The water is inside the jump from 200 to 400.",
    "2 spaces share the 200, so one space is 100 mL.",
    "Start at 200, count on one space: 300.",
  ], M + 190, y + 24, CW - 204, 9, 8);
  L.bold(doc, "It reads 300 mL.", M + 190, y + 88, CW - 204,
    { size: 11, color: C.ANSWER });
  y += modelH + 12;

  y = L.section(doc, "Now your turn - the spaces are numbered", M, y, CW, C.MILD);
  y = L.instruction(doc, "Count the numbered spaces, share the big jump, then " +
    "count on to the water.", M, y, CW);
  y += 8;

  [["a)", 500, 400], ["b)", 100, 0]].forEach((q) => {
    V.jug(doc, M + 46, y, 42, JH, { hi: 600, major: 200, minor: 2,
      level: q[1], labelSize: 7, handle: false });
    L.bold(doc, q[0], M, y + JH / 2 - 6, 20, { size: 10 });
    V.jugBrace(doc, M + 46, y, 42, JH, 0, 600, q[2], q[2] + 100, "1",
      { size: 8, handle: false });
    V.jugBrace(doc, M + 46, y, 42, JH, 0, 600, q[2] + 100, q[2] + 200, "2",
      { size: 8, handle: false });
    L.bold(doc, "Spaces: ____", M + 190, y + 18, 90, { size: 9.5, nowrap: true });
    L.bold(doc, "One space = ______", M + 190, y + 46, 140,
      { size: 9.5, nowrap: true });
    L.bold(doc, "Reading:", M + 190, y + 74, 54, { size: 9.5, nowrap: true });
    L.rule(doc, M + 248, y + 89, 150, "#5A625F");
    y += JH + 14;
  });

  y = qLines(doc, "c)", "How did you work out what one small space was worth?",
    M, y, CW, 2);

  L.callout(doc, "Count the SPACES, not the lines.", M,
    Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S2, "mild");
  guardCallout(y, "S2 scaffold");
};

S2.extension = function (doc) {
  let y = pageTop(doc, S2, "spicy",
    "Your Turn (Spicy) - finer scales and writing the method");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: count the spaces.", "Next: share to find one space.",
      "Then: read, and explain your method."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 138, (d, ix, iy, iw) => {
    V.jug(d, ix + 52, iy + 2, 46, 92, { hi: 1000, major: 500, minor: 2,
      level: 750, unit: "mL", labelSize: 7 });
    V.jugBrace(d, ix + 52, iy + 2, 46, 92, 0, 1000, 500, 750,
      "1 space = 250 mL", { size: 7 });
    L.bold(d, "A jug with only two spaces per jump", ix + 195, iy + 2, iw - 195,
      { size: 10.5 });
    const ey = flowLines(d, [
      "The labels only go up in 500, and there is one line in between.",
      "2 spaces share the 500, so each space is 250 mL.",
      "Start at 500 and count on one space: 750.",
    ], ix + 195, iy + 20, iw - 195, 9);
    L.bold(d, "750 mL", ix + 195, ey + 4, iw - 195,
      { size: 12, color: C.ANSWER });
  }, "Worked example - the spaces are not always 100 mL") + 12;

  y = L.section(doc, "Part 1 - Finer scales", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Work out one space first. Write it down before you " +
    "read.", M, y, CW);
  y += 6;
  [["1.", { hi: 1000, major: 500, minor: 2, level: 250 }],
    ["2.", { hi: 1000, major: 500, minor: 4, level: 625 }]]
    .forEach((q, i) => {
      const cx = M + i * (CW / 2);
      L.bold(doc, q[0], cx, y, 16, { size: 10 });
      V.jug(doc, cx + 46, y + 4, 42, 96, Object.assign({ labelSize: 6.5,
        handle: false, pointer: true }, q[1]));
      L.bold(doc, "One space = ______", cx + 130, y + 26, 130,
        { size: 9, nowrap: true });
      L.bold(doc, "Reading:", cx + 130, y + 54, 54, { size: 9, nowrap: true });
      L.rule(doc, cx + 130, y + 72, CW / 2 - 150, "#5A625F");
    });
  y += 116;

  y = L.section(doc, "Part 2 - Explain the method", M, y, CW, C.SPICY);
  y = qLines(doc, "3.", "Write instructions a Year 3 student could follow to " +
    "read any jug where the water lands between the marks.", M, y, CW, 3);

  y = L.section(doc, "Part 3 - A problem to solve", M, y + 4, CW, C.SPICY);
  y = qBox(doc, "4.", "A jug is marked every 500 mL with three lines in between. " +
    "What is one space worth? Explain how you know.", M, y, CW, 62,
  "Show your thinking here");

  L.callout(doc, "The number of spaces changes. Work it out every time.", M,
    Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S2, "spicy");
  guardCallout(y, "S2 extension");
};

S2.answers = {
  mild: ["Model: 2 spaces, one space = 100 mL, reads 300 mL",
    "a)  2 spaces, one space = 100 mL, reads 500 mL",
    "b)  2 spaces, one space = 100 mL, reads 100 mL",
    "c)  Count the spaces inside one big jump, then share the jump between " +
      "them."],
  core: ["Part 1:  a) 2 spaces, 100 mL    b) 5 spaces, 100 mL    " +
      "c) 4 spaces, 50 mL",
    "Part 2:  1. one space 100 mL, reads 500 mL",
    "         2. one space 100 mL, reads 700 mL",
    "         3. one space 100 mL, reads 800 mL",
    "         4. one space 50 mL, reads 250 mL",
    "Part 3:  5. Count the spaces inside one big jump, then share the value of " +
      "that jump between them. Do not count the lines."],
  spicy: ["Part 1:  1. one space = 250 mL, reads 250 mL",
    "         2. one space = 125 mL, reads 625 mL",
    "Part 2:  3. Look for: find the unit; count the SPACES inside one big " +
      "jump; share the jump between the spaces to get one space; start at the " +
      "label below the water and count on; write the unit.",
    "Part 3:  4. Three lines in between makes four spaces, so 500 divided by " +
      "4 is 125 mL per space."],
};

// ===========================================================================
// Session 3 : litres and millilitres together
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Litres and Millilitres Together",
  practiceName: "Litres and Millilitres Together Practice",
  steps: ["First: read each jug in mixed units.",
    "Next: write it as a decimal.", "Then: compare and order."],
  callout: "1 L = 1000 mL.  Same unit before you compare.",
  watchFor: "Students who read the .5 as 5 mL or 50 mL, and students who order " +
    "mixed units by the bare number so 1 L comes out smallest. Insist the " +
    "conversion is written down before any ordering.",
};

S3.worked = function (doc, x, y, w) {
  V.jug(doc, x + 46, y + 2, 44, 96, { hi: 3, major: 1, minor: 2, level: 1.5,
    unit: "litres", labelSize: 8, pointer: true });
  V.tenthsBar(doc, x + 175, y + 4, 150, 15, 5, "one litre = ten strips of 100 mL");
  L.bold(doc, "The same jug, two ways", x + 175, y + 36, w - 175, { size: 10.5 });
  const ey = flowLines(doc, [
    "One whole litre, and half a litre more.",
    "Half a litre is 5 strips, which is 500 mL.",
  ], x + 175, y + 52, w - 175, 9);
  V.equalsRow(doc, x + 175, ey + 2, w - 185, "1 L 500 mL", "1.5 L",
    { size: 13 });
  return y + 116;
};

S3.bothWays = [
  ["1.", 1.5, "1 L 500 mL", "1.5 L"],
  ["2.", 2.5, "2 L 500 mL", "2.5 L"],
  ["3.", 0.5, "0 L 500 mL", "0.5 L"],
];

S3.practice = function (doc) {
  let y = pageTop(doc, S3, "core", "Your Turn - both ways, then compare and order");
  y = V.stepsStrip(doc, M, y, CW, S3.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 138, (d, ix, iy, iw) => S3.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Write each jug both ways", M, y, CW, C.CORE);
  y = L.instruction(doc, "Mixed units first, then the same amount as a decimal.",
    M, y, CW);
  y += 6;
  S3.bothWays.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, q[0], cx, y, 16, { size: 10 });
    V.jug(doc, cx + 44, y + 4, 40, 88, { hi: 3, major: 1, minor: 2,
      level: q[1], labelSize: 7.5, handle: false, pointer: true });
    L.bold(doc, "____ L ____ mL", cx + 8, y + 100, CW / 3 - 20,
      { size: 9.5, align: "center" });
    L.bold(doc, "=  ______ L", cx + 8, y + 118, CW / 3 - 20,
      { size: 9.5, align: "center" });
  });
  y += 142;

  y = L.section(doc, "Part 2 - Read both, then compare", M, y, CW, C.CORE);
  // Container letters go ABOVE each jug - the scale labels own the gutter to
  // the left of it.
  [["P", 400, 0], ["Q", 700, 140]].forEach((j) => {
    const jx = M + 46 + j[2];
    L.bold(doc, "Container " + j[0], jx - 42, y + 2, 100,
      { size: 9.5, nowrap: true });
    V.jug(doc, jx, y + 16, 40, 82, { hi: 1000, major: 200, minor: 2,
      level: j[1], labelSize: 6.5, handle: false, pointer: true });
  });
  L.bold(doc, "P reads", M + 250, y + 18, 60, { size: 9.5, nowrap: true });
  L.rule(doc, M + 308, y + 32, 90, "#5A625F");
  L.bold(doc, "Q reads", M + 250, y + 44, 60, { size: 9.5, nowrap: true });
  L.rule(doc, M + 308, y + 58, 90, "#5A625F");
  L.bold(doc, "Container ____ has more capacity than Container ____ .",
    M + 250, y + 74, CW - 256, { size: 9.5 });
  y += 112;

  y = L.section(doc, "Part 3 - Order from least to most", M, y, CW, C.CORE);
  y = L.instruction(doc, "600 mL,  1 L,  250 mL,  900 mL. Change them all to " +
    "millilitres first.", M, y, CW);
  y += 2;
  y = V.orderRow(doc, M + 16, y, CW - 32, ["", "", "", ""],
    { h: 26, gap: 16, low: "least", high: "most" }) + 4;

  L.callout(doc, S3.callout, M, Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S3, "core");
  guardCallout(y, "S3 practice");
};

S3.scaffoldHalf = function (doc, top) {
  let y = L.header(doc, {
    title: "Session 3 - " + S3.topic,
    subtitle: "Your Turn (Mild) - the strips are drawn for you",
    tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  y += 15;
  y = V.stepsStrip(doc, M, y, CW, S3.steps, { size: 7, h: 14 }) + 6;

  const modelH = 92;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  V.jug(doc, M + 82, y + 10, 36, 72, { hi: 3, major: 1, minor: 2, level: 1.5,
    labelSize: 6.5, handle: false, pointer: true });
  V.tenthsBar(doc, M + 170, y + 18, 130, 14, 5, "5 strips of 100 mL = 500 mL");
  L.bold(doc, "1 L 500 mL   =   1.5 L", M + 170, y + 58, 200,
    { size: 11, color: C.ANSWER });
  y += modelH + 8;

  L.bold(doc, "a)  Write each jug both ways. Shade the strips to match.",
    M, y, CW, { size: 9 });
  y += 12;
  [2.5, 0.5].forEach((level, i) => {
    const cx = M + i * (CW / 2);
    V.jug(doc, cx + 46, y, 36, 74, { hi: 3, major: 1, minor: 2, level: level,
      labelSize: 6.5, handle: false, pointer: true });
    V.tenthsBar(doc, cx + 112, y + 10, 100, 12, 0);
    L.bold(doc, "____ L ____ mL", cx + 112, y + 32, 130, { size: 9 });
    L.bold(doc, "=  ______ L", cx + 112, y + 50, 130, { size: 9 });
  });
  y += 84;
  L.bold(doc, "b)  Which is more, 1.5 L or 800 mL?", M, y, 230, { size: 9 });
  L.rule(doc, M + 232, y + 12, CW - 232, "#5A625F");
  return y + 22;
};

S3.scaffold = function (doc) {
  let last = 0;
  [24, 428].forEach((top) => { last = S3.scaffoldHalf(doc, top); });
  L.cutLine(doc, 416);
  pageBottom(doc, S3, "mild");
  guard(last, "S3 scaffold");
};

S3.extension = function (doc) {
  let y = pageTop(doc, S3, "spicy",
    "Your Turn (Spicy) - order mixed units and solve");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: put every amount in the same unit.", "Next: order them.",
      "Then: justify every step."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 118, (d, ix, iy, iw) => {
    L.bold(d, "Order:  1 L,  400 mL,  1500 mL", ix, iy, iw, { size: 10.5 });
    flowLines(d, [
      "They are not all in the same unit, so change the litres into " +
        "millilitres first. 1 L = 1000 mL.",
      "Now: 1000 mL, 400 mL, 1500 mL. In order: 400, 1000, 1500.",
    ], ix, iy + 18, iw, 9, 6);
    V.orderRow(d, ix + 30, iy + 62, iw - 60, ["400 mL", "1 L", "1500 mL"],
      { h: 22, size: 9, gap: 20, axis: false });
  }, "Worked example - convert first, then order") + 12;

  y = L.section(doc, "Part 1 - Order these", M, y, CW, C.SPICY);
  y = L.instruction(doc, "750 mL,  2 L,  250 mL,  1 L,  1200 mL. Change them " +
    "all to millilitres first.", M, y, CW);
  y += 2;
  y = V.orderRow(doc, M + 10, y, CW - 20, ["", "", "", "", ""],
    { h: 26, gap: 12, size: 8, low: "least", high: "most" }) + 8;
  y = qLines(doc, "1.", "What did you have to do before you could order them?",
    M, y, CW, 2);

  y = L.section(doc, "Part 2 - Is this right?", M, y + 4, CW, C.SPICY);
  y = qBox(doc, "2.", "Mia writes that 2.5 L is the same as 2 L 5 mL. Use the " +
    "ten strips to explain what she has confused, and what it should be.",
  M, y, CW, 66, "Draw the strips, then explain");

  y = L.section(doc, "Part 3 - A problem to solve", M, y + 4, CW, C.SPICY);
  y = qBox(doc, "3.", "A jug holds 2 L. It already has 750 mL of water in it. " +
    "How much more will fit? Give your answer in millilitres and in litres.",
  M, y, CW, 66, "Show your working here");

  L.callout(doc, "Same unit before you compare. Show the conversion.", M,
    Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S3, "spicy");
  guardCallout(y, "S3 extension");
};

S3.answers = {
  mild: ["Model: 1 L 500 mL = 1.5 L",
    "a)  First jug:  2 L 500 mL = 2.5 L, with 5 strips shaded.",
    "    Second jug: 0 L 500 mL = 0.5 L, with 5 strips shaded.",
    "b)  1.5 L is more. 1.5 L is 1500 mL, and 1500 is more than 800."],
  core: ["Part 1:  1. 1 L 500 mL = 1.5 L",
    "         2. 2 L 500 mL = 2.5 L",
    "         3. 0 L 500 mL = 0.5 L",
    "Part 2:  P reads 400 mL, Q reads 700 mL.",
    "         Container Q has more capacity than Container P.",
    "Part 3:  250 mL,  600 mL,  900 mL,  1 L   (250, 600, 900, 1000 mL)"],
  spicy: ["Part 1:  250 mL,  750 mL,  1 L,  1200 mL,  2 L",
    "         (250, 750, 1000, 1200, 2000 mL)",
    "1.  Change every amount into the same unit. You cannot compare litres " +
      "with millilitres until they match.",
    "Part 2:  2. Mia matched the 5 after the point to a 5 in the millilitres. " +
      "The .5 means five tenths of a litre, and a litre cut into ten strips " +
      "gives strips of 100 mL, so five of them is 500 mL. It should be " +
      "2 L 500 mL.",
    "Part 3:  3. 2 L is 2000 mL. 2000 - 750 = 1250 mL more will fit, which is " +
      "1 L 250 mL, or 1.25 L."],
};

// ===========================================================================
// Answer key
// ===========================================================================

function answerKey(doc, S) {
  let y = pageTop(doc, S, "key", "Teacher answers - all three tiers");

  [["Enabling Scaffold  (Mild)", C.MILD, S.answers.mild],
    ["Practice Sheet  (Core)", C.CORE, S.answers.core],
    ["Extension  (Spicy)", C.SPICY, S.answers.spicy]].forEach((block) => {
    y = L.section(doc, block[0], M, y, CW, block[1]);
    block[2].forEach((line) => {
      const h = L.measure(doc, line, CW - 26, { size: 9.5 });
      L.txt(doc, line, M + 20, y, CW - 26, { size: 9.5, color: C.ANSWER });
      y += h + 3;
    });
    y += 12;
  });

  const wfH = L.measure(doc, S.watchFor, CW - 20, { size: 9 }) + 30;
  L.rrect(doc, M, y, CW, wfH, 4, "#F1F4F3", C.CHALK, 1);
  L.bold(doc, "Watch for", M + 10, y + 8, 80, { size: 9.5, color: C.CHALK });
  L.txt(doc, S.watchFor, M + 10, y + 22, CW - 20, { size: 9, color: C.CHALK_MID });
  y += wfH + 8;

  pageBottom(doc, S, "key");
  guard(y, "S" + S.n + " answer key");
}

// ===========================================================================
// Build
// ===========================================================================

const JOBS = [];
[S1, S2, S3].forEach((S) => {
  JOBS.push(["Session " + S.n + " " + S.practiceName + ".pdf", (d) => S.practice(d)]);
  JOBS.push(["Session " + S.n + " Enabling Scaffold.pdf", (d) => S.scaffold(d)]);
  JOBS.push(["Session " + S.n + " Extension.pdf", (d) => S.extension(d)]);
  JOBS.push(["Session " + S.n + " Answer Key.pdf", (d) => answerKey(d, S)]);
});

(async () => {
  for (const [name, fn] of JOBS) {
    const doc = L.newDoc(name.replace(".pdf", ""));
    fn(doc);
    const pages = doc.bufferedPageRange().count;
    if (pages !== 1) warnings.push("PAGE BREAK in " + name + " -> " + pages + " pages");
    try {
      await L.writeDoc(doc, path.join(OUT, name));
      console.log("  " + name + (pages === 1 ? "" : "   [" + pages + " pages]"));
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
