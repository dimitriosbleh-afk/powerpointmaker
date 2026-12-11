/**
 * Week 8 - Measurement: Mass (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Week8_Measurement_Mass/
 *              "Sessions 1-5, Week 8 -  Measurement_ Mass.pptx"
 *
 * Every sheet IS that session's "Your turn" (You Do) task, lifted from the
 * slide, using its own mild / warm / spicy split:
 *
 *   Session 1  comparing mass with balance scales
 *     mild  circle the heavier, count the cubes, more or fewer
 *     warm  three balances, two cube counts, the same-unit question
 *     spicy chain two balances into an order, reason about mixed units
 *   Session 2  grams and kilograms
 *     mild  sort light/heavy, then match to g or kg
 *     warm  read three packets, choose the unit five times, one estimate
 *     spicy order mixed masses, judge whether a claim is sensible
 *   Session 3  reading scales with labelled marks
 *     mild  one mark is worth ..., then read four pointers
 *     warm  three interval questions, five readings, two in kg
 *     spicy mixed g and kg, design and label your own scale
 *   Session 4  reading between the marks
 *     mild  the gaps are numbered, share, then count on
 *     warm  three interval questions, four readings, whole-and-part kg
 *     spicy marks of 25 g, decimal readings, explain the method
 *   Session 5  converting grams, kilograms and milligrams
 *     mild  lighter or heavier than the bag, order two then three
 *     warm  four estimates, order four objects, choose the unit
 *     spicy order mixed units, justify every choice
 *
 * The Session 1, 2 and 5 scaffolds print two-up: the models are pre-drawn and
 * the answers are short, so a half page still leaves room to write. The
 * Session 3 and 4 scaffolds stay full page - a scale strip needs the width, and
 * the counting-on has to be written under it.
 *
 * Usage:  node builds/build_catch_mass_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const V = require("./_catch_mass_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const YEAR = "Year 3/4 Numeracy";

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Week8_Measurement_Mass", "Resources");

const CALLOUT_Y = 748;
const warnings = [];

/** Content must stay on the page. */
function guard(y, label) {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
  return y;
}

/**
 * For a sheet that ends in a callout bar: the bar is pushed down to clear the
 * content, so the content itself has to finish early enough that the bar still
 * lands above the footer rule.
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

function pageBottom(doc, S, tier) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " +
    SHEET_LABEL[tier] + "  |  " + YEAR + "  |  CATCH");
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

/** "reading: ______ " answer rule beside a drawn visual. */
function readingSlot(doc, x, y, w, label) {
  L.bold(doc, label || "Reading:", x, y, 48, { size: 9, nowrap: true });
  L.rule(doc, x + 50, y + 11, w - 50, "#5A625F");
  return y + 16;
}

// ===========================================================================
// Session 1 : comparing mass with balance scales
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Comparing Mass",
  practiceName: "Comparing Mass Practice",
  steps: ["First: circle the heavier object.", "Next: count the units.",
    "Then: answer the same-unit question."],
  callout: "Heavier goes DOWN. Use the SAME unit every time.",
  watchFor: "Students who circle the side that went UP - the up side looks " +
    "light and floaty, so it gets picked for a 'heavier' question. Send them " +
    "back to the worked example and ask which side is closer to the ground.",
};

S1.worked = function (doc, x, y, w) {
  V.balance(doc, x + 82, y + 4, { w: 108, tilt: "right", left: "pencil",
    right: "book", colH: 30, labelSize: 7.5 });
  L.bold(doc, "Which is heavier?", x + 180, y + 2, w - 180, { size: 10 });
  L.txt(doc, "The book side went DOWN, so the book is heavier. Circle the book.",
    x + 180, y + 18, w - 180, { size: 8.5 });
  const cy = V.cubes(doc, x + 180, y + 48, 6, { cell: 13, perRow: 6 });
  L.txt(doc, "The apple balanced 6 cubes, so the apple = 6 cubes.",
    x + 180, cy + 6, w - 180, { size: 8.5 });
  L.bold(doc, "Every cube must be the same.", x + 180, cy + 22, w - 180,
    { size: 9, color: C.ANSWER });
  return y + 100;
};

/** The three Part 1 balances, shared by the practice sheet and the answer key. */
S1.pairs = [
  ["a)", "feather", "marble", "right", "marble"],
  ["b)", "apple", "paperclip", "left", "apple"],
  ["c)", "cork", "rock", "right", "rock"],
];

S1.practice = function (doc) {
  let y = pageTop(doc, S1, "core", "Your Turn - compare mass with a balance");
  y = V.stepsStrip(doc, M, y, CW, S1.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 122, (d, ix, iy, iw) => S1.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Circle the heavier object", M, y, CW, C.CORE);
  y = L.instruction(doc, "Look at which side went DOWN. Circle the name of the " +
    "heavier object underneath.", M, y, CW);
  y += 4;
  const colW = CW / 3;
  S1.pairs.forEach((p, i) => {
    const cx = M + i * colW;
    L.bold(doc, p[0], cx, y, 20, { size: 10 });
    V.balance(doc, cx + colW / 2 - 4, y + 8, { w: 88, tilt: p[3], left: p[1],
      right: p[2], colH: 26, labelSize: 7, panW: 44 });
    L.txt(doc, p[1] + "        " + p[2], cx + 10, y + 84, colW - 20,
      { size: 9.5, align: "center" });
  });
  y += 104;

  y = L.section(doc, "Part 2 - Count the units", M, y, CW, C.CORE);
  y = L.instruction(doc, "Each object balanced these cubes. Write how many " +
    "cubes it took.", M, y, CW);
  y += 4;
  [["1.", "pencil", 4], ["2.", "glue stick", 7], ["3.", "orange", 9]]
    .forEach((q, i) => {
      const cx = M + i * (CW / 3);
      L.bold(doc, q[0] + "  the " + q[1], cx, y, CW / 3 - 12, { size: 10 });
      V.cubes(doc, cx + 14, y + 16, q[2], { cell: 13, perRow: 5 });
      L.bold(doc, "= ______ cubes", cx + 14, y + 50, CW / 3 - 26, { size: 10 });
    });
  y += 70;

  y = L.section(doc, "Part 3 - The same-unit question", M, y, CW, C.CORE);
  y = qLines(doc, "4.", "The same book balances 5 cubes OR 12 paperclips. Why " +
    "does it take more paperclips than cubes?", M, y, CW, 3);
  y = qLines(doc, "5.", "Sam measured a shoe with 3 cubes and 4 marbles mixed " +
    "together. Why can we not use his answer?", M, y + 6, CW, 3);

  L.callout(doc, S1.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S1, "core");
  guardCallout(y, "S1 practice");
};

S1.scaffoldHalf = function (doc, top) {
  let y = L.header(doc, {
    title: "Session 1 - " + S1.topic,
    subtitle: "Your Turn (Mild) - the balances are drawn for you",
    tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  y += 15;
  y = V.stepsStrip(doc, M, y, CW, S1.steps, { size: 7, h: 14 }) + 6;

  // "Like this:" model - filled in, green, directly above the identical rows.
  const modelH = 76;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  V.balance(doc, M + 118, y + 12, { w: 84, tilt: "right", left: "cork",
    right: "rock", colH: 20, labelSize: 7, panW: 42 });
  L.txt(doc, "The rock side is DOWN, so the rock is heavier.", M + 210, y + 20,
    CW - 220, { size: 8.5 });
  L.bold(doc, "cork        ( rock )", M + 210, y + 42, CW - 220,
    { size: 9.5, color: C.ANSWER });
  y += modelH + 8;

  L.bold(doc, "Circle the heavier object.", M, y, CW, { size: 9 });
  y += 13;
  [["a)", "feather", "marble", "right"], ["b)", "apple", "paperclip", "left"]]
    .forEach((p, i) => {
      const cx = M + i * (CW / 2);
      L.bold(doc, p[0], cx, y, 16, { size: 9 });
      V.balance(doc, cx + CW / 4, y + 6, { w: 80, tilt: p[3], left: p[1],
        right: p[2], colH: 18, labelSize: 7, panW: 40 });
      L.txt(doc, p[1] + "        " + p[2], cx + 8, y + 68, CW / 2 - 16,
        { size: 9.5, align: "center" });
    });
  y += 86;

  L.bold(doc, "c)  Count the cubes.  The pencil  =  ______ cubes", M, y, CW,
    { size: 9 });
  V.cubes(doc, M + 16, y + 14, 4, { cell: 13, perRow: 8 });
  y += 36;

  L.bold(doc, "d)  A rubber is LIGHTER than the pencil.", M, y, CW, { size: 9 });
  L.bold(doc, "     Will it need   MORE   or   FEWER   cubes?   (circle one)",
    M, y + 13, CW, { size: 9 });
  return y + 30;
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
    "Your Turn (Spicy) - order objects and reason about units");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: read both balances.", "Next: chain them into one order.",
      "Then: explain your reasoning."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 132, (d, ix, iy, iw) => {
    V.balance(d, ix + 74, iy + 2, { w: 96, tilt: "right", left: "cup",
      right: "jug", colH: 22, labelSize: 7, panW: 46 });
    V.balance(d, ix + 236, iy + 2, { w: 96, tilt: "right", left: "jug",
      right: "kettle", colH: 22, labelSize: 7, panW: 46 });
    L.txt(d, "The jug is in BOTH balances. That is the link.", ix, iy + 68,
      iw, { size: 9 });
    V.orderRow(d, ix + 40, iy + 80, iw - 80, ["cup", "jug", "kettle"],
      { h: 20, size: 8, gap: 18, axis: false });
  }, "Worked example - chain the balances together") + 12;

  y = L.section(doc, "Part 1 - Put all three in order", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Balance 1: the pencil is lighter than the book. " +
    "Balance 2: the book is lighter than the laptop.", M, y, CW);
  y += 2;
  y = V.orderRow(doc, M + 30, y, CW - 60, ["", "", ""], { h: 30, gap: 22 }) + 4;
  y = qLines(doc, "1.", "How did you know where the laptop went, without ever " +
    "weighing it against the pencil?", M, y, CW, 2);

  y = L.section(doc, "Part 2 - Same object, two units", M, y + 6, CW, C.SPICY);
  y = qBox(doc, "2.", "A rubber balances 6 cubes. The same rubber balances 15 " +
    "beads. Did the rubber get heavier? Draw or write to explain.", M, y, CW, 74,
  "Draw the two rows here, then explain");

  y = L.section(doc, "Part 3 - A tricky one", M, y + 6, CW, C.SPICY);
  y = qLines(doc, "3.", "A pencil case balances 8 cubes. A book balances 8 " +
    "marbles. Can you tell which is heavier? Explain why or why not.",
  M, y, CW, 3);

  L.callout(doc, "Same unit every time - or the count means nothing.", M,
    Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S1, "spicy");
  guardCallout(y, "S1 extension");
};

S1.answers = {
  mild: ["a)  marble    b)  apple", "c)  the pencil = 4 cubes",
    "d)  FEWER - lighter means less mass, so it takes fewer of the same unit."],
  core: ["Part 1:  a) marble    b) apple    c) rock",
    "Part 2:  1. the pencil = 4 cubes    2. the glue stick = 7 cubes",
    "         3. the orange = 9 cubes",
    "Part 3:  4. A paperclip is smaller than a cube, so it takes more of them " +
      "to balance the same book. The book did not change - only the unit did.",
    "         5. The units are mixed. 3 cubes and 4 marbles is not 7 of " +
      "anything, so the count does not describe the mass."],
  spicy: ["Part 1:  pencil  <  book  <  laptop.",
    "1.  The book appears in both balances. Pencil is lighter than book, and " +
      "book is lighter than laptop, so the pencil must also be lighter than " +
      "the laptop. The two comparisons chain together.",
    "Part 2:  2. No. A bead is smaller than a cube, so it takes more of them. " +
      "Both rows of units cover the same mass. Look for a drawing showing the " +
      "two rows the same total length.",
    "Part 3:  3. No. Cubes and marbles are different units, so 8 of one tells " +
      "you nothing about 8 of the other. You would have to measure both with " +
      "the same unit."],
};

// ===========================================================================
// Session 2 : grams and kilograms
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Grams and Kilograms",
  practiceName: "Grams and Kilograms Practice",
  steps: ["First: read the unit on each packet.", "Next: choose g or kg.",
    "Then: estimate with the benchmark."],
  callout: "Light -> g.   Heavy -> kg.   1000 g = 1 kg.",
  watchFor: "Students who reach for kilograms by default, whatever the object. " +
    "Ask the one-finger question: could you lift it with one finger? Also " +
    "watch for estimates with no benchmark named - that is a guess, not an " +
    "estimate.",
};

S2.worked = function (doc, x, y, w) {
  V.sortBoxes(doc, x, y, 236, 62,
    "one finger -> g", ["pencil, apple,", "strawberry"],
    "two hands -> kg", ["school bag,", "watermelon"], { gap: 12 });
  L.bold(doc, "Choose the unit: a school bag", x + 250, y, w - 250, { size: 10 });
  L.txt(doc, "It needs two hands, so kilograms.", x + 250, y + 16, w - 250,
    { size: 8.5 });
  V.benchmarkTile(doc, x + 250, y + 32, 84, 44, "Benchmark", "1 kg", "bag of rice");
  L.txt(doc, "The bag feels like about 4 of these, so about 4 kg.",
    x + 344, y + 40, w - 344, { size: 8.5 });
  L.bold(doc, "About 4 kg", x + 344, y + 62, w - 344,
    { size: 10, color: C.ANSWER });
  return y + 84;
};

S2.packets = [["a)", "Sugar", "1 kg", "kg"], ["b)", "Potato Chips", "175 g", "g"],
  ["c)", "Plain Flour", "2 kg", "kg"]];

S2.units = [["1.", "a strawberry", "g"], ["2.", "a dog", "kg"],
  ["3.", "a pencil", "g"], ["4.", "a watermelon", "kg"],
  ["5.", "a paperclip", "g"]];

S2.practice = function (doc) {
  let y = pageTop(doc, S2, "core", "Your Turn - choose grams or kilograms");
  y = V.stepsStrip(doc, M, y, CW, S2.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 106, (d, ix, iy, iw) => S2.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Read the unit on the packet", M, y, CW, C.CORE);
  y = L.instruction(doc, "Find the mass printed on each packet. Write g or kg " +
    "on the line.", M, y, CW);
  y += 4;
  S2.packets.forEach((p, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, p[0], cx, y, 16, { size: 10 });
    V.packet(doc, cx + 30, y, 78, 74, p[1], p[2], { nameSize: 7.5, massSize: 9 });
    L.bold(doc, "Unit:", cx + 18, y + 78, 32, { size: 9.5, nowrap: true });
    L.rule(doc, cx + 54, y + 90, CW / 3 - 74, "#5A625F");
  });
  y += 98;

  y = L.section(doc, "Part 2 - Choose the best unit", M, y, CW, C.CORE);
  y = L.instruction(doc, "Circle g or kg for each object.", M, y, CW);
  y += 4;
  S2.units.forEach((q, i) => {
    const col = i % 3;
    const row = Math.floor(i / 3);
    const cx = M + col * (CW / 3);
    const ry = y + row * 26;
    L.bold(doc, q[0] + "  " + q[1], cx, ry, CW / 3 - 62, { size: 9.5 });
    L.bold(doc, "g      kg", cx + CW / 3 - 60, ry, 54,
      { size: 10.5, color: C.BLUE, nowrap: true });
  });
  y += 54;

  y = L.section(doc, "Part 3 - Estimate with the benchmark", M, y, CW, C.CORE);
  V.benchmarkTile(doc, M, y + 4, 92, 48, "Benchmark", "1 kg", "bag of rice");
  L.bold(doc, "6.  About how heavy is a full school bag of books?", M + 104, y + 4,
    CW - 104, { size: 10 });
  L.bold(doc, "Heavier / lighter than the bag?", M + 104, y + 22, CW - 104,
    { size: 9 });
  L.rule(doc, M + 104, y + 42, CW - 116, "#5A625F");
  L.bold(doc, "My estimate:", M + 104, y + 48, 70, { size: 9, nowrap: true });
  L.rule(doc, M + 180, y + 66, CW - 192, "#5A625F");
  y += 78;
  y = qLines(doc, "7.", "Which benchmark did you compare it to?", M, y, CW, 1);
  y = qLines(doc, "8.", "Ben writes that his pet cat has a mass of 4 grams. " +
    "What has gone wrong, and what should it be?", M, y + 4, CW, 3);

  L.callout(doc, S2.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S2, "core");
  guardCallout(y, "S2 practice");
};

S2.scaffoldHalf = function (doc, top) {
  let y = L.header(doc, {
    title: "Session 2 - " + S2.topic,
    subtitle: "Your Turn (Mild) - the sorting boxes are drawn for you",
    tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  y += 15;
  y = V.stepsStrip(doc, M, y, CW, S2.steps, { size: 7, h: 14 }) + 6;

  const modelH = 62;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  L.txt(doc, "A strawberry lifts with ONE FINGER, so it goes in the grams box.",
    M + 72, y + 6, CW - 82, { size: 8.5 });
  L.bold(doc, "strawberry  ->  grams (g)", M + 72, y + 24, CW - 82,
    { size: 10, color: C.ANSWER });
  L.txt(doc, "A watermelon needs TWO HANDS, so it goes in the kilograms box.",
    M + 72, y + 40, CW - 82, { size: 8.5 });
  y += modelH + 8;

  L.bold(doc, "Write each object into the right box.", M, y, CW, { size: 9 });
  y += 13;
  V.sortBoxes(doc, M, y, CW, 76,
    "One finger  ->  grams (g)", [], "Two hands  ->  kilograms (kg)", [],
    { gap: 16 });
  y += 84;

  L.bold(doc, "Objects to sort:   a pencil    a dog    a paperclip    " +
    "a school bag", M, y, CW, { size: 9.5, color: C.BLUE });
  y += 16;
  L.bold(doc, "Now circle the unit:   a dog  =   g   /   kg", M, y, CW,
    { size: 9.5 });
  y += 20;

  V.benchmarkTile(doc, M, y, 88, 44, "Benchmark", "1 kg", "bag of rice");
  L.bold(doc, "Estimate a full school bag of books.", M + 100, y + 2, CW - 106,
    { size: 9 });
  L.bold(doc, "Heavier / lighter than the bag?   (circle one)", M + 100, y + 16,
    CW - 106, { size: 9, color: C.BLUE });
  L.bold(doc, "About", M + 100, y + 32, 34, { size: 9, nowrap: true });
  L.rule(doc, M + 136, y + 44, 90, "#5A625F");
  L.bold(doc, "kg", M + 232, y + 32, 20, { size: 9, nowrap: true });
  return y + 50;
};

S2.scaffold = function (doc) {
  let last = 0;
  [24, 428].forEach((top) => { last = S2.scaffoldHalf(doc, top); });
  L.cutLine(doc, 416);
  pageBottom(doc, S2, "mild");
  guard(last, "S2 scaffold");
};

S2.extension = function (doc) {
  let y = pageTop(doc, S2, "spicy",
    "Your Turn (Spicy) - order masses and judge a claim");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: put every mass in the same unit.", "Next: order them.",
      "Then: justify your answer."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 118, (d, ix, iy, iw) => {
    L.bold(d, "Order these: 300 g,  1 kg,  800 g", ix, iy, iw, { size: 10 });
    L.txt(d, "1 kg is not in grams yet. 1 kg = 1000 g, so now every mass is in " +
      "grams: 300 g, 1000 g, 800 g.", ix, iy + 16, iw, { size: 8.5 });
    L.txt(d, "Now they can be ordered: 300, then 800, then 1000.",
      ix, iy + 40, iw, { size: 8.5 });
    V.orderRow(d, ix + 30, iy + 58, iw - 60, ["300 g", "800 g", "1 kg"],
      { h: 22, size: 9, gap: 20, axis: false });
  }, "Worked example - same unit first, then order") + 12;

  y = L.section(doc, "Part 1 - Order these masses", M, y, CW, C.SPICY);
  y = L.instruction(doc, "500 g,   1 kg,   250 g,   2 kg. Change them all to " +
    "grams first, then write them in order.", M, y, CW);
  y += 2;
  y = V.orderRow(doc, M + 20, y, CW - 40, ["", "", "", ""],
    { h: 28, gap: 16, size: 8 }) + 6;
  y = qLines(doc, "1.", "What did you have to do before you could order them?",
    M, y, CW, 2);

  y = L.section(doc, "Part 2 - Is this sensible?", M, y + 6, CW, C.SPICY);
  y = qBox(doc, "2.", "Alex says a loaf of bread has a mass of 700 kilograms. " +
    "Use a benchmark to explain why that cannot be right.", M, y, CW, 68,
  "Name your benchmark, then explain");

  y = L.section(doc, "Part 3 - Choose and justify", M, y + 6, CW, C.SPICY);
  y = L.instruction(doc, "Choose the best unit for each, and give a reason " +
    "using a benchmark.", M, y, CW);
  y += 2;
  y = qLines(doc, "3.", "A newborn baby.", M, y, CW, 2);
  y = qLines(doc, "4.", "A single grain of rice.", M, y + 4, CW, 2);

  L.callout(doc, "1 kg = 1000 g. Same unit before you compare.", M,
    Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S2, "spicy");
  guardCallout(y, "S2 extension");
};

S2.answers = {
  mild: ["Grams box: a pencil, a paperclip.   Kilograms box: a dog, a school bag.",
    "A dog = kg."],
  core: ["Part 1:  a) kg    b) g    c) kg",
    "Part 2:  1. g    2. kg    3. g    4. kg    5. g",
    "Part 3:  6. Heavier than the bag. About 3 to 5 kg is a good estimate.",
    "         7. Accept any named benchmark - the 1 kg bag of rice, or the " +
      "1 litre water bottle.",
    "         8. A cat is far heavier than four paperclips. Ben has used the " +
      "wrong unit: a cat is about 4 kilograms, not 4 grams."],
  spicy: ["Part 1:  250 g,  500 g,  1 kg,  2 kg.   (250, 500, 1000, 2000 g)",
    "1.  Change every mass into the same unit first. You cannot compare " +
      "grams with kilograms until they match.",
    "Part 2:  2. One bag of rice is 1 kg. 700 kg would be 700 of those bags - " +
      "about the mass of a small horse. A loaf of bread is lighter than one " +
      "bag, so it must be grams: 700 g.",
    "Part 3:  3. Kilograms - a baby is about 3 to 4 kg, which is a few bags " +
      "of rice.",
    "         4. Grams - one grain is far lighter than a paperclip, so grams " +
      "(or even a fraction of a gram)."],
};

// ===========================================================================
// Session 3 : reading scales with labelled marks
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Reading Mass Scales",
  practiceName: "Reading Scales Practice",
  steps: ["First: find the unit.", "Next: work out what one mark is worth.",
    "Then: read the pointer."],
  callout: "Unit first. Then one mark. Then the pointer.",
  watchFor: "Answers with no unit written on them, and readings that report " +
    "the mark's position instead of its value (7 instead of 700 g). Ask every " +
    "table: what is ONE mark worth on this scale?",
};

S3.worked = function (doc, x, y, w) {
  const sw = 250;
  V.scaleStrip(doc, x + 26, y + 34, sw,
    { lo: 0, hi: 500, major: 100, unit: "g", pointer: 300, labelSize: 7.5 });
  V.gapBrace(doc, x + 26, y + 46, sw, 0, 500, 100, 200, "one mark = 100 g",
    { depth: 8 });
  L.bold(doc, "What does this scale read?", x + 300, y, w - 300, { size: 10 });
  const ey = flowLines(doc, [
    "1.  The unit printed on the scale is g.",
    "2.  From 100 to 200 is one mark, so one mark = 100 g.",
    "3.  Count up: 100, 200, 300.",
  ], x + 300, y + 18, w - 300, 8.5);
  L.bold(doc, "300 g", x + 300, ey + 4, w - 300, { size: 13, color: C.ANSWER });
  return y + 100;
};

S3.readings = [
  ["1.", { lo: 0, hi: 500, major: 100, unit: "g", pointer: 300 }, "300 g"],
  ["2.", { lo: 0, hi: 1000, major: 200, unit: "g", pointer: 600 }, "600 g"],
  ["3.", { lo: 0, hi: 4, major: 1, unit: "kg", pointer: 3 }, "3 kg"],
  ["4.", { lo: 0, hi: 600, major: 100, unit: "g", pointer: 500 }, "500 g"],
];

S3.practice = function (doc) {
  let y = pageTop(doc, S3, "core", "Your Turn - read the mass off the scale");
  y = V.stepsStrip(doc, M, y, CW, S3.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 122, (d, ix, iy, iw) => S3.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - What is one mark worth?", M, y, CW, C.CORE);
  y = L.instruction(doc, "Look at two labelled numbers next to each other. " +
    "Write what one mark is worth.", M, y, CW);
  y += 6;
  [["a)", { lo: 0, hi: 500, major: 100, unit: "g" }, "100 g"],
    ["b)", { lo: 0, hi: 1000, major: 200, unit: "g" }, "200 g"]]
    .forEach((q, i) => {
      const cx = M + i * (CW / 2);
      L.bold(doc, q[0], cx, y, 16, { size: 10 });
      V.scaleStrip(doc, cx + 40, y + 22, CW / 2 - 90,
        Object.assign({ labelSize: 7 }, q[1]));
      L.bold(doc, "One mark = ________", cx + 40, y + 38, CW / 2 - 60,
        { size: 9.5 });
    });
  y += 66;

  y = L.section(doc, "Part 2 - Read each scale", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write the reading with its unit. Check whether the " +
    "scale is in g or kg.", M, y, CW);
  y += 6;
  S3.readings.forEach((q, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const cx = M + col * (CW / 2);
    const ry = y + row * 78;
    L.bold(doc, q[0], cx, ry, 16, { size: 10 });
    V.scaleStrip(doc, cx + 30, ry + 30, CW / 2 - 66,
      Object.assign({ labelSize: 7 }, q[1]));
    readingSlot(doc, cx + 30, ry + 44, CW / 2 - 48);
  });
  y += 158;

  y = L.section(doc, "Part 3 - The round dial", M, y, CW, C.CORE);
  V.dial(doc, M + 62, y + 44, 40,
    { lo: 0, hi: 500, major: 100, value: 200, unit: "g", labelSize: 7 });
  L.bold(doc, "5.  A kitchen scale is round, but it is the same scale.",
    M + 124, y + 8, CW - 124, { size: 10 });
  L.txt(doc, "Find what one mark is worth, then follow the needle out to it.",
    M + 124, y + 26, CW - 124, { size: 8.5 });
  readingSlot(doc, M + 124, y + 48, CW - 136);
  y += 96;

  L.callout(doc, S3.callout, M, Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S3, "core");
  guardCallout(y, "S3 practice");
};

S3.scaffold = function (doc) {
  let y = pageTop(doc, S3, "mild",
    "Your Turn (Mild) - the counting up is started for you");
  y = V.stepsStrip(doc, M, y, CW, S3.steps) + 9;

  const modelH = 92;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 10, y + 7, 70, { size: 9.5, color: C.ANSWER });
  const sw = CW - 130;
  V.hops(doc, M + 92, y + 48, sw, 0, 500, 100, { to: 300 });
  V.scaleStrip(doc, M + 92, y + 48, sw,
    { lo: 0, hi: 500, major: 100, unit: "g", pointer: 300, labelSize: 7.5 });
  L.bold(doc, "100, 200, 300.   The scale reads 300 g.", M + 92, y + 66, sw,
    { size: 9.5, color: C.ANSWER, align: "center" });
  y += modelH + 12;

  y = L.section(doc, "Now your turn - hop along and write the reading",
    M, y, CW, C.MILD);
  y = L.instruction(doc, "The hops are drawn for you. Count them out loud, " +
    "then write the reading with its unit.", M, y, CW);
  y += 10;

  [["a)", { lo: 0, hi: 500, major: 100, unit: "g", pointer: 200 }, 100, 200],
    ["b)", { lo: 0, hi: 600, major: 100, unit: "g", pointer: 400 }, 100, 400],
    ["c)", { lo: 0, hi: 1000, major: 200, unit: "g", pointer: 800 }, 200, 800],
    ["d)", { lo: 0, hi: 4, major: 1, unit: "kg", pointer: 3 }, 1, 3]]
    .forEach((q) => {
      L.bold(doc, q[0], M, y + 22, 16, { size: 10 });
      V.hops(doc, M + 78, y + 40, CW - 190, q[1].lo, q[1].hi, q[2],
        { to: q[3], decimals: 0, label: false });
      V.scaleStrip(doc, M + 78, y + 40, CW - 190,
        Object.assign({ labelSize: 7 }, q[1]));
      L.bold(doc, "Reading:", M + CW - 100, y + 34, 50, { size: 9, nowrap: true });
      L.rule(doc, M + CW - 100, y + 52, 96, "#5A625F");
      y += 74;
    });

  y = qLines(doc, "e)", "Count the hops on scale c). What is each hop worth, " +
    "and how do you know?", M, y, CW, 2);

  L.callout(doc, "Every reading needs a unit: g or kg.", M,
    Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S3, "mild");
  guardCallout(y, "S3 scaffold");
};

S3.extension = function (doc) {
  let y = pageTop(doc, S3, "spicy",
    "Your Turn (Spicy) - mixed units and your own scale");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: check the unit.", "Next: find one mark.",
      "Then: read, and sense-check it."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 116, (d, ix, iy, iw) => {
    V.scaleStrip(d, ix + 26, iy + 30, 240,
      { lo: 0, hi: 5, major: 1, unit: "kg", pointer: 4, labelSize: 8 });
    L.bold(d, "4 kg", ix + 26, iy + 56, 240,
      { size: 13, color: C.ANSWER, align: "center" });
    L.bold(d, "Same numbers, different unit", ix + 290, iy, iw - 290, { size: 10 });
    flowLines(d, [
      "This scale is labelled in KILOGRAMS, so the 4 mark reads 4 kg, not 4 g.",
      "Sense check: 4 kg is four bags of rice. 4 g would be four paperclips - " +
        "far too light for a scale like this.",
    ], ix + 290, iy + 16, iw - 290, 8.5, 6);
  }, "Worked example - the unit changes everything") + 12;

  y = L.section(doc, "Part 1 - Mixed scales", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Read each one. Watch the unit - they are not all the " +
    "same.", M, y, CW);
  y += 6;
  [["1.", { lo: 0, hi: 1000, major: 100, unit: "g", pointer: 900 }],
    ["2.", { lo: 0, hi: 5, major: 1, unit: "kg", pointer: 4 }]]
    .forEach((q, i) => {
      const cx = M + i * (CW / 2);
      L.bold(doc, q[0], cx, y, 16, { size: 10 });
      V.scaleStrip(doc, cx + 40, y + 30, CW / 2 - 90,
        Object.assign({ labelSize: 7 }, q[1]));
      readingSlot(doc, cx + 40, y + 44, CW / 2 - 60);
    });
  y += 82;

  y = qLines(doc, "3.", "Both scales have a pointer near the right-hand end. " +
    "Why are the two readings so different?", M, y, CW, 2);

  y = L.section(doc, "Part 2 - Design your own scale", M, y + 6, CW, C.SPICY);
  y = L.instruction(doc, "Label this scale so that one mark is worth 250 g. " +
    "Write the numbers under every mark, and the unit at the start. Then draw " +
    "an arrow pointing to 750 g.", M, y, CW);
  y += 10;
  const dw = CW - 120;
  V.scaleStrip(doc, M + 70, y + 22, dw,
    { lo: 0, hi: 1000, major: 250, blankLabels: true });
  L.bold(doc, "unit:", M, y + 12, 30, { size: 9, nowrap: true });
  L.rule(doc, M + 30, y + 24, 32, "#5A625F");
  for (let i = 0; i <= 4; i++) {
    L.rule(doc, M + 70 + (dw / 4) * i - 16, y + 40, 32, "#5A625F");
  }
  y += 56;
  y = qLines(doc, "4.", "How did you decide where each number went?", M, y, CW, 2);

  y = L.section(doc, "Part 3 - Explain the method", M, y + 6, CW, C.SPICY);
  y = qLines(doc, "5.", "A friend says 'just read the number the arrow points " +
    "at'. When does that go wrong?", M, y, CW, 3);

  L.callout(doc, "Check the unit before you read the number.", M,
    Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S3, "spicy");
  guardCallout(y, "S3 extension");
};

S3.answers = {
  mild: ["a)  200 g     b)  400 g     c)  800 g     d)  3 kg",
    "e)  Scale c) has 4 hops of 200 g. The labelled numbers go up in 200s, " +
      "so each hop from one mark to the next is worth 200 g."],
  core: ["Part 1:  a) one mark = 100 g     b) one mark = 200 g",
    "Part 2:  1. 300 g    2. 600 g    3. 3 kg    4. 500 g",
    "Part 3:  5. 200 g"],
  spicy: ["Part 1:  1. 900 g     2. 4 kg",
    "3.  The scales use different units. One is in grams and one is in " +
      "kilograms, so the same pointer position means very different masses. " +
      "4 kg is more than four times 900 g.",
    "Part 2:  4. Marks of 250 g means the numbers go 0, 250, 500, 750, 1000. " +
      "The arrow belongs on the third mark after 0.",
    "Part 3:  5. It goes wrong whenever the marks are not worth 1 each, and " +
      "whenever the unit is not the one you assumed. You have to find the " +
      "unit and the value of one mark first."],
};

// ===========================================================================
// Session 4 : reading between the marks
// ===========================================================================

const S4 = {
  n: 4,
  topic: "Reading Between the Marks",
  practiceName: "Reading Between the Marks Practice",
  steps: ["First: count the gaps.", "Next: share to find one mark.",
    "Then: count on to the arrow."],
  callout: "Count the GAPS. Share. Then count on.",
  watchFor: "Students who count each small mark as 1 and read 260 g as 203, " +
    "and students who read halfway between 1 and 2 as 1.2. Insist the mark " +
    "value is written down before any reading is made.",
};

S4.worked = function (doc, x, y, w) {
  const sw = 250;
  V.scaleStrip(doc, x + 26, y + 34, sw,
    { lo: 0, hi: 300, major: 100, minor: 5, unit: "g", pointer: 260,
      labelSize: 7.5 });
  for (let i = 0; i < 5; i++) {
    V.gapBrace(doc, x + 26, y + 46, sw, 0, 300, 100 + i * 20, 120 + i * 20,
      String(i + 1), { depth: 7, size: 6 });
  }
  L.bold(doc, "What does this scale read?", x + 300, y, w - 300, { size: 10 });
  const ey = flowLines(doc, [
    "1.  Count the GAPS between 100 and 200:  5 gaps.",
    "2.  Share the 100 g between them:  100 / 5 = 20 g per mark.",
    "3.  Count on from 200 in 20s:  220, 240, 260.",
  ], x + 300, y + 18, w - 300, 8.5);
  L.bold(doc, "260 g", x + 300, ey + 2, w - 300, { size: 13, color: C.ANSWER });
  return y + 100;
};

S4.intervals = [
  ["a)", { lo: 0, hi: 200, major: 100, minor: 5, unit: "g" }, "20 g"],
  ["b)", { lo: 0, hi: 400, major: 100, minor: 2, unit: "g" }, "50 g"],
  ["c)", { lo: 0, hi: 200, major: 100, minor: 4, unit: "g" }, "25 g"],
];

S4.readings = [
  ["1.", { lo: 0, hi: 300, major: 100, minor: 5, unit: "g", pointer: 140 },
    "140 g"],
  ["2.", { lo: 0, hi: 300, major: 100, minor: 5, unit: "g", pointer: 280 },
    "280 g"],
  ["3.", { lo: 0, hi: 400, major: 100, minor: 2, unit: "g", pointer: 250 },
    "250 g"],
  ["4.", { lo: 0, hi: 4, major: 1, minor: 2, unit: "kg", pointer: 2.5 },
    "2.5 kg"],
];

S4.practice = function (doc) {
  let y = pageTop(doc, S4, "core", "Your Turn - read between the marks");
  y = V.stepsStrip(doc, M, y, CW, S4.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 122, (d, ix, iy, iw) => S4.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - What is one small mark worth?", M, y, CW, C.CORE);
  y = L.instruction(doc, "Count the gaps between two labelled numbers, then " +
    "share.", M, y, CW);
  y += 6;
  S4.intervals.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, q[0], cx, y, 16, { size: 10 });
    V.scaleStrip(doc, cx + 34, y + 24, CW / 3 - 60,
      Object.assign({ labelSize: 6.5 }, q[1]));
    L.bold(doc, "Gaps: ____", cx + 34, y + 38, CW / 3 - 44, { size: 9 });
    L.bold(doc, "One mark = ______", cx + 34, y + 52, CW / 3 - 44, { size: 9 });
  });
  y += 74;

  y = L.section(doc, "Part 2 - Read each pointer", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write the mark value first, then the reading. Do not " +
    "do it in your head.", M, y, CW);
  y += 6;
  S4.readings.forEach((q, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const cx = M + col * (CW / 2);
    const ry = y + row * 92;
    L.bold(doc, q[0], cx, ry, 16, { size: 10 });
    V.scaleStrip(doc, cx + 30, ry + 30, CW / 2 - 66,
      Object.assign({ labelSize: 7, decimals: 0 }, q[1]));
    L.bold(doc, "One mark = ______", cx + 30, ry + 44, CW / 2 - 48, { size: 9 });
    readingSlot(doc, cx + 30, ry + 58, CW / 2 - 48);
  });
  y += 186;

  y = L.section(doc, "Part 3 - Whole and part", M, y, CW, C.CORE);
  y = qLines(doc, "5.", "The needle sits exactly halfway between 3 kg and 4 kg. " +
    "Write the mass, and explain how you know.", M, y, CW, 2);

  L.callout(doc, S4.callout, M, Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S4, "core");
  guardCallout(y, "S4 practice");
};

S4.scaffold = function (doc) {
  let y = pageTop(doc, S4, "mild",
    "Your Turn (Mild) - the gaps are numbered for you");
  y = V.stepsStrip(doc, M, y, CW, S4.steps) + 9;

  const modelH = 104;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 10, y + 7, 70, { size: 9.5, color: C.ANSWER });
  const sw = CW - 130;
  V.hops(doc, M + 92, y + 46, sw, 0, 300, 20, { from: 200, to: 260 });
  V.scaleStrip(doc, M + 92, y + 46, sw,
    { lo: 0, hi: 300, major: 100, minor: 5, unit: "g", pointer: 260,
      labelSize: 7.5 });
  for (let i = 0; i < 5; i++) {
    V.gapBrace(doc, M + 92, y + 58, sw, 0, 300, 100 + i * 20, 120 + i * 20,
      String(i + 1), { depth: 7, size: 6 });
  }
  L.bold(doc, "5 gaps.   100 shared by 5 = 20 g.   200, 220, 240, 260.   " +
    "It reads 260 g.", M + 20, y + 84, CW - 40,
  { size: 9, color: C.ANSWER, align: "center" });
  y += modelH + 12;

  y = L.section(doc, "Now your turn - the gaps are numbered", M, y, CW, C.MILD);
  y = L.instruction(doc, "Count the numbered gaps, share the 100, then count on " +
    "to the arrow.", M, y, CW);
  y += 10;

  [["a)", { lo: 0, hi: 300, major: 100, minor: 5, unit: "g", pointer: 160 }, 20],
    ["b)", { lo: 0, hi: 300, major: 100, minor: 5, unit: "g", pointer: 240 }, 20],
    ["c)", { lo: 0, hi: 400, major: 100, minor: 2, unit: "g", pointer: 150 }, 50]]
    .forEach((q) => {
      const w = CW - 246;
      L.bold(doc, q[0], M, y + 24, 16, { size: 10 });
      V.scaleStrip(doc, M + 52, y + 40, w,
        Object.assign({ labelSize: 7 }, q[1]));
      const n = q[1].minor;
      for (let i = 0; i < n; i++) {
        V.gapBrace(doc, M + 52, y + 52, w, q[1].lo, q[1].hi,
          100 + i * q[2], 100 + (i + 1) * q[2], String(i + 1),
          { depth: 6, size: 6 });
      }
      L.bold(doc, "Gaps: ____", M + CW - 150, y + 26, 70, { size: 9 });
      L.bold(doc, "One mark = ______", M + CW - 150, y + 42, 146, { size: 9 });
      L.bold(doc, "Reading: ", M + CW - 150, y + 58, 50, { size: 9,
        nowrap: true });
      L.rule(doc, M + CW - 96, y + 70, 92, "#5A625F");
      y += 84;
    });

  y = L.section(doc, "One more - the halfway mark", M, y, CW, C.MILD);
  L.bold(doc, "d)  The arrow is halfway between 2 and 3.", M, y + 4, CW - 250,
    { size: 9 });
  V.scaleStrip(doc, M + 52, y + 46, CW - 246,
    { lo: 0, hi: 4, major: 1, minor: 2, unit: "kg", pointer: 2.5,
      labelSize: 8 });
  L.bold(doc, "Halfway = .5", M + CW - 150, y + 30, 146,
    { size: 9, color: C.ANSWER });
  L.bold(doc, "Reading: ", M + CW - 150, y + 48, 50, { size: 9, nowrap: true });
  L.rule(doc, M + CW - 96, y + 60, 92, "#5A625F");
  y += 72;

  y = qLines(doc, "e)", "How did you work out what one small mark was worth?",
    M, y, CW, 2);

  L.callout(doc, "Count the GAPS, not the marks.", M, Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S4, "mild");
  guardCallout(y, "S4 scaffold");
};

S4.extension = function (doc) {
  let y = pageTop(doc, S4, "spicy",
    "Your Turn (Spicy) - finer scales and decimal readings");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: count the gaps.", "Next: share to find one mark.",
      "Then: read, and explain your method."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 116, (d, ix, iy, iw) => {
    const sw = 250;
    V.scaleStrip(d, ix + 26, iy + 34, sw,
      { lo: 0, hi: 200, major: 100, minor: 4, unit: "g", pointer: 175,
        labelSize: 7.5 });
    V.gapBrace(d, ix + 26, iy + 46, sw, 0, 200, 100, 125, "25 g", { depth: 8 });
    L.bold(d, "A scale with 4 gaps", ix + 300, iy, iw - 300, { size: 10 });
    L.txt(d, "4 gaps between 100 and 200, so 100 / 4 = 25 g per mark.",
      ix + 300, iy + 18, iw - 300, { size: 8.5 });
    L.txt(d, "Three marks past 100:  125, 150, 175.", ix + 300, iy + 42,
      iw - 300, { size: 8.5 });
    L.bold(d, "175 g", ix + 300, iy + 62, iw - 300,
      { size: 13, color: C.ANSWER });
    L.ital(d, "The number of gaps changes, but the method does not.",
      ix + 26, iy + 66, 250, { size: 8, color: C.CHALK_MID, align: "center" });
  }, "Worked example - the gaps are not always 5") + 12;

  y = L.section(doc, "Part 1 - Finer scales", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Work out one mark first. Write it down before you " +
    "read.", M, y, CW);
  y += 6;
  [["1.", { lo: 0, hi: 200, major: 100, minor: 4, unit: "g", pointer: 150 }],
    ["2.", { lo: 0, hi: 500, major: 100, minor: 10, unit: "g", pointer: 270 }]]
    .forEach((q, i) => {
      const cx = M + i * (CW / 2);
      L.bold(doc, q[0], cx, y, 16, { size: 10 });
      V.scaleStrip(doc, cx + 40, y + 30, CW / 2 - 90,
        Object.assign({ labelSize: 7 }, q[1]));
      L.bold(doc, "One mark = ______", cx + 40, y + 44, CW / 2 - 60,
        { size: 9 });
      readingSlot(doc, cx + 40, y + 58, CW / 2 - 60);
    });
  y += 94;

  y = L.section(doc, "Part 2 - Whole and part", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Write each mass in kilograms, using a decimal.",
    M, y, CW);
  y += 6;
  [["3.", "halfway between 3 kg and 4 kg"],
    ["4.", "halfway between 7 kg and 8 kg"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    L.bold(doc, q[0] + "  " + q[1], cx, y, CW / 2 - 70, { size: 9.5 });
    L.rule(doc, cx + CW / 2 - 66, y + 12, 54, "#5A625F");
  });
  y += 34;
  y = qBox(doc, "5.", "A student writes the halfway mark between 1 kg and 2 kg " +
    "as 1.2 kg. Explain what they have confused, and what the answer should be.",
  M, y, CW, 62, "Explain here");

  y = L.section(doc, "Part 3 - Explain the method", M, y + 6, CW, C.SPICY);
  y = qLines(doc, "6.", "Write instructions a Year 3 student could follow to " +
    "read any scale where the pointer lands between the marks.", M, y, CW, 3);

  L.callout(doc, "Gaps, then share, then count on. Every time.", M,
    Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S4, "spicy");
  guardCallout(y, "S4 extension");
};

S4.answers = {
  mild: ["a)  5 gaps, one mark = 20 g, reading 160 g",
    "b)  5 gaps, one mark = 20 g, reading 240 g",
    "c)  2 gaps, one mark = 50 g, reading 150 g",
    "d)  2.5 kg",
    "e)  Count the gaps between two labelled numbers, then share the labelled " +
      "amount between them."],
  core: ["Part 1:  a) 5 gaps, 20 g    b) 2 gaps, 50 g    c) 4 gaps, 25 g",
    "Part 2:  1. one mark 20 g, reads 140 g     2. one mark 20 g, reads 280 g",
    "         3. one mark 50 g, reads 250 g     4. one mark 0.5 kg, reads 2.5 kg",
    "Part 3:  5. 3.5 kg. Halfway between two whole numbers is a half, and a " +
      "half is written .5"],
  spicy: ["Part 1:  1. one mark = 25 g, reads 150 g",
    "         2. one mark = 10 g, reads 270 g",
    "Part 2:  3. 3.5 kg     4. 7.5 kg",
    "         5. They have read 'between 1 and 2' and written the two digits " +
      "down as 1.2. The decimal part says how far past the whole number the " +
      "pointer has gone, not which two numbers it sits between. Half of a " +
      "kilogram is 500 g, which is .5, so the answer is 1.5 kg.",
    "Part 3:  6. Look for: find the unit; count the GAPS between two labelled " +
      "numbers; share the labelled amount between the gaps to get one mark; " +
      "count on from the last labelled number in that amount; write the unit."],
};

// ===========================================================================
// Session 5 : converting grams, kilograms and milligrams
// ===========================================================================

const S5 = {
  n: 5,
  topic: "Converting Mass Units",
  practiceName: "Converting Mass Units Practice",
  steps: ["First: multiply or divide?", "Next: count the zeros.",
    "Then: move the digits."],
  callout: "1 kg = 1000 g.     1 g = 1000 mg.",
  watchFor: "Answers a thousand times out - the direction was chosen wrongly. " +
    "Ask whether the new unit is bigger or smaller. Also watch for students " +
    "adding a single zero for x 1000; send them back to count the zeros.",
};

const HEADS5 = ["TTh", "Th", "H", "T", "O"];

S5.worked = function (doc, x, y, w) {
  L.bold(doc, "4 kg = ? grams", x, y, w, { size: 10.5 });
  const cy = V.pvChart(doc, x + 6, y + 16, HEADS5,
    [["", "", "", "", "4"], ["", "4", "0", "0", "0"]],
    { colW: 32, headH: 15, rowH: 22, size: 14, headSize: 7.5 });
  V.placeArrow(doc, x + 6, cy + 8, 160, "x 1000  =  3 places LEFT");

  L.bold(doc, "Grams are smaller, so I need MORE of them.", x + 200, y + 18,
    w - 200, { size: 9 });
  L.txt(doc, "That means multiply. 1000 has three zeros, so the 4 moves three " +
    "places left and zeros fill in behind it.", x + 200, y + 34, w - 200,
  { size: 8.5 });
  L.bold(doc, "4 kg  =  4000 g", x + 200, y + 74, w - 200,
    { size: 13, color: C.ANSWER });
  return y + 108;
};

S5.toGrams = [["1.", "3 kg", "3000 g"], ["2.", "7 kg", "7000 g"],
  ["3.", "12 kg", "12 000 g"]];
S5.toKilos = [["4.", "5000 g", "5 kg"], ["5.", "9000 g", "9 kg"],
  ["6.", "2500 g", "2 kg 500 g"]];

S5.practice = function (doc) {
  let y = pageTop(doc, S5, "core", "Your Turn - convert, then compare");
  y = V.stepsStrip(doc, M, y, CW, S5.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 142, (d, ix, iy, iw) => S5.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Kilograms into grams", M, y, CW, C.CORE);
  y = L.instruction(doc, "The new unit is smaller, so the number gets bigger. " +
    "Multiply by 1000.", M, y, CW);
  y += 4;
  S5.toGrams.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, q[0], cx, y, 16, { size: 10 });
    V.convertRow(doc, cx + 16, y, CW / 3 - 26, q[1], "g", { size: 12 });
  });
  y += 34;

  y = L.section(doc, "Part 2 - Grams into kilograms", M, y, CW, C.CORE);
  y = L.instruction(doc, "The new unit is bigger, so the number gets smaller. " +
    "Divide by 1000. Question 6 has some grams left over.", M, y, CW);
  y += 4;
  S5.toKilos.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, q[0], cx, y, 16, { size: 10 });
    V.convertRow(doc, cx + 16, y, CW / 3 - 26, q[1], "kg", { size: 12 });
  });
  y += 34;

  y = L.section(doc, "Part 3 - Show it on the chart", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write 6 kg in the top row, then the same mass in " +
    "grams underneath.", M, y, CW);
  y += 4;
  const chartY = V.pvChart(doc, M + 40, y, HEADS5,
    [["", "", "", "", ""], ["", "", "", "", ""]],
    { colW: 36, headH: 16, rowH: 24, size: 15, headSize: 8 });
  L.bold(doc, "6 kg", M + 240, y + 22, 60, { size: 11, nowrap: true });
  L.bold(doc, "in grams", M + 240, y + 46, 60, { size: 11, nowrap: true });
  L.bold(doc, "7.", M + 20, y + 22, 20, { size: 10 });
  y = chartY + 12;

  y = L.section(doc, "Part 4 - Which is heavier?", M, y, CW, C.CORE);
  y = L.instruction(doc, "Change one of them first so both are in the same " +
    "unit, then circle the heavier one.", M, y, CW);
  y += 4;
  [["8.", "1500 g", "2 kg"], ["9.", "3 kg", "2500 g"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    L.bold(doc, q[0] + "   " + q[1] + "     or     " + q[2], cx, y, CW / 2 - 20,
      { size: 11 });
    L.bold(doc, "Working:", cx, y + 18, 52, { size: 9, nowrap: true });
    L.rule(doc, cx + 54, y + 30, CW / 2 - 76, "#5A625F");
  });
  y += 50;

  y = L.section(doc, "Part 5 - Explain it", M, y, CW, C.CORE);
  y = qLines(doc, "10.", "How do you decide whether to multiply or divide when " +
    "you change a mass into another unit?", M, y, CW, 2);

  L.callout(doc, S5.callout, M, Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S5, "core");
  guardCallout(y, "S5 practice");
};

S5.scaffold = function (doc) {
  let y = pageTop(doc, S5, "mild",
    "Your Turn (Mild) - the chart is drawn for you");
  y = V.stepsStrip(doc, M, y, CW, S5.steps) + 9;

  // "Like this:" - the same chart, filled in, above the identical blank ones.
  const modelH = 110;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 10, y + 7, 70, { size: 9.5, color: C.ANSWER });
  V.pvChart(doc, M + 16, y + 26, HEADS5,
    [["", "", "", "", "4"], ["", "4", "0", "0", "0"]],
    { colW: 32, headH: 15, rowH: 22, size: 14, headSize: 7.5 });
  V.placeArrow(doc, M + 16, y + 88, 160, "3 places LEFT");
  L.txt(doc, "Grams are smaller, so multiply. 1000 has three zeros, so the 4 " +
    "moves three places left.", M + 200, y + 28, CW - 214, { size: 9 });
  L.bold(doc, "4 kg  =  4000 g", M + 200, y + 66, CW - 214,
    { size: 12, color: C.ANSWER });
  y += modelH + 10;

  y = L.section(doc, "Kilograms into grams - use the chart", M, y, CW, C.MILD);
  y = L.instruction(doc, "Write the kilograms in the top row. Move each digit " +
    "three places left for the bottom row.", M, y, CW);
  y += 4;

  [["a)", "3 kg"], ["b)", "8 kg"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    L.bold(doc, q[0] + "  " + q[1] + "  =  ______ g", cx + 8, y, CW / 2 - 20,
      { size: 11 });
    V.pvChart(doc, cx + 8, y + 18, HEADS5,
      [["", "", "", "", ""], ["", "", "", "", ""]],
      { colW: 30, headH: 14, rowH: 22, size: 14, headSize: 7 });
  });
  y += 100;

  [["c)", "5 kg"], ["d)", "10 kg"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    L.bold(doc, q[0] + "  " + q[1] + "  =  ______ g", cx + 8, y, CW / 2 - 20,
      { size: 11 });
    V.pvChart(doc, cx + 8, y + 18, HEADS5,
      [["", "", "", "", ""], ["", "", "", "", ""]],
      { colW: 30, headH: 14, rowH: 22, size: 14, headSize: 7 });
  });
  y += 104;

  y = L.section(doc, "Now the other way", M, y, CW, C.MILD);
  y = L.instruction(doc, "Bigger unit, so the number gets smaller. Move the " +
    "digits three places right.", M, y, CW);
  y += 4;
  [["e)", "4000 g"], ["f)", "6000 g"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    L.bold(doc, q[0] + "  " + q[1] + "  =  ______ kg", cx + 8, y, CW / 2 - 20,
      { size: 11 });
    V.pvChart(doc, cx + 8, y + 18, HEADS5,
      [["", "", "", "", ""], ["", "", "", "", ""]],
      { colW: 30, headH: 14, rowH: 22, size: 14, headSize: 7 });
  });
  y += 88;

  L.callout(doc, "Smaller unit = multiply.   Bigger unit = divide.", M,
    Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S5, "mild");
  guardCallout(y, "S5 scaffold");
};

S5.extension = function (doc) {
  let y = pageTop(doc, S5, "spicy",
    "Your Turn (Spicy) - three units, then order and justify");
  y = V.stepsStrip(doc, M, y, CW,
    ["First: put every mass in the same unit.", "Next: order them.",
      "Then: justify every step."]) + 9;

  y = L.workedPanel(doc, M, y, CW, 116, (d, ix, iy, iw) => {
    L.bold(d, "Order:  1 kg,  400 g,  1500 g", ix, iy, iw, { size: 10.5 });
    L.txt(d, "They are not all in the same unit, so change the kilograms into " +
      "grams first. 1 kg = 1000 g.", ix, iy + 18, iw, { size: 8.5 });
    L.txt(d, "Now: 1000 g, 400 g, 1500 g. In order: 400, 1000, 1500.",
      ix, iy + 42, iw, { size: 8.5 });
    V.orderRow(d, ix + 30, iy + 60, iw - 60, ["400 g", "1 kg", "1500 g"],
      { h: 22, size: 9, gap: 20, axis: false });
  }, "Worked example - convert first, then order") + 12;

  y = L.section(doc, "Part 1 - Grams and milligrams", M, y, CW, C.SPICY);
  y = L.instruction(doc, "1 g = 1000 mg. The same jump, one unit further down.",
    M, y, CW);
  y += 4;
  [["1.", "4 g", "mg"], ["2.", "9000 mg", "g"], ["3.", "2500 mg", "g"]]
    .forEach((q, i) => {
      const cx = M + i * (CW / 3);
      L.bold(doc, q[0], cx, y, 16, { size: 10 });
      V.convertRow(doc, cx + 16, y, CW / 3 - 26, q[1], q[2], { size: 12 });
    });
  y += 34;

  y = L.section(doc, "Part 2 - Order these", M, y, CW, C.SPICY);
  y = L.instruction(doc, "750 g,   2 kg,   250 g,   1 kg,   1200 g. Change them " +
    "all to grams first.", M, y, CW);
  y += 2;
  y = V.orderRow(doc, M + 10, y, CW - 20, ["", "", "", "", ""],
    { h: 26, gap: 12, size: 8 }) + 8;

  y = L.section(doc, "Part 3 - Is this right?", M, y, CW, C.SPICY);
  y = qBox(doc, "4.", "Ari writes that 6 kg = 60 g, because you add a zero when " +
    "you convert. Explain what Ari has confused, and give the right answer.",
  M, y, CW, 62, "Explain, then correct it");

  y = L.section(doc, "Part 4 - A problem to solve", M, y + 4, CW, C.SPICY);
  y = qBox(doc, "5.", "A shopping bag holds 4 apples of about 150 g each, a 1 kg " +
    "bag of rice and a 500 g block of butter. About how heavy is the whole bag? " +
    "Give your answer in grams and in kilograms.", M, y, CW, 70,
  "Show your working here");

  L.callout(doc, "Same unit before you compare. Count the zeros every time.", M,
    Math.max(y + 6, CALLOUT_Y), CW);
  pageBottom(doc, S5, "spicy");
  guardCallout(y, "S5 extension");
};

S5.answers = {
  mild: ["a)  3 kg = 3000 g       b)  8 kg = 8000 g",
    "c)  5 kg = 5000 g       d)  10 kg = 10 000 g",
    "e)  4000 g = 4 kg       f)  6000 g = 6 kg",
    "Charts: the digit starts in the ones and finishes in the thousands, with " +
      "three zeros filled in behind it."],
  core: ["Part 1:  1. 3000 g    2. 7000 g    3. 12 000 g",
    "Part 2:  4. 5 kg    5. 9 kg    6. 2 kg 500 g  (also written 2.5 kg)",
    "Part 3:  7. Top row 6 in the ones. Bottom row 6 0 0 0, so 6000 g.",
    "Part 4:  8. 2 kg is heavier. 2 kg = 2000 g, and 2000 > 1500.",
    "         9. 3 kg is heavier. 3 kg = 3000 g, and 3000 > 2500.",
    "Part 5:  10. Look at the new unit. If it is smaller you need more of them, "
      + "so multiply. If it is bigger you need fewer, so divide."],
  spicy: ["Part 1:  1. 4000 mg    2. 9 g    3. 2.5 g  (accept 2 g 500 mg)",
    "Part 2:  250 g,  750 g,  1 kg,  1200 g,  2 kg",
    "         (250, 750, 1000, 1200, 2000 g)",
    "Part 3:  4. Ari has used the 'add a zero' trick, which is for x 10 only. " +
      "1000 has three zeros, so the digits move three places, not one. " +
      "6 kg = 6000 g.",
    "Part 4:  5. 4 x 150 g = 600 g. Plus 1000 g of rice = 1600 g. Plus 500 g " +
      "of butter = 2100 g, which is 2 kg 100 g, or 2.1 kg."],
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
[S1, S2, S3, S4, S5].forEach((S) => {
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
