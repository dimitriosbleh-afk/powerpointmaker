/**
 * Term 4 Week 3 - Number: Algebra (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Term4_Week3_Number_Algebra/
 *              "Sessions 1-4, Week 3 - Number_ Algebra.pptx"
 *
 * Four sheets per session, each lifted from that session's two Your Turn
 * slides (docs/catch-lesson-brief.md):
 *
 *   Session N ... Practice        the first Your Turn slide exactly - Part 1
 *                                 and both Core parts, same questions, same
 *                                 order - with each part's worked example,
 *                                 a pre-drawn model and room to work
 *   Session N Enabling Scaffold   Mild, Level 2 (VC2M2A02-A04): Part 1 with
 *                                 the models more filled in, two-up
 *   Session N Extension           Spicy, Level 5 (VC2M5A01/A02): the second
 *                                 Your Turn slide, two-up, working in the
 *                                 grid book
 *   Session N Answer Key          teacher, all tiers plus Watch for
 *
 * Usage:  node builds/build_catch_algebra_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const P = require("./_catch_pv_ws_vis.js");
const A = require("./_catch_algebra_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";
const BOX = A.BOX;
const X = "×";
const DIV = "÷";

const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Term4_Week3_Number_Algebra", "Resources");

// Must match PRACTICE_NAME in builds/_alg_common.py - the deck's Explore slide
// hyperlinks to these filenames.
const PRACTICE_NAME = {
  1: "Session 1 Inverse Operations Practice",
  2: "Session 2 Balancing Equations Practice",
  3: "Session 3 Multiply and Divide Practice",
  4: "Session 4 Review and Apply Practice",
};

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

// -- page furniture ---------------------------------------------------------

const SHEET_LABEL = { core: "Practice Sheet", mild: "Enabling Scaffold",
  spicy: "Extension", key: "Answer Key" };

function pageTop(doc, S, tier, subtitle) {
  let y = L.header(doc, { title: "Session " + S.n + "   |   " + S.topic,
    subtitle: subtitle, tier: tier });
  if (tier !== "key") y = L.nameDate(doc, M, y, CW);
  return y + 6;
}

function pageBottom(doc, S, tier) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " +
    SHEET_LABEL[tier] + "  |  " + YEAR + "  |  CATCH");
}

function halfTop(doc, S, subtitle, top, tier) {
  const y = L.header(doc, { title: "Session " + S.n + " - " + S.topic,
    subtitle: subtitle, tier: tier, compact: true, y: top });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  return y + 16;
}

/** A question cell: tag, question, an optional pre-drawn model, working room,
 *  then an answer line pinned to the bottom of the cell. */
function qCell(doc, tag, item, x, y, w, h, o) {
  const opt = o || {};
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  L.bold(doc, tag, x + 6, y + 6, 20, { size: 9.5 });
  let cy = A.qText(doc, item.q, x + 24, y + 6, w - 30, { size: 9.5 });
  if (item.m) item.m(doc, x + 8, cy + 6, w - 16);
  L.bold(doc, opt.answerLabel || "Answer:", x + 6, y + h - 17, 44,
    { size: 8, color: C.CHALK_MID, nowrap: true });
  L.rule(doc, x + 46, y + h - 7, w - 54, "#5A625F");
}

const TIER_COLOUR = { mild: C.MILD, warm: C.CORE, spicy: C.SPICY };

// -- Practice: the first Your Turn slide, as a sheet --------------------------

function practice(doc, S) {
  let y = pageTop(doc, S, "core", "Your Turn - the same questions as the slide");
  const panelW = 150;
  const cellGap = 7;
  const cellW = (CW - panelW - 8 - cellGap * 2) / 3;
  const rowH = 144;
  S.parts.forEach((part, p) => {
    y = L.section(doc, part.label, M, y, CW, TIER_COLOUR[part.tier]);
    y = L.instruction(doc, part.steps.join("  "), M, y - 2, CW);
    L.workedPanel(doc, M, y, panelW, rowH, (d, ix, iy, iw) =>
      part.worked(d, ix, iy, iw), "Like this");
    part.questions.forEach((item, i) => {
      qCell(doc, "(" + "abcdefghi"[p * 3 + i] + ")", item,
        M + panelW + 8 + i * (cellW + cellGap), y, cellW, rowH);
    });
    y += rowH + 8;
  });
  L.bold(doc, "Ask yourself:", M, CALLOUT_Y - 26, 70, { size: 8.5, nowrap: true });
  P.stepsStrip(doc, M + 70, CALLOUT_Y - 30, CW - 70, ["1. Where is the box?",
    "2. What do I know?", "3. What undoes it?", "4. Check it."], { size: 8.5, h: 20 });
  L.callout(doc, S.callout, M, CALLOUT_Y, CW);
  pageBottom(doc, S, "core");
  if (y > CALLOUT_Y - 34) warnings.push("CALLOUT CLASH S" + S.n + " practice y=" + y);
}

// -- Enabling Scaffold: Part 1 at Level 2, models filled in, two-up ----------

function scaffoldHalf(doc, S, top) {
  const part = S.parts[0];
  let y = halfTop(doc, S, "Your Turn (Mild) - the first one is done for you", top,
    "mild");
  y = P.stepsStrip(doc, M, y, CW, part.steps, { size: 7.5, h: 16 }) + 6;

  L.rrect(doc, M, y, CW, 66, 4, A.PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  S.scaffoldLike(doc, M + 80, y + 6, CW - 96);
  y += 74;

  const gap = 8;
  const w = (CW - gap * 2) / 3;
  S.scaffold.forEach((item, i) => {
    qCell(doc, "(" + "abc"[i] + ")", item, M + i * (w + gap), y, w, 130);
  });
  return guardHalf(top, y + 130, "S" + S.n + " scaffold half");
}

// -- Extension: the second Your Turn slide, two-up ---------------------------

function extensionHalf(doc, S, top) {
  let y = halfTop(doc, S, "Extension (Spicy) - " + S.ext.blurb, top, "spicy");
  L.rrect(doc, M, y, CW, 96, 4, A.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move:", M + 8, y + 5, 80, { size: 9, color: C.BLUE });
  S.ext.worked(doc, M + 10, y + 19, 300);
  let sy = y + 19;
  S.ext.steps.forEach((s) => {
    L.bold(doc, s, M + 330, sy, CW - 340, { size: 8.5 });
    sy += 14;
  });
  y += 104;
  L.txt(doc, "Show all of your working in your maths grid book. Write only the " +
    "answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 15;
  S.ext.questions.forEach((item, i) => {
    L.bold(doc, "(" + "jkl"[i] + ")", M, y, 20, { size: 9.5 });
    y = A.qText(doc, item.q, M + 22, y, CW - 22, { size: 9.5 }) + 3;
    P.answerRule(doc, M + 22, y, CW - 60, "Answer:", { labelW: 46, size: 8.5 });
    y += 22;
  });
  return guardHalf(top, y, "S" + S.n + " extension half");
}

// -- Answer key ---------------------------------------------------------------

function tierBlock(doc, y, label, color, answers) {
  let cy = L.section(doc, label, M, y, CW, color) + 2;
  answers.forEach((line) => {
    cy = A.qText(doc, line, M + 12, cy, CW - 16, { size: 9.5, regular: true }) + 5;
  });
  return cy + 8;
}

function answerKey(doc, S) {
  let y = pageTop(doc, S, "key", "Answers for the Practice, Scaffold and Extension");
  const letters = "abcdefghi";
  const partLine = (part, p) => part.label + ":  " + part.questions.map((q, i) =>
    "(" + letters[p * 3 + i] + ") " + q.a).join("   ");
  y = tierBlock(doc, y, "Practice sheet and Your Turn slide 1", C.CORE,
    S.parts.map(partLine));
  y = tierBlock(doc, y, "Mild - Enabling Scaffold  (Level 2)", C.MILD,
    S.scaffold.map((q, i) => "(" + "abc"[i] + ") " + q.a));
  y = tierBlock(doc, y, "Spicy - Extension  (Level 5)", C.SPICY,
    S.ext.questions.map((q, i) => "(" + "jkl"[i] + ") " + q.a));

  const wfH = L.measure(doc, S.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24, { size: 10, color: C.SPICY });
  L.txt(doc, S.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;

  L.callout(doc, S.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S, "key");
  guard(y, "S" + S.n + " answer key");
}

// -- small drawing shortcuts ---------------------------------------------------

const bar = (whole, a, b, hide, o) => (doc, x, y, w) =>
  A.ppwBar(doc, x + 4, y, w - 8, whole, a, b, Object.assign({ hide: hide, h: 15,
    size: 9 }, o || {}));
const blankBar = (a, b) => (doc, x, y, w) =>
  A.ppwBar(doc, x + 4, y, w - 8, 0, a, b, { blank: true, h: 15 });
const bal = (left, right) => (doc, x, y, w) =>
  A.balance(doc, x + w / 2, y, w - 4, left, right, { size: 9, boxH: 17,
    post: 14 });
/** A balance with a value label written under each pan, for the scaffold. */
const panned = (left, right, lText, rText) => (doc, x, y, w) => {
  const bw = w - 4;
  const bottom = bal(left, right)(doc, x, y, w);
  [[x + w / 2 - bw / 2, lText], [x + w / 2 + bw / 2 - bw * 0.40, rText]]
    .forEach(([bx, t]) => A.eq(doc, t, bx, bottom + 4,
      { size: 9.5, w: bw * 0.40, align: "center" }));
};
const dots = (rows, cols, o) => (doc, x, y, w) => {
  const d = Math.min(7, (w - 8 - (cols - 1) * 2.5) / cols);
  A.array(doc, x + 4, y, rows, cols, Object.assign({ dot: d, gap: 2.5 }, o || {}));
};

function workedLines(doc, x, y, w, lines, o) {
  let cy = y;
  lines.forEach((line, i) => {
    cy = A.qText(doc, line, x, cy, w, Object.assign({ size: 9.5,
      color: i === lines.length - 1 ? C.ANSWER : C.CHALK }, o || {})) + 3;
  });
  return cy;
}

// ===========================================================================
// Session 1 : Addition and Subtraction Undo Each Other
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Addition and Subtraction Undo Each Other",
  callout: "If the box is a part, take away. If the box is the whole, add.",
  watchFor: "Part 3 answers smaller than the numbers in the question (for " +
    "example 14 for (g), where the box take away 24 is 38). Those students " +
    "subtracted because they saw a minus sign. The box is the start - the whole - so add the parts.",
  parts: [
    { label: "Part 1 - Write the take-away fact", tier: "mild",
      steps: ["First, find the whole.", "Next, take one part away.",
        "Then, write the part that is left."],
      worked: (d, x, y, w) => {
        A.ppwBar(d, x, y, w, 15, 8, 7, { h: 15, size: 9 });
        workedLines(d, x, y + 40, w, ["15 - 7 = 8", "15 - 8 = 7"]);
      },
      questions: [
        { q: "9 + 6 = 15, so 15 - 6 = " + BOX, a: BOX + " = 9", m: bar(15, 9, 6, "a") },
        { q: "7 + 5 = 12, so 12 - 5 = " + BOX, a: BOX + " = 7", m: bar(12, 7, 5, "a") },
        { q: "8 + " + BOX + " = 17", a: BOX + " = 9", m: bar(17, 8, 9, "b") },
      ] },
    { label: "Part 2 - Find the missing part", tier: "warm",
      steps: ["First, draw the bar.", "Next, whole take away part.",
        "Then, check by adding."],
      worked: (d, x, y, w) => {
        A.ppwBar(d, x, y, w, 63, 27, 36, { hide: "b", h: 15, size: 9 });
        workedLines(d, x, y + 40, w, ["27 + " + BOX + " = 63", "63 - 27 = 36",
          BOX + " = 36"]);
      },
      questions: [
        { q: "35 + " + BOX + " = 52", a: BOX + " = 17", m: bar(52, 35, 17, "b") },
        { q: BOX + " + 48 = 91", a: BOX + " = 43", m: bar(91, 43, 48, "a") },
        { q: "126 + " + BOX + " = 200", a: BOX + " = 74", m: bar(200, 126, 74, "b") },
      ] },
    { label: "Part 3 - Find the missing whole", tier: "warm",
      steps: ["First, draw the bar.", "Next, add the two parts.",
        "Then, check by taking away."],
      worked: (d, x, y, w) => {
        A.ppwBar(d, x, y, w, 65, 25, 40, { hide: "whole", h: 15, size: 9 });
        workedLines(d, x, y + 40, w, [BOX + " - 25 = 40", "25 + 40 = 65",
          BOX + " = 65"]);
      },
      questions: [
        { q: BOX + " - 24 = 38", a: BOX + " = 62", m: bar(62, 24, 38, "whole") },
        { q: BOX + " - 56 = 27", a: BOX + " = 83", m: bar(83, 56, 27, "whole") },
        { q: BOX + " - 145 = 230", a: BOX + " = 375", m: bar(375, 145, 230, "whole") },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    A.ppwBar(d, x, y, 160, 15, 8, 7, { h: 16, size: 9.5 });
    workedLines(d, x + 180, y + 4, w - 180, ["8 + 7 = 15", "15 - 7 = 8.  Start " +
      "with the whole, take one part away."]);
  },
  scaffold: [
    { q: "9 + 6 = 15, so 15 - 6 = " + BOX, a: BOX + " = 9",
      m: bar(15, 9, 6, "a", { aLabel: "left", bLabel: "take away" }) },
    { q: "7 + 5 = 12, so 12 - 5 = " + BOX, a: BOX + " = 7",
      m: bar(12, 7, 5, "a", { aLabel: "left", bLabel: "take away" }) },
    { q: "8 + " + BOX + " = 17", a: BOX + " = 9  (17 - 8 = 9)",
      m: bar(17, 8, 9, "b", { bLabel: "17 - 8" }) },
  ],
  ext: {
    blurb: "times and divide undo each other",
    steps: ["First, draw an array.", "Next, write two " + X + " and two " + DIV +
      " facts.", "Then, use " + X + " to undo " + DIV + "."],
    worked: (d, x, y) => {
      A.array(d, x, y + 4, 4, 6, { dot: 8, gap: 3 });
      workedLines(d, x + 80, y, 220, ["4 " + X + " 6 = 24,  6 " + X + " 4 = 24",
        "24 " + DIV + " 4 = 6,  24 " + DIV + " 6 = 4",
        BOX + " " + DIV + " 4 = 6?  4 " + X + " 6 = 24", BOX + " = 24"]);
    },
    questions: [
      { q: "Write the fact family for 5 " + X + " 7 = 35.",
        a: "7 " + X + " 5 = 35,  35 " + DIV + " 5 = 7,  35 " + DIV + " 7 = 5" },
      { q: "240 " + DIV + " 20 = " + BOX + ".  Think: 20 " + X + " " + BOX + " = 240.",
        a: BOX + " = 12, because 20 " + X + " 12 = 240" },
      { q: "A baker packs 48 muffins in boxes of 6. She sells 5 boxes. How many " +
          "boxes are left?",
        a: "48 " + DIV + " 6 = 8 boxes.  8 - 5 = 3 boxes left." },
    ],
  },
};

// ===========================================================================
// Session 2 : The Equals Sign Means the Same As
// ===========================================================================

const S2 = {
  n: 2,
  topic: "The Equals Sign Means the Same As",
  callout: "The equals sign means \"is the same as\". Make both sides match.",
  watchFor: "Students who write the answer to the first side in the box (14 " +
    "in 6 + 8 = box + 10). They read = as \"the answer comes next\". " +
    "Send them back to the balance: both sides must be the same amount.",
  parts: [
    { label: "Part 1 - True or false?", tier: "mild",
      steps: ["First, work out the left side.", "Next, work out the right side.",
        "Then, write true or false."],
      worked: (d, x, y, w) => {
        A.equalBars(d, x, y, w - 26, [[7, 8, "7", "8"], [6, 9, "6", "9"]],
          { total: 15 });
        workedLines(d, x, y + 42, w, ["7 + 8 = 15", "6 + 9 = 15", "True"]);
      },
      questions: [
        { q: "5 + 6 = 4 + 7", a: "True. 11 and 11", m: bal("5 + 6", "4 + 7") },
        { q: "9 + 3 = 10 + 3", a: "False. 12 and 13", m: bal("9 + 3", "10 + 3") },
        { q: "8 + 8 = 10 + 6", a: "True. 16 and 16", m: bal("8 + 8", "10 + 6") },
      ] },
    { label: "Part 2 - Find the box", tier: "warm",
      steps: ["First, work out the full side.", "Next, make the other side match.",
        "Then, check both sides."],
      worked: (d, x, y, w) => {
        A.equalBars(d, x, y, w - 26, [[6, 8, "6", "8"], [4, 10, BOX, "10"]],
          { total: 14 });
        workedLines(d, x, y + 42, w, ["6 + 8 = " + BOX + " + 10", "6 + 8 = 14",
          BOX + " = 4"]);
      },
      questions: [
        { q: "9 + 7 = " + BOX + " + 10", a: BOX + " = 6", m: bal("9 + 7", BOX + " + 10") },
        { q: "25 + 18 = 20 + " + BOX, a: BOX + " = 23", m: bal("25 + 18", "20 + " + BOX) },
        { q: "50 - 15 = " + BOX + " - 20", a: BOX + " = 55", m: bal("50 - 15", BOX + " - 20") },
      ] },
    { label: "Part 3 - True or false, without working it out", tier: "warm",
      steps: ["First, compare the numbers.", "Next, did they move the right way?",
        "Then: It is ___ because ___."],
      worked: (d, x, y, w) => {
        workedLines(d, x, y, w, ["27 - 14 = 17 - 4", "27 to 17: 10 less.",
          "14 to 4: ____", "Finish it: It is ____", "because ____."]);
      },
      questions: [
        { q: "46 + 29 = 45 + 30", a: "True. 1 less, then 1 more" },
        { q: "63 - 18 = 65 - 20", a: "True. Both 2 more" },
        { q: "38 + 24 = 40 + 26", a: "False. Both 2 more: 62 and 66" },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    A.balance(d, x + 70, y, 140, "7 + 8", "6 + 9", { size: 9.5, boxH: 18, post: 14 });
    workedLines(d, x + 180, y + 4, w - 180, ["7 + 8 = 15 and 6 + 9 = 15.",
      "Both sides are the same, so it is true."]);
  },
  scaffold: [
    { q: "5 + 6 = 4 + 7", a: "True. 11 and 11",
      m: panned("5 + 6", "4 + 7", "is 11", "is " + BOX) },
    { q: "9 + 3 = 10 + 3", a: "False. 12 and 13",
      m: panned("9 + 3", "10 + 3", "is " + BOX, "is " + BOX) },
    { q: "8 + 8 = 10 + 6", a: "True. 16 and 16",
      m: panned("8 + 8", "10 + 6", "is " + BOX, "is " + BOX) },
  ],
  ext: {
    blurb: "balance with times and divide",
    steps: ["First, work out the side you can.", "Next, make the other side match.",
      "Then, check with the inverse."],
    worked: (d, x, y) => {
      workedLines(d, x, y, 300, ["3 " + X + " 5 = 30 " + DIV + " " + BOX,
        "Left side: 3 " + X + " 5 = 15.",
        "30 " + DIV + " " + BOX + " = 15, and 30 is 2 groups of 15.", BOX + " = 2"]);
    },
    questions: [
      { q: "4 " + X + " 6 = 48 " + DIV + " " + BOX,
        a: BOX + " = 2, because 48 " + DIV + " 2 = 24" },
      { q: "True or false?  15 " + DIV + " 3 = 30 " + DIV + " 6",
        a: "True. Both sides are 5." },
      { q: "Mia has 3 bags of 8 marbles. Leo has the same number of marbles in 4 " +
          "bags. How many in each of Leo's bags?",
        a: "3 " + X + " 8 = 24.  24 " + DIV + " 4 = 6 marbles." },
    ],
  },
};

// ===========================================================================
// Session 3 : Multiplication and Division Undo Each Other
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Multiplication and Division Undo Each Other",
  callout: "To undo divide, multiply. To undo times, divide.",
  watchFor: "Part 3 (i) answered as 2: the student divided 8 by 4. The box is " +
    "the whole that was shared into 4 rows of 8, so multiply: 4 " + X + " 8 = 32. " +
    "Also watch for division facts written with the whole last (4 " + DIV + " 12).",
  parts: [
    { label: "Part 1 - Double and halve", tier: "mild",
      steps: ["First, draw 2 rows.", "Next, double or halve.",
        "Then, write the answer."],
      worked: (d, x, y, w) => {
        A.array(d, x, y, 2, 8, { dot: 8, gap: 3 });
        workedLines(d, x, y + 28, w, ["2 " + X + " 8: 8 + 8 = 16",
          "16 " + DIV + " 2: half is 8", "Double to times. Halve to divide."]);
      },
      questions: [
        { q: "2 " + X + " 6 = " + BOX, a: BOX + " = 12", m: dots(2, 6) },
        { q: "18 " + DIV + " 2 = " + BOX, a: BOX + " = 9", m: dots(2, 9) },
        { q: "2 " + X + " " + BOX + " = 14", a: BOX + " = 7" },
      ] },
    { label: "Part 2 - Write the two divide facts", tier: "warm",
      steps: ["First, draw the array.", "Next, share it into rows.",
        "Then, write two " + DIV + " facts."],
      worked: (d, x, y, w) => {
        A.array(d, x, y, 3, 5, { dot: 8, gap: 3 });
        workedLines(d, x, y + 38, w, ["3 " + X + " 5 = 15", "15 " + DIV + " 3 = 5",
          "15 " + DIV + " 5 = 3"]);
      },
      questions: [
        { q: "4 " + X + " 3 = 12. Two " + DIV + " facts?",
          a: "12 " + DIV + " 3 = 4,  12 " + DIV + " 4 = 3", m: dots(4, 3) },
        { q: "5 " + X + " 10 = 50. Two " + DIV + " facts?",
          a: "50 " + DIV + " 5 = 10,  50 " + DIV + " 10 = 5", m: dots(5, 10) },
        { q: "7 " + X + " 4 = 28. Two " + DIV + " facts?",
          a: "28 " + DIV + " 4 = 7,  28 " + DIV + " 7 = 4", m: dots(7, 4) },
      ] },
    { label: "Part 3 - Find the box", tier: "warm",
      steps: ["First, say the fact family.", "Next, use the inverse.",
        "Then, check it."],
      worked: (d, x, y, w) => {
        A.array(d, x, y, 7, 4, { dot: 5, gap: 2 });
        workedLines(d, x + 32, y, w - 32, [BOX + " " + X + " 4 = 28",
          "28 " + DIV + " 4 = ?", "Finish it:", BOX + " = ?"]);
      },
      questions: [
        { q: BOX + " " + X + " 5 = 35", a: BOX + " = 7" },
        { q: "9 " + X + " " + BOX + " = 54", a: BOX + " = 6" },
        { q: BOX + " " + DIV + " 4 = 8", a: BOX + " = 32" },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    A.array(d, x, y + 4, 2, 8, { dot: 9, gap: 3 });
    workedLines(d, x + 140, y + 2, w - 140, ["2 rows of 8: 8 + 8 = 16, so 2 " + X +
      " 8 = 16.", "Halve 16 back into 2 rows: 16 " + DIV + " 2 = 8."]);
  },
  scaffold: [
    { q: "2 " + X + " 6 = " + BOX, a: BOX + " = 12  (6 + 6)",
      m: (d, x, y, w) => { dots(2, 6)(d, x, y, w);
        L.txt(d, "6 + 6 = ____", x + 4, y + 30, w, { size: 9 }); } },
    { q: "18 " + DIV + " 2 = " + BOX, a: BOX + " = 9  (half of 18)",
      m: (d, x, y, w) => { dots(2, 9)(d, x, y, w);
        L.txt(d, "Half of 18 = ____", x + 4, y + 30, w, { size: 9 }); } },
    { q: "2 " + X + " " + BOX + " = 14", a: BOX + " = 7  (7 + 7 = 14)",
      m: (d, x, y, w) => { dots(2, 7, { colour: "#C9CED0" })(d, x, y, w);
        L.txt(d, "Count one row: ____", x + 4, y + 30, w, { size: 9 }); } },
  ],
  ext: {
    blurb: "bigger numbers",
    steps: ["First, turn the " + DIV + " into a " + X + ".",
      "Next, build up the big number.", "Then, check your answer."],
    worked: (d, x, y) => {
      workedLines(d, x, y, 300, ["240 " + DIV + " 20 = " + BOX +
        "   Think: 20 " + X + " " + BOX + " = 240",
        "20 " + X + " 10 = 200 and 20 " + X + " 2 = 40",
        "10 + 2 = 12 groups of 20", BOX + " = 12"]);
    },
    questions: [
      { q: "17 " + X + " " + BOX + " = 68", a: BOX + " = 4:  17, 34, 51, 68" },
      { q: "3 " + X + " 4 = " + BOX + " " + X + " 2",
        a: BOX + " = 6, because 6 " + X + " 2 = 12" },
      { q: "A farmer plants 96 seeds in rows of 8. Then she plants 5 more rows of " +
          "8. How many rows are there now?",
        a: "96 " + DIV + " 8 = 12 rows.  12 + 5 = 17 rows." },
    ],
  },
};

// ===========================================================================
// Session 4 : Algebra All Together
// ===========================================================================

const S4 = {
  n: 4,
  topic: "Algebra All Together",
  callout: "Read it. Find the box. Choose how to undo it. Check it.",
  watchFor: "Part 3 (h) answered as 27: the student took 20 from 47. The box " +
    "is the start of a take-away, so 47 + 20 = 67. In Part 2, students who add " +
    "every number in the story have not written the number sentence first.",
  parts: [
    { label: "Part 1 - Story to number sentence", tier: "mild",
      steps: ["First, read the story.", "Next, write it with a box.",
        "Then, solve and check."],
      worked: (d, x, y, w) => {
        L.bold(d, "9 shells. Find more. Now 15.", x, y, w, { size: 9 });
        A.ppwBar(d, x, y + 26, w, 15, 9, 6, { hide: "b", h: 14, size: 9 });
        workedLines(d, x, y + 64, w, ["9 + " + BOX + " = 15", BOX + " = 6"]);
      },
      questions: [
        { q: "8 birds. More come. Now 13.", a: "8 + " + BOX + " = 13, so " + BOX + " = 5",
          m: blankBar(8, 5) },
        { q: "14 apples shared by 2.", a: "14 " + DIV + " 2 = 7 each", m: dots(2, 7,
          { colour: "#C9CED0" }) },
        { q: "Some cards. Give 6 away. 9 left.",
          a: BOX + " - 6 = 9, so " + BOX + " = 15", m: blankBar(6, 9) },
      ] },
    { label: "Part 2 - Choose the operation", tier: "warm",
      steps: ["First, find the box.", "Next, choose + - " + X + " or " + DIV + ".",
        "Then, check it."],
      worked: (d, x, y, w) => {
        L.bold(d, "Spent $45. $38 left. Start?", x, y, w, { size: 9 });
        A.ppwBar(d, x, y + 26, w, 83, 45, 38, { hide: "whole", h: 14, size: 9 });
        workedLines(d, x, y + 64, w, [BOX + " - 45 = 38", "45 + 38 = 83"]);
      },
      questions: [
        { q: "96 pages. Read 58. Left?", a: "58 + " + BOX + " = 96, so " + BOX + " = 38",
          m: blankBar(58, 38) },
        { q: "42 pens, 6 boxes. Each box?", a: "6 " + X + " " + BOX + " = 42, so " +
          BOX + " = 7" },
        { q: "72 seats, rows of 9. Rows?", a: BOX + " " + X + " 9 = 72, so " +
          BOX + " = 8" },
      ] },
    { label: "Part 3 - Balance it", tier: "warm",
      steps: ["First, work out one side.", "Next, make the other side match.",
        "Then, check both sides."],
      worked: (d, x, y, w) => {
        A.equalBars(d, x, y, w - 26, [[18, 7, "18", "7"], [20, 5, "20", BOX]],
          { total: 25 });
        workedLines(d, x, y + 42, w, ["Kai says " + BOX + " = 25.",
          "Find his mistake."], { color: C.RED });
      },
      questions: [
        { q: "35 + 16 = 36 + " + BOX, a: BOX + " = 15", m: bal("35 + 16", "36 + " + BOX) },
        { q: "72 - 25 = " + BOX + " - 20", a: BOX + " = 67", m: bal("72 - 25", BOX + " - 20") },
        { q: "40 = " + BOX + " + " + BOX + ". Find two ways.", a: "Any pair that makes " +
          "40, like 25 + 15 or 30 + 10" },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    A.ppwBar(d, x, y, 160, 15, 9, 6, { hide: "b", h: 16, size: 9.5 });
    workedLines(d, x + 180, y + 2, w - 180, ["9 shells. Find more. Now 15.",
      "9 + " + BOX + " = 15, so " + BOX + " = 6."]);
  },
  scaffold: [
    { q: "8 birds. More come. Now 13.", a: "8 + " + BOX + " = 13, so " + BOX + " = 5",
      m: (d, x, y, w) => { bar(13, 8, 5, "b")(d, x, y, w);
        A.eq(d, "8 + " + BOX + " = 13", x + 4, y + 42, { size: 9.5 }); } },
    { q: "14 apples shared by 2.", a: "14 " + DIV + " 2 = 7 each",
      m: (d, x, y, w) => { dots(2, 7)(d, x, y, w);
        L.txt(d, "Half of 14 = ____", x + 4, y + 30, w, { size: 9 }); } },
    { q: "Some cards. Give 6 away. 9 left.", a: BOX + " - 6 = 9, so " + BOX + " = 15",
      m: (d, x, y, w) => { bar(15, 6, 9, "whole")(d, x, y, w);
        A.eq(d, "6 + 9 = " + BOX, x + 4, y + 42, { size: 9.5 }); } },
  ],
  ext: {
    blurb: "more than one step",
    steps: ["First, find what each step asks.", "Next, solve one step at a time.",
      "Then, check with the inverse."],
    worked: (d, x, y) => {
      workedLines(d, x, y, 300, ["3 packs of 8 pencils shared by 4 kids.",
        "Step 1:  3 " + X + " 8 = 24 pencils", "Step 2:  24 " + DIV + " 4 = 6",
        "6 pencils each"]);
    },
    questions: [
      { q: "5 bags of 12 apples. 15 are eaten. The rest go equally into 9 bowls. " +
          "How many in each bowl?",
        a: "5 " + X + " 12 = 60.  60 - 15 = 45.  45 " + DIV + " 9 = 5." },
      { q: "4 " + X + " 6 = " + BOX + " " + X + " 3", a: BOX + " = 8, because 8 " +
        X + " 3 = 24" },
      { q: "The answer is 36. Write a " + X + " and a " + DIV + " sentence, each " +
          "with a box.",
        a: "Like 4 " + X + " " + BOX + " = 36 (9) and 72 " + DIV + " " + BOX +
          " = 36 (2)" },
    ],
  },
};

// ===========================================================================
// Build
// ===========================================================================

const SESSIONS = [S1, S2, S3, S4];
const JOBS = [];
SESSIONS.forEach((S) => {
  JOBS.push([PRACTICE_NAME[S.n] + ".pdf", (d) => practice(d, S)]);
  JOBS.push(["Session " + S.n + " Enabling Scaffold.pdf", (d) => {
    let last = 0;
    HALF_TOPS.forEach((top) => { last = scaffoldHalf(d, S, top); });
    L.cutLine(d, CUT_Y);
    pageBottom(d, S, "mild");
    guard(last, "S" + S.n + " scaffold");
  }]);
  JOBS.push(["Session " + S.n + " Extension.pdf", (d) => {
    let last = 0;
    HALF_TOPS.forEach((top) => { last = extensionHalf(d, S, top); });
    L.cutLine(d, CUT_Y);
    pageBottom(d, S, "spicy");
    guard(last, "S" + S.n + " extension");
  }]);
  JOBS.push(["Session " + S.n + " Answer Key.pdf", (d) => answerKey(d, S)]);
});

(async () => {
  for (const [name, fn] of JOBS) {
    const doc = L.newDoc(name.replace(".pdf", ""));
    fn(doc);
    const pages = doc.bufferedPageRange().count;
    if (pages !== 1) warnings.push("PAGE COUNT in " + name + " -> " + pages);
    try {
      await L.writeDoc(doc, path.join(OUT, name));
      console.log("  " + name + (pages === 1 ? "" : "   [" + pages + " pages]"));
    } catch (err) {
      if (err && err.code === "EBUSY") {
        warnings.push("LOCKED, not rewritten: " + name + " (close it and re-run)");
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
