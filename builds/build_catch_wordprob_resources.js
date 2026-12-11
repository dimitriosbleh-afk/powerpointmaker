/**
 * Term 4 Week 8 - Number: Worded Problems (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Term4_Week8_Number_Worded_Problems/
 *              "Sessions 1-4, Week 8 - Number_ Worded Problems.pptx"
 *
 * Three sheets per session, each lifted from that session's two Your Turn
 * slides. There is no practice sheet: the core Your Turn runs off the slide and
 * the grid book.
 *
 *   Session N Enabling Scaffold   Mild, Level 2 (VC2M2N04-N06, A03-A04): Part 1
 *                                 with the bar, array or groups drawn, two-up
 *   Session N Extension           Spicy, Level 5 (VC2M5N06-N09): the second Your
 *                                 Turn slide, two-up, working in the grid book
 *   Session N Answer Key          teacher: every tier plus Watch for
 *
 * Usage:  node builds/build_catch_wordprob_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const P = require("./_catch_pv_ws_vis.js");
const A = require("./_catch_algebra_ws_vis.js");
const W = require("./_catch_va_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";
const X = "×";
const DIV = "÷";
const BOX = A.BOX;
const ORANGE = "#E8721B";

const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

const TINY = { colW: 22, headH: 11, gapH: 12, rowH: 19, size: 12 };
const MICRO = { colW: 18, headH: 9, gapH: 10, rowH: 15, size: 10 };

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Term4_Week8_Number_Worded_Problems", "Resources");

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

const SHEET_LABEL = { mild: "Enabling Scaffold", spicy: "Extension", key: "Answer Key" };

function pageTop(doc, S, tier, subtitle) {
  const y = L.header(doc, { title: "Session " + S.n + "   |   " + S.topic,
    subtitle: subtitle, tier: tier });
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

function workedLines(doc, x, y, w, lines, o) {
  let cy = y;
  lines.forEach((line, i) => {
    cy = A.qText(doc, line, x, cy, w, Object.assign({ size: 9,
      color: i === lines.length - 1 ? C.ANSWER : C.CHALK }, o || {})) + 2;
  });
  return cy;
}

// -- drawn models -----------------------------------------------------------

/** The whole on top, `n` equal parts under it. hide: "total" | "each". */
function groupBar(doc, x, y, w, n, each, total, o) {
  const opt = o || {};
  const h = opt.h || 16;
  const size = opt.size || 9.5;
  doc.save().rect(x, y, w, h).fillColor(C.CHALK).fill().restore();
  L.bold(doc, opt.hide === "total" ? "?" : String(total), x, y + h / 2 - size * 0.6,
    w, { size: size, color: "#FFFFFF", align: "center", nowrap: true });
  const pw = w / n;
  for (let i = 0; i < n; i++) {
    const px = x + i * pw;
    doc.save().rect(px, y + h + 3, pw, h).fillColor(i % 2 ? C.BLUE : ORANGE)
      .fill().rect(px, y + h + 3, pw, h).lineWidth(0.7).strokeColor(C.CHALK)
      .stroke().restore();
    L.bold(doc, opt.hide === "each" ? "?" : String(each), px,
      y + h + 3 + h / 2 - size * 0.6, pw,
      { size: pw < 18 ? size - 2 : size, color: "#FFFFFF", align: "center",
        nowrap: true });
  }
  return y + 2 * h + 3;
}

/** `n` empty circles (for sharing), or with `per` dots in each. */
function circles(doc, x, y, n, per, o) {
  const opt = o || {};
  const d = opt.d || 34;
  const gap = opt.gap || 8;
  for (let i = 0; i < n; i++) {
    const cx = x + i * (d + gap) + d / 2;
    const cy = y + d / 2;
    doc.save().circle(cx, cy, d / 2).lineWidth(1.1).strokeColor(C.CHALK).stroke()
      .restore();
    const cols = Math.min(per, 3);
    for (let k = 0; k < per; k++) {
      const dx = cx + ((k % cols) - (cols - 1) / 2) * 8;
      const dy = cy + (Math.floor(k / cols) - (Math.ceil(per / cols) - 1) / 2) * 8;
      doc.save().circle(dx, dy, 2.8).fillColor(ORANGE).fill().restore();
    }
  }
  return y + d;
}

/** A blank set-out for a scaffold cell. */
const blankCols = (doc, x, y, top, bottom, op, heads) =>
  W.frame(doc, x, y, top, bottom, Object.assign({}, TINY,
    { heads: heads || ["T", "O"], op: op, aboveBlank: true, rowBox: true }));

/** A sentence to complete, printed large. */
function fillIn(doc, x, y, w, text) {
  return A.qText(doc, text, x, y, w, { size: 11 }) + 4;
}

// -- the three sheets -------------------------------------------------------

/** A question cell: tag, question, then the pre-drawn model under it. */
function qCell(doc, tag, item, x, y, w, h) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  L.bold(doc, tag, x + 6, y + 6, 20, { size: 9.5 });
  const cy = A.qText(doc, item.q, x + 24, y + 6, w - 30, { size: 9.5 });
  if (item.m) item.m(doc, x + 8, cy + 6, w - 16, y + h - 6 - (cy + 6));
}

function scaffoldHalf(doc, S, top) {
  let y = halfTop(doc, S, "Your Turn (Mild) - the first one is done for you", top,
    "mild");
  y = P.stepsStrip(doc, M, y, CW, S.mildSteps, { size: 7.5, h: 16 }) + 6;

  const likeH = S.likeH || 84;
  L.rrect(doc, M, y, CW, likeH, 4, A.PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  S.scaffoldLike(doc, M + 80, y + 7, CW - 96);
  y += likeH + 8;

  const gap = 8;
  const w = (CW - gap * 2) / 3;
  const cellH = S.scaffoldH || 168;
  S.scaffold.forEach((item, i) => {
    qCell(doc, "(" + "abc"[i] + ")", item, M + i * (w + gap), y, w, cellH);
  });
  y += cellH;
  return guardHalf(top, y, "S" + S.n + " scaffold half");
}

function extensionHalf(doc, S, top) {
  let y = halfTop(doc, S, "Extension (Spicy) - " + S.ext.blurb, top, "spicy");
  const panelH = S.ext.panelH || 104;
  L.rrect(doc, M, y, CW, panelH, 4, A.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move:", M + 8, y + 5, 80, { size: 9, color: C.BLUE });
  S.ext.worked(doc, M + 10, y + 19, 300);
  let sy = y + 19;
  S.ext.steps.forEach((s) => {
    L.bold(doc, s, M + 330, sy, CW - 340, { size: 8.5 });
    sy += 14;
  });
  y += panelH + 8;
  L.txt(doc, "Show all of your working in your maths grid book. Write only the " +
    "answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 15;
  S.ext.questions.forEach((item, i) => {
    L.bold(doc, "(" + "jkl"[i] + ")", M, y, 20, { size: 9.5 });
    y = A.qText(doc, item.q, M + 22, y, CW - 22, { size: 9.5 }) + 4;
    P.answerRule(doc, M + 22, y, CW - 60, "Answer:", { labelW: 46, size: 8.5 });
    y += 24;
  });
  return guardHalf(top, y, "S" + S.n + " extension half");
}

function tierBlock(doc, y, label, color, answers) {
  let cy = L.section(doc, label, M, y, CW, color) + 2;
  answers.forEach((line) => {
    cy = A.qText(doc, line, M + 12, cy, CW - 16, { size: 9.5, regular: true }) + 5;
  });
  return cy + 8;
}

function answerKey(doc, S) {
  let y = pageTop(doc, S, "key", "Answers for the Your Turn slide, Scaffold and " +
    "Extension");
  const letters = "abcdefghi";
  y = tierBlock(doc, y, "Your Turn slide 1 (grid book)", C.CORE,
    S.parts.map((part, p) => part.label + ":  " + part.answers.map((a, i) =>
      "(" + letters[p * 3 + i] + ") " + a).join("   ")));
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

// -- model builders for scaffold cells ---------------------------------------

/** Bar on the left, blank columns on the right, sentence underneath. */
const barAndCols = (whole, a, b, hide, top, bottom, op, sentence, labels) =>
  (doc, x, y, w) => {
    A.ppwBar(doc, x, y + 2, 78, whole, a, b, { hide: hide, h: 16, size: 9.5,
      aLabel: labels && labels[0], bLabel: labels && labels[1] });
    blankCols(doc, x + w - W.frameW(["T", "O"], TINY) + 2, y - 4, top, bottom, op);
    fillIn(doc, x, y + 98, w, sentence);
  };

/** An array with the repeated addition and the times sentence to finish. */
const arrayAndSum = (rows, cols, addLine, timesLine, label) => (doc, x, y, w) => {
  const size = A.array(doc, x + 4, y + 2, rows, cols, { dot: 8, gap: 4 });
  L.bold(doc, label || rows + " rows of " + cols, x + size.w + 14, y + 4, w - size.w - 14,
    { size: 8.5, color: C.CHALK_MID });
  fillIn(doc, x, y + Math.max(size.h, 30) + 12, w, addLine);
  fillIn(doc, x, y + Math.max(size.h, 30) + 34, w, timesLine);
};

/** Empty circles to deal into, then the sentences to finish. */
const shareCircles = (n, divLine, timesLine) => (doc, x, y, w) => {
  const d = Math.min(36, (w - (n - 1) * 6) / n);
  circles(doc, x, y + 2, n, 0, { d: d, gap: 6 });
  fillIn(doc, x, y + d + 14, w, divLine);
  fillIn(doc, x, y + d + 36, w, timesLine);
};

/** A row of dots to ring in groups, then the sentences. */
const ringDots = (count, divLine, timesLine) => (doc, x, y, w) => {
  const perRow = 10;
  for (let i = 0; i < count; i++) {
    doc.save().circle(x + 6 + (i % perRow) * 14, y + 6 + Math.floor(i / perRow) * 14,
      4).fillColor(ORANGE).fill().restore();
  }
  const rows = Math.ceil(count / perRow);
  L.bold(doc, "Ring groups of 5.", x, y + rows * 14 + 4, w, { size: 8.5,
    color: C.CHALK_MID });
  fillIn(doc, x, y + rows * 14 + 22, w, divLine);
  fillIn(doc, x, y + rows * 14 + 44, w, timesLine);
};

/** An equal-groups bar with the sentence to finish. */
const groupsAndSentence = (n, each, total, hide, line1, line2) =>
  (doc, x, y, w) => {
    groupBar(doc, x, y + 2, w - 4, n, each, total, { hide: hide });
    fillIn(doc, x, y + 48, w, line1);
    if (line2) fillIn(doc, x, y + 70, w, line2);
  };

// ===========================================================================
// Session 1 : Add or Subtract? Draw the Bar
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Add or Subtract? Draw the Bar",
  callout: "Draw the bar. Whole missing: add. Part missing: subtract.",
  watchFor: "Adding every number in the story (A in Hinge 1): ask which number is " +
    "the whole. Taking the smaller digit from the bigger in each column (213 for " +
    "372 - 185): the top number is the whole - rename when the top digit is too " +
    "small. In Part 3, (h) 524 - " + BOX + " = 286: 524 is the whole, so the box " +
    "is 524 - 286.",
  mildSteps: ["First, look at the bar.", "Next, whole or part missing? + or -?",
    "Then, finish the sentence and the columns."],
  scaffoldLike: (d, x, y, w) => {
    A.ppwBar(d, x, y + 4, 110, 83, 35, 48, { hide: "whole", h: 18, size: 10,
      aLabel: "Ana", bLabel: "Ben" });
    W.frame(d, x + 135, y - 4, 35, 48, Object.assign({}, TINY, { heads: ["T", "O"],
      op: "+", above: { 0: "1" }, answer: 83 }));
    workedLines(d, x + 225, y + 2, w - 225, ["Ana has 35 stickers. Ben has 48.",
      "The whole is missing: add.", "35 + 48 = 83. 13 ones: rename 1 ten.",
      "They have 83 stickers."]);
  },
  scaffold: [
    { q: "Jo has 46 stickers. Kim has 38. How many in all?",
      a: "46 + 38 = 84 stickers (whole missing)",
      m: barAndCols(84, 46, 38, "whole", 46, 38, " ", "46 __ 38 = " + BOX,
        ["Jo", "Kim"]) },
    { q: "72 people on a bus. 35 get off. How many are left?",
      a: "72 - 35 = 37 people (part missing)",
      m: barAndCols(72, 35, 37, "b", 72, 35, " ", "72 __ 35 = " + BOX,
        ["off", "left"]) },
    { q: "A book has 63 pages. Max read 27. How many to go?",
      a: "63 - 27 = 36 pages (part missing)",
      m: barAndCols(63, 27, 36, "b", 63, 27, " ", "63 __ 27 = " + BOX,
        ["read", "to go"]) },
  ],
  parts: [
    { label: "Part 1", answers: ["84", "37", "36"] },
    { label: "Part 2", answers: ["425", "275", "337"] },
    { label: "Part 3", answers: [BOX + " = 377", BOX + " = 238", "432"] },
  ],
  ext: {
    blurb: "two steps, estimate first",
    steps: ["First, estimate the answer.", "Next, solve one step at a time.",
      "Then, compare. Is it close?"],
    worked: (d, x, y) => {
      workedLines(d, x, y, 150, ["Zoe has $350. Shoes $145,", "a hat $38. How much left?",
        "Estimate: 350 - 150 - 40 = 160", "1: 145 + 38 = 183", "2: 350 - 183 = 167",
        "$167 is close to $160."]);
      W.frame(d, x + 172, y - 4, 350, 183, Object.assign({}, MICRO, {
        heads: ["H", "T", "O"], op: "-", above: { 2: "10", 1: "14", 0: "2" },
        strikes: [0, 1], answer: 167 }));
    },
    questions: [
      { q: "Ava has $460. A bike is $268 and a helmet is $47. How much is left? " +
          "Estimate first.",
        a: "$268 + $47 = $315.  $460 - $315 = $145  (estimate 460 - 270 - 50 = 140)" },
      { q: "Leo says 742 - 386 = 456. Estimate to check. Is he right? Fix it.",
        a: "No. About 740 - 390 = 350. It is 356 - he forgot the renamed hundred." },
      { q: "Two classes have 1365 cans. Class A has 728. How many more cans does " +
          "Class A have than Class B?",
        a: "Class B: 1365 - 728 = 637.  728 - 637 = 91 more" },
    ],
  },
};

// ===========================================================================
// Session 2 : Equal Groups and Times as Many
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Equal Groups and Times as Many",
  callout: "Equal groups and the total is missing: multiply.",
  watchFor: "Adding the times number for times as many (37 + 5 instead of 37 " + X +
    " 5): draw the comparison bar. Forgetting the renamed tens (142 for 26 " + X +
    " 7): multiply the tens, THEN add the renamed tens. Writing each product side " +
    "by side (1442).",
  mildSteps: ["First, count the rows.", "Next, add the same number each time.",
    "Then, write the " + X + " sentence."],
  scaffoldLike: (d, x, y, w) => {
    A.array(d, x + 4, y + 6, 3, 4, { dot: 10, gap: 5 });
    workedLines(d, x + 80, y + 2, w - 80, ["3 bags with 4 apples in each.",
      "Equal groups: 4 + 4 + 4 = 12.", "3 rows of 4 is 3 " + X + " 4.",
      "3 " + X + " 4 = 12 apples."]);
  },
  scaffold: [
    { q: "5 bags with 4 apples in each. How many apples?",
      a: "4 + 4 + 4 + 4 + 4 = 20, so 5 " + X + " 4 = 20 apples",
      m: arrayAndSum(5, 4, "4 + 4 + 4 + 4 + 4 = " + BOX, "5 " + X + " 4 = " + BOX) },
    { q: "3 trays with 8 muffins on each. How many muffins?",
      a: "8 + 8 + 8 = 24, so 3 " + X + " 8 = 24 muffins",
      m: arrayAndSum(3, 8, "8 + 8 + 8 = " + BOX, "3 " + X + " 8 = " + BOX) },
    { q: "9 kids have 2 shoes each. How many shoes?",
      a: "Double 9 = 18, so 9 " + X + " 2 = 18 shoes",
      m: arrayAndSum(2, 9, "Double 9 = " + BOX, "9 " + X + " 2 = " + BOX,
        "9 pairs") },
  ],
  scaffoldH: 176,
  parts: [
    { label: "Part 1", answers: ["20", "24", "18"] },
    { label: "Part 2", answers: ["144", "315", "208"] },
    { label: "Part 3", answers: ["54", "138", "105"] },
  ],
  ext: {
    blurb: "the rounding trick",
    steps: ["First, round to a friendly number.", "Next, multiply that number.",
      "Then, take off the extra."],
    worked: (d, x, y) => {
      groupBar(d, x, y, 140, 5, 96, 480, { hide: "total", h: 14, size: 8.5 });
      workedLines(d, x + 160, y - 2, 150, ["5 scooters at $96 each.",
        "$96 is close to $100.", "5 " + X + " $100 = $500",
        "5 " + X + " $4 = $20 too much", "$500 - $20 = $480"]);
    },
    questions: [
      { q: "6 bikes cost $98 each. Use the rounding trick. What is the total?",
        a: "6 " + X + " $100 = $600.  6 " + X + " $2 = $12.  $600 - $12 = $588" },
      { q: "4 bags of dog food cost $49 each. Use the trick. What is the total?",
        a: "4 " + X + " $50 = $200.  4 " + X + " $1 = $4.  $200 - $4 = $196" },
      { q: "Is $500 enough for 7 helmets at $69 each? Use the trick. How much is " +
          "left?",
        a: "7 " + X + " $70 = $490.  $490 - $7 = $483.  Yes, $17 left" },
    ],
  },
};

// ===========================================================================
// Session 3 : Share or Group? Divide
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Share or Group? Divide",
  callout: "Total known, a group missing: divide. Check with " + X + ".",
  watchFor: "Saying the answer is always the number of groups (Hinge 1): point at " +
    "the box in the bar. Not renaming the leftover tens (22 r 1 for 87 " + DIV +
    " 3): leftover tens become ones and are shared too. Multiplying instead of " +
    "dividing when the total is given.",
  mildSteps: ["First, deal them out or ring the groups.", "Next, count.",
    "Then, write " + DIV + " and " + X + "."],
  scaffoldLike: (d, x, y, w) => {
    circles(d, x, y + 4, 2, 4, { d: 36, gap: 8 });
    workedLines(d, x + 100, y + 2, w - 100, ["8 counters shared by 2 people.",
      "Deal one at a time: 4 each.", "8 " + DIV + " 2 = 4   and   2 " + X + " 4 = 8",
      "Each person gets 4."]);
  },
  scaffold: [
    { q: "18 socks shared by 2 kids. How many each?",
      a: "18 " + DIV + " 2 = 9 each;  2 " + X + " 9 = 18",
      m: shareCircles(2, "18 " + DIV + " 2 = " + BOX, "2 " + X + " " + BOX + " = 18") },
    { q: "20 cards in groups of 5. How many groups?",
      a: "20 " + DIV + " 5 = 4 groups;  4 " + X + " 5 = 20",
      m: ringDots(20, "20 " + DIV + " 5 = " + BOX, BOX + " " + X + " 5 = 20") },
    { q: "$36 shared by 4 people. How much each?",
      a: "36 " + DIV + " 4 = $9 each;  4 " + X + " 9 = 36",
      m: shareCircles(4, "36 " + DIV + " 4 = " + BOX, "4 " + X + " " + BOX + " = 36") },
  ],
  parts: [
    { label: "Part 1", answers: ["9", "4", "$9 each"] },
    { label: "Part 2", answers: ["16", "15", "12"] },
    { label: "Part 3", answers: ["12 rows", "24 buckets", "18 coins"] },
  ],
  ext: {
    blurb: "what the remainder means",
    steps: ["First, divide. Write any remainder.", "Next, ask what it means.",
      "Then, round up or down, or say what is left."],
    worked: (d, x, y) => {
      W.divFrame(d, x + 6, y + 10, 4, 53, { quotient: 13, rem: 1, renamed: { 1: "1" },
        heads: ["T", "O"], size: 15 });
      workedLines(d, x + 110, y - 2, 190, ["53 children. Each car holds 4.",
        "53 " + DIV + " 4 = 13 r 1", "13 cars hold 52. 1 child is left.",
        "That child needs a car: 14 cars."]);
    },
    questions: [
      { q: "95 stickers shared by 4 kids. How many does each get? How many are left?",
        a: "95 " + DIV + " 4 = 23 r 3: 23 each, 3 left over" },
      { q: "87 people go to the zoo. A van holds 6. How many vans are needed?",
        a: "87 " + DIV + " 6 = 14 r 3, so 15 vans (round up)" },
      { q: "A baker has 75 eggs. A box holds 6. How many full boxes can she fill?",
        a: "75 " + DIV + " 6 = 12 r 3, so 12 full boxes (round down - 3 eggs left)" },
    ],
  },
};

// ===========================================================================
// Session 4 : Choose the Operation
// ===========================================================================

const S4 = {
  n: 4,
  topic: "Choose the Operation",
  callout: "Draw it first. The bar tells you the operation.",
  watchFor: "Starting with the last two numbers in a two-step problem (24 - 19 " +
    "first): ask what you must know first. Stopping after step 1. Answers far " +
    "from the estimate (2856 for 7 " + X + " 48). In (h), adding the 3 teachers " +
    "before dividing.",
  mildSteps: ["First, look at the bar.", "Next, choose +, -, " + X + " or " + DIV + ".",
    "Then, finish the sentence."],
  scaffoldLike: (d, x, y, w) => {
    A.ppwBar(d, x, y + 4, 110, 50, 27, 23, { hide: "b", h: 18, size: 10,
      aLabel: "spent", bLabel: "change" });
    workedLines(d, x + 135, y + 2, w - 135, ["You have $50. You spend $27.",
      "$50 is the whole. The change is a part.", "Part missing: subtract.",
      "$50 - $27 = $23 change."]);
  },
  scaffold: [
    { q: "A ball is $14. A bat is $25. How much for both?",
      a: "+ : $14 + $25 = $39",
      m: (doc, x, y, w) => {
        A.ppwBar(doc, x, y + 2, w - 4, 39, 14, 25, { hide: "whole", h: 16,
          size: 9.5, aLabel: "ball", bLabel: "bat" });
        fillIn(doc, x, y + 56, w, "$14 __ $25 = " + BOX);
      } },
    { q: "9 kids each give $5. How much in total?",
      a: X + " : 9 " + X + " $5 = $45",
      m: groupsAndSentence(9, 5, 45, "total", "9 __ $5 = " + BOX) },
    { q: "$40 is shared by 4 kids. How much each?",
      a: DIV + " : $40 " + DIV + " 4 = $10",
      m: groupsAndSentence(4, 10, 40, "each", "$40 __ 4 = " + BOX) },
  ],
  scaffoldH: 140,
  parts: [
    { label: "Part 1", answers: ["$39", "$45", "$10 each"] },
    { label: "Part 2", answers: ["531", "192", "19 tables"] },
    { label: "Part 3", answers: ["$15 left", "27 per bus",
      "open: 5 groups of 26 = 130"] },
  ],
  ext: {
    blurb: "plan a budget",
    steps: ["First, estimate the total.", "Next, plan the steps in order.",
      "Then, answer. Is it reasonable?"],
    worked: (d, x, y) => {
      workedLines(d, x, y, 300, ["4 tents at $96 each, and food for $57. Is $450 " +
        "enough?", "Estimate: 4 " + X + " $100 + $60 = $460. Close to $450 - check!",
        "1: 4 " + X + " $100 = $400, take off 4 " + X + " $4 = $16: $384",
        "2: $384 + $57 = $441    3: $450 - $441 = $9 spare",
        "Yes, $450 is enough."]);
    },
    questions: [
      { q: "27 kids go on an excursion. Tickets are $8 each. The bus costs $189. " +
          "What is the total cost?",
        a: "27 " + X + " $8 = $216.  $216 + $189 = $405" },
      { q: "58 kids go camping. Each tent sleeps 4. How many tents are needed? " +
          "Explain the remainder.",
        a: "58 " + DIV + " 4 = 14 r 2, so 15 tents - 2 kids still need a tent" },
      { q: "You have $100. Apples are $6 a box, pears $9 a box. Buy at least 2 of " +
          "each. Get as close to $100 as you can.",
        a: "Open. $100 cannot be made exactly; $99 is best (9 apples + 5 pears, " +
          "12 + 3, 6 + 7 or 3 + 9). Accept any plan at or under $100." },
    ],
  },
};

// ===========================================================================
// Build
// ===========================================================================

const SESSIONS = [S1, S2, S3, S4];
const JOBS = [];
SESSIONS.forEach((S) => {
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
