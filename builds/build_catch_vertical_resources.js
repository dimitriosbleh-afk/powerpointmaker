/**
 * Term 4 Week 4 - Number: Vertical Algorithms (Year 3/4) - CATCH companion
 * resources.
 *
 * Source deck: output/CATCH_Term4_Week4_Number_Vertical_Algorithms/
 *              "Sessions 1-4, Week 4 - Number_ Vertical Algorithms.pptx"
 *
 * Four sheets per session, each lifted from that session's two Your Turn
 * slides:
 *
 *   Session N ... Practice        (optional) the first Your Turn slide exactly -
 *                                 Part 1 and both Core parts, same questions,
 *                                 same order - with each question's columns
 *                                 drawn, dashed rename boxes and answer boxes
 *   Session N Enabling Scaffold   Mild, Level 2 (VC2M2N04-N06): Part 1 with the
 *                                 blocks, arrays or bars drawn, two-up
 *   Session N Extension           Spicy, Level 5 (VC2M5N06-N09): the second Your
 *                                 Turn slide, two-up, working in the grid book
 *   Session N Answer Key          teacher, all tiers plus Watch for
 *
 * Usage:  node builds/build_catch_vertical_resources.js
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

const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

// Compact set-outs for worked-example panels.
const TINY = { colW: 22, headH: 11, gapH: 12, rowH: 19, size: 12 };
const MICRO = { colW: 20, headH: 10, gapH: 11, rowH: 16, size: 11 };

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Term4_Week4_Number_Vertical_Algorithms", "Resources");

// Must match PRACTICE_NAME in builds/_va_common.py - the deck's Explore slide
// hyperlinks to these filenames.
const PRACTICE_NAME = {
  1: "Session 1 Column Addition Practice",
  2: "Session 2 Column Subtraction Practice",
  3: "Session 3 Column Multiplication Practice",
  4: "Session 4 Market Day Planner",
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

/** A question cell: tag, question, an optional pre-drawn model, then an
 *  answer line pinned to the bottom of the cell (unless o.noAnswer). */
function qCell(doc, tag, item, x, y, w, h, o) {
  const opt = o || {};
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  L.bold(doc, tag, x + 6, y + 6, 20, { size: 9.5 });
  const cy = A.qText(doc, item.q, x + 24, y + 6, w - 30, { size: opt.qSize || 9.5 });
  // The model is handed the height left above the answer line.
  if (item.m) item.m(doc, x + 8, cy + 6, w - 16, y + h - (opt.noAnswer ? 6 : 24) - (cy + 6));
  if (!opt.noAnswer) {
    L.bold(doc, opt.answerLabel || "Answer:", x + 6, y + h - 17, 44,
      { size: 8, color: C.CHALK_MID, nowrap: true });
    L.rule(doc, x + 46, y + h - 7, w - 54, "#5A625F");
  }
}

const TIER_COLOUR = { mild: C.MILD, warm: C.CORE, spicy: C.SPICY };

function workedLines(doc, x, y, w, lines, o) {
  let cy = y;
  lines.forEach((line, i) => {
    cy = A.qText(doc, line, x, cy, w, Object.assign({ size: 9,
      color: i === lines.length - 1 ? C.ANSWER : C.CHALK }, o || {})) + 2;
  });
  return cy;
}

// -- Practice: the first Your Turn slide, as a sheet --------------------------

function practice(doc, S) {
  let y = pageTop(doc, S, "core", S.practiceSubtitle ||
    "Your Turn - the same questions as the slide");
  if (S.beforeParts) y = S.beforeParts(doc, y);
  const panelW = 150;
  const cellGap = 7;
  const cellW = (CW - panelW - 8 - cellGap * 2) / 3;
  const rowH = S.rowH || 144;
  S.parts.forEach((part, p) => {
    y = L.section(doc, part.label, M, y, CW, TIER_COLOUR[part.tier]);
    y = L.instruction(doc, part.steps.join("  "), M, y - 2, CW);
    L.workedPanel(doc, M, y, panelW, rowH, (d, ix, iy, iw) =>
      part.worked(d, ix, iy, iw), "Like this");
    part.questions.forEach((item, i) => {
      qCell(doc, "(" + "abcdefghi"[p * 3 + i] + ")", item,
        M + panelW + 8 + i * (cellW + cellGap), y, cellW, rowH,
        { noAnswer: S.noAnswer, qSize: S.qSize });
    });
    y += rowH + 8;
  });
  L.bold(doc, "Ask yourself:", M, CALLOUT_Y - 26, 70, { size: 8.5, nowrap: true });
  P.stepsStrip(doc, M + 70, CALLOUT_Y - 30, CW - 70, ["1. Line up", "2. Ones first",
    "3. Rename?", "4. Check it"], { size: 8.5, h: 20 });
  L.callout(doc, S.callout, M, CALLOUT_Y, CW);
  pageBottom(doc, S, "core");
  if (y > CALLOUT_Y - 34) warnings.push("CALLOUT CLASH S" + S.n + " practice y=" + y);
}

// -- Enabling Scaffold: Part 1 at Level 2, models drawn, two-up --------------

function scaffoldHalf(doc, S, top) {
  const part = S.parts[0];
  let y = halfTop(doc, S, "Your Turn (Mild) - the first one is done for you", top,
    "mild");
  y = P.stepsStrip(doc, M, y, CW, part.steps, { size: 7.5, h: 16 }) + 6;

  const likeH = S.likeH || 92;
  L.rrect(doc, M, y, CW, likeH, 4, A.PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  S.scaffoldLike(doc, M + 80, y + 6, CW - 96);
  y += likeH + 8;

  const gap = 8;
  const w = (CW - gap * 2) / 3;
  const cellH = S.scaffoldH || 140;
  S.scaffold.forEach((item, i) => {
    qCell(doc, "(" + "abc"[i] + ")", item, M + i * (w + gap), y, w, cellH,
      { noAnswer: S.scaffoldNoAnswer });
  });
  y += cellH;
  if (S.scaffoldExtra) y = S.scaffoldExtra(doc, y + 8);
  return guardHalf(top, y, "S" + S.n + " scaffold half");
}

// -- Extension: the second Your Turn slide, two-up ---------------------------

function extensionHalf(doc, S, top) {
  let y = halfTop(doc, S, "Extension (Spicy) - " + S.ext.blurb, top, "spicy");
  L.rrect(doc, M, y, CW, 100, 4, A.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move:", M + 8, y + 5, 80, { size: 9, color: C.BLUE });
  S.ext.worked(doc, M + 10, y + 19, 300);
  let sy = y + 19;
  S.ext.steps.forEach((s) => {
    L.bold(doc, s, M + 330, sy, CW - 340, { size: 8.5 });
    sy += 14;
  });
  y += 108;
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
    S.scaffold.map((q, i) => "(" + "abc"[i] + ") " + q.a)
      .concat(S.scaffoldExtraKey ? [S.scaffoldExtraKey] : []));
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

// -- drawing shortcuts ---------------------------------------------------------

/** A blank set-out for a practice cell, centred in the cell. */
const cols = (top, bottom, op, o) => (doc, x, y, w) => {
  const heads = (o && o.heads) || ["H", "T", "O"];
  const fw = W.frameW(heads);
  W.frame(doc, x + (w - fw) / 2 + 9, y, top, bottom,
    Object.assign({ op: op, aboveBlank: true, heads: heads }, o || {}));
};

/** A worked set-out for a "Like this" panel, then its lines underneath. */
const workedCols = (top, bottom, op, answer, above, strikes, lines, o) =>
  (d, x, y, w) => {
    const opt = Object.assign({}, TINY, o || {});
    const heads = opt.heads || ["H", "T", "O"];
    const fw = W.frameW(heads, TINY);
    const bottomY = W.frame(d, x + (w - fw) / 2 + 9, y, top, bottom,
      Object.assign({}, opt, { op: op, answer: answer, above: above,
        strikes: strikes || [] }));
    workedLines(d, x, bottomY + 3, w, lines);
  };

/** Blocks for both numbers, then the set-out with dashed rename boxes. */
const blocksAndCols = (a, b, op) => (doc, x, y, w) => {
  W.mab(doc, x, y + 2, Math.floor(a / 10), a % 10, { len: 26 });
  if (op === "+") W.mab(doc, x, y + 38, Math.floor(b / 10), b % 10, { len: 26 });
  else L.bold(doc, "Take away " + b, x, y + 38, 70, { size: 8, color: C.CHALK_MID });
  W.frame(doc, x + w - W.frameW(["T", "O"], TINY) - 2, y, a, b,
    Object.assign({}, TINY, { heads: ["T", "O"], op: op, aboveBlank: true }));
};

// ===========================================================================
// Session 1 : Add in Columns and Rename
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Add in Columns and Rename",
  callout: "Line up the places. Ones first. 10 or more? Rename 10 as 1 of the next place.",
  watchFor: "Answers with a two-digit number squeezed into one column (713 for " +
    "47 + 36), and answers one ten or one hundred too small (636 for 562 + 174). " +
    "The first did not rename; the second renamed but did not add the small 1. " +
    "Ask: did this column make 10 or more? Where did you write the renamed one?",
  parts: [
    { label: "Part 1 - Add 2-digit numbers", tier: "mild",
      steps: ["First, line up tens and ones.", "Next, add the ones. Rename?",
        "Then, add the tens."],
      worked: workedCols(56, 37, "+", 93, { 0: "1" }, [], ["6 + 7 = 13. Write 3.",
        "Rename 1 ten. 1 + 5 + 3 = 9"], { heads: ["T", "O"] }),
      questions: [
        { q: "34 + 25", a: "59", m: cols(34, 25, "+", { heads: ["T", "O"] }) },
        { q: "47 + 36", a: "83", m: cols(47, 36, "+", { heads: ["T", "O"] }) },
        { q: "58 + 27", a: "85", m: cols(58, 27, "+", { heads: ["T", "O"] }) },
      ] },
    { label: "Part 2 - Add 3-digit numbers, rename once", tier: "warm",
      steps: ["First, line up the places.", "Next, add the ones. Rename?",
        "Then, add tens and hundreds."],
      worked: workedCols(247, 136, "+", 383, { 1: "1" }, [], ["7 + 6 = 13. Write 3,",
        "rename 1 ten. 383"]),
      questions: [
        { q: "325 + 147", a: "472", m: cols(325, 147, "+") },
        { q: "418 + 265", a: "683", m: cols(418, 265, "+") },
        { q: "562 + 174", a: "736", m: cols(562, 174, "+") },
      ] },
    { label: "Part 3 - Rename twice, then estimate", tier: "warm",
      steps: ["First, add the ones. Rename?", "Next, add the tens. Rename?",
        "Then, estimate to check."],
      worked: workedCols(458, 376, "+", 834, { 1: "1", 0: "1" }, [],
        ["Rename ones, then tens.", "Check 460 + 380 = 840"]),
      questions: [
        { q: "267 + 158", a: "425", m: cols(267, 158, "+") },
        { q: "389 + 446", a: "835", m: cols(389, 446, "+") },
        { q: "575 + 268", a: "843", m: cols(575, 268, "+") },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    W.mab(d, x, y + 2, 5, 6, { len: 30 });
    W.mab(d, x, y + 42, 3, 7, { len: 30 });
    W.frame(d, x + 120, y - 2, 56, 37, Object.assign({}, TINY, { heads: ["T", "O"],
      op: "+", above: { 0: "1" }, answer: 93 }));
    workedLines(d, x + 200, y + 6, w - 200, ["6 ones + 7 ones = 13 ones.",
      "13 ones = 1 ten and 3 ones. Write 3.", "Rename the 1 ten into the tens.",
      "1 + 5 + 3 = 9 tens.   56 + 37 = 93"]);
  },
  scaffold: [
    { q: "34 + 25", a: "59  (no rename)", m: blocksAndCols(34, 25, "+") },
    { q: "47 + 36", a: "83  (13 ones: rename 1 ten)", m: blocksAndCols(47, 36, "+") },
    { q: "58 + 27", a: "85  (15 ones: rename 1 ten)", m: blocksAndCols(58, 27, "+") },
  ],
  scaffoldNoAnswer: true,
  ext: {
    blurb: "thousands, and estimating first",
    steps: ["First, estimate: round each number.", "Next, add in columns. Rename.",
      "Then, compare. Is it close?"],
    worked: (d, x, y) => {
      W.frame(d, x + 22, y - 2, 2648, 1785, Object.assign({}, MICRO, {
        heads: ["Th", "H", "T", "O"], op: "+", above: { 2: "1", 1: "1", 0: "1" },
        answer: 4433 }));
      workedLines(d, x + 120, y + 4, 180, ["Estimate first:",
        "2600 + 1800 = 4400", "Exact: 4433.", "Close, so it is reasonable."]);
    },
    questions: [
      { q: "A school raised $2465 in Term 1 and $1878 in Term 2. How much " +
          "altogether? Estimate first.",
        a: "$4343  (estimate $2500 + $1900 = $4400)" },
      { q: "Mo says 3576 + 2849 = 5325. Estimate. Is he right? Fix it.",
        a: "No. About 3600 + 2800 = 6400. It is 6425." },
      { q: "Use the digits 1 to 6 once each. Make two 3-digit numbers with the " +
          "biggest total.",
        a: "642 + 531 = 1173 (or 641 + 532): biggest digits in the hundreds" },
    ],
  },
};

// ===========================================================================
// Session 2 : Subtract in Columns and Rename
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Subtract in Columns and Rename",
  callout: "Top digit too small? Rename 1 from the next place. Check by adding.",
  watchFor: "Answers made by taking the smaller digit from the bigger in every " +
    "column (345 for 463 - 128). Also answers 100 too big (474 for 542 - 168): " +
    "the hundred was renamed into the tens but the 5 was never crossed out. Ask " +
    "students to check by adding - the check does not come back to the top number.",
  parts: [
    { label: "Part 1 - Subtract 2-digit numbers", tier: "mild",
      steps: ["First, line up tens and ones.", "Next, ones: enough? Rename?",
        "Then, take away the tens."],
      worked: workedCols(52, 27, "-", 25, { 0: "4", 1: "12" }, [0],
        ["2 - 7? Rename 1 ten.", "12 - 7 = 5.  4 - 2 = 2"], { heads: ["T", "O"] }),
      questions: [
        { q: "68 - 25", a: "43", m: cols(68, 25, "-", { heads: ["T", "O"] }) },
        { q: "54 - 28", a: "26", m: cols(54, 28, "-", { heads: ["T", "O"] }) },
        { q: "71 - 46", a: "25", m: cols(71, 46, "-", { heads: ["T", "O"] }) },
      ] },
    { label: "Part 2 - Subtract 3-digit numbers, rename once", tier: "warm",
      steps: ["First, line up the places.", "Next, ones: enough? Rename?",
        "Then, tens and hundreds."],
      worked: workedCols(453, 128, "-", 325, { 1: "4", 2: "13" }, [1],
        ["3 - 8? Rename 1 ten.", "13 - 8 = 5. 325"]),
      questions: [
        { q: "364 - 137", a: "227", m: cols(364, 137, "-") },
        { q: "582 - 245", a: "337", m: cols(582, 245, "-") },
        { q: "427 - 153", a: "274", m: cols(427, 153, "-") },
      ] },
    { label: "Part 3 - Rename twice, then check by adding", tier: "warm",
      steps: ["First, rename a ten if needed.", "Next, rename a hundred?",
        "Then, check by adding."],
      worked: workedCols(524, 267, "-", 257, { 2: "14", 1: "11", 0: "4" }, [0, 1],
        ["14 - 7, 11 - 6, 4 - 2.", "Check: 257 + 267 = 524"]),
      questions: [
        { q: "432 - 175", a: "257", m: cols(432, 175, "-") },
        { q: "621 - 384", a: "237", m: cols(621, 384, "-") },
        { q: "853 - 476", a: "377", m: cols(853, 476, "-") },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    W.mab(d, x, y + 2, 5, 2, { len: 30 });
    L.bold(d, "rename 1 ten", x, y + 38, 70, { size: 7.5, color: C.RED });
    W.mab(d, x, y + 50, 4, 12, { len: 30 });
    W.frame(d, x + 120, y - 2, 52, 27, Object.assign({}, TINY, { heads: ["T", "O"],
      op: "-", above: { 0: "4", 1: "12" }, strikes: [0], answer: 25 }));
    workedLines(d, x + 200, y + 6, w - 200, ["2 ones take away 7? Not enough.",
      "Rename 1 ten: 4 tens and 12 ones.", "12 - 7 = 5 ones.  4 - 2 = 2 tens.",
      "52 - 27 = 25"]);
  },
  likeH: 96,
  scaffold: [
    { q: "68 - 25", a: "43  (no rename)", m: blocksAndCols(68, 25, "-") },
    { q: "54 - 28", a: "26  (rename 1 ten: 14 - 8)", m: blocksAndCols(54, 28, "-") },
    { q: "71 - 46", a: "25  (rename 1 ten: 11 - 6)", m: blocksAndCols(71, 46, "-") },
  ],
  scaffoldNoAnswer: true,
  ext: {
    blurb: "estimate, subtract, check",
    steps: ["First, estimate: round each number.", "Next, subtract. Rename as needed.",
      "Then, check by adding. Is it close?"],
    worked: (d, x, y) => {
      W.frame(d, x + 22, y - 2, 612, 389, Object.assign({}, MICRO, {
        op: "-", above: { 2: "12", 1: "10", 0: "5" }, strikes: [0, 1],
        answer: 223 }));
      workedLines(d, x + 100, y + 4, 200, ["Estimate: 600 - 400 = 200",
        "Exact: 223.", "Check: 223 + 389 = 612. Yes!"]);
    },
    questions: [
      { q: "A shop had $905. It spent $368 on stock and $147 on rent. How much is " +
          "left? Estimate first.",
        a: "$390 left  ($905 - $368 = $537, $537 - $147 = $390)" },
      { q: "Is 734 - 287 = 557 reasonable? Estimate, then fix it.",
        a: "No. About 700 - 300 = 400. It is 447." },
      { q: "Find the missing digit:  6_2 - 248 = 384",
        a: "3, because 384 + 248 = 632" },
    ],
  },
};

// ===========================================================================
// Session 3 : Multiply in Columns and Rename
// ===========================================================================

const arrayCell = (rows, cols, dot) => (doc, x, y, w) => {
  const d = dot || 6;
  const by = W.splitArray(doc, x + 4, y, rows, cols, { dot: d, gap: d * 0.36 }) + 6;
  [rows + " " + X + " 10 = _____", rows + " " + X + " " + (cols - 10) +
    " = _____", "____ + ____ = ____"].forEach((s, i) => {
    L.txt(doc, s, x + 4, by + i * 17, w - 8, { size: 9 });
  });
};

const extCell = (top, by) => (doc, x, y, w) => {
  W.extFrame(doc, x + (w - 60) / 2 + 9, y, top, by, Object.assign({}, MICRO,
    { labels: false }));
};

const S3 = {
  n: 3,
  topic: "Multiply in Columns and Rename",
  callout: "Multiply the ones and rename. Multiply the tens. Then add the renamed tens.",
  watchFor: "Answers made by writing the parts side by side (812 for 23 x 4, " +
    "1524 for 58 x 3). The tens digit is tens: 20 x 4 is 80. Also answers 20 or " +
    "30 too small (154 for 58 x 3): the renamed tens were never added. Ask " +
    "students to estimate first - 60 x 3 = 180 shows 1524 cannot be right.",
  rowH: 146,
  parts: [
    { label: "Part 1 - Use an array", tier: "mild",
      steps: ["First, split into tens and ones.", "Next, multiply each part.",
        "Then, add the parts."],
      worked: (d, x, y, w) => {
        const by = W.splitArray(d, x, y, 3, 12, { dot: 5.5, gap: 2 }) + 6;
        workedLines(d, x, by, w, ["3 " + X + " 10 = 30", "3 " + X + " 2 = 6",
          "30 + 6 = 36"]);
      },
      questions: [
        { q: "2 " + X + " 13", a: "26", m: arrayCell(2, 13, 4.4) },
        { q: "3 " + X + " 14", a: "42", m: arrayCell(3, 14, 4.4) },
        { q: "4 " + X + " 12", a: "48", m: arrayCell(4, 12, 4.4) },
      ] },
    { label: "Part 2 - Partition: the long way", tier: "warm",
      steps: ["First, partition the number.", "Next, ones row, then tens row.",
        "Then, add the two rows."],
      worked: (d, x, y, w) => {
        W.extFrame(d, x + 30, y, 16, 4, Object.assign({}, MICRO, { fill: true }));
      },
      questions: [
        { q: "13 " + X + " 5", a: "65", m: extCell(13, 5) },
        { q: "18 " + X + " 3", a: "54", m: extCell(18, 3) },
        { q: "24 " + X + " 4", a: "96", m: extCell(24, 4) },
      ] },
    { label: "Part 3 - The short way, with renaming", tier: "warm",
      steps: ["First, multiply the ones. Rename.", "Next, multiply the tens.",
        "Then, add the renamed tens."],
      worked: workedCols(47, 6, X, 282, { 1: "4" }, [], ["7 " + X + " 6 = 42. Write 2,",
        "rename 4 tens. 24 + 4 = 28"]),
      questions: [
        { q: "26 " + X + " 3", a: "78", m: cols(26, 3, X) },
        { q: "35 " + X + " 4", a: "140", m: cols(35, 4, X) },
        { q: "68 " + X + " 7", a: "476", m: cols(68, 7, X) },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    const by = W.splitArray(d, x, y, 3, 12, { dot: 7, gap: 2.6 });
    L.bold(d, "3 rows of 12", x, by + 4, 120, { size: 8.5 });
    workedLines(d, x + 160, y + 6, w - 160, ["Split 12 into 10 and 2.",
      "3 " + X + " 10 = 30.   3 " + X + " 2 = 6.", "Add the parts: 30 + 6 = 36.",
      "3 " + X + " 12 = 36"]);
  },
  likeH: 72,
  scaffold: [
    { q: "2 " + X + " 13", a: "20 + 6 = 26", m: arrayCell(2, 13) },
    { q: "3 " + X + " 14", a: "30 + 12 = 42", m: arrayCell(3, 14) },
    { q: "4 " + X + " 12", a: "40 + 8 = 48", m: arrayCell(4, 12) },
  ],
  ext: {
    blurb: "3 digits by 1 digit, checked by doubling",
    steps: ["First, multiply the ones. Rename.", "Next, tens, then hundreds.",
      "Then, check: double, then double again."],
    worked: (d, x, y) => {
      W.frame(d, x + 22, y - 2, 253, 4, Object.assign({}, MICRO, {
        heads: ["Th", "H", "T", "O"], op: X, above: { 2: "1", 1: "2" },
        answer: 1012 }));
      workedLines(d, x + 120, y + 4, 180, ["Check by doubling:",
        "253 + 253 = 506", "506 + 506 = 1012", "Same answer. Yes!"]);
    },
    questions: [
      { q: "136 " + X + " 4. Then check by doubling twice.",
        a: "544  (136 doubled is 272, doubled again is 544)" },
      { q: "A school buys 6 boxes of 125 pencils. It gives out 480. How many are " +
          "left?",
        a: "125 " + X + " 6 = 750.  750 - 480 = 270 pencils" },
      { q: "Is 48 " + X + " 7 = 286 reasonable? Estimate, then fix it.",
        a: "No. 50 " + X + " 7 = 350. It is 336." },
    ],
  },
};

// ===========================================================================
// Session 4 : Market Day Project (replaces the word-problem review)
// ===========================================================================

const MARKET = path.join(__dirname, "..", "assets", "catch", "market");
const icon = (doc, name, x, y, size) =>
  doc.image(path.join(MARKET, "icon_" + name + ".png"), x, y, { height: size });

const PRODUCTS = [
  ["cookies", "Cookies", "Pack of 12: $18", "Sell $3 each", "1 pack brings in $36"],
  ["lemonade", "Lemonade", "24 cups: $15 a bottle", "Sell $2 a cup",
    "1 bottle brings in $48"],
  ["plants", "Plants", "Tray of 15: $45", "Sell $5 each", "1 tray brings in $75"],
  ["badges", "Star Badges", "Kit of 25: $35", "Sell $3 each", "1 kit brings in $75"],
  ["bookmarks", "Bookmarks", "Kit of 30: $26", "Sell $2 each", "1 kit brings in $60"],
  ["giftbags", "Gift Bags", "Kit of 10: $9", "Sell $2 each", "1 kit brings in $20"],
];

/** The supplier price list as six small cards. Returns the y below it. */
function priceStrip(doc, y) {
  const gap = 4;
  const w = (CW - gap * 5) / 6;
  const h = 60;
  PRODUCTS.forEach(([key, name, pack, sell, brings], i) => {
    const x = M + i * (w + gap);
    L.rrect(doc, x, y, w, h, 3, "#FFFFFF", C.CHALK, 0.8);
    icon(doc, key, x + 4, y + 5, 18);
    L.bold(doc, name, x + 24, y + 9, w - 26, { size: 7.5, nowrap: true });
    L.txt(doc, pack, x + 5, y + 26, w - 8, { size: 7, nowrap: true });
    L.txt(doc, sell, x + 5, y + 36, w - 8, { size: 7, nowrap: true });
    L.bold(doc, brings, x + 5, y + 47, w - 8, { size: 7, color: C.ANSWER,
      nowrap: true });
  });
  L.bold(doc, "Budget $200 a stall.  Up to 9 packs of each.  Table goal: $600 profit.",
    M, y + h + 3, CW, { size: 8, color: C.CHALK_MID });
  return y + h + 16;
}

// Planner cells are small: a compact frame, then any extra line under it.
const MINI = { colW: 20, headH: 9, gapH: 9, rowH: 13, size: 10 };

function plannerFrame(doc, x, y, w, top, bottom, op, extra, heads) {
  const fw = W.frameW(heads || null, MINI);
  const bottomY = W.frame(doc, x + (w - fw) / 2 + 9, y, top, bottom,
    Object.assign({}, MINI, { op: op, aboveBlank: true, rowBox: top === "",
      heads: heads }));
  if (extra) L.bold(doc, extra, x + 2, bottomY + 2, w - 4,
    { size: 8, color: C.CHALK_MID, nowrap: true });
}

/** A blank column frame (guide boxes in every cell) with an operator. */
const blank = (op, extra) => (doc, x, y, w) =>
  plannerFrame(doc, x, y, w, "", "", op, extra);

/** A set-out with the numbers printed, the answer row blank. */
const given = (top, bottom, op, extra) => (doc, x, y, w) =>
  plannerFrame(doc, x, y, w, top, bottom, op, extra, ["T", "O"]);

const S4 = {
  n: 4,
  topic: "Market Day Project",
  callout: "Cost = packs × price.  Takings = packs × money from one pack.  Profit = takings - cost.",
  watchFor: "Plans that go over the $200 budget, and profits bigger than the " +
    "takings (they added instead of taking away). In the Extension, students " +
    "who compare takings instead of profit. Ask: what money do we keep? Every " +
    "open answer is right if each step uses the right move and the columns are " +
    "correct - check the step, not the number. Zeros in the top number (200, " +
    "300): count on rather than set out.",
  rowH: 121,
  practiceSubtitle: "Market Day Planner - the Your Turn questions, with the price list",
  beforeParts: priceStrip,
  noAnswer: true,
  qSize: 8.5,
  parts: [
    { label: "Part 1 - A lemonade stall", tier: "mild",
      steps: ["First, packs × price = cost.", "Next, find how many to sell.",
        "Then, profit = takings - cost."],
      worked: (d, x, y, w) => workedLines(d, x, y, w, ["Gift bags: 2 kits × $9",
        "= $18 cost.", "2 × 10 = 20 bags.", "20 × $2 = $40 in.",
        "Profit: $40 - $18 = $22"]),
      questions: [
        { q: "Lemonade: 2 bottles at $15 each. Cost?", a: "2 × $15 = $30",
          m: given(15, 2, X) },
        { q: "A bottle makes 24 cups. How many cups from 2 bottles?",
          a: "2 × 24 = 48 cups", m: given(24, 2, X) },
        { q: "Sell 48 cups at $2. Takings? Profit?", a: "$96.  Profit: $96 - $30 = $66",
          m: given(48, 2, X, "Profit: $______") },
      ] },
    { label: "Part 2 - Plan your costs", tier: "warm",
      steps: ["First, choose 2 products.", "Next, packs × price for each.",
        "Then, add. Count on to $200."],
      worked: (d, x, y, w) => workedLines(d, x, y, w, ["Cookies: 6 × $18 = $108",
        "Lemonade: 3 × $15 = $45", "Total: $108 + $45", "= $153",
        "Count on to $200: $47 left"]),
      questions: [
        { q: "Product 1: how many packs (up to 9)? Cost?",
          a: "Like: 4 badge kits, 4 × $35 = $140", m: blank(X) },
        { q: "Product 2: how many packs? Cost?",
          a: "Like: 3 lemonade, 3 × $15 = $45", m: blank(X) },
        { q: "Total cost? Count on: how much is left?",
          a: "Like: $185 total, $15 left (count on to $200)",
          m: blank("+", "Left: $_____ (count on)") },
      ] },
    { label: "Part 3 - Takings and profit", tier: "warm",
      steps: ["First, money from one pack.", "Next, packs × that money. Add.",
        "Then, profit. Estimate it."],
      worked: (d, x, y, w) => workedLines(d, x, y, w, ["Cookies: 6 × $36 = $216",
        "Lemonade: 3 × $48 = $144", "Takings: $216 + $144", "= $360",
        "Profit: $360 - $153 = $207"]),
      questions: [
        { q: "Product 1 takings: packs × money from one pack?",
          a: "Like: 4 × $75 = $300", m: blank(X) },
        { q: "Product 2 takings? Total takings?",
          a: "Like: 3 × $48 = $144. Total $444", m: blank(X, "Total takings: $____") },
        { q: "Profit = takings - cost. Estimate it.",
          a: "Like: $444 - $185 = $259 (estimate 440 - 190 = 250). Two zeros on top: " +
            "count on.",
          m: blank("-", "Estimate: ______") },
      ] },
  ],
  scaffoldLike: (d, x, y, w) => {
    icon(d, "giftbags", x, y + 2, 26);
    A.equalBars(d, x + 34, y + 4, 130, [[1, 1, "$9", "$9"]], { h: 15, size: 9 });
    workedLines(d, x + 180, y + 2, w - 180, ["Gift bags: 2 kits. $9 + $9 = $18 cost.",
      "10 + 10 = 20 bags.  Double 20 = $40 in.",
      "Profit: $40 - $18 = $22."]);
  },
  likeH: 62,
  scaffoldH: 108,
  scaffoldExtraKey: "(d) open, 2 packs - profit: cookies $36, lemonade $66, plants " +
    "$60, badges $80, bookmarks $68, gift bags $22.",
  scaffoldExtra: (doc, y) => {
    L.rrect(doc, M, y, CW, 70, 4, "#FFFFFF", C.MILD, 1.1);
    L.bold(doc, "(d) Your own stall: pick one product from the price list. Buy 2 packs.",
      M + 8, y + 6, CW - 16, { size: 9.5, color: C.MILD });
    ["Product: ______________     Cost: $_____ + $_____ = $_____",
      "One pack brings in $_____.   Double it: $_____ takings.",
      "Profit: $_____ - $_____ = $_____"].forEach((line, i) => {
      L.txt(doc, line, M + 22, y + 22 + i * 15, CW - 30, { size: 9.5 });
    });
    return y + 70;
  },
  scaffold: [
    { q: "2 bottles of lemonade at $15. Cost?", a: "$15 + $15 = $30",
      m: (d, x, y, w) => {
        icon(d, "lemonade", x + 2, y, 22);
        A.equalBars(d, x + 30, y + 3, w - 34, [[1, 1, "$15", "$15"]],
          { h: 15, size: 9 });
        L.txt(d, "$15 + $15 = $______", x + 4, y + 34, w, { size: 10 });
      } },
    { q: "Each bottle makes 24 cups. How many cups?", a: "24 + 24 = 48 cups",
      m: (d, x, y, w) => {
        A.equalBars(d, x + 4, y + 3, w - 8, [[1, 1, "24", "24"]],
          { h: 15, size: 9 });
        L.txt(d, "24 + 24 = ______ cups", x + 4, y + 34, w, { size: 10 });
      } },
    { q: "Sell 48 cups at $2. Takings? Profit?",
      a: "Double 48 = $96.  $96 - $30 = $66",
      m: (d, x, y, w) => {
        icon(d, "coins", x + 2, y, 22);
        L.txt(d, "Takings: double 48 = $____", x + 30, y + 6, w - 30, { size: 9.5 });
        L.txt(d, "Profit: $____ - $30 = $____", x + 4, y + 34, w, { size: 9.5 });
      } },
  ],
  ext: {
    blurb: "plan smart: profit per pack and leftovers",
    steps: ["First, find the profit for one pack.", "Next, compare, or share money.",
      "Then, say what the leftover means."],
    worked: (d, x, y) => {
      icon(d, "lemonade", x, y, 18);
      icon(d, "badges", x, y + 20, 18);
      workedLines(d, x + 24, y, 280, ["Lemonade: $48 - $15 = $33 a bottle.",
        "Badges: $75 - $35 = $40 a kit.",
        "Per dollar, lemonade wins: $33 for $15.",
        "$50 for lemonade? $15 × 3 = $45, $15 × 4 = $60.",
        "So 3 bottles, and $5 is left over."]);
    },
    questions: [
      { q: "You have $75 left. Gift bag kits cost $9. How many kits can you buy? " +
          "How much money is left?",
        a: "75 " + DIV + " 9 = 8 r 3. 8 kits, $3 left." },
      { q: "You have $90. Buy 5 packs of cookies or 2 trays of plants. Which makes " +
          "more profit?",
        a: "Cookies: 5 × $36 = $180, profit $90. Plants: 2 × $75 = $150, profit " +
          "$60. Cookies." },
      { q: "Plan $200 (up to 9 packs each) for the most profit you can. Why does " +
          "it beat one other plan?",
        a: "Open. Best possible: 9 lemonade ($135, $297 profit) + 2 bookmark kits " +
          "($52, $68) + 1 gift bag kit ($9, $11) = $196 cost, $376 profit. Accept " +
          "any plan under $200 with a reason." },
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
