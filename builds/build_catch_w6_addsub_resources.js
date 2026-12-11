/**
 * Week 6 - Addition & Subtraction 2 (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Week6_Addition_And_Subtraction/
 *              "Sessions 3-5, Week 6 -  Number_ Addition & Subtraction 2.pptx"
 *
 * Every sheet IS that session's "Your turn" (You Do) task, lifted from the slide,
 * using its own mild / warm / spicy split:
 *
 *   Session 3  the written addition algorithm
 *     mild  47 + 38, 56 + 27, 65 + 18        warm  145 + 138, 367 + 256, 428 + 394
 *     spicy four-digit sums, missing digits, explain an error
 *   Session 4  the written subtraction algorithm
 *     mild  42 - 17, 63 - 28, 54 - 29        warm  354 - 128, 426 - 248, 532 - 176
 *     spicy renaming across a zero, missing digits, explain an error
 *   Session 5  choosing a strategy and checking
 *     mild  round to 100s, 236 + 141, 375 - 142
 *     warm  357 + 286, 603 - 248, a word problem
 *     spicy choose and justify, spot the error, a multi-step problem
 *
 * The Session 3 and 4 scaffolds print two-up: the models are pre-drawn and the
 * answers are short, so a half page still leaves room to write. The Session 5
 * scaffold stays full page - estimate, solve and check will not fit in a half.
 *
 * Usage:  node builds/build_catch_w6_addsub_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const A = require("./_catch_alg_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const YEAR = "Year 3/4 Numeracy";

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Week6_Addition_And_Subtraction", "Resources");

const warnings = [];
function guard(y, label) {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
  return y;
}

// -- page furniture ---------------------------------------------------------

function pageTop(doc, S, tier, subtitle) {
  let y = L.header(doc, {
    title: "Session " + S.n + "   |   " + S.topic,
    subtitle: subtitle, tier: tier,
  });
  y = L.nameDate(doc, M, y, CW);
  return y + 8;
}

const SHEET_LABEL = { core: "Practice Sheet", mild: "Enabling Scaffold",
  spicy: "Extension", key: "Answer Key" };

function pageBottom(doc, S, tier) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " +
    SHEET_LABEL[tier] + "  |  " + YEAR + "  |  CATCH");
}

/** A numbered prompt with ruled lines under it. */
function qLines(doc, tag, prompt, x, y, w, lines, gap) {
  L.bold(doc, tag, x, y, 20, { size: 10.5 });
  const h = L.measure(doc, prompt, w - 20, { size: 10.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 20, y, w - 20, { size: 10.5 });
  return L.writingLines(doc, x + 20, y + h + 1, w - 20, lines, gap || 21);
}

/** A numbered prompt with an open working box under it. */
function qBox(doc, tag, prompt, x, y, w, boxH, boxLabel) {
  L.bold(doc, tag, x, y, 20, { size: 10.5 });
  const h = L.measure(doc, prompt, w - 20, { size: 10.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 20, y, w - 20, { size: 10.5 });
  L.workingBox(doc, x + 20, y + h + 5, w - 20, boxH,
    boxLabel || "Show your working here");
  return y + h + 9 + boxH;
}

/**
 * One labelled set-out slot. `spec` is passed straight to algFrame, so a slot
 * can be fully blank, part-filled, or a finished model.
 */
function slot(doc, x, y, w, label, spec, opts) {
  const o = opts || {};
  const m = Object.assign({ colW: 38, rowH: 32, size: 18 }, o.metrics || {});
  if (label) {
    L.bold(doc, label, x, y, w, { size: 10.5, color: o.labelColor || C.CHALK });
  }
  const fy = y + (label ? 15 : 0);
  const fw = A.algWidth(spec.heads || ["H", "T", "O"], m);
  const fx = x + 20 + Math.max(0, (w - 20 - fw) / 2);
  const below = A.algFrame(doc, fx, fy, Object.assign({}, m, spec));
  return below;
}

// ===========================================================================
// Session content
// ===========================================================================

const HTO = ["H", "T", "O"];
const TO = ["T", "O"];
const THTO = ["Th", "H", "T", "O"];

// -- Session 3 : the written addition algorithm -----------------------------

const S3 = {
  n: 3,
  topic: "The Written Addition Algorithm",
  practiceName: "Addition Algorithm Practice",
  steps: ["First: line up the columns.", "Next: add from the ones.",
    "Then: rename when a column passes 9."],
  callout: "Rename, do not carry - 10 ones is 1 ten.",
  watchFor: "Students who write the whole column total under the rule, and " +
    "students who write the small renamed digit but never add it in. Ask every " +
    "table: what did you do with the ten?",
};

S3.worked = function (doc, x, y, w) {
  const below = A.algFrame(doc, x + 26, y, {
    heads: HTO, top: ["3", "6", "7"], bottom: ["1", "5", "8"], op: "+",
    above: { 1: "1", 0: "1" }, answer: ["5", "2", "5"],
    colW: 38, rowH: 32, size: 18,
  });
  const tx = x + 190;
  const tw = w - 190;
  L.bold(doc, "367 + 158", tx, y + 2, tw, { size: 11 });
  L.txt(doc, "1.  Ones: 7 + 8 = 15. Write 5, rename 1 ten.", tx, y + 20, tw,
    { size: 9.5 });
  L.txt(doc, "2.  Tens: 1 + 6 + 5 = 12. Write 2, rename 1 hundred.", tx, y + 36,
    tw, { size: 9.5 });
  L.txt(doc, "3.  Hundreds: 1 + 3 + 1 = 5.", tx, y + 52, tw, { size: 9.5 });
  L.bold(doc, "367 + 158 = 525", tx, y + 74, tw, { size: 11, color: C.ANSWER });
  L.ital(doc, "The small red digits are renames. Add them in.", tx, y + 92, tw,
    { size: 8.5, color: C.CHALK_MID });
  return below;
};

S3.practice = function (doc) {
  let y = pageTop(doc, S3, "core", "Your Turn - add with the written method");
  y = A.stepsStrip(doc, M, y, CW, S3.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 152, (d, ix, iy, iw) => S3.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Set it out, then solve", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write each number into the right columns. Use the " +
    "dashed boxes for your renaming.", M, y, CW);
  y += 6;
  const qs = [["a)", "145 + 138"], ["b)", "367 + 256"], ["c)", "428 + 394"]];
  let rowBottom = y;
  qs.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    rowBottom = slot(doc, cx, y, CW / 3 - 10, q[0] + "  " + q[1],
      { heads: HTO, top: ["", "", ""], bottom: ["", "", ""], op: "+",
        aboveBlank: true, rowBox: true });
  });
  y = rowBottom + 14;

  y = L.section(doc, "Part 2 - Use it to solve a problem", M, y, CW, C.CORE);
  y = qBox(doc, "1.", "The school library had 268 books. 175 more books " +
    "arrived. How many books does the library have now?", M, y, CW, 66,
  "Set it out in columns here");

  y = L.section(doc, "Part 3 - Explain your thinking", M, y + 8, CW, C.CORE);
  y = qLines(doc, "2.", "How do you know when a column needs renaming?", M, y,
    CW, 2);

  L.callout(doc, S3.callout, M, Math.max(y + 6, 748), CW);
  pageBottom(doc, S3, "core");
  guard(y, "S3 practice");
};

S3.scaffoldHalf = function (doc, top) {
  const MET = { colW: 28, headH: 11, gapH: 14, rowH: 20, size: 13 };
  let y = L.header(doc, {
    title: "Session 3 - " + S3.topic,
    subtitle: "Your Turn (Mild) - the columns are drawn for you",
    tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  y += 15;
  y = A.stepsStrip(doc, M, y, CW, S3.steps, { size: 7.5, h: 14 }) + 6;

  // "Like this:" model - filled in, visually distinct, above the identical rows.
  const modelH = 104;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 6, 70, { size: 9, color: C.ANSWER });
  A.algFrame(doc, M + 40, y + 18, {
    heads: TO, top: ["3", "6"], bottom: ["2", "7"], op: "+",
    above: { 0: "1" }, answer: ["6", "3"], colW: MET.colW, headH: MET.headH,
    gapH: MET.gapH, rowH: MET.rowH, size: MET.size,
  });
  L.txt(doc, "Ones: 6 + 7 = 13. Write 3 in the ones, and write the small 1 in " +
    "the tens box.", M + 132, y + 22, CW - 142, { size: 8.5 });
  L.txt(doc, "Tens: 1 + 3 + 2 = 6.", M + 132, y + 48, CW - 142, { size: 8.5 });
  L.bold(doc, "36 + 27 = 63", M + 132, y + 66, CW - 142,
    { size: 10, color: C.ANSWER });
  y += modelH + 7;

  L.bold(doc, "Now you try. The digits are in place - do the renaming and the " +
    "answer.", M, y, CW, { size: 9, color: C.CHALK });
  y += 13;

  const qs = [["1.", ["4", "7"], ["3", "8"]], ["2.", ["5", "6"], ["2", "7"]],
    ["3.", ["6", "5"], ["1", "8"]]];
  let rowBottom = y;
  qs.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, q[0], cx, y, 20, { size: 10 });
    rowBottom = A.algFrame(doc, cx + 34, y + 13, {
      heads: TO, top: q[1], bottom: q[2], op: "+", aboveBlank: true,
      colW: MET.colW, headH: MET.headH, gapH: MET.gapH, rowH: MET.rowH,
      size: MET.size,
    });
  });
  y = rowBottom + 6;

  L.rrect(doc, M, y, CW, 21, 4, "#FFF6DA", C.CORE, 1);
  L.bold(doc, "Remember:", M + 8, y + 6, 58, { size: 8.5, color: C.CORE });
  L.txt(doc, "If the ones make 10 or more, only the ones digit stays. Rename " +
    "the ten into the tens box.", M + 68, y + 6, CW - 78, { size: 8.5 });
  return y + 21;
};

S3.scaffold = function (doc) {
  let last = 0;
  [24, 428].forEach((top) => { last = S3.scaffoldHalf(doc, top); });
  L.cutLine(doc, 416);
  pageBottom(doc, S3, "mild");
  guard(last, "S3 scaffold");
};

S3.extension = function (doc) {
  const MET = { colW: 30, rowH: 24, size: 15 };
  let y = pageTop(doc, S3, "spicy",
    "Your Turn (Spicy) - four-digit sums and missing digits");
  y = A.stepsStrip(doc, M, y, CW, S3.steps) + 9;

  y = L.workedPanel(doc, M, y, CW, 142, (d, ix, iy, iw) => {
    A.algFrame(d, ix + 26, iy, {
      heads: THTO, top: ["3", "5", "4", "6"], bottom: ["2", "8", "7", "9"],
      op: "+", above: { 2: "1", 1: "1", 0: "1" },
      answer: ["6", "4", "2", "5"], colW: MET.colW, rowH: MET.rowH,
      size: MET.size,
    });
    const tx = ix + 180;
    const tw = iw - 180;
    L.bold(d, "3546 + 2879", tx, iy + 2, tw, { size: 11 });
    L.txt(d, "Four columns now, but the routine does not change: start at the " +
      "ones and rename every time a column passes 9.", tx, iy + 19, tw,
    { size: 9.5 });
    L.txt(d, "6 + 9 = 15,  1 + 4 + 7 = 12,  1 + 5 + 8 = 14,  1 + 3 + 2 = 6",
      tx, iy + 53, tw, { size: 9.5, color: C.RED });
    L.bold(d, "3546 + 2879 = 6425", tx, iy + 74, tw,
      { size: 11, color: C.ANSWER });
  }, "Worked example - four digits, renamed three times") + 12;

  y = L.section(doc, "Part 1 - Four-digit sums: write the digits into the " +
    "columns, then add", M, y, CW, C.SPICY);
  y += 6;
  let rowBottom = y;
  [["a)", "1246 + 3875"], ["b)", "2758 + 1467"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    rowBottom = slot(doc, cx, y, CW / 2 - 10, q[0] + "  " + q[1],
      { heads: THTO, top: ["", "", "", ""], bottom: ["", "", "", ""], op: "+",
        aboveBlank: true, rowBox: true }, { metrics: MET });
  });
  y = rowBottom + 14;

  y = L.section(doc, "Part 2 - Find the missing digit, then explain how you " +
    "know", M, y, CW, C.SPICY);
  y += 4;
  const mx = M + 22;
  A.algFrame(doc, mx, y, {
    heads: HTO, top: ["2", "?", "7"], bottom: ["1", "8", "6"], op: "+",
    answer: ["4", "6", "3"], colW: MET.colW, rowH: MET.rowH, size: MET.size,
  });
  L.bold(doc, "c)", M, y + 2, 20, { size: 10.5 });
  L.writingLines(doc, mx + 140, y + 2, CW - 162, 3, 22);
  L.txt(doc, "The missing digit is ______", mx + 140, y + 76, CW - 162,
    { size: 9.5, color: C.CHALK_MID });
  y += 119;

  y = L.section(doc, "Part 3 - Explain the error", M, y, CW, C.SPICY);
  y = qLines(doc, "d)", "Sam added 456 + 275 and wrote 621. Sam did write the " +
    "small renamed digits. Explain what Sam forgot to do, and give the correct " +
    "answer.", M, y, CW, 2);

  L.callout(doc, S3.callout, M, Math.max(y + 6, 748), CW);
  pageBottom(doc, S3, "spicy");
  guard(y, "S3 extension");
};

S3.answers = {
  core: [
    ["Part 1 - Set it out, then solve", [
      "a)  145 + 138 = 283   (ones 5 + 8 = 13, rename 1 ten)",
      "b)  367 + 256 = 623   (renames in the ones and the tens)",
      "c)  428 + 394 = 822   (renames in the ones and the tens)"]],
    ["Part 2 - Problem", [
      "1.  268 + 175 = 443 books."]],
    ["Part 3 - Explain", [
      "2.  A column needs renaming when its total is 10 or more, because only " +
        "one digit fits in a column."]],
  ],
  mild: [
    "1.  47 + 38 = 85   (7 + 8 = 15, write 5, rename 1 ten; 1 + 4 + 3 = 8)",
    "2.  56 + 27 = 83   (6 + 7 = 13, write 3, rename 1 ten; 1 + 5 + 2 = 8)",
    "3.  65 + 18 = 83   (5 + 8 = 13, write 3, rename 1 ten; 1 + 6 + 1 = 8)",
  ],
  spicy: [
    "a)  1246 + 3875 = 5121   (renames in the ones, tens and hundreds)",
    "b)  2758 + 1467 = 4225   (renames in the ones, tens and hundreds)",
    "c)  The missing digit is 7:  277 + 186 = 463. The ones give 3 and rename " +
      "1 ten, so the tens must make 6: 1 + ? + 8 = 16, so ? = 7.",
    "d)  456 + 275 = 731. Sam wrote the renamed digits above the columns but " +
      "never added them in, so both the tens and the hundreds are 1 too small.",
  ],
};

// -- Session 4 : the written subtraction algorithm ---------------------------

const S4 = {
  n: 4,
  topic: "The Written Subtraction Algorithm",
  practiceName: "Subtraction Algorithm Practice",
  steps: ["First: line up the columns.", "Next: subtract from the ones.",
    "Then: rename when you cannot take away."],
  callout: "Check every answer by adding it back on.",
  watchFor: "Students flipping a column to do big digit take small digit. Ask " +
    "every table: what have you got, and what are you taking away?",
};

S4.worked = function (doc, x, y, w) {
  const below = A.algFrame(doc, x + 26, y, {
    heads: HTO, top: ["3", "6", "4"], bottom: ["1", "2", "8"], op: "-",
    above: { 1: "5", 2: "14" }, strikes: [1], answer: ["2", "3", "6"],
    colW: 38, rowH: 32, size: 18,
  });
  const tx = x + 190;
  const tw = w - 190;
  L.bold(doc, "364 - 128", tx, y + 2, tw, { size: 11 });
  L.txt(doc, "1.  Ones: 4 - 8 will not work. Rename 1 ten.", tx, y + 20, tw,
    { size: 9.5 });
  L.txt(doc, "2.  Cross out the 6, write 5. The ones become 14. 14 - 8 = 6.",
    tx, y + 36, tw, { size: 9.5 });
  L.txt(doc, "3.  Tens: 5 - 2 = 3.   Hundreds: 3 - 1 = 2.", tx, y + 58, tw,
    { size: 9.5 });
  L.bold(doc, "364 - 128 = 236", tx, y + 78, tw, { size: 11, color: C.ANSWER });
  L.ital(doc, "Check: 236 + 128 = 364", tx, y + 96, tw,
    { size: 8.5, color: C.CHALK_MID });
  return below;
};

S4.practice = function (doc) {
  let y = pageTop(doc, S4, "core", "Your Turn - subtract with the written method");
  y = A.stepsStrip(doc, M, y, CW, S4.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 152, (d, ix, iy, iw) => S4.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Set it out, then solve", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write each number into the right columns. Cross out " +
    "and rename in the dashed boxes.", M, y, CW);
  y += 6;
  const qs = [["a)", "354 - 128"], ["b)", "426 - 248"], ["c)", "532 - 176"]];
  let rowBottom = y;
  qs.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    rowBottom = slot(doc, cx, y, CW / 3 - 10, q[0] + "  " + q[1],
      { heads: HTO, top: ["", "", ""], bottom: ["", "", ""], op: "-",
        aboveBlank: true, rowBox: true });
  });
  y = rowBottom + 14;

  y = L.section(doc, "Part 2 - Use it to solve a problem", M, y, CW, C.CORE);
  y = qBox(doc, "1.", "A shop had 412 drinks. 156 drinks were sold. How many " +
    "drinks are left? Check your answer by adding it back on.", M, y, CW, 66,
  "Set it out in columns here, then show your check");

  y = L.section(doc, "Part 3 - Explain your thinking", M, y + 8, CW, C.CORE);
  y = qLines(doc, "2.", "Why can we not just take the smaller digit from the " +
    "bigger one in each column?", M, y, CW, 2);

  L.callout(doc, S4.callout, M, Math.max(y + 6, 748), CW);
  pageBottom(doc, S4, "core");
  guard(y, "S4 practice");
};

S4.scaffoldHalf = function (doc, top) {
  const MET = { colW: 28, headH: 11, gapH: 14, rowH: 20, size: 13 };
  let y = L.header(doc, {
    title: "Session 4 - " + S4.topic,
    subtitle: "Your Turn (Mild) - the first rename is started for you",
    tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  y += 15;
  y = A.stepsStrip(doc, M, y, CW, S4.steps, { size: 7.5, h: 14 }) + 6;

  const modelH = 104;
  L.rrect(doc, M, y, CW, modelH, 4, "#EAF4E6", C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 6, 70, { size: 9, color: C.ANSWER });
  A.algFrame(doc, M + 40, y + 18, {
    heads: TO, top: ["5", "2"], bottom: ["1", "8"], op: "-",
    above: { 0: "4", 1: "12" }, strikes: [0], answer: ["3", "4"],
    colW: MET.colW, headH: MET.headH, gapH: MET.gapH, rowH: MET.rowH,
    size: MET.size,
  });
  L.txt(doc, "Ones: 2 - 8 will not work. Cross out the 5 tens, write 4, and " +
    "the ones become 12.", M + 132, y + 22, CW - 142, { size: 8.5 });
  L.txt(doc, "12 - 8 = 4.   Tens: 4 - 1 = 3.", M + 132, y + 48, CW - 142,
    { size: 8.5 });
  L.bold(doc, "52 - 18 = 34", M + 132, y + 66, CW - 142,
    { size: 10, color: C.ANSWER });
  y += modelH + 7;

  L.bold(doc, "Now you try. The crossing out is done - write the new ones " +
    "value and the answer.", M, y, CW, { size: 9, color: C.CHALK });
  y += 13;

  const qs = [["1.", ["4", "2"], ["1", "7"], "3"], ["2.", ["6", "3"], ["2", "8"], "5"],
    ["3.", ["5", "4"], ["2", "9"], "4"]];
  let rowBottom = y;
  qs.forEach((q, i) => {
    const cx = M + i * (CW / 3);
    L.bold(doc, q[0], cx, y, 20, { size: 10 });
    rowBottom = A.algFrame(doc, cx + 34, y + 13, {
      heads: TO, top: q[1], bottom: q[2], op: "-", above: { 0: q[3] },
      strikes: [0], colW: MET.colW, headH: MET.headH, gapH: MET.gapH,
      rowH: MET.rowH, size: MET.size,
    });
  });
  y = rowBottom + 6;

  L.rrect(doc, M, y, CW, 21, 4, "#FFF6DA", C.CORE, 1);
  L.bold(doc, "Remember:", M + 8, y + 6, 58, { size: 8.5, color: C.CORE });
  L.txt(doc, "One ten became ten ones, so write 10 more in the ones box before " +
    "you take away.", M + 68, y + 6, CW - 78, { size: 8.5 });
  return y + 21;
};

S4.scaffold = function (doc) {
  let last = 0;
  [24, 428].forEach((top) => { last = S4.scaffoldHalf(doc, top); });
  L.cutLine(doc, 416);
  pageBottom(doc, S4, "mild");
  guard(last, "S4 scaffold");
};

S4.extension = function (doc) {
  const MET = { colW: 30, rowH: 24, size: 15 };
  let y = pageTop(doc, S4, "spicy",
    "Your Turn (Spicy) - renaming across a zero");
  y = A.stepsStrip(doc, M, y, CW, S4.steps) + 9;

  y = L.workedPanel(doc, M, y, CW, 142, (d, ix, iy, iw) => {
    A.algFrame(d, ix + 26, iy, {
      heads: HTO, top: ["5", "0", "0"], bottom: ["2", "6", "4"], op: "-",
      above: { 0: "4", 1: "9", 2: "10" }, strikes: [0, 1],
      answer: ["2", "3", "6"], colW: MET.colW, rowH: MET.rowH, size: MET.size,
    });
    const tx = ix + 160;
    const tw = iw - 160;
    L.bold(d, "500 - 264", tx, iy + 2, tw, { size: 11 });
    L.txt(d, "The ones need a ten, but the tens column is empty, so the rename " +
      "comes from the hundreds and passes through the tens.", tx, iy + 19, tw,
    { size: 9.5 });
    L.txt(d, "5 hundreds become 4 hundreds and 10 tens. One of those tens then " +
      "becomes 10 ones, leaving 9 tens.", tx, iy + 47, tw,
    { size: 9.5, color: C.RED });
    L.txt(d, "10 - 4 = 6,   9 - 6 = 3,   4 - 2 = 2", tx, iy + 75, tw,
      { size: 9.5 });
    L.bold(d, "500 - 264 = 236", tx, iy + 93, tw,
      { size: 11, color: C.ANSWER });
  }, "Worked example - renaming through an empty column") + 12;

  y = L.section(doc, "Part 1 - Rename across the zero: write the digits in, " +
    "then subtract", M, y, CW, C.SPICY);
  y += 6;
  let rowBottom = y;
  [["a)", "600 - 247"], ["b)", "803 - 478"]].forEach((q, i) => {
    const cx = M + i * (CW / 2);
    rowBottom = slot(doc, cx, y, CW / 2 - 10, q[0] + "  " + q[1],
      { heads: HTO, top: ["", "", ""], bottom: ["", "", ""], op: "-",
        aboveBlank: true, rowBox: true }, { metrics: MET });
  });
  y = rowBottom + 14;

  y = L.section(doc, "Part 2 - Find the missing digit, then explain how you " +
    "know", M, y, CW, C.SPICY);
  y += 4;
  const mx = M + 22;
  A.algFrame(doc, mx, y, {
    heads: HTO, top: ["6", "?", "3"], bottom: ["2", "4", "8"], op: "-",
    answer: ["3", "5", "5"], colW: MET.colW, rowH: MET.rowH, size: MET.size,
  });
  L.bold(doc, "c)", M, y + 2, 20, { size: 10.5 });
  L.writingLines(doc, mx + 140, y + 2, CW - 162, 3, 22);
  L.txt(doc, "The missing digit is ______", mx + 140, y + 76, CW - 162,
    { size: 9.5, color: C.CHALK_MID });
  y += 119;

  y = L.section(doc, "Part 3 - Explain the error", M, y, CW, C.SPICY);
  y = qLines(doc, "d)", "Ali worked out 704 - 236 and wrote 532. Explain what " +
    "Ali did in every column, and give the correct answer.", M, y, CW, 2);

  L.callout(doc, S4.callout, M, Math.max(y + 6, 748), CW);
  pageBottom(doc, S4, "spicy");
  guard(y, "S4 extension");
};

S4.answers = {
  core: [
    ["Part 1 - Set it out, then solve", [
      "a)  354 - 128 = 226   (one rename: ones become 14)",
      "b)  426 - 248 = 178   (renames in the ones and the tens)",
      "c)  532 - 176 = 356   (renames in the ones and the tens)"]],
    ["Part 2 - Problem", [
      "1.  412 - 156 = 256 drinks left.   Check: 256 + 156 = 412."]],
    ["Part 3 - Explain", [
      "2.  The top number is what you have and the bottom number is what you " +
        "take away, so the order cannot be swapped. If the top digit is " +
        "smaller, rename a ten first."]],
  ],
  mild: [
    "1.  42 - 17 = 25   (12 - 7 = 5, then 3 - 1 = 2)",
    "2.  63 - 28 = 35   (13 - 8 = 5, then 5 - 2 = 3)",
    "3.  54 - 29 = 25   (14 - 9 = 5, then 4 - 2 = 2)",
  ],
  spicy: [
    "a)  600 - 247 = 353   (6 hundreds become 5 hundreds, 9 tens and 10 ones)",
    "b)  803 - 478 = 325   (8 hundreds become 7 hundreds, 9 tens and 13 ones)",
    "c)  The missing digit is 0:  603 - 248 = 355. The ones need a rename, so " +
      "the tens must give one away and still leave 5: only 0 works, renamed " +
      "through from the hundreds.",
    "d)  704 - 236 = 468. Ali took the smaller digit from the bigger one in " +
      "every column (6 - 4, 3 - 0, 7 - 2) instead of renaming.",
  ],
};

// -- Session 5 : choosing a strategy and checking ----------------------------

const S5 = {
  n: 5,
  topic: "Choosing a Strategy and Checking",
  practiceName: "Choosing And Checking Practice",
  steps: ["First: estimate by rounding.", "Next: choose a strategy and solve.",
    "Then: check with the inverse."],
  callout: "Estimate before. Check after. Every time.",
  watchFor: "Students who write the estimate after they calculate. The estimate " +
    "only protects you if it comes first. Ask every table to show you the " +
    "estimate before the answer.",
};

S5.worked = function (doc, x, y, w) {
  L.bold(doc, "Estimate, solve, check: 386 + 247", x, y, w, { size: 11 });
  L.bold(doc, "1.  Estimate:  386 rounds to 400,  247 rounds to 250.  " +
    "400 + 250 = about 650", x, y + 18, w, { size: 9.5, color: C.RED });
  A.algFrame(doc, x + 26, y + 36, {
    heads: HTO, top: ["3", "8", "6"], bottom: ["2", "4", "7"], op: "+",
    above: { 1: "1", 0: "1" }, answer: ["6", "3", "3"],
    colW: 30, rowH: 22, size: 15,
  });
  const tx = x + 160;
  const tw = w - 160;
  L.bold(doc, "2.  Solve:  386 + 247 = 633", tx, y + 44, tw,
    { size: 10.5, color: C.ANSWER });
  L.txt(doc, "633 is close to my estimate of 650, so it is reasonable.",
    tx, y + 60, tw, { size: 9.5 });
  L.bold(doc, "3.  Check with the inverse:  633 - 247 = 386", tx, y + 82, tw,
    { size: 10.5, color: C.BLUE });
  L.txt(doc, "I got back to where I started, so the answer is right.",
    tx, y + 98, tw, { size: 9.5 });
};

/** One estimate / solve / check column for the core sheet. */
function checkColumn(doc, x, y, w, tag, question, op) {
  L.bold(doc, tag + "  " + question, x, y, w, { size: 10.5 });
  let cy = y + 16;
  L.txt(doc, "1.  Estimate:", x, cy, 62, { size: 9, color: C.RED });
  L.rule(doc, x + 62, cy + 11, 44, C.RULE);
  L.txt(doc, op === "+" ? "+" : "-", x + 110, cy, 10, { size: 9, color: C.RED });
  L.rule(doc, x + 120, cy + 11, 44, C.RULE);
  L.txt(doc, "= about", x + 168, cy, 40, { size: 9, color: C.RED });
  L.rule(doc, x + 208, cy + 11, 44, C.RULE);
  cy += 22;
  L.txt(doc, "2.  Solve:", x, cy, 60, { size: 9, color: C.CHALK_MID });
  cy += 12;
  const below = A.algFrame(doc, x + 40, cy, {
    heads: HTO, top: ["", "", ""], bottom: ["", "", ""], op: op,
    aboveBlank: true, rowBox: true, colW: 34, rowH: 26, size: 16,
  });
  L.txt(doc, "3.  Check with the inverse:", x, below + 8, 150,
    { size: 9, color: C.BLUE });
  L.rule(doc, x + 150, below + 19, w - 160, C.RULE);
  return below + 26;
}

S5.practice = function (doc) {
  let y = pageTop(doc, S5, "core", "Your Turn - estimate, solve, then check");
  y = A.stepsStrip(doc, M, y, CW, S5.steps) + 9;
  y = L.workedPanel(doc, M, y, CW, 180, (d, ix, iy, iw) => S5.worked(d, ix, iy, iw))
    + 12;

  y = L.section(doc, "Part 1 - Three steps for every question", M, y, CW, C.CORE);
  y = L.instruction(doc, "Estimate first. Then solve in the columns. Then check " +
    "by undoing it.", M, y, CW);
  y += 4;
  const a = checkColumn(doc, M, y, CW / 2 - 12, "a)", "357 + 286", "+");
  const b = checkColumn(doc, M + CW / 2, y, CW / 2 - 12, "b)", "603 - 248", "-");
  y = Math.max(a, b) + 12;

  y = L.section(doc, "Part 2 - Use it to solve a problem", M, y, CW, C.CORE);
  y = qBox(doc, "c)", "A bus carried 328 passengers in the morning and 195 in " +
    "the afternoon. How many passengers altogether? Estimate first, then solve, " +
    "then check.", M, y, CW, 64,
  "Estimate, working and check here");

  L.callout(doc, S5.callout, M, Math.max(y + 6, 748), CW);
  pageBottom(doc, S5, "core");
  guard(y, "S5 practice");
};

S5.scaffold = function (doc) {
  let y = pageTop(doc, S5, "mild",
    "Your Turn (Mild) - the rounding lines are drawn for you");
  y = A.stepsStrip(doc, M, y, CW, S5.steps) + 9;

  y = L.workedPanel(doc, M, y, CW, 152, (d, ix, iy, iw) => {
    L.bold(d, "Like this:  236 + 141", ix, iy, iw, { size: 10.5, color: C.ANSWER });
    A.roundLine(d, ix + 30, iy + 36, 180, 200, 300, { value: 236 });
    L.bold(d, "236 rounds to 200", ix + 30, iy + 64, 180,
      { size: 8.5, color: C.RED, align: "center" });
    A.roundLine(d, ix + 260, iy + 36, 180, 100, 200, { value: 141 });
    L.bold(d, "141 rounds to 100", ix + 260, iy + 64, 180,
      { size: 8.5, color: C.RED, align: "center" });
    L.bold(d, "Estimate:  200 + 100 = about 300", ix, iy + 88, iw,
      { size: 10, color: C.RED });
    L.bold(d, "Answer:  236 + 141 = 377", ix + 190, iy + 88, iw - 190,
      { size: 10, color: C.ANSWER });
    L.txt(d, "377 is near the estimate of 300, so it is reasonable.", ix,
      iy + 106, iw, { size: 9 });
    L.bold(d, "Check with the inverse:  377 - 141 = 236", ix + 250, iy + 106,
      iw - 250, { size: 9.5, color: C.BLUE });
  }, "Worked example - the whole routine, done for you") + 12;

  y = L.section(doc, "Part 1 - Round to the nearest hundred", M, y, CW, C.MILD);
  y = L.instruction(doc, "The lines are drawn. Mark each number, then write " +
    "which hundred it is closest to.", M, y, CW);
  y += 10;
  const rounds = [[375, 300, 400], [142, 100, 200]];
  rounds.forEach((r, i) => {
    const cx = M + 30 + i * (CW / 2);
    A.roundLine(doc, cx, y + 22, 180, r[1], r[2], { value: r[0], blankValue: true });
    L.bold(doc, String(r[0]) + " rounds to", cx, y + 46, 110,
      { size: 9.5, color: C.CHALK });
    L.rule(doc, cx + 112, y + 57, 60, "#5A625F");
  });
  y += 76;

  y = L.section(doc, "Part 2 - Solve, then check", M, y, CW, C.MILD);
  y = L.instruction(doc, "The digits are already in their columns. Solve, then " +
    "write the check.", M, y, CW);
  y += 6;
  const solve = [["1.", "375 - 142", ["3", "7", "5"], ["1", "4", "2"], "-",
    "____ + 142 ="], ["2.", "236 + 141", ["2", "3", "6"], ["1", "4", "1"], "+",
    "____ - 141 ="]];
  let rowBottom = y;
  solve.forEach((q, i) => {
    const cx = M + i * (CW / 2);
    L.bold(doc, q[0] + "  " + q[1], cx, y, CW / 2 - 10, { size: 10.5 });
    const below = A.algFrame(doc, cx + 50, y + 15, {
      heads: HTO, top: q[2], bottom: q[3], op: q[4], aboveBlank: true,
      colW: 42, rowH: 34, size: 20,
    });
    L.txt(doc, "Check:  " + q[5], cx, below + 10, 130,
      { size: 9, color: C.BLUE });
    L.rule(doc, cx + 130, below + 21, 80, "#5A625F");
    rowBottom = below + 28;
  });
  y = rowBottom + 6;

  L.rrect(doc, M, y, CW, 26, 4, "#FFF6DA", C.CORE, 1);
  L.bold(doc, "Remember:", M + 8, y + 8, 58, { size: 9, color: C.CORE });
  L.txt(doc, "Halfway is the middle tick. Past halfway, round up. Before " +
    "halfway, round down.", M + 70, y + 8, CW - 80, { size: 9 });
  y += 26;

  L.callout(doc, S5.callout, M, Math.max(y + 8, 748), CW);
  pageBottom(doc, S5, "mild");
  guard(y, "S5 scaffold");
};

S5.extension = function (doc) {
  let y = pageTop(doc, S5, "spicy",
    "Your Turn (Spicy) - choose, justify and check");
  y = A.stepsStrip(doc, M, y, CW, S5.steps) + 9;

  y = L.workedPanel(doc, M, y, CW, 146, (d, ix, iy, iw) => {
    L.bold(d, "A library had 620 books. It lent out 245, then received 180 more. " +
      "How many books now?", ix, iy, iw, { size: 10 });
    L.bold(d, "Step 1 - estimate the whole journey:", ix, iy + 18, iw,
      { size: 9.5, color: C.RED });
    L.txt(d, "about 600 - 200 + 200 = about 600. The answer should land near 600.",
      ix + 8, iy + 32, iw - 8, { size: 9.5 });
    L.bold(d, "Step 2 - do it in two moves:", ix, iy + 50, iw,
      { size: 9.5, color: C.CHALK });
    L.txt(d, "620 - 245 = 375        then        375 + 180 = 555",
      ix + 8, iy + 64, iw - 8, { size: 10, color: C.ANSWER });
    L.bold(d, "Step 3 - check each move with the inverse:", ix, iy + 84, iw,
      { size: 9.5, color: C.BLUE });
    L.txt(d, "375 + 245 = 620  and  555 - 180 = 375. Both undo correctly, and " +
      "555 is near the estimate of 600.", ix + 8, iy + 98, iw - 8, { size: 9.5 });
  }, "Worked example - a two-step problem, estimated and checked") + 12;

  y = L.section(doc, "Part 1 - Choose the smarter strategy", M, y, CW, C.SPICY);
  y = qBox(doc, "a)", "Work out 499 + 236. Would you use the written algorithm, " +
    "or would you add 500 and take 1 off? Show both, then say which was faster " +
    "and why.", M, y, CW, 64, "Show both strategies here");

  y = L.section(doc, "Part 2 - Spot the error", M, y + 6, CW, C.SPICY);
  y = qLines(doc, "b)", "Jo worked out 802 - 465 and wrote 463. Use an estimate " +
    "to show the answer must be wrong, then explain Jo's mistake and correct it.",
  M, y, CW, 2);

  y = L.section(doc, "Part 3 - A two-step problem", M, y + 4, CW, C.SPICY);
  y = qBox(doc, "c)", "A shop had $845 in the till. It took $268 during the " +
    "morning, then paid out $390 for stock. How much is in the till now? " +
    "Estimate first, then show both steps.", M, y, CW, 64,
  "Estimate, both steps, and your checks");

  y = L.section(doc, "Part 4 - Justify", M, y + 4, CW, C.SPICY);
  y = qLines(doc, "d)", "An estimate can prove an answer is wrong, but it can " +
    "never prove an answer is right. Explain why.", M, y, CW, 2);

  L.callout(doc, S5.callout, M, Math.max(y + 6, 748), CW);
  pageBottom(doc, S5, "spicy");
  guard(y, "S5 extension");
};

S5.answers = {
  core: [
    ["Part 1 - Estimate, solve, check", [
      "a)  Estimate 400 + 300 = about 700.   357 + 286 = 643.   " +
        "Check: 643 - 286 = 357.",
      "b)  Estimate 600 - 200 = about 400.   603 - 248 = 355.   " +
        "Check: 355 + 248 = 603."]],
    ["Part 2 - Problem", [
      "c)  Estimate 300 + 200 = about 500.   328 + 195 = 523 passengers.   " +
        "Check: 523 - 195 = 328."]],
  ],
  mild: [
    "Part 1:  375 rounds to 400.   142 rounds to 100.",
    "1.  375 - 142 = 233.   Check: 233 + 142 = 375.",
    "2.  236 + 141 = 377.   Check: 377 - 141 = 236.",
  ],
  spicy: [
    "a)  499 + 236 = 735 either way. Adding 500 then taking 1 off is faster, " +
      "because 499 is only 1 away from a round number, so there is no renaming.",
    "b)  Estimate 800 - 500 = about 300, so 463 is far too big. Jo took the " +
      "smaller digit from the bigger one in every column instead of renaming " +
      "across the zero. The correct answer is 802 - 465 = 337.",
    "c)  Estimate about 800 + 300 - 400 = about 700.   845 + 268 = 1113, then " +
      "1113 - 390 = 723. There is $723 in the till.",
    "d)  An estimate only tells you roughly how big the answer should be. An " +
      "answer far from the estimate must be wrong, but lots of different wrong " +
      "answers can still sit close to the estimate, so being close proves " +
      "nothing on its own. That is why we also check with the inverse.",
  ],
};

// ===========================================================================
// Answer key (shared shape for all three sessions)
// ===========================================================================

function answerKey(doc, S) {
  let y = L.header(doc, {
    title: "Session " + S.n + "   |   " + S.topic,
    subtitle: "Answer Key - all three tiers (teacher copy)",
    tier: "key",
  }) + 8;

  y = L.section(doc, "Practice Sheet  (Core / Warm)", M, y, CW, C.CORE);
  S.answers.core.forEach((part) => {
    L.bold(doc, part[0], M + 6, y, CW - 12, { size: 10, color: C.CHALK });
    y += 15;
    part[1].forEach((line) => {
      const h = L.measure(doc, line, CW - 26, { size: 9.5 });
      L.txt(doc, line, M + 20, y, CW - 26, { size: 9.5, color: C.ANSWER });
      y += h + 3;
    });
    y += 7;
  });

  y += 4;
  y = L.section(doc, "Enabling Scaffold  (Mild)", M, y, CW, C.MILD);
  S.answers.mild.forEach((line) => {
    const h = L.measure(doc, line, CW - 26, { size: 9.5 });
    L.txt(doc, line, M + 20, y, CW - 26, { size: 9.5, color: C.ANSWER });
    y += h + 3;
  });

  y += 12;
  y = L.section(doc, "Extension  (Spicy)", M, y, CW, C.SPICY);
  S.answers.spicy.forEach((line) => {
    const h = L.measure(doc, line, CW - 26, { size: 9.5 });
    L.txt(doc, line, M + 20, y, CW - 26, { size: 9.5, color: C.ANSWER });
    y += h + 3;
  });

  y += 14;
  const wfH = L.measure(doc, S.watchFor, CW - 20, { size: 9 }) + 28;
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
[S3, S4, S5].forEach((S) => {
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
