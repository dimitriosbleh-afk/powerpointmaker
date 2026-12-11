/**
 * EXAMPLE WEEK - Term 4 Week 9 Chance and Data, rebuilt to the December 2026
 * CATCH rules - companion resources.
 *
 * Source deck: output/CATCH_Example_Week_Chance_and_Data/
 *              "Sessions 1-5, Week 9 - Chance and Data (Example Week).pptx"
 *
 * Statistics and Probability strand, so every session gets:
 *   Session N Enabling Scaffold  Mild, Level 2, two-up. Same set-out as the
 *                                Core worked example; the items ramp and the
 *                                last one is Core-style with support.
 *   Session N Core Worksheet     Core, full page. The Core questions on the
 *                                Your Turn slide exactly, models pre-drawn.
 *   Session N Extension          Spicy, Level 5, two-up, working in the grid book.
 *   Session N Answer Key         teacher: every tier plus Watch for.
 * and, only where the questions need the information on paper:
 *   Session N Reading Prompt     half page, two-up: the data only (Sessions 3, 5).
 *
 * Usage:  node builds/build_catch_example_week_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const P = require("./_catch_pv_ws_vis.js");
const A = require("./_catch_algebra_ws_vis.js");
const D = require("./_catch_cd_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 752;
const YEAR = "Year 3/4 Numeracy";
const PALE_GREEN = "#EAF4E6";
const PALE_BLUE = "#DCE6F1";

const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

const OUT = path.join(__dirname, "..", "output", "CATCH_Example_Week_Chance_and_Data",
  "Resources");

const warnings = [];

function guard(y, limit, label) {
  if (y > limit) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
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

const SHEET_LABEL = { mild: "Enabling Scaffold", core: "Core Worksheet",
  read: "Reading Prompt", spicy: "Extension", key: "Answer Key" };

function pageBottom(doc, S, sheet) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " + SHEET_LABEL[sheet] +
    "  |  " + YEAR + "  |  CATCH");
}

function halfTop(doc, S, subtitle, top, tier) {
  const y = L.header(doc, { title: "Session " + S.n + " - " + S.topic,
    subtitle: subtitle, tier: tier, compact: true, y: top });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  return y + 16;
}

function lines(doc, x, y, w, rows, o) {
  let cy = y;
  rows.forEach((line, i) => {
    cy = A.qText(doc, line, x, cy, w, Object.assign({ size: 9,
      color: i === rows.length - 1 ? C.ANSWER : C.CHALK }, o || {})) + 2;
  });
  return cy;
}

/** "(a) question ______" on one line. */
function slot(doc, tag, q, x, y, w, o) {
  const opt = o || {};
  L.bold(doc, tag, x, y, 20, { size: 9.5 });
  const qw = opt.qw || w - 90;
  const ey = A.qText(doc, q, x + 20, y, qw, { size: 9.5 });
  L.rule(doc, x + 24 + qw, y + 10, w - qw - 24, "#5A625F");
  return Math.max(ey, y + 14) + (opt.gap || 8);
}

/** A Core question heading: letter tab plus the question, wrapped. */
function qHead(doc, tag, q, x, y, w) {
  doc.save().rect(x, y + 1, 3.5, 13).fillColor(C.CORE).fill().restore();
  L.bold(doc, tag, x + 9, y, 22, { size: 11, color: C.CORE });
  return A.qText(doc, q, x + 32, y, w - 32, { size: 11 }) + 6;
}

function becauseLines(doc, x, y, w) {
  L.bold(doc, "because", x, y, 60, { size: 9.5 });
  L.rule(doc, x + 50, y + 11, w - 50, C.RULE);
  L.rule(doc, x, y + 33, w, C.RULE);
  return y + 42;
}

/** Faint dashed lines at the odd values of a scale of 2 (support for "halfway"). */
function halfLines(doc, x, y, w, h, top) {
  const gx = x + 18;
  const gh = h - 14;
  for (let v = 1; v < top; v += 2) {
    const ty = y + gh - gh * v / top;
    doc.save().moveTo(gx, ty).lineTo(gx + w - 20, ty).dash(2, { space: 3 })
      .lineWidth(0.5).strokeColor(C.RULE).stroke().undash().restore();
  }
}

/** A blank circle split into n equal parts, for students to colour. */
function doc_circle(doc, cx, cy, r, n) {
  doc.save().circle(cx, cy, r).fillColor("#FFFFFF").strokeColor(C.CHALK).lineWidth(1)
    .fillAndStroke();
  for (let i = 0; i < n; i++) {
    const a = (360 * i / n) * Math.PI / 180;
    doc.moveTo(cx, cy).lineTo(cx + r * Math.sin(a), cy - r * Math.cos(a)).stroke();
  }
  doc.restore();
}

/** A bag of marbles drawn on paper. counts: [[colour, n], ...] */
function bag(doc, x, y, w, h, counts) {
  const neckW = w * 0.38;
  L.rrect(doc, x + (w - neckW) / 2, y, neckW, 9, 3, "#C9A26B", "#8A652E", 0.9);
  L.rrect(doc, x, y + 6, w, h - 6, 8, "#F3E3C6", "#8A652E", 1.2);
  const total = counts.reduce((s, c) => s + c[1], 0);
  const innerW = w - 12;
  const innerH = h - 18;
  const perRow = Math.max(1, Math.ceil(Math.sqrt(total * innerW / innerH)));
  const rows = Math.ceil(total / perRow);
  const d = Math.min(innerW / perRow, innerH / rows) * 0.82;
  const pitch = d * 1.18;
  const ox = x + (w - (Math.min(total, perRow) * pitch - (pitch - d))) / 2;
  const oy = y + 12 + (innerH - (rows * pitch - (pitch - d))) / 2;
  let i = 0;
  counts.forEach(([colour, n]) => {
    for (let k = 0; k < n; k++) {
      doc.save().circle(ox + (i % perRow) * pitch + d / 2,
        oy + Math.floor(i / perRow) * pitch + d / 2, d / 2)
        .fillColor(D.COL[colour]).strokeColor(C.CHALK).lineWidth(0.5).fillAndStroke()
        .restore();
      i += 1;
    }
  });
  return y + h;
}

// -- the sheets -------------------------------------------------------------

function scaffoldHalf(doc, S, top) {
  let y = halfTop(doc, S, "Enabling Scaffold - starts easy, finishes like the Core",
    top, "mild");
  y = P.stepsStrip(doc, M, y, CW, S.steps, { size: 7.5, h: 16 }) + 6;
  const likeH = S.likeH || 68;
  L.rrect(doc, M, y, CW, likeH, 4, PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  S.like(doc, M + 80, y + 7, CW - 96);
  y += likeH + 8;
  y = S.mild(doc, M, y, CW);
  return guardHalf(top, y, "S" + S.n + " scaffold half");
}

function coreSheet(doc, S) {
  let y = L.header(doc, { title: "Session " + S.n + "   |   " + S.topic,
    subtitle: "Core Worksheet - the Core questions from the Your Turn slide",
    tier: "core" });
  y = L.nameDate(doc, M, y, CW) + 4;
  y = P.stepsStrip(doc, M, y, CW, S.steps, { size: 8.5, h: 20 }) + 8;
  y = L.workedPanel(doc, M, y, CW, S.workedH || 96, (d, x, iy, w) =>
    S.worked(d, x, iy, w)) + 12;
  y = S.core(doc, M, y, CW);
  guard(y, CALLOUT_Y - 6, "S" + S.n + " core worksheet");
  L.callout(doc, S.callout, M, CALLOUT_Y, CW);
  pageBottom(doc, S, "core");
}

function readingHalf(doc, S, top) {
  let y = halfTop(doc, S, "Reading Prompt - use this to answer the Your Turn questions",
    top, "core");
  y = S.reading(doc, M, y + 2, CW);
  return guardHalf(top, y, "S" + S.n + " reading prompt half");
}

function extensionHalf(doc, S, top) {
  let y = halfTop(doc, S, "Extension (Spicy) - " + S.ext.blurb, top, "spicy");
  const panelH = S.ext.panelH || 104;
  L.rrect(doc, M, y, CW, panelH, 4, PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move:", M + 8, y + 5, 80, { size: 9, color: C.BLUE });
  S.ext.worked(doc, M + 10, y + 19, 300);
  let sy = y + 19;
  S.ext.steps.forEach((s) => {
    L.bold(doc, s, M + 330, sy, CW - 340, { size: 8.5 });
    sy += 24;
  });
  y += panelH + 8;
  L.txt(doc, "Show all of your working in your maths grid book. Write only the " +
    "answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;
  S.ext.questions.forEach((item, i) => {
    L.bold(doc, "(" + "gh"[i] + ")", M, y, 20, { size: 9.5 });
    y = A.qText(doc, item.q, M + 22, y, CW - 22, { size: 9.5 }) + 6;
    P.answerRule(doc, M + 22, y, CW - 60, "Answer:", { labelW: 46, size: 8.5 });
    y += 30;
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
  let y = L.header(doc, { title: "Session " + S.n + "   |   " + S.topic,
    subtitle: "Answers for the Your Turn slide and every sheet", tier: "key" });
  const k = S.key;
  y = tierBlock(doc, y, "Your Turn slide - Enabler (a) to (c)", C.MILD, [k.enabler]);
  y = tierBlock(doc, y, "Your Turn slide and Core Worksheet - Core (d) to (f)", C.CORE,
    [k.core]);
  y = tierBlock(doc, y, "Your Turn slide and Extension sheet - Extension (g) and (h)",
    C.SPICY, [k.extension]);
  y = tierBlock(doc, y, "Enabling Scaffold (Level 2, ramps into the Core)", C.MILD,
    [k.scaffold]);
  const wfH = L.measure(doc, S.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24, { size: 10, color: C.SPICY });
  L.txt(doc, S.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;
  guard(y, CALLOUT_Y - 6, "S" + S.n + " answer key");
  L.callout(doc, S.callout, M, CALLOUT_Y, CW);
  pageBottom(doc, S, "key");
}

// ===========================================================================
// Session 1 : How Likely Is It?
// ===========================================================================

const CHOICES = ["will happen", "might happen", "won't happen"];

function sortCell(doc, tag, q, x, y, w, h, extra) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  L.bold(doc, tag, x + 6, y + 6, 20, { size: 9.5 });
  A.qText(doc, q, x + 24, y + 6, w - 30, { size: 9.5 });
  L.ital(doc, "Circle one.", x + 10, y + 44, w - 20, { size: 7.5, color: C.CHALK_SOFT });
  D.chips(doc, x + (w - 104) / 2, y + 56, CHOICES, { w: 104, h: 15, gap: 4 });
  if (extra) extra(x, y, w);
  L.bold(doc, "because", x + 10, y + h - 36, 60, { size: 8.5 });
  L.rule(doc, x + 52, y + h - 26, w - 62, C.RULE);
  L.rule(doc, x + 10, y + h - 9, w - 20, C.RULE);
}

const S1 = {
  n: 1,
  topic: "How Likely Is It?",
  callout: "First ask: can it happen? Then: how likely is it?",
  steps: ["First, ask: can it happen?", "Next, is it more or less than half?",
    "Then, write the chance word and why."],
  watchFor: "Rare is not impossible (A in Hinge 1): if it is in the bag or on the " +
    "dice, it can happen - unlikely, not impossible. Comparing bags by the number " +
    "of red balls alone (C in Hinge 2): compare red with the rest in the same bag. " +
    "Certain is only for things that happen every single time.",
  likeH: 70,
  like: (d, x, y, w) => {
    D.spinner(d, x + 24, y + 26, 22, ["red", "red", "red", "blue"]);
    lines(d, x + 58, y, 200, ["Land on red? It can happen:", "3 of 4 parts are red.",
      "More than half, so: likely"]);
    D.chanceLine(d, x + 250, y + 30, 140, { arrow: "likely", chipW: 40, size: 5.5 });
  },
  mild: (d, x, y, w) => {
    const gap = 6;
    const cw = (w - 3 * gap) / 4;
    sortCell(d, "(a)", "Tomorrow will come after today.", x, y, cw, 176);
    sortCell(d, "(b)", "A pig will fly to school.", x + cw + gap, y, cw, 176);
    sortCell(d, "(c)", "Roll a dice. Get a 6?", x + 2 * (cw + gap), y, cw, 176,
      (cx, cy, ww) => {
        L.bold(d, "Then:", cx + 6, cy + 122, 30, { size: 7.5, color: C.CORE });
        D.chips(d, cx + 32, cy + 119, ["likely", "unlikely"],
          { w: 40, h: 14, gap: 3, vertical: false });
      });
    const nx = x + 3 * (cw + gap);
    L.rrect(d, nx, y, cw, 176, 4, "#FFF6DA", C.CORE, 1);
    L.bold(d, "Now, like the Core:", nx + 6, y + 6, cw - 12, { size: 8.5, color: C.CORE });
    A.qText(d, "Bag: 7 red, 3 blue. Pick blue?", nx + 6, y + 20, cw - 12, { size: 9.5 });
    bag(d, nx + (cw - 60) / 2, y + 48, 60, 50, [["red", 7], ["blue", 3]]);
    L.ital(d, "Circle one.", nx + 6, y + 102, cw - 12, { size: 7.5, color: C.CHALK_SOFT });
    D.chips(d, nx + 8, y + 114, ["likely", "unlikely"], { w: 50, h: 15, gap: 3,
      vertical: false });
    L.bold(d, "because", nx + 6, y + 140, 60, { size: 8.5 });
    L.rule(d, nx + 46, y + 150, cw - 52, C.RULE);
    L.rule(d, nx + 6, y + 167, cw - 12, C.RULE);
    return y + 176;
  },
  workedH: 92,
  worked: (d, x, y, w) => {
    D.spinner(d, x + 34, y + 32, 30, ["red", "red", "red", "blue"]);
    lines(d, x + 80, y + 2, 220, ["Land on red?", "Can it happen? Yes. 3 of 4 parts are red.",
      "More than half, so: likely."], { size: 10 });
    D.chanceLine(d, x + 310, y + 34, 150, { arrow: "likely", chipW: 42, size: 6 });
  },
  core: (d, x, y, w) => {
    y = qHead(d, "(d)", "Bag: 8 red, 2 blue. Pick blue? Write the chance word.", x, y, w);
    bag(d, x + 12, y, 90, 70, [["red", 8], ["blue", 2]]);
    D.chanceLine(d, x + 140, y + 22, 250, { chipW: 56, size: 7 });
    L.bold(d, "Chance word:", x + 140, y + 52, 80, { size: 9.5 });
    L.rule(d, x + 210, y + 62, 180, C.RULE);
    y = becauseLines(d, x + 12, y + 80, w - 24) + 10;

    y = qHead(d, "(e)", "Roll a dice. Get 1, 2, 3, 4, 5 or 6? Write the chance word.",
      x, y, w);
    for (let i = 1; i <= 6; i++) D.dice(d, x + 12 + (i - 1) * 30, y, 24, i);
    L.bold(d, "Chance word:", x + 220, y + 6, 80, { size: 9.5 });
    L.rule(d, x + 290, y + 16, 180, C.RULE);
    y = becauseLines(d, x + 12, y + 36, w - 24) + 10;

    y = qHead(d, "(f)", "Order the bags for red, least likely first.", x, y, w);
    [["Bag A", [["red", 2], ["white", 8]]], ["Bag B", [["white", 10]]],
      ["Bag C", [["red", 9], ["white", 1]]]].forEach(([name, counts], i) => {
      const bx = x + 20 + i * 120;
      bag(d, bx, y, 86, 66, counts);
      L.bold(d, name, bx, y + 70, 86, { size: 9.5, align: "center" });
    });
    L.bold(d, "least likely", x + 390, y + 4, 120, { size: 9 });
    [0, 1, 2].forEach((i) => L.rule(d, x + 390, y + 30 + i * 18, 110, C.RULE));
    L.bold(d, "most likely", x + 390, y + 74, 120, { size: 9 });
    return y + 90;
  },
  ext: {
    blurb: "equally likely or not?",
    steps: ["First, list every outcome.", "Next, check: are the parts the same size?",
      "Then, say equally likely or not, and why."],
    worked: (d, x, y) => {
      for (let i = 0; i < 6; i++) D.dice(d, x + i * 20, y, 16, i + 1);
      L.bold(d, "Dice: 6 outcomes. Every face is the same,", x + 128, y, 175,
        { size: 8.5 });
      L.bold(d, "so they are equally likely.", x + 128, y + 11, 175,
        { size: 8.5, color: C.ANSWER });
      D.spinner(d, x + 22, y + 58, 20, [["blue", 0.75], ["yellow", 0.25]]);
      lines(d, x + 52, y + 40, 245, ["Spinner: blue, yellow - 2 outcomes.",
        "Blue is 3 quarters of the spinner, so they", "are NOT equally likely."],
      { size: 8.5 });
    },
    questions: [
      { q: "A spinner is half red, a quarter blue and a quarter green. Which colour is " +
          "most likely? Are the outcomes equally likely? Why?",
        a: "Red. No - red is half, blue and green are a quarter each." },
      { q: "Take one card from a full pack. Is a red card or a heart more likely? " +
          "Prove it. (Hint: list the suits and their colours first.)",
        a: "A red card: 26 of 52 cards are red, only 13 are hearts." },
    ],
  },
  key: {
    enabler: "(a) will happen  (b) won't happen  (c) might happen - unlikely, 1 face of 6.",
    core: "(d) unlikely - only 2 of 10 are blue.  (e) certain - every face is 1 to 6.  " +
      "(f) B (0 of 10, impossible), A (2 of 10, unlikely), C (9 of 10, likely).",
    extension: "(g) red; not equally likely - red is half, blue and green a quarter.  " +
      "(h) a red card - 26 of 52 are red (hearts and diamonds), 13 are hearts.",
    scaffold: "(a) will happen - every time.  (b) won't happen - pigs cannot fly.  " +
      "(c) might happen; unlikely - 6 is 1 face of 6.  Now: unlikely - 3 of 10 " +
      "are blue.",
  },
};

// ===========================================================================
// Session 2 : Chance Experiments
// ===========================================================================

const DICE_ROWS = [["Face", "1", "2", "3", "4", "5", "6"],
  ["Times", "4", "6", "5", "3", "7", "5"]];

const S2 = {
  n: 2,
  topic: "Chance Experiments",
  callout: "List the outcomes. Tally. Count. Results vary.",
  steps: ["First, tally each result.", "Next, count the frequency.",
    "Then, answer with a reason."],
  watchFor: "Trusting a few results (A in Hinge 1): 20 spins vary - look at the " +
    "spinner. Tails is due after a run of heads (A in Hinge 2): the coin has no " +
    "memory, each toss is independent. Counting the line across a tally gate as a " +
    "sixth mark. Totals that do not match the number of spins or rolls.",
  like: (d, x, y, w) => {
    L.bold(d, "Tosses:  H  T  H  H  T", x, y, 200, { size: 10 });
    D.table(d, x, y + 15, [60, 70, 66], [["Outcome", "Tally", "Frequency"],
      ["heads", { tally: 3 }, "3"], ["tails", { tally: 2 }, "2"]],
    { rowH: 15, size: 8.5, colors: { "1,2": C.ANSWER, "2,2": C.ANSWER } });
    lines(d, x + 215, y + 10, w - 215, ["One tally line for each toss.",
      "Count the tally: that is the frequency.", "3 + 2 = 5 tosses. It matches!"]);
  },
  mild: (d, x, y, w) => {
    L.bold(d, "Spins:   R   B   R   G   R   B   R   G   R   R", x, y, 330, { size: 13 });
    L.txt(d, "R = red,  B = blue,  G = green", x, y + 18, 300, { size: 8.5,
      color: C.CHALK_MID });
    D.table(d, x, y + 36, [80, 150, 80], [["Outcome", "Tally", "Frequency"],
      ["red", "", ""], ["blue", "", ""], ["green", "", ""], ["Total", "", ""]],
    { rowH: 25, size: 10, fills: { "4,1": "#EEEEEE" } });
    let ry = y + 34;
    const rx = x + 330;
    ry = slot(d, "(a)", "How many red?", rx, ry, 180, { qw: 100, gap: 4 });
    ry = slot(d, "(b)", "How many blue?", rx, ry, 180, { qw: 100, gap: 4 });
    ry = slot(d, "", "How many green?", rx, ry, 180, { qw: 100, gap: 4 });
    ry = slot(d, "(c)", "Total spins?", rx, ry, 180, { qw: 100, gap: 6 });
    L.bold(d, "Now, like the Core: read the table.", rx, ry, 180,
      { size: 8.5, color: C.CORE });
    D.table(d, rx, ry + 13, [42, 30, 30, 30], [["Face", "1", "2", "3"],
      ["Times", "3", "5", "2"]], { rowH: 14, size: 8 });
    ry = slot(d, "", "Total rolls?", rx, ry + 46, 180, { qw: 80, gap: 2 });
    slot(d, "", "Most?", rx, ry, 180, { qw: 80, gap: 2 });
    return y + 36 + 125;
  },
  workedH: 84,
  worked: (d, x, y, w) => {
    L.bold(d, "10 spins:", x, y, 100, { size: 10 });
    D.table(d, x, y + 16, [60, 44, 44, 44], [["Spin", "red", "blue", "green"],
      ["Times", "6", "3", "1"]], { rowH: 18, size: 10 });
    lines(d, x + 230, y + 4, w - 230, ["Total: 6 + 3 + 1 = 10 spins.",
      "Most: red (6 times).", "Red next spin? Not for sure - results vary."],
    { size: 10.5 });
  },
  core: (d, x, y, w) => {
    L.bold(d, "Dice rolls:", x, y, 100, { size: 10 });
    y = D.table(d, x + 90, y - 3, [60, 44, 44, 44, 44, 44, 44], DICE_ROWS,
      { rowH: 20, size: 10 }) + 14;
    y = qHead(d, "(d)", "How many rolls in total?", x, y, w);
    L.bold(d, "4 + 6 + 5 + 3 + 7 + 5 =", x + 32, y + 4, 200, { size: 12 });
    L.rule(d, x + 200, y + 18, 80, C.RULE);
    y = L.workingBox(d, x + 300, y - 4, w - 300, 60, "working") + 16;

    y = qHead(d, "(e)", "Which face came up most? Is it more likely next roll?", x, y, w);
    L.bold(d, "Most:", x + 32, y + 2, 40, { size: 9.5 });
    L.rule(d, x + 66, y + 12, 80, C.RULE);
    L.bold(d, "More likely next roll?", x + 170, y + 2, 140, { size: 9.5 });
    D.chips(d, x + 300, y, ["yes", "no"], { w: 50, h: 16, vertical: false });
    y = becauseLines(d, x + 32, y + 28, w - 44) + 14;

    y = qHead(d, "(f)", "Take a lolly from a bag, eat it, take another. Independent " +
      "or dependent?", x, y, w);
    D.chips(d, x + 32, y, ["independent", "dependent"], { w: 92, h: 18,
      vertical: false, gap: 12 });
    return becauseLines(d, x + 32, y + 30, w - 44);
  },
  ext: {
    blurb: "frequency as 'out of'",
    steps: ["First, write each result as 'out of'.", "Next, compare the frequencies.",
      "Then, estimate what is on the spinner."],
    worked: (d, x, y) => {
      L.bold(d, "A hidden spinner. 10 spins: red 7, blue 3.", x, y, 220, { size: 9 });
      D.table(d, x, y + 14, [50, 62, 86], [["", "Frequency", "Out of 10"],
        ["red", "7", "7 out of 10"], ["blue", "3", "3 out of 10"]],
      { rowH: 15, size: 8.5, colors: { "1,2": C.ANSWER, "2,2": C.ANSWER } });
      d.save().circle(x + 240, y + 34, 24).fillColor("#9A9A9A").fill().restore();
      L.bold(d, "?", x + 228, y + 24, 24, { size: 16, color: "#FFFFFF", align: "center" });
      L.bold(d, "Red is PROBABLY bigger. More spins make us surer.", x, y + 66, 290,
        { size: 8.5, color: C.RED });
    },
    questions: [
      { q: "A hidden spinner landed on red 120 out of 200 times and blue 80 out of " +
          "200. Which colour probably has more space? Why?",
        a: "Probably red - 120 out of 200 is more than half." },
      { q: "A dice has faces 1, 1, 2, 3, 4, 5. You roll it 60 times. About how many " +
          "1s would you expect? Explain.",
        a: "About 20 - 1 is on 2 of 6 faces (1 in 3), and 60 is 3 lots of 20." },
    ],
  },
  key: {
    enabler: "(a) 6 red  (b) 2 blue, 2 green  (c) 10 spins - it matches the list.",
    core: "(d) 4 + 6 + 5 + 3 + 7 + 5 = 30 rolls.  (e) 5 (7 times); no - every face " +
      "has the same chance each roll, the results just vary.  (f) dependent - there " +
      "is one less lolly in the bag.",
    extension: "(g) probably red - 120 out of 200 is more than half.  (h) about 20 - " +
      "1 is on 2 of 6 faces, 1 in 3 of 60.",
    scaffold: "Table: red 6, blue 2, green 2, total 10.  (a) 6  (b) 2 blue, 2 green  " +
      "(c) 10 - it matches.  Now: total 3 + 5 + 2 = 10 rolls; most: 2.",
  },
};

// ===========================================================================
// Session 3 : Show the Data
// ===========================================================================

const COLOURS = ["red", "blue", "green", "yellow"];
const VOTES = [6, 9, 4, 7];

const S3 = {
  n: 3,
  topic: "Show the Data",
  callout: "Read the title, the scale and the key first.",
  steps: ["First, read the title and the key.", "Next, choose an even scale.",
    "Then, draw or count and answer."],
  watchFor: "Reading the nearest gridline (B or C in Hinge 1): on a scale of 2s, " +
    "halfway between 6 and 8 is 7. Counting pictures and ignoring the key (A or D " +
    "in Hinge 2), or dropping the half picture (C). Column graphs with uneven " +
    "scales or no title or labels.",
  likeH: 78,
  like: (d, x, y, w) => {
    L.bold(d, "Fruit we ate", x, y - 2, 150, { size: 8.5 });
    D.columnAxes(d, x + 2, y + 10, 110, 54, ["apple", "pear"], 6, 2, [6, 4],
      { size: 6.5 });
    lines(d, x + 140, y + 2, w - 140, ["1. Title and labels.",
      "2. An even scale: 0, 2, 4, 6.", "3. Draw each column up to its number."]);
  },
  mild: (d, x, y, w) => {
    L.bold(d, "Our pets", x, y, 200, { size: 10 });
    D.pictoRows(d, x, y + 14, [["dogs", 5], ["cats", 3], ["fish", 2]],
      { d: 14, rowH: 24, w: 200 });
    D.key(d, x, y + 92, "1 pet");
    let ry = y + 110;
    ry = slot(d, "(a)", "How many dogs?", x, ry, 240, { qw: 150, gap: 8 });
    ry = slot(d, "(b)", "How many more dogs than cats?", x, ry, 240, { qw: 170, gap: 8 });
    slot(d, "(c)", "How many pets in all?", x, ry, 240, { qw: 150, gap: 8 });
    const rx = x + 265;
    L.bold(d, "Now draw the columns, like the Core.", rx, y, 240,
      { size: 10, color: C.CORE });
    D.columnAxes(d, rx, y + 20, 240, 140, ["dogs", "cats", "fish"], 6, 2, null);
    halfLines(d, rx, y + 20, 240, 140, 6);
    L.ital(d, "Scale of 2. The dashed lines are halfway: 1, 3, 5.", rx, y + 163, 240,
      { size: 7.5, color: C.CHALK_MID });
    return y + 174;
  },
  workedH: 100,
  worked: (d, x, y, w) => {
    L.bold(d, "Fruit we ate", x + 20, y, 150, { size: 9.5 });
    D.columnAxes(d, x + 20, y + 14, 150, 56, ["apple", "pear"], 6, 2, [6, 4],
      { size: 7.5 });
    lines(d, x + 220, y + 6, w - 220, ["1. Title and labels.",
      "2. An even scale: 0, 2, 4, 6 - jumps of 2.",
      "3. Draw each column up to its number."], { size: 10 });
  },
  core: (d, x, y, w) => {
    L.bold(d, "Favourite colour:  red 6,  blue 9,  green 4,  yellow 7", x, y, w,
      { size: 11 });
    y += 22;
    y = qHead(d, "(d)", "Draw a column graph of the votes. Use a scale of 2.", x, y, w);
    L.bold(d, "Title:", x + 32, y, 40, { size: 9.5 });
    L.rule(d, x + 66, y + 11, 250, C.RULE);
    y = D.columnAxes(d, x + 40, y + 24, 300, 190, COLOURS, 10, 2, null,
      { size: 9 }) + 18;
    y = qHead(d, "(e)", "How many more chose blue than red?", x, y, w);
    L.workingBox(d, x + 32, y, 260, 46, "working");
    P.answerRule(d, x + 310, y + 16, 170, "Answer:", { labelW: 46 });
    y += 60;
    y = qHead(d, "(f)", "Key: 1 picture = 2. Netball has 2 and a half pictures. " +
      "How many players?", x, y, w);
    D.pictoRows(d, x + 32, y, [["netball", 2.5]], { d: 18, rowH: 28, w: 200,
      labelW: 60 });
    D.key(d, x + 250, y + 8, "2 players", { d: 13 });
    P.answerRule(d, x + 32, y + 40, 200, "Players:", { labelW: 50 });
    return y + 58;
  },
  reading: (d, x, y, w) => {
    L.bold(d, "Favourite colour votes", x, y, 240, { size: 10 });
    D.table(d, x, y + 16, [90, 70], [["Colour", "Votes"]].concat(
      COLOURS.map((c, i) => [c, String(VOTES[i])])), { rowH: 24, size: 10 });
    const rx = x + 270;
    L.bold(d, "Our pets  (Enabler)", rx, y, 240, { size: 10 });
    D.pictoRows(d, rx, y + 16, [["dogs", 5], ["cats", 3], ["fish", 2]],
      { d: 14, rowH: 24, w: 230 });
    D.key(d, rx, y + 94, "1 pet");
    L.bold(d, "Sport players  (Core (f))", rx, y + 124, 240, { size: 10 });
    D.pictoRows(d, rx, y + 140, [["netball", 2.5]], { d: 16, rowH: 26, w: 230,
      labelW: 56 });
    D.key(d, rx, y + 174, "2 players", { d: 12 });
    L.ital(d, "This sheet holds the data only. Answer the questions on the slide in " +
      "your grid book.", x, y + 150, 240, { size: 8.5, color: C.CHALK_MID });
    return y + 200;
  },
  ext: {
    blurb: "the mode",
    steps: ["First, make a frequency table.", "Next, find the highest frequency.",
      "Then, check: is there a tie?"],
    worked: (d, x, y) => {
      L.bold(d, "Goals scored: 3, 5, 5, 6, 5, 7", x, y, 220, { size: 9 });
      D.table(d, x, y + 14, [46, 30, 30, 30, 30], [["Goals", "3", "5", "6", "7"],
        ["Times", "1", "3", "1", "1"]], { rowH: 15, size: 8.5,
        colors: { "1,2": C.ANSWER } });
      L.bold(d, "Mode = 5: the highest frequency.", x, y + 52, 290,
        { size: 9, color: C.ANSWER });
      L.bold(d, "Two values tie for most? Then there are two modes.", x, y + 66, 290,
        { size: 8.5, color: C.RED });
    },
    questions: [
      { q: "Pets: dog 6, cat 9, fish 4, bird 9. What is the mode? Then 2 more " +
          "children pick cat. What is the mode now?",
        a: "Two modes, cat and bird (9 each); then cat alone (11)." },
      { q: "Film ratings out of 5: 4, 5, 3, 4, 4, 5, 2, 4, 5. Make a frequency " +
          "table. What is the mode?",
        a: "2:1, 3:1, 4:4, 5:3. Mode = 4 (not the biggest rating)." },
    ],
  },
  key: {
    enabler: "(a) 5 dogs  (b) 2 more  (c) 10 pets.",
    core: "(d) title (e.g. Favourite colours), labels, 4 columns on a scale of 0 to 10 " +
      "by 2s: red 6, blue 9 (halfway between 8 and 10), green 4, yellow 7.  " +
      "(e) 9 - 6 = 3 more.  (f) 2, 4, then half = 1: 5 players.",
    extension: "(g) two modes, cat and bird; then cat (11).  (h) 2:1, 3:1, 4:4, " +
      "5:3 - mode 4.",
    scaffold: "(a) 5  (b) 2  (c) 10.  Columns on the scale of 2: dogs to 5, cats " +
      "to 3, fish to 2 (dogs and cats end on a dashed halfway line).",
  },
};

// ===========================================================================
// Session 4 : Our Class Investigation
// ===========================================================================

const LUNCH = [["sushi", 6], ["pasta", 9], ["wraps", 4], ["other", 3]];

const S4 = {
  n: 4,
  topic: "Our Class Investigation",
  callout: "Ask. Collect. Record. Show. Answer.",
  steps: ["First, ask a fair question.", "Next, tally and count the votes.",
    "Then, show it and say what it tells us."],
  watchFor: "Yes / no or pushy survey questions (A or C in Hinge 1): give fair " +
    "choices plus other. Multiplying by the key instead of sharing into groups " +
    "(C in Hinge 2: 11 votes with key 2 is 5 and a half pictures, not 22). Totals " +
    "that do not match the number of people asked.",
  like: (d, x, y, w) => {
    L.bold(d, "Favourite drink: milk, water, juice or other?", x, y, 300,
      { size: 9.5, color: C.BLUE });
    D.table(d, x, y + 16, [56, 70, 40], [["Drink", "Tally", "Votes"],
      ["milk", { tally: 3 }, "3"], ["water", { tally: 5 }, "5"]],
    { rowH: 14, size: 8.5, colors: { "1,2": C.ANSWER, "2,2": C.ANSWER } });
    lines(d, x + 190, y + 18, w - 190, ["Fair choices + other.",
      "Water is most popular: 5 votes."]);
  },
  mild: (d, x, y, w) => {
    L.bold(d, "Votes:  dog  dog  cat  fish  dog  cat  dog", x, y, 300, { size: 11 });
    D.table(d, x, y + 20, [70, 120, 70], [["Pet", "Tally", "Votes"],
      ["dog", "", ""], ["cat", "", ""], ["fish", "", ""], ["Total", "", ""]],
    { rowH: 24, size: 10, fills: { "4,1": "#EEEEEE" } });
    const rx = x + 290;
    let qy = y;
    qy = slot(d, "(a)", "How many dogs?", rx, qy, 220, { qw: 90, gap: 8 });
    qy = slot(d, "(b)", "Most popular?", rx, qy, 220, { qw: 90, gap: 8 });
    qy = slot(d, "", "Least popular?", rx, qy, 220, { qw: 90, gap: 10 });
    L.bold(d, "(c) Now, like the Core: 1 circle = 2 votes.", rx, qy, 220,
      { size: 8.5, color: C.CORE });
    L.bold(d, "Draw the dog row:", rx + 20, qy + 12, 200, { size: 8.5 });
    D.pictoRows(d, rx + 20, qy + 26, [["dog", null]], { rowH: 24, w: 180, labelW: 40 });
    D.key(d, rx + 20, qy + 56, "2 votes", { d: 10 });
    return Math.max(y + 140, qy + 72);
  },
  workedH: 106,
  worked: (d, x, y, w) => {
    L.bold(d, "Ask: Favourite drink: milk, water, juice or other?", x, y, 330,
      { size: 10, color: C.BLUE });
    D.table(d, x, y + 18, [70, 90, 50], [["Drink", "Tally", "Votes"],
      ["milk", { tally: 3 }, "3"], ["water", { tally: 5 }, "5"]],
    { rowH: 16, size: 9, colors: { "1,2": C.ANSWER, "2,2": C.ANSWER } });
    lines(d, x + 250, y + 22, w - 250, ["Fair choices, plus other.",
      "Answer: water is most popular."], { size: 10 });
  },
  core: (d, x, y, w) => {
    y = qHead(d, "(d)", "Write a lunch survey question with fair choices.", x, y, w);
    L.bold(d, "Question:", x + 32, y + 2, 60, { size: 9.5 });
    L.rule(d, x + 92, y + 13, w - 104, C.RULE);
    L.bold(d, "Choices:", x + 32, y + 26, 60, { size: 9.5 });
    [0, 1, 2].forEach((i) => L.rule(d, x + 92 + i * 110, y + 37, 96, C.RULE));
    L.bold(d, "or other", x + 92 + 3 * 110, y + 26, 70, { size: 9.5 });
    y += 58;
    y = qHead(d, "(e)", "Votes: sushi 6, pasta 9, wraps 4, other 3. Most popular? " +
      "Total votes?", x, y, w);
    D.table(d, x + 32, y, [80, 120, 60], [["Lunch", "Tally", "Votes"]].concat(
      LUNCH.map(([k, v]) => [k, "", String(v)])).concat([["Total", "", ""]]),
    { rowH: 22, size: 10, fills: { "5,1": "#EEEEEE" } });
    P.answerRule(d, x + 330, y + 30, 170, "Most popular:", { labelW: 80 });
    P.answerRule(d, x + 330, y + 70, 170, "Total votes:", { labelW: 80 });
    y += 6 * 22 + 18;
    y = qHead(d, "(f)", "Key: 1 picture = 2 votes. How many pictures for pasta? Draw " +
      "them.", x, y, w);
    D.pictoRows(d, x + 32, y, [["pasta", null]], { rowH: 30, w: 300, labelW: 56 });
    D.key(d, x + 350, y + 9, "2 votes", { d: 12 });
    P.answerRule(d, x + 32, y + 44, 220, "Pictures:", { labelW: 54 });
    return y + 62;
  },
  ext: {
    blurb: "is the game fair?",
    panelH: 108,
    steps: ["First, list every outcome in a table.",
      "Next, count the outcomes for each player.",
      "Then, decide if it is fair."],
    worked: (d, x, y) => {
      const rows = [["-", "1", "2", "3", "4", "5", "6"]];
      const colors = {};
      for (let a = 1; a <= 6; a++) {
        const row = [String(a)];
        for (let b = 1; b <= 6; b++) {
          const diff = Math.abs(a - b);
          row.push(String(diff));
          colors[a + "," + b] = diff <= 1 ? C.ANSWER : C.SPICY;
        }
        rows.push(row);
      }
      D.table(d, x, y + 4, [13, 13, 13, 13, 13, 13, 13], rows,
        { rowH: 11.5, size: 7, colors: colors });
      lines(d, x + 108, y, 190, ["Difference of 2 dice: 36 outcomes.",
        "0 or 1 (green): 16 outcomes.", "2, 3, 4 or 5 (red): 20 outcomes.",
        "Not fair - 16 is not the same as 20."], { size: 8.5 });
    },
    questions: [
      { q: "Roll 2 dice. Runner A moves on a difference of 0, 1 or 2. Runner B on 3, " +
          "4 or 5. Count each runner's outcomes. Is it fair?",
        a: "A 24, B 12. Not fair - A is twice as likely to move." },
      { q: "Write a fair survey question for 'Which day is best for our picnic?' " +
          "with balanced choices.",
        a: "e.g. Which day suits you best: Monday, Tuesday, Wednesday, Thursday or " +
          "Friday? (no pushy wording)" },
    ],
  },
  key: {
    enabler: "(a) 4 dogs  (b) dog most, fish least  (c) 4 votes = 2 pictures.",
    core: "(d) open - check 3 or 4 fair choices plus other.  (e) pasta; 6 + 9 + 4 + " +
      "3 = 22 votes.  (f) 2, 4, 6, 8, then half = 9: 4 and a half pictures.",
    extension: "(g) A: 6 + 10 + 8 = 24, B: 6 + 4 + 2 = 12 - not fair.  (h) open, " +
      "e.g. Monday to Friday, no pushy wording.",
    scaffold: "Table: dog 4, cat 2, fish 1, total 7.  (a) 4  (b) dog most, fish " +
      "least.  (c) dog row: 2 circles (4 votes, key 2).",
  },
};

// ===========================================================================
// Session 5 : Fete Day Problems (review and application)
// ===========================================================================

const STALLS = [["lucky dip", 7], ["ring toss", 5], ["spinner", 3], ["face paint", 5]];

const S5 = {
  n: 5,
  topic: "Fete Day Problems",
  callout: "Read. Choose the tool. Answer in a sentence.",
  steps: ["First, read the problem.", "Next, choose the tool.",
    "Then, answer in a sentence."],
  watchFor: "Reading the nearest gridline (A or C in Hinge 1): on a scale of 4s, " +
    "halfway between 8 and 12 is 10. Counting colours, not space (C in Hinge 2): a " +
    "half and a quarter are not the same chance. Calling a pick independent when " +
    "the ticket was kept. Answers with no sentence or no reason.",
  likeH: 66,
  like: (d, x, y, w) => {
    D.table(d, x, y, [60, 40], [["Fruit", "Votes"], ["apple", "6"], ["pear", "2"]],
      { rowH: 15, size: 8.5, colors: { "1,1": C.ANSWER } });
    lines(d, x + 120, y + 2, w - 120, ["Read: which fruit should the canteen keep?",
      "Tool: read the table. Apple 6 votes, pear 2.",
      "Answer: keep apple - it got the most votes."]);
  },
  mild: (d, x, y, w) => {
    L.bold(d, "Fete stall votes", x, y, 200, { size: 10 });
    D.table(d, x, y + 16, [96, 60], [["Stall", "Votes"]].concat(
      STALLS.map(([k, v]) => [k, String(v)])), { rowH: 22, size: 10 });
    const rx = x + 250;
    let ry = y;
    ry = slot(d, "(a)", "Most votes?", rx, ry, 260, { qw: 140, gap: 8 });
    ry = slot(d, "(b)", "Which two tie?", rx, ry, 260, { qw: 140, gap: 8 });
    ry = slot(d, "(c)", "How many votes in all?", rx, ry, 260, { qw: 140, gap: 12 });
    L.rrect(d, rx, ry, 260, 92, 4, "#FFF6DA", C.CORE, 1);
    L.bold(d, "Now, like the Core: the fete keeps only 2 stalls.", rx + 8, ry + 6, 244,
      { size: 9, color: C.CORE });
    L.txt(d, "Keep lucky dip and ONE of the 2 stalls that tie.",
      rx + 8, ry + 22, 244, { size: 9 });
    L.bold(d, "I chose", rx + 8, ry + 44, 50, { size: 9 });
    L.rule(d, rx + 50, ry + 54, 70, C.RULE);
    L.bold(d, "and", rx + 126, ry + 44, 30, { size: 9 });
    L.rule(d, rx + 150, ry + 54, 70, C.RULE);
    L.bold(d, "because they got", rx + 8, ry + 66, 100, { size: 9 });
    L.rule(d, rx + 100, ry + 76, 34, C.RULE);
    L.bold(d, "and", rx + 138, ry + 66, 26, { size: 9 });
    L.rule(d, rx + 162, ry + 76, 34, C.RULE);
    L.bold(d, "votes.", rx + 200, ry + 66, 40, { size: 9 });
    return Math.max(y + 136, ry + 96);
  },
  workedH: 92,
  worked: (d, x, y, w) => {
    bag(d, x + 6, y, 70, 56, [["red", 4], ["blue", 1]]);
    lines(d, x + 100, y + 2, w - 100, ["Read: Bag: 4 red, 1 blue. Pick blue: likely?",
      "Choose the tool: count out of 5. Blue is 1 of 5 - less than half.",
      "Answer: picking blue is unlikely."], { size: 10.5 });
  },
  core: (d, x, y, w) => {
    y = qHead(d, "(d)", "The fete can keep only 2 stalls. Use the votes to choose. " +
      "Why those 2?", x, y, w);
    D.table(d, x + 32, y, [96, 60], [["Stall", "Votes"]].concat(
      STALLS.map(([k, v]) => [k, String(v)])), { rowH: 20, size: 10 });
    L.workingBox(d, x + 220, y, w - 220, 100, "Show how the data helps: a tally, " +
      "a graph, a sum - your choice");
    y += 106;
    L.bold(d, "We keep", x + 32, y, 50, { size: 10 });
    L.rule(d, x + 82, y + 11, 100, C.RULE);
    L.bold(d, "and", x + 188, y, 30, { size: 10 });
    L.rule(d, x + 214, y + 11, 100, C.RULE);
    y = becauseLines(d, x + 32, y + 22, w - 44) + 4;
    y = qHead(d, "(e)", "Design a spinner where blue is unlikely but possible. Draw " +
      "it.", x, y, w);
    L.ital(d, "Split a circle into equal parts first. Colour it.", x + 32, y - 2, 300,
      { size: 9, color: C.CHALK_MID });
    [4, 6].forEach((n, i) => {
      const cx = x + 90 + i * 110;
      const cy = y + 52;
      doc_circle(d, cx, cy, 38, n);
    });
    L.ital(d, "or draw your own", x + 300, y + 30, 120, { size: 8.5, color: C.CHALK_SOFT });
    L.workingBox(d, x + 300, y + 44, w - 300, 46, "");
    y = becauseLines(d, x + 32, y + 94, w - 44) + 4;
    y = qHead(d, "(f)", "Lucky dip: 3 yellow, 7 red. Sam takes a yellow and keeps it. " +
      "Independent or dependent?", x, y, w);
    bag(d, x + 40, y, 70, 60, [["yellow", 3], ["red", 7]]);
    D.chips(d, x + 130, y + 4, ["independent", "dependent"], { w: 92, h: 18,
      vertical: false, gap: 12 });
    becauseLines(d, x + 130, y + 30, w - 142);
    return y + 76;
  },
  reading: (d, x, y, w) => {
    L.bold(d, "Fete stall votes", x, y, 200, { size: 10 });
    D.table(d, x, y + 16, [100, 60], [["Stall", "Votes"]].concat(
      STALLS.map(([k, v]) => [k, String(v)])), { rowH: 24, size: 10 });
    L.bold(d, "Ring toss: 5 hits in 20 throws.", x, y + 146, 240, { size: 10 });
    const rx = x + 230;
    L.bold(d, "Spinner game", rx, y, 120, { size: 10 });
    D.spinner(d, rx + 50, y + 66, 44, ["red", "red", "blue", "red", "red", "blue"],
      { labels: true, size: 6.5 });
    L.txt(d, "6 equal parts: 4 red, 2 blue", rx, y + 118, 140, { size: 8.5 });
    const bx = rx + 150;
    L.bold(d, "Lucky dip", bx, y, 120, { size: 10 });
    bag(d, bx, y + 18, 110, 90, [["yellow", 3], ["red", 7]]);
    L.txt(d, "3 yellow, 7 red tickets", bx, y + 118, 140, { size: 8.5 });
    L.ital(d, "This sheet holds the information only. Answer the questions on the " +
      "slide in your grid book.", rx, y + 150, w - 230, { size: 8.5,
      color: C.CHALK_MID });
    return y + 180;
  },
  ext: {
    blurb: "fair dice games",
    panelH: 112,
    steps: ["First, list every total in a table.", "Next, count the ways for each " +
      "player.", "Then, change the rule so the ways match."],
    worked: (d, x, y) => {
      const rows = [["+", "1", "2", "3", "4", "5", "6"]];
      const colors = {};
      for (let a = 1; a <= 6; a++) {
        const row = [String(a)];
        for (let b = 1; b <= 6; b++) {
          row.push(String(a + b));
          if (a + b === 6) colors[a + "," + b] = C.ANSWER;
          if (a + b === 11 || a + b === 12) colors[a + "," + b] = C.SPICY;
        }
        rows.push(row);
      }
      D.table(d, x, y + 4, [13, 13, 13, 13, 13, 13, 13], rows,
        { rowH: 11.5, size: 7, colors: colors });
      lines(d, x + 108, y, 190, ["Add 2 dice: 36 outcomes.",
        "A total of 6 (green): 5 ways.", "11 or 12 (red): 2 + 1 = 3 ways.",
        "Tip for (h): 5 of 20 is 1 in 4."], { size: 8.5 });
    },
    questions: [
      { q: "Roll 2 dice and add. You win on 7. Your friend wins on 2 or 12. Is it " +
          "fair? Change the rule to make it fair.",
        a: "Not fair: 6 ways against 2. e.g. friend wins on 2, 3, 11 or 12 " +
          "(1 + 2 + 2 + 1 = 6 ways)." },
      { q: "Ring toss: 5 hits in 20 throws. Estimate the hits in 100 throws. Explain.",
        a: "About 25 - 5 of 20 is 1 in 4, and 100 is 5 lots of 20." },
    ],
  },
  key: {
    enabler: "(a) lucky dip  (b) ring toss and face paint (5 each)  (c) 20 votes.",
    core: "(d) open - e.g. lucky dip and ring toss (or face paint): 12 of 20 votes; " +
      "accept any pair with the votes as the reason.  (e) open - e.g. 1 blue part of " +
      "4 equal parts; blue must be there but less than half.  (f) dependent - the bag " +
      "now has 2 yellow of 9.",
    extension: "(g) not fair, 6 ways against 2; e.g. friend wins on 2, 3, 11 or 12 " +
      "(6 ways each).  (h) about 25.",
    scaffold: "(a) lucky dip  (b) ring toss and face paint  (c) 20.  Now: lucky dip " +
      "and ring toss or face paint - 7 and 5 votes.",
  },
};

// ===========================================================================
// Build
// ===========================================================================

const SESSIONS = [S1, S2, S3, S4, S5];
const JOBS = [];

function twoUp(sheet, S, half) {
  return (d) => {
    let last = 0;
    HALF_TOPS.forEach((top) => { last = half(d, S, top); });
    L.cutLine(d, CUT_Y);
    pageBottom(d, S, sheet);
    guard(last, BOTTOM, "S" + S.n + " " + sheet);
  };
}

SESSIONS.forEach((S) => {
  JOBS.push(["Session " + S.n + " Enabling Scaffold.pdf", twoUp("mild", S, scaffoldHalf)]);
  JOBS.push(["Session " + S.n + " Core Worksheet.pdf", (d) => coreSheet(d, S)]);
  if (S.reading) {
    JOBS.push(["Session " + S.n + " Reading Prompt.pdf", twoUp("read", S, readingHalf)]);
  }
  JOBS.push(["Session " + S.n + " Extension.pdf", twoUp("spicy", S, extensionHalf)]);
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
