/**
 * DCE MODEL EXAMPLES - companion PDFs for the three CATCH example weeks.
 *
 *   Grade 2    Week 9 Four Operations        (Number: no Core Worksheet;
 *                                             Core Template where needed)
 *   Grade 5/6  Week 6 Fractions, Decimals and Percentages  (Number, likewise)
 *   Grade 3/4  Session 5 Option 2 Games Day  (Statistics and Probability:
 *                                             Core Worksheet). Sessions 1-5
 *                                             Option 1 reuse the Example Week
 *                                             sheets.
 *
 * Every session gets:
 *   Enabling Scaffold  Mild, two-up. A "Like this:" model in the Core set-out,
 *                      three items that step up from the floor level, then a
 *                      Core-style item with the model still drawn.
 *   Extension          Spicy, two-up. A "New move" panel teaches the move first;
 *                      the questions are the Extension on the Your Turn slide.
 *   Answer Key         every tier, the scaffold and a Watch for panel.
 * plus, where the lesson needs it, a Core Template (blank frames, no questions),
 * Game Boards / Game Cards (Option 2) or a Core Worksheet (Grade 3/4).
 *
 * Writes to output/_dce_pdf/<2|34|56>/; build_catch_dce_examples.py copies them
 * into each week's Resources folder.
 *
 * Usage:  node builds/build_catch_dce_resources.js [2|34|56 ...]
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const P = require("./_catch_pv_ws_vis.js");
const A = require("./_catch_algebra_ws_vis.js");
const D = require("./_catch_cd_ws_vis.js");
const FR = require("./_catch_frac_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 752;
const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;
const PALE_GREEN = "#EAF4E6";
const PALE_BLUE = "#DCE6F1";
const ORANGE = "#E8711C";
const BLUE = "#1F77B4";
const PURPLE = "#6B4F9E";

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

// ===========================================================================
// Drawing helpers (paper twins of the slide visuals)
// ===========================================================================

/** n plates (circles) with `per` dots each; per 0 = empty plates to draw on. */
function plates(d, x, y, n, per, r) {
  const rr = r || 15;
  for (let i = 0; i < n; i++) {
    const cx = x + rr + i * (rr * 2 + 6);
    d.save().circle(cx, y + rr, rr).fillColor("#FFFFFF").strokeColor(C.CHALK)
      .lineWidth(1).fillAndStroke().restore();
    const cols = Math.min(per, 3);
    const rows = Math.ceil(per / 3);
    const dot = rr * 0.21;
    const step = dot * 2.4;
    for (let k = 0; k < per; k++) {
      const dx = cx - (cols - 1) * step / 2 + (k % 3) * step;
      const dy = y + rr - (rows - 1) * step / 2 + Math.floor(k / 3) * step;
      d.save().circle(dx, dy, dot).fillColor(ORANGE).fill().restore();
    }
  }
  return y + rr * 2;
}

/** A row of n dots with the last `crossed` struck through in red. */
function dotsCrossed(d, x, y, n, crossed) {
  const r = 5;
  for (let i = 0; i < n; i++) {
    const cx = x + r + i * 13;
    d.save().circle(cx, y + r, r).fillColor(BLUE).fill().restore();
    if (i >= n - crossed) {
      d.save().moveTo(cx - 7, y + r + 7).lineTo(cx + 7, y + r - 7).lineWidth(1.6)
        .strokeColor(C.RED).stroke().restore();
    }
  }
  return y + 2 * r;
}

function hen(d, x, y, s) {
  const k = s || 1;
  d.save().ellipse(x + 14 * k, y + 9 * k, 14 * k, 8 * k).fillColor("#E89F3C")
    .strokeColor(C.CHALK).lineWidth(0.8).fillAndStroke().restore();
  d.save().circle(x + 27 * k, y + 2 * k, 5 * k).fillColor("#E89F3C")
    .strokeColor(C.CHALK).lineWidth(0.8).fillAndStroke().restore();
  [10, 18].forEach((lx) => d.save().moveTo(x + lx * k, y + 16 * k)
    .lineTo(x + lx * k, y + 24 * k).lineWidth(1.2).strokeColor(C.CHALK).stroke()
    .restore());
  L.bold(d, "hen", x - 2, y + 25 * k, 34 * k, { size: 6.5, align: "center" });
}

function cow(d, x, y, s) {
  const k = s || 1;
  d.save().ellipse(x + 16 * k, y + 9 * k, 16 * k, 9 * k).fillColor("#8C6A4F")
    .strokeColor(C.CHALK).lineWidth(0.8).fillAndStroke().restore();
  d.save().circle(x + 31 * k, y + 2 * k, 5.5 * k).fillColor("#8C6A4F")
    .strokeColor(C.CHALK).lineWidth(0.8).fillAndStroke().restore();
  [6, 12, 20, 26].forEach((lx) => d.save().moveTo(x + lx * k, y + 17 * k)
    .lineTo(x + lx * k, y + 25 * k).lineWidth(1.2).strokeColor(C.CHALK).stroke()
    .restore());
  L.bold(d, "cow", x, y + 26 * k, 36 * k, { size: 6.5, align: "center" });
}

function animals(d, x, y, list) {
  let cx = x;
  list.forEach((a) => {
    if (a === "hen") { hen(d, cx, y + 4); cx += 40; } else { cow(d, cx, y + 4); cx += 44; }
  });
  return y + 36;
}

/** Australian money: $1 and $2 are coins (circles), $5 and up are notes. */
function coins(d, x, y, list) {
  let cx = x;
  list.forEach((v) => {
    if (v === "$1" || v === "$2") {
      d.save().circle(cx + 13, y + 13, 13).fillColor("#C9A227").fill().restore();
      L.bold(d, v, cx, y + 8, 26, { size: 8, color: "#FFFFFF", align: "center" });
      cx += 30;
    } else {
      d.save().roundedRect(cx, y + 3, 44, 20, 3).fillColor("#7A4FA0").fill().restore();
      L.bold(d, v, cx, y + 8, 44, { size: 8.5, color: "#FFFFFF", align: "center" });
      cx += 50;
    }
  });
  return y + 26;
}

/** Tens as sticks, ones as dots. */
function tensOnes(d, x, y, tens, ones) {
  for (let i = 0; i < tens; i++) {
    d.save().rect(x + i * 9, y, 5, 30).fillColor(PURPLE).fill().restore();
  }
  const ox = x + tens * 9 + 6;
  for (let i = 0; i < ones; i++) {
    d.save().circle(ox + 4 + (i % 5) * 10, y + 6 + Math.floor(i / 5) * 12, 4)
      .fillColor(BLUE).fill().restore();
  }
  return y + 30;
}

function squareGrid(d, x, y, cols, rows, cell, shaded) {
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const fill = shaded && r < shaded[0] && c < shaded[1] ? ORANGE : "#FFFFFF";
      d.save().rect(x + c * cell, y + r * cell, cell, cell).fillColor(fill)
        .strokeColor(C.RULE).lineWidth(0.6).fillAndStroke().restore();
    }
  }
  return y + rows * cell;
}

function textLines(d, x, y, w, rows, o) {
  let cy = y;
  rows.forEach((line, i) => {
    cy = A.qText(d, line, x, cy, w, Object.assign({ size: 9.5,
      color: i === rows.length - 1 ? C.ANSWER : C.CHALK }, o || {})) + 2;
  });
  return cy;
}

/** A small table with a dark header row. rows[0] is the header. */
function table(d, x, y, colWs, rows, o) {
  const opt = o || {};
  const h = opt.h || 16;
  rows.forEach((row, r) => {
    let cx = x;
    row.forEach((cell, c) => {
      const head = r === 0;
      d.save().rect(cx, y + r * h, colWs[c], h).fillColor(head ? C.CHALK : "#FFFFFF")
        .strokeColor(C.CHALK).lineWidth(0.7).fillAndStroke().restore();
      if (cell !== "") {
        L.bold(d, cell, cx + 2, y + r * h + h / 2 - (opt.size || 8) * 0.62,
          colWs[c] - 4, { size: opt.size || 8, align: "center",
            color: head ? "#FFFFFF" : C.CHALK, nowrap: true });
      }
      cx += colWs[c];
    });
  });
  return y + rows.length * h;
}

function bag(d, x, y, w, h, counts) {
  const neckW = w * 0.38;
  L.rrect(d, x + (w - neckW) / 2, y, neckW, 8, 3, "#C9A26B", "#8A652E", 0.9);
  L.rrect(d, x, y + 6, w, h - 6, 8, "#F3E3C6", "#8A652E", 1.1);
  const total = counts.reduce((s, c) => s + c[1], 0);
  const perRow = Math.ceil(Math.sqrt(total * (w - 12) / (h - 18)));
  const rows = Math.ceil(total / perRow);
  const dd = Math.min((w - 12) / perRow, (h - 18) / rows) * 0.8;
  const pitch = dd * 1.2;
  const ox = x + (w - (Math.min(total, perRow) * pitch - (pitch - dd))) / 2;
  const oy = y + 12 + (h - 18 - (rows * pitch - (pitch - dd))) / 2;
  let i = 0;
  counts.forEach(([colour, n]) => {
    for (let k = 0; k < n; k++) {
      d.save().circle(ox + (i % perRow) * pitch + dd / 2,
        oy + Math.floor(i / perRow) * pitch + dd / 2, dd / 2)
        .fillColor(D.COL[colour]).strokeColor(C.CHALK).lineWidth(0.4).fillAndStroke()
        .restore();
      i += 1;
    }
  });
  return y + h;
}

// ===========================================================================
// Sheet frames
// ===========================================================================

const SHEET_LABEL = { mild: "Enabling Scaffold", spicy: "Extension", key: "Answer Key",
  template: "Core Template", core: "Core Worksheet", boards: "Game Boards",
  cards: "Game Cards" };

function pageBottom(d, S, sheet) {
  L.footer(d, S.label + "  |  " + S.topic + "  |  " + SHEET_LABEL[sheet] + "  |  " +
    S.year + "  |  CATCH");
}

function halfTop(d, S, subtitle, top, tier) {
  const y = L.header(d, { title: S.label + " - " + S.topic, subtitle: subtitle,
    tier: tier, compact: true, y: top });
  L.bold(d, "Name:", M, y, 34, { size: 8.5 });
  L.rule(d, M + 32, y + 10, 175, "#5A625F");
  return y + 16;
}

function scaffoldHalf(d, S, top) {
  let y = halfTop(d, S, "Enabling Scaffold - starts easy, finishes like the Core",
    top, "mild");
  y = P.stepsStrip(d, M, y, CW, S.steps, { size: 7.5, h: 16 }) + 6;
  const likeH = S.like.h || 58;
  L.rrect(d, M, y, CW, likeH, 4, PALE_GREEN, C.ANSWER, 1.1);
  L.bold(d, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  if (S.like.draw) S.like.draw(d, M + 80, y + 8);
  textLines(d, M + 80 + (S.like.textX || 150), y + 6, CW - 100 - (S.like.textX || 150),
    S.like.lines);
  y += likeH + 8;
  const gap = 6;
  const cw = (CW - gap) / 2;
  const ch = S.cellH || 100;
  S.mild.forEach((item, i) => {
    const cx = M + (i % 2) * (cw + gap);
    const cy = y + Math.floor(i / 2) * (ch + gap);
    const core = i === S.mild.length - 1;
    L.rrect(d, cx, cy, cw, ch, 4, core ? "#FFF6DA" : "#FFFFFF", core ? C.CORE : C.RULE, 1);
    let qy = cy + 6;
    if (core) {
      L.bold(d, "Now, like the Core:", cx + 6, qy, cw - 12, { size: 8, color: C.CORE });
      qy += 12;
    }
    L.bold(d, "(" + "abcd"[i] + ")", cx + 6, qy, 18, { size: 9.5 });
    qy = A.qText(d, item.q, cx + 24, qy, cw - 30, { size: 9.5 }) + 4;
    if (item.draw) item.draw(d, cx + 10, qy, cw - 20);
    P.answerRule(d, cx + 8, cy + ch - 20, cw - 16, item.label || "Answer:",
      { labelW: item.labelW || 46, size: 8.5 });
  });
  y += 2 * ch + gap;
  return guardHalf(top, y, S.label + " scaffold half");
}

function extensionHalf(d, S, top) {
  let y = halfTop(d, S, "Extension (Spicy) - " + S.ext.blurb, top, "spicy");
  const panelH = S.ext.panelH || 84;
  L.rrect(d, M, y, CW, panelH, 4, PALE_BLUE, BLUE, 1);
  L.bold(d, "New move:", M + 8, y + 5, 80, { size: 9, color: BLUE });
  if (S.ext.draw) S.ext.draw(d, M + 10, y + 20);
  textLines(d, M + (S.ext.textX || 10), y + 19, 300 - (S.ext.textX || 10) + 10,
    S.ext.worked);
  let sy = y + 19;
  S.steps.forEach((s) => {
    L.bold(d, s, M + 330, sy, CW - 340, { size: 8.5 });
    sy += 20;
  });
  y += panelH + 8;
  L.txt(d, "Show all of your working in your maths " + (S.book || "grid book") +
    ". Write only the answer " +
    "on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;
  S.ext.questions.forEach((q, i) => {
    L.bold(d, "(" + "gh"[i] + ")", M, y, 20, { size: 9.5 });
    y = A.qText(d, q, M + 22, y, CW - 22, { size: 9.5 }) + 6;
    P.answerRule(d, M + 22, y, CW - 60, "Answer:", { labelW: 46, size: 8.5 });
    y += 34;
  });
  return guardHalf(top, y, S.label + " extension half");
}

function tierBlock(d, y, label, color, text) {
  const cy = L.section(d, label, M, y, CW, color) + 2;
  return A.qText(d, text, M + 12, cy, CW - 16, { size: 9.5, regular: true }) + 13;
}

function answerKey(d, S) {
  let y = L.header(d, { title: S.label + "   |   " + S.topic,
    subtitle: "Answers for the Your Turn slide and every sheet", tier: "key" });
  const k = S.key;
  y = tierBlock(d, y, "Your Turn slide - Enabler (a) to (c)", C.MILD, k.enabler);
  y = tierBlock(d, y, "Your Turn slide - Core (d) to (f)" +
    (S.core ? " and Core Worksheet" : ""), C.CORE, k.core);
  y = tierBlock(d, y, "Your Turn slide and Extension sheet - (g) and (h)", C.SPICY,
    k.extension);
  y = tierBlock(d, y, "Enabling Scaffold (ramps into the Core)", C.MILD, k.scaffold);
  const wfH = L.measure(d, S.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(d, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(d, "Watch for", M + 12, y + 8, CW - 24, { size: 10, color: C.SPICY });
  L.txt(d, S.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;
  guard(y, CALLOUT_Y - 6, S.label + " answer key");
  L.callout(d, S.callout, M, CALLOUT_Y, CW);
  pageBottom(d, S, "key");
}

function fullSheet(d, S, sheet, subtitle, tier, body) {
  let y = L.header(d, { title: S.label + "   |   " + S.topic, subtitle: subtitle,
    tier: tier });
  y = L.nameDate(d, M, y, CW) + 4;
  y = P.stepsStrip(d, M, y, CW, S.steps, { size: 8.5, h: 20 }) + 8;
  y = body(d, y);
  guard(y, CALLOUT_Y - 6, S.label + " " + sheet);
  L.callout(d, S.callout, M, CALLOUT_Y, CW);
  pageBottom(d, S, sheet);
}

function workedBlock(d, y, h, lines, draw) {
  // The panel's inner area starts 27pt below its top; three 10.5pt lines and
  // a clear gap need about 82pt.
  return L.workedPanel(d, M, y, CW, Math.max(h, 82), (dd, x, iy) => {
    if (draw) draw(dd, x, iy);
    textLines(dd, x + (draw ? 190 : 0), iy, CW - 40 - (draw ? 190 : 0), lines,
      { size: 10.5 });
  }) + 12;
}

// ===========================================================================
// GRADE 2 - Week 9 Four Operations
// ===========================================================================

const G2Y = "Year 2 Numeracy";

function opChips(d, x, y) {
  ["+", "-", "x", "÷"].forEach((s, i) => {
    d.save().circle(x + 10 + i * 26, y + 10, 10).strokeColor(C.CHALK).lineWidth(1)
      .stroke().restore();
    L.bold(d, s, x + i * 26, y + 4, 20, { size: 10, align: "center" });
  });
  return y + 20;
}

/** One "Read, choose, draw, write, check" frame for the Core Template. */
function fiveStepFrame(d, x, y, w, tag) {
  const h = 150;
  L.rrect(d, x, y, w, h, 5, "#FFFFFF", C.CORE, 1.2);
  L.bold(d, tag, x + 8, y + 6, 30, { size: 11, color: C.CORE });
  L.bold(d, "1. What is happening?", x + 36, y + 8, 150, { size: 9.5 });
  L.rule(d, x + 160, y + 18, w - 172, C.RULE);
  L.bold(d, "2. Circle the operation:", x + 36, y + 30, 150, { size: 9.5 });
  opChips(d, x + 170, y + 26);
  L.bold(d, "3. Draw it:", x + 36, y + 54, 100, { size: 9.5 });
  P.drawBox(d, x + 36, y + 66, w - 48, 40, "groups, a bar, sticks and dots...");
  L.bold(d, "4. Write it:", x + 36, y + 114, 100, { size: 9.5 });
  L.rule(d, x + 100, y + 124, 150, C.RULE);
  L.bold(d, "5. Check it:", x + 270, y + 114, 100, { size: 9.5 });
  L.rule(d, x + 338, y + 124, w - 350, C.RULE);
  L.ital(d, "Use the opposite fact.", x + 270, y + 130, 160, { size: 7.5,
    color: C.CHALK_SOFT });
  return y + h;
}

function legsTable(d, x, y, w, tag, legs) {
  L.bold(d, tag, x, y, w, { size: 10.5, color: C.CORE });
  const rows = [["cows", "hens", "legs", "animals", "fits?"]];
  for (let i = 0; i < 5; i++) rows.push([String(i), "", "", "", ""]);
  table(d, x, y + 16, [w / 5, w / 5, w / 5, w / 5, w / 5], rows, { h: 20, size: 9 });
  L.ital(d, "Change one thing at a time: one more cow each row. " +
    (typeof legs === "number" ? "Target: " + legs + " legs." :
      "Choose your own number of legs."), x, y + 16 + 6 * 20 + 4, w,
    { size: 8, color: C.CHALK_SOFT });
  return y + 16 + 6 * 20 + 18;
}

const G2 = [
  {
    n: 1, label: "Session 1", topic: "Choose the Operation", year: G2Y,
    callout: "The story tells you the operation, not the numbers.",
    steps: ["First, ask what is happening.", "Next, choose and draw it.",
      "Then, write it and check it."],
    like: { draw: (d, x, y) => plates(d, x, y, 2, 3, 18),
      lines: ["6 shared on 2 plates.", "Sharing: divide. 6 ÷ 2 = 3",
        "Check: 3 + 3 = 6. 3 each."] },
    mild: [
      { q: "8 apples shared on 2 plates. How many each?",
        draw: (d, x, y) => plates(d, x, y, 2, 0, 18) },
      { q: "3 bags, 2 lollies in each. How many lollies?",
        draw: (d, x, y) => plates(d, x, y, 3, 2, 16) },
      { q: "10 birds. 3 fly away. How many are left?",
        draw: (d, x, y) => dotsCrossed(d, x, y + 8, 10, 3) },
      { q: "4 vases, 5 flowers in each. How many? Circle the operation.",
        draw: (d, x, y) => { plates(d, x, y, 4, 5, 15); opChips(d, x + 140, y + 5); } },
    ],
    ext: { blurb: "two operations in one problem",
      worked: ["A box has 3 rows of 5 eggs. 4 break.", "Step 1: 3 x 5 = 15 eggs.",
        "Step 2: 15 - 4 = 11 eggs are left."],
      questions: ["A bus has 10 rows of 4 seats. 26 children get on. How many seats " +
        "are empty?", "? x 5 = 35. Find the missing number. Then write a story for it."] },
    key: { enabler: "(a) 4 each  (b) 6 lollies  (c) 7 birds",
      core: "(d) multiply: 4 x 5 = 20  (e) divide: 16 ÷ 2 = 8 each  (f) take away: " +
        "18 - 9 = 9 cars",
      extension: "(g) 10 x 4 = 40 seats, 40 - 26 = 14 empty  (h) 7 (any story with 7 " +
        "groups of 5, e.g. 7 bags of 5 apples)",
      scaffold: "(a) 4 each  (b) 6  (c) 7  (d) multiply: 20 flowers" },
    watchFor: "Choosing by a keyword or by the numbers (B in Hinge 1): ask what is " +
      "happening in the story and act it out with counters. A right answer with no " +
      "check: ask for the opposite fact.",
    template: { subtitle: "Core Template - one frame for each Core story (d), (e), (f)",
      body: (d, y) => {
        y = workedBlock(d, y, 66, ["17 boys and 8 girls. How many children?",
          "Joining: add. 17 + 8 = 25.", "Check: 25 - 8 = 17. 25 children."]);
        ["(d)", "(e)", "(f)"].forEach((t) => { y = fiveStepFrame(d, M, y, CW, t) + 4; });
        return y;
      } },
  },
  {
    n: 2, label: "Session 2", topic: "Two Steps", year: G2Y,
    callout: "Find the hidden number first. Then use it.",
    steps: ["First, find the hidden number.", "Next, use it in step 2.",
      "Then, check your answer."],
    like: { draw: (d, x, y) => plates(d, x, y, 3, 5, 16),
      lines: ["3 plates of 5 biscuits. We eat 4.", "Step 1: 3 x 5 = 15.",
        "Step 2: 15 - 4 = 11 biscuits."] },
    mild: [
      { q: "2 bags of 5. How many?", draw: (d, x, y) => plates(d, x, y, 2, 5, 18) },
      { q: "10 - 4 = ?", draw: (d, x, y) => dotsCrossed(d, x, y + 8, 10, 4) },
      { q: "5 + 5 + 5 = ?", draw: (d, x, y) => plates(d, x, y, 3, 5, 16) },
      { q: "2 boxes of 10 pens. 6 are lost. How many are left?",
        draw: (d, x, y) => {
          L.bold(d, "Step 1:  2 x 10 = ____", x, y + 4, 200, { size: 9.5 });
          L.bold(d, "Step 2:  ____ - 6 = ____", x, y + 22, 200, { size: 9.5 });
        } },
    ],
    ext: { blurb: "multiply, then share",
      worked: ["3 packs of 4 cards, shared by 2 friends.", "Step 1: 3 x 4 = 12 cards.",
        "Step 2: 12 ÷ 2 = 6 each."],
      questions: ["5 packs of 4 cards are shared between 2 friends. How many each?",
        "? x 3 + 2 = 14. Find the missing number."] },
    key: { enabler: "(a) 10  (b) 6  (c) 15",
      core: "(d) 2 x 10 = 20, 20 - 6 = 14  (e) 4 x 5 = 20, 20 + 3 = 23  (f) 12 ÷ 2 = 6, " +
        "6 + 4 = 10",
      extension: "(g) 5 x 4 = 20 cards, 20 ÷ 2 = 10 each  (h) 4 (4 x 3 = 12, 12 + 2 = 14)",
      scaffold: "(a) 10  (b) 6  (c) 15  (d) 20, then 14" },
    watchFor: "Stopping after step 1 (D in Hinge 2): after step 1, reread the question. " +
      "Adding the numbers you see (C in Hinge 1): 4 boxes of 5 is equal groups.",
  },
  {
    n: 3, label: "Session 3", topic: "The Party Planner", year: G2Y,
    callout: "Ask what is happening. Check it makes sense.",
    steps: ["First, ask what is happening.", "Next, choose and work it out.",
      "Then, check it makes sense."],
    like: { draw: (d, x, y) => A.array(d, x, y + 4, 2, 6, { dot: 9, gap: 4 }),
      textX: 110, lines: ["2 rows of 6 chairs.", "Count by the row: 6, 12.",
        "2 x 6 = 12 chairs."] },
    mild: [
      { q: "2 rows of 6 chairs. How many?",
        draw: (d, x, y) => A.array(d, x, y + 2, 2, 6, { dot: 9, gap: 4 }) },
      { q: "10 cups on 2 tables, the same on each. How many on a table?",
        draw: (d, x, y) => plates(d, x, y, 2, 0, 16) },
      { q: "8 balloons. 3 pop. How many are left?",
        draw: (d, x, y) => dotsCrossed(d, x, y + 8, 8, 3) },
      { q: "3 pizzas, 4 slices each. How many slices?",
        draw: (d, x, y) => plates(d, x, y, 3, 4, 16) },
    ],
    ext: { blurb: "two steps with boxes and money",
      worked: ["20 children, 2 cupcakes each. Boxes hold 10.", "Step 1: 20 x 2 = 40.",
        "Step 2: 40 ÷ 10 = 4 boxes."],
      questions: ["30 children, 2 cupcakes each. Boxes hold 10. How many boxes?",
        "Spend exactly $20: hats cost $2, horns cost $5. Find 2 ways."] },
    key: { enabler: "(a) 12  (b) 5  (c) 5",
      core: "(d) 3 x 4 = 12 slices  (e) 20 - 6 = 14  (f) $10 ÷ $2 = 5 hats",
      extension: "(g) 60 cupcakes, 6 boxes  (h) any two of: 10 hats; 5 hats and 2 " +
        "horns; 4 horns",
      scaffold: "(a) 12  (b) 5  (c) 5  (d) 12 slices" },
    watchFor: "Halving instead of doubling (A in Hinge 2): two each means more " +
      "cupcakes than children. Taking 4 away for tables of 4 (A in Hinge 1): fill " +
      "the tables in 4s.",
  },
  {
    n: 4, label: "Session 4", topic: "Legs on the Farm", year: G2Y,
    callout: "Change one thing at a time to find every answer.",
    steps: ["First, count the legs of each animal.", "Next, change one thing at a time.",
      "Then, check every fact fits."],
    like: { draw: (d, x, y) => animals(d, x, y - 4, ["cow", "hen"]), textX: 100,
      lines: ["1 cow and 1 hen.", "Cow 4 legs, hen 2 legs.", "4 + 2 = 6 legs."] },
    mild: [
      { q: "3 hens. How many legs?",
        draw: (d, x, y) => animals(d, x, y, ["hen", "hen", "hen"]) },
      { q: "2 cows. How many legs?", draw: (d, x, y) => animals(d, x, y, ["cow", "cow"]) },
      { q: "4 hens. How many legs?",
        draw: (d, x, y) => animals(d, x, y, ["hen", "hen", "hen", "hen"]) },
      { q: "1 cow and 3 hens. How many legs?",
        draw: (d, x, y) => animals(d, x, y, ["cow", "hen", "hen", "hen"]) },
    ],
    ext: { blurb: "find the animals from the legs",
      worked: ["8 animals and 20 legs.", "0 cows: 16 legs. Each cow adds 2 more legs.",
        "2 cows and 6 hens: 8 + 12 = 20."],
      questions: ["10 animals and 24 legs. How many cows and hens?",
        "Spiders have 8 legs. 2 spiders and 3 hens: how many legs?"] },
    key: { enabler: "(a) 6  (b) 8  (c) 8",
      core: "(d) 4 + 6 = 10 legs  (e) 3 ways: 4 hens; 1 cow and 2 hens; 2 cows  (f) 5",
      extension: "(g) 2 cows and 8 hens (8 + 16 = 24)  (h) 16 + 6 = 22 legs",
      scaffold: "(a) 6  (b) 8  (c) 8  (d) 10 legs" },
    watchFor: "Counting animals, not legs (A in Hinge 1). Halving for cows (B in Hinge " +
      "2): cows have 4 legs - count by 4s. Stopping at one answer in (e): ask what " +
      "happens with one more cow.",
    template: { subtitle: "Core Template - the cows / hens / legs table for (e)",
      body: (d, y) => {
        y = workedBlock(d, y, 74, ["2 cows and 1 hen. How many legs?",
          "Cows: 2 x 4 = 8. Hen: 2.", "8 + 2 = 10 legs."]);
        y = legsTable(d, M, y, CW, "(e) 8 legs: find every way.", 8) + 12;
        y = legsTable(d, M, y, CW, "Try your own: legs = ____", null) + 6;
        return y;
      } },
  },
  {
    n: 5, label: "Session 5", topic: "Games Day", year: G2Y,
    callout: "The dice make rows and groups, not a sum.",
    steps: ["First, read the rolls.", "Next, draw the array or the groups.",
      "Then, count and write the fact."],
    like: { draw: (d, x, y) => squareGrid(d, x, y, 4, 3, 10, [3, 4]), textX: 60,
      lines: ["Roll 3 and 4: 3 rows of 4.", "Count by the row: 4, 8, 12.",
        "3 x 4 = 12 squares."] },
    mild: [
      { q: "2 rows of 3. How many?",
        draw: (d, x, y) => A.array(d, x, y + 2, 2, 3, { dot: 10, gap: 4 }) },
      { q: "3 groups of 2. How many?", draw: (d, x, y) => plates(d, x, y, 3, 2, 16) },
      { q: "5 + 5 = ?", draw: (d, x, y) => plates(d, x, y, 2, 5, 16) },
      { q: "Array Capture: roll 3 and 5. How many squares?",
        draw: (d, x, y) => squareGrid(d, x, y, 5, 3, 10) },
    ],
    ext: { blurb: "which rolls make it?",
      worked: ["Which dice make 8 squares?", "2 x 4 and 4 x 2.",
        "1 x 8 needs an 8 - no dice has 8."],
      questions: ["30 squares are left. Can a 6 x 5 array fit?",
        "Which two dice make 12 squares? Find them all."] },
    key: { enabler: "(a) 6  (b) 6  (c) 10",
      core: "(d) 3 x 5 = 15  (e) 6 x 2 = 12  (f) 4 x 3 = 12 beats 2 x 5 = 10",
      extension: "(g) yes: 6 x 5 = 30  (h) 2 and 6, 3 and 4 (in either order)",
      scaffold: "(a) 6  (b) 6  (c) 10  (d) 15" },
    watchFor: "Adding the dice (A in both hinges): the first roll is rows or groups, " +
      "the second is how many in each.",
    extra: [{ sheet: "boards", subtitle: "Game Boards - Array Capture and Groups Of",
      body: (d, y) => {
        L.bold(d, "Array Capture: roll 2 dice. Draw the array in your colour. Write " +
          "the fact inside.", M, y, CW, { size: 10 });
        y = squareGrid(d, M + 50, y + 18, 10, 10, 30) + 14;
        L.bold(d, "Groups Of: roll groups, roll how many in each. Draw it. Bigger " +
          "total wins.", M, y, CW, { size: 10 });
        const rows = [["Round", "Groups", "In each", "Total", "Won?"]];
        for (let i = 1; i <= 5; i++) rows.push([String(i), "", "", "", ""]);
        return table(d, M, y + 18, [70, 104, 104, 104, CW - 382], rows,
          { h: 22, size: 9 }) + 6;
      } }],
  },
];

// ===========================================================================
// GRADE 5/6 - Week 6 Fractions, Decimals and Percentages
// ===========================================================================

const G56Y = "Year 5/6 Numeracy";

function grid(d, x, y, size, t, h) {
  return P.hundredthsGrid(d, x, y, size, { tenths: t || 0, hundredths: h || 0 });
}

function threeNamesFrame(d, x, y, w, start) {
  const h = 74;
  L.rrect(d, x, y, w, h, 4, "#FFFFFF", C.CORE, 1.1);
  grid(d, x + 8, y + 7, 60);
  const bw = (w - 110) / 4;
  ["start", "out of 100", "decimal", "percent"].forEach((lbl, i) => {
    const bx = x + 80 + i * (bw + 8);
    L.bold(d, lbl, bx, y + 10, bw, { size: 8, color: C.CHALK_SOFT, align: "center" });
    L.rrect(d, bx, y + 24, bw, 34, 4, i === 0 ? "#FFF6DA" : "#FFFFFF", C.RULE, 1);
    if (i === 0 && start) L.bold(d, start, bx, y + 34, bw, { size: 12, align: "center" });
  });
  return y + h;
}

const G56 = [
  {
    n: 1, label: "Session 1", topic: "Fractions as Decimals", year: G56Y,
    callout: "Out of 10, 100 or 1000? Write it. If not, rename first.",
    steps: ["First, look at the denominator.", "Next, rename to 10, 100 or 1000.",
      "Then, write the decimal."],
    like: { draw: (d, x, y) => P.tenthsBar(d, x, y + 8, 130, 18, 6), textX: 145,
      lines: ["3/5: rename x 2 top and bottom.", "3/5 = 6/10", "6 tenths = 0.6"] },
    mild: [
      { q: "The bar shows 4/10. Write it as a decimal.",
        draw: (d, x, y) => P.tenthsBar(d, x, y + 4, 200, 16, 4) },
      { q: "8/10 as a decimal?", draw: (d, x, y) => P.tenthsBar(d, x, y + 4, 200, 16, 8) },
      { q: "0.6 as a fraction?", draw: (d, x, y) => P.tenthsBar(d, x, y + 4, 200, 16, 6) },
      { q: "23/100 as a decimal?",
        draw: (d, x, y) => { grid(d, x, y, 40, 2, 3);
          P.chart(d, x + 60, y + 2, ["O", ".", "t", "h"], { colW: 22, headH: 13, rowH: 18,
            size: 10 }); } },
    ],
    ext: { blurb: "rename, then write the decimal",
      worked: ["Write 9/20 as a decimal.", "x 5 top and bottom: 45/100.",
        "45/100 = 0.45"],
      questions: ["Write 7/20 as a decimal.",
        "Which is closer to 1: 0.9 or 9/100? Explain why."] },
    key: { enabler: "(a) 0.4  (b) 0.8  (c) 6/10",
      core: "(d) 7/10 = 0.7  (e) 2 7/100 = 2.07  (f) 1/4 = 25/100 = 0.25",
      extension: "(g) 7/20 = 35/100 = 0.35  (h) 0.9 - 9/100 is only 0.09",
      scaffold: "(a) 0.4  (b) 0.8  (c) 6/10  (d) 0.23" },
    watchFor: "7/100 written as 0.7 (A in Hinge 1): use the O . t h chart - 0 in the " +
      "tenths. 3/4 written as 0.34 (A in Hinge 2): rename to hundredths first.",
  },
  {
    n: 2, label: "Session 2", topic: "Percentages", year: G56Y,
    callout: "Percent means out of 100. Make it out of 100 first.",
    steps: ["First, make it out of 100.", "Next, write the decimal.",
      "Then, write the percent."],
    like: { draw: (d, x, y) => grid(d, x, y, 44, 6, 0), textX: 60,
      lines: ["3/5: x 20 top and bottom = 60/100.", "60/100 = 0.6",
        "= 60%"] },
    mild: [
      { q: "What percent is shaded?", draw: (d, x, y) => grid(d, x, y, 44, 5, 0) },
      { q: "0.5 = ?%", draw: (d, x, y) => grid(d, x, y, 44, 5, 0) },
      { q: "10/100 = ?%", draw: (d, x, y) => grid(d, x, y, 44, 1, 0) },
      { q: "1/4 = ?%  Shade it, then name it.",
        draw: (d, x, y) => { grid(d, x, y, 44);
          L.bold(d, "1/4 = ____/100 = ____%", x + 56, y + 14, 160, { size: 9.5 }); } },
    ],
    ext: { blurb: "percentages above 100%",
      worked: ["Write 1.25 as a percent.", "1 whole = 100%. 0.25 = 25%.",
        "1.25 = 125%"],
      questions: ["Write 150% as a decimal.",
        "Which is bigger: 0.4 or 38%? Prove it."] },
    key: { enabler: "(a) 50%  (b) 50%  (c) 10%",
      core: "(d) 1/4 = 25%  (e) 0.8 = 80%  (f) 17/20 = 85/100 = 85%",
      extension: "(g) 1.5  (h) 0.4 = 40%, and 40% > 38%",
      scaffold: "(a) 50%  (b) 50%  (c) 10%  (d) 25/100 = 25%" },
    watchFor: "7% written as 0.7 (A in Hinge 1). Using the numerator as the percent " +
      "(A in Hinge 2): 3/20 is not out of 100 - rename first.",
    template: { subtitle: "Core Template - the three-names frame for (d), (e), (f)",
      body: (d, y) => {
        y = workedBlock(d, y, 74, ["Write 3/5 as a percentage.",
          "x 20 top and bottom: 60/100.", "60/100 = 0.6 = 60%"]);
        [["(d)", "1/4"], ["(e)", "0.8"], ["(f)", "17/20"], ["", ""], ["", ""]]
          .forEach(([t, s]) => {
            if (t) L.bold(d, t, M, y + 30, 24, { size: 11, color: C.CORE });
            y = threeNamesFrame(d, M + 26, y, CW - 26, s) + 10;
          });
        return y;
      } },
  },
  {
    n: 3, label: "Session 3", topic: "Compare and Order", year: G56Y,
    callout: "Same name first. Then compare.",
    steps: ["First, give each the same name.", "Next, compare.",
      "Then, write the order with the original names."],
    like: { draw: (d, x, y) => {
      P.numberLine(d, x, y + 22, 200, 0.3, 0.5, 0.05,
        { labels: ["30%", "35%", "40%", "45%", "50%"], labelSize: 7 });
      P.linePointer(d, x, 200, y + 22, 0.3, 0.5, 0.40, "2/5");
      P.linePointer(d, x, 200, y + 22, 0.3, 0.5, 0.45, "0.45", BLUE);
    }, textX: 215, lines: ["2/5, 0.45, 42%: 40%, 45%, 42%.", "Smallest first:",
      "2/5, 42%, 0.45"] },
    mild: [
      { q: "Bigger: 0.3 or 0.7?",
        draw: (d, x, y) => { P.tenthsBar(d, x, y, 180, 12, 3);
          P.tenthsBar(d, x, y + 16, 180, 12, 7); } },
      { q: "Bigger: 1/2 or 0.4?",
        draw: (d, x, y) => { FR.fracBar(d, x, y, 180, 12, 2, 1);
          P.tenthsBar(d, x, y + 16, 180, 12, 4); } },
      { q: "Bigger: 50% or 0.6?",
        draw: (d, x, y) => { grid(d, x, y, 34, 5, 0); grid(d, x + 50, y, 34, 6, 0); } },
      { q: "Order from smallest: 0.6, 3/4, 65%",
        draw: (d, x, y) => L.bold(d, "Same name:  ____%   ____%   ____%", x, y + 8, 240,
          { size: 9.5 }) },
    ],
    ext: { blurb: "ordering with thousandths",
      worked: ["Order 5/8, 0.6, 63%.", "5/8 = 0.625 = 62.5%.",
        "0.6, 5/8, 63%"],
      questions: ["Order from smallest: 7/8, 0.85, 86%",
        "Find a number between 0.31 and 1/3."] },
    key: { enabler: "(a) 0.7  (b) 1/2  (c) 0.6",
      core: "(d) 0.6, 65%, 3/4 (60%, 65%, 75%)  (e) 0.48, 1/2, 52%  (f) 0.3 > 1/4",
      extension: "(g) 0.85, 86%, 7/8 (7/8 = 87.5%)  (h) e.g. 0.32 (1/3 = 0.333...)",
      scaffold: "(a) 0.7  (b) 1/2  (c) 0.6  (d) 60%, 75%, 65%: 0.6, 65%, 3/4" },
    watchFor: "More digits means bigger (D in Hinge 1): 0.7 = 0.70 > 0.69. Reading 0.4 " +
      "as 4% (D in Hinge 2): 0.4 is 40%.",
  },
  {
    n: 4, label: "Session 4", topic: "Percentage of an Amount", year: G56Y,
    callout: "Find 10% first. Build the rest from it.",
    steps: ["First, find 10% (or a half or a quarter).", "Next, build the percent.",
      "Then, take off any discount."],
    like: { draw: (d, x, y) => FR.fracBar(d, x, y + 8, 160, 18, 10, 3), textX: 175,
      lines: ["30% of 80: 10% = 8.", "30% = 3 x 8", "= 24"] },
    mild: [
      { q: "50% of 20 = ?", draw: (d, x, y) => FR.fracBar(d, x, y + 4, 200, 16, 2, 1) },
      { q: "10% of 40 = ?", draw: (d, x, y) => FR.fracBar(d, x, y + 4, 200, 16, 10, 1) },
      { q: "1/2 of 30 = ?", draw: (d, x, y) => FR.fracBar(d, x, y + 4, 200, 16, 2, 1) },
      { q: "10% of 90 = ?",
        draw: (d, x, y) => { FR.fracBar(d, x, y + 4, 200, 16, 10, 1);
          L.bold(d, "90 ÷ 10 = ____", x, y + 26, 150, { size: 9.5 }); } },
    ],
    ext: { blurb: "discounts in two steps",
      worked: ["$120 coat, 15% off.", "10% = $12, 5% = $6: $18 off.",
        "Pay $120 - $18 = $102"],
      questions: ["An $80 jacket is 15% off. What do you pay?",
        "Better deal on $50: 30% off or $12 off? Prove it."] },
    key: { enabler: "(a) 10  (b) 4  (c) 15",
      core: "(d) 9  (e) 12  (f) open - e.g. $60 with 20% off, $64 with 25% off, $96 " +
        "with 50% off (check: the discount comes off to leave $48)",
      extension: "(g) $12 off, pay $68  (h) 30% off: $15 is more than $12",
      scaffold: "(a) 10  (b) 4  (c) 15  (d) 9" },
    watchFor: "Multiplying by 10 for 10% (D in Hinge 1): a part must be smaller. " +
      "Taking the percent away (C in Hinge 2): 35% of 60 is 21, not 60 - 35.",
  },
  {
    n: 5, label: "Session 5", topic: "Sale Day", year: G56Y,
    callout: "Same kind of number, then choose and justify.",
    steps: ["First, give each price the same kind of number.",
      "Next, work out each discount.", "Then, choose and justify."],
    like: { draw: (d, x, y) => FR.fracBar(d, x, y + 8, 160, 18, 4, 1), textX: 175,
      lines: ["$60 with 25% off.", "A quarter: $15 off.", "Pay $45"] },
    mild: [
      { q: "50% of $30 = ?", draw: (d, x, y) => FR.fracBar(d, x, y + 4, 200, 16, 2, 1) },
      { q: "10% of $70 = ?", draw: (d, x, y) => FR.fracBar(d, x, y + 4, 200, 16, 10, 1) },
      { q: "1/2 as a percent?", draw: (d, x, y) => grid(d, x, y, 40, 5, 0) },
      { q: "$90 coat: 1/3 off or 30% off. Which saves more?",
        draw: (d, x, y) => { FR.fracBar(d, x, y, 200, 12, 3, 1);
          FR.fracBar(d, x, y + 16, 200, 12, 10, 3); } },
    ],
    ext: { blurb: "up and down by a percent",
      worked: ["$200 rises 20%, then drops 20%.", "Up: $240. Down: 20% of $240 = $48.",
        "$192 - not back to $200."],
      questions: ["A price rises 10%, then drops 10%. Is it back to the start? Try $100.",
        "Plan 3 sale items for under $150. Justify your choice."] },
    key: { enabler: "(a) $15  (b) $7  (c) 50%",
      core: "(d) open - sale prices $60, $27, $80, $45; any two under $100, e.g. book " +
        "+ game = $72  (e) 1/3 off saves $30; 30% off saves $27  (f) 1/3, 34%, 0.35",
      extension: "(g) no: $100 -> $110 -> $99  (h) open - check the total and the reason",
      scaffold: "(a) $15  (b) $7  (c) 50%  (d) 1/3 off ($30 vs $27)" },
    watchFor: "0.3 read as 3% (A in Hinge 1). Taking the percent away as dollars (B in " +
      "Hinge 2): 15% of $40 is $6.",
    template: { subtitle: "Core Template - the price / discount / pay table",
      body: (d, y) => {
        y = workedBlock(d, y, 74, ["$60 with 25% off. What do you pay?",
          "25% = a quarter: $60 ÷ 4 = $15 off.", "Pay $60 - $15 = $45"]);
        L.bold(d, "Sale tags: Headphones $80, 25% off.  Book $30, 10% off.  Sneakers " +
          "$120, 1/3 off.  Game $60, $15 off.", M, y, CW, { size: 9.5 });
        y += 30;
        const rows = [["Item", "Price", "Discount", "Working", "I pay"]];
        ["Headphones", "Book", "Sneakers", "Game", "", ""].forEach((it) =>
          rows.push([it, "", "", "", ""]));
        y = table(d, M, y, [90, 60, 70, CW - 300, 80], rows, { h: 34, size: 9 }) + 12;
        L.bold(d, "My choice and why:", M, y, 140, { size: 10 });
        return L.writingLines(d, M, y + 4, CW, 4, 22);
      } },
  },
  {
    n: 5, label: "Session 5 Games Day", topic: "Games Day", year: G56Y,
    callout: "Give every card the same name. Prove it.",
    steps: ["First, give every card the same name.", "Next, compare or calculate.",
      "Then, prove it."],
    like: { draw: (d, x, y) => grid(d, x, y, 44, 6, 0), textX: 60,
      lines: ["Cards 3/5 and 60%: a match?", "3/5 = 6/10 = 60/100 = 60%.",
        "Yes - a match."] },
    mild: [
      { q: "Do 1/2 and 50% match?", draw: (d, x, y) => grid(d, x, y, 40, 5, 0) },
      { q: "0.5 = ?%", draw: (d, x, y) => grid(d, x, y, 40, 5, 0) },
      { q: "1/10 = ?%", draw: (d, x, y) => grid(d, x, y, 40, 1, 0) },
      { q: "Do 0.7 and 70% match? Prove it.", draw: (d, x, y) => grid(d, x, y, 40, 7, 0) },
    ],
    ext: { blurb: "make your own cards",
      worked: ["Make a card to match 5/8.", "5/8 = 625/1000 = 0.625.",
        "= 62.5%"],
      questions: ["Discount Dash on $80: which roll beats paying $45?",
        "Make an FDP card to match 3/8."] },
    key: { enabler: "(a) yes  (b) 50%  (c) 10%",
      core: "(d) yes: 0.7 = 70%  (e) 0.3, 1/3, 35%  (f) $20 off, pay $60",
      extension: "(g) roll 4 (50%): pay $40  (h) 37.5% or 0.375",
      scaffold: "(a) yes  (b) 50%  (c) 10%  (d) yes" },
    watchFor: "Copying digits for 1/4 (A or D in Hinge 1). Giving the discount ($15) " +
      "instead of the price paid ($45) in Hinge 2.",
    extra: [{ sheet: "cards", subtitle: "Game Cards - cut out one set per group",
      body: (d, y) => {
        const sets = [["1/2", "0.5", "50%"], ["1/4", "0.25", "25%"], ["3/4", "0.75", "75%"],
          ["1/5", "0.2", "20%"], ["2/5", "0.4", "40%"], ["1/10", "0.1", "10%"],
          ["3/10", "0.3", "30%"], ["7/10", "0.7", "70%"]];
        const cards = [].concat(...sets);
        const cw = (CW - 3 * 8) / 4;
        const ch = 64;
        cards.forEach((t, i) => {
          const cx = M + (i % 4) * (cw + 8);
          const cy = y + Math.floor(i / 4) * (ch + 8);
          d.save().roundedRect(cx, cy, cw, ch, 6).dash(3, { space: 2 })
            .strokeColor(C.RULE).lineWidth(0.8).stroke().undash().restore();
          L.bold(d, t, cx, cy + ch / 2 - 11, cw, { size: 22, align: "center" });
        });
        y += 6 * (ch + 8) + 4;
        L.bold(d, "Discount Dash (same as the slides): 1 = 10% off, 2 = 20%, 3 = 25%, " +
          "4 = 50%, 5 = 5%, 6 = no discount. Prices: $40, $60, $80, $120.", M, y, CW,
          { size: 9.5 });
        return y + 28;
      } }],
  },
];

// ===========================================================================
// GRADE 3/4 - Session 5 Option 2 Games Day (Chance and Data)
// ===========================================================================

const G34Y = "Year 3/4 Numeracy";

const G34 = [
  {
    n: 5, label: "Session 5 Games Day", topic: "Games Day", year: G34Y,
    callout: "Count first. Compare with half. Give a reason.",
    core: true,
    steps: ["First, count what you have.", "Next, compare with half or read the scale.",
      "Then, answer with a reason."],
    like: { draw: (d, x, y) => bag(d, x, y - 2, 56, 44, [["yellow", 2], ["red", 8]]),
      textX: 70, lines: ["Bag: 2 yellow, 8 red. Pick yellow?", "2 of 10 is less than half.",
        "Unlikely. Keep it: 1 of 9 left."] },
    cellH: 98,
    mild: [
      { q: "Graph Builder: which two rolls tie for most?",
        draw: (d, x, y) => table(d, x, y, [40, 26, 26, 26, 26, 26, 26],
          [["Roll", "1", "2", "3", "4", "5", "6"], ["Count", "3", "5", "2", "5", "1", "4"]],
          { h: 15 }) },
      { q: "How many times was 2 rolled?",
        draw: (d, x, y) => table(d, x, y, [40, 26, 26, 26, 26, 26, 26],
          [["Roll", "1", "2", "3", "4", "5", "6"], ["Count", "3", "5", "2", "5", "1", "4"]],
          { h: 15 }) },
      { q: "How many rolls in all? (Add the counts.)",
        draw: (d, x, y) => L.bold(d, "3 + 5 + 2 + 5 + 1 + 4 = ____", x, y + 8, 220,
          { size: 9.5 }) },
      { q: "Lucky Dip: 6 yellow, 4 red. Pick yellow. Which word scores?",
        draw: (d, x, y) => { bag(d, x, y - 4, 40, 30, [["yellow", 6], ["red", 4]]);
          D.chips(d, x + 52, y + 2, ["unlikely", "likely"], { w: 54, h: 14, gap: 4,
            vertical: false }); } },
    ],
    ext: { blurb: "outcomes of two dice",
      worked: ["Roll 2 dice and add. Ways to make 4?", "1+3, 2+2, 3+1: 3 ways of 36.",
        "So a total of 4 is unlikely."],
      questions: ["Roll 2 dice and add. Is 7 as likely as 2? Prove it.",
        "Graph Builder: 10 sixes in 60 rolls. Estimate the sixes in 300 rolls."] },
    key: { enabler: "(a) 2 and 4 (5 times each)  (b) 5  (c) 20 rolls",
      core: "(d) likely: 6 of 10  (e) dependent: 3 red of 9  (f) open - any spinner " +
        "where red and blue have the same space, e.g. 2 red, 2 blue",
      extension: "(g) no: 7 has 6 ways, 2 has 1 way (of 36)  (h) about 50",
      scaffold: "(a) 2 and 4  (b) 5  (c) 20  (d) likely" },
    watchFor: "Counting one colour only (C in Hinge 1): compare with ALL the counters. " +
      "Reading the gridline below or above (A or D in Hinge 2): the scale goes up in 2s.",
    coreSheet: { subtitle: "Core Worksheet - the Core questions and the game boards",
      body: (d, y) => {
        y = workedBlock(d, y, 66, ["Bag: 2 yellow, 8 red. Pick yellow?",
          "2 of 10 is less than half.", "Say: unlikely. Keep it: 1 of 9 left."]);
        const q = (t, s, yy) => { L.bold(d, t, M, yy, 24, { size: 11, color: C.CORE });
          return A.qText(d, s, M + 26, yy, CW - 26, { size: 10.5 }) + 4; };
        y = q("(d)", "Lucky Dip: 6 yellow, 4 red. Pick yellow. Which word scores?", y);
        bag(d, M + 26, y, 60, 46, [["yellow", 6], ["red", 4]]);
        D.chanceLine(d, M + 120, y + 18, 280, { chipW: 58, size: 7 });
        L.bold(d, "Word:", M + 420, y + 12, 40, { size: 9.5 });
        L.rule(d, M + 455, y + 22, CW - 455, C.RULE);
        y += 56;
        y = q("(e)", "Same bag as (d). You pick 1 red and keep it. Now how many red, " +
          "of how many?", y);
        L.bold(d, "____ red of ____ counters.   Independent or dependent? __________",
          M + 26, y + 2, CW - 26, { size: 10 });
        y += 24;
        y = q("(f)", "Design a fair red and blue spinner. Draw it.", y);
        d.save().circle(M + 70, y + 32, 30).strokeColor(C.CHALK).lineWidth(1).stroke()
          .restore();
        L.bold(d, "Why is it fair?", M + 120, y + 10, 120, { size: 9.5 });
        L.writingLines(d, M + 120, y + 14, CW - 130, 2, 20);
        y += 72;
        L.bold(d, "Graph Builder board: roll, colour one square above the number.",
          M, y, CW, { size: 10 });
        y += 16;
        const cell = 15;
        for (let c = 0; c < 6; c++) {
          squareGrid(d, M + 40 + c * 70, y, 1, 8, cell);
          L.bold(d, String(c + 1), M + 40 + c * 70 - 10, y + 8 * cell + 3, 35,
            { size: 10, align: "center" });
        }
        y += 8 * cell + 20;
        L.bold(d, "Lucky Dip record", M, y, CW, { size: 10 });
        const rows = [["Turn", "My chance word", "I picked", "Bag now", "Point?"]];
        for (let i = 1; i <= 3; i++) rows.push([String(i), "", "", "", ""]);
        return table(d, M, y + 14, [50, 150, 100, 120, CW - 420], rows,
          { h: 18, size: 9 }) + 4;
      } },
  },
];

// ===========================================================================
// GRADE 1 (Discovery 1) - Week 9 The Four Operations
// ===========================================================================

const G1Y = "Year 1 Numeracy";

/** A number track from lo to hi in boxes; `ring` is circled green. */
function numberTrack(d, x, y, lo, hi, cell, ring) {
  const c = cell || 16;
  for (let n = lo; n <= hi; n++) {
    const cx = x + (n - lo) * c;
    d.save().rect(cx, y, c, c).fillColor("#FFFFFF").strokeColor(C.CHALK)
      .lineWidth(0.7).fillAndStroke().restore();
    L.bold(d, String(n), cx, y + c / 2 - c * 0.27, c, { size: c * 0.45,
      align: "center", nowrap: true });
    if (n === ring) {
      d.save().circle(cx + c / 2, y + c / 2, c * 0.62).strokeColor(C.ANSWER)
        .lineWidth(1.4).stroke().restore();
    }
  }
  return y + c;
}

/** Playing cards, side by side. */
function cards(d, x, y, values) {
  values.forEach((v, i) => {
    L.rrect(d, x + i * 30, y, 26, 34, 3, "#FFFFFF", C.CHALK, 0.9);
    L.bold(d, String(v), x + i * 30, y + 10, 26, { size: 12, align: "center",
      color: C.RED });
  });
  return y + 34;
}

const G1 = [
  {
    n: 1, label: "Session 1", topic: "Count On", year: G1Y,
    callout: "Start at the bigger number. The first count is the next number.",
    steps: ["First, find the bigger number.", "Next, count on.",
      "Then, write the number sentence."],
    like: { draw: (d, x, y) => numberTrack(d, x, y + 8, 6, 15, 14, 8), textX: 150,
      lines: ["8 + 7: start at 8.", "Count on 7: 9, 10 ... 15.", "8 + 7 = 15"] },
    mild: [
      { q: "9 + 3 = ?", draw: (d, x, y) => numberTrack(d, x, y, 8, 14, 15, 9) },
      { q: "14 + 4 = ?", draw: (d, x, y) => numberTrack(d, x, y, 13, 19, 15, 14) },
      { q: "5 + 8 = ?  Start at the bigger number.",
        draw: (d, x, y) => numberTrack(d, x, y, 7, 14, 15) },
      { q: "8 + 13 = ?", draw: (d, x, y) => numberTrack(d, x, y, 12, 22, 14) },
    ],
    ext: { blurb: "past 30 and missing numbers",
      worked: ["? + 5 = 22", "Count back 5 from 22: 17.", "Check: 17 + 5 = 22."],
      questions: ["27 + 6 = ?  Count on past 30.",
        "? + 6 = 25. Find the missing number."] },
    key: { enabler: "(a) 9 + 3 = 12  (b) 14 + 4 = 18  (c) 5 + 8 = 13",
      core: "(d) 8 + 13 = 21  (e) 5 + 18 = 23  (f) 15 + 9 = 24 ducks",
      extension: "(g) 27 + 6 = 33  (h) 19 (19 + 6 = 25)",
      scaffold: "(a) 12  (b) 18  (c) 13  (d) 21" },
    watchFor: "Saying the start number as the first count (A in CFU 1): finger stays " +
      "on the start number, the first count is the next number. Starting at the " +
      "smaller number: circle the bigger one first.",
    template: { subtitle: "Core Template - a 0 to 30 number track for each Core question",
      body: (d, y) => {
        y = workedBlock(d, y, 66, ["6 + 17: start at 17.", "Count on 6: 18, 19, 20, " +
          "21, 22, 23.", "6 + 17 = 23"]);
        ["(d)  8 + 13", "(e)  5 + 18", "(f)  15 + 9"].forEach((t) => {
          L.bold(d, t, M, y, 120, { size: 11 });
          y = numberTrack(d, M, y + 16, 0, 30, 16.5) + 8;
          P.answerRule(d, M, y, CW - 40, "Number sentence:", { labelW: 96, size: 9 });
          y += 30;
        });
        return y;
      } },
  },
  {
    n: 2, label: "Session 2", topic: "Count Back", year: G1Y,
    callout: "Start at the first number. The first count back is the number before.",
    steps: ["First, start at the first number.", "Next, count back.",
      "Then, write where you land."],
    like: { draw: (d, x, y) => numberTrack(d, x, y + 8, 12, 18, 16, 17), textX: 130,
      lines: ["17 - 3: start at 17.", "Count back 3: 16, 15, 14.", "17 - 3 = 14"] },
    mild: [
      { q: "10 - 3 = ?", draw: (d, x, y) => dotsCrossed(d, x, y + 6, 10, 3) },
      { q: "15 - 4 = ?", draw: (d, x, y) => numberTrack(d, x, y, 10, 16, 15, 15) },
      { q: "12 - 5 = ?", draw: (d, x, y) => dotsCrossed(d, x, y + 6, 12, 5) },
      { q: "23 - 5 = ?", draw: (d, x, y) => numberTrack(d, x, y, 16, 24, 15, 23) },
    ],
    ext: { blurb: "past 30 and missing numbers",
      worked: ["? - 4 = 16", "Count on 4 from 16: 20.", "Check: 20 - 4 = 16."],
      questions: ["30 - 9 = ?", "? - 6 = 19. Find the missing number."] },
    key: { enabler: "(a) 10 - 3 = 7  (b) 15 - 4 = 11  (c) 12 - 5 = 7",
      core: "(d) 23 - 5 = 18  (e) 21 - 4 = 17  (f) 26 - 8 = 18 birds",
      extension: "(g) 30 - 9 = 21  (h) 25 (25 - 6 = 19)",
      scaffold: "(a) 7  (b) 11  (c) 7  (d) 18" },
    watchFor: "Saying the start number as the first count back (B in CFU 1): the " +
      "first count back is the number before. Dropping a ten past 20 (20, 10): say " +
      "twenty, nineteen together.",
  },
  {
    n: 3, label: "Session 3", topic: "Equal Groups", year: G1Y,
    callout: "Check the groups are equal. Skip count by the size of one group.",
    steps: ["First, draw the groups.", "Next, check they are equal.",
      "Then, skip count."],
    like: { draw: (d, x, y) => plates(d, x, y, 5, 2, 13), textX: 150,
      lines: ["5 groups of 2. All the same.", "Skip count: 2, 4, 6, 8, 10.",
        "5 groups of 2 is 10"] },
    mild: [
      { q: "2 groups of 3 = ?", draw: (d, x, y) => plates(d, x, y, 2, 3, 16) },
      { q: "4 groups of 2 = ?", draw: (d, x, y) => plates(d, x, y, 4, 2, 14) },
      { q: "3 groups of 5 = ?", draw: (d, x, y) => plates(d, x, y, 3, 5, 16) },
      { q: "7 groups of 2 = ?", draw: (d, x, y) => plates(d, x, y, 7, 2, 11) },
    ],
    ext: { blurb: "same total, different groups",
      worked: ["5 groups of 10 = 50.", "Groups of 5 to make 50: 5, 10 ... 50.",
        "10 groups of 5 = 50 too."],
      questions: ["12 groups of 2 = ?",
        "5 groups of 10 is the same as how many groups of 5?"] },
    key: { enabler: "(a) 6  (b) 8  (c) 15",
      core: "(d) 7 groups of 2 = 14  (e) 4 groups of 5 = 20  (f) 9 cars, 2 in each = " +
        "18 people",
      extension: "(g) 24  (h) 10 groups of 5",
      scaffold: "(a) 6  (b) 8  (c) 15  (d) 14" },
    watchFor: "Nearly equal is not equal (A in CFU 1): count each group first. " +
      "Skip counting by the number of groups (3, 6, 9 for 3 groups of 10): point " +
      "to one group, how many in it?",
  },
  {
    n: 4, label: "Session 4", topic: "Share Equally", year: G1Y,
    callout: "Deal one at a time. Check every plate. One plate tells you how many each.",
    steps: ["First, draw the plates.", "Next, deal one at a time.",
      "Then, check and write each share."],
    like: { draw: (d, x, y) => plates(d, x, y, 4, 3, 14), textX: 140,
      lines: ["Share 12 between 4.", "Deal one at a time: 3, 3, 3, 3.", "3 each"] },
    mild: [
      { q: "6 shared between 2", draw: (d, x, y) => plates(d, x, y, 2, 0, 18) },
      { q: "10 shared between 2", draw: (d, x, y) => plates(d, x, y, 2, 0, 18) },
      { q: "8 shared between 4", draw: (d, x, y) => plates(d, x, y, 4, 0, 15) },
      { q: "15 shared between 5", draw: (d, x, y) => plates(d, x, y, 5, 0, 13) },
    ],
    ext: { blurb: "more friends, fewer each",
      worked: ["12 shared between 2 is 6 each.", "2 more friends: 12 between 4.",
        "3 each. More friends, fewer each."],
      questions: ["12 cookies, 2 friends. 2 more friends come. How many each now?",
        "? shared between 3 is 6 each. What is the total?"] },
    key: { enabler: "(a) 3 each  (b) 5 each  (c) 2 each",
      core: "(d) 3 each  (e) 6 each  (f) 5 each",
      extension: "(g) 3 each  (h) 18 (6 + 6 + 6)",
      scaffold: "(a) 3 each  (b) 5 each  (c) 2 each  (d) 3 each" },
    watchFor: "Writing the number of plates as the answer (D in CFU 2): point to " +
      "ONE plate and count it. Handfuls instead of one at a time: deal again.",
    template: { subtitle: "Core Template - the sharing mat: deal onto the plates",
      body: (d, y) => {
        y = workedBlock(d, y, 66, ["Share 12 between 4.", "Deal one at a time.",
          "3 each"], (dd, x, iy) => plates(dd, x, iy, 4, 3, 14));
        [["(d)  15 shared between 5", 5], ["(e)  18 shared between 3", 3],
          ["(f)  20 cookies, 4 friends", 4]].forEach(([t, n]) => {
          L.bold(d, t, M, y, 260, { size: 11 });
          y = plates(d, M + 10, y + 16, n, 0, 34) + 8;
          P.answerRule(d, M, y, CW - 40, "Each gets:", { labelW: 60, size: 9 });
          y += 28;
        });
        return y;
      } },
  },
  {
    n: 5, label: "Session 5", topic: "Games Day", year: G1Y,
    callout: "Add both cards first. Then compare the totals.",
    steps: ["First, turn over the cards.", "Next, add them.",
      "Then, compare and write who wins."],
    like: { draw: (d, x, y) => cards(d, x, y + 4, [9, 7]), textX: 80,
      lines: ["Me: 9 + 7 = 16.", "Partner: 8 + 6 = 14.", "16 wins - I keep the cards."] },
    mild: [
      { q: "5 + 4 = ?", draw: (d, x, y) => cards(d, x, y, [5, 4]) },
      { q: "Who wins: 6 + 3 or 7 + 1?", draw: (d, x, y) => cards(d, x, y, [6, 3]) },
      { q: "2 + 8 = ?", draw: (d, x, y) => cards(d, x, y, [2, 8]) },
      { q: "9 + 8 = ?", draw: (d, x, y) => cards(d, x, y, [9, 8]) },
    ],
    ext: { blurb: "three cards and making 20",
      worked: ["3 cards: 6, 5 and 9.", "6 + 9 = 15, then 15 + 5 = 20.",
        "Total: 20"],
      questions: ["3 cards: 8, 7 and 5. What is the total?",
        "Make 20 with 2 cards. Find 3 ways."] },
    key: { enabler: "(a) 9  (b) 6 + 3 = 9 beats 7 + 1 = 8  (c) 10",
      core: "(d) 17  (e) 12 + 7 = 19 beats 9 + 9 = 18  (f) join: 15 + 6 = 21 birds",
      extension: "(g) 20  (h) any 3, e.g. 10 + 10, 12 + 8, 13 + 7 (cards to 13)",
      scaffold: "(a) 9  (b) 6 + 3  (c) 10  (d) 17" },
    watchFor: "The biggest card wins (B in CFU 2): add both cards, then compare. " +
      "Joining when some go away (B in CFU 1): act the story out.",
    extra: [{ sheet: "boards", subtitle: "Game Boards - Biggest Total Wins record sheet",
      body: (d, y) => {
        L.bold(d, "Turn over 2 cards each. Add them. Bigger total keeps the cards. " +
          "Ace is 1. Picture cards out.", M, y, CW, { size: 10 });
        const rows = [["Round", "My cards", "My total", "Partner's total", "Who won?"]];
        for (let i = 1; i <= 12; i++) rows.push([String(i), "", "", "", ""]);
        y = table(d, M, y + 18, [60, 120, 100, 120, CW - 400], rows,
          { h: 30, size: 10 }) + 14;
        L.bold(d, "Which Way Is It?  1 join   2 take away   3 equal groups   4 share",
          M, y, CW, { size: 11 });
        return y + 20;
      } }],
  },
];

// ===========================================================================
// Build
// ===========================================================================

const GRADES = { 1: G1, 2: G2, 56: G56, 34: G34 };
// Years 1-2 work in scrapbooks from the main lesson (fluency is on whiteboards).
[...G1, ...G2].forEach((S) => { S.book = "scrapbook"; });

function twoUp(sheet, S, half) {
  return (d) => {
    let last = 0;
    HALF_TOPS.forEach((top) => { last = half(d, S, top); });
    L.cutLine(d, CUT_Y);
    pageBottom(d, S, sheet);
    guard(last, BOTTOM, S.label + " " + sheet);
  };
}

function jobsFor(list) {
  const jobs = [];
  list.forEach((S) => {
    jobs.push([S.label + " Enabling Scaffold.pdf", twoUp("mild", S, scaffoldHalf)]);
    if (S.template) {
      jobs.push([S.label + " Core Template.pdf", (d) => fullSheet(d, S, "template",
        S.template.subtitle, "core", S.template.body)]);
    }
    if (S.coreSheet) {
      jobs.push([S.label + " Core Worksheet.pdf", (d) => fullSheet(d, S, "core",
        S.coreSheet.subtitle, "core", S.coreSheet.body)]);
    }
    (S.extra || []).forEach((x) => {
      jobs.push([S.label + " " + SHEET_LABEL[x.sheet] + ".pdf", (d) =>
        fullSheet(d, S, x.sheet, x.subtitle, "core", x.body)]);
    });
    jobs.push([S.label + " Extension.pdf", twoUp("spicy", S, extensionHalf)]);
    jobs.push([S.label + " Answer Key.pdf", (d) => answerKey(d, S)]);
  });
  return jobs;
}

(async () => {
  const keys = process.argv.slice(2).length ? process.argv.slice(2) : ["1", "2", "34", "56"];
  let count = 0;
  for (const key of keys) {
    const out = path.join(__dirname, "..", "output", "_dce_pdf", key);
    for (const [name, fn] of jobsFor(GRADES[key])) {
      const doc = L.newDoc(name.replace(".pdf", ""));
      fn(doc);
      const pages = doc.bufferedPageRange().count;
      if (pages !== 1) warnings.push("PAGE COUNT in " + key + "/" + name + " -> " + pages);
      await L.writeDoc(doc, path.join(out, name));
      console.log("  " + key + "/" + name);
      count += 1;
    }
  }
  if (warnings.length) {
    console.log("\nLAYOUT WARNINGS:");
    warnings.forEach((w) => console.log("  " + w));
    process.exitCode = 1;
  } else {
    console.log("\n" + count + " PDFs written.");
  }
})();
