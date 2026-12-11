/**
 * Term 4 Week 3 - Number: Algebra (Year 3/4) - CATCH companion resources, the
 * "b" build (see build_catch_algebra_b_unit.py).
 *
 * Source deck: output/CATCH_Term4_Week3_Number_Algebra_B/
 *              "Sessions 1-4, Week 3 - Number_ Algebra (B).pptx"
 *
 * Four sheets per session, each lifted from that session's two Your Turn
 * slides:
 *
 *   Session N ... Practice        Core   Part 1 and both Core parts exactly as
 *                                        on the slide, with the models drawn
 *                                        and room to work, then a "More" part
 *                                        the slide has no room for (optional -
 *                                        the slides work without it)
 *   Session N Enabling Scaffold   Mild   Level 2 (VC2M2A01-A04), models
 *                                        pre-drawn, two-up
 *   Session N Extension           Spicy  Level 5 (VC2M5A01/A02), the slide's
 *                                        extension plus one more problem,
 *                                        working in the grid book, two-up
 *   Session N Answer Key          teacher, all three tiers plus Watch for
 *
 * Usage:  node builds/build_catch_algebra_b_resources.js
 */

const path = require("path");
const L = require("./_algb_ws_lib.js");
const V = require("./_algb_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";

const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Term4_Week3_Number_Algebra_B", "Resources");

// Must match PRACTICE_NAME in builds/_algb_common.py - the deck's Explore
// slide hyperlinks to these filenames.
const PRACTICE_NAME = {
  1: "Session 1 Undoing Add and Subtract Practice",
  2: "Session 2 Undoing Times and Divide Practice",
  3: "Session 3 The Equals Sign Means the Same As Practice",
  4: "Session 4 Review and Apply Practice",
};

const X = "×";
const D = "÷";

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
  if (y > CALLOUT_Y - 6) {
    warnings.push("CALLOUT CLASH " + label + " -> content ends y=" + y.toFixed(1));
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
  if (tier !== "key") y = L.nameDate(doc, M, y, CW);
  return y + 6;
}

function pageBottom(doc, S, tier) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " +
    SHEET_LABEL[tier] + "  |  " + YEAR + "  |  CATCH");
}

function halfTop(doc, S, subtitle, top, tier) {
  let y = L.header(doc, {
    title: "Session " + S.n + "   |   " + S.topic,
    subtitle: subtitle, tier: tier, compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  return y + 16;
}

function modelBox(doc, x, y, w, h, draw) {
  L.rrect(doc, x, y, w, h, 4, V.PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", x + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  draw(doc, x + 8, y + 17, w - 16, h - 22);
  return y + h;
}

function tipsBox(doc, x, y, w, h, title, draw) {
  L.rrect(doc, x, y, w, h, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, title, x + 8, y + 5, w - 16, { size: 9, color: C.BLUE });
  draw(doc, x + 8, y + 19, w - 16, h - 24);
  return y + h;
}

function tag(doc, t, x, y) {
  L.bold(doc, t, x, y, 22, { size: 10, nowrap: true });
}

/** A labelled question whose prompt is plain words, with an answer rule. */
function qSlot(doc, t, prompt, x, y, w, o) {
  const opt = o || {};
  tag(doc, t, x, y);
  const h = L.measure(doc, prompt, w - 24, { size: 9.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 24, y, w - 24, { size: 9.5 });
  const ay = y + h + 4;
  V.answerRule(doc, x + 24, ay, opt.slotW || Math.min(w - 24, 220),
    opt.label || "Answer:", { labelW: opt.labelW || 46, size: 8.5 });
  return ay + 19;
}

/** A question that is a number sentence with an unknown square in it. */
function qEq(doc, t, tokens, x, y, o) {
  const opt = o || {};
  tag(doc, t, x, y + 3);
  const r = V.eq(doc, x + 24, y, tokens, { size: opt.size || 13,
    boxW: opt.boxW || 26, h: opt.h || 20, fill: opt.fill });
  return r;
}

/** A number sentence followed by words on the same line, then an answer rule. */
function qEqSlot(doc, t, tokens, words, x, y, w, o) {
  const opt = o || {};
  const r = qEq(doc, t, tokens, x, y, { size: 11.5, boxW: 22, h: 17 });
  L.bold(doc, words, r.right + 6, y + 3, x + w - r.right - 6, { size: 9.5 });
  V.answerRule(doc, x + 24, y + 22, opt.slotW || Math.min(w - 24, 220),
    opt.label || "Answer:", { labelW: 46, size: 8.5 });
  return y + 41;
}

/** Practice sheets hand any spare height back as working room. */
function fillWorking(doc, y, label) {
  const h = CALLOUT_Y - 10 - y;
  if (h < 50) return y;
  L.workingBox(doc, M, y, CW, h, label || "Working space - show how you know");
  return y + h;
}

function tierBlock(doc, y, title, color, lines) {
  y = L.section(doc, title, M, y, CW, color);
  lines.forEach((line) => {
    const h = L.measure(doc, line, CW - 14, { size: 9.5 });
    L.txt(doc, line, M + 12, y, CW - 14, { size: 9.5 });
    y += h + 4;
  });
  return y + 8;
}

function answerKey(doc, S) {
  let y = pageTop(doc, S, "key", "Answers for the Mild, Core and Spicy sets");
  y = tierBlock(doc, y, "Mild - Enabling Scaffold  (Level 2)", C.MILD,
    S.mildAnswers);
  y = tierBlock(doc, y, "Core - Practice sheet and Your Turn slide 1  " +
    "(Levels 3 and 4)", C.CORE, S.coreAnswers);
  y = tierBlock(doc, y, "Spicy - Extension and Your Turn slide 2  (Level 5)",
    C.SPICY, S.spicyAnswers);

  const wfH = L.measure(doc, S.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24, { size: 10, color: C.SPICY });
  L.txt(doc, S.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;

  L.callout(doc, S.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S, "key");
  guardCallout(y, "S" + S.n + " answer key");
}

function twoUp(doc, S, half, tier) {
  HALF_TOPS.forEach((top) => half(doc, top));
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, S, tier);
}

// ===========================================================================
// Session 1 : Addition and Subtraction Undo Each Other
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Undoing Add and Subtract",
  steps: ["First: find the whole.", "Next: count on to undo.",
    "Then: check by adding."],
  callout: "Take-aways start at the whole.",
  mildAnswers: [
    "(a) 14 - 8 = 6   (b) 16 - 9 = 7   (c) 7 + 5 = 12, because 12 - 5 = 7",
    "Cubes: 13 - 6 = 7 and 13 - 7 = 6.",
  ],
  coreAnswers: [
    "Part 1: (a) 6  (b) 7  (c) 7",
    "Part 2: (d) 27 + 9 = 36, 9 + 27 = 36, 36 - 9 = 27, 36 - 27 = 9.  " +
      "(e) 45 + 18 = 63, 18 + 45 = 63, 63 - 18 = 45, 63 - 45 = 18.  " +
      "(f) whole 70: 26 + 44 = 70, 44 + 26 = 70, 70 - 26 = 44, 70 - 44 = 26.",
    "Part 3: (g) 27  (h) 35  (i) 63",
    "More: 1. 38   2. 82   3. 58 + 25 = 83, 25 + 58 = 83, 83 - 25 = 58, " +
      "83 - 58 = 25.",
  ],
  spicyAnswers: [
    "(j) 26: 50 + 12 = 62, then 62 - 36 = 26.",
    "(k) $533: box - 375 = 158, so 158 + 375 = 533.",
    "(l) 9: 36 " + D + " 4 = 9, because divide undoes multiply.",
    "(m) 12: 31 - 7 = 24, then half of 24 is 12.",
  ],
  watchFor: "Students who answer (i) box - 24 = 39 with 15. They have taken " +
    "24 from 39 because they see a take-away sign. The box is the start, so " +
    "it is the whole: add 24 back on to 39 to get 63.",
};

S1.practice = function (doc) {
  let y = pageTop(doc, S1, "core",
    "Your Turn (Core) - fact families and missing numbers");
  y = V.stepsStrip(doc, M, y, CW, S1.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 98, (d, ix, iy, iw) => {
    V.ppwBar(d, ix + 2, iy + 4, 150, 24, 16, 8, { h: 20 });
    ["16 + 8 = 24", "8 + 16 = 24", "24 - 8 = 16", "24 - 16 = 8"].forEach(
      (f, i) => L.bold(d, f, ix + 166, iy + 2 + i * 15, 100,
        { size: 10, color: i < 2 ? C.CHALK : C.BLUE }));
    L.txt(d, "One bar, four facts.", ix + 2, iy + 54, 150, { size: 8.5 });
    V.eq(d, ix + 290, iy, ["27", "+", null, "=", "63"],
      { size: 13, boxW: 28, h: 20, fill: { 0: "36" } });
    L.jumpLine(d, ix + 290, iy + 46, 170, ["27", "30", "60", "63"],
      [{ from: 0, to: 1, label: "+3" }, { from: 1, to: 2, label: "+30" },
        { from: 2, to: 3, label: "+3" }], { rise: 18, size: 8.5 });
  }) + 10;

  y = L.section(doc, "Part 1 - Use the add fact", M, y, CW, C.MILD);
  y = L.instruction(doc, "First, read the fact. Next, find the whole. Then, " +
    "take a part away.", M, y, CW) + 2;
  const third = CW / 3;
  const p1 = [
    ["(a)", "6 + 8 = 14.", ["14", "-", "8", "=", null]],
    ["(b)", "9 + 7 = 16.", ["16", "-", "9", "=", null]],
    ["(c)", "", [null, "+", "5", "=", "12"]],
  ];
  p1.forEach((q, i) => {
    const x = M + third * i;
    tag(doc, q[0], x, y);
    L.bold(doc, q[1] ? q[1] + " So:" : "Find the box:", x + 24, y, third - 30,
      { size: 10 });
    V.eq(doc, x + 24, y + 15, q[2], { size: 12, boxW: 26, h: 20 });
  });
  y += 44;

  y = L.section(doc, "Part 2 - Fact families", M, y, CW, C.CORE);
  y = L.instruction(doc, "First, add the parts. Next, swap the parts. Then, " +
    "write 2 take-aways. Write the whole in the top bar first.", M, y, CW) + 2;
  const p2 = [
    ["(d)", "Parts 27 and 9: 4 facts", [36, 27, 9]],
    ["(e)", "Parts 45 and 18: 4 facts", [63, 45, 18]],
    ["(f)", "Whole 70, part 26: 4 facts", [70, 26, 44]],
  ];
  p2.forEach((q, i) => {
    const x = M + third * i;
    tag(doc, q[0], x, y);
    L.bold(doc, q[1], x + 24, y, third - 30, { size: 9.5 });
    const hide = i === 2 ? "b" : "whole";
    V.ppwBar(doc, x + 8, y + 16, third - 24, q[2][0], q[2][1], q[2][2],
      { h: 18, size: 10, hide: hide });
    L.writingLines(doc, x + 8, y + 56, third - 24, 4, 16);
  });
  y += 128;

  y = L.section(doc, "Part 3 - Find the missing number", M, y, CW, C.CORE);
  y = L.instruction(doc, "First, find the whole. Next, count on to undo - show " +
    "your jumps on the line. Then, check by adding.", M, y, CW) + 4;
  const p3 = [
    ["(g)", ["38", "+", null, "=", "65"]],
    ["(h)", [null, "+", "46", "=", "81"]],
    ["(i)", [null, "-", "24", "=", "39"]],
  ];
  p3.forEach((q, i) => {
    const x = M + third * i;
    qEq(doc, q[0], q[1], x, y);
    V.blankLine(doc, x + 10, y + 50, third - 30);
    V.answerRule(doc, x + 10, y + 60, third - 30, "Check:", { labelW: 40 });
  });
  y += 84;

  y = L.section(doc, "More - for when you finish", M, y, CW, C.CORE);
  qEq(doc, "1.", ["54", "+", null, "=", "92"], M, y);
  qEq(doc, "2.", [null, "-", "37", "=", "45"], M + third, y);
  L.bold(doc, "3.", M + third * 2, y + 3, 22, { size: 10 });
  L.bold(doc, "Write the fact family for 58, 25 and 83.", M + third * 2 + 24,
    y + 3, third - 24, { size: 9.5 });
  [0, 1, 2].forEach((i) => L.writingLines(doc, M + third * i + 10, y + 26,
    third - 30, 3, 14));
  y += 68;
  y = fillWorking(doc, y + 2);
  L.callout(doc, S1.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S1, "core");
  guardCallout(y, "S1 practice");
};

S1.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S1, "Your Turn (Mild) - the first one is done for you",
    top, "mild");
  y = V.stepsStrip(doc, M, y, CW, ["First: read the add fact.",
    "Next: find the whole.", "Then: take a part away."], { size: 7.5, h: 15 }) + 5;

  L.bold(doc, "Warm-up first (Level 2): 7 + 6 = 13. Write both take-away facts.", M, y,
    CW, { size: 9.5 });
  y += 15;
  for (let i = 0; i < 13; i++) {
    doc.save().rect(M + 8 + i * 15, y + 2, 14, 14).fillColor(i < 7 ? V.ORANGE : C.BLUE)
      .fill().restore();
  }
  V.eq(doc, M + 230, y, ["13", "-", "6", "=", null], { size: 13, boxW: 28, h: 20 });
  V.eq(doc, M + 380, y, ["13", "-", "7", "=", null], { size: 13, boxW: 28, h: 20 });
  y += 32;


  y = modelBox(doc, M, y, CW, 58, (d, ix, iy, iw) => {
    V.ppwBar(d, ix + 4, iy + 2, 150, 15, 8, 7, { h: 16, size: 9.5 });
    L.bold(d, "8 + 7 = 15.  So  15 - 7 = 8.", ix + 172, iy + 4, iw - 180,
      { size: 11, color: C.ANSWER });
    L.txt(d, "The whole is 15. Take away a part, and the other part is left.",
      ix + 172, iy + 20, iw - 180, { size: 8.5 });
  }) + 8;

  const third = CW / 3;
  [["(a)", "6 + 8 = 14", 14, 6, 8, ["14", "-", "8", "=", null]],
    ["(b)", "9 + 7 = 16", 16, 7, 9, ["16", "-", "9", "=", null]],
    ["(c)", "", 12, 7, 5, [null, "+", "5", "=", "12"]]].forEach((q, i) => {
    const x = M + third * i;
    tag(doc, q[0], x, y);
    L.bold(doc, q[1] || "Find the box.", x + 24, y, third - 30, { size: 10 });
    V.ppwBar(doc, x + 8, y + 16, third - 26, q[2], q[3], q[4],
      { h: 22, size: 11, hide: "a" });
    V.eq(doc, x + 8, y + 70, q[5], { size: 13, boxW: 28, h: 22 });
  });
  y += 104;

  return guardHalf(top, y, "S1 scaffold half");
};

S1.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S1, "Extension (Spicy) - undo it backwards", top, "spicy");
  y = tipsBox(doc, M, y, CW, 106, "New move: undo a two-step chain backwards. " +
    "Add undoes take away; take away undoes add.", (d, ix, iy, iw) => {
    L.bold(d, "Think of a number. Add 25. Take away 10. I get 40.", ix, iy,
      iw, { size: 9 });
    V.chain(d, ix + 4, iy + 26, [null, "", "40"], ["+ 25", "- 10"],
      { boxW: 32, arrowW: 46 });
    V.chain(d, ix + 4, iy + 58, ["25", "50", "40"], ["- 25", "+ 10"],
      { boxW: 32, arrowW: 46, direction: "left", opColor: C.ANSWER });
    L.bold(d, "Go backwards from 40:", ix + 250, iy + 26, iw - 250,
      { size: 9.5, color: C.ANSWER });
    L.bold(d, "40 + 10 = 50, then 50 - 25 = 25.", ix + 250, iy + 42,
      iw - 250, { size: 9.5, color: C.ANSWER });
    L.bold(d, "Check forwards: 25 + 25 - 10 = 40.", ix + 250, iy + 58,
      iw - 250, { size: 9.5, color: C.ANSWER });
  }) + 8;

  L.ital(doc, "Show all your working in your maths grid book. Write only the " +
    "answer here.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 15;
  y = qSlot(doc, "(j)", "I add 36, then take away 12. I get 50. What was my " +
    "number?", M, y, CW);
  y = qSlot(doc, "(k)", "Peter spent $375. He has $158 left. How much did he " +
    "have at the start?", M, y, CW);
  y = qEqSlot(doc, "(l)", [null, X, "4", "=", "36"], "Undo the " + X + " 4. " +
    "What is the box? Explain.", M, y, CW, { slotW: CW - 24 });
  y = qSlot(doc, "(m)", "I double a number, then add 7. I get 31. What was " +
    "my number?", M, y, CW);
  return guardHalf(top, y, "S1 extension half");
};

S1.scaffold = (doc) => twoUp(doc, S1, S1.scaffoldHalf, "mild");
S1.extension = (doc) => twoUp(doc, S1, S1.extensionHalf, "spicy");

// ===========================================================================
// Shared helpers for the later sessions
// ===========================================================================

/** Three equal columns: run draw(x, i) for each. */
function threeCols(fn) {
  const third = CW / 3;
  [0, 1, 2].forEach((i) => fn(M + third * i, i, third));
}

/** A story question with Number sentence / Answer rules beneath it. */
function story(doc, t, text, x, y, w, o) {
  const opt = o || {};
  tag(doc, t, x, y);
  const h = L.measure(doc, text, w - 36, { size: 9.5, font: "Sans-Bold" });
  L.bold(doc, text, x + 24, y, w - 36, { size: 9.5 });
  let ry = y + h + 6;
  if (opt.boxH) {
    V.drawBox(doc, x + 10, ry, w - 22, opt.boxH, opt.boxLabel || "Draw a bar");
    ry += opt.boxH + 6;
  }
  ry = V.answerRule(doc, x + 10, ry, w - 22, "Sentence:", { labelW: 52 });
  ry = V.answerRule(doc, x + 10, ry + 4, w - 22, "Answer:", { labelW: 52 });
  return ry;
}

/** TRUE / FALSE tick boxes with a reason line. */
function trueFalse(doc, x, y, w) {
  ["True", "False"].forEach((word, i) => {
    const bx = x + i * 66;
    L.rrect(doc, bx, y, 12, 12, 2, "#FFFFFF", C.CHALK, 1);
    L.bold(doc, word, bx + 16, y + 1, 44, { size: 9.5, nowrap: true });
  });
  return V.answerRule(doc, x, y + 20, w, "Because:", { labelW: 50 });
}

// ===========================================================================
// Session 2 : Multiplication and Division Undo Each Other
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Undoing Times and Divide",
  steps: ["First: find the total.", "Next: undo - divide or times.",
    "Then: check it."],
  callout: "Divide undoes times. Every division starts with the total.",
  mildAnswers: [
    "(a) 14 " + D + " 2 = 7   (b) half of 18 is 9   (c) 16, because 8 + 8 = 16",
    "Warm-up: 5 + 5 + 5 = 15, so 3 " + X + " 5 = 15.",
  ],
  coreAnswers: [
    "Part 1: (a) 7  (b) 9  (c) 16",
    "Part 2: (d) 4 " + X + " 5 = 20, 5 " + X + " 4 = 20, 20 " + D + " 4 = 5, " +
      "20 " + D + " 5 = 4.  (e) 3 " + X + " 8 = 24, 8 " + X + " 3 = 24, 24 " + D +
      " 3 = 8, 24 " + D + " 8 = 3.  (f) 7 " + X + " 6 = 42, 6 " + X + " 7 = 42, " +
      "42 " + D + " 7 = 6, 42 " + D + " 6 = 7.",
    "Part 3: (g) 7  (h) 9  (i) 24",
    "More: 1. 6   2. 27   3. 6 " + X + " 9 = 54, 9 " + X + " 6 = 54, 54 " + D +
      " 6 = 9, 54 " + D + " 9 = 6.",
  ],
  spicyAnswers: [
    "(j) 6, because 4 " + X + " 6 = 24, so 40 " + X + " 6 = 240.",
    "(k) No. Times can swap but divide cannot: 6 " + D + " 3 = 2, but 3 " + D +
      " 6 is only a half.",
    "(l) 4 packs: 210 " + D + " 30 = 7 packs, then 7 - 3 = 4.",
    "(m) Any two of 1 " + X + " 24, 2 " + X + " 12, 3 " + X + " 8, 4 " + X +
      " 6, each with a matching division, e.g. 24 " + D + " 3 = 8 and 24 " + D +
      " 4 = 6.",
  ],
  watchFor: "Students who answer (i) box " + D + " 4 = 6 with 2 or 10. The box " +
    "is the total that was shared into 4 groups of 6, so times it back: " +
    "6 " + X + " 4 = 24. Also watch for divisions written the wrong way round " +
    "(4 " + D + " 20) in Part 2 - every division starts with the total.",
};

S2.practice = function (doc) {
  let y = pageTop(doc, S2, "core",
    "Your Turn (Core) - fact families and missing numbers");
  y = V.stepsStrip(doc, M, y, CW, S2.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 96, (d, ix, iy, iw) => {
    V.array(d, ix + 4, iy + 4, 3, 4, { dot: 11, gap: 5 });
    ["3 " + X + " 4 = 12", "4 " + X + " 3 = 12", "12 " + D + " 3 = 4",
      "12 " + D + " 4 = 3"].forEach((f, i) => L.bold(d, f, ix + 130, iy + i * 15,
      100, { size: 10, color: i < 2 ? C.CHALK : C.BLUE }));
    L.txt(d, "One array, four facts.", ix + 2, iy + 52, 150, { size: 8.5 });
    V.eq(d, ix + 260, iy, ["4", X, null, "=", "28"],
      { size: 13, boxW: 28, h: 20, fill: { 0: "7" } });
    V.equalBar(d, ix + 260, iy + 28, 200, 28, 4, 7, { h: 17 });
    L.bold(d, "Undo " + X + " 4 with " + D + " 4:", ix + 385, iy + 1, iw - 385,
      { size: 9.5, color: C.ANSWER });
    L.bold(d, "28 " + D + " 4 = 7", ix + 385, iy + 13, iw - 385,
      { size: 9.5, color: C.ANSWER });
  }) + 10;

  y = L.section(doc, "Part 1 - Double and halve", M, y, CW, C.MILD);
  y = L.instruction(doc, "First, read the times fact. Next, find the total. " +
    "Then, share it back.", M, y, CW) + 2;
  threeCols((x, i, w) => {
    const q = [["(a)", "2 " + X + " 7 = 14. So:", ["14", D, "2", "=", null]],
      ["(b)", "Double 9 is 18. Half of 18?", ["18", D, "2", "=", null]],
      ["(c)", "Find the box:", [null, D, "2", "=", "8"]]][i];
    tag(doc, q[0], x, y);
    L.bold(doc, q[1], x + 24, y, w - 30, { size: 10 });
    V.eq(doc, x + 24, y + 15, q[2], { size: 12, boxW: 26, h: 20 });
  });
  y += 46;

  y = L.section(doc, "Part 2 - Fact families from arrays", M, y, CW, C.CORE);
  y = L.instruction(doc, "First, count rows and columns. Next, write 2 times " +
    "facts. Then, write 2 division facts.", M, y, CW) + 2;
  threeCols((x, i, w) => {
    const q = [["(d)", "Array of 4 rows of 5: 4 facts", 4, 5],
      ["(e)", "Array of 3 rows of 8: 4 facts", 3, 8],
      ["(f)", "7 " + X + " 6 = 42: 4 facts", 7, 6]][i];
    tag(doc, q[0], x, y);
    L.bold(doc, q[1], x + 24, y, w - 30, { size: 9.5 });
    V.array(doc, x + 10, y + 16, q[2], q[3], { dot: 6, gap: 2.5 });
    L.writingLines(doc, x + 70 + (q[3] > 6 ? 10 : 0), y + 8, w - 84 -
      (q[3] > 6 ? 10 : 0), 4, 17);
  });
  y += 88;

  y = L.section(doc, "Part 3 - Find the missing number", M, y, CW, C.CORE);
  y = L.instruction(doc, "First, find the total. Next, undo: divide or times. " +
    "Then, check it. Fill in the bar.", M, y, CW) + 4;
  threeCols((x, i, w) => {
    const q = [["(g)", ["5", X, null, "=", "35"], 35, 5, null],
      ["(h)", [null, X, "3", "=", "27"], 27, 3, null],
      ["(i)", [null, D, "4", "=", "6"], "total ?", 4, 6]][i];
    qEq(doc, q[0], q[1], x, y);
    V.equalBar(doc, x + 10, y + 30, w - 30, q[2], q[3], q[4], { h: 17 });
    V.answerRule(doc, x + 10, y + 74, w - 30, "Check:", { labelW: 40 });
  });
  y += 98;

  y = L.section(doc, "More - for when you finish", M, y, CW, C.CORE);
  qEq(doc, "1.", ["8", X, null, "=", "48"], M, y);
  qEq(doc, "2.", [null, D, "3", "=", "9"], M + CW / 3, y);
  L.bold(doc, "3.", M + CW / 3 * 2, y + 3, 22, { size: 10 });
  L.bold(doc, "Write the fact family for 6, 9 and 54.", M + CW / 3 * 2 + 24,
    y + 3, CW / 3 - 24, { size: 9.5 });
  threeCols((x, i, w) => L.writingLines(doc, x + 10, y + 28, w - 30, 3, 17));
  y += 86;
  y = fillWorking(doc, y + 2);
  L.callout(doc, S2.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S2, "core");
  guardCallout(y, "S2 practice");
};

S2.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S2, "Your Turn (Mild) - the first one is done for you",
    top, "mild");
  y = V.stepsStrip(doc, M, y, CW, ["First: read the times fact.",
    "Next: find the total.", "Then: share it back."], { size: 7.5, h: 15 }) + 5;

  L.bold(doc, "Warm-up first (Level 2): 3 groups of 5.", M, y, CW, { size: 9.5 });
  y += 15;
  V.groups(doc, M + 8, y, 3, 5, { w: 50, h: 32, gap: 6, dot: 6 });
  V.eq(doc, M + 190, y + 4, ["5", "+", "5", "+", "5", "=", null],
    { size: 12, boxW: 26, h: 20 });
  V.eq(doc, M + 360, y + 4, ["3", X, "5", "=", null], { size: 12, boxW: 26, h: 20 });
  y += 42;


  y = modelBox(doc, M, y, CW, 58, (d, ix, iy, iw) => {
    V.array(d, ix + 6, iy + 4, 2, 5, { dot: 11, gap: 5 });
    L.bold(d, "2 " + X + " 5 = 10.  So  10 " + D + " 2 = 5.", ix + 172, iy + 4,
      iw - 180, { size: 11, color: C.ANSWER });
    L.txt(d, "2 rows of 5 make 10. Share the 10 back into 2 rows: 5 in each.",
      ix + 172, iy + 20, iw - 180, { size: 8.5 });
  }) + 8;

  threeCols((x, i, w) => {
    const q = [["(a)", "2 " + X + " 7 = 14", ["14", D, "2", "=", null]],
      ["(b)", "Double 9 is 18", ["18", D, "2", "=", null]],
      ["(c)", "8 in each group", [null, D, "2", "=", "8"]]][i];
    tag(doc, q[0], x, y);
    L.bold(doc, q[1], x + 24, y, w - 30, { size: 10 });
    if (i === 0) V.array(doc, x + 12, y + 20, 2, 7, { dot: 11, gap: 5 });
    if (i === 1) V.array(doc, x + 12, y + 20, 2, 9, { dot: 11, gap: 4 });
    if (i === 2) V.groups(doc, x + 10, y + 16, 2, 8, { w: 66, h: 40, gap: 8 });
    V.eq(doc, x + 8, y + 64, q[2], { size: 13, boxW: 28, h: 22 });
  });
  y += 98;

  return guardHalf(top, y, "S2 scaffold half");
};

S2.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S2, "Extension (Spicy) - divide by thinking times", top,
    "spicy");
  y = tipsBox(doc, M, y, CW, 74, "New move: turn a division into a times you " +
    "know.", (d, ix, iy, iw) => {
    V.eq(d, ix, iy, ["180", D, "30", "=", null], { size: 12, boxW: 26, h: 19,
      fill: { 0: "6" } });
    V.eq(d, ix, iy + 26, ["30", X, null, "=", "180"], { size: 12, boxW: 26, h: 19,
      fill: { 0: "6" } });
    L.bold(d, "Think: 3 " + X + " 6 = 18, so 30 " + X + " 6 = 180.", ix + 200,
      iy + 4, iw - 200, { size: 9.5, color: C.ANSWER });
    L.bold(d, "So 180 " + D + " 30 = 6. Check: 30 " + X + " 6 = 180.", ix + 200,
      iy + 30, iw - 200, { size: 9.5, color: C.ANSWER });
  }) + 8;

  L.ital(doc, "Show all your working in your maths grid book. Write only the " +
    "answer here.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 15;
  y = qEqSlot(doc, "(j)", ["240", D, "40", "=", null], "Think: 40 times what " +
    "makes 240?", M, y, CW);
  y = qSlot(doc, "(k)", "Ava says 6 " + D + " 3 and 3 " + D + " 6 are the same, " +
    "like 2 " + X + " 3 and 3 " + X + " 2. Is she right? Explain.", M, y, CW,
  { slotW: CW - 24 });
  y = qSlot(doc, "(l)", "210 stickers go into packs of 30. Then 3 packs are " +
    "given away. How many packs are left?", M, y, CW);
  y = qSlot(doc, "(m)", "Find two different times facts that make 24. Write a " +
    "division fact for each.", M, y, CW, { slotW: CW - 24 });
  return guardHalf(top, y, "S2 extension half");
};

S2.scaffold = (doc) => twoUp(doc, S2, S2.scaffoldHalf, "mild");
S2.extension = (doc) => twoUp(doc, S2, S2.extensionHalf, "spicy");

// ===========================================================================
// Session 3 : The Equals Sign Means the Same As
// ===========================================================================

const S3 = {
  n: 3,
  topic: "The Equals Sign Means the Same As",
  steps: ["First: work out the side you know.", "Next: the other side matches.",
    "Then: find the box."],
  callout: "= means is the same as. Both sides have the same value.",
  mildAnswers: [
    "(a) 5   (b) 2   (c) 4  (both sides are 10, 10 and 14)",
    "Warm-up: any two pairs that make 10, e.g. 6 + 4 = 7 + 3.",
  ],
  coreAnswers: [
    "Part 1: (a) 5  (b) 2  (c) 4",
    "Part 2: (d) 4 (both sides 14)  (e) 10 (both sides 22)  (f) 13 (both " +
      "sides 43)",
    "Part 3: (g) True - 16 down 1, 9 up 1.  (h) True - both numbers 10 less, " +
      "so the gap stays 19.  (i) False - 25 and 26.",
    "More: 1. 25   2. 20   3. True - 40 is 2 more, 45 is 2 less; both sides 85.",
  ],
  spicyAnswers: [
    "(j) 2 boxes: 4 " + X + " 6 = 24 eggs, and 12 " + X + " 2 = 24.",
    "(k) True. 30 is double 15 and 6 is double 3, so both sides are 5.",
    "(l) 6: 3 " + X + " 4 = 3 " + X + " 2 " + X + " 2 = 6 " + X + " 2.",
    "(m) 2: 4 " + X + " 6 = 24, and 48 " + D + " 2 = 24.",
  ],
  watchFor: "Students who answer (d) 6 + 8 = box + 10 with 14. They have read " +
    "the equals sign as 'the answer is' and written 6 + 8 in the box. Ask: is " +
    "14 + 10 the same as 14? The box must make the right side 14 too, so it is 4.",
};

S3.practice = function (doc) {
  let y = pageTop(doc, S3, "core",
    "Your Turn (Core) - balance both sides of the equals sign");
  y = V.stepsStrip(doc, M, y, CW, S3.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 100, (d, ix, iy, iw) => {
    V.balance(d, ix + 100, iy, 190, ["7", "+", "8"], ["6", "+", null],
      { size: 12, fills: [null, { 0: "9" }] });
    L.bold(d, "Left side: 7 + 8 = 15. Right side must be 15. 6 + 9 = 15.",
      ix + 220, iy + 2, iw - 220, { size: 9.5, color: C.ANSWER });
    V.pairBars(d, ix + 220, iy + 32, 7, [[8, 7], [9, 6]], { h: 14 });
    L.bold(d, "8 + 7 = 9 + 6", ix + 345, iy + 32, iw - 345,
      { size: 9.5, color: C.ANSWER });
    L.bold(d, "8 up 1, 7 down 1: TRUE.", ix + 345, iy + 47, iw - 345,
      { size: 9.5, color: C.ANSWER });
  }) + 10;

  y = L.section(doc, "Part 1 - Make 10s and teens balance", M, y, CW, C.MILD);
  y = L.instruction(doc, "First, add the side you know. Next, the other side " +
    "matches. Then, find the box.", M, y, CW) + 2;
  threeCols((x, i, w) => {
    const q = [["(a)", ["4", "+", "6", "=", "5", "+", null]],
      ["(b)", ["9", "+", "1", "=", "8", "+", null]],
      ["(c)", ["7", "+", "7", "=", "10", "+", null]]][i];
    qEq(doc, q[0], q[1], x, y, { size: 12, boxW: 24, h: 19 });
    V.answerRule(doc, x + 24, y + 26, w - 40, "Left side:", { labelW: 52 });
  });
  y += 50;

  y = L.section(doc, "Part 2 - Find the box", M, y, CW, C.CORE);
  y = L.instruction(doc, "First, work out the full side. Next, write it on both " +
    "pans. Then, find the box.", M, y, CW) + 4;
  threeCols((x, i, w) => {
    const q = [["(d)", ["6", "+", "8"], [null, "+", "10"]],
      ["(e)", ["13", "+", "9"], ["12", "+", null]],
      ["(f)", ["25", "+", "18"], ["30", "+", null]]][i];
    tag(doc, q[0], x, y + 4);
    V.balance(doc, x + 24 + (w - 34) / 2, y, w - 34, q[1], q[2], { size: 11 });
    V.answerRule(doc, x + 24, y + 70, w - 40, "Each side:", { labelW: 52 });
  });
  y += 96;

  y = L.section(doc, "Part 3 - True or false? Do not work it all out", M, y, CW,
    C.CORE);
  y = L.instruction(doc, "First, compare across the =. Next, see how each " +
    "number moved. Then, say true or false and why.", M, y, CW) + 4;
  threeCols((x, i, w) => {
    const q = [["(g)", "16 + 9 = 15 + 10"], ["(h)", "34 - 15 = 24 - 5"],
      ["(i)", "45 - 20 = 46 - 20"]][i];
    tag(doc, q[0], x, y + 2);
    L.bold(doc, q[1], x + 24, y + 1, w - 30, { size: 12 });
    trueFalse(doc, x + 24, y + 22, w - 40);
  });
  y += 66;

  y = L.section(doc, "More - for when you finish", M, y, CW, C.CORE);
  qEq(doc, "1.", ["19", "+", "26", "=", "20", "+", null], M, y,
    { size: 12, boxW: 24, h: 19 });
  qEq(doc, "2.", ["50", "-", "18", "=", "52", "-", null], M + CW / 3, y,
    { size: 12, boxW: 24, h: 19 });
  L.bold(doc, "3.", M + CW / 3 * 2, y + 3, 22, { size: 10 });
  L.bold(doc, "True or false: 38 + 47 = 40 + 45? Explain.", M + CW / 3 * 2 + 24,
    y + 3, CW / 3 - 24, { size: 9.5 });
  threeCols((x, i, w) => L.writingLines(doc, x + 10, y + 28, w - 30, 3, 17));
  y += 86;
  y = fillWorking(doc, y + 2);
  L.callout(doc, S3.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S3, "core");
  guardCallout(y, "S3 practice");
};

S3.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S3, "Your Turn (Mild) - the first one is done for you",
    top, "mild");
  y = V.stepsStrip(doc, M, y, CW, ["First: add the side you know.",
    "Next: the other side matches.", "Then: find the box."],
  { size: 7.5, h: 15 }) + 5;

  L.bold(doc, "Warm-up first (Level 2): colour each train to make 10 two ways. Write " +
    "the sentence.", M, y, CW, { size: 9.5 });
  y += 15;
  [0, 1].forEach((r) => {
    for (let i = 0; i < 10; i++) {
      L.rrect(doc, M + 8 + i * 15, y + r * 18, 14, 14, 1, "#FFFFFF", C.CHALK, 0.8);
    }
  });
  V.eq(doc, M + 190, y + 6, [null, "+", null, "=", null, "+", null],
    { size: 12, boxW: 26, h: 20 });
  y += 44;


  y = modelBox(doc, M, y, CW, 64, (d, ix, iy, iw) => {
    V.pairBars(d, ix + 6, iy + 2, 14, [[5, 5], [6, 4]], { h: 16 });
    L.bold(d, "5 + 5 = 6 + 4.  Both sides are 10.", ix + 172, iy + 4, iw - 180,
      { size: 11, color: C.ANSWER });
    L.txt(d, "Same length means the same amount. 6 + 4 balances 5 + 5.", ix + 172,
      iy + 20, iw - 180, { size: 8.5 });
  }) + 8;

  threeCols((x, i, w) => {
    const q = [["(a)", ["4", "+", "6"], ["5", "+", null]],
      ["(b)", ["9", "+", "1"], ["8", "+", null]],
      ["(c)", ["7", "+", "7"], ["10", "+", null]]][i];
    tag(doc, q[0], x, y + 4);
    V.balance(doc, x + 24 + (w - 34) / 2, y, w - 34, q[1], q[2], { size: 12 });
    // The same balance as cube trains: the left train is full, the right one
    // shows its known part and leaves empty cubes to count.
    const left = [Number(q[1][0]), Number(q[1][2])];
    const known = Number(q[2][0]);
    const total = left[0] + left[1];
    for (let k = 0; k < total; k++) {
      const fill = k < left[0] ? V.ORANGE : C.BLUE;
      const cx = x + 22 + k * 10;
      doc.save().rect(cx, y + 67, 9.5, 9.5).fillColor(fill).fill().restore();
      if (k < known) {
        doc.save().rect(cx, y + 80, 9.5, 9.5).fillColor(V.ORANGE).fill().restore();
      } else {
        L.rrect(doc, cx, y + 80, 9.5, 9.5, 0.5, "#FFFFFF", C.BLUE, 0.8);
      }
    }
    V.answerRule(doc, x + 24, y + 94, w - 40, "Left side:", { labelW: 52 });
  });
  y += 116;

  return guardHalf(top, y, "S3 scaffold half");
};

S3.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S3, "Extension (Spicy) - balance with " + X + " and " + D,
    top, "spicy");
  y = tipsBox(doc, M, y, CW, 96, "New move: the balance works for times and " +
    "divide too.", (d, ix, iy, iw) => {
    V.balance(d, ix + 100, iy, 190, ["3", X, "5"], ["30", D, null],
      { size: 12, fills: [null, { 0: "2" }] });
    L.bold(d, "Left side: 3 " + X + " 5 = 15.", ix + 220, iy + 4, iw - 220,
      { size: 9.5, color: C.ANSWER });
    L.bold(d, "30 " + D + " box must be 15. 30 " + D + " 2 = 15, so the box " +
      "is 2.", ix + 220, iy + 20, iw - 220, { size: 9.5, color: C.ANSWER });
  }) + 8;

  L.ital(doc, "Show all your working in your maths grid book. Write only the " +
    "answer here.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 15;
  y = qSlot(doc, "(j)", "Mia has 4 boxes of 6 eggs. Leo has the same number " +
    "of eggs, in boxes of 12. How many boxes has Leo?", M, y, CW);
  y = qSlot(doc, "(k)", "Is 15 " + D + " 3 = 30 " + D + " 6 true? Explain " +
    "without working out both sides.", M, y, CW, { slotW: CW - 24 });
  y = qEqSlot(doc, "(l)", ["3", X, "4", "=", null, X, "2"], "Hint: 4 is 2 " +
    X + " 2.", M, y, CW);
  y = qEqSlot(doc, "(m)", ["4", X, "6", "=", "48", D, null], "Find the box.",
    M, y, CW);
  return guardHalf(top, y, "S3 extension half");
};

S3.scaffold = (doc) => twoUp(doc, S3, S3.scaffoldHalf, "mild");
S3.extension = (doc) => twoUp(doc, S3, S3.extensionHalf, "spicy");

// ===========================================================================
// Session 4 : Review and Apply
// ===========================================================================

const S4 = {
  n: 4,
  topic: "Review and Apply",
  steps: ["First: write the number sentence.", "Next: part, group or balance?",
    "Then: undo it and check."],
  callout: "Part, group or balance? That tells you how to undo it.",
  mildAnswers: [
    "(a) 5 swam off: 9 - 5 = 4   (b) 8 dogs: 7 + 8 = 15   (c) 8 in each: " +
      "2 " + X + " 8 = 16",
    "Warm-up: double 8 is 16. Half of 16 is 8.",
  ],
  coreAnswers: [
    "Part 1: (a) 5  (b) 8  (c) 8",
    "Part 2: (d) $26 (38 + box = 64)  (e) 8 rows (7 " + X + " box = 56)  " +
      "(f) 36 (box " + D + " 4 = 9)",
    "Part 3: (g) 10  (h) two different numbers that make 15, e.g. 10 + 5 and " +
      "7 + 8  " +
      "(i) 10 (both numbers 1 more)",
    "More: 1. 27 pies (75 - box = 48)  2. 9 each (6 " + X + " box = 54)  " +
      "3. 12 (25 + 17 = 30 + box)",
  ],
  spicyAnswers: [
    "(j) 6 more boxes: 48 " + D + " 6 = 8 boxes, then 8 - 2 = 6.",
    "(k) 6: 4 " + X + " 9 = 36 and 6 " + X + " 6 = 36.",
    "(l) 35. Accept any equal-sharing or grouping story, e.g. 35 cards shared " +
      "by 5 friends is 7 each.",
    "(m) 7 tickets and $1 change: 7 " + X + " 7 = 49, and 50 - 49 = 1.",
  ],
  watchFor: "Students who answer (g) 14 + 9 = 13 + box with 23 - the " +
    "answer-after-equals habit from Session 3. And story questions solved by " +
    "adding every number they can see: ask 'is the box a part, a group or one " +
    "side of a balance?' before they calculate.",
};

S4.practice = function (doc) {
  let y = pageTop(doc, S4, "core",
    "Your Turn (Core) - write the number sentence, then choose how to undo it");
  y = V.stepsStrip(doc, M, y, CW, S4.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 92, (d, ix, iy, iw) => {
    L.bold(d, "Some people were on a bus. 17 got off. Now 26 are on.", ix, iy,
      230, { size: 9 });
    V.ppwBar(d, ix + 2, iy + 26, 200, 43, 26, 17, { h: 15, size: 9.5 });
    V.eq(d, ix + 250, iy, [null, "-", "17", "=", "26"],
      { size: 12, boxW: 26, h: 19, fill: { 0: "43" } });
    L.bold(d, "26 still on, 17 got off. The start is the whole:", ix + 250, iy + 28,
      iw - 250, { size: 9.5, color: C.ANSWER });
    L.bold(d, "26 + 17 = 43. Check: 43 - 17 = 26.", ix + 250, iy + 44, iw - 250,
      { size: 9.5, color: C.ANSWER });
  }) + 10;

  y = L.section(doc, "Part 1 - Stories with facts to 20", M, y, CW, C.MILD);
  y = L.instruction(doc, "First, find the whole. Next, write the sentence. " +
    "Then, undo it.", M, y, CW) + 2;
  const p1 = ["9 fish. Some go. 4 stay.", "7 cats + some dogs = 15",
    "2 bags, same in each: 16"];
  let ends = [];
  threeCols((x, i, w) => {
    ends.push(story(doc, "(" + "abc"[i] + ")", p1[i], x, y, w));
  });
  y = Math.max.apply(null, ends) + 6;

  y = L.section(doc, "Part 2 - Write and solve", M, y, CW, C.CORE);
  y = L.instruction(doc, "First, find the total. Next, write a sentence. Then, " +
    "undo to solve it. Draw a bar if it helps.", M, y, CW) + 2;
  const p2 = ["$64 game. Ana has $38. Need?", "56 chairs, rows of 7. Rows?",
    "Shared by 4: 9 each. Total?"];
  ends = [];
  threeCols((x, i, w) => {
    ends.push(story(doc, "(" + "def"[i] + ")", p2[i], x, y, w, { boxH: 40 }));
  });
  y = Math.max.apply(null, ends) + 6;

  y = L.section(doc, "Part 3 - Balance it", M, y, CW, C.CORE);
  y = L.instruction(doc, "First, find the side you know. Next, make both sides " +
    "match. Then, look for more answers.", M, y, CW) + 4;
  qEq(doc, "(g)", ["14", "+", "9", "=", "13", "+", null], M, y,
    { size: 12, boxW: 24, h: 19 });
  L.bold(doc, "(h)", M + CW / 3, y + 3, 22, { size: 10 });
  L.bold(doc, "Different numbers. 2 ways:", M + CW / 3 + 24, y + 3,
    CW / 3 - 26, { size: 9 });
  V.eq(doc, M + CW / 3 + 24, y + 16, [null, "+", "TRI", "=", "9", "+", "6"],
    { size: 12, boxW: 24, h: 19 });
  V.eq(doc, M + CW / 3 + 24, y + 38, [null, "+", "TRI", "=", "9", "+", "6"],
    { size: 12, boxW: 24, h: 19 });
  qEq(doc, "(i)", ["28", "-", "9", "=", "29", "-", null], M + CW / 3 * 2, y,
    { size: 12, boxW: 24, h: 19 });
  y += 62;

  y = L.section(doc, "More - stories for when you finish", M, y, CW, C.CORE);
  const more = ["A shop had 75 pies. It sold some. 48 are left. How many sold?",
    "6 friends share 54 stickers equally. How many each?",
    "Leo has 25 + 17 marbles. Kim has 30 + some. They have the same. How many?"];
  ends = [];
  threeCols((x, i, w) => {
    ends.push(story(doc, String(i + 1) + ".", more[i], x, y, w));
  });
  y = Math.max.apply(null, ends) + 4;
  y = fillWorking(doc, y + 2);
  L.callout(doc, S4.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S4, "core");
  guardCallout(y, "S4 practice");
};

S4.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S4, "Your Turn (Mild) - the first one is done for you",
    top, "mild");
  y = V.stepsStrip(doc, M, y, CW, ["First: find the whole.",
    "Next: write the sentence.", "Then: undo it."], { size: 7.5, h: 15 }) + 5;

  L.bold(doc, "Warm-up first (Level 2): doubles and halves.", M, y, CW, { size: 9.5 });
  y += 15;
  V.eq(doc, M + 8, y, ["Double", "8", "=", null], { size: 12, boxW: 28, h: 20 });
  V.eq(doc, M + 200, y, ["Half", "of", "16", "=", null],
    { size: 12, boxW: 28, h: 20 });
  y += 34;


  y = modelBox(doc, M, y, CW, 58, (d, ix, iy, iw) => {
    V.ppwBar(d, ix + 4, iy + 2, 150, 8, 5, 3, { h: 16, size: 9.5 });
    L.bold(d, "8 birds. Some fly away. 5 stay.", ix + 172, iy, iw - 180,
      { size: 9.5, color: C.CHALK });
    V.eq(d, ix + 172, iy + 15, ["8", "-", null, "=", "5"],
      { size: 11, boxW: 22, h: 17, fill: { 0: "3" } });
    L.txt(d, "8 is the whole. 5 stay, so 3 flew away.", ix + 300, iy + 18,
      iw - 300, { size: 8.5 });
  }) + 8;

  threeCols((x, i, w) => {
    const q = [["(a)", "9 fish. Some go. 4 stay.", ["9", "-", null, "=", "4"]],
      ["(b)", "7 cats + some dogs = 15", ["7", "+", null, "=", "15"]],
      ["(c)", "2 bags, same in each: 16", ["2", X, null, "=", "16"]]][i];
    tag(doc, q[0], x, y);
    L.bold(doc, q[1], x + 24, y, w - 30, { size: 9.5 });
    if (i === 0) V.ppwBar(doc, x + 10, y + 16, w - 28, 9, 5, 4, { h: 18, hide: "a" });
    if (i === 1) V.ppwBar(doc, x + 10, y + 16, w - 28, 15, 7, 8, { h: 18, hide: "b" });
    if (i === 2) V.groups(doc, x + 12, y + 16, 2, 0, { w: 66, h: 40, gap: 8 });
    V.eq(doc, x + 10, y + 66, q[2], { size: 13, boxW: 28, h: 22 });
  });
  y += 100;

  return guardHalf(top, y, "S4 scaffold half");
};

S4.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S4, "Extension (Spicy) - two-step problems", top, "spicy");
  y = tipsBox(doc, M, y, CW, 84, "New move: solve one step at a time, with a " +
    "number sentence for each step.", (d, ix, iy, iw) => {
    L.bold(d, "Tom buys 3 packs of 6 pens. He gives away 5. How many are left?",
      ix, iy, iw, { size: 9 });
    V.chain(d, ix + 4, iy + 30, ["3", "18", "13"], [X + " 6", "- 5"],
      { boxW: 32, arrowW: 46 });
    L.bold(d, "Step 1: 3 " + X + " 6 = 18 pens.", ix + 250, iy + 22, iw - 250,
      { size: 9.5, color: C.ANSWER });
    L.bold(d, "Step 2: 18 - 5 = 13 pens left.", ix + 250, iy + 38, iw - 250,
      { size: 9.5, color: C.ANSWER });
  }) + 8;

  L.ital(doc, "Show all your working in your maths grid book. Write only the " +
    "answer here.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 15;
  y = qSlot(doc, "(j)", "The class needs 48 muffins. Muffins come in boxes of " +
    "6. They have 2 boxes. How many more boxes?", M, y, CW);
  y = qEqSlot(doc, "(k)", ["4", X, "9", "=", "6", X, null], "Find the box. " +
    "Explain.", M, y, CW, { slotW: CW - 24 });
  y = qEqSlot(doc, "(l)", [null, D, "5", "=", "7"], "Write a story for it. " +
    "Then solve it.", M, y, CW, { slotW: CW - 24 });
  y = qSlot(doc, "(m)", "Tickets cost $7. Mia has $50. She buys as many as she " +
    "can. How many tickets? How much change?", M, y, CW);
  return guardHalf(top, y, "S4 extension half");
};

S4.scaffold = (doc) => twoUp(doc, S4, S4.scaffoldHalf, "mild");
S4.extension = (doc) => twoUp(doc, S4, S4.extensionHalf, "spicy");

// ===========================================================================
// Build
// ===========================================================================

const SESSIONS = [S1, S2, S3, S4];

const JOBS = [];
SESSIONS.forEach((S) => {
  JOBS.push([PRACTICE_NAME[S.n] + ".pdf", (d) => S.practice(d)]);
  JOBS.push(["Session " + S.n + " Enabling Scaffold.pdf", (d) => S.scaffold(d)]);
  JOBS.push(["Session " + S.n + " Extension.pdf", (d) => S.extension(d)]);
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
