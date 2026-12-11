/**
 * Companion PDFs for the Term 3 Week 10 CATCH unit, Measurement: Temperature.
 *
 * Four sheets per session, all lifted from that session's two Your Turn slides
 * so the paper and the screen carry the same task:
 *
 *   Session N <Topic> Practice   Core / yellow band, full page, more questions
 *                                and more working space than the slide
 *   Session N Enabling Scaffold  Mild / green band, two-up, models pre-drawn,
 *                                pitched at the Level 2 descriptor
 *   Session N Extension          Spicy / red band, two-up, multi-step Level 5
 *                                work with a tips panel that teaches the move
 *   Session N Answer Key         all three tiers plus the Watch for note
 *
 * The Practice filenames must match PRACTICE_NAME in builds/_temp_common.py -
 * the deck's Explore slide hyperlinks to them.
 *
 * Usage:  node builds/build_catch_temperature_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const V = require("./_catch_temp_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";

// Two-up bands: each half starts here and must finish before the cut.
const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Week10_Measurement_Temperature", "Resources");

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

const PRACTICE_NAME = {
  1: "Reading a Thermometer Practice",
  2: "Reading Between the Marks Practice",
  3: "Temperature Review and Apply Practice",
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

/**
 * A row of thermometers with an answer rule under each.
 * specs: [{ lo, hi, major, minor, value, label }]
 */
function thermoRow(doc, y, specs, o) {
  const opt = o || {};
  const n = specs.length;
  const cell = CW / n;
  const tubeH = opt.h || 78;
  specs.forEach((spec, i) => {
    const cx = M + cell * i;
    L.bold(doc, "(" + (opt.letters || "abcdefgh")[i + (opt.from || 0)] + ")",
      cx + 4, y, 22, { size: 9 });
    V.thermometer(doc, cx + cell * 0.34, y + 14, tubeH, {
      lo: spec.lo, hi: spec.hi, major: spec.major, minor: spec.minor,
      value: opt.blank ? null : spec.value, decimals: spec.decimals || 0,
      labelSize: 7,
    });
    if (opt.rule !== false) {
      L.rule(doc, cx + 6, y + 14 + tubeH + V.BULB_DROP + 8, cell - 16,
        "#5A625F");
    }
  });
  return y + 14 + tubeH + V.BULB_DROP + (opt.rule === false ? 8 : 16);
}

// ===========================================================================
// Session 1 : Reading a Thermometer
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Reading a Thermometer",
  steps: ["First: check what the marks go up in.",
    "Next: find the top of the red column.",
    "Then: write the number and the unit."],
  callout: "Every answer needs a number AND the unit: degrees C.",
  watchFor: "Students who read every scale as if the marks went up in tens. " +
    "Ask what the numbered marks go up in BEFORE they read the column - on a " +
    "0 to 100 scale marked every 25, the same height of column is a very " +
    "different reading.",
  mildAnswers: ["(a) 20 degrees C   (b) 30 degrees C   (c) 40 degrees C   " +
    "(d) 10 degrees C",
    "Every answer must carry the unit. A bare 20 is not a temperature."],
  coreAnswers: ["Slides and sheet, Part 1: (a) 20 C  (b) 40 C  (c) 75 C  " +
    "(d) 30 C",
    "Slides, Part 2: (e) 40 C  (f) 4, 12, 19, 31  (g) the unit, degrees C",
    "Slides, Part 3: (h) the classroom, by 12 C  (i) below 0 C  (j) an oven, " +
    "or hot cooking oil",
    "Sheet, Part 2: (e) 40 C  (f) 4, 12, 19, 31  (g) the unit, degrees C  " +
    "(h) the classroom, by 12 C",
    "Sheet, Part 3: (i) fever, 35 to 42 C  (j) room, 0 to 50 C  (k) oven, " +
    "0 to 250 C  (l) a fever thermometer stops at 42 C, far below any oven, " +
    "so the reading would be off the top of its scale"],
  spicyAnswers: ["1. A person sits near 37 C, so almost the whole 0 to 250 " +
    "scale is wasted and the marks are too far apart to show a fever.",
    "2. About 0 C to 10 C with marks every 1 degree - a fridge only ever " +
    "sits in a narrow range, so a wide scale would waste the sheet.",
    "3. Yes. Half way up depends on the scale: half way up a 0 to 50 " +
    "thermometer is 25 C, half way up a 0 to 100 one is 50 C.",
    "4. Any sensible pair, e.g. an oven at 200 C and a fridge at 4 C - the " +
    "two ranges do not overlap, so no single thermometer suits both."],
};

S1.practice = function (doc) {
  let y = pageTop(doc, S1, "core",
    "Your Turn (Core) - read the scale, order the readings, choose the tool");
  y = V.stepsStrip(doc, M, y, CW, S1.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 132, (d, ix, iy, iw) => {
    V.thermometer(d, ix + 26, iy + 4, 74,
      { lo: 0, hi: 50, major: 10, value: 20, labelSize: 7 });
    L.bold(d, "Read the thermometer", ix + 118, iy + 2, iw - 130,
      { size: 10.5 });
    const ey = flowLines(d, [
      "1.  The numbered marks go up in tens.",
      "2.  The top of the red column is level with 20.",
      "3.  Write the number, then the unit.",
    ], ix + 118, iy + 18, iw - 130, 9);
    L.bold(d, "20 degrees C", ix + 118, ey + 3, iw - 130,
      { size: 12.5, color: C.ANSWER });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - Read each thermometer", M, y, CW, C.CORE);
  y = L.instruction(doc, "Check what the numbered marks go up in first. Write "
    + "the reading with its unit on the line.", M, y, CW) + 2;
  y = thermoRow(doc, y, [
    { lo: 0, hi: 30, major: 10, value: 20 },
    { lo: 0, hi: 60, major: 20, value: 40 },
    { lo: 0, hi: 100, major: 25, value: 75 },
    { lo: 0, hi: 40, major: 10, value: 30 },
  ]) + 4;

  y = L.section(doc, "Part 2 - Read, order and check", M, y, CW, C.CORE);
  const half = (CW - 14) / 2;
  let ry = y;
  ry = qSlot(doc, "e.", "The numbered marks go up in tens and the column "
    + "stops on the fourth mark. What is the temperature?", M, ry, half);
  ry = qSlot(doc, "f.", "Put these in order, coldest first: 12 C, 4 C, 31 C, "
    + "19 C.", M, ry, half, { label: "Order:" });
  let ry2 = y;
  ry2 = qSlot(doc, "g.", "Ava writes 25 for the classroom temperature. What "
    + "has she left off?", M + half + 14, ry2, half);
  ry2 = qSlot(doc, "h.", "The classroom is 21 C and outside is 9 C. Which is "
    + "warmer, and by how much?", M + half + 14, ry2, half);
  y = Math.max(ry, ry2) + 4;

  y = L.section(doc, "Part 3 - Choose the right thermometer", M, y, CW, C.CORE);
  y = L.instruction(doc, "Fever 35 to 42 C.   Room 0 to 50 C.   Oven 0 to "
    + "250 C.   Write which one you would use, and why.", M, y, CW) + 2;
  let ty = y;
  ty = qSlot(doc, "i.", "Checking a sick child's temperature.", M, ty, half,
    { label: "Choose:" });
  ty = qSlot(doc, "j.", "Measuring how hot the classroom is.", M, ty, half,
    { label: "Choose:" });
  let ty2 = y;
  ty2 = qSlot(doc, "k.", "Checking a cake is baked through.",
    M + half + 14, ty2, half, { label: "Choose:" });
  ty2 = qLines(doc, "l.", "Why would a fever thermometer be a poor choice for "
    + "an oven?", M + half + 14, ty2, half, 2, 16);
  y = Math.max(ty, ty2);

  L.callout(doc, S1.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S1, "core");
  guardCallout(y, "S1 practice");
};

S1.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S1, "mild",
    "Your Turn (Mild) - the first reading is done for you", top);
  y = V.stepsStrip(doc, M, y, CW, S1.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 96, (d, ix, iy, iw) => {
    V.thermometer(d, ix + 22, iy + 2, 48,
      { lo: 0, hi: 30, major: 10, value: 20, labelSize: 6.5 });
    L.txt(d, "The marks go up in tens. The column stops level with the 20 "
      + "mark.", ix + 96, iy + 2, iw - 110, { size: 8.5 });
    L.bold(d, "20 degrees C", ix + 96, iy + 30, iw - 110,
      { size: 11, color: C.ANSWER });
    L.txt(d, "Always write the unit as well as the number.",
      ix + 96, iy + 48, iw - 110, { size: 7.5, color: C.CHALK_MID });
  }) + 6;

  y = V.wordBank(doc, M, y, CW,
    ["10 degrees C", "20 degrees C", "30 degrees C", "40 degrees C"],
    { h: 20, size: 8.5, label: "Answer bank:" }) + 6;

  L.bold(doc, "Write the reading on the line under each thermometer.",
    M, y, CW, { size: 9 });
  y += 12;

  const cell = CW / 4;
  [[0, 30, 10, 20], [0, 40, 10, 30], [0, 50, 10, 40], [0, 20, 10, 10]]
    .forEach((spec, i) => {
      const cx = M + cell * i;
      L.bold(doc, "(" + "abcd"[i] + ")", cx + 3, y, 20, { size: 8.5 });
      V.thermometer(doc, cx + cell * 0.36, y + 12, 52,
        { lo: spec[0], hi: spec[1], major: spec[2], value: spec[3],
          labelSize: 6.5 });
      L.rule(doc, cx + 4, y + 12 + 52 + V.BULB_DROP + 4, cell - 12, "#5A625F");
    });
  y += 12 + 52 + V.BULB_DROP + 12;

  L.txt(doc, "Remember: 0 C is freezing, 20 C is a comfortable room, 37 C is "
    + "your body, 100 C is boiling.", M, y, CW,
    { size: 8, color: C.CHALK_MID });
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
    "Extension (Spicy) - choosing and designing a scale", top);

  L.rrect(doc, M, y, CW, 62, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: a thermometer only works if your reading lands "
    + "inside its range.", M + 8, y + 5, CW - 16, { size: 9, color: C.BLUE });
  const cell = (CW - 16) / 3;
  [["Fever", "35 to 42 C", "a person"], ["Room", "0 to 50 C", "a classroom"],
    ["Oven", "0 to 250 C", "baking"]].forEach((row, i) => {
    const cx = M + 8 + cell * i;
    L.bold(doc, row[0], cx, y + 24, cell, { size: 9, align: "center" });
    L.bold(doc, row[1], cx, y + 36, cell,
      { size: 9.5, color: V.WARM, align: "center" });
    L.txt(doc, row[2], cx, y + 48, cell,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
  });
  y += 70;

  L.txt(doc, "Show all of your working in your maths grid book. Write only "
    + "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Jo checks a sick child with a thermometer that reads "
    + "0 C to 250 C. Explain why that is a poor choice.", M, y, CW,
    { label: "Because:" });
  y = qSlot(doc, "2.", "Design a scale for a fridge thermometer. Give the "
    + "lowest number, the highest number, and what the marks go up in.",
    M, y, CW, { label: "My scale:" });
  y = qSlot(doc, "3.", "Two thermometers each show a column half way up. Can "
    + "the readings be different? Explain.", M, y, CW,
    { label: "Yes / No:" });
  y = qLines(doc, "4.", "Name one thing you could measure with a 0 to 250 C "
    + "thermometer and one you could not, and say why.", M, y, CW, 2, 16);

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
// Session 2 : Reading Between the Marks
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Reading Between the Marks",
  steps: ["First: value one small space.",
    "Next: find the mark below the column.",
    "Then: count the spaces up and add."],
  callout: "Gap divided by number of spaces = the value of one space.",
  watchFor: "Students who count the small MARKS instead of the small SPACES. " +
    "Two lines have one space between them, not two. Have them put a finger " +
    "in each gap and count the fingers.",
  mildAnswers: ["One space is worth: (a) 5 degrees  (b) 5 degrees  " +
    "(c) 2 degrees  (d) half a degree",
    "Readings: (a) 15 degrees C  (b) 25 degrees C  (c) 24 degrees C  " +
    "(d) 28.5 degrees C"],
  coreAnswers: ["Slides and sheet, Part 1: (a) 24 C  (b) 45 C  (c) 14 C  " +
    "(d) 36 C",
    "Slides, Part 2: (e) 5 degrees  (f) 1 degree  (g) 45 C",
    "Slides, Part 3: (h) 21.5 C  (i) 19.5, 3.5, 40.5  (j) exactly half way, " +
    "so either answer is fine with a reason - by convention we round up to 25 C",
    "Sheet, Part 2: (e) 5 degrees  (f) 1 degree  (g) 45 C  (h) 21.5 C",
    "Sheet, Part 3: (i) 19.5, 3.5, 40.5  (j) exactly half way between them, " +
    "so either answer is fine with a reason"],
  spicyAnswers: ["1. 36 degrees C. The marks go up in 3, so 2 marks above 30 " +
    "is 30 + 6.",
    "2. Marks every 0.25 degrees from 22 to 26 - a fish tank only moves a " +
    "few degrees, so quarter-degree marks are readable and useful.",
    "3. Kim counted the spaces as 1 degree each. On that scale a space is 5, " +
    "so 4 spaces above 20 is 40 degrees C.",
    "4. Any scale where the gap does not divide evenly by the number of " +
    "spaces, e.g. marks every 10 with 3 spaces - one space would be 3 and a " +
    "third degrees, which nobody can read off a thermometer."],
};

S2.practice = function (doc) {
  let y = pageTop(doc, S2, "core",
    "Your Turn (Core) - value one space, then read between the marks");
  y = V.stepsStrip(doc, M, y, CW, S2.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 138, (d, ix, iy, iw) => {
    V.thermometer(d, ix + 26, iy + 4, 78,
      { lo: 0, hi: 30, major: 10, minor: 5, value: 26, labelSize: 7 });
    V.thermoBrace(d, ix + 26, iy + 4, 78, 0, 30, 20, 30, "gap = 10",
      { size: 6.5, textW: 48 });
    L.bold(d, "Read between the marks", ix + 118, iy + 2, iw - 130,
      { size: 10.5 });
    const ey = flowLines(d, [
      "1.  The gap is 10 and it holds 5 spaces, so one space is 2 degrees.",
      "2.  The numbered mark below the column is 20.",
      "3.  Count the spaces up to the column: 3.",
      "4.  3 spaces x 2 degrees = 6.   20 + 6 = 26.",
    ], ix + 118, iy + 18, iw - 130, 9);
    L.bold(d, "26 degrees C", ix + 118, ey + 3, iw - 130,
      { size: 12.5, color: C.ANSWER });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - Read each thermometer", M, y, CW, C.CORE);
  y = L.instruction(doc, "Work out what one small space is worth first, then "
    + "write the reading with its unit on the line.", M, y, CW) + 2;
  y = thermoRow(doc, y, [
    { lo: 0, hi: 30, major: 10, minor: 5, value: 24 },
    { lo: 0, hi: 60, major: 20, minor: 4, value: 45 },
    { lo: 0, hi: 20, major: 10, minor: 5, value: 14 },
    { lo: 30, hi: 40, major: 5, minor: 5, value: 36 },
  ], { h: 84 }) + 4;

  y = L.section(doc, "Part 2 - What is one space worth?", M, y, CW, C.CORE);
  const half = (CW - 14) / 2;
  let ry = y;
  ry = qSlot(doc, "e.", "The gap is 20 degrees with 4 small spaces in it. "
    + "What is one space worth?", M, ry, half);
  ry = qSlot(doc, "f.", "The gap is 5 degrees with 5 small spaces in it. What "
    + "is one space worth?", M, ry, half);
  let ry2 = y;
  ry2 = qSlot(doc, "g.", "Marks go up in tens with 2 spaces in each gap. The "
    + "column is one space above 40. Read it.", M + half + 14, ry2, half);
  ry2 = qSlot(doc, "h.", "Marks go up in ones with 2 spaces in each gap. The "
    + "column is one space above 21. Read it.", M + half + 14, ry2, half);
  y = Math.max(ry, ry2) + 4;

  y = L.section(doc, "Part 3 - Half degrees", M, y, CW, C.CORE);
  y = L.instruction(doc, "When the marks go up in ones and there is one space "
    + "between them, that space is worth half a degree.", M, y, CW) + 2;
  let ty = y;
  ty = qSlot(doc, "i.", "Write these as decimals: 19 and a half, 3 and a "
    + "half, 40 and a half degrees.", M, ty, half, { label: "Decimals:" });
  let ty2 = y;
  ty2 = qLines(doc, "j.", "Is 24.5 C closer to 24 C or to 25 C? Explain your "
    + "answer.", M + half + 14, ty2, half, 2, 16);
  y = Math.max(ty, ty2);

  L.callout(doc, S2.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S2, "core");
  guardCallout(y, "S2 practice");
};

S2.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S2, "mild",
    "Your Turn (Mild) - the first one is worked out for you", top);
  y = V.stepsStrip(doc, M, y, CW, S2.steps, { size: 6.5, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 100, (d, ix, iy, iw) => {
    V.thermometer(d, ix + 26, iy + 2, 56,
      { lo: 0, hi: 20, major: 10, minor: 2, value: 15, labelSize: 6.5 });
    V.thermoBrace(d, ix + 26, iy + 2, 56, 0, 20, 0, 10, "gap = 10",
      { size: 6.5, textW: 50 });
    const ey = flowLines(d, [
      "The gap is 10 degrees and it holds 2 small spaces.",
      "10 shared between 2 spaces is 5, so one space is 5 degrees.",
      "The column is one space above 10.   10 + 5 = 15.",
    ], ix + 132, iy + 2, iw - 146, 8, 2);
    L.bold(d, "15 degrees C", ix + 132, ey + 3, iw - 146,
      { size: 11, color: C.ANSWER });
  }) + 6;

  L.bold(doc, "For each one: write what ONE small space is worth, then the "
    + "reading.", M, y, CW, { size: 8.5 });
  y += 12;

  const cell = CW / 4;
  const set = [
    { lo: 0, hi: 20, major: 10, minor: 2, value: 15 },
    { lo: 0, hi: 40, major: 20, minor: 4, value: 25 },
    { lo: 0, hi: 30, major: 10, minor: 5, value: 24 },
    { lo: 26, hi: 30, major: 1, minor: 2, value: 28.5 },
  ];
  set.forEach((spec, i) => {
    const cx = M + cell * i;
    L.bold(doc, "(" + "abcd"[i] + ")", cx + 3, y, 20, { size: 8.5 });
    V.thermometer(doc, cx + cell * 0.30, y + 12, 56, {
      lo: spec.lo, hi: spec.hi, major: spec.major, minor: spec.minor,
      value: spec.value, labelSize: 6.5,
    });
    const by = y + 12 + 56 + V.BULB_DROP;
    L.bold(doc, "one space =", cx + 4, by, cell - 10,
      { size: 7, color: C.MILD });
    L.rule(doc, cx + 4, by + 12, cell - 14, "#5A625F");
    L.bold(doc, "reading =", cx + 4, by + 17, cell - 10,
      { size: 7, color: C.MILD });
    L.rule(doc, cx + 4, by + 29, cell - 14, "#5A625F");
  });
  y += 12 + 56 + V.BULB_DROP + 36;

  L.txt(doc, "Count the SPACES, not the lines. Put a finger in each gap and "
    + "count your fingers.", M, y, CW, { size: 8, color: C.CHALK_MID });
  return guardHalf(top, y + 12, "S2 scaffold half");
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
    "Extension (Spicy) - awkward scales and designing your own", top);

  L.rrect(doc, M, y, CW, 66, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: the marks do not have to go up in tens.",
    M + 8, y + 5, CW - 16, { size: 9, color: C.BLUE });
  V.degreeLine(doc, M + 20, y + 42, CW - 150, 0, 30,
    { major: 6, minor: 2, labelSize: 7 });
  L.bold(doc, "marks every 3", M + CW - 118, y + 30, 110,
    { size: 8, color: V.WARM });
  L.txt(doc, "gap 6, two spaces in it", M + CW - 118, y + 42, 110,
    { size: 7, color: C.CHALK_MID });
  y += 74;

  L.txt(doc, "Show all of your working in your maths grid book. Write only "
    + "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "A thermometer runs 0 to 60 with a mark every 3. The "
    + "column is 2 marks above 30. What is the reading?", M, y, CW);
  y = qSlot(doc, "2.", "Design a scale for a fish tank that must show quarter "
    + "degrees between 22 and 26. Give your scale and say why it works.",
    M, y, CW, { label: "My scale:" });
  y = qSlot(doc, "3.", "Kim reads 4 spaces above 20 as 24, on a scale where "
    + "one space is 5. What went wrong, and what is the real reading?",
    M, y, CW, { label: "Reading:" });
  y = qLines(doc, "4.", "Invent a scale that would be hard to read, and "
    + "explain what makes it hard.", M, y, CW, 2, 16);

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
// Session 3 : Temperature All Around Us
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Temperature All Around Us",
  steps: ["First: mark both readings on a line.",
    "Next: draw the jump between them.",
    "Then: subtract to find the difference."],
  callout: "The difference is the jump between two readings, never the two added.",
  watchFor: "Students who ADD the two readings instead of subtracting. Send " +
    "them straight back to the jump on the line - once the arrow is drawn, " +
    "the subtraction is obvious.",
  mildAnswers: ["(a) 6 degrees, from 20 C up to 26 C   (b) 7 degrees, from " +
    "5 C up to 12 C",
    "(c) 41 C is hotter   (d) 9 C, 17 C, 30 C",
    "Both jumps should be drawn as an arrow on the printed line before the " +
    "subtraction is written."],
  coreAnswers: ["Slides and sheet, Part 1: (a) 41 C  (b) 9, 17, 30  " +
    "(c) 5 degrees  (d) 6 degrees",
    "Slides and sheet, Part 2: (e) 13 degrees C warmer  (f) 125 degrees C  " +
    "(slides also ask g: 4 C, 13 C, 22 C, 22.5 C)",
    "Sheet, Part 3: (g) 4 C, 13 C, 22 C, 22.5 C  (h) 16 degrees C  " +
    "(i) below 0 C, by 18 degrees  (j) 0 to 50 C, because a warm bath is " +
    "about 40 degrees C",
    "Slides, Part 3: (h) 16 degrees C  (i) below 0 C, by 18 degrees  " +
    "(j) 0 to 50 C",
    "Sheet, Part 4: (k) Monday 18 C, Tuesday 24 C, Wednesday 20 C. Coldest " +
    "first: Monday, Wednesday, Tuesday."],
  spicyAnswers: ["1. Thursday 18 C, Friday 24 C, Saturday 20 C. Coldest " +
    "first: Thursday, Saturday, Friday.",
    "2. It can show 21 C and 33 C. It cannot show 20 C or 25 C, because the " +
    "marks only land on multiples of 3.",
    "3. No. The marks on a 0 to 250 scale would be too far apart to read a " +
    "small change, and for weather most of the scale would never be used.",
    "4. Any correct pair, e.g. start 12 C and finish 27 C gives a 15 degree " +
    "rise; the check is that finish minus start equals the change."],
};

S3.practice = function (doc) {
  let y = pageTop(doc, S3, "core",
    "Your Turn (Core) - compare, order and find the change");
  y = V.stepsStrip(doc, M, y, CW, S3.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 116, (d, ix, iy, iw) => {
    L.bold(d, "At 6 am it was 8 C. At noon it was 21 C. How much warmer?",
      ix, iy, iw, { size: 10 });
    V.degreeLine(d, ix + 16, iy + 52, iw - 186, 0, 30,
      { major: 5, marks: [8, 21], labelSize: 7 });
    V.degreeJump(d, ix + 16, iy + 52, iw - 186, 0, 30, 8, 21,
      "difference = 13", { size: 7.5 });
    const ey = flowLines(d, [
      "1.  Mark 8 and 21 on the line.",
      "2.  Draw the jump between them.",
      "3.  21 - 8 = 13.",
    ], ix + iw - 150, iy + 20, 150, 8.5, 3);
    L.bold(d, "13 degrees C warmer", ix + iw - 150, ey + 3, 150,
      { size: 11, color: C.ANSWER });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - Compare and find the gap", M, y, CW, C.CORE);
  const half = (CW - 14) / 2;
  let ry = y;
  ry = qSlot(doc, "a.", "Which is hotter, 14 C or 41 C?", M, ry, half);
  ry = qSlot(doc, "b.", "Order these coldest first: 9 C, 30 C, 17 C.",
    M, ry, half, { label: "Order:" });
  let ry2 = y;
  ry2 = qSlot(doc, "c.", "From 10 C up to 15 C. What is the difference?",
    M + half + 14, ry2, half);
  ry2 = qSlot(doc, "d.", "From 20 C up to 26 C. What is the difference?",
    M + half + 14, ry2, half);
  y = Math.max(ry, ry2) + 4;

  y = L.section(doc, "Part 2 - Find the change", M, y, CW, C.CORE);
  y = L.instruction(doc, "Draw the jump on the line first, then write the "
    + "subtraction and the answer.", M, y, CW) + 4;
  V.blankJumpLine(doc, M + 10, y + V.JUMP_RISE, CW * 0.52, 0, 30,
    { major: 5, hint: "Use this line for question e." });
  let qy = y;
  qy = qSlot(doc, "e.", "At 7 am it was 6 C. At 2 pm it was 19 C. How much "
    + "warmer did it get?", M + CW * 0.58, qy, CW * 0.42);
  qy = qSlot(doc, "f.", "A pie leaves the oven at 190 C and cools by 65 C. "
    + "What is it now?", M + CW * 0.58, qy, CW * 0.42);
  y = Math.max(qy, y + V.JUMP_RISE + 34) + 4;

  y = L.section(doc, "Part 3 - Choose the move", M, y, CW, C.CORE);
  let ty = y;
  ty = qSlot(doc, "g.", "Order these coldest first: 22 C, 4 C, 22.5 C, 13 C.",
    M, ty, half, { label: "Order:" });
  ty = qSlot(doc, "h.", "It rose 9 C and reached 25 C. What was it before?",
    M, ty, half);
  let ty2 = y;
  ty2 = qSlot(doc, "i.", "A freezer is 22 C colder than a 4 C fridge. Is it "
    + "above or below 0 C?", M + half + 14, ty2, half);
  ty2 = qSlot(doc, "j.", "Which thermometer for a warm bath: 0 to 10, 0 to "
    + "50, or 0 to 250?", M + half + 14, ty2, half, { label: "Choose:" });
  y = Math.max(ty, ty2) + 4;

  y = L.section(doc, "Part 4 - Show your thinking", M, y, CW, C.CORE);
  L.bold(doc, "k.   Monday is 18 C. Tuesday is 6 C warmer than Monday. "
    + "Wednesday is 4 C colder than Tuesday. Order the three days, coldest "
    + "first.", M, y + 2, CW, { size: 9.5 });
  y = L.workingBox(doc, M, y + 28, CW, 78,
    "Work one step at a time. Write each day's temperature down before you "
    + "order them.");

  L.callout(doc, S3.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S3, "core");
  guardCallout(y, "S3 practice");
};

S3.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S3, "mild",
    "Your Turn (Mild) - the first jump is drawn for you", top);
  y = V.stepsStrip(doc, M, y, CW, S3.steps, { size: 6.5, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 84, (d, ix, iy, iw) => {
    L.txt(d, "From 10 C up to 15 C. How far is the jump?", ix, iy, iw,
      { size: 8.5 });
    V.degreeLine(d, ix + 14, iy + 46, iw * 0.56, 0, 30,
      { major: 5, marks: [10, 15], labelSize: 6.5 });
    V.degreeJump(d, ix + 14, iy + 46, iw * 0.56, 0, 30, 10, 15, "jump = 5",
      { size: 7 });
    L.txt(d, "15 - 10 = 5", ix + iw * 0.66, iy + 24, iw * 0.34, { size: 9 });
    L.bold(d, "5 degrees C", ix + iw * 0.66, iy + 40, iw * 0.34,
      { size: 11, color: C.ANSWER });
  }) + 6;

  L.bold(doc, "Draw the jump on each line, then write the difference.",
    M, y, CW, { size: 8.5 });
  y += 12;

  const cell = (CW - 16) / 2;
  [["From 20 C up to 26 C", 20, 26], ["From 5 C up to 12 C", 5, 12]]
    .forEach((row, i) => {
      const cx = M + (cell + 16) * i;
      L.bold(doc, "(" + "ab"[i] + ")  " + row[0], cx, y, cell, { size: 8.5 });
      V.degreeLine(doc, cx + 10, y + 30, cell - 24, 0, 30,
        { major: 5, labelSize: 6.5 });
      V.answerRule(doc, cx, y + 48, cell - 6, "Difference:",
        { labelW: 58, size: 8 });
    });
  y += 70;

  const bench = [["0 C", "ice"], ["20 C", "a room"], ["37 C", "your body"],
    ["100 C", "boiling"]];
  V.benchmarkStrip(doc, M, y, CW, bench, { h: 30, valueSize: 9.5, size: 6.5 });
  y += 34;

  L.txt(doc, "(c)  Which is hotter, 14 C or 41 C?  ____      (d)  Order "
    + "coldest first: 9 C, 30 C, 17 C.  ____________", M, y, CW, { size: 8.5 });
  return guardHalf(top, y + 16, "S3 scaffold half");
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
    "Extension (Spicy) - multi-step problems and justifying", top);

  L.rrect(doc, M, y, CW, 68, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: chain the changes. Work one step at a time and write "
    + "each result down.", M + 8, y + 5, CW - 16, { size: 9, color: C.BLUE });
  L.txt(doc, "Monday 18 C.   Tuesday is 6 C warmer than Monday, so 18 + 6 = "
    + "24 C.   Wednesday is 4 C colder than Tuesday, so 24 - 4 = 20 C.",
    M + 8, y + 22, CW - 16, { size: 8.5 });
  L.bold(doc, "Now you have all three, you can order them.",
    M + 8, y + 48, CW - 16, { size: 8.5, color: C.ANSWER });
  y += 76;

  L.txt(doc, "Show all of your working in your maths grid book. Write only "
    + "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Thursday is 18 C. Friday is 6 C warmer. Saturday is "
    + "4 C colder than Friday. Order the three days, coldest first.",
    M, y, CW, { label: "Order:" });
  y = qSlot(doc, "2.", "A thermometer runs 0 to 60 with a mark every 3. Give "
    + "two readings it can show and two it cannot.", M, y, CW,
    { label: "Answers:" });
  y = qLines(doc, "3.", "Sam says a 0 to 250 C thermometer is best because it "
    + "measures the most. Is he right? Justify your answer.", M, y, CW, 2, 16);
  y = qSlot(doc, "4.", "Invent a morning and afternoon temperature with a "
    + "rise of exactly 15 degrees, then check your pair.", M, y, CW,
    { label: "My pair:" });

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
// Answer key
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
  y = tierBlock(doc, y, "Core - the Your Turn slides and Practice sheet  "
    + "(Levels 3 and 4)", C.CORE, S.coreAnswers);
  y = tierBlock(doc, y, "Spicy - Extension  (Level 5)", C.SPICY, S.spicyAnswers);

  const wfH = L.measure(doc, S.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24,
    { size: 10, color: C.SPICY });
  L.txt(doc, S.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;

  L.txt(doc, "The Core answers above cover both the Your Turn slides and the "
    + "printed Practice sheet - the sheet carries the same task with more "
    + "questions and more working space.", M, y, CW,
    { size: 8.5, color: C.CHALK_MID });
  y += 28;

  L.callout(doc, S.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S, "key");
  guardCallout(y, "S" + S.n + " answer key");
}

// ===========================================================================
// Build
// ===========================================================================

const JOBS = [];
[S1, S2, S3].forEach((S) => {
  JOBS.push(["Session " + S.n + " " + PRACTICE_NAME[S.n] + ".pdf",
    (d) => S.practice(d)]);
  JOBS.push(["Session " + S.n + " Enabling Scaffold.pdf", (d) => S.scaffold(d)]);
  JOBS.push(["Session " + S.n + " Extension.pdf", (d) => S.extension(d)]);
  JOBS.push(["Session " + S.n + " Answer Key.pdf", (d) => answerKey(d, S)]);
});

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
