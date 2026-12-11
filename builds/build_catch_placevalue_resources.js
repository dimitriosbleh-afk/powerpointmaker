/**
 * Term 4 Week 2 - Number: Place Value (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Term4_Week2_Number_PlaceValue/
 *              "Sessions 1-5, Week 2 -  Number_ Place Value.pptx"
 *
 * Four sheets per session, each one lifted from that session's two Your Turn
 * slides and their green / yellow / red bands:
 *
 *   Session N ... Practice        Core   the yellow band, but longer: more
 *                                        questions, real working space, and a
 *                                        third part the slide has no room for
 *   Session N Enabling Scaffold   Mild   pitched on the Level 2 descriptors
 *                                        (VC2M2N01/N02), models pre-drawn,
 *                                        two-up
 *   Session N Extension           Spicy  pitched on the Level 5 descriptor
 *                                        (VC2M5N01, decimals past two places),
 *                                        two-up, working in the grid book
 *   Session N Answer Key          teacher, all three tiers plus Watch for
 *
 * Usage:  node builds/build_catch_placevalue_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const V = require("./_catch_pv_ws_vis.js");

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

const HTO = ["H", "T", "O"];
const THTO = ["Th", "H", "T", "O"];
const BIG = ["TTh", "Th", "H", "T", "O"];
const DEC = ["O", ".", "t", "h"];

const OUT = path.join(__dirname, "..", "output",
  "CATCH_Term4_Week2_Number_PlaceValue", "Resources");

// Must match PRACTICE_NAME in builds/_pv_common.py - the deck's Explore slide
// hyperlinks to these filenames.
const PRACTICE_NAME = {
  1: "Session 1 Renaming Numbers Practice",
  2: "Session 2 Beyond 10 000 Practice",
  3: "Session 3 Odd and Even Practice",
  4: "Session 4 Tenths and Hundredths Practice",
  5: "Session 5 Review and Apply Practice",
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

function halfTop(doc, S, subtitle, top, tier) {
  let y = L.header(doc, {
    title: "Session " + S.n + " - " + S.topic,
    subtitle: subtitle, tier: tier || "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  return y + 15;
}

function flowLines(doc, lines, x, y, w, size, gap) {
  let cy = y;
  lines.forEach((line) => {
    const h = L.measure(doc, line, w, { size: size });
    L.txt(doc, line, x, cy, w, { size: size });
    cy += h + (gap == null ? 4 : gap);
  });
  return cy;
}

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

function qLines(doc, tag, prompt, x, y, w, lines, gap) {
  L.bold(doc, tag, x, y, 18, { size: 9.5 });
  const h = L.measure(doc, prompt, w - 20, { size: 9.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 20, y, w - 20, { size: 9.5 });
  return L.writingLines(doc, x + 20, y + h + 1, w - 20, lines, gap || 18);
}

/**
 * Practice sheets run shorter than the page. Rather than leave the tail blank,
 * hand the space back as ruled working room above the callout.
 */
function fillWorking(doc, y, label) {
  const h = CALLOUT_Y - 12 - y;
  if (h < 56) return y;
  L.workingBox(doc, M, y, CW, h, label || "Working space - show how you know");
  return y + h;
}

/** The green "Like this:" model row every scaffold opens with. */
function modelBox(doc, x, y, w, h, draw) {
  L.rrect(doc, x, y, w, h, 4, V.PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", x + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  draw(doc, x + 8, y + 17, w - 16, h - 24);
  return y + h;
}

// ===========================================================================
// Session 1 : Renaming Numbers and the Job of Zero
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Renaming Numbers",
  steps: ["First: draw the chart.", "Next: break a bigger place into smaller.",
    "Then: count them all."],
  callout: "Renaming changes the grouping, not the amount.",
  watchFor: "Students who answer \"how many tens are in 245\" with 4. They " +
    "have read the digit in the tens column and stopped, instead of counting " +
    "the 2 hundreds as 20 tens as well.",
  mildAnswers: ["a) 362 = 36 tens and 2 ones. 475 = 47 tens and 5 ones. " +
    "208 = 20 tens and 8 ones.",
    "b) The zero holds the tens place open, so the 2 stays in the hundreds " +
    "column. Without it, 208 would read as 28."],
  coreAnswers: ["Part 1: (a) 300  (b) 0  (c) 7  (d) 70",
    "Part 2: 1. 38 tens and 4 ones. 2. Any two of: 61 tens and 5 ones; " +
    "6 hundreds, 1 ten and 5 ones; 5 hundreds and 115 ones. 3. 12 hundreds, " +
    "3 tens and 6 ones. 4. 12 hundreds and 36 ones.",
    "Part 3: 5. 603 - the zero holds the tens place open. 6. Anna has written " +
    "5 tens instead of 5 hundreds. The number is 500."],
  spicyAnswers: ["1. 3.7 is 37 tenths, or 370 hundredths.",
    "2. 1 one and 256 thousandths. The 6 is worth 6 thousandths.",
    "3. 2.4, 2.405, 2.45.",
    "4. Any answer that renames all three to the same place before comparing, " +
    "e.g. 2 400, 2 405 and 2 450 thousandths."],
  watchFor: "Students who answer \"how many tens are in 245\" with 4. They " +
    "have read the digit in the tens column and stopped, instead of counting " +
    "the 2 hundreds as 20 tens as well."
};

S1.practice = function (doc) {
  let y = pageTop(doc, S1, "core",
    "Your Turn (Core) - what each digit is worth, and renaming");
  y = V.stepsStrip(doc, M, y, CW, S1.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 116, (d, ix, iy, iw) => {
    V.chart(d, ix + 6, iy + 2, HTO, { values: [["4", "7", "6"]], colW: 30,
      headH: 14, rowH: 24, size: 14 });
    L.bold(d, "Rename 476 as tens and ones", ix + 122, iy + 2, iw - 136,
      { size: 10.5 });
    const ey = flowLines(d, [
      "1.  4 hundreds is 40 tens.",
      "2.  40 tens and the 7 tens already there is 47 tens.",
      "3.  The 6 ones do not move.",
    ], ix + 122, iy + 18, iw - 136, 9);
    L.bold(d, "476 = 47 tens and 6 ones", ix + 122, ey + 3, iw - 136,
      { size: 12.5, color: C.ANSWER });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - What is the ringed digit worth?", M, y, CW,
    C.CORE);
  y = L.instruction(doc, "Write the whole value, not just the digit.", M, y, CW)
    + 4;
  const cell = CW / 4;
  [["362", 0], ["508", 1], ["947", 2], ["870", 1]].forEach((q, i) => {
    const bx = M + cell * i;
    L.bold(doc, "(" + "abcd"[i] + ")", bx, y, 20, { size: 9 });
    const parts = V.numeral(doc, bx + 22, y, q[0], { headers: HTO, size: 18 });
    doc.save().roundedRect(parts.xs[q[1]] - 3, y - 4, parts.digitW + 6, 22, 4)
      .lineWidth(1.2).strokeColor(C.RED).stroke().restore();
    L.bold(doc, "worth", bx, y + 34, 34, { size: 9, nowrap: true });
    L.rule(doc, bx + 36, y + 44, cell - 50, "#5A625F");
  });
  y += 58;

  y = L.section(doc, "Part 2 - Rename each number", M, y, CW, C.CORE);
  y = L.instruction(doc, "Draw a chart first, then write the renaming " +
    "underneath it.", M, y, CW) + 4;
  const half = (CW - 16) / 2;
  let ry = y;
  ry = qSlot(doc, "1.", "Rename 384 as tens and ones.", M, ry, half);
  ry = qSlot(doc, "2.", "Rename 615 in two different ways.", M, ry, half);
  let ry2 = y;
  ry2 = qSlot(doc, "3.", "Rename 1 236 as hundreds, tens and ones.",
    M + half + 16, ry2, half);
  ry2 = qSlot(doc, "4.", "Now rename 1 236 as hundreds and ones.",
    M + half + 16, ry2, half);
  y = Math.max(ry, ry2) + 4;
  L.workingBox(doc, M, y, CW, 62, "Draw your charts here");
  y += 70;

  y = L.section(doc, "Part 3 - The job of zero", M, y, CW, C.CORE);
  y = qLines(doc, "5.", "Write the number with 6 hundreds, 0 tens and 3 ones. " +
    "What job is the zero doing?", M, y, CW, 2, 18);
  y = qLines(doc, "6.", "Anna writes 5 hundreds and 0 ones as 50. Explain her " +
    "mistake and write the correct number.", M, y, CW, 2, 18);

  y = fillWorking(doc, y + 6);
  L.callout(doc, S1.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S1, "core");
  guardCallout(y, "S1 practice");
};

S1.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S1, "Your Turn (Mild) - the first one is done for you",
    top);
  y = V.stepsStrip(doc, M, y, CW, S1.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 76, (d, ix, iy, iw) => {
    V.blockGroup(d, ix + 4, iy + 2, { H: 2, T: 4, O: 5 },
      { cell: 2.4, labelSize: 6 });
    L.txt(d, "245 blocks. Break both hundreds into tens and count them all.",
      ix + 150, iy + 4, iw - 164, { size: 8.5 });
    L.bold(d, "245 = 24 tens and 5 ones", ix + 150, iy + 28, iw - 164,
      { size: 10, color: C.ANSWER });
  }) + 6;

  y = V.wordBank(doc, M, y, CW, ["tens", "hundreds", "ones"], { h: 21 }) + 6;

  L.bold(doc, "a)  Fill in the chart, then finish the renaming.", M, y, CW,
    { size: 9 });
  y += 12;
  const cell = CW / 3;
  [["362", "36 tens and ____ ones"], ["475", "____ tens and 5 ones"],
    ["208", "____ tens and 8 ones"]].forEach((q, i) => {
    const bx = M + cell * i;
    V.chart(doc, bx + 22, y, HTO, { values: [q[0].split("")], colW: 28,
      headH: 13, rowH: 22, size: 13 });
    L.bold(doc, "(" + "abc"[i] + ")", bx, y + 4, 20, { size: 8.5 });
    L.bold(doc, q[1], bx + 4, y + 44, cell - 12, { size: 8.5 });
    L.rule(doc, bx + 4, y + 62, cell - 16, "#5A625F");
  });
  y += 74;

  L.bold(doc, "b)  What job is the zero doing in 208?", M, y, CW, { size: 9 });
  L.rule(doc, M + 8, y + 26, CW - 16, "#5A625F");
  return guardHalf(top, y + 34, "S1 scaffold half");
};

S1.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S1, "Extension (Spicy) - renaming past the point", top,
    "spicy");

  L.rrect(doc, M, y, CW, 74, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: renaming works on both sides of the point.",
    M + 8, y + 5, CW - 16, { size: 9, color: C.BLUE });
  V.chart(doc, M + 12, y + 20, ["O", ".", "t", "h"], {
    values: [["2", ".", "4", "5"]], colW: 26, headH: 13, rowH: 22, size: 13 });
  flowLines(doc, [
    "Each place is ten times the one on its right.",
    "So 1 tenth is 10 hundredths, and 4 tenths is 40 hundredths.",
    "2.45 is 2 ones and 45 hundredths.",
  ], M + 130, y + 22, CW - 144, 8.5, 3);
  y += 82;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Rename 3.7 as tenths, then as hundredths.", M, y, CW);
  y = qSlot(doc, "2.", "Rename 1.256 as ones and thousandths. What is the 6 " +
    "worth?", M, y, CW);
  y = qSlot(doc, "3.", "Order 2.4, 2.45 and 2.405 from smallest to largest.",
    M, y, CW, { label: "Order:" });
  y = qLines(doc, "4.", "Explain how you knew where 2.405 belonged.", M, y, CW,
    2, 16);

  return guardHalf(top, y + 4, "S1 extension half");
};

// ===========================================================================
// Session 2 : Numbers Beyond 10 000
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Numbers Beyond 10 000",
  steps: ["First: say it in pieces.", "Next: write the biggest piece.",
    "Then: fill every column to its right."],
  callout: "A column with nothing in it still gets a zero.",
  watchFor: "Numerals with missing zeros - 528 written for fifty-two thousand " +
    "and eight. The student has heard the words but not counted the columns. " +
    "Make them draw the chart before they write.",
  mildAnswers: ["a) 362 = three hundred and sixty-two. 4 205 = four " +
    "thousand, two hundred and five. 2 609 = two thousand, six hundred and " +
    "nine.",
    "b) Chart reads 3 / 0 / 4 / 0. Numeral: 3 040."],
  coreAnswers: ["Part 1: 1. four thousand, two hundred and five. 2. 2 609. " +
    "3. 52 008. 4. seventy-one thousand, three hundred and six.",
    "Part 2: 12 750, 24 500, 38 000, 51 200. On the line: 12 750 just past " +
    "10 000, 24 500 just under halfway to 30 000, 38 000 near 40 000, 51 200 " +
    "just past 50 000.",
    "Part 3: 5. Seats in a car - the exact number, no estimate needed. " +
    "Students at assembly - nearest hundred. People at a concert - " +
    "nearest thousand. 6. About 270 lollies, estimated to the nearest ten."],
  spicyAnswers: ["1. 3.07, 3.7, 3.702, 3.72.",
    "2. 3.702 sits just past 3.7; 3.75 is halfway; 3.78 is close to 3.8.",
    "3. The 3.72 m jump. 3.72 is 72 hundredths; 3.702 is 70 hundredths and " +
    "2 thousandths, which is less."],
  watchFor: "Numerals with missing zeros - 528 written for fifty-two thousand " +
    "and eight. The student has heard the words but not counted the columns. " +
    "Make them draw the chart before they write."
};

S2.practice = function (doc) {
  let y = pageTop(doc, S2, "core",
    "Your Turn (Core) - reading, writing, ordering and estimating");
  y = V.stepsStrip(doc, M, y, CW, S2.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 112, (d, ix, iy, iw) => {
    V.chart(d, ix + 4, iy + 2, BIG, { values: [["6", "3", "0", "4", "0"]],
      colW: 27, headH: 13, rowH: 23, size: 13, headSize: 6.5 });
    L.bold(d, "Write sixty-three thousand and forty", ix + 150, iy + 2,
      iw - 164, { size: 10.5 });
    const ey = flowLines(d, [
      "1.  Biggest piece first: sixty-three thousand.",
      "2.  Fill every column to its right.",
      "3.  A column with nothing in it gets a zero.",
    ], ix + 150, iy + 18, iw - 164, 9);
    L.bold(d, "63 040", ix + 150, ey + 3, iw - 164,
      { size: 13, color: C.ANSWER });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - Read and write", M, y, CW, C.CORE);
  const half = (CW - 16) / 2;
  let ry = y + 2;
  ry = qSlot(doc, "1.", "Write 4 205 in words.", M, ry, half);
  ry = qSlot(doc, "2.", "Write \"two thousand, six hundred and nine\" as a " +
    "numeral.", M, ry, half);
  let ry2 = y + 2;
  ry2 = qSlot(doc, "3.", "Write fifty-two thousand and eight as a numeral.",
    M + half + 16, ry2, half);
  ry2 = qSlot(doc, "4.", "Write 71 306 in words.", M + half + 16, ry2, half);
  y = Math.max(ry, ry2) + 6;

  y = L.section(doc, "Part 2 - Order them", M, y, CW, C.CORE);
  y = L.instruction(doc, "Mark each number on the line, then write them in " +
    "order underneath.", M, y, CW) + 2;
  L.bold(doc, "38 000        12 750        51 200        24 500", M, y,
    CW, { size: 11, color: C.BLUE, align: "center" });
  y += 20;
  y = V.numberLine(doc, M + 14, y + 6, CW - 28, 10000, 60000, 10000,
    { labelSize: 8, labels: ["10 000", "20 000", "30 000", "40 000",
      "50 000", "60 000"] }) + 2;
  L.bold(doc, "In order, smallest to largest:", M, y, 160, { size: 9,
    nowrap: true });
  L.rule(doc, M + 165, y + 10, CW - 165, "#5A625F");
  y += 26;

  y = L.section(doc, "Part 3 - Estimating sensibly", M, y, CW, C.CORE);
  y = qLines(doc, "5.", "Which place would you estimate each of these to? " +
    "Seats in a car; students at assembly; people at a concert.", M, y, CW, 2,
  18);
  y = qLines(doc, "6.", "A jar holds about 30 lollies. About how many are in " +
    "9 jars? Say which place you estimated to.", M, y, CW, 2, 18);

  y = fillWorking(doc, y + 6);
  L.callout(doc, S2.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S2, "core");
  guardCallout(y, "S2 practice");
};

S2.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S2, "Your Turn (Mild) - the chart is drawn for you", top);
  y = V.stepsStrip(doc, M, y, CW, S2.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 72, (d, ix, iy, iw) => {
    V.chart(d, ix + 4, iy + 2, HTO, { values: [["3", "6", "2"]], colW: 28,
      headH: 13, rowH: 22, size: 13 });
    L.txt(d, "Read the columns: 3 hundreds, 6 tens, 2 ones.", ix + 100,
      iy + 4, iw - 114, { size: 8.5 });
    L.bold(d, "three hundred and sixty-two", ix + 100, iy + 26, iw - 114,
      { size: 10, color: C.ANSWER });
  }) + 6;

  L.bold(doc, "a)  Read each chart, then write the number in words.", M, y, CW,
    { size: 9 });
  y += 12;
  const cell = CW / 3;
  [["362", ""], ["4205", ""], ["2609", ""]].forEach((q, i) => {
    const bx = M + cell * i;
    const heads = q[0].length === 4 ? THTO : HTO;
    V.chart(doc, bx + 22, y, heads, { values: [q[0].split("")], colW: 26,
      headH: 13, rowH: 22, size: 13 });
    L.bold(doc, "(" + "abc"[i] + ")", bx, y + 4, 20, { size: 8.5 });
    L.rule(doc, bx + 4, y + 52, cell - 16, "#5A625F");
    L.rule(doc, bx + 4, y + 70, cell - 16, "#5A625F");
  });
  y += 82;

  L.bold(doc, "b)  Fill in the chart for \"three thousand and forty\", then " +
    "write the numeral.", M, y, CW, { size: 9 });
  y += 12;
  V.chart(doc, M + 8, y, THTO, { colW: 30, headH: 13, rowH: 24, size: 14 });
  L.bold(doc, "Numeral:", M + 150, y + 16, 52, { size: 9, nowrap: true });
  L.rule(doc, M + 204, y + 28, CW - 220, "#5A625F");
  return guardHalf(top, y + 48, "S2 scaffold half");
};

S2.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S2, "Extension (Spicy) - ordering decimals", top,
    "spicy");

  L.rrect(doc, M, y, CW, 68, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: comparing decimals place by place.", M + 8, y + 5,
    CW - 16, { size: 9, color: C.BLUE });
  V.numberLine(doc, M + 14, y + 34, 200, 3.7, 3.8, 0.05,
    { decimals: 2, labelSize: 7, minor: 5 });
  flowLines(doc, [
    "Compare the tenths first, then the hundredths, then the thousandths.",
    "More digits does not mean a bigger number.",
    "3.702 sits just past 3.7, not past 3.72.",
  ], M + 232, y + 20, CW - 246, 8.5, 3);
  y += 76;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Order 3.7, 3.07, 3.702 and 3.72 from smallest to " +
    "largest.", M, y, CW, { label: "Order:" });
  y = qSlot(doc, "2.", "Draw a number line from 3.7 to 3.8 and place 3.75, " +
    "3.702 and 3.78 on it.", M, y, CW, { label: "Done:" });
  y = qLines(doc, "3.", "Two long jumps measure 3.72 m and 3.702 m. Which is " +
    "longer, and how do you know?", M, y, CW, 2, 16);

  return guardHalf(top, y + 4, "S2 extension half");
};

// ===========================================================================
// Session 3 : Odd and Even Numbers
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Odd and Even Numbers",
  steps: ["First: cover all but the ones digit.", "Next: check the two lists.",
    "Then: write odd or even."],
  callout: "Only the ones digit decides. Every other place shares evenly.",
  watchFor: "Students who answer from the first digit rather than the last - " +
    "1 004 called odd because of the 1. Cover the number with a card and " +
    "leave only the ones digit showing.",
  mildAnswers: ["a) 6 even, 9 odd, 12 even, 15 odd",
    "The 9 and the 15 each finish with one counter that has no partner.",
    "b) Any even number, drawn as complete pairs with nothing left over."],
  coreAnswers: ["Part 1: (a) 47 odd  (b) 130 even  (c) 296 even  " +
    "(d) 815 odd  (e) 1 004 even",
    "Part 2: 1. Any three of 62, 64, 66, 68. 2. 8 253 is odd - the ones digit " +
    "is 3. 3. 24 + 36 = 60, even. 4. Odd + even is always odd.",
    "Part 3: 5. Ali is wrong. 3 + 5 = 8, which is even, but adding the odd 7 " +
    "makes 15, which is odd. 6. Two sets of counters, each with one left " +
    "over; the two leftovers pair up, so nothing is left."],
  spicyAnswers: ["1. Two of the three leftovers pair up, then the third has " +
    "no partner - so the total is always odd.",
    "2. 3.6 is not a whole number of ones, so there is nothing to share into " +
    "twos. Odd and even describe whole numbers only.",
    "3. 0.25, 0.375, 0.4. The 0.25 is 25 hundredths - an odd number of " +
    "hundredths."],
  watchFor: "Students who answer from the first digit rather than the last - " +
    "1 004 called odd because of the 1. Cover the number with a card and " +
    "leave only the ones digit showing."
};

S3.practice = function (doc) {
  let y = pageTop(doc, S3, "core",
    "Your Turn (Core) - odd or even, and the patterns in adding");
  y = V.stepsStrip(doc, M, y, CW, S3.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 110, (d, ix, iy, iw) => {
    const parts = V.numeral(d, ix + 20, iy + 6, "5382",
      { headers: THTO, size: 18 });
    doc.save().roundedRect(parts.xs[3] - 3, iy + 2, parts.digitW + 6, 22, 4)
      .lineWidth(1.2).strokeColor(C.RED).stroke().restore();
    L.bold(d, "Is 5382 odd or even?", ix + 190, iy + 2, iw - 204,
      { size: 10.5 });
    const ey = flowLines(d, [
      "1.  Cover everything except the ones digit.",
      "2.  The ones digit is 2.",
      "3.  2 is on the even list.",
    ], ix + 190, iy + 18, iw - 204, 9);
    L.bold(d, "5382 is EVEN", ix + 190, ey + 3, iw - 204,
      { size: 12.5, color: C.ANSWER });
    V.digitStrip(d, ix + 2, iy + 40, 175, ["0", "2", "4", "6", "8"], "Even",
      C.MILD, { h: 19 });
    V.digitStrip(d, ix + 2, iy + 63, 175, ["1", "3", "5", "7", "9"], "Odd",
      C.SPICY, { h: 19 });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - Odd or even?", M, y, CW, C.CORE);
  y = L.instruction(doc, "Ring the ones digit on each number, then write odd " +
    "or even.", M, y, CW) + 4;
  const cell = CW / 5;
  ["47", "130", "296", "815", "1004"].forEach((n, i) => {
    const bx = M + cell * i;
    L.bold(doc, "(" + "abcde"[i] + ")  " + n, bx, y, cell - 8, { size: 12 });
    L.rule(doc, bx, y + 26, cell - 14, "#5A625F");
  });
  y += 44;

  y = L.section(doc, "Part 2 - Numbers and patterns", M, y, CW, C.CORE);
  const half = (CW - 16) / 2;
  let ry = y + 2;
  ry = qSlot(doc, "1.", "Write three even numbers between 60 and 70.",
    M, ry, half);
  ry = qSlot(doc, "2.", "Is 8 253 odd or even? How do you know?", M, ry, half);
  let ry2 = y + 2;
  ry2 = qSlot(doc, "3.", "Will 24 + 36 be odd or even? Predict, then check.",
    M + half + 16, ry2, half);
  ry2 = qSlot(doc, "4.", "Test odd + even three times. Always the same?",
    M + half + 16, ry2, half);
  y = Math.max(ry, ry2) + 6;

  y = L.section(doc, "Part 3 - Explain the pattern", M, y, CW, C.CORE);
  y = qLines(doc, "5.", "Ali says 3 + 5 + 7 is even because odd plus odd is " +
    "even. Is Ali right? Explain.", M, y, CW, 2, 18);
  y = qLines(doc, "6.", "Draw counters to show why odd plus odd is always " +
    "even.", M, y, CW, 2, 18);

  y = fillWorking(doc, y + 6, "Working space - draw your counters here");
  L.callout(doc, S3.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S3, "core");
  guardCallout(y, "S3 practice");
};

S3.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S3, "Your Turn (Mild) - the counters are drawn for you",
    top);
  y = V.stepsStrip(doc, M, y, CW, S3.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 66, (d, ix, iy, iw) => {
    V.pairDots(d, ix + 6, iy + 4, 8, { dot: 7, perRow: 4 });
    L.txt(d, "8 counters make 4 pairs, with nothing left over.", ix + 130,
      iy + 2, iw - 144, { size: 8.5 });
    L.bold(d, "8 is EVEN", ix + 130, iy + 24, iw - 144,
      { size: 10, color: C.ANSWER });
  }) + 6;

  y = V.digitStrip(doc, M, y, CW / 2 - 4, ["0", "2", "4", "6", "8"],
    "Even ends in", C.MILD, { h: 20 });
  V.digitStrip(doc, M + CW / 2 + 4, y - 20, CW / 2 - 4,
    ["1", "3", "5", "7", "9"], "Odd ends in", C.SPICY, { h: 20 });
  y += 8;

  L.bold(doc, "a)  Pair up the counters, then ring ODD or EVEN.", M, y, CW,
    { size: 9 });
  y += 12;
  const cell = CW / 4;
  [6, 9, 12, 15].forEach((n, i) => {
    const bx = M + cell * i;
    L.bold(doc, "(" + "abcd"[i] + ")  " + n, bx, y, cell - 8, { size: 9 });
    V.pairDots(doc, bx + 4, y + 14, n, { dot: 6, perRow: 3 });
    L.bold(doc, "ODD      EVEN", bx, y + 62, cell - 10,
      { size: 8.5, color: C.BLUE, nowrap: true });
  });
  y += 80;

  L.bold(doc, "b)  Draw counters for an even number of your own, then write " +
    "the number.", M, y, CW, { size: 9 });
  V.drawBox(doc, M, y + 14, CW * 0.55, 34, "draw the pairs here");
  L.bold(doc, "Number:", M + CW * 0.58, y + 24, 48, { size: 9, nowrap: true });
  L.rule(doc, M + CW * 0.58 + 50, y + 34, CW * 0.42 - 50, "#5A625F");
  return guardHalf(top, y + 56, "S3 scaffold half");
};

S3.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S3, "Extension (Spicy) - proving a pattern", top,
    "spicy");

  L.rrect(doc, M, y, CW, 70, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: proving a pattern, not just noticing it.",
    M + 8, y + 5, CW - 16, { size: 9, color: C.BLUE });
  V.pairDots(doc, M + 14, y + 22, 5, { dot: 6, perRow: 3 });
  V.pairDots(doc, M + 90, y + 22, 7, { dot: 6, perRow: 3 });
  flowLines(doc, [
    "Every odd number has exactly one counter left over.",
    "Put two odd numbers together and those two leftovers pair up.",
    "So odd plus odd is ALWAYS even - not just sometimes.",
  ], M + 180, y + 20, CW - 194, 8.5, 3);
  y += 78;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qLines(doc, "1.", "Explain why the sum of three odd numbers is always " +
    "odd. Use counters in your explanation.", M, y, CW, 2, 16);
  y = qLines(doc, "2.", "Odd and even only work for whole numbers. Use 3.6 to " +
    "explain why.", M, y, CW, 2, 16);
  y = qSlot(doc, "3.", "Order 0.25, 0.4 and 0.375. Which is made of an odd " +
    "number of hundredths?", M, y, CW, { label: "Order:" });

  return guardHalf(top, y + 4, "S3 extension half");
};

// ===========================================================================
// Session 4 : Tenths and Hundredths
// ===========================================================================

const S4 = {
  n: 4,
  topic: "Tenths and Hundredths",
  steps: ["First: count whole columns.", "Next: count leftover squares.",
    "Then: write the decimal."],
  callout: "Ten hundredths make one tenth. Fill whole columns first.",
  watchFor: "Students who say 0.45 is bigger than 0.5 because it has more " +
    "digits. That is a whole-number rule and it does not hold past the point. " +
    "Send them back to the hundred grid.",
  mildAnswers: ["a) 0.2, 0.4, 0.6, 0.8",
    "b) Three pieces shaded, written as 0.3."],
  coreAnswers: ["Part 1: (a) 0.2  (b) 0.5  (c) 0.7  (d) 0.9",
    "Part 2: 1. 0.6 and 0.06. 2. The 4 is 4 tenths, the 7 is 7 hundredths. " +
    "3. 0.8 = 80 hundredths. 4. 0.65 = 65 hundredths.",
    "Part 3: 5. 3 dollars and 45 cents. The 4 is 4 tenths of a dollar (40c), " +
    "the 5 is 5 hundredths of a dollar (5c). 6. 0.7 m is longer - 70 " +
    "hundredths against 68 hundredths."],
  spicyAnswers: ["1. 2 ones, 4 tenths, 0 hundredths and 8 thousandths.",
    "2. 0.405, 0.45, 0.5, 0.54.",
    "3. 0.405 sits just past 0.4; 0.45 is halfway; 0.48 is closer to 0.5."],
  watchFor: "Students who say 0.45 is bigger than 0.5 because it has more " +
    "digits. That is a whole-number rule and it does not hold past the point. " +
    "Send them back to the hundred grid."
};

S4.practice = function (doc) {
  let y = pageTop(doc, S4, "core",
    "Your Turn (Core) - reading, writing and renaming decimals");
  y = V.stepsStrip(doc, M, y, CW, S4.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 146, (d, ix, iy, iw) => {
    V.hundredthsGrid(d, ix + 8, iy + 2, 66, { tenths: 3, hundredths: 4 });
    L.bold(d, "Write the decimal", ix + 96, iy + 2, iw - 110, { size: 10.5 });
    const ey = flowLines(d, [
      "1.  Count whole columns: 3. That is 3 tenths.",
      "2.  Count leftover squares: 4. That is 4 hundredths.",
      "3.  Write it in a chart, then as a decimal.",
    ], ix + 96, iy + 18, iw - 110, 9);
    V.chart(d, ix + 96, ey + 2, DEC, { values: [["0", ".", "3", "4"]],
      colW: 24, headH: 12, rowH: 20, size: 12 });
    L.bold(d, "0.34", ix + 220, ey + 12, iw - 234,
      { size: 13, color: C.ANSWER });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - Tenths on a bar", M, y, CW, C.CORE);
  y = L.instruction(doc, "Count the shaded pieces and write the decimal.",
    M, y, CW) + 4;
  const cell = CW / 4;
  [2, 5, 7, 9].forEach((shaded, i) => {
    const bx = M + cell * i;
    L.bold(doc, "(" + "abcd"[i] + ")", bx, y, 20, { size: 9 });
    V.tenthsBar(doc, bx + 4, y + 14, cell - 20, 14, shaded);
    L.bold(doc, "0.", bx + 4, y + 34, 14, { size: 11, nowrap: true });
    L.rule(doc, bx + 18, y + 46, cell - 34, "#5A625F");
  });
  y += 60;

  y = L.section(doc, "Part 2 - Hundredths as well", M, y, CW, C.CORE);
  const half = (CW - 16) / 2;
  let ry = y + 2;
  ry = qSlot(doc, "1.", "Write the decimal for 6 tenths, and for 6 hundredths.",
    M, ry, half);
  ry = qSlot(doc, "2.", "What is each digit worth in 0.47?", M, ry, half);
  let ry2 = y + 2;
  ry2 = qSlot(doc, "3.", "Rename 0.8 as hundredths.", M + half + 16, ry2, half);
  ry2 = qSlot(doc, "4.", "Rename 0.65 as hundredths.", M + half + 16, ry2,
    half);
  y = Math.max(ry, ry2) + 6;

  y = L.section(doc, "Part 3 - Money and measures", M, y, CW, C.CORE);
  y = qLines(doc, "5.", "Write $3.45 as dollars and cents, then say what the " +
    "4 and the 5 are worth.", M, y, CW, 2, 18);
  y = qLines(doc, "6.", "Which is longer, 0.7 m or 0.68 m? Draw a grid for " +
    "each to prove it.", M, y, CW, 2, 18);

  y = fillWorking(doc, y + 6, "Working space - draw your grids here");
  L.callout(doc, S4.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S4, "core");
  guardCallout(y, "S4 practice");
};

S4.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S4, "Your Turn (Mild) - the bars are drawn for you",
    top);
  y = V.stepsStrip(doc, M, y, CW, S4.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 66, (d, ix, iy, iw) => {
    V.tenthsBar(d, ix + 4, iy + 6, 150, 16, 3);
    L.txt(d, "3 of the 10 equal pieces are shaded.", ix + 168, iy + 2,
      iw - 182, { size: 8.5 });
    L.bold(d, "three tenths = 0.3", ix + 168, iy + 24, iw - 182,
      { size: 10, color: C.ANSWER });
  }) + 6;

  y = V.wordBank(doc, M, y, CW, ["tenths", "hundredths", "0.1", "0.01"],
    { h: 21 }) + 6;

  L.bold(doc, "a)  Count the shaded pieces and write the decimal.", M, y, CW,
    { size: 9 });
  y += 12;
  const cell = CW / 4;
  [2, 4, 6, 8].forEach((shaded, i) => {
    const bx = M + cell * i;
    L.bold(doc, "(" + "abcd"[i] + ")", bx, y, 20, { size: 8.5 });
    V.tenthsBar(doc, bx + 2, y + 12, cell - 18, 14, shaded);
    L.bold(doc, "0.", bx + 2, y + 32, 14, { size: 10.5, nowrap: true });
    L.rule(doc, bx + 16, y + 44, cell - 32, "#5A625F");
  });
  y += 58;

  L.bold(doc, "b)  Shade 3 tenths on this bar, then write the decimal.", M, y,
    CW, { size: 9 });
  V.tenthsBar(doc, M + 4, y + 14, 190, 18, 0);
  L.bold(doc, "Decimal:", M + 210, y + 20, 50, { size: 9, nowrap: true });
  L.rule(doc, M + 262, y + 32, CW - 278, "#5A625F");
  return guardHalf(top, y + 52, "S4 scaffold half");
};

S4.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S4, "Extension (Spicy) - thousandths", top, "spicy");

  L.rrect(doc, M, y, CW, 70, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: a third place after the point.", M + 8, y + 5,
    CW - 16, { size: 9, color: C.BLUE });
  V.chart(doc, M + 12, y + 20, ["O", ".", "t", "h", "th"], {
    values: [["1", ".", "2", "5", "6"]], colW: 24, headH: 12, rowH: 20,
    size: 12, headSize: 6.5 });
  flowLines(doc, [
    "Thousandths are ten times smaller than hundredths.",
    "1.256 is 1 one, 2 tenths, 5 hundredths and 6 thousandths.",
    "That is also 1 one and 256 thousandths.",
  ], M + 140, y + 20, CW - 154, 8.5, 3);
  y += 78;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "What is each digit worth in 2.408?", M, y, CW);
  y = qSlot(doc, "2.", "Order 0.5, 0.45, 0.405 and 0.54 from smallest to " +
    "largest.", M, y, CW, { label: "Order:" });
  y = qLines(doc, "3.", "Draw a number line from 0.4 to 0.5 and place 0.45, " +
    "0.405 and 0.48 on it. Justify each one.", M, y, CW, 2, 16);

  return guardHalf(top, y + 4, "S4 extension half");
};

// ===========================================================================
// Session 5 : Review and Apply
// ===========================================================================

const S5 = {
  n: 5,
  topic: "Place Value All Together",
  steps: ["First: read the question.", "Next: choose the idea you need.",
    "Then: show your working."],
  callout: "Name the idea you used beside every answer.",
  watchFor: "Answers with a number but no reasoning. Naming which idea was " +
    "used - renaming, place value, odd and even, comparing - is the part " +
    "being assessed today.",
  mildAnswers: ["a) 573 - the 5 is worth 500. 246 - the 4 is worth 40. " +
    "809 - the 9 is worth 9.",
    "b) 350 = 35 tens.",
    "c) 428 is even - the ones digit is 8."],
  coreAnswers: ["Part 1: 1. 60. 2. 35 tens. 3. Even - the ones digit is 8. " +
    "4. 0.6, because 0.6 is 60 hundredths and 0.53 is 53 hundredths.",
    "Part 2: 5. 37 boxes; idea: renaming. 6. Twenty-six thousand and " +
    "forty-five; the 6 is worth 6 000; idea: place value. 7. 0.35, 0.5, 0.53, " +
    "0.6; idea: comparing.",
    "Part 3: 8. Largest 9 740, smallest 4 079. Zero cannot lead, so the " +
    "smallest number puts 4 first and 0 in the hundreds place."],
  spicyAnswers: ["1. 1.405, 1.45, 1.5, 1.54.",
    "2. The echidna. 1.78 is 78 hundredths; 1.708 is 70 hundredths and 8 " +
    "thousandths, which is less.",
    "3. Any decimal from 2.341 to 2.349, justified by saying it has 3 tenths " +
    "and 4 hundredths, plus some thousandths."],
  watchFor: "Answers with a number but no reasoning. Naming which idea was " +
    "used - renaming, place value, odd and even, comparing - is the part " +
    "being assessed today."
};

S5.practice = function (doc) {
  let y = pageTop(doc, S5, "core",
    "Your Turn (Core) - choose the idea, then show how you know");
  y = V.stepsStrip(doc, M, y, CW, S5.steps) + 8;

  y = L.workedPanel(doc, M, y, CW, 106, (d, ix, iy, iw) => {
    L.bold(d, "A shop sells 1 800 stickers in packs of 100. How many packs?",
      ix + 4, iy + 2, iw - 18, { size: 10 });
    V.renameRow(d, ix + 4, iy + 20, 180, "1 800 = 18 hundreds", { size: 9.5 });
    const ey = flowLines(d, [
      "1.  What is being counted? Hundreds.",
      "2.  Rename the number as hundreds.",
      "3.  1 thousand is 10 hundreds, plus 8 more.",
    ], ix + 200, iy + 20, iw - 214, 9);
    L.bold(d, "18 packs", ix + 4, iy + 52, 180,
      { size: 13, color: C.ANSWER, align: "center" });
  }, "Worked example - set it out like this") + 12;

  y = L.section(doc, "Part 1 - One idea each", M, y, CW, C.CORE);
  const half = (CW - 16) / 2;
  let ry = y + 2;
  ry = qSlot(doc, "1.", "What is the 6 worth in 468?", M, ry, half);
  ry = qSlot(doc, "2.", "Rename 350 as tens.", M, ry, half);
  let ry2 = y + 2;
  ry2 = qSlot(doc, "3.", "Is 428 odd or even? How do you know?",
    M + half + 16, ry2, half);
  ry2 = qSlot(doc, "4.", "Which is larger, 0.6 or 0.53?", M + half + 16, ry2,
    half);
  y = Math.max(ry, ry2) + 6;

  y = L.section(doc, "Part 2 - Now choose the idea", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write the idea you used beside each answer: " +
    "renaming, place value, odd and even, or comparing.", M, y, CW) + 2;
  ry = y;
  ry = qSlot(doc, "5.", "A box holds 100 pencils. How many boxes for 3 700 " +
    "pencils?", M, ry, half, { label: "Idea:" });
  let ry3 = y;
  ry3 = qSlot(doc, "6.", "Write 26 045 in words, then say what the 6 is worth.",
    M + half + 16, ry3, half, { label: "Idea:" });
  y = Math.max(ry, ry3) + 4;
  y = qSlot(doc, "7.", "Order 0.6, 0.35, 0.53 and 0.5 from smallest to " +
    "largest.", M, y, CW, { label: "Order:" });

  y = L.section(doc, "Part 3 - Show what you know", M, y, CW, C.CORE);
  y = qLines(doc, "8.", "Make the largest and the smallest four-digit number " +
    "you can from 7, 0, 4 and 9. Explain your choices.", M, y, CW, 2, 18);

  y = fillWorking(doc, y + 6);
  L.callout(doc, S5.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
  pageBottom(doc, S5, "core");
  guardCallout(y, "S5 practice");
};

S5.scaffoldHalf = function (doc, top) {
  let y = halfTop(doc, S5, "Your Turn (Mild) - one idea at a time", top);
  y = V.stepsStrip(doc, M, y, CW, S5.steps, { size: 7, h: 14 }) + 5;

  y = modelBox(doc, M, y, CW, 70, (d, ix, iy, iw) => {
    V.chart(d, ix + 4, iy + 2, HTO, { values: [["4", "6", "8"]], colW: 26,
      headH: 13, rowH: 22, size: 13 });
    V.chartRing(d, ix + 4, iy + 2, HTO, 0, { colW: 26, headH: 13, rowH: 22 });
    L.txt(d, "The 4 sits in the hundreds place.", ix + 100, iy + 2, iw - 114,
      { size: 8.5 });
    L.bold(d, "It is worth 400.", ix + 100, iy + 24, iw - 114,
      { size: 10, color: C.ANSWER });
  }) + 6;

  L.bold(doc, "a)  What is the ringed digit worth?", M, y, CW, { size: 9 });
  y += 12;
  const cell = CW / 3;
  [["573", 0], ["246", 1], ["809", 2]].forEach((q, i) => {
    const bx = M + cell * i;
    V.chart(doc, bx + 22, y, HTO, { values: [q[0].split("")], colW: 26,
      headH: 13, rowH: 22, size: 13 });
    V.chartRing(doc, bx + 22, y, HTO, q[1], { colW: 26, headH: 13, rowH: 22 });
    L.bold(doc, "(" + "abc"[i] + ")", bx, y + 4, 18, { size: 8.5 });
    L.bold(doc, "worth", bx + 4, y + 44, 32, { size: 8.5, nowrap: true });
    L.rule(doc, bx + 38, y + 54, cell - 52, "#5A625F");
  });
  y += 68;

  L.bold(doc, "b)  Rename 350 as tens.   Hint: 3 hundreds is 30 tens.", M, y,
    CW, { size: 9 });
  V.renameRow(doc, M + 4, y + 14, CW * 0.5, "____ tens", { size: 10 });
  y += 44;

  L.bold(doc, "c)  Is 428 odd or even? Ring the ones digit first.", M, y, CW,
    { size: 9 });
  L.bold(doc, "ODD      EVEN", M + 4, y + 16, 120,
    { size: 10, color: C.BLUE, nowrap: true });
  return guardHalf(top, y + 34, "S5 scaffold half");
};

S5.extensionHalf = function (doc, top) {
  let y = halfTop(doc, S5, "Extension (Spicy) - justify your answer", top,
    "spicy");

  L.rrect(doc, M, y, CW, 86, 4, V.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move: justify where a decimal belongs.", M + 8, y + 5,
    CW - 16, { size: 9, color: C.BLUE });
  V.numberLine(doc, M + 14, y + 52, 190, 0.4, 0.5, 0.05,
    { decimals: 2, labelSize: 7, minor: 5 });
  V.linePointer(doc, M + 14, 190, y + 52, 0.4, 0.5, 0.425, "0.425");
  flowLines(doc, [
    "0.425 sits between 0.42 and 0.43.",
    "It is halfway, because 5 thousandths is half of one hundredth.",
    "Always say which two numbers it sits between.",
  ], M + 224, y + 26, CW - 238, 8.5, 3);
  y += 94;

  L.txt(doc, "Show all of your working in your maths grid book. Write only " +
    "the answer on this sheet.", M, y, CW, { size: 8.5, color: C.CHALK_MID });
  y += 16;

  y = qSlot(doc, "1.", "Order 1.5, 1.45, 1.405 and 1.54 from smallest to " +
    "largest.", M, y, CW, { label: "Order:" });
  y = qLines(doc, "2.", "A baby echidna is 1.78 kg and a platypus is 1.708 kg. " +
    "Which is heavier? Justify with place value.", M, y, CW, 2, 16);
  y = qSlot(doc, "3.", "Write a decimal between 2.34 and 2.35, and say how you " +
    "know it fits.", M, y, CW);

  return guardHalf(top, y + 4, "S5 extension half");
};

// ===========================================================================
// Two-up wrappers and the answer key
// ===========================================================================

[S1, S2, S3, S4, S5].forEach((S) => {
  S.scaffold = function (doc) {
    let last = 0;
    HALF_TOPS.forEach((top) => { last = S.scaffoldHalf(doc, top); });
    L.cutLine(doc, CUT_Y);
    pageBottom(doc, S, "mild");
    guard(last, "S" + S.n + " scaffold");
  };
  S.extension = function (doc) {
    let last = 0;
    HALF_TOPS.forEach((top) => { last = S.extensionHalf(doc, top); });
    L.cutLine(doc, CUT_Y);
    pageBottom(doc, S, "spicy");
    guard(last, "S" + S.n + " extension");
  };
});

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
  y = tierBlock(doc, y, "Core - Practice sheet  (Levels 3 and 4)", C.CORE,
    S.coreAnswers);
  y = tierBlock(doc, y, "Spicy - Extension  (Level 5)", C.SPICY,
    S.spicyAnswers);

  const wfH = L.measure(doc, S.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24, { size: 10, color: C.SPICY });
  L.txt(doc, S.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;

  L.txt(doc, "The Practice sheet carries the same task as the Your Turn " +
    "slides, with more questions and more working space. Answers for the " +
    "on-slide sets are in that slide's speaker notes.", M, y, CW,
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
[S1, S2, S3, S4, S5].forEach((S) => {
  JOBS.push([PRACTICE_NAME[S.n] + ".pdf", (d) => S.practice(d)]);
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
