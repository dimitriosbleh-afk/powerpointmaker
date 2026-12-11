/**
 * Week 8, Term 3 2026 - Understanding & Operating with Fractions (Year 6)
 * CATCH companion resources.
 *
 * Four PDFs per session, written into
 * output/CATCH_Week8_Fractions/Resources:
 *
 *   Session N <Topic> Practice = the WARM column of that session's You Do slide
 *   Session N Enabling Scaffold = the MILD column, two-up, models pre-drawn
 *   Session N Extension        = the SPICY column, problem solving and justifying
 *   Session N Answer Key       = all three tiers plus the Watch for note
 *
 * The Practice filenames match the hyperlinks in the deck's Explore slides.
 *
 * Usage:  node builds/build_catch_w8_fractions_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const F = require("./_catch_frac_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;

const OUT = path.join(__dirname, "..", "output", "CATCH_Week8_Fractions", "Resources");

const TOPIC = {
  1: "Comparing Fractions",
  2: "Renaming to Compare",
  3: "Adding and Subtracting",
  4: "Fraction Word Problems",
};
const PRACTICE_NAME = {
  1: "Comparing Fractions Practice",
  2: "Renaming and Comparing Practice",
  3: "Adding and Subtracting Practice",
  4: "Fraction Word Problems Practice",
};
const CALLOUT = {
  1: "Same bottom? Compare the tops!",
  2: "Rename first, then compare the tops!",
  3: "Same-size parts first, then add the tops!",
  4: "Find the fractions, rename, then write the unit!",
};
const WATCH_FOR = {
  1: "Students who order unit fractions by the bottom number, so 1/8 comes out "
     + "bigger than 1/4. Send them back to the bars and compare the shaded lengths.",
  2: "Students who change only the bottom number when renaming. Whatever you "
     + "multiply the bottom by, multiply the top by the same number.",
  3: "Answers where the bottom number was added or subtracted too, such as "
     + "1/2 + 1/6 = 2/8. Point out that 2/8 is smaller than the 1/2 they started with.",
  4: "Bare numbers with no unit, and subtraction answers that came out bigger "
     + "than the amount they started with.",
};

const warnings = [];
function guard(y, label) {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
  return y;
}

// ===========================================================================
// Page furniture
// ===========================================================================

function pageTop(doc, session, tier, subtitle, opts) {
  const o = opts || {};
  let y = L.header(doc, {
    title: "Session " + session + "   |   " + TOPIC[session],
    subtitle: subtitle,
    tier: tier,
  });
  if (!o.noName) y = L.nameDate(doc, M, y, CW);
  return y + 8;
}

function pageBottom(doc, session, tier, y) {
  const label = { core: "Practice Sheet", spicy: "Extension", key: "Answer Key" }[tier];
  L.callout(doc, CALLOUT[session], M, Math.max(y + 8, 748), CW);
  L.footer(doc, "Session " + session + "  |  " + TOPIC[session] + "  |  " + label +
    "  |  Year 6 Numeracy  |  CATCH");
}

const HALF = { tops: [30, 436], cut: 414 };

function twoUp(doc, drawHalf, label) {
  const limits = [HALF.cut - 8, 795];
  HALF.tops.forEach((top, i) => {
    const end = drawHalf(top, i);
    if (typeof end === "number" && end > limits[i]) {
      warnings.push("HALF OVERFLOW " + label + " half " + (i + 1) +
        " -> y=" + end.toFixed(1) + " (limit " + limits[i] + ")");
    }
  });
  L.cutLine(doc, HALF.cut);
}

function halfHeader(doc, session, subtitle, top) {
  let y = L.header(doc, {
    title: "Session " + session + " - " + TOPIC[session],
    subtitle: subtitle, tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 180, "#5A625F");
  return y + 18;
}

// ===========================================================================
// Question blocks
// ===========================================================================

/** "a)  4/9 or 7/9" with two bars to shade and an answer rule. Height 38. */
function compareBlock(doc, y, letter, left, right, denL, denR, opts) {
  const o = opts || {};
  L.bold(doc, letter + ")", M, y + 8, 16, { size: 10 });
  L.bold(doc, left, M + 18, y + 1, 34, { size: 9.5, align: "right", nowrap: true });
  F.fracBar(doc, M + 58, y, 196, 14, denL, o.shadeL || 0, { blank: !o.shadeL });
  L.bold(doc, right, M + 18, y + 19, 34, { size: 9.5, align: "right", nowrap: true });
  F.fracBar(doc, M + 58, y + 18, 196, 14, denR, o.shadeR || 0, { blank: !o.shadeR });
  L.bold(doc, "Larger:", M + 268, y + 10, 46, { size: 9.5 });
  L.rule(doc, M + 316, y + 21, 150);
  return y + 38;
}

/** Order n fractions: one blank bar each, then an answer frame. */
function orderBlock(doc, y, prompt, rows, opts) {
  const o = opts || {};
  L.bold(doc, prompt, M, y, CW, { size: 10 });
  let cy = y + 14;
  rows.forEach((r) => {
    L.bold(doc, r[0], M + 4, cy + 2, 40, { size: 9.5, align: "right", nowrap: true });
    F.fracBar(doc, M + 50, cy, 220, 13, r[1], 0, { blank: true });
    cy += 17;
  });
  const fy = y + 14;
  L.bold(doc, "Smallest first:", M + 288, fy + 4, 82, { size: 9.5 });
  for (let i = 0; i < rows.length; i++) {
    L.rrect(doc, M + 288 + i * 60, fy + 20, 46, 24, 3, "#FFFFFF", C.CHALK, 1.1);
    if (i < rows.length - 1) {
      L.bold(doc, "<", M + 288 + i * 60 + 46, fy + 27, 14,
        { size: 11, color: C.CHALK_SOFT, align: "center" });
    }
  }
  if (o.note) L.ital(doc, o.note, M + 288, fy + 48, 200, { size: 7.5, color: C.CHALK_SOFT });
  return Math.max(cy, fy + 48) + 4;
}

/** Prompt on its own line, then n ruled lines beneath. */
function qLines(doc, n, prompt, y, lines, gap) {
  L.bold(doc, n + ")", M, y, 16, { size: 10 });
  const h = L.measure(doc, prompt, CW - 20, { size: 10, font: "Sans-Bold" });
  L.bold(doc, prompt, M + 18, y, CW - 20, { size: 10 });
  return L.writingLines(doc, M + 18, y + h - 2, CW - 20, lines, gap || 20);
}

/** Prompt, then an open working box. */
function qBox(doc, n, prompt, y, boxH, boxLabel) {
  L.bold(doc, n + ")", M, y, 16, { size: 10 });
  const h = L.measure(doc, prompt, CW - 20, { size: 10, font: "Sans-Bold" });
  L.bold(doc, prompt, M + 18, y, CW - 20, { size: 10 });
  L.workingBox(doc, M + 18, y + h + 3, CW - 20, boxH, boxLabel || "Show your working here");
  return y + h + 7 + boxH;
}

/**
 * Add / subtract set-out frame:  5/8  -  1/4  =  [ ]/[ ]   with a renaming line.
 * Height 74.
 */
function computeBlock(doc, y, letter, a, op, b, denCommon, opts) {
  const o = opts || {};
  L.bold(doc, letter + ")", M, y + 6, 16, { size: 10 });
  L.bold(doc, a + "   " + op + "   " + b, M + 18, y + 6, 108, { size: 12 });

  if (o.noRename) {
    L.ital(doc, "the bottoms already match", M + 132, y + 2, 130,
      { size: 7.5, color: C.CHALK_SOFT });
  } else {
    L.ital(doc, "rename:", M + 132, y + 2, 46, { size: 7.5, color: C.CHALK_SOFT });
    L.rrect(doc, M + 132, y + 12, 108, 22, 3, "#FFFFFF", C.RULE, 1);
  }
  L.ital(doc, "answer:", M + 252, y + 2, 46, { size: 7.5, color: C.CHALK_SOFT });
  L.rrect(doc, M + 252, y + 12, 84, 22, 3, "#FFFFFF", C.CHALK, 1.2);

  if (denCommon) {
    F.fracBar(doc, M + 348, y + 12, 120, 22, denCommon, 0, { blank: true });
    L.ital(doc, "shade to check", M + 348, y + 2, 90, { size: 7.5, color: C.CHALK_SOFT });
  }
  return y + (o.h || 42);
}

// ===========================================================================
// Worked example panels (mirror the You Do slides)
// ===========================================================================

const WORKED = {
  1(doc, x, y, w) {
    L.bold(doc, "Which is larger: 3/8 or 5/8?", x, y, w, { size: 11.5 });
    L.txt(doc, "Same bottom number, so the pieces are the same size. Just compare "
      + "the tops.", x, y + 15, w, { size: 9, color: C.RED });
    F.fracBar(doc, x, y + 32, 250, 15, 8, 3, { label: "3/8", labelSize: 8 });
    F.fracBar(doc, x, y + 62, 250, 15, 8, 5, { label: "5/8", labelSize: 8, fill: C.BLUE });
    L.rrect(doc, x + 268, y + 40, w - 268, 26, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "5/8  >  3/8", x + 268, y + 47, w - 268,
      { size: 12, color: C.ANSWER, align: "center" });
    L.ital(doc, "5 pieces beats 3 pieces.", x + 268, y + 72, w - 268,
      { size: 8, color: C.CHALK_MID, align: "center" });
  },
  2(doc, x, y, w) {
    L.bold(doc, "Which is larger: 1/2 or 3/8?", x, y, w, { size: 11.5 });
    L.txt(doc, "8 is a multiple of 2, so rename 1/2 into eighths first.",
      x, y + 15, w, { size: 9, color: C.RED });
    F.renameRow(doc, x + 6, y + 28, 1, 2, 4, 8, "x 4", 13);
    F.fracBar(doc, x + 128, y + 34, 190, 15, 8, 4, { label: "4/8 (that is 1/2)", labelSize: 8 });
    F.fracBar(doc, x + 128, y + 64, 190, 15, 8, 3, { label: "3/8", labelSize: 8, fill: C.BLUE });
    L.rrect(doc, x + 336, y + 42, w - 336, 26, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "1/2  >  3/8", x + 336, y + 49, w - 336,
      { size: 12, color: C.ANSWER, align: "center" });
  },
  3(doc, x, y, w) {
    L.bold(doc, "Work out 1/2 + 1/6", x, y, w, { size: 11.5 });
    L.txt(doc, "6 is a multiple of 2, so rename 1/2 into sixths. Then add the tops "
      + "and keep the bottom.", x, y + 15, w, { size: 9, color: C.RED });
    F.renameRow(doc, x + 6, y + 28, 1, 2, 3, 6, "x 3", 13);
    F.fracRow(doc, x + 122, y + 38, [[3, 6], "+", [1, 6], "=", [4, 6]], 14);
    F.fracBar(doc, x + 296, y + 44, 130, 16, 6, 4, { label: "4/6", labelSize: 8, fill: C.BLUE });
    L.rrect(doc, x + 438, y + 40, w - 438, 26, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "4/6", x + 438, y + 47, w - 438,
      { size: 12, color: C.ANSWER, align: "center" });
    L.ital(doc, "which is 2/3", x + 438, y + 70, w - 438,
      { size: 8, color: C.CHALK_MID, align: "center" });
  },
  4(doc, x, y, w) {
    L.bold(doc, "A recipe uses 1/2 cup of flour and 1/4 cup of oats. How much "
      + "altogether?", x, y, w, { size: 11.5 });
    L.txt(doc, "Fractions: 1/2 and 1/4.  Altogether means add.  4 is a multiple of "
      + "2, so rename 1/2 into quarters.", x, y + 15, w, { size: 9, color: C.RED });
    F.renameRow(doc, x + 6, y + 30, 1, 2, 2, 4, "x 2", 13);
    F.fracRow(doc, x + 122, y + 40, [[2, 4], "+", [1, 4], "=", [3, 4]], 14);
    F.fracBar(doc, x + 296, y + 46, 130, 16, 4, 3, { label: "3/4", labelSize: 8, fill: C.BLUE });
    L.rrect(doc, x + 438, y + 42, w - 438, 26, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "3/4 cup", x + 438, y + 49, w - 438,
      { size: 11, color: C.ANSWER, align: "center" });
    L.ital(doc, "always write the unit", x + 438, y + 72, w - 438,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
  },
};
const WORKED_H = { 1: 126, 2: 128, 3: 126, 4: 132 };

// ===========================================================================
// SESSION 1 - Comparing Fractions
// ===========================================================================

function s1Practice(doc) {
  let y = pageTop(doc, 1, "core", "Your Turn - compare and order fractions");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[1], WORKED[1]) + 12;

  y = L.section(doc, "Part 1 - Same bottom number", M, y, CW, C.CORE);
  y = L.instruction(doc, "First: shade each bar. Next: compare the shaded lengths. "
    + "Then: write the larger fraction on the line.", M, y, CW);
  y += 2;
  [["a", "4/9", "7/9", 9, 9], ["b", "3/10", "7/10", 10, 10],
    ["c", "5/12", "2/12", 12, 12]].forEach((q) => {
    y = compareBlock(doc, y, q[0], q[1], q[2], q[3], q[4]);
  });

  y += 4;
  y = L.section(doc, "Part 2 - Unit fractions", M, y, CW, C.CORE);
  y = L.instruction(doc, "First: shade ONE piece on each bar. Next: look at the size "
    + "of that piece. Then: write the larger fraction.", M, y, CW);
  y += 2;
  [["d", "1/4", "1/9", 4, 9], ["e", "1/3", "1/5", 3, 5],
    ["f", "1/6", "1/2", 6, 2]].forEach((q) => {
    y = compareBlock(doc, y, q[0], q[1], q[2], q[3], q[4]);
  });

  y += 4;
  y = L.section(doc, "Part 3 - Order and explain", M, y, CW, C.CORE);
  y = orderBlock(doc, y, "1)  Shade each bar, then order 2/5, 4/5 and 1/5 from "
    + "smallest to largest.", [["2/5", 5], ["4/5", 5], ["1/5", 5]]);
  y = qLines(doc, 2, "Explain how you knew which fraction was largest in Part 1.",
    y + 4, 2);

  pageBottom(doc, 1, "core", y);
  guard(y, "S1 practice");
}

function s1Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 1, "Your Turn (Mild) - which fraction is larger?", top);

    L.rrect(doc, M, y, CW, 44, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "Like this:", M + 8, y + 6, 54, { size: 8.5, color: C.ANSWER });
    L.bold(doc, "3/8", M + 62, y + 6, 26, { size: 9 });
    F.fracBar(doc, M + 92, y + 5, 150, 12, 8, 3);
    L.bold(doc, "5/8", M + 62, y + 24, 26, { size: 9 });
    F.fracBar(doc, M + 92, y + 23, 150, 12, 8, 5, { fill: C.BLUE });
    L.bold(doc, "5/8 is larger", M + 256, y + 16, 84,
      { size: 10, color: C.ANSWER, align: "center" });
    L.ital(doc, "The blue bar is longer.", M + 348, y + 17, 150,
      { size: 8, color: C.CHALK_MID });
    y += 52;

    L.ital(doc, "First: shade the pieces. Next: compare the lengths. Then: circle "
      + "the larger fraction.", M, y, CW, { size: 8, color: C.CHALK_MID });
    y += 13;

    [["1", "3/8", "5/8", 8, 8], ["2", "2/6", "5/6", 6, 6],
      ["3", "1/3", "1/6", 3, 6]].forEach((q) => {
      L.bold(doc, q[0] + ".", M, y + 8, 14, { size: 9.5 });
      L.rrect(doc, M + 14, y + 3, 34, 15, 8, "#FFFFFF", C.RULE, 1);
      L.bold(doc, q[1], M + 14, y + 7, 34, { size: 9, align: "center" });
      F.fracBar(doc, M + 56, y + 2, 168, 13, q[3], 0, { blank: true });
      L.rrect(doc, M + 14, y + 21, 34, 15, 8, "#FFFFFF", C.RULE, 1);
      L.bold(doc, q[2], M + 14, y + 25, 34, { size: 9, align: "center" });
      F.fracBar(doc, M + 56, y + 20, 168, 13, q[4], 0, { blank: true });
      L.bold(doc, "Circle the larger fraction.", M + 236, y + 13, 150,
        { size: 8.5, color: C.CHALK_MID });
      y += 40;
    });

    L.rrect(doc, M, y, CW, 30, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Tip:", M + 8, y + 9, 24, { size: 8.5, color: C.CORE });
    L.txt(doc, "More pieces in the whole means each piece is SMALLER. That is why "
      + "1/3 is bigger than 1/6.", M + 34, y + 9, CW - 42, { size: 8.5, color: C.CHALK });
    y += 38;

    L.bold(doc, "Now try one on your own:   which is larger, 1/4 or 1/8?", M, y, 300,
      { size: 9.5 });
    L.rule(doc, M + 310, y + 11, 150);
    return y + 22;
  }, "S1 scaffold");
  L.footer(doc, "Session 1  |  " + TOPIC[1] +
    "  |  Enabling Scaffold  |  Year 6 Numeracy  |  CATCH");
}

function s1Extension(doc) {
  let y = pageTop(doc, 1, "spicy", "Your Turn (Spicy) - order, compare and justify");
  y = L.workedPanel(doc, M, y, CW, 118, (d, x, yy, w) => {
    L.bold(d, "Order 1/2, 1/6 and 1/3 from smallest to largest.", x, yy, w, { size: 11 });
    L.txt(d, "All three are unit fractions, so the one cut into the MOST pieces has "
      + "the smallest piece.", x, yy + 14, w, { size: 9, color: C.RED });
    F.labelledBar(d, x, yy + 30, 300, 13, 2, 1, "1/2");
    F.labelledBar(d, x, yy + 48, 300, 13, 3, 1, "1/3");
    F.labelledBar(d, x, yy + 66, 300, 13, 6, 1, "1/6", { fill: C.BLUE });
    L.rrect(d, x + 316, yy + 40, w - 316, 26, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(d, "1/6  <  1/3  <  1/2", x + 316, yy + 47, w - 316,
      { size: 11, color: C.ANSWER, align: "center" });
    L.ital(d, "The bottom numbers run 6, 3, 2 - backwards.", x + 316, yy + 70, w - 316,
      { size: 8, color: C.CHALK_MID, align: "center" });
  }, "Worked example - order unit fractions") + 12;

  y = L.section(doc, "Part 1 - Ordering", M, y, CW, C.SPICY);
  y = L.instruction(doc, "First: draw a bar for each fraction. Next: shade it. "
    + "Then: order them smallest to largest and explain the pattern.", M, y, CW);
  y = qBox(doc, 1, "Order these smallest first:   1/2,   1/6,   1/3", y + 2, 76);
  y = qBox(doc, 2, "Order these smallest first:   5/8,   1/8,   7/8,   3/8", y + 6, 66);

  y += 4;
  y = L.section(doc, "Part 2 - Justify", M, y, CW, C.SPICY);
  y = qLines(doc, 3, "Is 1/7 larger than 1/4? Explain your answer using the size of "
    + "one piece.", y + 2, 2);
  y = qLines(doc, 4, "Write the rule for comparing two unit fractions, so a Year 4 "
    + "student could use it.", y + 6, 2);
  y = qLines(doc, 5, "Ari says 5/8 is larger than 5/6 because 8 is bigger than 6. "
    + "Is Ari right? Explain.", y + 6, 2);

  pageBottom(doc, 1, "spicy", y);
  guard(y, "S1 extension");
}

// ===========================================================================
// SESSION 2 - Renaming to Compare
// ===========================================================================

function s2Practice(doc) {
  let y = pageTop(doc, 2, "core", "Your Turn - rename, then compare");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[2], WORKED[2]) + 12;

  y = L.section(doc, "Part 1 - Rename the fraction", M, y, CW, C.CORE);
  y = L.instruction(doc, "First: check what the bottom number was multiplied by. "
    + "Next: multiply the top by the same number. Then: write it in the blue box.",
    M, y, CW);
  y += 4;
  [[1, 2, 8, "x 4"], [3, 4, 8, "x 2"], [2, 5, 10, "x 2"],
    [1, 3, 6, "x 2"]].forEach((q, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    F.renameSlot(doc, M + 30 + col * 250, y + row * 50, q[0], q[1], q[2], q[3], 13);
  });
  y += 2 * 50 + 4;

  y = L.section(doc, "Part 2 - Rename, then compare", M, y, CW, C.CORE);
  y = L.instruction(doc, "First: rename one fraction so the bottoms match. Next: "
    + "shade both bars. Then: write the larger fraction.", M, y, CW);
  y += 2;
  [["a", "3/4", "7/8", 8, 8], ["b", "2/5", "3/10", 10, 10],
    ["c", "1/2", "5/8", 8, 8]].forEach((q) => {
    y = compareBlock(doc, y, q[0], q[1], q[2], q[3], q[4]);
  });

  y += 4;
  y = L.section(doc, "Part 3 - Order and explain", M, y, CW, C.CORE);
  y = orderBlock(doc, y, "1)  The bars are cut into eighths. Rename each fraction, "
    + "shade it, then order 1/2, 5/8 and 3/4 smallest first.",
    [["1/2", 8], ["5/8", 8], ["3/4", 8]]);
  y = qLines(doc, 2, "How can you tell whether two bottom numbers are related?",
    y + 4, 2);

  pageBottom(doc, 2, "core", y);
  guard(y, "S2 practice");
}

function s2Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 2, "Your Turn (Mild) - rename, then compare", top);

    L.rrect(doc, M, y, CW, 64, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "Like this:", M + 8, y + 28, 54, { size: 8.5, color: C.ANSWER });
    F.renameRow(doc, M + 64, y + 4, 1, 2, 4, 8, "x 4", 11);
    F.fracBar(doc, M + 178, y + 16, 120, 12, 8, 4);
    F.fracBar(doc, M + 178, y + 36, 120, 12, 8, 3, { fill: C.BLUE });
    L.bold(doc, "4/8 is more than 3/8,", M + 312, y + 22, 170,
      { size: 8.5, color: C.ANSWER });
    L.bold(doc, "so 1/2 is larger.", M + 312, y + 35, 170,
      { size: 8.5, color: C.ANSWER });
    y += 72;

    L.ital(doc, "First: fill the blue box. Next: shade both bars. Then: circle the "
      + "larger fraction.", M, y, CW, { size: 8, color: C.CHALK_MID });
    y += 13;

    [["1", 1, 2, 8, "x 4", "3/8"], ["2", 1, 2, 4, "x 2", "3/4"],
      ["3", 2, 3, 6, "x 2", "5/6"]].forEach((q) => {
      L.bold(doc, q[0] + ".", M, y + 18, 14, { size: 9.5 });
      F.renameSlot(doc, M + 16, y, q[1], q[2], q[3], q[4], 13);
      F.fracBar(doc, M + 130, y + 10, 130, 12, q[3], 0, { blank: true });
      F.fracBar(doc, M + 130, y + 28, 130, 12, q[3], 0, { blank: true });
      L.bold(doc, "compare with", M + 272, y + 12, 76, { size: 8, color: C.CHALK_MID });
      L.rrect(doc, M + 272, y + 24, 44, 16, 8, "#FFFFFF", C.RULE, 1);
      L.bold(doc, q[5], M + 272, y + 28, 44, { size: 9, align: "center" });
      L.bold(doc, "Circle the larger.", M + 332, y + 26, 130,
        { size: 8.5, color: C.CHALK_MID });
      y += 46;
    });

    L.rrect(doc, M, y, CW, 28, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Tip:", M + 8, y + 8, 24, { size: 8.5, color: C.CORE });
    L.txt(doc, "Whatever you do to the bottom, do the same to the top.",
      M + 34, y + 8, CW - 42, { size: 8.5, color: C.CHALK });
    return y + 30;
  }, "S2 scaffold");
  L.footer(doc, "Session 2  |  " + TOPIC[2] +
    "  |  Enabling Scaffold  |  Year 6 Numeracy  |  CATCH");
}

function s2Extension(doc) {
  let y = pageTop(doc, 2, "spicy", "Your Turn (Spicy) - rename, order and justify");
  y = L.workedPanel(doc, M, y, CW, 128, (d, x, yy, w) => {
    L.bold(d, "Find a fraction that sits between 1/2 and 3/4.", x, yy, w, { size: 11 });
    L.txt(d, "Rename both into the same unit first. 8 works for both, because 2 and "
      + "4 both divide into 8.", x, yy + 14, w, { size: 9, color: C.RED });
    F.renameRow(d, x + 6, yy + 28, 1, 2, 4, 8, "x 4", 12);
    F.renameRow(d, x + 116, yy + 28, 3, 4, 6, 8, "x 2", 12);
    F.labelledBar(d, x + 230, yy + 42, 180, 14, 8, 5, "5/8", { fill: C.BLUE, labelW: 34 });
    L.rrect(d, x + 420, yy + 36, w - 420, 26, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(d, "5/8", x + 420, yy + 43, w - 420,
      { size: 12, color: C.ANSWER, align: "center" });
    L.ital(d, "4/8 is 1/2 and 6/8 is 3/4, so 5/8 sits between them.",
      x, yy + 82, w, { size: 8.5, color: C.CHALK_MID });
  }, "Worked example - use a common unit to find a fraction between") + 12;

  y = L.section(doc, "Part 1 - Order across different bottoms", M, y, CW, C.SPICY);
  y = L.instruction(doc, "First: choose a unit that fits every fraction. Next: rename "
    + "them all. Then: order them and show your working.", M, y, CW);
  y = qBox(doc, 1, "Order smallest first:   1/5,   3/10,   1/2", y + 2, 68);
  y = qBox(doc, 2, "Order smallest first:   2/3,   5/6,   1/2,   7/12", y + 6, 68);

  y += 4;
  y = L.section(doc, "Part 2 - Justify", M, y, CW, C.SPICY);
  y = qLines(doc, 3, "Is 5/6 larger than 3/4? Rename both, then explain how you know.",
    y + 2, 2);
  y = qLines(doc, 4, "Find a fraction between 1/3 and 1/2. Explain how you found it.",
    y + 6, 2);
  y = qLines(doc, 5, "Mia renamed 2/5 as 2/10. What did she forget to do?", y + 6, 2);

  pageBottom(doc, 2, "spicy", y);
  guard(y, "S2 extension");
}

// ===========================================================================
// SESSION 3 - Adding and Subtracting
// ===========================================================================

function s3Practice(doc) {
  let y = pageTop(doc, 3, "core", "Your Turn - add and subtract fractions");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[3], WORKED[3]) + 12;

  y = L.section(doc, "Part 1 - Same bottom number", M, y, CW, C.CORE);
  y = L.instruction(doc, "First: check the bottoms match. Next: add or subtract the "
    + "tops. Then: keep the bottom the same and shade to check.", M, y, CW);
  y += 4;
  [["a", "3/8", "+", "2/8", 8], ["b", "5/6", "-", "1/6", 6]].forEach((q) => {
    y = computeBlock(doc, y, q[0], q[1], q[2], q[3], q[4], { noRename: true });
  });

  y += 2;
  y = L.section(doc, "Part 2 - Rename one fraction first", M, y, CW, C.CORE);
  y = L.instruction(doc, "First: rename so both bottoms match. Next: add or subtract "
    + "the tops. Then: keep the bottom and shade to check.", M, y, CW);
  y += 4;
  [["c", "1/2", "+", "1/6", 6], ["d", "5/8", "-", "1/4", 8],
    ["e", "2/3", "+", "1/6", 6], ["f", "3/4", "-", "1/8", 8]].forEach((q) => {
    y = computeBlock(doc, y, q[0], q[1], q[2], q[3], q[4]);
  });

  y += 2;
  y = L.section(doc, "Part 3 - Show what you know", M, y, CW, C.CORE);
  y = qLines(doc, 1, "Kai works out 1/2 + 1/6 and writes 2/8. Explain what went "
    + "wrong.", y + 2, 2);
  y = qLines(doc, 2, "Why does the bottom number stay the same when you add two "
    + "fractions with matching parts?", y + 6, 2);

  pageBottom(doc, 3, "core", y);
  guard(y, "S3 practice");
}

function s3Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 3, "Your Turn (Mild) - add and subtract", top);

    L.rrect(doc, M, y, CW, 46, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "Like this:", M + 8, y + 18, 54, { size: 8.5, color: C.ANSWER });
    F.fracRow(doc, M + 62, y + 8, [[3, 8], "+", [2, 8], "=", [5, 8]], 12);
    F.fracBar(doc, M + 214, y + 8, 130, 12, 8, 3);
    F.fracBar(doc, M + 214, y + 26, 130, 12, 8, 2, { fill: C.BLUE });
    L.bold(doc, "The bottoms already match,", M + 354, y + 12, 150,
      { size: 8, color: C.ANSWER });
    L.bold(doc, "so just add 3 and 2.", M + 354, y + 24, 150,
      { size: 8, color: C.ANSWER });
    y += 54;

    L.ital(doc, "First: shade both bars. Next: count all the shaded pieces. Then: "
      + "write the answer over the same bottom number.", M, y, CW,
      { size: 8, color: C.CHALK_MID });
    y += 13;

    [["1", "3/8", "+", "2/8", 8], ["2", "1/2", "+", "1/4", 4],
      ["3", "5/6", "-", "1/6", 6]].forEach((q) => {
      L.bold(doc, q[0] + ".", M, y + 12, 14, { size: 9.5 });
      L.bold(doc, q[1] + "  " + q[2] + "  " + q[3], M + 16, y + 12, 74, { size: 11 });
      F.fracBar(doc, M + 96, y + 2, 140, 13, q[4], 0, { blank: true });
      F.fracBar(doc, M + 96, y + 20, 140, 13, q[4], 0, { blank: true });
      L.bold(doc, "=", M + 244, y + 12, 12, { size: 11 });
      F.fracBlank(doc, M + 260, y + 4, 13);
      L.ital(doc, q[2] === "+" ? "count all the shaded pieces"
        : "cross out the pieces you take away", M + 300, y + 14, 170,
        { size: 8, color: C.CHALK_MID });
      y += 44;
    });

    L.rrect(doc, M, y, CW, 28, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Tip:", M + 8, y + 8, 24, { size: 8.5, color: C.CORE });
    L.txt(doc, "Add the TOPS only. The bottom names the size of the pieces, so it "
      + "does not change.", M + 34, y + 8, CW - 42, { size: 8.5, color: C.CHALK });
    y += 36;

    L.bold(doc, "Now try one on your own:   3/4  -  1/4  =", M, y, 300, { size: 9.5 });
    L.rule(doc, M + 250, y + 11, 120);
    return y + 22;
  }, "S3 scaffold");
  L.footer(doc, "Session 3  |  " + TOPIC[3] +
    "  |  Enabling Scaffold  |  Year 6 Numeracy  |  CATCH");
}

function s3Extension(doc) {
  let y = pageTop(doc, 3, "spicy", "Your Turn (Spicy) - unrelated bottoms and reasoning");
  y = L.workedPanel(doc, M, y, CW, 148, (d, x, yy, w) => {
    L.bold(d, "Work out 2/3 + 2/7", x, yy, w, { size: 11 });
    L.txt(d, "3 and 7 are unrelated - neither divides into the other. Multiply the "
      + "bottoms to find a common one: 3 x 7 = 21.", x, yy + 14, w,
      { size: 9, color: C.RED });
    F.renameRow(d, x + 6, yy + 30, 2, 3, 14, 21, "x 7", 12);
    F.renameRow(d, x + 128, yy + 30, 2, 7, 6, 21, "x 3", 12);
    F.fracRow(d, x + 262, yy + 42, [[14, 21], "+", [6, 21], "=", [20, 21]], 13);
    L.rrect(d, x + 6, yy + 92, w - 12, 22, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(d, "2/3 + 2/7 = 20/21     Golden rule: whatever you do to the bottom, do "
      + "to the top.", x + 6, yy + 98, w - 12,
      { size: 9.5, color: C.ANSWER, align: "center" });
  }, "Worked example - multiply the bottoms, then rename both") + 12;

  y = L.section(doc, "Part 1 - Unrelated bottom numbers", M, y, CW, C.SPICY);
  y = L.instruction(doc, "First: multiply the bottoms. Next: rename both fractions. "
    + "Then: add or subtract the tops and show every line.", M, y, CW);
  y = qBox(doc, 1, "2/3 + 2/7", y + 2, 60);
  y = qBox(doc, 2, "3/4 - 2/5", y + 6, 60);
  y = qBox(doc, 3, "1/2 + 2/5", y + 6, 60);

  y += 2;
  y = L.section(doc, "Part 2 - Justify", M, y, CW, C.SPICY);
  y = qLines(doc, 4, "Explain the golden rule of renaming fractions in your own "
    + "words.", y + 2, 2);
  y = qLines(doc, 5, "Sam says 1/2 + 1/6 = 2/8. Use the size of the answer to show "
    + "that cannot be right.", y + 6, 2);

  pageBottom(doc, 3, "spicy", y);
  guard(y, "S3 extension");
}

// ===========================================================================
// SESSION 4 - Fraction Word Problems
// ===========================================================================

function wordProblem(doc, y, n, text, boxH, unitHint) {
  L.bold(doc, n + ")", M, y, 16, { size: 10 });
  const h = L.measure(doc, text, CW - 20, { size: 10, font: "Sans-Bold" });
  L.bold(doc, text, M + 18, y, CW - 20, { size: 10 });
  const by = y + h + 3;
  L.workingBox(doc, M + 18, by, CW - 160, boxH, "Show your working here");
  L.rrect(doc, M + CW - 136, by, 136, boxH, 4, "#FBFCFC", C.CHALK, 1.2);
  L.bold(doc, "Answer", M + CW - 128, by + 6, 120, { size: 8.5, color: C.CHALK_MID });
  L.rule(doc, M + CW - 128, by + boxH - 20, 120);
  L.ital(doc, unitHint || "remember the unit", M + CW - 128, by + boxH - 16, 120,
    { size: 7, color: C.CHALK_SOFT });
  return by + boxH + 4;
}

function s4Practice(doc) {
  let y = pageTop(doc, 4, "core", "Your Turn - fraction word problems");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[4], WORKED[4]) + 12;

  y = L.section(doc, "Part 1 - Add or subtract?", M, y, CW, C.CORE);
  y = L.instruction(doc, "First: find the fractions. Next: choose add or subtract and "
    + "rename. Then: solve and write the unit.", M, y, CW);
  y += 2;
  y = wordProblem(doc, y, 1, "A muesli recipe uses 3/4 of a cup of oats and 1/8 of a "
    + "cup of seeds. How much altogether?", 62, "cups");
  y = wordProblem(doc, y + 4, 2, "A jug holds 7/8 of a litre. You pour out 1/2 of a "
    + "litre. How much is left?", 62, "litres");
  y = wordProblem(doc, y + 4, 3, "A bottle has 2/3 of a litre in it. You pour in "
    + "another 1/6 of a litre. How much is in the bottle now?", 62, "litres");

  y += 4;
  y = L.section(doc, "Part 2 - Check it makes sense", M, y, CW, C.CORE);
  y = qLines(doc, 4, "You take some water out of a jug. Should the answer be bigger "
    + "or smaller than what you started with? Why?", y + 2, 2);
  y = qLines(doc, 5, "Why does every answer in Part 1 need a unit written after it?",
    y + 6, 2);

  pageBottom(doc, 4, "core", y);
  guard(y, "S4 practice");
}

function s4Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 4, "Your Turn (Mild) - fraction word problems", top);

    L.rrect(doc, M, y, CW, 80, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "Like this:", M + 8, y + 8, 54, { size: 8.5, color: C.ANSWER });
    L.bold(doc, "1/2 cup of flour and 1/4 cup of oats. How much altogether?",
      M + 64, y + 8, 380, { size: 9 });
    F.renameRow(doc, M + 64, y + 26, 1, 2, 2, 4, "x 2", 11);
    F.fracRow(doc, M + 176, y + 46, [[2, 4], "+", [1, 4], "=", [3, 4]], 12);
    F.fracBar(doc, M + 312, y + 50, 100, 12, 4, 3, { fill: C.BLUE });
    L.bold(doc, "3/4 of a cup", M + 422, y + 50, 84,
      { size: 9.5, color: C.ANSWER, align: "center" });
    y += 88;

    L.ital(doc, "First: shade the bars. Next: add or take away the pieces. Then: "
      + "write the answer AND the unit.", M, y, CW, { size: 8, color: C.CHALK_MID });
    y += 13;

    [["1", "1/2 cup + 1/4 cup", 4, "+", "cup"],
      ["2", "3/4 L - 1/4 L", 4, "-", "L"],
      ["3", "1/3 cup + 1/6 cup", 6, "+", "cup"]].forEach((q) => {
      L.bold(doc, q[0] + ".", M, y + 12, 14, { size: 9.5 });
      L.bold(doc, q[1], M + 16, y + 12, 92, { size: 9.5 });
      F.fracBar(doc, M + 114, y + 2, 130, 13, q[2], 0, { blank: true });
      F.fracBar(doc, M + 114, y + 20, 130, 13, q[2], 0, { blank: true });
      L.bold(doc, "=", M + 252, y + 12, 12, { size: 11 });
      F.fracBlank(doc, M + 268, y + 4, 13);
      L.bold(doc, q[4], M + 306, y + 12, 26, { size: 9.5, color: C.CHALK_MID });
      L.ital(doc, q[3] === "+" ? "count all the shaded pieces"
        : "cross out the pieces you take away", M + 336, y + 13, 170,
        { size: 8, color: C.CHALK_MID });
      y += 40;
    });

    L.rrect(doc, M, y, CW, 28, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Tip:", M + 8, y + 8, 24, { size: 8.5, color: C.CORE });
    L.txt(doc, "Altogether means add. How much is left means subtract. Always finish "
      + "with the unit.", M + 34, y + 8, CW - 42, { size: 8.5, color: C.CHALK });
    return y + 30;
  }, "S4 scaffold");
  L.footer(doc, "Session 4  |  " + TOPIC[4] +
    "  |  Enabling Scaffold  |  Year 6 Numeracy  |  CATCH");
}

function s4Extension(doc) {
  let y = pageTop(doc, 4, "spicy", "Your Turn (Spicy) - two-step problems and reasoning");
  y = L.workedPanel(doc, M, y, CW, 126, (d, x, yy, w) => {
    L.bold(d, "A jug holds 5/6 L. You pour out 1/2 L, then add 1/4 L. How much is "
      + "in the jug?", x, yy, w, { size: 11 });
    L.txt(d, "Two steps. Do them one at a time, and rename for each step.",
      x, yy + 14, w, { size: 9, color: C.RED });
    L.bold(d, "Step 1", x, yy + 30, 40, { size: 9, color: C.RED });
    F.fracRow(d, x + 44, yy + 26, [[5, 6], "-", [3, 6], "=", [2, 6]], 12);
    L.ital(d, "1/2 renames to 3/6.  2/6 is 1/3.", x + 200, yy + 34, 200,
      { size: 8.5, color: C.CHALK_MID });
    L.bold(d, "Step 2", x, yy + 66, 40, { size: 9, color: C.RED });
    F.fracRow(d, x + 44, yy + 62, [[4, 12], "+", [3, 12], "=", [7, 12]], 12);
    L.ital(d, "3 and 4 are unrelated, so use twelfths.", x + 200, yy + 70, 200,
      { size: 8.5, color: C.CHALK_MID });
    L.rrect(d, x + 380, yy + 44, w - 380, 26, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(d, "7/12 of a litre", x + 380, yy + 51, w - 380,
      { size: 10.5, color: C.ANSWER, align: "center" });
  }, "Worked example - two steps, one at a time") + 12;

  y = L.section(doc, "Part 1 - Two-step problems", M, y, CW, C.SPICY);
  y = L.instruction(doc, "First: find the fractions. Next: do step 1, then step 2. "
    + "Then: write the answer with its unit.", M, y, CW);
  y = qBox(doc, 1, "A bottle holds 5/6 L. You drink 1/2 L, then refill it with 1/4 L. "
    + "How much is in the bottle?", y + 2, 62);
  y = qBox(doc, 2, "A recipe uses 1/2 cup of flour and 2/5 cup of oats. How much dry "
    + "mix is there altogether?", y + 6, 62);

  y += 2;
  y = L.section(doc, "Part 2 - Justify", M, y, CW, C.SPICY);
  y = qLines(doc, 3, "Explain the check you use to decide whether a fraction answer "
    + "makes sense.", y + 2, 2);
  y = qLines(doc, 4, "Rani takes 1/2 L out of a 7/8 L jug and writes 6/6 L. Explain "
    + "why that answer cannot be right.", y + 6, 2);
  y = qLines(doc, 5, "Write your own word problem where the answer is 5/8 of a cup.",
    y + 6, 2);

  pageBottom(doc, 4, "spicy", y);
  guard(y, "S4 extension");
}

// ===========================================================================
// Answer keys
// ===========================================================================

const ANSWERS = {
  1: {
    core: [
      ["Part 1 - Same bottom number", ["a) 7/9    b) 7/10    c) 5/12",
        "Same bottom, so the larger numerator wins."]],
      ["Part 2 - Unit fractions", ["d) 1/4    e) 1/3    f) 1/2",
        "One piece out of fewer pieces is the bigger piece."]],
      ["Part 3 - Order and explain", ["1) 1/5 < 2/5 < 4/5",
        "2) Accept: same bottom number, so I compared the top numbers."]],
    ],
    mild: ["1) 5/8    2) 5/6    3) 1/3",
      "Question 3 is the unit-fraction case: thirds are bigger pieces than sixths."],
    spicy: ["1) 1/6 < 1/3 < 1/2",
      "2) 1/8 < 3/8 < 5/8 < 7/8",
      "3) No. 1/4 is larger, because quarters are bigger pieces than sevenths.",
      "4) Accept: for unit fractions, the bigger the bottom number, the smaller the "
      + "fraction.",
      "5) No. 5/6 is the larger one. Sixths are bigger pieces than eighths, and "
      + "there are 5 of each, so 5/6 covers more."],
  },
  2: {
    core: [
      ["Part 1 - Rename the fraction", ["1/2 = 4/8    3/4 = 6/8    2/5 = 4/10    "
        + "1/3 = 2/6"]],
      ["Part 2 - Rename, then compare", ["a) 7/8   (3/4 = 6/8)",
        "b) 2/5   (2/5 = 4/10, which is more than 3/10)",
        "c) 5/8   (1/2 = 4/8)"]],
      ["Part 3 - Order and explain", ["1) 1/2 (4/8) < 5/8 < 3/4 (6/8)",
        "2) Accept: one bottom number divides evenly into the other, or one is a "
        + "multiple of the other."]],
    ],
    mild: ["1) 1/2 = 4/8, so 1/2 is larger than 3/8",
      "2) 1/2 = 2/4, so 3/4 is larger",
      "3) 2/3 = 4/6, so 5/6 is larger"],
    spicy: ["1) 1/5 (2/10) < 3/10 < 1/2 (5/10)",
      "2) In twelfths: 1/2 = 6/12, 7/12, 2/3 = 8/12, 5/6 = 10/12, so "
      + "1/2 < 7/12 < 2/3 < 5/6",
      "3) Yes. In twelfths, 5/6 = 10/12 and 3/4 = 9/12.",
      "4) Any fraction between, e.g. 5/12 (1/3 = 4/12 and 1/2 = 6/12).",
      "5) She doubled the bottom but not the top. 2/5 = 4/10."],
  },
  3: {
    core: [
      ["Part 1 - Same bottom number", ["a) 5/8    b) 4/6  (which is 2/3)"]],
      ["Part 2 - Rename one fraction first", ["c) 3/6 + 1/6 = 4/6  (2/3)",
        "d) 5/8 - 2/8 = 3/8",
        "e) 4/6 + 1/6 = 5/6",
        "f) 6/8 - 1/8 = 5/8"]],
      ["Part 3 - Show what you know", ["1) Kai added the bottoms as well as the "
        + "tops. 2/8 is smaller than the 1/2 he started with.",
        "2) Accept: the bottom names the size of the pieces, and the pieces do not "
        + "change size when we add them."]],
    ],
    mild: ["1) 5/8    2) 2/4 + 1/4 = 3/4    3) 4/6  (which is 2/3)"],
    spicy: ["1) 14/21 + 6/21 = 20/21",
      "2) 15/20 - 8/20 = 7/20",
      "3) 5/10 + 4/10 = 9/10",
      "4) Accept: whatever you multiply the bottom by, multiply the top by the same "
      + "number, so the amount stays the same.",
      "5) Adding gives more, but 2/8 is less than 1/2, so it cannot be right. The "
      + "answer is 4/6."],
  },
  4: {
    core: [
      ["Part 1 - Add or subtract?", ["1) 6/8 + 1/8 = 7/8 of a cup",
        "2) 7/8 - 4/8 = 3/8 of a litre",
        "3) 4/6 + 1/6 = 5/6 of a litre"]],
      ["Part 2 - Check it makes sense", ["4) Smaller, because water was taken out.",
        "5) Accept: the number on its own does not say 3/4 of what - cups and litres "
        + "are different amounts."]],
    ],
    mild: ["1) 2/4 + 1/4 = 3/4 of a cup",
      "2) 3/4 - 1/4 = 2/4, which is 1/2 of a litre",
      "3) 2/6 + 1/6 = 3/6, which is 1/2 of a cup"],
    spicy: ["1) 5/6 - 3/6 = 2/6 (1/3), then 4/12 + 3/12 = 7/12 of a litre",
      "2) 5/10 + 4/10 = 9/10 of a cup",
      "3) Accept: adding makes it bigger, subtracting makes it smaller, so compare "
      + "the answer with what you started with.",
      "4) 6/6 is a whole litre, which is more than the 7/8 L she started with, even "
      + "though she took some out. The answer is 3/8 L.",
      "5) Any problem adding or subtracting to 5/8 of a cup, e.g. 1/4 cup plus 3/8 "
      + "cup."],
  },
};

function answerKey(doc, session) {
  let y = pageTop(doc, session, "key", "Teacher answers - all three tiers",
    { noName: true });
  const block = ANSWERS[session];

  y = L.section(doc, "Practice Sheet  (Core / Warm)", M, y, CW, C.CORE);
  block.core.forEach((part) => {
    L.bold(doc, part[0], M + 6, y, CW - 12, { size: 10, color: C.CHALK });
    y += 14;
    part[1].forEach((line) => {
      const h = L.measure(doc, line, CW - 26, { size: 9.5 });
      L.txt(doc, line, M + 20, y, CW - 26, { size: 9.5, color: C.ANSWER });
      y += h + 2;
    });
    y += 6;
  });

  y += 4;
  y = L.section(doc, "Enabling Scaffold  (Mild)", M, y, CW, C.MILD);
  block.mild.forEach((line) => {
    const h = L.measure(doc, line, CW - 26, { size: 9.5 });
    L.txt(doc, line, M + 20, y, CW - 26, { size: 9.5, color: C.ANSWER });
    y += h + 2;
  });

  y += 10;
  y = L.section(doc, "Extension  (Spicy)", M, y, CW, C.SPICY);
  block.spicy.forEach((line) => {
    const h = L.measure(doc, line, CW - 26, { size: 9.5 });
    L.txt(doc, line, M + 20, y, CW - 26, { size: 9.5, color: C.ANSWER });
    y += h + 2;
  });

  y += 12;
  const watchH = L.measure(doc, WATCH_FOR[session], CW - 20, { size: 9 }) + 30;
  L.rrect(doc, M, y, CW, watchH, 4, "#F1F4F3", C.CHALK, 1);
  L.bold(doc, "Watch for", M + 10, y + 7, 80, { size: 9.5, color: C.CHALK });
  L.txt(doc, WATCH_FOR[session], M + 10, y + 21, CW - 20, { size: 9, color: C.CHALK_MID });
  y += watchH + 8;

  L.footer(doc, "Session " + session + "  |  " + TOPIC[session] +
    "  |  Answer Key  |  Year 6 Numeracy  |  CATCH");
  guard(y, "S" + session + " answers");
}

// ===========================================================================
// Build
// ===========================================================================

const PRACTICE = [s1Practice, s2Practice, s3Practice, s4Practice];
const SCAFFOLD = [s1Scaffold, s2Scaffold, s3Scaffold, s4Scaffold];
const EXTENSION = [s1Extension, s2Extension, s3Extension, s4Extension];

const JOBS = [];
for (let s = 1; s <= 4; s++) {
  JOBS.push([PRACTICE_NAME[s], PRACTICE[s - 1], s]);
  JOBS.push(["Enabling Scaffold", SCAFFOLD[s - 1], s]);
  JOBS.push(["Extension", EXTENSION[s - 1], s]);
  JOBS.push(["Answer Key", (d) => answerKey(d, s), s]);
}

(async () => {
  for (const [label, fn, session] of JOBS) {
    const name = "Session " + session + " " + label + ".pdf";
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
      } else {
        throw err;
      }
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
