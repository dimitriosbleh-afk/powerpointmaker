/**
 * Term 4 Week 9 - Chance and Data (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Term4_Week9_Chance_and_Data/
 *              "Sessions 1-4, Week 9 - Statistics_ Chance and Data.pptx"
 *
 * Three sheets per session, each lifted from that session's two Your Turn
 * slides. There is no practice sheet: the core Your Turn runs off the slide and
 * the grid book.
 *
 *   Session N Enabling Scaffold   Mild, Level 2 (VC2M2ST01-02): Part 1 with the
 *                                 table, chips, picture graph or axes drawn, two-up
 *   Session N Extension           Spicy, Level 5 (VC2M5ST01, ST03, P01, P02): the
 *                                 second Your Turn slide, two-up, working in the
 *                                 grid book
 *   Session N Answer Key          teacher: every tier plus Watch for
 *
 * Usage:  node builds/build_catch_chance_data_resources.js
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
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";

const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

const OUT = path.join(__dirname, "..", "output", "CATCH_Term4_Week9_Chance_and_Data",
  "Resources");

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

// -- the three sheets -------------------------------------------------------

function scaffoldHalf(doc, S, top) {
  let y = halfTop(doc, S, "Your Turn (Mild) - the first one is done for you", top,
    "mild");
  y = P.stepsStrip(doc, M, y, CW, S.mildSteps, { size: 7.5, h: 16 }) + 6;
  const likeH = S.likeH || 68;
  L.rrect(doc, M, y, CW, likeH, 4, A.PALE_GREEN, C.ANSWER, 1.1);
  L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
  S.like(doc, M + 80, y + 7, CW - 96);
  y += likeH + 8;
  y = S.body(doc, M, y, CW);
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
    sy += 24;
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
  y = tierBlock(doc, y, "Mild - Enabling Scaffold  (Level 2)", C.MILD, S.scaffoldKey);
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

// ===========================================================================
// Session 1 : How Likely Is It?
// ===========================================================================

const CHOICES = ["will happen", "might happen", "won't happen"];

function sortCell(doc, tag, q, x, y, w, h) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  L.bold(doc, tag, x + 6, y + 6, 20, { size: 9.5 });
  A.qText(doc, q, x + 24, y + 6, w - 30, { size: 9.5 });
  L.ital(doc, "Circle one.", x + 10, y + 38, w - 20, { size: 7.5, color: C.CHALK_SOFT });
  D.chips(doc, x + (w - 120) / 2, y + 50, CHOICES, { w: 120, h: 17 });
  L.bold(doc, "because", x + 10, y + 120, 60, { size: 8.5 });
  L.rule(doc, x + 52, y + 130, w - 62, C.RULE);
  L.rule(doc, x + 10, y + 150, w - 20, C.RULE);
}

const S1 = {
  n: 1,
  topic: "How Likely Is It?",
  callout: "First ask: can it happen? Then: how likely is it?",
  watchFor: "Rare is not impossible (A in Hinge 1): if it is in the bag or on the " +
    "dice, it can happen - unlikely, not impossible. Comparing bags by the number " +
    "of red balls alone (C in Hinge 2): compare red with white in the same bag. " +
    "Certain is only for things that happen every single time.",
  mildSteps: ["First, read the event.", "Next, ask: can it happen?",
    "Then, circle one and say why."],
  like: (d, x, y, w) => {
    L.bold(d, "Roll a 7 on a dice", x, y, 200, { size: 10 });
    D.chips(d, x, y + 16, CHOICES, { w: 78, h: 16, vertical: false, ring: 2 });
    L.bold(d, "because: there is no 7 on a dice.", x, y + 40, 260,
      { size: 9, color: C.ANSWER });
    D.chanceLine(d, x + 268, y + 28, 140, { arrow: "impossible", chipW: 38, size: 5.5 });
  },
  body: (d, x, y, w) => {
    const gap = 8;
    const cw = (w - 2 * gap) / 3;
    [["(a)", "Tomorrow will come after today."], ["(b)", "A pig will fly to school."],
      ["(c)", "You will roll a 4 on a dice."]].forEach(([tag, q], i) => {
      sortCell(d, tag, q, x + i * (cw + gap), y, cw, 164);
    });
    return y + 164;
  },
  scaffoldKey: ["(a) will happen - it happens every time.  (b) won't happen - pigs " +
    "cannot fly.  (c) might happen - a 4 is on the dice, but so are 5 other numbers."],
  parts: [
    { label: "Part 1", answers: ["will happen", "won't happen", "might happen"] },
    { label: "Part 2", answers: ["unlikely (2 of 10)", "likely (8 of 10)",
      "certain"] },
    { label: "Part 3", answers: ["B, A, C",
      "grow 3 m, rain tomorrow (likely or unlikely, with a reason), dark at midnight",
      "3 red 1 blue"] },
  ],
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
      { q: "A spinner has 3 equal parts: red, blue and green. List the outcomes. " +
          "Are they equally likely?",
        a: "red, blue, green. Yes - the parts are equal." },
      { q: "A spinner is half red, a quarter blue and a quarter green. Which is most " +
          "likely? Are the outcomes equally likely?",
        a: "Red. No - red is half, blue and green are a quarter each." },
      { q: "Take one card from a full pack. How many outcomes if you look at the " +
          "colour? At the suit? At the exact card?",
        a: "2 colours, 4 suits, 52 cards - each set equally likely." },
    ],
  },
};

// ===========================================================================
// Session 2 : Chance Experiments
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Chance Experiments",
  callout: "List the outcomes. Tally. Count. Results vary.",
  watchFor: "Trusting a few results (A in Hinge 1): 20 spins vary - look at the " +
    "spinner. Tails is due after a run of heads (A in Hinge 2): the coin has no " +
    "memory, each toss is independent. Counting the line across a tally gate as a " +
    "sixth mark. Totals that do not match the number of spins or rolls.",
  mildSteps: ["First, read the list of spins.", "Next, tally each colour in the table.",
    "Then, count each tally and add the total."],
  like: (d, x, y, w) => {
    L.bold(d, "Tosses:  H  T  H  H  T", x, y, 200, { size: 10 });
    D.table(d, x, y + 15, [60, 70, 66], [["Outcome", "Tally", "Frequency"],
      ["heads", { tally: 3 }, "3"], ["tails", { tally: 2 }, "2"]],
    { rowH: 15, size: 8.5, colors: { "1,2": C.ANSWER, "2,2": C.ANSWER } });
    lines(d, x + 215, y + 10, w - 215, ["One tally line for each toss.",
      "Count the tally: that is the frequency.", "3 + 2 = 5 tosses. It matches!"]);
  },
  body: (d, x, y, w) => {
    L.bold(d, "Spins:   R   B   R   G   R   B   R   G   R   R", x, y, 330, { size: 13 });
    L.txt(d, "R = red,  B = blue,  G = green", x, y + 18, 300, { size: 8.5,
      color: C.CHALK_MID });
    D.table(d, x, y + 36, [80, 150, 80], [["Outcome", "Tally", "Frequency"],
      ["red", "", ""], ["blue", "", ""], ["green", "", ""], ["Total", "", ""]],
    { rowH: 25, size: 10, fills: { "4,1": "#EEEEEE" } });
    let ry = y + 40;
    const rx = x + 330;
    ry = slot(d, "(a)", "How many red?", rx, ry, 180, { qw: 100, gap: 14 });
    ry = slot(d, "(b)", "How many blue?", rx, ry, 180, { qw: 100, gap: 14 });
    ry = slot(d, "", "How many green?", rx, ry, 180, { qw: 100, gap: 14 });
    ry = slot(d, "(c)", "Total spins?", rx, ry, 180, { qw: 100, gap: 14 });
    L.ital(d, "Check: does your total match the number of spins in the list?",
      rx, ry, 180, { size: 8, color: C.CHALK_MID });
    return y + 36 + 125;
  },
  scaffoldKey: ["Table: red 6, blue 2, green 2, total 10.  (a) 6 red  (b) 2 blue, " +
    "2 green  (c) 10 spins - it matches the list."],
  parts: [
    { label: "Part 1", answers: ["6 red", "2 blue, 2 green", "10 spins"] },
    { label: "Part 2", answers: ["30 rolls (4 + 6 + 5 + 3 + 7 + 5)", "5 most, 4 least",
      "No - each face has the same chance"] },
    { label: "Part 3", answers: ["independent", "dependent", "independent"] },
  ],
  ext: {
    blurb: "frequency as 'out of'",
    steps: ["First, write each result as 'out of'.", "Next, compare the frequencies.",
      "Then, estimate what is in the bag or on the spinner."],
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
      { q: "A bag has red and blue balls. Draw one, put it back, 10 times: red 8, " +
          "blue 2. Estimate: more red or more blue in the bag?",
        a: "Probably more red - 8 out of 10 draws were red." },
      { q: "A dice has faces 1, 1, 2, 3, 4, 5. Is rolling a 1 more likely than a 5? " +
          "Explain.",
        a: "Yes - 1 is on 2 faces, 5 is on only 1 face." },
    ],
  },
};

// ===========================================================================
// Session 3 : Show the Data
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Show the Data",
  callout: "Read the title, the scale and the key first.",
  watchFor: "Reading the nearest gridline (B or C in Hinge 1): on a scale of 2s, " +
    "halfway between 6 and 8 is 7. Counting pictures and ignoring the key (A or D " +
    "in Hinge 2), or dropping the half picture (C). Column graphs with uneven " +
    "scales or no title or labels.",
  mildSteps: ["First, find the row.", "Next, count the pictures: 1 picture = 1.",
    "Then, colour the columns to match."],
  like: (d, x, y, w) => {
    D.pictoRows(d, x, y + 2, [["apples", 4]], { d: 13, w: 150 });
    L.bold(d, "1 picture = 1 apple", x, y + 28, 150, { size: 8.5, color: C.BLUE });
    L.bold(d, "4 apples", x, y + 42, 150, { size: 9.5, color: C.ANSWER });
    D.columnAxes(d, x + 190, y, 70, 52, ["apples"], 5, 1, [4]);
    lines(d, x + 280, y + 6, w - 280, ["Count the pictures.", "Colour the column",
      "up to the same number."]);
  },
  body: (d, x, y, w) => {
    L.bold(d, "Our pets", x, y, 200, { size: 10 });
    D.pictoRows(d, x, y + 14, [["dogs", 5], ["cats", 3], ["fish", 2]],
      { d: 14, rowH: 24, w: 200 });
    L.bold(d, "1 picture = 1 pet", x, y + 90, 200, { size: 8.5, color: C.BLUE });
    let ry = y + 108;
    ry = slot(d, "(a)", "How many dogs?", x, ry, 240, { qw: 150, gap: 8 });
    ry = slot(d, "(b)", "How many more dogs than cats?", x, ry, 240, { qw: 170, gap: 8 });
    slot(d, "(c)", "How many pets in all?", x, ry, 240, { qw: 150, gap: 8 });
    const rx = x + 265;
    L.bold(d, "Now colour the columns to match.", rx, y, 240, { size: 10 });
    D.columnAxes(d, rx, y + 20, 240, 140, ["dogs", "cats", "fish"], 6, 1, null);
    return y + 168;
  },
  scaffoldKey: ["(a) 5 dogs  (b) 2 more  (c) 10 pets.  Columns: dogs to 5, cats to 3, " +
    "fish to 2."],
  parts: [
    { label: "Part 1", answers: ["5 dogs", "2 more", "10 pets"] },
    { label: "Part 2", answers: ["4 columns, scale 0 to 10, title and labels",
      "blue most, green least", "3 more"] },
    { label: "Part 3", answers: ["8", "5", "30"] },
  ],
  ext: {
    blurb: "the mode",
    steps: ["First, make a frequency table.", "Next, find the highest frequency.",
      "Then, choose a display and say why."],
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
      { q: "Pets: dog 6, cat 9, fish 4, bird 9. What is the mode? Is there more than " +
          "one?",
        a: "Two modes: cat and bird (9 each)." },
      { q: "Film ratings out of 5: 4, 5, 3, 4, 4, 5, 2, 4, 5. Make a frequency " +
          "table. What is the mode?",
        a: "2:1, 3:1, 4:4, 5:3. Mode = 4 (not the biggest rating)." },
      { q: "Would you show the ratings as a column graph or a pictograph with key 2? " +
          "Explain.",
        a: "Open. Column graph: small numbers, easy to compare. Accept either with a " +
          "reason." },
    ],
  },
};

// ===========================================================================
// Session 4 : Our Class Investigation
// ===========================================================================

const S4 = {
  n: 4,
  topic: "Our Class Investigation",
  callout: "Ask. Collect. Record. Show. Answer.",
  watchFor: "Yes / no or pushy survey questions (A or C in Hinge 1): give fair " +
    "choices plus other. Multiplying by the key instead of sharing into groups " +
    "(C in Hinge 2: 11 votes with key 2 is 5 and a half pictures, not 22). Calling " +
    "a fair spinner broken after 20 spins.",
  mildSteps: ["First, read the votes.", "Next, tally them in the table.",
    "Then, count, and draw 1 circle for each vote."],
  like: (d, x, y, w) => {
    L.bold(d, "Votes: cat dog dog cat dog", x, y, 220, { size: 10 });
    D.table(d, x, y + 15, [56, 70, 50], [["Pet", "Tally", "Votes"],
      ["dog", { tally: 3 }, "3"], ["cat", { tally: 2 }, "2"]],
    { rowH: 15, size: 8.5, colors: { "1,2": C.ANSWER, "2,2": C.ANSWER } });
    D.pictoRows(d, x + 200, y + 15, [["dog", 3], ["cat", 2]], { d: 11, rowH: 15,
      w: 110, labelW: 34 });
    lines(d, x + 320, y + 12, w - 320, ["Dog is most", "popular: 3 votes."]);
  },
  body: (d, x, y, w) => {
    L.bold(d, "Votes:  dog  dog  cat  fish  dog  cat  dog", x, y, 300, { size: 11 });
    D.table(d, x, y + 20, [70, 120, 70], [["Pet", "Tally", "Votes"],
      ["dog", "", ""], ["cat", "", ""], ["fish", "", ""], ["Total", "", ""]],
    { rowH: 24, size: 10, fills: { "4,1": "#EEEEEE" } });
    const ry = y + 140;
    const rx = x + 290;
    let qy = y;
    qy = slot(d, "(a)", "How many dogs?", rx, qy, 220, { qw: 90, gap: 8 });
    qy = slot(d, "(b)", "Most popular?", rx, qy, 220, { qw: 90, gap: 8 });
    qy = slot(d, "", "Least popular?", rx, qy, 220, { qw: 90, gap: 8 });
    qy = slot(d, "(c)", "Votes in all?", rx, qy, 220, { qw: 90, gap: 10 });
    L.bold(d, "Draw 1 circle for each vote:", rx, qy, 220, { size: 9 });
    D.pictoRows(d, rx, qy + 14, [["dog", null], ["cat", null], ["fish", null]],
      { rowH: 22, w: 220, labelW: 40 });
    return Math.max(ry, qy + 14 + 66);
  },
  scaffoldKey: ["Table: dog 4, cat 2, fish 1, total 7.  (a) 4 dogs  (b) dog most, " +
    "fish least  (c) 7 votes.  Picture rows: 4, 2 and 1 circles."],
  parts: [
    { label: "Part 1", answers: ["4 dogs", "dog most, fish least", "7 votes"] },
    { label: "Part 2", answers: ["open: e.g. sushi, pasta, wraps or other?",
      "pasta most, other least (or the class vote numbers)",
      "4 and a half pictures"] },
    { label: "Part 3", answers: ["not fair - green is 3 parts of 4",
      "no - 20 spins vary", "Pasta is most popular: 9 of 22 votes."] },
  ],
  ext: {
    blurb: "is the game fair?",
    panelH: 108,
    steps: ["First, list every outcome in a table.",
      "Next, count the outcomes for each player.",
      "Then, decide if it is fair, and fix it."],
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
      D.table(d, x, y + 4, [12, 12, 12, 12, 12, 12, 12].map((v) => v + 1), rows,
        { rowH: 11.5, size: 7, colors: colors });
      lines(d, x + 108, y, 190, ["Difference of 2 dice: 36 outcomes.",
        "0 or 1 (green): 16 outcomes.", "2, 3, 4 or 5 (red): 20 outcomes.",
        "Not fair - 16 is not the same as 20."], { size: 8.5 });
    },
    questions: [
      { q: "Roll 2 dice. Runner A moves on a difference of 0, 1 or 2. Runner B on 3, " +
          "4 or 5. Count each runner's outcomes. Is it fair?",
        a: "A 24, B 12. Not fair - A is twice as likely to move." },
      { q: "Change the rules to make it fair. Which differences does each runner " +
          "get? Prove it.",
        a: "e.g. A: 1 or 2 (10 + 8 = 18). B: 0, 3, 4 or 5 (6 + 6 + 4 + 2 = 18)." },
      { q: "Write a fair survey question for 'Which day is best for our picnic?' " +
          "with balanced choices.",
        a: "e.g. Which day suits you best: Monday, Tuesday, Wednesday, Thursday or " +
          "Friday? (no pushy wording)" },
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
