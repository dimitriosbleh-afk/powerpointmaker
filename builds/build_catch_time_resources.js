/**
 * Week 7, Term 3 2026 - Time & Duration (Year 3/4) - CATCH companion resources.
 *
 * Rebuilds every PDF in output/CATCH_Week7_Time_And_Duration/Resources so it
 * matches the CATCH deck, and so each sheet IS the "Your Turn" task from that
 * session's You Do slide:
 *
 *   Practice sheet   = the WARM column   (core set for today)
 *   Enabling Scaffold= the MILD column   (two copies per page, models pre-drawn)
 *   Extension        = the SPICY column  (problem solving and justifying)
 *   Answer Key       = all three tiers on one page
 *
 * Filenames are unchanged so the deck's existing hyperlinks keep working.
 *
 * Usage:  node builds/build_catch_time_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;

const OUT = path.join(__dirname, "..", "output", "CATCH_Week7_Time_And_Duration", "Resources");

const TOPIC = {
  1: "Units of Time",
  2: "Reading Clocks",
  3: "Estimating Time",
  4: "am and pm",
  5: "Elapsed Time",
};
const PRACTICE_NAME = {
  1: "Units of Time Practice",
  2: "Reading Clocks Practice",
  3: "Estimating Time Practice",
  4: "am and pm Practice",
  5: "Elapsed Time Practice",
};

const warnings = [];
function guard(y, label) {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
  return y;
}

// -- shared page furniture --------------------------------------------------

function pageTop(doc, session, tier, subtitle) {
  let y = L.header(doc, {
    title: "Session " + session + "   |   " + TOPIC[session],
    subtitle: subtitle,
    tier: tier,
  });
  y = L.nameDate(doc, M, y, CW);
  return y + 8;
}

function pageBottom(doc, session, tier) {
  const label = { core: "Practice Sheet", spicy: "Extension", key: "Answer Key" }[tier];
  L.footer(doc, "Session " + session + "  |  " + TOPIC[session] + "  |  " + label +
    "  |  Year 3/4 Numeracy  |  CATCH");
}

/** Numbered prompt with a trailing answer rule on the same line. */
function qLine(doc, n, prompt, x, y, w, answerW) {
  const aw = answerW || 90;
  L.bold(doc, n + ".", x, y, 16, { size: 10.5 });
  const pw = w - 18 - aw - 8;
  const h = L.measure(doc, prompt, pw, { size: 10.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 18, y, pw, { size: 10.5 });
  L.rule(doc, x + w - aw, y + 12, aw);
  return y + Math.max(h, 15) + 8;
}

/** Prompt on its own line, then n ruled working lines beneath. */
function qLines(doc, n, prompt, x, y, w, lines, gap) {
  L.bold(doc, n + ".", x, y, 16, { size: 10.5 });
  const h = L.measure(doc, prompt, w - 18, { size: 10.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 18, y, w - 18, { size: 10.5 });
  return L.writingLines(doc, x + 18, y + h + 1, w - 18, lines, gap || 21);
}

/** Prompt on its own line, then an open working box. */
function qBox(doc, n, prompt, x, y, w, boxH, boxLabel) {
  L.bold(doc, n + ".", x, y, 16, { size: 10.5 });
  const h = L.measure(doc, prompt, w - 18, { size: 10.5, font: "Sans-Bold" });
  L.bold(doc, prompt, x + 18, y, w - 18, { size: 10.5 });
  L.workingBox(doc, x + 18, y + h + 4, w - 18, boxH, boxLabel || "Show your working here");
  return y + h + 8 + boxH;
}

/** Conversion set-out frame:  "5 minutes  =  [  ]  x 60  =  [  ]  seconds" */
function convertFrame(doc, x, y, w, lhs, op, unit, opts) {
  const o = opts || {};
  const size = o.size || 10.5;
  const h = o.h || 26;
  const b1 = o.boxW || 46;
  const b2 = o.boxW2 || b1 + 14;
  const lhsW = o.lhsW || 92;
  const opW = o.opW || 32;
  const ty = y + h / 2 - size * 0.66;
  L.bold(doc, lhs, x, ty, lhsW, { size: size, nowrap: true });
  let cx = x + lhsW;
  L.bold(doc, "=", cx, ty, 10, { size: size, nowrap: true });
  cx += 12;
  L.rrect(doc, cx, y, b1, h, 3, "#FFFFFF", C.CHALK, 1.1);
  cx += b1 + 4;
  L.bold(doc, op, cx, ty, opW, { size: size, color: C.RED, nowrap: true, align: "center" });
  cx += opW + 2;
  L.bold(doc, "=", cx, ty, 10, { size: size, nowrap: true });
  cx += 12;
  L.rrect(doc, cx, y, b2, h, 3, "#FFFFFF", C.CHALK, 1.1);
  cx += b2 + 6;
  L.bold(doc, unit, cx, ty, Math.max(24, x + w - cx), { size: size, nowrap: true });
  return y + h;
}

/** Two-up page frame for the enabling scaffolds. */
const HALF = { tops: [30, 440], h: 360, cut: 416 };
function twoUp(doc, drawHalf) {
  HALF.tops.forEach((top, i) => drawHalf(top, i));
  L.cutLine(doc, HALF.cut);
}

function halfHeader(doc, session, subtitle, top) {
  let y = L.header(doc, {
    title: "Session " + session + " - " + TOPIC[session],
    subtitle: subtitle, tier: "mild", compact: true, y: top,
  });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 170, "#5A625F");
  return y + 18;
}

// -- worked example panels (mirror the You Do slides) -----------------------

const WORKED = {
  1(doc, x, y, w) {
    L.bold(doc, "4 minutes = ? seconds", x, y, w, { size: 13 });
    L.txt(doc, "Going DOWN a unit, so multiply.", x, y + 19, w, { size: 9.5, color: C.RED });
    L.unitLadder(doc, x, y + 34, w * 0.62, [{ from: "1 minute", op: "x 60", to: "60 seconds" }],
      { rowH: 26, size: 9.5, arrowW: 48 });
    L.bold(doc, "4 x 60 = 240", x, y + 68, w * 0.62, { size: 14, color: C.BLUE, align: "center" });
    L.rrect(doc, x, y + 92, w * 0.62, 22, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "4 minutes = 240 seconds", x, y + 97, w * 0.62, { size: 11.5, color: C.ANSWER, align: "center" });
    // reference ladder on the right
    const rx = x + w * 0.66;
    const rw = w - w * 0.66;
    L.bold(doc, "Remember", rx, y, rw, { size: 9, color: C.CHALK_MID });
    const refs = ["60 seconds = 1 minute", "60 minutes = 1 hour", "24 hours = 1 day", "7 days = 1 week"];
    refs.forEach((t, i) => {
      L.rrect(doc, rx, y + 14 + i * 24, rw, 20, 3, C.LIGHTBLUE, C.BLUE, 0.9);
      L.bold(doc, t, rx, y + 19 + i * 24, rw, { size: 8.5, align: "center" });
    });
  },
  2(doc, x, y, w) {
    L.clock(doc, x + 52, y + 50, 44, 2, 15, { marks: "minutes" });
    const tx = x + 112;
    const tw = w - 112;
    L.bold(doc, "Short hand just past 2  ->  hour 2", tx, y + 8, tw, { size: 10.5 });
    L.bold(doc, "Long hand on 3  ->  count by 5s  ->  15 minutes", tx, y + 26, tw,
      { size: 10.5, color: C.RED });
    L.txt(doc, "Write the hour first, then the minutes.", tx, y + 46, tw, { size: 9, color: C.CHALK_MID });
    L.digital(doc, tx, y + 62, 92, 30, "2:15");
    L.rrect(doc, tx + 102, y + 62, tw - 102, 30, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "quarter past 2", tx + 102, y + 71, tw - 102, { size: 11, color: C.ANSWER, align: "center" });
  },
  3(doc, x, y, w) {
    L.clock(doc, x + 52, y + 50, 44, 3, 40, { marks: null });
    const tx = x + 112;
    const tw = w - 112;
    L.bold(doc, "No marks - use the numbers as your scale.", tx, y + 8, tw, { size: 10.5, color: C.RED });
    L.bold(doc, "Short hand past 3  ->  hour 3", tx, y + 26, tw, { size: 10.5 });
    L.bold(doc, "Long hand on 8  ->  5, 10, 15 ... 40 minutes", tx, y + 44, tw, { size: 10.5 });
    L.digital(doc, tx, y + 64, 92, 30, "3:40");
    L.rrect(doc, tx + 102, y + 64, tw - 102, 30, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "about 20 to 4", tx + 102, y + 73, tw - 102, { size: 11, color: C.ANSWER, align: "center" });
  },
  4(doc, x, y, w) {
    L.bold(doc, "Soccer at 5 o'clock, after school", x, y, w, { size: 12.5 });
    L.txt(doc, "After school is the afternoon. The afternoon sits in the pm half.", x, y + 18, w,
      { size: 9.5, color: C.RED });
    L.dayBar(doc, x + 6, y + 54, w - 12, 24, { events: [{ at: 0.708, label: "5 pm" }] });
    L.rrect(doc, x + w / 2 - 60, y + 100, 120, 24, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "5 pm", x + w / 2 - 60, y + 106, 120, { size: 13, color: C.ANSWER, align: "center" });
  },
  5(doc, x, y, w) {
    L.bold(doc, "How long from 2:00 to 3:30?", x, y, w, { size: 12.5 });
    L.txt(doc, "Count ON from the start. Jump the whole hours first, then the minutes.",
      x, y + 18, w, { size: 9.5, color: C.RED });
    L.jumpLine(doc, x + 30, y + 68, w - 70, ["2:00", "3:00", "3:30"],
      [{ from: 0, to: 1, label: "1 hour" }, { from: 1, to: 2, label: "30 min" }]);
    L.bold(doc, "1 hour  +  30 minutes", x, y + 92, w, { size: 10.5, color: C.CHALK });
    L.rrect(doc, x + w / 2 - 80, y + 110, 160, 22, 4, "#EAF4E6", C.ANSWER, 1.2);
    L.bold(doc, "1 hour 30 minutes", x + w / 2 - 80, y + 116, 160, { size: 11.5, color: C.ANSWER, align: "center" });
  },
};
const WORKED_H = { 1: 152, 2: 122, 3: 124, 4: 156, 5: 152 };

const CALLOUT = {
  1: "Same unit first, then compare!",
  2: "Short hand first, every time!",
  3: "Close is good enough - but show your thinking!",
  4: "Which half of the day is it in?",
  5: "Hours first, then the minutes!",
};

// ===========================================================================
// SESSION 1 - Units of Time
// ===========================================================================

function s1Practice(doc) {
  let y = pageTop(doc, 1, "core", "Your Turn - convert between units, then compare");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[1], WORKED[1]) + 12;

  y = L.section(doc, "Part 1 - Convert", M, y, CW, C.CORE);
  y = L.instruction(doc, "Going DOWN a unit makes the number bigger, so multiply. " +
    "Going UP a unit makes it smaller, so divide.", M, y, CW);
  y += 2;
  const conv = [
    ["a)  5 minutes", "x 60", "seconds"],
    ["b)  4 hours", "x 60", "minutes"],
    ["c)  3 hours", "x 60", "minutes"],
    ["d)  2 days", "x 24", "hours"],
    ["e)  120 seconds", "/ 60", "minutes"],
    ["f)  180 seconds", "/ 60", "minutes"],
  ];
  conv.forEach((c, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    convertFrame(doc, M + col * (CW / 2 + 8), y + row * 32, CW / 2 - 10, c[0], c[1], c[2],
      { size: 9, boxW: 28, boxW2: 32, opW: 26, h: 24, lhsW: 76 });
  });
  y += 3 * 32 + 6;

  y = L.section(doc, "Part 2 - Same unit first, then compare", M, y, CW, C.CORE);
  y = L.instruction(doc, "Change both times to the same unit. Write them in the boxes, " +
    "then circle the longer one.", M, y, CW);
  y += 2;
  const cmp = [["3 minutes", "150 seconds", "seconds"], ["1 hour", "80 minutes", "minutes"],
    ["2 days", "50 hours", "hours"]];
  cmp.forEach((c, i) => {
    const ry = y + i * 34;
    L.bold(doc, String.fromCharCode(97 + i) + ")", M, ry + 7, 14, { size: 10 });
    L.rrect(doc, M + 16, ry, 96, 24, 3, C.PANEL, C.RULE, 0.9);
    L.bold(doc, c[0], M + 16, ry + 7, 96, { size: 10, align: "center" });
    L.bold(doc, "or", M + 116, ry + 7, 20, { size: 9.5, color: C.CHALK_MID, align: "center" });
    L.rrect(doc, M + 138, ry, 96, 24, 3, C.PANEL, C.RULE, 0.9);
    L.bold(doc, c[1], M + 138, ry + 7, 96, { size: 10, align: "center" });
    L.txt(doc, "in " + c[2] + ":", M + 244, ry + 8, 56, { size: 9, color: C.CHALK_MID });
    L.rrect(doc, M + 296, ry, 58, 24, 3, "#FFFFFF", C.CHALK, 1.1);
    L.bold(doc, "and", M + 356, ry + 7, 24, { size: 9, color: C.CHALK_MID, align: "center" });
    L.rrect(doc, M + 382, ry, 58, 24, 3, "#FFFFFF", C.CHALK, 1.1);
    L.txt(doc, "longer:", M + 446, ry + 8, 40, { size: 9, color: C.CHALK_MID });
    L.rule(doc, M + 446, ry + 22, 65);
  });
  y += 3 * 34 + 4;

  y = L.section(doc, "Part 3 - Show what you know", M, y, CW, C.CORE);
  y = qLines(doc, 1, "Order these from shortest to longest:   90 seconds,   2 minutes,   1 hour.",
    M, y, CW, 1);
  y = qLines(doc, 2, "Explain why you cannot compare 2 minutes with 100 seconds straight away.",
    M, y + 2, CW, 2);

  L.callout(doc, CALLOUT[1], M, Math.max(y + 6, 748), CW);
  pageBottom(doc, 1, "core");
  guard(y, "S1 practice");
}

function s1Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 1, "Your Turn (Mild) - change minutes and hours", top);

    // printed ladder
    L.rrect(doc, M, y, CW, 44, 4, "#F6F9FB", C.BLUE, 1);
    L.bold(doc, "Your ladder", M + 8, y + 6, 70, { size: 8.5, color: C.CHALK_MID });
    L.unitLadder(doc, M + 78, y + 8, 190, [{ from: "1 minute", op: "x 60", to: "60 seconds" }],
      { rowH: 28, size: 9, arrowW: 40 });
    L.unitLadder(doc, M + 288, y + 8, 190, [{ from: "1 hour", op: "x 60", to: "60 minutes" }],
      { rowH: 28, size: 9, arrowW: 40 });
    y += 50;

    // worked model
    L.rrect(doc, M, y, CW, 34, 4, "#EAF4E6", C.ANSWER, 1.1);
    L.bold(doc, "Like this:", M + 8, y + 11, 54, { size: 9, color: C.ANSWER });
    L.bold(doc, "4 minutes", M + 62, y + 11, 60, { size: 10 });
    L.bold(doc, "=", M + 124, y + 11, 10, { size: 10 });
    L.rrect(doc, M + 136, y + 5, 34, 24, 3, "#FFFFFF", C.ANSWER, 1);
    L.bold(doc, "4", M + 136, y + 11, 34, { size: 10, align: "center", color: C.ANSWER });
    L.bold(doc, "x 60", M + 174, y + 11, 30, { size: 10, color: C.RED });
    L.bold(doc, "=", M + 208, y + 11, 10, { size: 10 });
    L.rrect(doc, M + 220, y + 5, 44, 24, 3, "#FFFFFF", C.ANSWER, 1);
    L.bold(doc, "240", M + 220, y + 11, 44, { size: 10, align: "center", color: C.ANSWER });
    L.bold(doc, "seconds", M + 270, y + 11, 60, { size: 10 });
    L.ital(doc, "Down a unit, so multiply.", M + 336, y + 12, 170, { size: 8.5, color: C.RED });
    y += 42;

    const qs = [["1.   2 minutes", "x 60", "seconds"], ["2.   3 minutes", "x 60", "seconds"],
      ["3.   2 hours", "x 60", "minutes"]];
    qs.forEach((q, i) => {
      convertFrame(doc, M + 4, y + i * 40, CW - 8, q[0], q[1], q[2], { boxW: 44, h: 28, lhsW: 96 });
    });
    y += 3 * 40 + 2;

    L.rrect(doc, M, y, CW, 30, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Tip:", M + 8, y + 9, 24, { size: 9, color: C.CORE });
    L.txt(doc, "Going down a unit makes the number BIGGER. 2 minutes is 120 seconds, not 2 seconds.",
      M + 32, y + 9, CW - 40, { size: 9, color: C.CHALK });
    y += 36;

    L.bold(doc, "Now try one on your own:  4 hours = ______ minutes", M + 4, y, CW - 8, { size: 9.5 });
  });
  L.footer(doc, "Session 1  |  Units of Time  |  Enabling Scaffold  |  Year 3/4 Numeracy  |  CATCH");
}

function s1Extension(doc) {
  let y = pageTop(doc, 1, "spicy", "Your Turn (Spicy) - convert, compare and justify");
  y = L.workedPanel(doc, M, y, CW, 74, (d, x, yy, w) => {
    L.bold(d, "Two-step converting:   1 hour = 60 minutes,  so  3 hours = 3 x 60 = 180 minutes.",
      x, yy, w, { size: 10 });
    L.txt(d, "For bigger jumps, take one step at a time:  1 day = 24 hours,  then 24 x 60 minutes.",
      x, yy + 17, w, { size: 9.5, color: C.RED });
    L.bold(d, "Always finish with a sentence:  '1 day = 1440 minutes.'", x, yy + 34, w,
      { size: 9.5, color: C.ANSWER });
  }, "Worked example - two steps, one at a time") + 12;

  y = L.section(doc, "Part 1 - Two-step converting", M, y, CW, C.SPICY);
  y = qBox(doc, 1, "How many minutes are there in 1 day? Show both steps.", M, y, CW, 52);
  y = qBox(doc, 2, "How many seconds are there in 5 minutes 30 seconds?", M, y + 6, CW, 52);

  y = L.section(doc, "Part 2 - Compare and justify", M, y + 8, CW, C.SPICY);
  y = qBox(doc, 3, "Which is longer, 150 seconds or 3 minutes? Change both to the same unit, " +
    "then write a sentence explaining how you know.", M, y, CW, 56);
  y = qLines(doc, 4, "Ravi says: 'My swimming lesson took 45 minutes, so that is 45 x 60 = 2700 hours.' " +
    "What has Ravi done wrong?", M, y + 6, CW, 2);

  y = L.section(doc, "Part 3 - Choose the unit and explain", M, y + 8, CW, C.SPICY);
  y = L.instruction(doc, "Write the best unit for each event, then explain your choice for ONE of them.",
    M, y, CW);
  const events = ["a)  One heartbeat", "b)  Brushing your teeth", "c)  A school holiday"];
  events.forEach((e, i) => {
    const bx = M + i * (CW / 3);
    L.bold(doc, e, bx + 4, y, 108, { size: 9, nowrap: true });
    L.rule(doc, bx + 4, y + 16, CW / 3 - 20);
  });
  y += 26;
  y = qLines(doc, 5, "My explanation:", M, y, CW, 2);

  L.callout(doc, CALLOUT[1], M, Math.max(y + 6, 748), CW);
  pageBottom(doc, 1, "spicy");
  guard(y, "S1 extension");
}

// ===========================================================================
// SESSION 2 - Reading clocks to the minute
// ===========================================================================

function clockRow(doc, x, y, w, items, opts) {
  const o = opts || {};
  const n = items.length;
  const cellW = w / n;
  const r = o.r || 40;
  items.forEach((it, i) => {
    const cx = x + cellW * i + cellW / 2;
    L.bold(doc, it.tag, x + cellW * i, y, cellW, { size: 9.5, color: C.CHALK_MID, align: "center" });
    L.clock(doc, cx, y + 18 + r, r, it.hour, it.minute, it.opts || {});
    let by = y + 18 + 2 * r + 8;
    if (o.fields !== false) {
      L.txt(doc, "Hour: ______", x + cellW * i, by, cellW, { size: 9, align: "center" });
      L.txt(doc, "Minutes: ______", x + cellW * i, by + 14, cellW, { size: 9, align: "center" });
      by += 30;
    }
    if (o.digitalBlank !== false) L.digitalBlank(doc, cx - 40, by, 80, 26);
    if (it.answer) {
      L.bold(doc, it.answer, x + cellW * i, by + 4, cellW, { size: 12, color: C.ANSWER, align: "center" });
    }
  });
  return y + 18 + 2 * r + 8 + (o.fields === false ? 0 : 30) + (o.digitalBlank === false ? 0 : 26);
}

function s2Practice(doc) {
  let y = pageTop(doc, 2, "core", "Your Turn - read clocks to the nearest 5 minutes");
  y = L.workedPanel(doc, M, y, CW, 104, WORKED[2]) + 14;

  y = L.section(doc, "Part 1 - Read the clock", M, y, CW, C.CORE);
  y = L.instruction(doc, "Short hand for the hour. Then count the minutes by 5s.", M, y, CW);
  y = clockRow(doc, M, y + 2, CW, [
    { tag: "a)", hour: 3, minute: 20 },
    { tag: "b)", hour: 7, minute: 45 },
    { tag: "c)", hour: 11, minute: 5 },
  ], { r: 31 }) + 8;

  y = L.section(doc, "Part 2 - Match the clock to the digital time", M, y, CW, C.CORE);
  y = L.instruction(doc, "Write the letter of the matching digital time in the box under " +
    "each clock. One letter is not used.", M, y, CW);
  const dy = y + 2;
  const cw4 = CW / 4;
  ["9:10", "4:05", "1:35", "4:25"].forEach((t, i) => {
    const bx = M + cw4 * i;
    L.bold(doc, "ABCD"[i], bx + 4, dy + 4, 14, { size: 9.5, color: C.CHALK_MID });
    L.digital(doc, bx + 20, dy, cw4 - 34, 22, t, { size: 13 });
  });
  const cy2 = dy + 32;
  const cw3 = CW / 3;
  [[1, 35], [9, 10], [4, 25]].forEach((t, i) => {
    const cx = M + cw3 * i + cw3 / 2;
    L.clock(doc, cx, cy2 + 23, 22, t[0], t[1], { marks: "minutes" });
    L.rrect(doc, cx - 17, cy2 + 50, 34, 20, 3, "#FFFFFF", C.CHALK, 1.1);
  });
  y = cy2 + 76;

  y = L.section(doc, "Part 3 - Draw the hands", M, y, CW, C.CORE);
  y = L.instruction(doc, "Draw a SHORT hand for the hour and a LONG hand for the minutes.",
    M, y, CW);
  const drawY = y + 2;
  ["5:40", "8:15", "12:30"].forEach((t, i) => {
    const cx = M + CW / 6 + (CW / 3) * i;
    L.digital(doc, cx - 40, drawY, 80, 22, t, { size: 13 });
    L.clock(doc, cx, drawY + 28 + 30, 30, null, null, { marks: "minutes", hands: false });
  });
  y = drawY + 28 + 60 + 4;

  L.callout(doc, CALLOUT[2], M, Math.max(y + 4, 748), CW);
  pageBottom(doc, 2, "core");
  guard(y, "S2 practice");
}

function s2Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 2, "Your Turn (Mild) - o'clock, half past, quarter past", top);

    L.rrect(doc, M, y, CW, 30, 4, "#F6F9FB", C.BLUE, 1);
    L.bold(doc, "Step 1:", M + 8, y + 9, 40, { size: 9, color: C.BLUE });
    L.txt(doc, "SHORT hand = the hour.", M + 48, y + 9, 130, { size: 9 });
    L.bold(doc, "Step 2:", M + 190, y + 9, 40, { size: 9, color: C.BLUE });
    L.txt(doc, "LONG hand = the minutes. The blue numbers show them.",
      M + 230, y + 9, 250, { size: 9 });
    y += 38;

    // worked model + three questions in one row of four clocks
    const cellW = CW / 4;
    const model = { hour: 2, minute: 15 };
    const items = [model, { hour: 3, minute: 0 }, { hour: 6, minute: 30 }, { hour: 8, minute: 15 }];
    const tags = ["Like this:", "1.", "2.", "3."];
    items.forEach((it, i) => {
      const cx = M + cellW * i + cellW / 2;
      L.bold(doc, tags[i], M + cellW * i + 6, y, cellW, { size: 9,
        color: i === 0 ? C.ANSWER : C.CHALK });
      L.clock(doc, cx, y + 16 + 36, 36, it.hour, it.minute, { marks: "fives", minuteNumbers: true });
      const by = y + 16 + 72 + 12;
      if (i === 0) {
        L.bold(doc, "Hour:  2", M + cellW * i, by, cellW, { size: 8.5, color: C.ANSWER, align: "center" });
        L.bold(doc, "Minutes:  15", M + cellW * i, by + 12, cellW, { size: 8.5, color: C.ANSWER, align: "center" });
        L.digital(doc, cx - 32, by + 26, 64, 22, "2:15", { size: 12 });
      } else {
        L.txt(doc, "Hour: _____", M + cellW * i, by, cellW, { size: 8.5, align: "center" });
        L.txt(doc, "Minutes: _____", M + cellW * i, by + 12, cellW, { size: 8.5, align: "center" });
        L.digitalBlank(doc, cx - 32, by + 26, 64, 22, { size: 11 });
      }
    });
    y += 16 + 72 + 12 + 48 + 12;

    L.rrect(doc, M, y, CW, 30, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Watch out:", M + 8, y + 9, 56, { size: 9, color: C.CORE });
    L.txt(doc, "If the short hand is BETWEEN two numbers, write the SMALLER one. It has not got there yet.",
      M + 66, y + 9, CW - 74, { size: 9 });
    y += 38;

    L.bold(doc, "Say it out loud:", M + 4, y, 90, { size: 9, color: C.CHALK_MID });
    L.txt(doc, "'The short hand is just past ____, so the hour is ____.'", M + 96, y, CW - 100, { size: 9 });
  });
  L.footer(doc, "Session 2  |  Reading Clocks  |  Enabling Scaffold  |  Year 3/4 Numeracy  |  CATCH");
}

function s2Extension(doc) {
  let y = pageTop(doc, 2, "spicy", "Your Turn (Spicy) - read to the exact minute");
  y = L.workedPanel(doc, M, y, CW, 106, (d, x, yy, w) => {
    L.clock(d, x + 40, yy + 38, 34, 4, 23, { marks: "minutes" });
    const tx = x + 90;
    const tw = w - 90;
    L.bold(d, "Long hand just past 4  ->  count 5, 10, 15, 20, then 3 little marks  ->  23 minutes",
      tx, yy + 4, tw, { size: 9.5 });
    L.bold(d, "Short hand is BETWEEN 4 and 5, so the hour is still 4.", tx, yy + 24, tw,
      { size: 9.5, color: C.RED });
    L.digital(d, tx, yy + 44, 78, 26, "4:23", { size: 15 });
    L.bold(d, "23 minutes past 4", tx + 88, yy + 51, tw - 88, { size: 10.5, color: C.ANSWER });
  }, "Worked example - counting on from the 5s") + 12;

  y = L.section(doc, "Part 1 - Read to the exact minute", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Count by 5s to the last number, then count the little marks one by one.",
    M, y, CW);
  y = clockRow(doc, M, y + 2, CW, [
    { tag: "a)", hour: 9, minute: 52 },
    { tag: "b)", hour: 1, minute: 38 },
    { tag: "c)", hour: 10, minute: 7 },
  ], { r: 36, fields: false }) + 10;

  y = L.section(doc, "Part 2 - Past and to", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Write each time the other way. Past the hour, or to the next hour.",
    M, y, CW);
  const pt = [["7:50", "______ minutes to ______"], ["2:40", "______ minutes to ______"],
    ["11:25", "______ minutes past ______"]];
  pt.forEach((p, i) => {
    const ry = y + i * 26;
    L.digital(doc, M + 4, ry, 62, 22, p[0], { size: 12 });
    L.bold(doc, "is the same as", M + 74, ry + 6, 84, { size: 9.5, color: C.CHALK_MID });
    L.bold(doc, p[1], M + 162, ry + 6, 200, { size: 10.5 });
  });
  y += 3 * 26 + 6;

  y = L.section(doc, "Part 3 - Explain the hour", M, y, CW, C.SPICY);
  const mistakeY = y;
  L.clock(doc, M + 44, mistakeY + 40, 34, 5, 55, { marks: "minutes" });
  L.bold(doc, "4.", M + 92, mistakeY, 14, { size: 10.5 });
  L.bold(doc, "Mia read this clock and wrote 6:55. Explain her mistake and write the correct time.",
    M + 108, mistakeY, CW - 108, { size: 10.5 });
  L.writingLines(doc, M + 108, mistakeY + 26, CW - 108, 3, 20);
  y = mistakeY + 92;

  y = qLines(doc, 5, "The minute hand is on 7 and the hour hand is just past 10. What is the time? " +
    "How did you decide the hour?", M, y, CW, 2);

  L.callout(doc, CALLOUT[2], M, Math.max(y + 6, 748), CW);
  pageBottom(doc, 2, "spicy");
  guard(y, "S2 extension");
}

// ===========================================================================
// SESSION 3 - Clocks with no marks, and estimating
// ===========================================================================

function s3Practice(doc) {
  let y = pageTop(doc, 3, "core", "Your Turn - read unmarked clocks and estimate");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[3], WORKED[3]) + 12;

  y = L.section(doc, "Part 1 - Read the clock with no marks", M, y, CW, C.CORE);
  y = L.instruction(doc, "There are no little marks. Use the numbers as your scale and count by 5s.",
    M, y, CW);
  y = clockRow(doc, M, y + 2, CW, [
    { tag: "a)", hour: 2, minute: 25, opts: { marks: null } },
    { tag: "b)", hour: 7, minute: 10, opts: { marks: null } },
    { tag: "c)", hour: 11, minute: 50, opts: { marks: null } },
  ], { r: 36, fields: false }) + 10;

  y = L.section(doc, "Part 2 - The hand is between two numbers", M, y, CW, C.CORE);
  y = L.instruction(doc, "Land on the number BEFORE, then estimate the extra minutes. " +
    "Write about ___ : ___ and say how you know.", M, y, CW);
  const estY = y + 2;
  [[4, 23], [9, 47]].forEach((t, i) => {
    const bx = M + i * (CW / 2 + 6);
    const bw = CW / 2 - 6;
    L.rrect(doc, bx, estY, bw, 108, 4, "#FFFFFF", C.RULE, 1);
    L.bold(doc, String.fromCharCode(97 + i) + ")", bx + 8, estY + 6, 20, { size: 9.5 });
    L.clock(doc, bx + 46, estY + 54, 34, t[0], t[1], { marks: null });
    L.txt(doc, "It is past ______", bx + 92, estY + 20, bw - 100, { size: 9.5 });
    L.txt(doc, "About ______ minutes", bx + 92, estY + 40, bw - 100, { size: 9.5 });
    L.txt(doc, "My reading:", bx + 92, estY + 60, bw - 100, { size: 9.5 });
    L.digitalBlank(doc, bx + 92, estY + 74, 74, 24, { size: 12 });
  });
  y = estY + 108 + 10;

  y = L.section(doc, "Part 3 - Estimate how long", M, y, CW, C.CORE);
  y = L.instruction(doc, "Choose a sensible unit. Then write what you compared it with.", M, y, CW);
  const evY = y + 2;
  const evs = ["Eating your lunch", "Brushing your teeth", "A whole maths lesson"];
  L.bold(doc, "Event", M + 8, evY, 150, { size: 9, color: C.CHALK_MID });
  L.bold(doc, "My estimate", M + 176, evY, 100, { size: 9, color: C.CHALK_MID });
  L.bold(doc, "I compared it with...", M + 300, evY, 180, { size: 9, color: C.CHALK_MID });
  evs.forEach((e, i) => {
    const ry = evY + 16 + i * 28;
    L.bold(doc, e, M + 8, ry + 4, 160, { size: 10 });
    L.rule(doc, M + 176, ry + 18, 110);
    L.rule(doc, M + 300, ry + 18, CW - 308);
  });
  y = evY + 16 + 3 * 28 + 6;

  L.callout(doc, CALLOUT[3], M, Math.max(y + 4, 748), CW);
  pageBottom(doc, 3, "core");
  guard(y, "S3 practice");
}

function s3Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 3, "Your Turn (Mild) - count by 5s around the clock", top);

    L.rrect(doc, M, y, CW, 28, 4, "#F6F9FB", C.BLUE, 1);
    L.bold(doc, "Count with me:", M + 8, y + 8, 76, { size: 9, color: C.BLUE });
    L.bold(doc, "5   10   15   20   25   30   35   40   45   50   55   60",
      M + 88, y + 8, CW - 96, { size: 10, color: C.CHALK });
    y += 36;

    const cellW = CW / 4;
    const items = [{ hour: 3, minute: 40 }, { hour: 2, minute: 20 },
      { hour: 8, minute: 35 }, { hour: 6, minute: 55 }];
    const tags = ["Like this:", "1.", "2.", "3."];
    items.forEach((it, i) => {
      const cx = M + cellW * i + cellW / 2;
      L.bold(doc, tags[i], M + cellW * i + 6, y, cellW, { size: 9,
        color: i === 0 ? C.ANSWER : C.CHALK });
      L.clock(doc, cx, y + 16 + 36, 36, it.hour, it.minute, { marks: "fives", minuteNumbers: true });
      const by = y + 16 + 72 + 12;
      if (i === 0) {
        L.bold(doc, "Long hand on 8", M + cellW * i, by, cellW, { size: 8.5, color: C.ANSWER, align: "center" });
        L.bold(doc, "Count 5s to 40", M + cellW * i, by + 12, cellW, { size: 8.5, color: C.ANSWER, align: "center" });
        L.digital(doc, cx - 32, by + 26, 64, 22, "3:40", { size: 12 });
      } else {
        L.txt(doc, "Long hand on ____", M + cellW * i, by, cellW, { size: 8.5, align: "center" });
        L.txt(doc, "____ minutes", M + cellW * i, by + 12, cellW, { size: 8.5, align: "center" });
        L.digitalBlank(doc, cx - 32, by + 26, 64, 22, { size: 11 });
      }
    });
    y += 16 + 72 + 12 + 48 + 12;

    L.bold(doc, "4.   How long does it take to eat your lunch? Tick your estimate.", M + 4, y, CW - 8,
      { size: 10 });
    y += 16;
    ["about 2 minutes", "about 20 minutes", "about 2 hours"].forEach((opt, i) => {
      const bx = M + 8 + i * (CW / 3);
      L.rrect(doc, bx, y, 14, 14, 2, "#FFFFFF", C.CHALK, 1.1);
      L.txt(doc, opt, bx + 20, y + 2, CW / 3 - 30, { size: 9.5 });
    });
    y += 24;
    L.rrect(doc, M, y, CW, 28, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Tip:", M + 8, y + 8, 22, { size: 9, color: C.CORE });
    L.txt(doc, "An estimate is a smart, close answer. Close is good enough - just say how you know.",
      M + 32, y + 8, CW - 40, { size: 9 });
  });
  L.footer(doc, "Session 3  |  Estimating Time  |  Enabling Scaffold  |  Year 3/4 Numeracy  |  CATCH");
}

function s3Extension(doc) {
  let y = pageTop(doc, 3, "spicy", "Your Turn (Spicy) - estimate, order and justify");
  y = L.workedPanel(doc, M, y, CW, 102, (d, x, yy, w) => {
    L.clock(d, x + 40, yy + 36, 32, 8, 13, { marks: null });
    const tx = x + 88;
    const tw = w - 88;
    L.bold(d, "No marks and the hand is between 2 and 3.", tx, yy + 2, tw, { size: 9.5, color: C.RED });
    L.bold(d, "Land on 2 (that is 10 minutes), then estimate a few more.", tx, yy + 20, tw, { size: 9.5 });
    L.bold(d, "About 13 minutes past 8.", tx, yy + 38, tw, { size: 10.5, color: C.ANSWER });
    L.ital(d, "Justify it: 'the hand is just past 2, so it is a bit more than 10 minutes.'",
      tx, yy + 56, tw, { size: 9, color: C.CHALK_MID });
  }, "Worked example - estimate, then justify") + 12;

  y = L.section(doc, "Part 1 - Estimate and justify", M, y, CW, C.SPICY);
  const p1y = y + 2;
  [[4, 7], [10, 52]].forEach((t, i) => {
    const bx = M + i * (CW / 2 + 6);
    const bw = CW / 2 - 6;
    L.rrect(doc, bx, p1y, bw, 104, 4, "#FFFFFF", C.RULE, 1);
    L.bold(doc, String.fromCharCode(97 + i) + ")", bx + 8, p1y + 6, 20, { size: 9.5 });
    L.clock(doc, bx + 46, p1y + 52, 32, t[0], t[1], { marks: null });
    L.txt(doc, "My reading:", bx + 90, p1y + 14, bw - 98, { size: 9.5 });
    L.digitalBlank(doc, bx + 90, p1y + 28, 72, 24, { size: 12 });
    L.txt(doc, "How I know:", bx + 90, p1y + 58, bw - 98, { size: 9.5 });
    L.rule(doc, bx + 90, p1y + 82, bw - 100, C.RULE);
    L.rule(doc, bx + 90, p1y + 96, bw - 100, C.RULE);
  });
  y = p1y + 104 + 10;

  y = L.section(doc, "Part 2 - Order four events", M, y, CW, C.SPICY);
  y = L.instruction(doc, "Estimate each one in a sensible unit, then number them 1 to 4 " +
    "from shortest to longest.", M, y, CW);
  const oy = y + 2;
  L.bold(doc, "Event", M + 30, oy, 180, { size: 9, color: C.CHALK_MID });
  L.bold(doc, "My estimate", M + 230, oy, 110, { size: 9, color: C.CHALK_MID });
  L.bold(doc, "Order", M + 400, oy, 60, { size: 9, color: C.CHALK_MID });
  ["A sneeze", "A lunch break", "A maths lesson", "A whole school day"].forEach((e, i) => {
    const ry = oy + 15 + i * 25;
    L.bold(doc, e, M + 30, ry + 3, 190, { size: 10 });
    L.rule(doc, M + 230, ry + 16, 140);
    L.rrect(doc, M + 400, ry, 34, 20, 3, "#FFFFFF", C.CHALK, 1.1);
  });
  y = oy + 15 + 4 * 25 + 8;

  y = qLines(doc, 3, "How long would it take to walk once around the school oval? " +
    "Give your estimate and say what you compared it with.", M, y, CW, 2);
  y = qLines(doc, 4, "Ari says: 'This clock has no marks, so nobody can read it.' Write a reply to Ari.",
    M, y + 4, CW, 2);

  L.callout(doc, CALLOUT[3], M, Math.max(y + 6, 748), CW);
  pageBottom(doc, 3, "spicy");
  guard(y, "S3 extension");
}

// ===========================================================================
// SESSION 4 - am and pm
// ===========================================================================

function s4Practice(doc) {
  let y = pageTop(doc, 4, "core", "Your Turn - label times with am and pm");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[4], WORKED[4]) + 12;

  y = L.section(doc, "Part 1 - Label am or pm", M, y, CW, C.CORE);
  y = L.instruction(doc, "Picture the event. Decide which half of the day it is in. " +
    "Then circle am or pm.", M, y, CW);
  const evs = [["Waking up", "7:00"], ["Play lunch", "11:00"], ["School finishes", "3:30"],
    ["Eating dinner", "6:00"], ["Cartoons before school", "7:30"], ["Going to bed", "8:30"]];
  const ly = y + 2;
  evs.forEach((e, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const bx = M + col * (CW / 2 + 6);
    const bw = CW / 2 - 6;
    const by = ly + row * 28;
    L.bold(doc, e[0], bx + 2, by + 5, 130, { size: 10 });
    L.rrect(doc, bx + 136, by, 44, 22, 3, C.PANEL, C.RULE, 0.9);
    L.bold(doc, e[1], bx + 136, by + 6, 44, { size: 10, align: "center" });
    L.rrect(doc, bx + 188, by, 32, 22, 11, "#FFFFFF", C.CHALK, 1.1);
    L.bold(doc, "am", bx + 188, by + 6, 32, { size: 10, align: "center" });
    L.rrect(doc, bx + 224, by, 32, 22, 11, "#FFFFFF", C.CHALK, 1.1);
    L.bold(doc, "pm", bx + 224, by + 6, 32, { size: 10, align: "center" });
  });
  y = ly + 3 * 28 + 8;

  y = L.section(doc, "Part 2 - Order a day", M, y, CW, C.CORE);
  y = L.instruction(doc, "Mark each time on the day bar with its letter, then number them " +
    "1 to 5 from earliest to latest.", M, y, CW);
  const dbY = y + 12;
  L.dayBar(doc, M + 20, dbY, CW - 40, 26);
  y = dbY + 50;
  const ords = [["A", "6:30 am"], ["B", "8:00 pm"], ["C", "12:00 pm"], ["D", "1:15 pm"], ["E", "9:45 am"]];
  ords.forEach((o, i) => {
    const bx = M + i * (CW / 5);
    L.bold(doc, o[0] + "   " + o[1], bx, y, CW / 5, { size: 10, align: "center" });
    L.rrect(doc, bx + CW / 10 - 17, y + 15, 34, 22, 3, "#FFFFFF", C.CHALK, 1.1);
  });
  y += 44;

  y = L.section(doc, "Part 3 - Midday or midnight", M, y, CW, C.CORE);
  y = qLine(doc, 1, "12 pm is ...", M, y, CW, 380);
  y = qLine(doc, 2, "12 am is ...", M, y, CW, 380);
  y = qLines(doc, 3, "Is 12:30 am closer to lunch time or the middle of the night? How do you know?",
    M, y, CW, 2);

  L.callout(doc, CALLOUT[4], M, Math.max(y + 4, 748), CW);
  pageBottom(doc, 4, "core");
  guard(y, "S4 practice");
}

function s4Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 4, "Your Turn (Mild) - morning is am, afternoon and night is pm", top);

    L.dayBar(doc, M + 24, y + 14, CW - 48, 24, { events: [{ at: 0.708, label: "5 pm  (soccer)" }] });
    y += 14 + 24 + 22;
    L.ital(doc, "Mark each question number on the bar before you answer it.", M, y, CW,
      { size: 8.5, color: C.CHALK_MID, align: "center" });
    y += 16;

    // worked model row
    L.rrect(doc, M, y, CW, 26, 4, "#EAF4E6", C.ANSWER, 1.1);
    L.bold(doc, "Like this:", M + 8, y + 8, 50, { size: 9, color: C.ANSWER });
    L.bold(doc, "Soccer at 5 o'clock, after school", M + 62, y + 8, 190, { size: 9.5 });
    L.bold(doc, "afternoon", M + 258, y + 8, 66, { size: 9.5, color: C.ANSWER });
    L.bold(doc, "5 pm", M + 336, y + 8, 60, { size: 10, color: C.ANSWER });
    y += 34;

    L.bold(doc, "Event", M + 26, y, 170, { size: 8.5, color: C.CHALK_MID });
    L.bold(doc, "Morning, afternoon or night?", M + 200, y, 150, { size: 8.5, color: C.CHALK_MID });
    L.bold(doc, "Circle one", M + 372, y, 100, { size: 8.5, color: C.CHALK_MID });
    y += 14;

    [["1.", "Breakfast at 7 o'clock"], ["2.", "Play lunch at 11 o'clock"],
      ["3.", "Bedtime at 8 o'clock"]].forEach((q, i) => {
      const ry = y + i * 34;
      L.bold(doc, q[0], M + 4, ry + 7, 18, { size: 10 });
      L.bold(doc, q[1], M + 26, ry + 7, 172, { size: 10 });
      L.rule(doc, M + 200, ry + 20, 156);
      L.rrect(doc, M + 372, ry, 40, 24, 12, "#FFFFFF", C.CHALK, 1.2);
      L.bold(doc, "am", M + 372, ry + 7, 40, { size: 10, align: "center" });
      L.rrect(doc, M + 420, ry, 40, 24, 12, "#FFFFFF", C.CHALK, 1.2);
      L.bold(doc, "pm", M + 420, ry + 7, 40, { size: 10, align: "center" });
    });
    y += 3 * 34 + 4;

    L.rrect(doc, M, y, CW, 26, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Ask yourself:", M + 8, y + 8, 66, { size: 9, color: C.CORE });
    L.txt(doc, "Is it BEFORE midday or AFTER midday? Before = am. After = pm.",
      M + 78, y + 8, CW - 86, { size: 9 });
  });
  L.footer(doc, "Session 4  |  am and pm  |  Enabling Scaffold  |  Year 3/4 Numeracy  |  CATCH");
}

function s4Extension(doc) {
  let y = pageTop(doc, 4, "spicy", "Your Turn (Spicy) - the tricky 12s and ordering a day");
  y = L.workedPanel(doc, M, y, CW, 132, (d, x, yy, w) => {
    L.bold(d, "The two 12s are the ones that catch people out.", x, yy, w, { size: 10.5, color: C.RED });
    L.dayBar(d, x + 20, yy + 34, w - 40, 22, {
      events: [{ at: 0.5, label: "12 pm = midday" }],
    });
    L.bold(d, "12 pm is the MIDDLE of the day.   12 am is the MIDDLE of the night.",
      x, yy + 92, w, { size: 10, color: C.ANSWER, align: "center" });
  }, "Worked example - reading the two 12s") + 12;

  y = L.section(doc, "Part 1 - The tricky 12s", M, y, CW, C.SPICY);
  y = qLine(doc, 1, "A shop closes at 12 am. What time of day is that really?", M, y, CW, 190);
  y = qLines(doc, 2, "Write down how YOU remember which 12 is midday. " +
    "It has to work for someone else too.", M, y, CW, 2);

  y = L.section(doc, "Part 2 - Order across a whole day", M, y + 4, CW, C.SPICY);
  y = L.instruction(doc, "Number these 1 to 6 from earliest to latest. Watch the two 12s.",
    M, y, CW);
  const times = ["11:45 pm", "6:15 am", "12:05 am", "12:10 pm", "3:30 pm", "9:00 am"];
  const ty = y + 2;
  times.forEach((t, i) => {
    const bx = M + (i % 3) * (CW / 3);
    const by = ty + Math.floor(i / 3) * 34;
    L.rrect(doc, bx + 6, by, 26, 24, 3, "#FFFFFF", C.CHALK, 1.2);
    L.digital(doc, bx + 38, by, 76, 24, t, { size: 13 });
  });
  y = ty + 2 * 34 + 6;

  y = L.section(doc, "Part 3 - Explain your choice", M, y, CW, C.SPICY);
  y = qLines(doc, 3, "The last bus leaves at 12:15 am. Jo arrives at 12:15 in the middle of the day " +
    "and the bus is gone. Explain what Jo got wrong.", M, y, CW, 3);
  y = qBox(doc, 4, "Write two times of your own - one am and one pm. Name an event for each " +
    "and explain how you know which label it takes.", M, y + 4, CW, 70, "Write your two times and reasons here");

  L.callout(doc, CALLOUT[4], M, Math.max(y + 6, 748), CW);
  pageBottom(doc, 4, "spicy");
  guard(y, "S4 extension");
}

// ===========================================================================
// SESSION 5 - Elapsed time
// ===========================================================================

/** Blank counting-on line: stops shown, jump labels left empty. */
function blankJumpRow(doc, x, y, w, tag, prompt, stops, jumps) {
  L.bold(doc, tag, x, y + 20, 18, { size: 10.5 });
  L.bold(doc, prompt, x + 18, y + 20, 100, { size: 10.5, nowrap: true });
  L.jumpLine(doc, x + 124, y + 44, 214, stops, jumps, { rise: 22, size: 8 });
  const tx = x + w - 150;
  L.bold(doc, "Total:", tx, y + 38, 34, { size: 9.5, nowrap: true });
  L.rrect(doc, tx + 36, y + 32, 32, 22, 3, "#FFFFFF", C.CHALK, 1.1);
  L.txt(doc, "h", tx + 72, y + 38, 10, { size: 9, nowrap: true });
  L.rrect(doc, tx + 84, y + 32, 32, 22, 3, "#FFFFFF", C.CHALK, 1.1);
  L.txt(doc, "min", tx + 120, y + 38, 26, { size: 9, nowrap: true });
  return y + 70;
}

function s5Practice(doc) {
  let y = pageTop(doc, 5, "core", "Your Turn - how long between two times");
  y = L.workedPanel(doc, M, y, CW, WORKED_H[5], WORKED[5]) + 12;

  y = L.section(doc, "Part 1 - Count on", M, y, CW, C.CORE);
  y = L.instruction(doc, "Mark the start and the finish. Jump the whole hours first, " +
    "then the minutes. Write each jump above its arrow.", M, y, CW);
  y += 4;
  y = blankJumpRow(doc, M, y, CW, "a)", "9:15 to 10:45", ["9:15", "10:15", "10:45"],
    [{ from: 0, to: 1 }, { from: 1, to: 2 }]);
  y = blankJumpRow(doc, M, y, CW, "b)", "8:00 to 9:30", ["8:00", "9:00", "9:30"],
    [{ from: 0, to: 1 }, { from: 1, to: 2 }]);
  y = blankJumpRow(doc, M, y, CW, "c)", "3:00 to 5:15", ["3:00", "", "", "5:15"],
    [{ from: 0, to: 1 }, { from: 1, to: 2 }, { from: 2, to: 3 }]);

  y = L.section(doc, "Part 2 - Word problems", M, y + 2, CW, C.CORE);
  y = qBox(doc, 1, "The bus leaves at 8:00 am and arrives at 9:30 am. How long is the trip?",
    M, y, CW, 48, "Draw your number line and show every jump");
  y = qBox(doc, 2, "Netball training starts at 4:20 pm and finishes at 5:50 pm. How long is training?",
    M, y + 6, CW, 48, "Draw your number line and show every jump");

  L.callout(doc, CALLOUT[5], M, Math.max(y + 6, 748), CW);
  pageBottom(doc, 5, "core");
  guard(y, "S5 practice");
}

function s5Scaffold(doc) {
  twoUp(doc, (top) => {
    let y = halfHeader(doc, 5, "Your Turn (Mild) - count on along the line", top);

    // worked model
    L.rrect(doc, M, y, CW, 48, 4, "#EAF4E6", C.ANSWER, 1.1);
    L.bold(doc, "Like this:  2:00 to 3:30", M + 8, y + 18, 150, { size: 9.5, color: C.ANSWER,
      nowrap: true });
    L.jumpLine(doc, M + 170, y + 30, 190, ["2:00", "3:00", "3:30"],
      [{ from: 0, to: 1, label: "1 hour" }, { from: 1, to: 2, label: "30 min" }],
      { rise: 18, size: 7.5 });
    L.bold(doc, "= 1 hour 30 min", M + 380, y + 24, 100, { size: 9.5, color: C.ANSWER,
      nowrap: true });
    y += 56;

    L.ital(doc, "The jumps are drawn for you. Write how big each jump is, then add them up.",
      M, y, CW, { size: 8.5, color: C.CHALK_MID });
    y += 12;

    const qs = [["1.", "9:00 to 11:00", ["9:00", "10:00", "11:00"]],
      ["2.", "2:00 to 4:00", ["2:00", "3:00", "4:00"]],
      ["3.", "3:00 to 3:30", ["3:00", "3:15", "3:30"]]];
    qs.forEach((q, i) => {
      const ry = y + i * 60;
      L.bold(doc, q[0], M + 2, ry + 18, 16, { size: 10 });
      L.bold(doc, q[1], M + 20, ry + 18, 90, { size: 10, nowrap: true });
      L.jumpLine(doc, M + 120, ry + 40, 206, q[2], [{ from: 0, to: 1 }, { from: 1, to: 2 }],
        { rise: 20, size: 8 });
      L.bold(doc, "Total:", M + 350, ry + 34, 36, { size: 9.5, nowrap: true });
      L.rrect(doc, M + 388, ry + 28, 34, 22, 3, "#FFFFFF", C.CHALK, 1.1);
      L.txt(doc, "h", M + 426, ry + 34, 10, { size: 9, nowrap: true });
      L.rrect(doc, M + 440, ry + 28, 34, 22, 3, "#FFFFFF", C.CHALK, 1.1);
      L.txt(doc, "min", M + 478, ry + 34, 24, { size: 9, nowrap: true });
    });
    y += 3 * 60;

    L.rrect(doc, M, y, CW, 24, 4, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "Remember:", M + 8, y + 7, 58, { size: 9, color: C.CORE });
    L.txt(doc, "Write the answer as hours and minutes - '1 hour 30 minutes', not '1:30'.",
      M + 70, y + 7, CW - 78, { size: 9 });
  });
  L.footer(doc, "Session 5  |  Elapsed Time  |  Enabling Scaffold  |  Year 3/4 Numeracy  |  CATCH");
}

function s5Extension(doc) {
  let y = pageTop(doc, 5, "spicy", "Your Turn (Spicy) - awkward starts and crossing midday");
  y = L.workedPanel(doc, M, y, CW, 118, (d, x, yy, w) => {
    L.bold(d, "8:40 to 10:20 - jump to the next o'clock first.", x, yy, w, { size: 10.5 });
    L.jumpLine(d, x + 30, yy + 54, w - 90, ["8:40", "9:00", "10:00", "10:20"],
      [{ from: 0, to: 1, label: "20 min" }, { from: 1, to: 2, label: "1 hour" },
        { from: 2, to: 3, label: "20 min" }], { rise: 24 });
    L.bold(d, "20 min + 1 hour + 20 min  =  1 hour 40 minutes", x, yy + 82, w,
      { size: 10, color: C.ANSWER, align: "center" });
  }, "Worked example - jump to the next o'clock first") + 12;

  y = L.section(doc, "Part 1 - Count on with awkward starts", M, y, CW, C.SPICY);
  y = qBox(doc, 1, "How long from 11:30 am to 1:00 pm? Careful - this one crosses midday.",
    M, y, CW, 64, "Draw your number line and label every jump");
  y = qBox(doc, 2, "How long from 8:40 to 11:10?", M, y + 6, CW, 64,
    "Draw your number line and label every jump");

  y = L.section(doc, "Part 2 - Working backwards", M, y + 6, CW, C.SPICY);
  y = qBox(doc, 3, "A film starts at 6:45 pm and runs for 1 hour 40 minutes. " +
    "What time does it finish?", M, y, CW, 64, "Show your jumps");

  y = L.section(doc, "Part 3 - Explain your jumps", M, y + 6, CW, C.SPICY);
  y = qLines(doc, 4, "Sam wrote '2:15' as the answer for how long a trip took. " +
    "Explain why that is not a duration.", M, y, CW, 2);
  y = qLines(doc, 5, "Why is it easier to jump to the next o'clock first, " +
    "instead of jumping a whole hour straight away?", M, y + 4, CW, 2);

  L.callout(doc, CALLOUT[5], M, Math.max(y + 6, 748), CW);
  pageBottom(doc, 5, "spicy");
  guard(y, "S5 extension");
}

// ===========================================================================
// Answer keys
// ===========================================================================

const ANSWERS = {
  1: {
    core: [
      ["Part 1 - Convert", ["a)  5 x 60 = 300 seconds", "b)  4 x 60 = 240 minutes",
        "c)  120 / 60 = 2 minutes", "d)  3 x 60 = 180 minutes",
        "e)  180 / 60 = 3 minutes", "f)  2 x 24 = 48 hours"]],
      ["Part 2 - Compare (same unit first)", [
        "a)  180 s and 150 s  ->  3 minutes is longer",
        "b)  60 min and 80 min  ->  80 minutes is longer",
        "c)  48 h and 50 h  ->  50 hours is longer"]],
      ["Part 3 - Show what you know", [
        "1.  90 seconds,  2 minutes,  1 hour",
        "2.  They are different units, so the numbers do not compare. Change both to seconds first: 2 minutes = 120 seconds, which is more than 100 seconds."]],
    ],
    mild: ["1.  2 x 60 = 120 seconds", "2.  3 x 60 = 180 seconds", "3.  2 x 60 = 120 minutes",
      "Own try:  4 x 60 = 240 minutes"],
    spicy: ["1.  1 day = 24 hours, 24 x 60 = 1440 minutes",
      "2.  5 x 60 = 300, plus 30 = 330 seconds",
      "3.  3 minutes = 180 seconds, which is more than 150 seconds. 3 minutes is longer.",
      "4.  Ravi multiplied when the unit was already minutes, and he changed the unit to hours. 45 minutes stays 45 minutes; in seconds it is 45 x 60 = 2700 seconds.",
      "5.  a) seconds   b) minutes   c) days (or weeks). Explanation should name the event's length."],
  },
  2: {
    core: [
      ["Part 1 - Read the clock", ["a)  hour 3, 20 minutes  ->  3:20",
        "b)  hour 7, 45 minutes  ->  7:45", "c)  hour 11, 5 minutes  ->  11:05"]],
      ["Part 2 - Match", ["Clock 1 -> 1:35", "Clock 2 -> 9:10", "Clock 3 -> 4:25",
        "4:05 is not used."]],
      ["Part 3 - Draw the hands", [
        "5:40  short hand between 5 and 6 (closer to 6), long hand on 8",
        "8:15  short hand just past 8, long hand on 3",
        "12:30  short hand between 12 and 1, long hand on 6"]],
    ],
    mild: ["1.  hour 3, 0 minutes  ->  3:00", "2.  hour 6, 30 minutes  ->  6:30",
      "3.  hour 8, 15 minutes  ->  8:15"],
    spicy: ["1.  a) 9:52   b) 1:38   c) 10:07",
      "2.  7:50 = 10 minutes to 8;  2:40 = 20 minutes to 3;  11:25 = 25 minutes past 11",
      "3.  The short hand is nearly at 6 but has not reached it, so the hour is still 5. The time is 5:55.",
      "4.  10:35. The short hand is past 10 but not yet at 11, so the hour is 10."],
  },
  3: {
    core: [
      ["Part 1 - No marks", ["a)  2:25", "b)  7:10", "c)  11:50"]],
      ["Part 2 - Hand between numbers", [
        "a)  past 4, about 23 minutes  ->  about 4:23 (accept 4:20 to 4:25)",
        "b)  past 9, about 47 minutes  ->  about 9:47 (accept 9:45 to 9:50)"]],
      ["Part 3 - Estimate how long", [
        "Eating lunch: about 15 to 20 minutes",
        "Brushing teeth: about 2 minutes",
        "A maths lesson: about 60 minutes",
        "Accept any sensible estimate with a comparison."]],
    ],
    mild: ["1.  long hand on 4, 20 minutes  ->  2:20", "2.  long hand on 7, 35 minutes  ->  8:35",
      "3.  long hand on 11, 55 minutes  ->  6:55", "4.  about 20 minutes"],
    spicy: ["1.  a) about 4:07   b) about 10:52. Reasoning names the number before and the extra minutes.",
      "2.  A sneeze (seconds), a maths lesson (about 1 hour), a lunch break (about 45 minutes), a whole school day (about 6 hours). Order: sneeze 1, lunch break 2, maths lesson 3, school day 4. Accept a lesson-before-lunch order if the estimates support it.",
      "3.  Any sensible estimate in minutes with a comparison, e.g. 'about 5 minutes, because it takes me about 1 minute to walk to the office'.",
      "4.  You can still read it. The numbers are the scale, and each number is 5 minutes."],
  },
  4: {
    core: [
      ["Part 1 - Label am or pm", ["Waking up 7:00 am", "Play lunch 11:00 am",
        "School finishes 3:30 pm", "Dinner 6:00 pm", "Cartoons before school 7:30 am",
        "Bed 8:30 pm"]],
      ["Part 2 - Order a day", ["A 6:30 am = 1", "E 9:45 am = 2", "C 12:00 pm = 3",
        "D 1:15 pm = 4", "B 8:00 pm = 5"]],
      ["Part 3 - Midday or midnight", ["1.  12 pm is midday, the middle of the day.",
        "2.  12 am is midnight, the middle of the night.",
        "3.  12:30 am is the middle of the night. It is just after midnight, hours before lunch."]],
    ],
    mild: ["1.  Breakfast at 7 o'clock - morning - am",
      "2.  Play lunch at 11 o'clock - morning - am",
      "3.  Bedtime at 8 o'clock - night - pm"],
    spicy: ["1.  Midnight - the middle of the night, not lunchtime.",
      "2.  Any workable memory hook, e.g. 'pm starts at midday, so 12 pm is midday'.",
      "3.  12:05 am = 1, 6:15 am = 2, 9:00 am = 3, 12:10 pm = 4, 3:30 pm = 5, 11:45 pm = 6",
      "4.  Jo read 12:15 am as the middle of the day. 12:15 am is just after midnight; the middle of the day is 12:15 pm.",
      "5.  Any two sensible times with events and a before/after midday reason."],
  },
  5: {
    core: [
      ["Part 1 - Count on", ["a)  9:15 -> 10:15 is 1 hour, 10:15 -> 10:45 is 30 min. Total 1 hour 30 minutes.",
        "b)  8:00 -> 9:00 is 1 hour, 9:00 -> 9:30 is 30 min. Total 1 hour 30 minutes.",
        "c)  3:00 -> 4:00 -> 5:00 is 2 hours, 5:00 -> 5:15 is 15 min. Total 2 hours 15 minutes."]],
      ["Part 2 - Word problems", ["1.  8:00 am -> 9:00 am is 1 hour, then 30 min. Total 1 hour 30 minutes.",
        "2.  4:20 -> 5:20 is 1 hour, 5:20 -> 5:50 is 30 min. Total 1 hour 30 minutes."]],
    ],
    mild: ["1.  1 hour + 1 hour = 2 hours", "2.  1 hour + 1 hour = 2 hours",
      "3.  15 min + 15 min = 30 minutes"],
    spicy: ["1.  11:30 am -> 12:00 pm is 30 min, 12:00 pm -> 1:00 pm is 1 hour. Total 1 hour 30 minutes.",
      "2.  8:40 -> 9:00 is 20 min, 9:00 -> 11:00 is 2 hours, 11:00 -> 11:10 is 10 min. Total 2 hours 30 minutes.",
      "3.  6:45 pm + 1 hour = 7:45 pm, + 15 min = 8:00 pm, + 25 min = 8:25 pm. It finishes at 8:25 pm.",
      "4.  2:15 is a time on a clock - it tells you WHEN. A duration tells you HOW LONG, so it should be written as 2 hours 15 minutes.",
      "5.  Jumping to the next o'clock gives you a friendly number to work from, so the hours are easy to count and only the small minutes are left."],
  },
};

function answerKey(doc, session) {
  let y = L.header(doc, {
    title: "Session " + session + "   |   " + TOPIC[session],
    subtitle: "Answer Key - all three tiers (teacher copy)",
    tier: "key",
  }) + 6;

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
  L.rrect(doc, M, y, CW, 44, 4, "#F1F4F3", C.CHALK, 1);
  L.bold(doc, "Watch for", M + 10, y + 7, 80, { size: 9.5, color: C.CHALK });
  L.txt(doc, WATCH_FOR[session], M + 10, y + 21, CW - 20, { size: 9, color: C.CHALK_MID });
  y += 52;

  L.footer(doc, "Session " + session + "  |  " + TOPIC[session] +
    "  |  Answer Key  |  Year 3/4 Numeracy  |  CATCH");
  guard(y, "S" + session + " answers");
}

const WATCH_FOR = {
  1: "Students who divide when they should multiply. Going DOWN a unit makes the number bigger. Also watch for comparing two different units without converting first.",
  2: "The hour rounded UP when the short hand is close to the next number. Recast it: the short hand has not got there yet, so write the smaller hour.",
  3: "Students who freeze because there is no exact answer. An estimate needs a reason, not certainty. Accept a range and push for the thinking.",
  4: "The two 12s. Midday is 12 pm and midnight is 12 am. Also watch for 'after school' being labelled am.",
  5: "Answers written as 2:15 instead of 2 hours 15 minutes, and jumps that are drawn but never added together.",
};

// ===========================================================================
// Build
// ===========================================================================

const JOBS = [];
for (let s = 1; s <= 5; s++) {
  JOBS.push([PRACTICE_NAME[s], [s1Practice, s2Practice, s3Practice, s4Practice, s5Practice][s - 1], s]);
  JOBS.push(["Enabling Scaffold", [s1Scaffold, s2Scaffold, s3Scaffold, s4Scaffold, s5Scaffold][s - 1], s]);
  JOBS.push(["Extension", [s1Extension, s2Extension, s3Extension, s4Extension, s5Extension][s - 1], s]);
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
      // A teacher (or Acrobat) holding the file open locks it on Windows.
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
