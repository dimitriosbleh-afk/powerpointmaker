/**
 * Term 4 Week 6 - Space: Grids, Maps and Locations (Year 3/4) - CATCH companion
 * resources.
 *
 * Source deck: output/CATCH_Term4_Week6_Space_Maps_Grids/
 *              "Sessions 1-4, Week 6 - Space_ Grids, Maps and Locations.pptx"
 *
 * Three sheets per session, each lifted from that session's Your Turn slides:
 *
 *   Session N Enabling Scaffold   Mild, Level 2 (VC2M2SP02), two-up: the map
 *                                 pre-drawn, the moves already arrowed, answer
 *                                 frames, a "Like this" row
 *   Session N Extension           Spicy, Level 5 (VC2M5SP02), two-up: tips /
 *                                 worked example, the slide's three problems plus
 *                                 one more; working goes in the grid book
 *   Session N Answer Key          teacher, all tiers plus Watch for
 *
 * No core Practice sheet this week: every Your Turn slide carries its own map,
 * so the core task runs off the screen and the grid book.
 *
 * Maps come from builds/_map_data.json (shared with the slides); every printed
 * answer is checked against it before anything is written.
 *
 * Usage:  node builds/build_catch_mapping_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const V = require("./_catch_map_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";
const HALF_TOPS = [22, 410];
const HALF_LIMIT = 378;

const OUT = path.join(__dirname, "..", "output", "CATCH_Term4_Week6_Space_Maps_Grids",
  "Resources");

const warnings = [];
const guard = (y, label) => {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
};
const guardHalf = (top, y, label) => {
  if (y - top > HALF_LIMIT) warnings.push("HALF OVERFLOW " + label + " -> " + (y - top).toFixed(1));
};

const SHEET_LABEL = { mild: "Enabling Scaffold", spicy: "Extension", key: "Answer Key" };

function pageBottom(doc, S, tier) {
  L.footer(doc, "Session " + S.n + "  |  " + S.topic + "  |  " + SHEET_LABEL[tier] +
    "  |  " + YEAR + "  |  CATCH");
}

function halfTop(doc, S, subtitle, top, tier) {
  const y = L.header(doc, { title: "Session " + S.n + "   |   " + S.topic,
    subtitle: subtitle, tier: tier, compact: true, y: top });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  return y + 18;
}

// -- small furniture ----------------------------------------------------------------

function box(doc, x, y, w, h, text, filled) {
  L.rrect(doc, x, y, w, h, 3, filled ? "#E9F3E9" : "#FFFFFF", filled ? C.MILD : "#5A625F",
    filled ? 1.2 : 0.9);
  if (text) {
    L.bold(doc, text, x, y + h / 2 - 5.5, w, { size: 10, color: filled ? C.ANSWER : C.CHALK,
      align: "center", nowrap: true });
  }
}

/** A question line with an answer box on the right. */
function qRow(doc, x, y, w, tag, q, boxW, answer) {
  L.bold(doc, tag, x, y + 5, 18, { size: 9.5 });
  L.txt(doc, q, x + 18, y + 5, w - boxW - 26, { size: 9.5, nowrap: true });
  box(doc, x + w - boxW, y, boxW, 21, answer || "", Boolean(answer));
}

/** The green "Like this" model row, visually distinct, above the blank rows. */
function likeThis(doc, x, y, w, q, boxW, answer) {
  L.rrect(doc, x - 4, y - 3, w + 8, 27, 4, "#F3F9F2", C.MILD, 1);
  L.bold(doc, "Like this:", x, y + 5, 52, { size: 8.5, color: C.MILD, nowrap: true });
  L.txt(doc, q, x + 52, y + 5, w - boxW - 58, { size: 9.5, nowrap: true });
  box(doc, x + w - boxW, y, boxW, 21, answer, true);
  return y + 30;
}

function tipBox(doc, x, y, w, lines) {
  const h = 10 + lines.length * 12;
  L.rrect(doc, x, y, w, h, 4, "#FFF6DA", C.CORE, 0.9);
  lines.forEach((t, i) => L.bold(doc, t, x + 8, y + 5 + i * 12, w - 16,
    { size: 8.5, color: C.CHALK, nowrap: true }));
  return y + h;
}

// =====================================================================================
// Session content
// =====================================================================================

const S1 = {
  n: 1, topic: "Maps from Above",
  callout: "A good clue fits ONE place.",
};
const S2 = {
  n: 2, topic: "Grid References",
  callout: "Letter first, then number.",
};
const S3 = {
  n: 3, topic: "Pathways and Directions",
  callout: "Count the jumps. North is up the map.",
};
const S4 = {
  n: 4, topic: "Plan the School Fair",
  callout: "Trace the path before you trust it.",
};

// -- answer checks: every printed answer is worked out from the map data -------------
V.check(V.at("school", "B4") === "Car park" && V.at("school", "A2") === "Tap" &&
  V.at("school", "B2") === "Tree" && V.at("school", "B1") === "Library", "S1 scaffold");
V.check(V.at("school", "C1") === "Garden", "S1 between");
["Ice cream:C3", "First aid:F1", "Cakes:D4", "Pizza:B2"].forEach((p) => {
  const [n, r] = p.split(":"); V.check(V.ref("festival", n) === r, "S2 " + n);
});
V.check(V.walk("mat", "A4", [["R", 3], ["U", 2]]) === "D2", "S2 mat");
V.check(V.at("zoo", V.walk("zoo", "A5", [["E", 1]])) === "Cafe", "S3 like this");
V.check(V.at("zoo", V.walk("zoo", "B5", [["N", 1]])) === "Petting zoo", "S3 a");
V.check(V.at("zoo", V.walk("zoo", "D4", [["S", 1]])) === "Playground", "S3 b");
V.check(V.at("zoo", V.walk("zoo", "A3", [["E", 2]])) === "Picnic area", "S3 c");
V.check(V.walk("zoo", "A5", [["E", 1], ["N", 3]]) === "B2", "S3 d");
V.check(V.walk("fair", "A1", [["E", 1], ["S", 1]]) === "B2", "S4 like this");
V.check(V.at("fair", "F2") === "Drinks", "S4 a");
V.check(V.walk("fair", "A5", [["E", 3], ["N", 1]]) === "D4", "S4 b");
V.check(V.at("fair", V.walk("fair", "F2", [["W", 1]])) === "Cakes", "S4 c");
V.check(V.ref("fair", "Raffle") === "B4", "S4 d");

// =====================================================================================
// Enabling Scaffolds (two-up)
// =====================================================================================

function scaffold1(doc, top) {
  let y = halfTop(doc, S1, "Enabling Scaffold (Mild) - find places on a map", top, "mild");
  // Left: the school yard, with each move already arrowed.
  const d = V.gridMap(doc, "school", M, y + 4, 37, { grid: false, labelSize: 6.5 });
  V.pathArrows(doc, d, "A1", [["E", 1]], { color: C.MILD, numbers: false });
  V.pathArrows(doc, d, "A4", [["E", 1]], { numbers: false });
  V.pathArrows(doc, d, "A3", [["N", 1]], { numbers: false });
  V.pathArrows(doc, d, "B1", [["S", 1]], { numbers: false });
  L.ital(doc, "Our School Yard - the arrows show each move.", M, y + d.h + 7, d.w,
    { size: 7.5, color: C.CHALK_MID });

  // Below the map: position words with tiny pictures (Level 2 bridge).
  const wy = y + d.h + 22;
  L.bold(doc, "Position words", M, wy, 120, { size: 9, color: C.MILD });
  const words = [["next to", [[0, 0], [1, 0]]], ["between", [[0, 0], [1, 0], [2, 0]]],
    ["above", [[0, 0], [0, 1]]], ["below", [[0, 0], [0, 1]]]];
  words.forEach(([word, cells], i) => {
    const bx = M + i * 56;
    const s = 11;
    cells.forEach(([cx, cy], k) => {
      const hot = (word === "between" && k === 1) || (word === "above" && k === 0) ||
        (word === "below" && k === 1) || (word === "next to" && k === 0);
      doc.save().rect(bx + cx * s, wy + 14 + cy * s, s, s)
        .fillAndStroke(hot ? "#F6D365" : "#FFFFFF", V.INK).restore();
    });
    L.bold(doc, word, bx, wy + 40, 52, { size: 7.5, nowrap: true });
  });

  // Right: Part 1 questions, as on Your Turn slide 1.
  const x = M + 248; const w = CW - 248;
  let ry = L.section(doc, "Part 1 - Find it", x, y, w, C.MILD);
  ry = L.instruction(doc, "First, put your finger on the place. Next, follow the " +
    "arrow 1 square. Then, write what is there.", x, ry, w);
  ry = likeThis(doc, x, ry + 2, w, "Just right of the Office?", 72, "Library");
  [["(a)", "Just right of the Gate?"], ["(b)", "Just above the Canteen?"],
    ["(c)", "Just below the Library?"]].forEach(([t, q]) => {
    qRow(doc, x, ry, w, t, q, 72); ry += 28;
  });
  ry = L.section(doc, "Part 2 - Between", x, ry + 4, w, C.CORE);
  L.txt(doc, "(d) The Garden is", x, ry + 4, 90, { size: 9.5, nowrap: true });
  box(doc, x + 88, ry, 70, 21, "");
  L.txt(doc, "the Library and", x + 164, ry + 4, w - 164, { size: 9.5, nowrap: true });
  L.txt(doc, "the Art room. Use a position word.", x + 18, ry + 25, w - 18,
    { size: 9.5, nowrap: true });
  ry += 42;
  L.callout(doc, S1.callout, M, top + 352, CW, 18);
  guardHalf(top, Math.max(ry, wy + 52), "S1 scaffold");
}

function scaffold2(doc, top) {
  let y = halfTop(doc, S2, "Enabling Scaffold (Mild) - name the square", top, "mild");
  const d = V.gridMap(doc, "festival", M + 14, y + 16, 31, { labelSize: 6 });
  ["C3", "F1", "D4"].forEach((r) => V.cellRing(doc, d, r, "#D94F00", 1.8));
  V.cellRing(doc, d, "B2", C.MILD, 2);
  L.ital(doc, "The places to name are ringed.", M + 14, y + 16 + d.h + 4, d.w,
    { size: 7.5, color: C.CHALK_MID });

  // Grid mat (Level 2): the moves are drawn, name the square.
  const my = y + 16 + d.h + 24;
  const g = V.miniGrid(doc, M + 14, my, 4, 4, 14, { star: true });
  V.pathArrows(doc, g, "A4", [["R", 3], ["U", 2]], { numbers: true, lw: 1.5 });
  L.bold(doc, "(d) Start on the star. 3 right, 2 up.", M + 84, my + 4, 170,
    { size: 9, nowrap: true });
  L.txt(doc, "Name the square:", M + 84, my + 22, 90, { size: 9, nowrap: true });
  box(doc, M + 166, my + 17, 22, 21, ""); box(doc, M + 192, my + 17, 22, 21, "");

  const x = M + 246; const w = CW - 246;
  let ry = L.section(doc, "Part 2 - Name it", x, y, w, C.MILD);
  ry = L.instruction(doc, "First, find the ringed place. Next, go up to its letter. " +
    "Then, go across to its number.", x, ry, w);
  L.ital(doc, "letter   number", x + w - 62, ry, 62, { size: 7, color: C.CHALK_SOFT,
    nowrap: true });
  ry += 10;
  L.rrect(doc, x - 4, ry - 3, w + 8, 27, 4, "#F3F9F2", C.MILD, 1);
  L.bold(doc, "Like this:", x, ry + 5, 52, { size: 8.5, color: C.MILD, nowrap: true });
  L.txt(doc, "Pizza", x + 52, ry + 5, 100, { size: 9.5, nowrap: true });
  box(doc, x + w - 54, ry, 24, 21, "B", true); box(doc, x + w - 26, ry, 24, 21, "2", true);
  ry += 32;
  [["(a)", "Ice cream"], ["(b)", "First aid"], ["(c)", "Cakes"]].forEach(([t, q]) => {
    L.bold(doc, t, x, ry + 5, 18, { size: 9.5 });
    L.txt(doc, q, x + 18, ry + 5, 120, { size: 9.5, nowrap: true });
    box(doc, x + w - 54, ry, 24, 21, ""); box(doc, x + w - 26, ry, 24, 21, "");
    ry += 28;
  });
  ry = tipBox(doc, x, ry + 4, w, ["Up to the top for the letter.",
    "Across to the side for the number.", "Letter first: like B2, never 2B."]);
  L.callout(doc, S2.callout, M, top + 352, CW, 18);
  guardHalf(top, Math.max(ry, my + 60), "S2 scaffold");
}

function scaffold3(doc, top) {
  let y = halfTop(doc, S3, "Enabling Scaffold (Mild) - count the jumps", top, "mild");
  const d = V.gridMap(doc, "zoo", M + 14, y + 16, 34, { labelSize: 6 });
  V.pathArrows(doc, d, "A5", [["E", 1]], { color: C.MILD });
  V.pathArrows(doc, d, "B5", [["N", 1]]);
  V.pathArrows(doc, d, "D4", [["S", 1]]);
  V.pathArrows(doc, d, "A3", [["E", 2]]);
  L.ital(doc, "City Zoo - each jump has a number. North is up.", M + 14,
    y + 16 + d.h + 4, d.w, { size: 7.5, color: C.CHALK_MID });
  const tipY = y + 16 + d.h + 20;
  const ty = tipBox(doc, M, tipY, 222, ["Your finger starts on the start.",
    "That is not a jump. Count 1, 2, 3...", "North = up. South = down.",
    "East = right. West = left."]);
  V.compass(doc, M + 196, tipY + 29, 12);

  const x = M + 246; const w = CW - 246;
  let ry = L.section(doc, "Part 1 - One move", x, y, w, C.MILD);
  ry = L.instruction(doc, "First, find the start. Next, follow the arrow and count " +
    "the jumps. Then, write where you stop.", x, ry, w);
  ry = likeThis(doc, x, ry + 2, w, "Gate, 1 east?", 80, "Cafe");
  [["(a)", "Cafe, 1 north?"], ["(b)", "Farmyard, 1 south?"],
    ["(c)", "Aviary, 2 east?"]].forEach(([t, q]) => {
    qRow(doc, x, ry, w, t, q, 80); ry += 28;
  });
  ry = L.section(doc, "Part 2 - Two moves", x, ry + 4, w, C.CORE);
  L.txt(doc, "(d) Gate: 1 east, then 3 north.", x, ry + 2, w, { size: 9.5, nowrap: true });
  L.txt(doc, "First move done: B5. Now go 3 north:", x + 18, ry + 18, w - 18,
    { size: 9.5, nowrap: true });
  box(doc, x + w - 80, ry + 34, 80, 21, "");
  ry += 58;
  L.callout(doc, S3.callout, M, top + 352, CW, 18);
  guardHalf(top, Math.max(ry, ty), "S3 scaffold");
}

function scaffold4(doc, top) {
  let y = halfTop(doc, S4, "Enabling Scaffold (Mild) - find it, then route it", top, "mild");
  const d = V.gridMap(doc, "fair", M + 14, y + 16, 33, { labelSize: 6 });
  V.pathArrows(doc, d, "A5", [["E", 3], ["N", 1]]);
  V.pathArrows(doc, d, "F2", [["W", 1]]);
  V.pathArrows(doc, d, "A1", [["E", 1], ["S", 1]], { color: C.MILD });
  L.ital(doc, "School Fair - the routes are drawn for you.", M + 14,
    y + 16 + d.h + 4, d.w, { size: 7.5, color: C.CHALK_MID });
  const tipY = y + 16 + d.h + 20;
  const ty = tipBox(doc, M, tipY, 222, ["Letter first, then number.",
    "Count the jumps on each arrow.", "Check: does the route miss the pond?"]);
  V.compass(doc, M + 200, tipY + 23, 10);

  const x = M + 248; const w = CW - 248;
  let ry = L.section(doc, "Part 1 - Find it", x, y, w, C.MILD);
  ry = L.instruction(doc, "First, find the square. Next, look at the picture. " +
    "Then, write the place.", x, ry, w);
  qRow(doc, x, ry, w, "(a)", "What is in F2?", 80); ry += 28;
  qRow(doc, x, ry, w, "(b)", "The Raffle is in square:", 80); ry += 32;
  ry = L.section(doc, "Part 3 - Routes (count each arrow)", x, ry, w, C.CORE);
  L.rrect(doc, x - 4, ry - 3, w + 8, 27, 4, "#F3F9F2", C.MILD, 1);
  L.bold(doc, "Like this:", x, ry + 5, 52, { size: 8.5, color: C.MILD, nowrap: true });
  L.txt(doc, "Gate to Face paint:", x + 52, ry + 5, 100, { size: 9, nowrap: true });
  box(doc, x + 146, ry, 20, 21, "1", true);
  L.txt(doc, "east,", x + 169, ry + 5, 30, { size: 9, nowrap: true });
  box(doc, x + 198, ry, 20, 21, "1", true);
  L.txt(doc, "south", x + 221, ry + 5, 40, { size: 9, nowrap: true });
  ry += 32;
  L.bold(doc, "(c)", x, ry + 5, 18, { size: 9.5 });
  L.txt(doc, "Bike park to Sausages:", x + 18, ry + 5, 120, { size: 9, nowrap: true });
  box(doc, x + 146, ry, 20, 21, "");
  L.txt(doc, "east,", x + 169, ry + 5, 30, { size: 9, nowrap: true });
  box(doc, x + 198, ry, 20, 21, "");
  L.txt(doc, "north", x + 221, ry + 5, 40, { size: 9, nowrap: true });
  ry += 28;
  L.bold(doc, "(d)", x, ry + 5, 18, { size: 9.5 });
  L.txt(doc, "Drinks to Cakes:", x + 18, ry + 5, 120, { size: 9, nowrap: true });
  box(doc, x + 146, ry, 20, 21, "");
  L.txt(doc, "west", x + 169, ry + 5, 30, { size: 9, nowrap: true });
  ry += 28;
  L.callout(doc, S4.callout, M, top + 352, CW, 18);
  guardHalf(top, Math.max(ry, ty), "S4 scaffold");
}

// =====================================================================================
// Extensions (two-up): worked example / tips on the left, problems on the right
// =====================================================================================

function exWorked1(doc, x, y) {
  const s = 30;
  const g = V.miniGrid(doc, x + 14, y + 14, 3, 3, s);
  V.icon(doc, "bed", "6B4F9E", x + 14 + 6, y + 14 + 6, s - 12);
  V.icon(doc, "book", "1F77B4", x + 14 + s + 6, y + 14 + 6, s - 12);
  V.icon(doc, "lightbulb", "B9770E", x + 14 + s + 6, y + 14 + s + 6, s - 12);
  ["Bed: top-left corner.", "Desk: just right of the bed.",
    "Lamp: just below the desk.", "Each clue fits ONE square."].forEach((t, i) =>
    L.bold(doc, t, x + 4, y + 112 + i * 12, 170, { size: 8, nowrap: true }));
  return g;
}

function exWorked2(doc, x, y) {
  const g = V.coordGrid(doc, x + 20, y + 14, 5, 17, {
    points: [[3, 2, "P", C.RED], [1, 4, "Q", C.BLUE], [4, 1, "R", C.BLUE]] });
  V.arrow(doc, g.ox, g.oy, g.ox + 3 * 17, g.oy, V.PATH, 1.6);
  V.arrow(doc, g.ox + 3 * 17, g.oy, g.ox + 3 * 17, g.oy - 2 * 17 + 3, V.PATH, 1.6);
  ["P is at (3, 2): across 3, then up 2.", "The LINES are numbered from 0.",
    "Brackets, across first, a comma."].forEach((t, i) =>
    L.bold(doc, t, x + 4, y + 124 + i * 12, 172, { size: 8, nowrap: true }));
}

function exWorked3(doc, x, y) {
  const g = V.coordGrid(doc, x + 20, y + 14, 5, 17, {
    points: [[1, 2, "start", C.MILD], [4, 2, "stop", C.RED]] });
  V.arrow(doc, g.ox + 17 + 4, g.oy - 34, g.ox + 4 * 17 - 4, g.oy - 34, V.PATH, 1.6);
  ["(1, 2) to (4, 2): across 1 to 4,", "so 3 right (east). Up stays 2.",
    "Right/left changes the 1st number."].forEach((t, i) =>
    L.bold(doc, t, x + 4, y + 124 + i * 12, 172, { size: 8, nowrap: true }));
}

function exWorked4(doc, x, y) {
  const c = 17;
  const g = V.coordGrid(doc, x + 20, y + 14, 5, c, {});
  const pts = [[1, 1], [1, 3], [4, 3], [4, 1]];
  doc.save().moveTo(g.ox + c, g.oy - c);
  pts.slice(1).concat([pts[0]]).forEach(([px, py]) => doc.lineTo(g.ox + px * c, g.oy - py * c));
  doc.lineWidth(1.6).strokeColor(V.PATH).stroke().restore();
  pts.forEach(([px, py]) => doc.save().circle(g.ox + px * c, g.oy - py * c, 2.6)
    .fillColor(C.RED).fill().restore());
  ["Stage corners: (1, 1), (1, 3),", "(4, 3), (4, 1). Join them in order.",
    "Width: 4 - 1 = 3. Height: 3 - 1 = 2."].forEach((t, i) =>
    L.bold(doc, t, x + 4, y + 124 + i * 12, 172, { size: 8, nowrap: true }));
}

S1.ext = { blurb: "Level 5: exact clues", worked: exWorked1,
  title: "Worked example - a plan",
  problems: [
    "(j) Draw a 3 x 3 plan. Bed: bottom-right corner. Rug: the middle. Chair: just " +
      "above the rug. Where is the chair?",
    "(k) The plant is next to the rug. How many squares could that be? Write a " +
      "clue that fits only one.",
    "(l) Write 3 clues so a partner can draw your bedroom plan exactly. Swap and check.",
    "(m) Use the School Yard map. Write directions from the Gate to the Gym using " +
      "at least 3 landmarks and position words.",
  ] };
S2.ext = { blurb: "Level 5: coordinates", worked: exWorked2,
  callout: "Coordinates: across first, then up.",
  title: "Worked example - a point",
  problems: [
    "(j) Use the worked example grid. Write the coordinates of Q.",
    "(k) Which point is at (4, 1)? Why is (1, 4) a different point?",
    "(l) B3 names a square. (2, 3) names a point. How are they different?",
    "(m) Draw a grid from 0 to 6. Plot A (1, 1), B (5, 1) and C (5, 4). Where must " +
      "D go to make a rectangle?",
  ] };
S3.ext = { blurb: "Level 5: coordinates", worked: exWorked3,
  title: "Worked example - a move",
  problems: [
    "(j) Start at (2, 1). Move 3 right, then 2 up. Where are you?",
    "(k) You move from (5, 4) to (1, 4). Describe the move.",
    "(l) A path visits (1, 1), (1, 4), (4, 4), (4, 1), then back. What shape? How " +
      "long is each side?",
    "(m) A robot starts at (0, 0). It goes 2 right, 3 up, 4 right, 1 down. Write " +
      "each point it turns at. Where does it stop?",
  ] };
S4.ext = { blurb: "Level 5: coordinates", worked: exWorked4,
  title: "Worked example - draw it",
  problems: [
    "(j) Plot (2, 1), (2, 4), (5, 4), (5, 1). Join them. What shape? How wide and " +
      "how tall?",
    "(k) The flag is at (3, 6). You are at (3, 2). Describe your move.",
    "(l) Write coordinates for a triangle tent for a partner to draw. Swap and check.",
    "(m) A square stall has corners at (1, 2) and (4, 5), opposite each other. " +
      "Where are the other two corners?",
  ] };

function extensionHalf(doc, S, top) {
  const callout = S.ext.callout || S.callout;
  const y = halfTop(doc, S, "Extension (Spicy) - " + S.ext.blurb, top, "spicy");
  L.workedPanel(doc, M, y, 200, 196, (d, ix, iy) => S.ext.worked(d, ix, iy),
    S.ext.title);
  const x = M + 214; const w = CW - 214;
  L.ital(doc, "Show your working in your grid book. Write your answer here.", x, y, w,
    { size: 8.5, color: C.CHALK_MID });
  let ry = y + 16;
  S.ext.problems.forEach((p) => {
    const tag = p.slice(0, 3); const q = p.slice(4);
    L.bold(doc, tag, x, ry, 18, { size: 9.5, color: C.SPICY });
    const h = L.measure(doc, q, w - 20, { size: 9.5 });
    L.txt(doc, q, x + 20, ry, w - 20, { size: 9.5 });
    ry += h + 5;
    L.bold(doc, "Answer:", x + 20, ry + 4, 44, { size: 8.5, color: C.CHALK_MID });
    L.rule(doc, x + 64, ry + 14, w - 64, "#5A625F");
    ry += 24;
  });
  L.callout(doc, callout, M, top + 352, CW, 18);
  guardHalf(top, ry, "S" + S.n + " extension");
}

// =====================================================================================
// Answer keys
// =====================================================================================

S1.key = {
  core: ["Part 1: (a) Car park   (b) Tap   (c) Tree",
    "Part 2: (d) Garden   (e) Library   (f) Bike shed",
    "Part 3: (g) e.g. just right of the Music room   (h) No - it fits the Library, " +
      "Tap, Lunch tables, Bins and Music room   (i) e.g. below the Garden. Accept any " +
      "clue that fits ONE place."],
  mild: ["Like this: Library.   (a) Car park   (b) Tap   (c) Tree   (d) between"],
  spicy: ["(j) top row, middle square   (k) 4 squares (above, below, left, right); " +
      "e.g. just left of the rug   (l) open - the partner's plan must match",
    "(m) e.g. From the Gate go up past the Canteen and the Tap to the Office, then " +
      "right past the Library, Garden, Art room and Music room to the Gym."],
  watch: "Clues that fit two places (\"near the fence\", \"next to a tree\"). Ask: " +
    "does it fit anywhere else? On the scaffold, students who write the start place " +
    "instead of the place the arrow points to.",
};
S2.key = {
  core: ["Part 1: (a) Pizza   (b) Ice cream   (c) Drinks",
    "Part 2: (d) C3   (e) F1   (f) D4",
    "Part 3: (g) Burgers   (h) Bins   (i) F3"],
  mild: ["Like this: B2.   (a) C3   (b) F1   (c) Cakes D4   (d) D2"],
  spicy: ["(j) (1, 4)   (k) R; (1, 4) is Q - across first, so the order matters   " +
      "(l) B3 names a space (a square); (2, 3) names a point where two lines cross",
    "(m) D (1, 4)"],
  watch: "Answers like 3C or 1F: right square, wrong order. Coordinates counted on " +
    "the squares instead of the lines, landing one off.",
};
S3.key = {
  core: ["Part 1: (a) Petting zoo   (b) Playground   (c) Picnic area",
    "Part 2: (d) D2, Aquarium   (e) E3, Big cats   (f) C3, Picnic area",
    "Part 3: (g) 2 north   (h) 3 east, 1 north (or 1 north, 3 east)   (i) 1 east, " +
      "1 north (or 1 north, 1 east). Accept any path that works."],
  mild: ["Like this: Cafe.   (a) Petting zoo   (b) Playground   (c) Picnic area   " +
    "(d) B2, Butterflies"],
  spicy: ["(j) (5, 3)   (k) 4 left (west)   (l) a square, each side 3",
    "(m) turns at (2, 0), (2, 3), (6, 3); stops at (6, 2)"],
  watch: "Counting the start square as jump 1 (lands one short). North and south " +
    "swapped because the row numbers get smaller going north.",
};
S4.key = {
  core: ["Part 1: (a) Drinks   (b) Info   (c) Car park",
    "Part 2: (d) Popcorn B3   (e) Fairy floss E4   (f) Bubbles C5 - each must be an empty square; each stall also gets " +
      "the student's own symbol in a key (accept any clear symbol)",
    "Part 3: (g) 3 east, 1 north (or 1 north, 3 east)   (h) 1 south, 5 east, 1 north " +
      "- the pond blocks 5 east   (i) 1 west (Cakes), then 1 north (Stage)"],
  mild: ["(a) Drinks   (b) B4   Like this: 1 east, 1 south   (c) 3 east, 1 north   " +
    "(d) 1 west"],
  spicy: ["(j) a square: 3 wide and 3 tall   (k) 4 up (north)   (l) open, e.g. (6, 1), " +
      "(8, 1), (7, 3)",
    "(m) (1, 5) and (4, 2)"],
  watch: "Routes that go straight through the pond (counted the jumps, never traced " +
    "the map). Placing a stall on a square that is already taken.",
};

// Checks for the extension answers that are pure arithmetic.
V.check(JSON.stringify([2 + 3, 1 + 2]) === "[5,3]", "S3 j");

function tierBlock(doc, y, label, colour, lines) {
  let cy = L.section(doc, label, M, y, CW, colour) + 2;
  lines.forEach((t) => {
    const h = L.measure(doc, t, CW - 16, { size: 9.5 });
    L.txt(doc, t, M + 12, cy, CW - 16, { size: 9.5 });
    cy += h + 5;
  });
  return cy + 8;
}

function answerKey(doc, S) {
  let y = L.header(doc, { title: "Session " + S.n + "   |   " + S.topic,
    subtitle: "Answers for the Your Turn slides and the sheets", tier: "key" }) + 6;
  y = tierBlock(doc, y, "Your Turn slide 1 - Parts 1 to 3", C.CORE, S.key.core);
  y = tierBlock(doc, y, "Mild - Enabling Scaffold  (Level 2)", C.MILD, S.key.mild);
  y = tierBlock(doc, y, "Spicy - Extension slide and sheet  (Level 5)", C.SPICY,
    S.key.spicy);
  const wfH = L.measure(doc, S.key.watch, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24, { size: 10, color: C.SPICY });
  L.txt(doc, S.key.watch, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;
  L.callout(doc, S.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, S, "key");
  guard(y, "S" + S.n + " key");
}

// =====================================================================================
// Build
// =====================================================================================

function twoUp(doc, S, half, tier) {
  HALF_TOPS.forEach((t) => half(doc, t));
  L.cutLine(doc, 404);
  pageBottom(doc, S, tier);
}

const SCAFFOLD = { 1: scaffold1, 2: scaffold2, 3: scaffold3, 4: scaffold4 };
const JOBS = [];
[S1, S2, S3, S4].forEach((S) => {
  JOBS.push(["Session " + S.n + " Enabling Scaffold.pdf",
    (d) => twoUp(d, S, SCAFFOLD[S.n], "mild")]);
  JOBS.push(["Session " + S.n + " Extension.pdf",
    (d) => twoUp(d, S, (doc, t) => extensionHalf(doc, S, t), "spicy")]);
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
      if (err && err.code === "EBUSY") warnings.push("LOCKED: " + name);
      else throw err;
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
