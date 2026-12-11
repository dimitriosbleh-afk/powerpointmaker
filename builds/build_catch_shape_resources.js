/**
 * Term 4 Week 5 - Space: Shape (Year 3/4) - CATCH companion resources.
 *
 * Source deck: output/CATCH_Term4_Week5_Space_Shape/
 *              "Sessions 1-3, Week 5 - Space_ Shape.pptx"
 *
 * Four sheets per session, each lifted from that session's two Your Turn
 * slides:
 *
 *   Session 1 Faces Edges Vertices Practice  (optional) Your Turn slide 1's
 *                       questions with the objects drawn and room to answer
 *   Session 2 Nets to Build    the cut-out nets (cube, square pyramid,
 *                       triangular prism) with glue tabs, and the properties
 *                       table that is Your Turn slide 1 - needed, not optional
 *   Session 3 Cubby Design Planner   object bank, drawing frame, properties
 *                       table and the Part 3 questions
 *   Session N Enabling Scaffold   Mild, Level 2 (VC2M2SP01), two-up
 *   Session N Extension           Spicy, Level 5 (VC2M5SP01), two-up
 *   Session N Answer Key          teacher, all tiers plus Watch for
 *
 * Usage:  node builds/build_catch_shape_resources.js
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const P = require("./_catch_pv_ws_vis.js");
const A = require("./_catch_algebra_ws_vis.js");
const S = require("./_catch_sh_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const BOTTOM = 792;
const CALLOUT_Y = 748;
const YEAR = "Year 3/4 Numeracy";

const HALF_TOPS = [22, 410];
const CUT_Y = 404;
const HALF_LIMIT = 378;

const OUT = path.join(__dirname, "..", "output", "CATCH_Term4_Week5_Space_Shape",
  "Resources");

// Must match PRACTICE_NAME in builds/_sh_common.py.
const PRACTICE_NAME = {
  1: "Session 1 Faces Edges Vertices Practice",
  2: "Session 2 Nets to Build",
  3: "Session 3 Cubby Design Planner",
};
// The cube net is the linked "Nets to Build" sheet; the other two nets each get a
// full page of their own so the faces are big enough to cut and fold.
const EXTRA_NETS = [["Session 2 Pyramid Net", "square pyramid", "Square pyramid"],
  ["Session 2 Prism Net", "triangular prism", "Triangular prism"]];

const warnings = [];
const guard = (y, label) => {
  if (y > BOTTOM) warnings.push("OVERFLOW " + label + " -> y=" + y.toFixed(1));
};
const guardHalf = (top, y, label) => {
  if (y - top > HALF_LIMIT) {
    warnings.push("HALF OVERFLOW " + label + " -> " + (y - top).toFixed(1));
  }
};

const SHEET_LABEL = { core: "Practice Sheet", mild: "Enabling Scaffold",
  spicy: "Extension", key: "Answer Key" };

function pageTop(doc, Sn, tier, subtitle) {
  let y = L.header(doc, { title: "Session " + Sn.n + "   |   " + Sn.topic,
    subtitle: subtitle, tier: tier });
  if (tier !== "key") y = L.nameDate(doc, M, y, CW);
  return y + 6;
}

function pageBottom(doc, Sn, tier, label) {
  L.footer(doc, "Session " + Sn.n + "  |  " + Sn.topic + "  |  " +
    (label || SHEET_LABEL[tier]) + "  |  " + YEAR + "  |  CATCH");
}

function halfTop(doc, Sn, subtitle, top, tier) {
  const y = L.header(doc, { title: "Session " + Sn.n + " - " + Sn.topic,
    subtitle: subtitle, tier: tier, compact: true, y: top });
  L.bold(doc, "Name:", M, y, 34, { size: 8.5 });
  L.rule(doc, M + 32, y + 10, 175, "#5A625F");
  return y + 16;
}

function lines(doc, x, y, w, items, o) {
  let cy = y;
  items.forEach((t, i) => {
    cy = A.qText(doc, t, x, cy, w, Object.assign({ size: 9,
      color: i === items.length - 1 ? C.ANSWER : C.CHALK }, o || {})) + 2;
  });
  return cy;
}

/** A question cell: tag + question, a drawing, then answer rules. */
function qCell(doc, tag, q, x, y, w, h, draw, rules) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  L.bold(doc, tag, x + 6, y + 6, 20, { size: 9.5 });
  const cy = A.qText(doc, q, x + 24, y + 6, w - 30, { size: 9.5 });
  if (draw) draw(doc, x + 8, cy + 4, w - 16);
  const n = rules == null ? 1 : rules;
  for (let i = 0; i < n; i++) {
    L.rule(doc, x + 8, y + h - 8 - i * 17, w - 16, "#5A625F");
  }
}

const TIER = { mild: C.MILD, warm: C.CORE, spicy: C.SPICY };

// -- Answer key ------------------------------------------------------------------

function tierBlock(doc, y, label, colour, answers) {
  let cy = L.section(doc, label, M, y, CW, colour) + 2;
  answers.forEach((t) => {
    cy = A.qText(doc, t, M + 12, cy, CW - 16, { size: 9.5, regular: true }) + 5;
  });
  return cy + 8;
}

function answerKey(doc, Sn) {
  let y = pageTop(doc, Sn, "key", "Answers for the sheets and the Your Turn slides");
  y = tierBlock(doc, y, "Your Turn slide 1 (and the " + Sn.coreSheet + ")", C.CORE,
    Sn.key.core);
  y = tierBlock(doc, y, "Mild - Enabling Scaffold  (Level 2)", C.MILD, Sn.key.mild);
  y = tierBlock(doc, y, "Spicy - Extension  (Level 5)", C.SPICY, Sn.key.spicy);
  const wfH = L.measure(doc, Sn.watchFor, CW - 24, { size: 9.5 }) + 34;
  L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
  L.bold(doc, "Watch for", M + 12, y + 8, CW - 24, { size: 10, color: C.SPICY });
  L.txt(doc, Sn.watchFor, M + 12, y + 24, CW - 24, { size: 9.5 });
  y += wfH + 10;
  L.callout(doc, Sn.callout, M, Math.max(y + 8, CALLOUT_Y), CW);
  pageBottom(doc, Sn, "key");
  guard(y, "S" + Sn.n + " key");
}

// -- Extension (two-up) --------------------------------------------------------------

function extensionHalf(doc, Sn, top) {
  let y = halfTop(doc, Sn, "Extension (Spicy) - " + Sn.ext.blurb, top, "spicy");
  L.rrect(doc, M, y, CW, 118, 4, A.PALE_BLUE, C.BLUE, 1);
  L.bold(doc, "New move:", M + 8, y + 5, 80, { size: 9, color: C.BLUE });
  Sn.ext.worked(doc, M + 10, y + 18);
  let sy = y + 22;
  Sn.ext.steps.forEach((t) => {
    L.bold(doc, t, M + 330, sy, CW - 340, { size: 8.5 });
    sy += 14;
  });
  y += 126;
  L.txt(doc, "Show all of your working (and any nets you sketch) in your maths grid " +
    "book. Write only the answer on this sheet.", M, y, CW, { size: 8.5,
    color: C.CHALK_MID });
  y += 15;
  Sn.ext.questions.forEach((t, i) => {
    L.bold(doc, "(" + "jkl"[i] + ")", M, y, 20, { size: 9.5 });
    y = A.qText(doc, t, M + 22, y, CW - 22, { size: 9.5 }) + 3;
    P.answerRule(doc, M + 22, y, CW - 60, "Answer:", { labelW: 46, size: 8.5 });
    y += 22;
  });
  guardHalf(top, y, "S" + Sn.n + " extension");
}

function extension(doc, Sn) {
  HALF_TOPS.forEach((t) => extensionHalf(doc, Sn, t));
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, Sn, "spicy");
}

// -- Scaffold (two-up) --------------------------------------------------------------

function scaffold(doc, Sn) {
  HALF_TOPS.forEach((top) => {
    let y = halfTop(doc, Sn, "Your Turn (Mild) - the first one is done for you", top,
      "mild");
    y = P.stepsStrip(doc, M, y, CW, Sn.mild.steps, { size: 7.5, h: 16 }) + 6;
    L.rrect(doc, M, y, CW, Sn.mild.likeH, 4, A.PALE_GREEN, C.ANSWER, 1.1);
    L.bold(doc, "Like this:", M + 8, y + 5, 70, { size: 8.5, color: C.ANSWER });
    Sn.mild.like(doc, M + 80, y + 6, CW - 96);
    y += Sn.mild.likeH + 8;
    const gap = 8; const w = (CW - gap * 2) / 3;
    Sn.mild.cells.forEach((cell, i) => {
      qCell(doc, "(" + "abc"[i] + ")", cell.q, M + i * (w + gap), y, w,
        Sn.mild.cellH, cell.draw, cell.rules);
    });
    guardHalf(top, y + Sn.mild.cellH, "S" + Sn.n + " scaffold");
  });
  L.cutLine(doc, CUT_Y);
  pageBottom(doc, Sn, "mild");
}

// ===========================================================================
// Session 1 : Faces, Edges and Vertices
// ===========================================================================

const S1 = {
  n: 1,
  topic: "Faces, Edges and Vertices",
  coreSheet: "Practice sheet",
  callout: "Count in groups - top, bottom, sides - so you count every hidden part " +
    "once.",
  watchFor: "Counting only the faces you can see (3 for a triangular prism), and " +
    "mixing faces with vertices (5 vertices for a triangular prism). Ask students to " +
    "turn a real object and touch each face or corner as they count. Curved surfaces " +
    "are not faces; a cone's point is a vertex.",
  key: {
    core: ["Part 1: (a) square, 4 sides  (b) triangle, 3 sides  (c) circle, 1 curved side",
      "Part 2: (d) triangular pyramid 4 faces, 6 edges, 4 vertices  (e) triangular " +
        "prism 5, 9, 6  (f) pentagonal prism 7, 15, 10",
      "Part 3: (g) cylinder and cone  (h) prism - the same triangle at both ends  " +
        "(i) the triangle is flat (2D, 3 sides); the pyramid is solid (3D, 4 triangle " +
        "faces)"],
    mild: ["(a) square, 4 sides, 4 corners  (b) triangle, 3 sides, 3 corners  " +
      "(c) circle, 1 curved side, 0 corners"],
    spicy: ["(j) the cross - in a row, two squares land on the same side",
      "(k) a hexagonal pyramid, 7 vertices",
      "(l) 2 triangles and 3 rectangles: 3 rectangles side by side, a triangle above " +
        "and below the middle one"],
  },
  mild: {
    steps: ["First, look at the object.", "Next, name the face shape.",
      "Then, count its sides."],
    likeH: 74,
    like: (d, x, y, w) => {
      S.object(d, "triangular prism", x, y, 80, 60);
      S.regular(d, x + 130, y + 32, 26, 3, { fill: S.tint(S.FACE.triangle, 0.3) });
      lines(d, x + 180, y + 6, w - 180, ["The end face of a triangular prism.",
        "It is a triangle. It has 3 straight sides.",
        "Face: triangle.  Sides: 3"]);
    },
    cellH: 172,
    cells: [
      { q: "A face of a cube", draw: (d, x, y, w) => {
        S.object(d, "cube", x + 10, y, 64, 60);
        S.poly(d, [[x + 90, y + 10], [x + w - 6, y + 10], [x + w - 6, y + 10 + (w - 96)],
          [x + 90, y + 10 + (w - 96)]], "#FFFFFF", C.RED, 1.2, true);
        L.txt(d, "Trace one face here", x + 84, y + 64, w - 84, { size: 7.5,
          color: C.CHALK_MID });
        lines(d, x, y + 84, w, ["Shape: ___________", "Sides: ____   Corners: ____"],
          { size: 9.5, color: C.CHALK });
      }, rules: 0 },
      { q: "A side face of a square pyramid", draw: (d, x, y, w) => {
        S.object(d, "square pyramid", x + 10, y, 70, 60);
        S.poly(d, [[x + 96, y + 70], [x + w - 6, y + 70], [x + (96 + w - 6) / 2, y + 8]],
          "#FFFFFF", C.RED, 1.2, true);
        lines(d, x, y + 84, w, ["Shape: ___________", "Sides: ____   Corners: ____"],
          { size: 9.5, color: C.CHALK });
      }, rules: 0 },
      { q: "The top of a cylinder", draw: (d, x, y, w) => {
        S.object(d, "cylinder", x + 10, y, 56, 64);
        d.save().circle(x + (96 + w) / 2, y + 36, 28).dash(2, { space: 2 })
          .lineWidth(1.2).stroke(C.RED).undash().restore();
        lines(d, x, y + 84, w, ["Shape: ___________", "Curved sides: ____",
          "Corners: ____"], { size: 9.5, color: C.CHALK });
      }, rules: 0 },
    ],
  },
  ext: {
    blurb: "connect objects to their nets",
    steps: ["First, count each shape in the net.", "Next, picture it folding up.",
      "Then, name the object and its properties."],
    worked: (d, x, y) => {
      S.net(d, "square pyramid", x, y, 92, 92);
      L.bold(d, "folds into", x + 98, y + 40, 50, { size: 8, color: C.ANSWER,
        nowrap: true });
      S.object(d, "square pyramid", x + 150, y + 14, 80, 70);
      lines(d, x + 240, y + 10, 80, ["1 square", "4 triangles", "= 5 faces"]);
    },
    questions: ["6 squares in a row, or 6 squares in a cross: which folds into a cube?",
      "A net has 1 hexagon and 6 triangles. Name the object. How many vertices?",
      "Sketch a net for a triangular prism. How many of each shape?"],
  },
};


// ===========================================================================
// Session 2 : Build It from a Net
// ===========================================================================

const S2 = {
  n: 2,
  topic: "Build It from a Net",
  coreSheet: "nets",
  callout: "Count the shapes in the net. Fold. Then count faces, edges and vertices " +
    "on the folded object.",
  watchFor: "Counting the points of the flat net instead of the folded object (8 " +
    "for a pyramid net: 4 corners and 4 tips). Corners join up when you fold. Also nets that cannot fold: " +
    "6 squares in a row, or any 2 by 2 block, never make a cube. Let students test " +
    "by folding before they decide.",
  key: {
    core: ["Part 1 (cube net, Mild): (a) a square  (b) 4 straight sides  (c) the top " +
        "(the lid)",
      "Part 2 (square pyramid): (d) 5: 1 square, 4 triangles  (e) 8  (f) 5",
      "Part 3 (triangular prism): (g) 5: 2 triangles, 3 rectangles  (h) 9 edges, 6 " +
        "vertices  (i) prism - the same triangle at both ends"],
    mild: ["(a) a square  (b) 4 straight sides, 4 corners  (c) face 6 (the lid) is " +
      "opposite face 3 (the base)"],
    spicy: ["(j) Any of the other 10 cube nets, e.g. 1 square, a row of 4, then 1 " +
      "square on the other side of a different square",
      "(k) No - in a row of 5 the 1st and 5th squares land on the same side.",
      "(l) A long rectangular prism: 2 square ends and 4 long rectangles " +
        "(each about 3 balls long and 1 ball wide)"],
  },
  mild: {
    steps: ["First, look at the cube net.", "Next, name each shape.",
      "Then, build it and find opposites."],
    likeH: 92,
    like: (d, x, y, w) => {
      S.net(d, "rectangular prism", x, y, 80, 82, { numbers: true, size: 6 });
      lines(d, x + 100, y + 8, w - 100, ["A box net: 6 rectangles. Each has 4 straight " +
        "sides and 4 corners.", "Built, face 2 and face 4 are opposite: front and back.",
        "Opposite faces match in size."]);
    },
    cellH: 150,
    cells: [
      { q: "What shape is each face?", draw: (d, x, y, w) => {
        S.net(d, "cube", x + (w - 66) / 2, y, 66, 84, { numbers: true, size: 7 });
        L.txt(d, "Shape: ______________", x, y + 94, w, { size: 9.5 });
      }, rules: 0 },
      { q: "Sides on one face?", draw: (d, x, y, w) => {
        S.poly(d, [[x + w / 2 - 34, y + 6], [x + w / 2 + 34, y + 6],
          [x + w / 2 + 34, y + 74], [x + w / 2 - 34, y + 74]],
          S.tint(S.FACE.square, 0.3), "#2E3A36", 1.2);
        L.txt(d, "Sides: ____   Corners: ____", x, y + 94, w, { size: 9.5 });
      }, rules: 0 },
      { q: "Built: opposite face 3?", draw: (d, x, y, w) => {
        S.net(d, "cube", x + (w - 66) / 2, y, 66, 84, { numbers: true, size: 7 });
        L.txt(d, "Face 3 is the base.", x, y + 88, w, { size: 8.5,
          color: C.CHALK_MID });
        L.txt(d, "Opposite: face ____", x, y + 104, w, { size: 9.5 });
      }, rules: 0 },
    ],
  },
  ext: {
    blurb: "will it fold into a cube?",
    steps: ["First, choose a base square.", "Next, fold the others up in your head.",
      "Then, check no two land on the same side."],
    worked: (d, x, y) => {
      S.net(d, "cube", x + 8, y - 2, 60, 76);
      L.bold(d, "Cube net", x - 4, y + 78, 80, { size: 8, color: C.ANSWER,
        align: "center", nowrap: true });
      S.net(d, "block", x + 100, y + 14, 90, 60);
      L.bold(d, "Not a cube net", x + 93, y + 78, 104, { size: 8, color: C.RED,
        align: "center", nowrap: true });
      lines(d, x + 214, y + 10, 100, ["A 2 by 3 block:", "folding makes", "squares overlap",
        "- no cube."], { color: C.CHALK });
    },
    questions: ["Draw a different net for a cube (not the cross). Test it by folding.",
      "5 squares in a row with 1 square on top. Will it fold into a cube? Why?",
      "Design a net for a box to hold 3 tennis balls in a row. Label it."],
  },
};


// ===========================================================================
// Session 3 : Design a Cubby House
// ===========================================================================

const S3 = {
  n: 3,
  topic: "Design a Cubby House",
  coreSheet: "Cubby Design Planner",
  callout: "Name each object. Count its properties. Explain why it suits its job.",
  watchFor: "2D names for 3D parts (a triangle for a prism roof), bases that roll or " +
    "tip (a sphere, a cone on its point, a cylinder on its side), and adding faces of " +
    "joined objects without removing the hidden ones. Parts 2 and 3 are open: accept " +
    "any design with 3 or more correctly named objects and a reason for each choice " +
    "that uses a property (flat, curved, sloped, wide).",
  key: {
    core: ["Part 1: (a) a cube  (b) a square pyramid  (c) 5 faces: 1 square, 4 triangles",
      "Part 2: open - (d) 3 or more 3D objects, each labelled  (e) properties correct " +
        "for each object (e.g. triangular prism 5, 9, 6)  (f) a flat, wide base such as " +
        "a rectangular prism, with a reason",
      "Part 3: open - (g) e.g. sloped faces let rain run off  (h) a sphere, or a " +
        "cylinder on its side  (i) any swap with a reason, e.g. a cone roof leaves " +
        "gaps on a box"],
    mild: ["(a) bottom: cube - 6 faces, 12 edges, 8 vertices  (b) roof: square pyramid  " +
      "(c) 5 faces: 1 square and 4 triangles"],
    spicy: ["(j) 5 squares: the cross net with the top square left off",
      "(k) 6 + 5 - 2 = 9 outside faces (5 squares and 4 triangles)",
      "(l) 2 circles and 1 rectangle that wraps round"],
  },
  mild: {
    steps: ["First, look at the cubby.", "Next, name each object.",
      "Then, count the roof's faces."],
    likeH: 74,
    like: (d, x, y, w) => {
      S.cubby(d, x, y, 70, 64);
      lines(d, x + 90, y + 6, w - 90, ["Walls: rectangular prism (6 faces).",
        "Roof: triangular prism (2 triangles, 3 rectangles).",
        "Roof faces: 5."]);
    },
    cellH: 172,
    cells: [
      { q: "The bottom object?", draw: (d, x, y, w) => {
        S.cubby(d, x + (w - 100) / 2, y, 100, 90, { roof: "square pyramid" });
        d.save().circle(x + w / 2, y + 74, 4).fill(C.RED).restore();
        L.txt(d, "Name: ______________", x, y + 100, w, { size: 9.5 });
        L.txt(d, "Hint: 6 square faces", x, y + 118, w, { size: 8.5,
          color: C.CHALK_MID });
      }, rules: 0 },
      { q: "The roof object?", draw: (d, x, y, w) => {
        S.object(d, "square pyramid", x + (w - 90) / 2, y + 6, 90, 78);
        L.txt(d, "Name: ______________", x, y + 100, w, { size: 9.5 });
        L.txt(d, "Hint: it meets at an apex", x, y + 118, w, { size: 8.5,
          color: C.CHALK_MID });
      }, rules: 0 },
      { q: "Faces on the roof?", draw: (d, x, y, w) => {
        S.net(d, "square pyramid", x + (w - 88) / 2, y, 88, 88, { white: true });
        L.txt(d, "Squares: ___  Triangles: ___", x, y + 98, w, { size: 9.5 });
        L.txt(d, "Faces: ___", x, y + 116, w, { size: 9.5 });
      }, rules: 0 },
    ],
  },
  ext: {
    blurb: "nets for the parts, and hidden faces",
    steps: ["First, picture each part as a net.", "Next, leave out faces that are joined.",
      "Then, count and check by folding."],
    worked: (d, x, y) => {
      S.net(d, "open tray", x, y + 8, 96, 66);
      L.bold(d, "open tray: 5 rectangles", x - 6, y + 84, 108, { size: 7.5,
        color: C.ANSWER, align: "center", nowrap: true });
      S.cubeTower(d, 2, x + 132, y, 46, 80);
      lines(d, x + 200, y + 8, 120, ["2 cubes: 6 + 6 = 12.", "Glued: 2 faces hidden.",
        "12 - 2 = 10 outside faces."]);
    },
    questions: ["Sketch a net for a cube cubby with no roof (an open box). How many squares?",
      "A cube with a square pyramid roof. How many outside faces?",
      "A can chimney is a cylinder. Which 2D shapes make its net?"],
  },
};


function workedStrip(doc, y, h, draw) {
  L.workedPanel(doc, M, y, CW, h, (d, ix, iy, iw) => draw(d, ix, iy, iw),
    "Worked example - set it out like this");
  return y + h + 6;
}

function practiceS1(doc, Sn) {
  let y = pageTop(doc, Sn, "core", "Your Turn - the same questions as the slide");
  y = workedStrip(doc, y, 84, (d, x, yy, w) => {
    S.solid(d, "cube", x + 10, yy + 2, 62, 54, { dots: true });
    lines(d, x + 90, yy + 4, w - 90, ["Cube - count in groups (top, bottom, sides):",
      "Faces: 3 I can see + 3 hidden = 6.  Edges: 4 + 4 + 4 = 12.",
      "Vertices: 4 on top + 4 underneath = 8."]);
  });
  const parts = [
    { label: "Part 1 - Name the face shape", tier: "mild",
      steps: "First, look at the object.  Next, name the face shape.  Then, count its sides.",
      items: [["A face of a cube?", "cube"], ["A side face of a square pyramid?",
        "square pyramid"], ["The top of a cylinder?", "cylinder"]] },
    { label: "Part 2 - Count faces, edges and vertices", tier: "warm",
      steps: "First, count the faces.  Next, count the edges.  Then, count the vertices.",
      items: [["Triangular pyramid?", "triangular pyramid"], ["Triangular prism?",
        "triangular prism"], ["Pentagonal prism?", "pentagonal prism"]] },
    { label: "Part 3 - Compare", tier: "warm",
      steps: "First, look at both objects.  Next, find what is the same.  Then, find " +
        "what is different.",
      items: [["Which have curved surfaces: cube, cylinder, cone, pyramid?", null],
        ["2 triangles and 3 rectangles: prism or pyramid?", null],
        ["A triangle and a triangular pyramid: what is different?", null]] },
  ];
  const gap = 7; const w = (CW - gap * 2) / 3; const h = 120;
  parts.forEach((part, p) => {
    y = L.section(doc, part.label, M, y, CW, TIER[part.tier]);
    y = L.instruction(doc, part.steps, M, y - 2, CW);
    part.items.forEach(([q, obj], i) => {
      const x = M + i * (w + gap);
      L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
      L.bold(doc, "(" + "abcdefghi"[p * 3 + i] + ")", x + 6, y + 6, 20, { size: 9.5 });
      const cy = A.qText(doc, q, x + 24, y + 6, w - 30, { size: 9.5 });
      if (obj) {
        S.object(doc, obj, x + 40, cy + 2, w - 80, 52);
        const labels = part.tier === "warm"
          ? ["Faces: ______", "Edges: ______", "Vertices: ______"]
          : ["Shape: ____________", "Sides: ______"];
        labels.forEach((t, k) => L.txt(doc, t, x + 10, y + h - 14 - (labels.length - 1 - k) * 15,
          w - 20, { size: 9 }));
      } else {
        for (let k = 0; k < 3; k++) L.rule(doc, x + 8, y + h - 10 - k * 22, w - 16,
          "#5A625F");
      }
    });
    y += h + 6;
  });
  L.callout(doc, Sn.callout, M, CALLOUT_Y, CW);
  pageBottom(doc, Sn, "core");
  if (y > CALLOUT_Y - 4) warnings.push("S1 practice clash y=" + y);
}

/** One net per page, as big as the page allows, with a how-to panel. */
function bigNet(doc, Sn, netName, title, label, tier) {
  // The cube is the Mild pairs' net; the pyramid and prism are Core.
  let y = pageTop(doc, Sn, tier || "core", title + " net - cut, fold, tape");
  y = L.instruction(doc, "First, cut round the outside line (keep the grey tabs).  " +
    "Next, fold along every line between faces.  Then, tape or glue each grey tab " +
    "inside.", M, y - 2, CW);
  const panelW = 112;
  // how-to panel: the worked example for this sheet
  L.workedPanel(doc, M + CW - panelW, y + 4, panelW, 250, (d, ix, iy, iw) => {
    S.net(d, netName, ix + 6, iy + 2, iw - 12, 70, { white: false });
    L.bold(d, "folds into", ix, iy + 76, iw, { size: 8, color: C.ANSWER,
      align: "center", nowrap: true });
    S.object(d, netName, ix + 14, iy + 90, iw - 28, 56);
    lines(d, ix, iy + 152, iw, ["Then count:", "faces, edges,", "vertices.",
      "Grid book!"]);
  }, "Like this");
  const room = CALLOUT_Y - 26 - (y + 4);
  S.net(doc, netName, M, y + 4, CW - panelW - 12, room, { tabs: true, tabRoom: 16,
    size: 9 });
  L.callout(doc, Sn.callout, M, CALLOUT_Y, CW);
  pageBottom(doc, Sn, tier || "core", label);
}

function netsToBuild(doc, Sn) {
  bigNet(doc, Sn, "cube", "Cube", "Nets to Build - Cube", "mild");
}

function cubbyPlanner(doc, Sn) {
  let y = pageTop(doc, Sn, "core", "Cubby Design Planner - the Your Turn questions");
  y = workedStrip(doc, y, 72, (d, x, yy, w) => {
    S.cubby(d, x + 8, yy, 54, 50);
    lines(d, x + 84, yy + 2, w - 84, ["Walls: rectangular prism - 6 faces, 12 edges, " +
      "8 vertices. Flat and wide, so it is stable.",
      "Roof: triangular prism - 5 faces, 9 edges, 6 vertices. Sloped, so rain runs off.",
      "Chimney: cylinder - it stands on its flat circle face."]);
  });
  y = L.section(doc, "Part 1 - (a) bottom object  (b) roof object  (c) faces on the roof",
    M, y, CW, C.MILD);
  S.cubby(doc, M + 6, y, 64, 56, { roof: "square pyramid" });
  ["(a) ______________", "(b) ______________", "(c) ______"].forEach((t, i) =>
    L.txt(doc, t, M + 90 + i * 150, y + 24, 150, { size: 9.5 }));
  y += 62;
  y = L.section(doc, "Object bank - choose 3 or more", M, y, CW, C.CORE);
  const names = ["cube", "rectangular prism", "triangular prism", "square pyramid",
    "triangular pyramid", "cylinder", "cone", "sphere"];
  const bw = CW / 8;
  names.forEach((n, i) => {
    S.object(doc, n, M + i * bw + 10, y, bw - 20, 36);
    L.txt(doc, n, M + i * bw, y + 39, bw, { size: 6.5, align: "center" });
  });
  y += 54;
  y = L.section(doc, "(d) Draw your cubby. Label every object.", M, y, CW, C.CORE);
  doc.save().roundedRect(M, y, CW, 96, 4).dash(3, { space: 3 }).lineWidth(0.8)
    .stroke(C.RULE).undash().restore();
  y += 102;
  y = L.section(doc, "(e) Properties of each object   (f) your base", M, y, CW, C.CORE);
  const cols = [["Object", 150], ["Faces", 60], ["Edges", 60], ["Vertices", 60],
    ["Its job / why this shape", CW - 330]];
  const row = (cells, yy, head) => {
    let x = M;
    cols.forEach(([, cw], i) => {
      L.rrect(doc, x, yy, cw, head ? 16 : 22, 0, head ? C.BLUE : "#FFFFFF", C.BLUE, 0.8);
      if (cells[i]) L.bold(doc, cells[i], x + 3, yy + 4, cw - 6, { size: 7.5,
        color: "#FFFFFF", align: "center", nowrap: true });
      x += cw;
    });
  };
  row(cols.map((c) => c[0]), y, true);
  for (let i = 0; i < 3; i++) row([], y + 16 + i * 22, false);
  y += 16 + 3 * 22 + 6;
  y = L.section(doc, "Part 3 - Check and explain", M, y, CW, C.CORE);
  [["(g) Why does your roof suit it?", 2], ["(h) Which would roll as a wall?", 1],
    ["(i) Swap one object. Better? Why?", 2]].forEach(([q, n]) => {
    L.bold(doc, q, M, y, 190, { size: 9 });
    for (let k = 0; k < n; k++) L.rule(doc, M + 192, y + 10 + k * 16, CW - 192, "#5A625F");
    y += 6 + n * 16;
  });
  L.callout(doc, Sn.callout, M, CALLOUT_Y, CW);
  pageBottom(doc, Sn, "core", "Cubby Design Planner");
  if (y > CALLOUT_Y - 4) warnings.push("S3 planner clash y=" + y);
}

// ===========================================================================
// Build
// ===========================================================================

const JOBS = [
  [PRACTICE_NAME[1] + ".pdf", (d) => practiceS1(d, S1)],
  ["Session 1 Enabling Scaffold.pdf", (d) => scaffold(d, S1)],
  ["Session 1 Extension.pdf", (d) => extension(d, S1)],
  ["Session 1 Answer Key.pdf", (d) => answerKey(d, S1)],
  [PRACTICE_NAME[2] + ".pdf", (d) => netsToBuild(d, S2)],
  [EXTRA_NETS[0][0] + ".pdf", (d) => bigNet(d, S2, EXTRA_NETS[0][1], EXTRA_NETS[0][2],
    EXTRA_NETS[0][0].replace("Session 2 ", ""))],
  [EXTRA_NETS[1][0] + ".pdf", (d) => bigNet(d, S2, EXTRA_NETS[1][1], EXTRA_NETS[1][2],
    EXTRA_NETS[1][0].replace("Session 2 ", ""))],
  ["Session 2 Enabling Scaffold.pdf", (d) => scaffold(d, S2)],
  ["Session 2 Extension.pdf", (d) => extension(d, S2)],
  ["Session 2 Answer Key.pdf", (d) => answerKey(d, S2)],
  [PRACTICE_NAME[3] + ".pdf", (d) => cubbyPlanner(d, S3)],
  ["Session 3 Enabling Scaffold.pdf", (d) => scaffold(d, S3)],
  ["Session 3 Extension.pdf", (d) => extension(d, S3)],
  ["Session 3 Answer Key.pdf", (d) => answerKey(d, S3)],
];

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
