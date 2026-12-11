/**
 * The We Do sheet for the Multiplication Strategies session
 * (build_catch_mult_strategies.py): one A4 page, one go at each strategy -
 * Box 47 x 3, Lattice 38 x 7, Vertical 53 x 7, the same questions as the We Do
 * slides - each beside a small finished example of that slide's I Do.
 *
 * Usage:  node builds/build_catch_mult_strategies_sheet.js
 */

const path = require("path");
const L = require("./_catch_ws_lib");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const OUT = path.join(__dirname, "..", "output", "CATCH_Multiplication_Strategies",
  "Resources", "Multiplication Strategies We Do Sheet.pdf");

const BLUE = C.BLUE;
const ORANGE = "#E8711C";
const INK = "#2E3A36";

function line(doc, x0, y0, x1, y1, color, lw, dash) {
  doc.save().moveTo(x0, y0).lineTo(x1, y1).lineWidth(lw || 1).strokeColor(color || INK);
  if (dash) doc.dash(3, { space: 3 });
  doc.stroke().undash().restore();
}

function box(doc, x, y, w, h, fill, stroke, lw) {
  doc.save().rect(x, y, w, h).lineWidth(lw || 1.2);
  if (fill) doc.fillAndStroke(fill, stroke || INK); else doc.strokeColor(stroke || INK).stroke();
  doc.restore();
}

function blank(doc, x, y, w, h) {
  doc.save().roundedRect(x, y, w, h, 3).lineWidth(0.9).dash(2.5, { space: 2 })
    .strokeColor(C.CHALK_SOFT).stroke().undash().restore();
}

// ---- Box ---------------------------------------------------------------

/** The split rectangle. labels: {tens, ones, by, pt, po} or null for blanks. */
function boxModel(doc, x, y, w, h, v, size) {
  const tw = w * 0.6;
  box(doc, x, y, tw, h, "#DCE6F1");
  box(doc, x + tw, y, w - tw, h, "#FFE8D6");
  const s = size || 12;
  if (!v) {
    blank(doc, x + tw / 2 - 18, y - 22, 36, 18);
    blank(doc, x + tw + (w - tw) / 2 - 18, y - 22, 36, 18);
    blank(doc, x - 30, y + h / 2 - 9, 24, 18);
    return;
  }
  L.bold(doc, String(v.tens), x, y - s - 4, tw, { size: s, color: BLUE, align: "center" });
  L.bold(doc, String(v.ones), x + tw, y - s - 4, w - tw, { size: s, color: ORANGE, align: "center" });
  L.bold(doc, String(v.by), x - 22, y + h / 2 - s / 2, 16, { size: s, color: INK, align: "right" });
  [[x, tw, v.tens], [x + tw, w - tw, v.ones]].forEach(([bx, bw, a]) => {
    L.bold(doc, a + " x " + v.by, bx, y + h / 2 - s, bw, { size: s - 2, color: INK, align: "center" });
    L.bold(doc, "= " + a * v.by, bx, y + h / 2 + 1, bw, { size: s - 2, color: INK, align: "center" });
  });
}

// ---- Lattice -----------------------------------------------------------

function lattice(doc, x, y, cell, top, by, v) {
  const t = String(top);
  const n = t.length;
  const s = Math.max(10, cell * 0.30);
  for (let i = 0; i < n; i++) box(doc, x + i * cell, y, cell, cell, i % 2 ? "#E9F3E9" : "#DCE6F1", INK, 1.4);
  for (let i = 0; i < n; i++) {
    line(doc, x + (i + 1) * cell, y, x + i * cell - 0.28 * cell, y + 1.28 * cell, C.CHALK_MID, 1, true);
    L.bold(doc, t[i], x + i * cell, y - s - 5, cell, { size: s, color: BLUE, align: "center" });
  }
  L.bold(doc, String(by), x + n * cell + 6, y + cell / 2 - s / 2, 20, { size: s, color: ORANGE });
  if (!v) return;
  v.products.forEach((p, i) => {
    const ds = s * 0.85;
    L.bold(doc, String(Math.floor(p / 10)), x + i * cell + 0.08 * cell, y + 0.12 * cell, 0.4 * cell,
      { size: ds, color: INK, align: "center" });
    L.bold(doc, String(p % 10), x + i * cell + 0.52 * cell, y + 0.56 * cell, 0.4 * cell,
      { size: ds, color: INK, align: "center" });
  });
  // answer digits: ones under the last square, tens under the first, hundreds left
  const a = String(v.answer).padStart(n + 1, " ");
  for (let b = 0; b < n; b++) {
    const col = n - 1 - b;
    L.bold(doc, a[a.length - 1 - b], x + col * cell + 0.25 * cell, y + cell + 4, 0.5 * cell,
      { size: s, color: C.ANSWER, align: "center" });
  }
  L.bold(doc, a[0], x - 22, y + 0.1 * cell, 18, { size: s, color: C.ANSWER, align: "center" });
  if (v.rename) L.bold(doc, v.rename, x - 16, y + 0.6 * cell, 10, { size: s * 0.6, color: C.RED });
}

// ---- Vertical ----------------------------------------------------------

const HTO = ["H", "T", "O"];

function vertical(doc, x, y, col, top, by, v) {
  const s = col * 0.55;
  HTO.forEach((h, i) => {
    box(doc, x + i * col, y, col, col * 0.55, BLUE, BLUE);
    L.bold(doc, h, x + i * col, y + col * 0.12, col, { size: col * 0.3, color: C.WHITE, align: "center" });
  });
  const r1 = y + col * 0.55 + col * 0.42; // top number row (room above for renames)
  const r2 = r1 + col * 0.78;
  const t = String(top).padStart(3, " ");
  for (let i = 0; i < 3; i++) {
    if (t[i] !== " ") L.txt(doc, t[i], x + i * col, r1, col, { size: s, color: INK, align: "center" });
  }
  L.txt(doc, String(by), x + 2 * col, r2, col, { size: s, color: INK, align: "center" });
  L.bold(doc, "x", x - col * 0.55, r2, col * 0.5, { size: s, color: INK, align: "center" });
  const ry = r2 + col * 0.78;
  line(doc, x - col * 0.6, ry, x + 3 * col, ry, INK, 1.8);
  if (!v) {
    blank(doc, x + col + col * 0.3, y + col * 0.6, col * 0.4, col * 0.36);
    for (let i = 0; i < 3; i++) blank(doc, x + i * col + col * 0.12, ry + 5, col * 0.76, col * 0.72);
    return;
  }
  L.bold(doc, v.rename, x + col, y + col * 0.6, col, { size: s * 0.55, color: C.RED, align: "center" });
  const a = String(v.answer).padStart(3, " ");
  for (let i = 0; i < 3; i++) {
    L.bold(doc, a[i], x + i * col, ry + 5, col, { size: s, color: C.ANSWER, align: "center" });
  }
}

// ---- The page ----------------------------------------------------------

function section(doc, y, number, name, question, steps, example, task, h) {
  y = L.section(doc, number + ". " + name + "   " + question, M, y, CW, C.CORE);
  y = L.instruction(doc, steps, M, y - 2, CW);
  const exW = 170;
  L.workedPanel(doc, M + CW - exW, y, exW, h - 4, example, "Like this");
  L.rrect(doc, M, y, CW - exW - 10, h - 4, 5, C.WHITE, C.RULE, 1);
  task(M, y, CW - exW - 10, h - 4);
  return y + h + 8;
}

function build() {
  const doc = L.newDoc("Multiplication Strategies We Do Sheet");
  let y = L.header(doc, { title: "Multiplication Strategies  |  We Do",
    subtitle: "Have a go at each strategy once. Then check each step with the slide.",
    tier: "core" });
  y = L.nameDate(doc, M, y, CW) + 4;
  const H = 168;

  y = section(doc, y, 1, "Box method", "47 x 3",
    "First, split 47 into tens and ones.  Next, multiply each part.  Then, add the parts.",
    (d, ix, iy, iw) => {
      boxModel(d, ix + 34, iy + 26, iw - 44, 58, { tens: 30, ones: 4, by: 6 }, 11);
      L.bold(d, "180 + 24 = 204", ix, iy + 90, iw, { size: 12, color: C.ANSWER, align: "center" });
      L.bold(d, "34 x 6 = 204", ix, iy + 108, iw, { size: 11, color: INK, align: "center" });
    },
    (x, by, w) => {
      boxModel(doc, x + 70, by + 32, w - 110, 70, null);
      L.bold(doc, "_______  +  _______  =  _______", x + 20, by + 114, w - 40, { size: 13, color: INK, align: "center" });
      L.bold(doc, "47 x 3 = _______", x + 20, by + 138, w - 40, { size: 13, color: INK, align: "center" });
    }, H);

  y = section(doc, y, 2, "Lattice method", "38 x 7",
    "First, multiply into each square: tens above the line, ones below.  Next, add along each diagonal from the bottom right.  Then, read the answer.",
    (d, ix, iy, iw) => {
      lattice(d, ix + 46, iy + 22, 46, 67, 8, { products: [48, 56], answer: 536, rename: "1" });
      L.bold(d, "67 x 8 = 536", ix, iy + 106, iw, { size: 11, color: INK, align: "center" });
    },
    (x, by, w) => {
      lattice(doc, x + 90, by + 28, 72, 38, 7, null);
      L.bold(doc, "38 x 7 = _______", x + 20, by + 138, w - 40, { size: 13, color: INK, align: "center" });
    }, H);

  y = section(doc, y, 3, "Vertical method", "53 x 7",
    "First, multiply the ones and rename.  Next, multiply the tens.  Then, add the renamed tens.",
    (d, ix, iy, iw) => {
      vertical(d, ix + 44, iy, 26, 28, 6, { rename: "4", answer: 168 });
      L.bold(d, "28 x 6 = 168", ix, iy + 106, iw, { size: 11, color: INK, align: "center" });
    },
    (x, by, w) => {
      vertical(doc, x + 50, by + 8, 38, 53, 7, null);
      L.bold(doc, "53 x 7 = _______", x + 190, by + 66, w - 200, { size: 13, color: INK });
    }, H);

  L.footer(doc, "Multiplication Strategies  |  We Do Sheet  |  Year 3/4 Numeracy  |  CATCH");
  if (y > PAGE.H - M) console.warn("WARN page overflow y=" + y);
  return L.writeDoc(doc, OUT).then(() => console.log("Wrote " + OUT));
}

build();
