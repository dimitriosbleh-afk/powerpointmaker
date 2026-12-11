/**
 * Algebra visuals for CATCH worksheets (Term 4 Week 3, Year 3/4) - the PDFKit
 * twins of builds/_alg_vis.py.
 *
 *   eq          one line of maths where every "□" is drawn as a real box
 *               (Arial's glyph prints at half a digit's height)
 *   qText       a question: wraps plain text, keeps a boxed equation on one
 *               line, splitting it at ", " if it is too wide
 *   ppwBar      part-part-whole bar; any one of the three can be the box
 *   balance     a level balance with an expression on each pan
 *   array       rows x cols dots, optionally split into two colours
 *   equalBars   bars of the same length, each in two parts
 */

const L = require("./_catch_ws_lib.js");

const { C } = L;
const BOX = "□";
const ORANGE = "#E8711C";
const BLUE = "#1F77B4";
const BEAM = "#5D6864";
const PALE_BLUE = "#DCE6F1";
const PALE_GREEN = "#EAF4E6";

function fontOf(o) { return o.font || (o.regular ? "Sans" : "Sans-Bold"); }

function eqWidth(doc, s, o) {
  const opt = o || {};
  const size = opt.size || 11;
  doc.font(fontOf(opt)).fontSize(size);
  return String(s).split(BOX).reduce((w, piece, i) =>
    w + doc.widthOfString(piece) + (i > 0 ? size * 0.82 + 3 : 0), 0);
}

/** Draw one line. opts: size, color, w + align "center"/"right". Returns end x. */
function eq(doc, s, x, y, o) {
  const opt = o || {};
  const size = opt.size || 11;
  const color = opt.color || C.CHALK;
  let cx = x;
  if (opt.w && opt.align) {
    const tw = eqWidth(doc, s, opt);
    cx = opt.align === "center" ? x + (opt.w - tw) / 2 : x + opt.w - tw;
  }
  String(s).split(BOX).forEach((piece, i) => {
    if (i > 0) {
      const side = size * 0.82;
      doc.save().rect(cx + 1.5, y + size * 0.05, side, side)
        .lineWidth(Math.max(0.8, size / 12)).strokeColor(opt.boxColor || color)
        .stroke().restore();
      cx += side + 3;
    }
    if (piece) {
      doc.font(fontOf(opt)).fontSize(size).fillColor(color);
      doc.text(piece, cx, y, { lineBreak: false });
      cx += doc.widthOfString(piece);
    }
  });
  return cx;
}

/** A question or answer in a fixed width. Returns the y below it. */
function qText(doc, s, x, y, w, o) {
  const opt = o || {};
  const size = opt.size || 10;
  const lead = size * 1.25;
  if (String(s).indexOf(BOX) < 0) {
    return L.txt(doc, s, x, y, w, Object.assign({ font: fontOf(opt), size: size,
      color: opt.color || C.CHALK }, opt.align ? { align: opt.align } : {}));
  }
  // Greedy word wrap, measuring each candidate line with the boxes drawn.
  const lines = [];
  let line = "";
  String(s).split(" ").forEach((word) => {
    const next = line ? line + " " + word : word;
    if (line && eqWidth(doc, next, opt) > w) {
      lines.push(line);
      line = word;
    } else {
      line = next;
    }
  });
  if (line) lines.push(line);
  lines.forEach((line, i) => eq(doc, line, x, y + i * lead,
    Object.assign({}, opt, opt.align ? { w: w } : {})));
  return y + lines.length * lead;
}

function filledRect(doc, x, y, w, h, fill, stroke) {
  doc.save().rect(x, y, w, h).fillColor(fill).fill()
    .rect(x, y, w, h).lineWidth(0.9).strokeColor(stroke || "#000000").stroke()
    .restore();
}

function centred(doc, s, x, y, w, h, size, color) {
  const text = String(s);
  eq(doc, text, x, y + h / 2 - size * 0.55, { size: size, color: color, w: w,
    align: "center", boxColor: color });
}

/**
 * Part-part-whole bar. o: hide ("whole" | "a" | "b"), blank (draw outlines only,
 * for a scaffold the student fills in), h, gap, size, aLabel, bLabel.
 * Returns the y below the bar (and its labels).
 */
function ppwBar(doc, x, y, w, whole, a, b, o) {
  const opt = o || {};
  const h = opt.h || 18;
  const gap = opt.gap || 4;
  const size = opt.size || 10;
  const face = (v, key) => (opt.hide === key ? BOX : String(v));
  const fillOf = (c) => (opt.blank ? "#FFFFFF" : c);
  const ink = opt.blank ? C.CHALK : "#FFFFFF";

  filledRect(doc, x, y, w, h, fillOf(C.CHALK));
  if (!opt.blank || opt.showWhole) centred(doc, face(whole, "whole"), x, y, w, h, size, ink);
  const aw = w * a / (a + b);
  const py = y + h + gap;
  filledRect(doc, x, py, aw, h, fillOf(ORANGE));
  filledRect(doc, x + aw, py, w - aw, h, fillOf(BLUE));
  if (!opt.blank || opt.showParts) {
    centred(doc, face(a, "a"), x, py, aw, h, size, ink);
    centred(doc, face(b, "b"), x + aw, py, w - aw, h, size, ink);
  }
  let bottom = py + h;
  if (opt.aLabel || opt.bLabel) {
    if (opt.aLabel) L.bold(doc, opt.aLabel, x, bottom + 2, aw, { size: 7, align: "center" });
    if (opt.bLabel) L.bold(doc, opt.bLabel, x + aw, bottom + 2, w - aw, { size: 7, align: "center" });
    bottom += 11;
  }
  return bottom;
}

/** A level balance. `y` is the top of the pan boxes. Returns the bottom y. */
function balance(doc, cx, y, w, left, right, o) {
  const opt = o || {};
  const size = opt.size || 11;
  const boxW = w * 0.40;
  const boxH = opt.boxH || size * 2;
  const beamY = y + boxH + 5;
  [[cx - w / 2, left], [cx + w / 2 - boxW, right]].forEach(([bx, text]) => {
    L.rrect(doc, bx, y, boxW, boxH, 2, PALE_BLUE, BLUE, 0.9);
    if (text != null) centred(doc, text, bx, y, boxW, boxH, size, C.CHALK);
    doc.save().polygon([bx - 3, y + boxH + 1], [bx + boxW + 3, y + boxH + 1],
      [bx + boxW - 2, y + boxH + 5], [bx + 2, y + boxH + 5])
      .fillColor(BEAM).fill().restore();
  });
  const post = opt.post || 22;
  doc.save().rect(cx - w / 2, beamY, w, 3).fillColor(BEAM).fill()
    .polygon([cx, beamY + 3], [cx + post * 0.55, beamY + 3 + post],
      [cx - post * 0.55, beamY + 3 + post]).fillColor(BEAM).fill()
    .rect(cx - post, beamY + 3 + post, post * 2, 3).fillColor(BEAM).fill()
    .restore();
  return beamY + 6 + post;
}

/** Dots in rows. o: dot, gap, colour, split (column), splitColour. */
function array(doc, x, y, rows, cols, o) {
  const opt = o || {};
  const d = opt.dot || 7;
  const g = opt.gap || 3;
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const extra = opt.split != null && c >= opt.split ? g * 2 : 0;
      const colour = opt.split != null && c >= opt.split
        ? (opt.splitColour || BLUE) : (opt.colour || ORANGE);
      doc.save().circle(x + c * (d + g) + extra + d / 2, y + r * (d + g) + d / 2, d / 2)
        .fillColor(colour).fill().restore();
    }
  }
  return { w: cols * d + (cols - 1) * g + (opt.split != null ? g * 2 : 0),
    h: rows * d + (rows - 1) * g };
}

/** Bars of equal length. rows: [a, b, aText, bText]. Returns the bottom y. */
function equalBars(doc, x, y, w, rows, o) {
  const opt = o || {};
  const h = opt.h || 16;
  const gap = opt.gap || 3;
  const size = opt.size || 9.5;
  rows.forEach(([a, b, at, bt], i) => {
    const ry = y + i * (h + gap);
    const aw = w * a / (a + b);
    filledRect(doc, x, ry, aw, h, opt.blank ? "#FFFFFF" : ORANGE);
    filledRect(doc, x + aw, ry, w - aw, h, opt.blank ? "#FFFFFF" : BLUE);
    const ink = opt.blank ? C.CHALK : "#FFFFFF";
    if (at != null) centred(doc, at, x, ry, aw, h, size, ink);
    if (bt != null) centred(doc, bt, x + aw, ry, w - aw, h, size, ink);
  });
  const span = rows.length * h + (rows.length - 1) * gap;
  if (opt.total != null) {
    L.bold(doc, String(opt.total), x + w + 4, y + span / 2 - 6, 30, { size: 11 });
  }
  return y + span;
}

module.exports = { BOX, ORANGE, BLUE, PALE_BLUE, PALE_GREEN, eq, eqWidth, qText,
  ppwBar, balance, array, equalBars };
