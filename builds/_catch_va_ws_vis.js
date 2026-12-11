/**
 * Vertical-algorithm visuals for the Term 4 Week 4 CATCH worksheets (PDFKit).
 *
 * The column set-out itself is _catch_alg_vis.js `algFrame` (the paper twin of
 * the slide's alg_frame). This module adds what that one does not draw:
 *
 *   frame       algFrame at a compact size, with digits right-aligned in H/T/O
 *   extFrame    extended multiplication: number, x by, two part rows, total
 *   divFrame    short division bracket with quotient and a renamed digit
 *   mab         a number in base-ten blocks: upright tens rods and ones cubes
 *   splitArray  an array split into tens and ones, with its labels
 */

const L = require("./_catch_ws_lib.js");
const AV = require("./_catch_alg_vis.js");
const A = require("./_catch_algebra_ws_vis.js");

const C = L.C;
const ORANGE = "#E8721B";

const SMALL = { colW: 26, headH: 12, gapH: 14, rowH: 22, size: 14 };

/** '47' -> ['', '4', '7'] for `n` columns. */
function digits(v, n) {
  const s = v == null ? "" : String(v);
  const out = s.split("");
  while (out.length < n) out.unshift("");
  return out;
}

/** A set-out sized by `m` (defaults SMALL). Numbers may be given as numbers.
 *  o: heads, op, answer (number or omitted for blank boxes), above, strikes,
 *  aboveBlank. Returns the bottom y. */
function frame(doc, x, y, top, bottom, o) {
  const opt = Object.assign({}, SMALL, o || {});
  const heads = opt.heads || ["H", "T", "O"];
  const n = heads.length;
  return AV.algFrame(doc, x, y, Object.assign({}, opt, {
    heads: heads,
    top: digits(top, n),
    bottom: digits(bottom, n),
    answer: opt.answer == null ? undefined : digits(opt.answer, n),
  }));
}

function frameH(o) { return AV.algHeight(Object.assign({}, SMALL, o || {})); }
function frameW(heads, o) {
  return AV.algWidth(heads || ["H", "T", "O"], Object.assign({}, SMALL, o || {}));
}

/** Extended multiplication. o.fill = true writes the parts and total in green;
 *  otherwise the three rows are blank boxes. Labels name each part. */
function extFrame(doc, x, y, top, by, o) {
  const opt = Object.assign({}, SMALL, o || {});
  const n = 3;
  const w = n * opt.colW;
  const heads = ["H", "T", "O"];
  heads.forEach((h, i) => {
    doc.save().rect(x + i * opt.colW, y, opt.colW, opt.headH).fillColor(C.BLUE)
      .strokeColor(C.WHITE).lineWidth(0.8).fillAndStroke().restore();
    L.bold(doc, h, x + i * opt.colW, y + opt.headH / 2 - 4.2, opt.colW,
      { size: 8, color: C.WHITE, align: "center", nowrap: true });
  });
  const digit = (s, cx, cy, color) => L.bold(doc, String(s), cx,
    cy + opt.rowH / 2 - opt.size * 0.60, opt.colW,
    { size: opt.size, color: color || C.CHALK, align: "center", nowrap: true });
  const box = (cx, cy) => doc.save().roundedRect(cx + 4, cy + 2, opt.colW - 8,
    opt.rowH - 6, 2).lineWidth(0.8).strokeColor(C.RULE_SOFT).stroke().restore();
  const rule = (ry) => doc.save().moveTo(x - 18, ry).lineTo(x + w, ry)
    .lineWidth(1.4).strokeColor(C.CHALK).stroke().restore();

  let ry = y + opt.headH + 4;
  digits(top, n).forEach((d, i) => { if (d) digit(d, x + i * opt.colW, ry); });
  ry += opt.rowH;
  digits(by, n).forEach((d, i) => { if (d) digit(d, x + i * opt.colW, ry); });
  L.bold(doc, "×", x - 18, ry + opt.rowH / 2 - opt.size * 0.60, 15,
    { size: opt.size, align: "center", nowrap: true });
  ry += opt.rowH + 2;
  rule(ry);
  ry += 3;
  const tens = Math.floor(top / 10) * 10;
  const ones = top % 10;
  const rows = [[ones * by, ones + " × " + by, ORANGE],
    [tens * by, tens + " × " + by, C.BLUE]];
  rows.forEach(([value, label, colour]) => {
    if (opt.fill) {
      digits(value, n).forEach((d, i) => { if (d) digit(d, x + i * opt.colW, ry, colour); });
    } else {
      for (let i = 0; i < n; i++) box(x + i * opt.colW, ry);
    }
    if (opt.labels !== false) {
      L.bold(doc, label, x + w + 4, ry + opt.rowH / 2 - 4.5, 44,
        { size: 7.5, color: colour, nowrap: true });
    }
    ry += opt.rowH;
  });
  ry += 2;
  rule(ry);
  ry += 3;
  if (opt.fill) {
    digits(top * by, n).forEach((d, i) => {
      if (d) digit(d, x + i * opt.colW, ry, C.ANSWER);
    });
  } else {
    for (let i = 0; i < n; i++) box(x + i * opt.colW, ry);
  }
  return ry + opt.rowH;
}

function extH(o) {
  const opt = Object.assign({}, SMALL, o || {});
  return opt.headH + 4 + 5 * opt.rowH + 10;
}

/** Short division: divisor ) digits, quotient on top, a red renamed digit. */
function divFrame(doc, x, y, divisor, dividend, o) {
  const opt = o || {};
  const size = opt.size || 16;
  const cw = opt.colW || 22;
  const ds = String(dividend).split("");
  const top = y + size + 8;
  if (opt.heads) {
    opt.heads.forEach((h, i) => L.bold(doc, h, x + 22 + i * cw, y - 12, cw,
      { size: 8, color: C.BLUE, align: "center", nowrap: true }));
  }
  if (opt.quotient) {
    digits(opt.quotient, ds.length).forEach((d, i) => {
      if (d) L.bold(doc, d, x + 22 + i * cw, y, cw,
        { size: size, color: C.ANSWER, align: "center", nowrap: true });
    });
  }
  doc.save().moveTo(x + 18, top).lineTo(x + 26 + ds.length * cw, top)
    .moveTo(x + 18, top).lineTo(x + 18, top + size + 10)
    .lineWidth(1.5).strokeColor(C.CHALK).stroke().restore();
  L.bold(doc, String(divisor), x - 4, top + 5, 18,
    { size: size, align: "right", nowrap: true });
  ds.forEach((d, i) => L.bold(doc, d, x + 22 + i * cw, top + 5, cw,
    { size: size, align: "center", nowrap: true }));
  if (opt.rem) {
    L.bold(doc, "r " + opt.rem, x + 26 + ds.length * cw, y, 40,
      { size: size, color: C.RED, nowrap: true });
  }
  Object.keys(opt.renamed || {}).forEach((i) => {
    L.bold(doc, opt.renamed[i], x + 22 + Number(i) * cw - 4, top + 2, 10,
      { size: 8, color: C.RED, nowrap: true });
  });
  return top + size + 12;
}

/** A 2-digit number in blocks: upright rods, then ones cubes in columns of 5.
 *  Returns the width used. */
function mab(doc, x, y, tens, ones, o) {
  const opt = o || {};
  const len = opt.len || 30;
  const rw = len / 10 + 2.2;
  let cx = x;
  for (let i = 0; i < tens; i++) {
    for (let k = 0; k < 10; k++) {
      doc.save().rect(cx, y + k * len / 10, rw, len / 10).fillColor(C.BLUE)
        .strokeColor(C.WHITE).lineWidth(0.4).fillAndStroke().restore();
    }
    doc.save().rect(cx, y, rw, len).lineWidth(0.7).strokeColor(C.CHALK).stroke()
      .restore();
    cx += rw + 2;
  }
  if (tens) cx += 4;
  const cell = (len - 4 * 1.2) / 5;
  for (let i = 0; i < ones; i++) {
    const ox = cx + Math.floor(i / 5) * (cell + 1.2);
    const oy = y + (i % 5) * (cell + 1.2);
    doc.save().rect(ox, oy, cell, cell).fillColor(ORANGE).strokeColor(C.CHALK)
      .lineWidth(0.4).fillAndStroke().restore();
  }
  if (ones) cx += Math.ceil(ones / 5) * (cell + 1.2);
  return cx - x;
}

/** rows x (10 + extra) dots split after 10, with "10" and the extra labelled
 *  above. Returns the bottom y. */
function splitArray(doc, x, y, rows, cols, o) {
  const opt = o || {};
  const d = opt.dot || 6;
  const g = opt.gap || 2.2;
  L.bold(doc, "10", x, y, 10 * (d + g), { size: 7.5, color: ORANGE, align: "center",
    nowrap: true });
  L.bold(doc, String(cols - 10), x + 10 * (d + g) + g * 2, y, (cols - 10) * (d + g),
    { size: 7.5, color: C.BLUE, align: "center", nowrap: true });
  const size = A.array(doc, x, y + 10, rows, cols, { dot: d, gap: g, split: 10 });
  return y + 10 + size.h;
}

module.exports = { SMALL, digits, frame, frameH, frameW, extFrame, extH, divFrame,
  mab, splitArray };
