/**
 * Fraction visuals for the Week 8 CATCH worksheets (PDFKit).
 *
 * Sits beside _catch_ws_lib.js the way _catch_addsub_vis.js does: the shared
 * library owns the page furniture, this owns the maths pictures.
 *
 * Everything is drawn with PDF primitives - bars, number lines, renaming arrows -
 * so a scaffold shows the model rather than describing it.
 */

const L = require("./_catch_ws_lib.js");

const C = L.C;

// -- Stacked fraction glyph -------------------------------------------------

function fracW(doc, num, den, size) {
  doc.font("Sans-Bold").fontSize(size);
  return Math.max(doc.widthOfString(String(num)), doc.widthOfString(String(den))) + 8;
}

function fracH(size) {
  return size * 2.35;
}

/** Numerator over a rule over denominator. x is the left edge; returns the width. */
function frac(doc, x, y, num, den, size, opts) {
  const o = opts || {};
  const col = o.color || C.CHALK;
  const w = o.w || fracW(doc, num, den, size);
  doc.save().font("Sans-Bold").fontSize(size).fillColor(col);
  doc.text(String(num), x, y, { width: w, align: "center", lineBreak: false });
  const ly = y + size * 1.12;
  doc.moveTo(x + 1.5, ly).lineTo(x + w - 1.5, ly)
    .lineWidth(Math.max(1, size * 0.075)).strokeColor(col).stroke();
  doc.text(String(den), x, ly + size * 0.14, { width: w, align: "center", lineBreak: false });
  doc.restore();
  doc.font("Sans");
  return w;
}

/** A blank fraction frame for students to fill in. */
function fracBlank(doc, x, y, size, opts) {
  const o = opts || {};
  const w = o.w || size * 1.5;
  const boxH = size * 1.02;
  L.rrect(doc, x, y, w, boxH, 2, "#FFFFFF", o.color || C.CHALK, 1);
  const ly = y + boxH + 2;
  doc.save().moveTo(x, ly).lineTo(x + w, ly)
    .lineWidth(1.3).strokeColor(o.color || C.CHALK).stroke().restore();
  L.rrect(doc, x, ly + 2, w, boxH, 2, "#FFFFFF", o.color || C.CHALK, 1);
  return w;
}

function fracBlankH(size) {
  return size * 1.02 * 2 + 4;
}

/** Mixed row: [[1,2], "+", [1,4], "=", [3,4]]. Returns the width drawn. */
function fracRow(doc, x, y, items, size, opts) {
  const o = opts || {};
  const gap = o.gap == null ? 7 : o.gap;
  let cx = x;
  items.forEach((item) => {
    if (Array.isArray(item)) {
      cx += frac(doc, cx, y, item[0], item[1], size, { color: item[2] || o.color }) + gap;
    } else if (item === "?") {
      cx += fracBlank(doc, cx, y, size, { color: o.color }) + gap;
    } else {
      doc.save().font("Sans-Bold").fontSize(size).fillColor(o.opColor || C.CHALK);
      const w = doc.widthOfString(item) + 4;
      doc.text(item, cx, y + size * 0.55, { width: w, align: "center", lineBreak: false });
      doc.restore();
      doc.font("Sans");
      cx += w + gap;
    }
  });
  return cx - x - gap;
}

function fracRowW(doc, items, size, opts) {
  const o = opts || {};
  const gap = o.gap == null ? 7 : o.gap;
  let total = 0;
  items.forEach((item) => {
    if (Array.isArray(item)) total += fracW(doc, item[0], item[1], size) + gap;
    else if (item === "?") total += size * 1.5 + gap;
    else {
      doc.font("Sans-Bold").fontSize(size);
      total += doc.widthOfString(item) + 4 + gap;
    }
  });
  doc.font("Sans");
  return total - gap;
}

// -- Bars -------------------------------------------------------------------

/**
 * A bar cut into `den` equal parts with the first `shaded` filled.
 * opts: fill, label (drawn under, centred), labelSize, blank (no fill at all).
 */
function fracBar(doc, x, y, w, h, den, shaded, opts) {
  const o = opts || {};
  const part = w / den;
  const fill = o.fill || "#E8711C";
  for (let i = 0; i < den; i++) {
    doc.save().rect(x + i * part, y, part, h);
    if (!o.blank && i < shaded) doc.fillColor(fill).strokeColor(C.CHALK).lineWidth(0.9).fillAndStroke();
    else doc.fillColor("#FFFFFF").strokeColor(C.CHALK).lineWidth(0.9).fillAndStroke();
    doc.restore();
  }
  if (o.label) {
    L.bold(doc, o.label, x, y + h + 3, w,
      { size: o.labelSize || 8.5, color: o.labelColor || C.CHALK, align: "center" });
    return y + h + 3 + (o.labelSize || 8.5) + 4;
  }
  return y + h;
}

/** Bar with a left-hand caption instead of one underneath. */
function labelledBar(doc, x, y, w, h, den, shaded, label, opts) {
  const o = opts || {};
  const lw = o.labelW || 62;
  L.bold(doc, label, x, y + h / 2 - 4.5, lw - 6,
    { size: o.size || 9, color: o.color || C.CHALK, align: "right", nowrap: true });
  fracBar(doc, x + lw, y, w - lw, h, den, shaded, o);
  return y + h;
}

// -- Number line ------------------------------------------------------------

/**
 * 0 to 1 line cut into `den` steps.
 * opts.labels: {index: text}; opts.marks: [{at, label, color}]
 */
function fracLine(doc, x, y, w, den, opts) {
  const o = opts || {};
  const step = w / den;
  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.3).strokeColor(C.CHALK).stroke();
  for (let i = 0; i <= den; i++) {
    const tx = x + i * step;
    const big = i === 0 || i === den;
    doc.moveTo(tx, y - (big ? 6 : 4)).lineTo(tx, y + (big ? 6 : 4))
      .lineWidth(big ? 1.3 : 0.9).strokeColor(C.CHALK).stroke();
  }
  doc.restore();
  const labels = o.labels || {};
  Object.keys(labels).forEach((key) => {
    const tx = x + Number(key) * step;
    L.bold(doc, labels[key], tx - 24, y + 8, 48,
      { size: o.size || 7.5, color: C.CHALK, align: "center" });
  });
  (o.marks || []).forEach((m) => {
    const mx = x + m.at * step;
    doc.save().circle(mx, y, 3.4).fillColor(m.color || C.RED).fill().restore();
    if (m.label) {
      L.bold(doc, m.label, mx - 24, y - 17, 48,
        { size: o.size || 7.5, color: m.color || C.RED, align: "center" });
    }
  });
  return y + 20;
}

// -- Renaming ---------------------------------------------------------------

/**
 * a/b  =  c/d with the x k marker above and below.
 * opts.blank => the right-hand fraction is drawn as empty boxes.
 * Returns { w, h }.
 */
function renameRow(doc, x, y, n1, d1, n2, d2, factor, size, opts) {
  const o = opts || {};
  const top = y + 13;
  const w1 = fracW(doc, n1, d1, size);
  doc.font("Sans-Bold").fontSize(size);
  const eqW = doc.widthOfString("=") + 10;
  doc.font("Sans");
  const w2 = o.blank ? size * 1.5 : fracW(doc, n2, d2, size);

  frac(doc, x, top, n1, d1, size);
  doc.save().font("Sans-Bold").fontSize(size).fillColor(C.CHALK);
  doc.text("=", x + w1 + 5, top + size * 0.55, { width: eqW, align: "center", lineBreak: false });
  doc.restore();
  doc.font("Sans");
  const x2 = x + w1 + 5 + eqW + 5;
  if (o.blank) fracBlank(doc, x2, top, size, { color: C.BLUE });
  else frac(doc, x2, top, n2, d2, size, { color: C.BLUE });

  const a0 = x + w1 / 2;
  const a1 = x2 + w2 / 2;
  const total = fracH(size);
  [top - 8, top + total + 6].forEach((ay, i) => {
    doc.save().moveTo(a0, ay).lineTo(a1 - 5, ay).lineWidth(1.1).strokeColor(C.RED).stroke();
    doc.moveTo(a1, ay).lineTo(a1 - 5, ay - 3.2).lineTo(a1 - 5, ay + 3.2).fillColor(C.RED).fill();
    doc.restore();
    const ly = i === 0 ? ay - 11 : ay + 3;
    L.bold(doc, factor, a0 - 10, ly, a1 - a0 + 20,
      { size: 7.5, color: C.RED, align: "center" });
  });
  return { w: x2 + w2 - x, h: total + 34 };
}

function renameRowH(size) {
  return fracH(size) + 34;
}

/**
 * Compact renaming question: a red "x k" caption over  a/b = [ ]/d2.
 * The target denominator is printed, so only the numerator is blank.
 * Much shorter than renameRow, for stacking several in a column.
 */
function renameSlot(doc, x, y, n1, d1, d2, factor, size) {
  const ty = y + 11;
  const w1 = frac(doc, x, ty, n1, d1, size);
  doc.font("Sans-Bold").fontSize(size);
  const eqW = doc.widthOfString("=") + 10;
  doc.font("Sans");
  doc.save().font("Sans-Bold").fontSize(size).fillColor(C.CHALK);
  doc.text("=", x + w1 + 5, ty + size * 0.55,
    { width: eqW, align: "center", lineBreak: false });
  doc.restore();
  doc.font("Sans");

  const x2 = x + w1 + 5 + eqW + 5;
  const bw = fracW(doc, d2, d2, size) + 6;
  L.rrect(doc, x2, ty, bw, size * 1.02, 2, "#FFFFFF", C.BLUE, 1.1);
  const ly = ty + size * 1.12 + 2;
  doc.save().moveTo(x2, ly).lineTo(x2 + bw, ly)
    .lineWidth(1.3).strokeColor(C.CHALK).stroke().restore();
  doc.save().font("Sans-Bold").fontSize(size).fillColor(C.CHALK);
  doc.text(String(d2), x2, ly + size * 0.14,
    { width: bw, align: "center", lineBreak: false });
  doc.restore();
  doc.font("Sans");

  L.bold(doc, factor, x + w1, y, x2 + bw - x - w1,
    { size: 8, color: C.RED, align: "center" });
  return { w: x2 + bw - x, h: 11 + fracH(size) };
}

function renameSlotH(size) {
  return 11 + fracH(size);
}

// -- Answer furniture -------------------------------------------------------

/** A boxed slot for a short written answer. */
function answerSlot(doc, x, y, w, h, label) {
  L.rrect(doc, x, y, w, h || 22, 3, "#FFFFFF", C.CHALK, 1.1);
  if (label) L.ital(doc, label, x + 4, y - 10, w, { size: 7, color: C.CHALK_SOFT });
  return y + (h || 22);
}

/** "circle the larger one" pair of option chips. */
function circlePair(doc, x, y, leftText, rightText, size) {
  const s = size || 11;
  const w = 74;
  L.rrect(doc, x, y, w, 24, 12, "#FFFFFF", C.RULE, 1);
  L.bold(doc, leftText, x, y + 12 - s * 0.62, w, { size: s, color: C.CHALK, align: "center" });
  L.bold(doc, "or", x + w + 4, y + 12 - 4.5, 20, { size: 9, color: C.CHALK_SOFT, align: "center" });
  L.rrect(doc, x + w + 28, y, w, 24, 12, "#FFFFFF", C.RULE, 1);
  L.bold(doc, rightText, x + w + 28, y + 12 - s * 0.62, w,
    { size: s, color: C.CHALK, align: "center" });
  return x + 2 * w + 28;
}

module.exports = {
  frac, fracW, fracH, fracBlank, fracBlankH, fracRow, fracRowW,
  fracBar, labelledBar, fracLine, renameRow, renameRowH, renameSlot, renameSlotH,
  answerSlot, circlePair,
};
