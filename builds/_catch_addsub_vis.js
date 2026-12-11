/**
 * Addition / subtraction visuals for CATCH worksheets (PDFKit).
 *
 * Reproduces the Week 6 deck's own visual language:
 *   - bordered number boxes in a  [a] - [b] = [res]  frame, changed numbers in red
 *   - the three-row "add to both / do the easy subtraction / the gap did not change"
 *     set-out from the Worked Example slide
 *   - the orange constant-difference bar model (two stacked bars, same length)
 *   - First / Next / Then step chips in the deck's pale blue
 *
 * Builds on the shared furniture in _catch_ws_lib.js.
 */

const L = require("./_catch_ws_lib.js");

const C = L.C;
const ORANGE = "#E8721B";
const CHIP = "#DCE6EF";

// -- number frames ----------------------------------------------------------

/** One bordered value box. Pass text null/"" for a blank box. */
function numBox(doc, x, y, w, h, text, opts) {
  const o = opts || {};
  L.rrect(doc, x, y, w, h, 2, o.fill || "#FFFFFF", o.border || C.CHALK, o.lw || 1.3);
  if (text != null && String(text) !== "") {
    const size = o.size || Math.min(15, h * 0.56);
    L.bold(doc, String(text), x, y + h / 2 - size * 0.66, w,
      { size: size, color: o.color || C.CHALK, align: "center", nowrap: true });
  }
  return x + w;
}

/**
 * A subtraction frame:  [a] - [b] = [res]
 * Values of null render as blank boxes for the student.
 * opts: boxW, h, size, redA, redB, redRes (draw that value in red),
 *       resBorderRed (red outline on the answer box, as the deck does).
 * Returns the total width drawn.
 */
function compRow(doc, x, y, opts) {
  const o = opts || {};
  const bw = o.boxW || 46;
  const h = o.h || 26;
  const gap = o.gap || 7;
  const opW = 11;
  let cx = x;

  const box = (val, red, redBorder) => {
    numBox(doc, cx, y, bw, h, val, {
      size: o.size, color: red ? C.RED : C.CHALK,
      border: redBorder ? C.RED : C.CHALK, lw: redBorder ? 1.8 : 1.3,
    });
    cx += bw + gap;
  };
  const glyph = (g) => {
    L.bold(doc, g, cx, y + h / 2 - (o.size || 13) * 0.62, opW,
      { size: o.size || 13, align: "center", nowrap: true });
    cx += opW + gap;
  };

  box(o.a, o.redA);
  glyph("-");
  box(o.b, o.redB);
  glyph("=");
  box(o.res, o.redRes, o.resBorderRed);
  return cx - gap - x;
}

function compRowWidth(opts) {
  const o = opts || {};
  const bw = o.boxW || 46;
  const gap = o.gap || 7;
  return 3 * bw + 2 * 11 + 4 * gap;
}

/**
 * The deck's three-row worked set-out.
 * rows: [{a,b,res,...}, ...]  captions: ["Add 5 to both", ...] drawn under each row.
 */
function compStack(doc, x, y, rows, captions, opts) {
  const o = opts || {};
  const h = o.h || 26;
  const capH = o.capH || 13;
  let cy = y;
  rows.forEach((r, i) => {
    compRow(doc, x, cy, Object.assign({ h: h }, o, r));
    cy += h + 2;
    if (captions && captions[i]) {
      L.txt(doc, captions[i], x, cy, o.capW || 220,
        { size: o.capSize || 8.5, color: C.CHALK_MID, nowrap: true });
      cy += capH;
    }
  });
  return cy;
}

// -- constant difference bar model -----------------------------------------

/** One orange gap bar with a value box at each end. Returns the height used. */
function gapBar(doc, x, y, w, lo, hi, opts) {
  const o = opts || {};
  const bw = o.boxW || 42;
  const bh = o.boxH || 19;
  const barH = o.barH || 9;
  doc.save().rect(x + bw - 2, y + bh / 2 - barH / 2, w - 2 * bw + 4, barH)
    .fillColor(o.color || ORANGE).fill().restore();
  numBox(doc, x, y, bw, bh, lo, { size: o.size || 9.5 });
  numBox(doc, x + w - bw, y, bw, bh, hi, { size: o.size || 9.5 });
  if (o.label) {
    L.bold(doc, o.label, x + bw, y + bh / 2 - barH / 2 - 11, w - 2 * bw,
      { size: 8, color: o.labelColor || C.CHALK_MID, align: "center", nowrap: true });
  }
  return bh;
}

/**
 * The constant-difference model: original bar above, shifted bar below,
 * with "+N" arrows joining the matching ends and a "same gap" note.
 * spec: { lo1, hi1, lo2, hi2, shift, note, blankShift }
 */
function gapBarPair(doc, x, y, w, spec, opts) {
  const o = opts || {};
  const bh = o.boxH || 19;
  const rowGap = o.rowGap || 30;

  gapBar(doc, x, y, w, spec.lo1, spec.hi1, { boxH: bh, size: o.size, label: o.topLabel });
  gapBar(doc, x, y + bh + rowGap, w, spec.lo2, spec.hi2, { boxH: bh, size: o.size });

  // + N arrows down each end
  const bw = o.boxW || 42;
  [x + bw / 2, x + w - bw / 2].forEach((ax) => {
    doc.save().moveTo(ax, y + bh + 3).lineTo(ax, y + bh + rowGap - 7)
      .lineWidth(1.2).strokeColor(C.RED).stroke();
    doc.moveTo(ax, y + bh + rowGap - 2).lineTo(ax - 3.5, y + bh + rowGap - 8)
      .lineTo(ax + 3.5, y + bh + rowGap - 8).fillColor(C.RED).fill().restore();
    const lbl = spec.blankShift ? "+ ___" : "+ " + spec.shift;
    L.bold(doc, lbl, ax + 5, y + bh + rowGap / 2 - 9, 44,
      { size: 8.5, color: C.RED, nowrap: true });
  });

  if (spec.note) {
    L.bold(doc, spec.note, x, y + 2 * bh + rowGap + 4, w,
      { size: 8.5, color: C.ANSWER, align: "center", nowrap: true });
    return 2 * bh + rowGap + 18;
  }
  return 2 * bh + rowGap + 2;
}

// -- rounding helper line ---------------------------------------------------

/** Mini number line:  from ---+n---> to   (n blank when `blank`). */
function roundUpLine(doc, x, y, w, from, to, opts) {
  const o = opts || {};
  const bw = o.boxW || 42;
  const bh = o.boxH || 20;
  numBox(doc, x, y, bw, bh, from, { size: 9.5 });
  const ax = x + bw + 4;
  const aw = w - 2 * bw - 8;
  doc.save().moveTo(ax, y + bh / 2).lineTo(ax + aw - 7, y + bh / 2)
    .lineWidth(1.2).strokeColor(C.RED).stroke();
  doc.moveTo(ax + aw, y + bh / 2).lineTo(ax + aw - 7, y + bh / 2 - 4)
    .lineTo(ax + aw - 7, y + bh / 2 + 4).fillColor(C.RED).fill().restore();
  if (o.blank) {
    L.rrect(doc, ax + aw / 2 - 17, y + bh / 2 - 24, 34, 16, 2, "#FFFFFF", C.RED, 1.1);
  } else {
    L.bold(doc, "+ " + o.n, ax, y + bh / 2 - 17, aw,
      { size: 8.5, color: C.RED, align: "center", nowrap: true });
  }
  numBox(doc, x + w - bw, y, bw, bh, to, { size: 9.5 });
  return y + bh;
}

// -- First / Next / Then chips ---------------------------------------------

/** Three pale-blue step chips, exactly as the You Do slide shows them. */
function stepsStrip(doc, x, y, w, steps, opts) {
  const o = opts || {};
  const n = steps.length;
  const gap = 7;
  const cw = (w - gap * (n - 1)) / n;
  const size = o.size || 8.5;
  let h = o.h || 0;
  if (!h) {
    h = 0;
    steps.forEach((s) => {
      h = Math.max(h, L.measure(doc, s, cw - 14, { size: size, font: "Sans-Bold" }));
    });
    h += 11;
  }
  steps.forEach((s, i) => {
    const cx = x + (cw + gap) * i;
    L.rrect(doc, cx, y, cw, h, 3, CHIP, "#BCCBD9", 0.9);
    const th = L.measure(doc, s, cw - 14, { size: size, font: "Sans-Bold" });
    L.bold(doc, s, cx + 7, y + (h - th) / 2, cw - 14,
      { size: size, color: C.CHALK, align: "center" });
  });
  return y + h;
}

module.exports = { ORANGE, CHIP, numBox, compRow, compRowWidth, compStack,
  gapBar, gapBarPair, roundUpLine, stepsStrip };
