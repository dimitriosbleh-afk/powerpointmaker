/**
 * Paper twins of the Algebra (B) slide visuals, for the CATCH worksheets.
 *
 *   eq        a number sentence as tokens; null is a real drawn square the
 *             student writes in (never the U+25A1 glyph - Arial prints it at
 *             half a digit's height)
 *   ppwBar    part-part-whole bar, any piece blank
 *   array     rows x cols of dots
 *   groups    rings of dots (empty rings when per = 0)
 *   balance   level balance; each pan holds an eq token list
 *   equalBar  a total over n equal parts
 *   pairBars  proportional two-part bars (equal totals = equal lengths)
 *   chain     think-of-a-number boxes joined by operation arrows
 *   stepsStrip, answerRule, drawBox   sheet furniture
 *
 * All sizes are PDF points. Colours follow the deck.
 */

const L = require("./_algb_ws_lib.js");

const { C } = L;
const ORANGE = "#E8711C";
const PALE_GREEN = "#EAF4E6";
const PALE_BLUE = "#DCE6F1";
const BEAM = "#5D6864";

function tokenW(doc, t, size, boxW) {
  if (t === null || t === "TRI") return boxW;
  doc.font("Sans-Bold").fontSize(size);
  return doc.widthOfString(String(t)) + size * 0.35;
}

function eqWidth(doc, tokens, o) {
  const opt = o || {};
  const size = opt.size || 14;
  const boxW = opt.boxW || size * 1.9;
  return tokens.reduce((s, t) => s + tokenW(doc, t, size, boxW), 0);
}

/** Draw tokens left to right. opts.fill = {slotIndex: text} writes answers in
 * green; opts.centreW centres the sentence in a band that wide. */
function eq(doc, x, y, tokens, o) {
  const opt = o || {};
  const size = opt.size || 14;
  const boxW = opt.boxW || size * 1.9;
  const h = opt.h || size * 1.6;
  let cx = x;
  if (opt.centreW) cx = x + (opt.centreW - eqWidth(doc, tokens, opt)) / 2;
  const slots = [];
  tokens.forEach((t) => {
    const w = tokenW(doc, t, size, boxW);
    if (t === "TRI") {
      doc.save().moveTo(cx + w / 2, y).lineTo(cx + w - 1, y + h).lineTo(cx + 1, y + h)
        .closePath().lineWidth(1.3).strokeColor(C.BLUE).stroke().restore();
    } else if (t === null) {
      L.rrect(doc, cx + 1, y, w - 2, h, 2, "#FFFFFF", opt.boxColor || C.RED, 1.3);
      const k = slots.length;
      slots.push([cx, y, w, h]);
      if (opt.fill && opt.fill[k] != null) {
        L.bold(doc, opt.fill[k], cx, y + h / 2 - size * 0.62, w,
          { size: size, color: C.ANSWER, align: "center", nowrap: true });
      }
    } else {
      L.bold(doc, String(t), cx, y + h / 2 - size * 0.62, w,
        { size: size, color: opt.color || C.CHALK, align: "center", nowrap: true });
    }
    cx += w;
  });
  return { right: cx, slots: slots, bottom: y + h };
}

function cellText(doc, s, x, y, w, h, size, color) {
  L.bold(doc, String(s), x, y + h / 2 - size * 0.62, w,
    { size: size, color: color, align: "center", nowrap: true });
}

/** Whole bar over two proportional parts. hide: "whole" | "a" | "b" | null.
 * A hidden piece is a white cell to write in. */
function ppwBar(doc, x, y, w, whole, a, b, o) {
  const opt = o || {};
  const h = opt.h || 22;
  const size = opt.size || 11;
  const gap = opt.gap == null ? 4 : opt.gap;
  const blank = (k) => opt.hide === k;
  doc.save().rect(x, y, w, h).fillColor(blank("whole") ? "#FFFFFF" : C.CHALK)
    .fill().rect(x, y, w, h).lineWidth(1).strokeColor(C.CHALK).stroke().restore();
  if (!blank("whole")) cellText(doc, whole, x, y, w, h, size, C.WHITE);
  const aw = w * a / (a + b);
  [[x, aw, a, "a", ORANGE], [x + aw, w - aw, b, "b", C.BLUE]].forEach((p) => {
    const py = y + h + gap;
    doc.save().rect(p[0], py, p[1], h).fillColor(blank(p[3]) ? "#FFFFFF" : p[4])
      .fill().rect(p[0], py, p[1], h).lineWidth(1).strokeColor(C.CHALK).stroke()
      .restore();
    if (!blank(p[3])) cellText(doc, p[2], p[0], py, p[1], h, size, C.WHITE);
  });
  if (opt.labels) {
    L.txt(doc, opt.labels[0], x, y + 2 * h + gap + 2, aw, { size: 7, align: "center" });
    L.txt(doc, opt.labels[1], x + aw, y + 2 * h + gap + 2, w - aw,
      { size: 7, align: "center" });
  }
  return y + 2 * h + gap + (opt.labels ? 11 : 0);
}

function array(doc, x, y, rows, cols, o) {
  const opt = o || {};
  const d = opt.dot || 8;
  const g = opt.gap || 3;
  doc.save();
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      doc.circle(x + c * (d + g) + d / 2, y + r * (d + g) + d / 2, d / 2)
        .fillColor(opt.color || ORANGE).fill();
    }
  }
  doc.restore();
  return { w: cols * d + (cols - 1) * g, h: rows * d + (rows - 1) * g };
}

/** n rings with `per` dots in each; per = 0 leaves the rings empty to draw in. */
function groups(doc, x, y, n, per, o) {
  const opt = o || {};
  const rw = opt.w || 60;
  const rh = opt.h || 42;
  const gap = opt.gap || 10;
  const d = opt.dot || 7;
  for (let i = 0; i < n; i++) {
    const gx = x + i * (rw + gap);
    doc.save().ellipse(gx + rw / 2, y + rh / 2, rw / 2, rh / 2).lineWidth(1.2)
      .strokeColor(C.CHALK).stroke().restore();
    if (per > 0) {
      const cols = per > 4 ? 3 : 2;
      const rows = Math.ceil(per / cols);
      const sw = cols * d + (cols - 1) * 3;
      const sh = rows * d + (rows - 1) * 3;
      for (let k = 0; k < per; k++) {
        const r = Math.floor(k / cols), c = k % cols;
        doc.save().circle(gx + (rw - sw) / 2 + c * (d + 3) + d / 2,
          y + (rh - sh) / 2 + r * (d + 3) + d / 2, d / 2).fillColor(ORANGE).fill()
          .restore();
      }
    }
  }
  return x + n * (rw + gap) - gap;
}

/** A level balance. left/right are eq token lists. Returns y below the stand. */
function balance(doc, cx, y, w, left, right, o) {
  const opt = o || {};
  const size = opt.size || 12;
  const panW = w * 0.42;
  const panH = size * 1.9;
  [[cx - w / 2, left], [cx + w / 2 - panW, right]].forEach((p, side) => {
    L.rrect(doc, p[0], y, panW, panH, 3, PALE_BLUE, C.BLUE, 1);
    eq(doc, p[0], y + 2, p[1], { size: size, centreW: panW, h: panH - 4,
      boxW: size * 1.7, fill: opt.fills && opt.fills[side] });
  });
  const beamY = y + panH + 4;
  doc.save().rect(cx - w / 2, beamY, w, 4).fillColor(BEAM).fill();
  doc.moveTo(cx, beamY + 4).lineTo(cx - 14, beamY + 30).lineTo(cx + 14, beamY + 30)
    .fillColor(BEAM).fill();
  doc.rect(cx - 26, beamY + 30, 52, 4).fillColor(BEAM).fill().restore();
  return beamY + 36;
}

function equalBar(doc, x, y, w, total, n, part, o) {
  const opt = o || {};
  const h = opt.h || 20;
  const size = opt.size || 10.5;
  doc.save().rect(x, y, w, h).fillColor(C.CHALK).fill().restore();
  cellText(doc, total, x, y, w, h, size, C.WHITE);
  const pw = w / n;
  for (let i = 0; i < n; i++) {
    const px = x + i * pw;
    doc.save().rect(px, y + h + 3, pw, h).fillColor(part == null ? "#FFFFFF" : C.BLUE)
      .fill().rect(px, y + h + 3, pw, h).lineWidth(1).strokeColor(C.CHALK).stroke()
      .restore();
    if (part != null) cellText(doc, part, px, y + h + 3, pw, h, size, C.WHITE);
  }
  return y + 2 * h + 3;
}

function pairBars(doc, x, y, unit, rows, o) {
  const opt = o || {};
  const h = opt.h || 16;
  const size = opt.size || 9.5;
  rows.forEach((r, i) => {
    const ry = y + i * (h + 4);
    let cx = x;
    [[r[0], ORANGE], [r[1], C.BLUE]].forEach((p) => {
      const bw = unit * p[0];
      doc.save().rect(cx, ry, bw, h).fillColor(p[1]).fill()
        .rect(cx, ry, bw, h).lineWidth(0.8).strokeColor("#FFFFFF").stroke().restore();
      cellText(doc, p[0], cx, ry, bw, h, size, C.WHITE);
      cx += bw;
    });
  });
  return y + rows.length * (h + 4) - 4;
}

/** Boxes joined by arrows. values: numbers/strings, null = red blank, "" = empty. */
function chain(doc, x, y, values, ops, o) {
  const opt = o || {};
  const bw = opt.boxW || 34;
  const aw = opt.arrowW || 40;
  const h = opt.h || 22;
  const size = opt.size || 11;
  const left = opt.direction === "left";
  let cx = x;
  values.forEach((v, i) => {
    L.rrect(doc, cx, y, bw, h, 2, "#FFFFFF", v === null ? C.RED : C.CHALK,
      v === null ? 1.3 : 1);
    if (v !== null && v !== "") cellText(doc, v, cx, y, bw, h, size, C.CHALK);
    cx += bw;
    if (i < ops.length) {
      const ay = y + h / 2;
      const a0 = cx + 4, a1 = cx + aw - 4;
      doc.save().moveTo(a0, ay).lineTo(a1, ay).lineWidth(2)
        .strokeColor(ORANGE).stroke();
      if (left) doc.moveTo(a0, ay).lineTo(a0 + 6, ay - 4).lineTo(a0 + 6, ay + 4);
      else doc.moveTo(a1, ay).lineTo(a1 - 6, ay - 4).lineTo(a1 - 6, ay + 4);
      doc.fillColor(ORANGE).fill().restore();
      L.bold(doc, ops[i], cx, y - 11, aw, { size: 8.5,
        color: opt.opColor || C.RED, align: "center", nowrap: true });
      cx += aw;
    }
  });
  return cx;
}

function stepsStrip(doc, x, y, w, steps, o) {
  const opt = o || {};
  const h = opt.h || 18;
  const cell = w / steps.length;
  L.rrect(doc, x, y, w, h, 3, "#F1F4F3", C.RULE_SOFT, 0.8);
  steps.forEach((s, i) => {
    L.bold(doc, s, x + cell * i + 6, y + h / 2 - (opt.size || 8) * 0.66,
      cell - 12, { size: opt.size || 8, color: C.CHALK });
  });
  return y + h;
}

function answerRule(doc, x, y, w, label, o) {
  const opt = o || {};
  const lw = opt.labelW || 52;
  L.bold(doc, label, x, y, lw, { size: opt.size || 8.5, nowrap: true });
  L.rule(doc, x + lw, y + 10, w - lw, "#5A625F");
  return y + 16;
}

function drawBox(doc, x, y, w, h, label) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  if (label) L.ital(doc, label, x + 6, y + 4, w - 12, { size: 7, color: C.CHALK_SOFT });
  return y + h;
}

/** A blank empty number line with two end ticks, for students to jump on. */
function blankLine(doc, x, y, w) {
  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.2).strokeColor(C.CHALK).stroke()
    .moveTo(x, y - 4).lineTo(x, y + 4).moveTo(x + w, y - 4).lineTo(x + w, y + 4)
    .stroke().restore();
  return y + 6;
}

module.exports = {
  ORANGE, PALE_GREEN, PALE_BLUE, eq, eqWidth, ppwBar, array, groups, balance,
  equalBar, pairBars, chain, stepsStrip, answerRule, drawBox, blankLine,
};
