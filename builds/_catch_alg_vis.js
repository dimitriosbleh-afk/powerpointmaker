/**
 * Written-algorithm visuals for CATCH worksheets (PDFKit).
 *
 * Mirrors builds/_w6as_vis.py on the slides, so the set-out a student copies
 * from the board is the same set-out printed on the sheet:
 *
 *   - place value headers over a rename strip, the two numbers, rule, answer row
 *   - any piece can be printed blank (dashed rename boxes, empty answer boxes)
 *   - base ten blocks, part-part-whole bars and a rounding number line
 *
 * Builds on the shared furniture in _catch_ws_lib.js.
 */

const L = require("./_catch_ws_lib.js");

const C = L.C;
const ORANGE = "#E8721B";
const CHIP = "#DCE6EF";

const ALG = { colW: 34, headH: 15, gapH: 17, rowH: 28, size: 17 };

function algHeight(o) {
  const m = Object.assign({}, ALG, o || {});
  return m.headH + m.gapH + 2 * m.rowH + 3 + m.rowH;
}

function algWidth(heads, o) {
  const m = Object.assign({}, ALG, o || {});
  return (heads ? heads.length : 3) * m.colW;
}

/**
 * A vertical algorithm set-out.
 * o: heads, top, bottom, op, above {i: "1"}, aboveBlank, strikes [i],
 *    answer [..] (omit for a blank answer row), answerBox,
 *    colW / headH / gapH / rowH / size
 * Returns the y below the answer row.
 */
function algFrame(doc, x, y, o) {
  const m = Object.assign({}, ALG, o);
  const heads = m.heads || ["H", "T", "O"];
  const n = heads.length;
  const w = n * m.colW;

  const digit = (s, cx, cy, h, size, color) => {
    L.bold(doc, String(s), cx, cy + h / 2 - size * 0.60, m.colW,
      { size: size, color: color || C.CHALK, align: "center", nowrap: true });
  };

  heads.forEach((h, i) => {
    doc.save().rect(x + i * m.colW, y, m.colW, m.headH).fillColor(C.BLUE)
      .strokeColor(C.WHITE).lineWidth(0.8).fillAndStroke().restore();
    L.bold(doc, h, x + i * m.colW, y + m.headH / 2 - 4.2, m.colW,
      { size: 8, color: C.WHITE, align: "center", nowrap: true });
  });

  const stripY = y + m.headH;
  if (m.aboveBlank) {
    for (let i = 0; i < n; i++) {
      doc.save().roundedRect(x + i * m.colW + 7, stripY + 2, m.colW - 14,
        m.gapH - 5, 2).dash(2, { space: 2 }).lineWidth(0.8)
        .strokeColor(C.RULE).stroke().undash().restore();
    }
  }
  Object.keys(m.above || {}).forEach((i) => {
    digit(m.above[i], x + Number(i) * m.colW, stripY, m.gapH, 10, C.RED);
  });

  const topY = stripY + m.gapH;
  const botY = topY + m.rowH;
  const cellBox = (cy, i) => {
    doc.save().roundedRect(x + i * m.colW + 4, cy + 2, m.colW - 8, m.rowH - 6, 2)
      .lineWidth(0.8).strokeColor(C.RULE_SOFT).stroke().restore();
  };
  [[m.top || [], topY], [m.bottom || [], botY]].forEach((row) => {
    row[0].forEach((d, i) => {
      if (d !== "") digit(d, x + i * m.colW, row[1], m.rowH, m.size);
      else if (m.rowBox) cellBox(row[1], i);
    });
  });
  (m.strikes || []).forEach((i) => {
    doc.save().moveTo(x + i * m.colW + 8, topY + m.rowH - 7)
      .lineTo(x + (i + 1) * m.colW - 8, topY + 7)
      .lineWidth(1.3).strokeColor(C.RED).stroke().restore();
  });
  L.bold(doc, m.op || "+", x - 18, botY + m.rowH / 2 - m.size * 0.60, 15,
    { size: m.size, align: "center", nowrap: true });

  const ruleY = botY + m.rowH + 3;
  doc.save().moveTo(x - 18, ruleY).lineTo(x + w, ruleY)
    .lineWidth(1.5).strokeColor(C.CHALK).stroke().restore();

  const ansY = ruleY + 3;
  if (m.answer) {
    m.answer.forEach((d, i) => {
      if (d !== "") digit(d, x + i * m.colW, ansY, m.rowH, m.size, C.ANSWER);
    });
  } else if (m.answerBox !== false) {
    for (let i = 0; i < n; i++) {
      doc.save().roundedRect(x + i * m.colW + 4, ansY + 2, m.colW - 8,
        m.rowH - 6, 2).lineWidth(0.8).strokeColor(C.RULE_SOFT).stroke().restore();
    }
  }
  return ansY + m.rowH;
}

// -- base ten blocks --------------------------------------------------------

function mabOnes(doc, x, y, count, opts) {
  const o = opts || {};
  const cell = o.cell || 9;
  const gap = o.gap == null ? 1.6 : o.gap;
  const per = o.perRow || 20;
  for (let i = 0; i < count; i++) {
    const cx = x + (i % per) * (cell + gap);
    const cy = y + Math.floor(i / per) * (cell + gap);
    doc.save().rect(cx, cy, cell, cell).fillColor(o.fill || ORANGE)
      .strokeColor(C.WHITE).lineWidth(0.7).fillAndStroke().restore();
  }
  return Math.min(count, per) * (cell + gap) - gap;
}

function mabRod(doc, x, y, opts) {
  const o = opts || {};
  const cell = o.cell || 9;
  for (let i = 0; i < 10; i++) {
    doc.save().rect(x + i * cell, y, cell, cell).fillColor(o.fill || C.BLUE)
      .strokeColor(C.WHITE).lineWidth(0.7).fillAndStroke().restore();
  }
  doc.save().rect(x, y, cell * 10, cell).lineWidth(1.1).strokeColor(C.CHALK)
    .stroke().restore();
  return cell * 10;
}

/** A ring around a group of blocks, with an optional caption underneath. */
function blockRing(doc, x, y, w, h, text) {
  doc.save().roundedRect(x - 2, y - 2, w + 4, h + 4, 3).lineWidth(1.2)
    .strokeColor(C.RED).stroke().restore();
  if (text) {
    L.bold(doc, text, x - 25, y + h + 5, w + 50,
      { size: 7.5, color: C.RED, align: "center", nowrap: true });
    return h + 17;
  }
  return h + 4;
}

/** A right arrow with a caption above it. */
function renameArrow(doc, x, y, w, text) {
  const cy = y + 4.5;
  doc.save().moveTo(x, cy).lineTo(x + w - 7, cy).lineWidth(1.6)
    .strokeColor(C.RED).stroke();
  doc.moveTo(x + w, cy).lineTo(x + w - 7, cy - 4.5).lineTo(x + w - 7, cy + 4.5)
    .fillColor(C.RED).fill().restore();
  if (text) {
    L.bold(doc, text, x - 12, y - 11, w + 24,
      { size: 7.5, color: C.RED, align: "center", nowrap: true });
  }
}

// -- part-part-whole bar model ---------------------------------------------

/** Whole bar above, two proportional parts below. Returns the y below. */
function barModel(doc, x, y, w, whole, a, b, opts) {
  const o = opts || {};
  const h = o.h || 20;
  const gap = o.gap == null ? 5 : o.gap;
  const size = o.size || 11;
  const total = Number(a) + Number(b);
  const aw = total ? w * (Number(a) / total) : w / 2;

  doc.save().rect(x, y, w, h).fillColor(C.CHALK).strokeColor(C.CHALK)
    .lineWidth(1).fillAndStroke().restore();
  L.bold(doc, String(whole), x, y + h / 2 - size * 0.6, w,
    { size: size, color: C.WHITE, align: "center", nowrap: true });

  const parts = [[x, aw, o.aText == null ? a : o.aText, ORANGE],
    [x + aw, w - aw, o.bText == null ? b : o.bText, C.BLUE]];
  parts.forEach((p) => {
    doc.save().rect(p[0], y + h + gap, p[1], h).fillColor(p[3])
      .strokeColor(C.CHALK).lineWidth(1).fillAndStroke().restore();
    L.bold(doc, String(p[2]), p[0], y + h + gap + h / 2 - size * 0.6, p[1],
      { size: size, color: C.WHITE, align: "center", nowrap: true });
  });

  let below = y + 2 * h + gap;
  if (o.aLabel || o.bLabel) {
    if (o.aLabel) {
      L.bold(doc, o.aLabel, x, below + 3, aw,
        { size: 7.5, color: C.CHALK_MID, align: "center", nowrap: true });
    }
    if (o.bLabel) {
      L.bold(doc, o.bLabel, x + aw, below + 3, w - aw,
        { size: 7.5, color: C.CHALK_MID, align: "center", nowrap: true });
    }
    below += 12;
  }
  return below;
}

// -- rounding number line ---------------------------------------------------

/**
 * A short line from low to high with a halfway tick.
 * o.value marks a point; o.blankValue draws it hollow for the student to label.
 */
function roundLine(doc, x, y, w, low, high, opts) {
  const o = opts || {};
  const span = Number(high) - Number(low);
  const mid = (Number(low) + Number(high)) / 2;
  const at = (v) => x + w * (Number(v) - Number(low)) / span;

  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.3)
    .strokeColor(C.CHALK).stroke();
  [[low, true], [mid, false], [high, true]].forEach((t) => {
    doc.moveTo(at(t[0]), y - 5).lineTo(at(t[0]), y + 5)
      .lineWidth(t[1] ? 1.3 : 0.8).strokeColor(C.CHALK).stroke();
  });
  doc.restore();
  [[low, true], [mid, false], [high, true]].forEach((t) => {
    L.bold(doc, String(t[0]), at(t[0]) - 22, y + 8, 44,
      { size: t[1] ? 8.5 : 7.5, color: t[1] ? C.CHALK : C.CHALK_SOFT,
        align: "center", nowrap: true });
  });

  if (o.value != null) {
    const vx = at(o.value);
    doc.save().circle(vx, y, 3.2);
    if (o.blankValue) doc.lineWidth(1.1).strokeColor(C.RED).stroke();
    else doc.fillColor(C.RED).fill();
    doc.restore();
    L.bold(doc, String(o.value), vx - 22, y - 20, 44,
      { size: 9, color: C.RED, align: "center", nowrap: true });
  }
  return y + 22;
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

module.exports = {
  ORANGE, CHIP, ALG, algFrame, algHeight, algWidth,
  mabOnes, mabRod, blockRing, renameArrow, barModel, roundLine, stepsStrip,
};
