/**
 * Capacity visuals for the Week 9 CATCH worksheets (PDFKit).
 *
 * The paper twins of builds/_cap_vis.py: measuring jugs, the vessels students
 * choose units for, and the tenths bar for 0.5 L. Built on _catch_ws_lib.js
 * furniture so the sheets read as part of the deck.
 *
 * Every helper is absolutely positioned and returns the y below what it drew.
 */

const L = require("./_catch_ws_lib.js");

const { C } = L;

const WATER = "#BFE3F2";
const WATER_EDGE = "#4FA8C8";
const GLASS = "#5A625F";
const PALE_BLUE = "#E8F1F8";
const PALE_GREEN = "#EAF4E6";

const TOP_INSET = 12;
const BASE_INSET = 9;

function fmt(value, decimals) {
  return decimals ? value.toFixed(decimals) : String(Math.round(value));
}

/** Where `value` sits up the inside of a jug drawn at (y, h). */
function jugY(y, h, lo, hi, value) {
  const usable = h - TOP_INSET - BASE_INSET;
  return y + h - BASE_INSET - ((value - lo) / (hi - lo)) * usable;
}

/**
 * A measuring jug. o: { lo, hi, major, minor, level, unit, labelSize,
 * decimals, labels, handle, pointer, blankLabels }
 * Returns the y below the unit caption.
 */
function jug(doc, x, y, w, h, o) {
  const lo = o.lo == null ? 0 : o.lo;
  const hi = o.hi;
  const major = o.major;
  const labelSize = o.labelSize || 7.5;
  const steps = Math.round((hi - lo) / major);

  // Water first, so the glass outline draws over its top edge.
  if (o.level != null && o.level > lo) {
    const top = jugY(y, h, lo, hi, o.level);
    const base = y + h - BASE_INSET;
    doc.save().rect(x + 2.5, top, w - 5, base - top)
      .fillColor(WATER).strokeColor(WATER_EDGE).lineWidth(1).fillAndStroke()
      .restore();
  }

  doc.save().roundedRect(x, y, w, h, 6).lineWidth(1.6).strokeColor(GLASS)
    .stroke().restore();

  if (o.handle !== false) {
    doc.save().roundedRect(x + w - 3, y + h * 0.18, 15, h * 0.44, 5)
      .lineWidth(1.6).strokeColor(GLASS).stroke().restore();
  }

  if (o.minor && o.minor > 1) {
    doc.save().lineWidth(1).strokeColor(GLASS);
    for (let i = 0; i < steps; i++) {
      for (let j = 1; j < o.minor; j++) {
        const ty = jugY(y, h, lo, hi, lo + major * (i + j / o.minor));
        doc.moveTo(x + 2.5, ty).lineTo(x + 2.5 + w * 0.32, ty).stroke();
      }
    }
    doc.restore();
  }

  doc.save().lineWidth(1.6).strokeColor(GLASS);
  for (let i = 0; i <= steps; i++) {
    const ty = jugY(y, h, lo, hi, lo + i * major);
    doc.moveTo(x + 2.5, ty).lineTo(x + 2.5 + w * 0.52, ty).stroke();
  }
  doc.restore();

  if (o.labels !== false && !o.blankLabels) {
    for (let i = 0; i <= steps; i++) {
      const value = lo + i * major;
      const ty = jugY(y, h, lo, hi, value);
      L.bold(doc, fmt(value, o.decimals || 0), x - 42, ty - labelSize * 0.66, 38,
        { size: labelSize, align: "right", nowrap: true });
    }
  }

  if (o.pointer && o.level != null) {
    const ty = jugY(y, h, lo, hi, o.level);
    const px = x + w + (o.handle === false ? 4 : 16);
    doc.save().moveTo(px, ty).lineTo(px + 16, ty).lineWidth(1.6)
      .strokeColor(C.RED).stroke()
      .moveTo(px, ty).lineTo(px + 7, ty - 4).lineTo(px + 7, ty + 4).closePath()
      .fillColor(C.RED).fill().restore();
  }

  let below = y + h;
  if (o.unit) {
    L.bold(doc, o.unit, x - 20, below + 3, w + 40,
      { size: labelSize, color: C.BLUE, align: "center", nowrap: true });
    below += labelSize + 6;
  }
  return below;
}

/** A square brace to the RIGHT of a jug marking one space, with its value. */
function jugBrace(doc, x, y, w, h, lo, hi, a, b, text, o) {
  const opts = o || {};
  const col = opts.color || "#E8711C";
  const reach = opts.reach || 7;
  const bx = x + w + (opts.handle === false ? 10 : 22);
  const y1 = jugY(y, h, lo, hi, a);
  const y2 = jugY(y, h, lo, hi, b);
  doc.save().lineWidth(1.2).strokeColor(col)
    .moveTo(bx - reach, y1).lineTo(bx, y1)
    .lineTo(bx, y2).lineTo(bx - reach, y2).stroke().restore();
  if (text) {
    const ly = opts.labelPos === "top"
      ? Math.min(y1, y2) - 11
      : (y1 + y2) / 2 - 4;
    L.bold(doc, text, bx + 3, ly, 70,
      { size: opts.size || 7.5, color: col, nowrap: true });
  }
  return bx + 3;
}

/** Running-total labels beside the scale, for counting on. */
function jugCount(doc, x, y, w, h, lo, hi, values, o) {
  const opts = o || {};
  const px = x + w + (opts.offset == null ? 40 : opts.offset);
  values.forEach((value) => {
    const ty = jugY(y, h, lo, hi, value);
    L.bold(doc, fmt(value), px, ty - 4, 44,
      { size: opts.size || 7.5, color: opts.color || C.BLUE, nowrap: true });
  });
}

/** A blank answer rule beside a jug, for the reading. */
function jugAnswer(doc, x, y, w, h, label) {
  const ax = x + w + 22;
  L.bold(doc, label || "Reading:", ax, y + h / 2 - 12, 50,
    { size: 8.5, nowrap: true });
  L.rule(doc, ax, y + h / 2 + 6, 82, "#5A625F");
  return ax + 82;
}

// ---------------------------------------------------------------------------
// Everyday vessels
// ---------------------------------------------------------------------------

function bottle(doc, x, y, w, h, label, cap) {
  const neckW = w * 0.34;
  doc.save();
  doc.roundedRect(x + (w - neckW) / 2, y, neckW, h * 0.11, 2)
    .fillColor(C.BLUE).fill();
  doc.rect(x + (w - neckW * 0.78) / 2, y + h * 0.10, neckW * 0.78, h * 0.13)
    .fillColor(PALE_BLUE).strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.roundedRect(x, y + h * 0.20, w, h * 0.80, 5)
    .fillColor(PALE_BLUE).strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.restore();
  if (cap) {
    L.bold(doc, cap, x, y + h * 0.48, w, { size: 9, align: "center" });
  }
  if (label) {
    L.bold(doc, label, x - 18, y + h + 3, w + 36,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
  }
  return y + h + 14;
}

function carton(doc, x, y, w, h, label, cap) {
  doc.save();
  doc.moveTo(x + w * 0.12, y + h * 0.18).lineTo(x + w * 0.28, y)
    .lineTo(x + w * 0.72, y).lineTo(x + w * 0.88, y + h * 0.18).closePath()
    .fillColor("#E8EEF2").strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.rect(x, y + h * 0.17, w, h * 0.83)
    .fillColor("#E8EEF2").strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.restore();
  if (cap) {
    L.bold(doc, cap, x, y + h * 0.48, w, { size: 9, align: "center" });
  }
  if (label) {
    L.bold(doc, label, x - 18, y + h + 3, w + 36,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
  }
  return y + h + 14;
}

function bucket(doc, x, y, w, h, label, cap) {
  doc.save();
  doc.moveTo(x, y).lineTo(x + w, y).lineTo(x + w * 0.78, y + h)
    .lineTo(x + w * 0.22, y + h).closePath()
    .fillColor("#D8E4EA").strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.restore();
  if (cap) {
    L.bold(doc, cap, x, y + h * 0.38, w, { size: 9, align: "center" });
  }
  if (label) {
    L.bold(doc, label, x - 18, y + h + 3, w + 36,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
  }
  return y + h + 14;
}

function spoon(doc, cx, cy, w, label) {
  doc.save();
  doc.ellipse(cx - w * 0.16, cy, w * 0.20, w * 0.14)
    .fillColor("#C9D2D8").strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.roundedRect(cx + w * 0.02, cy - w * 0.035, w * 0.40, w * 0.07, 2)
    .fillColor("#C9D2D8").strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.restore();
  if (label) {
    L.bold(doc, label, cx - w * 0.55, cy + w * 0.20, w * 1.10,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
  }
  return cy + w * 0.20 + 12;
}

function cup(doc, x, y, w, h, label, cap) {
  doc.save();
  doc.moveTo(x, y).lineTo(x + w, y).lineTo(x + w * 0.74, y + h)
    .lineTo(x + w * 0.26, y + h).closePath()
    .fillColor("#E8EEF2").strokeColor(GLASS).lineWidth(1).fillAndStroke();
  doc.restore();
  if (cap) {
    L.bold(doc, cap, x, y + h * 0.30, w, { size: 8, align: "center" });
  }
  if (label) {
    L.bold(doc, label, x - 18, y + h + 3, w + 36,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
  }
  return y + h + 14;
}

// ---------------------------------------------------------------------------
// Tenths bar and mixed-unit rows
// ---------------------------------------------------------------------------

/** One litre cut into ten strips of 100 mL, with `shaded` of them filled. */
function tenthsBar(doc, x, y, w, h, shaded, label) {
  const part = w / 10;
  doc.save();
  for (let i = 0; i < 10; i++) {
    doc.rect(x + i * part, y, part, h)
      .fillColor(i < shaded ? WATER : "#FFFFFF")
      .strokeColor(WATER_EDGE).lineWidth(0.9).fillAndStroke();
  }
  doc.restore();
  if (label) {
    L.bold(doc, label, x, y + h + 3, w,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
    return y + h + 14;
  }
  return y + h;
}

/** `1 L 500 mL  =  1.5 L` as one row. Blank halves get a rule. */
function equalsRow(doc, x, y, w, left, right, o) {
  const opts = o || {};
  const size = opts.size || 12;
  const gap = 26;
  const half = (w - gap) / 2;
  if (left) {
    L.bold(doc, left, x, y, half, { size: size, align: "right" });
  } else {
    L.rule(doc, x + half - 96, y + size + 3, 92, "#5A625F");
  }
  L.bold(doc, "=", x + half, y, gap,
    { size: size, color: "#E8711C", align: "center" });
  if (right) {
    L.bold(doc, right, x + half + gap, y, half, { size: size });
  } else {
    L.rule(doc, x + half + gap + 4, y + size + 3, 92, "#5A625F");
  }
  return y + size + 12;
}

/** Least to most, laid out left to right. Empty items become blank boxes. */
function orderRow(doc, x, y, w, items, o) {
  const opts = o || {};
  const h = opts.h || 30;
  const gap = opts.gap || 22;
  const n = items.length;
  const cardW = (w - gap * (n - 1)) / n;
  items.forEach((item, i) => {
    const cx = x + i * (cardW + gap);
    L.rrect(doc, cx, y, cardW, h, 4, item ? PALE_BLUE : "#FFFFFF",
      item ? C.BLUE : C.RULE, 1.1);
    if (item) {
      L.bold(doc, item, cx + 4, y + h / 2 - (opts.size || 9) * 0.66, cardW - 8,
        { size: opts.size || 9, align: "center" });
    }
    if (i < n - 1) {
      L.bold(doc, "<", cx + cardW, y + h / 2 - 7, gap,
        { size: 13, color: "#E8711C", align: "center", nowrap: true });
    }
  });
  if (opts.axis !== false) {
    L.txt(doc, opts.low || "least", x, y + h + 3, w / 2,
      { size: 7.5, color: C.CHALK_MID });
    L.txt(doc, opts.high || "most", x + w / 2, y + h + 3, w / 2,
      { size: 7.5, color: C.CHALK_MID, align: "right" });
    return y + h + 14;
  }
  return y + h;
}

/** Two labelled sorting boxes - millilitres on the left, litres on the right. */
function sortBoxes(doc, x, y, w, h, leftTitle, leftLines, rightTitle,
  rightLines, o) {
  const opts = o || {};
  const gap = opts.gap || 16;
  const boxW = (w - gap) / 2;
  [[leftTitle, leftLines, PALE_BLUE, C.BLUE],
    [rightTitle, rightLines, PALE_GREEN, C.ANSWER]].forEach((b, i) => {
    const bx = x + i * (boxW + gap);
    L.rrect(doc, bx, y, boxW, h, 4, b[2], b[3], 1.2);
    L.rrect(doc, bx + 5, y + 5, boxW - 10, 16, 3, b[3], b[3], 1);
    L.bold(doc, b[0], bx + 5, y + 9, boxW - 10,
      { size: 8.5, color: C.WHITE, align: "center" });
    let ly = y + 26;
    (b[1] || []).forEach((line) => {
      L.txt(doc, line, bx + 8, ly, boxW - 16, { size: 8 });
      ly += 12;
    });
  });
  return y + h;
}

/** A First / Next / Then strip, matching the You Do slide's step line. */
function stepsStrip(doc, x, y, w, steps, o) {
  const opts = o || {};
  const size = opts.size || 8.5;
  const gap = 6;
  const cellW = (w - gap * (steps.length - 1)) / steps.length;
  let textH = 0;
  steps.forEach((s) => {
    textH = Math.max(textH, L.measure(doc, s, cellW - 12,
      { size: size, font: "Sans-Bold" }));
  });
  const h = Math.max(opts.h || 17, textH + 7);
  steps.forEach((s, i) => {
    const cx = x + i * (cellW + gap);
    L.rrect(doc, cx, y, cellW, h, 3, C.PANEL, C.RULE, 0.9);
    L.bold(doc, s, cx + 6, y + (h - textH) / 2, cellW - 12,
      { size: size, color: C.CHALK });
  });
  return y + h;
}

module.exports = {
  WATER, WATER_EDGE, GLASS, PALE_BLUE, PALE_GREEN,
  jugY, jug, jugBrace, jugCount, jugAnswer,
  bottle, carton, bucket, spoon, cup,
  tenthsBar, equalsRow, orderRow, sortBoxes, stepsStrip,
};
