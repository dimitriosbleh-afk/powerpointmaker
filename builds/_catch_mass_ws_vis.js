/**
 * Mass / measurement visuals for the Week 8 CATCH worksheets (PDFKit).
 *
 * The paper twins of builds/_mass_vis.py, so a sheet shows the same scale
 * strips, dials, balances and benchmark tiles the students just saw on the
 * board. Every helper is absolutely positioned and returns the y below what it
 * drew, so a page can be laid out top-down and guarded against overflow.
 *
 * Shared furniture (header band, tier badge, panels, callout) lives in
 * _catch_ws_lib.js; this file is the unit-specific drawing only.
 */

const L = require("./_catch_ws_lib.js");

const { C, DEG } = L;

const STEEL = "#6B747C";
const PAN = "#B8C0C6";
const KRAFT = "#D9B37A";
const PALE_BLUE = "#E8F1F8";
const PALE_GREEN = "#EAF4E6";
const PALE_RED = "#FBE9E6";

// ---------------------------------------------------------------------------
// Straight labelled scale
// ---------------------------------------------------------------------------

function fmt(value, decimals) {
  return decimals ? value.toFixed(decimals) : String(Math.round(value));
}

/**
 * A horizontal scale: axis at y, ticks above it, labels below it.
 * o: { lo, hi, major, minor, unit, pointer, pointerLabel, decimals, labelSize,
 *      tickUp, minorUp, blankLabels }
 * Returns the y below the labels.
 */
function scaleStrip(doc, x, y, w, o) {
  const lo = o.lo == null ? 0 : o.lo;
  const hi = o.hi;
  const major = o.major;
  const dec = o.decimals || 0;
  const labelSize = o.labelSize || 8;
  const tickUp = o.tickUp || 11;
  const minorUp = o.minorUp || 6;
  const span = hi - lo;
  const vx = (v) => x + ((v - lo) / span) * w;
  const steps = Math.round(span / major);

  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.6)
    .strokeColor(C.CHALK).stroke().restore();

  if (o.minor && o.minor > 1) {
    doc.save().lineWidth(0.9).strokeColor(C.CHALK_MID);
    for (let i = 0; i < steps; i++) {
      for (let j = 1; j < o.minor; j++) {
        const tx = vx(lo + major * (i + j / o.minor));
        doc.moveTo(tx, y - minorUp).lineTo(tx, y).stroke();
      }
    }
    doc.restore();
  }

  doc.save().lineWidth(1.6).strokeColor(C.CHALK);
  for (let i = 0; i <= steps; i++) {
    const tx = vx(lo + i * major);
    doc.moveTo(tx, y - tickUp).lineTo(tx, y).stroke();
  }
  doc.restore();

  const labelW = Math.min(48, (w / steps) * 1.5);
  for (let i = 0; i <= steps; i++) {
    const value = lo + i * major;
    const tx = vx(value);
    const label = o.blankLabels ? "" : fmt(value, dec);
    if (label) {
      L.bold(doc, label, tx - labelW / 2, y + 3, labelW,
        { size: labelSize, align: "center", nowrap: true });
    }
  }

  if (o.unit) {
    L.bold(doc, o.unit, x - 26, y - 12, 22,
      { size: labelSize + 2, color: C.BLUE, align: "right", nowrap: true });
  }

  if (o.pointer != null) {
    pointerArrow(doc, vx(o.pointer), y, o.pointerLabel, o.pointerColor);
  }
  return y + 3 + labelSize + 4;
}

/** The red down-arrow that marks a reading. Tip sits on the axis. */
function pointerArrow(doc, px, y, label, color) {
  const col = color || C.RED;
  doc.save()
    .moveTo(px, y - 1).lineTo(px - 5, y - 11).lineTo(px - 2.2, y - 11)
    .lineTo(px - 2.2, y - 26).lineTo(px + 2.2, y - 26).lineTo(px + 2.2, y - 11)
    .lineTo(px + 5, y - 11).closePath()
    .fillColor(col).fill().restore();
  if (label) {
    L.bold(doc, label, px - 34, y - 40, 68,
      { size: 8.5, color: col, align: "center", nowrap: true });
  }
}

function stripX(x, w, lo, hi, value) {
  return x + ((value - lo) / (hi - lo)) * w;
}

/** A square brace under the strip marking one gap, with its value. */
function gapBrace(doc, x, y, w, lo, hi, a, b, text, o) {
  const opts = o || {};
  const col = opts.color || "#E8711C";
  const depth = opts.depth || 9;
  const x1 = stripX(x, w, lo, hi, a);
  const x2 = stripX(x, w, lo, hi, b);
  doc.save().lineWidth(1.1).strokeColor(col)
    .moveTo(x1, y).lineTo(x1, y + depth)
    .lineTo(x2, y + depth).lineTo(x2, y).stroke().restore();
  if (text) {
    L.bold(doc, text, x1 - 24, y + depth + 2, x2 - x1 + 48,
      { size: opts.size || 7.5, color: col, align: "center", nowrap: true });
    return y + depth + (opts.size || 7.5) + 5;
  }
  return y + depth;
}

/** Skip-counting hops above a strip. Returns the y above the highest label. */
function hops(doc, x, y, w, lo, hi, step, o) {
  const opts = o || {};
  const from = opts.from == null ? lo : opts.from;
  const to = opts.to == null ? hi : opts.to;
  const count = Math.round((to - from) / step);
  const col = opts.color || C.BLUE;
  for (let i = 0; i < count; i++) {
    const x1 = stripX(x, w, lo, hi, from + i * step);
    const x2 = stripX(x, w, lo, hi, from + (i + 1) * step);
    doc.save().lineWidth(1.2).strokeColor(col)
      .moveTo(x1 + 1.5, y - 14).lineTo(x2 - 4, y - 14).stroke()
      .moveTo(x2 - 1.5, y - 14).lineTo(x2 - 5.5, y - 16.6)
      .lineTo(x2 - 5.5, y - 11.4).closePath().fillColor(col).fill().restore();
    if (opts.label !== false) {
      L.bold(doc, fmt(from + (i + 1) * step, opts.decimals || 0),
        x1 - 10, y - 27, x2 - x1 + 20,
        { size: 7, color: col, align: "center", nowrap: true });
    }
  }
  return y - 30;
}

// ---------------------------------------------------------------------------
// Round dial
// ---------------------------------------------------------------------------

function dialPoint(cx, cy, r, deg) {
  const a = (deg - 90) * DEG;
  return [cx + r * Math.cos(a), cy + r * Math.sin(a)];
}

/**
 * Kitchen-scale dial: lo at the lower left, sweeping clockwise to hi.
 * o: { lo, hi, major, minor, value, unit, labelSize, decimals, blankLabels }
 */
function dial(doc, cx, cy, r, o) {
  const lo = o.lo == null ? 0 : o.lo;
  const hi = o.hi;
  const major = o.major;
  const start = o.start == null ? 210 : o.start;
  const sweep = o.sweep == null ? 300 : o.sweep;
  const steps = Math.round((hi - lo) / major);
  const labelSize = o.labelSize || 8;

  doc.save().circle(cx, cy, r).lineWidth(1.6).strokeColor(C.CHALK)
    .fillColor(C.WHITE).fillAndStroke().restore();

  if (o.minor && o.minor > 1) {
    doc.save().lineWidth(0.8).strokeColor(C.CHALK_MID);
    for (let i = 0; i < steps; i++) {
      for (let j = 1; j < o.minor; j++) {
        const deg = start + (sweep * (i + j / o.minor)) / steps;
        const p1 = dialPoint(cx, cy, r * 0.89, deg);
        const p2 = dialPoint(cx, cy, r * 0.96, deg);
        doc.moveTo(p1[0], p1[1]).lineTo(p2[0], p2[1]).stroke();
      }
    }
    doc.restore();
  }

  doc.save().lineWidth(1.5).strokeColor(C.CHALK);
  for (let i = 0; i <= steps; i++) {
    const deg = start + (sweep * i) / steps;
    const p1 = dialPoint(cx, cy, r * 0.82, deg);
    const p2 = dialPoint(cx, cy, r * 0.96, deg);
    doc.moveTo(p1[0], p1[1]).lineTo(p2[0], p2[1]).stroke();
  }
  doc.restore();

  if (!o.blankLabels) {
    for (let i = 0; i <= steps; i++) {
      const deg = start + (sweep * i) / steps;
      const p = dialPoint(cx, cy, r * 0.62, deg);
      const lw = labelSize * 3.4;
      L.bold(doc, fmt(lo + i * major, o.decimals || 0), p[0] - lw / 2,
        p[1] - labelSize * 0.62, lw,
        { size: labelSize, align: "center", nowrap: true });
    }
  }

  if (o.unit) {
    L.bold(doc, o.unit, cx - 34, cy + r * 0.26, 68,
      { size: labelSize, color: C.BLUE, align: "center", nowrap: true });
  }

  if (o.value != null) {
    const deg = start + (sweep * (o.value - lo)) / (hi - lo);
    const p = dialPoint(cx, cy, r * 0.5, deg);
    doc.save().moveTo(cx, cy).lineTo(p[0], p[1]).lineWidth(2.4)
      .strokeColor(C.RED).stroke()
      .circle(cx, cy, 3).fillColor(C.RED).fill().restore();
  }
  return cy + r;
}

// ---------------------------------------------------------------------------
// Beam balance
// ---------------------------------------------------------------------------

/**
 * A beam balance. tilt: "left" | "right" | "level" (the side that is DOWN).
 * o: { w, tilt, left, right, colH, labelSize, blankLabels }
 * Returns the y below the base.
 */
function balance(doc, cx, y, o) {
  const opts = o || {};
  const w = opts.w || 150;
  const tilt = opts.tilt || "level";
  const colH = opts.colH || 40;
  const angle = opts.angle == null ? 11 : opts.angle;
  const deg = { left: -angle, right: angle, level: 0 }[tilt];
  const rad = deg * DEG;
  const px = cx;
  const py = y + 22;
  const arm = w / 2;

  // beam
  const bx1 = px - arm * Math.cos(rad);
  const by1 = py - arm * Math.sin(rad);
  const bx2 = px + arm * Math.cos(rad);
  const by2 = py + arm * Math.sin(rad);
  doc.save().moveTo(bx1, by1).lineTo(bx2, by2).lineWidth(5)
    .strokeColor(STEEL).lineCap("round").stroke().restore();

  // column + base
  doc.save().rect(px - 4, py, 8, colH).fillColor(STEEL).fill();
  doc.moveTo(px - 30, py + colH + 9).lineTo(px + 30, py + colH + 9)
    .lineTo(px + 22, py + colH).lineTo(px - 22, py + colH).closePath()
    .fillColor(STEEL).fill().restore();

  const panW = opts.panW || 52;
  [[-1, opts.left], [1, opts.right]].forEach((pair) => {
    const side = pair[0];
    const label = pair[1];
    const ex = px + side * arm * Math.cos(rad);
    const ey = py + side * arm * Math.sin(rad);
    doc.save().moveTo(ex, ey).lineTo(ex, ey + 13).lineWidth(1).strokeColor(STEEL)
      .stroke();
    doc.moveTo(ex - panW / 2, ey + 13).lineTo(ex + panW / 2, ey + 13)
      .lineTo(ex + panW / 2 - 7, ey + 21).lineTo(ex - panW / 2 + 7, ey + 21)
      .closePath().fillColor(PAN).strokeColor(STEEL).lineWidth(0.9)
      .fillAndStroke().restore();
    if (label) {
      const fill = side < 0 ? "#E8711C" : C.BLUE;
      L.rrect(doc, ex - panW / 2 + 3, ey - 5, panW - 6, 17, 3, fill, fill, 1);
      L.bold(doc, label, ex - panW / 2 + 3, ey - 0.5, panW - 6,
        { size: opts.labelSize || 8, color: C.WHITE, align: "center",
          nowrap: true });
    }
  });
  return py + colH + 11;
}

// ---------------------------------------------------------------------------
// Informal units
// ---------------------------------------------------------------------------

/** A block of unit cubes, wrapped every perRow. Returns the y below. */
function cubes(doc, x, y, count, o) {
  const opts = o || {};
  const cell = opts.cell || 14;
  const gap = opts.gap == null ? 2.5 : opts.gap;
  const perRow = opts.perRow || 10;
  const fill = opts.fill || "#E8711C";
  doc.save();
  for (let i = 0; i < count; i++) {
    const col = i % perRow;
    const row = Math.floor(i / perRow);
    doc.rect(x + col * (cell + gap), y + row * (cell + gap), cell, cell)
      .fillColor(fill).strokeColor(C.WHITE).lineWidth(1).fillAndStroke();
  }
  doc.restore();
  const rows = Math.ceil(count / perRow);
  return y + rows * (cell + gap) - gap;
}

function cubesWidth(count, o) {
  const opts = o || {};
  const cell = opts.cell || 14;
  const gap = opts.gap == null ? 2.5 : opts.gap;
  const perRow = opts.perRow || 10;
  return Math.min(count, perRow) * (cell + gap) - gap;
}

/** One recognisable paperclip: two nested open loops. */
function paperclip(doc, x, y, w, h, color) {
  const col = color || C.BLUE;
  doc.save().lineWidth(1.3).strokeColor(col);
  doc.roundedRect(x, y, w, h, h / 2).stroke();
  doc.roundedRect(x + 3, y + 3, w - 6, h - 6, (h - 6) / 2).stroke();
  doc.restore();
  return y + h;
}

/** A row of paperclip-sized units, for "smaller unit, bigger number". */
function clips(doc, x, y, count, o) {
  const opts = o || {};
  const w = opts.w || 8;
  const h = opts.h || 7;
  const gap = opts.gap == null ? 2 : opts.gap;
  const perRow = opts.perRow || count;
  doc.save();
  for (let i = 0; i < count; i++) {
    const col = i % perRow;
    const row = Math.floor(i / perRow);
    doc.rect(x + col * (w + gap), y + row * (h + gap), w, h)
      .fillColor(opts.fill || C.BLUE).strokeColor(C.WHITE).lineWidth(0.7)
      .fillAndStroke();
  }
  doc.restore();
  const rows = Math.ceil(count / perRow);
  return y + rows * (h + gap) - gap;
}

// ---------------------------------------------------------------------------
// Everyday objects
// ---------------------------------------------------------------------------

/** A supermarket packet with the mass printed on the front. */
function packet(doc, x, y, w, h, name, mass, o) {
  const opts = o || {};
  L.rrect(doc, x, y, w, h, 5, KRAFT, C.CHALK, 1.1);
  L.bold(doc, name, x + 4, y + 6, w - 8,
    { size: opts.nameSize || 8, align: "center" });
  if (mass) {
    const tagH = 15;
    L.rrect(doc, x + w * 0.14, y + h - tagH - 6, w * 0.72, tagH, 3, C.BLUE,
      C.BLUE, 1);
    L.bold(doc, mass, x + w * 0.14, y + h - tagH - 2, w * 0.72,
      { size: opts.massSize || 9, color: C.WHITE, align: "center",
        nowrap: true });
  } else {
    L.rrect(doc, x + w * 0.14, y + h - 21, w * 0.72, 15, 3, C.WHITE, C.RULE, 1);
  }
  return y + h;
}

/** A plain labelled card standing in for a classroom object. */
function objectCard(doc, x, y, w, h, label, o) {
  const opts = o || {};
  L.rrect(doc, x, y, w, h, 4, opts.fill || PALE_BLUE, opts.line || C.BLUE, 1.1);
  const size = opts.size || 9;
  if (opts.sub) {
    L.bold(doc, label, x + 4, y + 5, w - 8, { size: size, align: "center" });
    L.txt(doc, opts.sub, x + 4, y + h - 13, w - 8,
      { size: size - 1.5, color: C.CHALK_MID, align: "center" });
  } else {
    L.bold(doc, label, x + 4, y + h / 2 - size * 0.66, w - 8,
      { size: size, align: "center" });
  }
  return y + h;
}

/** The "I already know this one" reference mass. */
function benchmarkTile(doc, x, y, w, h, title, mass, note) {
  L.rrect(doc, x, y, w, h, 4, PALE_GREEN, C.ANSWER, 1.2);
  L.bold(doc, title, x + 4, y + 5, w - 8,
    { size: 7.5, color: C.ANSWER, align: "center" });
  L.bold(doc, mass, x + 4, y + 16, w - 8, { size: 15, align: "center" });
  if (note) {
    L.txt(doc, note, x + 4, y + h - 12, w - 8,
      { size: 7, color: C.CHALK_MID, align: "center" });
  }
  return y + h;
}

// ---------------------------------------------------------------------------
// Ordering and comparing
// ---------------------------------------------------------------------------

/** Lightest to heaviest, laid out left to right. `items` may hold "" blanks. */
function orderRow(doc, x, y, w, items, o) {
  const opts = o || {};
  const h = opts.h || 30;
  const gap = opts.gap || 22;
  const n = items.length;
  const cardW = (w - gap * (n - 1)) / n;
  items.forEach((item, i) => {
    const cx = x + i * (cardW + gap);
    if (item) {
      objectCard(doc, cx, y, cardW, h, item, { size: opts.size || 9 });
    } else {
      L.rrect(doc, cx, y, cardW, h, 4, C.WHITE, C.RULE, 1);
    }
    if (i < n - 1) {
      L.bold(doc, "<", cx + cardW, y + h / 2 - 7, gap,
        { size: 13, color: "#E8711C", align: "center", nowrap: true });
    }
  });
  // Inside a worked-example panel there is no room for the caption, and the
  // order is already spelled out in the text beside it.
  if (opts.axis === false) return y + h;
  L.txt(doc, "lightest", x, y + h + 3, w / 2,
    { size: 7.5, color: C.CHALK_MID });
  L.txt(doc, "heaviest", x + w / 2, y + h + 3, w / 2,
    { size: 7.5, color: C.CHALK_MID, align: "right" });
  return y + h + 14;
}

/**
 * A lighter-to-heavier line with marks along it.
 * marks: [[fraction, label, color], ...]. Labels print below the line.
 */
function compareLine(doc, x, y, w, marks, o) {
  const opts = o || {};
  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.6)
    .strokeColor(C.CHALK).stroke().restore();
  L.bold(doc, opts.leftLabel || "lighter", x, y - 14, w / 2,
    { size: 8, color: C.BLUE });
  L.bold(doc, opts.rightLabel || "heavier", x + w / 2, y - 14, w / 2,
    { size: 8, color: "#E8711C", align: "right" });
  const labelW = opts.labelW || 78;
  (marks || []).forEach((m) => {
    const mx = x + w * m[0];
    doc.save().moveTo(mx, y - 7).lineTo(mx, y + 7).lineWidth(2)
      .strokeColor(m[2] || C.ANSWER).stroke().restore();
    if (m[1]) {
      L.bold(doc, m[1], mx - labelW / 2, y + 10, labelW,
        { size: 7.5, color: m[2] || C.ANSWER, align: "center", nowrap: true });
    }
  });
  return y + 22;
}

/** Two labelled sorting boxes - grams on the left, kilograms on the right. */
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
  // A wrapped step used to spill out the bottom of its box, so size the whole
  // strip from the tallest string.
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

/** A blank answer slot: "____ g" style, with a rule to write on. */
function answerSlot(doc, x, y, w, label, o) {
  const opts = o || {};
  L.bold(doc, label, x, y, w * 0.45, { size: opts.size || 9 });
  L.rule(doc, x + w * 0.45, y + (opts.size || 9) + 2, w * 0.55 - 4, "#5A625F");
  return y + (opts.size || 9) + 6;
}


/**
 * A place-value chart. `rows` is a list of digit arrays; "" leaves a cell blank.
 * Returns the y below the chart.
 */
function pvChart(doc, x, y, headers, rows, o) {
  const opts = o || {};
  const colW = opts.colW || 34;
  const headH = opts.headH || 16;
  const rowH = opts.rowH || 24;
  const size = opts.size || 15;

  headers.forEach((head, i) => {
    doc.save().rect(x + i * colW, y, colW, headH)
      .fillColor(C.BLUE).strokeColor("#FFFFFF").lineWidth(0.8)
      .fillAndStroke().restore();
    L.bold(doc, head, x + i * colW, y + headH / 2 - (opts.headSize || 8) * 0.62,
      colW, { size: opts.headSize || 8, color: "#FFFFFF", align: "center" });
  });

  rows.forEach((digits, r) => {
    const ry = y + headH + r * rowH;
    digits.forEach((digit, i) => {
      doc.save().rect(x + i * colW, ry, colW, rowH)
        .fillColor("#FFFFFF").strokeColor(C.CHALK).lineWidth(0.9)
        .fillAndStroke().restore();
      if (digit !== "") {
        L.bold(doc, digit, x + i * colW, ry + rowH / 2 - size * 0.62, colW,
          { size: size, align: "center" });
      }
    });
  });
  return y + headH + rows.length * rowH;
}

/** The wide arrow under a place-value chart: how far the digits moved, and why. */
function placeArrow(doc, x, y, w, text, o) {
  const opts = o || {};
  const col = opts.color || C.RED;
  const h = opts.h || 7;
  const head = 11;
  const left = opts.direction !== "right";
  doc.save().fillColor(col);
  if (left) {
    doc.moveTo(x, y + h / 2).lineTo(x + head, y - 2).lineTo(x + head, y + h + 2)
      .closePath().fill();
    doc.rect(x + head, y, w - head, h).fill();
  } else {
    doc.moveTo(x + w, y + h / 2).lineTo(x + w - head, y - 2)
      .lineTo(x + w - head, y + h + 2).closePath().fill();
    doc.rect(x, y, w - head, h).fill();
  }
  doc.restore();
  L.bold(doc, text, x, y + h + 3, w,
    { size: opts.size || 8.5, color: col, align: "center" });
  return y + h + 3 + (opts.size || 8.5) + 4;
}

/** A blank conversion row: "3 kg  =  ______ g". */
function convertRow(doc, x, y, w, left, right, o) {
  const opts = o || {};
  const size = opts.size || 12;
  L.bold(doc, left, x, y, w * 0.36, { size: size, align: "right" });
  L.bold(doc, "=", x + w * 0.38, y, w * 0.10,
    { size: size, color: "#E8711C", align: "center" });
  if (opts.answer) {
    L.bold(doc, opts.answer, x + w * 0.50, y, w * 0.50,
      { size: size, color: C.ANSWER });
  } else {
    L.rule(doc, x + w * 0.50, y + size + 3, w * 0.34, "#5A625F");
    L.bold(doc, right, x + w * 0.86, y, w * 0.14, { size: size });
  }
  return y + size + 12;
}

module.exports = {
  STEEL, PAN, KRAFT, PALE_BLUE, PALE_GREEN, PALE_RED,
  scaleStrip, pointerArrow, stripX, gapBrace, hops, dial, balance,
  cubes, cubesWidth, paperclip, clips, packet, objectCard, benchmarkTile,
  orderRow, compareLine, sortBoxes, stepsStrip, answerSlot,
  pvChart, placeArrow, convertRow,
};
