/**
 * Temperature visuals for the Week 10 CATCH worksheets (PDFKit).
 *
 * The paper twins of builds/_temp_vis.py: the thermometer, the brace that
 * values one small space, the digital readout, the benchmark strip and the
 * degree line students draw jumps on. Built on _catch_ws_lib.js furniture so
 * the sheets read as part of the deck.
 *
 * Every helper is absolutely positioned and returns the y below what it drew.
 *
 * Layout rules that cost time to rediscover, same as the jug library:
 *  - scale numbers live in a fixed gutter to the RIGHT of the tube; a brace
 *    or a count sits further right again, never in that gutter
 *  - the bulb hangs below y + h, so leave BULB_DROP under any thermometer
 *  - a degree line hangs its jump label above the axis, so leave JUMP_RISE
 */

const L = require("./_catch_ws_lib.js");

const { C } = L;

const MERCURY = "#D8321F";
const GLASS = "#6B747C";
const COLD = "#2E75B6";
const WARM = "#E8711C";
const PALE_BLUE = "#E8F1F8";
const PALE_RED = "#FBE9E6";
const PALE_GREEN = "#EAF4E6";
const DIGITAL_BG = "#222B28";
const DIGITAL_INK = "#7CF59A";

const TUBE_W = 15;
const LABEL_GUTTER = 30;   // tick + number to the right of the tube
const BULB_DROP = 26;      // how far the bulb hangs below y + h
const JUMP_RISE = 30;      // how far a degree-line jump reaches above the axis

function fmt(value, decimals) {
  return decimals ? value.toFixed(decimals) : String(Math.round(value));
}

/** Where `value` sits up a thermometer column running y .. y + h. */
function thermoY(y, h, lo, hi, value) {
  return y + h - ((value - lo) / (hi - lo)) * h;
}

/**
 * A vertical thermometer.
 * o: { lo, hi, major, minor, value, w, labels, labelSize, decimals, blank }
 * `blank` draws the scale with no numbers, for a fill-in template.
 * Returns the y below the bulb.
 */
function thermometer(doc, x, y, h, o) {
  const lo = o.lo == null ? 0 : o.lo;
  const hi = o.hi;
  const major = o.major;
  const w = o.w || TUBE_W;
  const labelSize = o.labelSize || 7.5;
  const steps = Math.round((hi - lo) / major);
  const bulb = w * 1.55;

  if (o.value != null) {
    const top = thermoY(y, h, lo, hi, o.value);
    doc.save().rect(x + w * 0.28, top, w * 0.44, y + h - top + 3)
      .fillColor(MERCURY).fill().restore();
  }

  doc.save().roundedRect(x, y - 4, w, h + 9, 5).lineWidth(1.6)
    .strokeColor(GLASS).stroke().restore();
  doc.save().circle(x + w / 2, y + h + bulb / 2 + 1, bulb / 2)
    .fillColor(MERCURY).strokeColor(GLASS).lineWidth(1.4).fillAndStroke()
    .restore();

  if (o.minor && o.minor > 1) {
    doc.save().lineWidth(1.1).strokeColor(GLASS);
    for (let i = 0; i < steps; i++) {
      for (let j = 1; j < o.minor; j++) {
        const ty = thermoY(y, h, lo, hi, lo + major * (i + j / o.minor));
        doc.moveTo(x + w, ty).lineTo(x + w + 7, ty).stroke();
      }
    }
    doc.restore();
  }

  doc.save().lineWidth(1.5).strokeColor(GLASS);
  for (let i = 0; i <= steps; i++) {
    const ty = thermoY(y, h, lo, hi, lo + i * major);
    doc.moveTo(x + w, ty).lineTo(x + w + 9, ty).stroke();
  }
  doc.restore();

  if (o.labels !== false) {
    for (let i = 0; i <= steps; i++) {
      const value = lo + i * major;
      const ty = thermoY(y, h, lo, hi, value);
      if (o.blank) {
        L.rule(doc, x + w + 12, ty + 3, 20, C.RULE);
      } else {
        L.bold(doc, fmt(value, o.decimals || 0), x + w + 12,
          ty - labelSize * 0.66, 26, { size: labelSize, nowrap: true });
      }
    }
  }
  return y + h + BULB_DROP;
}

/** A red rule across the tube at `value`, for "the column stops here". */
function thermoMark(doc, x, y, h, lo, hi, value, label, o) {
  const opts = o || {};
  const w = opts.w || TUBE_W;
  const ty = thermoY(y, h, lo, hi, value);
  doc.save().moveTo(x - 5, ty).lineTo(x + w + 5, ty).lineWidth(1.6)
    .strokeColor(C.RED).stroke().restore();
  if (label) {
    L.bold(doc, label, x - 96, ty - 5, 88,
      { size: opts.size || 7.5, color: C.RED, align: "right", nowrap: true });
  }
  return ty;
}

/**
 * A square brace to the RIGHT of a thermometer marking one gap or one space.
 * Sits past the number gutter, so it never collides with the scale labels.
 */
function thermoBrace(doc, x, y, h, lo, hi, a, b, text, o) {
  const opts = o || {};
  const w = opts.w || TUBE_W;
  const col = opts.color || WARM;
  const reach = opts.reach || 7;
  const bx = x + w + (opts.gutter == null ? LABEL_GUTTER + 12 : opts.gutter);
  const y1 = thermoY(y, h, lo, hi, a);
  const y2 = thermoY(y, h, lo, hi, b);
  doc.save().lineWidth(1.2).strokeColor(col)
    .moveTo(bx - reach, y1).lineTo(bx, y1)
    .lineTo(bx, y2).lineTo(bx - reach, y2).stroke().restore();
  if (text) {
    const ly = opts.labelPos === "top"
      ? Math.min(y1, y2) - 11
      : (y1 + y2) / 2 - 4;
    L.bold(doc, text, bx + 4, ly, opts.textW || 96,
      { size: opts.size || 7.5, color: col });
  }
  return bx;
}

/** Count numerals down the LEFT of the tube, one per small space. */
function spaceCount(doc, x, y, h, lo, hi, values, o) {
  const opts = o || {};
  values.forEach((value, index) => {
    const ty = thermoY(y, h, lo, hi, value);
    L.bold(doc, String(index + 1), x - 20, ty - 4, 15,
      { size: opts.size || 7.5, color: opts.color || C.RED, align: "right",
        nowrap: true });
  });
}

/** A blank answer rule beside a thermometer, for the reading. */
function thermoAnswer(doc, x, y, h, label, o) {
  const opts = o || {};
  const w = opts.w || TUBE_W;
  const ax = x + w + LABEL_GUTTER + 10;
  L.bold(doc, label || "Reading:", ax, y + h / 2 - 13, 60,
    { size: 8.5, nowrap: true });
  L.rule(doc, ax, y + h / 2 + 5, opts.ruleW || 78, "#5A625F");
  return ax + (opts.ruleW || 78);
}

/** A digital thermometer display: pale figures on a dark body. */
function digitalRead(doc, x, y, w, h, text, o) {
  const opts = o || {};
  L.rrect(doc, x, y, w, h, 4, DIGITAL_BG, GLASS, 1.2);
  L.bold(doc, text, x + 5, y + h / 2 - (opts.size || 14) * 0.62, w - 10,
    { size: opts.size || 14, color: DIGITAL_INK, align: "center" });
  let below = y + h;
  if (opts.label) {
    L.bold(doc, opts.label, x - 12, below + 3, w + 24,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
    below += 14;
  }
  return below;
}

/** A blank digital display for students to write a reading into. */
function digitalBlank(doc, x, y, w, h, label) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", GLASS, 1.2);
  L.rule(doc, x + 12, y + h * 0.68, w - 24, C.RULE);
  let below = y + h;
  if (label) {
    L.bold(doc, label, x - 12, below + 3, w + 24,
      { size: 7.5, color: C.CHALK_MID, align: "center" });
    below += 14;
  }
  return below;
}

// ---------------------------------------------------------------------------
// Benchmarks and the degree line
// ---------------------------------------------------------------------------

/** The reference temperatures, cold on the left, hot on the right. */
function benchmarkStrip(doc, x, y, w, items, o) {
  const opts = o || {};
  const h = opts.h || 34;
  const gap = 5;
  const tileW = (w - gap * (items.length - 1)) / items.length;
  items.forEach(([value, caption], index) => {
    const cx = x + index * (tileW + gap);
    const share = index / Math.max(items.length - 1, 1);
    const fill = share < 0.5 ? PALE_BLUE : PALE_RED;
    const edge = share < 0.5 ? COLD : WARM;
    L.rrect(doc, cx, y, tileW, h, 3, fill, edge, 1);
    L.bold(doc, value, cx + 3, y + 4, tileW - 6,
      { size: opts.valueSize || 11, align: "center" });
    L.txt(doc, caption, cx + 3, y + 4 + (opts.valueSize || 11) + 3, tileW - 6,
      { size: opts.size || 7, color: C.CHALK_MID, align: "center" });
  });
  return y + h;
}

/** Where `value` sits along a degree line. */
function lineX(x, w, lo, hi, value) {
  return x + ((value - lo) / (hi - lo)) * w;
}

/**
 * A horizontal degree line: axis, ticks above, numbers below, optional marks.
 * o: { major, minor, marks, decimals, labelSize }
 * Returns the y below the number row.
 */
function degreeLine(doc, x, y, w, lo, hi, o) {
  const opts = o || {};
  const major = opts.major || 5;
  const steps = Math.round((hi - lo) / major);
  const labelSize = opts.labelSize || 7.5;

  doc.save().lineWidth(1.4).strokeColor(C.CHALK)
    .moveTo(x, y).lineTo(x + w, y).stroke();
  for (let i = 0; i <= steps; i++) {
    const tx = lineX(x, w, lo, hi, lo + i * major);
    doc.moveTo(tx, y - 6).lineTo(tx, y).stroke();
  }
  if (opts.minor && opts.minor > 1) {
    doc.lineWidth(0.8);
    for (let i = 0; i < steps; i++) {
      for (let j = 1; j < opts.minor; j++) {
        const tx = lineX(x, w, lo, hi, lo + major * (i + j / opts.minor));
        doc.moveTo(tx, y - 3.5).lineTo(tx, y).stroke();
      }
    }
  }
  doc.restore();

  for (let i = 0; i <= steps; i++) {
    const value = lo + i * major;
    const tx = lineX(x, w, lo, hi, value);
    L.bold(doc, fmt(value, opts.decimals || 0), tx - 16, y + 3, 32,
      { size: labelSize, align: "center", nowrap: true });
  }

  (opts.marks || []).forEach((value, index) => {
    const mx = lineX(x, w, lo, hi, value);
    doc.save().moveTo(mx, y - 9).lineTo(mx, y + 1).lineWidth(1.8)
      .strokeColor(index === 0 ? COLD : WARM).stroke().restore();
  });

  return y + 3 + labelSize + 4;
}

/** The labelled jump arrow above a degree line. Reaches JUMP_RISE above y. */
function degreeJump(doc, x, y, w, lo, hi, start, finish, label, o) {
  const opts = o || {};
  const col = opts.color || WARM;
  const x1 = lineX(x, w, lo, hi, Math.min(start, finish));
  const x2 = lineX(x, w, lo, hi, Math.max(start, finish));
  const ay = y - 13;
  doc.save().moveTo(x1, ay).lineTo(x2 - 6, ay).lineWidth(1.6).strokeColor(col)
    .stroke()
    .moveTo(x2, ay).lineTo(x2 - 7, ay - 4).lineTo(x2 - 7, ay + 4).closePath()
    .fillColor(col).fill().restore();
  if (label) {
    L.bold(doc, label, x1 - 30, ay - 14, (x2 - x1) + 60,
      { size: opts.size || 7.5, color: col, align: "center", nowrap: true });
  }
  return ay - 14;
}

/** An empty degree line for students to draw their own jump on. */
function blankJumpLine(doc, x, y, w, lo, hi, o) {
  const opts = Object.assign({}, o || {});
  const below = degreeLine(doc, x, y, w, lo, hi, opts);
  if (opts.hint) {
    L.ital(doc, opts.hint, x, below + 2, w,
      { size: 7.5, color: C.CHALK_SOFT, align: "center" });
    return below + 13;
  }
  return below;
}

// ---------------------------------------------------------------------------
// Cards and small furniture
// ---------------------------------------------------------------------------

/** A place / time card carrying one temperature, for compare-and-order work. */
function tempCard(doc, x, y, w, h, place, temp, o) {
  const opts = o || {};
  const warm = opts.warm !== false;
  L.rrect(doc, x, y, w, h, 4, warm ? PALE_RED : PALE_BLUE,
    warm ? WARM : COLD, 1);
  L.bold(doc, place, x + 4, y + 4, w - 8,
    { size: opts.placeSize || 8, color: C.CHALK_MID, align: "center" });
  L.bold(doc, temp, x + 4, y + 4 + (opts.placeSize || 8) + 3, w - 8,
    { size: opts.tempSize || 13, align: "center" });
  return y + h;
}

/** First / Next / Then chips down the left of a panel. */
function stepsColumn(doc, x, y, w, steps, o) {
  const opts = o || {};
  const chipW = opts.chipW || 34;
  const size = opts.size || 8;
  let cy = y;
  steps.forEach((text, index) => {
    const th = Math.max(L.measure(doc, text, w - chipW - 8, { size }), 12);
    L.rrect(doc, x, cy, chipW, 13, 3, C.BLUE, C.BLUE, 1);
    L.bold(doc, ["First", "Next", "Then", "Last"][Math.min(index, 3)],
      x + 2, cy + 3.2, chipW - 4,
      { size: 6.5, color: C.WHITE, align: "center", nowrap: true });
    L.txt(doc, text, x + chipW + 8, cy + 1, w - chipW - 8, { size });
    cy += Math.max(th, 13) + (opts.gap == null ? 5 : opts.gap);
  });
  return cy;
}

/** The three-line division that values one small space. */
function spaceWorking(major, spaces, unit) {
  const value = major / spaces;
  const text = Number.isInteger(value) ? String(value) : value.toFixed(1);
  const u = unit || "degrees";
  return [
    "The gap between two numbers is " + major + " " + u + ".",
    "There are " + spaces + " small spaces in that gap.",
    major + " divided by " + spaces + " = " + text + ", so one space is "
      + text + " " + u + ".",
  ];
}

/** The horizontal First / Next / Then band across the top of a sheet. */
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

/** A short labelled answer slot. */
function answerRule(doc, x, y, w, label, o) {
  const opt = o || {};
  const lw = opt.labelW || 52;
  L.bold(doc, label, x, y, lw, { size: opt.size || 8.5, nowrap: true });
  L.rule(doc, x + lw, y + 10, w - lw, "#5A625F");
  return y + 16;
}

/** A word bank of the answers a Mild set may choose from. */
function wordBank(doc, x, y, w, words, o) {
  const opt = o || {};
  const h = opt.h || 26;
  L.rrect(doc, x, y, w, h, 4, PALE_GREEN, C.MILD, 1);
  L.bold(doc, opt.label || "Word bank:", x + 8, y + h / 2 - 4.5, 62,
    { size: 8, color: C.MILD, nowrap: true });
  L.bold(doc, words.join("      "), x + 72, y + h / 2 - 5, w - 80,
    { size: opt.size || 9, color: C.CHALK, nowrap: true });
  return y + h;
}

module.exports = {
  MERCURY, GLASS, COLD, WARM, PALE_BLUE, PALE_RED, PALE_GREEN,
  TUBE_W, LABEL_GUTTER, BULB_DROP, JUMP_RISE,
  thermoY, thermometer, thermoMark, thermoBrace, spaceCount, thermoAnswer,
  digitalRead, digitalBlank, benchmarkStrip, lineX, degreeLine, degreeJump,
  blankJumpLine, tempCard, stepsColumn, stepsStrip, answerRule,
  wordBank, spaceWorking, fmt,
};
