/**
 * Chance and Data worksheet visuals (PDFKit) for the Term 4 Week 9 CATCH unit.
 * Paper twins of builds/_cd_vis.py: tally marks, drawn tables, spinners, dice,
 * coins, the chance line, choice chips, column-graph axes and picture rows.
 *
 * Colours are pdfkit hex strings WITH the leading '#'.
 */

const L = require("./_catch_ws_lib.js");

const { C } = L;

const COL = {
  red: "#D8321F", blue: "#1F77B4", yellow: "#FFC800", green: "#469947",
  purple: "#6B4F9E", orange: "#E8711C", white: "#FFFFFF",
};
const DARK_INK = ["yellow", "white"];
const CHANCE = [
  ["impossible", 0.0, "#D8321F"], ["unlikely", 0.30, "#E8711C"],
  ["likely", 0.70, "#1F77B4"], ["certain", 1.0, "#469947"],
];
const BARS = ["#1F77B4", "#E8711C", "#469947", "#6B4F9E", "#1B8A8F"];

/** Tally marks in gates of five. Returns the x after the last mark. */
function tally(doc, x, y, n, h, color) {
  const g = h * 0.24;
  const col = color || C.CHALK;
  let cx = x;
  doc.save().lineWidth(1.2).strokeColor(col);
  for (let k = 0; k < Math.floor(n / 5); k++) {
    for (let i = 0; i < 4; i++) doc.moveTo(cx + i * g + g / 2, y).lineTo(cx + i * g + g / 2, y + h).stroke();
    doc.moveTo(cx - 1, y + h * 0.8).lineTo(cx + 4 * g + 1, y + h * 0.2).stroke();
    cx += 4 * g + h * 0.45;
  }
  for (let i = 0; i < n % 5; i++) doc.moveTo(cx + i * g + g / 2, y).lineTo(cx + i * g + g / 2, y + h).stroke();
  doc.restore();
  return cx + (n % 5) * g;
}

/**
 * A drawn table. rows: arrays of cells; a cell is text, "" (blank, to write in)
 * or { tally: n }. Row 0 is the header unless o.head === false.
 * o: rowH, size, colors {"r,c": hex}, fills {"r,c": hex}
 */
function table(doc, x, y, colWs, rows, o) {
  const opt = o || {};
  const rh = opt.rowH || 20;
  const size = opt.size || 9.5;
  const head = opt.head !== false;
  rows.forEach((row, r) => {
    let cx = x;
    row.forEach((cell, c) => {
      const w = colWs[c];
      const isHead = head && r === 0;
      const fill = isHead ? C.CHALK : ((opt.fills || {})[r + "," + c] || "#FFFFFF");
      doc.save().rect(cx, y + r * rh, w, rh).fillColor(fill).fill()
        .rect(cx, y + r * rh, w, rh).lineWidth(0.7).strokeColor(C.CHALK_SOFT).stroke()
        .restore();
      if (cell && typeof cell === "object" && cell.tally != null) {
        tally(doc, cx + 6, y + r * rh + rh * 0.2, cell.tally, rh * 0.6);
      } else if (cell !== "" && cell != null) {
        const color = isHead ? "#FFFFFF" : ((opt.colors || {})[r + "," + c] || C.CHALK);
        L.bold(doc, String(cell), cx + 2, y + r * rh + rh / 2 - size * 0.62, w - 4,
          { size: size, color: color, align: "center", nowrap: true });
      }
      cx += w;
    });
  });
  return y + rows.length * rh;
}

/** A pie slice polygon, degrees clockwise from 12 o'clock. */
function sector(doc, cx, cy, r, a0, a1, fill) {
  const steps = Math.max(2, Math.round(Math.abs(a1 - a0) / 6));
  doc.save().moveTo(cx, cy);
  for (let i = 0; i <= steps; i++) {
    const a = (a0 + (a1 - a0) * i / steps) * Math.PI / 180;
    doc.lineTo(cx + r * Math.sin(a), cy - r * Math.cos(a));
  }
  doc.closePath().fillColor(fill).strokeColor(C.CHALK).lineWidth(0.9).fillAndStroke()
    .restore();
}

/** sectors: [[colour, fraction], ...] or colour names for equal parts. */
function spinner(doc, cx, cy, r, sectors, o) {
  const opt = o || {};
  const parts = typeof sectors[0] === "string"
    ? sectors.map((s) => [s, 1 / sectors.length]) : sectors;
  let a = 0;
  parts.forEach(([name, frac]) => {
    const sweep = 360 * frac;
    if (sweep >= 359.9) {
      doc.save().circle(cx, cy, r).fillColor(COL[name]).strokeColor(C.CHALK)
        .lineWidth(0.9).fillAndStroke().restore();
    } else {
      sector(doc, cx, cy, r, a, a + sweep, COL[name]);
    }
    if (opt.labels) {
      const mid = (a + sweep / 2) * Math.PI / 180;
      const lr = sweep >= 359.9 ? 0 : r * 0.58;
      const size = opt.size || 7;
      L.bold(doc, name, cx + lr * Math.sin(mid) - 20, cy - lr * Math.cos(mid) - size * 0.6,
        40, { size: size, align: "center", nowrap: true,
          color: DARK_INK.includes(name) ? C.CHALK : "#FFFFFF" });
    }
    a += sweep;
  });
}

function dice(doc, x, y, s, n) {
  const pips = {
    1: [[0.5, 0.5]], 2: [[0.25, 0.25], [0.75, 0.75]],
    3: [[0.25, 0.25], [0.5, 0.5], [0.75, 0.75]],
    4: [[0.25, 0.25], [0.75, 0.25], [0.25, 0.75], [0.75, 0.75]],
    5: [[0.25, 0.25], [0.75, 0.25], [0.5, 0.5], [0.25, 0.75], [0.75, 0.75]],
    6: [[0.27, 0.22], [0.73, 0.22], [0.27, 0.5], [0.73, 0.5], [0.27, 0.78], [0.73, 0.78]],
  };
  L.rrect(doc, x, y, s, s, s * 0.15, "#FFFFFF", C.CHALK, 1);
  pips[n].forEach(([px, py]) => {
    doc.save().circle(x + px * s, y + py * s, s * 0.08).fillColor(C.CHALK).fill().restore();
  });
}

/** The chance line with its four words. arrow: a word to point at. */
function chanceLine(doc, x, y, w, o) {
  const opt = o || {};
  const size = opt.size || 7.5;
  const chipW = opt.chipW || 58;
  doc.save().moveTo(x - 4, y).lineTo(x + w + 4, y).lineWidth(2.5).strokeColor(C.CHALK)
    .stroke().restore();
  CHANCE.forEach(([word, pos, fill]) => {
    const cx = x + w * pos;
    doc.save().circle(cx, y, 3.5).fillColor(fill).fill().restore();
    if (opt.words !== false) {
      L.rrect(doc, cx - chipW / 2, y + 7, chipW, 13, 4, fill, fill, 1);
      L.bold(doc, word, cx - chipW / 2, y + 9.5, chipW,
        { size: size, color: "#FFFFFF", align: "center", nowrap: true });
    }
    if (opt.arrow === word) {
      doc.save().moveTo(cx, y - 22).lineTo(cx, y - 6).lineWidth(1.6).strokeColor(C.RED)
        .stroke().polygon([cx - 3.5, y - 9], [cx + 3.5, y - 9], [cx, y - 4]).fillColor(C.RED)
        .fill().restore();
    }
  });
  return y + 22;
}

/** Choice chips to circle. ring: index to circle (for a worked model). */
function chips(doc, x, y, labels, o) {
  const opt = o || {};
  const w = opt.w || 92;
  const h = opt.h || 16;
  const gap = opt.gap || 5;
  const vertical = opt.vertical !== false;
  labels.forEach((label, i) => {
    const cx = vertical ? x : x + i * (w + gap);
    const cy = vertical ? y + i * (h + gap) : y;
    L.rrect(doc, cx, cy, w, h, h / 2, "#FFFFFF", C.CHALK_SOFT, 0.9);
    L.bold(doc, label, cx, cy + h / 2 - 4.6, w, { size: 8.5, align: "center", nowrap: true });
    if (opt.ring === i) {
      doc.save().ellipse(cx + w / 2, cy + h / 2, w / 2 + 4, h / 2 + 3).lineWidth(1.6)
        .strokeColor(C.ANSWER).stroke().restore();
    }
  });
  return vertical ? y + labels.length * (h + gap) : y + h;
}

/**
 * Column-graph axes with a scale. values: null for blank axes (students draw),
 * or numbers for drawn columns. Returns the y below the category labels.
 */
function columnAxes(doc, x, y, w, h, cats, top, step, values, o) {
  const opt = o || {};
  const size = opt.size || 7.5;
  const gx = x + 18;
  const gw = w - 20;
  const gh = h - 14;
  const ticks = Math.round(top / step);
  for (let i = 0; i <= ticks; i++) {
    const ty = y + gh - gh * i / ticks;
    if (i) doc.save().moveTo(gx, ty).lineTo(gx + gw, ty).lineWidth(0.5)
      .strokeColor(C.RULE_SOFT).stroke().restore();
    L.txt(doc, String(step * i), x, ty - size * 0.6, 15, { size: size, align: "right",
      nowrap: true });
  }
  doc.save().moveTo(gx, y - 3).lineTo(gx, y + gh).lineTo(gx + gw, y + gh).lineWidth(1.2)
    .strokeColor(C.CHALK).stroke().restore();
  const slot = gw / cats.length;
  cats.forEach((cat, i) => {
    L.bold(doc, cat, gx + i * slot, y + gh + 3, slot, { size: size, align: "center",
      nowrap: true });
    if (values && values[i]) {
      const bh = gh * values[i] / top;
      doc.save().rect(gx + i * slot + slot * 0.2, y + gh - bh, slot * 0.6, bh)
        .fillColor(BARS[i % BARS.length]).fill().restore();
    }
  });
  return y + h;
}

/** A circle symbol, or its left half. */
function symbol(doc, x, y, d, half, fill) {
  const col = fill || COL.orange;
  if (!half) {
    doc.save().circle(x + d / 2, y + d / 2, d / 2).fillColor(col).strokeColor(C.CHALK)
      .lineWidth(0.6).fillAndStroke().restore();
    return;
  }
  doc.save().moveTo(x + d / 2, y).lineTo(x + d / 2, y + d)
    .bezierCurveTo(x - d * 0.16, y + d, x - d * 0.16, y, x + d / 2, y)
    .fillColor(col).strokeColor(C.CHALK).lineWidth(0.6).fillAndStroke().restore();
}

/**
 * Picture-graph rows. rows: [[label, count]] where count may end in .5. Empty
 * rows (count null) are left blank for students to draw in.
 */
function pictoRows(doc, x, y, rows, o) {
  const opt = o || {};
  const d = opt.d || 13;
  const rh = opt.rowH || d + 8;
  const lw = opt.labelW || 46;
  const w = opt.w || 200;
  rows.forEach(([label, count], r) => {
    const ry = y + r * rh;
    doc.save().rect(x, ry, w, rh).lineWidth(0.6).strokeColor(C.RULE).stroke()
      .moveTo(x + lw, ry).lineTo(x + lw, ry + rh).stroke().restore();
    L.bold(doc, label, x + 4, ry + rh / 2 - 4.8, lw - 6, { size: 8.5, nowrap: true });
    if (count != null) {
      for (let i = 0; i < Math.floor(count); i++) {
        symbol(doc, x + lw + 5 + i * (d + 4), ry + (rh - d) / 2, d, false, opt.fill);
      }
      if (count % 1) symbol(doc, x + lw + 5 + Math.floor(count) * (d + 4), ry + (rh - d) / 2,
        d, true, opt.fill);
    }
  });
  return y + rows.length * rh;
}

/** "Key: (symbol) = text". */
function key(doc, x, y, text, o) {
  const opt = o || {};
  const d = opt.d || 11;
  L.bold(doc, "Key:", x, y, 26, { size: 8.5, color: C.BLUE, nowrap: true });
  symbol(doc, x + 26, y - 1, d, false, opt.fill);
  L.bold(doc, "= " + text, x + 30 + d, y, 140, { size: 8.5, color: C.BLUE, nowrap: true });
  return y + d + 4;
}

module.exports = {
  COL, tally, table, spinner, dice, chanceLine, chips, columnAxes, symbol,
  pictoRows, key,
};
