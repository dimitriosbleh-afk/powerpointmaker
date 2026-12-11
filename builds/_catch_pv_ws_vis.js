/**
 * Place-value visuals for the Term 4 Week 2 CATCH worksheets (PDFKit).
 *
 * The paper twins of builds/_pv_vis.py: place-value charts, base-ten blocks,
 * partition rows, number lines with blanks, paired counters for odd and even,
 * and tenths / hundredths models. Built on _catch_ws_lib.js furniture so the
 * sheets read as part of the deck.
 *
 * Every helper is absolutely positioned and returns the y below what it drew.
 */

const L = require("./_catch_ws_lib.js");

const { C } = L;

const PALE_BLUE = "#E8F1F8";
const PALE_GREEN = "#EAF4E6";
const PALE_RED = "#FBE9E6";

// One colour per place, matching the deck so a student can track a value from
// the slide to the sheet.
const PLACE = {
  TTh: "#4A377A", Th: "#7A4EA8", H: "#1F77B4", T: "#2E8B57", O: "#E8711C",
  t: "#C15C0B", h: "#8A3F0B", th: "#5E2B08",
};
const PLACE_NAME = {
  TTh: "tens of thousands", Th: "thousands", H: "hundreds", T: "tens",
  O: "ones", t: "tenths", h: "hundredths", th: "thousandths",
};

function placeColour(head) {
  return PLACE[head] || C.CHALK;
}

// -- Place value chart ------------------------------------------------------

/**
 * A place-value chart. `headers` may contain "." for the decimal point column.
 * o: { colW, pointW, headH, rowH, size, headSize, values (array of rows),
 *      rows, blank }
 * Returns the y below the chart.
 */
function chart(doc, x, y, headers, o) {
  const opt = o || {};
  const colW = opt.colW || 34;
  const pointW = opt.pointW || 12;
  const headH = opt.headH || 15;
  const rowH = opt.rowH || 26;
  const rows = opt.rows || (opt.values ? opt.values.length : 1);
  const widths = headers.map((h) => (h === "." ? pointW : colW));

  let cx = x;
  headers.forEach((head, i) => {
    if (head === ".") { cx += widths[i]; return; }
    doc.save().rect(cx, y, widths[i], headH)
      .fillColor(placeColour(head)).fill().restore();
    L.bold(doc, head, cx, y + headH / 2 - 4, widths[i],
      { size: opt.headSize || 7.5, color: C.WHITE, align: "center",
        nowrap: true });
    cx += widths[i];
  });

  for (let r = 0; r < rows; r++) {
    const ry = y + headH + r * rowH;
    cx = x;
    headers.forEach((head, i) => {
      const text = (opt.values && opt.values[r] && opt.values[r][i]) || "";
      if (head === ".") {
        if (text) {
          L.bold(doc, text, cx, ry + rowH / 2 - 8, widths[i],
            { size: opt.size || 16, align: "center", nowrap: true });
        }
        cx += widths[i];
        return;
      }
      L.rrect(doc, cx, ry, widths[i], rowH, 2, "#FFFFFF", C.RULE, 1);
      if (text) {
        L.bold(doc, text, cx, ry + rowH / 2 - (opt.size || 16) * 0.52,
          widths[i], { size: opt.size || 16, align: "center", nowrap: true });
      }
      cx += widths[i];
    });
  }
  return y + headH + rows * rowH;
}

function chartWidth(headers, o) {
  const opt = o || {};
  const colW = opt.colW || 34;
  const pointW = opt.pointW || 12;
  return headers.reduce((a, h) => a + (h === "." ? pointW : colW), 0);
}

/** A ring around one column of a chart, for "what is this digit worth?". */
function chartRing(doc, x, y, headers, index, o) {
  const opt = o || {};
  const colW = opt.colW || 34;
  const pointW = opt.pointW || 12;
  const headH = opt.headH || 15;
  const rowH = opt.rowH || 26;
  const rows = opt.rows || 1;
  const left = x + headers.slice(0, index)
    .reduce((a, h) => a + (h === "." ? pointW : colW), 0);
  doc.save().roundedRect(left - 2, y - 2, colW + 4, headH + rows * rowH + 4, 3)
    .lineWidth(1.4).strokeColor(C.RED).stroke().restore();
  return y + headH + rows * rowH;
}

// -- Base ten blocks --------------------------------------------------------

function blockCell(doc, x, y, cell, fill, edge, lw) {
  doc.save().rect(x, y, cell, cell).fillColor(fill)
    .strokeColor(edge || "#FFFFFF").lineWidth(lw || 0.35).fillAndStroke()
    .restore();
}

function onesBlock(doc, x, y, cell, fill) {
  blockCell(doc, x, y, cell, fill || PLACE.O, C.CHALK, 0.6);
}

function tenBlock(doc, x, y, cell, fill) {
  for (let i = 0; i < 10; i++) {
    blockCell(doc, x, y + i * cell, cell, fill || PLACE.T);
  }
  doc.save().rect(x, y, cell, cell * 10).lineWidth(0.7).strokeColor(C.CHALK)
    .stroke().restore();
}

function hundredBlock(doc, x, y, cell, fill) {
  for (let r = 0; r < 10; r++) {
    for (let c = 0; c < 10; c++) {
      blockCell(doc, x + c * cell, y + r * cell, cell, fill || PLACE.H);
    }
  }
  doc.save().rect(x, y, cell * 10, cell * 10).lineWidth(0.9)
    .strokeColor(C.CHALK).stroke().restore();
}

function thousandBlock(doc, x, y, cell, fill) {
  const colour = fill || PLACE.Th;
  const depth = cell * 2.2;
  doc.save().moveTo(x + depth, y).lineTo(x + cell * 10 + depth, y)
    .lineTo(x + cell * 10, y + depth).lineTo(x, y + depth).closePath()
    .fillColor(colour).strokeColor(C.CHALK).lineWidth(0.7).fillAndStroke()
    .restore();
  hundredBlock(doc, x, y + depth, cell, colour);
}

/**
 * Blocks for a number. counts is { Th, H, T, O }; perRow wraps each place.
 * Returns { width, height }.
 */
function blockGroup(doc, x, y, counts, o) {
  const opt = o || {};
  const cell = opt.cell || 3.2;
  const gap = opt.gap || 10;
  const perRow = Object.assign({ Th: 3, H: 5, T: 10, O: 5 }, opt.perRow || {});
  let cx = x;
  let tallest = 0;
  const labels = [];

  ["Th", "H", "T", "O"].forEach((head) => {
    const n = counts[head] || 0;
    if (!n) return;
    const wrap = Math.max(1, perRow[head]);
    let stepX;
    let stepY;
    let topPad;
    for (let i = 0; i < n; i++) {
      const col = i % wrap;
      const row = Math.floor(i / wrap);
      if (head === "Th") {
        stepX = cell * 10 + 5; stepY = cell * 12.2 + 5; topPad = 0;
        thousandBlock(doc, cx + col * stepX, y + row * stepY, cell);
      } else if (head === "H") {
        stepX = cell * 10 + 4; stepY = cell * 10 + 4; topPad = cell * 2.2;
        hundredBlock(doc, cx + col * stepX, y + topPad + row * stepY, cell);
      } else if (head === "T") {
        stepX = cell + 2; stepY = cell * 10 + 4; topPad = cell * 2.2;
        tenBlock(doc, cx + col * stepX, y + topPad + row * stepY, cell);
      } else {
        stepX = cell + 1.5; stepY = cell + 1.5; topPad = cell * 2.2;
        onesBlock(doc, cx + col * stepX, y + topPad + row * stepY, cell);
      }
    }
    const used = Math.min(n, wrap);
    const unit = head === "Th" || head === "H" ? cell * 10 : cell;
    const width = used * stepX - (stepX - unit);
    const lines = Math.ceil(n / wrap);
    const height = topPad + lines * stepY;
    tallest = Math.max(tallest, height);
    if (opt.label !== false) {
      labels.push([n + " " + (n === 1 ? PLACE_NAME[head].slice(0, -1)
        : PLACE_NAME[head]), cx - 10, width + 20, placeColour(head)]);
    }
    cx += width + gap;
  });

  // One shared baseline under the tallest column, so a short pile of ones
  // does not float its label halfway up the group.
  labels.forEach((l) => {
    L.bold(doc, l[0], l[1], y + tallest + 3, l[2],
      { size: opt.labelSize || 7, color: l[3], align: "center" });
  });
  return { width: cx - gap - x, height: tallest + 12 };
}

// -- Partitioning -----------------------------------------------------------

/** 500 + 40 + 3 style expansion, one card per place. */
function expander(doc, x, y, parts, o) {
  const opt = o || {};
  const boxW = opt.boxW || 46;
  const boxH = opt.boxH || 26;
  const gap = opt.gap || 16;
  let cx = x;
  parts.forEach((value, i) => {
    if (i) {
      L.bold(doc, "+", cx, y + boxH / 2 - 6, gap,
        { size: 12, color: C.CHALK, align: "center", nowrap: true });
      cx += gap;
    }
    const colour = (opt.colours && opt.colours[i]) || C.CHALK;
    L.rrect(doc, cx, y, boxW, boxH, 3, "#FFFFFF", colour, 1.1);
    L.bold(doc, String(value), cx, y + boxH / 2 - 7, boxW,
      { size: opt.size || 13, color: colour, align: "center", nowrap: true });
    cx += boxW;
  });
  return y + boxH;
}

/** A "24 tens and 5 ones" renaming band, or a blank one to fill in. */
function renameRow(doc, x, y, w, text, o) {
  const opt = o || {};
  const h = opt.h || 24;
  L.rrect(doc, x, y, w, h, 3, opt.fill || PALE_BLUE, opt.edge || C.BLUE, 1);
  if (text) {
    L.bold(doc, text, x + 8, y + h / 2 - (opt.size || 10) * 0.55, w - 16,
      { size: opt.size || 10, color: C.CHALK, align: opt.align || "center" });
  }
  return y + h;
}

/** A numeral with its place names underneath. Returns { xs, digitW }. */
function numeral(doc, x, y, digits, o) {
  const opt = o || {};
  const size = opt.size || 20;
  const width = size * 0.62;
  const gap = opt.gap || 2;
  const groupGap = opt.groupGap == null ? 7 : opt.groupGap;
  const headers = opt.headers;
  const n = digits.length;
  const grouped = headers && n >= 5;
  const xs = [];
  let cx = x;
  for (let i = 0; i < n; i++) {
    const head = headers ? headers[i] : null;
    const colour = head && opt.colours !== false ? placeColour(head) : C.CHALK;
    xs.push(cx);
    L.bold(doc, digits[i], cx, y, width,
      { size: size, color: colour, align: "center", nowrap: true });
    if (head) {
      L.bold(doc, head, cx - 6, y + size * 1.05, width + 12,
        { size: 6.5, color: colour, align: "center", nowrap: true });
    }
    cx += width + gap;
    if (grouped && (n - 1 - i) % 3 === 0 && i < n - 1) cx += groupGap;
  }
  return { xs: xs, digitW: width, width: cx - gap - x };
}

// -- Number lines -----------------------------------------------------------

function fmt(value, decimals) {
  return decimals ? value.toFixed(decimals) : String(Math.round(value));
}

/**
 * A number line from lo to hi with a mark every step.
 * `labels` may contain null for a mark left blank for the student to fill in.
 */
function numberLine(doc, x, y, w, lo, hi, step, o) {
  const opt = o || {};
  const count = Math.round((hi - lo) / step);
  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.4)
    .strokeColor(C.CHALK).stroke().restore();

  for (let i = 0; i <= count; i++) {
    const value = lo + i * step;
    const tx = x + ((value - lo) / (hi - lo)) * w;
    doc.save().moveTo(tx, y - 5).lineTo(tx, y + 5).lineWidth(1.4)
      .strokeColor(C.CHALK).stroke().restore();
    let text = fmt(value, opt.decimals || 0);
    if (opt.labels && i < opt.labels.length) text = opt.labels[i];
    if (text === null) {
      L.rrect(doc, tx - 17, y + 8, 34, 16, 3, "#FFFFFF", C.RED, 1.1);
    } else {
      L.bold(doc, text, tx - 24, y + 10, 48,
        { size: opt.labelSize || 8, align: "center", nowrap: true });
    }
  }
  if (opt.minor && opt.minor > 1) {
    for (let i = 0; i < count; i++) {
      for (let j = 1; j < opt.minor; j++) {
        const value = lo + step * (i + j / opt.minor);
        const tx = x + ((value - lo) / (hi - lo)) * w;
        doc.save().moveTo(tx, y - 2.5).lineTo(tx, y + 2.5).lineWidth(0.6)
          .strokeColor(C.RULE).stroke().restore();
      }
    }
  }
  return y + 28;
}

function linePointer(doc, x, w, y, lo, hi, value, label, colour) {
  const tx = x + ((value - lo) / (hi - lo)) * w;
  doc.save().moveTo(tx, y - 6).lineTo(tx - 4, y - 16).lineTo(tx + 4, y - 16)
    .closePath().fillColor(colour || C.RED).fill().restore();
  if (label) {
    L.bold(doc, label, tx - 26, y - 28, 52,
      { size: 8, color: colour || C.RED, align: "center", nowrap: true });
  }
}

/** A short line from low to high with `value` marked, for rounding. */
function roundingLine(doc, x, y, w, low, high, value, o) {
  const opt = o || {};
  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.4)
    .strokeColor(C.CHALK).stroke().restore();
  const span = high - low;
  [[low, true], [(low + high) / 2, false], [high, true]].forEach((pair) => {
    const tx = x + ((pair[0] - low) / span) * w;
    doc.save().moveTo(tx, y - 5).lineTo(tx, y + 5)
      .lineWidth(pair[1] ? 1.6 : 0.8).strokeColor(C.CHALK).stroke().restore();
    L.bold(doc, fmt(pair[0], opt.decimals || 0), tx - 24, y + 8, 48,
      { size: pair[1] ? 8.5 : 7, color: pair[1] ? C.CHALK : C.CHALK_SOFT,
        align: "center", nowrap: true });
  });
  const vx = x + ((value - low) / span) * w;
  doc.save().circle(vx, y, 3).fillColor(C.RED).fill().restore();
  L.bold(doc, fmt(value, opt.decimals || 0), vx - 24, y - 18, 48,
    { size: 9, color: C.RED, align: "center", nowrap: true });
  return y + 24;
}

// -- Odd and even -----------------------------------------------------------

/** `n` counters paired into twos, so a leftover is impossible to miss. */
function pairDots(doc, x, y, n, o) {
  const opt = o || {};
  const dot = opt.dot || 7;
  const gap = opt.gap || 2.5;
  const perRow = opt.perRow || 5;
  const capsule = dot * 2 + gap * 2;
  const pairs = Math.floor(n / 2);
  const colour = opt.colour || PLACE.T;

  for (let i = 0; i < pairs; i++) {
    const cx = x + (i % perRow) * (capsule + gap);
    const cy = y + Math.floor(i / perRow) * (dot + gap * 3);
    L.rrect(doc, cx, cy, capsule, dot + gap, (dot + gap) / 2, null, colour, 0.9);
    for (let k = 0; k < 2; k++) {
      doc.save().circle(cx + gap * 0.5 + dot / 2 + k * (dot + gap),
        cy + (dot + gap) / 2, dot / 2).fillColor(colour).fill().restore();
    }
  }
  if (n % 2) {
    const i = pairs;
    const cx = x + (i % perRow) * (capsule + gap);
    const cy = y + Math.floor(i / perRow) * (dot + gap * 3);
    L.rrect(doc, cx, cy, capsule, dot + gap, (dot + gap) / 2, null, C.RED, 1.1);
    doc.save().circle(cx + gap * 0.5 + dot / 2, cy + (dot + gap) / 2, dot / 2)
      .fillColor(C.RED).fill().restore();
  }
  const rows = Math.ceil(Math.ceil(n / 2) / perRow);
  return y + rows * (dot + gap * 3);
}

/** The 0 2 4 6 8 / 1 3 5 7 9 ones-digit reference band. */
function digitStrip(doc, x, y, w, digits, title, colour, o) {
  const opt = o || {};
  const h = opt.h || 22;
  L.rrect(doc, x, y, w, h, 3, colour === C.MILD ? PALE_GREEN : PALE_RED,
    colour, 1);
  L.bold(doc, title, x + 8, y + h / 2 - 4.5, 74,
    { size: 8, color: colour, nowrap: true });
  L.bold(doc, digits.join("  "), x + 86, y + h / 2 - 6, w - 96,
    { size: 12, color: C.CHALK, align: "center", nowrap: true });
  return y + h;
}

// -- Decimals ---------------------------------------------------------------

/** A whole bar cut into ten equal pieces, with `shaded` of them filled. */
function tenthsBar(doc, x, y, w, h, shaded, o) {
  const opt = o || {};
  const part = w / 10;
  for (let i = 0; i < 10; i++) {
    doc.save().rect(x + i * part, y, part, h)
      .fillColor(i < shaded ? (opt.fill || PLACE.t) : "#FFFFFF")
      .strokeColor(C.CHALK).lineWidth(0.8).fillAndStroke().restore();
  }
  if (opt.label) {
    L.bold(doc, opt.label, x, y + h + 3, w,
      { size: opt.labelSize || 8, align: "center" });
    return y + h + 14;
  }
  return y + h;
}

/** A ten by ten grid: whole columns are tenths, single cells are hundredths. */
function hundredthsGrid(doc, x, y, size, o) {
  const opt = o || {};
  const cell = size / 10;
  const tenths = opt.tenths || 0;
  const hundredths = opt.hundredths || 0;
  let filled = 0;
  for (let c = 0; c < 10; c++) {
    for (let r = 0; r < 10; r++) {
      let colour = "#FFFFFF";
      if (c < tenths) colour = opt.tenthFill || PLACE.t;
      else if (c === tenths && filled < hundredths) {
        colour = opt.hundredthFill || PLACE.h;
        filled += 1;
      }
      doc.save().rect(x + c * cell, y + r * cell, cell, cell)
        .fillColor(colour).strokeColor(C.RULE_SOFT).lineWidth(0.3)
        .fillAndStroke().restore();
    }
  }
  doc.save().rect(x, y, size, size).lineWidth(1).strokeColor(C.CHALK).stroke()
    .restore();
  if (opt.label) {
    L.bold(doc, opt.label, x - 14, y + size + 3, size + 28,
      { size: opt.labelSize || 8, align: "center" });
    return y + size + 14;
  }
  return y + size;
}

// -- Shared furniture -------------------------------------------------------

/** The First / Next / Then strip at the top of every sheet. */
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
  const h = opt.h || 24;
  L.rrect(doc, x, y, w, h, 4, PALE_GREEN, C.MILD, 1);
  L.bold(doc, "Word bank:", x + 8, y + h / 2 - 4, 58,
    { size: 8, color: C.MILD, nowrap: true });
  L.bold(doc, words.join("      "), x + 68, y + h / 2 - 5, w - 76,
    { size: 9, color: C.CHALK, nowrap: true });
  return y + h;
}

/** An empty box for a student to draw in, with a faint prompt. */
function drawBox(doc, x, y, w, h, label) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  if (label) L.ital(doc, label, x + 6, y + 5, w - 12, { size: 7, color: C.CHALK_SOFT });
  return y + h;
}

module.exports = {
  PLACE, PLACE_NAME, PALE_BLUE, PALE_GREEN, PALE_RED, placeColour,
  chart, chartWidth, chartRing, blockGroup, hundredBlock, tenBlock, onesBlock,
  thousandBlock, expander, renameRow, numeral, numberLine, linePointer,
  roundingLine, pairDots, digitStrip, tenthsBar, hundredthsGrid, stepsStrip,
  answerRule, wordBank, drawBox,
};
