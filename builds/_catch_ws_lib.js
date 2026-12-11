/**
 * CATCH-themed worksheet primitives (PDFKit), shared across CATCH units.
 *
 * Visual language is lifted from the CATCH deck:
 *   - gold rule over a chalkboard header band
 *   - CATCH wordmark in the brand letter colours
 *   - Mild / Core / Spicy heat badge matching the You Do slide gauges
 *   - worked example panel with the dark "set it out like this" header
 *
 * Colours are pdfkit hex strings WITH the leading '#'.
 */

const fs = require("fs");
const path = require("path");
const PDFDocument = require("pdfkit");

// -- Palette (sampled from the rendered deck) -------------------------------
const C = {
  CHALK: "#3D4844",
  CHALK_MID: "#5D6864",
  CHALK_SOFT: "#7C8783",
  GOLD: "#DEC139",
  CYAN: "#00B0F0",
  MILD: "#469947",
  CORE: "#B08600",
  SPICY: "#D8321F",
  ANSWER: "#4E8A3A",
  RED: "#D3231A",
  BLUE: "#1F77B4",
  LIGHTBLUE: "#DCE6F1",
  PINK: "#FD006A",
  CATCH_YELLOW: "#FFCD00",
  CATCH_BLUE: "#1B3FCB",
  CATCH_GREEN: "#009900",
  RULE: "#AEB6B3",
  RULE_SOFT: "#D2D8D6",
  PANEL: "#F1F4F3",
  WHITE: "#FFFFFF",
};

const TIER = {
  mild: { label: "MILD", color: C.MILD, fill: "#E9F3E9", level: 0 },
  core: { label: "CORE", color: C.CORE, fill: "#FFF6DA", level: 1 },
  spicy: { label: "SPICY", color: C.SPICY, fill: "#FBE9E6", level: 2 },
  key: { label: "ANSWERS", color: C.CHALK, fill: "#E7EAE9", level: 1 },
};

const PAGE = { W: 595.28, H: 841.89, M: 42 };
PAGE.CW = PAGE.W - 2 * PAGE.M;

const DEG = Math.PI / 180;

// -- Document ---------------------------------------------------------------

function fontFamily() {
  const cands = [
    { r: "C:/Windows/Fonts/arial.ttf", b: "C:/Windows/Fonts/arialbd.ttf", i: "C:/Windows/Fonts/ariali.ttf" },
    { r: "C:/Windows/Fonts/calibri.ttf", b: "C:/Windows/Fonts/calibrib.ttf", i: "C:/Windows/Fonts/calibrii.ttf" },
  ];
  return cands.find((f) => [f.r, f.b, f.i].every((p) => fs.existsSync(p))) || null;
}

function newDoc(title) {
  const doc = new PDFDocument({
    size: "A4", margin: PAGE.M, bufferPages: true,
    info: { Title: title, Author: "Diamond Creek East - CATCH Numeracy" },
  });
  const f = fontFamily();
  if (f) {
    doc.registerFont("Sans", f.r);
    doc.registerFont("Sans-Bold", f.b);
    doc.registerFont("Sans-Italic", f.i);
  } else {
    doc.registerFont("Sans", "Helvetica");
    doc.registerFont("Sans-Bold", "Helvetica-Bold");
    doc.registerFont("Sans-Italic", "Helvetica-Oblique");
  }
  // Everything on these sheets is positioned absolutely. Zero the top/bottom
  // margins so pdfkit never auto-paginates mid-layout.
  doc.page.margins.top = 0;
  doc.page.margins.bottom = 0;
  doc.font("Sans");
  return doc;
}

/**
 * Start a new page that behaves like the first one.
 *
 * `newDoc` zeroes the top/bottom margins, but pdfkit's addPage() rebuilds them
 * from the document options - so a second page silently auto-paginates as soon
 * as the footer is drawn. Always use this instead of doc.addPage().
 */
function newPage(doc) {
  doc.addPage();
  doc.page.margins.top = 0;
  doc.page.margins.bottom = 0;
  return doc;
}

function writeDoc(doc, filePath) {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  return new Promise((resolve, reject) => {
    const s = fs.createWriteStream(filePath);
    doc.pipe(s);
    doc.end();
    s.on("finish", resolve);
    s.on("error", reject);
  });
}

// -- Small text helpers -----------------------------------------------------

function txt(doc, s, x, y, w, opts) {
  const o = opts || {};
  doc.font(o.font || "Sans").fontSize(o.size || 10).fillColor(o.color || C.CHALK);
  doc.text(String(s), x, y, {
    width: w, align: o.align || "left",
    lineGap: o.lineGap == null ? 1 : o.lineGap, ellipsis: false,
    lineBreak: o.nowrap ? false : true,
  });
  return doc.y;
}

function bold(doc, s, x, y, w, opts) {
  return txt(doc, s, x, y, w, Object.assign({ font: "Sans-Bold" }, opts || {}));
}

function ital(doc, s, x, y, w, opts) {
  return txt(doc, s, x, y, w, Object.assign({ font: "Sans-Italic" }, opts || {}));
}

function measure(doc, s, w, opts) {
  const o = opts || {};
  doc.font(o.font || "Sans").fontSize(o.size || 10);
  return doc.heightOfString(String(s), { width: w, lineGap: o.lineGap == null ? 1 : o.lineGap });
}

function rrect(doc, x, y, w, h, r, fill, stroke, lw) {
  doc.save().roundedRect(x, y, w, h, r);
  if (fill && stroke) doc.fillColor(fill).strokeColor(stroke).lineWidth(lw || 1).fillAndStroke();
  else if (fill) doc.fillColor(fill).fill();
  else doc.strokeColor(stroke || C.RULE).lineWidth(lw || 1).stroke();
  doc.restore();
  return y + h;
}

/** A blank ruled answer line. */
function rule(doc, x, y, w, color, lw) {
  doc.save().moveTo(x, y).lineTo(x + w, y)
    .lineWidth(lw || 0.9).strokeColor(color || "#5A625F").stroke().restore();
}

/** n ruled lines for written working. Returns the y below the last line. */
function writingLines(doc, x, y, w, n, gap) {
  const g = gap || 22;
  for (let i = 0; i < n; i++) rule(doc, x, y + g * (i + 1), w, C.RULE);
  return y + g * n + 4;
}

/** An open box for students to show working. */
function workingBox(doc, x, y, w, h, label) {
  rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  if (label) ital(doc, label, x + 7, y + 5, w - 14, { size: 7.5, color: C.CHALK_SOFT });
  return y + h;
}

// -- Branding ---------------------------------------------------------------

/** CATCH wordmark in the deck's letter colours. Returns width drawn. */
function catchMark(doc, x, y, size) {
  const letters = [["C", C.PINK], ["A", C.CATCH_YELLOW], ["T", C.CATCH_BLUE],
    ["C", C.CATCH_GREEN], ["H", C.CATCH_GREEN]];
  doc.save().font("Sans-Bold").fontSize(size);
  let cx = x;
  letters.forEach((pair) => {
    doc.fillColor(pair[1]).text(pair[0], cx, y, { lineBreak: false });
    cx += doc.widthOfString(pair[0]) + size * 0.03;
  });
  doc.restore();
  return cx - x;
}

function arcPath(cx, cy, rOuter, a0, a1, rInner) {
  const pts = [];
  for (let a = a0; a <= a1; a += 3) pts.push([cx + rOuter * Math.cos(a * DEG), cy + rOuter * Math.sin(a * DEG)]);
  for (let a = a1; a >= a0; a -= 3) pts.push([cx + rInner * Math.cos(a * DEG), cy + rInner * Math.sin(a * DEG)]);
  return "M " + pts.map((p) => p[0].toFixed(2) + " " + p[1].toFixed(2)).join(" L ") + " Z";
}

/** Mild/Core/Spicy gauge dial, matching the You Do slide icons. */
function gauge(doc, cx, cy, r, level) {
  const segs = [[180, 240, C.MILD], [240, 300, "#FFCD00"], [300, 360, C.SPICY]];
  doc.save();
  segs.forEach((s, i) => {
    doc.path(arcPath(cx, cy, r, s[0], s[1], r * 0.45))
      .fillColor(i === level ? s[2] : "#D8DCDA").fill();
  });
  const ang = [210, 270, 330][level] * DEG;
  doc.moveTo(cx, cy)
    .lineTo(cx + r * 0.92 * Math.cos(ang), cy + r * 0.92 * Math.sin(ang))
    .lineWidth(Math.max(1, r * 0.11)).strokeColor(C.CHALK).stroke();
  doc.circle(cx, cy, r * 0.13).fillColor(C.CHALK).fill();
  doc.restore();
}

function roundedTopPath(x, y, w, h, r) {
  return "M " + (x + r) + " " + y + " L " + (x + w - r) + " " + y +
    " Q " + (x + w) + " " + y + " " + (x + w) + " " + (y + r) +
    " L " + (x + w) + " " + (y + h) + " L " + x + " " + (y + h) +
    " L " + x + " " + (y + r) + " Q " + x + " " + y + " " + (x + r) + " " + y + " Z";
}

/**
 * Full-width page header: gold rule, chalkboard band with CATCH mark + title,
 * then a subtitle strip carrying the tier badge. Returns y below the block.
 */
function header(doc, opts) {
  const o = opts;
  const x = o.x == null ? PAGE.M : o.x;
  const w = o.w == null ? PAGE.CW : o.w;
  let y = o.y == null ? PAGE.M : o.y;
  const t = TIER[o.tier] || TIER.core;
  const bandH = o.compact ? 32 : 46;

  doc.save().rect(x, y, w, 5).fillColor(C.GOLD).fill().restore();
  y += 5;
  doc.save().rect(x, y, w, bandH).fillColor(C.CHALK).fill().restore();

  const markSize = o.compact ? 14 : 20;
  const markW = catchMark(doc, x + 11, y + (bandH - markSize) / 2 - 1, markSize);

  const tx = x + 11 + markW + 13;
  const tw = w - (tx - x) - 11;
  const tSize = o.compact ? 12 : 16;
  const tH = measure(doc, o.title, tw, { size: tSize, font: "Sans-Bold" });
  bold(doc, o.title, tx, y + (bandH - tH) / 2, tw, { size: tSize, color: C.WHITE });
  y += bandH;

  const stripH = o.compact ? 20 : 26;
  doc.save().rect(x, y, w, stripH).fillColor(t.fill).fill()
    .rect(x, y, 4, stripH).fillColor(t.color).fill().restore();

  const badgeW = o.compact ? 70 : 84;
  const bx = x + w - badgeW - 6;
  const bh = stripH - 6;
  rrect(doc, bx, y + 3, badgeW, bh, bh / 2, C.WHITE, t.color, 1.1);
  const gr = bh * 0.40;
  gauge(doc, bx + 8 + gr, y + 3 + bh * 0.66, gr, t.level);
  const lblSize = o.compact ? 7.5 : 9;
  bold(doc, t.label, bx + 8 + gr * 2 + 3, y + 3 + bh / 2 - lblSize * 0.62,
    badgeW - gr * 2 - 14, { size: lblSize, color: t.color, align: "center" });

  if (o.subtitle) {
    const sSize = o.compact ? 8.5 : 10;
    bold(doc, o.subtitle, x + 12, y + stripH / 2 - sSize * 0.66, w - badgeW - 22,
      { size: sSize, color: C.CHALK });
  }
  return y + stripH + (o.compact ? 8 : 12);
}

/** Name / Date rules. */
function nameDate(doc, x, y, w) {
  bold(doc, "Name:", x, y, 40, { size: 9.5, color: C.CHALK });
  rule(doc, x + 36, y + 11, w * 0.46 - 36, "#5A625F");
  bold(doc, "Date:", x + w * 0.62, y, 34, { size: 9.5, color: C.CHALK });
  rule(doc, x + w * 0.62 + 31, y + 11, w * 0.38 - 31, "#5A625F");
  return y + 20;
}

/** Section heading with a coloured tab. */
function section(doc, label, x, y, w, color) {
  const col = color || C.CHALK;
  doc.save().rect(x, y + 1, 3.5, 12).fillColor(col).fill().restore();
  bold(doc, label, x + 9, y, w - 9, { size: 11, color: col });
  return y + 17;
}

/** Italic instruction line under a section heading. */
function instruction(doc, text, x, y, w) {
  const h = measure(doc, text, w, { size: 9, font: "Sans-Italic" });
  ital(doc, text, x, y, w, { size: 9, color: C.CHALK_MID });
  return y + h + 4;
}

/**
 * Worked example panel: dark header bar + panel, with draw(doc, ix, iy, iw, ih)
 * for the visual/steps inside.
 */
function workedPanel(doc, x, y, w, h, draw, title) {
  const barH = 19;
  rrect(doc, x, y, w, h, 5, "#FBFCFC", C.CHALK, 1.2);
  doc.save().path(roundedTopPath(x, y, w, barH, 5)).fillColor(C.CHALK).fill().restore();
  bold(doc, title || "Worked example - set it out like this", x + 10, y + 5, w - 20,
    { size: 9.5, color: C.WHITE });
  if (draw) draw(doc, x + 10, y + barH + 8, w - 20, h - barH - 16);
  return y + h;
}

/** The cyan callout bar from the deck. */
function callout(doc, text, x, y, w, h) {
  const hh = h || 20;
  rrect(doc, x, y, w, hh, 3, C.CYAN, C.CYAN, 1);
  bold(doc, text, x + 10, y + hh / 2 - 5.5, w - 20, { size: 10, color: C.WHITE, align: "center" });
  return y + hh;
}

function footer(doc, text, y) {
  const fy = y == null ? PAGE.H - PAGE.M + 4 : y;
  doc.save().rect(PAGE.M, fy, PAGE.CW, 2.5).fillColor(C.GOLD).fill().restore();
  txt(doc, text, PAGE.M, fy + 6, PAGE.CW, { size: 7.5, color: C.CHALK_SOFT, align: "center" });
}

/** Dashed cut line for two-up sheets. */
function cutLine(doc, y) {
  doc.save().moveTo(PAGE.M - 18, y).lineTo(PAGE.W - PAGE.M + 18, y)
    .dash(4, { space: 3 }).lineWidth(0.8).strokeColor(C.RULE).stroke().undash().restore();
  txt(doc, "cut here", PAGE.M - 18, y - 10, 46, { size: 6.5, color: C.CHALK_SOFT });
}

// -- Time visuals -----------------------------------------------------------

/**
 * Analogue clock.
 * opts: marks "minutes" | "fives" | null, numbers (default true),
 *       minuteNumbers (prints 5..55 outside), hands (default true),
 *       minute (null => hour hand only)
 */
function clock(doc, cx, cy, r, hour, minute, opts) {
  const o = opts || {};
  doc.save();
  doc.circle(cx, cy, r).lineWidth(o.lw || 1.8).strokeColor(C.CHALK)
    .fillColor(C.WHITE).fillAndStroke();

  const marks = o.marks === undefined ? "minutes" : o.marks;
  if (marks) {
    for (let m = 0; m < 60; m++) {
      const isHour = m % 5 === 0;
      if (marks === "fives" && !isHour) continue;
      const a = m * 6 * DEG;
      const ro = r * 0.95;
      const ri = isHour ? r * 0.855 : r * 0.90;
      doc.moveTo(cx + ro * Math.sin(a), cy - ro * Math.cos(a))
        .lineTo(cx + ri * Math.sin(a), cy - ri * Math.cos(a))
        .lineWidth(isHour ? 1.4 : 0.55).strokeColor(isHour ? C.CHALK : "#9AA3A0").stroke();
    }
  }

  if (o.numbers !== false) {
    const fs2 = Math.max(6.5, r * 0.26);
    doc.font("Sans-Bold").fontSize(fs2).fillColor(C.CHALK);
    for (let n = 1; n <= 12; n++) {
      const a = n * 30 * DEG;
      const nx = cx + r * 0.62 * Math.sin(a);
      const ny = cy - r * 0.62 * Math.cos(a);
      doc.text(String(n), nx - fs2, ny - fs2 * 0.58, { width: fs2 * 2, align: "center", lineBreak: false });
    }
  }

  if (o.minuteNumbers) {
    const fs3 = Math.max(5.5, r * 0.195);
    doc.font("Sans").fontSize(fs3).fillColor(C.BLUE);
    for (let n = 0; n < 12; n++) {
      const a = n * 30 * DEG;
      const nx = cx + r * 1.24 * Math.sin(a);
      const ny = cy - r * 1.24 * Math.cos(a);
      doc.text(String(n * 5), nx - fs3 * 1.3, ny - fs3 * 0.58,
        { width: fs3 * 2.6, align: "center", lineBreak: false });
    }
  }

  if (o.hands !== false && hour != null) {
    const ha = ((hour % 12) + (minute || 0) / 60) * 30 * DEG;
    doc.moveTo(cx, cy).lineTo(cx + r * 0.46 * Math.sin(ha), cy - r * 0.46 * Math.cos(ha))
      .lineWidth(Math.max(2, r * 0.10)).lineCap("round").strokeColor(C.CHALK).stroke();
    if (minute != null) {
      const ma = minute * 6 * DEG;
      doc.moveTo(cx, cy).lineTo(cx + r * 0.76 * Math.sin(ma), cy - r * 0.76 * Math.cos(ma))
        .lineWidth(Math.max(1.4, r * 0.065)).lineCap("round").strokeColor(C.RED).stroke();
    }
    doc.circle(cx, cy, Math.max(1.6, r * 0.07)).fillColor(C.CHALK).fill();
  }
  doc.restore();
  doc.font("Sans");
}

/** Digital time readout box (chalkboard green LED look). */
function digital(doc, x, y, w, h, text, opts) {
  const o = opts || {};
  rrect(doc, x, y, w, h, 3, o.fill || "#1E2A26", o.stroke || C.CHALK, 1);
  const s = o.size || h * 0.56;
  doc.font("Sans-Bold").fontSize(s).fillColor(o.color || "#7CE87C");
  doc.text(String(text), x, y + (h - s * 1.05) / 2, { width: w, align: "center", lineBreak: false });
  doc.font("Sans");
  return y + h;
}

/** Blank digital box for students to fill in. */
function digitalBlank(doc, x, y, w, h, opts) {
  const o = opts || {};
  rrect(doc, x, y, w, h, 3, "#FFFFFF", C.CHALK, 1.2);
  const s = o.size || h * 0.52;
  doc.font("Sans-Bold").fontSize(s).fillColor(C.CHALK_SOFT);
  doc.text(o.text || "__ : __", x, y + (h - s * 1.05) / 2, { width: w, align: "center", lineBreak: false });
  doc.font("Sans");
  return y + h;
}

/**
 * Unit conversion ladder rows: { from, to, op, blank }
 */
function unitLadder(doc, x, y, w, rows, opts) {
  const o = opts || {};
  const rowH = o.rowH || 30;
  const gap = o.gap || 8;
  const arrowW = o.arrowW || 62;
  const boxW = (w - arrowW - 12) / 2;
  let cy = y;
  rows.forEach((r) => {
    rrect(doc, x, cy, boxW, rowH, 4, C.LIGHTBLUE, C.BLUE, 1);
    bold(doc, r.from, x + 4, cy + rowH / 2 - (o.size || 10) * 0.66, boxW - 8,
      { size: o.size || 10, color: C.CHALK, align: "center" });

    const ax = x + boxW + 6;
    doc.save().moveTo(ax, cy + rowH / 2).lineTo(ax + arrowW - 8, cy + rowH / 2)
      .lineWidth(1.4).strokeColor(C.RED).stroke();
    doc.moveTo(ax + arrowW, cy + rowH / 2).lineTo(ax + arrowW - 8, cy + rowH / 2 - 4)
      .lineTo(ax + arrowW - 8, cy + rowH / 2 + 4).fillColor(C.RED).fill().restore();
    bold(doc, r.op, ax - 4, cy + rowH / 2 - 15, arrowW + 8, { size: 8.5, color: C.RED, align: "center" });

    const rx = x + boxW + arrowW + 12;
    rrect(doc, rx, cy, boxW, rowH, 4, r.blank ? "#FFFFFF" : C.LIGHTBLUE,
      r.blank ? C.CHALK : C.BLUE, r.blank ? 1.2 : 1);
    bold(doc, r.to, rx + 4, cy + rowH / 2 - (o.size || 10) * 0.66, boxW - 8,
      { size: o.size || 10, color: r.blank ? C.CHALK_SOFT : C.CHALK, align: "center" });
    cy += rowH + gap;
  });
  return cy - gap;
}

/**
 * am / pm day bar. events: [{ at: 0..1, label, color }]
 */
function dayBar(doc, x, y, w, h, opts) {
  const o = opts || {};
  const half = w / 2;
  rrect(doc, x, y, half, h, 0, "#DCE6F1", C.CHALK, 1);
  rrect(doc, x + half, y, half, h, 0, "#44557A", C.CHALK, 1);
  bold(doc, "am   morning", x, y + h / 2 - 5, half, { size: 8.5, color: C.CHALK, align: "center" });
  bold(doc, "pm   afternoon and night", x + half, y + h / 2 - 5, half,
    { size: 8.5, color: C.WHITE, align: "center" });

  const ticks = [[0, "12 am\nmidnight"], [0.5, "12 pm\nmidday"], [1, "12 am\nmidnight"]];
  ticks.forEach((t) => {
    const tx = x + w * t[0];
    doc.save().moveTo(tx, y - 4).lineTo(tx, y + h + 4).lineWidth(1).strokeColor(C.CHALK).stroke().restore();
    txt(doc, t[1], tx - 26, y + h + 6, 52, { size: 6.8, color: C.CHALK_MID, align: "center", lineGap: 0 });
  });

  (o.events || []).forEach((e) => {
    const ex = x + w * e.at;
    const col = e.color || C.PINK;
    doc.save().moveTo(ex, y - 9).lineTo(ex, y + h * 0.3).lineWidth(1.3).strokeColor(col).stroke();
    doc.moveTo(ex, y + h * 0.3).lineTo(ex - 4, y + h * 0.3 - 7)
      .lineTo(ex + 4, y + h * 0.3 - 7).fillColor(col).fill().restore();
    bold(doc, e.label, ex - 32, y - 20, 64, { size: 7.5, color: col, align: "center" });
  });
  return y + h + 20;
}

/**
 * Elapsed-time number line with labelled jump arcs.
 * stops: ["2:00", "3:00", "3:30"]   jumps: [{ from, to, label }] (stop indices)
 * opts.blankJumps => empty label boxes for students.
 */
function jumpLine(doc, x, y, w, stops, jumps, opts) {
  const o = opts || {};
  const n = stops.length;
  const px = (i) => x + (w * i) / (n - 1);

  doc.save().moveTo(x, y).lineTo(x + w, y).lineWidth(1.4).strokeColor(C.CHALK).stroke();
  doc.moveTo(x + w + 8, y).lineTo(x + w, y - 4).lineTo(x + w, y + 4).fillColor(C.CHALK).fill().restore();

  stops.forEach((s, i) => {
    doc.save().moveTo(px(i), y - 5).lineTo(px(i), y + 5).lineWidth(1.4).strokeColor(C.CHALK).stroke().restore();
    if (s) bold(doc, s, px(i) - 30, y + 8, 60, { size: o.size || 8.5, color: C.CHALK, align: "center" });
    else rule(doc, px(i) - 20, y + 18, 40, C.CHALK);
  });

  (jumps || []).forEach((j) => {
    const a = px(j.from), b = px(j.to);
    const mid = (a + b) / 2;
    const rise = o.rise || 22;
    doc.save().moveTo(a, y - 2)
      .bezierCurveTo(a, y - rise, b, y - rise, b, y - 2)
      .lineWidth(1.3).strokeColor(C.BLUE).stroke();
    doc.moveTo(b, y - 1).lineTo(b - 4.5, y - 8).lineTo(b + 2.5, y - 8).fillColor(C.BLUE).fill().restore();
    if (j.label) {
      bold(doc, j.label, mid - 34, y - rise - 11, 68, { size: o.size || 8.5, color: C.BLUE, align: "center" });
    } else {
      rrect(doc, mid - 24, y - rise - 14, 48, 14, 3, "#FFFFFF", C.BLUE, 1);
    }
  });
  return y + 24;
}

/** Duration bar with start / finish end caps. */
function gapBar(doc, x, y, w, h, startLabel, finishLabel, midLabel) {
  const capW = Math.min(70, w * 0.26);
  rrect(doc, x, y, capW, h, 3, C.LIGHTBLUE, C.BLUE, 1);
  rrect(doc, x + w - capW, y, capW, h, 3, C.LIGHTBLUE, C.BLUE, 1);
  bold(doc, startLabel, x, y + h / 2 - 5, capW, { size: 8.5, color: C.CHALK, align: "center" });
  bold(doc, finishLabel, x + w - capW, y + h / 2 - 5, capW, { size: 8.5, color: C.CHALK, align: "center" });
  const ax = x + capW + 4;
  const aw = w - 2 * capW - 8;
  doc.save().moveTo(ax + 5, y + h / 2).lineTo(ax + aw - 5, y + h / 2)
    .lineWidth(1.3).strokeColor(C.RED).stroke();
  doc.moveTo(ax, y + h / 2).lineTo(ax + 6, y + h / 2 - 4).lineTo(ax + 6, y + h / 2 + 4).fillColor(C.RED).fill();
  doc.moveTo(ax + aw, y + h / 2).lineTo(ax + aw - 6, y + h / 2 - 4).lineTo(ax + aw - 6, y + h / 2 + 4).fillColor(C.RED).fill();
  doc.restore();
  if (midLabel) bold(doc, midLabel, ax, y + h / 2 - 17, aw, { size: 8, color: C.RED, align: "center" });
  return y + h;
}

module.exports = {
  C, TIER, PAGE, DEG, newDoc, newPage, writeDoc, txt, bold, ital, measure,
  rrect, rule,
  writingLines, workingBox, catchMark, gauge, header, nameDate, section, instruction,
  workedPanel, callout, footer, cutLine, clock, digital, digitalBlank, unitLadder,
  dayBar, jumpLine, gapBar,
};
