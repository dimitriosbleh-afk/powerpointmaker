/**
 * Angle visuals for the Term 4 Week 1 CATCH worksheets (PDFKit).
 *
 * The paper twins of builds/_ang_vis.py: the angle figure itself, turn dials,
 * the folded right-angle tester, the naming ladder and a protractor. Built on
 * _catch_ws_lib.js furniture so the sheets read as part of the deck.
 *
 * Same angle convention as the deck: `base` is the direction of the first arm
 * in degrees anticlockwise from east, `size` is how far the second arm opens
 * anticlockwise from it. PDF y grows downward, so the sine is subtracted.
 *
 * Every helper is absolutely positioned and returns the y below what it drew.
 */

const L = require("./_catch_ws_lib.js");

const { C, DEG } = L;

const ARM = "#2E3A36";
const SECTOR = "#F4C48A";
const SECTOR_EDGE = "#E8711C";
const RIGHT_MARK = "#D8321F";
const KRAFT = "#E7D7B8";
const PALE_BLUE = "#E8F1F8";
const PALE_GREEN = "#EAF4E6";

const NAMES = ["acute", "right", "obtuse", "straight", "reflex", "revolution"];

function pt(cx, cy, r, deg) {
  return [cx + r * Math.cos(deg * DEG), cy - r * Math.sin(deg * DEG)];
}

/** Bounding box of a unit-radius figure, so a card can scale it to fit. */
function bounds(base, size) {
  const xs = [0];
  const ys = [0];
  [base, base + size].forEach((d) => {
    xs.push(Math.cos(d * DEG));
    ys.push(-Math.sin(d * DEG));
  });
  [0, 90, 180, 270].forEach((card) => {
    if (((card - base) % 360 + 360) % 360 <= size) {
      xs.push(Math.cos(card * DEG));
      ys.push(-Math.sin(card * DEG));
    }
  });
  return [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
}

function sectorPath(doc, cx, cy, r, base, size) {
  doc.moveTo(cx, cy);
  const steps = Math.max(8, Math.round(Math.abs(size) / 4) + 4);
  for (let i = 0; i <= steps; i++) {
    const p = pt(cx, cy, r, base + (size * i) / steps);
    doc.lineTo(p[0], p[1]);
  }
  doc.closePath();
}

function arcStroke(doc, cx, cy, r, base, size, color, lw) {
  const steps = Math.max(8, Math.round(Math.abs(size) / 4) + 4);
  doc.save();
  const first = pt(cx, cy, r, base);
  doc.moveTo(first[0], first[1]);
  for (let i = 1; i <= steps; i++) {
    const p = pt(cx, cy, r, base + (size * i) / steps);
    doc.lineTo(p[0], p[1]);
  }
  doc.lineWidth(lw || 1.3).strokeColor(color || SECTOR_EDGE).stroke().restore();
}

function ray(doc, cx, cy, r, deg, color, lw) {
  const p = pt(cx, cy, r, deg);
  doc.save().moveTo(cx, cy).lineTo(p[0], p[1])
    .lineWidth(lw || 2.2).strokeColor(color || ARM).stroke().restore();
}

/** The little square drawn in the corner of a right angle. */
function rightAngleSquare(doc, cx, cy, base, size, color) {
  const s = size || 9;
  const a = pt(cx, cy, s, base);
  const b = pt(cx, cy, s, base + 90);
  const corner = [a[0] + b[0] - cx, a[1] + b[1] - cy];
  doc.save().moveTo(a[0], a[1]).lineTo(corner[0], corner[1]).lineTo(b[0], b[1])
    .lineWidth(1.4).strokeColor(color || RIGHT_MARK).stroke().restore();
}

/**
 * One angle at a vertex.
 * o: { shade, arc, square, label, labelSize, fill, arcR, armColor, armWidth,
 *      armLabels }
 */
function angleFigure(doc, cx, cy, r, base, size, o) {
  const opt = o || {};
  const square = opt.square == null ? Math.abs(size - 90) < 0.5 : opt.square;

  if (opt.shade !== false) {
    doc.save();
    sectorPath(doc, cx, cy, r, base, size);
    doc.fillColor(opt.fill || SECTOR).fill().restore();
  }
  ray(doc, cx, cy, r, base, opt.armColor, opt.armWidth);
  ray(doc, cx, cy, r, base + size, opt.armColor, opt.armWidth);

  if (square) {
    rightAngleSquare(doc, cx, cy, base, Math.min(10, r * 0.30));
  } else if (opt.arc !== false) {
    arcStroke(doc, cx, cy, opt.arcR || Math.min(13, r * 0.34), base, size);
  }

  doc.save().circle(cx, cy, 2.4).fillColor(opt.armColor || ARM).fill().restore();

  if (opt.label) {
    const lp = pt(cx, cy, opt.labelR || Math.max(20, r * 0.55),
      base + size / 2);
    L.bold(doc, opt.label, lp[0] - 26, lp[1] - 5, 52,
      { size: opt.labelSize || 8, color: SECTOR_EDGE, align: "center",
        nowrap: true });
  }
  return cy + r;
}

/** The 90 degree paper tester laid into an angle, corner on the vertex. */
function testerOn(doc, cx, cy, r, base, o) {
  const opt = o || {};
  const reach = opt.reach || r * 0.78;
  // Translucent, so the angle underneath shows whether the tester covers it or
  // sits inside it.
  doc.save();
  sectorPath(doc, cx, cy, reach, base, 90);
  doc.fillOpacity(0.58).fillColor(KRAFT).fill();
  doc.restore();
  doc.save();
  sectorPath(doc, cx, cy, reach, base, 90);
  doc.strokeColor(C.CHALK).lineWidth(0.8).stroke();
  doc.restore();
  rightAngleSquare(doc, cx, cy, base, reach * 0.30);
  if (opt.label !== false) {
    const lp = pt(cx, cy, reach * 0.60, base + 45);
    L.bold(doc, "tester", lp[0] - 20, lp[1] - 4, 40,
      { size: 6.5, color: C.CHALK, align: "center", nowrap: true });
  }
  return cy;
}

/**
 * A bordered card holding one angle, scaled to fit whatever room the title and
 * answer rule leave.
 * o: { title, answer (rule label), tint, edge, square, tester, shade }
 */
function angleBox(doc, x, y, w, h, base, size, o) {
  const opt = o || {};
  L.rrect(doc, x, y, w, h, 4, opt.tint || "#FFFFFF", opt.edge || C.RULE, 1);
  let top = y + 5;
  if (opt.title) {
    L.bold(doc, opt.title, x + 5, top, w - 10,
      { size: opt.titleSize || 8.5, align: "center" });
    top += 12;
  }
  const bottom = y + h - (opt.answer ? 22 : 6);
  const bb = bounds(base, size);
  const spanX = Math.max(bb[2] - bb[0], 0.2);
  const spanY = Math.max(bb[3] - bb[1], 0.2);
  const pad = 8;
  const r = Math.min((w - 2 * pad) / spanX, (bottom - top - 4) / spanY);
  const cx = x + pad + (w - 2 * pad - spanX * r) / 2 - bb[0] * r;
  const cy = top + 2 + (bottom - top - 4 - spanY * r) / 2 - bb[1] * r;

  angleFigure(doc, cx, cy, r, base, size,
    { square: opt.square, shade: opt.shade });
  if (opt.tester) testerOn(doc, cx, cy, r, base, { reach: r * 0.72 });

  if (opt.answer) {
    L.bold(doc, opt.answer, x + 7, y + h - 19, 44, { size: 7.5, nowrap: true });
    L.rule(doc, x + 7 + (opt.answerIndent || 44), y + h - 9,
      w - 16 - (opt.answerIndent || 44), "#5A625F");
  }
  return y + h;
}

/** A curved turn arrow: a band from `base` sweeping `span` degrees clockwise. */
function turnArrow(doc, cx, cy, r, base, span, o) {
  const opt = o || {};
  const band = opt.band || 6;
  const end = base - span;
  doc.save();
  const steps = Math.max(10, Math.round(span / 4));
  let p = pt(cx, cy, r, base);
  doc.moveTo(p[0], p[1]);
  for (let i = 1; i <= steps; i++) {
    p = pt(cx, cy, r, base - (span * i) / steps);
    doc.lineTo(p[0], p[1]);
  }
  for (let i = steps; i >= 0; i--) {
    p = pt(cx, cy, r - band, base - (span * i) / steps);
    doc.lineTo(p[0], p[1]);
  }
  doc.closePath().fillColor(opt.color || C.RED).fill().restore();

  // Arrowhead: a triangle on the mid-radius, pointing the way of travel.
  const mid = r - band / 2;
  const tip = pt(cx, cy, mid, end - 5);
  const backA = pt(cx, cy, r + 1.5, end + 4);
  const backB = pt(cx, cy, r - band - 1.5, end + 4);
  doc.save().moveTo(tip[0], tip[1]).lineTo(backA[0], backA[1])
    .lineTo(backB[0], backB[1]).closePath()
    .fillColor(opt.color || C.RED).fill().restore();
  return cy + r;
}

/**
 * A turn dial: face, a grey start ray straight up, and the turn in red.
 * o: { fraction, blank (draw the face and start ray only), label }
 */
function turnDial(doc, cx, cy, r, fraction, o) {
  const opt = o || {};
  doc.save().circle(cx, cy, r).lineWidth(1.2).strokeColor(C.CHALK).stroke()
    .restore();
  [0, 90, 180, 270].forEach((deg) => {
    const a = pt(cx, cy, r * 0.90, deg);
    const b = pt(cx, cy, r, deg);
    doc.save().moveTo(a[0], a[1]).lineTo(b[0], b[1])
      .lineWidth(0.7).strokeColor(C.RULE).stroke().restore();
  });
  ray(doc, cx, cy, r, 90, C.CHALK, 2.0);
  doc.save().circle(cx, cy, 2.4).fillColor(C.CHALK).fill().restore();

  if (!opt.blank && fraction > 0) {
    const span = Math.min(360 * fraction, 330);
    turnArrow(doc, cx, cy, r * 0.70, 90, span, { band: r * 0.20 });
    const finish = fraction >= 1 ? 90 : 90 - 360 * fraction;
    ray(doc, cx, cy, r, finish, C.RED, 2.0);
  }
  if (opt.label) {
    L.bold(doc, opt.label, cx - r - 20, cy + r + 4, 2 * r + 40,
      { size: opt.labelSize || 8, color: C.RED, align: "center" });
    return cy + r + 18;
  }
  return cy + r + 3;
}

/** The folded-paper right-angle tester, drawn as the square before it is used. */
function tester(doc, x, y, size, label) {
  L.rrect(doc, x, y, size, size, 2, KRAFT, C.CHALK, 1);
  doc.save().moveTo(x, y + size / 2).lineTo(x + size, y + size / 2)
    .moveTo(x + size / 2, y).lineTo(x + size / 2, y + size)
    .dash(3, { space: 2 }).lineWidth(0.7).strokeColor(C.RULE_SOFT).stroke()
    .undash().restore();
  rightAngleSquare(doc, x, y + size, 0, size * 0.26);
  if (label) {
    L.bold(doc, label, x - 14, y + size + 4, size + 28,
      { size: 7, color: C.CHALK, align: "center" });
    return y + size + 15;
  }
  return y + size + 3;
}

/** The six angle names with a small figure each - the scaffold's reference. */
function nameStrip(doc, x, y, w, o) {
  const opt = o || {};
  const h = opt.h || 54;
  const cell = w / 6;
  L.rrect(doc, x, y, w, h, 4, PALE_BLUE, C.BLUE, 1);
  const shapes = [[12, 42], [0, 90], [10, 128], [0, 180], [0, 245], [90, 359]];
  NAMES.forEach((name, i) => {
    const cx = x + cell * i + cell / 2;
    L.bold(doc, name, x + cell * i, y + 4, cell,
      { size: 7, color: C.CHALK, align: "center" });
    const bb = bounds(shapes[i][0], shapes[i][1]);
    const r = Math.min((cell - 12) / Math.max(bb[2] - bb[0], 0.2),
      (h - 22) / Math.max(bb[3] - bb[1], 0.2));
    const fx = cx - (bb[0] + bb[2]) / 2 * r;
    const fy = y + 15 + (h - 20 - (bb[3] - bb[1]) * r) / 2 - bb[1] * r;
    angleFigure(doc, fx, fy, r, shapes[i][0], shapes[i][1],
      { armWidth: 1.4, arcR: Math.min(5, r * 0.34) });
  });
  return y + h;
}

/** Half-circle protractor, 0 at the left. `arm` draws the angle measured. */
function protractor(doc, cx, cy, r, o) {
  const opt = o || {};
  doc.save();
  sectorPath(doc, cx, cy, r, 0, 180);
  doc.fillColor(PALE_BLUE).strokeColor(C.BLUE).lineWidth(1.1).fillAndStroke();
  doc.restore();
  doc.save().moveTo(cx - r, cy).lineTo(cx + r, cy)
    .lineWidth(1.2).strokeColor(C.BLUE).stroke().restore();

  if (opt.arm != null) {
    ray(doc, cx, cy, r * 1.18, 180, ARM, 2.0);
    ray(doc, cx, cy, r * 1.18, 180 - opt.arm, C.RED, 2.0);
    arcStroke(doc, cx, cy, r * 1.08, 180 - opt.arm, opt.arm, C.RED, 1.1);
  }
  // A small protractor cannot carry seven numbers without them touching, so it
  // keeps only the three a student reads off. Every pad goes down before any
  // number, or a later pad clips the number beside it.
  const step = r < 42 ? 90 : 30;
  const labelled = [];
  for (let deg = 0; deg <= 180; deg += 5) {
    const tickMajor = deg % 30 === 0;
    const a = pt(cx, cy, r * (tickMajor ? 0.84 : 0.92), deg);
    const b = pt(cx, cy, r * 0.985, deg);
    doc.save().moveTo(a[0], a[1]).lineTo(b[0], b[1])
      .lineWidth(tickMajor ? 1.0 : 0.5).strokeColor(tickMajor ? C.BLUE : C.RULE)
      .stroke().restore();
    if (deg % step === 0) {
      const lp = pt(cx, cy, r * 0.68, deg);
      const lift = deg === 0 || deg === 180 ? 8 : 0;
      labelled.push([lp[0], lp[1] - lift, String(180 - deg)]);
    }
  }
  labelled.forEach((l) => {
    doc.save().rect(l[0] - 10, l[1] - 5, 20, 10).fillColor(PALE_BLUE).fill()
      .restore();
  });
  labelled.forEach((l) => {
    L.bold(doc, l[2], l[0] - 14, l[1] - 4, 28,
      { size: 6, color: C.BLUE, align: "center", nowrap: true });
  });
  doc.save().circle(cx, cy, 2).fillColor(opt.arm != null ? C.RED : C.BLUE)
    .fill().restore();
  if (opt.reading) {
    L.bold(doc, opt.reading, cx - 60, cy + 8, 120,
      { size: 10.5, color: C.ANSWER, align: "center" });
    return cy + 22;
  }
  return cy + 6;
}

/**
 * A closed shape from `points`, with an arc at each marked vertex.
 * The interior opening is chosen by a point-in-polygon test, so the winding
 * order of the points does not matter.
 */
function polygon(doc, points, o) {
  const opt = o || {};
  const n = points.length;
  doc.save();
  doc.moveTo(points[0][0], points[0][1]);
  for (let i = 1; i < n; i++) doc.lineTo(points[i][0], points[i][1]);
  doc.closePath().lineWidth(opt.lw || 1.8).strokeColor(opt.edge || C.BLUE)
    .stroke().restore();

  const inside = (px, py) => {
    let hit = false;
    for (let i = 0, j = n - 1; i < n; j = i++) {
      const [xi, yi] = points[i];
      const [xj, yj] = points[j];
      if ((yi > py) !== (yj > py)
        && px < ((xj - xi) * (py - yi)) / (yj - yi) + xi) hit = !hit;
    }
    return hit;
  };

  Object.keys(opt.marked || {}).forEach((key) => {
    const index = Number(key);
    const [px, py] = points[index];
    const [ax, ay] = points[(index - 1 + n) % n];
    const [bx, by] = points[(index + 1) % n];
    const aDeg = ((Math.atan2(-(ay - py), ax - px) / DEG) % 360 + 360) % 360;
    const bDeg = ((Math.atan2(-(by - py), bx - px) / DEG) % 360 + 360) % 360;
    let start = bDeg;
    let span = ((aDeg - bDeg) % 360 + 360) % 360;
    const mid = pt(px, py, 4, start + span / 2);
    if (!inside(mid[0], mid[1])) { start = aDeg; span = 360 - span; }

    const arcR = opt.arcR || 11;
    if (Math.abs(span - 90) < 1.5) rightAngleSquare(doc, px, py, start, arcR);
    else arcStroke(doc, px, py, arcR, start, span);

    const caption = opt.marked[key];
    if (caption) {
      const lp = pt(px, py, arcR + (opt.labelGap || 16), start + span / 2);
      L.bold(doc, caption, lp[0] - 26, lp[1] - 4, 52,
        { size: 7, color: SECTOR_EDGE, align: "center", nowrap: true });
    }
  });

  if (opt.label) {
    const xs = points.map((p) => p[0]);
    const ys = points.map((p) => p[1]);
    L.bold(doc, opt.label, Math.min(...xs) - 20,
      Math.max(...ys) + 5, Math.max(...xs) - Math.min(...xs) + 40,
      { size: 7.5, color: C.CHALK, align: "center" });
    return Math.max(...ys) + 16;
  }
  return Math.max(...points.map((p) => p[1]));
}

/**
 * A clock face with the minute hand on 12 and NO hour hand, for "draw an hour
 * hand so the clock shows..." questions. `L.clock` couples the two hands, so
 * the face is drawn handless and the minute hand added here.
 */
function clockNoHour(doc, cx, cy, r) {
  L.clock(doc, cx, cy, r, null, null, { marks: "fives", hands: false });
  doc.save().moveTo(cx, cy).lineTo(cx, cy - r * 0.76)
    .lineWidth(Math.max(1.4, r * 0.065)).lineCap("round").strokeColor(C.RED)
    .stroke().restore();
  doc.save().circle(cx, cy, Math.max(1.6, r * 0.07)).fillColor(C.CHALK).fill()
    .restore();
  // The minute hand reaches r*0.76 and the numerals sit at r*0.62, so the hand
  // crosses the 12. Repaint that one numeral on a pad so it stays readable.
  const fs = Math.max(6.5, r * 0.26);
  doc.save().rect(cx - fs * 0.9, cy - r * 0.62 - fs * 0.62, fs * 1.8, fs * 1.25)
    .fillColor(C.WHITE).fill().restore();
  doc.save().font("Sans-Bold").fontSize(fs).fillColor(C.CHALK)
    .text("12", cx - fs, cy - r * 0.62 - fs * 0.58,
      { width: fs * 2, align: "center", lineBreak: false }).restore();
  doc.font("Sans");
  return cy + r;
}


/** An empty box for a student to draw an angle in, with a faint prompt. */
function drawBox(doc, x, y, w, h, label) {
  L.rrect(doc, x, y, w, h, 4, "#FFFFFF", C.RULE, 1);
  if (label) {
    L.ital(doc, label, x + 6, y + 5, w - 12,
      { size: 7, color: C.CHALK_SOFT });
  }
  return y + h;
}


/** The First / Next / Then strip used at the top of every sheet. */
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

/** A word bank of the names a Mild set may choose from. */
function wordBank(doc, x, y, w, words, o) {
  const opt = o || {};
  const h = opt.h || 26;
  L.rrect(doc, x, y, w, h, 4, PALE_GREEN, C.MILD, 1);
  L.bold(doc, "Word bank:", x + 8, y + h / 2 - 4.5, 58,
    { size: 8, color: C.MILD, nowrap: true });
  L.bold(doc, words.join("      "), x + 68, y + h / 2 - 5, w - 76,
    { size: 9, color: C.CHALK, nowrap: true });
  return y + h;
}

module.exports = {
  ARM, SECTOR, SECTOR_EDGE, RIGHT_MARK, KRAFT, PALE_BLUE, PALE_GREEN, NAMES,
  pt, bounds, angleFigure, testerOn, angleBox, turnArrow, turnDial, tester,
  nameStrip, protractor, polygon, stepsStrip, answerRule, wordBank,
  clockNoHour, drawBox,
  rightAngleSquare,
};
