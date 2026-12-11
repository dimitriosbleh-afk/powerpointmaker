"use strict";

/*
 * Shared visual helpers for the Year 3/4 "Measurement: Mass" unit.
 *
 * PptxGenJS slide helpers (draw straight onto a slide object) plus matching
 * PDFKit helpers (draw onto a pdf-helpers `doc`) so worksheets and scaffolds
 * show the SAME instructional visuals as the slides.
 *
 * Every helper takes explicit coordinates (inches for slides, points for PDFs)
 * and an opts object carrying theme pieces (C, FONT_B, FONT_H) so the module
 * stays decoupled from any one theme.
 */

const D2R = Math.PI / 180;

/* ============================================================ */
/*  PptxGenJS slide helpers                                     */
/* ============================================================ */

// A straight line between two arbitrary points. PptxGenJS draws a "line"
// shape along the bounding-box diagonal (top-left -> bottom-right by
// default); flipV swaps to the other diagonal so "/" segments render right.
function seg(slide, x1, y1, x2, y2, lineOpts) {
  const x = Math.min(x1, x2);
  const y = Math.min(y1, y2);
  const w = Math.abs(x2 - x1);
  const h = Math.abs(y2 - y1);
  const flipV = (x2 - x1) * (y2 - y1) < 0;
  slide.addShape("line", { x, y, w, h, flipV, line: lineOpts });
}

// Horizontal labelled scale (number-line style) with major (labelled) ticks,
// optional minor (unmarked) ticks, and a downward pointer at `value`.
// The hero teaching visual for reading marked AND unmarked units.
function drawScaleStrip(slide, x, y, w, opts) {
  const o = opts || {};
  const C = o.C, FONT_B = o.FONT_B;
  const min = o.min || 0, max = o.max;
  const majorStep = o.majorStep, minorPer = o.minorPer || 0;
  const span = max - min;
  const vx = (v) => x + ((v - min) / span) * w;
  const axis = o.axisColor || C.CHARCOAL;
  const intervals = Math.max(1, Math.round(span / majorStep));
  const spacing = w / intervals; // inches between labelled marks
  const labelBoxW = Math.min(1.1, spacing * 0.96);
  let labelSize = o.labelSize || 12;
  if (labelBoxW < 0.62) labelSize = Math.min(labelSize, 10);

  slide.addShape("line", { x, y, w, h: 0, line: { color: axis, width: 2.5 } });

  for (let v = min; v <= max + 1e-9; v += majorStep) {
    const tx = vx(v);
    slide.addShape("line", { x: tx, y: y - 0.18, w: 0, h: 0.18, line: { color: axis, width: 2.5 } });
    slide.addText(o.labelFmt ? o.labelFmt(v) : String(v), {
      x: tx - labelBoxW / 2, y: y + 0.06, w: labelBoxW, h: 0.28,
      fontSize: labelSize, fontFace: FONT_B, color: C.CHARCOAL,
      align: "center", bold: true, margin: 0,
    });
    if (minorPer > 1 && v < max - 1e-9) {
      for (let k = 1; k < minorPer; k++) {
        const mx = vx(v + (k * majorStep) / minorPer);
        slide.addShape("line", { x: mx, y: y - 0.10, w: 0, h: 0.10, line: { color: o.tickColor || C.MUTED, width: 1.25 } });
      }
    }
  }

  // Unit label sits just past the right end — only when it fits on-slide.
  if (o.unit && x + w + 0.7 <= 10) {
    slide.addText(o.unit, {
      x: x + w + 0.06, y: y - 0.17, w: 0.6, h: 0.3,
      fontSize: labelSize, fontFace: FONT_B, color: C.MUTED,
      bold: true, valign: "middle", margin: 0,
    });
  }

  if (o.value != null) {
    const px = vx(o.value);
    const pc = o.pointerColor || C.ALERT;
    slide.addShape("line", { x: px, y: y - 0.64, w: 0, h: 0.52, line: { color: pc, width: 2.5 } });
    slide.addShape("triangle", {
      x: px - 0.11, y: y - 0.32, w: 0.22, h: 0.22,
      fill: { color: pc }, line: { color: pc, width: 1 }, rotate: 180,
    });
  }
}

// Circular kitchen-scale dial. Sweep runs clockwise from `startDeg` to
// `endDeg` measured from the top (12 o'clock). Needle points at `value`.
function drawDial(slide, cx, cy, r, opts) {
  const o = opts || {};
  const C = o.C, FONT_B = o.FONT_B;
  const min = o.min || 0, max = o.max;
  const majorStep = o.majorStep, minorPer = o.minorPer || 0;
  const startDeg = o.startDeg != null ? o.startDeg : -150;
  const endDeg = o.endDeg != null ? o.endDeg : 150;
  const sweep = endDeg - startDeg;
  const pt = (deg, rad) => ({ x: cx + rad * Math.sin(deg * D2R), y: cy - rad * Math.cos(deg * D2R) });
  const vd = (v) => startDeg + ((v - min) / (max - min)) * sweep;

  slide.addShape("ellipse", {
    x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
    fill: { color: o.faceColor || C.WHITE }, line: { color: o.rimColor || C.CHARCOAL, width: 2.5 },
  });

  for (let v = min; v <= max + 1e-9; v += majorStep) {
    const d = vd(v);
    const a = pt(d, r * 0.84), b = pt(d, r);
    seg(slide, a.x, a.y, b.x, b.y, { color: o.tickColor || C.CHARCOAL, width: 2 });
    const lp = pt(d, r * 0.66);
    slide.addText(o.labelFmt ? o.labelFmt(v) : String(v), {
      x: lp.x - 0.35, y: lp.y - 0.16, w: 0.7, h: 0.32,
      fontSize: o.labelSize || 11, fontFace: FONT_B, color: C.CHARCOAL,
      align: "center", valign: "middle", bold: true, margin: 0,
    });
    if (minorPer > 1 && v < max - 1e-9) {
      for (let k = 1; k < minorPer; k++) {
        const md = vd(v + (k * majorStep) / minorPer);
        const m1 = pt(md, r * 0.92), m2 = pt(md, r);
        seg(slide, m1.x, m1.y, m2.x, m2.y, { color: o.minorColor || C.MUTED, width: 1 });
      }
    }
  }

  if (o.unit) {
    slide.addText(o.unit, {
      x: cx - 0.6, y: cy + r * 0.34, w: 1.2, h: 0.3,
      fontSize: o.unitSize || 12, fontFace: FONT_B, color: C.MUTED,
      align: "center", bold: true, margin: 0,
    });
  }

  if (o.value != null) {
    const d = vd(o.value);
    const tip = pt(d, r * 0.78);
    seg(slide, cx, cy, tip.x, tip.y, { color: o.needleColor || C.ALERT, width: 3 });
  }
  slide.addShape("ellipse", {
    x: cx - 0.08, y: cy - 0.08, w: 0.16, h: 0.16,
    fill: { color: o.needleColor || C.ALERT }, line: { color: o.needleColor || C.ALERT, width: 1 },
  });
}

// Beam balance scale. tilt: "left" (left pan down/heavier), "right", or
// "level". Pans hang vertically below each beam end and carry an optional
// labelled block.
function drawBalanceScale(slide, cx, topY, opts) {
  const o = opts || {};
  const C = o.C, FONT_B = o.FONT_B;
  const bl = o.beam || 1.7;
  const pivotY = topY + 0.55;
  const baseY = o.baseY || pivotY + 1.95;
  const tiltMap = { left: -9, right: 9, level: 0 };
  const t = ((tiltMap[o.tilt] || 0) * Math.PI) / 180;
  const lend = { x: cx - bl * Math.cos(t), y: pivotY - bl * Math.sin(t) };
  const rend = { x: cx + bl * Math.cos(t), y: pivotY + bl * Math.sin(t) };

  // post + base
  seg(slide, cx, pivotY, cx, baseY, { color: C.CHARCOAL, width: 4 });
  slide.addShape("roundRect", { x: cx - 0.7, y: baseY, w: 1.4, h: 0.16, rectRadius: 0.06, fill: { color: C.CHARCOAL } });
  // fulcrum (apex up to beam)
  slide.addShape("triangle", { x: cx - 0.16, y: pivotY - 0.02, w: 0.32, h: 0.24, fill: { color: o.accent || C.SECONDARY } });
  // beam
  seg(slide, lend.x, lend.y, rend.x, rend.y, { color: o.accent || C.SECONDARY, width: 6 });
  slide.addShape("ellipse", { x: cx - 0.07, y: pivotY - 0.07, w: 0.14, h: 0.14, fill: { color: C.CHARCOAL } });

  const hang = o.hang || 0.85;
  const pans = [
    { end: lend, label: o.leftLabel, col: o.leftColor || C.PRIMARY },
    { end: rend, label: o.rightLabel, col: o.rightColor || C.PRIMARY },
  ];
  pans.forEach((p) => {
    const pcx = p.end.x, pcy = p.end.y + hang;
    seg(slide, p.end.x, p.end.y, pcx - 0.42, pcy, { color: C.MUTED, width: 1.25 });
    seg(slide, p.end.x, p.end.y, pcx + 0.42, pcy, { color: C.MUTED, width: 1.25 });
    slide.addShape("ellipse", {
      x: pcx - 0.5, y: pcy - 0.08, w: 1.0, h: 0.22,
      fill: { color: o.panColor || C.BG_LIGHT || "EEEEEE" }, line: { color: C.CHARCOAL, width: 1.5 },
    });
    if (p.label) {
      slide.addShape("roundRect", { x: pcx - 0.42, y: pcy - 0.48, w: 0.84, h: 0.44, rectRadius: 0.06, fill: { color: p.col } });
      slide.addText(String(p.label), {
        x: pcx - 0.62, y: pcy - 0.48, w: 1.24, h: 0.44,
        fontSize: o.labelSize || 11, fontFace: FONT_B, color: C.WHITE,
        align: "center", valign: "middle", bold: true, margin: 0,
      });
    }
  });
}

// Analogue clock face for Daily Review (time). hour 1-12, minute 0-59.
function drawClock(slide, cx, cy, r, hour, minute, opts) {
  const o = opts || {};
  const C = o.C, FONT_B = o.FONT_B;
  const pt = (deg, rad) => ({ x: cx + rad * Math.sin(deg * D2R), y: cy - rad * Math.cos(deg * D2R) });

  slide.addShape("ellipse", {
    x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
    fill: { color: o.faceColor || C.WHITE }, line: { color: C.CHARCOAL, width: 2.5 },
  });

  for (let m = 0; m < 60; m++) {
    if (m % 5 === 0) continue;
    const d = m * 6;
    const a = pt(d, r * 0.93), b = pt(d, r);
    seg(slide, a.x, a.y, b.x, b.y, { color: C.MUTED, width: 0.75 });
  }
  for (let h = 1; h <= 12; h++) {
    const d = h * 30;
    const a = pt(d, r * 0.86), b = pt(d, r);
    seg(slide, a.x, a.y, b.x, b.y, { color: C.CHARCOAL, width: 2 });
    const np = pt(d, r * 0.70);
    slide.addText(String(h), {
      x: np.x - 0.22, y: np.y - 0.18, w: 0.44, h: 0.36,
      fontSize: o.numSize || 13, fontFace: FONT_B, color: C.CHARCOAL,
      align: "center", valign: "middle", bold: true, margin: 0,
    });
  }

  const minD = minute * 6;
  const hourD = (hour % 12) * 30 + minute * 0.5;
  const mTip = pt(minD, r * 0.82);
  const hTip = pt(hourD, r * 0.52);
  seg(slide, cx, cy, hTip.x, hTip.y, { color: o.handColor || C.PRIMARY, width: 4 });
  seg(slide, cx, cy, mTip.x, mTip.y, { color: o.handColor || C.PRIMARY, width: 2.5 });
  slide.addShape("ellipse", { x: cx - 0.07, y: cy - 0.07, w: 0.14, h: 0.14, fill: { color: o.hubColor || C.ALERT } });
}

// Short ("bus stop") division worked example.
//   opts: dividend "658", divisor 4, quotient "164",
//         carries ["", "2", "1"] (small carry shown before that column digit),
//         remainder 2
function drawDivision(slide, x, y, opts) {
  const o = opts || {};
  const C = o.C, FONT_H = o.FONT_H;
  const fs = o.fs || 26;
  const cw = o.cellW || 0.5;
  const digs = String(o.dividend).split("");
  const quo = String(o.quotient).split("");
  const n = digs.length;
  const bx = x + 0.9;
  const rowH = 0.5;
  const qY = y;
  const barY = y + 0.48;
  const dY = y + 0.52;

  // divisor
  slide.addText(String(o.divisor), {
    x: x, y: dY, w: 0.78, h: rowH,
    fontSize: fs, fontFace: FONT_H, color: C.CHARCOAL,
    align: "right", valign: "middle", bold: true, margin: 0,
  });
  // bracket: top bar + left vertical
  seg(slide, bx, barY, bx + n * cw, barY, { color: C.CHARCOAL, width: 2.5 });
  seg(slide, bx, barY, bx, barY + rowH + 0.04, { color: C.CHARCOAL, width: 2.5 });

  for (let i = 0; i < n; i++) {
    const colX = bx + i * cw;
    slide.addText(digs[i], {
      x: colX, y: dY, w: cw, h: rowH,
      fontSize: fs, fontFace: FONT_H, color: C.CHARCOAL,
      align: "center", valign: "middle", bold: true, margin: 0,
    });
    if (quo[i] != null) {
      slide.addText(quo[i], {
        x: colX, y: qY, w: cw, h: rowH,
        fontSize: fs, fontFace: FONT_H, color: o.quoColor || C.PRIMARY,
        align: "center", valign: "middle", bold: true, margin: 0,
      });
    }
    if (o.carries && o.carries[i]) {
      slide.addText(String(o.carries[i]), {
        x: colX - cw * 0.30, y: dY - 0.04, w: cw * 0.55, h: rowH * 0.5,
        fontSize: fs * 0.45, fontFace: FONT_H, color: o.carryColor || C.ALERT,
        align: "center", valign: "middle", bold: true, margin: 0,
      });
    }
  }

  if (o.remainder != null) {
    slide.addText("r " + o.remainder, {
      x: bx + n * cw + 0.10, y: qY, w: 1.0, h: rowH,
      fontSize: fs * 0.8, fontFace: FONT_H, color: o.quoColor || C.PRIMARY,
      align: "left", valign: "middle", bold: true, margin: 0,
    });
  }
}

/* ============================================================ */
/*  PDFKit helpers (draw onto a pdf-helpers `doc`)              */
/* ============================================================ */

function pdfScaleStrip(doc, x, y, w, opts) {
  const o = opts || {};
  const min = o.min || 0, max = o.max, majorStep = o.majorStep, minorPer = o.minorPer || 0;
  const span = max - min;
  const vx = (v) => x + ((v - min) / span) * w;
  const axis = o.axisColor || "#222222";
  doc.save();
  doc.lineWidth(1.4).strokeColor(axis).moveTo(x, y).lineTo(x + w, y).stroke();
  for (let v = min; v <= max + 1e-9; v += majorStep) {
    const tx = vx(v);
    doc.lineWidth(1.4).strokeColor(axis).moveTo(tx, y).lineTo(tx, y - 9).stroke();
    doc.fontSize(9).font("Sans-Bold").fillColor(axis)
      .text(o.labelFmt ? o.labelFmt(v) : String(v), tx - 18, y + 4, { width: 36, align: "center" });
    if (minorPer > 1 && v < max - 1e-9) {
      for (let k = 1; k < minorPer; k++) {
        const mx = vx(v + (k * majorStep) / minorPer);
        doc.lineWidth(0.8).strokeColor("#888888").moveTo(mx, y).lineTo(mx, y - 5).stroke();
      }
    }
  }
  if (o.unit) doc.fontSize(9).font("Sans-Bold").fillColor("#666666").text(o.unit, x + w + 4, y - 6);
  if (o.value != null) {
    const px = vx(o.value);
    const pc = o.pointerColor || "#C0392B";
    doc.lineWidth(1.6).strokeColor(pc).moveTo(px, y - 26).lineTo(px, y - 6).stroke();
    doc.save().fillColor(pc).moveTo(px - 5, y - 12).lineTo(px + 5, y - 12).lineTo(px, y - 3).fill().restore();
  }
  doc.restore();
}

function pdfDial(doc, cx, cy, r, opts) {
  const o = opts || {};
  const min = o.min || 0, max = o.max, majorStep = o.majorStep, minorPer = o.minorPer || 0;
  const startDeg = o.startDeg != null ? o.startDeg : -150;
  const endDeg = o.endDeg != null ? o.endDeg : 150;
  const sweep = endDeg - startDeg;
  const pt = (deg, rad) => ({ x: cx + rad * Math.sin(deg * D2R), y: cy - rad * Math.cos(deg * D2R) });
  const vd = (v) => startDeg + ((v - min) / (max - min)) * sweep;
  doc.save();
  doc.lineWidth(2).strokeColor("#222222").circle(cx, cy, r).stroke();
  for (let v = min; v <= max + 1e-9; v += majorStep) {
    const d = vd(v);
    const a = pt(d, r * 0.82), b = pt(d, r);
    doc.lineWidth(1.6).strokeColor("#222222").moveTo(a.x, a.y).lineTo(b.x, b.y).stroke();
    const lp = pt(d, r * 0.62);
    doc.fontSize(8.5).font("Sans-Bold").fillColor("#222222")
      .text(o.labelFmt ? o.labelFmt(v) : String(v), lp.x - 15, lp.y - 5, { width: 30, align: "center" });
    if (minorPer > 1 && v < max - 1e-9) {
      for (let k = 1; k < minorPer; k++) {
        const md = vd(v + (k * majorStep) / minorPer);
        const m1 = pt(md, r * 0.9), m2 = pt(md, r);
        doc.lineWidth(0.8).strokeColor("#888888").moveTo(m1.x, m1.y).lineTo(m2.x, m2.y).stroke();
      }
    }
  }
  if (o.value != null) {
    const d = vd(o.value);
    const tip = pt(d, r * 0.74);
    const nc = o.needleColor || "#C0392B";
    doc.lineWidth(2.2).strokeColor(nc).moveTo(cx, cy).lineTo(tip.x, tip.y).stroke();
    doc.fillColor(nc).circle(cx, cy, 3).fill();
  }
  if (o.unit) doc.fontSize(9).font("Sans-Bold").fillColor("#666666").text(o.unit, cx - 15, cy + r * 0.34, { width: 30, align: "center" });
  doc.restore();
}

function pdfBalance(doc, cx, topY, opts) {
  const o = opts || {};
  const bl = o.beam || 70;
  const pivotY = topY + 22;
  const baseY = o.baseY || pivotY + 80;
  const tiltMap = { left: -9, right: 9, level: 0 };
  const t = ((tiltMap[o.tilt] || 0) * Math.PI) / 180;
  const lend = { x: cx - bl * Math.cos(t), y: pivotY - bl * Math.sin(t) };
  const rend = { x: cx + bl * Math.cos(t), y: pivotY + bl * Math.sin(t) };
  doc.save();
  doc.lineWidth(3).strokeColor("#222222").moveTo(cx, pivotY).lineTo(cx, baseY).stroke();
  doc.fillColor("#222222").roundedRect(cx - 28, baseY, 56, 7, 2).fill();
  doc.lineWidth(4).strokeColor(o.accent || "#555555").moveTo(lend.x, lend.y).lineTo(rend.x, rend.y).stroke();
  const hang = o.hang || 38;
  [[lend, o.leftLabel], [rend, o.rightLabel]].forEach(([end, label]) => {
    const pcx = end.x, pcy = end.y + hang;
    doc.lineWidth(0.8).strokeColor("#888888").moveTo(end.x, end.y).lineTo(pcx - 18, pcy).stroke();
    doc.moveTo(end.x, end.y).lineTo(pcx + 18, pcy).stroke();
    doc.lineWidth(1.4).ellipse(pcx, pcy, 22, 6).fillAndStroke("#EEEEEE", "#222222");
    if (label) {
      doc.fontSize(9).font("Sans-Bold").fillColor("#222222").text(String(label), pcx - 32, pcy - 24, { width: 64, align: "center" });
    }
  });
  doc.restore();
}

/* ============================================================ */
/*  Composite slide builders (take the theme object T)          */
/* ============================================================ */

// Number Fluency for this unit is the SAME routine every session: the
// vertical (short) division algorithm, 3-digit / 1-digit with regrouping
// and a remainder. This builds the worked-example + practice + reveal pair.
//   opts: model { dividend, divisor, quotient, carries, remainder },
//         modelCaption "658 ÷ 4 = 164 r2",
//         practice [{ q:"517 ÷ 3 =", a:"172 r1" }, ...] (max 2),
//         notesQ, notesA, footer
function buildDivisionFluency(pres, T, opts) {
  const {
    C, FONT_H, FONT_B, CONTENT_TOP, SAFE_BOTTOM,
    addTopBar, addStageBadge, addTitle, addCard, addFooter, addTextOnShape, withReveal,
  } = T;
  const o = opts;
  const top = CONTENT_TOP;
  const bottom = SAFE_BOTTOM;

  withReveal(
    () => {
      const s = pres.addSlide();
      addTopBar(s, C.ACCENT);
      addStageBadge(s, 1, "Fluency");
      addTitle(s, "Short division: 3 digits ÷ 1 digit", { color: C.ACCENT });

      // Left card — worked example (the model).
      addCard(s, 0.5, top, 5.0, bottom - top, { strip: C.ACCENT });
      s.addText("Watch the steps", {
        x: 0.7, y: top + 0.10, w: 4.6, h: 0.32,
        fontSize: 15, fontFace: FONT_H, color: C.ACCENT, bold: true, margin: 0,
      });
      drawDivision(s, 1.45, top + 0.85, { C, FONT_H, ...o.model, fs: 30, cellW: 0.55 });
      if (o.modelCaption) {
        s.addText(o.modelCaption, {
          x: 0.7, y: bottom - 0.55, w: 4.6, h: 0.36,
          fontSize: 16, fontFace: FONT_B, color: C.CHARCOAL, bold: true,
          align: "center", margin: 0,
        });
      }

      // Right card — your turn.
      addCard(s, 5.7, top, 3.8, bottom - top, { strip: C.PRIMARY });
      s.addText("Your turn — on your whiteboard", {
        x: 5.9, y: top + 0.10, w: 3.5, h: 0.32,
        fontSize: 14, fontFace: FONT_H, color: C.PRIMARY, bold: true,
        align: "center", margin: 0,
      });
      const pX = 5.95, pW = 3.3, pH = 1.18;
      const pY0 = top + 0.58;
      o.practice.slice(0, 2).forEach((p, i) => {
        const py = pY0 + i * (pH + 0.16);
        addTextOnShape(s, p.q, {
          x: pX, y: py, w: pW, h: pH, rectRadius: 0.08,
          fill: { color: C.WHITE }, line: { color: C.PRIMARY, width: 1.25 },
        }, { fontSize: 30, fontFace: FONT_H, color: C.CHARCOAL, bold: true });
      });

      addFooter(s, o.footer);
      s.addNotes(o.notesQ);
      return s;
    },
    (slide) => {
      const pX = 5.95, pW = 3.3, pH = 1.18;
      const pY0 = top + 0.58;
      o.practice.slice(0, 2).forEach((p, i) => {
        const py = pY0 + i * (pH + 0.16);
        addTextOnShape(slide, p.a, {
          x: pX + pW - 1.45, y: py + pH - 0.50, w: 1.30, h: 0.42, rectRadius: 0.07,
          fill: { color: C.SUCCESS },
        }, { fontSize: 18, fontFace: FONT_H, color: C.WHITE, bold: true });
      });
      slide.addNotes(o.notesA);
    }
  );
}

module.exports = {
  seg,
  drawScaleStrip,
  drawDial,
  drawBalanceScale,
  drawClock,
  drawDivision,
  pdfScaleStrip,
  pdfDial,
  pdfBalance,
  buildDivisionFluency,
};
