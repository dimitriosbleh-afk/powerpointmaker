"use strict";

/*
 * Shared visual helpers for the Year 3/4 "Measurement: Temperature" unit.
 *
 * The hero instructional visual is a VERTICAL THERMOMETER: a tube with a bulb,
 * a side scale (major labelled ticks + minor unmarked ticks), a red mercury
 * column to a value, and an optional reading callout + pointer. This is the
 * scaled instrument students must read for VC2M4M01 (interpret unmarked and
 * partial units) and VC2M3M02 (instruments with labelled markings).
 *
 * PptxGenJS slide helpers draw onto a slide; matching PDFKit helpers draw onto
 * a pdf-helpers `doc` so worksheets and scaffolds show the SAME thermometer as
 * the slides (scaffold-quality rule).
 *
 * Diagnostics note: the overlap checker only flags text:text / text:image /
 * image:image pairs and ignores lines + shapes. So tube/mercury/tick SHAPES
 * may overlap freely; only the tick LABELS (text) must stay clear of each
 * other and of any reading callout. Labels sit on the RIGHT of the tube and the
 * reading callout sits further right again (clear column), with the pointer on
 * the LEFT drawn from lines only.
 */

const D2R = Math.PI / 180;

/* ============================================================ */
/*  PptxGenJS slide helpers                                     */
/* ============================================================ */

// A straight line between two arbitrary points (pptxgenjs bounding-box + flip).
function seg(slide, x1, y1, x2, y2, lineOpts) {
  const x = Math.min(x1, x2);
  const y = Math.min(y1, y2);
  const w = Math.abs(x2 - x1);
  const h = Math.abs(y2 - y1);
  const flipV = (x2 - x1) * (y2 - y1) < 0;
  slide.addShape("line", { x, y, w, h, flipV, line: lineOpts });
}

// Vertical thermometer.
//   cx     = centre x of the tube (inches)
//   yTop   = y of the TOP of the scale (max value sits a touch below this)
//   scaleH = height of the scale span in inches (from max down to min)
//   opts: {
//     C, FONT_B,
//     min, max, majorStep, minorPer,   // scale: min..max, labelled every majorStep,
//                                       //        minorPer unmarked ticks between majors
//     value,                           // mercury level (null = blank, "read it")
//     unit,                            // "C" -> labels render as e.g. "20C"; default no suffix
//     reading,                         // callout string on the right at the value line
//     showArrow,                       // red pointer on the LEFT to the value line
//     capLabel,                        // caption below the bulb (e.g. "Thermometer A")
//     tubeW, labelSize, mercuryColor,
//   }
function drawThermometer(slide, cx, yTop, scaleH, opts) {
  const o = opts || {};
  const C = o.C, FONT_B = o.FONT_B;
  const min = o.min != null ? o.min : 0;
  const max = o.max;
  const majorStep = o.majorStep;
  const minorPer = o.minorPer || 0;
  const tubeW = o.tubeW || 0.34;
  const wall = 0.055;
  const labelSize = o.labelSize || 12;
  const mercury = o.mercuryColor || "D64545";
  const rim = o.rimColor || C.CHARCOAL;

  const span = max - min;
  const baseline = yTop + scaleH;            // the min line (bottom of scale)
  const vy = (v) => baseline - ((v - min) / span) * scaleH;
  const bulbR = tubeW * 0.95;
  const bulbCy = baseline + bulbR * 0.95;
  const topPad = 0.12;
  const fmt = (v) => (o.labelFmt ? o.labelFmt(v) : String(v) + (o.unit ? o.unit : ""));

  // 1. tube (white interior) from a touch above max down into the bulb
  slide.addShape("roundRect", {
    x: cx - tubeW / 2, y: yTop - topPad, w: tubeW, h: (bulbCy - (yTop - topPad)),
    rectRadius: tubeW / 2, fill: { color: o.bodyColor || C.WHITE }, line: { color: rim, width: 0 },
  });

  // 2. bulb (red)
  slide.addShape("ellipse", {
    x: cx - bulbR, y: bulbCy - bulbR, w: 2 * bulbR, h: 2 * bulbR,
    fill: { color: mercury }, line: { color: rim, width: 2 },
  });

  // 3. mercury column up to value (connects into the bulb)
  if (o.value != null) {
    const top = vy(o.value);
    slide.addShape("rect", {
      x: cx - tubeW / 2 + wall, y: top, w: tubeW - 2 * wall, h: Math.max(0, bulbCy - top),
      fill: { color: mercury }, line: { color: mercury, width: 0 },
    });
  }

  // 4. crisp tube outline over the mercury
  slide.addShape("roundRect", {
    x: cx - tubeW / 2, y: yTop - topPad, w: tubeW, h: (bulbCy - (yTop - topPad)),
    rectRadius: tubeW / 2, fill: { type: "none" }, line: { color: rim, width: 2.5 },
  });

  // 5. ticks + right-side labels
  for (let v = min; v <= max + 1e-9; v += majorStep) {
    const ty = vy(v);
    seg(slide, cx + tubeW / 2, ty, cx + tubeW / 2 + 0.17, ty, { color: rim, width: 2 });
    slide.addText(fmt(v), {
      x: cx + tubeW / 2 + 0.21, y: ty - 0.14, w: 0.92, h: 0.28,
      fontSize: labelSize, fontFace: FONT_B, color: C.CHARCOAL,
      align: "left", valign: "middle", bold: true, margin: 0,
    });
    if (minorPer > 1 && v < max - 1e-9) {
      for (let k = 1; k < minorPer; k++) {
        const my = vy(v + (k * majorStep) / minorPer);
        seg(slide, cx + tubeW / 2, my, cx + tubeW / 2 + 0.09, my, { color: o.tickColor || C.MUTED, width: 1.25 });
      }
    }
  }

  // 6. left pointer (read this) — lines only, drawn clear of the tube
  if (o.value != null && o.showArrow) {
    const ty = vy(o.value);
    const pc = o.pointerColor || C.ALERT || mercury;
    seg(slide, cx - tubeW / 2 - 0.42, ty, cx - tubeW / 2 - 0.10, ty, { color: pc, width: 2.5 });
    slide.addShape("triangle", {
      x: cx - tubeW / 2 - 0.16, y: ty - 0.10, w: 0.20, h: 0.20, rotate: 90,
      fill: { color: pc }, line: { color: pc, width: 1 },
    });
  }

  // 7. reading callout (right, beyond the labels) — coloured pill
  if (o.reading != null) {
    const ty = o.value != null ? vy(o.value) : (yTop + scaleH * 0.5);
    const rw = o.readingW || 1.25;
    slide.addShape("roundRect", {
      x: cx + tubeW / 2 + 1.18, y: ty - 0.20, w: rw, h: 0.40, rectRadius: 0.07,
      fill: { color: o.readingColor || C.SUCCESS || mercury },
    });
    slide.addText(String(o.reading), {
      x: cx + tubeW / 2 + 1.18, y: ty - 0.20, w: rw, h: 0.40,
      fontSize: o.readingSize || 16, fontFace: o.FONT_H || FONT_B, color: C.WHITE,
      align: "center", valign: "middle", bold: true, margin: 0,
    });
  }

  // 8. caption below the bulb. Box kept narrow (default 1.8") so a
  // right-column thermometer cannot overlap a left-column card text frame.
  if (o.capLabel) {
    const capW = o.capW || 1.8;
    slide.addText(String(o.capLabel), {
      x: cx - capW / 2, y: bulbCy + bulbR + 0.05, w: capW, h: 0.30,
      fontSize: o.capSize || 14, fontFace: o.FONT_H || FONT_B, color: o.capColor || C.PRIMARY,
      align: "center", bold: true, margin: 0,
    });
  }
}

/* ============================================================ */
/*  PDFKit helpers (draw onto a pdf-helpers `doc`)              */
/* ============================================================ */

// Vertical thermometer in PDF points. (cx, yTop) top of scale; scaleH span.
function pdfThermometer(doc, cx, yTop, scaleH, opts) {
  const o = opts || {};
  const min = o.min != null ? o.min : 0;
  const max = o.max, majorStep = o.majorStep, minorPer = o.minorPer || 0;
  const tubeW = o.tubeW || 22;
  const wall = 4;
  const mercury = o.mercuryColor || "#D64545";
  const rim = o.rim || "#222222";
  const span = max - min;
  const baseline = yTop + scaleH;
  const vy = (v) => baseline - ((v - min) / span) * scaleH;
  const bulbR = tubeW * 0.95;
  const bulbCy = baseline + bulbR * 0.95;
  const topPad = 8;
  const fmt = (v) => (o.labelFmt ? o.labelFmt(v) : String(v) + (o.unit ? o.unit : ""));

  doc.save();
  // tube (white) + outline
  doc.roundedRect(cx - tubeW / 2, yTop - topPad, tubeW, bulbCy - (yTop - topPad), tubeW / 2)
    .lineWidth(1.6).fillAndStroke("#FFFFFF", rim);
  // bulb
  doc.circle(cx, bulbCy, bulbR).fillAndStroke(mercury, rim);
  // mercury column
  if (o.value != null) {
    const top = vy(o.value);
    doc.save().fillColor(mercury).rect(cx - tubeW / 2 + wall, top, tubeW - 2 * wall, Math.max(0, bulbCy - top)).fill().restore();
    doc.roundedRect(cx - tubeW / 2, yTop - topPad, tubeW, bulbCy - (yTop - topPad), tubeW / 2)
      .lineWidth(1.6).strokeColor(rim).stroke();
  }
  // ticks + labels (right)
  for (let v = min; v <= max + 1e-9; v += majorStep) {
    const ty = vy(v);
    doc.lineWidth(1.4).strokeColor(rim).moveTo(cx + tubeW / 2, ty).lineTo(cx + tubeW / 2 + 10, ty).stroke();
    doc.fontSize(o.labelSize || 9).font("Sans-Bold").fillColor("#222222")
      .text(fmt(v), cx + tubeW / 2 + 13, ty - 5, { width: 50, align: "left" });
    if (minorPer > 1 && v < max - 1e-9) {
      for (let k = 1; k < minorPer; k++) {
        const my = vy(v + (k * majorStep) / minorPer);
        doc.lineWidth(0.8).strokeColor("#999999").moveTo(cx + tubeW / 2, my).lineTo(cx + tubeW / 2 + 5, my).stroke();
      }
    }
  }
  // left pointer
  if (o.value != null && o.showArrow) {
    const ty = vy(o.value);
    const pc = o.pointerColor || "#C0392B";
    doc.lineWidth(1.6).strokeColor(pc).moveTo(cx - tubeW / 2 - 26, ty).lineTo(cx - tubeW / 2 - 8, ty).stroke();
    doc.save().fillColor(pc).moveTo(cx - tubeW / 2 - 8, ty - 4).lineTo(cx - tubeW / 2 - 8, ty + 4).lineTo(cx - tubeW / 2, ty).fill().restore();
  }
  if (o.capLabel) {
    doc.fontSize(o.capSize || 9).font("Sans-Bold").fillColor(o.capColor || "#1B3A6B")
      .text(String(o.capLabel), cx - 40, bulbCy + bulbR + 4, { width: 80, align: "center" });
  }
  doc.restore();
}

/* ============================================================ */
/*  Decimal-remainder short division fluency (slides)           */
/* ============================================================ */

// Number Fluency for this unit is the SAME routine every session: the
// vertical (short) division algorithm, 2- and 3-digit / 1-digit, recording the
// remainder AS A DECIMAL (e.g. 85 / 2 = 42.5, 648 / 5 = 129.6).
//
// drawDivision (from _mass_lib) aligns quotient digits over dividend digits.
// We pass the dividend WITH a ".0" already appended (e.g. "85.0") and a decimal
// quotient (e.g. "42.5"); the columns line up cell-for-cell, including the
// decimal point. No "remainder" param — the remainder becomes the decimal.
//
//   opts: model { dividend:"85.0", divisor:2, quotient:"42.5", carries:["","1","","" ] },
//         modelCaption "85 / 2 = 42.5",
//         practice [{ q:"90 / 4 =", a:"22.5" }, ...] (max 2),
//         notesQ, notesA, footer
function buildDecimalDivisionFluency(pres, T, drawDivision, opts) {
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
      addTitle(s, "Short division: write the remainder as a decimal", { color: C.ACCENT });

      // Left card — worked example (the model).
      addCard(s, 0.5, top, 5.0, bottom - top, { strip: C.ACCENT });
      s.addText("Watch the steps", {
        x: 0.7, y: top + 0.10, w: 4.6, h: 0.32,
        fontSize: 15, fontFace: FONT_H, color: C.ACCENT, bold: true, margin: 0,
      });
      drawDivision(s, 1.55, top + 0.85, { C, FONT_H, ...o.model, fs: 30, cellW: 0.52 });
      if (o.modelCaption) {
        s.addText(o.modelCaption, {
          x: 0.7, y: bottom - 0.92, w: 4.6, h: 0.34,
          fontSize: 16, fontFace: FONT_B, color: C.CHARCOAL, bold: true,
          align: "center", margin: 0,
        });
      }
      s.addText("Add a decimal point and a zero, then keep dividing.", {
        x: 0.7, y: bottom - 0.52, w: 4.6, h: 0.34,
        fontSize: 12, fontFace: FONT_B, color: C.MUTED, italic: true,
        align: "center", margin: 0,
      });

      // Right card — your turn.
      addCard(s, 5.7, top, 3.8, bottom - top, { strip: C.PRIMARY });
      s.addText("Your turn - on your whiteboard", {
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
  drawThermometer,
  pdfThermometer,
  buildDecimalDivisionFluency,
};
