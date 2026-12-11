// PDF Resource Generation Helpers
// Theme-agnostic utilities for creating printable A4 worksheets, answer keys,
// graphic organisers, and other companion resources alongside PPTX slide decks.
//
// Uses pdfkit. All colours passed as 6-char hex (no #). Fonts prefer a
// cross-platform sans family with broad Unicode support (□, Δ, ×, ÷, ≥, ≠
// etc.) and fall back to built-in Helvetica if no complete family is found.

"use strict";

const PDFDocument = require("pdfkit");
const fs = require("fs");
const { resolveSansFamily } = require("./core/fonts");
const path = require("path");
const {
  createStructuredMockupPlan,
  isStructuredMockupSpec,
  lightenHex,
} = require("./core/mockups");

function normaliseSessionNumber(sessionNumber) {
  const value = Number.parseInt(sessionNumber, 10);
  if (!Number.isInteger(value) || value < 1) {
    throw new Error("Session number must be a positive integer.");
  }
  return value;
}

function cleanResourceLabel(label) {
  const raw = String(label || "")
    .replace(/[_-]+/g, " ")
    .replace(/[<>:\"/\\\\|?*]/g, " ");
  return raw.replace(/\s+/g, " ").trim();
}

function getSessionResourceFolder(sessionNumber) {
  return `resources-session${normaliseSessionNumber(sessionNumber)}`;
}

function formatSessionResourceName(sessionNumber, label) {
  const session = normaliseSessionNumber(sessionNumber);
  const suffix = cleanResourceLabel(label);
  return suffix ? `Session ${session} ${suffix}` : `Session ${session} Resource`;
}

function formatSessionResourceFileName(sessionNumber, label, opts) {
  const o = opts || {};
  const extValue = o.ext || ".pdf";
  const ext = extValue.startsWith(".") ? extValue : `.${extValue}`;
  const folder = o.folder || getSessionResourceFolder(sessionNumber);
  const baseName = cleanResourceLabel(o.baseName || formatSessionResourceName(sessionNumber, label));
  return path.posix.join(folder, `${baseName}${ext}`);
}

function makeSessionResource(sessionNumber, label, description, opts) {
  const o = opts || {};
  return {
    name: cleanResourceLabel(o.name || formatSessionResourceName(sessionNumber, label)),
    fileName: o.fileName || formatSessionResourceFileName(sessionNumber, label, o),
    description: description || "",
  };
}

function resourceNameFromFileName(fileName) {
  if (!fileName) return "Resource";
  const baseName = path.basename(fileName, path.extname(fileName));
  return cleanResourceLabel(baseName) || "Resource";
}

// Paper uses the shared sans family (themes/core/fonts.js): Trebuchet MS where
// installed, then Arial, so worksheets read friendly on every teacher's machine.
function resolvePdfFontFamily() {
  return resolveSansFamily();
}

// ── Page constants (A4 in points: 595.28 x 841.89) ─────────────────────────

const PAGE = {
  W: 595.28,
  H: 841.89,
  MARGIN: 50,
  CONTENT_W: 595.28 - 2 * 50,  // 495.28
  CONTENT_H: 841.89 - 2 * 50,  // 741.89
};

const FOOTER_Y = PAGE.H - PAGE.MARGIN - 10;
const CONTENT_BOTTOM = FOOTER_Y - 10;
const STUDENT_RULE_COLOR = "#000000";
const STUDENT_RULE_WIDTH = 0.9;

// ── Colour helpers ──────────────────────────────────────────────────────────

/** Convert 6-char hex to "#RRGGBB" for pdfkit. */
function hex(color) {
  if (!color) return "#000000";
  return color.startsWith("#") ? color : "#" + color;
}

/** Parse 6-char hex (no #) to {r, g, b}. */
function hexToRgb(c) {
  const h = c.replace("#", "");
  return {
    r: parseInt(h.substring(0, 2), 16),
    g: parseInt(h.substring(2, 4), 16),
    b: parseInt(h.substring(4, 6), 16),
  };
}

/** Lighten a hex colour by mixing with white. Amount 0-1 (0=original, 1=white). */
function lighten(color, amount) {
  const { r, g, b } = hexToRgb(color);
  const nr = Math.round(r + (255 - r) * amount);
  const ng = Math.round(g + (255 - g) * amount);
  const nb = Math.round(b + (255 - b) * amount);
  return "#" + [nr, ng, nb].map(v => v.toString(16).padStart(2, "0")).join("");
}

function ensureBlockFits(doc, y, requiredHeight, opts) {
  const o = opts || {};
  const top = o.pageTop != null ? o.pageTop : PAGE.MARGIN;
  const bottom = o.pageBottom != null ? o.pageBottom : CONTENT_BOTTOM;
  const fullPageHeight = bottom - top;

  // If the block can fit on a fresh page but not in the remaining space,
  // move it before drawing so prompts and answer space stay together.
  if (requiredHeight <= fullPageHeight && y + requiredHeight > bottom) {
    doc.addPage();
    return top;
  }

  return y;
}

function measureBodyTextHeight(doc, text, opts) {
  const o = opts || {};
  const font = o.italic ? "Sans-Italic" : "Sans";
  return doc.fontSize(o.fontSize || 11).font(font).heightOfString(text, {
    width: o.width || PAGE.CONTENT_W,
  });
}

function measureProblemHeight(doc, prompt, opts) {
  const o = opts || {};
  const promptHeight = doc.fontSize(11).font("Sans").heightOfString(prompt, {
    width: PAGE.CONTENT_W - 28,
  });

  let totalHeight = Math.max(20, promptHeight) + 10;

  if (o.headers) {
    totalHeight += (o.hdrH || 26) + (o.valH || 40) + 10;
  }

  if (o.writeLines) {
    totalHeight += o.writeLines.length * 24;
  }

  return totalHeight + 12;
}

// ── Document creation ───────────────────────────────────────────────────────

/**
 * Create a new A4 PDF document.
 * @param {object} opts — { margin }
 * @returns {PDFDocument}
 */
function createPdf(opts) {
  const o = opts || {};
  const doc = new PDFDocument({
    size: "A4",
    margin: o.margin || PAGE.MARGIN,
    info: {
      Title: o.title || "Worksheet",
      Author: o.author || "Generated Resource",
    },
    bufferPages: true,
  });

  const fontFamily = resolvePdfFontFamily();
  try {
    if (fontFamily) {
      doc.registerFont("Sans", fontFamily.regular);
      doc.registerFont("Sans-Bold", fontFamily.bold);
      doc.registerFont("Sans-Italic", fontFamily.italic);
    }
  } catch (_) {
    // Fall back to built-in Helvetica if system fonts unavailable
  }

  return doc;
}

/**
 * Write a PDF document to a file. Returns a promise.
 * Ensures the parent directory exists.
 * @param {PDFDocument} doc
 * @param {string} filePath
 * @returns {Promise<void>}
 */
function writePdf(doc, filePath) {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });

  return new Promise((resolve, reject) => {
    const stream = fs.createWriteStream(filePath);
    doc.pipe(stream);
    doc.end();
    stream.on("finish", resolve);
    stream.on("error", reject);
  });
}

// ── Page elements ───────────────────────────────────────────────────────────

/**
 * Add a worksheet header with coloured title bar, subtitle, and name/date fields.
 * @param {PDFDocument} doc
 * @param {string} title — main title
 * @param {object} opts — { subtitle, color, showNameDate, lessonInfo }
 */
function addPdfHeader(doc, title, opts) {
  const o = opts || {};
  const color = o.color || "1B3A6B";
  const x = PAGE.MARGIN;
  const w = PAGE.CONTENT_W;
  let y = PAGE.MARGIN;

  // Title bar
  doc.save();
  doc.roundedRect(x, y, w, 40, 4).fill(hex(color));
  doc.fontSize(18).font("Sans-Bold").fillColor("#FFFFFF");
  doc.text(title, x + 12, y + 10, { width: w - 24, align: "left" });
  doc.restore();
  y += 48;

  // Subtitle
  if (o.subtitle) {
    doc.fontSize(11).font("Sans").fillColor(hex("6B7280"));
    doc.text(o.subtitle, x, y, { width: w });
    y += 18;
  }

  // Lesson info line
  if (o.lessonInfo) {
    doc.fontSize(9).font("Sans").fillColor(hex("9CA3AF"));
    doc.text(o.lessonInfo, x, y, { width: w });
    y += 16;
  }

  // Name / Date line
  if (o.showNameDate !== false) {
    y += 4;
    doc.fontSize(11).font("Sans").fillColor("#000000");
    doc.text("Name: ", x, y, { continued: true });
    // Underline for name
    const nameLineX = x + 42;
    doc.moveTo(nameLineX, y + 14).lineTo(nameLineX + 200, y + 14)
      .strokeColor(STUDENT_RULE_COLOR).lineWidth(STUDENT_RULE_WIDTH).stroke();
    // Date field
    const dateX = x + 300;
    doc.text("Date: ", dateX, y);
    doc.moveTo(dateX + 38, y + 14).lineTo(dateX + w - 300, y + 14)
      .strokeColor(STUDENT_RULE_COLOR).lineWidth(STUDENT_RULE_WIDTH).stroke();
    y += 28;
  }

  return y; // Return current Y position for content below
}

/**
 * Add a section heading with a thin coloured left bar.
 * @param {PDFDocument} doc
 * @param {string} text
 * @param {number} y — vertical position
 * @param {object} opts — { color, fontSize }
 * @returns {number} y after the heading
 */
function addSectionHeading(doc, text, y, opts) {
  const o = opts || {};
  const color = o.color || "1B3A6B";
  const x = PAGE.MARGIN;
  const fontSize = o.fontSize || 13;
  y = ensureBlockFits(doc, y, fontSize + 14);

  // Left accent bar
  doc.save();
  doc.rect(x, y, 4, fontSize + 6).fill(hex(color));
  doc.restore();

  doc.fontSize(fontSize).font("Sans-Bold").fillColor(hex(color));
  doc.text(text, x + 12, y + 2, { width: PAGE.CONTENT_W - 12 });

  return y + fontSize + 14;
}

/**
 * Add instruction text (regular body text).
 * @param {PDFDocument} doc
 * @param {string} text
 * @param {number} y
 * @param {object} opts — { fontSize, color, italic }
 * @returns {number} y after text
 */
function addBodyText(doc, text, y, opts) {
  const o = opts || {};
  const font = o.italic ? "Sans-Italic" : "Sans";
  y = ensureBlockFits(doc, y, measureBodyTextHeight(doc, text, o) + 8);
  doc.fontSize(o.fontSize || 11).font(font).fillColor(hex(o.color || "2D3142"));
  doc.text(text, PAGE.MARGIN, y, { width: PAGE.CONTENT_W });
  return doc.y + 8;
}

/**
 * Add an empty place value chart for students to fill in.
 * @param {PDFDocument} doc
 * @param {number} y — top of chart
 * @param {string[]} headers — column headers (e.g., ["TTh","Th","H","T","O"])
 * @param {object} opts — { color, cellW, hdrH, valH, values, x }
 * @returns {{ y: number, bottomY: number }} positions for layout
 */
function addPvChartPdf(doc, y, headers, opts) {
  const o = opts || {};
  const n = headers.length;
  const cellW = o.cellW || 70;
  const hdrH = o.hdrH || 26;
  const valH = o.valH || 40;
  const color = o.color || "1B3A6B";
  const totalW = cellW * n;

  // Centre the chart horizontally unless x is explicitly provided
  const x = o.x != null
    ? o.x
    : PAGE.MARGIN + (PAGE.CONTENT_W - totalW) / 2;

  // Header row
  doc.save();
  headers.forEach((h, i) => {
    const cx = x + i * cellW;
    doc.rect(cx, y, cellW, hdrH).fill(hex(color));
    doc.fontSize(9).font("Sans-Bold").fillColor("#FFFFFF");
    doc.text(h, cx, y + 7, { width: cellW, align: "center" });
  });
  doc.restore();

  // Value row
  const values = o.values || [];
  doc.save();
  headers.forEach((_, i) => {
    const cx = x + i * cellW;
    doc.rect(cx, y + hdrH, cellW, valH)
      .lineWidth(STUDENT_RULE_WIDTH).strokeColor(STUDENT_RULE_COLOR).stroke();
    // Fill in values if provided (for answer keys)
    if (values[i] != null && values[i] !== "") {
      doc.fontSize(20).font("Sans-Bold").fillColor(hex("2D3142"));
      doc.text(String(values[i]), cx, y + hdrH + 8, { width: cellW, align: "center" });
    }
  });
  doc.restore();

  const bottomY = y + hdrH + valH;
  return { y, bottomY, x, totalW };
}

/**
 * Add a write-on line (for student answers).
 * @param {PDFDocument} doc
 * @param {string} label — e.g., "Numeral:", "Words:"
 * @param {number} y
 * @param {object} opts — { answer, lineWidth, color }
 * @returns {number} y after the line
 */
function addWriteLine(doc, label, y, opts) {
  const o = opts || {};
  const x = PAGE.MARGIN;
  doc.fontSize(11).font("Sans-Bold").fillColor("#000000");
  doc.text(label, x, y);

  const labelW = doc.widthOfString(label) + 8;
  const lineX = x + labelW;
  const lineY = y + 14;
  const lineW = (o.lineWidth || PAGE.CONTENT_W) - labelW;

  doc.save();
  doc.moveTo(lineX, lineY).lineTo(lineX + lineW, lineY)
    .strokeColor(STUDENT_RULE_COLOR).lineWidth(STUDENT_RULE_WIDTH).stroke();
  doc.restore();

  // Write answer if provided (for answer keys)
  if (o.answer) {
    doc.fontSize(11).font("Sans").fillColor(hex(o.color || "0F7F8C"));
    doc.text(o.answer, lineX + 4, y, { width: lineW - 8 });
  }

  return y + 24;
}

/**
 * Add a numbered problem with optional place value chart and write lines.
 * This is the main building block for PV worksheets.
 * @param {PDFDocument} doc
 * @param {number} num — problem number (1, 2, 3...)
 * @param {string} prompt — the question text
 * @param {number} y — starting y position
 * @param {object} opts — {
 *   headers: string[] — PV chart column headers (omit to skip chart),
 *   chartValues: (string|number)[] — pre-filled values for answer key,
 *   writeLines: { label, answer }[] — lines after chart,
 *   color: string — accent colour,
 *   problemBg: boolean — add light background to problem area
 * }
 * @returns {number} y after the problem
 */
function addProblem(doc, num, prompt, y, opts) {
  const o = opts || {};
  const x = PAGE.MARGIN;
  const color = o.color || "1B3A6B";

  y = ensureBlockFits(doc, y, measureProblemHeight(doc, prompt, o));

  // Problem number badge
  doc.save();
  doc.circle(x + 10, y + 8, 10).fill(hex(color));
  doc.fontSize(11).font("Sans-Bold").fillColor("#FFFFFF");
  doc.text(String(num), x + 2, y + 2, { width: 17, align: "center" });
  doc.restore();

  // Prompt text
  doc.fontSize(11).font("Sans").fillColor("#000000");
  doc.text(prompt, x + 28, y, { width: PAGE.CONTENT_W - 28 });
  y = doc.y + 10;

  // Place value chart
  if (o.headers) {
    const chart = addPvChartPdf(doc, y, o.headers, {
      color,
      values: o.chartValues,
    });
    y = chart.bottomY + 10;
  }

  // Write lines
  if (o.writeLines) {
    o.writeLines.forEach((wl) => {
      y = addWriteLine(doc, wl.label, y, { answer: wl.answer, color });
    });
  }

  // Spacing between problems
  y += 12;

  return y;
}

/**
 * Add a "First... Next... Then..." instruction block.
 * @param {PDFDocument} doc
 * @param {string[]} steps — array of step descriptions
 * @param {number} y
 * @param {object} opts — { color }
 * @returns {number} y after the block
 */
function addStepInstructions(doc, steps, y, opts) {
  const o = opts || {};
  const color = o.color || "1B3A6B";
  const x = PAGE.MARGIN;
  const labels = ["First:", "Next:", "Then:", "Finally:"];

  steps.forEach((step, i) => {
    const label = labels[i] || `Step ${i + 1}:`;
    doc.fontSize(11).font("Sans-Bold").fillColor(hex(color));
    doc.text(label + " ", x + 10, y, { continued: true });
    doc.font("Sans").fillColor("#000000");
    doc.text(step);
    y = doc.y + 6;
  });

  return y + 4;
}

/**
 * Add a light-background tip/instruction box.
 * @param {PDFDocument} doc
 * @param {string} text
 * @param {number} y
 * @param {object} opts — { color, icon }
 * @returns {number} y after the box
 */
function addTipBox(doc, text, y, opts) {
  const o = opts || {};
  const color = o.color || "0F7F8C";
  const x = PAGE.MARGIN;
  const w = PAGE.CONTENT_W;

  // Measure text height (use same font as render: Helvetica-Oblique)
  const textH = doc.fontSize(10).font("Sans-Italic").heightOfString(text, {
    width: w - 30,
  });
  const boxH = textH + 16;
  y = ensureBlockFits(doc, y, boxH + 10);

  doc.save();
  doc.roundedRect(x, y, w, boxH, 3).fill(lighten(color, 0.85));
  // Left accent
  doc.rect(x, y, 4, boxH).fill(hex(color));
  doc.restore();

  doc.fontSize(10).font("Sans-Italic").fillColor(hex("2D3142"));
  doc.text(text, x + 14, y + 8, { width: w - 30 });

  return y + boxH + 10;
}

/**
 * Add a footer to the current page.
 * @param {PDFDocument} doc
 * @param {string} text — footer text
 * @param {object} opts — { color }
 */
function addPdfFooter(doc, text, opts) {
  const o = opts || {};
  doc.fontSize(8).font("Sans").fillColor(hex(o.color || "9CA3AF"));
  doc.text(text, PAGE.MARGIN, FOOTER_Y, {
    width: PAGE.CONTENT_W,
    align: "center",
    lineBreak: false,
  });
}

/**
 * Add a blank lined area for extended writing.
 * @param {PDFDocument} doc
 * @param {number} y — starting y
 * @param {number} lineCount — number of lines
 * @param {object} opts — { lineSpacing }
 * @returns {number} y after the lined area
 */
function addLinedArea(doc, y, lineCount, opts) {
  const o = opts || {};
  const preferredSpacing = o.lineSpacing || 28;
  const minSpacing = o.minLineSpacing || Math.min(preferredSpacing, 20);
  const x = PAGE.MARGIN;
  const w = PAGE.CONTENT_W;
  let spacing = preferredSpacing;
  const available = CONTENT_BOTTOM - y;
  const required = lineCount * preferredSpacing;

  if (required > available) {
    const compactSpacing = Math.floor(available / Math.max(lineCount, 1));
    if (o.compact !== false && compactSpacing >= minSpacing) {
      spacing = compactSpacing;
    } else {
      doc.addPage();
      y = PAGE.MARGIN;
    }
  }

  if (y + lineCount * spacing > CONTENT_BOTTOM) {
    const refitSpacing = Math.floor((CONTENT_BOTTOM - y) / Math.max(lineCount, 1));
    if (o.compact !== false && refitSpacing >= minSpacing) {
      spacing = refitSpacing;
    }
  }

  doc.save();
  doc.strokeColor(STUDENT_RULE_COLOR).lineWidth(STUDENT_RULE_WIDTH);
  for (let i = 0; i < lineCount; i++) {
    const ly = y + i * spacing;
    doc.moveTo(x, ly).lineTo(x + w, ly).stroke();
  }
  doc.restore();

  return y + lineCount * spacing;
}

/**
 * Add a two-column graphic organiser.
 * @param {PDFDocument} doc
 * @param {string} leftHeader
 * @param {string} rightHeader
 * @param {number} y
 * @param {object} opts — { color, rows, rowH, leftContent, rightContent }
 * @returns {number} y after the organiser
 */
function addTwoColumnOrganiser(doc, leftHeader, rightHeader, y, opts) {
  const o = opts || {};
  const color = o.color || "1B3A6B";
  const x = PAGE.MARGIN;
  const colW = PAGE.CONTENT_W / 2;
  const hdrH = 26;
  const rows = o.rows || 4;
  const rowH = o.rowH || 50;

  // Headers
  doc.save();
  [leftHeader, rightHeader].forEach((h, i) => {
    const cx = x + i * colW;
    doc.rect(cx, y, colW, hdrH).fill(hex(color));
    doc.fontSize(10).font("Sans-Bold").fillColor("#FFFFFF");
    doc.text(h, cx, y + 7, { width: colW, align: "center" });
  });
  doc.restore();

  // Rows
  const leftContent = o.leftContent || [];
  const rightContent = o.rightContent || [];
  doc.save();
  for (let r = 0; r < rows; r++) {
    const ry = y + hdrH + r * rowH;
    [0, 1].forEach((i) => {
      const cx = x + i * colW;
      doc.rect(cx, ry, colW, rowH).lineWidth(STUDENT_RULE_WIDTH).strokeColor(STUDENT_RULE_COLOR).stroke();
      const content = i === 0 ? leftContent : rightContent;
      if (content[r]) {
        doc.fontSize(10).font("Sans").fillColor("#000000");
        doc.text(content[r], cx + 6, ry + 6, { width: colW - 12 });
      }
    });
  }
  doc.restore();

  return y + hdrH + rows * rowH + 10;
}

/**
 * Add a clear labelled cycle diagram for science worksheets and scaffolds.
 * Supports 4-stage cycles cleanly.
 *
 * @param {PDFDocument} doc
 * @param {number} y
 * @param {{label:string, color?:string}[]} stages
 * @param {object} opts
 * @returns {number}
 */
function addCycleDiagramPdf(doc, y, stages, opts) {
  const o = opts || {};
  const x = PAGE.MARGIN;
  const w = PAGE.CONTENT_W;
  const h = o.height || 220;
  const stageList = (stages || []).slice(0, 4);
  const centerX = x + w / 2;
  const centerY = y + h / 2 + 4;
  const orbitX = 150;
  const orbitY = 66;
  const nodeW = 112;
  const nodeH = 28;
  const lineColor = hex(o.lineColor || "6B7280");
  const centerLabel = o.centerLabel || "Cycle";

  y = ensureBlockFits(doc, y, h + 12);

  const positions = [
    { x: centerX - nodeW / 2, y: centerY - orbitY - nodeH / 2 - 28, lineX: x + w - 120, lineY: centerY - orbitY - 8 },
    { x: centerX + orbitX - nodeW / 2, y: centerY - nodeH / 2, lineX: x + w - 120, lineY: centerY + 8 },
    { x: centerX - nodeW / 2, y: centerY + orbitY - nodeH / 2 + 28, lineX: x + w - 120, lineY: centerY + orbitY + 36 },
    { x: centerX - orbitX - nodeW / 2, y: centerY - nodeH / 2, lineX: x + 18, lineY: centerY + 8 },
  ];

  function drawArrowWithHead(x1, y1, x2, y2) {
    const angle = Math.atan2(y2 - y1, x2 - x1);
    const head = 7;
    doc.save();
    doc.moveTo(x1, y1).lineTo(x2, y2).lineWidth(1.4).strokeColor(lineColor).stroke();
    doc.moveTo(x2, y2)
      .lineTo(x2 - head * Math.cos(angle - Math.PI / 6), y2 - head * Math.sin(angle - Math.PI / 6))
      .lineTo(x2 - head * Math.cos(angle + Math.PI / 6), y2 - head * Math.sin(angle + Math.PI / 6))
      .lineTo(x2, y2)
      .fill(lineColor);
    doc.restore();
  }

  // Center label
  doc.save();
  doc.roundedRect(centerX - 48, centerY - 18, 96, 36, 10)
    .lineWidth(1.2).strokeColor(hex(o.centerColor || "1B3A6B"))
    .fillAndStroke(lighten(o.centerColor || "1B3A6B", 0.88), hex(o.centerColor || "1B3A6B"));
  doc.fontSize(12).font("Sans-Bold").fillColor(hex(o.centerColor || "1B3A6B"));
  doc.text(centerLabel, centerX - 42, centerY - 7, { width: 84, align: "center" });
  doc.restore();

  // Nodes
  stageList.forEach((stage, index) => {
    const pos = positions[index];
    const color = hex((stage && stage.color) || ["1B3A6B", "0F7F8C", "C2742D", "2D8C4A"][index]);
    const labelText = o.showStageNames === false ? `${index + 1}` : `${index + 1}. ${String((stage && stage.label) || "")}`;

    doc.save();
    doc.roundedRect(pos.x, pos.y, nodeW, nodeH, 12)
      .lineWidth(1.2).strokeColor(color)
      .fillAndStroke(lighten(color, 0.9), color);
    doc.fontSize(9.5).font("Sans-Bold").fillColor(color);
    doc.text(labelText, pos.x + 8, pos.y + 9, { width: nodeW - 16, align: "center" });
    doc.restore();

    if (o.numberedLines !== false) {
      const lineStartX = pos.lineX + 22;
      doc.fontSize(10.5).font("Sans-Bold").fillColor("#000000");
      doc.text(`${index + 1}.`, pos.lineX, pos.lineY - 2, { width: 18, align: "right" });
      doc.moveTo(lineStartX, pos.lineY + 8).lineTo(lineStartX + 105, pos.lineY + 8)
        .strokeColor(STUDENT_RULE_COLOR).lineWidth(STUDENT_RULE_WIDTH).stroke();
    }
  });

  // Arrow loop
  drawArrowWithHead(centerX - 10, centerY - orbitY + 4, centerX + orbitX - 74, centerY - 16);
  drawArrowWithHead(centerX + orbitX - 8, centerY + 22, centerX + 18, centerY + orbitY + 24);
  drawArrowWithHead(centerX - 18, centerY + orbitY + 38, centerX - orbitX + 72, centerY + 22);
  drawArrowWithHead(centerX - orbitX + 8, centerY - 18, centerX - 20, centerY - orbitY + 2);

  return y + h + 10;
}

// ── Resource slide helper (for PPTX) ────────────────────────────────────────

/**
 * Add a "Teacher Resources" slide to a PPTX presentation.
 * Lists companion PDF files with clickable hyperlinks.
 *
 * @param {object} pres — PptxGenJS presentation object
 * @param {object[]} resources — [{ name, fileName, description }]
 * @param {object} theme — { C, FONT_H, FONT_B, addTopBar, addTitle, addFooter, addCard }
 * @param {string} footer — footer text
 * @param {string} notes — teacher notes
 * @returns {object} the slide
 */
function drawMockupTextPdf(doc, x, y, w, text, opts) {
  const o = opts || {};
  if (!text) return;
  doc.fontSize(o.fontSize || 10.5)
    .font(o.font || "Sans")
    .fillColor(hex(o.color || "243142"))
    .text(String(text), x, y, {
      width: w,
      align: o.align || "left",
    });
}

function drawLineSetPdf(doc, x, y, w, h, component, spec) {
  const count = Math.max(1, Number(component.count) || 3);
  const lineGap = component.lineGap != null ? component.lineGap : 4;
  const linePad = component.linePad != null ? component.linePad : 8;
  const lineH = Math.max(3, (h - linePad * 2 - lineGap * (count - 1)) / count);
  const widths = Array.isArray(component.widths) ? component.widths : [];
  const lineColor = hex(component.lineColor || spec.mutedLine || "A0A0A0");
  for (let index = 0; index < count; index += 1) {
    const ratio = widths[index] || (index === count - 1 ? 0.62 : index % 2 === 0 ? 0.92 : 0.82);
    doc.roundedRect(x + 6, y + linePad + index * (lineH + lineGap), Math.max(14, (w - 12) * ratio), lineH, 2).fill(lineColor);
  }
}

function drawPhotoPlaceholderPdf(doc, x, y, w, h, component, spec) {
  const bg = hex(component.fill || lightenHex(spec.accent, 0.9));
  const border = hex(component.border || spec.softBorder || "A0A0A0");
  doc.roundedRect(x, y, w, h, 6).lineWidth(0.8).strokeColor(border).fillAndStroke(bg, border);
  doc.rect(x + 4, y + 4, w - 8, h - 8).lineWidth(0.6).strokeColor(border).fillAndStroke(hex(lightenHex(component.fill || lightenHex(spec.accent, 0.9), 0.05)), border);
  doc.moveTo(x + w * 0.18, y + h * 0.72).lineTo(x + w * 0.4, y + h * 0.52).lineTo(x + w * 0.54, y + h * 0.72)
    .lineWidth(1.1).strokeColor(hex(spec.mutedLine)).stroke();
  doc.moveTo(x + w * 0.5, y + h * 0.72).lineTo(x + w * 0.66, y + h * 0.58).lineTo(x + w * 0.8, y + h * 0.72)
    .lineWidth(1.1).strokeColor(hex(spec.mutedLine)).stroke();
  doc.circle(x + w * 0.72, y + h * 0.2, Math.min(w, h) * 0.06).fill(hex(spec.accent));
}

function drawChartPlaceholderPdf(doc, x, y, w, h, component, spec) {
  const bg = hex(component.fill || "FFFFFF");
  const border = hex(component.border || spec.softBorder);
  doc.roundedRect(x, y, w, h, 6).lineWidth(0.8).strokeColor(border).fillAndStroke(bg, border);
  doc.moveTo(x + 8, y + h - 8).lineTo(x + w - 8, y + h - 8).lineWidth(0.8).strokeColor(hex(spec.mutedLine)).stroke();
  doc.moveTo(x + 8, y + 8).lineTo(x + 8, y + h - 8).lineWidth(0.8).strokeColor(hex(spec.mutedLine)).stroke();
  [0.28, 0.48, 0.68].forEach((pos, index) => {
    const height = h * (0.22 + index * 0.12);
    const fill = index === 1 ? hex(spec.accent) : hex(lightenHex(spec.accent, 0.38 + index * 0.12));
    doc.roundedRect(x + w * pos, y + h - 8 - height, w * 0.1, height, 3).fill(fill);
  });
}

function drawDiagramPlaceholderPdf(doc, x, y, w, h, component, spec) {
  const bg = hex(component.fill || lightenHex(spec.accent, 0.92));
  const border = hex(component.border || spec.softBorder);
  doc.roundedRect(x, y, w, h, 6).lineWidth(0.8).strokeColor(border).fillAndStroke(bg, border);
  const points = [
    { cx: 0.24, cy: 0.58 },
    { cx: 0.5, cy: 0.34 },
    { cx: 0.76, cy: 0.58 },
  ];
  doc.moveTo(x + w * points[0].cx, y + h * points[0].cy).lineTo(x + w * points[1].cx, y + h * points[1].cy)
    .lineWidth(0.9).strokeColor(hex(spec.mutedLine)).stroke();
  doc.moveTo(x + w * points[1].cx, y + h * points[1].cy).lineTo(x + w * points[2].cx, y + h * points[2].cy)
    .lineWidth(0.9).strokeColor(hex(spec.mutedLine)).stroke();
  points.forEach((point, index) => {
    const fill = index === 1 ? hex(spec.accent) : hex(lightenHex(spec.accent, 0.45));
    doc.circle(x + w * point.cx, y + h * point.cy, Math.min(w, h) * 0.06).fill(fill);
  });
}

function drawBrowserFramePlaceholderPdf(doc, x, y, w, h, component, spec) {
  const border = hex(component.border || spec.softBorder);
  doc.roundedRect(x, y, w, h, 6).lineWidth(0.8).strokeColor(border).fillAndStroke(hex(component.fill || "FFFFFF"), border);
  doc.roundedRect(x + 4, y + 4, w - 8, 16, 4).fill(hex(lightenHex(spec.accent, 0.92)));
  [0, 1, 2].forEach((index) => {
    doc.circle(x + 14 + index * 12, y + 12, 3).fill(hex(lightenHex(spec.accent, 0.5)));
  });
  doc.roundedRect(x + 8, y + 28, w * 0.28, h - 36, 4).fill(hex(lightenHex(spec.accent, 0.94)));
  doc.roundedRect(x + w * 0.4, y + 28, w * 0.5, h - 36, 4).lineWidth(0.8).strokeColor(border).fillAndStroke("#FFFFFF", border);
  drawLineSetPdf(doc, x + w * 0.4, y + 28, w * 0.5, h - 36, { count: 4, lineColor: spec.mutedLine }, spec);
}

function drawCardGridPlaceholderPdf(doc, x, y, w, h, component, spec) {
  const border = hex(component.border || spec.softBorder);
  doc.roundedRect(x, y, w, h, 6).lineWidth(0.8).strokeColor(border).fillAndStroke(hex(component.fill || "FFFFFF"), border);
  const rows = Math.max(1, Number(component.rows) || 2);
  const cols = Math.max(1, Number(component.cols) || 2);
  const gap = 4;
  const cardW = (w - gap * (cols + 1)) / cols;
  const cardH = (h - gap * (rows + 1)) / rows;
  for (let row = 0; row < rows; row += 1) {
    for (let col = 0; col < cols; col += 1) {
      const cardX = x + gap + col * (cardW + gap);
      const cardY = y + gap + row * (cardH + gap);
      doc.roundedRect(cardX, cardY, cardW, cardH, 4).lineWidth(0.8).strokeColor(border).fillAndStroke(hex(lightenHex(spec.accent, 0.95)), border);
      doc.roundedRect(cardX + 4, cardY + 4, cardW - 8, 8, 2).fill(hex(lightenHex(spec.accent, 0.25)));
      drawLineSetPdf(doc, cardX, cardY + 12, cardW, cardH - 14, { count: 2, lineColor: spec.mutedLine }, spec);
    }
  }
}

function drawHeroMockupPdf(doc, x, y, w, h, component, spec) {
  const mode = component.mode || "diagram";
  if (mode === "chart") {
    drawChartPlaceholderPdf(doc, x, y, w, h, component, spec);
  } else if (mode === "browserFrame") {
    drawBrowserFramePlaceholderPdf(doc, x, y, w, h, component, spec);
  } else if (mode === "cardGrid") {
    drawCardGridPlaceholderPdf(doc, x, y, w, h, component, spec);
  } else if (mode === "photo") {
    drawPhotoPlaceholderPdf(doc, x, y, w, h, component, spec);
  } else {
    drawDiagramPlaceholderPdf(doc, x, y, w, h, component, spec);
  }

  if (component.overlayText) {
    const overlayFill = hex(component.overlayFill || spec.accent);
    const overlayH = Math.min(18, h * 0.22);
    doc.roundedRect(x + 6, y + 6, w - 12, overlayH, 4).fill(overlayFill);
    drawMockupTextPdf(doc, x + 10, y + 8, w - 20, component.overlayText, {
      fontSize: component.overlayFontSize || 9,
      font: "Sans-Bold",
      color: component.textColor || "FFFFFF",
      align: component.align || "left",
    });
  }
}

function addPosterMockupPdf(doc, x, y, w, h, spec, opts) {
  const o = opts || {};
  if (!isStructuredMockupSpec(spec)) return y + h;

  const plan = createStructuredMockupPlan(spec, { x, y, w, h }, {
    innerPad: o.innerPad != null ? o.innerPad : 6,
    gap: o.gap != null ? o.gap : 4,
    minBlockH: 12,
  });
  const normalized = plan.normalized;
  const pageFill = hex(normalized.pageFill || o.pageFill || "FFFFFF");
  const pageBorder = hex(normalized.pageBorder || o.pageBorder || "9CA3AF");

  doc.save();
  doc.roundedRect(x, y, w, h, 8).lineWidth(1).strokeColor(pageBorder).fillAndStroke(pageFill, pageBorder);
  doc.restore();

  plan.blocks.forEach(({ component, x: innerX, y: cursorY, w: innerW, h: blockH }) => {
    const textColor = hex(component.textColor || normalized.textColor || "243142");

    if (component.kind === "masthead") {
      const fill = hex(component.fill || normalized.accent);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.6).strokeColor(fill).fillAndStroke(fill, fill);
      drawMockupTextPdf(doc, innerX + 6, cursorY + Math.max(2, blockH * 0.18), innerW - 12, component.text, {
        fontSize: component.fontSize || (blockH > 22 ? 10.5 : 9),
        font: "Sans-Bold",
        color: component.textColor || "FFFFFF",
        align: component.align || "center",
      });
    } else if (component.kind === "nav") {
      const fill = hex(component.fill || normalized.softFill);
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      drawMockupTextPdf(doc, innerX + 6, cursorY + Math.max(2, blockH * 0.18), innerW - 12, component.text, {
        fontSize: component.fontSize || 8,
        font: "Sans-Bold",
        color: component.textColor || normalized.textColor,
      });
    } else if (component.kind === "heading" || component.kind === "subheading") {
      const fill = hex(component.fill || "FFFFFF");
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      drawMockupTextPdf(doc, innerX + 6, cursorY + Math.max(2, blockH * 0.18), innerW - 12, component.text, {
        fontSize: component.fontSize || (component.kind === "heading" ? 10.5 : 9),
        font: component.kind === "heading" ? "Sans-Bold" : "Sans",
        color: component.textColor || (component.kind === "heading" ? normalized.accent : normalized.textColor),
      });
    } else if (component.kind === "hero") {
      drawHeroMockupPdf(doc, innerX, cursorY, innerW, blockH, component, normalized);
    } else if (component.kind === "chart") {
      drawChartPlaceholderPdf(doc, innerX, cursorY, innerW, blockH, component, normalized);
    } else if (component.kind === "stat") {
      const fill = hex(component.fill || lightenHex(normalized.accent, 0.1));
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.6).strokeColor(fill).fillAndStroke(fill, fill);
      drawMockupTextPdf(doc, innerX + 6, cursorY + Math.max(2, blockH * 0.18), innerW - 12, component.text, {
        fontSize: component.fontSize || 10,
        font: "Sans-Bold",
        color: component.textColor || "FFFFFF",
        align: component.align || "center",
      });
    } else if (component.kind === "cta" || component.kind === "footerBand") {
      const outerFill = hex(component.kind === "cta" ? "FFFFFF" : (component.fill || normalized.softFill));
      const outerBorder = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(outerBorder).fillAndStroke(outerFill, outerBorder);
      const buttonW = component.kind === "cta" ? innerW * 0.64 : innerW;
      const buttonX = component.kind === "cta" ? innerX + (innerW - buttonW) / 2 : innerX;
      const fill = hex(component.fill || normalized.accent);
      doc.roundedRect(buttonX, cursorY + 4, buttonW, Math.max(8, blockH - 8), 4).fill(fill);
      drawMockupTextPdf(doc, buttonX + 6, cursorY + Math.max(6, blockH * 0.24), buttonW - 12, component.text, {
        fontSize: component.fontSize || 9,
        font: "Sans-Bold",
        color: component.textColor || "FFFFFF",
        align: component.align || "center",
      });
    } else if (component.kind === "textBlock") {
      const fill = hex(component.fill || "FFFFFF");
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      drawLineSetPdf(doc, innerX, cursorY, innerW, blockH, component, normalized);
    } else if (component.kind === "caption") {
      const fill = hex(component.fill || normalized.softFill);
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      drawMockupTextPdf(doc, innerX + 6, cursorY + Math.max(2, blockH * 0.18), innerW - 12, component.text, {
        fontSize: component.fontSize || 8.2,
        font: "Sans-Italic",
        color: component.textColor || normalized.textColor,
      });
    } else if (component.kind === "quote") {
      const fill = hex(component.fill || "FFFFFF");
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      doc.rect(innerX + 4, cursorY + 4, 4, blockH - 8).fill(hex(component.accent || normalized.accent));
      drawMockupTextPdf(doc, innerX + 12, cursorY + Math.max(2, blockH * 0.18), innerW - 18, component.text, {
        fontSize: component.fontSize || 8.8,
        font: "Sans-Italic",
        color: component.textColor || normalized.textColor,
      });
    } else if (component.kind === "iconRow") {
      const fill = hex(component.fill || "FFFFFF");
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      const count = Math.max(3, Number(component.count) || 4);
      const gapW = innerW / (count + 1);
      for (let index = 0; index < count; index += 1) {
        const fillColor = index === 0 ? hex(normalized.accent) : hex(lightenHex(normalized.accent, 0.45));
        doc.circle(innerX + gapW * (index + 0.9), cursorY + blockH * 0.33, 5).fill(fillColor);
        doc.roundedRect(innerX + gapW * (index + 0.62), cursorY + blockH * 0.63, 16, 3, 1).fill(hex(normalized.mutedLine));
      }
    } else if (component.kind === "sidebar") {
      const fill = hex(component.fill || "FFFFFF");
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      doc.rect(innerX, cursorY, innerW * 0.22, blockH).fill(hex(lightenHex(component.fill || normalized.accent, 0.86)));
      drawLineSetPdf(doc, innerX + innerW * 0.24, cursorY, innerW * 0.72, blockH, { count: 3, lineColor: normalized.mutedLine }, normalized);
    } else {
      const fill = hex(component.fill || normalized.softFill);
      const border = hex(component.border || normalized.softBorder);
      doc.roundedRect(innerX, cursorY, innerW, blockH, 5).lineWidth(0.8).strokeColor(border).fillAndStroke(fill, border);
      drawMockupTextPdf(doc, innerX + 6, cursorY + Math.max(2, blockH * 0.18), innerW - 12, component.text, {
        fontSize: component.fontSize || 9,
        font: "Sans-Bold",
        color: textColor,
      });
    }

  });

  return y + h;
}

function addPosterPairPdf(doc, y, leftPoster, rightPoster, opts) {
  const o = opts || {};
  const labelH = 14;
  const posterH = o.posterH || 140;
  const gap = o.gap != null ? o.gap : 18;
  const totalH = labelH + 6 + posterH;
  y = ensureBlockFits(doc, y, totalH + 8);

  const x = PAGE.MARGIN;
  const pairW = PAGE.CONTENT_W;
  const posterW = (pairW - gap) / 2;
  const leftTitle = o.leftTitle || "Poster A";
  const rightTitle = o.rightTitle || "Poster B";
  const color = hex(o.color || "1B3A6B");

  doc.fontSize(11).font("Sans-Bold").fillColor(color);
  doc.text(leftTitle, x, y, { width: posterW });
  doc.text(rightTitle, x + posterW + gap, y, { width: posterW });

  addPosterMockupPdf(doc, x, y + labelH + 6, posterW, posterH, leftPoster, o.leftOpts);
  addPosterMockupPdf(doc, x + posterW + gap, y + labelH + 6, posterW, posterH, rightPoster, o.rightOpts);
  return y + totalH + 10;
}

/**
 * Render the §44 structured Teacher Resources slide. Accepts a config
 * object describing all classroom material types (PDFs, manipulatives,
 * board setup, videos, supplied URLs, OCHRE refs) and renders them in
 * a two-column layout.
 */
function addRichResourceSlide(pres, config, theme, footer, notes) {
  const { C: TC, FONT_H: FH, FONT_B: FB } = theme;
  const s = pres.addSlide();
  const cfg = config || {};
  const resources = Array.isArray(cfg.resources) ? cfg.resources : [];
  const groups = [
    { label: "Manipulatives", items: cfg.manipulatives },
    { label: "Mini-whiteboards & student tools", items: cfg.studentTools },
    { label: "Routine icons used", items: cfg.routineIcons },
    { label: "Teacher board setup", items: cfg.boardSetup },
    { label: "Videos & media", items: cfg.videos },
    { label: "Supplied URLs", items: cfg.urls },
    { label: "OCHRE / source materials", items: cfg.ochre },
  ].filter((g) => Array.isArray(g.items) && g.items.length > 0)
    .map((g) => ({ label: g.label, items: g.items.map((e) => String(e == null ? "" : e).trim()).filter(Boolean) }));

  const ink = TC.NAVY || TC.PRIMARY || "1B3A6B";
  const muted = TC.MUTED || "6B7280";
  const badgeColor = TC.TEAL || TC.SECONDARY || "0F7F8C";

  // Same chrome as every other slide: theme background, badge and title.
  s.background = { color: TC.BG_LIGHT || TC.CREAM || "F4F7FF" };
  s.addShape("rect", { x: 0, y: 0, w: 10, h: 0.06, fill: { color: ink } });
  if (theme.addBadge && theme.addTitle) {
    theme.addBadge(s, "Teacher Resources", { color: badgeColor });
    theme.addTitle(s, "Materials & references", { color: ink });
  } else {
    s.addShape("roundRect", { x: 0.5, y: 0.2, w: 2.8, h: 0.36, rectRadius: 0.08, fill: { color: badgeColor } });
    s.addText("Teacher Resources", {
      x: 0.5, y: 0.2, w: 2.8, h: 0.36, fontSize: 11, fontFace: FB, color: TC.WHITE || "FFFFFF",
      align: "center", valign: "middle", bold: true, margin: 0,
    });
    s.addText("Materials & references", {
      x: 0.5, y: 0.65, w: 9, h: 0.55, fontSize: 24, fontFace: FH, color: ink, bold: true, margin: 0,
    });
  }

  s.addText(resources.length ? "Click a resource to open it. Print before the session." : "No printed student resources required.", {
    x: 0.5, y: 1.3, w: 9, h: 0.3,
    fontSize: 13, fontFace: FB, color: muted, italic: true, margin: 0,
  });

  const colTop = 1.75;
  const colBottom = 5.05;
  const colH = colBottom - colTop;
  const useTwoCols = resources.length > 0 && groups.length > 0;
  const leftX = 0.5;
  const leftW = useTwoCols ? 4.55 : 9;
  const rightX = leftX + leftW + 0.3;
  const rightW = 9.5 - rightX;

  // Rough wrapped-line count for body text at pt in a box w inches wide.
  const linesFor = (text, pt, w) => {
    const perLine = Math.max(1, Math.floor(w / (pt * 0.5 / 72)));
    return Math.max(1, Math.ceil(String(text).length / perLine));
  };

  if (resources.length > 0) {
    // Seven or more resources: tighter cards, the name plus a one-line
    // description in small type, so nothing overlaps the next card or the footer.
    const crowded = resources.length > 6;
    const gap = crowded ? 0.08 : 0.18;
    const cardH = Math.min(1.0, (colH - gap * (resources.length - 1)) / resources.length);
    const baseName = crowded ? Math.min(13, Math.floor(cardH * 72 * 0.42)) : (cardH >= 0.8 ? 16 : 14);
    const descSize = crowded ? 8 : (cardH >= 0.8 ? 12 : 11);
    resources.forEach((res, i) => {
      const displayName = cleanResourceLabel(res.name) || resourceNameFromFileName(res.fileName);
      const cy = colTop + i * (cardH + gap);
      s.addShape("roundRect", {
        x: leftX, y: cy, w: leftW, h: cardH, rectRadius: 0.08,
        fill: { color: TC.WHITE || "FFFFFF" },
        shadow: { type: "outer", blur: 4, offset: 1, color: "000000", opacity: 0.10, angle: 135 },
      });
      s.addShape("rect", { x: leftX, y: cy, w: 0.06, h: cardH, fill: { color: badgeColor } });
      const ICON_D = Math.min(0.46, cardH - 0.08);
      s.addShape("roundRect", {
        x: leftX + 0.2, y: cy + (cardH - ICON_D) / 2, w: ICON_D, h: ICON_D, rectRadius: ICON_D / 2,
        fill: { color: TC.CORAL || TC.ALERT || "C94030" },
      });
      s.addText("PDF", {
        x: leftX + 0.2, y: cy + (cardH - ICON_D) / 2, w: ICON_D, h: ICON_D,
        fontSize: 10, fontFace: FB, color: TC.WHITE || "FFFFFF",
        align: "center", valign: "middle", bold: true, margin: 0,
      });
      const textX = leftX + 0.82;
      const textW = leftW - 0.97;
      // One line for the name: heading faces run wide, so step down until it fits.
      let nameSize = baseName;
      while (nameSize > Math.min(11, baseName) && String(displayName).length * nameSize * 0.62 / 72 > textW) nameSize -= 1;
      const nameH = nameSize * 1.25 / 72;
      // The description gets only the lines the card can hold (renderers that
      // ignore shrink-on-overflow would spill it onto the next card): step the
      // size down to 9pt, trim to whole words, or leave it out. A crowded
      // slide keeps its one small line and trims to that.
      let desc = res.description ? String(res.description) : "";
      let dSize = descSize;
      let maxLines = 1;
      if (!crowded) {
        const roomFor = (pt) => Math.floor((cardH - 0.1 - nameH - 0.05) / (pt * 1.25 / 72));
        while (desc && dSize > 9 && roomFor(dSize) < Math.min(2, linesFor(desc, dSize, textW))) dSize -= 1;
        maxLines = Math.min(2, roomFor(dSize));
        if (desc && maxLines < 1) desc = "";
      }
      if (desc && linesFor(desc, dSize, textW) > maxLines) {
        const perLine = Math.max(1, Math.floor(textW / (dSize * 0.5 / 72)));
        const words = desc.split(" ");
        let cut = "";
        while (words.length && (cut + " " + words[0]).trim().length + 3 <= perLine * maxLines) cut = (cut + " " + words.shift()).trim();
        desc = cut.replace(/[.,;:]$/, "") + "...";
      }
      const hasDesc = Boolean(desc);
      const blockH = nameH + (hasDesc ? 0.05 + Math.min(maxLines, linesFor(desc, dSize, textW)) * dSize * 1.25 / 72 : 0);
      const textY = cy + Math.max(crowded ? 0 : 0.08, (cardH - blockH) / 2);
      // Hyperlink lives in run options, NOT the addText options level:
      // options-level hyperlink makes PptxGenJS also link the whole text box
      // (shape-level hlinkClick), so clicking anywhere in the card follows it.
      s.addText([{
        text: String(displayName),
        options: { hyperlink: { url: res.fileName, tooltip: "Open " + displayName }, color: ink },
      }], {
        x: textX, y: textY, w: textW, h: nameH,
        fontSize: nameSize, fontFace: FH, color: ink, bold: true, margin: 0, valign: "middle",
      });
      if (hasDesc) {
        s.addText(desc, {
          x: textX, y: textY + nameH + 0.05, w: textW, h: Math.max(crowded ? 0.12 : 0.2, cy + cardH - (crowded ? 0.02 : 0.06) - (textY + nameH + 0.05)),
          fontSize: dSize, fontFace: FB, color: muted, valign: "top",
          margin: 0, fit: "shrink", shrinkText: true,
        });
      }
    });
  }

  if (groups.length > 0) {
    const groupX = useTwoCols ? rightX : leftX;
    const groupW = useTwoCols ? rightW : leftW;
    // One text box for every group, so the renderer does the spacing. The
    // size is the largest that fits the column by a conservative estimate.
    const heightAt = (pt) => groups.reduce((sum, g) => {
      const lines = g.items.reduce((n, item) => n + linesFor(item, pt, groupW - 0.4), 0);
      return sum + (pt + 1) * 1.3 / 72 + lines * pt * 1.3 / 72 + pt * 0.6 / 72;
    }, 0);
    let itemSize = 15;
    while (itemSize > 11 && heightAt(itemSize) > colH) itemSize -= 1;
    const runs = [];
    groups.forEach((g, gi) => {
      runs.push({
        text: g.label,
        options: {
          bold: true, color: badgeColor, fontSize: itemSize + 1, breakLine: true,
          paraSpaceBefore: gi === 0 ? 0 : Math.round(itemSize * 0.7), paraSpaceAfter: 2,
        },
      });
      g.items.forEach((entry, idx) => {
        const last = gi === groups.length - 1 && idx === g.items.length - 1;
        runs.push({
          text: entry,
          options: { bullet: true, fontSize: itemSize, color: TC.CHARCOAL || "1F2937", breakLine: !last, paraSpaceAfter: 2 },
        });
      });
    });
    s.addText(runs, {
      x: groupX, y: colTop, w: groupW, h: colH,
      fontFace: FB, valign: "top", margin: 0,
      fit: "shrink", shrinkText: true,
    });
  }

  if (theme.addFooter && footer) theme.addFooter(s, footer);
  else if (footer) {
    s.addText(footer, { x: 0.5, y: 5.3, w: 9, h: 0.2, fontSize: 9, fontFace: FB, color: muted, margin: 0 });
  }
  if (notes) s.addNotes(notes);
  return s;
}

function computeResourceCardLayout(resourceCount) {
  const startY = 1.7;
  const safeBottom = 5.1;
  const columns = resourceCount > 4 ? 2 : 1;
  const rows = Math.max(1, Math.ceil(resourceCount / columns));
  const gap = columns === 2 ? 0.12 : 0.15;
  const colGap = 0.3;
  const colW = columns === 2 ? (9 - colGap) / 2 : 9;
  const rawCardH = (safeBottom - startY - gap * Math.max(rows - 1, 0)) / rows;
  const cardH = Math.min(0.7, Math.max(0.36, rawCardH));

  return {
    startY,
    columns,
    rows,
    gap,
    colGap,
    colW,
    cardH,
    isTooDense: resourceCount > 0 && rawCardH < 0.45,
  };
}

function getResourceCardFrame(layout, index) {
  const col = layout.columns === 2 ? index % 2 : 0;
  const row = layout.columns === 2 ? Math.floor(index / 2) : index;
  return {
    x: 0.5 + col * (layout.colW + layout.colGap),
    y: layout.startY + row * (layout.cardH + layout.gap),
    w: layout.colW,
    h: layout.cardH,
  };
}

function drawLegacyResourceCard(slide, res, index, layout, themeParts) {
  const { TC, FH, FB, badgeColor } = themeParts;
  const frame = getResourceCardFrame(layout, index);
  const resourceFile = res.fileName || "";
  const displayName = cleanResourceLabel(res.name) || resourceNameFromFileName(resourceFile);

  slide.addShape("roundRect", {
    x: frame.x, y: frame.y, w: frame.w, h: frame.h, rectRadius: 0.08,
    fill: { color: TC.WHITE || "FFFFFF" },
    shadow: { type: "outer", blur: 4, offset: 1, color: "000000", opacity: 0.10, angle: 135 },
  });

  slide.addShape("rect", {
    x: frame.x, y: frame.y, w: 0.06, h: frame.h,
    fill: { color: badgeColor },
  });

  const iconD = Math.min(0.46, Math.max(0.34, frame.h - 0.24));
  const iconY = frame.y + (frame.h - iconD) / 2;
  slide.addShape("roundRect", {
    x: frame.x + 0.25, y: iconY, w: iconD, h: iconD, rectRadius: iconD / 2,
    fill: { color: TC.CORAL || "C94030" },
  });
  slide.addText("PDF", {
    x: frame.x + 0.25, y: iconY, w: iconD, h: iconD,
    fontSize: layout.columns === 2 ? 8 : 9, fontFace: FB, color: TC.WHITE || "FFFFFF",
    align: "center", valign: "middle", bold: true, margin: 0,
  });

  // Hyperlink in run options only (options-level would also link the box).
  slide.addText([{
    text: String(displayName),
    options: {
      hyperlink: { url: resourceFile, tooltip: "Open " + displayName },
      color: TC.NAVY || "1B3A6B",
    },
  }], {
    x: frame.x + 0.86, y: frame.y + 0.08, w: frame.w - 1.06, h: Math.min(0.3, frame.h - 0.16),
    fontSize: layout.columns === 2 ? 12 : 14, fontFace: FH, color: TC.NAVY || "1B3A6B",
    bold: true, margin: 0,
    fit: "shrink", shrinkText: true,
  });

  if (res.description && frame.h >= 0.55) {
    slide.addText(res.description, {
      x: frame.x + 0.86, y: frame.y + 0.38, w: frame.w - 1.06, h: frame.h - 0.44,
      fontSize: layout.columns === 2 ? 8.5 : 10, fontFace: FB, color: TC.MUTED || "6B7280",
      margin: 0, fit: "shrink", shrinkText: true,
    });
  }
}

function addResourceSlide(pres, resources, theme, footer, notes) {
  // Structured §44 config object (manipulatives, board setup, videos, URLs,
  // OCHRE) routes to the rich slide; a flat array uses the legacy renderer.
  if (resources && !Array.isArray(resources) && typeof resources === "object") {
    return addRichResourceSlide(pres, resources, theme, footer, notes);
  }

  const { C: TC, FONT_H: FH, FONT_B: FB } = theme;
  const s = pres.addSlide();

  // Background + top bar
  s.background = { color: TC.CREAM || "F4F7FF" };
  s.addShape("rect", {
    x: 0, y: 0, w: 10, h: 0.06,
    fill: { color: TC.NAVY || "1B3A6B" },
  });

  // Badge
  const badgeColor = TC.TEAL || "0F7F8C";
  s.addShape("roundRect", {
    x: 0.5, y: 0.2, w: 2.8, h: 0.36, rectRadius: 0.08,
    fill: { color: badgeColor },
  });
  s.addText("Printable Resources", {
    x: 0.5, y: 0.2, w: 2.8, h: 0.36,
    fontSize: 11, fontFace: FB, color: TC.WHITE || "FFFFFF",
    align: "center", valign: "middle", bold: true, margin: 0,
  });

  // Title
  s.addText("Teacher Resources", {
    x: 0.5, y: 0.65, w: 9, h: 0.55,
    fontSize: 24, fontFace: FH, color: TC.NAVY || "1B3A6B",
    bold: true, margin: 0,
  });

  // Instruction text
  s.addText("Click any resource below to open the PDF. Print before the session.", {
    x: 0.5, y: 1.2, w: 9, h: 0.3,
    fontSize: 12, fontFace: FB, color: TC.MUTED || "6B7280",
    italic: true, margin: 0,
  });

  // Resource cards
  const resourceList = Array.isArray(resources) ? resources : [];
  const cardLayout = computeResourceCardLayout(resourceList.length);
  if (cardLayout.isTooDense) {
    console.warn("[addResourceSlide] resource list is too long for one slide; card text may shrink.");
  }

  resourceList.forEach((res, i) => {
    drawLegacyResourceCard(s, res, i, cardLayout, { TC, FH, FB, badgeColor });
  });

  if (footer) {
    s.addText(footer, {
      x: 0.5, y: 5.3, w: 9, h: 0.2,
      fontSize: 9, fontFace: FB, color: TC.MUTED || "6B7280", margin: 0,
    });
  }
  if (notes) s.addNotes(notes);

  return s;
}

/* ────────────────────────────────────────────────────────────────────────
 * PDF manipulative twins
 *
 * Paper versions of the slide visual-anchor helpers, so worksheets and
 * enabling scaffolds show the SAME representation students saw on screen
 * (megaprompt section 0a item 16). Never hand-draw these with raw
 * doc.rect/doc.moveTo in a build script - use or extend these.
 * All return the next usable y.
 * ──────────────────────────────────────────────────────────────────────── */

/**
 * Tens frame: 2 rows of 5 cells, first `filled` cells get a counter.
 * opts: { cellSize=32, fillColor, borderColor }
 */
function addTenFramePdf(doc, x, y, filled, opts) {
  const o = opts || {};
  const cell = o.cellSize || 32;
  const fillColor = o.fillColor || "#1B3A6B";
  const borderColor = o.borderColor || "#000000";
  const count = Math.max(0, Math.min(10, Math.floor(filled || 0)));
  doc.save();
  for (let row = 0; row < 2; row += 1) {
    for (let col = 0; col < 5; col += 1) {
      const cx = x + col * cell;
      const cy = y + row * cell;
      doc.lineWidth(1.2).strokeColor(borderColor).rect(cx, cy, cell, cell).stroke();
      if (row * 5 + col < count) {
        doc.circle(cx + cell / 2, cy + cell / 2, cell * 0.32).fillColor(fillColor).fill();
      }
    }
  }
  doc.restore();
  return y + cell * 2 + 10;
}

/**
 * 10x10 hundred grid - the paper twin of the slide's addAreaModel, so a
 * worksheet shows the SAME representation students met on screen. Cells fill
 * column by column (full columns first, then part of the next), matching the
 * on-screen model exactly.
 * opts: { x=55, size=140, fillColor, borderColor, label }
 */
function addHundredGridPdf(doc, y, shaded, opts) {
  const o = opts || {};
  const x = o.x || 55;
  const size = o.size || 140;
  const cell = size / 10;
  const fillColor = o.fillColor || "#1B3A6B";
  const borderColor = o.borderColor || "#000000";
  const count = Math.max(0, Math.min(100, Math.floor(shaded || 0)));
  const fullCols = Math.floor(count / 10);
  const extra = count % 10;

  doc.save();
  for (let col = 0; col < 10; col += 1) {
    for (let row = 0; row < 10; row += 1) {
      const cx = x + col * cell;
      const cy = y + row * cell;
      const isFilled = col < fullCols || (col === fullCols && row < extra);
      if (isFilled) {
        doc.rect(cx, cy, cell, cell).fillColor(fillColor).fill();
      }
      doc.lineWidth(0.5).strokeColor(borderColor).rect(cx, cy, cell, cell).stroke();
    }
  }
  doc.restore();

  if (o.label) {
    doc.fontSize(10).font("Sans").fillColor("#6B7280");
    doc.text(String(o.label), x, y + size + 4, { width: size, align: "center" });
    return y + size + 20;
  }
  return y + size + 8;
}

/**
 * `count` separate whole strips, each split into `parts` equal cells
 * (parts <= 1 leaves the whole blank for the student to partition).
 * Strips keep a visible gap so separate wholes read as separate wholes.
 * opts: { x=55, stripW=380, stripH=26, gap=12, label="1 whole" }
 */
function addFractionStripsPdf(doc, y, count, parts, opts) {
  const o = opts || {};
  const x = o.x || 55;
  const w = o.stripW || 380;
  const h = o.stripH || 26;
  const gap = o.gap != null ? o.gap : 12;
  const label = o.label != null ? o.label : "1 whole";
  for (let s = 0; s < count; s += 1) {
    const sy = y + s * (h + gap);
    doc.save();
    doc.lineWidth(1.2).strokeColor("#000000").rect(x, sy, w, h).stroke();
    if (parts > 1) {
      const cw = w / parts;
      for (let i = 1; i < parts; i += 1) {
        doc.moveTo(x + i * cw, sy).lineTo(x + i * cw, sy + h).stroke();
      }
    }
    doc.restore();
    if (label) {
      doc.fontSize(10).font("Sans").fillColor("#6B7280");
      doc.text(label, x + w + 10, sy + h / 2 - 6, { lineBreak: false });
    }
  }
  return y + count * (h + gap) + 6;
}

/**
 * Number line 0..end with arrowheads. tickDenom = ticks per whole
 * (1 = whole-number ticks only so students mark the parts themselves).
 * opts: { x=65, width=430, labelWholes=true }
 */
function addNumberLinePdf(doc, y, end, tickDenom, opts) {
  const o = opts || {};
  const x = o.x || 65;
  const w = o.width || 430;
  const denom = Math.max(1, tickDenom || 1);
  const totalTicks = end * denom;
  const stepW = w / totalTicks;
  doc.save();
  doc.lineWidth(1.4).strokeColor("#000000");
  doc.moveTo(x, y).lineTo(x + w, y).stroke();
  // Arrowheads
  doc.polygon([x - 10, y], [x - 2, y - 4], [x - 2, y + 4]).fillColor("#000000").fill();
  doc.polygon([x + w + 10, y], [x + w + 2, y - 4], [x + w + 2, y + 4]).fill();
  doc.strokeColor("#000000");
  for (let i = 0; i <= totalTicks; i += 1) {
    const tx = x + i * stepW;
    const whole = i % denom === 0;
    const th = whole ? 9 : 6;
    doc.lineWidth(whole ? 1.4 : 1).moveTo(tx, y - th).lineTo(tx, y + th).stroke();
    if (whole && o.labelWholes !== false) {
      doc.fontSize(11).font("Sans-Bold").fillColor("#000000");
      doc.text(String(i / denom), tx - 8, y + 13, { width: 16, align: "center", lineBreak: false });
    }
  }
  doc.restore();
  return y + 36;
}

/**
 * Part-part-whole mat: whole box on top, two part boxes below, connectors.
 * Pass null for any value to leave the box blank for the student.
 * opts: { x=55, width=300, boxH=44, whole, partA, partB }
 */
function addPpwMatPdf(doc, y, opts) {
  const o = opts || {};
  const x = o.x || 55;
  const w = o.width || 300;
  const boxH = o.boxH || 44;
  const wholeW = w * 0.5;
  const partW = w * 0.46;
  const partY = y + boxH + 26;

  function box(bx, by, bw, caption, value) {
    doc.save();
    doc.lineWidth(1.4).strokeColor("#000000").rect(bx, by, bw, boxH).stroke();
    doc.fontSize(9).font("Sans").fillColor("#6B7280");
    doc.text(caption, bx + 5, by + 4, { lineBreak: false });
    if (value != null && value !== "") {
      doc.fontSize(20).font("Sans-Bold").fillColor("#000000");
      doc.text(String(value), bx, by + boxH / 2 - 10, { width: bw, align: "center", lineBreak: false });
    }
    doc.restore();
  }

  doc.save();
  doc.lineWidth(1.2).strokeColor("#000000");
  doc.moveTo(x + w / 2, y + boxH).lineTo(x + partW / 2, partY).stroke();
  doc.moveTo(x + w / 2, y + boxH).lineTo(x + w - partW / 2, partY).stroke();
  doc.restore();

  box(x + (w - wholeW) / 2, y, wholeW, "Whole", o.whole);
  box(x, partY, partW, "Part", o.partA);
  box(x + w - partW, partY, partW, "Part", o.partB);
  return partY + boxH + 12;
}

module.exports = {
  // Constants
  PAGE,
  // Utilities
  hex, lighten,
  cleanResourceLabel,
  getSessionResourceFolder,
  formatSessionResourceName,
  formatSessionResourceFileName,
  makeSessionResource,
  // Document lifecycle
  createPdf, writePdf,
  // Page elements
  addPdfHeader, addSectionHeading, addBodyText,
  addPvChartPdf, addWriteLine, addProblem,
  addStepInstructions, addTipBox, addPdfFooter,
  addLinedArea, addTwoColumnOrganiser, addCycleDiagramPdf, addPosterMockupPdf, addPosterPairPdf,
  // Manipulative twins (paper versions of the slide visual anchors)
  addTenFramePdf, addFractionStripsPdf, addNumberLinePdf, addPpwMatPdf,
  addHundredGridPdf,
  // PPTX integration
  addResourceSlide,
  addRichResourceSlide,
};
