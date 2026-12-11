/**
 * Week 5, Sessions 3-5 - printable resources for the CATCH deck.
 *
 * Regenerates the twelve PDFs in
 *   output/CATCH_Week5_Sessions3-5_AddSub/Resources/
 * so they match the questions on the slides, and so every sheet follows the
 * house rules:
 *   - every sheet opens with a worked example of exactly what students must do
 *   - the enabling scaffold pre-draws the template and the visual aid
 *   - the practice sheet leaves real working space, not a single line
 *
 * Usage:  node builds/build_catch_w5s345_resources.js
 */

const fs = require("fs");
const path = require("path");
const {
  PAGE,
  hex,
  createPdf,
  writePdf,
  addPdfHeader,
  addSectionHeading,
  addBodyText,
  addTipBox,
  addPdfFooter,
} = require("../themes/pdf_helpers");

const OUT_DIR = path.join(
  __dirname, "..", "output", "CATCH_Week5_Sessions3-5_AddSub", "Resources"
);
const LESSON_INFO = "Week 5 | Year 3/4 Numeracy";

const COL = {
  practice: "3E4A43",
  enabler: "E8711C",
  extension: "6AA84F",
  answers: "1F77B4",
  ink: "2D3142",
  faint: "9CA3AF",
  rule: "6B7280",
  accent: "C0392B",
};

const BOTTOM = PAGE.H - PAGE.MARGIN - 24;

/* ─────────────────────────── low level drawing ─────────────────────────── */

/** Start a new page if `need` points will not fit. Returns the usable y. */
function ensure(doc, y, need) {
  if (y + need <= BOTTOM) return y;
  doc.addPage();
  return PAGE.MARGIN;
}

/** Dark banner used to open a worked example. */
function workedBanner(doc, y, text) {
  y = ensure(doc, y, 34);
  doc.save();
  doc.roundedRect(PAGE.MARGIN, y, PAGE.CONTENT_W, 24, 4).fill(hex(COL.ink));
  doc.fontSize(11).font("Sans-Bold").fillColor("#FFFFFF");
  doc.text(text, PAGE.MARGIN + 10, y + 7, { width: PAGE.CONTENT_W - 20 });
  doc.restore();
  return y + 34;
}

/** Numbered question label. */
function qLabel(doc, y, text, opts) {
  const o = opts || {};
  y = ensure(doc, y, 24);
  doc.fontSize(o.size || 12).font("Sans-Bold").fillColor(hex(o.color || COL.ink));
  doc.text(text, PAGE.MARGIN, y, { width: PAGE.CONTENT_W });
  return y + (o.size || 12) + 8;
}

/** Open box for student working. */
function workSpace(doc, y, h, label) {
  y = ensure(doc, y, h + 12);
  doc.save();
  doc.rect(PAGE.MARGIN, y, PAGE.CONTENT_W, h)
    .lineWidth(0.8).strokeColor(hex(COL.faint)).dash(3, { space: 3 }).stroke();
  doc.undash();
  if (label) {
    doc.fontSize(8).font("Sans-Italic").fillColor(hex(COL.faint));
    doc.text(label, PAGE.MARGIN + 6, y + 5, { width: PAGE.CONTENT_W - 12 });
  }
  doc.restore();
  return y + h + 12;
}

/** H | T | O row. `digits` may be null (blank template) or three strings. */
function pvRow(doc, x, y, label, digits, opts) {
  const o = opts || {};
  const cw = o.cellW || 46;
  const ch = o.cellH || 30;
  const bx = x + 62;
  doc.save();
  doc.fontSize(11).font("Sans-Bold").fillColor(hex(COL.ink));
  doc.text(label, x, y + ch / 2 - 6, { width: 58, align: "right" });
  ["H", "T", "O"].forEach((head, i) => {
    doc.rect(bx + i * cw, y, cw, ch).lineWidth(1).strokeColor(hex(COL.rule)).stroke();
    doc.fontSize(7).font("Sans").fillColor(hex(COL.faint));
    doc.text(head, bx + i * cw + 3, y + 2);
    if (digits && digits[i] != null) {
      doc.fontSize(15).font("Sans-Bold").fillColor(hex(o.digitColor || COL.ink));
      doc.text(String(digits[i]), bx + i * cw, y + 9, { width: cw, align: "center" });
    }
  });
  // value expansion to the right of the boxes
  const vx = bx + 3 * cw + 16;
  doc.fontSize(13).font("Sans").fillColor(hex(o.valueColor || COL.rule));
  const value = o.values ? o.values.join("  +  ") : "______  +  ______  +  ______";
  doc.text(value, vx, y + ch / 2 - 8, { width: PAGE.MARGIN + PAGE.CONTENT_W - vx });
  doc.restore();
  return y + ch + 8;
}

/** Answer rule with a caption. */
function answerRule(doc, y, label, answer) {
  y = ensure(doc, y, 30);
  doc.save();
  doc.fontSize(12).font("Sans-Bold").fillColor(hex(COL.ink));
  doc.text(label, PAGE.MARGIN, y + 4, { width: 150 });
  const lx = PAGE.MARGIN + 156;
  const lw = PAGE.CONTENT_W - 156;
  doc.moveTo(lx, y + 20).lineTo(lx + lw, y + 20)
    .lineWidth(0.9).strokeColor("#000000").stroke();
  if (answer) {
    doc.fontSize(13).font("Sans-Bold").fillColor(hex(COL.extension));
    doc.text(answer, lx + 6, y + 4, { width: lw - 12 });
  }
  doc.restore();
  return y + 30;
}

/**
 * Empty-number-line visual aid.
 * labels: array of strings, "" leaves the landing blank for the student.
 * jumps:  array of [fromIndex, toIndex, caption]
 */
function numLine(doc, y, labels, jumps, opts) {
  const o = opts || {};
  const need = 74;
  y = ensure(doc, y, need);
  const x = PAGE.MARGIN + (o.inset || 24);
  const w = PAGE.CONTENT_W - 2 * (o.inset || 24);
  const axisY = y + 44;
  const step = labels.length > 1 ? w / (labels.length - 1) : w;

  doc.save();
  doc.moveTo(x, axisY).lineTo(x + w, axisY)
    .lineWidth(1.4).strokeColor(hex(COL.rule)).stroke();

  labels.forEach((label, i) => {
    const tx = x + i * step;
    doc.moveTo(tx, axisY - 5).lineTo(tx, axisY + 5)
      .lineWidth(1.4).strokeColor(hex(COL.rule)).stroke();
    if (label) {
      doc.fontSize(11).font("Sans-Bold").fillColor(hex(COL.ink));
      doc.text(label, tx - 30, axisY + 9, { width: 60, align: "center" });
    } else {
      doc.moveTo(tx - 22, axisY + 20).lineTo(tx + 22, axisY + 20)
        .lineWidth(0.9).strokeColor("#000000").stroke();
    }
  });

  (jumps || []).forEach(([from, to, caption]) => {
    const sx = x + from * step;
    const ex = x + to * step;
    const mid = (sx + ex) / 2;
    doc.moveTo(sx, axisY - 6)
      .bezierCurveTo(sx, axisY - 30, ex, axisY - 30, ex, axisY - 6)
      .lineWidth(1.2).strokeColor(hex(COL.accent)).stroke();
    const dir = ex >= sx ? 1 : -1;
    doc.polygon([ex, axisY - 6], [ex - 4 * dir, axisY - 14], [ex + 4 * dir, axisY - 14])
      .fill(hex(COL.accent));
    doc.fontSize(10).font("Sans-Bold").fillColor(hex(COL.accent));
    doc.text(caption, mid - 40, axisY - 44, { width: 80, align: "center" });
  });
  doc.restore();
  return y + need;
}

/** Three-step round-and-adjust frame. Values may be null to leave blank. */
function compFrame(doc, y, values, opts) {
  const o = opts || {};
  const need = 82;
  y = ensure(doc, y, need);
  const headings = [
    "1. Find the friendly number",
    "2. Add it on",
    "3. Adjust by what you changed",
  ];
  const gap = 10;
  const w = (PAGE.CONTENT_W - 2 * gap) / 3;
  doc.save();
  headings.forEach((head, i) => {
    const bx = PAGE.MARGIN + i * (w + gap);
    doc.rect(bx, y, w, 62).lineWidth(1).strokeColor(hex(COL.rule)).stroke();
    doc.fontSize(8).font("Sans-Bold").fillColor(hex(COL.accent));
    doc.text(head, bx + 6, y + 5, { width: w - 12 });
    const value = values && values[i];
    if (value) {
      doc.fontSize(12).font("Sans-Bold").fillColor(hex(o.valueColor || COL.ink));
      doc.text(value, bx + 6, y + 32, { width: w - 12, align: "center" });
    } else {
      doc.moveTo(bx + 10, y + 46).lineTo(bx + w - 10, y + 46)
        .lineWidth(0.9).strokeColor("#000000").stroke();
    }
  });
  doc.restore();
  return y + need;
}

/* ───────────────────────────── sheet plumbing ──────────────────────────── */

function open(name, subtitle, colour, tip) {
  const doc = createPdf({ title: name });
  let y = addPdfHeader(doc, name, {
    subtitle,
    color: colour,
    lessonInfo: LESSON_INFO,
  });
  if (tip) y = addTipBox(doc, tip, y, { color: colour });
  return { doc, y };
}

async function close(doc, name, footer) {
  addPdfFooter(doc, footer);
  await writePdf(doc, path.join(OUT_DIR, name + ".pdf"));
  console.log("  wrote " + name + ".pdf");
}

/* ══════════════════════ Session 3 - place value partitioning ═══════════ */

function pvQuestion(doc, y, num, a, b, filled, extra) {
  y = ensure(doc, y, 168 + (extra || 0));
  y = qLabel(doc, y, `${num}.   ${a} + ${b}`);
  const digits = (n) => String(n).split("");
  const values = (n) => {
    const d = digits(n);
    return [d[0] + "00", d[1] + "0", d[2]];
  };
  const sum = Number(a) + Number(b);
  y = pvRow(doc, PAGE.MARGIN, y, `${a} =`, filled ? digits(a) : null,
    filled ? { values: values(a) } : {});
  y = pvRow(doc, PAGE.MARGIN, y, `${b} =`, filled ? digits(b) : null,
    filled ? { values: values(b) } : {});
  y = pvRow(doc, PAGE.MARGIN, y, "add", filled ? digits(sum) : null,
    filled
      ? { values: values(sum), digitColor: COL.answers, valueColor: COL.answers }
      : {});
  return answerRule(doc, y, `${a} + ${b} =`, filled ? String(sum) : null);
}

async function session3(items) {
  // Enabling scaffold
  let s = open(items.enabler, "The boxes are drawn for you. Fill the parts and add.",
    COL.enabler, "Write each digit in its box, then write what it is worth. Add each column, then put the parts back together.");
  s.y = workedBanner(s.doc, s.y, "Worked example - this is what your work should look like");
  s.y = pvQuestion(s.doc, s.y, "W", "214", "325", true);
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.enabler });
  ["231:145", "342:156", "415:172"].forEach((pair, i) => {
    const [a, b] = pair.split(":");
    s.y = pvQuestion(s.doc, s.y, String(i + 1), a, b, false);
  });
  await close(s.doc, items.enabler, "Week 5 | Enabling Scaffold | Year 3/4 Numeracy");

  // Practice
  s = open(items.practice, "Partition into hundreds, tens and ones, then add.",
    COL.practice, "Set your work out exactly like the worked example. Show every part.");
  s.y = workedBanner(s.doc, s.y, "Worked example - set it out like this in your book");
  s.y = pvQuestion(s.doc, s.y, "W", "214", "325", true);
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.practice });
  ["517:263", "618:279", "734:148"].forEach((pair, i) => {
    const [a, b] = pair.split(":");
    s.y = pvQuestion(s.doc, s.y, String(i + 1), a, b, false, 82);
    s.y = workSpace(s.doc, s.y, 70, "working space");
  });
  s.y = addSectionHeading(s.doc, "Word problem", s.y, { color: COL.practice });
  s.y = addBodyText(s.doc,
    "A school has 423 books in the library and 354 in the classrooms. How many books altogether?", s.y);
  s.y = workSpace(s.doc, s.y, 110, "show your partitioning");
  await close(s.doc, items.practice, "Week 5 | Practice Sheet | Year 3/4 Numeracy");

  // Extension
  s = open(items.extension, "Partitioning when a column makes ten or more.",
    COL.extension, "When a column makes 10 or more, the extra moves into the next column. Show that step.");
  s.y = workedBanner(s.doc, s.y, "Worked example - the tens column makes more than ten");
  s.y = addBodyText(s.doc, "376 + 158:   300 + 100 = 400,   70 + 50 = 120,   6 + 8 = 14.", s.y);
  s.y = addBodyText(s.doc, "400 + 120 + 14 = 534.   The 120 and the 14 are the parts that grew.", s.y);
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.extension });
  [["1", "586", "325"], ["2", "467", "358"]].forEach(([n, a, b]) => {
    s.y = pvQuestion(s.doc, s.y, n, a, b, false, 92);
    s.y = workSpace(s.doc, s.y, 80, "working space");
  });
  s.y = qLabel(s.doc, s.y, "3.   Explain your parts");
  s.y = addBodyText(s.doc,
    "Write how you knew what each digit was worth, and what happened when a column made ten or more.", s.y);
  s.y = workSpace(s.doc, s.y, 110, "your explanation");
  await close(s.doc, items.extension, "Week 5 | Extension | Year 3/4 Numeracy");

  // Answer key
  s = open(items.answers, "Worked answers for Session 3.", COL.answers, null);
  s.y = addSectionHeading(s.doc, "Enabling Scaffold", s.y, { color: COL.answers });
  [["231 + 145", "376", "200+100=300, 30+40=70, 1+5=6"],
   ["342 + 156", "498", "300+100=400, 40+50=90, 2+6=8"],
   ["415 + 172", "587", "400+100=500, 10+70=80, 5+2=7"]].forEach(([q, a, w], i) =>
    { s.y = addBodyText(s.doc, `${i + 1}.  ${q} = ${a}   (${w})`, s.y); });
  s.y = addSectionHeading(s.doc, "Practice Sheet", s.y, { color: COL.answers });
  [["517 + 263", "780", "500+200=700, 10+60=70, 7+3=10"],
   ["618 + 279", "897", "600+200=800, 10+70=80, 8+9=17"],
   ["734 + 148", "882", "700+100=800, 30+40=70, 4+8=12"]].forEach(([q, a, w], i) =>
    { s.y = addBodyText(s.doc, `${i + 1}.  ${q} = ${a}   (${w})`, s.y); });
  s.y = addBodyText(s.doc, "Word problem:  423 + 354 = 777 books.", s.y);
  s.y = addSectionHeading(s.doc, "Extension", s.y, { color: COL.answers });
  s.y = addBodyText(s.doc, "1.  586 + 325 = 911   (800 + 100 + 11)", s.y);
  s.y = addBodyText(s.doc, "2.  467 + 358 = 825   (700 + 110 + 15)", s.y);
  s.y = addBodyText(s.doc,
    "3.  Look for: the column name given for each digit, and the extra ten or hundred carried into the next column.", s.y);
  await close(s.doc, items.answers, "Week 5 | Answer Key | Year 3/4 Numeracy");
}

/* ═══════════════════════ Session 4 - jump strategy ═════════════════════ */

async function session4(items) {
  // Enabling scaffold - number lines drawn, jumps captioned, landings blank
  let s = open(items.enabler, "The number lines are drawn for you. Fill in where you land.",
    COL.enabler, "Keep the first number whole. The jumps are already marked - write the number you land on under each tick.");
  s.y = workedBanner(s.doc, s.y, "Worked example - this is what your work should look like");
  s.y = qLabel(s.doc, s.y, "W.   256 + 130        130 = 100 + 30");
  s.y = numLine(s.doc, s.y, ["256", "356", "386"], [[0, 1, "+100"], [1, 2, "+30"]]);
  s.y = answerRule(s.doc, s.y, "256 + 130 =", "386");
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.enabler });
  [["1", "234 + 120", "120 = 100 + 20", "234", "+100", "+20"],
   ["2", "356 + 130", "130 = 100 + 30", "356", "+100", "+30"],
   ["3", "271 + 210", "210 = 200 + 10", "271", "+200", "+10"]].forEach(
    ([n, q, split, start, j1, j2]) => {
      s.y = ensure(s.doc, s.y, 128);
      s.y = qLabel(s.doc, s.y, n + ".   " + q + "        " + split);
      s.y = numLine(s.doc, s.y, [start, "", ""], [[0, 1, j1], [1, 2, j2]]);
      s.y = answerRule(s.doc, s.y, q + " =", null);
    });
  await close(s.doc, items.enabler, "Week 5 | Enabling Scaffold | Year 3/4 Numeracy");

  // Practice - empty lines, students choose the jumps
  s = open(items.practice, "Use a number line and jumps to add and subtract.",
    COL.practice, "Keep one number whole. Break the other one up. Mark every jump, then read where you land.");
  s.y = workedBanner(s.doc, s.y, "Worked example - set it out like this in your book");
  s.y = qLabel(s.doc, s.y, "W.   345 + 178        178 = 100 + 70 + 8");
  s.y = numLine(s.doc, s.y, ["345", "445", "515", "523"],
    [[0, 1, "+100"], [1, 2, "+70"], [2, 3, "+8"]]);
  s.y = answerRule(s.doc, s.y, "345 + 178 =", "523");
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.practice });
  [["1", "345 + 178", ["345", "", "", ""]],
   ["2", "263 + 125", ["263", "", ""]],
   ["3", "482 - 150", ["", "", "482"]]].forEach(([n, q, labels]) => {
    s.y = ensure(s.doc, s.y, 196);
    s.y = qLabel(s.doc, s.y, n + ".   " + q + "        Break it up:  ____________________");
    s.y = numLine(s.doc, s.y, labels, []);
    s.y = answerRule(s.doc, s.y, q + " =", null);
    s.y = workSpace(s.doc, s.y, 56, "working space");
  });
  await close(s.doc, items.practice, "Week 5 | Practice Sheet | Year 3/4 Numeracy");

  // Extension
  s = open(items.extension, "Choose your own jumps and justify them.",
    COL.extension, "There is more than one way to jump. Choose the fewest jumps you can, then explain why they work.");
  s.y = workedBanner(s.doc, s.y, "Worked example - two ways to jump 528 + 264");
  s.y = addBodyText(s.doc, "Three jumps:  528 -> 728 (+200) -> 788 (+60) -> 792 (+4).", s.y);
  s.y = addBodyText(s.doc, "Two jumps:    528 -> 828 (+300) -> 792 (-36).  Both land on 792.", s.y);
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.extension });
  [["1", "528 + 264"], ["2", "613 - 245"]].forEach(([n, q]) => {
    s.y = ensure(s.doc, s.y, 196);
    s.y = qLabel(s.doc, s.y, n + ".   " + q);
    s.y = numLine(s.doc, s.y, ["", "", "", ""], []);
    s.y = answerRule(s.doc, s.y, q + " =", null);
    s.y = workSpace(s.doc, s.y, 56, "how many jumps did you use?");
  });
  s.y = qLabel(s.doc, s.y, "3.   Explain your jumps");
  s.y = addBodyText(s.doc,
    "Write why you chose those jumps, and show that they add back to the number you broke up.", s.y);
  s.y = workSpace(s.doc, s.y, 100, "your explanation");
  await close(s.doc, items.extension, "Week 5 | Extension | Year 3/4 Numeracy");

  // Answer key
  s = open(items.answers, "Worked answers for Session 4.", COL.answers, null);
  s.y = addSectionHeading(s.doc, "Enabling Scaffold", s.y, { color: COL.answers });
  [["234 + 120", "354", "234 -> 334 -> 354"],
   ["356 + 130", "486", "356 -> 456 -> 486"],
   ["271 + 210", "481", "271 -> 471 -> 481"]].forEach(([q, a, w], i) => {
    s.y = addBodyText(s.doc, (i + 1) + ".  " + q + " = " + a + "   (" + w + ")", s.y);
  });
  s.y = addSectionHeading(s.doc, "Practice Sheet", s.y, { color: COL.answers });
  [["345 + 178", "523", "345 -> 445 -> 515 -> 523"],
   ["263 + 125", "388", "263 -> 363 -> 388"],
   ["482 - 150", "332", "482 -> 382 -> 332, jumping left"]].forEach(([q, a, w], i) => {
    s.y = addBodyText(s.doc, (i + 1) + ".  " + q + " = " + a + "   (" + w + ")", s.y);
  });
  s.y = addSectionHeading(s.doc, "Extension", s.y, { color: COL.answers });
  s.y = addBodyText(s.doc, "1.  528 + 264 = 792   (any correct set of jumps)", s.y);
  s.y = addBodyText(s.doc, "2.  613 - 245 = 368   (613 -> 413 -> 373 -> 368)", s.y);
  s.y = addBodyText(s.doc,
    "3.  Look for: jumps that total the number broken up, and a reason for choosing them.", s.y);
  await close(s.doc, items.answers, "Week 5 | Answer Key | Year 3/4 Numeracy");
}

/* ═══════════════════ Session 5 - addition by compensation ══════════════ */

async function session5(items) {
  // Enabling scaffold - frame drawn, friendly number given
  let s = open(items.enabler, "The friendly number is chosen for you. Fill the rest of the frame.",
    COL.enabler, "Add the friendly number first. Then adjust by the amount you changed. Rounded UP means take back.");
  s.y = workedBanner(s.doc, s.y, "Worked example - this is what your work should look like");
  s.y = qLabel(s.doc, s.y, "W.   348 + 199");
  s.y = compFrame(s.doc, s.y,
    ["199 goes up by 1 to make 200", "348 + 200 = 548", "548 - 1 = 547"]);
  s.y = answerRule(s.doc, s.y, "348 + 199 =", "547");
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.enabler });
  [["1", "245 + 99", "99 goes up by 1 to make 100"],
   ["2", "156 + 98", "98 goes up by 2 to make 100"],
   ["3", "378 + 199", "199 goes up by 1 to make 200"]].forEach(([n, q, hint]) => {
    s.y = ensure(s.doc, s.y, 136);
    s.y = qLabel(s.doc, s.y, n + ".   " + q);
    s.y = compFrame(s.doc, s.y, [hint, null, null], { valueColor: COL.accent });
    s.y = answerRule(s.doc, s.y, q + " =", null);
  });
  await close(s.doc, items.enabler, "Week 5 | Enabling Scaffold | Year 3/4 Numeracy");

  // Practice - blank frames plus working space
  s = open(items.practice, "Add a friendly number, then adjust your answer.",
    COL.practice, "Write down what you changed before you adjust. Rounded UP means take back, rounded DOWN means add on.");
  s.y = workedBanner(s.doc, s.y, "Worked example - set it out like this in your book");
  s.y = qLabel(s.doc, s.y, "W.   348 + 199");
  s.y = compFrame(s.doc, s.y,
    ["199 goes up by 1 to make 200", "348 + 200 = 548", "548 - 1 = 547"]);
  s.y = answerRule(s.doc, s.y, "348 + 199 =", "547");
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.practice });
  [["1", "462 + 298"], ["2", "583 + 497"], ["3", "347 + 199"]].forEach(([n, q]) => {
    s.y = ensure(s.doc, s.y, 190);
    s.y = qLabel(s.doc, s.y, n + ".   " + q);
    s.y = compFrame(s.doc, s.y, null);
    s.y = answerRule(s.doc, s.y, q + " =", null);
    s.y = workSpace(s.doc, s.y, 50, "working space");
  });
  await close(s.doc, items.practice, "Week 5 | Practice Sheet | Year 3/4 Numeracy");

  // Extension
  s = open(items.extension, "Choose the friendly number and justify the adjustment.",
    COL.extension, "Sometimes it is the first number that is close to a friendly number. Say which one you changed and why.");
  s.y = workedBanner(s.doc, s.y, "Worked example - changing the FIRST number");
  s.y = qLabel(s.doc, s.y, "W.   485 + 365");
  s.y = compFrame(s.doc, s.y,
    ["485 goes up by 15 to make 500", "500 + 365 = 865", "865 - 15 = 850"]);
  s.y = answerRule(s.doc, s.y, "485 + 365 =", "850");
  s.y = addSectionHeading(s.doc, "Now your turn", s.y, { color: COL.extension });
  [["1", "629 + 598"], ["2", "485 + 365"]].forEach(([n, q]) => {
    s.y = ensure(s.doc, s.y, 136);
    s.y = qLabel(s.doc, s.y, n + ".   " + q + "        Which number did you change?  __________");
    s.y = compFrame(s.doc, s.y, null);
    s.y = answerRule(s.doc, s.y, q + " =", null);
  });
  s.y = qLabel(s.doc, s.y, "3.   Explain your steps");
  s.y = addBodyText(s.doc,
    "Write which number you changed, by how much, and which way you adjusted. Say how you knew.", s.y);
  s.y = workSpace(s.doc, s.y, 100, "your explanation");
  await close(s.doc, items.extension, "Week 5 | Extension | Year 3/4 Numeracy");

  // Answer key
  s = open(items.answers, "Worked answers for Session 5.", COL.answers, null);
  s.y = addSectionHeading(s.doc, "Enabling Scaffold", s.y, { color: COL.answers });
  [["245 + 99", "344", "245 + 100 = 345, then 345 - 1"],
   ["156 + 98", "254", "156 + 100 = 256, then 256 - 2"],
   ["378 + 199", "577", "378 + 200 = 578, then 578 - 1"]].forEach(([q, a, w], i) => {
    s.y = addBodyText(s.doc, (i + 1) + ".  " + q + " = " + a + "   (" + w + ")", s.y);
  });
  s.y = addSectionHeading(s.doc, "Practice Sheet", s.y, { color: COL.answers });
  [["462 + 298", "760", "462 + 300 = 762, then 762 - 2"],
   ["583 + 497", "1080", "583 + 500 = 1083, then 1083 - 3"],
   ["347 + 199", "546", "347 + 200 = 547, then 547 - 1"]].forEach(([q, a, w], i) => {
    s.y = addBodyText(s.doc, (i + 1) + ".  " + q + " = " + a + "   (" + w + ")", s.y);
  });
  s.y = addSectionHeading(s.doc, "Extension", s.y, { color: COL.answers });
  s.y = addBodyText(s.doc, "1.  629 + 598 = 1227   (629 + 600 = 1229, then 1229 - 2)", s.y);
  s.y = addBodyText(s.doc, "2.  485 + 365 = 850   (485 + 15 = 500, 500 + 365 = 865, then 865 - 15)", s.y);
  s.y = addBodyText(s.doc,
    "3.  Look for: which number was changed, by how much, and the matching adjustment.", s.y);
  await close(s.doc, items.answers, "Week 5 | Answer Key | Year 3/4 Numeracy");
}

/* ═════════════════════════════════ main ════════════════════════════════ */

const SHEETS = {
  3: {
    enabler: "Session 3 Enabling Scaffold",
    practice: "Session 3 Place Value Partitioning Practice",
    extension: "Session 3 Extension",
    answers: "Session 3 Answer Key",
  },
  4: {
    enabler: "Session 4 Enabling Scaffold",
    practice: "Session 4 Jump Strategy Practice",
    extension: "Session 4 Extension",
    answers: "Session 4 Answer Key",
  },
  5: {
    enabler: "Session 5 Enabling Scaffold",
    practice: "Session 5 Addition By Compensation Practice",
    extension: "Session 5 Extension",
    answers: "Session 5 Answer Key",
  },
};

(async () => {
  fs.mkdirSync(OUT_DIR, { recursive: true });
  for (const session of [3, 4, 5]) {
    console.log("Session " + session + "...");
    await ({ 3: session3, 4: session4, 5: session5 })[session](SHEETS[session]);
  }
  console.log("Done.");
})();
