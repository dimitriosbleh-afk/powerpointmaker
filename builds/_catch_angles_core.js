/**
 * Core practice sheets and the Session 4 summative assessment for the Term 4
 * Week 1 Angles unit.
 *
 * Kept beside build_catch_angles_resources.js rather than inside it because the
 * assessment carries its own rubric and mark scheme, and the four practice
 * sheets are long enough to crowd the scaffold and extension code out of view.
 *
 * Each practice sheet IS that session's Core (yellow) band from the two Your
 * Turn slides - same task, same set-out - but more intensive than the slide:
 * more questions, real working space, and a third part the slide has no room
 * for. Exported as `attach(ctx)`, which hangs `practice` on each session object
 * and returns the assessment jobs.
 */

const L = require("./_catch_ws_lib.js");
const V = require("./_catch_ang_ws_vis.js");

const { C, PAGE } = L;
const M = PAGE.M;
const CW = PAGE.CW;
const LETTERS = "abcdefghijkl";

function attach(ctx) {
  const { S1, S2, S3, S4, pageTop, pageBottom, qSlot, qLines, flowLines,
    guardCallout, CALLOUT_Y } = ctx;

  // ==================================================================
  // shared question furniture
  // ==================================================================

  /** A row of angle cards with a "Name:" rule under each. */
  function angleRow(doc, y, specs, o) {
    const opt = o || {};
    const n = specs.length;
    const cell = CW / n;
    specs.forEach((a, i) => {
      V.angleBox(doc, M + cell * i + 3, y, cell - 6, opt.h || 92, a[0], a[1], {
        title: "(" + LETTERS[i + (opt.from || 0)] + ")",
        tester: opt.tester, answer: opt.answer == null ? "Name:" : opt.answer,
        answerIndent: 32,
        // A right angle would otherwise draw its own square marker, which
        // answers the very question being asked.
        square: opt.square == null ? false : opt.square,
      });
    });
    return y + (opt.h || 92) + 6;
  }

  /** A row of blank dials for drawing a turn on, each with its instruction. */
  function dialRow(doc, y, prompts, o) {
    const opt = o || {};
    const n = prompts.length;
    const cell = CW / n;
    prompts.forEach((prompt, i) => {
      L.bold(doc, "(" + LETTERS[i + (opt.from || 0)] + ")  " + prompt,
        M + cell * i + 3, y, cell - 8, { size: 8.5 });
      V.turnDial(doc, M + cell * i + cell / 2, y + 48, 26, opt.fractions
        ? opt.fractions[i] : 0, { blank: !opt.fractions });
      if (opt.rule !== false) {
        L.bold(doc, "Name:", M + cell * i + 5, y + 80, 30,
          { size: 8, nowrap: true });
        L.rule(doc, M + cell * i + 36, y + 90, cell - 44, "#5A625F");
      }
    });
    return y + (opt.rule === false ? 82 : 98);
  }

  /** Object / sketch / verdict table for the classroom angle hunt. */
  function huntTable(doc, y, rows, headings) {
    const colW = [CW * 0.30, CW * 0.38, CW * 0.32];
    const rowH = 38;
    let cx = M;
    headings.forEach((head, i) => {
      L.rrect(doc, cx, y, colW[i], 18, 0, "#FFF6DA", C.CORE, 0.9);
      L.bold(doc, head, cx + 6, y + 5, colW[i] - 12, { size: 8.5, color: C.CHALK });
      cx += colW[i];
    });
    for (let r = 0; r < rows; r++) {
      cx = M;
      colW.forEach((w) => {
        L.rrect(doc, cx, y + 18 + rowH * r, w, rowH, 0, "#FFFFFF", C.RULE, 0.8);
        cx += w;
      });
    }
    return y + 18 + rowH * rows;
  }

  // ==================================================================
  // Session 1 - Angles as Turns
  // ==================================================================

  S1.practice = function (doc) {
    let y = pageTop(doc, S1, "core",
      "Your Turn (Core) - name the turn, draw the turn, solve the problem");
    y = V.stepsStrip(doc, M, y, CW, S1.steps) + 8;

    y = L.workedPanel(doc, M, y, CW, 118, (d, ix, iy, iw) => {
      V.turnDial(d, ix + 34, iy + 30, 28, 0.75);
      L.bold(d, "Name the turn", ix + 86, iy + 2, iw - 100, { size: 10.5 });
      const ey = flowLines(d, [
        "1.  Find the grey start line.",
        "2.  Follow the red arrow round to the finish line.",
        "3.  It stopped three quarters of the way around.",
      ], ix + 86, iy + 18, iw - 100, 9);
      L.bold(d, "A three-quarter turn", ix + 86, ey + 3, iw - 100,
        { size: 12.5, color: C.ANSWER });
    }, "Worked example - set it out like this") + 12;

    y = L.section(doc, "Part 1 - Name each turn", M, y, CW, C.CORE);
    y = L.instruction(doc, "Grey is the start, red is the finish. Write quarter, "
      + "half, three-quarter or full turn.", M, y, CW) + 2;
    y = dialRow(doc, y, ["", "", "", "", "", ""],
      { fractions: [0.25, 0.5, 1.0, 0.75, 0.5, 0.25] }) + 6;

    y = L.section(doc, "Part 2 - Draw each turn", M, y, CW, C.CORE);
    y = L.instruction(doc, "Draw the arrow round from the grey start line, then "
      + "draw the red finish line.", M, y, CW) + 2;
    y = dialRow(doc, y, ["a half turn clockwise", "a quarter turn clockwise",
      "a three-quarter turn", "a full turn"],
      { from: 6, rule: false }) + 6;

    y = L.section(doc, "Part 3 - Turns in real life", M, y, CW, C.CORE);
    y = L.instruction(doc, "Write the turn, and the angle name if you know it.",
      M, y, CW) + 2;
    const half = (CW - 14) / 2;
    let ry = y;
    ry = qSlot(doc, "1.", "The minute hand moves from 12 to 6.", M, ry, half);
    ry = qSlot(doc, "2.", "You face the front, then face the back wall.",
      M, ry, half);
    let ry2 = y;
    ry2 = qSlot(doc, "3.", "A tap opens with two quarter turns.",
      M + half + 14, ry2, half);
    ry2 = qSlot(doc, "4.", "A robot faces north, then faces east, turning "
      + "clockwise.", M + half + 14, ry2, half);
    y = Math.max(ry, ry2);

    L.callout(doc, S1.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
    pageBottom(doc, S1, "core");
    guardCallout(y, "S1 practice");
  };

  // ==================================================================
  // Session 2 - The Right Angle as our Benchmark
  // ==================================================================

  S2.practice = function (doc) {
    let y = pageTop(doc, S2, "core",
      "Your Turn (Core) - compare, mark and hunt for right angles");
    y = V.stepsStrip(doc, M, y, CW, S2.steps) + 8;

    y = L.workedPanel(doc, M, y, CW, 118, (d, ix, iy, iw) => {
      V.angleFigure(d, ix + 34, iy + 62, 40, 12, 122);
      V.testerOn(d, ix + 34, iy + 62, 40, 12, { reach: 30 });
      L.bold(d, "Compare it to a right angle", ix + 100, iy + 2, iw - 114,
        { size: 10.5 });
      const ey = flowLines(d, [
        "1.  Put the tester's corner exactly on the vertex.",
        "2.  Lay one edge of the tester along one arm.",
        "3.  The angle opens wider than the tester.",
      ], ix + 100, iy + 18, iw - 114, 9);
      L.bold(d, "Bigger than a right angle", ix + 100, ey + 3, iw - 114,
        { size: 12.5, color: C.ANSWER });
    }, "Worked example - set it out like this") + 12;

    y = L.section(doc, "Part 1 - Smaller, the same, or bigger?", M, y, CW,
      C.CORE);
    y = L.instruction(doc, "Use your paper tester on each angle, then write "
      + "smaller, the same or bigger.", M, y, CW) + 2;
    y = angleRow(doc, y, [[10, 42], [30, 90], [5, 132], [55, 90], [20, 25],
      [8, 160]], { h: 78, answer: "" }) + 4;
    const cell6 = CW / 6;
    for (let i = 0; i < 6; i++) {
      L.rule(doc, M + cell6 * i + 6, y + 2, cell6 - 14, "#5A625F");
    }
    y += 12;

    y = L.section(doc, "Part 2 - Mark the right angles", M, y, CW, C.CORE);
    y = L.instruction(doc, "Test every corner. Mark each right angle with a "
      + "small square, then write how many you found.", M, y, CW) + 2;
    const shapes = [
      [[16, 6], [86, 6], [86, 62], [16, 62]],
      [[16, 62], [90, 62], [16, 8]],
      [[16, 6], [72, 6], [72, 32], [110, 32], [110, 62], [16, 62]],
      [[14, 6], [96, 6], [116, 62], [16, 62]],
    ];
    const names = ["rectangle", "triangle", "L shape", "trapezium"];
    const cw4 = CW / 4;
    shapes.forEach((pts, i) => {
      const ox = M + cw4 * i + 6;
      V.polygon(doc, pts.map((q) => [ox + q[0], y + q[1]]), { lw: 1.6 });
      L.bold(doc, names[i], ox, y + 70, cw4 - 16,
        { size: 8, color: C.CHALK, align: "center" });
      L.bold(doc, "How many?", ox, y + 82, 54, { size: 8, nowrap: true });
      L.rule(doc, ox + 56, y + 92, cw4 - 76, "#5A625F");
    });
    y += 98;

    y = L.section(doc, "Part 3 - Angle hunt in this room", M, y, CW, C.CORE);
    y = L.instruction(doc, "Find three angles. Sketch each one, then say how it "
      + "compares to a right angle.", M, y, CW) + 2;
    y = huntTable(doc, y, 3,
      ["Object I found", "My sketch", "Smaller / same / bigger"]);

    L.callout(doc, S2.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
    pageBottom(doc, S2, "core");
    guardCallout(y, "S2 practice");
  };

  // ==================================================================
  // Session 3 - Naming Angles
  // ==================================================================

  S3.practice = function (doc) {
    let y = pageTop(doc, S3, "core",
      "Your Turn (Core) - name angles, and name the angles inside shapes");
    y = V.stepsStrip(doc, M, y, CW, S3.steps) + 8;
    y = V.nameStrip(doc, M, y, CW, { h: 52 }) + 10;

    y = L.workedPanel(doc, M, y, CW, 106, (d, ix, iy, iw) => {
      V.angleFigure(d, ix + 32, iy + 56, 36, 15, 125);
      L.bold(d, "Name the angle", ix + 92, iy + 2, iw - 106, { size: 10.5 });
      const ey = flowLines(d, [
        "1.  Bigger than a right angle?   Yes.",
        "2.  Are the arms in a straight line?   No.",
      ], ix + 92, iy + 18, iw - 106, 9);
      L.bold(d, "It is an obtuse angle", ix + 92, ey + 3, iw - 106,
        { size: 12.5, color: C.ANSWER });
    }, "Worked example - set it out like this") + 12;

    y = L.section(doc, "Part 1 - Name each angle", M, y, CW, C.CORE);
    y = L.instruction(doc, "Compare to a right angle first, then choose a name "
      + "from the strip above.", M, y, CW) + 2;
    y = angleRow(doc, y, [[12, 40], [35, 90], [8, 128], [0, 180], [25, 250],
      [90, 359]], { h: 92 }) + 6;

    y = L.section(doc, "Part 2 - Name the angles inside each shape", M, y, CW,
      C.CORE);
    y = L.instruction(doc, "Trace the arc inside each corner. Write the name of "
      + "every angle in the box underneath.", M, y, CW) + 2;
    const shapes = [
      [[18, 6], [88, 6], [88, 58], [18, 58]],
      [[16, 58], [104, 58], [50, 8]],
      [[10, 6], [122, 34], [10, 62], [56, 34]],
    ];
    const names = ["rectangle", "triangle", "dart"];
    const cw3 = CW / 3;
    shapes.forEach((pts, i) => {
      const ox = M + cw3 * i + 10;
      V.polygon(doc, pts.map((q) => [ox + q[0], y + q[1]]), { lw: 1.6 });
      L.bold(doc, names[i], ox - 6, y + 66, cw3 - 24,
        { size: 8, color: C.CHALK, align: "center" });
      L.workingBox(doc, ox - 6, y + 78, cw3 - 24, 34, "angle names");
    });
    y += 120;

    y = L.section(doc, "Part 3 - Draw one of each", M, y, CW, C.CORE);
    y = L.instruction(doc, "Draw each angle in its box and mark the arc.",
      M, y, CW) + 2;
    ["acute", "right", "obtuse", "reflex"].forEach((name, i) => {
      const ox = M + (CW / 4) * i + 4;
      V.drawBox(doc, ox, y, CW / 4 - 12, 62, name);
    });
    y += 68;

    L.callout(doc, S3.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
    pageBottom(doc, S3, "core");
    guardCallout(y, "S3 practice");
  };

  // ==================================================================
  // Session 4 - Review and Apply
  // ==================================================================

  S4.practice = function (doc) {
    let y = pageTop(doc, S4, "core",
      "Your Turn (Core) - choose your tools, then say how you know");
    y = V.stepsStrip(doc, M, y, CW, S4.steps) + 8;

    y = L.workedPanel(doc, M, y, CW, 118, (d, ix, iy, iw) => {
      V.turnDial(d, ix + 34, iy + 30, 28, 0.75);
      L.bold(d, "A skater does a half turn, then a quarter turn the same way.",
        ix + 86, iy + 2, iw - 100, { size: 10 });
      const ey = flowLines(d, [
        "1.  A half turn is 2 quarter turns.",
        "2.  2 quarters and 1 more quarter is 3 quarters.",
        "3.  So it is a three-quarter turn.",
      ], ix + 86, iy + 20, iw - 100, 9);
      L.bold(d, "A three-quarter turn - a reflex angle", ix + 86, ey + 3,
        iw - 100, { size: 12, color: C.ANSWER });
    }, "Worked example - set it out like this") + 12;

    y = L.section(doc, "Part 1 - Turns and angles in real life", M, y, CW,
      C.CORE);
    y = L.instruction(doc, "Write the turn AND the angle name for each one.",
      M, y, CW) + 2;
    const half = (CW - 14) / 2;
    let ry = y;
    ry = qSlot(doc, "1.", "A door opens from closed until it is just past a "
      + "square corner.", M, ry, half);
    ry = qSlot(doc, "2.", "The hour hand moves from 12 round to 6.",
      M, ry, half);
    let ry2 = y;
    ry2 = qSlot(doc, "3.", "A robot faces east and makes three quarter turns "
      + "clockwise.", M + half + 14, ry2, half);
    ry2 = qSlot(doc, "4.", "A spinner goes all the way round and stops where it "
      + "started.", M + half + 14, ry2, half);
    y = Math.max(ry, ry2) + 4;

    y = L.section(doc, "Part 2 - Design a robot path", M, y, CW, C.CORE);
    y = L.instruction(doc, "Draw a path with three turns. Mark each turn, then "
      + "name the turn and the angle in the table.", M, y, CW) + 2;
    const grid = 15;
    doc.save();
    for (let c = 0; c <= 9; c++) {
      doc.moveTo(M + 6 + c * grid, y).lineTo(M + 6 + c * grid, y + 8 * grid);
    }
    for (let r = 0; r <= 8; r++) {
      doc.moveTo(M + 6, y + r * grid).lineTo(M + 6 + 9 * grid, y + r * grid);
    }
    doc.lineWidth(0.6).strokeColor(C.RULE_SOFT).stroke().restore();
    const tx = M + 9 * grid + 22;
    ["Turn 1:", "Turn 2:", "Turn 3:"].forEach((lbl, i) => {
      L.bold(doc, lbl, tx, y + 8 + i * 38, 42, { size: 9, nowrap: true });
      L.rule(doc, tx + 44, y + 20 + i * 38, CW - (tx - M) - 48, "#5A625F");
    });
    y += 8 * grid + 12;

    y = L.section(doc, "Part 3 - Show what you know", M, y, CW, C.CORE);
    y = qLines(doc, "5.", "Draw a four-sided shape with exactly one right "
      + "angle. Mark the right angle and explain how you checked it.",
      M, y, CW, 2, 18);
    y = qLines(doc, "6.", "Jo says an angle gets bigger if you draw its arms "
      + "longer. Is Jo right? Explain, and draw something that shows it.",
      M, y, CW, 2, 18);

    L.callout(doc, S4.callout, M, Math.max(y + 10, CALLOUT_Y), CW);
    pageBottom(doc, S4, "core");
    guardCallout(y, "S4 practice");
  };

  // ==================================================================
  // Session 4 summative assessment - 6 questions, 21 marks, 2 pages
  // Level 4: VC2M4M04. Collected and marked against the rubric sheet.
  // ==================================================================

  const ASSESS = {
    n: 4,
    topic: "Angles Assessment",
    callout: "Read every question carefully. Show all your working.",
  };

  function assessHead(doc, part) {
    let y = L.header(doc, {
      title: "Angles - Summative Assessment" + (part ? "   (page 2 of 2)" : ""),
      subtitle: part
        ? "Level 4  |  VC2M4M04  |  Questions 4 to 6"
        : "Level 4  |  VC2M4M04  |  6 questions  |  21 marks  |  30 minutes",
      tier: "core",
    });
    y = L.nameDate(doc, M, y, CW);
    if (!part) {
      y += 2;
      y = L.instruction(doc, "Work on your own. Read each question carefully. "
        + "You may use your paper right-angle tester and a protractor.",
        M, y, CW);
    }
    return y + 6;
  }

  function qHead(doc, y, number, prompt, marks) {
    L.bold(doc, "Question " + number, M, y, 90, { size: 11.5, color: C.CHALK });
    L.rrect(doc, M + CW - 42, y - 2, 42, 17, 8, "#FFF6DA", C.CORE, 1);
    L.bold(doc, "/ " + marks, M + CW - 42, y + 2, 42,
      { size: 9.5, color: C.CHALK, align: "center" });
    const h = L.measure(doc, prompt, CW - 100, { size: 9.5 });
    L.txt(doc, prompt, M + 96, y + 1, CW - 150, { size: 9.5 });
    return y + Math.max(20, h + 6);
  }

  ASSESS.q1 = [[10, 128], [90, 359], [15, 35], [40, 90], [20, 250], [0, 180]];
  ASSESS.q3 = [[15, 32], [10, 120], [30, 225]];

  ASSESS.page1 = function (doc) {
    let y = assessHead(doc, false);

    y = qHead(doc, y, 1, "Name the type of angle in each picture.", 6);
    const cell = CW / 6;
    ASSESS.q1.forEach((a, i) => {
      V.angleBox(doc, M + cell * i + 3, y, cell - 6, 104, a[0], a[1], {
        title: "(" + "abcdef"[i] + ")", answer: "", square: false,
      });
      L.rule(doc, M + cell * i + 8, y + 116, cell - 18, "#5A625F");
    });
    y += 128;

    y = qHead(doc, y, 2, "Draw TWO different examples of each angle type in "
      + "its column.", 3);
    const heads = ["Less than a right angle\n(acute angle)",
      "Equal to a right angle\n(right angle)",
      "Greater than a right angle,\nless than a straight angle (obtuse)"];
    const cw3 = CW / 3;
    heads.forEach((head, i) => {
      L.rrect(doc, M + cw3 * i, y, cw3, 28, 0, "#FFF6DA", C.CORE, 0.9);
      L.bold(doc, head.replace("\\n", " "), M + cw3 * i + 6, y + 5, cw3 - 12,
        { size: 8, color: C.CHALK });
      L.rrect(doc, M + cw3 * i, y + 28, cw3, 148, 0, "#FFFFFF", C.RULE, 0.9);
    });
    y += 184;

    y = qHead(doc, y, 3, "Classify AND estimate each angle. For example: "
      + "obtuse angle, 140 degrees.", 3);
    ASSESS.q3.forEach((a, i) => {
      const ox = M + (CW / 3) * i;
      V.angleBox(doc, ox + 4, y, CW / 3 - 12, 110, a[0], a[1],
        { title: "(" + "abc"[i] + ")", answer: "" });
      L.bold(doc, "Angle type:", ox + 8, y + 116, 60, { size: 8.5, nowrap: true });
      L.rule(doc, ox + 70, y + 126, CW / 3 - 88, "#5A625F");
      L.bold(doc, "Estimate:", ox + 8, y + 134, 60, { size: 8.5, nowrap: true });
      L.rule(doc, ox + 70, y + 144, CW / 3 - 88, "#5A625F");
    });
    y += 156;

    L.footer(doc, "Angles Assessment  |  Level 4  |  page 1 of 2  |  "
      + "Year 3/4 Numeracy  |  CATCH");
    return y;
  };

  ASSESS.page2 = function (doc) {
    let y = assessHead(doc, true);

    y = qHead(doc, y, 4, "Angles that make a STRAIGHT LINE.", 4);
    y = L.instruction(doc, "a)  Circle the sets whose angles add up to a "
      + "straight line. For each set you circle, classify every angle in it. "
      + "For example: 50, 40, 90 = acute, acute, right angle.", M, y, CW) + 2;
    [["Set A:", "100 and 100"], ["Set B:", "45 and 135"],
      ["Set C:", "95 and 95"], ["Set D:", "40, 60 and 80"]].forEach((set, i) => {
      const ry = y + i * 26;
      L.bold(doc, set[0], M + 8, ry, 40, { size: 9.5, nowrap: true });
      L.bold(doc, set[1] + " degrees", M + 48, ry, 108,
        { size: 9.5, color: C.BLUE, nowrap: true });
      L.rule(doc, M + 168, ry + 11, CW - 176, "#5A625F");
    });
    y += 4 * 26 + 6;
    y = qLines(doc, "b)", "Write an acute angle and an obtuse angle that "
      + "together make a straight line.", M, y, CW, 1, 20);
    y = qLines(doc, "c)", "Write three acute angles that together make a "
      + "straight line.", M, y, CW, 1, 20) + 6;

    y = qHead(doc, y, 5, "Angles that make a REVOLUTION.", 3);
    y = qLines(doc, "a)", "Write three angles that together make a revolution.",
      M, y, CW, 1, 20);
    y = L.instruction(doc, "b)  Circle the sets whose angles add up to a "
      + "revolution. For each set you circle, classify every angle in it.",
      M, y, CW) + 2;
    [["Set A:", "80, 90, 100 and 90"], ["Set B:", "150 and 150"],
      ["Set C:", "300 and 60"], ["Set D:", "210, 90 and 60"]].forEach((set, i) => {
      const ry = y + i * 26;
      L.bold(doc, set[0], M + 8, ry, 40, { size: 9.5, nowrap: true });
      L.bold(doc, set[1] + " degrees", M + 48, ry, 128,
        { size: 9.5, color: C.BLUE, nowrap: true });
      L.rule(doc, M + 186, ry + 11, CW - 194, "#5A625F");
    });
    y += 4 * 26 + 8;

    y = qHead(doc, y, 6, "The minute hand is on 12. Draw an HOUR hand.", 2);
    [["a)  Make an obtuse angle of 120 degrees.", 0],
      ["b)  Make a reflex angle of 270 degrees.", 1]].forEach((item) => {
      const ox = M + item[1] * (CW / 2);
      L.bold(doc, item[0], ox + 6, y, CW / 2 - 20, { size: 9.5 });
      V.clockNoHour(doc, ox + CW / 4 - 10, y + 72, 50);
    });
    y += 136;

    L.callout(doc, ASSESS.callout, M, Math.max(y + 8, 748), CW);
    L.footer(doc, "Angles Assessment  |  Level 4  |  page 2 of 2  |  "
      + "Year 3/4 Numeracy  |  CATCH");
    return y;
  };

  ASSESS.build = function (doc) {
    ASSESS.page1(doc);
    L.newPage(doc);
    ASSESS.page2(doc);
  };

  // ------------------------------------------------------------------
  // Marking rubric
  // ------------------------------------------------------------------

  const MARKS = [
    ["1", "6", "One mark per correct name.",
      "(a) obtuse  (b) revolution  (c) acute  (d) right  (e) reflex  "
      + "(f) straight angle"],
    ["2", "3", "One mark per column, both examples correct and clearly "
      + "different from each other.",
      "Two acute angles, two right angles (accept any orientation), two "
      + "obtuse angles."],
    ["3", "3", "One mark per angle. The mark needs BOTH a correct name and an "
      + "estimate within about 20 degrees.",
      "(a) acute, about 30  (b) obtuse, about 120  (c) reflex, about 225"],
    ["4", "4", "2 marks for part a (1 for circling B and D only, 1 for "
      + "classifying both sets). 1 mark each for b and c.",
      "a) B = acute, obtuse. D = acute, acute, acute. A totals 200 and C "
      + "totals 190, so neither is circled.  b) any acute plus obtuse pair "
      + "totalling 180, e.g. 60 and 120.  c) any three acute angles totalling "
      + "180, e.g. 60, 60, 60."],
    ["5", "3", "1 mark for part a. 2 marks for part b (1 for circling A, C "
      + "and D only, 1 for classifying them).",
      "a) any three angles totalling 360, e.g. 90, 120, 150.  b) A = acute, "
      + "right, obtuse, right. C = reflex, acute. D = reflex, right, acute. "
      + "B totals 300, so it is not circled."],
    ["6", "2", "One mark per clock, for an hour hand drawn at the right "
      + "number.",
      "(a) hour hand on 4.  (b) hour hand on 9, with the reflex angle measured "
      + "the long way round from 12."],
  ];

  const BANDS = [
    ["Working towards Level 4", "0 - 10", C.MILD,
      "Compares angles to a right angle and names acute, right and obtuse with "
      + "support. Straight, reflex and revolution are unreliable, and angles "
      + "are not yet combined. Re-teach the naming ladder against a right "
      + "angle before moving on."],
    ["At Level 4", "11 - 17", C.CORE,
      "Estimates and compares angles using acute, obtuse, straight angle, "
      + "reflex and revolution, and recognises how each relates to a right "
      + "angle. Combines angles to a straight line with some accuracy. This "
      + "meets the Level 4 achievement standard."],
    ["Beyond Level 4", "18 - 21", C.SPICY,
      "Estimates confidently in degrees, combines angles to both a straight "
      + "line and a revolution, and reasons about why a set does or does not "
      + "work. Ready for constructing and measuring with a protractor "
      + "(Level 5, VC2M5M04)."],
  ];

  const CRITERIA = [
    ["Naming angles", "Q1, Q2",
      "Names acute, right and obtuse.",
      "Names all six, including reflex and revolution.",
      "Names angles in any orientation and inside shapes."],
    ["Estimating", "Q3",
      "Says bigger or smaller than a right angle.",
      "Estimates in degrees within about 20.",
      "Estimates reflex angles and justifies the estimate."],
    ["Combining angles", "Q4, Q5",
      "Recognises two right angles make a straight line.",
      "Finds sets totalling 180 and 360.",
      "Creates their own sets and explains the total."],
    ["Angles as turn", "Q6",
      "Places an hour hand for a quarter or half turn.",
      "Places an hour hand for 120 and 270 degrees.",
      "Explains which way the angle is measured."],
  ];

  ASSESS.rubric = function (doc) {
    let y = L.header(doc, {
      title: "Angles Assessment   |   Marking Rubric",
      subtitle: "Level 4  |  VC2M4M04  |  21 marks  |  teacher copy",
      tier: "key",
    });
    y += 8;

    y = L.section(doc, "Mark scheme", M, y, CW, C.CHALK);
    y += 2;
    const cols = [24, 38, 172, CW - 234];
    ["Q", "Marks", "What earns the mark", "Answer"].forEach((head, i) => {
      const cx = M + cols.slice(0, i).reduce((a, b) => a + b, 0);
      L.rrect(doc, cx, y, cols[i], 16, 0, "#E7EAE9", C.RULE, 0.8);
      L.bold(doc, head, cx + 5, y + 4, cols[i] - 8, { size: 8.5 });
    });
    y += 16;
    MARKS.forEach((row) => {
      const cells = [row[0], row[1], row[2], row[3]];
      const heights = cells.map((text, i) =>
        L.measure(doc, text, cols[i] - 10, { size: 8 }));
      const rowH = Math.max(20, Math.max(...heights) + 8);
      let cx = M;
      cells.forEach((text, i) => {
        L.rrect(doc, cx, y, cols[i], rowH, 0, "#FFFFFF", C.RULE, 0.8);
        L.txt(doc, text, cx + 5, y + 4, cols[i] - 10, { size: 8 });
        cx += cols[i];
      });
      y += rowH;
    });
    y += 12;

    y = L.section(doc, "Where the total sits", M, y, CW, C.CHALK);
    y += 2;
    BANDS.forEach((band) => {
      const h = L.measure(doc, band[3], CW - 150, { size: 8.5 }) + 12;
      L.rrect(doc, M, y, CW, h, 4, "#FFFFFF", band[2], 1.1);
      doc.save().rect(M, y, 4, h).fillColor(band[2]).fill().restore();
      L.bold(doc, band[0], M + 12, y + 6, 118, { size: 9.5, color: band[2] });
      L.bold(doc, band[1] + " marks", M + 12, y + 19, 118,
        { size: 8.5, color: C.CHALK });
      L.txt(doc, band[3], M + 140, y + 6, CW - 150, { size: 8.5 });
      y += h + 5;
    });
    y += 8;

    y = L.section(doc, "What to look for, strand by strand", M, y, CW, C.CHALK);
    y += 2;
    const ccols = [92, 40, (CW - 132) / 3, (CW - 132) / 3, (CW - 132) / 3];
    ["Strand", "Where", "Working towards", "At Level 4", "Beyond"]
      .forEach((head, i) => {
        const cx = M + ccols.slice(0, i).reduce((a, b) => a + b, 0);
        L.rrect(doc, cx, y, ccols[i], 16, 0, "#E7EAE9", C.RULE, 0.8);
        L.bold(doc, head, cx + 5, y + 4, ccols[i] - 8, { size: 8.5 });
      });
    y += 16;
    CRITERIA.forEach((row) => {
      const heights = row.map((text, i) =>
        L.measure(doc, text, ccols[i] - 10, { size: 8 }));
      const rowH = Math.max(20, Math.max(...heights) + 8);
      let cx = M;
      row.forEach((text, i) => {
        L.rrect(doc, cx, y, ccols[i], rowH, 0, "#FFFFFF", C.RULE, 0.8);
        L.txt(doc, text, cx + 5, y + 4, ccols[i] - 10, { size: 8 });
        cx += ccols[i];
      });
      y += rowH;
    });
    y += 10;

    const wf = "Question 4 and 5 sort the class. A student who circles every "
      + "set has added nothing - they are pattern matching. A student who "
      + "circles the right sets but cannot classify the angles inside them "
      + "knows the totals but not the names, and needs the naming ladder "
      + "again, not more arithmetic.";
    const wfH = L.measure(doc, wf, CW - 24, { size: 9 }) + 32;
    L.rrect(doc, M, y, CW, wfH, 4, "#FBE9E6", C.SPICY, 1.1);
    L.bold(doc, "Watch for", M + 12, y + 7, CW - 24,
      { size: 10, color: C.SPICY });
    L.txt(doc, wf, M + 12, y + 22, CW - 24, { size: 9 });
    y += wfH;

    L.footer(doc, "Angles Assessment  |  Marking Rubric  |  Level 4  |  "
      + "Year 3/4 Numeracy  |  CATCH");
    return y;
  };

  return ASSESS;
}

module.exports = { attach };
