/**
 * Map visuals for the Term 4 Week 6 CATCH worksheets (PDFKit), the paper twin of
 * builds/_map_vis.py. Both read builds/_map_data.json, so a grid reference on a
 * sheet always matches the slide. Letters across the top (A = west), numbers
 * down the side (1 = north, at the top), north up the page - the Week 7 Camp CAT
 * conventions.
 */

const path = require("path");
const L = require("./_catch_ws_lib.js");
const { renderPictogramPng } = require("../themes/core/pictograms.js");

const MAPS = require(path.join(__dirname, "_map_data.json"));
const { C } = L;
const LETTERS = "ABCDEFGH";
const INK = "#2E3A36";
const GRID = "#58656D";
const WATER = "#BFE0F2";
const WATER_EDGE = "#5B9CC4";
const PATH = "#D94F00";
const LINK = "#1B55A0";

// -- grid arithmetic (mirrors _map_vis.py) ------------------------------------

const refOf = (c, r) => LETTERS[c] + (r + 1);
const cellOf = (ref) => [LETTERS.indexOf(ref[0]), Number(ref.slice(1)) - 1];
const STEP = { E: [1, 0], W: [-1, 0], N: [0, -1], S: [0, 1], R: [1, 0], L: [-1, 0],
  U: [0, -1], D: [0, 1] };

function ref(key, name) {
  const p = MAPS[key].places.find((q) => q[0] === name);
  if (!p) throw new Error(key + " has no place " + name);
  return refOf(p[1], p[2]);
}

function at(key, gridRef) {
  const [c, r] = cellOf(gridRef);
  const p = MAPS[key].places.find((q) => q[1] === c && q[2] === r);
  if (p) return p[0];
  const f = MAPS[key].features.find((q) => c >= q[1] && c < q[1] + q[3] &&
    r >= q[2] && r < q[2] + q[4]);
  return f ? f[5] : null;
}

function walk(key, start, moves) {
  const mp = MAPS[key];
  let [c, r] = cellOf(start);
  moves.forEach(([dir, n]) => {
    for (let k = 0; k < n; k++) {
      c += STEP[dir][0]; r += STEP[dir][1];
      if (c < 0 || r < 0 || c >= mp.cols || r >= mp.rows) {
        throw new Error(key + ": path leaves the map");
      }
      mp.features.forEach((f) => {
        if (f[0] === "water" && c >= f[1] && c < f[1] + f[3] && r >= f[2] &&
          r < f[2] + f[4]) throw new Error(key + ": path crosses the " + f[5]);
      });
    }
  });
  return refOf(c, r);
}

function check(cond, msg) {
  if (!cond) throw new Error("map answer check failed: " + msg);
}

// -- pictures ------------------------------------------------------------------

const cache = {};
function icon(doc, name, colour, x, y, size) {
  const k = name + colour;
  if (!cache[k]) {
    const url = renderPictogramPng(name, colour, 200);
    if (!url) throw new Error("unknown pictogram " + name);
    cache[k] = Buffer.from(url.split(",")[1], "base64");
  }
  doc.image(cache[k], x, y, { width: size, height: size });
}

// -- primitives ------------------------------------------------------------------

function arrow(doc, x1, y1, x2, y2, color, lw) {
  const w = lw || 2.2;
  const a = Math.atan2(y2 - y1, x2 - x1);
  const head = 5 + w;
  doc.save().moveTo(x1, y1)
    .lineTo(x2 - Math.cos(a) * head * 0.8, y2 - Math.sin(a) * head * 0.8)
    .lineWidth(w).strokeColor(color || PATH).stroke();
  doc.moveTo(x2, y2)
    .lineTo(x2 - head * Math.cos(a - 0.45), y2 - head * Math.sin(a - 0.45))
    .lineTo(x2 - head * Math.cos(a + 0.45), y2 - head * Math.sin(a + 0.45))
    .fillColor(color || PATH).fill();
  doc.restore();
}

function compass(doc, cx, cy, r) {
  doc.save();
  doc.circle(cx, cy, r).fillColor("#FFFFFF").fill();
  doc.circle(cx, cy, r).lineWidth(0.8).strokeColor(GRID).stroke();
  [[0, -1, "N"], [1, 0, "E"], [0, 1, "S"], [-1, 0, "W"]].forEach(([dx, dy, l]) => {
    doc.moveTo(cx, cy).lineTo(cx + dx * r * 0.9, cy + dy * r * 0.9)
      .lineWidth(l === "N" ? 1.6 : 1).strokeColor(l === "N" ? C.RED : INK).stroke();
    L.bold(doc, l, cx + dx * (r + 6) - 6, cy + dy * (r + 6) - 4.5, 12,
      { size: 8, color: l === "N" ? C.RED : INK, align: "center", nowrap: true });
  });
  doc.restore();
}

/**
 * Draw a map. Returns { x, y, cell, w, h, centre(ref), corner(ref) }.
 * o: grid (default true), labels (default true), compass ("cell" | [cx, cy, r]),
 *    labelSize, hide (names to leave off)
 */
function gridMap(doc, key, x, y, cell, o) {
  const opt = Object.assign({ grid: true, labels: true }, o || {});
  const mp = MAPS[key];
  const w = mp.cols * cell;
  const h = mp.rows * cell;
  const ls = opt.labelSize || Math.max(5.5, Math.min(8, cell * 0.2));
  doc.save().rect(x, y, w, h).fillColor("#" + mp.bg).fill().restore();
  mp.features.forEach(([kind, c, r, fw, fh, label]) => {
    const fx = x + c * cell; const fy = y + r * cell;
    if (kind === "water") {
      doc.save().roundedRect(fx + 3, fy + 3, fw * cell - 6, fh * cell - 6, 8)
        .fillAndStroke(WATER, WATER_EDGE).restore();
      L.ital(doc, label, fx, fy + fh * cell / 2 - 5, fw * cell,
        { size: ls + 2, color: "#1D5F86", align: "center", nowrap: true });
    } else if (kind === "oval") {
      doc.save().ellipse(fx + fw * cell / 2, fy + fh * cell / 2, fw * cell / 2 - 4,
        fh * cell / 2 - 4).fillAndStroke("#BFDDA0", "#7FB069").restore();
      L.bold(doc, label, fx, fy + fh * cell / 2 - 5, fw * cell,
        { size: ls + 2, color: "#3B6E2A", align: "center", nowrap: true });
    } else if (kind === "board") {
      doc.save().rect(fx + 3, fy - 2.5, fw * cell - 6, 5).fillColor(INK).fill()
        .restore();
    }
  });
  const labH = opt.labels ? ls * 1.25 : 0;
  const labels = [];
  mp.places.forEach(([name, c, r, pic, col]) => {
    if ((opt.hide || []).includes(name)) return;
    const s = cell * 0.5;
    const top = y + r * cell + (cell - s - labH) / 2;
    icon(doc, pic, col, x + c * cell + (cell - s) / 2, top, s);
    if (opt.labels) labels.push([name, x + (c + 0.5) * cell, top + s + 0.5, ls]);
  });
  if (opt.grid) {
    doc.save().lineWidth(0.6).strokeColor(GRID);
    for (let c = 1; c < mp.cols; c++) doc.moveTo(x + c * cell, y).lineTo(x + c * cell, y + h).stroke();
    for (let r = 1; r < mp.rows; r++) doc.moveTo(x, y + r * cell).lineTo(x + w, y + r * cell).stroke();
    doc.restore();
    for (let c = 0; c < mp.cols; c++) {
      L.bold(doc, LETTERS[c], x + c * cell, y - 12, cell,
        { size: 9.5, color: C.BLUE, align: "center", nowrap: true });
    }
    for (let r = 0; r < mp.rows; r++) {
      L.bold(doc, String(r + 1), x - 13, y + r * cell + cell / 2 - 5, 10,
        { size: 9.5, color: C.BLUE, align: "center", nowrap: true });
    }
  }
  doc.save().rect(x, y, w, h).lineWidth(mp.walls ? 2 : 1.2).strokeColor(INK).stroke()
    .restore();
  if (opt.compass === "cell") {
    const [cc, cr] = mp.compass_cell;
    compass(doc, x + (cc + 0.5) * cell, y + (cr + 0.5) * cell, cell * 0.24);
  } else if (opt.compass) {
    compass(doc, opt.compass[0], opt.compass[1], opt.compass[2] || 10);
  }
  const centre = (r) => { const [c, rr] = cellOf(r); return [x + (c + 0.5) * cell, y + (rr + 0.5) * cell]; };
  const corner = (r) => { const [c, rr] = cellOf(r); return [x + c * cell, y + rr * cell]; };
  const d = { x, y, cell, w, h, centre, corner, labels, bg: "#" + mp.bg };
  relabel(doc, d);
  return d;
}

/** Draw (or redraw, after a route) the place names on a patch of map colour. */
function relabel(doc, d) {
  d.labels.forEach(([name, cx, ly, size]) => {
    doc.font("Sans-Bold").fontSize(size);
    const tw = doc.widthOfString(name) + 2;
    doc.save().rect(cx - tw / 2, ly - 0.5, tw, size * 1.15).fillColor(d.bg).fill()
      .restore();
    L.bold(doc, name, cx - tw / 2 - 1, ly, tw + 2, { size, color: INK, align: "center",
      nowrap: true });
  });
}

function cellRing(doc, d, gridRef, color, lw) {
  const [cx, cy] = d.corner(gridRef);
  doc.save().rect(cx + 1.5, cy + 1.5, d.cell - 3, d.cell - 3).lineWidth(lw || 2)
    .strokeColor(color || C.RED).stroke().restore();
}

function jumpDot(doc, cx, cy, text, color) {
  doc.save().circle(cx, cy, 5).fillColor(color || PATH).fill().restore();
  L.bold(doc, text, cx - 5, cy - 3.6, 10, { size: 6.5, color: "#FFFFFF",
    align: "center", nowrap: true });
}

/**
 * Arrows along a route with numbered jump dots on every square landed on.
 * The route runs in a lane near each square's top-left corner, clear of the
 * pictures (centre) and the names (bottom), so it never crosses a label's middle.
 */
function pathArrows(doc, d, start, moves, o) {
  const opt = Object.assign({ color: PATH, numbers: true, lw: 2 }, o || {});
  const lane = (c, r) => [d.x + c * d.cell + d.cell * 0.13, d.y + r * d.cell + d.cell * 0.13];
  let [c, r] = cellOf(start);
  const dots = [];
  moves.forEach(([dir, n]) => {
    const [dx, dy] = STEP[dir];
    const [x1, y1] = lane(c, r);
    for (let k = 1; k <= n; k++) {
      c += dx; r += dy;
      dots.push([lane(c, r), String(k)]);
    }
    const [x2, y2] = lane(c, r);
    arrow(doc, x1, y1, x2 - dx * 7, y2 - dy * 7, opt.color, opt.lw);
  });
  // Jump dots last, so a turn never runs a line through one.
  if (opt.numbers) dots.forEach(([[px, py], t]) => jumpDot(doc, px, py, t, opt.color));
  if (d.labels) relabel(doc, d);
}

/** Coordinate grid: numbered LINES from 0, origin bottom-left. */
function coordGrid(doc, x0, yTop, n, cell, o) {
  const opt = o || {};
  const ox = x0; const oy = yTop + n * cell;
  doc.save().lineWidth(0.5).strokeColor("#A9B4AD");
  for (let i = 0; i <= n; i++) {
    doc.moveTo(ox + i * cell, yTop).lineTo(ox + i * cell, oy).stroke();
    doc.moveTo(ox, yTop + i * cell).lineTo(ox + n * cell, yTop + i * cell).stroke();
  }
  doc.restore();
  arrow(doc, ox, oy, ox + n * cell + 10, oy, INK, 1.2);
  arrow(doc, ox, oy, ox, yTop - 10, INK, 1.2);
  for (let i = 0; i <= n; i++) {
    L.bold(doc, String(i), ox + i * cell - 6, oy + 3, 12, { size: 7.5,
      align: "center", nowrap: true });
    if (i > 0) L.bold(doc, String(i), ox - 14, oy - i * cell - 4, 10, { size: 7.5,
      align: "right", nowrap: true });
  }
  (opt.points || []).forEach(([px, py, label, col]) => {
    const cx = ox + px * cell; const cy = oy - py * cell;
    doc.save().circle(cx, cy, 2.8).fillColor(col || C.RED).fill().restore();
    if (label) L.bold(doc, label, cx + 3, cy - 11, 30, { size: 7.5, color: col || C.RED,
      nowrap: true });
  });
  return { ox, oy, cell };
}

/** A small lettered grid with optional bands, for scaffolds. */
function miniGrid(doc, x, y, cols, rows, cell, o) {
  const opt = o || {};
  doc.save().lineWidth(0.8).strokeColor(INK);
  for (let c = 0; c <= cols; c++) doc.moveTo(x + c * cell, y).lineTo(x + c * cell, y + rows * cell).stroke();
  for (let r = 0; r <= rows; r++) doc.moveTo(x, y + r * cell).lineTo(x + cols * cell, y + r * cell).stroke();
  doc.restore();
  for (let c = 0; c < cols; c++) {
    L.bold(doc, LETTERS[c], x + c * cell, y - 11, cell, { size: 8.5, color: C.BLUE,
      align: "center", nowrap: true });
  }
  for (let r = 0; r < rows; r++) {
    L.bold(doc, String(r + 1), x - 11, y + r * cell + cell / 2 - 4.5, 9,
      { size: 8.5, color: C.BLUE, align: "center", nowrap: true });
  }
  if (opt.star) icon(doc, "star", "D35400", x + 3, y + (rows - 1) * cell + 3, cell - 6);
  return { x, y, cell, w: cols * cell, h: rows * cell,
    centre: (r) => { const [c, rr] = cellOf(r); return [x + (c + 0.5) * cell, y + (rr + 0.5) * cell]; },
    corner: (r) => { const [c, rr] = cellOf(r); return [x + c * cell, y + rr * cell]; } };
}

module.exports = {
  MAPS, LETTERS, PATH, LINK, INK, refOf, cellOf, ref, at, walk, check, icon, arrow,
  compass, gridMap, relabel, cellRing, jumpDot, pathArrows, coordGrid, miniGrid,
};
