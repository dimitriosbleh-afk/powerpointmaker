/**
 * Shape visuals for the Term 4 Week 5 CATCH worksheets (PDFKit). The paper twin
 * of builds/_sh_vis.py: the same oblique projection, the same solids and nets,
 * so the object on the sheet is the object on the board.
 *
 *   solid(doc, name, x, y, w, h, o)   prisms and pyramids, hidden edges dashed;
 *                                     o.dots marks vertices; returns screen points
 *   curved(doc, name, x, y, w, h)     cylinder, cone, sphere
 *   object(doc, name, x, y, w, h)     either of the above by name
 *   net(doc, name, x, y, w, h, o)     a net; o.tabs adds glue tabs, o.numbers
 *                                     numbers the faces, o.labels names them
 *   cubby(doc, x, y, w, h, o)         walls + roof (+ chimney)
 *   poly / regular                    2D shapes
 */

const L = require("./_catch_ws_lib.js");

const C = L.C;
const EDGE = "#2E3A36";
const HIDDEN = "#7C8783";
const FACE = { square: "#F4A261", rectangle: "#7FB3D5", triangle: "#8BC34A",
  circle: "#F6D365", other: "#C39BD3" };
const DX = 0.5 * Math.cos(35 * Math.PI / 180);
const DY = 0.5 * Math.sin(35 * Math.PI / 180);
const VIEW = [-DX, -DY, 1];

function tint(hex, amount) {
  const n = parseInt(hex.slice(1), 16);
  const ch = [(n >> 16) & 255, (n >> 8) & 255, n & 255]
    .map((v) => Math.round(v + (255 - v) * amount));
  return "#" + ch.map((v) => v.toString(16).padStart(2, "0")).join("");
}

// -- solids ------------------------------------------------------------------

const sub = (a, b) => [a[0] - b[0], a[1] - b[1], a[2] - b[2]];
const cross = (a, b) => [a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2],
  a[0] * b[1] - a[1] * b[0]];
const dot3 = (a, b) => a[0] * b[0] + a[1] * b[1] + a[2] * b[2];
const centroid = (ps) => [0, 1, 2].map((i) => ps.reduce((s, p) => s + p[i], 0) / ps.length);

function makeSolid(vertices, faces) {
  const centre = centroid(vertices);
  const out = faces.map(([kind, idx]) => {
    let ix = idx.slice();
    const ps = ix.map((i) => vertices[i]);
    let n = cross(sub(ps[1], ps[0]), sub(ps[2], ps[0]));
    if (dot3(n, sub(centroid(ps), centre)) < 0) { ix.reverse(); n = n.map((v) => -v); }
    return { kind, idx: ix, n };
  });
  const edges = new Set();
  out.forEach((f) => f.idx.forEach((a, i) => {
    const b = f.idx[(i + 1) % f.idx.length];
    edges.add(Math.min(a, b) + "-" + Math.max(a, b));
  }));
  return { vertices, faces: out, edges: [...edges].map((e) => e.split("-").map(Number)) };
}

function box(w, h, d) {
  const sq = (a, b) => (Math.abs(a - b) < 1e-6 ? "square" : "rectangle");
  return makeSolid([[0, 0, 0], [w, 0, 0], [w, h, 0], [0, h, 0], [0, 0, d], [w, 0, d],
    [w, h, d], [0, h, d]], [[sq(w, h), [0, 1, 2, 3]], [sq(w, h), [4, 5, 6, 7]],
    [sq(w, d), [0, 1, 5, 4]], [sq(w, d), [3, 2, 6, 7]], [sq(h, d), [0, 3, 7, 4]],
    [sq(h, d), [1, 2, 6, 5]]]);
}

const SOLIDS = {
  "cube": () => box(1, 1, 1),
  "rectangular prism": () => box(1.5, 0.9, 1.0),
  "triangular prism": (w = 1.2, h = 1.0, d = 1.6) => makeSolid(
    [[0, 0, 0], [w, 0, 0], [w / 2, h, 0], [0, 0, d], [w, 0, d], [w / 2, h, d]],
    [["triangle", [0, 1, 2]], ["triangle", [3, 4, 5]], ["rectangle", [0, 1, 4, 3]],
      ["rectangle", [1, 2, 5, 4]], ["rectangle", [2, 0, 3, 5]]]),
  "square pyramid": (b = 1.2, h = 1.1) => makeSolid(
    [[0, 0, 0], [b, 0, 0], [b, 0, b], [0, 0, b], [b / 2, h, b / 2]],
    [["square", [0, 1, 2, 3]], ["triangle", [0, 1, 4]], ["triangle", [1, 2, 4]],
      ["triangle", [2, 3, 4]], ["triangle", [3, 0, 4]]]),
  "triangular pyramid": (b = 1.3, h = 1.1) => makeSolid(
    [[0, 0, b * 0.25], [b, 0, 0], [b * 0.7, 0, b * 0.95], [b * 0.55, h, b * 0.4]],
    [["triangle", [0, 1, 2]], ["triangle", [0, 1, 3]], ["triangle", [1, 2, 3]],
      ["triangle", [2, 0, 3]]]),
};

SOLIDS["pentagonal prism"] = (r = 0.75, h = 1.1) => {
  const ring = [];
  for (let i = 0; i < 5; i++) {
    const a = (90 + 72 * i) * Math.PI / 180;
    ring.push([r + r * Math.cos(a), r + r * Math.sin(a)]);
  }
  const v = ring.map(([px, pz]) => [px, 0, pz]).concat(ring.map(([px, pz]) => [px, h, pz]));
  const faces = [["other", [0, 1, 2, 3, 4]], ["other", [5, 6, 7, 8, 9]]];
  for (let i = 0; i < 5; i++) {
    faces.push(["rectangle", [i, (i + 1) % 5, 5 + (i + 1) % 5, 5 + i]]);
  }
  return makeSolid(v, faces);
};

const proj = (p) => [p[0] + p[2] * DX, p[1] + p[2] * DY];

function fitPlace(s, x, y, w, h) {
  const ps = s.vertices.map(proj);
  const xs = ps.map((p) => p[0]); const ys = ps.map((p) => p[1]);
  const x0 = Math.min(...xs); const x1 = Math.max(...xs);
  const y0 = Math.min(...ys); const y1 = Math.max(...ys);
  const scale = Math.min(w / (x1 - x0), h / (y1 - y0));
  return [scale, x + (w - (x1 - x0) * scale) / 2 - x0 * scale,
    y + (h - (y1 - y0) * scale) / 2 + y1 * scale];
}

function poly(doc, pts, fill, stroke, lw, dash) {
  doc.save().moveTo(pts[0][0], pts[0][1]);
  pts.slice(1).forEach((p) => doc.lineTo(p[0], p[1]));
  doc.closePath().lineWidth(lw || 1).lineJoin("round");
  if (dash) doc.dash(2.5, { space: 2 });
  if (fill && stroke) doc.fillAndStroke(fill, stroke);
  else if (fill) doc.fill(fill);
  else doc.stroke(stroke || EDGE);
  doc.undash().restore();
}

function line(doc, a, b, colour, lw, dash) {
  doc.save().moveTo(a[0], a[1]).lineTo(b[0], b[1]).lineWidth(lw || 1);
  if (dash) doc.dash(2.5, { space: 2 });
  doc.stroke(colour || EDGE).undash().restore();
}

/** A flat-faced solid. o: place [scale, ox, oy], offset [x,y,z], colour, dots,
 *  white (outline-only faces), hidden (default true). Returns screen points. */
function drawSolid(doc, s, x, y, w, h, o) {
  const opt = o || {};
  const [scale, ox, oy] = opt.place || fitPlace(s, x, y, w, h);
  const off = opt.offset || [0, 0, 0];
  const pts = s.vertices.map((p) => {
    const q = proj([p[0] + off[0], p[1] + off[1], p[2] + off[2]]);
    return [ox + q[0] * scale, oy - q[1] * scale];
  });
  const seen = new Set();
  s.faces.forEach((f) => {
    if (dot3(f.n, VIEW) >= 0) return;
    const base = opt.colour || FACE[f.kind] || FACE.other;
    const len = Math.sqrt(dot3(f.n, f.n)) || 1;
    const fill = opt.white ? "#FFFFFF" :
      (f.n[1] / len > 0.5 ? tint(base, 0.35) : (f.n[2] < 0 ? base : tint(base, 0.15)));
    poly(doc, f.idx.map((i) => pts[i]), fill, EDGE, 1);
    f.idx.forEach((a, i) => {
      const b = f.idx[(i + 1) % f.idx.length];
      seen.add(Math.min(a, b) + "-" + Math.max(a, b));
    });
  });
  if (opt.hidden !== false) {
    s.edges.forEach(([a, b]) => {
      if (!seen.has(a + "-" + b)) line(doc, pts[a], pts[b], HIDDEN, 0.7, true);
    });
  }
  if (opt.dots) {
    const shown = new Set();
    s.faces.forEach((f) => { if (dot3(f.n, VIEW) < 0) f.idx.forEach((i) => shown.add(i)); });
    pts.forEach((p, i) => {
      doc.save().circle(p[0], p[1], 2.4).lineWidth(1)
        .fillAndStroke(shown.has(i) ? C.RED : "#FFFFFF", C.RED).restore();
    });
  }
  return pts;
}

function solid(doc, name, x, y, w, h, o) {
  return drawSolid(doc, SOLIDS[name](), x, y, w, h, o);
}

// -- curved objects ------------------------------------------------------------

function ellipsePts(cx, cy, rx, ry, a0, a1, n = 24) {
  const out = [];
  for (let i = 0; i <= n; i++) {
    const a = (a0 + (a1 - a0) * i / n) * Math.PI / 180;
    out.push([cx + rx * Math.cos(a), cy + ry * Math.sin(a)]);
  }
  return out;
}

function openPath(doc, pts, colour, lw, dash) {
  doc.save().moveTo(pts[0][0], pts[0][1]);
  pts.slice(1).forEach((p) => doc.lineTo(p[0], p[1]));
  doc.lineWidth(lw || 1);
  if (dash) doc.dash(2.5, { space: 2 });
  doc.stroke(colour || EDGE).undash().restore();
}

function curved(doc, name, x, y, w, h, o) {
  const opt = o || {};
  const colour = opt.white ? "#FFFFFF" : FACE.circle;
  if (name === "sphere") {
    const d = Math.min(w, h); const r = d / 2;
    const cx = x + w / 2; const cy = y + h / 2;
    doc.save().circle(cx, cy, r).lineWidth(1).fillAndStroke(tint(colour, 0.15), EDGE)
      .restore();
    openPath(doc, ellipsePts(cx, cy, r, r * 0.28, 0, 180), EDGE, 0.8);
    openPath(doc, ellipsePts(cx, cy, r, r * 0.28, 180, 360), HIDDEN, 0.6, true);
    return;
  }
  const cw = Math.min(w, h * (name === "cone" ? 0.85 : 0.75));
  const rx = cw / 2; const ry = rx * 0.32;
  const cx = x + w / 2; const top = y + ry; const bottom = y + h - ry;
  if (name === "cylinder") {
    const body = [[cx - rx, top]].concat(ellipsePts(cx, bottom, rx, ry, 180, 0))
      .concat([[cx + rx, top]]);
    poly(doc, body, tint(colour, 0.15), EDGE, 1);
    openPath(doc, ellipsePts(cx, bottom, rx, ry, 180, 360), HIDDEN, 0.6, true);
    doc.save().ellipse(cx, top, rx, ry).lineWidth(1).fillAndStroke(tint(colour, 0.45), EDGE)
      .restore();
  } else {
    poly(doc, [[cx, y]].concat(ellipsePts(cx, bottom, rx, ry, 180, 0)),
      tint(colour, 0.15), EDGE, 1);
    openPath(doc, ellipsePts(cx, bottom, rx, ry, 180, 360), HIDDEN, 0.6, true);
  }
}

function object(doc, name, x, y, w, h, o) {
  if (SOLIDS[name]) return solid(doc, name, x, y, w, h, o);
  return curved(doc, name, x, y, w, h, o);
}

// -- nets ----------------------------------------------------------------------

function tri(a, b, dir, ht) {
  const m = [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
  return [a, b, [m[0] + dir[0] * ht, m[1] + dir[1] * ht]];
}

const sqAt = (c, col, row) => [[col * c, row * c], [(col + 1) * c, row * c],
  [(col + 1) * c, (row + 1) * c], [col * c, (row + 1) * c]];

/** Faces as {kind, pts, label, tabs: [edge index...]}, unit cell c. */
function netFaces(name, c) {
  const f = [];
  if (name === "cube" || name === "open box") {
    const cells = name === "cube"
      ? [[1, 0, "top", [0]], [0, 1, "side", [0, 2, 3]], [1, 1, "base", []],
        [2, 1, "side", [0, 1, 2]], [1, 2, "side", []], [1, 3, "side", []]]
      : [[1, 0, "side", []], [0, 1, "side", [0, 2]], [1, 1, "base", []],
        [2, 1, "side", [0, 2]], [1, 2, "side", []]];
    cells.forEach(([col, row, lab, tabs]) => f.push({ kind: "square",
      pts: sqAt(c, col, row), label: lab, tabs }));
  } else if (name === "square pyramid") {
    const th = 0.95 * c; const x0 = th; const y0 = th;
    const sq = [[x0, y0], [x0 + c, y0], [x0 + c, y0 + c], [x0, y0 + c]];
    f.push({ kind: "square", pts: sq, label: "base", tabs: [] });
    [[0, 1, [0, -1]], [1, 2, [1, 0]], [2, 3, [0, 1]], [3, 0, [-1, 0]]].forEach(
      ([a, b, d]) => f.push({ kind: "triangle", pts: tri(sq[a], sq[b], d, th),
        label: "side", tabs: [1] }));
  } else if (name === "triangular prism") {
    const s = c; const len = 1.6 * c; const th = s * Math.sqrt(3) / 2;
    for (let i = 0; i < 3; i++) {
      f.push({ kind: "rectangle", pts: [[i * s, th], [(i + 1) * s, th],
        [(i + 1) * s, th + len], [i * s, th + len]], label: "side",
        tabs: i === 2 ? [1] : [] });
    }
    f.push({ kind: "triangle", pts: tri([s, th], [2 * s, th], [0, -1], th),
      label: "end", tabs: [1, 2] });
    f.push({ kind: "triangle", pts: tri([s, th + len], [2 * s, th + len], [0, 1], th),
      label: "end", tabs: [1, 2] });
  } else if (name === "rectangular prism") {
    const w = 1.4 * c; const h = 2.0 * c; const d = 0.6 * c;    // a thin cereal box
    const r = (x0, y0, x1, y1) => ({ kind: "rectangle", pts: [[x0, y0], [x1, y0],
      [x1, y1], [x0, y1]], tabs: [] });
    let yy = 0;
    [d, h, d, h].forEach((band) => { f.push(r(d, yy, d + w, yy + band)); yy += band; });
    f.push(r(0, d, d, d + h), r(d + w, d, 2 * d + w, d + h));
  } else if (name === "open tray") {
    const w = 1.5 * c; const d = 1.0 * c; const t = 0.45 * c;
    const r = (x0, y0, x1, y1) => ({ kind: "rectangle", pts: [[x0, y0], [x1, y0],
      [x1, y1], [x0, y1]], tabs: [] });
    f.push(r(t, t, t + w, t + d), r(t, 0, t + w, t), r(t, t + d, t + w, 2 * t + d),
      r(0, t, t, t + d), r(t + w, t, 2 * t + w, t + d));
  } else if (name === "block") {
    [[0, 0], [1, 0], [2, 0], [0, 1], [1, 1], [2, 1]].forEach(([col, row]) =>
      f.push({ kind: "square", pts: sqAt(c, col, row), tabs: [] }));
  } else if (name === "row") {
    for (let i = 0; i < 6; i++) f.push({ kind: "square", pts: sqAt(c, i, 0), tabs: [] });
  }
  return f;
}

function netSize(name) {
  const ps = netFaces(name, 1).flatMap((x) => x.pts);
  const xs = ps.map((p) => p[0]); const ys = ps.map((p) => p[1]);
  return [Math.max(...xs) - Math.min(...xs), Math.max(...ys) - Math.min(...ys),
    Math.min(...xs), Math.min(...ys)];
}

/** A net fitted to the box. o: tabs (glue tabs), numbers, labels, white,
 *  tabRoom (pt reserved round the edge for tabs). Returns the cell size. */
function net(doc, name, x, y, w, h, o) {
  const opt = o || {};
  const pad = opt.tabs ? (opt.tabRoom || 12) : 0;
  const [uw, uh] = netSize(name);
  const c = Math.min((w - 2 * pad) / uw, (h - 2 * pad) / uh);
  const faces = netFaces(name, c);
  const [, , minx, miny] = netSize(name);
  const ox = x + (w - uw * c) / 2 - minx * c;
  const oy = y + (h - uh * c) / 2 - miny * c;
  const at = (p) => [ox + p[0], oy + p[1]];
  if (opt.tabs) {
    faces.forEach((fc) => fc.tabs.forEach((e) => {
      const a = at(fc.pts[e]); const b = at(fc.pts[(e + 1) % fc.pts.length]);
      const cxy = centroid(fc.pts.map((p) => [...at(p), 0]));
      const mx = (a[0] + b[0]) / 2; const my = (a[1] + b[1]) / 2;
      let nx = b[1] - a[1]; let ny = -(b[0] - a[0]);
      const len = Math.hypot(nx, ny);
      nx /= len; ny /= len;
      if ((mx - cxy[0]) * nx + (my - cxy[1]) * ny < 0) { nx = -nx; ny = -ny; }
      const t = 9; const ins = 0.22;
      const a2 = [a[0] + (b[0] - a[0]) * ins + nx * t, a[1] + (b[1] - a[1]) * ins + ny * t];
      const b2 = [b[0] + (a[0] - b[0]) * ins + nx * t, b[1] + (a[1] - b[1]) * ins + ny * t];
      poly(doc, [a, b, b2, a2], "#E4E4E4", HIDDEN, 0.7);
    }));
  }
  faces.forEach((fc, i) => {
    const fill = opt.white ? "#FFFFFF" : tint(FACE[fc.kind] || FACE.other, 0.3);
    poly(doc, fc.pts.map(at), fill, EDGE, 1.1);
    const cxy = centroid(fc.pts.map((p) => [...at(p), 0]));
    const txt = opt.numbers ? String(i + 1) : (opt.labels ? fc.label : null);
    if (txt) {
      L.bold(doc, txt, cxy[0] - 25, cxy[1] - 4.5, 50, { size: opt.size || 8,
        align: "center", nowrap: true, color: C.CHALK });
    }
  });
  return c;
}

// -- composite -------------------------------------------------------------------

function cubby(doc, x, y, w, h, o) {
  const opt = o || {};
  const pyr = opt.roof === "square pyramid";      // a pyramid roof sits on a cube
  const W = pyr ? 1.0 : 1.6;
  const wallH = pyr ? 1.0 : 0.9;
  const walls = box(W, wallH, 1.0);
  const place = fitPlace(box(W, wallH + 0.95, 1.0), x, y, w, h);
  drawSolid(doc, walls, 0, 0, 0, 0, { place, white: opt.white });
  const roof = pyr
    ? makeSolid([[0, 0, 0], [1, 0, 0], [1, 0, 1], [0, 0, 1], [0.5, 0.95, 0.5]],
      [["square", [0, 1, 2, 3]], ["triangle", [0, 1, 4]], ["triangle", [1, 2, 4]],
        ["triangle", [2, 3, 4]], ["triangle", [3, 0, 4]]])
    : SOLIDS["triangular prism"](1.6, 0.95, 1.0);
  drawSolid(doc, roof, 0, 0, 0, 0, { place, offset: [0, wallH, 0], white: opt.white });
}

/** Unit cubes stacked upwards (n of them). */
function cubeTower(doc, n, x, y, w, h) {
  const place = fitPlace(box(1, n, 1), x, y, w, h);
  for (let i = 0; i < n; i++) {
    drawSolid(doc, box(1, 1, 1), 0, 0, 0, 0, { place, offset: [0, i, 0],
      hidden: false });
  }
}

function regular(doc, cx, cy, r, n, o) {
  const opt = o || {};
  const rot = opt.rotation == null ? 90 : opt.rotation;
  const pts = [];
  for (let i = 0; i < n; i++) {
    const a = (rot + 360 * i / n) * Math.PI / 180;
    pts.push([cx + r * Math.cos(a), cy - r * Math.sin(a)]);
  }
  poly(doc, pts, opt.fill || "#FFFFFF", EDGE, 1.1);
}

module.exports = { FACE, tint, poly, line, solid, curved, object, net, netSize, cubby,
  cubeTower, regular };
