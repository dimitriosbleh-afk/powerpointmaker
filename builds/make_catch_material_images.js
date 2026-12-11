// Draws the hands-on material pictures used on the CATCH Summarise 'You Do' slide.
//   node builds/make_catch_material_images.js   -> assets/catch/materials/<name>.png
// Add a picture: add an entry here, rerun, then name it in MATERIALS (_catch_frames.py).
const fs = require("fs");
const path = require("path");
const { Resvg } = require("@resvg/resvg-js");

const OUT = path.join(__dirname, "..", "assets", "catch", "materials");
const K = "#3E4A43", B = "#1F77B4", O = "#E8711C", G = "#469947", Y = "#FFCD00", R = "#D8321F", P = "#6B4F9E";
const st = `stroke="${K}" stroke-width="4" stroke-linejoin="round" stroke-linecap="round"`;
const rect = (x, y, w, h, f, r = 4, extra = "") => `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${r}" fill="${f}" ${st} ${extra}/>`;
const circ = (x, y, r, f) => `<circle cx="${x}" cy="${y}" r="${r}" fill="${f}" ${st}/>`;
const line = (a, b, c, d, w = 4, col = K) => `<line x1="${a}" y1="${b}" x2="${c}" y2="${d}" stroke="${col}" stroke-width="${w}" stroke-linecap="round"/>`;
const pth = (d, f = "none") => `<path d="${d}" fill="${f}" ${st}/>`;
const txt = (x, y, t, s, f = K) => `<text x="${x}" y="${y}" font-family="Arial" font-weight="bold" font-size="${s}" fill="${f}" text-anchor="middle">${t}</text>`;
const seq = (n, f) => Array.from({ length: n }, (_, i) => f(i)).join("");
const rot = (d, x, y, s) => `<g transform="rotate(${d} ${x} ${y})">${s}</g>`;
const counter = (x, y, f, r = 26) => circ(x, y, r, f) + `<circle cx="${x}" cy="${y}" r="${r * 0.62}" fill="none" stroke="#fff" stroke-opacity=".7" stroke-width="4"/>`;
const pips = (x, y, w, n) => ({ 5: [[.25, .25], [.75, .25], [.5, .5], [.25, .75], [.75, .75]], 3: [[.25, .25], [.5, .5], [.75, .75]] }[n])
  .map(([a, b]) => `<circle cx="${x + a * w}" cy="${y + b * w}" r="${w * .09}" fill="${K}"/>`).join("");
const fan = (a, b, c) => rot(-14, 70, 180, rect(24, 60, 74, 104, "#fff", 8) + a) + rect(63, 48, 74, 104, "#fff", 8) + b + rot(14, 130, 180, rect(102, 60, 74, 104, "#fff", 8) + c);
const note = (x, y, t, f) => rect(x, y, 132, 62, f, 6) + circ(x + 66, y + 31, 20, "#fff") + txt(x + 66, y + 39, t, 22);
const wedge = (i, n, f) => {
  const a = (k) => [100 + 80 * Math.cos(2 * Math.PI * k / n - Math.PI / 2), 100 + 80 * Math.sin(2 * Math.PI * k / n - Math.PI / 2)];
  const [p, q] = [a(i), a(i + 1)];
  return pth(`M100 100 L${p[0]} ${p[1]} A80 80 0 0 1 ${q[0]} ${q[1]} Z`, f);
};
const cup = (x, f) => pth(`M${x} 60 L${x + 72} 60 L${x + 60} 160 L${x + 12} 160 Z`, f) + `<ellipse cx="${x + 36}" cy="60" rx="36" ry="10" fill="#fff" ${st}/>`;
const cow = `<g>${rect(26, 84, 40, 24, "#8A5A2B", 10)}${circ(70, 82, 11, "#8A5A2B")}${seq(4, i => line(31 + i * 10, 110, 31 + i * 10, 128))}</g>`;
const hen = `<g>${circ(140, 96, 18, O)}${circ(157, 78, 10, O)}${pth("M167 78 L175 81 L167 85 Z", Y)}${line(135, 115, 135, 130)}${line(146, 115, 146, 130)}</g>`;

const ART = {
  counters: counter(60, 66, R) + counter(128, 58, B) + counter(92, 112, Y) + counter(150, 126, G) + counter(46, 144, O),
  counters_bag: pth("M52 70 Q24 180 60 184 L140 184 Q176 180 148 70 Z", "#DCE6F1") + pth("M52 70 Q100 40 148 70 Q100 92 52 70 Z", "#B9CCE0") + line(56, 74, 144, 74, 6, P) + counter(82, 130, R, 18) + counter(120, 124, B, 18) + counter(100, 160, Y, 18) + counter(146, 34, G, 18),
  dice: rot(-10, 60, 80, rect(22, 40, 84, 84, "#fff", 16) + pips(22, 40, 84, 5)) + rot(12, 140, 130, rect(96, 92, 80, 80, "#fff", 16) + pips(96, 92, 80, 3)),
  coin: circ(82, 92, 58, "#E2B33C") + circ(82, 92, 46, "#F0CC6A") + txt(82, 105, "Heads", 25) + circ(142, 140, 46, "#C9CDD2") + txt(142, 147, "Tails", 22),
  money: note(22, 34, "$5", "#D9A6C9") + note(44, 78, "$10", "#8FB8DE") + circ(64, 160, 26, "#E2B33C") + txt(64, 169, "$2", 24) + circ(128, 162, 22, "#C9CDD2") + txt(128, 169, "20c", 18),
  cups: cup(20, "#8FB8DE") + cup(108, "#F3B27A"),
  spinner: wedge(0, 4, R) + wedge(1, 4, B) + wedge(2, 4, Y) + wedge(3, 4, G) + pth("M96 108 L150 52 L106 100 Z", K) + circ(100, 100, 9, "#fff"),
  ruler: rot(-24, 100, 100, rect(4, 76, 192, 48, "#F7DE8B", 5) + seq(13, i => line(16 + i * 14, 78, 16 + i * 14, i % 2 ? 90 : 100, 3)) + seq(6, i => txt(16 + (i + 0.5) * 28 + 14, 119, i + 1, 13))),
  fraction_strips: rect(16, 36, 168, 36, R) + txt(100, 63, "1", 24, "#fff") + seq(2, i => rect(16 + i * 84, 82, 84, 36, B) + txt(58 + i * 84, 109, "1/2", 22, "#fff")) + seq(4, i => rect(16 + i * 42, 128, 42, 36, G) + txt(37 + i * 42, 153, "1/4", 18, "#fff")),
  hundred_grid: rect(20, 20, 160, 160, "#fff", 0) + `<rect x="20" y="20" width="48" height="160" fill="${O}"/>` + seq(11, i => line(20 + i * 16, 20, 20 + i * 16, 180, i % 10 ? 2 : 4) + line(20, 20 + i * 16, 180, 20 + i * 16, i % 10 ? 2 : 4)),
  number_line: rect(6, 62, 188, 76, "#fff", 8) + line(20, 92, 180, 92, 5) + seq(5, i => line(22 + i * 39, 82, 22 + i * 39, 102, 4)) + txt(22, 126, "0", 20) + txt(100, 126, "1/2", 20) + txt(178, 126, "1", 20),
  game_cards: fan(txt(61, 124, "7", 44, R), txt(100, 115, "4", 44, B), txt(139, 124, "9", 44, G)),
  fdp_cards: fan(txt(61, 118, "1/2", 28, R), txt(100, 108, "0.5", 28, B), txt(139, 118, "50%", 26, G)),
  animal_cards: rect(14, 48, 80, 104, "#fff", 8) + cow + rect(106, 48, 80, 104, "#fff", 8) + hen,
  game_board: rect(18, 18, 164, 164, "#fff", 8) + seq(16, i => `<rect x="${24 + (i % 4) * 38}" y="${24 + (i >> 2) * 38}" width="38" height="38" fill="${["#FBEAE7", "#DCE6F1", "#FFF2CC", "#ECF5EC"][(i + (i >> 2)) % 4]}" stroke="${K}" stroke-width="3"/>`) + counter(81, 81, R, 14) + counter(157, 119, B, 14),
  mab: rect(22, 30, 90, 90, Y, 0) + seq(9, i => line(22 + (i + 1) * 9, 30, 22 + (i + 1) * 9, 120, 1.5) + line(22, 30 + (i + 1) * 9, 112, 30 + (i + 1) * 9, 1.5)) + seq(2, i => rect(130 + i * 26, 30, 14, 140, G, 0) + seq(9, j => line(130 + i * 26, 30 + (j + 1) * 14, 144 + i * 26, 30 + (j + 1) * 14, 1.5))) + seq(4, i => rect(24 + i * 24, 148, 15, 15, B, 0)),
  clock: circ(100, 100, 80, "#fff") + seq(12, i => txt(100 + 62 * Math.sin((i + 1) * Math.PI / 6), 107 - 62 * Math.cos((i + 1) * Math.PI / 6), i + 1, 20)) + line(100, 100, 100, 58, 6, B) + line(100, 100, 130, 100, 8, R),
  scales: rect(30, 126, 140, 50, B, 10) + circ(100, 150, 20, "#fff") + line(100, 150, 110, 138, 4, R) + line(100, 126, 100, 100, 8) + pth("M26 76 L174 76 L150 102 L50 102 Z", "#C9CDD2") + circ(100, 52, 24, R),
  jug: pth("M48 40 L148 40 L138 176 L58 176 Z", "#fff") + pth("M53 106 L143 106 L138 176 L58 176 Z", "#8FB8DE") + seq(5, i => line(62, 62 + i * 22, 84, 62 + i * 22)) + pth("M148 62 Q188 70 176 110 Q168 136 142 130"),
  thermometer: rect(84, 14, 32, 130, "#fff", 16) + circ(100, 158, 28, R) + `<rect x="93" y="70" width="14" height="76" fill="${R}"/>` + seq(5, i => line(124, 34 + i * 22, 144, 34 + i * 22)),
  protractor: pth("M14 144 A86 86 0 0 1 186 144 Z", "#DCE6F1") + seq(11, i => { const a = Math.PI * (i + 1) / 12; return line(100 + 84 * Math.cos(a), 144 - 84 * Math.sin(a), 100 + 70 * Math.cos(a), 144 - 70 * Math.sin(a), 3); }) + txt(100, 98, "90", 18) + circ(100, 142, 6, "#fff"),
  tape_measure: rect(24, 46, 104, 104, Y, 22) + circ(76, 98, 28, "#fff") + rect(100, 122, 92, 28, "#fff", 0) + seq(6, i => line(114 + i * 14, 122, 114 + i * 14, 134, 3)),
  shapes_3d: pth("M22 92 L50 68 L112 68 L112 130 L86 154 L22 154 Z", B) + pth("M22 92 L86 92 L112 68 M86 92 L86 154") + pth("M128 150 L154 46 L184 150 Z", O) + `<ellipse cx="156" cy="150" rx="28" ry="9" fill="${O}" ${st}/>`,
  calculator: rect(46, 14, 108, 172, K, 12) + rect(58, 28, 84, 36, "#DDEBDD", 4) + seq(12, i => rect(58 + (i % 3) * 30, 76 + (i >> 2 === 3 ? 0 : Math.floor(i / 3) * 26), 22, 17, i % 3 === 2 ? O : "#fff", 3)),
  number_track: seq(5, i => rect(8 + i * 37, 74, 37, 46, i === 2 ? "#FFF2CC" : "#fff", 0) + txt(26.5 + i * 37, 106, 11 + i, 20)) + pth("M45 64 Q63 40 82 64", "none") + pth("M82 64 Q100 40 119 64", "none"),
  unifix: seq(4, i => rect(30 + i * 36, 170 - (i + 2) * 22, 30, (i + 2) * 22, [R, B, Y, G][i], 3) + seq(i + 2, j => line(30 + i * 36, 170 - j * 22, 60 + i * 36, 170 - j * 22, 2))),
  plates: `<ellipse cx="62" cy="112" rx="52" ry="30" fill="#fff" ${st}/><ellipse cx="62" cy="112" rx="34" ry="18" fill="none" ${st}/>` + `<ellipse cx="140" cy="86" rx="52" ry="30" fill="#fff" ${st}/><ellipse cx="140" cy="86" rx="34" ry="18" fill="none" ${st}/>` + counter(52, 108, O, 9) + counter(74, 114, O, 9) + counter(132, 82, O, 9) + counter(152, 88, O, 9),
  ten_frame: rect(14, 60, 172, 70, "#fff", 0) + seq(4, i => line(48.4 + i * 34.4, 60, 48.4 + i * 34.4, 130, 3)) + line(14, 95, 186, 95, 3) + seq(7, i => counter(31 + (i % 5) * 34.4, 77 + Math.floor(i / 5) * 35, R, 12)),
  worksheet: pth("M40 16 L130 16 L162 48 L162 184 L40 184 Z", "#fff") + pth("M130 16 L130 48 L162 48") + seq(4, i => circ(62, 76 + i * 27, 7, Y) + line(80, 76 + i * 27, 144, 76 + i * 27)),
};

fs.mkdirSync(OUT, { recursive: true });
for (const [name, art] of Object.entries(ART)) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 200">${art}</svg>`;
  fs.writeFileSync(path.join(OUT, `${name}.png`), new Resvg(svg, { fitTo: { mode: "width", value: 400 }, font: { loadSystemFonts: true } }).render().asPng());
}
console.log(`${Object.keys(ART).length} pictures in ${OUT}`);
