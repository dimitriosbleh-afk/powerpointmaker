/**
 * Render the pictograms the Week 6 mapping maps need to PNG files, so the
 * python-pptx slides can place them (assets/map_icons/<name>_<HEX>.png).
 * Usage: node builds/_map_icons.js <json list of [name, hex]>
 */
const fs = require("fs");
const path = require("path");
const { renderPictogramPng } = require("../themes/core/pictograms.js");

const OUT = path.join(__dirname, "..", "assets", "map_icons");
fs.mkdirSync(OUT, { recursive: true });
const pairs = JSON.parse(fs.readFileSync(process.argv[2], "utf8"));
let made = 0;
pairs.forEach(([name, hex]) => {
  const file = path.join(OUT, name + "_" + hex.toUpperCase() + ".png");
  if (fs.existsSync(file)) return;
  const url = renderPictogramPng(name, hex, 256);
  if (!url) throw new Error("unknown pictogram " + name);
  fs.writeFileSync(file, Buffer.from(url.split(",")[1], "base64"));
  made += 1;
});
console.log("map icons: " + made + " rendered, " + (pairs.length - made) + " cached");
