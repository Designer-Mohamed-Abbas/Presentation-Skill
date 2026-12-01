"use strict";
/**
 * icon_lib.js — shared icon helpers (used by create_presentation.js and find_icons.js).
 *
 * Icons always come from a real library (react-icons packs) or from an SVG file the USER supplied.
 * Nothing in this skill draws icons. renderIcon() trims each glyph's transparent padding and
 * returns its true aspect ratio, so every icon fills the same optical box regardless of pack.
 */
const fs = require("fs");
const path = require("path");

const SKILL_DIR = path.resolve(__dirname, "..");
// prefix -> [react-icons module, label, licence (verify against the react-icons repo before redistributing)]
const PACKS = {
  Lu: ["lu", "Lucide", "ISC"],
  Pi: ["pi", "Phosphor", "MIT"],
  Fa: ["fa", "Font Awesome (free)", "CC BY 4.0 (attribution)"],
  Md: ["md", "Google Material", "Apache-2.0"],
  Fi: ["fi", "Feather", "MIT"],
  Bs: ["bs", "Bootstrap Icons", "MIT"],
  Ri: ["ri", "Remix Icon", "Apache-2.0"],
  Tb: ["tb", "Tabler", "MIT"],
  Io: ["io5", "Ionicons 5", "MIT"],
  Ai: ["ai", "Ant Design", "MIT"],
  Bi: ["bi", "BoxIcons", "CC BY 4.0 (attribution)"],
};

function need(mod, hint) {
  try { return require(mod); } catch (e) {
    throw new Error(`Missing dependency '${mod}'. Install with: ${hint}`);
  }
}

function packOf(name) {
  const m = /^([A-Z][a-z]+)[A-Z0-9]/.exec(name);
  return m && PACKS[m[1]] ? { prefix: m[1], mod: PACKS[m[1]][0] } : null;
}

const _mods = {};
function loadPack(mod) {
  if (!_mods[mod]) _mods[mod] = need("react-icons/" + mod, "npm install react-icons");
  return _mods[mod];
}

function splitWords(name) {
  return name.replace(/^[A-Z][a-z]+/, "").replace(/([a-z0-9])([A-Z])/g, "$1 $2").toLowerCase().split(/\s+/).filter(Boolean);
}

/** -> {ok:true} | {ok:false, reason, suggestions[]} (synchronous; used by lint) */
function checkIcon(name, baseDir) {
  if (/\.svg$/i.test(name)) {
    const found = [path.resolve(baseDir || ".", name), path.resolve(SKILL_DIR, name)].find(fs.existsSync);
    return found ? { ok: true } : { ok: false, reason: `SVG file not found: ${name}`, suggestions: [] };
  }
  const p = packOf(name);
  if (!p) return { ok: false, reason: `unknown icon pack prefix in '${name}' (use one of: ${Object.keys(PACKS).join(", ")}; or a path to an .svg the user supplied)`, suggestions: [] };
  let mod;
  try { mod = loadPack(p.mod); } catch (e) { return { ok: false, reason: e.message, suggestions: [] }; }
  if (mod[name]) return { ok: true };
  const toks = splitWords(name);
  const sugg = Object.keys(mod).filter(k => toks.some(t => splitWords(k).includes(t))).sort((a, b) => a.length - b.length).slice(0, 5);
  return { ok: false, reason: `icon '${name}' does not exist in ${PACKS[p.prefix][1]}`, suggestions: sugg };
}

/** Render to a trimmed PNG. Returns {data:'image/png;base64,...', w, h} (pixel size; use w/h for the aspect ratio). */
async function renderIcon(name, hex, baseDir) {
  const sharp = need("sharp", "npm install sharp");
  let svg;
  if (/\.svg$/i.test(name)) {
    const p = [path.resolve(baseDir || ".", name), path.resolve(SKILL_DIR, name)].find(fs.existsSync);
    if (!p) throw new Error(`SVG file not found: ${name}`);
    svg = fs.readFileSync(p, "utf8").replace(/currentColor/g, "#" + hex);
  } else {
    const c = checkIcon(name, baseDir);
    if (!c.ok) throw new Error(c.reason + (c.suggestions.length ? ` (did you mean: ${c.suggestions.join(", ")}?)` : ""));
    const React = need("react", "npm install react react-dom react-icons");
    const Server = need("react-dom/server", "npm install react-dom");
    const Icon = loadPack(packOf(name).mod)[name];
    svg = Server.renderToStaticMarkup(React.createElement(Icon, { color: "#" + hex, size: "512" }));
  }
  const big = await sharp(Buffer.from(svg), { density: 300 })
    .resize(512, 512, { fit: "contain", background: { r: 0, g: 0, b: 0, alpha: 0 } }).ensureAlpha().png().toBuffer();
  const { data, info } = await sharp(big).raw().toBuffer({ resolveWithObject: true });
  let x0 = info.width, y0 = info.height, x1 = -1, y1 = -1;
  for (let y = 0; y < info.height; y++) {
    for (let x = 0; x < info.width; x++) {
      if (data[(y * info.width + x) * info.channels + 3] > 12) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
    }
  }
  if (x1 < 0) throw new Error(`icon '${name}' renders blank`);
  const crop = await sharp(big).extract({ left: x0, top: y0, width: x1 - x0 + 1, height: y1 - y0 + 1 })
    .resize(256, 256, { fit: "inside" }).png().toBuffer();
  const m = await sharp(crop).metadata();
  return { data: "image/png;base64," + crop.toString("base64"), w: m.width, h: m.height };
}

module.exports = { PACKS, packOf, loadPack, checkIcon, renderIcon, splitWords, need, SKILL_DIR };
