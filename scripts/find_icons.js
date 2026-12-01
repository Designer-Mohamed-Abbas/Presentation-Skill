#!/usr/bin/env node
/**
 * find_icons.js — pick icons from REAL libraries (never draw them).
 *
 *   node scripts/find_icons.js "growth chart" [--packs lu,pi] [--limit 16] [--sheet out.png] [--color 0B6E75]
 *   node scripts/find_icons.js "فلوس" --packs lu                    (Arabic keywords are mapped to English)
 *   node scripts/find_icons.js --verify LuTrendingUp PiRocketLaunch  (exit 1 if any name does not exist)
 *   node scripts/find_icons.js --packs-list                          (packs, licences)
 *
 * Workflow: search 2-3 keywords per idea in ONE pack (default Lucide), render --sheet, LOOK at the sheet,
 * choose, then put the exact names in the spec. Keep the whole deck in one pack/family.
 */
"use strict";
const fs = require("fs");
const path = require("path");
const lib = require("./icon_lib.js");

const SYN = {
  growth: ["trending", "chart", "increase", "rocket"], money: ["wallet", "coin", "dollar", "cash", "banknote", "currency"],
  people: ["users", "user", "team", "group"], team: ["users", "group"], goal: ["target", "flag", "bullseye"],
  idea: ["lightbulb", "bulb", "lamp"], time: ["clock", "timer", "hourglass", "calendar"], speed: ["gauge", "zap", "bolt", "rocket"],
  security: ["shield", "lock", "key"], search: ["magnifying", "search", "scan"], data: ["database", "chart", "table"],
  design: ["palette", "pen", "ruler", "brush", "pencil"], code: ["code", "terminal", "brackets"], mail: ["mail", "envelope", "inbox"],
  home: ["house", "home"], build: ["hammer", "wrench", "building"], world: ["globe", "earth", "world"], learn: ["book", "graduation", "school"],
  check: ["check", "tick"], warning: ["alert", "triangle", "warning"], process: ["workflow", "refresh", "cycle", "arrows"],
  quality: ["award", "badge", "medal", "star"], video: ["video", "film", "camera", "play"], event: ["calendar", "ticket", "party"],
  phone: ["phone", "smartphone", "mobile"], social: ["share", "message", "heart", "thumbs"], health: ["heart", "pulse", "stethoscope", "activity"],
  // Arabic -> English keywords
  "فلوس": ["money"], "مال": ["money"], "نمو": ["growth"], "فريق": ["team"], "ناس": ["people"], "هدف": ["goal"], "فكرة": ["idea"],
  "وقت": ["time"], "سرعة": ["speed"], "أمان": ["security"], "حماية": ["security"], "بحث": ["search"], "بيانات": ["data"],
  "تصميم": ["design"], "برمجة": ["code"], "بريد": ["mail"], "بيت": ["home"], "عالم": ["world"], "تعلم": ["learn"], "جودة": ["quality"],
  "فيديو": ["video"], "مونتاج": ["video"], "حدث": ["event"], "ايفينت": ["event"], "هاتف": ["phone"], "سوشيال": ["social"], "صحة": ["health"],
};

function args() {
  const a = process.argv.slice(2), o = { q: [], verify: [], packs: null, limit: 16, sheet: null, color: "1F2D2F", list: false };
  for (let i = 0; i < a.length; i++) {
    const t = a[i];
    if (t === "--packs-list") o.list = true;
    else if (t === "--verify") { while (a[i + 1] && !a[i + 1].startsWith("--")) o.verify.push(a[++i]); }
    else if (t === "--packs") o.packs = a[++i].split(",").map(s => s.trim().toLowerCase());
    else if (t === "--limit") o.limit = parseInt(a[++i], 10);
    else if (t === "--sheet") o.sheet = a[++i];
    else if (t === "--color") o.color = a[++i].replace("#", "");
    else if (t === "-h" || t === "--help") { console.log(fs.readFileSync(__filename, "utf8").split("*/")[0].replace(/^\/\*\*|^ \* ?/gm, "")); process.exit(0); }
    else o.q.push(t);
  }
  return o;
}

function expand(words) {
  const out = new Map();
  for (const w of words) {
    const k = w.toLowerCase();
    out.set(k, Math.max(out.get(k) || 0, 3));
    for (const s of SYN[k] || []) {
      out.set(s, Math.max(out.get(s) || 0, 2));
      for (const s2 of SYN[s] || []) out.set(s2, Math.max(out.get(s2) || 0, 1.5));  // second hop (فلوس -> money -> wallet)
    }
  }
  return out;
}

async function sheet(rows, file, color) {
  const sharp = lib.need("sharp", "npm install sharp");
  const cols = 4, cw = 230, ch = 150, pad = 8;
  const rowsN = Math.ceil(rows.length / cols);
  const comps = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const x = pad + (i % cols) * (cw + pad), y = pad + Math.floor(i / cols) * (ch + pad);
    try {
      const ic = await lib.renderIcon(r.name, color, ".");
      const box = 72, ar = ic.w / ic.h, iw = Math.round(ar >= 1 ? box : box * ar), ih = Math.round(ar >= 1 ? box / ar : box);
      const png = await sharp(Buffer.from(ic.data.split(",")[1], "base64")).resize(iw, ih).png().toBuffer();
      comps.push({ input: png, left: x + Math.round((cw - iw) / 2), top: y + 14 + Math.round((box - ih) / 2) });
    } catch (e) { /* blank cell: label shows the name anyway */ }
    const label = `<svg xmlns="http://www.w3.org/2000/svg" width="${cw}" height="40"><text x="${cw / 2}" y="16" font-size="13" text-anchor="middle" font-family="DejaVu Sans, Arial, sans-serif" fill="#333">${r.name}</text></svg>`;
    comps.push({ input: Buffer.from(label), left: x, top: y + 100 });
  }
  const cells = [];
  for (let i = 0; i < rows.length; i++) {
    const x = pad + (i % cols) * (cw + pad), y = pad + Math.floor(i / cols) * (ch + pad);
    cells.push(`<rect x="${x}" y="${y}" width="${cw}" height="${ch}" rx="8" fill="#F1F4F5" stroke="#D5DDE0"/>`);
  }
  const W = cols * (cw + pad) + pad, H = rowsN * (ch + pad) + pad;
  const bg = Buffer.from(`<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}"><rect width="100%" height="100%" fill="#FFFFFF"/>${cells.join("")}</svg>`);
  await sharp(bg).composite(comps).png().toFile(file);
}

(async () => {
  const o = args();
  if (o.list) {
    for (const [pre, [mod, label, lic]] of Object.entries(lib.PACKS)) {
      let n = "?"; try { n = Object.keys(lib.loadPack(mod)).length; } catch (e) { n = "not installed"; }
      console.log(`${pre.padEnd(3)} ${label.padEnd(22)} ${String(n).padStart(5)} icons  licence: ${lic}`);
    }
    return;
  }
  if (o.verify.length) {
    let bad = 0;
    for (const n of o.verify) {
      const c = lib.checkIcon(n, ".");
      if (c.ok) console.log(`ok   ${n}`); else { bad++; console.log(`FAIL ${n}: ${c.reason}${c.suggestions.length ? "  did you mean: " + c.suggestions.join(", ") : ""}`); }
    }
    process.exit(bad ? 1 : 0);
  }
  if (!o.q.length) { console.error("give keywords, or --verify NAME..., or --packs-list (see --help)"); process.exit(2); }
  const terms = expand(o.q.join(" ").split(/\s+/));
  const wantPacks = Object.entries(lib.PACKS).filter(([pre, [mod]]) => !o.packs || o.packs.includes(pre.toLowerCase()) || o.packs.includes(mod));
  const hits = [];
  for (const [pre, [mod, label]] of wantPacks) {
    let m; try { m = lib.loadPack(mod); } catch (e) { console.error("skip " + label + ": " + e.message); continue; }
    for (const k of Object.keys(m)) {
      if (!/^[A-Z][a-z]+[A-Z0-9]/.test(k) || !k.startsWith(pre)) continue;
      const words = lib.splitWords(k);
      let score = 0;
      for (const [t, wgt] of terms) { if (words.includes(t)) score += wgt * 2; else if (words.some(w => w.startsWith(t) || (t.length > 3 && w.includes(t)))) score += wgt; }
      if (score > 0) hits.push({ name: k, pack: label, score: score - words.length * 0.15 });
    }
  }
  hits.sort((a, b) => b.score - a.score || a.name.length - b.name.length);
  const top = hits.slice(0, o.limit);
  if (!top.length) { console.log("no matches; try other keywords or a different pack (see --packs-list)"); process.exit(1); }
  top.forEach(h => console.log(`${h.name.padEnd(30)} ${h.pack}`));
  if (o.sheet) { await sheet(top, o.sheet, o.color); console.log(`sheet: ${path.resolve(o.sheet)}  <- open it and look before choosing`); }
})().catch(e => { console.error("ERROR " + e.message); process.exit(1); });
