#!/usr/bin/env node
/**
 * create_presentation.js — build an editable .pptx from a JSON deck spec (PptxGenJS).
 *
 *   node scripts/create_presentation.js spec.json out.pptx [--lint]
 *
 * Writes native text boxes, shapes, tables and charts (never flattened images). Every animatable
 * element gets an objectName (hero-N / reveal-N[:role]) that apply_animations.py keys on.
 * Transitions, animations and theme colours are added afterwards (build_deck.py chains all steps).
 * See references/WORKFLOW.md for the spec format and `examples/*.json` for complete specs.
 */
"use strict";
const fs = require("fs");
const path = require("path");

function need(mod, hint) {
  try { return require(mod); } catch (e) {
    console.error(`Missing dependency '${mod}'. Install with: ${hint}`);
    process.exit(2);
  }
}
const pptxgen = need("pptxgenjs", "npm install pptxgenjs");

const SKILL_DIR = path.resolve(__dirname, "..");
const LAYOUTS = ["title", "section", "icon_rows", "bullets", "text_image", "comparison", "timeline",
  "process", "stats", "chart", "table", "image_full", "quote", "conclusion", "references"];
const REQUIRED = {
  title: ["title"], section: ["title"], icon_rows: ["title", "items"], bullets: ["title", "bullets"],
  text_image: ["title", "image"], comparison: ["title", "left", "right"], timeline: ["title", "events"],
  process: ["title", "steps"], stats: ["title", "stats"], chart: ["title", "chart"], table: ["title", "columns", "rows"],
  image_full: ["image"], quote: ["quote"], conclusion: ["title", "points"], references: ["references"],
};
const lib = require("./icon_lib.js");

// ------------------------------------------------------------------ spec loading + lint
function loadTheme(t) {
  if (!t) t = "teal-trust";
  if (typeof t === "string") {
    const p = path.join(SKILL_DIR, "assets", "themes", t + ".json");
    if (!fs.existsSync(p)) throw new Error(`unknown theme '${t}' (no ${p})`);
    return JSON.parse(fs.readFileSync(p, "utf8"));
  }
  const base = JSON.parse(fs.readFileSync(path.join(SKILL_DIR, "assets", "themes", "teal-trust.json"), "utf8"));
  return { name: t.name || "Custom", colors: { ...base.colors, ...(t.colors || {}) }, fonts: { ...base.fonts, ...(t.fonts || {}) } };
}

function lint(spec, baseDir) {
  const errors = [], warnings = [];
  if (!spec || !Array.isArray(spec.slides) || !spec.slides.length) errors.push("spec.slides must be a non-empty array");
  (spec.slides || []).forEach((s, i) => {
    const n = i + 1;
    if (!LAYOUTS.includes(s.layout)) { errors.push(`slide ${n}: unknown layout '${s.layout}' (use: ${LAYOUTS.join(", ")})`); return; }
    for (const f of REQUIRED[s.layout]) if (s[f] === undefined || s[f] === null || s[f] === "") errors.push(`slide ${n} (${s.layout}): missing '${f}'`);
    if (s.title && s.title.length > 70) warnings.push(`slide ${n}: title is ${s.title.length} chars; titles over ~60 may wrap`);
    const arr = { icon_rows: s.items, timeline: s.events, process: s.steps, stats: s.stats };
    const lim = { icon_rows: [2, 6], timeline: [3, 6], process: [3, 5], stats: [2, 4] }[s.layout];
    if (lim && Array.isArray(arr[s.layout]) && (arr[s.layout].length < lim[0] || arr[s.layout].length > lim[1]))
      errors.push(`slide ${n} (${s.layout}): needs ${lim[0]}-${lim[1]} entries, has ${arr[s.layout].length}`);
    if (s.layout === "bullets" && Array.isArray(s.bullets) && s.bullets.length > 6) warnings.push(`slide ${n}: ${s.bullets.length} bullets; consider splitting`);
    if (s.layout === "chart" && s.chart) {
      const c = s.chart;
      if (!Array.isArray(c.labels) || !Array.isArray(c.series) || !c.series.length) errors.push(`slide ${n}: chart needs labels[] and series[]`);
      else c.series.forEach(se => { if (!Array.isArray(se.values) || se.values.length !== c.labels.length) errors.push(`slide ${n}: series '${se.name}' length != labels length`); });
    }
    if (s.layout === "table" && Array.isArray(s.rows)) {
      s.rows.forEach((r, ri) => { if (r.length !== (s.columns || []).length) errors.push(`slide ${n}: table row ${ri + 1} has ${r.length} cells, expected ${s.columns.length}`); });
      if (s.rows.length > 8) warnings.push(`slide ${n}: ${s.rows.length} table rows; over 8 is hard to read — split the table`);
    }
  });
  // icons: must exist in a real library (or be a user-supplied .svg); one family per deck
  const packs = new Set();
  for (const { name, slide } of collectIcons(spec)) {
    const c = lib.checkIcon(name, baseDir || ".");
    if (!c.ok) errors.push(`slide ${slide}: ${c.reason}${c.suggestions.length ? ` (did you mean: ${c.suggestions.join(", ")}?)` : ""}. Find icons with: node scripts/find_icons.js "<keywords>" --sheet icons.png`);
    else if (!/\.svg$/i.test(name)) packs.add(name.match(/^[A-Z][a-z]+/)[0]);
  }
  if (packs.size > 1) warnings.push(`icons come from ${packs.size} different libraries (${[...packs].join(", ")}); use one family per deck for a consistent look`);
  return { errors, warnings };
}

// ------------------------------------------------------------------ icons (see icon_lib.js)
function collectIcons(spec) {
  const found = [];
  const walk = (o, slide) => {
    if (!o || typeof o !== "object") return;
    if (typeof o.icon === "string") found.push({ name: o.icon, slide });
    Object.values(o).forEach(v => walk(v, slide));
  };
  spec.slides.forEach((s, i) => walk(s, i + 1));
  return found;
}

// ------------------------------------------------------------------ main build
async function build(specPath, outPath) {
  const spec = JSON.parse(fs.readFileSync(specPath, "utf8"));
  const baseDir = path.dirname(path.resolve(specPath));
  const { errors, warnings } = lint(spec, baseDir);
  warnings.forEach(w => console.warn("WARN  " + w));
  if (errors.length) { errors.forEach(e => console.error("ERROR " + e)); process.exit(1); }

  const meta = spec.meta || {};
  const theme = loadTheme(spec.theme);
  if (spec.fonts) for (const lg of Object.keys(spec.fonts)) theme.fonts[lg] = { ...(theme.fonts[lg] || {}), ...spec.fonts[lg] };  // spec-level font override (see fonts.py pick)
  const C = theme.colors;
  const lang = meta.language || "en";
  const rtl = lang === "ar" || meta.rtl === true;
  const F = (theme.fonts[rtl ? "ar" : "en"]) || theme.fonts.en;
  const fmt = meta.format || "16:9";
  const dims = { "16:9": [10, 5.625, "LAYOUT_16x9"], "4:3": [10, 7.5, "LAYOUT_4x3"], wide: [13.333, 7.5, "LAYOUT_WIDE"] }[fmt];
  if (!dims) throw new Error(`meta.format must be 16:9, 4:3 or wide`);
  const [W, H, LAYOUT] = dims;
  const M = 0.6, TOP = 1.45, BOT = H - 0.8, CH = BOT - TOP;
  const al = rtl ? "right" : "left";
  const fx = (x, w) => (rtl ? W - x - w : x);
  const langTag = rtl ? "ar-SA" : (lang === "en" ? "en-US" : lang);

  const pres = new pptxgen();
  pres.layout = LAYOUT;
  pres.title = meta.title || "Presentation";
  if (meta.author) pres.author = meta.author;
  pres.rtlMode = rtl;
  pres.theme = { headFontFace: F.head, bodyFontFace: F.body };

  // icons: pre-render (async) once per name+colour
  const iconCache = {};
  const iconWarnings = [];
  async function icon(name, hex) {
    const k = name + "|" + hex;
    if (!(k in iconCache)) {
      try { iconCache[k] = await lib.renderIcon(name, hex, baseDir); } catch (e) { iconCache[k] = null; iconWarnings.push(e.message); }
    }
    return iconCache[k];
  }
  for (const { name } of collectIcons(spec)) await icon(name, "FFFFFF");
  iconWarnings.forEach(w => console.warn("WARN  " + w + " (icon skipped)"));

  // ---- masters (layouts) with real title placeholders, so Outline view and accessibility work
  const slideNum = (color) => ({ x: fx(W - M - 0.6, 0.6), y: H - 0.5, w: 0.6, h: 0.3, fontSize: 10, color, fontFace: F.body, align: rtl ? "left" : "right" });
  const footerObjs = (color) => meta.footer ? [{ text: { text: meta.footer, options: { x: fx(M, 5), y: H - 0.5, w: 5, h: 0.3, fontSize: 10, color, fontFace: F.body, align: al, rtlMode: rtl, margin: 0 } } }] : [];
  const titlePh = (o) => ({ placeholder: { options: Object.assign({ name: "title", type: "title", margin: 0, fontFace: F.head, bold: true, align: al, valign: "middle", rtlMode: rtl }, o), text: "" } });
  pres.defineSlideMaster({ title: "M_CONTENT", background: { color: C.light }, slideNumber: slideNum(C.muted), objects: [titlePh({ x: fx(M, W - 2 * M), y: 0.4, w: W - 2 * M, h: 0.8, fontSize: 32, color: C.dark }), ...footerObjs(C.muted)] });
  pres.defineSlideMaster({ title: "M_TITLE", background: { color: C.dark }, objects: [titlePh({ x: fx(M, W * 0.62), y: H * 0.27, w: W * 0.62, h: 1.5, fontSize: 42, color: "FFFFFF", valign: "bottom" })] });
  pres.defineSlideMaster({ title: "M_SECTION", background: { color: C.primary }, objects: [titlePh({ x: fx(M, W * 0.7), y: H * 0.38, w: W * 0.7, h: 1.2, fontSize: 40, color: "FFFFFF", valign: "top" })] });
  pres.defineSlideMaster({ title: "M_CLOSING", background: { color: C.dark }, objects: [titlePh({ x: fx(M, W - 2 * M), y: 0.5, w: W - 2 * M, h: 0.9, fontSize: 36, color: "FFFFFF" })] });
  pres.defineSlideMaster({ title: "M_IMAGE", background: { color: C.dark }, objects: [titlePh({ x: fx(M + 0.3, W - 2 * M - 0.6), y: H - 2.15, w: W - 2 * M - 0.6, h: 0.8, fontSize: 32, color: "FFFFFF" })] });
  pres.defineSlideMaster({ title: "M_QUOTE", background: { color: C.dark }, objects: [] });

  // ---- helpers
  const txt = (S, text, o) => S.addText(Array.isArray(text) ? text.map(r => ({ text: r.text, options: Object.assign({ rtlMode: rtl, lang: langTag }, r.options) })) : text, Object.assign({ isTextBox: true, margin: 0, fontFace: F.body, color: C.text, align: al, valign: "top", rtlMode: rtl, lang: langTag }, o));
  const shape = (S, type, o) => S.addShape(type, o);
  const addTitle = (S, s, name) => txt(S, s.title, { placeholder: "title", objectName: name || "title", fontFace: F.head, lang: langTag, rtlMode: rtl, align: al });
  const source = (S, s, dark) => s.source && txt(S, s.source, { x: fx(M, W - 2 * M - 0.8), y: H - 0.78, w: W - 2 * M - 0.8, h: 0.25, fontSize: 10, color: dark ? "C9D3D4" : C.muted, italic: true, objectName: "source" });
  const notes = (S, s) => s.notes && S.addNotes(s.notes);
  const picOf = async (rel, w, h) => {
    const sharp = need("sharp", "npm install sharp");
    const p = path.resolve(baseDir, rel);
    if (!fs.existsSync(p)) throw new Error(`image not found: ${rel}`);
    const buf = await sharp(p).resize(Math.round(w * 200), Math.round(h * 200), { fit: "cover", position: "attention" }).jpeg({ quality: 88 }).toBuffer();
    return "image/jpeg;base64," + buf.toString("base64");
  };
  // --- text measurement (estimates; the render is the proof). Width factors come from assets/fonts/font_catalog.json.
  const catalog = (() => { try { return JSON.parse(fs.readFileSync(path.join(SKILL_DIR, "assets", "fonts", "font_catalog.json"), "utf8")); } catch (e) { return { fonts: [] }; } })();
  const wf = (face) => (catalog.fonts.find(f => f.family === face) || {}).width_factor || 1.0;
  const fitWarns = [];
  let curSlide = 0;
  const estLines = (text, pt, wIn, face) => {
    const cw = pt / 72 * (rtl ? 0.58 : 0.52) * wf(face || F.body);
    return String(text).split("\n").reduce((n, p) => n + Math.max(1, Math.ceil(p.length * cw / Math.max(wIn - 0.1, 0.3))), 0);
  };
  const estH = (text, pt, wIn, face) => estLines(text, pt, wIn, face) * pt * 1.22 / 72;
  const fitPt = (text, wIn, hIn, pt, minPt, what) => {
    let p = pt;
    while (p > minPt && estH(text, p, wIn) > hIn) p -= 1;
    if (estH(text, p, wIn) > hIn) fitWarns.push(`slide ${curSlide}: ${what} may not fit at ${p}pt; shorten the text`);
    return p;
  };
  const fitOneLine = (text, wIn, pt, minPt) => {
    let p = pt;
    while (p > minPt && String(text).length * p / 72 * 0.62 * wf(F.head) > wIn - 0.1) p -= 2;
    return p;
  };
  // Stack text boxes vertically with exact estimated heights, shrinking to fit and (optionally) centring in availH.
  const stack = (S, parts, x, y, w, availH, center, group) => {
    parts = parts.filter(p => p.text);
    const sizes = parts.map(p => p.pt), GAP = 0.06;
    const total = () => parts.reduce((t, p, i) => t + Math.max(estH(p.text, sizes[i], w, p.font), p.minH || 0), 0) + GAP * (parts.length - 1);
    for (let g = 0; g < 16 && total() > availH; g++) {
      let idx = -1, best = 0;
      parts.forEach((p, i) => { if (sizes[i] > p.min && sizes[i] > best) { best = sizes[i]; idx = i; } });
      if (idx < 0) break;
      sizes[idx] -= 1;
    }
    if (total() > availH) fitWarns.push(`slide ${curSlide}: '${group}' text may not fit its card; shorten it`);
    let cy = center ? y + Math.max(0, (availH - total()) / 2) : y;
    parts.forEach((p, i) => {
      const h = Math.max(estH(p.text, sizes[i], w, p.font), p.minH || 0);
      txt(S, p.text, { x: fx(x, w), y: cy, w, h, fontSize: sizes[i], bold: !!p.bold, color: p.color, objectName: `${group}:${p.role}` });
      cy += h + GAP;
    });
  };
  // Circle + centred icon. x is the LEFT edge in left-to-right coordinates; mirroring for RTL happens here only.
  // The icon PNG is pre-trimmed (icon_lib.js), so its true aspect ratio is used and it is centred exactly.
  const circleIcon = async (S, x, y, d, fillHex, iconName, group, fallbackText) => {
    const cx = fx(x, d);
    shape(S, pres.shapes.OVAL, { x: cx, y, w: d, h: d, fill: { color: fillHex }, objectName: `${group}:circle` });
    const ic = iconName && await icon(iconName, "FFFFFF");
    if (ic) {
      const box = d * 0.54, ar = ic.w / ic.h, iw = ar >= 1 ? box : box * ar, ih = ar >= 1 ? box / ar : box;
      S.addImage({ data: ic.data, x: cx + (d - iw) / 2, y: y + (d - ih) / 2, w: iw, h: ih, objectName: `${group}:icon`, altText: iconName });
    } else if (fallbackText) {
      txt(S, fallbackText, { x: cx, y, w: d, h: d, fontSize: Math.round(d * 33), bold: true, color: "FFFFFF", align: "center", valign: "middle", objectName: `${group}:num` });
    }
  };
  const bulletRuns = (arr, size, color) => arr.map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < arr.length - 1, fontSize: size, color: color || C.text, paraSpaceAfter: 8 } }));

  // ---- layouts
  const L = {};

  L.title = async (S, s) => {
    shape(S, pres.shapes.OVAL, { x: fx(W * 0.62, 4.6), y: -0.9, w: 4.6, h: 4.6, fill: { color: C.primary, transparency: 35 }, objectName: "decor-1" });
    shape(S, pres.shapes.OVAL, { x: fx(W * 0.78, 3.2), y: H * 0.5, w: 3.2, h: 3.2, fill: { color: C.secondary, transparency: 55 }, objectName: "decor-2" });
    shape(S, pres.shapes.OVAL, { x: fx(W * 0.58, 1.1), y: H * 0.62, w: 1.1, h: 1.1, fill: { color: C.accent, transparency: 15 }, objectName: "decor-3" });
    if (s.label) txt(S, s.label.toUpperCase(), { x: fx(M, W * 0.6), y: H * 0.17, w: W * 0.6, h: 0.35, fontSize: 14, bold: true, color: C.accent, charSpacing: rtl ? 0 : 3, objectName: "hero-1" });
    txt(S, s.title, { placeholder: "title", objectName: "hero-2", fontFace: F.head, rtlMode: rtl, align: al });
    if (s.subtitle) txt(S, s.subtitle, { x: fx(M, W * 0.6), y: H * 0.27 + 1.65, w: W * 0.6, h: 0.8, fontSize: 20, color: "D7E3E4", objectName: "hero-3" });
    const line = [s.author, s.date].filter(Boolean).join("   |   ");
    if (line) txt(S, line, { x: fx(M, W * 0.6), y: H - 1.0, w: W * 0.6, h: 0.4, fontSize: 14, color: "D7E3E4", objectName: "hero-4" });
  };

  L.section = async (S, s) => {
    shape(S, pres.shapes.OVAL, { x: fx(W - 3.6, 5), y: H - 3.4, w: 5, h: 5, fill: { color: C.secondary, transparency: 70 }, objectName: "decor-1" });
    shape(S, pres.shapes.OVAL, { x: fx(W - 1.9, 1.4), y: 0.5, w: 1.4, h: 1.4, fill: { color: C.accent, transparency: 25 }, objectName: "decor-2" });
    if (s.number !== undefined) txt(S, String(s.number).padStart(2, "0"), { x: fx(M, 3), y: H * 0.38 - 1.3, w: 3, h: 1.1, fontSize: 66, bold: true, color: C.accent, fontFace: F.head, objectName: "hero-1" });
    txt(S, s.title, { placeholder: "title", objectName: "hero-2", fontFace: F.head, rtlMode: rtl, align: al });
    if (s.subtitle) txt(S, s.subtitle, { x: fx(M, W * 0.6), y: H * 0.38 + 1.3, w: W * 0.6, h: 0.9, fontSize: 18, color: "E6F0F0", objectName: "hero-3" });
  };

  L.icon_rows = async (S, s) => {
    addTitle(S, s);
    const n = s.items.length;
    if (n < 4) {
      const rowH = CH / n, d = 0.66, cardH = rowH - 0.14;
      for (let i = 0; i < n; i++) {
        const it = s.items[i], y = TOP + i * rowH + 0.04, g = `reveal-${i + 1}`;
        shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(M, W - 2 * M), y, w: W - 2 * M, h: cardH, fill: { color: C.soft }, rectRadius: 0.08, objectName: `${g}:card` });
        await circleIcon(S, M + 0.2, y + (cardH - d) / 2, d, C.primary, it.icon, g);
        const tx = M + 0.2 + d + 0.3, tw = W - 2 * M - d - 0.75;
        stack(S, [{ text: it.heading, pt: 18, min: 15, bold: true, color: C.dark, role: "heading" }, { text: it.text, pt: 14, min: 12, color: C.text, role: "text" }], tx, y + 0.08, tw, cardH - 0.16, true, g);
      }
    } else {
      const cols = 2, rows = Math.ceil(n / cols), gap = 0.25, cw = (W - 2 * M - gap) / cols, chh = (CH - (rows - 1) * gap) / rows, d = Math.min(0.56, chh - 0.3);
      for (let i = 0; i < n; i++) {
        const it = s.items[i], c = i % cols, r = Math.floor(i / cols), x = M + c * (cw + gap), y = TOP + r * (chh + gap), g = `reveal-${i + 1}`;
        shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(x, cw), y, w: cw, h: chh, fill: { color: C.soft }, rectRadius: 0.08, objectName: `${g}:card` });
        await circleIcon(S, x + 0.2, y + (chh - d) / 2, d, C.primary, it.icon, g);
        const tx = x + 0.2 + d + 0.2, tw = cw - d - 0.55;
        stack(S, [{ text: it.heading, pt: 16, min: 14, bold: true, color: C.dark, role: "heading" }, { text: it.text, pt: 14, min: 12, color: C.text, role: "text" }], tx, y + 0.08, tw, chh - 0.16, true, g);
      }
    }
    notes(S, s);
  };

  L.bullets = async (S, s) => {
    addTitle(S, s);
    const pw = 3.0, tw = W - 2 * M - pw - 0.5, pt = fitPt(s.bullets.join("\n"), tw - 0.3, CH - 0.1, 18, 14, "bullets");
    txt(S, bulletRuns(s.bullets, pt), { x: fx(M, tw), y: TOP + 0.1, w: tw, h: CH - 0.1, objectName: "reveal-1:text", valign: "top" });
    shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(W - M - pw, pw), y: TOP, w: pw, h: CH, fill: { color: C.soft }, rectRadius: 0.12, objectName: "reveal-2:panel" });
    const d = Math.min(1.6, CH - 0.6);
    await circleIcon(S, W - M - pw / 2 - d / 2, TOP + (CH - d) / 2, d, C.primary, s.icon, "reveal-2");
    source(S, s); notes(S, s);
  };

  L.text_image = async (S, s) => {
    addTitle(S, s);
    const iw = W * 0.4, tw = W - 2 * M - iw - 0.5;
    const list = s.bullets || [s.text], pt = fitPt(list.join("\n"), tw - (s.bullets ? 0.3 : 0), CH - 0.1, 16, 12, "text");
    txt(S, s.bullets ? bulletRuns(s.bullets, pt) : s.text, { x: fx(M, tw), y: TOP + 0.1, w: tw, h: CH - 0.1, fontSize: pt, objectName: "reveal-1:text" });
    S.addImage({ data: await picOf(s.image, iw, CH), x: fx(W - M - iw, iw), y: TOP, w: iw, h: CH, objectName: "reveal-2:image", altText: s.alt || s.title });
    if (s.caption) txt(S, s.caption, { x: fx(W - M - iw, iw), y: TOP + CH + 0.05, w: iw, h: 0.25, fontSize: 10, color: C.muted, italic: true, objectName: "caption" });
    source(S, s); notes(S, s);
  };

  L.comparison = async (S, s) => {
    addTitle(S, s);
    const gap = 0.5, cw = (W - 2 * M - gap) / 2, hasV = !!s.verdict, chh = CH - (hasV ? 0.6 : 0), d = 0.55;
    const sides = [["left", C.primary], ["right", C.secondary]];
    for (let i = 0; i < 2; i++) {
      const side = s[sides[i][0]], x = M + i * (cw + gap), g = `reveal-${i + 1}`;
      shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(x, cw), y: TOP, w: cw, h: chh, fill: { color: C.soft }, rectRadius: 0.1, objectName: `${g}:card` });
      await circleIcon(S, x + 0.25, TOP + 0.22, d, sides[i][1], side.icon, g);
      const hw = cw - d - 0.75, hpt = fitPt(side.heading, hw, 0.55, 20, 14, "comparison heading");
      txt(S, side.heading, { x: fx(x + 0.25 + d + 0.2, hw), y: TOP + 0.22, w: hw, h: d, fontSize: hpt, bold: true, color: C.dark, valign: "middle", objectName: `${g}:heading` });
      const pw = cw - 0.9, ph = chh - 1.1, ppt = fitPt(side.points.join("\n"), pw, ph, 14, 12, "comparison points");
      txt(S, bulletRuns(side.points, ppt), { x: fx(x + 0.3, cw - 0.6), y: TOP + 1.0, w: cw - 0.6, h: ph, objectName: `${g}:text` });
    }
    shape(S, pres.shapes.OVAL, { x: W / 2 - 0.3, y: TOP + chh / 2 - 0.3, w: 0.6, h: 0.6, fill: { color: C.accent }, objectName: "reveal-3:badge" });
    txt(S, rtl ? "ضد" : "vs", { x: W / 2 - 0.3, y: TOP + chh / 2 - 0.3, w: 0.6, h: 0.6, fontSize: 14, bold: true, color: C.dark, align: "center", valign: "middle", objectName: "reveal-3:label" });
    if (hasV) txt(S, s.verdict, { x: fx(M, W - 2 * M), y: TOP + chh + 0.12, w: W - 2 * M, h: 0.4, fontSize: 16, italic: true, color: C.dark, align: "center", objectName: "reveal-4:text" });
    source(S, s); notes(S, s);
  };

  L.timeline = async (S, s) => {
    addTitle(S, s);
    const n = s.events.length, step = (W - 2 * M) / n, ly = TOP + CH / 2;
    shape(S, pres.shapes.LINE, { x: fx(M, W - 2 * M), y: ly, w: W - 2 * M, h: 0, line: { color: C.secondary, width: 3 }, objectName: "reveal-1:line" });
    for (let i = 0; i < n; i++) {
      const ev = s.events[i], cx = M + step * (i + 0.5), g = `reveal-${i + 1}`, up = i % 2 === 0;
      const lw = Math.min(step * 2 - 0.2, 3.3), lx = Math.max(M, Math.min(W - M - lw, cx - lw / 2));
      shape(S, pres.shapes.OVAL, { x: fx(cx - 0.16, 0.32), y: ly - 0.16, w: 0.32, h: 0.32, fill: { color: i === n - 1 ? C.accent : C.primary }, line: { color: "FFFFFF", width: 2 }, objectName: `${g}:node` });
      const blockH = CH / 2 - 0.35, y = up ? TOP : ly + 0.3;
      txt(S, [
        { text: ev.date, options: { fontSize: 18, bold: true, color: C.primary, breakLine: true } },
        { text: ev.heading, options: { fontSize: 14, bold: true, color: C.dark, breakLine: !!ev.text } },
        ...(ev.text ? [{ text: ev.text, options: { fontSize: 12, color: C.text } }] : []),
      ], { x: fx(lx, lw), y, w: lw, h: blockH, align: "center", valign: up ? "bottom" : "top", objectName: `${g}:text` });
    }
    source(S, s); notes(S, s);
  };

  L.process = async (S, s) => {
    addTitle(S, s);
    const n = s.steps.length, gap = 0.5, bw = (W - 2 * M - gap * (n - 1)) / n, bh = CH - 0.3, y = TOP + 0.1, d = 0.6;
    const headH = Math.max(...s.steps.map(t => estH(t.heading, 16, bw - 0.4)));  // same heading height in every card keeps bodies aligned
    for (let i = 0; i < n; i++) {
      const st = s.steps[i], x = M + i * (bw + gap), g = `reveal-${i + 1}`;
      shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(x, bw), y, w: bw, h: bh, fill: { color: C.soft }, rectRadius: 0.1, objectName: `${g}:card` });
      await circleIcon(S, x + 0.2, y + 0.2, d, C.primary, st.icon, g, String(i + 1));
      stack(S, [{ text: st.heading, pt: 16, min: 14, bold: true, color: C.dark, role: "heading", minH: headH }, { text: st.text, pt: 14, min: 12, color: C.text, role: "text" }], x + 0.2, y + 0.2 + d + 0.2, bw - 0.4, bh - d - 0.55, false, g);
      if (i < n - 1) shape(S, rtl ? pres.shapes.LEFT_ARROW : pres.shapes.RIGHT_ARROW, { x: fx(x + bw + 0.08, gap - 0.16), y: y + bh / 2 - 0.14, w: gap - 0.16, h: 0.28, fill: { color: C.accent }, objectName: `${g}:arrow` });
    }
    source(S, s); notes(S, s);
  };

  L.stats = async (S, s) => {
    addTitle(S, s);
    const n = s.stats.length, gap = 0.3, cw = (W - 2 * M - gap * (n - 1)) / n, vsize = n >= 4 ? 36 : 48;
    const hasNote = !!s.note, chh = CH - (hasNote ? 0.7 : 0.2);
    for (let i = 0; i < n; i++) {
      const st = s.stats[i], x = M + i * (cw + gap), g = `reveal-${i + 1}`;
      shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(x, cw), y: TOP + 0.1, w: cw, h: chh, fill: { color: C.soft }, rectRadius: 0.1, objectName: `${g}:card` });
      txt(S, st.value, { x: fx(x + 0.15, cw - 0.3), y: TOP + 0.35, w: cw - 0.3, h: 0.95, fontSize: fitOneLine(st.value, cw - 0.3, vsize, 24), bold: true, color: C.primary, fontFace: F.head, align: "center", valign: "middle", objectName: `${g}:stat` });
      txt(S, st.label, { x: fx(x + 0.2, cw - 0.4), y: TOP + 1.35, w: cw - 0.4, h: Math.max(chh - 1.95, 0.6), fontSize: fitPt(st.label, cw - 0.4, Math.max(chh - 1.95, 0.6), 14, 11, "stat label"), bold: true, color: C.dark, align: "center", objectName: `${g}:label` });
      if (st.source) txt(S, st.source, { x: fx(x + 0.2, cw - 0.4), y: TOP + 0.1 + chh - 0.45, w: cw - 0.4, h: 0.3, fontSize: 10, color: C.dark, italic: true, align: "center", objectName: `${g}:src` });
    }
    if (hasNote) txt(S, s.note, { x: fx(M, W - 2 * M), y: TOP + chh + 0.2, w: W - 2 * M, h: 0.4, fontSize: 14, italic: true, color: C.dark, objectName: "reveal-9:note" });
    source(S, s); notes(S, s);
  };

  L.chart = async (S, s) => {
    addTitle(S, s);
    const c = s.chart, type = c.type || "bar", hasText = !!(s.bullets && s.bullets.length);
    const cw = hasText ? (W - 2 * M) * 0.6 : W - 2 * M, tw = W - 2 * M - cw - 0.4;
    const data = c.series.map(se => ({ name: se.name, labels: c.labels, values: se.values }));
    const multi = c.series.length > 1, pie = type === "pie" || type === "doughnut";
    const T = { bar: pres.charts.BAR, barh: pres.charts.BAR, line: pres.charts.LINE, area: pres.charts.AREA, pie: pres.charts.PIE, doughnut: pres.charts.DOUGHNUT }[type];
    if (!T) throw new Error(`chart.type '${type}' unsupported (bar, barh, line, area, pie, doughnut)`);
    const colors = pie ? C.chart.slice(0, c.labels.length) : C.chart.slice(0, c.series.length);
    const opts = {
      x: fx(M, cw), y: TOP, w: cw, h: CH - 0.1, objectName: "reveal-1:chart", chartColors: colors,
      showTitle: !!c.title, title: c.title, titleFontFace: F.body, titleFontSize: 14, titleColor: C.dark,
      showLegend: multi || pie, legendPos: "b", legendFontFace: F.body, legendFontSize: 12, legendColor: C.text,
      showValue: c.showValues !== false, dataLabelFontFace: F.body, dataLabelFontSize: 12, dataLabelColor: pie ? "FFFFFF" : C.text,
      catAxisLabelFontFace: F.body, catAxisLabelFontSize: 12, catAxisLabelColor: C.text,
      valAxisLabelFontFace: F.body, valAxisLabelFontSize: 12, valAxisLabelColor: C.muted,
      valGridLine: { color: "E3E8EA", size: 0.5 }, catGridLine: { style: "none" },
      valAxisTitle: c.unit, showValAxisTitle: !!c.unit && !pie, valAxisTitleFontFace: F.body, valAxisTitleFontSize: 12, valAxisTitleColor: C.muted,
    };
    opts.dataLabelFormatCode = c.format || "General"; opts.valAxisLabelFormatCode = c.format || "General";
    if (type === "barh") opts.catAxisOrientation = "maxMin";
    if (type === "bar" || type === "barh") { opts.barDir = type === "barh" ? "bar" : "col"; opts.barGapWidthPct = 60; opts.dataLabelPosition = "outEnd"; }
    if (type === "line") { opts.lineSize = 3; opts.lineDataSymbolSize = 8; opts.dataLabelPosition = "t"; }
    if (type === "doughnut") opts.holeSize = 55;
    if (pie) { opts.dataLabelPosition = type === "pie" ? "inEnd" : undefined; opts.showPercent = c.showPercent !== false; opts.showValue = false; }
    S.addChart(T, data, opts);
    if (hasText) txt(S, bulletRuns(s.bullets, 14), { x: fx(M + cw + 0.4, tw), y: TOP + 0.2, w: tw, h: CH - 0.3, objectName: "reveal-2:text" });
    source(S, s); notes(S, s);
  };

  L.table = async (S, s) => {
    addTitle(S, s);
    const cols = rtl ? [...s.columns].reverse() : s.columns, rows = s.rows.map(r => (rtl ? [...r].reverse() : r));
    const cell = (t, o) => ({ text: String(t), options: Object.assign({ fontFace: F.body, fontSize: 12, color: C.text, align: al, valign: "middle", rtlMode: rtl, margin: [0.05, 0.1, 0.05, 0.1] }, o) });
    const head = cols.map(t => cell(t, { bold: true, color: "FFFFFF", fill: { color: C.primary } }));
    const body = rows.map((r, ri) => r.map(t => cell(t, { fill: { color: ri % 2 ? "FFFFFF" : C.soft }, border: { type: "solid", pt: 0.5, color: "D9E2E4" } })));
    const rowH = Math.min(0.45, (CH - 0.2) / (rows.length + 1));
    S.addTable([head, ...body], { x: fx(M, W - 2 * M), y: TOP + 0.05, w: W - 2 * M, colW: s.colW ? (rtl ? [...s.colW].reverse() : s.colW) : undefined, rowH, objectName: "reveal-1:table", autoPage: false });
    source(S, s); notes(S, s);
  };

  L.image_full = async (S, s) => {
    S.addImage({ data: await picOf(s.image, W, H), x: 0, y: 0, w: W, h: H, objectName: "bg-image", altText: s.alt || s.title || "Full-slide image" });
    shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(M, W - 2 * M), y: H - 2.45, w: W - 2 * M, h: 1.85, fill: { color: C.dark, transparency: 22 }, rectRadius: 0.1, objectName: "reveal-1:panel" });
    if (s.title) txt(S, s.title, { placeholder: "title", objectName: "reveal-1:title", fontFace: F.head, rtlMode: rtl, align: al });
    if (s.caption) txt(S, s.caption, { x: fx(M + 0.3, W - 2 * M - 0.6), y: H - 1.3, w: W - 2 * M - 0.6, h: 0.5, fontSize: 16, color: "E6F0F0", objectName: "reveal-1:caption" });
    notes(S, s);
  };

  L.quote = async (S, s) => {
    txt(S, rtl ? "”" : "“", { x: fx(M, 1.6), y: 0.35, w: 1.6, h: 1.6, fontSize: 120, bold: true, color: C.accent, fontFace: F.head, objectName: "hero-1" });
    txt(S, s.quote, { x: fx(M + 0.2, W - 2 * M - 0.4), y: 1.7, w: W - 2 * M - 0.4, h: H - 3.6, fontSize: 28, italic: true, color: "FFFFFF", fontFace: F.head, valign: "middle", objectName: "hero-2" });
    if (s.author) txt(S, s.author, { x: fx(M + 0.2, W - 2 * M - 0.4), y: H - 1.5, w: W - 2 * M - 0.4, h: 0.4, fontSize: 16, color: C.secondary, bold: true, objectName: "hero-3" });
    notes(S, s);
  };

  L.conclusion = async (S, s) => {
    shape(S, pres.shapes.OVAL, { x: fx(W - 2.6, 4), y: H - 2.6, w: 4, h: 4, fill: { color: C.primary, transparency: 45 }, objectName: "decor-1" });
    txt(S, s.title, { placeholder: "title", objectName: "title", fontFace: F.head, rtlMode: rtl, align: al });
    const n = s.points.length, rowH = Math.min(0.78, (CH - (s.cta ? 0.9 : 0.1)) / n);
    for (let i = 0; i < n; i++) {
      const y = TOP + 0.05 + i * rowH, g = `reveal-${i + 1}`;
      shape(S, pres.shapes.OVAL, { x: fx(M, 0.5), y: y + 0.04, w: 0.5, h: 0.5, fill: { color: C.accent }, objectName: `${g}:circle` });
      txt(S, String(i + 1), { x: fx(M, 0.5), y: y + 0.04, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: C.dark, align: "center", valign: "middle", objectName: `${g}:num` });
      txt(S, s.points[i], { x: fx(M + 0.75, W - 2 * M - 2.2), y: y, w: W - 2 * M - 2.2, h: rowH - 0.1, fontSize: 18, color: "FFFFFF", valign: "middle", objectName: `${g}:text` });
    }
    if (s.cta) {
      const cw = Math.min(W - 2 * M, 5.2);
      shape(S, pres.shapes.ROUNDED_RECTANGLE, { x: fx(M, cw), y: BOT - 0.62, w: cw, h: 0.6, fill: { color: C.accent }, rectRadius: 0.3, objectName: `reveal-${n + 1}:cta` });
      txt(S, s.cta, { x: fx(M + 0.2, cw - 0.4), y: BOT - 0.62, w: cw - 0.4, h: 0.6, fontSize: 16, bold: true, color: C.dark, align: "center", valign: "middle", objectName: `reveal-${n + 1}:ctatext` });
    }
    notes(S, s);
  };

  L.references = async (S, s) => {
    addTitle(S, s || { title: rtl ? "المراجع" : "References" });
    const refs = s.references, two = refs.length > 6, per = two ? Math.ceil(refs.length / 2) : refs.length, gap = 0.4;
    const cw = two ? (W - 2 * M - gap) / 2 : W - 2 * M;
    for (let col = 0; col < (two ? 2 : 1); col++) {
      const part = refs.slice(col * per, (col + 1) * per);
      const runs = [];
      part.forEach((r, i) => {
        const idx = col * per + i + 1, last = i === part.length - 1;
        const label = typeof r === "string" ? r : r.text;
        runs.push({ text: `[${idx}] ${label}`, options: { fontSize: 14, color: C.text, breakLine: !(typeof r === "object" && r.url) && !last, paraSpaceAfter: 6 } });
        if (typeof r === "object" && r.url) runs.push({ text: "  " + r.url, options: { fontSize: 14, color: C.primary, hyperlink: { url: r.url }, breakLine: !last } });
      });
      txt(S, runs, { x: fx(M + col * (cw + gap), cw), y: TOP, w: cw, h: CH, objectName: `reveal-${col + 1}:text` });
    }
    notes(S, s);
  };

  // ---- build slides
  const masterFor = { title: "M_TITLE", section: "M_SECTION", image_full: "M_IMAGE", quote: "M_QUOTE", conclusion: "M_CLOSING" };
  for (let i = 0; i < spec.slides.length; i++) {
    const s = spec.slides[i];
    if (s.layout === "references" && !s.title) s.title = rtl ? "المراجع" : "References";
    curSlide = i + 1;
    const S = pres.addSlide({ masterName: masterFor[s.layout] || "M_CONTENT" });
    await L[s.layout](S, s);
  }
  fitWarns.forEach(w => console.warn("WARN  " + w));
  await pres.writeFile({ fileName: outPath });
  console.log(`wrote ${outPath} (${spec.slides.length} slides, ${fmt}, ${rtl ? "RTL/Arabic" : lang}, theme '${theme.name}')`);
}

const args = process.argv.slice(2);
if (args.length < 2 || args.includes("-h") || args.includes("--help")) {
  console.log("usage: node create_presentation.js spec.json out.pptx   |   node create_presentation.js spec.json --lint");
  process.exit(args.length ? 0 : 1);
}
if (args[1] === "--lint" || args.includes("--lint")) {
  const r = lint(JSON.parse(fs.readFileSync(args[0], "utf8")), path.dirname(path.resolve(args[0])));
  r.warnings.forEach(w => console.log("WARN  " + w)); r.errors.forEach(e => console.log("ERROR " + e));
  console.log(r.errors.length ? "lint failed" : "lint ok"); process.exit(r.errors.length ? 1 : 0);
}
build(args[0], args[1]).catch(e => { console.error("ERROR " + (e && e.stack || e)); process.exit(1); });
