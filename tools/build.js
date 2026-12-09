// Null Route — 100 Days of Cybersecurity 2027 deck generator
// Usage: node tools/build.js content.json outdir [dayFrom] [dayTo]
// content.json is produced from content/*.yaml by tools/yaml2json.py
const pptxgen = require("pptxgenjs");
const fs = require("fs");
const path = require("path");

const W = 13.333, H = 7.5, MX = 0.6, CW = W - 2 * MX;
const C = {
  bg: "0A0E13", bg2: "111821", panel: "141D27", term: "0D1117", line: "263445",
  ink: "E6EDF3", muted: "AFBDCA", dim: "8496A8", acc: "3DDC97", amb: "F5A524",
  red: "FF7B72", blue: "6CB6FF", deep: "05080B", accInk: "062417",
};
const HEAD = "Arial", BODY = "Calibri", MONO = "Consolas";
const TAG = "#100DaysOfCyber2027";

const PHASES = [
  [1, 15, "Phase 1 — Foundations"],
  [16, 27, "Phase 2 — Networking"],
  [28, 40, "Phase 3 — Security Core"],
  [41, 50, "Phase 4 — Attacks & Web Security"],
  [51, 59, "Phase 5 — Offensive Security"],
  [60, 74, "Phase 6 — Blue Team, SOC & Forensics"],
  [75, 85, "Phase 7 — Cloud & DevSecOps"],
  [86, 96, "Phase 8 — Code, AI & Specialist Security"],
  [97, 100, "Phase 9 — Career & Capstone"],
];
const phaseOf = (d) => PHASES.find(([a, b]) => d >= a && d <= b)[2];
const pad = (n) => String(n).padStart(2, "0");
const pad3 = (n) => String(n).padStart(3, "0");

// ---------- text fitting ----------
function linesFor(text, wIn, size, cw = 0.5) {
  const cpl = Math.max(8, Math.floor((wIn * 72) / (size * cw)));
  return String(text).split("\n").reduce((s, ln) => s + Math.max(1, Math.ceil(ln.length / cpl)), 0);
}
function fit(texts, wIn, hIn, sizes, opt = {}) {
  const lh = opt.lh || 1.22, gap = opt.gap || 0, cw = opt.cw || 0.5;
  for (const s of sizes) {
    let h = 0;
    texts.forEach((t, i) => { h += (linesFor(t, wIn, s, cw) * s * lh) / 72; if (i) h += gap / 72; });
    if (h <= hIn) return s;
  }
  return sizes[sizes.length - 1];
}
const wordCap = (texts, wIn, size, cw = 0.62) => {
  const longest = Math.max(...texts.map((t) => Math.max(...String(t).split(/\s+/).map((w) => w.length))));
  let sz = size;
  while (sz > 12 && (longest * sz * cw) / 72 > wIn) sz -= 1;
  return sz;
};
const split2 = (s, sep = " | ") => {
  const i = String(s).indexOf(sep);
  return i < 0 ? [String(s), ""] : [s.slice(0, i).trim(), s.slice(i + sep.length).trim()];
};

// ---------- shared chrome ----------
let anim = 0; // animation step counter per slide
const nm = (step, label) => `a${step}_${label}`;

function rings(slide, cx, cy, radii, trans, width = 1.5) {
  radii.forEach((r, i) => slide.addShape("ellipse", {
    x: cx - r, y: cy - r, w: 2 * r, h: 2 * r,
    fill: { type: "none" }, line: { color: C.acc, width, transparency: trans[i] },
    objectName: `ring${i}`,
  }));
}
function chrome(slide, day, eyebrow, title, opts = {}) {
  slide.background = { color: opts.bg || C.bg };
  const ink = opts.ink || C.ink;
  slide.addText(eyebrow.toUpperCase(), {
    x: MX, y: 0.42, w: CW - 1, h: 0.32, fontFace: MONO, fontSize: 12, bold: true,
    color: opts.eyebrow || C.acc, charSpacing: 2, margin: 0, isTextBox: true, objectName: "eyebrow",
  });
  const ts = title.length > 58 ? 26 : title.length > 46 ? 30 : 34;
  slide.addText(title, {
    x: MX, y: 0.78, w: CW - 0.9, h: 0.95, fontFace: HEAD, fontSize: ts, bold: true,
    color: ink, valign: "top", margin: 0, isTextBox: true, objectName: "title",
  });
  rings(slide, W - MX - 0.3, 0.62, [0.3, 0.2, 0.1], opts.ringTrans || [75, 50, 10], 1.25);
  slide.addText("NULL ROUTE · 100 DAYS OF CYBERSECURITY 2027", {
    x: MX, y: 7.02, w: 7, h: 0.28, fontFace: MONO, fontSize: 10, color: opts.foot || C.dim,
    margin: 0, isTextBox: true, objectName: "footL",
  });
  slide.addText(`DAY ${pad3(day.day)} / 100`, {
    x: W - MX - 4, y: 7.02, w: 4, h: 0.28, fontFace: MONO, fontSize: 10, color: opts.foot || C.dim,
    align: "right", margin: 0, isTextBox: true, objectName: "footR",
  });
}
function card(slide, x, y, w, h, step, label, opts = {}) {
  slide.addShape("roundRect", {
    x, y, w, h, rectRadius: 0.12, fill: { color: opts.fill || C.panel },
    line: { color: opts.line || C.line, width: 1 }, objectName: nm(step, label + "bg"),
  });
}
function bulletRuns(items, size, color, gap) {
  return items.map((t, i) => ({
    text: t,
    options: { bullet: { code: "25B8", indent: 18 }, color, fontSize: size,
      paraSpaceAfter: gap, breakLine: i < items.length - 1 },
  }));
}

// ---------- slide builders ----------
function titleSlide(pres, d) {
  const s = pres.addSlide();
  s.background = { color: C.deep };
  const cx = 10.15, cy = 3.75;
  rings(s, cx, cy, [3.05, 2.45, 1.85, 1.3], [88, 75, 55, 25], 2);
  s.addShape("line", { x: 6.95, y: 5.95, w: cx - 0.95 - 6.95, h: 0, line: { color: C.acc, width: 3 }, objectName: "a1_route" });
  s.addShape("line", { x: cx - 0.95, y: 5.95, w: 0.55, h: -(5.95 - cy - 0.62), line: { color: C.acc, width: 3 }, objectName: "a1_route2" });
  s.addShape("ellipse", { x: 6.85, y: 5.85, w: 0.2, h: 0.2, fill: { color: C.acc }, line: { color: C.acc }, objectName: "a1_dot" });
  s.addShape("ellipse", { x: cx - 0.95, y: cy - 0.95, w: 1.9, h: 1.9, fill: { color: C.deep }, line: { color: C.acc, width: 3 }, objectName: "core" });
  s.addText(pad(d.day % 100 === 0 ? 100 : d.day), {
    x: cx - 0.95, y: cy - 0.5, w: 1.9, h: 0.75, fontFace: MONO, fontSize: d.day >= 100 ? 34 : 44, bold: true,
    color: C.acc, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "daynum",
  });
  s.addText("DAY", { x: cx - 0.95, y: cy + 0.22, w: 1.9, h: 0.3, fontFace: MONO, fontSize: 11, color: C.dim, align: "center", margin: 0, isTextBox: true, objectName: "daylbl" });
  s.addText(`DAY ${pad3(d.day)} / 100  ·  ${phaseOf(d.day).toUpperCase()}`, {
    x: 0.7, y: 1.35, w: 6.6, h: 0.35, fontFace: MONO, fontSize: 13, bold: true, color: C.acc, charSpacing: 1, margin: 0, isTextBox: true, objectName: "eyebrow",
  });
  const ts = fit([d.title], 6.3, 2.45, [44, 40, 36, 32, 28], { lh: 1.12, cw: 0.62 });
  s.addText(d.title, { x: 0.7, y: 1.85, w: 6.3, h: 2.55, fontFace: HEAD, fontSize: ts, bold: true, color: C.ink, valign: "top", margin: 0, isTextBox: true, objectName: "title" });
  const hs = fit([d.hook], 6.1, 1.1, [20, 18, 16]);
  s.addText(d.hook, { x: 0.7, y: 4.5, w: 6.1, h: 1.1, fontFace: BODY, fontSize: hs, color: C.muted, valign: "top", margin: 0, isTextBox: true, objectName: "a1_hook" });
  s.addText(`NULL ROUTE  ·  ${TAG}`, { x: 0.7, y: 6.75, w: 6, h: 0.3, fontFace: MONO, fontSize: 11, color: C.dim, margin: 0, isTextBox: true, objectName: "foot" });
}

function goalsSlide(pres, d) {
  const s = pres.addSlide();
  chrome(s, d, "Today’s mission", "By the end of today you will be able to");
  const pills = [["LEVEL", d.level || "Beginner"], ["TIME", d.time || "60–90 min"], ["LAB", d.lab || "Home lab VM"]];
  let px = MX;
  pills.forEach(([k, v], i) => {
    const w = Math.min(7.4, 0.75 + (k.length + v.length) * 0.105, MX + CW - 0.8 - px);
    const pfs = Math.max(9, Math.min(12, Math.floor(((w - 0.3) * 72) / ((k.length + v.length + 2) * 0.62))));
    s.addShape("roundRect", { x: px, y: 1.78, w, h: 0.42, rectRadius: 0.21, fill: { color: C.bg2 }, line: { color: C.line, width: 1 }, objectName: `pill${i}` });
    s.addText([{ text: k + "  ", options: { color: C.acc, bold: true } }, { text: v, options: { color: C.ink } }], {
      x: px + 0.18, y: 1.78, w: w - 0.3, h: 0.42, fontFace: MONO, fontSize: pfs, valign: "middle", margin: 0, isTextBox: true, objectName: `pillt${i}`,
    });
    px += w + 0.2;
  });
  const g = d.goals.slice(0, 6);
  const top = 2.5, avail = 6.8 - top, rowH = Math.min(0.85, avail / g.length);
  const fs = fit(g.map(String), 10.9, rowH * 0.95 * g.length, [20, 18, 17, 16], { lh: 1.2 });
  g.forEach((t, i) => {
    const y = top + i * rowH, st = i + 1;
    s.addShape("ellipse", { x: MX, y: y + (rowH - 0.5) / 2, w: 0.5, h: 0.5, fill: { color: C.bg2 }, line: { color: C.acc, width: 1.5 }, objectName: nm(st, "n") });
    s.addText(pad(i + 1), { x: MX, y: y + (rowH - 0.5) / 2, w: 0.5, h: 0.5, fontFace: MONO, fontSize: 13, bold: true, color: C.acc, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: nm(st, "nt") });
    s.addText(t, { x: MX + 0.75, y, w: 11.2, h: rowH, fontFace: BODY, fontSize: fs, color: C.ink, valign: "middle", margin: 0, isTextBox: true, objectName: nm(st, "g") });
  });
}

function whySlide(pres, d) {
  const s = pres.addSlide();
  s.background = { color: C.bg2 };
  chrome(s, d, "Why it matters in 2027", d.whyTitle || "Why this skill pays off");
  s.background = { color: C.bg2 };
  const items = d.why.slice(0, 3).map((x) => split2(x));
  const n = items.length, gap = 0.3, w = (CW - gap * (n - 1)) / n, y = 2.0, h = 4.75;
  const hs = fit(items.map((x) => x[0]), w - 0.6, 1.2, [24, 22, 20], { lh: 1.15, cw: 0.55 });
  const ps = fit(items.map((x) => x[1]).sort((a, b) => b.length - a.length).slice(0, 1), w - 0.6, h - 2.6, [20, 19, 18, 17, 16, 15]);
  const whyHL = Math.max(...items.map((x) => linesFor(x[0], w - 0.6, hs, 0.55)));
  const whyPY = y + 0.9 + (whyHL * hs * 1.18) / 72 + 0.25;
  items.forEach(([hd, p], i) => {
    const x = MX + i * (w + gap), st = i + 1;
    card(s, x, y, w, h, st, "c" + i, { fill: C.bg });
    s.addText(pad(i + 1), { x: x + 0.3, y: y + 0.3, w: 1.2, h: 0.5, fontFace: MONO, fontSize: 22, bold: true, color: C.acc, margin: 0, isTextBox: true, objectName: nm(st, "n" + i) });
    s.addText(hd, { x: x + 0.3, y: y + 0.9, w: w - 0.6, h: 1.25, fontFace: HEAD, fontSize: hs, bold: true, color: C.ink, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "h" + i) });
    s.addText(p, { x: x + 0.3, y: whyPY, w: w - 0.6, h: y + h - whyPY - 0.25, fontFace: BODY, fontSize: ps, color: C.muted, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "p" + i) });
  });
}

function pointsSlide(pres, d, c, alt) {
  const s = pres.addSlide();
  chrome(s, d, c.eyebrow || "Concept", c.title, alt ? { bg: C.bg2 } : {});
  if (alt) s.background = { color: C.bg2 };
  const pts = c.points;
  const hasKey = !!c.key;
  const bw = hasKey ? 7.55 : CW, top = 1.95, bh = 4.85;
  const fs = fit(pts, bw - 0.35, bh, [20, 19, 18, 17, 16, 15, 14], { lh: 1.22, gap: 10 });
  s.addText(bulletRuns(pts, fs, C.ink, Math.round(fs * 0.55)), {
    x: MX, y: top, w: bw, h: bh, fontFace: BODY, valign: "top", margin: 0, isTextBox: true, objectName: nm(1, "pts"),
  });
  if (hasKey) {
    const kx = MX + bw + 0.4, kw = CW - bw - 0.4;
    card(s, kx, top, kw, bh, 2, "key", { fill: alt ? C.bg : C.bg2, line: C.acc });
    s.addText("KEY IDEA", { x: kx + 0.35, y: top + 0.35, w: kw - 0.7, h: 0.35, fontFace: MONO, fontSize: 12, bold: true, color: C.acc, charSpacing: 2, margin: 0, isTextBox: true, objectName: nm(2, "kl") });
    const ks = fit([c.key], kw - 0.7, bh - 1.2, [24, 22, 20, 18, 17, 16], { lh: 1.25 });
    s.addText(c.key, { x: kx + 0.35, y: top + 0.9, w: kw - 0.7, h: bh - 1.2, fontFace: BODY, fontSize: ks, color: C.ink, valign: "top", margin: 0, isTextBox: true, objectName: nm(2, "kt") });
  }
}

function cardsSlide(pres, d, c, alt) {
  const s = pres.addSlide();
  chrome(s, d, c.eyebrow || "Concept", c.title, alt ? { bg: C.bg2 } : {});
  if (alt) s.background = { color: C.bg2 };
  const items = c.cards.map((x) => split2(x)).slice(0, 6);
  const n = items.length;
  const cols = n <= 3 ? n : n === 4 ? 2 : 3, rows = Math.ceil(n / cols);
  const gap = 0.3, top = 1.95, totalH = 4.85;
  const w = (CW - gap * (cols - 1)) / cols, h = (totalH - gap * (rows - 1)) / rows;
  const hs = fit(items.map((x) => x[0]).sort((a, b) => b.length - a.length).slice(0, 1), w - 0.6, 0.75, [22, 20, 18, 17], { lh: 1.12, cw: 0.55 });
  const hLines = Math.max(...items.map((x) => linesFor(x[0], w - 0.6, hs, 0.55)));
  const hh = (hLines * hs * 1.15) / 72 + 0.08;
  const pAvail = h - 0.5 - hh;
  const ps = fit(items.map((x) => x[1]).sort((a, b) => b.length - a.length).slice(0, 1), w - 0.6, pAvail, n <= 3 ? [24, 22, 20, 19, 18, 17, 16] : [20, 19, 18, 17, 16, 15, 14], { lh: 1.22 });
  const pl = Math.max(...items.map((x) => linesFor(x[1], w - 0.6, ps)));
  const need = 0.28 + hh + 0.05 + (pl * ps * 1.25) / 72 + 0.4;
  const ch = Math.min(h, Math.max(rows === 1 ? 2.6 : 1.9, need));
  items.forEach(([hd, p], i) => {
    const r = Math.floor(i / cols), col = i % cols, st = i + 1;
    const x = MX + col * (w + gap), y = top + r * (ch + gap);
    const h = ch;
    card(s, x, y, w, h, st, "c" + i, { fill: alt ? C.bg : C.panel });
    s.addText(hd, { x: x + 0.3, y: y + 0.28, w: w - 0.6, h: hh, fontFace: HEAD, fontSize: hs, bold: true, color: i === 0 && c.highlightFirst ? C.acc : C.ink, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "h" + i) });
    s.addText(p, { x: x + 0.3, y: y + 0.28 + hh + 0.05, w: w - 0.6, h: pAvail, fontFace: BODY, fontSize: ps, color: C.muted, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "p" + i) });
  });
}

function compareSlide(pres, d, c, alt, colors) {
  const s = pres.addSlide();
  chrome(s, d, c.eyebrow || "Compare", c.title, alt ? { bg: C.bg2 } : {});
  if (alt) s.background = { color: C.bg2 };
  const cols = [[c.labels[0], c.left], [c.labels[1], c.right]];
  const cl = colors || [C.acc, C.amb];
  const gap = 0.4, w = (CW - gap) / 2, top = 1.95, h = 4.85;
  const all = cols.map((x) => x[1]);
  const longest = all.reduce((a, b) => (b.join(" ").length > a.join(" ").length ? b : a));
  const fs = fit(longest, w - 0.75, h - 1.25, [19, 18, 17, 16, 15, 14], { lh: 1.22, gap: 8 });
  cols.forEach(([label, pts], i) => {
    const x = MX + i * (w + gap), st = i + 1;
    card(s, x, top, w, h, st, "col" + i, { fill: alt ? C.bg : C.panel, line: cl[i] });
    s.addText(label, { x: x + 0.35, y: top + 0.3, w: w - 0.7, h: 0.55, fontFace: HEAD, fontSize: 22, bold: true, color: cl[i], valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "l" + i) });
    s.addText(bulletRuns(pts, fs, C.ink, Math.round(fs * 0.45)), { x: x + 0.35, y: top + 1.0, w: w - 0.7, h: h - 1.25, fontFace: BODY, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "b" + i) });
  });
}

function stepsSlide(pres, d, c, alt) {
  const s = pres.addSlide();
  chrome(s, d, c.eyebrow || "Process", c.title, alt ? { bg: C.bg2 } : {});
  if (alt) s.background = { color: C.bg2 };
  const items = c.steps.map((x) => split2(x)).slice(0, 6);
  const n = items.length, arrow = 0.32, top = 2.05, hMax = 4.6;
  const w = (CW - arrow * (n - 1)) / n;
  const hs = fit(items.map((x) => x[0]).sort((a, b) => b.length - a.length).slice(0, 1), w - 0.4, 0.85, [20, 18, 17, 16, 15], { lh: 1.12, cw: 0.56 });
  const hsW = wordCap(items.map((x) => x[0]), w - 0.4, hs);
  const ps = fit(items.map((x) => x[1]).sort((a, b) => b.length - a.length).slice(0, 1), w - 0.4, hMax - 2.15, [19, 18, 17, 16, 15, 14], { lh: 1.2 });
  const pl = Math.max(...items.map((x) => linesFor(x[1], w - 0.4, ps)));
  const h = Math.min(hMax, Math.max(2.8, 1.85 + (pl * ps * 1.25) / 72 + 0.45));
  items.forEach(([hd, p], i) => {
    const x = MX + i * (w + arrow), st = i + 1;
    card(s, x, top, w, h, st, "s" + i, { fill: alt ? C.bg : C.panel });
    s.addText(pad(i + 1), { x: x + 0.2, y: top + 0.22, w: w - 0.4, h: 0.5, fontFace: MONO, fontSize: 22, bold: true, color: C.acc, margin: 0, isTextBox: true, objectName: nm(st, "n" + i) });
    s.addText(hd, { x: x + 0.2, y: top + 0.85, w: w - 0.4, h: 0.95, fontFace: HEAD, fontSize: hsW, bold: true, color: C.ink, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "h" + i) });
    s.addText(p, { x: x + 0.2, y: top + 1.85, w: w - 0.4, h: h - 2.05, fontFace: BODY, fontSize: ps, color: C.muted, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "p" + i) });
    if (i < n - 1) s.addShape("rightArrow", { x: x + w + 0.04, y: top + h / 2 - 0.14, w: arrow - 0.08, h: 0.28, fill: { color: C.acc }, line: { color: C.acc }, objectName: nm(st, "ar" + i) });
  });
}

function tableSlide(pres, d, c, alt) {
  const s = pres.addSlide();
  chrome(s, d, c.eyebrow || "Reference", c.title, alt ? { bg: C.bg2 } : {});
  if (alt) s.background = { color: C.bg2 };
  const head = c.head, rows = c.rows.map((r) => r.split(c.sep || " | "));
  const ncol = head.length;
  const longestCell = Math.max(...rows.flat().map((x) => x.length));
  const fs = rows.length > 8 ? 14 : longestCell > 90 ? 15 : rows.length > 6 || longestCell > 60 ? 16 : 18;
  const monoCols = c.monoCols || (c.monoFirst ? [0] : []);
  const widths = c.widths || Array(ncol).fill(CW / ncol);
  const data = [head.map((h) => ({ text: h, options: { bold: true, color: C.acc, fontFace: MONO, fontSize: 14, fill: { color: alt ? C.bg : C.bg2 } } }))];
  rows.forEach((r, ri) => data.push(r.map((t, ci) => ({
    text: t, options: { color: ci === 0 ? C.ink : monoCols.includes(ci) ? C.acc : C.muted, bold: ci === 0, fontFace: monoCols.includes(ci) ? MONO : BODY, fontSize: monoCols.includes(ci) && ci > 0 ? fs - 1 : fs,
      fill: { color: ri % 2 ? (alt ? C.bg2 : C.bg) : (alt ? C.bg : C.panel) } },
  }))));
  s.addTable(data, { x: MX, y: 1.95, w: CW, colW: widths, border: { type: "solid", pt: 0.75, color: C.line }, margin: [0.07, 0.12, 0.07, 0.12], valign: "middle", objectName: "tbl" });
}

function codeRuns(code, shell) {
  const prompt = shell === "ps" ? "PS> " : shell === "none" ? "" : "$ ";
  const lines = code.replace(/\s+$/, "").split("\n");
  const runs = [];
  lines.forEach((ln, i) => {
    const br = i < lines.length - 1;
    if (/^\s*#/.test(ln) || /^\s*\/\//.test(ln)) runs.push({ text: ln, options: { color: C.dim, italic: true, breakLine: br } });
    else if (ln.startsWith("> ")) runs.push({ text: ln.slice(2), options: { color: C.muted, breakLine: br } });
    else if (ln.startsWith("| ")) runs.push({ text: ln.slice(2), options: { color: C.ink, breakLine: br } });
    else if (ln.trim() === "") runs.push({ text: " ", options: { breakLine: br } });
    else {
      if (prompt) runs.push({ text: prompt, options: { color: C.acc, bold: true } });
      runs.push({ text: ln, options: { color: C.ink, breakLine: br } });
    }
  });
  const maxLen = Math.max(...lines.map((l) => l.length + (/^\s*#|^> |^\| /.test(l) ? 0 : prompt.length)));
  return { runs, n: lines.length, maxLen };
}

function labSlide(pres, d, lab, idx, total) {
  const s = pres.addSlide();
  chrome(s, d, `Hands-on lab · part ${idx + 1} of ${total}`, lab.title);
  const gs = fit([lab.goal || ""], CW, 0.55, [17, 16, 15, 14]);
  if (lab.goal) s.addText(lab.goal, { x: MX, y: 1.72, w: CW, h: 0.55, fontFace: BODY, fontSize: gs, color: C.muted, valign: "top", margin: 0, isTextBox: true, objectName: "goal" });
  const ty = 2.35, th = 4.45;
  s.addShape("roundRect", { x: MX, y: ty, w: CW, h: th, rectRadius: 0.1, fill: { color: C.term }, line: { color: C.line, width: 1 }, objectName: "a1_term" });
  [C.red, C.amb, C.acc].forEach((col, i) => s.addShape("ellipse", { x: MX + 0.25 + i * 0.25, y: ty + 0.16, w: 0.14, h: 0.14, fill: { color: col }, line: { color: col }, objectName: "a1_dot" + i }));
  s.addText(lab.host || (lab.shell === "ps" ? "PowerShell — analyst@WIN-LAB" : "analyst@nullroute-lab: ~"), {
    x: MX, y: ty + 0.08, w: CW, h: 0.3, fontFace: MONO, fontSize: 11, color: C.dim, align: "center", margin: 0, isTextBox: true, objectName: "a1_host",
  });
  s.addShape("line", { x: MX, y: ty + 0.46, w: CW, h: 0, line: { color: C.line, width: 1 }, objectName: "a1_sep" });
  const { runs, n, maxLen } = codeRuns(lab.code, lab.shell);
  const boxW = CW - 0.5, boxH = th - 0.75;
  const lens = lab.code.replace(/\s+$/, "").split("\n").map((l) => l.length + 4);
  let fs = 12;
  if (lab.shell === "none") {
    const byH = Math.floor((boxH * 72) / (n * 1.2));
    const byW = Math.floor((boxW * 72) / (Math.max(maxLen, 20) * 0.6));
    fs = Math.max(11, Math.min(18, byH, byW));
  } else for (const cand of [18, 17, 16, 15, 14, 13, 12]) {
    const cpl = Math.floor((boxW * 72) / (cand * 0.6));
    const eff = lens.reduce((a, L) => a + Math.max(1, Math.ceil(L / cpl)), 0);
    if ((eff * cand * 1.2) / 72 <= boxH) { fs = cand; break; }
  }
  s.addText(runs, { x: MX + 0.25, y: ty + 0.6, w: boxW, h: boxH, fontFace: MONO, fontSize: fs, valign: "top", margin: 0, lineSpacingMultiple: 1.0, isTextBox: true, objectName: "a2_code" });
}

function tipsSlide(pres, d) {
  compareSlide(pres, d, { eyebrow: "Pro tips", title: d.tipsTitle || "Do this, avoid that", labels: ["Do", "Avoid"], left: d.do, right: d.avoid }, true, [C.acc, C.red]);
}

function cheatSlide(pres, d) {
  const s = pres.addSlide();
  chrome(s, d, "Cheat sheet", d.cheatTitle || "Commands to remember from today");
  const rows = d.cheat.slice(0, 9).map((r) => split2(r, " ~~ "));
  const n = rows.length;
  const cmdLen = Math.max(...rows.map((r) => r[0].length));
  const cmdW = Math.min(6.4, Math.max(3.2, cmdLen * 0.125 + 0.4));
  const rowH = Math.min(0.56, 4.85 / n);
  const fs = rowH < 0.5 ? 14 : 16;
  const mfs = Math.min(fs, Math.floor(((cmdW - 0.3) * 72) / (cmdLen * 0.6)));
  rows.forEach(([cmd, desc], i) => {
    const y = 1.95 + i * rowH, st = Math.min(i + 1, 9);
    s.addShape("rect", { x: MX, y, w: CW, h: rowH - 0.06, fill: { color: i % 2 ? C.bg : C.panel }, line: { color: i % 2 ? C.bg : C.panel }, objectName: nm(st, "r" + i) });
    s.addText(cmd, { x: MX + 0.2, y, w: cmdW - 0.2, h: rowH - 0.06, fontFace: MONO, fontSize: Math.max(14, mfs), color: C.acc, valign: "middle", margin: 0, isTextBox: true, objectName: nm(st, "c" + i) });
    s.addText(desc, { x: MX + cmdW + 0.2, y, w: CW - cmdW - 0.4, h: rowH - 0.06, fontFace: BODY, fontSize: fs, color: C.ink, valign: "middle", margin: 0, isTextBox: true, objectName: nm(st, "d" + i) });
  });
}

function quizSlide(pres, d) {
  const s = pres.addSlide();
  s.background = { color: C.bg2 };
  chrome(s, d, "Check yourself", "Quick quiz — pause the video and answer", { bg: C.bg2 });
  s.background = { color: C.bg2 };
  const qs = d.quiz.slice(0, 3).map((x) => split2(x));
  const top = 1.95, gap = 0.22, h = (4.85 - gap * (qs.length - 1)) / qs.length;
  const qfs = fit(qs.map((x) => x[0]).sort((a, b) => b.length - a.length).slice(0, 1), CW - 1.6, h * 0.45, [20, 18, 17, 16]);
  const afs = fit(qs.map((x) => x[1]).sort((a, b) => b.length - a.length).slice(0, 1), CW - 2.2, h * 0.4, [17, 16, 15, 14]);
  qs.forEach(([q, a], i) => {
    const y = top + i * (h + gap), st = i * 2 + 1;
    card(s, MX, y, CW, h, st, "q" + i, { fill: C.bg });
    s.addText(`Q${i + 1}`, { x: MX + 0.3, y: y + 0.22, w: 0.8, h: 0.45, fontFace: MONO, fontSize: 20, bold: true, color: C.amb, margin: 0, isTextBox: true, objectName: nm(st, "ql" + i) });
    s.addText(q, { x: MX + 1.15, y: y + 0.2, w: CW - 1.5, h: h * 0.48, fontFace: BODY, fontSize: qfs, bold: true, color: C.ink, valign: "top", margin: 0, isTextBox: true, objectName: nm(st, "qt" + i) });
    const qh = (linesFor(q, CW - 1.6, qfs) * qfs * 1.25) / 72;
    const ay = y + 0.2 + qh + 0.12;
    s.addText([{ text: "Answer  ", options: { color: C.acc, bold: true, fontFace: MONO } }, { text: a, options: { color: C.muted } }], {
      x: MX + 1.15, y: ay, w: CW - 1.5, h: y + h - ay - 0.1, fontFace: BODY, fontSize: afs, valign: "top", margin: 0, isTextBox: true, objectName: nm(st + 1, "qa" + i),
    });
  });
}

function challengeSlide(pres, d, next) {
  const s = pres.addSlide();
  s.background = { color: C.acc };
  s.addText(`DAY ${pad3(d.day)} CHALLENGE`, { x: MX, y: 0.55, w: 8, h: 0.35, fontFace: MONO, fontSize: 14, bold: true, color: C.accInk, charSpacing: 2, margin: 0, isTextBox: true, objectName: "eyebrow" });
  const cs = fit([d.challenge], 11.2, 2.3, [32, 30, 28, 26, 24, 22], { lh: 1.15, cw: 0.53 });
  s.addText(d.challenge, { x: MX, y: 1.1, w: 11.6, h: 2.45, fontFace: HEAD, fontSize: cs, bold: true, color: C.deep, valign: "top", margin: 0, isTextBox: true, objectName: "a1_ch" });
  s.addShape("roundRect", { x: MX, y: 3.8, w: CW, h: 1.45, rectRadius: 0.12, fill: { color: "2FB97E" }, line: { color: "1E8A5C", width: 1 }, objectName: "a2_dbg" });
  s.addText("DELIVERABLE", { x: MX + 0.35, y: 3.98, w: 4, h: 0.3, fontFace: MONO, fontSize: 12, bold: true, color: C.accInk, charSpacing: 2, margin: 0, isTextBox: true, objectName: "a2_dl" });
  const ds = fit([d.deliver], CW - 0.7, 0.75, [20, 18, 17, 16]);
  s.addText(d.deliver, { x: MX + 0.35, y: 4.35, w: CW - 0.7, h: 0.8, fontFace: BODY, fontSize: ds, color: C.deep, valign: "top", margin: 0, isTextBox: true, objectName: "a2_dt" });
  const nx = next ? `Tomorrow → Day ${pad3(next.day)}: ${next.title}` : "You finished all 100 days. Keep going — the field never stops moving.";
  s.addText(nx, { x: MX, y: 5.55, w: CW, h: 0.5, fontFace: HEAD, fontSize: 20, bold: true, color: C.deep, margin: 0, isTextBox: true, objectName: "a3_next" });
  s.addText(`Post your progress with ${TAG} · ${next ? "Subscribe to Null Route for Day " + pad3(next.day) : "Subscribe to Null Route for what comes next"}`, { x: MX, y: 6.15, w: CW, h: 0.4, fontFace: BODY, fontSize: 16, color: C.accInk, margin: 0, isTextBox: true, objectName: "a3_cta" });
  rings(s, W - 1.3, 0.85, [0.55, 0.38, 0.2], [70, 45, 0], 2);
}

function buildDeck(d, next, outDir) {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "Shivam Kumar — Null Route";
  pres.title = `Day ${pad3(d.day)} — ${d.title}`;
  pres.subject = "100 Days of Cybersecurity 2027";
  pres.theme = { headFontFace: HEAD, bodyFontFace: BODY };
  titleSlide(pres, d);
  goalsSlide(pres, d);
  whySlide(pres, d);
  d.concepts.forEach((c, i) => {
    const alt = i % 2 === 1;
    const t = c.type || (c.cards ? "cards" : c.steps ? "steps" : c.left ? "compare" : c.rows ? "table" : "points");
    ({ points: pointsSlide, cards: cardsSlide, compare: compareSlide, steps: stepsSlide, table: tableSlide })[t](pres, d, c, alt);
  });
  d.labs.forEach((lab, i) => labSlide(pres, d, lab, i, d.labs.length));
  tipsSlide(pres, d);
  cheatSlide(pres, d);
  quizSlide(pres, d);
  challengeSlide(pres, d, next);
  const slug = d.title.toLowerCase().replace(/&/g, "and").replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "").slice(0, 60);
  const file = path.join(outDir, `day-${pad3(d.day)}-${slug}.pptx`);
  return pres.writeFile({ fileName: file }).then(() => file);
}

async function main() {
  const [, , src, outDir, from, to] = process.argv;
  const all = JSON.parse(fs.readFileSync(src, "utf8"));
  const days = all.days.sort((a, b) => a.day - b.day);
  const cur = all.curriculum; // list of titles, index 0 = day 1
  fs.mkdirSync(outDir, { recursive: true });
  const lo = +from || 1, hi = +to || 100;
  for (const d of days) {
    if (d.day < lo || d.day > hi) continue;
    const next = d.day < cur.length ? { day: d.day + 1, title: cur[d.day] } : null;
    const f = await buildDeck(d, next, outDir);
    console.log(f);
  }
}
main().catch((e) => { console.error(e); process.exit(1); });
