// buildPptx.js — turns a deck PLAN (JSON) into a .pptx Buffer, in Siemens Energy brand.
// Element positions match the real template layouts (read from the source file, in inches).
const pptxgen = require("pptxgenjs");
const fs = require("fs");

const DARK = "1B1534", MED = "4D217A", BRIGHT = "8A00E5", PETROL = "009999";
const ICE = "D7E4EE", GRAY = "54646E", WHITE = "FFFFFF";
const W = 13.333;

function exists(p) { return p && fs.existsSync(p); }
function logoTopRight(slide, p) { // content slides
  if (exists(p)) slide.addImage({ path: p, x: 11.24, y: 0.51, w: 1.57, h: 0.54, sizing: { type: "contain", w: 1.57, h: 0.54 } });
}
function footerContent(slide, n) {
  slide.addText("Restricted © Siemens Energy, 2025 | Author, Department", { x: 0.6, y: 7.0, w: 9, h: 0.3, fontFace: "Arial", fontSize: 9, color: GRAY });
  if (n) slide.addText(String(n), { x: W - 1.0, y: 7.0, w: 0.4, h: 0.3, fontFace: "Arial", fontSize: 9, color: GRAY, align: "right" });
}
function headline(slide, text) {
  slide.addText(text, { x: 0.6, y: 0.5, w: 9.8, h: 0.9, fontFace: "Arial", fontSize: 24, bold: true, color: MED, valign: "top" });
}
// Rough line-count estimate so layouts can flow instead of overlapping when text wraps.
function estLines(text, wIn, fontPt, bold) {
  const cw = (fontPt / 72) * (bold ? 0.56 : 0.50); // avg char width (inches)
  const cpl = Math.max(6, Math.floor(wIn / cw));
  return Math.max(1, Math.ceil(String(text || "").length / cpl));
}
function darkSwirl(pres, bgPath) {
  const sl = pres.addSlide();
  sl.background = { color: DARK };
  if (exists(bgPath)) sl.addImage({ path: bgPath, x: 0, y: 0, w: W, h: 7.5 }); // full-bleed, like the template
  return sl;
}

const RENDER = {
  title(pres, s, opts) {
    const sl = darkSwirl(pres, opts.titleBgPath);
    if (exists(opts.logoWhitePath)) sl.addImage({ path: opts.logoWhitePath, x: 11.24, y: 0.51, w: 1.57, h: 0.54, sizing: { type: "contain", w: 1.57, h: 0.54 } });
    sl.addText(s.title || "", { x: 0.69, y: 1.55, w: 6.14, h: 3.4, fontFace: "Arial", fontSize: 44, bold: true, color: WHITE, valign: "bottom" });
    if (s.subtitle) sl.addText(s.subtitle, { x: 0.69, y: 4.95, w: 6.14, h: 0.98, fontFace: "Arial", fontSize: 15, color: ICE, valign: "top" });
    sl.addText("Restricted © Siemens Energy, 2025 | Author, Department", { x: 0.69, y: 7.14, w: 6.0, h: 0.36, fontFace: "Arial", fontSize: 10, color: ICE });
  },
  section(pres, s, opts) {
    const sl = darkSwirl(pres, opts.dividerBgPath || opts.titleBgPath); // no logo on dividers (per brand preference)
    sl.addText(s.title || "", { x: 0.69, y: 1.55, w: 6.14, h: 3.4, fontFace: "Arial", fontSize: 44, bold: true, color: WHITE, valign: "bottom" });
    if (s.subhead) sl.addText(s.subhead, { x: 0.69, y: 4.95, w: 6.14, h: 0.6, fontFace: "Arial", fontSize: 15, color: ICE, valign: "top" });
    sl.addText("Restricted © Siemens Energy, 2025 | Author, Department", { x: 1.85, y: 7.14, w: 4.81, h: 0.36, fontFace: "Arial", fontSize: 10, color: ICE });
  },
  // Table of contents / agenda — dark slide with swirl, numbered chapters + topics + page numbers
  agenda(pres, s, opts) {
    const LINECOL = "7B919D";
    const sl = darkSwirl(pres, opts.dividerBgPath || opts.titleBgPath);
    sl.addText(s.title || "Agenda", { x: 0.69, y: 0.45, w: 7.6, h: 1.1, fontFace: "Arial", fontSize: 24, bold: true, color: WHITE, valign: "top" });
    const entries = (s.entries || []).slice(0, 5);
    const numX = 0.69, txtX = 1.55, rightEdge = 6.6, chW = 4.05, pnX = rightEdge - 0.9, lh = 0.30, gap = 0.15;
    let y = 1.82;
    entries.forEach((e, i) => {
      const topics = e.topics || [];
      sl.addShape(pres.shapes.RECTANGLE, { x: numX, y: y, w: rightEdge - numX, h: 0.012, fill: { color: LINECOL }, line: { type: "none" } });
      let ty = y + 0.16;
      const chLines = estLines(e.chapter, chW, 18, true);
      sl.addText(e.chapter || "", { x: txtX, y: ty, w: chW, h: chLines * lh, fontFace: "Arial", fontSize: 18, bold: true, color: WHITE, valign: "top" });
      if (e.page != null) sl.addText(String(e.page), { x: pnX, y: ty, w: 0.9, h: lh, fontFace: "Arial", fontSize: 18, bold: true, color: WHITE, align: "right", valign: "top" });
      ty += chLines * lh + 0.04;
      topics.forEach((t) => {
        const tl = estLines(t.label, chW, 18, false);
        sl.addText(t.label || "", { x: txtX, y: ty, w: chW, h: tl * lh, fontFace: "Arial", fontSize: 18, color: ICE, valign: "top" });
        if (t.page != null) sl.addText(String(t.page), { x: pnX, y: ty, w: 0.9, h: lh, fontFace: "Arial", fontSize: 18, color: ICE, align: "right", valign: "top" });
        ty += tl * lh + 0.02;
      });
      sl.addText(String(i + 1), { x: numX, y: y + 0.12, w: 0.7, h: ty - (y + 0.12), fontFace: "Arial", fontSize: 36, color: WHITE, valign: "top" });
      y = ty + gap;
    });
    sl.addText("Restricted © Siemens Energy, 2025 | Author, Department", { x: 0.69, y: 7.14, w: 6.0, h: 0.36, fontFace: "Arial", fontSize: 10, color: ICE });
  },
  bullets(pres, s, opts, n) {
    const sl = pres.addSlide(); sl.background = { color: WHITE };
    headline(sl, s.title || ""); logoTopRight(sl, opts.logoColorPath);
    let topY = 1.7;
    if (s.subhead) { sl.addText(s.subhead, { x: 0.6, y: 1.5, w: 11.5, h: 0.4, fontFace: "Arial", fontSize: 18, bold: true, color: DARK }); topY = 2.15; }
    const items = (s.bullets || []).map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < s.bullets.length - 1 } }));
    sl.addText(items, { x: 0.6, y: topY, w: 11.5, h: 4.5, fontFace: "Arial", fontSize: 18, color: DARK, valign: "top", paraSpaceAfter: 12 });
    footerContent(sl, n);
  },
  stats(pres, s, opts, n) {
    const sl = pres.addSlide(); sl.background = { color: WHITE };
    headline(sl, s.title || ""); logoTopRight(sl, opts.logoColorPath);
    const items = (s.stats || []).slice(0, 3);
    items.forEach((it, i) => {
      const cw = 11.5 / items.length, x = 0.6 + i * cw;
      sl.addText(it.value || "", { x, y: 2.2, w: cw, h: 1.4, fontFace: "Arial", fontSize: 54, bold: true, color: BRIGHT, align: "center" });
      sl.addText(it.label || "", { x, y: 3.7, w: cw, h: 1.0, fontFace: "Arial", fontSize: 18, color: DARK, align: "center", valign: "top" });
    });
    footerContent(sl, n);
  },
  twoColumn(pres, s, opts, n) {
    const sl = pres.addSlide(); sl.background = { color: WHITE };
    headline(sl, s.title || ""); logoTopRight(sl, opts.logoColorPath);
    const L = s.left || {}, R = s.right || {};
    sl.addText(L.heading || "", { x: 0.6, y: 1.8, w: 5.8, h: 0.4, fontFace: "Arial", fontSize: 18, bold: true, color: DARK });
    sl.addText((L.bullets || []).map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < L.bullets.length - 1 } })), { x: 0.6, y: 2.3, w: 5.8, h: 3.5, fontFace: "Arial", fontSize: 16, color: DARK, valign: "top", paraSpaceAfter: 10 });
    sl.addShape(pres.shapes.RECTANGLE, { x: 6.9, y: 1.8, w: 5.8, h: 3.6, fill: { color: ICE } });
    sl.addText(R.heading || "", { x: 7.15, y: 2.0, w: 5.4, h: 0.4, fontFace: "Arial", fontSize: 18, bold: true, color: MED });
    sl.addText((R.bullets || []).map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < R.bullets.length - 1 } })), { x: 7.15, y: 2.5, w: 5.4, h: 3.3, fontFace: "Arial", fontSize: 16, color: DARK, valign: "top", paraSpaceAfter: 10 });
    footerContent(sl, n);
  },
  // Icon card grid — kicker + headline + up to 4 cards, each an icon + title + line
  iconGrid(pres, s, opts, n) {
    const sl = pres.addSlide(); sl.background = { color: WHITE };
    if (s.kicker) sl.addText(String(s.kicker).toUpperCase(), { x: 0.6, y: 0.45, w: 11, h: 0.3, fontFace: "Arial", fontSize: 12, bold: true, color: PETROL, charSpacing: 2 });
    sl.addText(s.title || "", { x: 0.6, y: 0.78, w: 10.3, h: 0.9, fontFace: "Arial", fontSize: 24, bold: true, color: MED, valign: "top" });
    logoTopRight(sl, opts.logoColorPath);
    const items = (s.items || []).slice(0, 4);
    const cardW = 5.87, cardH = 1.95, rightX = 6.87, topY = 2.5, botY = 4.55;
    const pos = [[0.6, topY], [rightX, topY], [0.6, botY], [rightX, botY]];
    items.forEach((it, i) => {
      const [x, y] = pos[i];
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: cardW, h: cardH, rectRadius: 0.08, fill: { color: "F7F5FB" }, line: { color: "E7E1F0", width: 1 } });
      sl.addShape(pres.shapes.OVAL, { x: x + 0.35, y: y + 0.52, w: 0.9, h: 0.9, fill: { color: "ECE4F6" }, line: { type: "none" } });
      const ip = opts.iconsDir && it.icon ? `${opts.iconsDir}/${it.icon}.png` : null;
      if (ip && fs.existsSync(ip)) sl.addImage({ path: ip, x: x + 0.58, y: y + 0.75, w: 0.44, h: 0.44 });
      sl.addText(it.title || "", { x: x + 1.5, y: y + 0.42, w: cardW - 1.7, h: 0.4, fontFace: "Arial", fontSize: 18, bold: true, color: MED, valign: "top" });
      sl.addText(it.desc || "", { x: x + 1.5, y: y + 0.85, w: cardW - 1.7, h: 0.95, fontFace: "Arial", fontSize: 14.5, color: GRAY, valign: "top" });
    });
    footerContent(sl, n);
  },
  // KPI cards — kicker + headline + up to 3 big-number cards (icon, number, label) + recommendation
  kpiCards(pres, s, opts, n) {
    const sl = pres.addSlide(); sl.background = { color: WHITE };
    if (s.kicker) sl.addText(String(s.kicker).toUpperCase(), { x: 0.6, y: 0.45, w: 11, h: 0.3, fontFace: "Arial", fontSize: 12, bold: true, color: PETROL, charSpacing: 2 });
    sl.addText(s.title || "", { x: 0.6, y: 0.78, w: 10.3, h: 0.9, fontFace: "Arial", fontSize: 24, bold: true, color: MED, valign: "top" });
    logoTopRight(sl, opts.logoColorPath);
    const items = (s.items || []).slice(0, 3);
    const gap = 0.35, cardW = (12.133 - (items.length - 1) * gap) / items.length, y = 2.7, cardH = 2.9;
    items.forEach((it, i) => {
      const x = 0.6 + i * (cardW + gap);
      sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: cardW, h: cardH, rectRadius: 0.06, fill: { color: "F4F1FA" }, line: { type: "none" } });
      sl.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.12, h: cardH, fill: { color: BRIGHT }, line: { type: "none" } });
      sl.addShape(pres.shapes.OVAL, { x: x + 0.45, y: y + 0.4, w: 0.95, h: 0.95, fill: { color: MED }, line: { type: "none" } });
      const ip = opts.iconsDir && it.icon ? `${opts.iconsDir}/${it.icon}_w.png` : null;
      if (ip && fs.existsSync(ip)) sl.addImage({ path: ip, x: x + 0.7, y: y + 0.65, w: 0.45, h: 0.45 });
      sl.addText(it.value || "", { x: x + 0.45, y: y + 1.5, w: cardW - 0.7, h: 0.85, fontFace: "Arial", fontSize: 44, bold: true, color: MED, valign: "top" });
      sl.addText(it.label || "", { x: x + 0.45, y: y + 2.32, w: cardW - 0.7, h: 0.5, fontFace: "Arial", fontSize: 14, color: GRAY, valign: "top" });
    });
    if (s.recommendation) sl.addText([{ text: "Recommendation: ", options: { bold: true, color: DARK } }, { text: s.recommendation, options: { color: GRAY } }], { x: 0.6, y: 6.45, w: 11.5, h: 0.5, fontFace: "Arial", fontSize: 14, valign: "top" });
    footerContent(sl, n);
  },
  // Bar chart beside a dark "net effect" callout panel
  chartCallout(pres, s, opts, n) {
    const sl = pres.addSlide(); sl.background = { color: WHITE };
    if (s.kicker) sl.addText(String(s.kicker).toUpperCase(), { x: 0.6, y: 0.45, w: 11, h: 0.3, fontFace: "Arial", fontSize: 12, bold: true, color: PETROL, charSpacing: 2 });
    sl.addText(s.title || "", { x: 0.6, y: 0.78, w: 10.3, h: 0.9, fontFace: "Arial", fontSize: 24, bold: true, color: MED, valign: "top" });
    logoTopRight(sl, opts.logoColorPath);
    const cats = (s.chart && s.chart.categories) || [];
    const data = ((s.chart && s.chart.series) || []).map((se) => ({ name: se.name, labels: cats, values: se.values }));
    if (data.length) sl.addChart(pres.charts.BAR, data, {
      x: 0.45, y: 2.45, w: 8.05, h: 4.3, barDir: "col", chartColors: ["54646E", "8A00E5"],
      showLegend: true, legendPos: "t", legendColor: "54646E", legendFontFace: "Arial", legendFontSize: 11,
      showValue: true, dataLabelColor: "54646E", dataLabelFontFace: "Arial", dataLabelFontSize: 10, dataLabelPosition: "outEnd",
      catAxisLabelColor: "1B1534", catAxisLabelFontFace: "Arial", catAxisLabelFontSize: 11,
      valAxisLabelColor: "7B919D", valAxisLabelFontFace: "Arial", valAxisLabelFontSize: 10,
      valGridLine: { color: "E7E1F0", style: "solid", size: 1 }, catGridLine: { style: "none" },
    });
    const px = 8.95, py = 2.45, pw = 3.85, ph = 4.3, c = s.callout || {};
    sl.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px, y: py, w: pw, h: ph, rectRadius: 0.05, fill: { color: DARK }, line: { type: "none" } });
    sl.addText(String(c.label || "Net effect").toUpperCase(), { x: px + 0.4, y: py + 0.35, w: pw - 0.8, h: 0.3, fontFace: "Arial", fontSize: 12, bold: true, color: PETROL, charSpacing: 2 });
    if (c.big1) sl.addText(c.big1, { x: px + 0.4, y: py + 0.8, w: pw - 0.8, h: 0.8, fontFace: "Arial", fontSize: 40, bold: true, color: WHITE, valign: "top" });
    if (c.mid) sl.addText(c.mid, { x: px + 0.4, y: py + 1.72, w: pw - 0.8, h: 0.6, fontFace: "Arial", fontSize: 13, color: ICE, valign: "top" });
    if (c.big2) sl.addText(c.big2, { x: px + 0.4, y: py + 2.25, w: pw - 0.8, h: 0.8, fontFace: "Arial", fontSize: 40, bold: true, color: WHITE, valign: "top" });
    if (c.foot) sl.addText(c.foot, { x: px + 0.4, y: py + 3.15, w: pw - 0.8, h: 0.9, fontFace: "Arial", fontSize: 13, color: ICE, valign: "top" });
    footerContent(sl, n);
  },
  // Image slide — headline + a supplied visual (e.g. a chart/diagram carried over), optional points
  imageSlide(pres, s, opts, n) {
    const sl = pres.addSlide(); sl.background = { color: WHITE };
    if (s.kicker) sl.addText(String(s.kicker).toUpperCase(), { x: 0.6, y: 0.45, w: 11, h: 0.3, fontFace: "Arial", fontSize: 12, bold: true, color: PETROL, charSpacing: 2 });
    sl.addText(s.title || "", { x: 0.6, y: 0.78, w: 10.3, h: 0.9, fontFace: "Arial", fontSize: 24, bold: true, color: MED, valign: "top" });
    logoTopRight(sl, opts.logoColorPath);
    const hasPoints = s.points && s.points.length;
    const imgW = hasPoints ? 7.7 : 12.1, imgX = 0.6;
    if (s.imagePath && exists(s.imagePath)) {
      sl.addImage({ path: s.imagePath, x: imgX, y: 1.95, w: imgW, h: 4.5, sizing: { type: "contain", w: imgW, h: 4.5 } });
    }
    if (hasPoints) {
      sl.addText(s.points.map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < s.points.length - 1 } })), { x: 8.6, y: 2.1, w: 4.1, h: 4.0, fontFace: "Arial", fontSize: 16, color: DARK, valign: "top", paraSpaceAfter: 10 });
    }
    footerContent(sl, n);
  },
  closing(pres, s, opts) {
    const sl = pres.addSlide(); sl.background = { color: DARK };
    if (exists(opts.logoWhitePath)) sl.addImage({ path: opts.logoWhitePath, x: 11.24, y: 0.51, w: 1.57, h: 0.54, sizing: { type: "contain", w: 1.57, h: 0.54 } });
    sl.addText(s.title || "Our ask", { x: 0.69, y: 1.5, w: 11, h: 0.5, fontFace: "Arial", fontSize: 20, bold: true, color: ICE });
    let y = 2.15;
    if (s.statement) {
      const sFont = s.statement.length > 110 ? 26 : 30;
      const slh = (sFont / 72) * 1.18;
      const sLines = estLines(s.statement, 11.6, sFont, true);
      sl.addText(s.statement, { x: 0.69, y: y, w: 11.6, h: sLines * slh + 0.1, fontFace: "Arial", fontSize: sFont, bold: true, color: WHITE, valign: "top" });
      y += sLines * slh + 0.45;
    }
    if (s.bullets) sl.addText(s.bullets.map((b, i) => ({ text: b, options: { bullet: true, breakLine: i < s.bullets.length - 1 } })), { x: 0.74, y: y, w: 11.0, h: 2.4, fontFace: "Arial", fontSize: 16, color: ICE, valign: "top", paraSpaceAfter: 10 });
    sl.addText("Restricted © Siemens Energy, 2025 | Author, Department", { x: 0.69, y: 7.14, w: 6.0, h: 0.36, fontFace: "Arial", fontSize: 10, color: ICE });
  },
};

async function buildPptx(plan, opts = {}) {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "Siemens Energy";
  pres.title = (plan.slides && plan.slides[0] && plan.slides[0].title) || "Presentation";
  let pageNo = 0;
  (plan.slides || []).forEach((s) => {
    const fn = RENDER[s.type] || RENDER.bullets;
    const numbered = !["title", "section", "closing", "agenda"].includes(s.type);
    if (numbered) pageNo += 1;
    fn(pres, s, opts, numbered ? pageNo : 0);
  });
  return await pres.write({ outputType: "nodebuffer" });
}

module.exports = { buildPptx };
