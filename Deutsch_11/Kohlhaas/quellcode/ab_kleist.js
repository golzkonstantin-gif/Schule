// Arbeitsblatt „Ein Brief aus dem Jahr 1811“ – Kleist-Einstieg (Do 3.12.), anonym bis zur Auflösung
const fs = require("fs");
const D = require("./daten_kleist");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", GOLD = "E8A33D", GOLDL = "FDF3E3";
const W = 10206;
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noB = { top: none, bottom: none, left: none, right: none };
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 23, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 260, lineRule: o.exact ? LineRuleType.EXACT : LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 0, bottom: o.mb ?? 0, left: o.ml ?? 100, right: o.mr ?? 100 }, borders: o.borders || noB });
const linien = (n) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: Array.from({ length: n }, () => new TableRow({ height: { value: 430, rule: "exact" }, children: [new TableCell({ children: [p(t(""), { after: 0 })], width: { size: W, type: WidthType.DXA }, borders: { top: none, left: none, right: none, bottom: { style: BorderStyle.SINGLE, size: 6, color: "9AA6C2" } } })] })) });

// Kopf
const kopf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ children: [cell([
  p(t("DEUTSCH 11 · ARBEITSBLATT", { size: 17, bold: true, color: "B9C6E8" }), { after: 40 }),
  p(t("Ein Brief aus dem Jahr 1811", { font: "Cambria", size: 38, bold: true, color: "FFFFFF" }), { after: 0, line: 380 }),
  p(t("Auszug", { size: 20, italics: true, color: "DCE3F5" }), { after: 0 }),
], W, { fill: NAVY, mt: 80, mb: 80, ml: 220 })] })] });

// Text mit Zeilennummern
const NW = 600;
const textTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [NW, W - NW], rows: D.ZEILEN.map((z, i) => new TableRow({ children: [
  cell([p(t(String(i + 1), { size: 18, color: MUTED }), { after: 0, align: AlignmentType.RIGHT, line: 375, exact: true })], NW, { mr: 160 }),
  cell([p(t(z, { font: "Cambria", size: 24 }), { after: 0, line: 375, exact: true })], W - NW, { ml: 80 }),
] })) });

// Wortleiste
const half = Math.floor(D.WORTLEISTE.length / 2);
const wl = (arr) => arr.map(([w, e]) => p([t(w, { bold: true, size: 19, color: NAVY }), t(" – " + e, { size: 19 })], { after: 30 }));
const wortleiste = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [Math.floor(W / 2), W - Math.floor(W / 2)], rows: [
  new TableRow({ children: [cell([p(t("Wortleiste", { font: "Cambria", bold: true, size: 21, color: "9A5B00" }), { after: 40 }), ...wl(D.WORTLEISTE.slice(0, half))], Math.floor(W / 2), { fill: GOLDL, mt: 90, mb: 60, ml: 180 }),
    cell([p(t(" ", { size: 21 }), { after: 40 }), ...wl(D.WORTLEISTE.slice(half))], W - Math.floor(W / 2), { fill: GOLDL, mt: 90, mb: 60 })] }),
] });

// Aufgaben mit Schreiblinien (keine Klammerzusätze)
const LINIEN = [2, 0, 2, 3];
const aufgaben = [];
D.AUFGABEN_BRIEF.forEach((a, i) => {
  aufgaben.push(p([t((i + 1) + "  ", { bold: true, color: NAVY, size: 24 }), t(a, { size: 23 })], { before: i ? 120 : 80, after: 0, keepNext: LINIEN[i] > 0 }));
  if (LINIEN[i]) aufgaben.push(linien(LINIEN[i]));
});

const aufloesung = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ cantSplit: true, children: [cell([
  p([t("Nach der Auflösung:  ", { font: "Cambria", bold: true, size: 21, color: NAVY }), t("Der Brief stammt von ", { size: 21 }), t("_________________________", { color: MUTED }), t(" an ", { size: 21 }), t("___________________", { color: MUTED }), t(", geschrieben am ", { size: 21 }), t("______________", { color: MUTED }), t(".", { size: 21 })], { after: 0, line: 300 }),
], W, { fill: LIGHT, mt: 90, mb: 90, ml: 180, borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: NAVY } } })] })] });

const footer = new Footer({ children: [p(t("Deutsch 11 · Ein Brief aus dem Jahr 1811", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 23 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 560, bottom: 480, left: 850, right: 850, footer: 280 } } }, footers: { default: footer }, children: [
    kopf, p(t(""), { after: 40 }), textTab, p(t(""), { after: 40 }), wortleiste, ...aufgaben, p(t(""), { after: 40 }), aufloesung,
  ] }],
});
Packer.toBuffer(doc).then((b) => { fs.mkdirSync("../Kleist_Einstieg", { recursive: true }); fs.writeFileSync("../Kleist_Einstieg/Arbeitsblatt_Brief_1811.docx", b); });
