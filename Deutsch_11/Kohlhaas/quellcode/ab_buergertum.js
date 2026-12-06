// Arbeitsblatt „Das Bürgertum im 18. Jahrhundert“ (Mo 7.12.) – nur Text + Wortleiste; die Aufgaben stehen auf der Folie
const fs = require("fs");
const D = require("./daten_buergertum");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", GOLDL = "FDF3E3";
const W = 10206;
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noB = { top: none, bottom: none, left: none, right: none };
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 23, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 260, lineRule: o.exact ? LineRuleType.EXACT : LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 0, bottom: o.mb ?? 0, left: o.ml ?? 100, right: o.mr ?? 100 }, borders: o.borders || noB, columnSpan: o.span });

const kopf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ children: [cell([
  p(t("DEUTSCH 11 · ARBEITSBLATT", { size: 17, bold: true, color: "B9C6E8" }), { after: 40 }),
  p(t("Das Bürgertum im 18. Jahrhundert", { font: "Cambria", size: 38, bold: true, color: "FFFFFF" }), { after: 0, line: 380 }),
  p(t("vereinfacht nach Klaus R. Scherpe: Die Situation des Bürgertums im 18. Jahrhundert (1975)", { size: 18, italics: true, color: "DCE3F5" }), { after: 0 }),
], W, { fill: NAVY, mt: 90, mb: 90, ml: 220 })] })] });

const NW = 600;
const rows = [];
D.BLOECKE.forEach((b, i) => {
  rows.push(new TableRow({ children: [cell([p(t(""), { after: 0 })], NW), cell([p(t(b.titel, { font: "Cambria", bold: true, size: 24, color: NAVY }), { before: i ? 80 : 20, after: 20 })], W - NW, { ml: 80 })] }));
  // Blocksatz: ein Absatz je Abschnitt, feste Zeilenumbrüche (Zeilennummern bleiben gültig), Zeilen auf volle Breite
  const nums = b.zeilen.map((x, k) => new TextRun({ text: String(x.nr), font: "Calibri", size: 18, color: MUTED, break: k ? 1 : 0 }));
  const zeilen = b.zeilen.map((x, k) => new TextRun({ text: x.z, font: "Calibri", size: 23, break: k ? 1 : 0 }));
  rows.push(new TableRow({ children: [
    cell([new Paragraph({ children: nums, alignment: AlignmentType.RIGHT, spacing: { before: 0, after: 0, line: 350, lineRule: LineRuleType.EXACT } })], NW, { mr: 160 }),
    cell([new Paragraph({ children: zeilen, alignment: AlignmentType.BOTH, spacing: { before: 0, after: 0, line: 350, lineRule: LineRuleType.EXACT } })], W - NW, { ml: 80 }),
  ] }));
});
const textTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [NW, W - NW], rows });

const half = Math.floor(D.WORTLEISTE.length / 2);
const wl = (arr) => arr.map(([w, e]) => p([t(w, { bold: true, size: 19, color: NAVY }), t(" – " + e, { size: 19 })], { after: 30 }));
const wortleiste = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [Math.floor(W / 2), W - Math.floor(W / 2)], rows: [
  new TableRow({ children: [cell([p(t("Wortleiste", { font: "Cambria", bold: true, size: 21, color: "9A5B00" }), { after: 40 }), ...wl(D.WORTLEISTE.slice(0, half))], Math.floor(W / 2), { fill: GOLDL, mt: 90, mb: 60, ml: 180 }),
    cell([p(t(" ", { size: 21 }), { after: 40 }), ...wl(D.WORTLEISTE.slice(half))], W - Math.floor(W / 2), { fill: GOLDL, mt: 90, mb: 60 })] }),
] });

const footer = new Footer({ children: [p(t("Deutsch 11 · Das Bürgertum im 18. Jahrhundert · Die Aufgaben stehen auf der Folie.", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 23 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 520, bottom: 460, left: 850, right: 850, footer: 240 } } }, footers: { default: footer }, children: [
    kopf, p(t(""), { after: 20 }), textTab, p(t("", { size: 8 }), { after: 40, line: 120, exact: true }), wortleiste, new Paragraph({ children: [], spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT } }),
  ] }],
});
Packer.toBuffer(doc).then((b) => { fs.mkdirSync("../Buergertum", { recursive: true }); fs.writeFileSync("../Buergertum/Arbeitsblatt_Buergertum.docx", b); });
