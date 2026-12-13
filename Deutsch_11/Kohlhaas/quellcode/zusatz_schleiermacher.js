// Zusatzquelle für die Gruppen (21.12.): ZUM-Zusammenfassung von Schleiermachers „Die Weihnachtsfeier“ – Blocksatz, feste Zeilen
const fs = require("fs");
const D = require("./daten_weihnachten");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType, PageNumber } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", GOLDL = "FDF3E3";
const W = 10206;
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noB = { top: none, bottom: none, left: none, right: none };
const SZ = 22, LINE = 290;
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || SZ, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 260, lineRule: o.exact ? LineRuleType.EXACT : LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 0, bottom: o.mb ?? 0, left: o.ml ?? 100, right: o.mr ?? 100 }, borders: o.borders || noB, columnSpan: o.span });

const kopf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ children: [cell([
  p(t("DEUTSCH 11 · ZUSATZQUELLE FÜR DIE GRUPPEN (21.12.)", { size: 17, bold: true, color: "B9C6E8" }), { after: 40 }),
  p(t("Friedrich Schleiermacher: Die Weihnachtsfeier (1806)", { font: "Cambria", size: 36, bold: true, color: "FFFFFF" }), { after: 0, line: 360 }),
  p(t("Zusammenfassung des Buches – wie das Bildungsbürgertum um 1800 Weihnachten feierte", { size: 19, italics: true, color: "DCE3F5" }), { after: 0 }),
], W, { fill: NAVY, mt: 90, mb: 90, ml: 220 })] })] });

const NW = 560;
const rows = [];
D.ZUM_BLOECKE.forEach((b, i) => {
  rows.push(new TableRow({ cantSplit: true, children: [cell([p(t(""), { after: 0 })], NW), cell([p(t(b.titel, { font: "Cambria", bold: true, size: 23, color: NAVY }), { before: i ? 140 : 40, after: 30, keepNext: true })], W - NW, { ml: 80 })] }));
  b.absaetze.forEach((abs) => {
    const nums = abs.map((x, k) => new TextRun({ text: String(x.nr), font: "Calibri", size: 16, color: MUTED, break: k ? 1 : 0 }));
    const zeilen = abs.map((x, k) => new TextRun({ text: x.z, font: "Calibri", size: SZ, break: k ? 1 : 0 }));
    const sp = { before: 0, after: 60, line: LINE, lineRule: LineRuleType.EXACT };
    rows.push(new TableRow({ children: [
      cell([new Paragraph({ children: nums, alignment: AlignmentType.RIGHT, spacing: sp })], NW, { mr: 140 }),
      cell([new Paragraph({ children: zeilen, alignment: AlignmentType.BOTH, spacing: sp })], W - NW, { ml: 80 }),
    ] }));
  });
});
const textTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [NW, W - NW], rows });

const footer = new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 15, color: MUTED, children: ["Deutsch 11 · Zusatzquelle Schleiermacher · Seite ", PageNumber.CURRENT] })] })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: SZ } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 560, bottom: 520, left: 850, right: 850, footer: 260 } } }, footers: { default: footer }, children: [
    kopf, p(t(""), { after: 20 }), textTab,
    p(t(D.ANMERKUNG, { size: 17, color: MUTED }), { before: 80, after: 40, align: AlignmentType.BOTH }),
    p(t(D.ZUM_QUELLE, { size: 15, italics: true, color: MUTED }), { after: 0, align: AlignmentType.BOTH }),
  ] }],
});
Packer.toBuffer(doc).then((b) => { fs.mkdirSync("../Weihnachten_1800", { recursive: true }); fs.writeFileSync("../Weihnachten_1800/Zusatzquelle_Schleiermacher_Weihnachtsfeier.docx", b); });
