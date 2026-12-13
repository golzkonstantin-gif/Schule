// Textblatt „Ein Fest für die Familie“ (Mo 14.12.) – eigener Sachtext für alle, gemeinsam gelesen; Blocksatz, feste Zeilen; Aufgaben auf der Folie
const fs = require("fs");
const D = require("./daten_weihnachten");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C";
const W = 10206;
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noB = { top: none, bottom: none, left: none, right: none };
const SZ = Math.round(D.PT * 2), LINE = 350;
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || SZ, bold: o.bold, italics: o.italics, color: o.color || "000000", break: o.br });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 260, lineRule: LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: VerticalAlign.TOP, margins: { top: o.mt ?? 0, bottom: o.mb ?? 0, left: o.ml ?? 100, right: o.mr ?? 100 }, borders: noB });

const kopf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ children: [cell([
  p(t("DEUTSCH 11 · SACHTEXT · WEIHNACHTEN UM 1800", { size: 17, bold: true, color: "B9C6E8" }), { after: 40 }),
  p(t(D.TITEL, { font: "Cambria", size: 34, bold: true, color: "FFFFFF" }), { after: 0, line: 340 }),
  p(t(D.AUTOR + " · " + D.JAHR, { size: 20, italics: true, color: "DCE3F5" }), { before: 40, after: 0 }),
], W, { fill: NAVY, mt: 100, mb: 110, ml: 220 })] })] });

const NW = 600;
const sp = { before: 0, after: 110, line: LINE, lineRule: LineRuleType.EXACT };
const rows = D.ABSAETZE.map((abs, a) => new TableRow({ children: [
  cell([new Paragraph({ children: abs.map((x, k) => new TextRun({ text: String(x.nr), font: "Calibri", size: 17, color: MUTED, break: k ? 1 : 0 })), alignment: AlignmentType.RIGHT, spacing: sp })], NW, { mr: 150 }),
  cell([new Paragraph({ children: [t("(" + (a + 1) + ") ", { bold: true, color: NAVY }), ...abs.map((x, k) => t(x.z, { br: k ? 1 : 0 }))], alignment: AlignmentType.BOTH, spacing: sp })], W - NW, { ml: 80 }),
] }));
const textTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [NW, W - NW], rows });

const footer = new Footer({ children: [p(t("Deutsch 11 · Weihnachten um 1800 · Die Aufgaben stehen auf der Folie.", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: SZ } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 620, bottom: 560, left: 850, right: 850, footer: 280 } } }, footers: { default: footer }, children: [
    kopf, p(t(""), { after: 120 }), textTab,
    p(t(D.QUELLE, { size: 16, italics: true, color: MUTED }), { before: 120, after: 0, align: AlignmentType.BOTH }),
  ] }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Weihnachten_1800/Text_Weihnachten_um_1800.docx", b));
