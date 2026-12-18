const fs = require("fs");
const D = require("docx");
const { Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, ImageRun, Footer, Document, Packer } = D;
const C = { NAVY: "1E2761", MUTED: "5B6B8C", PET: "0F6E6E", PETL: "E6F2F2", RED: "8C1D18", REDL: "F7ECF0", L1: "F4F7FD", GOLD: "E8A33D", GREEN: "1B5E3A" };
const W = 10700;
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 40, line: o.line }, keepNext: o.keepNext, indent: o.indent });
const sd = (c, s = 8) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const nb = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const bx = (c, s) => ({ top: sd(c, s), bottom: sd(c, s), left: sd(c, s), right: sd(c, s) });
const NB = { top: nb, bottom: nb, left: nb, right: nb };
const cell = (ch, w, o = {}) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.b || bx("C5CEE6", 6), margins: { top: o.m ?? 60, bottom: o.m ?? 60, left: o.ml ?? 140, right: o.ml ?? 140 }, verticalAlign: o.va, columnSpan: o.span });
const table = (ws, rows) => new Table({ width: { size: ws.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: ws, rows: rows.map((r) => new TableRow({ children: r, cantSplit: true })) });
const ICON = () => new ImageRun({ type: "png", data: fs.readFileSync("../material/icon_kette.png"), transformation: { width: 46, height: 46 } });
const kopf = (titel, sub, nameZeile = true) => [
  table([W], [[cell(p(t("", { size: 2 })), W, { fill: C.PET, b: NB })]]),
  table([900, W - 900], [[cell(p(ICON()), 900, { b: NB }), cell([p(t(titel, { font: "Cambria", size: 34, bold: true, color: C.PET }), { after: 10 }), p(t(sub, { size: 19, color: C.MUTED }), { after: 0 })], W - 900, { b: NB, va: "center" })]]),
  ...(nameZeile ? [p(t("Name: ______________________________", { size: 19, color: C.MUTED }), { before: 40, after: 70 })] : [p(t(""), { after: 40 })]),
];
const footer = (x) => new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: C.MUTED, children: ["Geschichte 8C · Stunde 8 · " + x] })] })] });
const save = async (name, children, ft, margin) => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: margin || { top: 500, bottom: 450, left: 600, right: 600 } } }, footers: { default: footer(ft) }, children }] });
  fs.writeFileSync("../" + name, await Packer.toBuffer(doc)); console.log("ok", name);
};
const lines = (n, w) => Array.from({ length: n }, () => p(t("_".repeat(w || 28), { size: 22, color: "9AA5C0" }), { before: 90, after: 0 }));
module.exports = { D, C, W, t, p, sd, nb, bx, NB, cell, table, kopf, save, lines, footer };
