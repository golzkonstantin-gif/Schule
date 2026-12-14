// Raster „Glaubwürdigkeit bepunkten“: 2 × A5 quer auf A4 quer (schneiden). Kriterien mit Stufen, Spalten A–D, Summe, Rang, Begründungssatz.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, HeightRule, TableLayoutType, VerticalAlign, AlignmentType } = require("docx");
const { C, lines } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const R = (t, o = {}) => new TextRun({ text: t, font: o.font || "Calibri", size: o.size || 18, bold: o.bold, italics: o.italics, color: o.color || C.dark });
const P = (runs, o = {}) => new Paragraph({ alignment: o.align, spacing: { after: o.after ?? 0, before: o.before ?? 0 }, children: Array.isArray(runs) ? runs : [R(runs, o)] });
const thin = { style: BorderStyle.SINGLE, size: 4, color: "998C77" }, none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }, dash = { style: BorderStyle.DASHED, size: 6, color: "998C77" };
function karte(W) {
  const cw = [W - 4 * 1180, 1180, 1180, 1180, 1180];
  const cell = (ch, w, o = {}) => new TableCell({ width: { size: w, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined,
    borders: { top: thin, bottom: thin, left: thin, right: thin }, margins: { top: 30, bottom: 30, left: 70, right: 70 }, children: ch });
  const head = new TableRow({ tableHeader: true, children: [cell([P("Kriterium (TATTEA)", { bold: true, color: C.white, size: 17 })], cw[0], { fill: C.dark }),
    ...D.quellen.map(([k, n], i) => cell([P([R(k, { bold: true, color: C.gold, size: 22, font: "Cambria" })], { align: AlignmentType.CENTER }), P(n, { color: C.white, size: 14, align: AlignmentType.CENTER })], cw[i + 1], { fill: C.dark }))] });
  const rows = D.kriterien.map(([k, t, stufen]) => new TableRow({ height: { value: 900, rule: HeightRule.EXACT }, children: [
    cell([P([R(k, { bold: true, color: C.terra, size: 18 }), R("  (" + t + ")", { size: 14, color: C.muted })]), P(stufen, { size: 16 })], cw[0], { fill: C.sand }),
    ...[1, 2, 3, 4].map(i => cell([P("")], cw[i]))] }));
  const sum = (label, fill) => new TableRow({ height: { value: 620, rule: HeightRule.EXACT }, children: [cell([P(label, { bold: true, size: 18 })], cw[0], { fill }), ...[1, 2, 3, 4].map(i => cell([P("")], cw[i]))] });
  return [
    P([R("GESCHICHTE · KLASSE 11 · GLAUBWÜRDIGKEIT BEPUNKTEN", { bold: true, size: 15, color: C.terra })], { after: 30 }),
    P([R("Wem können wir trauen?", { font: "Cambria", bold: true, size: 26 })], { after: 60 }),
    new Table({ layout: TableLayoutType.FIXED, columnWidths: cw, width: { size: W, type: WidthType.DXA }, rows: [head, ...rows, sum("Summe (höchstens 8)", "E8DFD0"), sum("Rang (1 = am glaubwürdigsten)", "E8DFD0")] }),
    P([R("Begründungssatz (allein): ", { bold: true, size: 18 }), R("„Am glaubwürdigsten ist …, weil …; trotzdem …“", { size: 18, italics: true })], { before: 100, after: 20 }),
    lines(W, 3, 440),
  ];
}
const W = 7800;
const cell = (children, w, b) => new TableCell({ width: { size: w, type: WidthType.DXA }, borders: { top: none, bottom: none, left: none, right: b ? dash : none }, margins: { top: 0, bottom: 0, left: b ? 0 : 300, right: b ? 300 : 0 }, children });
const doc = new Document({ sections: [{ properties: { page: { size: { width: 16838, height: 11906 }, margin: { top: 450, bottom: 350, left: 500, right: 500 } } },
  children: [new Table({ layout: TableLayoutType.FIXED, columnWidths: [W + 300, 15838 - W - 300], width: { size: 15838, type: WidthType.DXA },
    rows: [new TableRow({ children: [cell(karte(W), W + 300, true), cell(karte(15838 - W - 600), 15838 - W - 300, false)] })] })] }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
