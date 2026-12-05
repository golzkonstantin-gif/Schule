// Ein Blatt, doppelseitig (Wunsch der Lehrkraft 29.11., für Sparta übernommen 5.12.): vorne Text mit Zeilennummern, hinten Fragentabelle. Das stumme Schaubild kommt auf ein eigenes Blatt (schaubild_blatt.js).
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign, HeightRule, AlignmentType, LineNumberRestartFormat } = require("docx");
const { C } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const R = (t, o = {}) => new TextRun({ text: t, font: o.font || "Calibri", size: o.size || 22, bold: o.bold, italics: o.italics, color: o.color || C.dark });
const P = (runs, o = {}) => new Paragraph({ suppressLineNumbers: true, spacing: { after: o.after ?? 0, before: o.before ?? 0, line: o.line }, indent: o.indent, border: o.border, children: Array.isArray(runs) ? runs : [R(runs, o)] });
// Vorderseite: Text
const absatz = lines => new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 0, before: 90, line: 318 },
  children: lines.map((t, i) => new TextRun({ text: t, font: "Calibri", size: 24, color: C.dark, break: i ? 1 : 0 })) });
const vorne = [
  P("GESCHICHTE · KLASSE 11 · TEXT", { bold: true, size: 16, color: C.terra, after: 30 }),
  P([R(D.titel, { font: "Cambria", bold: true, size: 30 })], { after: 40 }),
  P("Lies den Text. Beantworte die Fragen auf der Rückseite in Stichworten.", { size: 19, italics: true, color: C.muted, after: 40 }),
  ...D.text.map(absatz),
  P(D.nachweis, { size: 15, color: C.muted, before: 120, after: 100 }),
  P(D.glossar.flatMap(([b, e], k) => [R(b, { bold: true, size: 19 }), R(" = " + e + (k < D.glossar.length - 1 ? " · " : ""), { size: 19 })]),
    { indent: { left: 120 }, border: { left: { style: BorderStyle.SINGLE, size: 18, color: C.terra, space: 6 } } }),
];
// Rückseite: Fragentabelle
const W = 10206, cw = [3700, 900, 5606];
const line = { style: BorderStyle.SINGLE, size: 4, color: "BFB5A5" }, thick = { style: BorderStyle.SINGLE, size: 16, color: C.dark };
const cell = (children, i, o = {}) => new TableCell({ width: { size: cw[i], type: WidthType.DXA }, verticalAlign: VerticalAlign.TOP, margins: { top: 100, bottom: 100, left: 120, right: 120 },
  borders: { top: line, left: line, right: line, bottom: o.head ? thick : line }, children });
const head = new TableRow({ tableHeader: true, children: ["Frage", "Zeilen", "Antwort in Stichworten"].map((t, i) => cell([P(t, { bold: true })], i, { head: true })) });
const rows = D.fragen.map(([q], i) => new TableRow({ cantSplit: true, height: { value: 1640, rule: HeightRule.ATLEAST }, children: [
  cell([P([R((i + 1) + "  ", { bold: true, color: C.terra, font: "Cambria", size: 26 }), R(q, { size: 22 })])], 0),
  cell([P("Z.", { size: 20, color: C.soft })], 1), cell([P("")], 2)] }));
const hinten = [
  P("GESCHICHTE · KLASSE 11 · FRAGEN ZUM TEXT (VORDERSEITE)", { bold: true, size: 16, color: C.terra, after: 30 }),
  P([R("Name: ", { bold: true, size: 20 }), R("____________________________", { size: 20, color: C.soft })], { after: 100 }),
  new Table({ columnWidths: cw, width: { size: W, type: WidthType.DXA }, rows: [head, ...rows] }),
];
const doc = new Document({ sections: [
  { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 650, bottom: 500, left: 1250, right: 992 } }, lineNumbers: { countBy: 5, restart: LineNumberRestartFormat.CONTINUOUS, distance: 300 } }, children: vorne },
  { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 640, bottom: 500, left: 850, right: 850 } } }, children: hinten },
] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
