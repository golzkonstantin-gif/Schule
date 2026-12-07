// Ein Blatt, doppelseitig: vorne Darstellungstext (45 Zeilen, Zeilennummern), hinten drei Aufgaben mit Operatoren – bearbeitet wird im Heft, in ganzen Sätzen.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign, AlignmentType, LineNumberRestartFormat, TabStopType } = require("docx");
const { C } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const R = (t, o = {}) => new TextRun({ text: t, font: o.font || "Calibri", size: o.size || 22, bold: o.bold, italics: o.italics, color: o.color || C.dark });
const P = (runs, o = {}) => new Paragraph({ suppressLineNumbers: true, spacing: { after: o.after ?? 0, before: o.before ?? 0, line: o.line }, indent: o.indent, tabStops: o.tabs, border: o.border, children: Array.isArray(runs) ? runs : [R(runs, o)] });
const absatz = lines => new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 0, before: 80, line: 300 },
  children: lines.map((t, i) => new TextRun({ text: t, font: "Calibri", size: 23, color: C.dark, break: i ? 1 : 0 })) });
const vorne = [
  P("GESCHICHTE · KLASSE 11 · DARSTELLUNG", { bold: true, size: 16, color: C.terra, after: 30 }),
  P([R(D.titel, { font: "Cambria", bold: true, size: 30 })], { after: 40 }),
  ...D.text.map(absatz),
  P(D.nachweis, { size: 15, color: C.muted, before: 120 }),
];
const line = { style: BorderStyle.SINGLE, size: 4, color: "BFB5A5" }, none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const OP = [["beschreiben", "Sachverhalte geordnet und zusammenhängend wiedergeben"], ["erläutern", "Zusammenhänge mit Gründen und Beispielen verständlich machen"], ["beurteilen", "zu einer Aussage begründet Stellung nehmen (Sachurteil mit Belegen)"]];
const hinten = [
  P("GESCHICHTE · KLASSE 11 · AUFGABEN ZUR DARSTELLUNG (VORDERSEITE)", { bold: true, size: 16, color: C.terra, after: 40 }),
  P([R(D.titel, { font: "Cambria", bold: true, size: 30 })], { after: 200 }),
  ...D.fragen.flatMap(([a], i) => [
    P([R("Aufgabe " + (i + 1), { font: "Cambria", bold: true, size: 28, color: C.terra })], { after: 60 }),
    P([R(a, { size: 28, bold: true })], { after: 360 }),
  ]),
  P("Bearbeiten Sie die Aufgaben im Heft in ganzen Sätzen und belegen Sie mit Zeilenangaben.", { size: 22, italics: true, color: C.muted, after: 240 }),
  P([R("Operatoren", { font: "Cambria", bold: true, size: 24 })], { after: 80, border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: C.terra, space: 2 } } }),
  new Table({ columnWidths: [2200, 7900], width: { size: 10100, type: WidthType.DXA }, rows: OP.map(([o, d]) => new TableRow({ children: [
    new TableCell({ width: { size: 2200, type: WidthType.DXA }, borders: { top: none, bottom: line, left: none, right: none }, margins: { top: 60, bottom: 60, left: 0, right: 80 }, children: [P([R(o, { bold: true, size: 22, color: C.terra })])] }),
    new TableCell({ width: { size: 7900, type: WidthType.DXA }, borders: { top: none, bottom: line, left: none, right: none }, margins: { top: 60, bottom: 60, left: 80, right: 0 }, children: [P([R(d, { size: 22 })])] })] })) }),
];
const doc = new Document({ sections: [
  { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 450, left: 1250, right: 992 } }, lineNumbers: { countBy: 5, restart: LineNumberRestartFormat.CONTINUOUS, distance: 300 } }, children: vorne },
  { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 600, left: 1134, right: 1134 } } }, children: hinten },
] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
