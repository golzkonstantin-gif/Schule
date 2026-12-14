// Quellenblatt Thukydides 1,20–22 (A4 hoch, Zeilennummern) mit Arbeitsauftrag unten; Bearbeitung im Heft.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, AlignmentType, LineNumberRestartFormat, ShadingType, BorderStyle } = require("docx");
const { C } = require("./lib.js");
const T = require("./thukydides.js");
const OUT = process.argv[2];
const R = (t, o = {}) => new TextRun({ text: t, font: o.font || "Calibri", size: o.size || 22, bold: o.bold, italics: o.italics, color: o.color || C.dark });
const P = (runs, o = {}) => new Paragraph({ suppressLineNumbers: true, alignment: o.align, spacing: { after: o.after ?? 0, before: o.before ?? 0, line: o.line },
  shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined, border: o.border, children: Array.isArray(runs) ? runs : [R(runs, o)] });
const absatz = zeilen => new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 0, before: 100, line: 310 },
  children: zeilen.map((t, i) => new TextRun({ text: t, font: "Calibri", size: 23, color: C.dark, break: i ? 1 : 0 })) });
const box = { top: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, bottom: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, left: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, right: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 } };
const auf = { top: { style: BorderStyle.SINGLE, size: 12, color: C.terra, space: 6 }, bottom: { style: BorderStyle.SINGLE, size: 12, color: C.terra, space: 6 }, left: { style: BorderStyle.SINGLE, size: 12, color: C.terra, space: 6 }, right: { style: BorderStyle.SINGLE, size: 12, color: C.terra, space: 6 } };
const doc = new Document({ sections: [{
  properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 600, left: 1250, right: 992 } }, lineNumbers: { countBy: 5, restart: LineNumberRestartFormat.NEW_PAGE, distance: 300 } },
  children: [
    P([R("GESCHICHTE · KLASSE 11 · WEM KÖNNEN WIR TRAUEN?", { bold: true, size: 16, color: C.terra })], { after: 40 }),
    P([R(T.titel, { font: "Cambria", bold: true, size: 30 })], { after: 120 }),
    P([R("Zum Verfasser: ", { bold: true, size: 20 }), R(T.einleitung, { size: 20 })], { fill: C.sand, after: 160, line: 276, border: box }),
    ...T.zeilen.map(absatz),
    P(T.nachweis, { size: 15, color: C.muted, before: 160, italics: true, after: 360 }),
    P([R("Aufgabe (allein, im Heft): ", { bold: true, size: 24, color: C.terra }), R(T.aufgabe, { bold: true, size: 24 })], { border: auf, after: 80 }),
    P([R(T.operator, { size: 19, italics: true, color: C.muted })], {}),
  ] }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
