// Quellenblätter A–D (je eine Seite A4 hoch, Zeilennummern je Quelle neu): Kopf, Einleitung zum Verfasser, Quellentext mit festen Zeilen, Nachweis.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, AlignmentType, LineNumberRestartFormat, ShadingType, BorderStyle } = require("docx");
const { C } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const R = (t, o = {}) => new TextRun({ text: t, font: o.font || "Calibri", size: o.size || 22, bold: o.bold, italics: o.italics, color: o.color || C.dark });
const P = (runs, o = {}) => new Paragraph({ suppressLineNumbers: true, alignment: o.align, spacing: { after: o.after ?? 0, before: o.before ?? 0, line: o.line },
  shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined, border: o.border, indent: o.indent,
  children: Array.isArray(runs) ? runs : [R(runs, o)] });
const absatz = zeilen => new Paragraph({ alignment: AlignmentType.LEFT, spacing: { after: 0, before: 100, line: 310 },
  children: zeilen.map((t, i) => new TextRun({ text: t, font: "Calibri", size: 23, color: C.dark, break: i ? 1 : 0 })) });

const sections = Object.entries(D.QUELLEN).map(([k, q]) => ({
  properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 650, bottom: 500, left: 1250, right: 992 } },
    lineNumbers: { countBy: 5, restart: LineNumberRestartFormat.NEW_PAGE, distance: 300 } },
  children: [
    P([R("GESCHICHTE · KLASSE 11 · ATHEN UND SPARTA – WEM KÖNNEN WIR TRAUEN?", { bold: true, size: 16, color: C.terra })], { after: 40 }),
    P([R("Expertengruppe " + k, { font: "Cambria", bold: true, size: 26, color: C.terra }), R("   ·   " + q.kurz, { font: "Cambria", bold: true, size: 26, color: C.muted })], { after: 20 }),
    P([R(q.titel, { font: "Cambria", bold: true, size: 30 })], { after: 120 }),
    P([R("Zum Verfasser: ", { bold: true, size: 20 }), R(q.einleitung, { size: 20 })], { fill: C.sand, after: 160, line: 276,
      border: { top: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, bottom: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, left: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, right: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 } } }),
    ...q.zeilen.map(absatz),
    P(q.nachweis, { size: 15, color: C.muted, before: 160, italics: true }),
  ],
}));
const doc = new Document({ sections });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
