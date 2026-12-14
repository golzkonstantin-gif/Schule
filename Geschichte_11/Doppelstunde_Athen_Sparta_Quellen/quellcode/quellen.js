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
const MARK = process.argv[3] === "markiert" ? require("./markierung.js") : null;
// Markierungen je Zeichen eines Absatzes (0 = keine, 1 = unterstreichen, 2 = Wellenlinie); die Zeilen entstehen durch Umbruch an Leerzeichen.
function marken(k, text) {
  const m = new Array(text.length).fill(0); if (!MARK) return m;
  [["U", 1], ["W", 2]].forEach(([typ, v]) => MARK[k][typ].forEach(ph => { const i = text.indexOf(ph); if (i >= 0) for (let j = i; j < i + ph.length; j++) m[j] = v; }));
  return m; }
const absatz = (zeilen, k, text) => {
  const m = marken(k, text); let pos = 0; const runs = [];
  zeilen.forEach((t, i) => {
    let start = 0;
    for (let j = 1; j <= t.length; j++) {
      if (j === t.length || m[pos + j] !== m[pos + start]) {
        const v = m[pos + start], teil = t.slice(start, j);
        runs.push(new TextRun({ text: teil, font: "Calibri", size: 23, color: v === 2 ? C.terra : v === 1 ? "1F4E79" : C.dark,
          underline: v === 1 ? { type: "single", color: "1F4E79" } : v === 2 ? { type: "wave", color: C.terra } : undefined, break: i && start === 0 ? 1 : 0 }));
        start = j; } }
    pos += t.length + 1; });
  return new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { after: 0, before: 100, line: 310 }, children: runs }); };

const sections = Object.entries(D.QUELLEN).map(([k, q]) => ({
  properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 650, bottom: 500, left: 1250, right: 992 } },
    lineNumbers: { countBy: 5, restart: LineNumberRestartFormat.NEW_PAGE, distance: 300 } },
  children: [
    P([R("GESCHICHTE · KLASSE 11 · ATHEN UND SPARTA – WEM KÖNNEN WIR TRAUEN?", { bold: true, size: 16, color: C.terra })], { after: 40 }),
    P([R("Expertengruppe " + k, { font: "Cambria", bold: true, size: 26, color: C.terra }), R("   ·   " + q.kurz, { font: "Cambria", bold: true, size: 26, color: C.muted })], { after: 20 }),
    P([R(q.titel, { font: "Cambria", bold: true, size: 30 })], { after: 120 }),
    P([R("Zum Verfasser: ", { bold: true, size: 20 }), R(q.einleitung, { size: 20 })], { fill: C.sand, after: 160, line: 276,
      border: { top: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, bottom: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, left: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 }, right: { style: BorderStyle.SINGLE, size: 1, color: C.sand, space: 4 } } }),
    ...(MARK ? [P([R("LÖSUNG – NUR FÜR DIE LEHRKRAFT:  ", { bold: true, size: 17, color: C.terra }), new TextRun({ text: "unterstrichen", font: "Calibri", size: 17, bold: true, color: "1F4E79", underline: { type: "single", color: "1F4E79" } }),
      R(" = Aussage über " + (k === "C" ? "Athen oder Sparta" : "Sparta") + "   ·   ", { size: 17 }), new TextRun({ text: "Wellenlinie", font: "Calibri", size: 17, bold: true, color: C.terra, underline: { type: "wave", color: C.terra } }), R(" = Wertung des Verfassers", { size: 17 })], { after: 40 })] : []),
    ...q.zeilen.map((z, i) => absatz(z, k, q.absaetze[i])),
    ...(MARK ? [P([R("Hinweis: ", { bold: true, size: 18, color: C.terra }), R(MARK[k].luecke, { size: 18 })], { before: 120 })] : []),
    P(q.nachweis, { size: 15, color: C.muted, before: 160, italics: true }),
  ],
}));
const doc = new Document({ sections });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
