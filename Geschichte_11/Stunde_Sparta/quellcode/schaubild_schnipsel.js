// Stummes Schaubild Sparta als Schnipsel zum Einkleben: 2 × pro A4 hoch (je ca. 19 × 10 cm), Schnittlinie dazwischen.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, ImageRun, BorderStyle, AlignmentType } = require("docx");
const { C } = require("./lib.js");
const OUT = process.argv[2];
const img = fs.readFileSync(__dirname + "/schaubild_stumm.png");
const kopf = () => new Paragraph({ spacing: { after: 40 }, children: [new TextRun({ text: "SPARTA: GESELLSCHAFT UND VERFASSUNG – aus dem Gedächtnis ausfüllen, dann einkleben", font: "Calibri", size: 16, bold: true, color: C.terra })] });
const bild = () => new Paragraph({ alignment: AlignmentType.CENTER, children: [new ImageRun({ data: img, transformation: { width: 718, height: 377 }, type: "png" })] });
const schnitt = new Paragraph({ spacing: { before: 260, after: 260 }, border: { bottom: { style: BorderStyle.DASHED, size: 6, color: "998C77", space: 1 } },
  children: [new TextRun({ text: "✂", font: "Segoe UI Symbol", size: 18, color: "998C77" })] });
const doc = new Document({ sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 500, left: 500, right: 500 } } },
  children: [kopf(), bild(), schnitt, kopf(), bild()] }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
