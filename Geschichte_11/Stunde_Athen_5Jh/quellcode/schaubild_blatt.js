// Stummes Schaubild als eigenes Blatt (A4 quer), wird in der Auswertung gemeinsam ausgefüllt.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, ImageRun, PageOrientation } = require("docx");
const { C } = require("./lib.js");
const OUT = process.argv[2];
const doc = new Document({ sections: [{ properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 600, bottom: 500, left: 600, right: 600 } } }, children: [
  new Paragraph({ spacing: { after: 60 }, children: [new TextRun({ text: "GESCHICHTE · KLASSE 11 · SCHAUBILD (WIRD GEMEINSAM AUSGEFÜLLT)", font: "Calibri", size: 16, bold: true, color: C.terra })] }),
  new Paragraph({ children: [new ImageRun({ data: fs.readFileSync(__dirname + "/schaubild_stumm.png"), transformation: { width: 1000, height: 525 }, type: "png" })] }),
] }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
