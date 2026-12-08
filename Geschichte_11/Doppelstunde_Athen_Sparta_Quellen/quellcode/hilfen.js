// Hilfeblatt nur für die Lehrkraft: je Quelle Lösung der Expertenkarte, Stolpersteine (Warnung vor dem Fehler), gestufte Hilfsimpulse, Expertencheck.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const { C, p, h, table } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const W = 9638;
const children = [
  p("GESCHICHTE · KLASSE 11 · HILFEBLATT – NUR FÜR DIE LEHRKRAFT", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: D.titel, font: "Cambria", bold: true, size: 32, color: C.dark })], spacing: { after: 80 } }),
  p("**Expertencheck (nach 18 Min., je Gruppe ca. 1 Min.):** „" + D.check + "“ – eine Person fragen, nicht die stärkste; bei B und D die Person, die später allein in Stammgruppe 3 geht. Erst wechseln, wenn die Antwort Tatsache und Wertung trennt und einen Grund nennt.", { size: 19, after: 60 }),
  p("**Gestufte Hilfen** (beim Umhergehen, nur bei Bedarf, von oben nach unten): 1 Fundstelle → 2 Impuls → 3 Satzanfang.", { size: 19, after: 60 }),
];
Object.entries(D.QUELLEN).forEach(([k, q], idx) => {
  children.push(new Paragraph({ pageBreakBefore: idx > 0, spacing: { before: idx ? 0 : 160, after: 80 }, keepNext: true,
    children: [new TextRun({ text: "Gruppe " + k + " – " + q.titel, font: "Cambria", bold: true, size: 25, color: C.terra })] }));
  children.push(p("**Leitfrage:** " + q.leitfrage + "   ·   " + q.personen + " Personen", { size: 19 }));
  children.push(table(W, [1700, 7938], ["Aufgabe", "Erwartung (a, b in Stichworten; c in Sätzen)"], D.aufgaben.map(([op], i) => ["**" + String.fromCharCode(97 + i) + ") " + op + "**", D.loesung[k][i]]), { size: 18 }));
  children.push(h("Stolpersteine", { size: 21, before: 140 }));
  D.stolpersteine[k].forEach(s => children.push(p("–  " + s, { size: 18, after: 30 })));
  children.push(h("Gestufte Hilfen zu c)", { size: 21, before: 140 }));
  children.push(table(W, [1700, 7938], null, [["1 Fundstelle", D.hilfen[k][0]], ["2 Impuls", D.hilfen[k][1]], ["3 Satzanfang", D.hilfen[k][2]]], { size: 18, firstFill: true }));
  children.push(h("Für die Tafel", { size: 21, before: 140 }));
  children.push(table(W, [3200, 3000, 3438], ["Verfasser", "Bild", "Glaubwürdig?"], [D.tafel[k]], { size: 18 }));
});
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 750, bottom: 650, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
