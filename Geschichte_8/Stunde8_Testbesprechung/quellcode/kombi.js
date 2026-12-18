const fs = require("fs");
const { C, t, p, cell, table, NB, footer } = require("./lib.js");
const { Document, Packer, Paragraph, ImageRun, PageOrientation, TextRun } = require("docx");
const G = "B7791F", GL = "FCF3E0";
const PW = 11906 - 2 * 450, CW = Math.floor((PW - 200) / 2);
const S = 19;
const h = (x, col) => p(t(x, { font: "Cambria", bold: true, size: 24, color: col || C.NAVY }), { before: 50, after: 20 });
const b = (x, bold) => p(t("• " + x, { size: S, bold }), { after: 12, indent: { left: 120 } });
const st = (a, col, x) => table([880, CW - 880], [[cell(p(t(a, { bold: true, size: S, color: "FFFFFF" }), { after: 0 }), 880, { fill: col, va: "center", b: NB, m: 20, ml: 60 }), cell(p(t(x, { size: S }), { after: 0 }), CW - 880, { fill: C.L1, b: NB, m: 20, ml: 60 })]]);
const left = [
  h("Vortrag", G),
  b("Thema wählen (2 bis 3 Personen), Leitfrage beantworten"),
  b("Material: Lehrbuch S. 110 bis 129, Unterrichtsblätter; Quellen notieren"),
  b("Redeanteil ausgeglichen: Jede Person spricht etwa gleich lang", true),
  b("Dauer: ______ Minuten"),
  h("Daran messen wir den Vortrag"),
  st("Stufe 1", C.PET, "Ich kann die wichtigsten Fakten richtig und in sinnvoller Reihenfolge vortragen."),
  st("Stufe 2", C.NAVY, "Zusätzlich: Ich kann Zusammenhänge darstellen (Grund und Folge mit weil, deshalb, dadurch)."),
  st("Stufe 3", C.RED, "Zusätzlich: Ich kann erklären, welche Bedeutung das Thema für die Revolution hat."),
  p(t("Vortragsweise: frei sprechen, laut und deutlich, Blickkontakt, ausgeglichener Redeanteil, Quellen genannt.", { size: S, bold: true }), { before: 40, after: 30 }),
  p([t("Satzanfänge: ", { size: S, bold: true, color: G }), t("… , weil …  ·  Deshalb …  ·  Dadurch …  ·  Der Grund war, dass …  ·  Dadurch änderte sich, dass …  ·  Das war wichtig, weil …", { size: S })], { after: 0 }),
];
const right = [
  h("Präsentation: 6 bis 7 Folien", G),
  b("1 Titel mit Leitfrage und Namen · 2 bis 5 je Teilfrage eine Folie · 6 Antwort und Bedeutung · 7 Quellen"),
  h("Lesbare Folien"),
  b("Höchstens etwa 30 Wörter, Stichwörter statt Sätze"),
  b("Schrift mindestens 28 Punkt, dunkel auf hell"),
  b("Mindestens zwei Bilder, Karten oder Quellen mit Angabe der Herkunft"),
  b("Bilder nicht nur zeigen: auf Details zeigen, sagen, was zu sehen ist, Bezug zur Leitfrage herstellen, der Klasse eine Frage zum Bild stellen", true),
  b("Eine Folie zeigt einen Zusammenhang: Grund → Auslöser → Handlung → Folge"),
  h("Daran messen wir die Folien"),
  st("Stufe 1", C.PET, "Ich kann Folien übersichtlich und lesbar gestalten, mit richtigen Fakten."),
  st("Stufe 2", C.NAVY, "Zusätzlich: Ich kann einen Zusammenhang sichtbar machen, Quellen angeben und Bilder erklären."),
  st("Stufe 3", C.RED, "Zusätzlich: Ich kann die Leitfrage auf einer eigenen Folie beantworten und die Bedeutung begründen."),
  p(t("☐ Probe gesprochen: Zeit stimmt, Redeanteil ausgeglichen      Präsentation am: ________", { size: S }), { before: 40, after: 0 }),
];
const children = [
  p([new ImageRun({ type: "png", data: fs.readFileSync("../material/icon_kette.png"), transformation: { width: 30, height: 30 } }), t("  Vortrag und Präsentation zur Französischen Revolution · Geschichte 8C", { font: "Cambria", bold: true, size: 26, color: G })], { after: 20 }),
  p(t("Name(n): ______________________________   Thema: ______________________   Termin: ______________", { size: 16, color: C.MUTED }), { after: 40 }),
  table([CW, 200, CW], [[cell(left, CW, { b: NB, ml: 0, m: 0 }), cell(p(t("")), 200, { b: NB }), cell(right, CW, { b: NB, ml: 0, m: 0 })]]),
];
(async () => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 17 } } } }, sections: [{ properties: { page: { size: { width: 8391, height: 11906, orientation: PageOrientation.LANDSCAPE }, margin: { top: 350, bottom: 250, left: 450, right: 450 } } }, children }] });
  fs.writeFileSync("../Handreichung_Vortrag_und_Praesentation_A5.docx", await Packer.toBuffer(doc)); console.log("ok");
})();
