const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, AlignmentType, VerticalAlign, HeightRule, Footer } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 0 }, indent: o.indent, keepNext: o.keepNext });
const bd = { style: BorderStyle.SINGLE, size: 4, color: "9AA5C0" };
const borders = { top: bd, bottom: bd, left: bd, right: bd };
const cell = (kids, w, o = {}) => new TableCell({ children: kids, width: { size: w, type: WidthType.DXA }, borders, columnSpan: o.span, verticalAlign: o.v || VerticalAlign.TOP, margins: { top: 25, bottom: 25, left: 90, right: 90 } });
const W = [6100, 2706, 1400];
const head = (label, pts) => new TableRow({ children: [
  cell([p(t(label, { bold: true, color: NAVY, size: 22 }))], W[0] + W[1], { span: 2 }),
  cell([p(t(pts, { bold: true, color: NAVY, size: 22 }), { align: AlignmentType.CENTER })], W[2]),
] });
const box = (x, sub = false) => p([t("☐  ", { size: 20 }), t(x, { size: sub ? 17 : 18 })], { after: 15, indent: { left: sub ? 560 : 0 } });
const crit = (title, items, max, o = {}) => new TableRow({ cantSplit: true, children: [
  cell([p(t(title, { bold: true, size: 20 }), { after: 50 }), ...items.map(i => Array.isArray(i) ? box(i[0], true) : box(i))], W[0]),
  cell([p(t(" "))], W[1]),
  cell([p(t(" ", { size: 36 })), p(t(`/ ${max}`, { bold: true, size: 24 }), { align: AlignmentType.CENTER }), ...(o.grid ? [p(t("3P   2P   1P   0P", { size: 14, color: MUTED }), { align: AlignmentType.CENTER, before: 60 })] : [])], W[2], { v: VerticalAlign.CENTER }),
] });

const table = new Table({ width: { size: W.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: W, rows: [
  new TableRow({ tableHeader: true, children: [
    cell([p(t("Erwartung laut EWH", { bold: true, size: 17, color: NAVY }))], W[0]),
    cell([p(t("Fundstelle (S./Z.) / Notizen", { bold: true, size: 17, color: NAVY }))], W[1]),
    cell([p(t("Punkte", { bold: true, size: 17, color: NAVY }), { align: AlignmentType.CENTER })], W[2]),
  ] }),
  head("AFB I: Sach- und Problemerschließung (30 %)", "18 P"),
  crit("(A) skizziert den inhaltlichen Bezugsrahmen der Themenfrage", ["die Themenfrage wird benannt und der Aufsatz unter Berücksichtigung der Themenfrage verfasst"], 2),
  crit("(B) beschreibt die formalen Merkmale der Quelle (TATTEA)", [
    "Titel: Fragment 36", "Autor: Solon, athenischer Dialaktes / Gesetzgeber", "Thema: Politisches Wirken von Solon",
    "Textsorte: subjektive Quelle, politisches Gedicht (Elegien)", "Entstehungskontext: ca. 594 v. Chr.", "Adressaten: Nachwelt"], 6),
  crit("(C) gibt den Inhalt der Quelle wieder (immer mit Belegen!)", [
    "Schulden erlassen (Z.2)", "Rückführung von Sklaven aus den Kolonien (Z.4)", "Abschaffung der Schuldknechtschaft (Z.5f.)",
    "Angemessenes Recht für alle Schichten: Mächtige (= Adel) und Schwache (= Unterschicht) (Z.8ff.)",
    "Frieden durch seine Regierung: Konflikte zwischen den gesellschaftlichen Gruppen wurden gelöst (Z.10ff.)"], 10),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) analysiert die Position des Verfassers im Hinblick auf ihre Richtigkeit und möglichen Absichten", [
    "Position: positive Selbstdarstellung als gerechter und verantwortungsbewusster Gesetzgeber",
    ["kritische Betrachtung, weil er sich selbst positiver darstellt"],
    "Absicht: sich selbst positiv darstellen (Betonung eigener Leistungen und Erfolge, Hervorhebung eigener politischer Fähigkeiten gegenüber anderen Machthabern, Z.10)",
    "Absicht: Rechtfertigung seines politischen Handelns und seiner Reformen"], 4),
  crit("(A/B/C/F) erläutert die historischen Sachverhalte, auf die der Verfasser Bezug nimmt, zutreffend und differenziert (historischer Kontext)", [
    "Einführung einer Timokratie als politische Ordnung (vier Steuerklassen: Großgrundbesitzer, Ritter, Jochbauern, Arbeiter; Klasse nach Ernteabgaben; mehr Ernte = mehr Beteiligung an Ämtern)",
    "Aufhebung der Schuldknechtschaft als gesellschaftlicher Neuanfang (Begriff erklärt; Neuverteilung des Landes, Schuldenerlass, Rückkauf von Sklaven)",
    "Zeitliche Einordnung von Solon (ab ca. 594 v. Chr.)"], 6, { grid: true }),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("formuliert ein Urteil unter Einbezug des Quellenmaterials und des historischen Kontextes", [], 2),
  crit("formuliert ein begründetes Urteil zur (richtigen) Themenfrage", [], 2),
  crit("mind. 3 ausgeführte Argumente", [
    "Pro: Gesellschaftlicher Neuanfang durch Aufhebung der Schuldknechtschaft",
    "Pro: Fortschritt gegenüber der Adelsherrschaft (Bürger erstmals Mitbestimmungsrecht, Aufhebung der Geburtsordnung)",
    "Pro: Gesetze für Mächtige und Schwache (Interessenausgleich)",
    "Contra: Mehr Mitbestimmungsrecht nach Vermögen (z. B. Ausschluss von politischen Ämtern)",
    "Contra: Ausschluss von Bevölkerungsgruppen (z. B. Frauen, Sklaven, Metöken)",
    "Contra: Reiche (= Adlige) weiterhin viel Einfluss"], 6),
] });

const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 600, left: 850, right: 850 } } },
    children: [
      p(t("ERWARTUNGSHORIZONT · SOLON, FRAGMENT 36", { size: 16, bold: true, color: MUTED }), { after: 20 }),
      p(t("EWH zum Eintragen", { font: "Cambria", size: 34, bold: true, color: NAVY }), { after: 60 }),
      p([t("Name: ", { bold: true }), t("______________________________", { color: "7A7A7A" }), t("          Gesamt: ", { bold: true }), t("______ / 38 P", { color: "7A7A7A" })], { after: 100 }),
      table,
    ],
  }],
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync(path.join(__dirname, "..", "EWH_blanko.docx"), b); console.log("ok"); });
