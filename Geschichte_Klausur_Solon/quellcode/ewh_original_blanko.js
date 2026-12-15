const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, AlignmentType, VerticalAlign, PageBreak } = require("docx");
const t = (text, o = {}) => new TextRun({ text, font: "Arial", size: o.size || 20, bold: o.bold, italics: o.italics });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 60 }, indent: o.indent });
const bd = { style: BorderStyle.SINGLE, size: 6, color: "000000" };
const borders = { top: bd, bottom: bd, left: bd, right: bd };
const G = [6706, 700, 700, 700, 700, 700]; // Text | 4 Spalten | max
const cell = (kids, w, span) => new TableCell({ children: kids, width: { size: w, type: WidthType.DXA }, borders, columnSpan: span, margins: { top: 70, bottom: 70, left: 100, right: 100 } });
const tx = (s, o = {}) => p(t(s, o), { after: 60 });
const bullet = (s, lvl = 0, o = {}) => p([t(lvl ? "o  " : "•  "), t(s, o)], { indent: { left: 360 + lvl * 400, hanging: 260 }, after: 50 });
const head = (label, pts) => new TableRow({ children: [cell([p([t(label.split("|")[0], { bold: true }), t(label.split("|")[1] || "")], { after: 0 })], G[0] + G.slice(1, 5).reduce((a, b) => a + b, 0), 5), cell([p(t(pts, { bold: true }), { align: AlignmentType.CENTER, after: 0 })], G[5])] });
const row = (kids, max) => new TableRow({ children: [cell(kids, G[0]), cell([p(t(" "), { after: 0 })], 2800, 4), cell([p(t(String(max)), { align: AlignmentType.CENTER, after: 0 })], G[5])] });

const rows = [
  head("AFB I: Sach- und Problemerschließung| (30%)", "/18P"),
  new TableRow({ children: [cell([tx("Der Prüfling…")], 10206, 6)] }),
  row([tx("(A) skizziert den "), ].length ? [p([t("(A) skizziert den "), t("inhaltlichen Bezugsrahmen", { bold: true }), t(" der Themenfrage, indem …")]), bullet("die Themenfrage benannt wird und der Aufsatz unter Berücksichtigung der Themenfrage verfasst wird,"), p(t(" "))] : [], 2),
  row([p([t("(B) beschreibt die "), t("formalen Merkmale", { bold: true }), t(" der Quellen: "), t("(TATTEA)", { bold: true })]),
    tx("Titel: Fragment 36", { size: 18 }), tx("Autor: Solon, athenischer Dialaktes/Gesetzgeber", { size: 18 }), tx("Thema: Politisches Wirken von Solon", { size: 18 }),
    tx("Textsorte: subjektive Quelle, politisches Gedicht (Elegien)", { size: 18 }), tx("Entstehungskontext: ca. 594 v. Chr.", { size: 18 }), tx("Adressaten: Nachwelt", { size: 18 })], 6),
  row([p([t("(C) gibt "), t("Inhalt der Quellen", { bold: true }), t(" wieder (immer mit Belegen!), indem als zentrale Aspekte herausgearbeitet werden: "), t("(nach Absätzen oder nach Kernaussagen)", { italics: true })]), p(t(" ")),
    bullet("Schulden erlassen (Z.2)", 0, { size: 18 }), bullet("Rückführung von Sklaven aus den Kolonien (Z.4)", 0, { size: 18 }), bullet("Abschaffung der Schuldknechtschaft (Z.5f.)", 0, { size: 18 }),
    bullet("Angemessenes Recht für alle Schichten > Mächtigen (=Adel) und Schwachen (=Unterschicht) (Z.8ff.)", 0, { size: 18 }),
    bullet("Frieden durch seine Regierung > Konflikte zwischen den gesellschaftlichen Gruppen wurden gelöst (Z.10ff.)", 0, { size: 18 }), p(t(" "))], 10),
  head("AFB II: Sach- und Problemanalyse| (40%)", "/10P"),
  row([p([t("(D) analysiert die "), t("Position des Verfassers", { bold: true }), t(" in Hinblick auf ihre Richtigkeit und "), t("möglichen Absichten", { bold: true }), t(".")]), p(t(" ")),
    p([t("➢  Position des Verfassers: positive Selbstdarstellung als gerechter und verantwortungsbewusster Gesetzgeber")], { indent: { left: 360, hanging: 360 } }),
    bullet("kritische Betrachtung, weil er sich selbst positiver darstellt", 1),
    p([t("➢  Absicht:")], { indent: { left: 360, hanging: 360 } }),
    bullet("sich selbst positiv darstellen > Betonung eigener Leistungen und Erfolge, Hervorhebung eigener politischen Fähigkeiten gegenüber anderen Machthabern (Z.10)", 1),
    bullet("Rechtfertigung seines eigenen politischen Handelns und seiner Reformen", 1), p(t(" ")), p(t(" "))], 4),
];

const page2 = [
  new TableRow({ children: [
    cell([p([t("(A/B/C/F) erläutert die historischen Sachverhalte und Ereignisse, auf die der Verfasser im Textauszug Bezug nimmt, zutreffend und differenziert mit Hilfe von weiteren theoretischen Kenntnissen, wie Fallbeispielen, historischen Verläufen und Strukturen, anderen Belegen oder Fachbegriffen. "), t("(Historischer Kontext)", { bold: true }), t(" – 6 Punkte")]), p(t(" ")),
      bullet("Historischer Kontext aus der Aufgabenstellung (C)"),
      bullet("Einführung einer Timokratie als politische Ordnung (Wahlsystem nach vier Steuerklassen (Großgrundbesitzer, Ritter, Jochbauern & Arbeitern), Steuerklasse abhängig von Abgaben der Ernte, mehr Ernte = mehr Beteiligung an politischen Ämtern)", 1, { size: 18 }),
      bullet("Aufhebung der Schuldknechtschaft als gesellschaftlicher Neuanfang (Erklärung zum Begriff Schuldknechtschaft, Neuverteilung des Landes, Schuldenerlass, Rückkauf von Sklaven)", 1, { size: 18 }), p(t(" ")),
      bullet("ZP: Zeitliche Einordnung von Solon (ab ca. 594 v. Chr.)")], G[0]),
    ...["3P", "2P", "1P", "0P"].map(x => cell([p(t(x), { align: AlignmentType.CENTER, after: 0 })], 700)),
    cell([p(t(" "))], G[5]),
  ] }),
  new TableRow({ children: [cell([p([t("AFB III: Urteil", { bold: true }), t(" (30%)")], { after: 0 })], 9506, 5), cell([p(t("/10P"), { align: AlignmentType.CENTER, after: 0 })], G[5])] }),
  row([tx("formuliert ein"),
    bullet("(C/E) unter Einbezug des Quellmaterials und historischen Kontextes (2P)"),
    bullet("(A/B/D) ein begründetes Urteil zur (richtigen) Themenfrage. (2P)"),
    p([t("➢  mind. 3 ausgeführte Argumente (6P)")], { indent: { left: 760, hanging: 360 } }), p(t(" ")),
    p(t("Reformer im Zeichen der Gleichberechtigung", { bold: true })),
    bullet("Gesellschaftlicher Neuanfang durch Aufhebung der Schuldknechtschaft"),
    bullet("Fortschritt gegenüber der Adelsherrschaft (Bürger erstmals Mitbestimmungsrecht, Aufhebung der Geburtsordnung)"),
    bullet("Gesetze für Mächtige und Schwache (Interessensausgleich für Starke und Schwache)"), p(t(" ")),
    p(t("Kein Reformer im Zeichen der Gleichberechtigung", { bold: true })),
    bullet("Mehr Mitbestimmungsrecht nach Vermögen (z.B. Ausschluss von polit. Ämtern)"),
    bullet("Ausschluss von Bevölkerungsgruppen (z.B. Frauen, Sklaven, Metöken)"),
    bullet("Reiche (=Adlige) weiterhin viel Einfluss"), p(t(" ")), p(t(" "))], 10),
];
const mk = (rs) => new Table({ width: { size: 10206, type: WidthType.DXA }, columnWidths: G, rows: rs });
const doc = new Document({
  styles: { default: { document: { run: { font: "Arial", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 800, left: 850, right: 850 } } },
    children: [p(t("Name:", { size: 20 }), { after: 200 }), mk(rows), new Paragraph({ children: [new PageBreak()] }), p(t("Name:", { size: 20 }), { after: 200 }), mk(page2)],
  }],
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync(path.join(__dirname, "..", "EWH_Original_blanko.docx"), b); console.log("ok"); });
