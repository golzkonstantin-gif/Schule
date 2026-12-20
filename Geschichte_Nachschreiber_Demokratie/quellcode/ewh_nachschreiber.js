const fs = require("fs");
const path = require("path");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, AlignmentType, PageBreak } = require("docx");
const t = (text, o = {}) => new TextRun({ text, font: "Arial", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 60 }, indent: o.indent });
const bd = { style: BorderStyle.SINGLE, size: 6, color: "000000" };
const borders = { top: bd, bottom: bd, left: bd, right: bd };
const G = [6706, 700, 700, 700, 700, 700];
const cell = (kids, w, span) => new TableCell({ children: kids, width: { size: w, type: WidthType.DXA }, borders, columnSpan: span, margins: { top: 70, bottom: 70, left: 100, right: 100 } });
const tx = (s, o = {}) => p(t(s, o), { after: 60 });
const bullet = (s, lvl = 0, o = {}) => p([t(lvl ? "o  " : "•  ", o), t(s, o)], { indent: { left: 360 + lvl * 400, hanging: 260 }, after: 50 });
const arrow = (s, o = {}) => p([t("➢  ", o), t(s, o)], { indent: { left: 360, hanging: 360 }, after: 50 });
const head = (label, pts) => new TableRow({ children: [cell([p([t(label.split("|")[0], { bold: true }), t(label.split("|")[1] || "")], { after: 0 })], G[0] + G.slice(1, 5).reduce((a, b) => a + b, 0), 5), cell([p(t(pts, { bold: true }), { align: AlignmentType.CENTER, after: 0 })], G[5])] });
const row = (kids, max) => new TableRow({ cantSplit: true, children: [cell(kids, G[0]), cell([p(t(" "), { after: 0 })], 2800, 4), cell([p(t(String(max)), { align: AlignmentType.CENTER, after: 0 })], G[5])] });
const S = 18;

const rows1 = [
  head("AFB I: Sach- und Problemerschließung| (30%)", "/18P"),
  new TableRow({ children: [cell([tx("Der Prüfling…")], 10206, 6)] }),
  row([p([t("(A) skizziert den "), t("inhaltlichen Bezugsrahmen", { bold: true }), t(" der Themenfrage, indem …")]),
    bullet("die Themenfrage „Die attische Demokratie – gutes Vorbild für heutige Zeiten?“ benannt wird und der Aufsatz unter Berücksichtigung der Themenfrage verfasst wird,", 0, { size: S })], 2),
  row([p([t("(B) beschreibt die "), t("formalen Merkmale", { bold: true }), t(" der Quelle: "), t("(TATTEA)", { bold: true })]),
    tx("Titel: M1 „Wesenszüge der Demokratie aus Sicht der Philosophen“", { size: S }),
    tx("Autor: Aristoteles (384–322 v. Chr.), Philosoph und Gelehrter der Antike", { size: S }),
    tx("Thema: Wesensmerkmale der Demokratie (Freiheit, Gleichheit, Besetzung von Ämtern und Aufgaben der Institutionen)", { size: S }),
    tx("Textsorte: philosophisch-politische Schrift (Staatstheorie), Textauszug aus der „Politika“", { size: S }),
    tx("Entstehungskontext: ca. 335 v. Chr., Athen nach dem Niedergang der Demokratie (Ende 5. Jh. v. Chr.)", { size: S }),
    tx("Adressaten: gebildete Zeitgenossen, Schüler und Zuhörer der Philosophenschule; Nachwelt", { size: S })], 6),
  row([p([t("(C) gibt "), t("Inhalt der Quelle", { bold: true }), t(" wieder (immer mit Belegen!), indem als zentrale Aspekte herausgearbeitet werden: "), t("(nach Absätzen oder nach Kernaussagen)", { italics: true })]), p(t(" ")),
    bullet("Freiheit als Grundlage der Demokratie: alle Menschen haben an der Freiheit teil (Z.1–3)", 0, { size: S }),
    bullet("Gleichheit nach der Zahl, nicht nach der Würde: Mehrheit entscheidet und gilt als gerecht, die Armen sind als Mehrheit mächtiger als die Reichen (Z.4–9)", 0, { size: S }),
    bullet("Leben, wie man will, als zweites Merkmal; Gegenteil gilt als Kennzeichen von Sklaven (Z.10–13)", 0, { size: S }),
    bullet("Abwechselndes Regieren und Regiertwerden; alle Ämter werden aus allen besetzt (Z.3f., Z.14–18)", 0, { size: S }),
    bullet("Institutionen: alle sind Richter, die Volksversammlung entscheidet über das Wichtigste, Behörden fast nichts, der Rat ist am demokratischsten, wo kein reichliches Tagegeld gezahlt wird (Z.18–24)", 0, { size: S }), p(t(" "))], 10),
  head("AFB II: Sach- und Problemanalyse| (40%)", "/10P"),
  row([p([t("(D) analysiert die "), t("Position des Verfassers", { bold: true }), t(" in Hinblick auf ihre Richtigkeit und "), t("möglichen Absichten", { bold: true }), t(".")]),
    arrow("Position des Verfassers: sachlich-beschreibend, gibt die Selbstsicht der Demokraten wieder und hält Distanz („man pflegt zu behaupten“, „man sagt“, „sie sagen“, Z.1, 7, 11)", { size: S }),
    bullet("Wertung durch Gegenüberstellung: Demokratie als Gegenteil der Oligarchie, „Unadeligkeit, Armut, Unbildung“ (Z.25f.), eher kritische Haltung zur Herrschaft der Mehrheit", 1, { size: S }),
    bullet("kritische Betrachtung der Richtigkeit: „alle“ meint nur die Vollbürger, Frauen, Sklaven und Metöken fehlen; Freiheit wird als „leben, wie man will“ verkürzt", 1, { size: S }),
    arrow("Absicht:", { size: S }),
    bullet("Merkmale der Demokratie erklären und Verfassungsformen (Demokratie – Oligarchie) vergleichen", 1, { size: S }),
    bullet("Leser zur kritischen Prüfung der Gleichheit nach Zahl und der Mehrheitsentscheidung anregen", 1, { size: S }), p(t(" "))], 4),
];

const page2 = [
  new TableRow({ children: [
    cell([p([t("(A/B/C/F) erläutert die historischen Sachverhalte und Ereignisse, auf die der Verfasser im Textauszug Bezug nimmt, zutreffend und differenziert mit Hilfe von weiteren theoretischen Kenntnissen, wie Fallbeispielen, historischen Verläufen und Strukturen, anderen Belegen oder Fachbegriffen. "), t("(Historischer Kontext)", { bold: true }), t(" – 6 Punkte")]), p(t(" ")),
      bullet("Politische Strukturen der attischen Demokratie (3P)"),
      bullet("Volksversammlung (Ekklesia): alle männlichen Vollbürger, entscheidet über Gesetze, Krieg und Frieden", 1, { size: S }),
      bullet("Rat der 500 (Boule): bereitet Beschlüsse vor, Mitglieder per Los, Rotation", 1, { size: S }),
      bullet("Volksgerichte (Heliaia): Laienrichter aus allen Bürgern, durch Los bestimmt", 1, { size: S }),
      bullet("Ämterbesetzung durch Los; Ostrakismos (Scherbengericht) als Schutz vor Tyrannis", 1, { size: S }),
      bullet("Gesellschaftliche Strukturen (2P)"),
      bullet("Bürgerrecht: nur freie Männer athenischer Herkunft; Frauen, Sklaven und Metöken ausgeschlossen", 1, { size: S }),
      bullet("Tagegeld (Diäten, unter Perikles) ermöglicht auch Armen die Teilnahme", 1, { size: S }),
      bullet("ZP: Zeitliche Einordnung (1P): Reformen des Kleisthenes (508/507 v. Chr.), Blütezeit unter Perikles (5. Jh. v. Chr.), Niedergang gegen Ende des 5. Jh. v. Chr.", 0, { size: S }), p(t(" "))], G[0]),
    ...["3P", "2P", "1P", "0P"].map(x => cell([p(t(x), { align: AlignmentType.CENTER, after: 0 })], 700)),
    cell([p(t(" "))], G[5]),
  ] }),
  new TableRow({ children: [cell([p([t("AFB III: Urteil", { bold: true }), t(" (30%)")], { after: 0 })], 9506, 5), cell([p(t("/10P"), { align: AlignmentType.CENTER, after: 0 })], G[5])] }),
  row([tx("formuliert ein"),
    bullet("(C/E) unter Einbezug des Quellmaterials und historischen Kontextes (2P)"),
    bullet("(A/B/D) ein begründetes Urteil zur (richtigen) Themenfrage. (2P)"),
    arrow("mind. 3 ausgeführte Argumente (6P)"), p(t(" ")),
    p(t("Gutes Vorbild für heutige Zeiten", { bold: true })),
    bullet("Mitbestimmung der Bürger: Volksversammlung entscheidet über das Wichtigste (Z.21f.), Vorbild für Beteiligung und Volkssouveränität", 0, { size: S }),
    bullet("Gleiche Chancen auf Ämter: Besetzung aus allen, abwechselnd regieren (Z.14–18), verhindert Machtkonzentration und Herrschaft einer Gruppe", 0, { size: S }),
    bullet("Teilhabe auch für Arme durch Tagegeld (Z.22–24), Chancengleichheit unabhängig vom Vermögen", 0, { size: S }),
    bullet("Freiheit des Einzelnen (Z.10–13), entspricht heutigen Freiheitsrechten", 0, { size: S }), p(t(" ")),
    p(t("Kein (uneingeschränktes) Vorbild für heutige Zeiten", { bold: true })),
    bullet("Ausschluss von Frauen, Sklaven und Metöken: Widerspruch zu heutiger Gleichberechtigung und Menschenrechten (Z.12f. Sklaven als unfrei)", 0, { size: S }),
    bullet("Direkte Demokratie in modernen Flächenstaaten kaum umsetzbar, heute repräsentative Demokratie mit Wahlen", 0, { size: S }),
    bullet("Mehrheit gilt als gerecht (Z.5–7), kein Minderheitenschutz; Gefahr von Demagogie, keine Gewaltenteilung (Richter alle, Volksversammlung entscheidet über alles, Z.18–22)", 0, { size: S }),
    bullet("Ämter per Los ohne Fachwissen oder Bildung (Z.17, Z.26)", 0, { size: S }), p(t(" ")), p(t(" "))], 10),
];

const page3 = [
  new TableRow({ children: ["Kriterium", "Punktevergabe (Regel: Punkte nur für das, was sich selbst erklärt)", "Beispiel"].map((x, i) => cell([p(t(x, { bold: true, size: S }), { after: 0 })], [1900, 5200, 3106][i])) }),
  ...[
    ["(A) Themenfrage\n2 P", "1 P: Themenfrage in der Einleitung genannt. 1 P: im Urteil oder Aufsatz wieder aufgegriffen. Nur im Urteil: 1 P.", "„Die attische Demokratie – gutes Vorbild?“ in Einleitung und Fazit = 2"],
    ["(B) TATTEA\n6 × 1 P", "Je Merkmal 1 P, nur wenn vollständig. Teilweise, falsch oder fehlt = 0. Textsorte: „philosophische Schrift“ oder „Staatstheorie“ = 1, „Text“ oder „Bericht“ allein = 0.", "Autor „Aristoteles, antiker Philosoph“ = 1, „ein Grieche“ = 0"],
    ["(C) Inhalt\n5 × 2 P", "Je Aspekt 1 P Beleg (Zeile oder Zitat, ± 2 Zeilen) + 1 P Erklärung in eigenen Worten (Bedeutung, Grund, Folge). Zitat oder Umschreibung ohne Erklärung: 1 P. Aspekt fehlt: 0.", "„Freiheit (Z.1)“ = 1. „Freiheit heißt, dass alle Bürger an der Herrschaft teilhaben und abwechselnd regieren (Z.1–4)“ = 2"],
    ["(D) Position und Absicht\n4 P", "Je ausdrücklich erklärte Teilanalyse 1 P (höchstens 4): Distanz zur Selbstsicht der Demokraten, Wertung (Oligarchie-Gegensatz), Richtigkeit („alle“ nur Vollbürger), Absicht. Beschreibung der Haltung ohne Begründung = 0.", "„Aristoteles will Demokratie und Oligarchie vergleichen“ + Beleg Z.25f. = 1; „Aristoteles beschreibt die Demokratie“ = 0"],
    ["Kontext\n6 P", "Politische Strukturen 3 P (je erklärte Institution 1 P, höchstens 3), gesellschaftliche Strukturen 2 P (Bürgerrecht und Ausschlüsse 1 P, Tagegeld 1 P), zeitliche Einordnung 1 P. Nur genannt, nicht erklärt = 0.", "„Es gab einen Rat.“ = 0. „Der Rat der 500 bereitete die Beschlüsse der Volksversammlung vor und wurde per Los besetzt.“ = 1"],
    ["Urteil\n2 + 2 P", "Quelle und Kontext beide im Urteil genutzt: 2 P, nur eines: 1 P. Eindeutiges, begründetes Urteil zur Themenfrage: 2 P, ohne Begründung oder mit Widerspruch: 1 P.", "Teilurteil („teilweise ein Vorbild“) ist gleichwertig, wenn begründet"],
    ["Argumente\n3 × 2 P", "2 P: Behauptung + Begründung + Bezug zur Themenfrage (mit Beleg aus Quelle oder Kontext). Nur genannt: 1 P. Ohne Bezug zur Themenfrage: 0. Für 6 P mindestens ein Pro und ein Contra, sonst höchstens 4 P. Wiederholungen zählen einmal.", "„Frauen waren ausgeschlossen.“ = 1. „… , daher widerspricht das der heutigen Gleichberechtigung.“ = 2"],
  ].map(r => new TableRow({ cantSplit: true, children: r.map((x, i) => cell(x.split("\n").map((l, k) => p(t(l, { size: 17, bold: i === 0 && k === 0 }), { after: 20 })), [1900, 5200, 3106][i])) })),
];
const mk = (rs, w, cols) => new Table({ width: { size: w || 10206, type: WidthType.DXA }, columnWidths: cols || G, rows: rs });
const doc = new Document({
  styles: { default: { document: { run: { font: "Arial", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 850, right: 850 } } },
    children: [
      p(t("Nachschreibklausur Geschichte · Erwartungshorizont", { size: 16, color: "5B6B8C" }), { after: 20 }),
      p(t("Die attische Demokratie – gutes Vorbild für heutige Zeiten?", { bold: true, size: 22 }), { after: 40 }),
      p(t("Bewerten Sie unter der oben genannten Themenfrage die Position des Verfassers, indem Sie das Material analysieren und die Position des Verfassers herausarbeiten (Aufgabe 1), die wesentlichen politischen und gesellschaftlichen Strukturen der attischen Demokratie erläutern (Aufgabe 2) und auf dieser Basis ein begründetes Urteil zur Themenfrage formulieren (Aufgabe 3).", { size: 16, italics: true }), { after: 80 }),
      p(t("Name:", { size: 20 }), { after: 120 }), mk(rows1),
      new Paragraph({ children: [new PageBreak()] }), p(t("Name:", { size: 20 }), { after: 200 }), mk(page2),
      new Paragraph({ children: [new PageBreak()] }),
      p(t("Bewertungshinweise zum EWH (Punktestufen)", { bold: true, size: 24 }), { after: 80 }),
      mk(page3, 10206, [1900, 5200, 3106]),
      p(t("Hinweise für die Lehrkraft: Zeilenangaben nach der Nummerierung auf M1 (Z.1 = „Grundlage der demokratischen Staatsform …“). Im Einleitungstext von M1 steht „Vom Staat der Athener“, die Quellenangabe nennt die „Politiká“; beide Angaben als Titel akzeptieren. Aufgabe 1 entspricht AFB I und (D), Aufgabe 2 dem historischen Kontext, Aufgabe 3 AFB III. Halbpunkte je Kriterium sind möglich, die Summe je AFB wird abgerundet. Notenschlüssel: siehe Notenschluessel_AFB (38 Punkte).", { size: 16, color: "5B6B8C" }), { before: 100 }),
    ],
  }],
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync(path.join(__dirname, "..", "EWH_Nachschreiber_Attische_Demokratie.docx"), b); console.log("ok"); });
