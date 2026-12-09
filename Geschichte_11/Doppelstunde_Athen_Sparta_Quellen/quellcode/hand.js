// Handreichung Doppelstunde „Athen und Sparta – wem können wir trauen?“: Kopf, Bezug zum Log, Begriffe, Druckliste, Gruppeneinteilung, Verlauf nach AVIVA, Tafelskizze, Erwartungen, Argumente.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const { C, p, h, table } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const W = 9638;
const children = [
  p("GESCHICHTE · KLASSE 11 · HANDREICHUNG · DOPPELSTUNDE (90 MIN.) · MI 9.12.", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: D.titel, font: "Cambria", bold: true, size: 34, color: C.dark })], spacing: { after: 120 } }),
  table(W, [2200, 7438], null, [
    ["Schwerpunkt", D.schwerpunkt],
    ["Ziel", D.ziel],
    ["Prüfaufgabe", "Abschluss (Folie 18): „" + D.abschluss + "“ – „Ich rate dir, …, weil …“"],
    ["Mindestziel", "Expertenkarte mit Sachurteil c) in Sätzen, vollständige Tabelle, gemeinsames Urteil (Pflicht) und Abschlussaufgabe im Heft."],
    ["Beitrag zur Reihe", "Vertieft Sparta (ES 7.12.) und Athen quellengestützt (Doppelstunde = Methode) und bereitet die Präsentationen zum Peloponnesischen Krieg vor, deren Hauptquelle ein Athener ist (Thukydides)."],
    ["Bezug zum Log", "Sparta-Stunde „lief top“ → gleiche Steuerung (Verlaufsfolie, Gelenksatz, Aufgabenverständnis), aber anderes Format (Gruppenpuzzle). Operator vor jeder Aufgabe erklären (Folien 10, 12). Offene Baustelle „Schritte 3 und 4 vertiefen“ → Schritt 4a. TATTEA als Prüfraster statt W-Fragen. Überarbeitung 8.12.: Abgleich der Quellen untereinander statt mit dem Sparta-Text (der beruht selbst auf diesen Quellen), gemeinsames Urteil als Pflicht, kürzeres Informieren, Urteile in ganzen Sätzen."],
  ], { firstFill: true, size: 19 }),
  h("Vorausgesetzte Begriffe"),
  p("**Gesichert:** TATTEA, Sachurteil · Spartiaten, Periöken, Heloten, Ephoren, Gerusia, agoge, Syssitien, Landlos · Athen: Diäten, Strategen, Metöken, Theten. **Neu, auf dem Blatt erklärt:** Lykurg, Lakedaimonier (Einleitung), Krypteia (im Text B). **Neu, mündlich zu Folie 5:** Tatsache – Wertung, unabhängige Quelle (im Gelenksatz zu Folie 11).", { size: 19 }),
  p("**Moderation:** Alles, was du sagst und tust, steht wörtlich in den Folien-Notizen, immer gleich gegliedert (ZEIT – SAGEN – TUN – FRAGEN – WARNUNG – ÜBERGANG). Tipp: In PowerPoint als „Notizenseiten“ drucken = Moderationsfahrplan.", { size: 19, before: 80 }),
  p("**Folien:** je Phase eine Folie „Jetzt – Am Ende – Danach“ (Folien 2, 4, 9, 11, 13), dazu nur Inhalts- und Lösungsfolien; Gelenksätze und Ansagen stehen in den Notizen.", { size: 19, before: 80 }),
  h("Drucken"),
  p("–  **Quellen_Expertengruppen** (4 Seiten, je eine Quelle, einseitig): A 3×, B 4×, C 3×, D 4× (+ je 1 für dich) – jeder bekommt nur seine Quelle.", { size: 19 }),
  p("–  **Expertenkarten** (A4 quer, schneiden): Seite 1 (A | B) 4×, Seite 2 (C | D) 4×.", { size: 19 }),
  p("–  **Tabelle_Stammgruppe** (A4 quer) 14×.", { size: 19 }),
  p("–  **Schaubild_Sparta_Schnipsel** (aus Stunde_Sparta, 2 × A5 quer pro A4) 7× drucken und in der Mitte durchschneiden – die Schüler kleben das korrigierte Schaubild ins Heft.", { size: 19 }),
  p("–  **Tabelle_Stammgruppe_Loesung** nur für dich: ausgefülltes Raster mit Zeilen und Muster-Urteil – Erwartung für die Gruppenarbeit.", { size: 19 }),
  p("–  **Quellen_markiert_Lehrkraft** nur für dich: alle vier Quellen mit Markierung (blau unterstrichen = Aussage, rote Wellenlinie = Wertung) und Hinweis auf Lücken – zum Mitlesen beim Umhergehen.", { size: 19 }),
  p("–  **Hilfeblatt_Lehrkraft** nur für dich. Pseudo-Xenophon haben die Schüler im Hefter (Probeklausur); evtl. ein paar Kopien von Quelle_PseudoXenophon.", { size: 19 }),
  p("**Quellentexte:** eigene Übersetzung nach dem griechischen Text, gekürzt – vor dem Druck bitte mit einer Schulausgabe oder einem Quellenband abgleichen.", { size: 18, italics: true, color: C.muted, before: 60 }),
  h("Sitzordnung und Verteilung (14 Schüler)"),
  p("**Ablauf:** Jeder bearbeitet **allein** eine Quelle und bringt sie dann in seine **Gruppe** ein, wo die Gruppe gemeinsam urteilt (Gruppenpuzzle ohne Expertenrunde). Kein Umsetzen, wenig Leerlauf; das Verständnis der schweren Texte sicherst du beim Umhergehen (zuerst B und D) und durch die Doppelbesetzung von B und D.", { size: 18 }),
  table(W, [2000, 2500, 5138], ["Tisch", "Quellen", "Hinweis"], [
    ["Gruppe 1 (5)", "A, B, B, C, D", "zwei Plutarch-Leser"],
    ["Gruppe 2 (5)", "A, B, C, D, D", "zwei Aristoteles-Leser"],
    ["Gruppe 3 (4)", "A, B, C, D", "B und D hier ohne zweiten Leser – früh prüfen"],
  ], { size: 18 }),
  table(W, [2400, 7238], ["Quelle", "Hinweis für dein Umhergehen"], [
    ["A Xenophon", "mittlerer Text; das stärkste Argument ist das Schweigen (Heloten fehlen) – Impuls „Wer fehlt?“"],
    ["B Plutarch", "schwer (Abstand, eigene Meinung erkennen) – stärkere Leser"],
    ["C Perikles-Rede", "mittel; „jene“ = Spartaner, Zusatz 1,22 wichtig"],
    ["D Aristoteles", "schwer und dicht – stärkere Leser"],
  ], { size: 18 }),
  p("**Verteilung per Los (Entscheidung der Lehrkraft):** 14 Lose mit Buchstabe und Tisch: A1, A2, A3 · B1, B1, B2, B3 · C1, C2, C3 · D1, D2, D2, D3. Jeder zieht beim Hereinkommen, setzt sich an seinen Tisch und bekommt dort Quellenblatt und Expertenkarte (Stapel je Tisch vorbereiten). Tische vor der Stunde stellen und nummerieren. Weil gelost wird, beim Umhergehen zuerst prüfen, wer B und D hat – vor allem an Tisch 3.", { size: 18, before: 60 }),
  h("Verlauf"),
  table(W, [850, 1400, 4588, 2000, 800], ["Min.", "Phase", "Ablauf und Ansage", "Warum?", "Folie"], [
    ["0–3", "A Ankommen", "Ziel und Leitfrage: „Heute übt ihr einen Klausurteil: das Sachurteil zur Glaubwürdigkeit. Ihr schreibt drei Urteile.“", "Transparenz, Schwerpunkt", "1"],
    ["3–10", "V Vorwissen", "Stummes Schaubild Sparta aus dem Gedächtnis (5 Min.), Selbstkorrektur, Stichproben.", "Wissens-Check: ohne Sachwissen kein Blick für Lücken und Überzeichnung", "2–3"],
    ["10–19", "I Informieren (direkt)", "Phasenfolie · Daumenabfrage (Strichliste an der Tafel) · TATTEA als Werkzeug mit Tatsache/Wertung · Modell an Pseudo-Xenophon in drei Schritten (wer schreibt? – was glaube ich? – Urteil) · 2 Prüffragen.", "Modellieren vor der offenen Phase; Warnung: „Parteiisch heißt nicht wertlos.“", "4–8"],
    ["19–39", "V Verarbeiten (allein)", "Phasenfolie · Aufgabenverständnis · Operatoren a)–c) erklären (2) · lesen und markieren (7) · Expertenkarte allein, c) in Sätzen (11). Du gehst herum, zuerst zu B und D, Check-Frage.", "Jeder erarbeitet selbst eine Quelle; dein Check sichert das Verständnis", "9–10"],
    ["39–48", "V Verarbeiten (Gruppe)", "Vorstellen je 2 Min. (A–D), Tabelle füllen, je Quelle eine Rückfrage „Tatsache oder Wertung?“.", "Puzzle: alle Teile zusammentragen; Zuhörer aktiv", "11"],
    ["48–62", "V Verarbeiten (Gruppe)", "Merksatz „" + D.merksatz + "“ · gemeinsames Urteil (Pflicht): „" + D.urteil + "“ – jeder schreibt in ganzen Sätzen.", "Synthese: Erst alle Quellen zusammen zeigen, was gesichert ist", "12"],
    ["62–65", "A Auswerten", "Phasenfolie + Gelenksatz · Gruppen gleichen ihre Tabelle mit den Lösungsfolien ab und ergänzen.", "Sicherung: das vollständige Puzzle", "13–15"],
    ["65–69", "A Auswerten", "Eine Gruppe liest ihr Urteil vor, die anderen vergleichen; dann Muster.", "Lösungsfolie zum Urteil", "16"],
    ["69–72", "A Auswerten", "Auflösung der Daumenabfrage (Strichliste!) und Aha; der Sparta-Text als Ergebnis der Forschung.", "Aha-Moment, Rückbezug Leitfrage", "17"],
    ["72–82", "A Auswerten", "Abschlussaufgabe allein (7), zwei vorlesen und würdigen (4).", "Zielcheck: Position – Sachargument – „weil“", "18"],
    ["82–90", "A Auswerten", "Ziel erreicht? Ausblick Präsentationen. 6 Min. Puffer.", "Rückbezug, Gelenk zur Reihe", "1"],
  ], { size: 17 }),
  p("**Bei Zeitnot (nie das Urteil oder das Auswerten):** 1) Modell nur Stelle 1 + Musterurteil. 2) Vorstellen nur Bild und Urteil. 3) Urteils-Muster nur zeigen, nicht vorlesen lassen.", { size: 18, before: 80 }),
  h("Lösung der Tabelle (auch: Tabelle_Stammgruppe_Loesung)"),
  table(W, [1500, 2900, 2500, 2738], ["Quelle", "Verfasser (TATTEA)", "Bild", "Glaubwürdig?"], Object.entries(D.tafel).map(([k, r]) => [k + " " + D.QUELLEN[k].kurz, ...r]), { size: 17 }),
  p("An der Tafel nur: Strichliste der Daumenabfrage (Athener / Philosoph / 500 Jahre später).", { size: 17, italics: true, color: C.muted, before: 40 }),
  h("Gemeinsames Urteil – Erwartung"),
  p("**Aussage:** „" + D.urteil + "“ – erwartet wird ein differenziertes „teilweise“. Mögliche Argumente:", { size: 19 }),
  ...D.urteilArgumente.map(a => p("–  " + a, { size: 19, after: 30 })),
  p("**Muster (Folie 16):** " + D.urteilMuster.join(" "), { size: 19, before: 60 }),
  h("Abschlussaufgabe – mögliche Argumente"),
  ...D.argumente.map(a => p("–  " + a, { size: 19, after: 30 })),
  h("Modell (Folien 6–8) – Musterurteil"),
  p(D.modell.urteil.join(" "), { size: 19 }),
  p("Erwartungen zu den Expertenkarten, Stolpersteine und gestufte Hilfen: siehe **Hilfeblatt_Lehrkraft**.", { size: 18, italics: true, color: C.muted, before: 80 }),
];
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
