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
    ["Prüfaufgabe", "Abschluss (Folie 30): „" + D.abschluss + "“ – „Ich rate dir, …, weil …“"],
    ["Mindestziel", "Expertenkarte mit Aufgabe c), vollständige Tabelle in der Stammgruppe, Abschlussaufgabe geschrieben. * = gemeinsames Gruppenurteil."],
    ["Beitrag zur Reihe", "Vertieft Sparta (ES 7.12.) und Athen quellengestützt (Doppelstunde = Methode) und bereitet die Präsentationen zum Peloponnesischen Krieg vor, deren Hauptquelle ein Athener ist (Thukydides)."],
    ["Bezug zum Log", "Sparta-Stunde „lief top“ → gleiche Steuerung (Verlaufsfolie, Gelenksatz, Aufgabenverständnis), aber anderes Format (Gruppenpuzzle). Operator vor jeder Aufgabe erklären (Folien 21–23). Offene Baustelle „Schritte 3 und 4 vertiefen“ → Schritt 4a. TATTEA als Prüfraster statt W-Fragen (Entscheidung 8.12.)."],
  ], { firstFill: true, size: 19 }),
  h("Vorausgesetzte Begriffe"),
  p("**Gesichert:** TATTEA, Sachurteil · Spartiaten, Periöken, Heloten, Ephoren, Gerusia, agoge, Syssitien, Landlos · Athen: Diäten, Losverfahren, Strategen, Metöken, Theten. **Neu, auf dem Blatt erklärt:** Lykurg, Lakedaimonier (Einleitung), Krypteia (im Text B). **Neu, Begriffsfolie 9:** Glaubwürdigkeit, Tatsache – Wertung.", { size: 19 }),
  h("Drucken"),
  p("–  **Quellen_Expertengruppen** (4 Seiten, je eine Quelle, einseitig): A 3×, B 4×, C 3×, D 4× (+ je 1 für dich).", { size: 19 }),
  p("–  **Expertenkarten** (A4 quer, schneiden): Seite 1 (A | B) 4×, Seite 2 (C | D) 4×.", { size: 19 }),
  p("–  **Tabelle_Stammgruppe** (A4 quer) 14×.", { size: 19 }),
  p("–  **Mitbringen lassen:** Text_und_Aufgaben_Sparta (alle) und Text_und_Fragen_Athen (Gruppe C) – zum Nachprüfen der Tatsachen in Aufgabe c). Ein paar Ersatzkopien bereithalten.", { size: 19 }),
  p("–  **Schaubild_Sparta_stumm** (aus Stunde_Sparta) 14×.", { size: 19 }),
  p("–  **Hilfeblatt_Lehrkraft** nur für dich. Pseudo-Xenophon haben die Schüler im Hefter (Probeklausur); evtl. ein paar Kopien von Quelle_PseudoXenophon.", { size: 19 }),
  p("**Quellentexte:** eigene Übersetzung nach dem griechischen Text, gekürzt – vor dem Druck bitte mit einer Schulausgabe oder einem Quellenband abgleichen.", { size: 18, italics: true, color: C.muted, before: 60 }),
  h("Gruppeneinteilung (14 Schüler)"),
  table(W, [2400, 1300, 5938], ["Expertengruppe", "Personen", "Hinweis"], [
    ["A Xenophon", "3", "mittlerer Text; geeignet für schwächere Leser"],
    ["B Plutarch", "4", "schwer (Abstand, eigene Meinung erkennen) – stärkere Leser"],
    ["C Perikles-Rede", "3", "mittel; „jene“ = Spartaner, Zusatz 1,22 wichtig"],
    ["D Aristoteles", "4", "schwer und dicht – stärkere Leser"],
  ], { size: 18 }),
  p("Durchzählen in der Expertengruppe 1 – 2 – 3; die vierte Person in B zählt „1“, in D „2“. → **Stammgruppe 1:** A, B, B, C, D · **2:** A, B, C, D, D · **3:** A, B, C, D. Beim Expertencheck in B und D die Person prüfen, die allein in Stammgruppe 3 geht.", { size: 18, before: 60 }),
  h("Verlauf"),
  table(W, [850, 1400, 4588, 2000, 800], ["Min.", "Phase", "Ablauf und Ansage", "Warum?", "Folie"], [
    ["0–3", "A Ankommen", "Ziel und Leitfrage: „Heute übt ihr einen Klausurteil: das Sachurteil zur Glaubwürdigkeit.“", "Transparenz, Schwerpunkt", "1–2"],
    ["3–13", "V Vorwissen", "Stummes Schaubild Sparta aus dem Gedächtnis (5 Min.), Selbstkorrektur, Stichproben; drei Falschbehauptungen zu Athen.", "Wissens-Check: Sachwissen ist der Maßstab für die Quellen", "3–6"],
    ["13–25", "I Informieren (direkt)", "Verlaufsfolie + Gelenksatz · Daumenabfrage (Strichliste an der Tafel) · Begriffsfolie · TATTEA als Werkzeug · Modell an Pseudo-Xenophon laut gedacht · Musterurteil · Prüffragen mit Stichproben · Puzzle-Ablauf.", "Modellieren vor der offenen Phase; Warnung: „Parteiisch heißt nicht wertlos.“", "7–18"],
    ["25–45", "V Verarbeiten (Experten)", "Verlaufsfolie + Gelenksatz · Aufgabenverständnis · Operatoren a)–c) erklären · lesen und markieren (7) · Expertenkarte (9) · Expertencheck (4).", "Selbst erarbeiten; Check sichert, was in die Stammgruppe kommt", "19–23"],
    ["45–65", "V Verarbeiten (Stamm)", "Verlaufsfolie + Gelenksatz · Aufgabenverständnis · vorstellen je 3 Min., Tabelle füllen · * Gruppenurteil (8).", "Puzzle: erst alle Teile ergeben das Bild", "24–25"],
    ["65–72", "A Auswerten", "Verlaufsfolie + Gelenksatz · je Stammgruppe eine Zeile vom Platz, du trägst ins Tafelbild ein, alle prüfen; Lösungsfolien.", "Sicherung = Puzzle zusammensetzen", "26–28"],
    ["72–76", "A Auswerten", "Auflösung der Daumenabfrage (Strichliste!) und Aha.", "Aha-Moment, Rückbezug Leitfrage", "29"],
    ["76–89", "A Auswerten", "Abschlussaufgabe allein (10), zwei vorlesen und würdigen (3).", "Zielcheck: Position – Sachargument – „weil“", "30"],
    ["89–90", "A Auswerten", "Ziel erreicht? Ausblick Präsentationen.", "Rückbezug, Gelenk zur Reihe", "31"],
  ], { size: 17 }),
  p("**Bei Zeitnot:** 1) Gruppenurteil (*) streichen. 2) Falschbehauptungen Athen nur eine. 3) Modell nur Stelle 1 + Musterurteil. Auswerten bleibt immer.", { size: 18, before: 80 }),
  h("Tafelskizze (Puzzle)"),
  table(W, [1500, 2900, 2500, 2738], ["Quelle", "Verfasser (TATTEA)", "Bild", "Glaubwürdig?"], Object.entries(D.tafel).map(([k, r]) => [k + " " + D.QUELLEN[k].kurz, ...r]), { size: 17 }),
  p("Daneben: Strichliste der Daumenabfrage (Athener / Philosoph / 500 Jahre später).", { size: 17, italics: true, color: C.muted, before: 40 }),
  h("Gruppenurteil (*) – mehrere gute Antworten"),
  p("Am glaubwürdigsten meist **D Aristoteles** (Zahlen, Prüfabsicht) oder **A Xenophon** für die Tatsachen zur Erziehung (Augenzeuge); am wenigsten **B Plutarch** (500 Jahre, Vermutung) oder **C** als Bild Spartas (Lobrede, Gegenbild). Entscheidend ist die Begründung über Haltung, Abstand, Absicht und Tatsache/Wertung.", { size: 19 }),
  h("Abschlussaufgabe – mögliche Argumente"),
  ...D.argumente.map(a => p("–  " + a, { size: 19, after: 30 })),
  h("Modell (Folien 11–16) – Musterurteil"),
  p(D.modell.urteil.join(" "), { size: 19 }),
  p("Erwartungen zu den Expertenkarten, Stolpersteine und gestufte Hilfen: siehe **Hilfeblatt_Lehrkraft**.", { size: 18, italics: true, color: C.muted, before: 80 }),
];
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
