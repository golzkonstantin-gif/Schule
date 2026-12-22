// Sequenzplanung Geschichte 11, Januar 2027 (letzte 4 Wochen des Halbjahres): Peloponnesischer Krieg – Präsentationen in Kleingruppen, mit Reflexion.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const { C, p, h, table } = require("./lib.js");
const OUT = process.argv[2];
const W = 9638;
const L = t => p("–  " + t, { size: 19, after: 30 });
const children = [
  p("GESCHICHTE · KLASSE 11 · SEQUENZPLANUNG · JANUAR 2027", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: "Der Peloponnesische Krieg – Ende der Demokratie?", font: "Cambria", bold: true, size: 34, color: C.dark })], spacing: { after: 120 } }),

  h("1  Rahmen und Annahmen"),
  table(W, [2400, 7238], null, [
    ["Zeitraum", "Mo 4.1. bis Mi 27.1.2027: 4 Einzelstunden (Mo, 45 Min.) + 4 Doppelstunden (Mi, 90 Min.) = 8 Termine, rund 9 Unterrichtsstunden. Annahme: Wochenrhythmus wie im Dezember, keine Ausfälle – bitte prüfen."],
    ["Lerngruppe", "14 Schüler; aktiv bei konkreten Aufträgen, träge bei Wartezeit und viel Gespräch. Quellenkritik (TATTEA, Sachurteil 4a, Glaubwürdigkeit bepunkten) ist frisch geübt."],
    ["Vorhaben der Lehrkraft", "Präsentationen zum Peloponnesischen Krieg in Kleingruppen bis Ende Januar (Reihenplan 29.11.)."],
    ["Lehrplan", "BM 2 „Demokratie am Beispiel der attischen Polis“ – deshalb nicht nur Kriegsgeschichte, sondern die Frage, was der Krieg mit der Demokratie macht."],
  ], { firstFill: true, size: 19 }),

  h("2  Leitfrage und Ziel der Sequenz"),
  p("**Leitfrage:** Hat der Peloponnesische Krieg die athenische Demokratie zerstört?", { size: 21 }),
  p("**Reihenziel:** Ich kann mit Quellen und Darstellungen erklären, wie der Krieg die athenische Demokratie verändert hat, und dazu ein begründetes Sach- und Werturteil formulieren.", { size: 19 }),
  p("**Warum diese Leitfrage?** Sie bindet die Präsentationen an das Basismodul (Demokratie) und macht jede Gruppe zu einem **Puzzleteil**: Jede beantwortet einen Teil der Leitfrage, erst alle zusammen ergeben das Urteil (Puzzle-Prinzip über die ganze Sequenz). Zugleich wird die Quellenkritik weitergeführt: Unsere Hauptquelle ist Thukydides – ein Athener.", { size: 19 }),

  h("3  Gruppen und Themen (4 Gruppen à 3–4)"),
  table(W, [1900, 3700, 4038], ["Gruppe", "Thema und Teilfrage", "Kern und Quellen (Auswahl)"], [
    ["1  Ursachen (431)", "Wer trägt die Schuld am Krieg?", "Attischer Seebund und Peloponnesischer Bund; Thukydides 1,23: „wahrster Grund“ = Furcht Spartas vor Athens Macht"],
    ["2  Perikles und die Pest (431–429)", "Wie verkraftet eine Demokratie Krieg und Seuche?", "Strategie hinter den Mauern; Pest in Athen (Thuk. 2,47–53): Verfall der Ordnung; Perikles abgesetzt und wiedergewählt"],
    ["3  Macht vor Recht (416)", "Wird die Demokratie selbst zum Tyrannen?", "Melierdialog (Thuk. 5,84–116); Seebund als Herrschaft über Bundesgenossen"],
    ["4  Sizilien und Niederlage (415–404)", "Hat der Krieg die Demokratie gestürzt?", "Sizilische Expedition, Alkibiades; oligarchischer Umsturz 411; Kapitulation 404, die „Dreißig“, Wiederherstellung der Demokratie 403"],
  ], { size: 17 }),
  p("Jede Gruppe: (a) Teilantwort auf die Leitfrage, (b) **eine Quellenstelle** mit Glaubwürdigkeits-Check (Raster aus der Bepunkten-Stunde), (c) eine **Aktivierungsaufgabe** für die Klasse (5 Min.), (d) eine Ergebniszeile für das gemeinsame Tafelbild.", { size: 19, before: 60 }),
  p("Material wird gestellt (Materialpakete: Lehrbuchauszug + 1–2 Quellenauszüge je Gruppe) – keine freie Internetrecherche.", { size: 18, italics: true, color: C.muted }),

  h("4  Stundenübersicht"),
  table(W, [1150, 750, 3500, 1900, 2338], ["Termin", "Typ", "Thema · Schwerpunkt", "Ergebnis (Zwischenprodukt)", "Hinweis"], [
    ["Mo 4.1.", "ES", "Überblick: Athen gegen Sparta 431–404 (Karte, Bündnisse, Zeitleiste) · **Wissen**. Leitfrage einführen, Gruppen und Themen verteilen.", "Zeitleiste im Heft; Gruppen stehen", "Wiederholung: Athen und Sparta im Vergleich (stummes Schaubild)"],
    ["Mi 6.1.", "DS", "Eine Präsentation planen · **Methode**. Bewertungsraster als Zielbild; Lehrkraft macht eine 5-Min.-Präsentation vor; Arbeitsphase 1: lesen, Teilantwort finden, Quelle bepunkten.", "Gliederung + bepunktete Quellenstelle (Abgabe)", "Vormachen nach DI; Checkpoint durch die Lehrkraft"],
    ["Mo 11.1.", "ES", "Arbeitsphase 2: Folien/Handout, Aktivierungsaufgabe entwerfen.", "Aktivierungsaufgabe mit Lösung (Abgabe)", "Lehrkraft-Rückmeldung je Gruppe (5 Min.)"],
    ["Mi 13.1.", "DS", "Arbeitsphase 3 (45) · Generalprobe vor einer Partnergruppe (45) mit Prüfauftrag für die Zuhörer: „Welche Teilantwort? Welcher Beleg?“", "fertige Präsentation", "letzte Korrekturen"],
    ["Mo 18.1.", "ES", "Präsentation Gruppe 1 (20) + Aktivierung (10) + Eintrag ins Leitfragen-Tafelbild (5) + Sicherung (10).", "Zeile 1 im Tafelbild", "Zuhörer mit Beobachtungsauftrag"],
    ["Mi 20.1.", "DS", "Präsentationen Gruppe 2 und 3, je mit Aktivierung und Tafelbild-Zeile.", "Zeilen 2 und 3", "Pause zwischen den Gruppen"],
    ["Mo 25.1.", "ES", "Präsentation Gruppe 4 · Puffer für Ausfälle.", "Zeile 4", "Puffer, falls ein Termin ausfällt"],
    ["Mi 27.1.", "DS", "Synthese: Puzzle der Leitfrage zusammensetzen · Urteil schriftlich (Sach- und Werturteil, Klausurformat) · Rückblick aufs Halbjahr.", "Urteil im Heft", "Auswerten nie streichen"],
  ], { size: 16 }),

  h("5  Leistungsbewertung (Vorschlag)"),
  p("Raster als Zielbild ab Mi 6.1. (keine Selbsteinschätzung der Schüler, Rückmeldung durch die Lehrkraft):", { size: 19 }),
  table(W, [3000, 1200, 5438], ["Kriterium", "Anteil", "Woran erkennbar"], [
    ["Inhalt und Leitfragenbezug", "35 %", "sachlich richtig; klare Teilantwort auf die Leitfrage"],
    ["Quellenarbeit", "25 %", "Quellenstelle mit TATTEA und begründetem Glaubwürdigkeits-Urteil"],
    ["Vortrag und Medien", "20 %", "frei, verständlich, Folien mit wenig Text"],
    ["Aktivierung der Klasse", "20 %", "Aufgabe für alle, Lösung, zeitlich im Rahmen"],
  ], { size: 17 }),
  p("Einzelnote: jede Person trägt einen eigenen Teil vor und beantwortet eine Rückfrage der Lehrkraft.", { size: 18, before: 40 }),

  h("6  Reflexion: Chancen"),
  L("**Roter Faden statt Referatsreihe:** Die Leitfrage macht aus vier Präsentationen ein Puzzle; die Synthese am 27.1. sichert das Ganze."),
  L("**Kompetenzen werden angewendet,** nicht neu gelernt: TATTEA, Glaubwürdigkeit, Sach- und Werturteil – jetzt an neuen Quellen (Thukydides als Athener)."),
  L("**Demokratie unter Druck** ist inhaltlich ergiebig (Pest, Melier, Oligarchie 411/404) und anschlussfähig an Gegenwartsfragen – ohne erzwungenen Gegenwartsbezug."),
  L("**Selbstständigkeit und Notenbasis** zum Halbjahresende; Schüler, die schriftlich schwächer sind, können mündlich zeigen, was sie können."),
  L("**Puffer am 25.1.** fängt einen Ausfall ab, ohne die Synthese zu gefährden."),

  h("7  Reflexion: Risiken und Gegenmaßnahmen"),
  table(W, [3500, 6138], ["Risiko", "Gegenmaßnahme"], [
    ["**Leerlauf in drei Arbeitsphasen** (Klasse träge bei offener Zeit)", "jede Phase mit Zwischenprodukt und Abgabe (Gliederung, Aufgabe, Generalprobe); Lehrkraft-Checkpoints mit Uhrzeit"],
    ["**Passive Zuhörer** bei vier Präsentationen", "Beobachtungsauftrag für alle, Aktivierungsaufgabe jeder Gruppe, Leitfragen-Tafelbild füllt jeder mit"],
    ["**Wissen hängt an der Qualität der Gruppen**", "Materialpakete statt freier Recherche; Lehrkraft prüft die Gliederung am 6.1.; Lösungsfolie/Ergänzung nach jeder Präsentation"],
    ["**Notenschluss vor dem 27.1.?** Präsentationen ab 18.1. könnten zu spät für die Halbjahresnote kommen", "Termin der Zeugniskonferenz klären; notfalls Präsentationen eine Woche früher (nur zwei Arbeitsphasen)"],
    ["**Monotonie:** viermal dasselbe Format hintereinander", "Präsentationen auf drei Termine verteilt, jede mit anderer Aktivierung; Synthese als Schreibaufgabe"],
    ["**Thukydides ist schwer** (Melierdialog, Pestbericht)", "kurze Auszüge mit Zeilennummern, Einleitung zum Verfasser; Gruppen 3 und 4 an stärkere Leser"],
    ["**Ausfall einzelner Schüler** (Krankheit im Januar)", "jede Person kennt die ganze Präsentation der Gruppe; Puffer 25.1."],
  ], { size: 17 }),

  h("8  Kritik am eigenen Entwurf"),
  L("**Verhältnis Vorbereitung – Ertrag:** Drei von acht Terminen sind Arbeitsphasen. Das ist viel Zeit für vier Teilantworten. Alternative: zwei Arbeitsphasen und eine zusätzliche Inhaltsstunde (z. B. Überblick über den Kriegsverlauf durch die Lehrkraft)."),
  L("**Stundentypen weichen ab:** Die Regel „ES = Inhalt, DS = Methode“ gilt in den Arbeitsphasen nur locker. Das ist vertretbar, weil die Präsentation selbst die Methode ist, sollte aber bewusst entschieden werden."),
  L("**Offene Baustellen bleiben liegen:** Die Bepunkten-Stunde und der Film „300“ (falls nicht gezeigt) haben in dieser Planung keinen Platz – sie müssten am 4.1. oder 25.1. untergebracht werden."),
  L("**Das Urteil am 27.1. ist anspruchsvoll:** Nach vier fremden Präsentationen fehlt manchen das Detailwissen. Deshalb das Tafelbild als Grundlage und Satzanfänge nur gezielt."),

  h("9  Offene Fragen an dich"),
  L("Wann ist Notenschluss bzw. Zeugniskonferenz?"),
  L("Haben die Bepunkten-Stunde und der Film „300“ vor den Ferien stattgefunden?"),
  L("Stimmen die Termine (Mo ES, Mi DS) im Januar – gibt es Ausfälle (Prüfungen, Konferenzen, Wandertag)?"),
  L("Soll die Präsentation benotet werden, und wenn ja, mit welchem Gewicht?"),
];
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
