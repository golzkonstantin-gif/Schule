// Handreichung Sparta (Fassung 7.12., Oberstufen-Anspruch): Kopf mit Schwerpunkt, Druckliste, Verlauf nach AVIVA mit Warum-Zeilen und Gelenksätzen, Erwartungshorizont mit Mustern.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const { C, p, h, table } = require("../../Probeklausur_PseudoXenophon/quellcode/lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const W = 9638;
const children = [
  p("GESCHICHTE · KLASSE 11 · HANDREICHUNG · EINZELSTUNDE (45 MIN.)", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: D.titel, font: "Cambria", bold: true, size: 34, color: C.dark })], spacing: { after: 120 } }),
  table(W, [2200, 7438], null, [
    ["Schwerpunkt", D.schwerpunkt],
    ["Ziel", D.ziel],
    ["Prüfaufgabe", "Aufgabe 3: " + D.fragen[2][0] + " (Sachurteil, schriftlich)"],
    ["Mindestziel", "Aufgaben 1 und 2 schriftlich im Heft."],
    ["Beitrag zur Reihe", "Grundlage für den Vergleich Athen–Sparta (Doppelstunde). Der Hinweis, dass fast alle Nachrichten über Sparta von Nicht-Spartanern stammen (Z. 42–45), leitet zur Quellenkritik über."],
  ], { firstFill: true, size: 19 }),
  h("Was gegenüber der ersten Fassung geändert ist (Rückmeldung aus Deutsch 11, 7.12.)"),
  p("Text sprachlich auf Oberstufenniveau, ohne Begriffsleiste · statt 8 W-Fragen drei Aufgaben mit Operatoren (beschreiben – erläutern – beurteilen), schriftlich in ganzen Sätzen · keine „Fertig?“-Zusätze · Verlaufsfolie mit Gelenksatz bei jedem Wechsel · vor jeder Arbeitsphase Aufgabenverständnis sichern („Was macht ihr als Erstes? Was steht am Ende im Heft?“). Das stumme Schaubild bleibt für die Doppelstunde.", { size: 19 }),
  h("Drucken"),
  p("–  **Text_und_Aufgaben_Sparta** (A4 doppelseitig: vorne Darstellung, 45 Zeilen; hinten drei Aufgaben und Operatoren) – 1 pro Schüler. Ergebnisse im Heft.", { size: 19 }),
  p("–  **Hilfen_Lehrkraft_Sparta** und **Erwartungshorizont_Sparta** – nur für dich.", { size: 19 }),
  h("Verlauf"),
  table(W, [800, 1500, 4338, 2200, 800], ["Min.", "Phase", "Ablauf und Ansage", "Warum?", "Folie"], [
    ["0–1", "A Ankommen", "Ziel und Verlauf: „Heute schreibt ihr – vom Beschreiben übers Erläutern zum Beurteilen.“", "Transparenz; Schwerpunkt klar", "1–2"],
    ["1–2", "V Vorwissen", "„Das ist aber spartanisch!“ – Was meint man damit, was wisst ihr schon?", "an Vorstellungen anknüpfen", "3"],
    ["2–4", "I Informieren", "Karte: Lakonien, Messenien, Athen ca. 150 km; Seemacht – Landmacht.", "regionale Einordnung (direkt)", "4"],
    ["4–15", "V Verarbeiten", "Verlaufsfolie + Gelenksatz; Aufgabenverständnis sichern; Aufgabe 1 (lesen und beschreiben).", "Grundlage sichern, zusammenhängend schreiben", "5–6"],
    ["15–19", "V Verarbeiten", "Zwei Beschreibungen vorlesen, Ergänzungen im Gespräch, Lösungsfolie.", "Sicherung", "7"],
    ["19–32", "V Verarbeiten", "Verlaufsfolie + Gelenksatz; Aufgabe 2 (erläutern, 8 Min.); zwei vorlesen, prüfen (‚weil‘? Beleg?), Muster.", "Zusammenhang herstellen (AFB II)", "8–11"],
    ["32–43", "A Auswerten", "Verlaufsfolie + Gelenksatz; Aufgabe 3 (beurteilen, 7 Min.); zwei vorlesen, prüfen, Muster.", "Prüfaufgabe des Ziels (AFB III); nie streichen", "12–15"],
    ["43–45", "A Auswerten", "Ziel erreicht? Ausblick auf die Doppelstunde Athen–Sparta.", "Rückbezug, Gelenk zur Reihe", "16"],
  ], { size: 17 }),
  p("Bei Zeitnot: Aufgabe 2 nur zwei Sätze, Besprechung nur über das Muster. Aufgabe 3 bleibt.", { size: 18, italics: true, color: C.muted, before: 80 }),
  h("Erwartungshorizont"),
  table(W, [2600, 1500, 5538], ["Aufgabe", "Zeilen", "Erwartung"], D.fragen.map(([a, z, e, , , , , afb]) => [a + " (AFB " + afb + ")", z, e]), { size: 17 }),
  h("Muster"),
  ...D.muster.map((m, i) => p("**Aufgabe " + (i + 1) + ":** " + m, { size: 19, after: 100 })),
];
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
