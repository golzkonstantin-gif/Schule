// Handreichung Doppelstunde „Wie demokratisch wurde Athen?“: Kopf, Druckliste, Verlauf nach AVIVA mit Warum-Zeilen, Hilfen, Musterschaubild, Lösung Vergleich, Stufen, Muster-Reflexion.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, ImageRun } = require("docx");
const { C, p, h, table } = require("../../Probeklausur_PseudoXenophon/quellcode/lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const W = 9638;
const children = [
  p("GESCHICHTE · KLASSE 11 · HANDREICHUNG · DOPPELSTUNDE (90 MIN.) · MI 2.12.", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: D.titel + " " + D.untertitel, font: "Cambria", bold: true, size: 30, color: C.dark })], spacing: { after: 120 } }),
  table(W, [2200, 7438], null, [
    ["Ziel", D.ziel],
    ["Prüfaufgabe", D.reflexion + " (Folie 16, 4–5 Sätze)"],
    ["Mindestziel", "eigenes Schaubild mit beschrifteten Pfeilen; Vergleichstabelle ausgefüllt."],
    ["Beitrag zur Reihe", "Schließt die Athener Demokratie ab (BM 2: Verfassungsschaubilder lesen und visualisieren). Der Vergleich mit Solon macht die Demokratisierung von 594 bis 462 sichtbar. Danach: Sparta (Mo), Vergleich Athen–Sparta (Mi)."],
  ], { firstFill: true, size: 19 }),
  h("Drucken"),
  p("–  **Arbeitsblatt_Verfassung** – 1 pro Schüler, doppelseitig: Seite 1 quer (Zeichenfläche), Seite 2 hoch (Solon + Tabelle). Beim Drucken an der kurzen Kante spiegeln.", { size: 19 }),
  p("–  Text vom Montag (**Text_und_Fragen_Athen**) – die Schüler bringen ihn mit; ein paar Exemplare als Reserve.", { size: 19 }),
  h("Verlauf"),
  table(W, [800, 1500, 4338, 2200, 800], ["Min.", "Phase", "Ablauf und Ansage", "Warum?", "Folie"], [
    ["0–3", "A Ankommen", "Ziel und Ablauf; Mindestziel.", "Transparenz (direkt)", "1–2"],
    ["3–10", "V Vorwissen", "Fünf Falschbehauptungen zum Montag allein berichtigen (Heft), Stichprobe, Lösung.", "Wissens-Check vor der Anwendung", "3–4"],
    ["10–22", "I Informieren", "So baut man ein Schaubild: Kästen (unten Basis, oben Ämter) – Pfeile mit Wort; Warnungen; Vormachen VV → Strategen „wählt“ laut denkend; Prüffragen.", "neue Methodenkompetenz → direkt, Modell vor der Übung", "5–7"],
    ["22–50", "V Verarbeiten", "Eigenes Schaubild allein (20 Min.), Partnercheck (5 Min.), Muster vergleichen und in anderer Farbe ergänzen.", "anwenden statt abschreiben: Text in Struktur übersetzen", "8–10"],
    ["50–55", "V Gelenk", "Solons Schaubild: 3 Prüffragen (Archont? Aufsicht? Wahl?).", "Vorwissen für den Vergleich aktivieren", "11"],
    ["55–72", "V Verarbeiten", "Vergleichstabelle zu zweit (12 Min.), Lösung.", "Veränderungen gezielt herausarbeiten", "12–14"],
    ["72–77", "I Informieren", "Stufen der Demokratisierung: Veränderungen den Reformern zuordnen.", "Ordnung und Überblick über die Reihe", "15"],
    ["77–90", "A Auswerten", "Abschlussaufgabe: Philon, Adliger der 1. Klasse um 450, fragt, unter welcher Verfassung er mehr Macht hätte – Sachurteil aus seiner Sicht (6 Min.), 2–3 vorlesen, Beispiel; Aha: Was ihm missfällt, zeigt die Demokratisierung.", "prüft Vergleich und Urteil; Perspektivwechsel macht Demokratisierung sichtbar; nie streichen", "16–17"],
  ], { size: 17 }),
  p("Bei Zeitnot: Folie 15 (Stufen) nur zeigen und kurz kommentieren; Vergleichstabelle nur Zeilen 2–4 (Ämter, Besetzung, Aufsicht). Die Abschlussaufgabe bleibt.", { size: 18, italics: true, color: C.muted, before: 80 }),
  h("Gestufte Hilfen beim Schaubild (beim Umhergehen)"),
  table(W, [3000, 6638], ["Schwierigkeit", "Impuls"], D.hilfen, { size: 18 }),
  h("Musterschaubild Athen (andere Anordnungen sind richtig)"),
  new Paragraph({ children: [new ImageRun({ data: fs.readFileSync(__dirname + "/../Muster_Schaubild_Athen.png"), transformation: { width: 640, height: 332 }, type: "png" })] }),
  h("Lösung Vergleichstabelle"),
  table(W, [2100, 2600, 2700, 2238], ["", "Solon", "Athen Mitte 5. Jh.", "Veränderung"], D.vergleich, { size: 17, firstFill: true }),
  h("Stufen der Demokratisierung"),
  table(W, [1200, 2600, 5838], null, D.stufen, { size: 18 }),
  h("Abschlussaufgabe (Philon): mögliche Argumente"),
  ...D.argumente.map(a => p("–  " + a, { size: 19 })),
  p("**Beispiel:** " + D.muster, { size: 19, before: 60 }),
];
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
