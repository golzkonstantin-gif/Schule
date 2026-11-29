// Handreichung Athen im 5. Jh.: Kopf, Druckliste, Verlauf (Input 5 – Einzelarbeit 25 – Auswertung 15) nach AVIVA mit Warum-Zeilen, Erwartungshorizont, Tafelskizze, Argumente zur Abschlussaufgabe.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, ImageRun } = require("docx");
const { C, p, h, table } = require("../../Probeklausur_PseudoXenophon/quellcode/lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const W = 9638;
const children = [
  p("GESCHICHTE · KLASSE 11 · HANDREICHUNG · EINZELSTUNDE (45 MIN.)", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: D.titel, font: "Cambria", bold: true, size: 34, color: C.dark })], spacing: { after: 120 } }),
  table(W, [2200, 7438], null, [
    ["Ziel", D.ziel],
    ["Prüfaufgabe", D.abschluss + " – „Die Demokratie galt …, aber …, weil …“ (Folie 12)."],
    ["Mindestziel", "Fragen 1–6 beantwortet; das Schaubild gemeinsam ausgefüllt."],
    ["Beitrag zur Reihe", "Abschluss der Athener Demokratie (BM 2): wie die Demokratie nach den Reformen bis Perikles funktionierte. Die Doppelstunde am Mittwoch fragt mit M4–M6 (LB S. 24 f.), ob Athen ein Vorbild für moderne Demokratien ist. Danach Sparta."],
  ], { firstFill: true, size: 19 }),
  h("Drucken"),
  p("–  **Text_und_Fragen_Athen** (A4 doppelseitig: vorne Text mit Zeilennummern, hinten Fragentabelle) – 1 pro Schüler.", { size: 19 }),
  p("–  **Schaubild_Athen_stumm** (A4 quer) – 1 pro Schüler, für die Auswertung (wer früher fertig ist, beginnt schon).", { size: 19 }),
  p("–  **Hilfen_Lehrkraft_Athen** und **Antworten_Athen** – nur für dich.", { size: 19 }),
  h("Verlauf"),
  table(W, [800, 1500, 4338, 2200, 800], ["Min.", "Phase", "Ablauf und Ansage", "Warum?", "Folie"], [
    ["0–1", "A Ankommen", "Ziel und Ablauf, Mindestziel nennen.", "Transparenz (direkt)", "1–2"],
    ["1–2", "V Vorwissen", "Wiederholung Ephialtes/Perikles (Areopag entmachtet, Diäten): 2 Stichproben, Lösung.", "Wissens-Check; Anschluss an die Reformen (direkt)", "3–4"],
    ["2–5", "I Informieren", "Daumenabfrage „Die wichtigsten Ämter wurden gewählt“ (Aha bei Lösung 5); Überblick über die vier Textteile, Begriffe unten auf dem Textblatt.", "Festlegen weckt Neugier; Orientierung vor dem Lesen", "5–6"],
    ["5–30", "V Verarbeiten", "Einzelarbeit: Text lesen, Fragen 1–8 in Stichworten mit Zeilen; wer fertig ist, füllt das Schaubild. Du gehst mit dem Hilfeblatt herum.", "selbstständiges Erschließen (indirekt), gestufte Hilfen individuell", "7"],
    ["30–35", "A Auswerten", "Lösungen 1–8 mit Stichproben; bei 5 Auflösung der Daumenabfrage.", "Sicherung, Kontrolle über Lösungsfolie", "8–9"],
    ["35–40", "A Auswerten", "Schaubild (nach M1) gemeinsam an der Tafel; Frage: Warum das Los?", "Wissen ordnen; Verfassungsschaubild lesen und visualisieren (Lehrplan)", "10–11"],
    ["40–45", "A Auswerten", "Abschlussaufgabe „Demokratie – für wen?“ schriftlich, 2–3 vorlesen; Beispiel; Ausblick Mittwoch.", "prüft das Ziel; nie streichen", "12–13"],
  ], { size: 17 }),
  p("Bei Zeitnot: Frage 8 und das selbstständige Ausfüllen des Schaubilds entfallen (Schaubild nur gemeinsam). Die Abschlussaufgabe bleibt.", { size: 18, italics: true, color: C.muted, before: 80 }),
  h("Erwartungshorizont"),
  table(W, [3000, 900, 5738], ["Frage", "Zeilen", "Erwartung"], D.fragen.map(([q, z, e], i) => [(i + 1) + "  " + q, z, e]), { size: 17 }),
  h("Tafelskizze (Lösung)"),
  p("So einfach an die Tafel zeichnen: oben vier Kästen (Volksgericht – Archonten – Rat der 500 – Strategen), unten die Volksversammlung, vier Pfeile mit „Los / Los / Los / Wahl“, darunter die Ausgeschlossenen und die Bundesgenossen.", { size: 18 }),
  new Paragraph({ children: [new ImageRun({ data: fs.readFileSync(__dirname + "/../Schaubild_Athen_Loesung.png"), transformation: { width: 640, height: 336 }, type: "png" })] }),
  h("Abschlussaufgabe: mögliche Argumente"),
  ...D.argumente.map(a => p("–  " + a, { size: 19 })),
  p("**Beispiel:** " + D.beispiel, { size: 19, before: 60 }),
];
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
