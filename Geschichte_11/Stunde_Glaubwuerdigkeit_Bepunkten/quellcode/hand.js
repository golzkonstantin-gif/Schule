// Handreichung Einzelstunde „Wem können wir trauen? – Glaubwürdigkeit bepunkten“.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const { C, p, h, table } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const W = 9638;
const children = [
  p("GESCHICHTE · KLASSE 11 · HANDREICHUNG · EINZELSTUNDE (45 MIN.)", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: D.titel, font: "Cambria", bold: true, size: 32, color: C.dark })], spacing: { after: 120 } }),
  table(W, [2200, 7438], null, [
    ["Schwerpunkt", D.schwerpunkt],
    ["Ziel", D.ziel],
    ["Prüfaufgabe", "Rat an den Mitschüler (Folie 11), mit den Punkten als Beleg."],
    ["Mindestziel", "Raster für A–D bepunktet, Begründungssatz und Rat im Heft."],
    ["Beitrag zur Reihe", "Schließt die Doppelstunde Athen–Sparta ab (dort fehlte die Auswertung) und gibt ein Prüfwerkzeug für die Präsentationen zum Peloponnesischen Krieg."],
    ["Bezug zum Log", "Doppelstunde 9.12.: Gruppen haben die Quellen besprochen, finale Auswertung fehlte. Idee der Lehrkraft: Glaubwürdigkeit bepunkten – Stellung beziehen und überlegen, was fehlt. Das Raster ist TATTEA in Punkten; „Was fehlt?“ als Abzug. Ersetzt das gemeinsame Urteil zur Aussage „Was mehrere Autoren übereinstimmend berichten …“."],
  ], { firstFill: true, size: 19 }),
  h("Drucken und vorbereiten"),
  p("–  **Raster_Glaubwuerdigkeit** (2 × A5 quer auf A4 quer) 7× drucken, durchschneiden – eins pro Schüler, Ergebnis ins Heft kleben.", { size: 19 }),
  p("–  Gruppen wie in der Doppelstunde (Tische 1–3). Mitbringen lassen: Quellenblatt, Expertenkarte, Tabelle aus dem Heft.", { size: 19 }),
  p("–  Tafel vorbereiten: Tabelle Gruppe 1–3 × Quelle A–D (Summen).", { size: 19 }),
  h("Verlauf"),
  table(W, [850, 1500, 4488, 2000, 800], ["Min.", "Phase", "Ablauf und Ansage", "Warum?", "Folie"], [
    ["0–2", "A Ankommen", "Ziel: Heute entscheidet ihr, wie glaubwürdig jede Quelle ist – mit Punkten und Gründen.", "Transparenz; Anschluss an die Doppelstunde", "1"],
    ["2–8", "V Vorwissen", "Vier Falschbehauptungen zu den Autoren allein korrigieren, Lösung, Stichproben.", "Wissens-Check: Abstand, Haltung, Absicht der Autoren sichern", "2–4"],
    ["8–13", "I Informieren (direkt)", "Raster erklären (TATTEA in Punkten, Abzug für Lücken); Modell: Pseudo-Xenophon bepunkten, laut gedacht (3 von 8).", "Modell vor der Gruppenarbeit; Warnung: Jede Zahl braucht einen Grund.", "5–7"],
    ["13–28", "V Verarbeiten (Gruppe)", "Quellen A–D bepunkten (10): Experte schlägt vor und begründet, Gruppe entscheidet · Ranking (1) · Begründungssatz allein (4).", "Stellung beziehen; Lücken suchen", "8"],
    ["28–35", "A Auswerten", "Summen jeder Gruppe an die Tafel; Unterschiede begründen lassen.", "Unterschiede machen das Urteil sichtbar", "9"],
    ["35–37", "A Auswerten", "Mögliche Bepunktung zeigen – keine einzig richtige.", "Lösungsfolie, Rückbezug", "10"],
    ["37–45", "A Auswerten", "Rat allein schreiben (5), zwei vorlesen, Folie 1: Ziel erreicht?", "Zielcheck: Position – Sachargument – „weil“", "11, 1"],
  ], { size: 17 }),
  p("**Bei Zeitnot:** Wiederholung nur zwei Behauptungen; Unterschiede an einer Quelle besprechen. Rat bleibt immer.", { size: 18, before: 80 }),
  h("Erwartung (Orientierung, keine feste Lösung)"),
  table(W, [1700, 900, 900, 900, 900, 900, 800, 2638], ["Quelle", "Abst.", "Halt.", "Absicht", "Tats.", "Fehlt", "Σ", "Begründung"],
    D.quellen.map(([k, n]) => [k + " " + n, ...D.erwartung[k]]), { size: 16 }),
  p("**Ranking:** " + D.ranking + ". Vertretbar sind abweichende Punkte, wenn sie begründet sind.", { size: 18, before: 60 }),
  h("Impulse für die Auswertung"),
  ...D.diskussion.map(d => p("–  " + d, { size: 18, after: 30 })),
  h("Rat – mögliche Argumente"),
  ...D.argumente.map(a => p("–  " + a, { size: 18, after: 30 })),
  h("Tafelskizze"),
  table(W, [2000, 1909, 1909, 1910, 1910], ["", "A Xenophon", "B Plutarch", "C Perikles", "D Aristoteles"], [["Gruppe 1", "", "", "", ""], ["Gruppe 2", "", "", "", ""], ["Gruppe 3", "", "", "", ""]], { size: 18, h: 500 }),
];
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20, color: C.dark } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 800, bottom: 700, left: 1134, right: 1134 } } }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
