// Handreichung Einzelstunde „Wem können wir trauen? – Glaubwürdigkeit bepunkten“.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const { C, p, h, table } = require("./lib.js");
const D = require("./data.js");
const T = require("./thukydides.js");
const OUT = process.argv[2];
const W = 9638;
const children = [
  p("GESCHICHTE · KLASSE 11 · HANDREICHUNG · EINZELSTUNDE (45 MIN.)", { size: 16, bold: true, color: C.terra }),
  new Paragraph({ children: [new TextRun({ text: D.titel, font: "Cambria", bold: true, size: 32, color: C.dark })], spacing: { after: 120 } }),
  table(W, [2200, 7438], null, [
    ["Schwerpunkt", D.schwerpunkt],
    ["Ziel", D.ziel],
    ["Prüfaufgabe", "Rat an den Mitschüler (Folie 12), mit den Punkten als Beleg."],
    ["Mindestziel", "Raster für A–D bepunktet, Begründungssatz und Rat im Heft."],
    ["Beitrag zur Reihe", "Schließt die Doppelstunde Athen–Sparta ab (dort fehlte die Auswertung) und gibt ein Prüfwerkzeug für die Präsentationen zum Peloponnesischen Krieg."],
    ["Bezug zum Log", "Doppelstunde 9.12.: Gruppen haben die Quellen besprochen, finale Auswertung fehlte. Idee der Lehrkraft: Glaubwürdigkeit bepunkten – Stellung beziehen und überlegen, was fehlt. Die Kriterien erarbeiten die Schüler selbst aus Thukydides 1,20–22 (Entscheidung der Lehrkraft 14.12., statt Bernheim); das Raster fasst sie in Punkte (TATTEA), „Was fehlt?“ als Abzug. Ersetzt das gemeinsame Urteil zur Aussage „Was mehrere Autoren übereinstimmend berichten …“."],
  ], { firstFill: true, size: 19 }),
  h("Drucken und vorbereiten"),
  p("–  **Thukydides_Kriterien** (A4 hoch, Text mit Zeilennummern und Auftrag) 14×. Übersetzung eigene, gekürzt – vor dem Druck abgleichen.", { size: 19 }),
  p("–  **Raster_Glaubwuerdigkeit** (2 × A5 quer auf A4 quer) 7× drucken, durchschneiden – eins pro Schüler, Ergebnis ins Heft kleben.", { size: 19 }),
  p("–  Gruppen wie in der Doppelstunde (Tische 1–3). Mitbringen lassen: Quellenblatt, Expertenkarte, Tabelle aus dem Heft.", { size: 19 }),
  p("–  Tafel vorbereiten: Tabelle Gruppe 1–3 × Quelle A–D (Summen).", { size: 19 }),
  h("Verlauf"),
  table(W, [850, 1500, 4488, 2000, 800], ["Min.", "Phase", "Ablauf und Ansage", "Warum?", "Folie"], [
    ["0–2", "A Ankommen", "Ziel: Heute entscheidet ihr, wie glaubwürdig jede Quelle ist – mit Punkten und Gründen.", "Transparenz; Anschluss an die Doppelstunde", "1"],
    ["2–6", "V Vorwissen", "Zwei Falschbehauptungen (Plutarch, Perikles-Rede) allein korrigieren, Lösung, Stichproben.", "Wissens-Check; Brücke zu Thukydides", "2–4"],
    ["6–14", "I Informieren (erarbeitend)", "Thukydides 1,20–22 allein lesen und markieren (4), vier Kriterien mit Zeilen notieren (2), Stichproben, Lösungsfolie (2).", "Kriterien selbst gewinnen statt vorgesetzt bekommen", "5–6"],
    ["14–16", "I Informieren (direkt)", "Raster austeilen, Kriterien zuordnen; Pseudo-Xenophon kurz bepunkten (3 von 8).", "Modell vor der Gruppenarbeit; Warnung: Jede Zahl braucht einen Grund.", "7–8"],
    ["16–31", "V Verarbeiten (Gruppe)", "Quellen A–D bepunkten (10): Experte schlägt vor und begründet, Gruppe entscheidet · Ranking (1) · Begründungssatz allein (4).", "Stellung beziehen; Lücken suchen", "9"],
    ["31–37", "A Auswerten", "Summen jeder Gruppe an die Tafel; Unterschiede begründen lassen.", "Unterschiede machen das Urteil sichtbar", "10"],
    ["37–38", "A Auswerten", "Mögliche Bepunktung zeigen – keine einzig richtige.", "Lösungsfolie", "11"],
    ["38–45", "A Auswerten", "Rat allein schreiben (5), zwei vorlesen, Folie 1: Ziel erreicht?", "Zielcheck: Position – Sachargument – „weil“", "12, 1"],
  ], { size: 17 }),
  p("**Bei Zeitnot:** Wiederholung nur eine Behauptung; Modell Pseudo-Xenophon nur zeigen; Unterschiede an einer Quelle besprechen. Rat bleibt immer.", { size: 18, before: 80 }),
  h("Thukydides – erwartete Kriterien"),
  table(W, [5200, 1300, 3138], ["Kriterium bei Thukydides", "Zeilen", "im Raster"], T.kriterien, { size: 17 }),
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
