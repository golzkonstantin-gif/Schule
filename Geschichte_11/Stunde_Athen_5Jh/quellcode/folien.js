// Folien „Athen im 5. Jahrhundert – wie funktionierte die Demokratie?“ (Einzelstunde: Input 5 – Einzelarbeit 25 – Auswertung 15). AVIVA, alle Texte für die Klasse ≥ 27 pt, Foliennummern automatisch.
const pptxgen = require("pptxgenjs");
const D = require("./data.js");
const OUT = process.argv[2];
const C = { dark: "2B2318", terra: "AD4426", sand: "F4ECDE", gold: "D9A441", muted: "5A5044", soft: "998C77", white: "FFFFFF" };
const pres = new pptxgen(); pres.layout = "LAYOUT_16x9"; pres.title = D.titel;
const H = "Cambria", B = "Calibri", MIN = 27, TITLE = 36, PH = ["A", "V", "I", "V", "A"];
const txt = (s, text, o) => s.addText(text, { isTextBox: true, fontFace: B, color: C.dark, margin: 0, valign: "top", fontSize: MIN, ...o });
const num = s => { s.slideNumber = { x: 9.3, y: 5.3, w: 0.4, h: 0.25, fontFace: B, fontSize: 12, color: C.soft, align: "right" }; };
function aviva(s, k) { PH.forEach((l, i) => s.addText(l, { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, x: 7.15 + i * 0.5, y: 0.12, w: 0.44, h: 0.44,
  fill: { color: i === k ? C.terra : C.sand }, color: i === k ? C.white : C.soft, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 })); }
const tag = (s, t, fill = C.dark, color = C.white) => s.addText(t, { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, x: 7.15, y: 0.66, w: 2.4, h: 0.5,
  fill: { color: fill }, color, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
const loesung = s => tag(s, "Lösung", C.gold, C.dark);
const title = (s, t, k) => { aviva(s, k); txt(s, t, { x: 0.45, y: 0.15, w: 6.6, h: 1.05, fontSize: TITLE, bold: true, fontFace: H, valign: "middle" }); };
function panel(s, t, x, y, w, h, o = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: o.fill || C.white }, line: { color: o.line || C.terra, width: o.lw || 2 } });
  txt(s, t, { x: x + 0.2, y, w: w - 0.4, h, color: o.color || C.dark, bold: o.bold, valign: "middle", align: o.align, italic: o.italic });
}
function steps(s, items, y, gap) { items.forEach((t, i) => {
  s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + i * gap, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
  txt(s, t, { x: 1.1, y: y + i * gap - 0.02, w: 8.5, h: 0.55, valign: "middle" }); }); }
const slide = (bg = C.white) => { const s = pres.addSlide(); s.background = { color: bg }; return s; };

// 1 Titel
{ const s = slide(C.dark);
  txt(s, "GESCHICHTE · KLASSE 11", { x: 0.7, y: 0.9, w: 8.6, h: 0.5, bold: true, color: C.gold, charSpacing: 2 });
  txt(s, "Athen im 5. Jahrhundert", { x: 0.7, y: 1.45, w: 8.6, h: 0.9, fontSize: 40, bold: true, fontFace: H, color: C.white });
  txt(s, "Wie funktionierte die Demokratie?", { x: 0.7, y: 2.4, w: 8.6, h: 0.8, fontSize: 32, fontFace: H, color: C.gold });
  txt(s, "Volksversammlung · Rat · Gerichte · Seebund", { x: 0.7, y: 3.5, w: 8.6, h: 0.6, color: "E8DFD0" });
  s.addNotes("Material: Text_Athen (A4, 1 pro Schüler), Fragen_Athen (A4 doppelseitig: vorne Fragentabelle, hinten stummes Schaubild quer), Hilfen_Lehrkraft_Athen (nur für dich), Antworten_Athen.\nZeit: Input 5 Min. (Folien 2–6) – Einzelarbeit 25 Min. (Folie 7) – Auswertung 15 Min. (Folien 8–14).\nGrundlage: LB S. 22 f. (M1 Verfassungsschaubild)."); }

// 2 Ziel und Ablauf
{ const s = slide(); title(s, "Ziel und Ablauf", 0); tag(s, "Ankommen");
  txt(s, D.ziel, { x: 0.45, y: 1.3, w: 9.1, h: 1.1, bold: true, color: C.terra, valign: "middle" });
  steps(s, ["Wiederholung: Perikles", "Text lesen, Fragen beantworten", "Lösungen und Schaubild", "Demokratie – für wen?"], 2.65, 0.62);
  num(s); s.addNotes("0–1 Min. Ziel vorlesen. Mindestziel: Fragen 1–6. „Demokratie – für wen?“ (Abschlussaufgabe) wird nie gestrichen.\nAnsage: „Die Reformen bis Perikles kennt ihr. Heute schauen wir, wie diese Demokratie im Alltag funktionierte – und für wen.“"); }

// 3–4 Wiederholung
{ const s = slide(); title(s, "Wiederholung", 1); tag(s, "Stichprobe");
  steps(s, D.wiederholung.map(([q]) => q), 1.5, 0.95);
  num(s); s.addNotes("1–2 Min. Zwei Schüler gezielt fragen (Wissens-Check). Danach Folie 4."); }
{ const s = slide(); title(s, "Wiederholung", 1); loesung(s);
  D.wiederholung.forEach(([q, a], i) => panel(s, a, 0.45, 1.4 + i * 1.3, 9.1, 1.05, { line: C.terra, bold: true, color: C.terra }));
  num(s); s.addNotes("Gelenk: „Damit konnte jeder Bürger mitmachen – auch die armen. Wie sah das konkret aus?“"); }

// 5 Aha: Festlegen
{ const s = slide(); title(s, "Legt euch fest!", 2); tag(s, "Daumen");
  panel(s, "„In Athen wurden die wichtigsten Ämter von der Volksversammlung gewählt.“", 0.45, 1.4, 9.1, 1.5, { line: C.terra, italic: true });
  panel(s, "👍 stimmt     👎 stimmt nicht", 0.45, 3.3, 9.1, 0.95, { fill: C.dark, line: C.dark, color: C.gold, bold: true, align: "center" });
  num(s); s.addNotes("2–3 Min. Daumenabfrage (Vermutung zum Sachverhalt). Ergebnis in die Tafelecke, nicht kommentieren. Auflösung bei Lösung 5 und im Schaubild: Fast alle Ämter wurden gelost – gewählt nur Strategen und Finanzverwalter."); }

// 6 Überblick
{ const s = slide(); title(s, "Der Text in vier Teilen", 2); tag(s, "zuhören");
  [["Z. 1–13", "Wer bestimmt? Die Volksversammlung"], ["Z. 14–22", "Rat der 500 und Beamte"], ["Z. 23–27", "Die Volksgerichte"], ["Z. 28–34", "Der Seebund: Macht nach außen"]].forEach(([a, b], i) => {
    const y = 1.35 + i * 0.98;
    txt(s, a, { x: 0.45, y, w: 2.2, h: 0.85, bold: true, color: C.terra, valign: "middle" });
    panel(s, b, 2.7, y, 6.85, 0.85, { line: C.terra }); });
  num(s); s.addNotes("3–5 Min. Orientierung vor dem Lesen. Begriffe stehen unten auf dem Textblatt (Metöken, Pnyx, Diäten, Strategen, Tribute). Warnung vor dem Fehler: „Los“ heißt nicht Zufall ohne Regeln – ausgelost wurde aus Bürgern, die sich gemeldet hatten bzw. auf der Liste standen."); }

// 7 Auftrag Einzelarbeit
{ const s = slide(); title(s, "Text und Fragen", 3); tag(s, "allein · 25 Min.");
  steps(s, ["Lies den Text (Textblatt).", "Beantworte Fragen 1–8 in Stichworten.", "Notiere die Zeilen.", "Fertig? Fülle das Schaubild (Rückseite) aus."], 1.4, 0.8);
  panel(s, "Text und Fragen liegen nebeneinander.", 0.45, 4.6, 9.1, 0.7, { line: C.soft });
  num(s); s.addNotes("5–30 Min. Umhergehen mit dem Hilfeblatt (Fundstelle → Impuls → Satzanfang). Zuerst zu den Schwächeren. Stichproben: Stehen Zeilen dabei? Frage 5 und 8 sind die anspruchsvollsten.\nNach 20 Min.: „Noch 5 Minuten.“"); }

// 8–9 Lösungen
const F = D.fragen;
[[0, 4], [4, 8]].forEach(([a, b]) => {
  const s = slide(); title(s, "Lösungen " + (a + 1) + "–" + b, 4); loesung(s);
  F.slice(a, b).forEach(([q, z, , kurz], i) => {
    const y = 1.3 + i * 1.02;
    s.addText(String(a + i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.18, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, kurz, { x: 1.1, y, w: 8.45, h: 0.9, valign: "middle", bold: true, color: C.terra });
  });
  num(s); s.addNotes("30–35 Min. Vor jeder Lösung kurz Stichprobe, dann vergleichen.\n" + (a === 4 ? "Bei 5: Auflösung der Daumenabfrage – fast alle Ämter gelost!\n" : "") + F.slice(a, b).map(([q, z, e], i) => (a + i + 1) + ". " + q + " (" + z + ") – " + e).join("\n")); });

// 10–11 Schaubild
{ const s = slide(); title(s, "Das Schaubild", 4); tag(s, "gemeinsam");
  s.addImage({ path: __dirname + "/schaubild_stumm.png", x: 0.45, y: 1.25, w: 8.2, h: 4.3 });
  num(s); s.addNotes("35–40 Min. An die Tafel zeichnen (Tafelskizze in der Handreichung) und gemeinsam füllen: Schüler sagen vom Platz, du trägst ein, alle füllen die Rückseite. Vergleich mit LB S. 22, M1 möglich."); }
{ const s = slide(); title(s, "Das Schaubild", 4); loesung(s);
  s.addImage({ path: __dirname + "/../Schaubild_Athen_Loesung.png", x: 0.45, y: 1.25, w: 8.2, h: 4.3 });
  num(s); s.addNotes("Blick auf die Daumenabfrage: Los – Los – Los – Wahl. Warum das Los? Jeder Bürger sollte die gleiche Chance haben (Gleichheit), Reiche und gute Redner sollten keinen Vorteil haben."); }

// 12 Abschlussaufgabe
{ const s = slide(); title(s, "Demokratie – für wen?", 4); tag(s, "allein · 2 Min.");
  panel(s, D.abschluss, 0.45, 1.35, 9.1, 1.3, { line: C.terra, italic: true });
  txt(s, "Antworte ihm in 2–3 Sätzen.", { x: 0.45, y: 2.9, w: 9.1, h: 0.6 });
  panel(s, "„Die Demokratie galt …, aber …, weil …“", 0.45, 3.7, 9.1, 0.95, { fill: C.dark, line: C.dark, color: C.gold, bold: true, align: "center" });
  num(s); s.addNotes("40–43 Min. Nie streichen. 2 Min. schriftlich, dann 2–3 gezielt aufrufen.\nMögliche Argumente:\n– " + D.argumente.join("\n– ")); }

// 13 Lösung + Ausblick
{ const s = slide(); title(s, "So kann es lauten", 4); loesung(s);
  txt(s, "Nur für die männlichen Bürger – sie bestimmten sehr direkt mit. Frauen, Metöken, Sklaven und die Bundesgenossen waren ausgeschlossen.", { x: 0.45, y: 1.35, w: 9.1, h: 2.2 });
  panel(s, "Mittwoch: Ist Athen ein Vorbild für unsere Demokratie?", 0.45, 3.85, 9.1, 1.2, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("43–45 Min. Zurück zum Ziel. Ausblick auf die Doppelstunde (M4 Einwohnerzahlen, M5 Perikles-Rede, M6 Gschnitzer).\nVollständiges Beispiel: " + D.beispiel); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
