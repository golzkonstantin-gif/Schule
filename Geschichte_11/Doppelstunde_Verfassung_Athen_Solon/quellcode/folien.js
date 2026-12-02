// Folien Doppelstunde „Wie demokratisch wurde Athen?“ (Mi 2.12., 90 Min.) (Einzelstunde: Input 5 – Einzelarbeit 25 – Auswertung 15). AVIVA, alle Texte für die Klasse ≥ 27 pt, Foliennummern automatisch.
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
  txt(s, "GESCHICHTE · KLASSE 11 · DOPPELSTUNDE", { x: 0.7, y: 0.9, w: 8.6, h: 0.5, bold: true, color: C.gold, charSpacing: 2 });
  txt(s, D.titel, { x: 0.7, y: 1.45, w: 8.6, h: 0.9, fontSize: 40, bold: true, fontFace: H, color: C.white });
  txt(s, D.untertitel, { x: 0.7, y: 2.5, w: 8.6, h: 1.0, fontSize: 30, fontFace: H, color: C.gold });
  s.addNotes("Material: Arbeitsblatt_Verfassung (ein Blatt: vorne quer Zeichenfläche, hinten Solon-Schaubild + Vergleichstabelle), Text vom Montag (Text_und_Fragen_Athen) mitbringen lassen bzw. Reserve bereithalten.\nVerlauf: A 0–3 · V 3–10 · I 10–22 · V 22–50 Schaubild · 50–55 Gelenk Solon · V 55–72 Vergleich · 72–77 Stufen · A 77–90 Reflexion."); }

// 2 Ziel und Ablauf
{ const s = slide(); title(s, "Ziel und Ablauf", 0); tag(s, "Ankommen");
  txt(s, "Ich kann ein Verfassungsschaubild selbst erstellen, mit Solon vergleichen und erklären, wie Athen demokratischer wurde.", { x: 0.45, y: 1.3, w: 9.1, h: 1.3, bold: true, color: C.terra, valign: "middle" });
  steps(s, ["Wiederholung: Stimmt das?", "So baut man ein Schaubild", "Eigenes Schaubild erstellen", "Vergleich mit Solon", "Urteil aus Sicht eines Adligen"], 2.75, 0.55);
  num(s); s.addNotes("0–3 Min. Ziel vorlesen. Mindestziel: eigenes Schaubild mit beschrifteten Pfeilen und die Vergleichstabelle. Die Reflexion am Ende wird nie gestrichen."); }

// 3–4 Wiederholung: Falschbehauptungen
{ const s = slide(); title(s, "Stimmt das?", 1); tag(s, "allein · 3 Min.");
  D.wiederholung.forEach(([b], i) => { const y = 1.25 + i * 0.86;
    s.addText(String.fromCharCode(97 + i), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.07, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, b, { x: 1.1, y, w: 8.45, h: 0.8, valign: "middle" }); });
  num(s); s.addNotes("3–10 Min. Alle Aussagen sind falsch. Auftrag: allein ins Heft – Buchstabe + Berichtigung in Stichworten. Dann Stichprobe bei 4–5 Schülern (je eine Aussage), danach Lösung. Wissens-Check zum Montag – das Wissen brauchen sie gleich für das Schaubild."); }
{ const s = slide(); title(s, "Stimmt das? – Lösung", 1); loesung(s);
  const KURZ = ["gelost – gewählt nur die Strategen", "jeder Bürger durfte Anträge stellen", "Laien, ausgelost, mit Diäten", "Frauen, Metöken, Sklaven ausgeschlossen", "kein Bürgerrecht – nur Tribute"];
  D.wiederholung.forEach(([, l], i) => { const y = 1.3 + i * 0.8;
    s.addText(String.fromCharCode(97 + i), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.07, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, "falsch: " + KURZ[i], { x: 1.1, y, w: 8.45, h: 0.68, valign: "middle", color: C.terra, bold: true }); });
  num(s); s.addNotes("Gelenk: „Diese Regeln bringt ihr gleich selbst in ein Schaubild – so, dass man auf einen Blick sieht, wer in Athen wie viel Macht hatte.“"); }

// 5–7 Informieren: So baut man ein Verfassungsschaubild
{ const s = slide(); title(s, "Schaubild bauen (1)", 2); tag(s, "Kästen");
  panel(s, "Jedes Organ oder Amt = ein Kasten", 0.45, 1.35, 9.1, 0.9, { line: C.terra, bold: true });
  panel(s, "unten: die Basis – wer mitbestimmen darf", 0.45, 2.45, 9.1, 0.9, { line: C.terra });
  panel(s, "oben: die Ämter mit wenigen Personen", 0.45, 3.55, 9.1, 0.9, { line: C.terra });
  txt(s, "Achtung: nur Organe und Beziehungen – keine ganzen Sätze.", { x: 0.45, y: 4.65, w: 9.1, h: 0.6, color: C.muted, italic: true });
  num(s); s.addNotes("10–13 Min. Portion 1, direkt erklären. Warnung vor dem Fehler: Schüler schreiben den Text ab. Ein Schaubild zeigt nur, WER WAS darf und WER WEN bestimmt.\nPrüffrage (2 Schüler): „Welcher Kasten kommt bei Athen ganz nach unten – und warum?“ (Volksversammlung: alle Bürger, letztes Wort)"); }
{ const s = slide(); title(s, "Schaubild bauen (2)", 2); tag(s, "Pfeile");
  panel(s, "Der Pfeil zeigt: Wer bestimmt wen?", 0.45, 1.35, 9.1, 0.9, { line: C.terra, bold: true });
  panel(s, "An jeden Pfeil ein Wort: wählt · lost aus · kontrolliert · leitet", 0.45, 2.45, 9.1, 0.9, { line: C.terra });
  panel(s, "Achtung: Ein Pfeil ohne Wort sagt nichts.", 0.45, 3.75, 9.1, 0.9, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("13–16 Min. Portion 2. Prüffrage (2–3 Schüler): „Die Volksversammlung bestimmt den Rat der 500 – welches Wort kommt an den Pfeil?“ (lost aus) – „Und in welche Richtung zeigt der Pfeil vom Rat zur Volksversammlung?“ (bereitet vor, leitet)"); }
{ const s = slide(); title(s, "So geht's – ein Beispiel", 2); tag(s, "Vormachen");
  s.addText("10 Strategen", { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, x: 5.6, y: 1.4, w: 3.6, h: 0.8, fill: { color: C.white }, line: { color: C.dark, width: 2.5 }, color: C.dark, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
  s.addText("Volksversammlung", { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, x: 0.8, y: 4.1, w: 4.4, h: 0.8, fill: { color: C.white }, line: { color: C.dark, width: 2.5 }, color: C.dark, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
  s.addShape(pres.shapes.LINE, { x: 3.6, y: 2.2, w: 3.8, h: 1.9, flipV: true, line: { color: C.dark, width: 3, endArrowType: "triangle" } });
  txt(s, "wählt", { x: 5.6, y: 3.0, w: 2.0, h: 0.6, bold: true, color: C.terra });
  txt(s, "Text Z. 20f.", { x: 0.8, y: 1.5, w: 3.5, h: 0.6, color: C.muted });
  num(s); s.addNotes("16–20 Min. Laut denken: „Ich suche im Text, wer die Strategen bestimmt: Z. 20f. – ‚Gewählt wurden nur die zehn Strategen‘. Gewählt von wem? Von der Volksversammlung. Also zeichne ich unten die Volksversammlung, oben die Strategen, und der Pfeil geht von der Volksversammlung zu den Strategen – denn sie bestimmt. An den Pfeil schreibe ich ‚wählt‘.“\nPrüffrage (2 Schüler): „Wie sieht der Pfeil zwischen Volksversammlung und Archonten aus?“ (von der VV zu den Archonten, ‚lost aus‘)"); }

// 8 Auftrag 1
{ const s = slide(); title(s, "Dein Schaubild", 3); tag(s, "allein · 20 Min.");
  steps(s, ["Nimm den Text vom Montag.", "Zeichne jeden Baustein als Kasten.", "Verbinde mit Pfeilen – jeder Pfeil bekommt ein Wort.", "Vergleicht zu zweit (5 Min.): Fehlt etwas?"], 1.4, 0.8);
  panel(s, "Arbeitsblatt Teil 1 · Bausteine abhaken", 0.45, 4.6, 9.1, 0.7, { line: C.soft });
  num(s); s.addNotes("22–47 Min. Umhergehen. Gestufte Hilfen siehe Handreichung (Wo fange ich an? – Welches Wort an den Pfeil? – Wer kontrolliert wen?). Stichproben: Hat jeder Pfeil ein Wort? Steht die Volksversammlung unten?\nNach 20 Min. Partnercheck (5 Min.), dann Folie 9/10."); }

// 9 Bausteine an die Wand
{ const s = slide(); title(s, "Bausteine und Pfeilwörter", 3); tag(s, "Grundlage");
  txt(s, D.bausteine.slice(0, 6).join(" · "), { x: 0.45, y: 1.35, w: 9.1, h: 1.6 });
  txt(s, D.bausteine.slice(6).join(" · "), { x: 0.45, y: 3.0, w: 9.1, h: 0.9, color: C.muted });
  panel(s, D.pfeilwoerter.join(" · "), 0.45, 4.1, 9.1, 0.95, { line: C.terra, bold: true, color: C.terra, align: "center" });
  num(s); s.addNotes("Bleibt während der Arbeitsphase stehen."); }

// 10 Muster
{ const s = slide(); title(s, "Ein mögliches Schaubild", 3); loesung(s);
  s.addImage({ path: __dirname + "/../Muster_Schaubild_Athen.png", x: 0.45, y: 1.25, w: 8.6, h: 4.3 });
  num(s); s.addNotes("47–50 Min. Vergleichen: Andere Anordnungen sind richtig, wenn Kästen und beschriftete Pfeile stimmen. Ergänzen in anderer Farbe."); }

// 11 Gelenk: Solon
{ const s = slide(); title(s, "Und unter Solon?", 3); tag(s, "Wiederholung");
  s.addImage({ path: __dirname + "/solon.png", x: 0.45, y: 1.25, w: 8.9, h: 4.34 });
  num(s); s.addNotes("50–55 Min. Gelenk: „Ihr habt Athen um 450 v. Chr. Vor 150 Jahren sah es unter Solon so aus. Was ist anders?“\nPrüffragen (2–3 Schüler): „Wer konnte unter Solon Archont werden?“ (nur 1. Klasse) – „Wer hatte die Oberaufsicht?“ (Areopag) – „Wodurch wurde man Archont?“ (Wahl)"); }

// 12 Auftrag 2
{ const s = slide(); title(s, "Vergleich mit Solon", 3); tag(s, "zu zweit");
  steps(s, ["Lies Solons Schaubild (Rückseite).", "Fülle die Tabelle aus (12 Min.).", "Notiere in der letzten Spalte, was sich verändert hat.", "Markiere die größte Veränderung."], 1.4, 0.8);
  num(s); s.addNotes("55–67 Min. Umhergehen. Häufige Schwierigkeit: Zeile 4 (Aufsicht). Impuls: „Wem mussten die Beamten Rechenschaft ablegen – unter Solon und Mitte des 5. Jh.?“"); }

// 13–14 Lösung Tabelle
const V = D.vergleich;
[[0, 3], [3, 6]].forEach(([a, b], k) => {
  const s = slide(); title(s, "Vergleich – Lösung " + (k + 1), 3); loesung(s);
  V.slice(a, b).forEach(([kr, so, at, ve], i) => { const y = 1.3 + i * 1.38;
    txt(s, kr, { x: 0.45, y, w: 9.1, h: 0.5, bold: true, fontSize: MIN });
    txt(s, "Solon: " + so.split(":")[0].split(";")[0] + "  →  Athen: " + at.split(";")[0].split(" (")[0], { x: 0.45, y: y + 0.48, w: 9.1, h: 0.85, color: C.terra, bold: true }); });
  num(s); s.addNotes("67–72 Min. Vergleichen, ergänzen.\n" + V.slice(a, b).map(([kr, so, at, ve]) => kr + " Solon: " + so + " | Athen: " + at + " | Veränderung: " + ve).join("\n")); });

// 15 Stufen der Demokratisierung
{ const s = slide(); title(s, "Stufen der Demokratisierung", 3); tag(s, "zuhören");
  D.stufen.forEach(([j, wer, was], i) => { const y = 1.3 + i * 1.0;
    txt(s, j, { x: 0.45, y, w: 1.5, h: 0.85, bold: true, color: C.terra, valign: "middle", fontFace: H });
    txt(s, wer + ": " + was, { x: 2.0, y, w: 7.55, h: 0.85, valign: "middle" }); });
  num(s); s.addNotes("72–77 Min. Ordnet die Veränderungen aus der Tabelle den Reformern zu, die die Klasse kennt. Kurze Prüffrage: „Wem verdanken wir das Los für die Archonten?“ (Themistokles) – „Wem die Diäten?“ (Perikles)"); }

// 16 Abschlussaufgabe: Urteil aus der Sicht eines Adligen
{ const s = slide(); title(s, "Philon fragt dich", 4); tag(s, "allein · 6 Min.");
  panel(s, "Philon, reicher Adliger der 1. Klasse, um 450 v. Chr.: „Hatte mein Urgroßvater unter Solon mehr Macht als ich heute? Welche Verfassung wäre für mich besser?“", 0.45, 1.3, 9.1, 1.75, { line: C.terra, italic: true });
  D.satzanfaenge.forEach((t, i) => txt(s, t, { x: 0.45, y: 3.2 + i * 0.47, w: 9.1, h: 0.47, color: C.muted, valign: "middle" }));
  num(s); s.addNotes("77–86 Min. Nie streichen. Sachurteil aus der Sicht eines Zeitgenossen (Entscheider-Perspektive, kein Rollenspiel): 4–5 Sätze ins Heft, dann 2–3 gezielt vorlesen; die anderen prüfen: Wird Solon mit heute verglichen? Steht ein Argument mit ‚weil‘?\nMögliche Argumente:\n– " + D.argumente.join("\n– ")); }

// 17 Beispiel + Aha
{ const s = slide(); title(s, "So kann es lauten", 4); loesung(s);
  txt(s, "Für Philon war Solons Verfassung besser: Damals entschied der Besitz – heute das Los, und er muss dem Volk Rechenschaft ablegen.", { x: 0.45, y: 1.35, w: 9.1, h: 2.2 });
  panel(s, "Was Philon missfällt, zeigt: Athen ist demokratischer geworden.", 0.45, 3.85, 9.1, 1.2, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("86–90 Min. Auflösung: Der Perspektivwechsel macht die Demokratisierung sichtbar – je weniger Vorteile der Adel hat, desto mehr Macht hat das Volk. Rückbezug auf das Ziel.\nAusführliches Beispiel: " + D.muster + "\nAusblick: Montag Sparta – ein ganz anderer Weg."); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
