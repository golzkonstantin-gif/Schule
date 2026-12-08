// Folien „Athen und Sparta – wem können wir trauen?“ (Doppelstunde, 90 Min., Gruppenpuzzle). Schlanke Fassung (Wunsch der Lehrkraft 8.12.): je Phase EINE Folie
// „Jetzt – Am Ende – Danach“, dazu nur nötige Inhalts- und Lösungsfolien; Gelenksätze und Ansagen in den Notizen. Lange Fassung: folien_lang.js. Alle Texte für die Klasse ≥ 27 pt, Foliennummern automatisch.
const pptxgen = require("pptxgenjs");
const D = require("./data.js");
const OUT = process.argv[2];
const C = { dark: "2B2318", terra: "AD4426", sand: "F4ECDE", gold: "D9A441", muted: "5A5044", soft: "998C77", white: "FFFFFF", green: "3C783C" };
const pres = new pptxgen(); pres.layout = "LAYOUT_16x9"; pres.title = D.titel;
const H = "Cambria", B = "Calibri", MIN = 27, TITLE = 34, PH = ["A", "V", "I", "V", "A"];
const SP = __dirname + "/../../Stunde_Sparta/";
const txt = (s, text, o) => s.addText(text, { isTextBox: true, fontFace: B, color: C.dark, margin: 0, valign: "top", fontSize: MIN, ...o });
const num = s => { s.slideNumber = { x: 9.3, y: 5.3, w: 0.4, h: 0.25, fontFace: B, fontSize: 12, color: C.soft, align: "right" }; };
function aviva(s, k) { PH.forEach((l, i) => s.addText(l, { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, x: 7.15 + i * 0.5, y: 0.12, w: 0.44, h: 0.44,
  fill: { color: i === k ? C.terra : C.sand }, color: i === k ? C.white : C.soft, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 })); }
const tag = (s, t, fill = C.dark, color = C.white) => s.addText(t, { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, x: 6.55, y: 0.66, w: 3.0, h: 0.5,
  fill: { color: fill }, color, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
const loesung = s => tag(s, "Lösung", C.gold, C.dark);
const title = (s, t, k) => { aviva(s, k); txt(s, t, { x: 0.45, y: 0.15, w: 6.0, h: 1.05, fontSize: TITLE, bold: true, fontFace: H, valign: "middle" }); };
function panel(s, t, x, y, w, h, o = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: o.fill || C.white }, line: { color: o.line || C.terra, width: o.lw || 2 } });
  txt(s, t, { x: x + 0.2, y, w: w - 0.4, h, color: o.color || C.dark, bold: o.bold, valign: "middle", align: o.align, italic: o.italic });
}
function steps(s, items, y, gap, h = 0.55) { items.forEach((t, i) => {
  s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + i * gap + (h - 0.5) / 2, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
  txt(s, t, { x: 1.1, y: y + i * gap, w: 8.45, h, valign: "middle" }); }); }
const verstehen = (s, y = 4.35) => panel(s, "Vor dem Start: Was macht ihr als Erstes? Was habt ihr am Ende?", 0.45, y, 9.1, 0.95, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
const slide = (bg = C.white) => { const s = pres.addSlide(); s.background = { color: bg }; return s; };
function verlauf(k, gelenk, phase) {
  const s = slide(); title(s, "Wo stehen wir?", phase); tag(s, "Verlauf");
  D.verlauf.forEach((t, i) => { const y = 1.3 + i * 0.8, aktiv = i === k, fertig = i < k;
    s.addText(fertig ? "✓" : String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.07, w: 0.56, h: 0.56, fill: { color: aktiv ? C.terra : fertig ? C.sand : C.white }, line: { color: aktiv ? C.terra : C.soft, width: 2 }, color: aktiv ? C.white : C.muted, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.2, y, w: 8.35, h: 0.7, valign: "middle", bold: aktiv, color: aktiv ? C.terra : fertig ? C.soft : C.dark }); });
  num(s); s.addNotes("Gelenksatz: " + gelenk); }
const bild = (s, path, notes) => { s.addImage({ path, x: 0.95, y: 1.25, w: 8.1, h: 4.25 }); num(s); s.addNotes(notes); };

// Phasenfolie: Jetzt (Schritte) – Am Ende – Danach. Gelenksatz und Ansage in den Notizen.
function phase(nr, name, k, zeit, schritte, amEnde, danach, notes) {
  const s = slide(); title(s, "Phase " + nr + ": " + name, k); tag(s, zeit);
  schritte.forEach((t, i) => { const y = 1.3 + i * 0.62;
    s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.03, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.1, y, w: 8.45, h: 0.56, valign: "middle" }); });
  txt(s, [{ text: "Am Ende: ", options: { bold: true, color: C.terra } }, { text: amEnde }], { x: 0.45, y: 3.85, w: 9.1, h: 0.5, valign: "middle" });
  panel(s, "Danach: " + danach, 0.45, 4.45, 9.1, 0.8, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes(notes); return s; }
const PHASEN = ["Wissen prüfen", "Werkzeug", "Allein", "Gruppe", "Auswerten"];

// 1 Ziel und Ablauf
{ const s = slide(); aviva(s, 0);
  txt(s, D.titel, { x: 0.45, y: 0.15, w: 6.6, h: 1.05, fontSize: TITLE, bold: true, fontFace: H, valign: "middle" });
  txt(s, D.ziel, { x: 0.45, y: 1.3, w: 9.1, h: 0.95, bold: true, color: C.terra, valign: "middle" });
  [["Wissen prüfen", "7"], ["Werkzeug: TATTEA", "9"], ["Allein: eine Quelle prüfen", "18"], ["Gruppe: gemeinsames Urteil", "25"], ["Auswerten: dein Rat", "28"]].forEach(([t, m], i) => {
    const y = 2.4 + i * 0.58;
    s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.02, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.1, y, w: 6.5, h: 0.55, valign: "middle" });
    txt(s, m + " Min.", { x: 7.6, y, w: 1.95, h: 0.55, valign: "middle", align: "right", color: C.muted }); });
  num(s); s.addNotes("0–3 Min. Ziel vorlesen, Leitfrage: „" + D.leitfrage + "“ – „Heute übt ihr einen Klausurteil: das Sachurteil zur Glaubwürdigkeit, Schritt 4a. Jede Phase hat eine Folie: was ihr jetzt tut, was ihr am Ende habt, was danach kommt.“\nVorher: Tische A–D stellen; Gruppeneinteilung siehe Handreichung. Diese Folie am Ende wieder zeigen: Ziel erreicht?"); }

// 2 Phase 1
phase(1, PHASEN[0], 1, "allein · 7 Min.",
  ["Fülle das Schaubild aus dem Gedächtnis aus. (5 Min.)", "Vergleiche mit der Lösung und korrigiere. (2 Min.)"],
  "korrigiertes Schaubild Sparta", "ein Werkzeug, mit dem ihr Quellen prüft",
  "3–10 Min. Blatt Schaubild_Sparta_stumm austeilen, Heft und Hefter zu. Nach 5 Min. Lösungsfolie; Stichproben: „Wer hatte politische Rechte?“ – „Wer kontrollierte die Könige?“ – „Wie viele Heloten auf einen Spartiaten?“\nWarum: Ohne Sachwissen kein Blick dafür, was eine Quelle verschweigt oder überzeichnet.");
// 3 Lösung
{ const s = slide(); title(s, "Sparta – Lösung", 1); loesung(s);
  bild(s, SP + "Schaubild_Sparta_Loesung.png", "Selbst korrigieren (andere Farbe).\nGelenksatz zu Phase 2: „Ihr wisst wieder, wie Sparta aufgebaut war. Aber woher wissen wir das – und stimmt es? Jetzt bekommt ihr ein Werkzeug, mit dem ihr Quellen prüft.“"); }

// 4 Phase 2
phase(2, PHASEN[1], 2, "alle · 9 Min.",
  ["Stimme ab: Wer lobt Sparta wohl am meisten?", "Hör zu: So prüft TATTEA die Glaubwürdigkeit.", "Beantworte die Prüffragen."],
  "Musterurteil zu Pseudo-Xenophon", "Jeder prüft allein eine Quelle",
  "10–11 Min. Daumenabfrage mit drei Möglichkeiten: ein Athener – ein Philosoph – ein Grieche 500 Jahre später. Strichliste an der Tafel, nicht auflösen.");
// 5 TATTEA
{ const s = slide(); title(s, "TATTEA ist das Werkzeug", 2); tag(s, "Werkzeug");
  [["Autor", "→ Haltung?"], ["Entstehungszeit", "→ Abstand?"], ["Textsorte, Adressat", "→ Absicht?"], ["Tatsache oder Wertung?", "→ Was fehlt?"]].forEach(([a, b], i) => {
    const y = 1.3 + i * 0.98;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.85, rectRadius: 0.06, fill: { color: i === 3 ? C.dark : C.sand }, line: { color: i === 3 ? C.dark : C.sand } });
    txt(s, a, { x: 0.65, y, w: 4.9, h: 0.85, bold: true, valign: "middle", color: i === 3 ? C.gold : C.terra });
    txt(s, b, { x: 5.55, y, w: 3.9, h: 0.85, valign: "middle", bold: true, color: i === 3 ? C.white : C.dark }); });
  num(s); s.addNotes("11–13 Min. „TATTEA kennt ihr aus der Einleitung. Heute ist es das Werkzeug für das Sachurteil, Schritt 4a – wie weit kann ich dem Verfasser trauen?“\nAutor → Bewunderer, Gegner oder Prüfer? · Entstehungszeit → Augenzeuge oder aus zweiter Hand? · Textsorte/Adressat → loben, abwerten oder erklären?\nTatsache = überprüfbare Angabe; Wertung = Lob, Kritik, Meinung. Glaubwürdig ist nicht die ganze Quelle, sondern einzelne Aussagen. Und: Was lässt der Verfasser weg?"); }
// 6 Modell
{ const s = slide(); title(s, "So geht's – ein Beispiel", 2); tag(s, "Pseudo-Xenophon", C.sand, C.dark);
  [["stelle1", "Stelle 1"], ["stelle2", "Stelle 2"]].forEach(([key, lab], i) => { const [z, t] = D.modell[key]; const y = 1.3 + i * 2.05;
    txt(s, lab + " · " + z, { x: 0.45, y, w: 9.1, h: 0.5, bold: true, color: C.terra });
    panel(s, t, 0.45, y + 0.5, 9.1, 1.4, { fill: C.sand, line: C.sand, italic: true }); });
  num(s); s.addNotes("13–15 Min. Laut denken – die Klasse hört zu (Quelle aus der Probeklausur im Hefter):\n" + D.modell.denken.map(([a, b]) => a + ": " + b).join("\n") + "\nStelle 1: „Ein Gegner gibt etwas zu, das gegen seine Absicht spricht – glaubwürdig.“ Stelle 2: „Hier wertet er – Wellenlinie! Passt zu seiner Absicht – nicht glaubwürdig.“"); }
// 7 Musterurteil
{ const s = slide(); title(s, "So sieht das Sachurteil aus", 2); loesung(s);
  txt(s, D.modell.urteil.join(" "), { x: 0.45, y: 1.3, w: 9.1, h: 3.0 });
  panel(s, "Parteiisch heißt nicht wertlos.", 0.45, 4.45, 9.1, 0.8, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("15–18 Min. „Genau so – in zwei bis drei ganzen Sätzen – schreibt ihr Aufgabe c auf eurer Expertenkarte.“\nPrüffragen mit Stichproben (je zwei Schüler, neutral reagieren):\n" + D.pruef.map((x, i) => (i + 1) + ") " + x[0] + " → " + x[1]).join("\n") + "\nDann Gruppen nennen (Handreichung) – Gelenksatz: „Jetzt prüft jede Gruppe selbst eine Quelle über Sparta oder Athen.“"); }

// 8 Phase 3
{ const s = phase(3, PHASEN[2], 3, "allein · 18 Min.",
  ["Lies deine Quelle allein und markiere. (7 Min.)", "Fülle allein die Expertenkarte aus. (11 Min.)"],
  "Expertenkarte, c) in ganzen Sätzen", "In deiner Gruppe stellst du deine Quelle vor",
  "19–37 Min. Die Schüler sitzen von Anfang an an den drei Gruppentischen; jeder hat seine eigene Quelle (Verteilung: Handreichung). Aufgabenverständnis: „Was macht ihr als Erstes? Was habt ihr am Ende?“ – eine Person antwortet.\nMarkieren: unterstreichen = Aussage über Sparta/Athen, Wellenlinie = Wertung (steht auf der Karte).\nDann die nächste Folie (Operatoren) – je Operator ein Satz.\nEinzelarbeit: Es wird nicht gesprochen. Die Doppelbesetzungen (B bzw. D am selben Tisch) dürfen sich ab Aufgabe c kurz flüsternd abstimmen.\nUmhergehen mit dem Hilfeblatt – zuerst zu B und D (schwerste Texte). Kurzer Check bei jedem B- und D-Leser: „" + D.check + "“"); }
// 9 Operatoren
{ const s = slide(); title(s, "Die drei Aufgaben", 3); tag(s, "Operatoren", C.sand, C.dark);
  [["a) beschreiben", "wiedergeben, was im Text steht"], ["b) erläutern", "erklären, warum er so schreibt"], ["c) beurteilen", "begründet entscheiden: glaubwürdig?"]].forEach(([a, b], i) => {
    const y = 1.3 + i * 1.3;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 1.15, rectRadius: 0.06, fill: { color: C.sand }, line: { color: C.sand } });
    txt(s, a, { x: 0.65, y, w: 3.2, h: 1.15, bold: true, valign: "middle", color: C.terra });
    txt(s, b, { x: 3.85, y, w: 5.55, h: 1.15, valign: "middle" }); });
  num(s); s.addNotes("„a) Beschreiben: Was steht im Text? Noch keine Meinung – Stichworte mit Zeilen.“ Warnung: nicht nacherzählen, sondern das Bild ordnen.\n„b) Erläutern: Warum schreibt er so? Die Antwort steckt in der Einleitung – Autor, Zeit, Textsorte.“ Warnung: Lebensdaten mit dem Bild verbinden (‚weil er … ist, …‘).\n„c) Beurteilen: Ihr entscheidet – mit Grund, in ganzen Sätzen, wie im Muster.“ Warnung: nicht die ganze Quelle, sondern einzelne Aussagen beurteilen."); }

// 10 Phase 4
phase(4, PHASEN[3], 3, "Gruppe · 25 Min.",
  ["Stellt eure Quellen vor, A bis D (je 2 Min.).", "Füllt dabei alle die Tabelle aus.", "Beurteilt die Aussage auf der nächsten Folie. (15 Min.)"],
  "Tabelle und euer Urteil in ganzen Sätzen", "Puzzle an der Tafel und Auflösung",
  "37–47 Min. Kein Umsetzen nötig. Gelenksatz: „Jeder von euch ist Experte für eine Quelle. Erst alle vier zusammen zeigen, was über Sparta gesichert ist.“ Tabelle_Stammgruppe austeilen. Aufgabenverständnis sichern.\nVorstellen streng 2 Min. (Bild + Urteil); Doppelbesetzungen (B bzw. D) teilen sich die Zeit; die Zuhörer fragen je Quelle einmal: „Tatsache oder Wertung?“");
// 11 Urteil
{ const s = slide(); title(s, "Euer Urteil", 3); tag(s, "Gruppe · 15 Min.");
  panel(s, "beurteilen = Position beziehen und mit Belegen aus den Quellen begründen", 0.45, 1.3, 9.1, 1.1, { fill: C.sand, line: C.sand });
  txt(s, "Beurteilt die Aussage: „" + D.urteil + "“", { x: 0.45, y: 2.55, w: 9.1, h: 1.6, bold: true, valign: "middle" });
  panel(s, "Jeder schreibt das Urteil in ganzen Sätzen ins Heft.", 0.45, 4.35, 9.1, 0.9, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("47–62 Min. Pflicht, nicht kürzen. Impulse beim Umhergehen: „Woher hat Plutarch die Krypteia?“ – „Gibt es eine Quelle von einem Spartaner?“\nErwartung: teilweise richtig – gesichert ist, was unabhängige Quellen mit unterschiedlicher Haltung als Tatsache berichten (Argumente: Handreichung)."); }

// 12 Phase 5
phase(5, PHASEN[4], 4, "alle · 27 Min.",
  ["Nennt eure Zeile – ich trage sie an der Tafel ein.", "Prüft euer Urteil am Muster.", "Auflösung: Wer lobt Sparta am meisten?", "Schreibe allein deinen Rat. (7 Min.)"],
  "dein Rat im Heft", "Präsentationen zum Peloponnesischen Krieg",
  "62–68 Min. Gelenksatz: „Jede Gruppe hat das ganze Puzzle und ein Urteil. Jetzt setzen wir es zusammen und lösen eure Vermutung auf. Am Ende schreibt jeder allein – das ist unser Zielcheck.“\nJede Stammgruppe nennt vom Platz aus eine Zeile, du trägst ein (Tafelskizze in der Handreichung), alle prüfen ihre Tabelle.");
// 13–14 Puzzle
const kurz = {
  A: ["Xenophon: Athener, Bewunderer, Augenzeuge", "✓ Erziehung   ✗ Lob   – Heloten fehlen"],
  B: ["Plutarch: 500 Jahre später, zweite Hand", "Krypteia nur nach Aristoteles   ✗ Lykurg entlastet"],
  C: ["Perikles-Rede: Athener im Krieg, Lobrede", "✓ harte Erziehung   ✗ Selbstlob   – Ausgeschlossene fehlen"],
  D: ["Aristoteles: Philosoph, Rückblick", "✓ Zahlen und Gründe   – Kritiker aus der Rückschau"],
};
[["A", "B"], ["C", "D"]].forEach(pair => {
  const s = slide(); title(s, "Das Puzzle", 4); loesung(s);
  pair.forEach((k, i) => { const y = 1.3 + i * 2.05;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 1.9, rectRadius: 0.06, fill: { color: C.white }, line: { color: C.terra, width: 2 } });
    txt(s, k, { x: 0.6, y, w: 0.6, h: 1.9, bold: true, color: C.terra, fontFace: H, fontSize: 40, valign: "middle" });
    txt(s, kurz[k][0], { x: 1.25, y: y + 0.12, w: 8.15, h: 0.85, bold: true, valign: "middle" });
    txt(s, kurz[k][1], { x: 1.25, y: y + 0.95, w: 8.15, h: 0.85, valign: "middle", color: C.muted }); });
  num(s); s.addNotes("Nach dem Eintragen an der Tafel zum Abgleich zeigen."); });
// 15 Urteil – Muster
{ const s = slide(); title(s, "Euer Urteil – Muster", 4); loesung(s);
  txt(s, D.urteilMuster.join(" "), { x: 0.45, y: 1.3, w: 9.1, h: 4.0 });
  num(s); s.addNotes("68–71 Min. Erst eine Gruppe ihr Urteil vorlesen lassen, dann Muster. Prüfen: Position? Beleg? Unabhängigkeit bedacht?"); }
// 16 Aha
{ const s = slide(); title(s, "Auflösung", 4); tag(s, "Aha");
  D.aha.forEach((t, i) => panel(s, t, 0.45, 1.3 + i * 1.36, 9.1, 1.26, { fill: i ? C.white : C.dark, line: i ? C.terra : C.dark, color: i ? C.dark : C.gold, bold: !i }));
  num(s); s.addNotes("71–75 Min. Zurück zur Strichliste. „Ausgerechnet der Athener lobt Sparta am meisten – er war Nutznießer Spartas. Kein Spartaner schreibt; die Forschung spricht vom ‚spartanischen Trugbild‘.“\n„Unser Sparta-Text aus der letzten Stunde ist kein zusätzlicher Beweis: Er beruht selbst auf diesen Quellen. Die Forschung gleicht unabhängige Quellen ab – genau wie ihr.“"); }
// 17 Dein Rat
{ const s = slide(); title(s, "Dein Rat", 4); tag(s, "allein · 7 Min.");
  txt(s, D.abschluss, { x: 0.45, y: 1.3, w: 9.1, h: 2.6, bold: true, valign: "middle" });
  panel(s, "„Ich rate dir, …, weil …“ – im Heft, in ganzen Sätzen.", 0.45, 4.1, 9.1, 1.1, { fill: C.sand, line: C.sand });
  num(s); s.addNotes("75–86 Min. Zielcheck: Position – Sachargument (Abstand, Absicht, Tatsache/Wertung, unabhängige Quellen) – „weil“. Zwei vorlesen lassen, kurz würdigen. Argumente: Handreichung.\n86–90 Min. Folie 1 zeigen: Ziel erreicht? Ausblick: Präsentationen – Hauptquelle Thukydides, ein Athener. Jede Quelle mit TATTEA prüfen und mit einer zweiten, unabhängigen vergleichen."); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
