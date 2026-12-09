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

// Moderation in den Notizen, immer gleich gegliedert: ZEIT – SAGEN (wörtlich) – TUN – FRAGEN (Stichproben) – WARNUNG – ÜBERGANG (Gelenksatz).
const notiz = o => [
  o.zeit && "ZEIT: " + o.zeit,
  o.sagen && "SAGEN: " + o.sagen,
  o.tun && "TUN: " + o.tun,
  o.fragen && "FRAGEN (Stichproben, neutral reagieren): " + o.fragen,
  o.warnung && "WARNUNG VOR DEM FEHLER: " + o.warnung,
  o.uebergang && "ÜBERGANG: " + o.uebergang,
].filter(Boolean).join("\n\n");
// Phasenfolie: Jetzt (Schritte) – Am Ende – Danach.
function phase(nr, name, k, zeit, schritte, amEnde, danach, notes) {
  const s = slide(); title(s, "Phase " + nr + ": " + name, k); tag(s, zeit);
  schritte.forEach((t, i) => { const y = 1.3 + i * 0.62;
    s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.03, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.1, y, w: 8.45, h: 0.56, valign: "middle" }); });
  txt(s, [{ text: "Am Ende: ", options: { bold: true, color: C.terra } }, { text: amEnde }], { x: 0.45, y: 3.85, w: 9.1, h: 0.5, valign: "middle" });
  panel(s, "Danach: " + danach, 0.45, 4.45, 9.1, 0.8, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes(notiz(notes)); return s; }
const PHASEN = ["Wissen prüfen", "Werkzeug", "Allein", "Gruppe", "Auswerten"];

// 1 Ziel und Ablauf
{ const s = slide(); aviva(s, 0);
  txt(s, D.titel, { x: 0.45, y: 0.15, w: 6.6, h: 1.05, fontSize: TITLE, bold: true, fontFace: H, valign: "middle" });
  txt(s, D.ziel, { x: 0.45, y: 1.3, w: 9.1, h: 0.95, bold: true, color: C.terra, valign: "middle" });
  [["Wissen prüfen", "7"], ["Werkzeug: TATTEA", "9"], ["Allein: eine Quelle prüfen", "18"], ["Gruppe: gemeinsames Urteil", "23"], ["Auswerten: dein Rat", "28"]].forEach(([t, m], i) => {
    const y = 2.4 + i * 0.58;
    s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.02, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.1, y, w: 6.5, h: 0.55, valign: "middle" });
    txt(s, m + " Min.", { x: 7.6, y, w: 1.95, h: 0.55, valign: "middle", align: "right", color: C.muted }); });
  num(s); s.addNotes(notiz({ zeit: "0–3 Min. · Ankommen (A)",
    tun: "Vor der Stunde: drei Gruppentische stellen und nummerieren (5 – 5 – 4). Lose beim Hereinkommen ziehen lassen (A1–A3, B1, B1, B2, B3, C1–C3, D1, D2, D2, D3); am Tisch Quellenblatt und Expertenkarte nach Buchstabe austeilen, Schnipsel Schaubild_Sparta_Schnipsel geschnitten bereitlegen.",
    sagen: "„Unsere Leitfrage heute: " + D.leitfrage + " Euer Ziel steht hier: " + D.ziel + " Das ist ein Klausurteil – das Sachurteil zur Glaubwürdigkeit, Schritt 4a. Für jede Phase gibt es eine Folie: was ihr jetzt tut, was ihr am Ende habt und was danach kommt.“",
    uebergang: "„Bevor wir Quellen prüfen, brauchen wir unser Wissen über Sparta – ohne das merkt ihr nicht, was eine Quelle weglässt oder übertreibt.“" })); }

// 2 Phase 1
phase(1, PHASEN[0], 1, "allein · 7 Min.",
  ["Fülle das Schaubild aus dem Gedächtnis aus. (5 Min.)", "Korrigiere mit der Lösung, klebe ein. (2 Min.)"],
  "korrigiertes Schaubild im Heft", "ein Werkzeug, mit dem ihr Quellen prüft",
  { zeit: "3–10 Min. · Vorwissen (V), Wissens-Check",
    tun: "Schnipsel Schaubild_Sparta_Schnipsel austeilen (vorher schneiden). Hefte und Hefter zu. Nach der Korrektur ins Heft kleben.",
    sagen: "„Füllt das Schaubild allein aus dem Gedächtnis aus: Gruppen, Ämter, Pfeile. Fünf Minuten, ohne Hefter.“",
    fragen: "nach der Lösungsfolie: „Wer hatte politische Rechte?“ – „Wer kontrollierte die Könige?“ – „Wie viele Heloten kamen auf einen Spartiaten?“" });
// 3 Lösung
{ const s = slide(); title(s, "Sparta – Lösung", 1); loesung(s);
  bild(s, SP + "Schaubild_Sparta_Loesung.png", notiz({ zeit: "8–10 Min.",
    sagen: "„Korrigiert mit einer anderen Farbe und klebt den Schnipsel ins Heft.“",
    uebergang: "„Ihr wisst wieder, wie Sparta aufgebaut war. Aber woher wissen wir das eigentlich – und stimmt es? Jetzt bekommt ihr ein Werkzeug, mit dem ihr Quellen prüft. Am Ende dieser Phase habt ihr ein Musterurteil gesehen, wie ihr es gleich selbst schreibt.“" })); }

// 4 Phase 2
phase(2, PHASEN[1], 2, "Plenum · 9 Min.",
  ["Stimme ab: Wer lobt Sparta wohl am meisten?", "Hör zu: So prüft TATTEA die Glaubwürdigkeit.", "Beantworte die Prüffragen."],
  "Musterurteil zu Pseudo-Xenophon", "Jeder prüft allein eine Quelle",
  { zeit: "10–11 Min. · Informieren (I), direkt",
    sagen: "„Gleich lest ihr Texte von vier antiken Autoren über Sparta: einem Athener, einem Philosophen und einem Griechen, der 500 Jahre später schreibt – dazu eine Rede aus Athen. Wer von ihnen lobt Sparta wohl am meisten? Daumen hoch: der Athener – der Philosoph – der Grieche 500 Jahre später.“",
    tun: "Strichliste an die Tafel. Nicht auflösen – die Auflösung kommt am Ende." });
// 5 TATTEA
{ const s = slide(); title(s, "TATTEA ist das Werkzeug", 2); tag(s, "Werkzeug");
  [["Autor", "→ Haltung?"], ["Entstehungszeit", "→ Abstand?"], ["Textsorte, Adressat", "→ Absicht?"], ["Tatsache oder Wertung?", "→ Was fehlt?"]].forEach(([a, b], i) => {
    const y = 1.3 + i * 0.98;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.85, rectRadius: 0.06, fill: { color: i === 3 ? C.dark : C.sand }, line: { color: i === 3 ? C.dark : C.sand } });
    txt(s, a, { x: 0.65, y, w: 4.9, h: 0.85, bold: true, valign: "middle", color: i === 3 ? C.gold : C.terra });
    txt(s, b, { x: 5.55, y, w: 3.9, h: 0.85, valign: "middle", bold: true, color: i === 3 ? C.white : C.dark }); });
  num(s); s.addNotes(notiz({ zeit: "11–13 Min.",
    sagen: "„TATTEA kennt ihr aus der Einleitung. Heute ist es euer Werkzeug für das Sachurteil: Wie weit kann ich dem Verfasser trauen? Autor: Ist er Bewunderer, Gegner oder Prüfer? Entstehungszeit: War er dabei, oder weiß er es aus zweiter Hand? Textsorte und Adressat: Will er loben, abwerten oder erklären? Und dann trennt ihr: Tatsache – also überprüfbare Angaben – oder Wertung – Lob, Kritik, Meinung. Und ihr fragt: Was lässt er weg?“",
    warnung: "Glaubwürdig ist nie die ganze Quelle, sondern einzelne Aussagen.",
    fragen: "„Was ist eine Wertung?“ – „Was bedeutet ‚Abstand‘?“" })); }
// 6–7 Modell in zwei Schritten (wie Aufgabe b und c der Expertenkarte), Markierung sichtbar
{ const s = slide(); title(s, "Beispiel 1: Wer schreibt?", 2); tag(s, "wie Aufgabe b)", C.sand, C.dark);
  txt(s, "Pseudo-Xenophon (aus der Probeklausur)", { x: 0.45, y: 1.25, w: 9.1, h: 0.5, color: C.muted, bold: true });
  [["Autor", "Gegner der Demokratie", "→ parteiisch"], ["Entstehungszeit", "Perikles-Zeit, Athen", "→ Augenzeuge"], ["Textsorte", "Streitschrift", "→ abwerten"]].forEach(([a, b, c], i) => {
    const y = 1.9 + i * 1.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.95, rectRadius: 0.06, fill: { color: C.sand }, line: { color: C.sand } });
    txt(s, a, { x: 0.65, y, w: 2.75, h: 0.95, bold: true, valign: "middle", color: C.terra });
    txt(s, b, { x: 3.35, y, w: 3.35, h: 0.95, valign: "middle" });
    txt(s, c, { x: 6.75, y, w: 2.75, h: 0.95, valign: "middle", bold: true }); });
  num(s); s.addNotes(notiz({ zeit: "13–15 Min. · Modell, laut gedacht – Schritt 1 (die Klasse hört zu; Quelle aus der Probeklausur im Hefter)",
    sagen: "„Ich zeige euch an einem Text, den ihr kennt, genau das, was ihr gleich auf der Expertenkarte macht. Zuerst Aufgabe b: Wer schreibt? Der Autor ist ein Adliger und Gegner der Demokratie – also parteiisch. Er schreibt zur Zeit des Perikles in Athen – er hat die Demokratie selbst erlebt. Und es ist eine Streitschrift – er will die Demokratie schlechtmachen. Das heißt: Bei allem, was er sagt, frage ich mich, ob es zu dieser Absicht passt.“" })); }
{ const s = slide(); title(s, "Beispiel 2: Was glaube ich?", 2); tag(s, "wie Aufgabe c)", C.sand, C.dark);
  [["stelle1", "Tatsache ✓ – gegen seine Absicht zugegeben", "sng", "1F4E79"], ["stelle2", "Wertung ✗ – passt zu seiner Absicht", "wavy", C.terra]].forEach(([key, lab, u, col], i) => {
    const [z, t] = D.modell[key]; const y = 1.3 + i * 1.95;
    txt(s, lab + " (" + z + ")", { x: 0.45, y, w: 9.1, h: 0.5, bold: true, color: col });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y: y + 0.55, w: 9.1, h: 1.2, rectRadius: 0.06, fill: { color: C.sand }, line: { color: C.sand } });
    txt(s, [{ text: t, options: { underline: { style: u, color: col }, italic: true } }], { x: 0.65, y: y + 0.55, w: 8.7, h: 1.2, valign: "middle" }); });
  txt(s, [{ text: "unterstreichen", options: { underline: { style: "sng" } } }, { text: " = Aussage   ·   " }, { text: "Wellenlinie", options: { underline: { style: "wavy" } } }, { text: " = Wertung" }],
    { x: 0.45, y: 5.0, w: 9.1, h: 0.45, color: C.muted, bold: true });
  num(s); s.addNotes(notiz({ zeit: "15–16 Min. · Modell – Schritt 2",
    sagen: "„Jetzt Aufgabe c: Was glaube ich ihm? Stelle 1: Das Volk rudert die Schiffe und macht Athen mächtig. Das gibt ein Gegner der Demokratie zu – gegen seine eigene Absicht. Und wir wissen: Die Theten waren Ruderer. Das unterstreiche ich – eine Tatsache, die glaube ich. Stelle 2: Das Volk sei ungebildet und gemein. Das passt genau zu seiner Absicht – eine Wertung, Wellenlinie, die glaube ich ihm nicht.“",
    warnung: "Ein Gegner kann trotzdem Wahres berichten – gerade dann, wenn er etwas gegen seine Absicht zugibt." })); }
// 8 Musterurteil
{ const s = slide(); title(s, "Beispiel 3: das Urteil", 2); loesung(s);
  txt(s, D.modell.urteil.join(" "), { x: 0.45, y: 1.3, w: 9.1, h: 3.0 });
  panel(s, "Parteiisch heißt nicht wertlos.", 0.45, 4.45, 9.1, 0.8, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes(notiz({ zeit: "16–19 Min.",
    sagen: "„Und so sieht das Ergebnis aus: drei Sätze – wer, was glaubwürdig ist, was nicht. Genau so schreibt ihr gleich Aufgabe c auf eurer Expertenkarte.“",
    fragen: D.pruef.map((x, i) => (i + 1) + ") „" + x[0] + "“ → " + x[1]).join("  "),
    uebergang: "„Ihr habt gesehen, wie man mit TATTEA eine Quelle prüft. Jetzt prüft jeder von euch allein eine Quelle über Sparta oder Athen – sie liegt schon an eurem Platz. Am Ende habt ihr eine Expertenkarte mit einem Urteil in ganzen Sätzen.“" })); }

// 8 Phase 3
phase(3, PHASEN[2], 3, "allein · 18 Min.",
  ["Lies deine Quelle allein und markiere. (7 Min.)", "Fülle allein die Expertenkarte aus. (11 Min.)"],
  "Expertenkarte, c) in ganzen Sätzen", "In deiner Gruppe stellst du deine Quelle vor",
  { zeit: "19–39 Min. · Verarbeiten (V), indirekt – Einzelarbeit",
    sagen: "„Jeder hat eine eigene Quelle. Lest allein und markiert: unterstreichen heißt Aussage über Sparta, Wellenlinie heißt Wertung des Verfassers. Dann füllt ihr allein die Expertenkarte aus – a und b in Stichworten, c in ganzen Sätzen.“",
    tun: "Aufgabenverständnis: „Was macht ihr als Erstes? Was habt ihr am Ende?“ – eine Person antwortet. Dann Folie 10 (Operatoren). In der Einzelarbeit wird nicht gesprochen. Herumgehen mit dem Hilfeblatt – zuerst zu den B- und D-Lesern, jedem die Check-Frage: „" + D.check + "“." });
// 9 Operatoren
{ const s = slide(); title(s, "Die drei Aufgaben", 3); tag(s, "Operatoren", C.sand, C.dark);
  [["a) beschreiben", "wiedergeben, was im Text steht"], ["b) erläutern", "erklären, warum er so schreibt"], ["c) beurteilen", "begründet entscheiden: glaubwürdig?"]].forEach(([a, b], i) => {
    const y = 1.3 + i * 1.3;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 1.15, rectRadius: 0.06, fill: { color: C.sand }, line: { color: C.sand } });
    txt(s, a, { x: 0.65, y, w: 3.2, h: 1.15, bold: true, valign: "middle", color: C.terra });
    txt(s, b, { x: 3.85, y, w: 5.55, h: 1.15, valign: "middle" }); });
  num(s); s.addNotes(notiz({ zeit: "ca. 2 Min., vor dem Start der Einzelarbeit",
    sagen: "„a) Beschreiben: Was steht im Text? Noch keine Meinung – Stichworte mit Zeilen. b) Erläutern: Warum schreibt er so? Die Antwort steckt in der Einleitung: Wer ist er, wann schreibt er, woher weiß er es? c) Beurteilen: Ihr entscheidet mit Grund, in ganzen Sätzen – wie im Muster.“",
    warnung: "a) nicht nacherzählen, sondern das Bild ordnen. b) Lebensdaten mit dem Bild verbinden („weil er … ist, …“). c) nicht die ganze Quelle beurteilen, sondern einzelne Aussagen." })); }

// 10 Phase 4
phase(4, PHASEN[3], 3, "Gruppe · 23 Min.",
  ["Stellt eure Quellen vor, A bis D (je 2 Min.).", "Füllt dabei alle die Tabelle aus.", "Beurteilt die Aussage auf der nächsten Folie. (14 Min.)"],
  "Tabelle und euer Urteil in ganzen Sätzen", "Puzzle an der Tafel und Auflösung",
  { zeit: "39–48 Min. · Verarbeiten (V), Gruppe",
    sagen: "„Jeder von euch ist jetzt Experte für eine Quelle. Aber erst alle vier zusammen zeigen, was über Sparta wirklich gesichert ist. Stellt eure Quelle in zwei Minuten vor: Bild und Urteil. Die anderen tragen ein und fragen einmal nach: Tatsache oder Wertung?“",
    tun: "Tabelle_Stammgruppe austeilen. Zeit streng halten (2 Min. je Quelle, Doppelbesetzungen teilen sich die Zeit).",
    uebergang: "„Jetzt habt ihr alle vier Quellen. Damit beurteilt ihr eine Aussage – das ist euer gemeinsames Urteil.“ → Folie 12" });
// 11 Urteil
{ const s = slide(); title(s, "Phase 4: Euer Urteil", 3); tag(s, "Gruppe · 14 Min.");
  panel(s, "Merke: " + D.merksatz, 0.45, 1.3, 9.1, 1.15, { fill: C.sand, line: C.sand, bold: true });
  txt(s, "Beurteilt die Aussage: „" + D.urteil + "“", { x: 0.45, y: 2.6, w: 9.1, h: 1.4, bold: true, valign: "middle" });
  panel(s, "Bezieht Position, belegt mit den Quellen – jeder schreibt in ganzen Sätzen ins Heft.", 0.45, 4.1, 9.1, 1.15, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes(notiz({ zeit: "48–62 Min. · Pflicht, nicht kürzen",
    sagen: "„Merkt euch: Zwei Zeugen, von denen einer beim anderen abschreibt, sind nur ein Zeuge. Beurteilen heißt: Position beziehen und mit Belegen aus den Quellen begründen. Besprecht es gemeinsam – aber jeder schreibt.“",
    tun: "Herumgehen. Impulse bei Bedarf: „Woher hat Plutarch die Krypteia?“ – „Woher kennt Plutarch die Erziehung?“ (Einleitung: Xenophon) – „Gibt es eine Quelle von einem Spartaner?“",
    fragen: "Erwartung: teilweise richtig – gesichert ist, was unabhängige Quellen mit unterschiedlicher Haltung als Tatsache berichten (Argumente: Handreichung)." })); }

// 12 Phase 5
phase(5, PHASEN[4], 4, "Plenum · 28 Min.",
  ["Vergleicht eure Tabelle mit der Lösung. (3 Min.)", "Eine Gruppe liest ihr Urteil vor. (4 Min.)", "Auflösung: Wer lobt Sparta am meisten? (3 Min.)", "Schreibe allein deinen Rat. (7 Min.)"],
  "dein Rat im Heft", "Präsentationen zum Peloponnesischen Krieg",
  { zeit: "62–65 Min. · Auswerten (A) – nie streichen",
    sagen: "„Jede Gruppe hat jetzt eine vollständige Tabelle und ein Urteil. Zuerst prüft ihr eure Tabelle an der Lösung, dann vergleichen wir ein Urteil mit dem Muster, dann löse ich eure Vermutung vom Anfang auf. Zum Schluss schreibt jeder allein – das ist unser Zielcheck.“",
    tun: "Folien 14–15 zeigen; die Gruppen gleichen ihre Tabelle ab und ergänzen (kein Tafelbild nötig – alle Gruppen haben dieselbe Tabelle). Dann Folie 16 (Urteil), 17 (Auflösung), 18 (Rat)." });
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
  num(s); s.addNotes(notiz({ sagen: "„Vergleicht mit eurer Tabelle und ergänzt, was fehlt.“" })); });
// 15 Urteil – Muster
{ const s = slide(); title(s, "Muster zu eurem Urteil", 4); loesung(s);
  txt(s, D.urteilMuster.join(" "), { x: 0.45, y: 1.3, w: 9.1, h: 4.0 });
  num(s); s.addNotes(notiz({ zeit: "65–69 Min.",
    tun: "Erst eine Gruppe ihr Urteil vorlesen lassen, dann das Muster zeigen.",
    fragen: "„Hat die Gruppe Position bezogen? Belegt? An die Unabhängigkeit gedacht?“",
    sagen: "Nur wenn nach der Krypteia gefragt wird: „Platon beschreibt die Krypteia nur als Abhärtung – ohne Tötungen. Ob regelmäßig getötet wurde, ist in der Forschung umstritten.“" })); }
// 16 Aha
{ const s = slide(); title(s, "Auflösung", 4); tag(s, "Aha");
  D.aha.forEach((t, i) => panel(s, t, 0.45, 1.3 + i * 1.36, 9.1, 1.26, { fill: i ? C.white : C.dark, line: i ? C.terra : C.dark, color: i ? C.dark : C.gold, bold: !i }));
  num(s); s.addNotes(notiz({ zeit: "69–72 Min.",
    tun: "Zurück zur Strichliste der Daumenabfrage.",
    sagen: "„Ausgerechnet der Athener lobt Sparta am meisten – er war Nutznießer Spartas. Kein Spartaner schreibt; die Forschung spricht vom ‚spartanischen Trugbild‘. Und unser Sparta-Text aus der letzten Stunde ist kein zusätzlicher Beweis: Er beruht selbst auf diesen Quellen. Die Forschung gleicht unabhängige Quellen ab – genau wie ihr heute.“" })); }
// 17 Dein Rat
{ const s = slide(); title(s, "Dein Rat", 4); tag(s, "allein · 7 Min.");
  txt(s, D.abschluss, { x: 0.45, y: 1.3, w: 9.1, h: 2.6, bold: true, valign: "middle" });
  panel(s, "„Ich rate dir, …, weil …“ – im Heft, in ganzen Sätzen.", 0.45, 4.1, 9.1, 1.1, { fill: C.sand, line: C.sand });
  num(s); s.addNotes(notiz({ zeit: "72–79 Min. schreiben · 79–82 zwei vorlesen · 82–84 Folie 1: Ziel erreicht? · 6 Min. Puffer",
    sagen: "„Jetzt allein: Berate deinen Mitschüler. Schreib, was du ihm rätst und warum.“ – Am Ende, Folie 1: „Habt ihr das Ziel erreicht? Für eure Präsentationen gilt: Jede Quelle mit TATTEA prüfen und mit einer zweiten, unabhängigen vergleichen – eure Hauptquelle Thukydides ist ein Athener.“",
    fragen: "Prüfkriterien beim Vorlesen: Position (Rat) – Sachargument (Abstand, Absicht, Tatsache/Wertung, unabhängige Quellen) – „weil“. Argumente: Handreichung." })); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
