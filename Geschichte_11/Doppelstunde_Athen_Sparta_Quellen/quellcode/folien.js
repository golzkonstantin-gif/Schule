// Folien „Athen und Sparta – wem können wir trauen?“ (Doppelstunde, 90 Min., Gruppenpuzzle). AVIVA, Verlaufsfolie mit Gelenksatz bei jedem Wechsel,
// Operator vor jeder Aufgabe erklärt, Aufgabenverständnis vor jeder Arbeitsphase. Alle Texte für die Klasse ≥ 27 pt, Foliennummern automatisch.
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

// 1 Titel
{ const s = slide(C.dark);
  txt(s, "GESCHICHTE · KLASSE 11 · DOPPELSTUNDE", { x: 0.7, y: 1.0, w: 8.6, h: 0.5, bold: true, color: C.gold, charSpacing: 2 });
  txt(s, D.titel, { x: 0.7, y: 1.55, w: 8.6, h: 1.5, fontSize: 40, bold: true, fontFace: H, color: C.white });
  txt(s, D.untertitel, { x: 0.7, y: 3.3, w: 8.6, h: 0.6, color: "E8DFD0" });
  s.addNotes("Schwerpunkt: " + D.schwerpunkt + ".\nZeit: 0–3 Ankommen · 3–13 Wissens-Check · 13–25 Werkzeug TATTEA + Modell · 25–45 Expertenphase · 45–65 Stammgruppen · 65–90 Auswerten (Puzzle, Aha, Abschlussaufgabe).\nVorher: Gruppeneinteilung festlegen (A 3, B 4, C 3, D 4) – siehe Handreichung."); }

// 2 Ziel und Verlauf
{ const s = slide(); title(s, "Ziel und Verlauf", 0); tag(s, "Ankommen");
  txt(s, D.ziel, { x: 0.45, y: 1.25, w: 9.1, h: 1.0, bold: true, color: C.terra, valign: "middle" });
  steps(s, D.verlauf.map((t, i) => i === 3 ? t + " *" : t), 2.4, 0.6);
  num(s); s.addNotes("0–3 Min. Ziel vorlesen, Leitfrage nennen: „" + D.leitfrage + "“\n„Heute übt ihr einen Klausurteil: das Sachurteil zur Glaubwürdigkeit, Schritt 4a.“ * = das gemeinsame Gruppenurteil fällt bei Zeitnot weg."); }

// 3 Wissens-Check Sparta
{ const s = slide(); title(s, "Sparta aus dem Gedächtnis", 1); tag(s, "allein · 5 Min.");
  bild(s, SP + "quellcode/schaubild_stumm.png", "3–8 Min. Blatt Schaubild_Sparta_stumm austeilen. Heft und Hefter zu. „Füllt das Schaubild aus dem Gedächtnis aus – Gruppen, Ämter, Pfeile.“\nWarum: Die Quellen lassen sich nur prüfen, wenn das Sachwissen sitzt (Wissens-Check)."); }
// 4 Lösung
{ const s = slide(); title(s, "Sparta – Lösung", 1); loesung(s);
  bild(s, SP + "Schaubild_Sparta_Loesung.png", "8–10 Min. Selbst korrigieren (andere Farbe). Stichproben: „Wer hatte politische Rechte?“ – „Wer kontrollierte die Könige?“ – „Wie viele Heloten auf einen Spartiaten?“"); }
// 5 Falschbehauptungen Athen
{ const s = slide(); title(s, "Athen: Stimmt das?", 1); tag(s, "allein · 2 Min.");
  D.falsch.forEach(([f], i) => panel(s, f, 0.45, 1.35 + i * 1.3, 9.1, 1.1, { line: C.soft }));
  num(s); s.addNotes("10–12 Min. „Korrigiert die drei Behauptungen im Kopf – gleich frage ich nach.“ Stichproben bei drei Schülern."); }
// 6 Lösung Athen
{ const s = slide(); title(s, "Athen – Lösung", 1); loesung(s);
  D.falsch.forEach(([, r], i) => panel(s, r, 0.45, 1.35 + i * 1.3, 9.1, 1.1, { line: C.green }));
  num(s); s.addNotes("12–13 Min."); }

// 7 Verlauf → Werkzeug
verlauf(1, "„Ihr wisst wieder, wie Sparta und Athen aufgebaut waren. Aber woher wissen wir das eigentlich – und stimmt es? Jetzt bekommt ihr ein Werkzeug, mit dem ihr Quellen prüft. Damit arbeitet ihr gleich in Gruppen; am Ende schreibt jeder ein eigenes Urteil.“", 2);
// 8 Daumenabfrage
{ const s = slide(); title(s, "Eure Vermutung", 2); tag(s, "Daumen");
  txt(s, "Wer zeichnet das positivste Bild von Sparta?", { x: 0.45, y: 1.3, w: 9.1, h: 0.9, bold: true, valign: "middle" });
  ["ein Athener", "ein Philosoph", "ein Grieche 500 Jahre später"].forEach((t, i) => panel(s, t, 0.45 + i * 3.08, 2.6, 2.9, 1.5, { align: "center", bold: true, line: C.gold }));
  txt(s, "Die Auflösung kommt am Ende der Stunde.", { x: 0.45, y: 4.45, w: 9.1, h: 0.6, color: C.muted, italic: true });
  num(s); s.addNotes("13–14 Min. Daumen hoch bei jeder Option, Ergebnis an der Tafel notieren (Strichliste). Nicht auflösen."); }
// 9 Begriff
{ const s = slide(); title(s, "Glaubwürdigkeit prüfen", 2); tag(s, "Begriff");
  panel(s, "Sachurteil (Schritt 4a): Wie weit kann ich dem Verfasser trauen?", 0.45, 1.3, 9.1, 1.1, { bold: true, line: C.terra });
  txt(s, "Tatsache = überprüfbare Angabe (Zahl, Ereignis, Einrichtung)", { x: 0.45, y: 2.65, w: 9.1, h: 0.9 });
  txt(s, "Wertung = Lob, Kritik, Meinung des Verfassers", { x: 0.45, y: 3.55, w: 9.1, h: 0.9 });
  panel(s, "Glaubwürdig ist nicht die ganze Quelle, sondern einzelne Aussagen.", 0.45, 4.45, 9.1, 0.9, { fill: C.sand, line: C.sand, bold: true });
  num(s); s.addNotes("14–16 Min. Begriffsfolie. „Glaubwürdigkeit ist kein Ja oder Nein für die ganze Quelle. Wir trennen: Tatsachen prüfen wir am Sparta- bzw. Athen-Text der letzten Stunden, Wertungen erklären wir aus der Haltung des Verfassers.“\nPrüffrage: „‚Sparta ist die mächtigste Stadt‘ – Tatsache oder Wertung?“ (eher Wertung/Behauptung; überprüfbar wäre: Sparta führte den Peloponnesischen Bund)."); }
// 10 TATTEA als Werkzeug
{ const s = slide(); title(s, "TATTEA ist das Werkzeug", 2); tag(s, "Werkzeug");
  [["Autor", "→ Haltung?"], ["Entstehungszeit", "→ Abstand?"], ["Textsorte, Adressat", "→ Absicht?"], ["Tatsache oder Wertung?", "→ im Text belegt?"]].forEach(([a, b], i) => {
    const y = 1.3 + i * 0.98;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.85, rectRadius: 0.06, fill: { color: i === 3 ? C.dark : C.sand }, line: { color: i === 3 ? C.dark : C.sand } });
    txt(s, a, { x: 0.65, y, w: 4.9, h: 0.85, bold: true, valign: "middle", color: i === 3 ? C.gold : C.terra });
    txt(s, b, { x: 5.55, y, w: 3.9, h: 0.85, valign: "middle", bold: true, color: i === 3 ? C.white : C.dark }); });
  num(s); s.addNotes("16–18 Min. „TATTEA kennt ihr aus der Einleitung. Heute seht ihr: Es ist auch das Werkzeug für das Sachurteil.“\nAutor → Bewunderer, Gegner oder Prüfer? · Entstehungszeit → Augenzeuge oder aus zweiter Hand? · Textsorte/Adressat → loben, abwerten oder erklären? · Dann: Tatsachen im Sparta- bzw. Athen-Text nachprüfen, Wertungen aus der Haltung erklären.\nMerksatz: „TATTEA ist nicht nur die Einleitung – es ist das Werkzeug für das Sachurteil.“"); }
// 11–12 Modell: Stellen
[["stelle1", "Stelle 1"], ["stelle2", "Stelle 2"]].forEach(([key, lab]) => {
  const [z, t] = D.modell[key];
  const s = slide(); title(s, "So geht's – ein Beispiel", 2); tag(s, lab + " · " + z, C.sand, C.dark);
  txt(s, "Pseudo-Xenophon (aus der Probeklausur)", { x: 0.45, y: 1.25, w: 9.1, h: 0.55, color: C.muted, bold: true });
  panel(s, t, 0.45, 1.9, 9.1, 3.4, { fill: C.sand, line: C.sand, italic: true });
  num(s); s.addNotes("18–22 Min. Laut denken – die Klasse hört zu. Stelle 1: „Hier gibt ein Gegner der Demokratie etwas zu, das gegen seine eigene Absicht spricht.“ Stelle 2: „Hier wertet er – Wellenlinie!“\nDas Quellenblatt Pseudo-Xenophon haben die Schüler im Hefter (Probeklausur)."); });
// 13–14 Laut denken
[[0, 3], [3, 5]].forEach(([von, bis], n) => {
  const s = slide(); title(s, "So geht's – laut gedacht", 2); tag(s, n ? "Prüfen" : "TATTEA", C.sand, C.dark);
  D.modell.denken.slice(von, bis).forEach(([a, b], i) => { const hh = n ? 1.85 : 1.25, y = 1.3 + i * (hh + 0.12);
    txt(s, a, { x: 0.45, y, w: 3.0, h: hh, bold: true, color: C.terra, fontFace: H, valign: "middle" });
    txt(s, b, { x: 3.5, y, w: 6.05, h: hh, valign: "middle" }); });
  num(s); s.addNotes(n ? "Warnung vor dem Fehler: „Parteiisch heißt nicht wertlos – auch ein Gegner liefert brauchbare Tatsachen.“" : "Die ersten drei TATTEA-Fragen auf den Verfasser anwenden."); });
// 15–16 Musterurteil
{ const s = slide(); title(s, "So sieht das Sachurteil aus", 2); loesung(s);
  txt(s, D.modell.urteil.slice(0, 2).join(" "), { x: 0.45, y: 1.3, w: 9.1, h: 4.0, lineSpacingMultiple: 1.0 });
  num(s); s.addNotes("22–24 Min. Musterurteil vorlesen. „Genau so soll Aufgabe c auf eurer Expertenkarte aussehen – in Stichworten.“"); }
{ const s = slide(); title(s, "So sieht das Sachurteil aus", 2); loesung(s);
  txt(s, D.modell.urteil[2], { x: 0.45, y: 1.3, w: 9.1, h: 2.5 });
  panel(s, D.modell.warnung, 0.45, 4.0, 9.1, 1.25, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); }
// 17 Prüffragen
{ const s = slide(); title(s, "Kurz geprüft", 2); tag(s, "Stichprobe");
  steps(s, D.pruef.map(x => x[0]), 1.35, 1.25, 1.1);
  num(s); s.addNotes("24–25 Min. Je Frage zwei Schüler unterschiedlichen Niveaus, neutral reagieren.\n" + D.pruef.map((x, i) => (i + 1) + ") " + x[1]).join("\n")); }
// 18 Gruppenpuzzle
{ const s = slide(); title(s, "Gruppenpuzzle – so geht's", 2); tag(s, "Ablauf");
  panel(s, "Expertengruppen A B C D: jede Gruppe prüft eine Quelle", 0.45, 1.3, 9.1, 1.05, { fill: C.sand, line: C.sand, bold: true });
  txt(s, "↓  In der Expertengruppe durchzählen: 1 – 2 – 3", { x: 0.45, y: 2.5, w: 9.1, h: 0.75, valign: "middle", color: C.terra, bold: true });
  panel(s, "Stammgruppen 1 2 3: aus jeder Quelle ein Experte", 0.45, 3.35, 9.1, 1.05, { fill: C.dark, line: C.dark, color: C.white, bold: true });
  txt(s, "Erst alle vier Quellen zusammen ergeben das Bild.", { x: 0.45, y: 4.6, w: 9.1, h: 0.65, italic: true, color: C.muted });
  num(s); s.addNotes("Einteilung (Handreichung): A Xenophon 3 · B Plutarch 4 · C Perikles 3 · D Aristoteles 4. In B und D zählen die vierten Personen 1 bzw. 2 → Stammgruppe 1: A B B C D · 2: A B C D D · 3: A B C D.\nB und D sind die schwierigsten Texte – deshalb vier Personen."); }

// 19 Verlauf → Experten
verlauf(2, "„Ihr habt gesehen, wie man mit TATTEA eine Quelle prüft. Jetzt prüft jede Gruppe selbst eine Quelle über Sparta oder Athen. Am Ende habt ihr eine Expertenkarte, mit der ihr eure Quelle in der Stammgruppe vorstellt.“", 3);
// 20 Auftrag Expertenphase
{ const s = slide(); title(s, "Expertenphase", 3); tag(s, "Gruppe · 20 Min.");
  steps(s, ["Lies die Quelle allein und markiere (7 Min.).", "Füllt zu viert die Expertenkarte aus (9 Min.).", "Expertencheck: Ich frage eine Person (4 Min.)."], 1.3, 0.72, 0.6);
  txt(s, [{ text: "unterstreichen", options: { underline: { style: "sng" } } }, { text: " = Aussage   ·   " }, { text: "Wellenlinie", options: { underline: { style: "wavy" } } }, { text: " = Wertung" }],
    { x: 0.45, y: 3.55, w: 9.1, h: 0.5, color: C.muted, bold: true });
  verstehen(s);
  num(s); s.addNotes("25–45 Min. Quellenblätter A–D und Expertenkarten austeilen. Erst Aufgabenverständnis sichern: Eine Person sagt, was sie als Erstes tut (allein lesen und markieren) und was am Ende vorliegt (ausgefüllte Expertenkarte).\nDann die drei Operatoren auf den nächsten Folien kurz erklären und starten.\nUmhergehen mit dem Hilfeblatt (Stolpersteine, gestufte Hilfen). Nach 16 Min. Expertencheck: „" + D.check + "“"); }
// 21–23 Operatoren
D.aufgaben.forEach(([op, erkl, f], i) => {
  const s = slide(); title(s, "Aufgabe " + String.fromCharCode(97 + i) + ") – " + op, 3); tag(s, "Operator", C.sand, C.dark);
  panel(s, op + " = " + erkl, 0.45, 1.3, 9.1, 1.45, { fill: C.sand, line: C.sand });
  const t = i === 0 ? "Beschreibe, welches Bild der Verfasser von Sparta zeichnet (C: von Athen und Sparta)." : f("A");
  txt(s, t, { x: 0.45, y: 2.95, w: 9.1, h: 2.35, bold: true, valign: "middle" });
  num(s); s.addNotes(["„Beschreiben: Was steht im Text? Noch keine Meinung – mit Zeilen.“ Warnung: nicht nacherzählen, sondern das Bild ordnen (Gesellschaft, Erziehung, Krieg …).",
    "„Erläutern: Warum schreibt er so? Die Antwort steckt in der Einleitung – Autor, Zeit, Textsorte.“ Warnung: nicht nur Lebensdaten abschreiben, sondern mit dem Bild verbinden (‚weil er … ist, …‘).",
    "„Beurteilen: Ihr entscheidet – mit Grund. Wie beim Beispiel: Tatsache prüfen, Wertung erklären.“ Warnung: nicht ‚glaubwürdig/nicht glaubwürdig‘ für die ganze Quelle, sondern Aussagen trennen."][i]); });

// 24 Verlauf → Stammgruppe
verlauf(3, "„Jeder von euch ist jetzt Experte für eine Quelle. Aber erst alle vier zusammen zeigen, woher unser Bild von Sparta kommt. In der Stammgruppe setzt ihr das Puzzle zusammen – am Ende hat jeder die vollständige Tabelle.“", 3);
// 25 Auftrag Stammgruppe
{ const s = slide(); title(s, "Stammgruppe", 3); tag(s, "Gruppe · 20 Min.");
  steps(s, ["Setzt euch in eure Stammgruppe 1, 2 oder 3.", "Stellt nacheinander eure Quelle vor (je 3 Min.).", "Füllt dabei alle die Tabelle aus.", "* Beurteilt: am glaubwürdigsten, am wenigsten?"], 1.3, 0.72, 0.6);
  verstehen(s, 4.3);
  num(s); s.addNotes("45–65 Min. Tabelle_Stammgruppe austeilen. Aufgabenverständnis: „Was macht ihr als Erstes? (Reihenfolge A–B–C–D, vorstellen) – Was habt ihr am Ende? (vollständige Tabelle, * Urteil im Heft)“.\nDoppelexperten (B bzw. D) teilen sich die 3 Minuten.\n* Bei Zeitnot entfällt Schritt 3 – dann direkt zum Auswerten."); }

// 26 Verlauf → Urteil
verlauf(4, "„Jede Stammgruppe hat jetzt das ganze Puzzle. Jetzt setzen wir es an der Tafel zusammen und lösen eure Vermutung vom Anfang auf. Am Ende schreibt jeder ein eigenes Urteil – das ist unser Zielcheck.“", 4);
// 27–28 Puzzle an der Tafel
const kurz = {
  A: ["Xenophon: Athener, Bewunderer, Augenzeuge, Lobschrift", "✓ Erziehung   ✗ Lob   – Heloten fehlen"],
  B: ["Plutarch: 500 Jahre später, zweite Hand, Biografie", "✓ Krypteia   ✗ Lykurg entlastet (Vermutung)"],
  C: ["Perikles-Rede: Athener im Krieg, Lobrede", "✓ Fakten zu Sparta   ✗ Selbstlob   – Ausgeschlossene fehlen"],
  D: ["Aristoteles: Philosoph, Rückblick, Analyse", "✓ Zahlen und Gründe   – aber Kritiker aus der Rückschau"],
};
[["A", "B"], ["C", "D"]].forEach(pair => {
  const s = slide(); title(s, "Das Puzzle", 4); loesung(s);
  pair.forEach((k, i) => { const y = 1.3 + i * 2.05;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 1.9, rectRadius: 0.06, fill: { color: C.white }, line: { color: C.terra, width: 2 } });
    txt(s, k, { x: 0.6, y, w: 0.6, h: 1.9, bold: true, color: C.terra, fontFace: H, fontSize: 40, valign: "middle" });
    txt(s, kurz[k][0], { x: 1.25, y: y + 0.12, w: 8.15, h: 0.95, bold: true, valign: "middle" });
    txt(s, kurz[k][1], { x: 1.25, y: y + 0.98, w: 8.15, h: 0.85, valign: "middle", color: C.muted }); });
  num(s); s.addNotes("65–72 Min. Jede Stammgruppe nennt vom Platz aus eine Zeile (Gruppe 1: A und B). Die Lehrkraft trägt ins Tafelbild ein (Tafelskizze in der Handreichung), alle prüfen und ergänzen ihre Tabelle. Danach diese Folie zum Abgleich."); });
// 29 Aha
{ const s = slide(); title(s, "Auflösung", 4); tag(s, "Aha");
  D.aha.forEach((t, i) => panel(s, t, 0.45, 1.3 + i * 1.36, 9.1, 1.26, { fill: i ? C.white : C.dark, line: i ? C.terra : C.dark, color: i ? C.dark : C.gold, bold: !i }));
  num(s); s.addNotes("72–76 Min. Zurück zur Strichliste der Daumenabfrage. „Ausgerechnet der Athener lobt Sparta am meisten – weil er Nutznießer Spartas war. Und: Kein Spartaner schreibt. Die Forschung spricht deshalb vom ‚spartanischen Trugbild‘.“\nGegenprobe: Auch unser Bild von Athen stammt fast nur von Athenern (Perikles, Pseudo-Xenophon)."); }
// 30 Abschlussaufgabe
{ const s = slide(); title(s, "Dein Rat", 4); tag(s, "allein · 10 Min.");
  txt(s, D.abschluss, { x: 0.45, y: 1.3, w: 9.1, h: 2.6, bold: true, valign: "middle" });
  panel(s, "„Ich rate dir, …, weil …“ – im Heft, in ganzen Sätzen.", 0.45, 4.1, 9.1, 1.1, { fill: C.sand, line: C.sand });
  num(s); s.addNotes("76–86 Min. Zielcheck. Prüfkriterien: Position (Rat) – Sachargument (Abstand, Absicht, Tatsache/Wertung) – „weil“. Danach zwei Schüler vorlesen lassen (86–89), kurz würdigen.\nMögliche Argumente: siehe Handreichung."); }
// 31 Ziel erreicht
{ const s = slide(); title(s, "Ziel erreicht?", 4); tag(s, "Rückblick");
  txt(s, D.ziel, { x: 0.45, y: 1.3, w: 9.1, h: 1.1, bold: true, color: C.terra, valign: "middle" });
  panel(s, "Für eure Präsentationen: Jede Quelle mit TATTEA prüfen – Tatsache oder Wertung?", 0.45, 2.8, 9.1, 1.5, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("89–90 Min. Rückbezug auf das Ziel. Ausblick: Präsentationen zum Peloponnesischen Krieg – die Hauptquelle ist Thukydides, ein Athener."); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
