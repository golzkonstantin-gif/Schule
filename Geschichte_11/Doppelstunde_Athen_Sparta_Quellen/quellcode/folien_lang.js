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
  s.addNotes("Schwerpunkt: " + D.schwerpunkt + ".\nZeit: 0–3 Ankommen · 3–10 Wissens-Check · 10–19 Werkzeug TATTEA + Modell · 19–41 Expertenphase · 41–63 Stammgruppen mit gemeinsamem Urteil · 63–90 Auswerten (Puzzle, Aha, Abschlussaufgabe, Puffer).\nVorher: Gruppeneinteilung festlegen (A 3, B 4, C 3, D 4) – siehe Handreichung."); }

// 2 Ziel und Verlauf
{ const s = slide(); title(s, "Ziel und Verlauf", 0); tag(s, "Ankommen");
  txt(s, D.ziel, { x: 0.45, y: 1.25, w: 9.1, h: 1.0, bold: true, color: C.terra, valign: "middle" });
  steps(s, D.verlauf, 2.4, 0.6);
  num(s); s.addNotes("0–3 Min. Ziel vorlesen, Leitfrage nennen: „" + D.leitfrage + "“\n„Heute übt ihr einen Klausurteil: das Sachurteil zur Glaubwürdigkeit, Schritt 4a. Ihr schreibt drei Urteile: eins zu eurer Quelle, eins in der Gruppe, eins am Ende allein.“"); }

// 3–4 Wissens-Check Sparta
{ const s = slide(); title(s, "Sparta aus dem Gedächtnis", 1); tag(s, "allein · 5 Min.");
  bild(s, SP + "quellcode/schaubild_stumm.png", "3–8 Min. Blatt Schaubild_Sparta_stumm austeilen. Heft und Hefter zu. „Füllt das Schaubild aus dem Gedächtnis aus – Gruppen, Ämter, Pfeile.“\nWarum: Ohne Sachwissen lässt sich nicht erkennen, was eine Quelle verschweigt oder überzeichnet (Wissens-Check)."); }
{ const s = slide(); title(s, "Sparta – Lösung", 1); loesung(s);
  bild(s, SP + "Schaubild_Sparta_Loesung.png", "8–10 Min. Selbst korrigieren (andere Farbe). Stichproben: „Wer hatte politische Rechte?“ – „Wer kontrollierte die Könige?“ – „Wie viele Heloten auf einen Spartiaten?“"); }

// 5 Verlauf → Werkzeug
verlauf(1, "„Ihr wisst wieder, wie Sparta aufgebaut war. Aber woher wissen wir das eigentlich – und stimmt es? Jetzt bekommt ihr ein Werkzeug, mit dem ihr Quellen prüft. Damit arbeitet ihr gleich in Gruppen; am Ende schreibt jeder ein eigenes Urteil.“", 2);
// 6 Daumenabfrage
{ const s = slide(); title(s, "Eure Vermutung", 2); tag(s, "Daumen");
  txt(s, "Wer zeichnet das positivste Bild von Sparta?", { x: 0.45, y: 1.3, w: 9.1, h: 0.9, bold: true, valign: "middle" });
  ["ein Athener", "ein Philosoph", "ein Grieche 500 Jahre später"].forEach((t, i) => panel(s, t, 0.45 + i * 3.08, 2.6, 2.9, 1.5, { align: "center", bold: true, line: C.gold }));
  txt(s, "Die Auflösung kommt am Ende der Stunde.", { x: 0.45, y: 4.45, w: 9.1, h: 0.6, color: C.muted, italic: true });
  num(s); s.addNotes("10–11 Min. Daumen hoch bei jeder Option, Ergebnis an der Tafel notieren (Strichliste). Nicht auflösen."); }
// 7 TATTEA als Werkzeug
{ const s = slide(); title(s, "TATTEA ist das Werkzeug", 2); tag(s, "Werkzeug");
  [["Autor", "→ Haltung?"], ["Entstehungszeit", "→ Abstand?"], ["Textsorte, Adressat", "→ Absicht?"], ["Tatsache oder Wertung?", "→ Was fehlt?"]].forEach(([a, b], i) => {
    const y = 1.3 + i * 0.98;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.85, rectRadius: 0.06, fill: { color: i === 3 ? C.dark : C.sand }, line: { color: i === 3 ? C.dark : C.sand } });
    txt(s, a, { x: 0.65, y, w: 4.9, h: 0.85, bold: true, valign: "middle", color: i === 3 ? C.gold : C.terra });
    txt(s, b, { x: 5.55, y, w: 3.9, h: 0.85, valign: "middle", bold: true, color: i === 3 ? C.white : C.dark }); });
  num(s); s.addNotes("11–13 Min. „TATTEA kennt ihr aus der Einleitung. Heute seht ihr: Es ist auch das Werkzeug für das Sachurteil, Schritt 4a – wie weit kann ich dem Verfasser trauen?“\nAutor → Bewunderer, Gegner oder Prüfer? · Entstehungszeit → Augenzeuge oder aus zweiter Hand? · Textsorte/Adressat → loben, abwerten oder erklären?\nTatsache = überprüfbare Angabe (Zahl, Ereignis, Einrichtung); Wertung = Lob, Kritik, Meinung. Glaubwürdig ist nicht die ganze Quelle, sondern einzelne Aussagen. Und: Was lässt der Verfasser weg?\nMerksatz: „TATTEA ist nicht nur die Einleitung – es ist das Werkzeug für das Sachurteil.“"); }
// 8–9 Modell: Stellen (laut gedacht, Stichworte in den Notizen)
const denken = D.modell.denken.map(([a, b]) => a + ": " + b).join("\n");
[["stelle1", "Stelle 1"], ["stelle2", "Stelle 2"]].forEach(([key, lab], n) => {
  const [z, t] = D.modell[key];
  const s = slide(); title(s, "So geht's – ein Beispiel", 2); tag(s, lab + " · " + z, C.sand, C.dark);
  txt(s, "Pseudo-Xenophon (aus der Probeklausur)", { x: 0.45, y: 1.25, w: 9.1, h: 0.55, color: C.muted, bold: true });
  panel(s, t, 0.45, 1.9, 9.1, 3.4, { fill: C.sand, line: C.sand, italic: true });
  num(s); s.addNotes(n ? "Stelle 2: „Hier wertet er – Wellenlinie! Das passt zu seiner Absicht, also glaube ich es ihm nicht.“" :
    "13–15 Min. Laut denken – die Klasse hört zu. Erst TATTEA auf den Verfasser anwenden, dann die Stelle prüfen:\n" + denken + "\nStelle 1: „Hier gibt ein Gegner der Demokratie etwas zu, das gegen seine eigene Absicht spricht – das macht es glaubwürdig.“"); });
// 10–11 Musterurteil
{ const s = slide(); title(s, "So sieht das Sachurteil aus", 2); loesung(s);
  txt(s, D.modell.urteil.slice(0, 2).join(" "), { x: 0.45, y: 1.3, w: 9.1, h: 4.0 });
  num(s); s.addNotes("15–17 Min. Musterurteil vorlesen. „Genau so – in zwei bis drei ganzen Sätzen – schreibt ihr Aufgabe c auf eurer Expertenkarte.“"); }
{ const s = slide(); title(s, "So sieht das Sachurteil aus", 2); loesung(s);
  txt(s, D.modell.urteil[2], { x: 0.45, y: 1.3, w: 9.1, h: 2.5 });
  panel(s, D.modell.warnung, 0.45, 4.0, 9.1, 1.25, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("Warnung vor dem Fehler: „Parteiisch heißt nicht wertlos.“"); }
// 12 Prüffragen
{ const s = slide(); title(s, "Kurz geprüft", 2); tag(s, "Stichprobe");
  steps(s, D.pruef.map(x => x[0]), 1.5, 1.5, 1.2);
  num(s); s.addNotes("17–18 Min. Je Frage zwei Schüler unterschiedlichen Niveaus, neutral reagieren.\n" + D.pruef.map((x, i) => (i + 1) + ") " + x[1]).join("\n")); }
// 13 Gruppenpuzzle
{ const s = slide(); title(s, "Gruppenpuzzle – so geht's", 2); tag(s, "Ablauf");
  panel(s, "Expertengruppen A B C D: jede Gruppe prüft eine Quelle", 0.45, 1.3, 9.1, 1.05, { fill: C.sand, line: C.sand, bold: true });
  txt(s, "↓  In der Expertengruppe durchzählen: 1 – 2 – 3", { x: 0.45, y: 2.5, w: 9.1, h: 0.75, valign: "middle", color: C.terra, bold: true });
  panel(s, "Stammgruppen 1 2 3: aus jeder Quelle ein Experte", 0.45, 3.35, 9.1, 1.05, { fill: C.dark, line: C.dark, color: C.white, bold: true });
  txt(s, "Erst alle vier Quellen zusammen ergeben das Urteil.", { x: 0.45, y: 4.6, w: 9.1, h: 0.65, italic: true, color: C.muted });
  num(s); s.addNotes("18–19 Min. Einteilung (Handreichung): A Xenophon 3 · B Plutarch 4 · C Perikles 3 · D Aristoteles 4. In B und D zählen die vierten Personen 1 bzw. 2 → Stammgruppe 1: A B B C D · 2: A B C D D · 3: A B C D.\nB und D sind die schwierigsten Texte – deshalb vier Personen."); }

// 14 Verlauf → Experten
verlauf(2, "„Ihr habt gesehen, wie man mit TATTEA eine Quelle prüft. Jetzt prüft jede Gruppe selbst eine Quelle über Sparta oder Athen. Am Ende habt ihr eine Expertenkarte mit einem Urteil in ganzen Sätzen – damit stellt ihr eure Quelle in der Stammgruppe vor.“", 3);
// 15 Auftrag Expertenphase
{ const s = slide(); title(s, "Expertenphase", 3); tag(s, "Gruppe · 22 Min.");
  steps(s, ["Lies die Quelle allein und markiere (7 Min.).", "Füllt zu viert die Expertenkarte aus (11 Min.).", "Expertencheck: Ich frage eine Person (4 Min.)."], 1.3, 0.72, 0.6);
  txt(s, [{ text: "unterstreichen", options: { underline: { style: "sng" } } }, { text: " = Aussage   ·   " }, { text: "Wellenlinie", options: { underline: { style: "wavy" } } }, { text: " = Wertung" }],
    { x: 0.45, y: 3.55, w: 9.1, h: 0.5, color: C.muted, bold: true });
  verstehen(s);
  num(s); s.addNotes("19–41 Min. Quellenblätter A–D und Expertenkarten austeilen. Erst Aufgabenverständnis sichern: Eine Person sagt, was sie als Erstes tut (allein lesen und markieren) und was am Ende vorliegt (Expertenkarte: a und b in Stichworten, c in ganzen Sätzen).\nDann die drei Operatoren auf den nächsten Folien kurz erklären und starten.\nUmhergehen mit dem Hilfeblatt (Stolpersteine, gestufte Hilfen). Nach 18 Min. Expertencheck: „" + D.check + "“"); }
// 16–18 Operatoren
D.aufgaben.forEach(([op, erkl, f], i) => {
  const s = slide(); title(s, "Aufgabe " + String.fromCharCode(97 + i) + ") – " + op, 3); tag(s, "Operator", C.sand, C.dark);
  panel(s, op + " = " + erkl, 0.45, 1.3, 9.1, 1.25, { fill: C.sand, line: C.sand });
  const t = i === 0 ? "Beschreibe, welches Bild der Verfasser von Sparta zeichnet (C: von Athen und Sparta)." : f("A");
  txt(s, t, { x: 0.45, y: 2.75, w: 9.1, h: 2.6, bold: true, valign: "middle" });
  num(s); s.addNotes(["„Beschreiben: Was steht im Text? Noch keine Meinung – mit Zeilen, in Stichworten.“ Warnung: nicht nacherzählen, sondern das Bild ordnen (Gesellschaft, Erziehung, Krieg …).",
    "„Erläutern: Warum schreibt er so? Die Antwort steckt in der Einleitung – Autor, Zeit, Textsorte. Stichworte.“ Warnung: nicht nur Lebensdaten abschreiben, sondern mit dem Bild verbinden (‚weil er … ist, …‘).",
    "„Beurteilen: Ihr entscheidet – mit Grund, in ganzen Sätzen. Wie beim Beispiel: Tatsache prüfen, Wertung erklären, Lücken benennen.“ Warnung: nicht ‚glaubwürdig/nicht glaubwürdig‘ für die ganze Quelle, sondern Aussagen trennen."][i]); });

// 19 Verlauf → Stammgruppe
verlauf(3, "„Jeder von euch ist jetzt Experte für eine Quelle. Aber erst alle vier zusammen zeigen, was über Sparta wirklich gesichert ist – denn gesichert ist nur, was mehrere Quellen unabhängig voneinander berichten. Am Ende steht euer gemeinsames Urteil im Heft.“", 3);
// 20 Auftrag Stammgruppe
{ const s = slide(); title(s, "Stammgruppe", 3); tag(s, "Gruppe · 22 Min.");
  steps(s, ["Setzt euch in eure Stammgruppe 1, 2 oder 3.", "Stellt nacheinander eure Quelle vor (je 2 Min.).", "Füllt dabei alle die Tabelle aus.", "Beurteilt gemeinsam die Aussage (nächste Folie)."], 1.3, 0.72, 0.6);
  verstehen(s, 4.3);
  num(s); s.addNotes("41–50 Min. Tabelle_Stammgruppe austeilen. Aufgabenverständnis: „Was macht ihr als Erstes? (Reihenfolge A–B–C–D, vorstellen) – Was habt ihr am Ende? (vollständige Tabelle und ein Urteil in ganzen Sätzen im Heft)“.\nVorstellen streng 2 Min. je Quelle (Bild + Urteil); Doppelexperten (B bzw. D) teilen sich die Zeit. Die Zuhörer fragen je Quelle einmal nach: „Tatsache oder Wertung?“"); }
// 21 Gemeinsames Urteil
{ const s = slide(); title(s, "Euer Urteil", 3); tag(s, "Gruppe · 12 Min.");
  panel(s, "beurteilen = Position beziehen und mit Belegen aus den Quellen begründen", 0.45, 1.3, 9.1, 1.1, { fill: C.sand, line: C.sand });
  txt(s, "Beurteilt die Aussage: „" + D.urteil + "“", { x: 0.45, y: 2.55, w: 9.1, h: 1.6, bold: true, valign: "middle" });
  panel(s, "Besprecht es gemeinsam – jeder schreibt das Urteil in ganzen Sätzen ins Heft.", 0.45, 4.25, 9.1, 1.05, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("50–62 Min. Pflicht, nicht kürzen. Umhergehen; Impuls bei Bedarf: „Woher hat Plutarch die Krypteia?“ (Z. „wie Aristoteles berichtet“) – „Gibt es eine Quelle von einem Spartaner?“\nErwartung: teilweise richtig – gesichert ist, was unabhängige Quellen mit unterschiedlicher Haltung als Tatsache berichten (Argumente: Handreichung)."); }

// 22 Verlauf → Urteil
verlauf(4, "„Jede Stammgruppe hat das ganze Puzzle und ein Urteil. Jetzt setzen wir es an der Tafel zusammen, prüfen eure Urteile und lösen eure Vermutung vom Anfang auf. Am Ende schreibt jeder allein – das ist unser Zielcheck.“", 4);
// 23–24 Puzzle an der Tafel
const kurz = {
  A: ["Xenophon: Athener, Bewunderer, Augenzeuge, Lobschrift", "✓ Erziehung (auch B, C)   ✗ Lob   – Heloten fehlen"],
  B: ["Plutarch: 500 Jahre später, zweite Hand, Biografie", "Krypteia nur nach Aristoteles   ✗ Lykurg entlastet"],
  C: ["Perikles-Rede: Athener im Krieg, Lobrede", "✓ harte Erziehung Spartas   ✗ Selbstlob   – Ausgeschlossene fehlen"],
  D: ["Aristoteles: Philosoph, Rückblick, Analyse", "✓ Zahlen und Gründe   – aber Kritiker aus der Rückschau"],
};
[["A", "B"], ["C", "D"]].forEach(pair => {
  const s = slide(); title(s, "Das Puzzle", 4); loesung(s);
  pair.forEach((k, i) => { const y = 1.3 + i * 2.05;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 1.9, rectRadius: 0.06, fill: { color: C.white }, line: { color: C.terra, width: 2 } });
    txt(s, k, { x: 0.6, y, w: 0.6, h: 1.9, bold: true, color: C.terra, fontFace: H, fontSize: 40, valign: "middle" });
    txt(s, kurz[k][0], { x: 1.25, y: y + 0.12, w: 8.15, h: 0.95, bold: true, valign: "middle" });
    txt(s, kurz[k][1], { x: 1.25, y: y + 0.98, w: 8.15, h: 0.85, valign: "middle", color: C.muted }); });
  num(s); s.addNotes("63–68 Min. Jede Stammgruppe nennt vom Platz aus eine Zeile (Gruppe 1: A und B). Die Lehrkraft trägt ins Tafelbild ein (Tafelskizze in der Handreichung), alle prüfen und ergänzen ihre Tabelle. Danach diese Folie zum Abgleich."); });
// 25–26 Gruppenurteil – Muster
{ const s = slide(); title(s, "Euer Urteil – Muster", 4); loesung(s);
  txt(s, D.urteilMuster.slice(0, 2).join(" "), { x: 0.45, y: 1.3, w: 9.1, h: 4.0 });
  num(s); s.addNotes("68–71 Min. Erst eine Stammgruppe ihr Urteil vorlesen lassen, dann Muster zeigen. Prüfen: Position? Beleg aus den Quellen? Unabhängigkeit bedacht?"); }
{ const s = slide(); title(s, "Euer Urteil – Muster", 4); loesung(s);
  txt(s, D.urteilMuster[2], { x: 0.45, y: 1.3, w: 9.1, h: 4.0 });
  num(s); }
// 27 Aha
{ const s = slide(); title(s, "Auflösung", 4); tag(s, "Aha");
  D.aha.forEach((t, i) => panel(s, t, 0.45, 1.3 + i * 1.36, 9.1, 1.26, { fill: i ? C.white : C.dark, line: i ? C.terra : C.dark, color: i ? C.dark : C.gold, bold: !i }));
  num(s); s.addNotes("71–75 Min. Zurück zur Strichliste der Daumenabfrage. „Ausgerechnet der Athener lobt Sparta am meisten – weil er Nutznießer Spartas war. Und: Kein Spartaner schreibt. Die Forschung spricht deshalb vom ‚spartanischen Trugbild‘.“\n„Unser Sparta-Text aus der letzten Stunde ist kein zusätzlicher Beweis: Er beruht selbst auf diesen Quellen. Die Forschung macht genau das, was ihr gemacht habt – unabhängige Quellen abgleichen, dazu Archäologie.“"); }
// 28 Abschlussaufgabe
{ const s = slide(); title(s, "Dein Rat", 4); tag(s, "allein · 7 Min.");
  txt(s, D.abschluss, { x: 0.45, y: 1.3, w: 9.1, h: 2.6, bold: true, valign: "middle" });
  panel(s, "„Ich rate dir, …, weil …“ – im Heft, in ganzen Sätzen.", 0.45, 4.1, 9.1, 1.1, { fill: C.sand, line: C.sand });
  num(s); s.addNotes("75–82 Min. Zielcheck. Prüfkriterien: Position (Rat) – Sachargument (Abstand, Absicht, Tatsache/Wertung, unabhängige Quellen) – „weil“. Danach zwei Schüler vorlesen lassen (82–86), kurz würdigen.\nMögliche Argumente: siehe Handreichung."); }
// 29 Ziel erreicht
{ const s = slide(); title(s, "Ziel erreicht?", 4); tag(s, "Rückblick");
  txt(s, D.ziel, { x: 0.45, y: 1.3, w: 9.1, h: 1.1, bold: true, color: C.terra, valign: "middle" });
  panel(s, "Für eure Präsentationen: Jede Quelle mit TATTEA prüfen – und mit einer zweiten, unabhängigen Quelle vergleichen.", 0.45, 2.8, 9.1, 1.6, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("86–88 Min. Rückbezug auf das Ziel. Ausblick: Präsentationen zum Peloponnesischen Krieg – die Hauptquelle ist Thukydides, ein Athener. 2 Min. Puffer."); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
