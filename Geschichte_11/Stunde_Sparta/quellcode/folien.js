// Folien „Sparta – ein Staat von Kriegern?“ (Einzelstunde, Fassung 7.12.: Oberstufen-Anspruch – drei Operator-Aufgaben, Verlaufsfolie bei jedem Wechsel, Aufgabenverständnis sichern). AVIVA, alle Texte für die Klasse ≥ 27 pt, Foliennummern automatisch.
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

// Verlaufsfolie: aktueller Schritt markiert, erledigte abgehakt; Gelenksatz in den Notizen
function verlauf(k, gelenk, phase) {
  const s = slide(); title(s, "Wo stehen wir?", phase); tag(s, "Verlauf");
  D.verlauf.forEach((t, i) => { const y = 1.35 + i * 0.95, aktiv = i === k, fertig = i < k;
    s.addText(fertig ? "✓" : String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.08, w: 0.6, h: 0.6, fill: { color: aktiv ? C.terra : fertig ? C.sand : C.white }, line: { color: aktiv ? C.terra : C.soft, width: 2 }, color: aktiv ? C.white : C.muted, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.25, y, w: 8.3, h: 0.76, valign: "middle", bold: aktiv, color: aktiv ? C.terra : fertig ? C.soft : C.dark }); });
  num(s); s.addNotes("Gelenksatz: " + gelenk); }
// Aufgabenfolie: Auftrag oben, Aufgabenverständnis unten
function aufgabe(i, phase) {
  const [a, , , , , , zeit, afb] = D.fragen[i];
  const s = slide(); title(s, "Aufgabe " + (i + 1), phase); tag(s, "allein · " + zeit);
  panel(s, a, 0.45, 1.35, 9.1, 1.4, { line: C.terra, bold: true });
  txt(s, "Im Heft, in ganzen Sätzen, mit Zeilenangaben.", { x: 0.45, y: 2.95, w: 9.1, h: 0.6, color: C.muted });
  panel(s, "Vor dem Start: Was macht ihr als Erstes? Was steht am Ende im Heft?", 0.45, 3.85, 9.1, 1.2, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  return s; }
function muster(i, teil, von, bis) {
  const s = slide(); title(s, "Aufgabe " + (i + 1) + " – Muster" + (teil ? " (" + teil + ")" : ""), i === 2 ? 4 : 3); loesung(s);
  const saetze = D.muster[i].match(/[^.!?]+[.!?]+(\s|$)/g).map(x => x.trim());
  txt(s, saetze.slice(von, bis).join(" "), { x: 0.45, y: 1.35, w: 9.1, h: 3.95, lineSpacingMultiple: 1.05 });
  return s; }

// 1 Titel
{ const s = slide(C.dark);
  txt(s, "GESCHICHTE · KLASSE 11", { x: 0.7, y: 1.0, w: 8.6, h: 0.5, bold: true, color: C.gold, charSpacing: 2 });
  txt(s, D.titel, { x: 0.7, y: 1.55, w: 8.6, h: 1.5, fontSize: 40, bold: true, fontFace: H, color: C.white });
  txt(s, "Gesellschaft · Staat · Gleichheit?", { x: 0.7, y: 3.3, w: 8.6, h: 0.6, color: "E8DFD0" });
  s.addNotes("Schwerpunkt: " + D.schwerpunkt + ".\nMaterial: Text_und_Aufgaben_Sparta (A4 doppelseitig: vorne Darstellung, 45 Zeilen; hinten drei Aufgaben mit Operatoren). Ergebnisse im Heft.\nZeit: 0–5 Einstieg und Verortung · 5–20 Aufgabe 1 (mit Lesen) + Besprechung · 20–32 Aufgabe 2 + Besprechung · 32–45 Aufgabe 3 + Besprechung, Ziel."); }

// 2 Ziel und Verlauf
{ const s = slide(); title(s, "Ziel und Verlauf", 0); tag(s, "Ankommen");
  txt(s, D.ziel, { x: 0.45, y: 1.25, w: 9.1, h: 1.35, bold: true, color: C.terra, valign: "middle" });
  steps(s, D.verlauf, 2.8, 0.62);
  num(s); s.addNotes("0–1 Min. Ziel vorlesen. „Heute arbeitet ihr schriftlich – drei Aufgaben, vom Beschreiben übers Erläutern zum Beurteilen. Genau diese Operatoren kommen in Klausuren.“"); }

// 3 Vorwissen
{ const s = slide(); title(s, "„Das ist aber spartanisch!“", 1); tag(s, "Stichprobe");
  txt(s, "Was meint man heute damit – und was wisst ihr schon über Sparta?", { x: 0.45, y: 1.5, w: 9.1, h: 1.2, bold: true });
  panel(s, "Heute: Woher kommt dieses Bild – und stimmt es?", 0.45, 3.6, 9.1, 1.0, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("1–2 Min. Zwei, drei Schüler, kurz. Erwartbar: einfach, hart, ohne Komfort; Krieger, „300“."); }

// 4 Karte
{ const s = slide(); title(s, "Wo liegt Sparta?", 2); tag(s, "Karte");
  s.addImage({ path: __dirname + "/../Karte_Sparta.png", x: 0.45, y: 1.2, w: 6.9, h: 4.31 });
  txt(s, "Athen: am Meer", { x: 7.5, y: 1.6, w: 2.1, h: 1.2, bold: true, color: C.dark, valign: "middle" });
  txt(s, "Sparta: im Binnenland", { x: 7.5, y: 3.0, w: 2.1, h: 1.2, bold: true, color: C.terra, valign: "middle" });
  num(s); s.addNotes("2–4 Min. Peloponnes – Lakonien mit Sparta – das eroberte Messenien – Athen in Attika, ca. 150 km.\nPrüffrage: „Wer von beiden wird eher eine Seemacht – und warum?“ (Athen: am Meer; Sparta: Landmacht)"); }

// 5 Verlauf → Aufgabe 1
verlauf(1, "„Ihr wisst jetzt, wo Sparta liegt. Jetzt lest ihr die Darstellung und beschreibt, wie die Gesellschaft aufgebaut war – das ist die Grundlage für alles Weitere.“", 3);
// 6 Aufgabe 1
{ const s = aufgabe(0, 3); s.addNotes("4–15 Min. Erst Aufgabenverständnis sichern: Ein Schüler sagt in eigenen Worten, was er als Erstes tut (Text lesen, Gruppen markieren) und was am Ende im Heft steht (zusammenhängende Beschreibung der drei Gruppen). Dann Start.\nWarnung vor dem Fehler: Beschreiben heißt nicht aufzählen – zusammenhängend und geordnet (von oben nach unten).\nUmhergehen, Hilfeblatt nutzen."); }
// 7 Lösung 1
{ const s = slide(); title(s, "Aufgabe 1 – Lösung", 3); loesung(s);
  [["Spartiaten", "ca. 8000 Vollbürger · Landlos · allein politische Rechte"], ["Periöken", "frei · Handel, Handwerk, Kriegsdienst · keine politischen Rechte"], ["Heloten", "Staatseigentum · bebauen das Land · halbe Ernte · rechtlos · ca. 7 : 1"]].forEach(([k, t], i) => {
    const y = 1.35 + i * 1.3;
    txt(s, k, { x: 0.45, y, w: 2.5, h: 1.1, bold: true, color: C.terra, fontFace: H, valign: "middle" });
    panel(s, t, 3.0, y, 6.55, 1.1, { line: C.terra }); });
  num(s); s.addNotes("15–19 Min. Erst im Gespräch: zwei Schüler lesen ihre Beschreibung vor, die anderen ergänzen; dann diese Folie.\nMuster (ausformuliert): " + D.muster[0]); }

// 8 Verlauf → Aufgabe 2
verlauf(2, "„Ihr habt beschrieben, wie die Gesellschaft aufgebaut war. Jetzt erklärt ihr den Zusammenhang: Warum musste Sparta ein Kriegerstaat werden?“", 3);
// 9 Aufgabe 2
{ const s = aufgabe(1, 3); s.addNotes("20–28 Min. Aufgabenverständnis sichern (Was als Erstes? Was am Ende im Heft? – ein Absatz mit Begründung und Zeilenbelegen).\nWarnung vor dem Fehler: Erläutern heißt begründen – mit „weil“, „deshalb“, „dadurch“ – nicht nur Fakten nennen.\nImpuls: " + D.fragen[1][4]); }
// 10–11 Muster 2
{ const s = muster(1, "1", 0, 2); s.addNotes("28–32 Min. Zwei Erläuterungen vorlesen lassen, die anderen prüfen: Steht ein Grund mit ‚weil‘? Steht ein Beleg? Dann Muster."); }
{ const s = muster(1, "2", 2, 4); s.addNotes("Fundstellen: " + D.fragen[1][1]); }

// 12 Verlauf → Aufgabe 3
verlauf(3, "„Die Spartiaten nannten sich ‚die Gleichen‘. Jetzt prüft ihr, ob das stimmt – ihr beurteilt.“", 4);
// 13 Aufgabe 3
{ const s = aufgabe(2, 4); s.addNotes("32–39 Min. Nie streichen – das ist die Prüfaufgabe des Ziels. Aufgabenverständnis sichern (Sachurteil: Position, Argumente dafür und dagegen mit Beleg, Fazit).\nWarnung vor dem Fehler: nicht nur „ja“ oder „nein“ – für wen galt die Gleichheit?\nImpuls: " + D.fragen[2][4]); }
// 14–15 Muster 3
{ const s = muster(2, "1", 0, 3); s.addNotes("39–43 Min. Zwei Urteile vorlesen (ein sicherer, ein unsicherer Schüler), die anderen prüfen: Position? Für wen gilt die Gleichheit? Beleg? Dann Muster. Andere Urteile („eher ja“) sind richtig, wenn sie die Ungleichheit von Periöken und Heloten abwägen."); }
{ const s = muster(2, "2", 3, 5); }

// 16 Ziel + Ausblick
{ const s = slide(); title(s, "Ziel erreicht?", 4); tag(s, "Rückblick");
  steps(s, ["Sparta verortet", "Gesellschaft beschrieben", "Kriegerstaat erläutert", "Gleichheit beurteilt"], 1.4, 0.7);
  panel(s, D.abschluss, 0.45, 4.35, 9.1, 0.95, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes("43–45 Min. Ausblick: Fast alles über Sparta stammt von Athenern und Plutarch (Z. " + D.zeileVon("alles, was wir über Sparta") + "f.) – in der Doppelstunde vergleichen wir Athen und Sparta und prüfen die Quellen."); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
