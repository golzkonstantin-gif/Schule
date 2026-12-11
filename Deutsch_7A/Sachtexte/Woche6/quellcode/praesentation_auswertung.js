// Fr 11.12.: Auswertung der Vertretungsstunde „Eine Grafik auswerten“ (LB S. 188) · AVIVA · Einzelstunde
// Lösungen werden schrittweise aufgedeckt (Aufbau-Folien), alle verbessern mit Grün. Lösungen zusätzlich in den Notizen.
const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Eine Grafik auswerten – Auswertung";
const NAVY = "1E2761", NAVY2 = "24306E", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", ICE = "CADCFC", WHITE = "FFFFFF";
const RED = "D9534F", GREEN = "2E9E6B", YEL = "E8A33D", BLUE = "3F7CC4", VIO = "7A5BA6";
const HEAD = "Cambria", BODY = "Calibri";
const FOOT = "Freitag, 11.12. · Deutsch 7A · Eine Grafik auswerten";
let pageNo = 1;
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: 16, color: NAVY, margin: 0, valign: "top" }, o));
function base(kicker, title, notes) {
  const s = pres.addSlide();
  pageNo++;
  s.background = { color: WHITE };
  txt(s, kicker.toUpperCase(), { x: 0.6, y: 0.4, w: 9, h: 0.3, fontSize: 12, color: MUTED, charSpacing: 2 });
  txt(s, title, { x: 0.6, y: 0.72, w: 12.1, h: 0.7, fontFace: HEAD, fontSize: 30, bold: true });
  txt(s, FOOT, { x: 0.6, y: 7.0, w: 7, h: 0.25, fontSize: 10, color: MUTED });
  txt(s, String(pageNo), { x: 12.2, y: 7.0, w: 0.5, h: 0.25, fontSize: 10, color: MUTED, align: "right" });
  if (notes) s.addNotes(notes);
  return s;
}
const box = (s, x, y, w, h, fill, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.r ?? 0.08 });
function darkBg(s) {
  s.background = { color: NAVY };
  s.addShape(pres.shapes.OVAL, { x: 10.6, y: -1.6, w: 4.6, h: 4.6, fill: { color: NAVY2 }, line: { type: "none" } });
  s.addShape(pres.shapes.OVAL, { x: -1.5, y: 4.6, w: 4.0, h: 4.0, fill: { color: NAVY2 }, line: { type: "none" } });
}
function num(s, n, x, y, col = NAVY, d = 0.5) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: col }, line: { type: "none" } });
  txt(s, String(n), { x, y, w: d, h: d, fontSize: d * 32, bold: true, color: WHITE, align: "center", valign: "middle" });
}
function footBar(s, meta) {
  box(s, 0.6, 6.25, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Zeit: ", options: { bold: true } }, { text: meta + "      " }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: MUTED } }], { x: 0.85, y: 6.33, w: 11.7, h: 0.4, fontSize: 16 });
}
function uebung(kicker, title, steps, meta, notes, y0 = 1.75, dy = 0.8) {
  const s = base(kicker, title, notes);
  steps.forEach((st, i) => { const y = y0 + i * dy; num(s, i + 1, 0.6, y); txt(s, st, { x: 1.3, y: y + 0.04, w: 11.3, h: dy - 0.05, fontSize: 21, bold: true }); });
  footBar(s, meta);
  return s;
}
const ZIEL = "Ich kann ein Balkendiagramm in ganzen Sätzen zusammenfassen und meine Zusammenfassung mit vier Kriterien prüfen und verbessern.";
const WERTE = [["Englisch", 1270], ["Mandarin-Chinesisch", 1120], ["Hindi", 640], ["Spanisch", 540], ["Französisch", 280], ["Hocharabisch", 275], ["Bengalisch", 265], ["Russisch", 260], ["Portugiesisch", 250], ["Indonesisch", 200]];

// 1 Titel
{
  const s = pres.addSlide();
  darkBg(s);
  txt(s, "DEUTSCH 7A · SACHTEXTE VERSTEHEN", { x: 0.9, y: 2.0, w: 11, h: 0.4, fontSize: 14, color: ICE, charSpacing: 2 });
  txt(s, "Was verrät das Diagramm?", { x: 0.9, y: 2.5, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE });
  txt(s, "Eine Grafik auswerten – wir prüfen eure Ergebnisse (LB S. 188)", { x: 0.9, y: 3.6, w: 11.5, h: 0.5, fontSize: 22, italic: true, color: ICE });
}
// 2 Ziel und Ablauf
{
  const s = base("Ankommen", "Ziel und Ablauf", "Ansage: „Stifte liegen. Ihr hört nur zu. In der Vertretungsstunde habt ihr das Diagramm zu den meistgesprochenen Sprachen ausgewertet. Heute prüfen wir eure Ergebnisse. Am Ende wisst ihr genau, was in eine gute Zusammenfassung gehört – und habt eure eigene verbessert. Legt das Heft mit den Aufgaben von gestern und einen grünen Stift bereit.“\nZiel und Ablauf auf die Seitentafel.");
  box(s, 0.6, 1.55, 12.1, 1.15, WHITE, { line: RED, lw: 2.5 });
  txt(s, [{ text: "Ziel:  ", options: { bold: true, color: RED } }, { text: ZIEL, options: { italic: true } }], { x: 0.9, y: 1.65, w: 11.6, h: 0.95, fontSize: 19, valign: "middle" });
  ["Wiederholung: Wie wertet man eine Grafik aus?", "Aufgabe 1 vergleichen: Was zeigt das Diagramm?", "Aufgabe 2: Was gehört in eine gute Zusammenfassung?", "Stolperstellen finden · eigene Zusammenfassung prüfen (zu zweit)", "Aufgabe 3 vergleichen: Grafik und Text verbinden", "Zielcheck"].forEach((a, i) => {
    const y = 2.95 + i * 0.52;
    num(s, i + 1, 0.6, y, NAVY, 0.42);
    txt(s, a, { x: 1.2, y: y + 0.03, w: 11.3, h: 0.42, fontSize: 19, bold: true });
  });
}
// 3–4 Vorwissen: Methode in drei Schritten (Frage, dann Lösung)
const METH = [["genau betrachten", "Überschrift, Achsen, Quelle: Worum geht es? Woher stammen die Zahlen?"], ["Zahlen untersuchen", "höchste und niedrigste Werte, Auffälligkeiten, Unterschiede"], ["in ganzen Sätzen zusammenfassen", "Thema und Quelle → wichtigste Werte mit Zahl → Fazit mit Begründung"]];
for (const reveal of [false, true]) {
  const s = base("Vorwissen aktivieren · Wiederholung", "Wie wertet man eine Grafik aus?", reveal ? "Lösung aufdecken. Ansage: „Vergleicht. Wer etwas vergessen hat, ergänzt mit Grün.“" : "Ansage: „Hefte zu. Nennt die drei Schritte aus dem Methodenkasten – erst eurem Nachbarn, dann melden.“ (1 Min. zu zweit, dann 2–3 Meldungen.)\nLösung: 1. genau betrachten 2. Zahlen untersuchen 3. in ganzen Sätzen zusammenfassen.");
  txt(s, "Der Methodenkasten auf S. 188 nennt drei Schritte. Welche?", { x: 0.6, y: 1.6, w: 12.1, h: 0.5, fontSize: 20, italic: true, color: MUTED });
  METH.forEach(([a, b], i) => {
    const y = 2.35 + i * 1.2;
    box(s, 0.6, y, 12.1, 1.0, LIGHT);
    num(s, i + 1, 0.85, y + 0.25);
    txt(s, reveal ? a : "?", { x: 1.6, y: y + 0.12, w: 10.8, h: 0.45, fontSize: 24, bold: true, color: reveal ? NAVY : MUTED });
    if (reveal) txt(s, b, { x: 1.6, y: y + 0.58, w: 10.8, h: 0.35, fontSize: 16, color: MUTED });
  });
}
// 5 Das Diagramm (zum Nachschauen, Werte abgelesen)
{
  const s = base("Informieren · Das Diagramm", "Die meistgesprochenen Sprachen weltweit", "Das Diagramm zur Orientierung (Werte aus dem LB abgelesen, ca.). Kurz zeigen: Überschrift, x-Achse = Anzahl in Millionen, y-Achse = Sprachen, Quelle. Wichtig: gezählt werden Mutter- UND Zweitsprache.");
  s.addChart(pres.charts.BAR, [{ name: "Sprecherinnen und Sprecher (in Mio., ca.)", labels: WERTE.map((w) => w[0]), values: WERTE.map((w) => w[1]) }], {
    x: 0.6, y: 1.5, w: 8.2, h: 5.2, barDir: "bar", catAxisOrientation: "maxMin", chartColors: [BLUE], barGapWidthPct: 45,
    catAxisLabelFontSize: 14, catAxisLabelColor: NAVY, valAxisLabelFontSize: 11, valAxisLabelColor: MUTED, valAxisMaxVal: 1400,
    showValue: true, dataLabelFontSize: 12, dataLabelColor: NAVY, dataLabelPosition: "outEnd", valGridLine: { color: "E3E8F2", size: 0.5 }, showLegend: false,
  });
  box(s, 9.1, 1.6, 3.6, 4.9, LIGHT);
  txt(s, [
    { text: "Überschrift", options: { bold: true, breakLine: true } }, { text: "Die meistgesprochenen Sprachen weltweit", options: { breakLine: true } }, { text: " ", options: { breakLine: true, fontSize: 8 } },
    { text: "Zahlen", options: { bold: true, breakLine: true } }, { text: "Sprecherinnen und Sprecher in Millionen – Muttersprache und Zweitsprache zusammen", options: { breakLine: true } }, { text: " ", options: { breakLine: true, fontSize: 8 } },
    { text: "Quelle", options: { bold: true, breakLine: true } }, { text: "Datenbank „Ethnologue“ des Instituts „SIL International“, 2020" },
  ], { x: 9.3, y: 1.8, w: 3.2, h: 4.5, fontSize: 15 });
  txt(s, "Werte aus dem Lehrbuch abgelesen, ca.", { x: 0.6, y: 6.7, w: 8, h: 0.25, fontSize: 10, italic: true, color: MUTED });
}
// 6–10 Aufgabe 1: Fragen, Antworten nacheinander aufdecken
const A1 = [["Worüber informiert das Diagramm?", "Das Diagramm informiert über die zehn meistgesprochenen Sprachen der Welt."], ["Welche Zahlenangaben sind dargestellt?", "Es zeigt, wie viele Menschen die Sprachen sprechen (in Millionen) – als Muttersprache und als Zweitsprache."], ["Woher stammen die Zahlen?", "Die Zahlen stammen aus der Datenbank „Ethnologue“ des Instituts „SIL International“ aus dem Jahr 2020."], ["Welche drei Werte sind am höchsten?", "Am höchsten sind Englisch (ca. 1270 Mio.), Mandarin-Chinesisch (ca. 1120 Mio.) und Hindi (ca. 640 Mio.)."]];
for (let k = 0; k <= A1.length; k++) {
  const s = base("Verarbeiten · Aufgabe 1 vergleichen", "Aufgabe 1: Was zeigt das Diagramm?", k === 0
    ? "Ansage: „Schlagt Aufgabe 1 im Heft auf. Ich decke die Antworten nacheinander auf. Ihr vergleicht und verbessert mit Grün. Achtung: Bei euch muss es nicht wörtlich gleich sein – es zählt der Inhalt und der ganze Satz.“\nLösungen: " + A1.map((a) => a[1]).join(" · ")
    : "Aufdecken, kurz Zeit zum Verbessern lassen. " + (k === 2 ? "Häufig vergessen: Zweitsprache zählt mit." : k === 3 ? "Häufig vergessen: Jahr 2020 und Name der Datenbank." : k === 4 ? "Zahlen dürfen ungefähr sein (ca.). Fehlt die Zahl → mit Grün ergänzen." : ""));
  A1.forEach(([q, a], i) => {
    const y = 1.55 + i * 1.12;
    box(s, 0.6, y, 12.1, 1.0, i < k ? WHITE : LIGHT, i < k ? { line: GREEN, lw: 1.5 } : {});
    num(s, i + 1, 0.8, y + 0.25, NAVY, 0.48);
    txt(s, q, { x: 1.5, y: y + 0.08, w: 11.0, h: 0.4, fontSize: 19, bold: true });
    if (i < k) txt(s, a, { x: 1.5, y: y + 0.5, w: 11.0, h: 0.45, fontSize: 17, color: GREEN });
  });
  footBar(s, "5 Minuten · allein · Heft · mit Grün verbessern");
}
// 11 Kriterien einer guten Zusammenfassung
const KRIT = [["Thema und Quelle", "Worum geht es? Woher stammen die Zahlen (Name, Jahr)?", BLUE], ["Die wichtigsten Werte mit Zahl", "die drei höchsten Werte, Sprache + ungefähre Zahl", YEL], ["Fazit mit Begründung", "Was überrascht (nicht)? … Denn …", VIO], ["Ganze Sätze im Präsens · Komma vor „dass“", "stellt … dar · wird gesprochen · …, dass …", RED]];
{
  const s = base("Informieren · Aufgabe 2", "Was gehört in eine gute Zusammenfassung?", "Ansage: „Stifte liegen. Ihr hört nur zu. Das sind die vier Kriterien – dieselben wie im grünen Prüfkasten von gestern. Gleich seht ihr eine Zusammenfassung, an der man alle vier findet.“ (kurz, ca. 2 Min.)");
  KRIT.forEach(([a, b, c], i) => {
    const y = 1.6 + i * 1.12;
    box(s, 0.6, y, 12.1, 0.98, WHITE, { line: c, lw: 2.5 });
    num(s, i + 1, 0.85, y + 0.24, c);
    txt(s, a, { x: 1.6, y: y + 0.1, w: 10.8, h: 0.45, fontSize: 22, bold: true });
    txt(s, b, { x: 1.6, y: y + 0.55, w: 10.8, h: 0.38, fontSize: 16, color: MUTED });
  });
}
// 12 Beispiel-Zusammenfassung mit Farbmarkierung der Kriterien
{
  const s = base("Informieren · Aufgabe 2", "So kann eine Zusammenfassung aussehen", "Gemeinsam lesen (chorisch oder eine Person liest vor). Fragen: „Wo steht die Quelle? Wo steht das Fazit? Woran erkennt ihr die Begründung?“ Die Farben zeigen die vier Kriterien. Nicht abschreiben lassen – es geht um den Aufbau.");
  const C = { T: BLUE, W: YEL, F: VIO, K: RED };
  const parts = [["T", "Die Grafik stellt die zehn meistgesprochenen Sprachen der Welt dar. Sie gibt an, wie viele Menschen diese Sprachen als Mutter- oder Zweitsprache sprechen. Die Zahlen stammen aus der Datenbank „Ethnologue“ aus dem Jahr 2020. "], ["W", "Der höchste Wert ist Englisch mit etwa 1270 Millionen Sprecherinnen und Sprechern. Am zweithäufigsten wird Mandarin-Chinesisch gesprochen (ca. 1120 Millionen). An dritter Stelle steht Hindi mit ca. 640 Millionen, gefolgt von Spanisch und Französisch. "], ["F", "Insgesamt überrascht nicht"], ["K", ", dass"], ["F", " sich unter den zehn meistgesprochenen Sprachen nur fünf europäische Sprachen befinden. Denn sehr viele Menschen leben in Asien, zum Beispiel in China und Indien."]];
  box(s, 0.6, 1.5, 12.1, 3.75, WHITE, { line: NAVY, lw: 1.2 });
  txt(s, parts.map(([k, x]) => ({ text: x, options: { color: C[k], bold: k === "K" } })), { x: 0.85, y: 1.62, w: 11.6, h: 3.5, fontSize: 19, lineSpacingMultiple: 1.15, valign: "middle" });
  KRIT.forEach(([a, , c], i) => {
    const x = 0.6 + i * 3.05;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 5.55, w: 0.3, h: 0.3, fill: { color: c }, line: { type: "none" } });
    txt(s, a, { x: x + 0.4, y: 5.5, w: 2.6, h: 0.6, fontSize: 13, bold: true, color: c });
  });
}
// 13–14 Stolperstellen (Fehleraufgabe: nur Gesamtzahl)
const FEHL = [["Die Grafik stellt die zehn meistgesprochenen Sprachen der Welt da.", "Die Grafik stellt die zehn meistgesprochenen Sprachen der Welt {dar}."], ["Sie gibt an wie viele Menschen diese Sprachen sprechen.", "Sie gibt an{,} wie viele Menschen diese Sprachen sprechen."], ["Der höchste Wert ist englisch mit etwa 1270 Millionen Sprechern.", "Der höchste Wert ist {Englisch} mit etwa 1270 Millionen Sprechern."], ["Am zweithäufigsten wurde Mandarin-Chinesisch gesprochen.", "Am zweithäufigsten {wird} Mandarin-Chinesisch gesprochen."], ["Insgesamt überrascht nicht, das sich nur fünf europäische Sprachen darunter befinden.", "Insgesamt überrascht nicht, {dass} sich nur fünf europäische Sprachen darunter befinden."]];
const mark = (x) => x.split(/(\{[^}]+\})/).filter(Boolean).map((seg) => seg.startsWith("{") ? { text: seg.slice(1, -1), options: { bold: true, color: GREEN, underline: { style: "sng" } } } : { text: seg });
for (const sol of [false, true]) {
  const s = base("Verarbeiten · Stolperstellen", sol ? "Lösung: Stolperstellen" : "Erwischt? Stolperstellen aus Zusammenfassungen", sol
    ? "Aufdecken. Ansage: „Vergleicht und verbessert mit Grün.“ Kurz die Regel nennen lassen: dar (darstellen) · Komma vor wie (Nebensatz) · Sprachen sind Substantive → groß · Präsens in der Zusammenfassung · dass als Subjunktion (Ersatzprobe: dieses/welches geht nicht)."
    : "Ansage: „Jetzt arbeitet ihr allein. In diesen Sätzen sind genau 5 Fehler – solche Fehler stecken oft in Zusammenfassungen. Findet sie und schreibt die Sätze verbessert ins Heft. Wer alle 5 hat, ist Fehlerprofi.“\nLösung: da → dar · Komma vor wie · englisch → Englisch · wurde → wird (Präsens) · das → dass.");
  txt(s, sol ? "Verbessere mit Grün." : "In diesen Sätzen sind 5 Fehler. Finde sie und schreibe die Sätze verbessert ins Heft.", { x: 0.6, y: 1.5, w: 12.1, h: 0.45, fontSize: 19, bold: true, color: sol ? GREEN : NAVY });
  FEHL.forEach(([f, r], i) => {
    const y = 2.1 + i * 0.8;
    txt(s, String.fromCharCode(97 + i) + ")", { x: 0.6, y, w: 0.5, h: 0.5, fontSize: 20, bold: true });
    txt(s, sol ? mark(r) : f, { x: 1.15, y, w: 11.5, h: 0.6, fontSize: 20 });
  });
  footBar(s, "5 Minuten · allein · Heft");
}
// 15 Eigene Zusammenfassung prüfen – zu zweit (positive Rückmeldung zuerst)
{
  const s = uebung("Verarbeiten · zu zweit", "Prüft eure Zusammenfassungen", [
    "Tauscht die Hefte und lest die Zusammenfassung eures Partners.",
    "Prüft die vier Kriterien: Setzt am Rand ✓ oder ✗ (1 Thema/Quelle · 2 Werte · 3 Fazit · 4 Sätze/Komma).",
    "Unterstreicht den besten Satz und schreibt dazu: „Gelungen, weil …“.",
    "Gebt die Hefte zurück. Verbessert eure eigene Zusammenfassung mit Grün.",
  ], "8 Minuten · zu zweit · Heft", "Ansage: „Jetzt arbeitet ihr zu zweit. Zuerst sucht ihr, was gut ist – den besten Satz. Erst dann prüft ihr die Kriterien.“ Herumgehen, gelungene Sätze laut vorlesen lassen (positive Verstärkung). Wer gestern nicht fertig wurde: Zusammenfassung jetzt mithilfe der Beispielfolie fertig schreiben (Folie zurückschalten), Partner prüft danach.", 1.6, 0.95);
  txt(s, "Wer keine Zusammenfassung hat: Jetzt schreiben – die vier Kriterien helfen dir.", { x: 0.6, y: 5.55, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: MUTED });
}
// 16–17 Aufgabe 3: Grafik und Text verbinden
for (const sol of [false, true]) {
  const s = base("Verarbeiten · Aufgabe 3 vergleichen", "Aufgabe 3: Grafik und Text verbinden", sol
    ? "Aufdecken, vergleichen, mit Grün verbessern. Wichtig: Die Begründung muss sagen, WAS das Diagramm zeigt (nur Sprecherzahlen) – und was es NICHT zeigt."
    : "Ansage: „Wer hat Theorie 1, wer 2, wer 3? Melden.“ Dann eine Begründung vorlesen lassen. Lösung: Theorie 1 – das Diagramm misst Weltsprachen nur an der Zahl der Sprecherinnen und Sprecher (Mutter- und Zweitsprache). Über Verbreitung/Amtssprache (Theorie 2) oder internationale Bedeutung (Theorie 3) sagt es nichts.");
  txt(s, "Zu welcher der drei Theorien aus dem Text „Weltsprachen“ (S. 186) passt das Diagramm? Begründe.", { x: 0.6, y: 1.55, w: 12.1, h: 0.8, fontSize: 21, bold: true });
  [["Theorie 1", "Zahl der Sprecherinnen und Sprecher (Mutter- und Fremdsprache)"], ["Theorie 2", "Verbreitung: in wie vielen Ländern, wo Amtssprache"], ["Theorie 3", "internationale Bedeutung, z. B. als Verkehrssprache"]].forEach(([a, b], i) => {
    const x = 0.6 + i * 4.1, on = sol && i === 0;
    box(s, x, 2.55, 3.9, 1.5, on ? WHITE : LIGHT, on ? { line: GREEN, lw: 3 } : {});
    txt(s, a + (on ? "  ✓" : ""), { x: x + 0.2, y: 2.65, w: 3.5, h: 0.45, fontSize: 20, bold: true, color: on ? GREEN : NAVY });
    txt(s, b, { x: x + 0.2, y: 3.15, w: 3.5, h: 0.8, fontSize: 15, color: MUTED });
  });
  if (sol) {
    box(s, 0.6, 4.35, 12.1, 1.6, WHITE, { line: GREEN, lw: 1.5 });
    txt(s, [{ text: "Beispiel: ", options: { bold: true, color: GREEN } }, { text: "Das Diagramm passt zur ersten Theorie. Denn es zeigt nur, wie viele Menschen eine Sprache als Mutter- oder Zweitsprache sprechen. Ob die Sprache Amtssprache ist oder international wichtig ist, zeigt es nicht." }], { x: 0.85, y: 4.45, w: 11.6, h: 1.4, fontSize: 18, valign: "middle" });
  }
  footBar(s, "3 Minuten · Klasse · mit Grün verbessern");
}
// 18–19 Zielcheck (neue, erfundene Beispielgrafik)
const ZC = [["Fußball", 48], ["Handball", 31], ["Basketball", 22], ["Tischtennis", 12], ["Judo", 9]];
for (const sol of [false, true]) {
  const s = base("Auswerten · Zielcheck", sol ? "Zielcheck: Lösung" : "Zielcheck: Kannst du es?", sol
    ? "Selbstkontrolle mit Grün. Herumgehen und notieren, wer noch Fehler hat (Thema/Quelle fehlt, keine Zahl, das/dass) → in der Wiederholung der nächsten Stunde gezielt aufgreifen. Zurück zum Ziel auf der Seitentafel: Erreicht?"
    : "Ansage: „Jetzt arbeitet ihr allein. Neue Grafik, gleiche Methode. Drei kurze Aufgaben ins Heft. Fertig? Stift hinlegen.“ (4 Min.) Die Grafik ist ein erfundenes Beispiel.");
  s.addChart(pres.charts.BAR, [{ name: "Anzahl", labels: ZC.map((z) => z[0]), values: ZC.map((z) => z[1]) }], {
    x: 0.5, y: 2.25, w: 5.2, h: 3.6, barDir: "bar", catAxisOrientation: "maxMin", chartColors: [GREEN], barGapWidthPct: 45, catAxisLabelFontSize: 13, catAxisLabelColor: NAVY,
    valAxisLabelFontSize: 10, valAxisLabelColor: MUTED, valAxisMaxVal: 60, showValue: true, dataLabelFontSize: 12, dataLabelColor: NAVY, dataLabelPosition: "outEnd", valGridLine: { color: "E3E8F2", size: 0.5 }, showLegend: false,
  });
  txt(s, [{ text: "Welche Sportart schaut ihr am liebsten?", options: { bold: true, breakLine: true } }, { text: "Anzahl der Schülerinnen und Schüler · Quelle: Umfrage einer Sportschule, 2026 (erfundenes Beispiel)", options: { fontSize: 11, color: MUTED } }], { x: 0.6, y: 1.5, w: 5.4, h: 0.75, fontSize: 14 });
  const T = [["Schreibe den ersten Satz der Zusammenfassung: Thema und Quelle.", "Die Grafik stellt dar, welche Sportarten Schülerinnen und Schüler einer Sportschule am liebsten schauen. Die Zahlen stammen aus einer Umfrage von 2026."], ["Nenne die zwei höchsten Werte in einem ganzen Satz mit Zahl.", "Der höchste Wert ist Fußball mit 48 Stimmen, gefolgt von Handball mit 31 Stimmen."], ["Verbessere: „Die Umfrage zeigt das Fußball am beliebtesten ist.“", "Die Umfrage zeigt, dass Fußball am beliebtesten ist. (Komma + dass)"]];
  T.forEach(([a, b], i) => {
    const y = 1.55 + i * 1.55;
    num(s, i + 1, 6.1, y, sol ? GREEN : NAVY, 0.45);
    txt(s, a, { x: 6.7, y, w: 6.0, h: 0.7, fontSize: 17, bold: true });
    if (sol) txt(s, b, { x: 6.7, y: y + 0.72, w: 6.0, h: 0.8, fontSize: 15, color: GREEN });
  });
  footBar(s, sol ? "2 Minuten · allein · mit Grün kontrollieren" : "4 Minuten · allein · Heft");
}
pres.writeFile({ fileName: __dirname + "/../Stunde_Auswertung_Grafik_auswerten.pptx" });
