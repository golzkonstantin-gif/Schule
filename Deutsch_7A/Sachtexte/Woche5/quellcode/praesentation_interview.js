const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Weltsprachen – ein Interview";
const NAVY = "1E2761", NAVY2 = "24306E", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", ICE = "CADCFC", WHITE = "FFFFFF";
const RED = "D9534F", GREEN = "2E9E6B", YEL = "E8A33D", BLUE = "3F7CC4", VIO = "7A5BA6", TEAL_ = "2A8C8C";
const HEAD = "Cambria", BODY = "Calibri";
let FOOT = "Mittwoch, 4.11. · Deutsch 7A";
let pageNo = 1;
function txt(slide, text, o) {
  slide.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: 16, color: NAVY, margin: 0, valign: "top" }, o));
}
function base(kicker, title, notes) {
  const s = pres.addSlide();
  pageNo++;
  s.background = { color: WHITE };
  txt(s, kicker.toUpperCase(), { x: 0.6, y: 0.4, w: 9, h: 0.3, fontSize: 12, color: MUTED, charSpacing: 2 });
  txt(s, title, { x: 0.6, y: 0.72, w: 12.1, h: 0.7, fontFace: HEAD, fontSize: 32, bold: true });
  txt(s, FOOT, { x: 0.6, y: 7.0, w: 7, h: 0.25, fontSize: 10, color: MUTED });
  txt(s, String(pageNo), { x: 12.2, y: 7.0, w: 0.5, h: 0.25, fontSize: 10, color: MUTED, align: "right" });
  if (notes) s.addNotes(notes);
  return s;
}
function box(s, x, y, w, h, fill, o = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.r ?? 0.08 });
}
function darkBg(s) {
  s.background = { color: NAVY };
  s.addShape(pres.shapes.OVAL, { x: 10.6, y: -1.6, w: 4.6, h: 4.6, fill: { color: NAVY2 }, line: { type: "none" } });
  s.addShape(pres.shapes.OVAL, { x: -1.5, y: 4.6, w: 4.0, h: 4.0, fill: { color: NAVY2 }, line: { type: "none" } });
}
function num(s, n, x, y, col = NAVY, d = 0.5) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: col }, line: { type: "none" } });
  txt(s, String(n), { x, y, w: d, h: d, fontSize: d * 32, bold: true, color: WHITE, align: "center", valign: "middle" });
}
// Übung im festen Format: Nummer + Titel, nummerierte Schritte, Zeit, Arbeitsform, „Fertig? Stift hinlegen“
function uebung(kicker, title, steps, meta, notes, extra) {
  const s = base(kicker, title, notes);
  steps.forEach((st, i) => {
    const y = 1.75 + i * 0.8;
    num(s, i + 1, 0.6, y);
    txt(s, st, { x: 1.3, y: y + 0.04, w: 11.3, h: 0.7, fontSize: 21, bold: true });
  });
  if (extra) extra(s, 1.75 + steps.length * 0.8 + 0.1);
  box(s, 0.6, 6.25, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Zeit: ", options: { bold: true } }, { text: meta + "      " }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: MUTED } }], { x: 0.85, y: 6.33, w: 11.7, h: 0.4, fontSize: 16 });
  return s;
}

function section(nr, title, sub, col) {
  const s = pres.addSlide();
  darkBg(s);
  box(s, 0.9, 2.05, 2.2, 0.42, col, { r: 0.21 });
  txt(s, "TEIL " + nr, { x: 0.9, y: 2.05, w: 2.2, h: 0.42, fontSize: 12, bold: true, color: WHITE, align: "center", valign: "middle" });
  txt(s, title, { x: 0.9, y: 2.65, w: 12, h: 1.0, fontFace: HEAD, fontSize: 40, bold: true, color: WHITE });
  txt(s, sub, { x: 0.9, y: 3.75, w: 11.5, h: 0.5, fontSize: 20, italic: true, color: ICE });
  pageNo++;
  return s;
}

// ================= Einzelstunde: Leseband · Sachtext „Weltsprachen“ (LB S. 186) als Interview · AVIVA =================
const D = require("./interview_daten.js");
FOOT = "Deutsch 7A · Sachtexte · Weltsprachen – ein Interview";
// 1 Titel
{
  const s = pres.addSlide();
  darkBg(s);
  txt(s, "DEUTSCH 7A · SACHTEXTE VERSTEHEN", { x: 0.9, y: 2.0, w: 11, h: 0.4, fontSize: 14, color: ICE, charSpacing: 2 });
  txt(s, "Frag die Expertin!", { x: 0.9, y: 2.5, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE });
  txt(s, "Weltsprachen – vom Sachtext zum Interview", { x: 0.9, y: 3.6, w: 11.5, h: 0.5, fontSize: 22, italic: true, color: ICE });
}
// 2 Ziel und Ablauf
{
  const s = base("Ankommen", "Ziel und Ablauf", "Ansage: „Stifte liegen. Ihr hört nur zu. Den Text ‚Weltsprachen‘ kennt ihr. Heute macht ihr daraus ein Interview: Ein Reporter fragt, ein Experte erklärt – in eigenen Worten. Erst schreibt jeder allein, dann arbeitet ihr zu zweit.“");
  box(s, 0.6, 1.55, 12.1, 1.2, WHITE, { line: RED, lw: 2.5 });
  txt(s, [{ text: "Ziel:  ", options: { bold: true, color: RED } }, { text: D.ZIEL, options: { italic: true } }], { x: 0.9, y: 1.68, w: 11.6, h: 0.95, fontSize: 18, valign: "middle" });
  ["Leseband", "Vom Sachtext zum Interview: das Muster", "Allein: Interview weiterschreiben", "Zu zweit: vergleichen, verbessern, in Rollen lesen", "Zielcheck"].forEach((a, i) => {
    const y = 3.0 + i * 0.62;
    num(s, i + 1, 0.6, y, NAVY, 0.45);
    txt(s, a, { x: 1.25, y: y + 0.04, w: 11.2, h: 0.45, fontSize: 19, bold: true });
  });
}
// 3 Leseband
{
  const s = base("Vorwissen aktivieren · Leseband", "Leseband", "Leseband mit dem eigenen Leseband-Text und der vereinbarten Methode (Methodenkarte). Festes Stopp-Signal.");
  txt(s, "Lest euren Leseband-Text mit der Methode, die ich ansage.", { x: 0.6, y: 1.8, w: 12.1, h: 0.6, fontSize: 24, bold: true });
  txt(s, "Nach jedem Abschnitt: Fasst in einem Satz zusammen, worum es ging.", { x: 0.6, y: 2.6, w: 12.1, h: 0.6, fontSize: 20 });
  box(s, 0.6, 6.25, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Stopp-Signal: ", options: { bold: true } }, { text: "Stifte und Texte liegen, Blick nach vorn." }], { x: 0.85, y: 6.33, w: 11.7, h: 0.4, fontSize: 16 });
}
// 4 Vom Sachtext zum Interview
{
  const s = base("Informieren · Muster", "Vom Sachtext zum Interview", "Kurz (ca. 4 Min.): Muster auf dem AB, zwei Schüler lesen es in Rollen vor. Dann die vier Punkte – Schwerpunkt Punkt 4: eigene Worte (Beispielpaar). LB-Aufgabe 2 (gedankliche Brücken) ist Teil der Checkliste.");
  [["Sprecher + Doppelpunkt", "Reporter: …   Prof. Dr. …: …   – keine Anführungszeichen. Den Namen erfindest du (mit Titel).", NAVY], ["Die Fragen des Reporters zeigen, was vorkommen muss", "Antworte genau darauf. Rechts auf dem AB stehen Wendungen, die du verwenden kannst.", GREEN], ["Fremdwörter erklären", "Theorie, Amtssprache, Verkehrssprache: „Eine Theorie ist …“, „Mit … meint man …“", BLUE], ["In eigenen Worten – nicht abschreiben!", "✗ „Laut Internetportal Wikipedia wird die Anzahl …“   ✓ „Wikipedia schätzt, dass es ungefähr 7079 Sprachen gibt.“", RED]].forEach(([a, b2, c], i) => {
    const y = 1.6 + i * 1.15;
    box(s, 0.6, y, 12.1, 1.0, WHITE, { line: c, lw: 2 });
    num(s, i + 1, 0.8, y + 0.25, c, 0.5);
    txt(s, a, { x: 1.55, y: y + 0.1, w: 10.9, h: 0.45, fontSize: 20, bold: true, color: c });
    txt(s, b2, { x: 1.55, y: y + 0.52, w: 10.9, h: 0.4, fontSize: 16 });
  });
}
// 5 Ausschnitt AB: Muster + „Nicht abschreiben“ (Bild aus AB_Interview_Weltsprachen, erzeugt mit ab_ausschnitte.sh)
{
  const s = base("Informieren · Muster (Arbeitsblatt)", "So beginnt das Interview", "Ausschnitt vom AB. Zwei Schüler lesen das Muster in Rollen vor. Dann auf den roten Kasten zeigen: Beispielpaar abgeschrieben ✗ / eigene Worte ✓.");
  const img = __dirname + "/../bilder/AB_Ausschnitt_Muster.png", buf = require("fs").readFileSync(img);
  const iw = buf.readUInt32BE(16), ih = buf.readUInt32BE(20); // PNG-Kopf: Breite, Höhe
  let w = 12.1, h = w * ih / iw; if (h > 5.25) { h = 5.25; w = h * iw / ih; }
  s.addImage({ path: img, x: (13.333 - w) / 2, y: 1.5, w, h });
}
// 6 Allein schreiben
uebung("Verarbeiten · Schreiben", "Schreibe das Interview weiter", [
  "Gib deinem Experten auf Seite 2 einen Namen (mit Titel).",
  "Beantworte die Fragen des Reporters: erst die Theorie-Frage, dann die Theorien 1 und 2.",
  "Erkläre in eigenen Worten. Die Wendungen rechts kannst du verwenden.",
  "* Theorie 3 und Abschluss. Prüfe am Ende mit der Checkliste.",
], "20 Minuten · allein · auf dem AB", "Herumgehen. Die Inhalte holen die Schüler selbst aus dem Text (Z. 12–43). Häufige Fehler: Sätze aus dem Text abgeschrieben · Antwort trifft die Frage nicht (z. B. Fremdsprachler vergessen) · erfundene Fakten · fehlendes Komma vor dass. Der Name darf witzig sein (Prof. Spongebob ist erlaubt).", (s, y) => {
  txt(s, [{ text: "Gedankliche Brücken: ", options: { bold: true, color: BLUE } }, { text: "dazu (zu diesem Punkt) · auch (zusätzlich) · außerdem (noch etwas anderes) · deshalb (Folge / Grund)" }], { x: 0.6, y: y + 0.05, w: 12.1, h: 0.4, fontSize: 15 });
  txt(s, [{ text: "Achte auf: ", options: { bold: true, color: RED } }, { text: "Komma vor dass · Substantive groß · Name mit Doppelpunkt, keine Anführungszeichen · Fragezeichen · Präsens" }], { x: 0.6, y: y + 0.5, w: 12.1, h: 0.4, fontSize: 15 });
});
// 7 Darauf kommt es an: Reporterfragen (steuern den Inhalt) + Checkliste – bleibt während des Schreibens stehen
{
  const s = base("Verarbeiten · Schreiben", "Darauf kommt es an", "Bleibt während des Schreibens stehen. Die Reporterfragen zeigen, was in jeder Antwort vorkommen muss; die Wendungen auf dem AB sind ein Angebot. Verbindlich ist die Checkliste.");
  txt(s, "Die Fragen des Reporters – beantworte genau das:", { x: 0.6, y: 1.45, w: 7.4, h: 0.4, fontSize: 16, bold: true, color: NAVY });
  D.INTERVIEW.forEach(([a, q, , st], i) => {
    const y = 1.95 + i * 0.86;
    txt(s, (st ? "* " : "") + a, { x: 0.6, y, w: 1.6, h: 0.75, fontSize: 16, bold: true, color: NAVY });
    txt(s, q.replace("…", "______"), { x: 2.2, y, w: 5.9, h: 0.8, fontSize: 16 });
  });
  box(s, 8.3, 1.45, 4.4, 4.75, WHITE, { line: RED, lw: 2 });
  txt(s, "Checkliste", { x: 8.5, y: 1.55, w: 4.0, h: 0.4, fontSize: 18, bold: true, color: RED, fontFace: HEAD });
  txt(s, D.CHECKLISTE.map(([x]) => ({ text: "☐  " + x, options: { breakLine: true } })), { x: 8.5, y: 2.05, w: 4.05, h: 4.0, fontSize: 17, paraSpaceAfter: 10 });
  txt(s, "Wendungen auf dem AB rechts: ein Angebot, kein Muss.", { x: 0.6, y: 6.4, w: 12.1, h: 0.4, fontSize: 15, italic: true, color: MUTED, align: "center" });
}
// 8 Zu zweit
uebung("Verarbeiten · Partnerarbeit", "Zu zweit: vergleichen und spielen", [
  "Lest euch eure Interviews gegenseitig vor.",
  "Sucht abgeschriebene Sätze und formuliert sie gemeinsam um.",
  "Prüft mit der Checkliste und verbessert mit Grün.",
  "Lest ein Interview mit verteilten Rollen: Einer ist Reporter, einer Experte.",
], "6 Minuten · zu zweit · AB", "Zwei Paare für den Zielcheck auswählen.");
// 9 Zielcheck
{
  const s = base("Auswerten · Zielcheck", "Zielcheck: Ziel erreicht?", "Ein bis zwei Paare lesen in Rollen vor. Die Klasse prüft mit den drei Fragen (✓/✗) und begründet. Notieren, wem etwas fehlt.");
  txt(s, [{ text: "Ziel: ", options: { bold: true, color: RED } }, { text: D.ZIEL, options: { italic: true } }], { x: 0.6, y: 1.5, w: 12.1, h: 0.9, fontSize: 17 });
  D.CHECK.forEach(([a, b2], i) => {
    const y = 2.6 + i * 1.0;
    box(s, 0.6, y, 12.1, 0.85, LIGHT);
    txt(s, "✓ / ✗", { x: 0.8, y: y + 0.2, w: 1.2, h: 0.45, fontSize: 18, bold: true, color: MUTED });
    txt(s, a, { x: 2.1, y: y + 0.18, w: 4.0, h: 0.45, fontSize: 20, bold: true });
    txt(s, b2, { x: 6.2, y: y + 0.2, w: 6.4, h: 0.45, fontSize: 16, color: MUTED });
  });
  txt(s, "Wer liest sein Interview mit verteilten Rollen vor? Alle prüfen mit.", { x: 0.6, y: 5.8, w: 12.1, h: 0.5, fontSize: 18, bold: true, align: "center" });
}
pres.writeFile({ fileName: __dirname + "/../Stunde_Interview_Weltsprachen.pptx" });
