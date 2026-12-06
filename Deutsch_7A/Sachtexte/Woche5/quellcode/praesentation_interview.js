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
// Stand 6.12.: kein AB – Arbeitsauftrag auf einer Folie, geschrieben wird ins Heft. 7 Folien.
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
  const s = base("Ankommen", "Ziel und Ablauf", "Ansage: „Stifte liegen. Ihr hört nur zu. Den Text ‚Weltsprachen‘ kennt ihr. Heute macht ihr daraus ein Interview: Ein Reporter fragt, ein Experte erklärt – in eigenen Worten. Erst schreibt jeder allein ins Heft, dann arbeitet ihr zu zweit.“");
  box(s, 0.6, 1.55, 12.1, 1.2, WHITE, { line: RED, lw: 2.5 });
  txt(s, [{ text: "Ziel:  ", options: { bold: true, color: RED } }, { text: D.ZIEL, options: { italic: true } }], { x: 0.9, y: 1.68, w: 11.6, h: 0.95, fontSize: 18, valign: "middle" });
  ["Leseband", "Muster: So beginnt das Interview", "Allein: Interview ins Heft schreiben", "Zu zweit: vergleichen, umformulieren, in Rollen lesen", "Zielcheck"].forEach((a, i) => {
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
// 4 Muster + „Nicht abschreiben“
{
  const s = base("Informieren · Muster", "So beginnt das Interview", "Kurz (ca. 4 Min.): Zwei Schüler lesen das Muster in Rollen vor. Dann auf den roten Kasten zeigen: Beleg aus dem Text ≠ eigene Worte. „Dazu“ = gedankliche Brücke (LB-Aufgabe 2).");
  const rich = (x) => x.split(/(\{[BK]:[^}]+\})/).filter(Boolean).map((seg) => { const m = seg.match(/^\{([BK]):(.+)\}$/); if (!m) return { text: seg }; return m[1] === "B" ? { text: m[2], options: { bold: true, color: BLUE, underline: { style: "sng" } } } : { text: m[2], options: { bold: true, color: RED } }; });
  const runs = [];
  D.MUSTER.forEach(([sp, x], i) => {
    runs.push({ text: (sp === "E" ? "Prof. Dr. ______" : "Reporter") + ": ", options: { bold: true, color: sp === "E" ? GREEN : NAVY } });
    rich(x).forEach((r, j, arr) => runs.push({ text: r.text, options: Object.assign({}, r.options || {}, j === arr.length - 1 && i < D.MUSTER.length - 1 ? { breakLine: true } : {}) }));
  });
  box(s, 0.6, 1.45, 12.1, 3.3, WHITE, { line: NAVY, lw: 1.5 });
  txt(s, runs, { x: 0.8, y: 1.55, w: 11.7, h: 3.1, fontSize: 17, paraSpaceAfter: 4, valign: "middle" });
  box(s, 0.6, 4.95, 12.1, 1.85, WHITE, { line: RED, lw: 2.5 });
  txt(s, [
    { text: "Nicht abschreiben! ", options: { bold: true, color: RED } }, { text: "Der Experte erklärt in eigenen Worten – Fachwörter darfst du übernehmen, ganze Sätze nicht.", options: { bold: true, breakLine: true } },
    { text: "✗ abgeschrieben: ", options: { bold: true, color: RED } }, { text: D.EIGENE.falsch, options: { breakLine: true } },
    { text: "✓ eigene Worte: ", options: { bold: true, color: GREEN } }, { text: D.EIGENE.richtig },
  ], { x: 0.85, y: 5.05, w: 11.6, h: 1.65, fontSize: 16, paraSpaceAfter: 4, valign: "middle" });
}
// 5 Arbeitsauftrag (ersetzt das AB) – bleibt während des Schreibens stehen
{
  const s = base("Verarbeiten · Schreiben", "Schreibe ein Interview: Weltsprachen (LB S. 186, Z. 12–43)", "Folie bleibt während des Schreibens stehen. Herumgehen. Häufige Fehler: Sätze aus dem Text abgeschrieben · Antwort trifft die Frage nicht (z. B. bei Theorie 1 die Fremdsprachler vergessen) · erfundene Fakten · fehlendes Komma vor dass. Der Name darf witzig sein (Prof. Spongebob ist erlaubt).");
  D.AUFTRAG_FOLIE.forEach((st, i) => {
    const y = 1.6 + i * 0.98;
    num(s, i + 1, 0.6, y);
    txt(s, st, { x: 1.3, y: y + 0.02, w: 11.3, h: 0.9, fontSize: 20, bold: true });
  });
  txt(s, [{ text: "Fremdwörter: ", options: { bold: true, color: BLUE } }, ...D.WORT_KURZ.flatMap(([w, e], i) => [{ text: w, options: { bold: true } }, { text: " = " + e + (i < D.WORT_KURZ.length - 1 ? "   ·   " : "") }])], { x: 0.6, y: 5.55, w: 12.1, h: 0.6, fontSize: 14, color: MUTED });
  box(s, 0.6, 6.25, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Zeit: ", options: { bold: true } }, { text: "20 Minuten · allein · Heft      " }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: MUTED } }], { x: 0.85, y: 6.33, w: 11.7, h: 0.4, fontSize: 16 });
}
// 6 Zu zweit
uebung("Verarbeiten · Partnerarbeit", "Zu zweit: vergleichen und spielen", [
  "Lest euch eure Interviews gegenseitig vor.",
  "Sucht abgeschriebene Sätze und formuliert sie gemeinsam um.",
  "Prüft mit Schritt 4 (Brücken, Komma vor dass) und verbessert mit Grün.",
  "Lest ein Interview mit verteilten Rollen: Einer ist Reporter, einer Experte.",
], "6 Minuten · zu zweit · Heft", "Zwei Paare für den Zielcheck auswählen.");
// 7 Zielcheck
{
  const s = base("Auswerten · Zielcheck", "Zielcheck: Ziel erreicht?", "Ein bis zwei Paare lesen in Rollen vor. Die Klasse prüft mit den drei Fragen (✓/✗) und begründet. Notieren, wem etwas fehlt.");
  txt(s, [{ text: "Ziel: ", options: { bold: true, color: RED } }, { text: D.ZIEL, options: { italic: true } }], { x: 0.6, y: 1.5, w: 12.1, h: 0.9, fontSize: 17 });
  D.CHECK.forEach(([a, b2], i) => {
    const y = 2.6 + i * 1.0;
    box(s, 0.6, y, 12.1, 0.85, LIGHT);
    txt(s, "✓ / ✗", { x: 0.8, y: y + 0.2, w: 1.2, h: 0.45, fontSize: 18, bold: true, color: MUTED });
    txt(s, a, { x: 2.1, y: y + 0.18, w: 4.2, h: 0.45, fontSize: 20, bold: true });
    txt(s, b2, { x: 6.4, y: y + 0.2, w: 6.2, h: 0.45, fontSize: 16, color: MUTED });
  });
  txt(s, "Wer liest sein Interview mit verteilten Rollen vor? Alle prüfen mit.", { x: 0.6, y: 5.8, w: 12.1, h: 0.5, fontSize: 18, bold: true, align: "center" });
}
pres.writeFile({ fileName: __dirname + "/../Stunde_Interview_Weltsprachen.pptx" });
