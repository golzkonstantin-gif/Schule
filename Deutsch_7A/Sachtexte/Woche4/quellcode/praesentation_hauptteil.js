const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Hauptteil eines Sachtexts";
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

// ================= Stunde Hauptteil · Einzelstunde · AVIVA =================
// Leseband · drei Merkmale des Hauptteils (knapp, als Vorgabe) · Hauptteil zur eigenen Sportart schreiben · Zielcheck
const D = require("./hauptteil_daten.js");
FOOT = "Deutsch 7A · Sachtexte · Hauptteil";
const COLS = [NAVY, RED, GREEN];
// 1 Titel
{
  const s = pres.addSlide();
  darkBg(s);
  txt(s, "DEUTSCH 7A · SACHTEXTE VERSTEHEN", { x: 0.9, y: 2.0, w: 11, h: 0.4, fontSize: 14, color: ICE, charSpacing: 2 });
  txt(s, "Jetzt wird’s konkret", { x: 0.9, y: 2.5, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE });
  txt(s, "Der Hauptteil – zu deiner Sportart", { x: 0.9, y: 3.6, w: 11.5, h: 0.5, fontSize: 22, italic: true, color: ICE });
}
// 2 Ziel und Ablauf
{
  const s = base("Ankommen", "Ziel und Ablauf", "Ansage: „Stifte liegen. Ihr hört nur zu. Nach dem Leseband zeige ich euch kurz drei Merkmale. Dann schreibt ihr den Hauptteil zu eurer Sportart – die meiste Zeit gehört heute euch.“");
  box(s, 0.6, 1.55, 12.1, 1.2, WHITE, { line: RED, lw: 2.5 });
  txt(s, [{ text: "Ziel:  ", options: { bold: true, color: RED } }, { text: D.ZIEL, options: { italic: true } }], { x: 0.9, y: 1.68, w: 11.6, h: 0.95, fontSize: 19, valign: "middle" });
  ["Leseband", "Drei Merkmale des Hauptteils", "Schreiben: ein Absatz zu meiner Sportart", "* zweiter Absatz", "Zielcheck"].forEach((a, i) => {
    const y = 3.0 + i * 0.62;
    num(s, i + 1, 0.6, y, NAVY, 0.45);
    txt(s, a, { x: 1.25, y: y + 0.04, w: 11.2, h: 0.45, fontSize: 19, bold: true });
  });
}
// 3 Leseband
{
  const s = base("Vorwissen aktivieren · Leseband", "Leseband", "Leseband mit dem eigenen Leseband-Text und der vereinbarten Methode (z. B. Tandemlesen oder Ich-Du-Wir-Würfeln). Festes Stopp-Signal.");
  txt(s, "Lest euren Leseband-Text mit der Methode, die ich ansage.", { x: 0.6, y: 1.8, w: 12.1, h: 0.6, fontSize: 24, bold: true });
  txt(s, "Nach jedem Abschnitt: Fasst in einem Satz zusammen, worum es ging.", { x: 0.6, y: 2.6, w: 12.1, h: 0.6, fontSize: 20 });
  box(s, 0.6, 6.25, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Stopp-Signal: ", options: { bold: true } }, { text: "Stifte und Texte liegen, Blick nach vorn." }], { x: 0.85, y: 6.33, w: 11.7, h: 0.4, fontSize: 16 });
}
// 4 Merksatz Hauptteil
{
  const s = base("Informieren · Merksatz", "Merksatz: Der Hauptteil eines Sachtexts", "Kurz halten (2–3 Min.). Wie bei der Einleitung: drei Merkmale als Vorgabe. Merksatz-Schnipsel austeilen und einkleben lassen, nicht abschreiben. Brücke: „Im Überblick eurer Einleitung habt ihr angekündigt, was kommt – das schreibt ihr jetzt.“");
  box(s, 0.6, 1.5, 12.1, 0.95, WHITE, { line: RED, lw: 3 });
  txt(s, D.KERN, { x: 0.9, y: 1.58, w: 11.6, h: 0.8, fontSize: 18, bold: true, valign: "middle" });
  D.MERK.forEach(([a, sub, , xs], i) => {
    const x = 0.6 + i * 4.1;
    box(s, x, 2.7, 3.85, 3.0, WHITE, { line: COLS[i], lw: 2.5 });
    num(s, i + 1, x + 0.2, 2.85, COLS[i], 0.45);
    txt(s, a, { x: x + 0.8, y: 2.85, w: 2.95, h: 0.75, fontSize: 18, bold: true, color: COLS[i], valign: "middle" });
    txt(s, sub, { x: x + 0.25, y: 3.65, w: 3.4, h: 0.4, fontSize: 14, italic: true, color: MUTED });
    txt(s, xs.join("\n"), { x: x + 0.25, y: 4.1, w: 3.45, h: 1.5, fontSize: 15 });
  });
  box(s, 0.6, 5.95, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Wofür? ", options: { bold: true, color: RED } }, { text: "Im Hauptteil steckt die Information – genau die sucht ihr in der KA.   " }, { text: "Test: ", options: { bold: true, color: RED } }, { text: "Kann ein Leser danach erklären, wie es funktioniert?" }], { x: 0.85, y: 6.05, w: 11.7, h: 0.4, fontSize: 15 });
}
// 5 Muster-Absatz
const muster = (s, y, fs, h) => {
  const [hd, ...rest] = D.MUSTER;
  txt(s, hd[0], { x: 0.6, y, w: 12.1, h: fs * 0.03, fontFace: HEAD, fontSize: fs + 4, bold: true, color: NAVY });
  txt(s, rest.map(([x, k]) => ({ text: x, options: { color: COLS[k - 1], bold: k === 1 } })), { x: 0.6, y: y + fs * 0.035, w: 12.1, h, fontSize: fs });
};
{
  const s = base("Informieren · Beispiel", "So kann ein Absatz aussehen (Beispiel: Tischtennis)", "Tischtennis (Sportart der Lehrkraft) macht in der Klasse niemand – so wird nicht abgeschrieben. Nur kurz zeigen: Welche Farbe gehört zu welchem Merkmal? Dann sofort Schreibauftrag.");
  muster(s, 1.6, 22, 2.6);
  D.MERK.forEach(([a], i) => {
    box(s, 0.6 + i * 4.1, 5.0, 3.85, 0.6, WHITE, { line: COLS[i], lw: 2 });
    txt(s, `${i + 1}  ${a}`, { x: 0.6 + i * 4.1, y: 5.0, w: 3.85, h: 0.6, fontSize: 17, bold: true, color: COLS[i], align: "center", valign: "middle" });
  });
}
// 6 Schreibauftrag (bleibt beim Schreiben stehen, mit Muster klein)
uebung("Verarbeiten · Schreiben", "Schreibe den Hauptteil: Sachtext über deine Sportart", [
  "Lies deinen Überblick-Satz aus der Einleitung. Wähle ein Unterthema daraus.",
  "Notiere im Heft Stichwörter: Was weißt du darüber?",
  "Schreibe den Absatz ins Heft: Teilüberschrift + 4–6 Sätze mit den drei Merkmalen.",
  "* Schreibe einen zweiten Absatz zu einem anderen Unterthema.",
], "22 Minuten · allein · Heft", "Herumgehen. Wer nicht weiß, worüber er schreiben soll, bekommt den Hilfe-Schnipsel „Worüber kann ich schreiben?“ (Leitfragen zu Training, Wettkampf, Regeln und Ablauf, Ausrüstung). Wer im Überblick nichts angekündigt hat, wählt frei. Diese Folie bleibt stehen.", (s, y) => {
  txt(s, "Beispiel:", { x: 0.6, y, w: 2, h: 0.3, fontSize: 13, bold: true, color: MUTED });
  txt(s, D.MUSTER.slice(1).map(([x, k]) => ({ text: x, options: { color: COLS[k - 1] } })), { x: 0.6, y: y + 0.3, w: 12.1, h: 0.95, fontSize: 13 });
});
// 7 Leitfragen – bleibt während des Schreibens stehen
{
  const s = base("Verarbeiten · Schreiben", "Worüber kann ich schreiben?", "Während des Schreibens stehen lassen (im Wechsel mit Folie 6). Wer nicht weiß, worüber er schreiben soll: einen Baustein wählen und die Leitfragen in Stichwörtern beantworten. Den Hilfe-Schnipsel gibt es zusätzlich bei Bedarf.");
  txt(s, [{ text: "1 ", options: { bold: true, color: RED } }, { text: "Wähle einen Baustein.   " }, { text: "2 ", options: { bold: true, color: RED } }, { text: "Beantworte die Leitfragen in Stichwörtern im Heft.   " }, { text: "3 ", options: { bold: true, color: RED } }, { text: "Mach daraus Sätze." }], { x: 0.6, y: 1.45, w: 12.1, h: 0.4, fontSize: 17, bold: true });
  D.BAUST.forEach(([name, qs], k) => {
    const x = 0.6 + (k % 2) * 6.15, y = 2.0 + Math.floor(k / 2) * 2.2;
    box(s, x, y, 5.95, 2.1, LIGHT, { line: "C9D3EA" });
    txt(s, name, { x: x + 0.25, y: y + 0.1, w: 5.5, h: 0.4, fontFace: HEAD, fontSize: 21, bold: true });
    txt(s, qs.map(([q]) => ({ text: q, options: { bullet: { code: "25B8" }, breakLine: true } })), { x: x + 0.25, y: y + 0.55, w: 5.55, h: 1.5, fontSize: 17, paraSpaceAfter: 2 });
  });
  txt(s, "Denk an die drei Merkmale: Teilüberschrift · Fachbegriff erklären · Beispiel oder Zahl", { x: 0.6, y: 6.45, w: 12.1, h: 0.35, fontSize: 15, italic: true, color: MUTED, align: "center" });
}
// 8 Zielcheck
{
  const s = base("Auswerten · Zielcheck", "Zielcheck: Ziel erreicht?", "Jeder prüft den eigenen Absatz mit den drei Fragen (✓/✗ am Rand). Ein bis zwei Schüler lesen vor (verschiedene Sportarten), die Klasse prüft mit den drei Fragen und begründet. Notieren, wem noch ein Merkmal fehlt. Ausblick: Schluss des Sachtexts.");
  txt(s, [{ text: "Ziel: ", options: { bold: true, color: RED } }, { text: D.ZIEL, options: { italic: true } }], { x: 0.6, y: 1.5, w: 12.1, h: 0.8, fontSize: 18 });
  [["Teilüberschrift?", "Passt sie zum Inhalt – nur ein Unterthema?"], ["Fachbegriff erklärt?", "Versteht ihn jemand, der den Sport nicht kennt?"], ["Beispiel oder Zahl?", "Wird es konkret?"]].forEach(([a, b], i) => {
    const y = 2.6 + i * 1.0;
    box(s, 0.6, y, 12.1, 0.85, LIGHT);
    txt(s, "✓ / ✗", { x: 0.8, y: y + 0.2, w: 1.2, h: 0.45, fontSize: 18, bold: true, color: MUTED });
    txt(s, a, { x: 2.1, y: y + 0.18, w: 4.0, h: 0.45, fontSize: 20, bold: true, color: COLS[i] });
    txt(s, b, { x: 6.2, y: y + 0.2, w: 6.4, h: 0.45, fontSize: 17, color: MUTED });
  });
  txt(s, "Prüft zuerst euren eigenen Absatz. Dann: Wer liest vor? Alle prüfen mit.", { x: 0.6, y: 5.8, w: 12.1, h: 0.5, fontSize: 18, bold: true, align: "center" });
}
pres.writeFile({ fileName: __dirname + "/../Stunde_Hauptteil_Sachtext.pptx" });
