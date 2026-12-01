const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Schluss und Sprachtraining";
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

// ================= Doppelstunde: Absätze fertig + Schluss · Partnerkorrektur + Sprachtraining Nominalisierung · AVIVA =================
const D = require("./schluss_daten.js");
const H = require("./hauptteil_daten.js");
FOOT = "Deutsch 7A · Sachtexte · Schluss und Sprachtraining";
const COLS = [NAVY, RED, GREEN];
const zeitBox = (s, meta) => {
  box(s, 0.6, 6.25, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Zeit: ", options: { bold: true } }, { text: meta + "      " }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: MUTED } }], { x: 0.85, y: 6.33, w: 11.7, h: 0.4, fontSize: 16 });
};
// 1 Titel
{
  const s = pres.addSlide();
  darkBg(s);
  txt(s, "DEUTSCH 7A · SACHTEXTE VERSTEHEN", { x: 0.9, y: 2.0, w: 11, h: 0.4, fontSize: 14, color: ICE, charSpacing: 2 });
  txt(s, "Der letzte Schliff", { x: 0.9, y: 2.5, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE });
  txt(s, "Schluss schreiben · Fehler finden · Sprachtraining", { x: 0.9, y: 3.6, w: 11.5, h: 0.5, fontSize: 22, italic: true, color: ICE });
}
// 2 Überblick Doppelstunde
{
  const s = base("Ankommen", "Ablauf der Doppelstunde", "Ansage: „Stifte liegen. Ihr hört nur zu. Heute macht ihr euren Sachtext fertig: Absätze zu Ende, dann der Schluss. Danach prüft ihr gegenseitig die Rechtschreibung, und im Sprachtraining geht es um einen Fehler, den viele von euch gemacht haben.“");
  [["Teil 1 · Schreiben", "Leseband · Absätze fertig · Schluss", "ca. 45 Min.", D.Z1, NAVY], ["Teil 2 · Überarbeiten", "Partnerkorrektur · Sprachtraining: Verben als Substantive · * Ü3 · Zielcheck", "ca. 45 Min.", D.Z2, RED]].forEach(([a, b, z, ziel, col], i) => {
    const y = 1.6 + i * 2.35;
    box(s, 0.6, y, 12.1, 2.1, WHITE, { line: col, lw: 2.5 });
    txt(s, a, { x: 0.9, y: y + 0.15, w: 6, h: 0.45, fontFace: HEAD, fontSize: 22, bold: true, color: col });
    txt(s, z, { x: 10.0, y: y + 0.18, w: 2.5, h: 0.4, fontSize: 16, bold: true, color: MUTED, align: "right" });
    txt(s, b, { x: 0.9, y: y + 0.65, w: 11.5, h: 0.4, fontSize: 17 });
    txt(s, [{ text: "Ziel: ", options: { bold: true, color: RED } }, { text: ziel, options: { italic: true } }], { x: 0.9, y: y + 1.1, w: 11.5, h: 0.85, fontSize: 16 });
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
// 4 Absätze fertig
uebung("Vorwissen aktivieren · Weiterschreiben", "Mach deinen Hauptteil fertig", [
  "Lies deinen Absatz noch einmal durch.",
  "Prüfe die drei Merkmale: Teilüberschrift · Fachbegriff erklärt · Beispiel oder Zahl.",
  "Schreibe den Absatz zu Ende oder ergänze, was fehlt.",
  "* Schreibe einen zweiten Absatz zu einem anderen Unterthema.",
], "15 Minuten · allein · Heft", "Wiederholung der letzten Stunde: Merksatz Hauptteil liegt im Heft. Nach dem Start auf Folie 5 (Leitfragen) schalten. Hilfe-Schnipsel bei Bedarf.");
// 5 Leitfragen (aus der Hauptteil-Stunde)
{
  const s = base("Vorwissen aktivieren · Weiterschreiben", "Worüber kann ich schreiben?", "Bleibt während des Schreibens stehen. Hilfe-Schnipsel zusätzlich bei Bedarf.");
  txt(s, [{ text: "1 ", options: { bold: true, color: RED } }, { text: "Wähle einen Baustein.   " }, { text: "2 ", options: { bold: true, color: RED } }, { text: "Beantworte die Leitfragen in Stichwörtern im Heft.   " }, { text: "3 ", options: { bold: true, color: RED } }, { text: "Mach daraus Sätze." }], { x: 0.6, y: 1.45, w: 12.1, h: 0.4, fontSize: 17, bold: true });
  H.BAUST.forEach(([name, qs], k) => {
    const x = 0.6 + (k % 2) * 6.15, y = 2.0 + Math.floor(k / 2) * 2.2;
    box(s, x, y, 5.95, 2.1, LIGHT, { line: "C9D3EA" });
    txt(s, name, { x: x + 0.25, y: y + 0.1, w: 5.5, h: 0.4, fontFace: HEAD, fontSize: 21, bold: true });
    txt(s, qs.map(([q]) => ({ text: q, options: { bullet: { code: "25B8" }, breakLine: true } })), { x: x + 0.25, y: y + 0.55, w: 5.55, h: 1.5, fontSize: 17, paraSpaceAfter: 2 });
  });
  txt(s, "Denk an die drei Merkmale: Teilüberschrift · Fachbegriff erklären · Beispiel oder Zahl", { x: 0.6, y: 6.45, w: 12.1, h: 0.35, fontSize: 15, italic: true, color: MUTED, align: "center" });
}
// 6 Merksatz Schluss
{
  const s = base("Informieren · Merksatz", "Merksatz: Der Schluss eines Sachtexts", "Kurz halten (2–3 Min.). Merksatz-Schnipsel austeilen (oberer Teil: Schluss) und einkleben. Wie bei Einleitung und Hauptteil: drei Merkmale als Vorgabe.");
  box(s, 0.6, 1.5, 12.1, 0.8, WHITE, { line: RED, lw: 3 });
  txt(s, D.KERN_S, { x: 0.9, y: 1.58, w: 11.6, h: 0.65, fontSize: 18, bold: true, valign: "middle" });
  D.MERK_S.forEach(([a, sub, , xs], i) => {
    const x = 0.6 + i * 4.1;
    box(s, x, 2.55, 3.85, 3.15, WHITE, { line: COLS[i], lw: 2.5 });
    num(s, i + 1, x + 0.2, 2.7, COLS[i], 0.45);
    txt(s, a, { x: x + 0.8, y: 2.68, w: 2.95, h: 0.75, fontSize: 17, bold: true, color: COLS[i], valign: "middle" });
    txt(s, sub, { x: x + 0.25, y: 3.5, w: 3.4, h: 0.35, fontSize: 14, italic: true, color: MUTED });
    txt(s, xs.join("\n"), { x: x + 0.25, y: 3.9, w: 3.45, h: 1.7, fontSize: 14 });
  });
  box(s, 0.6, 5.95, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Wofür? ", options: { bold: true, color: RED } }, { text: "Der Schluss bleibt im Kopf und zeigt: Der Text ist fertig.   " }, { text: "Test: ", options: { bold: true, color: RED } }, { text: "Steht im Schluss etwas Neues? Dann gehört es in den Hauptteil." }], { x: 0.85, y: 6.05, w: 11.7, h: 0.4, fontSize: 15 });
}
// 7 Beispiel Tischtennis
const musterS = (s, y, fs, h) => txt(s, D.MUSTER_S.teile.map(([x, k]) => ({ text: x, options: { color: COLS[k - 1], bold: k === 1 } })), { x: 0.6, y, w: 12.1, h, fontSize: fs });
{
  const s = base("Informieren · Beispiel", "So kann ein Schluss aussehen (Beispiel: Tischtennis)", "Nur kurz: Welche Farbe gehört zu welchem Merkmal? Dann sofort Schreibauftrag.");
  txt(s, D.MUSTER_S.titel, { x: 0.6, y: 1.5, w: 12.1, h: 0.5, fontFace: HEAD, fontSize: 24, bold: true });
  txt(s, D.MUSTER_S.einl, { x: 0.6, y: 2.05, w: 12.1, h: 0.4, fontSize: 16, italic: true, color: MUTED });
  musterS(s, 2.6, 22, 2.2);
  D.MERK_S.forEach(([a], i) => {
    box(s, 0.6 + i * 4.1, 5.15, 3.85, 0.6, WHITE, { line: COLS[i], lw: 2 });
    txt(s, `${i + 1}  ${a}`, { x: 0.6 + i * 4.1, y: 5.15, w: 3.85, h: 0.6, fontSize: 16, bold: true, color: COLS[i], align: "center", valign: "middle" });
  });
}
// 8 Schluss schreiben
uebung("Verarbeiten · Schreiben", "Schreibe den Schluss deines Sachtexts", [
  "Lies deine Einleitung noch einmal: Woran kannst du anknüpfen?",
  "Schreibe 2–3 Sätze ins Heft: zusammenfassen · Bogen zur Einleitung · Ausblick oder Tipp.",
  "Nutze die Satzanfänge auf dem Schnipsel. Schreibe im Präsens.",
], "12 Minuten · allein · Heft", "Herumgehen. Häufige Fehler: neue Informationen im Schluss · Meinung statt Ausblick („Judo ist der beste Sport“) · zu lang.", (s, y) => {
  txt(s, "Beispiel:", { x: 0.6, y, w: 2, h: 0.3, fontSize: 13, bold: true, color: MUTED });
  txt(s, D.MUSTER_S.teile.map(([x, k]) => ({ text: x, options: { color: COLS[k - 1] } })), { x: 0.6, y: y + 0.3, w: 12.1, h: 0.95, fontSize: 14 });
});
// 9 Teil 2
section(2, "Überarbeiten", "Partnerkorrektur · Sprachtraining: Verben als Substantive", RED);
// 10 Vier Fehlerarten (steht auch an der Tafel)
{
  const s = base("Verarbeiten · Partnerkorrektur", "Darauf achtet ihr: vier typische Fehler", "Die vier Fehlerarten stehen auch an der Tafel (bleiben bis zum Ende stehen). Kurz vorlesen, dann sofort tauschen.");
  D.FEHLER.forEach(([k, h, ex], i) => {
    const y = 1.55 + i * 1.12;
    box(s, 0.6, y, 12.1, 0.98, LIGHT, { line: "C9D3EA" });
    box(s, 0.8, y + 0.2, 0.6, 0.58, k === "Z" ? GREEN : RED, { r: 0.1 });
    txt(s, k, { x: 0.8, y: y + 0.2, w: 0.6, h: 0.58, fontSize: 22, bold: true, color: WHITE, align: "center", valign: "middle" });
    txt(s, h, { x: 1.65, y: y + 0.1, w: 10.8, h: 0.4, fontSize: 19, bold: true });
    txt(s, ex, { x: 1.65, y: y + 0.52, w: 10.8, h: 0.4, fontSize: 16, color: MUTED });
  });
  txt(s, "R = Rechtschreibung   ·   Z = Zeichensetzung", { x: 0.6, y: 6.15, w: 12.1, h: 0.4, fontSize: 16, bold: true, align: "center" });
}
// 11 Auftrag Partnerkorrektur
uebung("Verarbeiten · Partnerkorrektur", "Partnerkorrektur: Fehler finden", [
  "Tauscht die Hefte.",
  "Lies den Sachtext deines Partners. Achte nur auf die vier Fehler an der Tafel.",
  "Schreibe mit Bleistift R oder Z an den Rand der Zeile. Verbessere nicht selbst!",
  "Gebt die Hefte zurück. Suche die Fehler in den markierten Zeilen und verbessere mit Grün.",
], "6 Min. prüfen + 4 Min. verbessern · zu zweit, dann allein · Heft", "Warum nur am Rand markieren? Der Verfasser soll den Fehler selbst finden – so lernt er mehr. Bei Unsicherheit: Lehrkraft fragen, nicht raten. Zweifelsfälle mit ? am Rand.");
// 12 Entdecken Nominalisierung
{
  const s = base("Informieren · Sprachtraining", "Warum mal klein, mal groß?", "Stifte liegen. Kurz gemeinsam: Was steht vor dem großgeschriebenen Verb? Erwartung: beim, das → Signalwort. Erst danach Merksatz.");
  D.ENTDECKEN.forEach(([a, bb], i) => {
    const y = 1.7 + i * 2.0;
    box(s, 0.6, y, 12.1, 1.75, LIGHT);
    txt(s, [{ text: "klein:  ", options: { bold: true, color: MUTED } }, { text: a }], { x: 0.9, y: y + 0.15, w: 11.6, h: 0.6, fontSize: 21 });
    txt(s, [{ text: "groß:  ", options: { bold: true, color: RED } }, { text: bb }], { x: 0.9, y: y + 0.85, w: 11.6, h: 0.75, fontSize: 21 });
  });
  txt(s, "Was steht vor dem großgeschriebenen Verb?", { x: 0.6, y: 5.85, w: 12.1, h: 0.5, fontSize: 22, bold: true, color: RED, align: "center" });
}
// 13 Merksatz Nominalisierung
{
  const s = base("Informieren · Merksatz", "Merksatz: Verben als Substantive", "Merksatz-Schnipsel (unterer Teil) einkleben. Polnisch für S-PL: biegać → bieganie. Englisch: running.");
  box(s, 0.6, 1.5, 12.1, 0.95, WHITE, { line: RED, lw: 3 });
  txt(s, D.KERN_N, { x: 0.9, y: 1.58, w: 11.6, h: 0.8, fontSize: 18, bold: true, valign: "middle" });
  txt(s, "Signalwörter", { x: 0.6, y: 2.65, w: 6, h: 0.4, fontSize: 18, bold: true, color: NAVY });
  D.SIGNAL.forEach(([a, ex], i) => {
    const y = 3.1 + i * 0.68;
    num(s, i + 1, 0.6, y, NAVY, 0.42);
    txt(s, a, { x: 1.2, y: y + 0.03, w: 3.6, h: 0.4, fontSize: 18, bold: true });
    txt(s, ex, { x: 4.9, y: y + 0.03, w: 7.8, h: 0.4, fontSize: 18, color: RED });
  });
  box(s, 0.6, 5.95, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Wofür? ", options: { bold: true, color: RED } }, { text: "Typischer Fehler – auch in euren Texten. Englisch: running → das Laufen.   " }, { text: "Test: ", options: { bold: true, color: RED } }, { text: "Signalwort davor? → groß." }], { x: 0.85, y: 6.05, w: 11.7, h: 0.4, fontSize: 15 });
}
// 14 Ü1
{
  const s = base("Verarbeiten · Sprachtraining", "Ü1  Groß oder klein?", "Lösung auf der nächsten Folie. Wer fertig ist: Signalwort-Art dazuschreiben (Artikel, Präposition, …).");
  txt(s, [{ text: "1. ", options: { bold: true } }, { text: "Schreibe das Wort in Klammern richtig ins Heft.   " }, { text: "2. ", options: { bold: true } }, { text: "Bei Großschreibung: Schreibe das Signalwort dazu, z. B. a) Zocken (beim)." }], { x: 0.6, y: 1.45, w: 12.1, h: 0.7, fontSize: 17, bold: true, color: NAVY });
  D.UE1.forEach(([sz], i) => {
    const col = i % 2, row = Math.floor(i / 2);
    txt(s, [{ text: String.fromCharCode(97 + i) + ")  ", options: { bold: true, color: RED } }, { text: sz }], { x: 0.6 + col * 6.15, y: 2.35 + row * 0.9, w: 5.95, h: 0.8, fontSize: 18 });
  });
  zeitBox(s, "5 Minuten · allein · Heft");
}
// 15 Ü1 Lösung
{
  const s = base("Verarbeiten · Sprachtraining", "Ü1  Lösung – verbessert mit Grün", "Bei klein: kein Signalwort, das Verb ist das Prädikat des Satzes.");
  D.UE1.forEach(([sz, w, sig], i) => {
    const col = i % 2, row = Math.floor(i / 2);
    const big = !!sig;
    txt(s, [{ text: String.fromCharCode(97 + i) + ")  ", options: { bold: true, color: MUTED } }, { text: w, options: { bold: true, color: big ? RED : NAVY } }, { text: big ? `   (Signalwort: ${sig})` : "   (kein Signalwort → klein)", options: { color: MUTED } }], { x: 0.6 + col * 6.15, y: 1.7 + row * 1.0, w: 5.95, h: 0.8, fontSize: 19 });
  });
}
// 16 Ü2 Fehlertext
uebung("Verarbeiten · Sprachtraining", "Ü2  Fehlertext: ein Training in deiner Sportart", [
  "Lies den Text auf deinem Schnipsel. Fünf Verben sind falsch kleingeschrieben.",
  "Unterstreiche jeweils das Signalwort.",
  "Streiche das falsche Wort durch und schreibe es richtig darüber.",
], "7 Minuten · allein · Schnipsel (deine Sportart)", "Schnipsel nach Sportart austeilen (Judo, Handball, Gewichtheben). Gleicher Aufbau: Fehler 1–5 an denselben Stellen, je eine Falle (Verb ohne Signalwort bleibt klein).");
// 17 Ü2 Lösung (drei Fassungen nebeneinander)
{
  const s = base("Verarbeiten · Sprachtraining", "Ü2  Lösung – verbessert mit Grün", "Nacheinander aufdecken lassen: Wer nennt Fehler 1 mit Signalwort? Die anderen Sportarten prüfen in ihrer Spalte mit.");
  const sports = ["Judo", "Handball", "Gewichtheben"];
  sports.forEach((sp, c) => {
    const x = 0.6 + c * 4.1;
    txt(s, sp, { x, y: 1.5, w: 3.9, h: 0.45, fontFace: HEAD, fontSize: 20, bold: true });
    const errs = D.FT[sp].teile.filter((x) => Array.isArray(x) && x[1] !== null && x.length === 3);
    errs.forEach(([w, sig, r], i) => {
      txt(s, [{ text: `${i + 1}  `, options: { bold: true, color: MUTED } }, { text: sig + " ", options: { underline: true } }, { text: r, options: { bold: true, color: RED } }], { x, y: 2.05 + i * 0.62, w: 3.9, h: 0.5, fontSize: 18 });
    });
    txt(s, [{ text: "bleibt klein: ", options: { color: MUTED } }, { text: D.FT[sp].falle, options: { bold: true } }], { x, y: 5.25, w: 3.9, h: 0.45, fontSize: 16 });
  });
  txt(s, "Signalwörter: 1 mit dem · 2 beim · 3 Das · 4 Zum · 5 Adjektiv", { x: 0.6, y: 6.0, w: 12.1, h: 0.4, fontSize: 16, italic: true, color: MUTED, align: "center" });
}
// 18 * Ü3 Transfer
uebung("Verarbeiten · Sprachtraining", "* Ü3  Prüfe deinen eigenen Sachtext", [
  "Suche in deinem Sachtext Verben mit Signalwort davor (beim, zum, das …).",
  "Unterstreiche das Signalwort.",
  "Ist das Verb danach großgeschrieben? Wenn nicht: Verbessere mit Grün.",
], "* für Schnelle · allein · Heft", "Optional. Schließt den Kreis zur Partnerkorrektur.");
// 19 Zielcheck
{
  const s = base("Auswerten · Zielcheck", "Zielcheck", "Allein im Heft, dann mit der Lösung auf der nächsten Folie mit Grün verbessern. Herumgehen, notieren, wer noch Fehler hat.");
  D.ZC.forEach(([q], i) => {
    const y = 1.6 + i * 1.35;
    num(s, i + 1, 0.6, y, RED, 0.5);
    txt(s, q, { x: 1.35, y: y + 0.02, w: 11.3, h: 1.1, fontSize: 20, bold: true });
  });
  zeitBox(s, "5 Minuten · allein · Heft");
}
// 20 Zielcheck Lösung
{
  const s = base("Auswerten · Zielcheck", "Zielcheck: Lösung – Ziele erreicht?", "Mit Grün verbessern. Rückfrage an die Ziele (Folie 2). Wer bei 2 oder 3 noch Fehler hat: in der nächsten Stunde gezielt aufgreifen.");
  D.ZC.forEach(([, a], i) => {
    const y = 1.6 + i * 1.2;
    num(s, i + 1, 0.6, y, GREEN, 0.5);
    txt(s, a, { x: 1.35, y: y + 0.04, w: 11.3, h: 0.95, fontSize: 19 });
  });
  txt(s, [{ text: "Teil 1: ", options: { bold: true, color: NAVY } }, { text: D.Z1, options: { italic: true } }, { text: "\nTeil 2: ", options: { bold: true, color: RED } }, { text: D.Z2, options: { italic: true } }], { x: 0.6, y: 5.25, w: 12.1, h: 1.1, fontSize: 15 });
}
pres.writeFile({ fileName: __dirname + "/../Doppelstunde_Schluss_Sprachtraining.pptx" });
