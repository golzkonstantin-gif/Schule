// Präsentation Mo 21.12. (Doppelstunde): Gruppenpräsentationen „Weihnachten um 1800“
// Thematisch wie die Schleiermacher-Stunde (Tannengrün/Weinrot/Gold, Pergament), 27 pt, keine organisatorischen Floskeln,
// Zeitangaben bleiben; Beobachtungsauftrag für die Zuhörenden; Abschluss: These erörtern (mündlich, *).
const pptxgen = require("pptxgenjs");
const path = require("path");
const D = require("./daten_weihnachten");
const GREEN = "2F5D46", RED = "8E2C2C", GOLD = "B8913A", PAPER = "FBF6EC", PAPER2 = "F3EAD8", INK = "1F1A12", MUTED = "6B6355", WHITE = "FFFFFF";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;
const img = (n) => path.join(__dirname, "icons", n);

// Reihenfolge: erst der Rahmen (Ablauf), dann Essen und Lieder, zum Schluss die bewegten Teile
const REIHE = [1, 2, 5, 3, 4].map((n) => D.GRUPPEN.find((g) => g.nr === n));
const ZIEL = "Ich kann an den Präsentationen zeigen, wie das Bürgertum um 1800 Weihnachten feierte – und was davon bis heute geblieben ist.";

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Weihnachten um 1800 – Präsentationen";
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: FS, color: INK, margin: 0, valign: "top" }, o));
const rect = (s, x, y, w, h, fill, o = {}) => s.addShape(o.round ? pres.shapes.ROUNDED_RECTANGLE : pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.round ? 0.06 : undefined });
const goldRule = (s, y) => { s.addShape(pres.shapes.LINE, { x: 0.5, y, w: 12.33, h: 0, line: { color: GOLD, width: 1.5 } }); s.addShape(pres.shapes.LINE, { x: 0.5, y: y + 0.06, w: 12.33, h: 0, line: { color: GOLD, width: 0.75 } }); };
function base(title, opts = {}) {
  const s = pres.addSlide(); s.background = { color: PAPER };
  txt(s, title, { x: 0.5, y: 0.25, w: opts.time ? 10.0 : 12.3, h: 0.8, fontFace: HEAD, fontSize: 32, bold: true, color: GREEN, valign: "middle" });
  if (opts.time) { rect(s, 10.75, 0.33, 2.08, 0.62, RED, { round: true }); txt(s, opts.time, { x: 10.75, y: 0.33, w: 2.08, h: 0.62, bold: true, color: WHITE, align: "center", valign: "middle", fontSize: 22 }); }
  goldRule(s, 1.12);
  return s;
}

// 1 Titel
{
  const s = pres.addSlide(); s.background = { color: GREEN };
  txt(s, "PRÄSENTATIONEN · 21.12.", { x: 0.8, y: 0.9, w: 11.7, h: 0.5, bold: true, color: GOLD, fontSize: 20, charSpacing: 4 });
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 1.55, w: 11.7, h: 0, line: { color: GOLD, width: 2 } });
  txt(s, "Weihnachten um 1800", { x: 0.8, y: 1.8, w: 7.4, h: 1.9, fontFace: HEAD, fontSize: 50, bold: true, color: WHITE, valign: "middle" });
  txt(s, "Führt uns in eure Zeit", { x: 0.8, y: 3.85, w: 7.4, h: 0.8, fontFace: HEAD, italic: true, color: "E9DFC6", fontSize: 28 });
  s.addImage({ path: img("fraktur_1806.jpg"), x: 8.4, y: 2.0, w: 4.1, h: 4.1 * 611 / 1600 });
  txt(s, "Schleiermacher, Die Weihnachtsfeier (1806)", { x: 8.4, y: 2.0 + 4.1 * 611 / 1600 + 0.08, w: 4.1, h: 0.4, italic: true, color: "E9DFC6", fontSize: 15 });
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 6.6, w: 11.7, h: 0, line: { color: GOLD, width: 2 } });
  txt(s, "Deutsch · Klasse 11", { x: 0.8, y: 6.75, w: 11.7, h: 0.45, color: "C9D6CC", fontSize: 18 });
  s.addNotes("Bereitlegen: Bewertungsraster je Gruppe (5 Seiten), Uhr/Timer. Technik der Gruppen vorab testen. Seitentafel: Ziel und Reihenfolge der Gruppen.");
}
// 2 Ziel und Ablauf
{
  const s = base("Heute");
  rect(s, 0.5, 1.4, 12.33, 1.35, WHITE, { line: GOLD, lw: 1.5 });
  txt(s, [{ text: "Ziel  ", options: { bold: true, color: RED } }, { text: ZIEL }], { x: 0.8, y: 1.45, w: 11.8, h: 1.25, valign: "middle", fontSize: 24 });
  const zeilen = [["Rückblick: die Feier von 1806", "5 Min."], ...REIHE.map((g) => ["Gruppe " + g.nr + ": " + g.titel, "je 14 Min."]), ["* These erörtern", "5 Min."]];
  zeilen.forEach(([a, z], i) => {
    const y = 2.95 + i * 0.58;
    txt(s, a, { x: 0.8, y, w: 9.6, h: 0.55, valign: "middle", fontSize: 23, color: a.startsWith("*") ? MUTED : INK, bold: a.startsWith("Gruppe") });
    txt(s, z, { x: 10.5, y, w: 2.3, h: 0.55, valign: "middle", align: "right", fontSize: 20, color: MUTED });
  });
  s.addNotes("Reihenfolge begründet: zuerst der Ablauf (Rahmen des Festes), dann Essen und Lieder, zum Schluss Spiele und Tänze (Bewegung). Je Gruppe: höchstens 8 Min. Vortrag + 6 Min. Erleben, dazu Rückfragen. Wird es eng, entfällt die Erörterung (*).");
}
// 3 Rückblick: Maßstab 1806
{
  const s = base("Rückblick: die Feier von 1806", { time: "5 Min." });
  txt(s, "Nennt Merkmale der Bescherung bei Schleiermacher – und ordnet sie ein.", { x: 0.5, y: 1.45, w: 12.3, h: 1.0, bold: true, color: GREEN });
  ["Feier zu Hause", "Hausfrau gestaltet", "enger Kreis", "Gabenplatz und Überraschung", "Süßes als Luxus", "Gefühl vor Gaben"].forEach((m, i) => {
    const x = 0.5 + (i % 3) * 4.15, y = 2.7 + Math.floor(i / 3) * 1.5;
    rect(s, x, y, 3.95, 1.25, i % 2 ? PAPER2 : WHITE, { line: GOLD, lw: 0.75 });
    txt(s, m, { x: x + 0.2, y, w: 3.55, h: 1.25, align: "center", valign: "middle", fontSize: 24 });
  });
  txt(s, "So genau wie Schleiermacher sollen uns heute alle Gruppen in ihre Zeit führen.", { x: 0.5, y: 5.9, w: 12.3, h: 0.9, italic: true, color: RED, fontSize: 24 });
  s.addNotes("Erst mündlich sammeln, dann die Kästen zeigen. Bürgerliche Werte dazu: Privatheit, Familie und Freundschaft, Gefühl, Bildung, Ordnung, Rolle der Hausfrau, Wohlstand.");
}
// Kriterien für den Vortrag (Einzelnote, 40 Punkte)
{
  const s = base("Bewertung: Einzelnote, 40 Punkte");
  D.KRIT.forEach(([k, v], i) => {
    const y = 1.45 + i * 1.12;
    rect(s, 0.5, y, 12.33, 1.0, i % 2 ? PAPER2 : WHITE, { line: PAPER2 });
    txt(s, k, { x: 0.7, y, w: 4.2, h: 1.0, bold: true, color: GREEN, valign: "middle", fontSize: 22 });
    txt(s, v, { x: 5.0, y, w: 6.6, h: 1.0, valign: "middle", fontSize: 20 });
    txt(s, "10", { x: 11.7, y, w: 0.95, h: 1.0, bold: true, color: RED, align: "right", valign: "middle" });
  });
  rect(s, 0.5, 6.0, 12.33, 1.05, WHITE, { line: RED, lw: 2 });
  txt(s, [{ text: "Deckel: ", options: { bold: true, color: RED } }, { text: "Ohne historische Vorlage (gekaufte Kekse, beliebiger Tanz, Spiel ohne Quelle) bei „Gemeinsam erleben“ höchstens 3 Punkte." }], { x: 0.8, y: 6.0, w: 11.8, h: 1.05, valign: "middle", fontSize: 21 });
  s.addNotes("Bewertet wird der eigene Teil; jede/r spricht mindestens 2 Minuten. Nach jeder Gruppe eine Rückfrage an jede Person zum eigenen Teil. Bewertungsraster je Gruppe liegt bereit.");
}
// 4 Beobachtungsauftrag
{
  const s = base("Beobachtungsauftrag");
  txt(s, "Haltet zu jeder Gruppe fest:", { x: 0.5, y: 1.5, w: 12.3, h: 0.7, bold: true, color: GREEN });
  [["1", "Welche Quelle von um 1800 zeigt die Gruppe?"], ["2", "Welches Merkmal der Feier von 1806 findet ihr wieder – und welcher bürgerliche Wert steckt darin?"], ["3", "Was ist heute anders?"]].forEach(([n, a], i) => {
    const y = 2.4 + i * 1.35;
    rect(s, 0.5, y, 0.95, 1.15, GREEN);
    txt(s, n, { x: 0.5, y, w: 0.95, h: 1.15, fontFace: HEAD, bold: true, color: PAPER, align: "center", valign: "middle" });
    rect(s, 1.45, y, 11.38, 1.15, WHITE, { line: PAPER2 });
    txt(s, a, { x: 1.75, y, w: 10.9, h: 1.15, valign: "middle", fontSize: 25 });
  });
  txt(s, "Eure Notizen braucht ihr am Ende für die Erörterung.", { x: 0.5, y: 6.55, w: 12.3, h: 0.6, italic: true, color: MUTED, fontSize: 22 });
  s.addNotes("Aufgabenverständnis kurz sichern: „Was haltet ihr zu jeder Gruppe fest?“ – Tabelle im Heft: Gruppe · Quelle · Merkmal/Wert · heute.");
}
// Gruppen
REIHE.forEach((g, i) => {
  const s = pres.addSlide(); s.background = { color: PAPER };
  rect(s, 0, 0, 4.2, 7.5, GREEN);
  txt(s, String(i + 1) + " / 5", { x: 0.5, y: 0.6, w: 3.2, h: 0.5, color: GOLD, bold: true, fontSize: 20, charSpacing: 3 });
  s.addImage({ path: img(g.icon + ".png"), x: 1.3, y: 1.7, w: 1.6, h: 1.6 });
  txt(s, "Gruppe " + g.nr, { x: 0.5, y: 3.7, w: 3.2, h: 0.7, fontFace: HEAD, bold: true, color: WHITE, align: "center", fontSize: 30 });
  txt(s, g.titel, { x: 4.8, y: 1.3, w: 8.0, h: 1.6, fontFace: HEAD, bold: true, color: GREEN, fontSize: 44, valign: "middle" });
  s.addShape(pres.shapes.LINE, { x: 4.8, y: 3.05, w: 8.0, h: 0, line: { color: GOLD, width: 1.5 } });
  [["Vortrag", "≤ 8 Min."], ["Gemeinsam erleben", "≤ 6 Min."]].forEach(([a, z], j) => {
    const y = 3.45 + j * 0.95;
    rect(s, 4.8, y, 8.0, 0.8, j ? PAPER2 : WHITE, { line: PAPER2 });
    txt(s, a, { x: 5.1, y, w: 5.5, h: 0.8, valign: "middle", fontSize: 25 });
    txt(s, z, { x: 10.6, y, w: 2.0, h: 0.8, valign: "middle", align: "right", bold: true, color: RED, fontSize: 25 });
  });
  txt(s, "Quelle · Merkmal von 1806 · heute anders?", { x: 4.8, y: 5.6, w: 8.0, h: 0.6, italic: true, color: MUTED, fontSize: 22 });
  s.addNotes("Bewertungsraster Gruppe " + g.nr + " bereitlegen, Zeit stoppen (Vortrag / Erleben). Mögliche Rückfragen zum eigenen Teil: " + g.fragen.map((f, k) => (k + 1) + ") " + f).join(" ") + " Deckel beachten: Erleben ohne historische Vorlage höchstens 3 Punkte.");
});
// Abschluss: These erörtern (*)
{
  const s = base("* Zum Schluss", { time: "5 Min." });
  rect(s, 0.5, 1.6, 12.33, 2.2, WHITE, { line: GOLD, lw: 2 });
  txt(s, [{ text: "ERÖRTERN", options: { bold: true, color: GOLD, fontSize: 20, charSpacing: 3, breakLine: true } }, { text: "„Unser heutiges Weihnachten wurde um 1800 erfunden.“", options: { fontFace: HEAD, fontSize: 32, bold: true, color: GREEN } }], { x: 0.9, y: 1.7, w: 11.6, h: 2.0, valign: "middle" });
  txt(s, "Stützt euch auf eure Notizen zu den fünf Gruppen.", { x: 0.5, y: 4.2, w: 12.3, h: 0.7, color: MUTED, italic: true, fontSize: 24 });
  s.addNotes("Mündlich: je ein Argument dafür und dagegen aus den Präsentationen sammeln, dann ein begründetes Urteil. Erwartung: Dafür – Familienfest, Bescherung, Baum, Lieder, Gebäck entstehen oder verbreiten sich im Bürgertum um 1800. Dagegen – das christliche Fest und viele Bräuche sind älter; allgemein verbreitet erst im 19. Jh.; heute stark kommerziell. Urteil: Nicht das Fest, aber seine Form als Familienfest wurde um 1800 geprägt.");
}
// Ausblick
{
  const s = pres.addSlide(); s.background = { color: GREEN };
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 1.6, w: 11.7, h: 0, line: { color: GOLD, width: 2 } });
  txt(s, "Frohe Weihnachten!", { x: 0.8, y: 2.0, w: 11.7, h: 1.3, fontFace: HEAD, fontSize: 54, bold: true, color: WHITE });
  txt(s, [{ text: "Im Januar: ", options: { bold: true, color: GOLD } }, { text: "Heinrich von Kleist, „Michael Kohlhaas“ – bitte das Buch mitbringen." }], { x: 0.8, y: 3.7, w: 11.7, h: 1.2, color: "E9DFC6", fontSize: 26 });
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 6.6, w: 11.7, h: 0, line: { color: GOLD, width: 2 } });
  s.addNotes("Lektüre: Reclam XL Nr. 16144 oder gelbe Reclam-Ausgabe (seitengleich); noch nicht vorauslesen.");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Weihnachten_1800", "Praesentation_21-12_Gruppen.pptx") });
