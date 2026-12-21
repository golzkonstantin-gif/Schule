// Jeopardy Deutsch 7A: Titel · Spielregeln · Spielfeld (klickbar) · je Feld Aufgabe + Lösung · Finale · Siegerehrung
// Navigation: Feld anklicken → Aufgabe · „Lösung zeigen“ → Lösung · „Zum Spielfeld“ → zurück. Punkte notiert die Lehrkraft an der Tafel.
const pptxgen = require("pptxgenjs");
const D = require(process.env.DATA || "./jeopardy_daten.js"); // DATA=./jeopardy_schwer_daten.js für die schwere Fassung
const TITEL = D.TITEL || "Deutsch-Jeopardy", DATEI = D.DATEI || "Jeopardy_Deutsch_7A";
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = TITEL;
const NAVY = "1E2761", NAVY2 = "24306E", MUTED = "5B6B8C", ICE = "CADCFC", WHITE = "FFFFFF", GOLD = "F2C14E", LIGHT = "F4F7FD", GREEN = "2E9E6B";
const HEAD = "Cambria", BODY = "Calibri";
const VAL = [100, 200, 300, 400, 500];
const BOARD = 3, FINAL = 4 + 2 * 25, iQ = (c, v) => 4 + 2 * (c * 5 + v);
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: 16, color: NAVY, margin: 0, valign: "top" }, o));
function darkBg(s) {
  s.background = { color: NAVY };
  s.addShape(pres.shapes.OVAL, { x: 10.6, y: -1.6, w: 4.6, h: 4.6, fill: { color: NAVY2 }, line: { type: "none" } });
  s.addShape(pres.shapes.OVAL, { x: -1.5, y: 4.6, w: 4.0, h: 4.0, fill: { color: NAVY2 }, line: { type: "none" } });
}
// klickbarer Knopf (ganze Fläche verlinkt)
function button(s, label, slide, x, y, w = 3.0, h = 0.6, fill = GOLD, color = NAVY) {
  s.addText(label, { shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.1, x, y, w, h, fill: { color: fill }, line: { type: "none" }, fontFace: BODY, fontSize: 18, bold: true, color, align: "center", valign: "middle", hyperlink: { slide, tooltip: label } });
}

// 1 Titel
{
  const s = pres.addSlide();
  darkBg(s);
  txt(s, D.KICKER || "DEUTSCH 7A · WIEDERHOLUNG", { x: 0.9, y: 2.0, w: 11, h: 0.4, fontSize: 14, color: ICE, charSpacing: 2 });
  txt(s, TITEL, { x: 0.9, y: 2.5, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 50, bold: true, color: WHITE });
  txt(s, D.KAT.map((k) => k.name).join(" · "), { x: 0.9, y: 3.65, w: 11.5, h: 0.5, fontSize: 22, italic: true, color: ICE });
  button(s, "Zu den Spielregeln", 2, 0.9, 4.6, 3.4);
  s.addNotes("Vorbereitung: Klasse in 4 Teams einteilen (gemischt). Jedes Team braucht ein Blatt Papier als Antwortblatt und einen Stift. An der Tafel eine Punktetabelle mit den Teamnamen.");
}
// 2 Spielregeln
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  txt(s, "SPIELREGELN", { x: 0.6, y: 0.4, w: 9, h: 0.3, fontSize: 12, color: MUTED, charSpacing: 2 });
  txt(s, "So wird gespielt", { x: 0.6, y: 0.72, w: 12, h: 0.7, fontFace: HEAD, fontSize: 32, bold: true });
  ["Ihr spielt in 4 Teams. Jedes Team hat ein Antwortblatt.", "Ein Team wählt eine Kategorie und eine Punktzahl. Reihum ist jedes Team einmal dran.", "Alle Teams lösen jede Aufgabe: Ihr beratet leise und schreibt die Antwort auf. Zeit: " + (D.ZEIT || 30) + " Sekunden.", "„Stifte hoch!“ – Dann zeigt jedes Team sein Blatt.", "Jedes Team mit richtiger Antwort bekommt die Punkte. Steht „Begründe“ in der Aufgabe, zählt die Antwort nur mit Begründung.", "Zum Schluss gibt es ein Finale: Dort setzt ihr eure Punkte ein."].forEach((r, i) => {
    const y = 1.6 + i * 0.78;
    s.addShape(pres.shapes.OVAL, { x: 0.6, y, w: 0.5, h: 0.5, fill: { color: NAVY }, line: { type: "none" } });
    txt(s, String(i + 1), { x: 0.6, y, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: WHITE, align: "center", valign: "middle" });
    txt(s, r, { x: 1.3, y: y + 0.05, w: 11.4, h: 0.7, fontSize: 20, bold: i === 2 });
  });
  button(s, "Zum Spielfeld", BOARD, 9.7, 6.4);
  s.addNotes("Ansage: „Stifte liegen. Ihr hört nur zu.“ Regeln vorlesen. Wichtig: Alle Teams schreiben bei JEDER Aufgabe mit – nicht nur das Team, das gewählt hat. Wer reinruft, bekommt für diese Aufgabe keine Punkte.");
}
// 3 Spielfeld
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  txt(s, TITEL, { x: 0.5, y: 0.2, w: 8, h: 0.55, fontFace: HEAD, fontSize: 26, bold: true, color: WHITE });
  const x0 = 0.5, cw = 2.42, gap = 0.08, y0 = 0.95;
  D.KAT.forEach((k, c) => {
    const x = x0 + c * (cw + gap);
    s.addText(k.name, { shape: pres.shapes.RECTANGLE, x, y: y0, w: cw, h: 0.8, fill: { color: k.col }, line: { type: "none" }, fontFace: HEAD, fontSize: 18, bold: true, color: WHITE, align: "center", valign: "middle" });
    VAL.forEach((v, i) => {
      s.addText(String(v), { shape: pres.shapes.RECTANGLE, x, y: y0 + 0.9 + i * 1.0, w: cw, h: 0.92, fill: { color: NAVY2 }, line: { color: k.col, width: 1.5 }, fontFace: HEAD, fontSize: 30, bold: true, color: GOLD, align: "center", valign: "middle", hyperlink: { slide: iQ(c, i), tooltip: `${k.name} ${v}` } });
    });
  });
  button(s, "Finale ★", FINAL, 9.95, 0.2, 2.6, 0.55);
  s.addNotes("Feld anklicken → Aufgabe. Benutzte Felder an der Tafel abhaken (z. B. kleines Raster neben der Punktetabelle). Reihenfolge der Teams: 1 → 2 → 3 → 4 → 1 …");
}
// Aufgaben und Lösungen
D.KAT.forEach((k, c) => k.q.forEach(([a, l, e], i) => {
  const kick = `${k.name.toUpperCase()} · ${VAL[i]} PUNKTE`;
  const sq = pres.addSlide();
  sq.background = { color: WHITE };
  sq.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.22, fill: { color: k.col }, line: { type: "none" } });
  txt(sq, kick, { x: 0.6, y: 0.5, w: 10, h: 0.35, fontSize: 14, bold: true, color: k.col, charSpacing: 2 });
  txt(sq, a, { x: 0.8, y: 1.5, w: 11.7, h: 3.4, fontFace: HEAD, fontSize: a.length > 90 ? 34 : 40, bold: true, valign: "middle", align: "center" });
  sq.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.35, w: 6.4, h: 0.6, fill: { color: LIGHT }, line: { type: "none" }, rectRadius: 0.08 });
  txt(sq, [{ text: (D.ZEIT || 30) + " Sekunden · ", options: { bold: true } }, { text: "alle Teams schreiben · dann „Stifte hoch!“" }], { x: 0.85, y: 5.45, w: 6.0, h: 0.4, fontSize: 17 });
  button(sq, "Lösung zeigen", iQ(c, i) + 1, 9.7, 5.35);
  sq.addNotes(`Lösung: ${l}\n${e}`);
  const sl = pres.addSlide();
  sl.background = { color: WHITE };
  sl.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.22, fill: { color: k.col }, line: { type: "none" } });
  txt(sl, kick + " · LÖSUNG", { x: 0.6, y: 0.5, w: 10, h: 0.35, fontSize: 14, bold: true, color: k.col, charSpacing: 2 });
  txt(sl, a, { x: 0.8, y: 1.05, w: 11.7, h: 1.2, fontSize: 20, italic: true, color: MUTED, align: "center", valign: "middle" });
  txt(sl, l, { x: 0.8, y: 2.35, w: 11.7, h: 1.9, fontFace: HEAD, fontSize: l.length > 70 ? 30 : 38, bold: true, color: GREEN, align: "center", valign: "middle" });
  txt(sl, e, { x: 1.3, y: 4.35, w: 10.7, h: 0.8, fontSize: 19, color: NAVY, align: "center", valign: "middle" });
  button(sl, "Zum Spielfeld", BOARD, 9.7, 5.35);
  sl.addNotes(`Punkte an alle Teams mit richtiger Antwort${a.includes("Begründe") ? " (nur mit Begründung)" : ""}. Kurz nachfragen: „Warum?“ – ein Team erklärt die Regel.`);
}));
// Finale: Einsatz → Aufgabe → Lösung
{
  const s = pres.addSlide();
  darkBg(s);
  txt(s, "FINALE ★", { x: 0.9, y: 1.4, w: 11, h: 0.4, fontSize: 16, bold: true, color: GOLD, charSpacing: 3 });
  txt(s, "Setzt eure Punkte!", { x: 0.9, y: 1.9, w: 11.5, h: 0.9, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE });
  txt(s, [{ text: "Jedes Team schreibt auf sein Blatt, wie viele Punkte es setzt (0 bis alle eigenen Punkte).", options: { breakLine: true } }, { text: "Richtig → Einsatz dazu · falsch → Einsatz weg.", options: { breakLine: true, bold: true } }, { text: "Die Aufgabe kommt erst, wenn alle Einsätze notiert sind." }], { x: 0.9, y: 3.1, w: 11.5, h: 1.8, fontSize: 22, color: ICE, paraSpaceAfter: 8 });
  button(s, "Zur Finalaufgabe", FINAL + 1, 0.9, 5.4, 3.4);
  s.addNotes("Einsätze an der Tafel notieren, bevor die Aufgabe gezeigt wird.");
}
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.22, fill: { color: GOLD }, line: { type: "none" } });
  txt(s, "FINALE ★", { x: 0.6, y: 0.5, w: 10, h: 0.35, fontSize: 14, bold: true, color: "B8860B", charSpacing: 2 });
  txt(s, D.FINALE.aufgabe, { x: 0.8, y: 1.4, w: 11.7, h: 3.0, fontFace: HEAD, fontSize: 34, bold: true, align: "center", valign: "middle" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 5.35, w: 6.4, h: 0.6, fill: { color: LIGHT }, line: { type: "none" }, rectRadius: 0.08 });
  txt(s, [{ text: "2 Minuten · ", options: { bold: true } }, { text: "alle Teams schreiben · dann „Stifte hoch!“" }], { x: 0.85, y: 5.45, w: 6.0, h: 0.4, fontSize: 17 });
  button(s, "Lösung zeigen", FINAL + 2, 9.7, 5.35);
  s.addNotes("Jedes Team liest seinen Satz vor. Die Klasse prüft mit den vier Kriterien (nächste Folie).");
}
{
  const s = pres.addSlide();
  s.background = { color: WHITE };
  s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 13.33, h: 0.22, fill: { color: GOLD }, line: { type: "none" } });
  txt(s, "FINALE ★ · SO PRÜFT IHR", { x: 0.6, y: 0.5, w: 10, h: 0.35, fontSize: 14, bold: true, color: "B8860B", charSpacing: 2 });
  D.FINALE.kriterien.forEach((k, i) => {
    const y = 1.2 + i * 0.75;
    txt(s, "✓", { x: 0.8, y, w: 0.5, h: 0.5, fontSize: 26, bold: true, color: GREEN });
    txt(s, k, { x: 1.4, y: y + 0.05, w: 11, h: 0.5, fontSize: 24, bold: true });
  });
  txt(s, [{ text: (D.FINALE.label || "Beispiel") + ": ", options: { bold: true, color: GREEN } }, { text: D.FINALE.beispiel }], { x: 0.8, y: 4.4, w: 11.7, h: 0.7, fontSize: 24, align: "center", valign: "middle" });
  button(s, "Siegerehrung", FINAL + 3, 9.7, 5.6);
  s.addNotes(D.FINALE.notiz || `Beispiel: ${D.FINALE.beispiel} – Alle vier Kriterien erfüllt → richtig.`);
}
{
  const s = pres.addSlide();
  darkBg(s);
  txt(s, "Glückwunsch!", { x: 0.9, y: 2.4, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 54, bold: true, color: GOLD });
  txt(s, "Welches Team hat die meisten Punkte?", { x: 0.9, y: 3.6, w: 11.5, h: 0.6, fontSize: 26, color: WHITE });
  button(s, "Zurück zum Spielfeld", BOARD, 0.9, 4.7, 3.6);
  s.addNotes("Kurz auswerten: Welche Kategorie war am schwersten? Das greife ich in der nächsten Stunde auf.");
}
// Links nur auf der ganzen Fläche (Form), nicht zusätzlich auf dem Text – sonst färbt PowerPoint die Zahlen als Link (blau, unterstrichen).
const JSZip = require("jszip");
pres.write({ outputType: "nodebuffer" }).then(async (buf) => {
  const zip = await JSZip.loadAsync(buf);
  for (const name of Object.keys(zip.files).filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))) {
    const xml = await zip.file(name).async("string");
    zip.file(name, xml.replace(/<a:hlinkClick[^>]*[^\/]>[\s\S]*?<\/a:hlinkClick>/g, "").replace(/ u="sng"/g, ""));
  }
  require("fs").writeFileSync(__dirname + "/../" + DATEI + ".pptx", await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
});
