// Präsentation Mo 14.12. (Doppelstunde): Klausurrückgabe – Vorträge – Weihnachten um 1800 – Gruppenauftrag 21.12.
// 16:9, 27 pt; Verlaufsfolien bei echten Phasenwechseln; Oberstufe: keine „Fertig?“-Hinweise, kein Muster (Zusammenfassung ist bekannt)
const pptxgen = require("pptxgenjs");
const path = require("path");
const D = require("./daten_weihnachten");
const icon = (n) => path.join(__dirname, "icons", n + ".png");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", WHITE = "FFFFFF", RED = "D9534F", GOLD = "E8A33D", GOLDL = "FDF3E3", GREEN = "2E9E6B", GREENL = "EEF7F1";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Weihnachten um 1800";
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: FS, color: NAVY, margin: 0, valign: "top" }, o));
const rect = (s, x, y, w, h, fill, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.r ?? 0.08 });
function base(title, opts = {}) {
  const s = pres.addSlide(); s.background = { color: WHITE };
  rect(s, 0, 0, 13.333, 1.0, NAVY, { r: 0 });
  let x = 0.5;
  if (opts.icon) { s.addImage({ path: icon(opts.icon), x: 0.45, y: 0.17, w: 0.66, h: 0.66 }); x = 1.3; }
  txt(s, title, { x, y: 0, w: 10.0 - x, h: 1.0, fontFace: HEAD, fontSize: 30, bold: true, color: WHITE, valign: "middle" });
  if (opts.time) { rect(s, 10.4, 0.15, 2.6, 0.7, RED, { r: 0.12 }); txt(s, opts.time, { x: 10.4, y: 0.15, w: 2.6, h: 0.7, bold: true, color: WHITE, align: "center", valign: "middle" }); }
  return s;
}
function verlauf(aktiv, gelenk, notes) {
  const s = base("Wo stehen wir?");
  D.VERLAUF.forEach(([inhalt, zeit], i) => {
    const y = 1.2 + i * 0.72;
    const ist = i === aktiv, fertig = i < aktiv;
    rect(s, 0.5, y, 12.3, 0.62, ist ? GOLDL : (fertig ? WHITE : LIGHT), { line: ist ? GOLD : "D5DCEC", lw: ist ? 2.5 : 0.75 });
    txt(s, fertig ? "✓" : String(i + 1), { x: 0.7, y, w: 0.6, h: 0.62, bold: true, color: fertig ? GREEN : RED, valign: "middle" });
    txt(s, inhalt, { x: 1.35, y, w: 9.3, h: 0.62, valign: "middle", bold: ist, color: fertig ? MUTED : NAVY });
    txt(s, zeit, { x: 10.6, y, w: 2.0, h: 0.62, valign: "middle", align: "right", color: MUTED });
  });
  txt(s, gelenk, { x: 0.5, y: 5.65, w: 12.3, h: 1.6, italic: true, color: "2B3550" });
  s.addNotes("Gelenkstelle – wörtlich sagen: " + gelenk + (notes ? " " + notes : ""));
}
const AV = " AUFGABENVERSTÄNDNIS vor dem Start: Eine Schülerin/einen Schüler fragen: „Was macht ihr als Erstes? Was steht am Ende im Heft?“ – Rückfragen klären, erst dann starten.";
const liste = (arr, o = {}) => arr.map((x, i) => ({ text: x, options: Object.assign({ breakLine: i < arr.length - 1, paraSpaceAfter: o.space ?? 6 }, o.opt || {}) }));

// 1 Titel
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  s.addImage({ path: icon("baum"), x: 0.8, y: 1.1, w: 1.0, h: 1.0 });
  txt(s, "Weihnachten um 1800", { x: 0.8, y: 2.3, w: 11.7, h: 1.2, fontFace: HEAD, fontSize: 46, bold: true, color: WHITE });
  txt(s, "Klausurrückgabe · Vorträge · Schleiermachers „Weihnachtsfeier“ · Gruppen für den 21.12.", { x: 0.8, y: 3.5, w: 11.7, h: 1.0, italic: true, color: "DCE3F5" });
  txt(s, "Deutsch · Klasse 11", { x: 0.8, y: 6.5, w: 11.7, h: 0.5, color: "B9C6E8" });
  s.addNotes("Bereitlegen: Klausuren, Bewertungsbögen Stadtwache und Arzt, Textblatt (18×), Auftragsblatt (18×), Gruppenkarten, Zusatzquelle Schleiermacher (für Gruppen 1 und 5), Tablets. Seitentafel: Ziele und Ablauf.");
}
// 2 Überblick
{
  const s = base("Heute: vier Teile");
  [["Teil 1 · Klausurrückgabe", "10 Min.", "Ich verstehe die Korrekturzeichen und weiß, woran ich arbeiten muss.", "stift"],
   ["Teil 2 · Vorträge", "20 Min.", "Wir schließen die Rallye ab: Stadtwache und Arzt.", "praes"],
   ["Teil 3 · Weihnachten um 1800", "37 Min.", D.ZIEL3, "baum"],
   ["Teil 4 · Gruppen für den 21.12.", "20 Min.", D.ZIEL4, "gruppe"]].forEach(([k, z, ziel, ic], i) => {
    const y = 1.15 + i * 1.48;
    rect(s, 0.5, y, 12.3, 1.4, i === 2 ? GOLDL : (i % 2 ? LIGHT2 : LIGHT), { line: i === 2 ? GOLD : "D5DCEC", lw: i === 2 ? 2 : 0.75 });
    s.addImage({ path: icon(ic), x: 0.7, y: y + 0.12, w: 0.5, h: 0.5 });
    txt(s, k, { x: 1.4, y: y + 0.07, w: 8.5, h: 0.6, fontFace: HEAD, bold: true, valign: "middle", fontSize: 24 });
    txt(s, z, { x: 10.3, y: y + 0.07, w: 2.3, h: 0.6, align: "right", valign: "middle", color: MUTED, fontSize: 24 });
    txt(s, ziel, { x: 0.7, y: y + 0.66, w: 11.9, h: 0.7, valign: "top", fontSize: 20, bold: i === 2 });
  });
  s.addNotes("Ziele und Ablauf auch an der Seitentafel. Schwerpunkt der Stunde (Teil 3): WISSEN – wie das Bürgertum um 1800 Weihnachten feierte und welche Werte sich darin zeigen. Kein Zielcheck in dieser Stunde; die Besprechung von A2 prüft das Ziel. Teil 4 schafft die Grundlage für die Präsentationen am 21.12.");
}
// Teil 1
verlauf(0, "Ihr bekommt heute eure Klausuren zurück. Damit ihr eure Korrektur lesen könnt, schauen wir zuerst auf die Korrekturzeichen.");
function kzFolie(titel, arr, sub) {
  const s = base(titel, { icon: "stift" });
  txt(s, sub, { x: 0.5, y: 1.1, w: 12.3, h: 0.5, italic: true, color: MUTED, fontSize: 22 });
  const half = Math.ceil(arr.length / 2), rh = Math.min(0.72, 5.5 / half);
  arr.forEach(([z, b], i) => {
    const col = i < half ? 0 : 1, r = i % half;
    const x = 0.5 + col * 6.25, y = 1.65 + r * rh;
    rect(s, x, y + 0.04, 1.25, rh - 0.1, r % 2 ? LIGHT : LIGHT2);
    txt(s, z, { x, y: y + 0.04, w: 1.25, h: rh - 0.1, bold: true, color: RED, align: "center", valign: "middle", fontSize: 24 });
    txt(s, b, { x: x + 1.4, y: y + 0.04, w: 4.75, h: rh - 0.1, valign: "middle", fontSize: 21 });
  });
  return s;
}
kzFolie("Korrekturzeichen: Inhalt und Argumentation", D.KZ_INHALT, "Verstehen und Argumentieren – fachliche Kompetenz").addNotes("Kurz erläutern, nicht vorlesen: Welche Zeichen kamen in dieser Klausur am häufigsten vor? (Lehrkraft nennt 2–3 typische Beispiele mündlich.)");
kzFolie("Korrekturzeichen: Sprache und Form", D.KZ_SPRACHE, "sprachliche Korrektheit · Ausdruck · lesefreundliche Form").addNotes("Klausuren austeilen, 5 Minuten Zeit zum Lesen. Rückfragen zur Bewertung einzeln nach der Stunde. Danach: „Klausuren weg – jetzt hören wir die letzten beiden Vorträge.“");
// Teil 2
verlauf(1, "Klausuren sind weggepackt. Jetzt schließen wir die Rallye ab: Stadtwache und Arzt. Achtet darauf, was um 1790 anders war als heute – das brauchen wir gleich wieder.");
{
  const s = base("Die letzten Präsentationen", { icon: "praes", time: "je 3 Min." });
  [["8", "wache", "Stadtwache am Tor"], ["9", "arzt", "Arzt"]].forEach(([nr, ic, n], i) => {
    const y = 1.5 + i * 1.0;
    rect(s, 0.5, y, 6.1, 0.85, i ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    s.addImage({ path: icon(ic), x: 0.7, y: y + 0.15, w: 0.55, h: 0.55 });
    txt(s, [{ text: nr + "  ", options: { color: RED, bold: true } }, { text: n, options: { bold: true } }], { x: 1.45, y, w: 5.0, h: 0.85, valign: "middle" });
  });
  rect(s, 6.9, 1.5, 5.9, 2.3, LIGHT2);
  txt(s, [{ text: "Alle anderen", options: { bold: true, breakLine: true } }, { text: "notieren: Was war damals anders als heute?" }], { x: 7.15, y: 1.65, w: 5.4, h: 2.0 });
  rect(s, 6.9, 4.0, 5.9, 2.3, "FCEDEC", { line: RED, lw: 1.5 });
  txt(s, [{ text: "Nach jedem Vortrag", options: { bold: true, color: RED, breakLine: true } }, { text: "eine Frage zum Inhalt und eine zu den Quellen." }], { x: 7.15, y: 4.15, w: 5.4, h: 2.0 });
  rect(s, 0.5, 4.0, 6.1, 2.3, GOLDL, { line: GOLD, lw: 1.5 });
  txt(s, [{ text: "Lektüre „Michael Kohlhaas“", options: { bold: true, breakLine: true } }, { text: "Wir beginnen im Januar. Bitte das Buch bis dahin besorgen – noch nicht vorauslesen." }], { x: 0.75, y: 4.15, w: 5.6, h: 2.0, fontSize: 24 });
  s.addNotes("Bewertung mit dem Bewertungsraster (Bögen Stadtwache, Arzt): je 10 Punkte Inhalt, Sprache, Flüssigkeit, Interaktion; danach an jeden einzeln eine Verständnis- und eine Quellenfrage. Hinweis Lektüre: Start verschoben auf Januar.");
}
// Teil 3 – Einstieg und gemeinsames Lesen
verlauf(2, "Die Rallye ist abgeschlossen. Ihr wisst, wie die Menschen um 1790 lebten und wer zum Bürgertum gehörte. Jetzt schauen wir, wie dieses Bürgertum ein Fest feierte, das wir alle kennen.");
{
  const s = base("Weihnachten – heute", { icon: "baum", time: "1 Min." });
  txt(s, "Notiere drei Dinge, die für dich heute zu Weihnachten gehören.", { x: 0.5, y: 1.4, w: 12.3, h: 1.2, bold: true });
  [0, 1, 2].forEach((i) => { rect(s, 0.5 + i * 4.15, 2.9, 3.95, 1.6, LIGHT, { line: "D5DCEC", lw: 0.75 }); txt(s, String(i + 1), { x: 0.75 + i * 4.15, y: 3.0, w: 1, h: 0.6, bold: true, color: RED }); });
  rect(s, 0.5, 5.0, 12.3, 1.5, LIGHT2);
  txt(s, "Wie war das um 1800 – ausgerechnet bei den Bürgern, die wir gerade kennengelernt haben?", { x: 0.8, y: 5.0, w: 11.8, h: 1.5, valign: "middle", italic: true });
  s.addNotes("Allein, 1 Minute, Stichworte ins Heft. Dann 5–6 Nennungen sammeln, Lehrkraft schreibt links an die Tafel unter „heute“ (z. B. Baum, Geschenke, Familie, Essen, Gottesdienst, Lieder, Wunschliste, Konsum). Nicht kommentieren – wird beim Lesen von Absatz 5 und im Zusatz wieder gebraucht.");
}
{
  const s = base("Gemeinsam lesen", { icon: "buch", time: "9 Min." });
  txt(s, [{ text: D.TITEL, options: { bold: true, breakLine: true } }, { text: D.AUTOR + " · " + D.JAHR, options: { italic: true, color: MUTED, fontSize: 20 } }], { x: 0.5, y: 1.1, w: 12.3, h: 1.0, fontSize: 24 });
  txt(s, "Wir lesen reihum je einen Absatz. Nach jedem Absatz: Was ist die Kernaussage – in einem Satz?", { x: 0.5, y: 2.05, w: 12.3, h: 0.95 });
  [1, 2, 3, 4, 5].forEach((a, i) => {
    const y = 3.1 + i * 0.75;
    rect(s, 0.5, y, 12.3, 0.65, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    txt(s, "(" + a + ")", { x: 0.7, y, w: 0.8, h: 0.65, bold: true, color: RED, valign: "middle", fontSize: 24 });
    txt(s, D.absZ(a), { x: 1.5, y, w: 2.0, h: 0.65, color: MUTED, valign: "middle", fontSize: 20 });
  });
  s.addNotes("Textblatt austeilen. Reihum vorlesen lassen (je Absatz eine Person). Nach jedem Absatz: „Kernaussage in einem Satz?“ – Stichprobe, Lehrkraft schreibt in die Tafelmitte. Erwartung: " + D.KERN.map((k, i) => "(" + (i + 1) + ") " + k).join(" ") + " Thema am Ende erfragen: „Worum geht es im ganzen Text?“");
}
// Operatoren + Aufgaben
verlauf(3, "Aus euren Kernaussagen steht das Gerüst des Textes an der Tafel. Bevor ihr schreibt, klären wir, was die Operatoren genau verlangen. Am Ende stehen im Heft eine Zusammenfassung und eine Erläuterung.");
{
  const s = base("Was verlangt der Operator?", { icon: "fragen", time: "4 Min." });
  D.OPERATOREN.forEach((o, i) => {
    const y = 1.35 + i * 1.65;
    rect(s, 0.5, y, 12.3, 1.45, i === 2 ? GOLDL : LIGHT2, { line: i === 2 ? GOLD : "D5DCEC", lw: i === 2 ? 1.5 : 0.75 });
    txt(s, [{ text: o.op, options: { bold: true, breakLine: true } }, { text: o.afb + (i === 2 ? " · Zusatz" : ""), options: { color: MUTED, fontSize: 20 } }], { x: 0.8, y, w: 4.0, h: 1.45, valign: "middle" });
    txt(s, "Was gehört dazu? Was nicht?", { x: 5.0, y, w: 7.6, h: 1.45, valign: "middle", italic: true, color: MUTED });
  });
  s.addNotes("Erst fragen, dann aufdecken (nächste Folie): „Was verlangt ‚zusammenfassen‘? Was ist der Unterschied zu ‚erläutern‘? Was muss beim ‚erörtern‘ am Ende stehen?“ – zwei bis drei Antworten je Operator, dann die nächste Folie.");
}
{
  const s = base("Das verlangen die Operatoren", { icon: "tipp" });
  D.OPERATOREN.forEach((o, i) => {
    const y = 1.2 + i * 1.95;
    rect(s, 0.5, y, 12.3, 1.8, i === 2 ? GOLDL : LIGHT2, { line: i === 2 ? GOLD : "D5DCEC", lw: i === 2 ? 1.5 : 0.75 });
    txt(s, [{ text: o.op, options: { bold: true, breakLine: true } }, { text: o.afb, options: { color: MUTED, fontSize: 20 } }], { x: 0.8, y, w: 3.0, h: 1.8, valign: "middle" });
    txt(s, [{ text: "✓ ", options: { color: GREEN, bold: true } }, { text: o.soll, options: { breakLine: true } }, { text: "✗ ", options: { color: RED, bold: true } }, { text: o.nicht, options: { color: MUTED } }], { x: 3.9, y: y + 0.1, w: 8.7, h: 1.6, valign: "middle", fontSize: 21, paraSpaceAfter: 4 });
  });
  s.addNotes("Nach der Operatorenliste für das Abitur (sinngemäß). Kurz am Text zeigen: Erläutern heißt Stelle (Zeile) + Erklärung, wie sie die These stützt.");
}
{
  const s = base("Aufgaben", { icon: "auftrag", time: "13 Min." });
  txt(s, "allein, im Heft", { x: 0.5, y: 1.1, w: 5, h: 0.5, italic: true, color: MUTED, fontSize: 22 });
  txt(s, [{ text: "A1  ", options: { bold: true, color: RED } }, { text: D.A1, options: { breakLine: true } }, { text: " ", options: { fontSize: 10, breakLine: true } }, { text: "A2  ", options: { bold: true, color: RED } }, { text: D.A2 }], { x: 0.6, y: 1.7, w: 12.1, h: 3.4, paraSpaceAfter: 6 });
  rect(s, 0.5, 5.2, 12.3, 1.6, GOLDL, { line: GOLD, lw: 1.5 });
  txt(s, D.ZUSATZ, { x: 0.8, y: 5.2, w: 11.8, h: 1.6, valign: "middle", fontSize: 23 });
  s.addNotes("Ansage: „Jetzt arbeitet ihr allein. Die Aufgaben stehen hier.“" + AV + " Hinweis: Für A1 hilft das Gerüst an der Tafel – aber in eigenen, verbundenen Sätzen. Herumgehen: A2 – Stelle mit Zeile UND Erklärung? Nach 11 Minuten: „Noch zwei Minuten – beendet euer zweites Beispiel.“");
}
// Besprechung
verlauf(4, "Ihr habt zusammengefasst und erläutert. Jetzt prüfen wir beides: Zwei lesen vor, alle vergleichen mit der Lösung und verbessern mit Grün.");
{
  const s = base("A1 – so könnte es aussehen", { icon: "check" });
  rect(s, 0.5, 1.2, 12.3, 5.0, GREENL, { line: GREEN, lw: 1.5 });
  txt(s, D.EH_A1, { x: 0.8, y: 1.35, w: 11.8, h: 4.75, fontSize: 23, align: "justify" });
  txt(s, "Vergleicht und verbessert mit Grün: TATTE vollständig? alle fünf Absätze? eigene Worte, Präsens, keine Wertung?", { x: 0.5, y: 6.35, w: 12.3, h: 0.9, bold: true, color: GREEN, fontSize: 22 });
  s.addNotes("Erst eine Schülerin/einen Schüler vorlesen lassen, Rückmeldung der Klasse am Operator („Ist das eine Zusammenfassung? Was fehlt?“), dann aufdecken.");
}
{
  const s = base("A2 – so könnte es aussehen", { icon: "check" });
  txt(s, [{ text: "These: ", options: { bold: true, color: "9A5B00" } }, { text: D.THESE }], { x: 0.5, y: 1.1, w: 12.3, h: 0.7, fontSize: 22 });
  D.EH_A2.slice(0, 3).forEach(([k, e, s1, s2], i) => {
    const y = 1.85 + i * 1.6;
    rect(s, 0.5, y, 12.3, 1.45, GREENL, { line: GREEN, lw: 1.2 });
    txt(s, [{ text: k + " (" + D.Z(s1, s2) + "): ", options: { bold: true } }, { text: e }], { x: 0.75, y, w: 11.8, h: 1.45, valign: "middle", fontSize: 20 });
  });
  txt(s, "Auch richtig: Bildung (Hausmusik, " + D.Z(D.EH_A2[3][2], D.EH_A2[3][3]) + "), Abgrenzung nach unten (" + D.Z(D.EH_A2[4][2], D.EH_A2[4][3]) + ").", { x: 0.5, y: 6.7, w: 12.3, h: 0.6, color: MUTED, fontSize: 20 });
  s.addNotes("Je ein Beispiel vorlesen lassen; Klasse prüft am Operator: Stelle mit Zeile + Erklärung, wie sie die These stützt? Zusatz (Erörterung): nur kurz würdigen, Erwartung im Tafelskript. Zurück zum Ziel: „Könnt ihr zusammenfassen, wie das Bürgertum feierte, und erläutern, dass die Feier bürgerliche Werte umsetzt?“");
}
// Teil 4 Gruppen
verlauf(5, "Ihr wisst jetzt, wie das Bürgertum um 1800 feierte. Am 21.12. zeigt ihr das ganz konkret: zum Probieren, Spielen, Tanzen und Singen. Heute wählt ihr euer Thema und plant, wer was macht.");
{
  const s = base("Präsentationen am 21.12.", { icon: "gruppe", time: "Wahl" });
  D.GRUPPEN.forEach((g, i) => {
    const y = 1.2 + i * 0.95;
    rect(s, 0.5, y, 8.3, 0.82, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    s.addImage({ path: icon(g.icon), x: 0.7, y: y + 0.14, w: 0.54, h: 0.54 });
    txt(s, [{ text: g.nr + "  ", options: { color: RED, bold: true } }, { text: g.titel, options: { bold: true } }], { x: 1.45, y, w: 7.2, h: 0.82, valign: "middle" });
  });
  rect(s, 9.1, 1.2, 3.7, 4.62, LIGHT2);
  txt(s, liste(["3–4 pro Gruppe", "ihr wählt selbst", "Namen an die Tafel"], { space: 14, opt: { bullet: true } }), { x: 9.35, y: 1.45, w: 3.3, h: 4.2 });
  txt(s, "Jede und jeder bekommt eine Einzelnote.", { x: 0.5, y: 6.2, w: 12.3, h: 0.7, bold: true, color: RED });
  s.addNotes("18 SuS: dreimal 4, zweimal 3. Themen an die Tafel, SuS tragen sich ein (höchstens 4 je Thema). Bei Gedränge: kurz verhandeln lassen, sonst Los. Dann Auftragsblatt und Gruppenkarte austeilen.");
}
{
  const s = base("Was am 21.12. gilt", { icon: "auftrag" });
  const R = [
    ["Zeit", "höchstens 8 Min. Vortrag + 6 Min. Mitmachen"],
    ["Jede und jeder", "spricht mindestens 2 Min. über einen eigenen Teil"],
    ["Konkret", "ein Beispiel zum Probieren, Spielen, Tanzen oder Singen"],
    ["Bezug zu 1800", "anders als heute? Bürgertum oder Volk? Schleiermacher?"],
    ["Quellen", "mindestens zwei; KI nur zum Suchen, alles prüfen"],
  ];
  R.forEach(([k, v], i) => {
    const y = 1.2 + i * 1.08;
    rect(s, 0.5, y, 3.4, 0.95, LIGHT2);
    txt(s, k, { x: 0.7, y, w: 3.1, h: 0.95, bold: true, valign: "middle", fontSize: 24 });
    txt(s, v, { x: 4.15, y, w: 8.6, h: 0.95, valign: "middle", fontSize: 24 });
  });
  txt(s, "Gebäck nur mit Zutatenliste (Allergien!).", { x: 0.5, y: 6.7, w: 12.3, h: 0.6, bold: true, color: RED, fontSize: 24 });
  s.addNotes("Steht ausführlich auf dem Auftragsblatt. Termine: heute Wahl und Start, Do 17.12. Recherche und Probe im Unterricht, Mo 21.12. (Doppelstunde) Präsentationen.");
}
{
  const s = base("Bewertung: Einzelnote", { icon: "check" });
  D.KRIT.forEach(([k, v], i) => {
    const y = 1.2 + i * 1.3;
    rect(s, 0.5, y, 12.3, 1.18, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    txt(s, k, { x: 0.7, y, w: 3.5, h: 1.18, bold: true, valign: "middle", fontSize: 23 });
    txt(s, v, { x: 4.35, y, w: 7.0, h: 1.18, valign: "middle", fontSize: 21 });
    txt(s, "10", { x: 11.3, y, w: 1.3, h: 1.18, bold: true, color: RED, align: "right", valign: "middle" });
  });
  txt(s, "Gesamt: 40 Punkte – das Raster steht auf eurem Auftragsblatt.", { x: 0.5, y: 6.5, w: 12.3, h: 0.7, bold: true, fontSize: 24 });
  s.addNotes("Gleiche Struktur wie bei den Rallye-Vorträgen (4 × 10 Punkte), angepasst auf das Mitmach-Element. Rückfrage an jeden zum eigenen Teil.");
}
{
  const s = base("Jetzt in der Gruppe", { icon: "laptop", time: "bis Ende" });
  txt(s, "in der Gruppe, Tablets, Gruppenkarte", { x: 0.5, y: 1.1, w: 8, h: 0.5, italic: true, color: MUTED, fontSize: 22 });
  txt(s, ["Lest eure Gruppenkarte und verteilt die Leitfragen: Jede und jeder übernimmt einen eigenen Teil.", "Tragt die Aufteilung in die Tabelle „Wer macht was?“ ein.", "Beginnt mit der Recherche und notiert jede Quelle sofort.", "Legt fest, was ihr bis Donnerstag mitbringt."].map((x, i) => ({ text: (i + 1) + ". " + x, options: { breakLine: i < 3, paraSpaceAfter: 10 } })), { x: 0.6, y: 1.7, w: 12.1, h: 4.4 });
  rect(s, 0.5, 6.1, 12.3, 0.95, GOLDL, { line: GOLD, lw: 1.5 });
  txt(s, "Am Donnerstag: weitere Recherchezeit und Probe.", { x: 0.8, y: 6.1, w: 11.8, h: 0.95, valign: "middle", bold: true });
  s.addNotes("Ansage: „Jetzt arbeitet ihr in eurer Gruppe.“" + AV.replace("Was steht am Ende im Heft?", "Was steht am Ende auf eurer Karte?") + " Herumgehen: Ist jede Person einem eigenen Teil zugeordnet (Einzelnote)? Hat die Essensgruppe ein Rezept? Haben Tanz- und Liedgruppe Musik/Text im Blick?");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Weihnachten_1800", "Praesentation_Weihnachten_1800.pptx") });
