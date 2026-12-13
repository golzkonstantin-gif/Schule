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
  s.addNotes("Bereitlegen: Klausuren, Bewertungsbögen Stadtwache und Arzt, Textblatt (18×), Auftragsblatt und Gruppenkarten, Tablets. Seitentafel: Ziele und Ablauf.");
}
// 2 Überblick
{
  const s = base("Heute: vier Teile");
  [["Teil 1 · Klausurrückgabe", "15 Min.", "Ich verstehe die Korrekturzeichen und weiß, woran ich arbeiten muss.", "stift"],
   ["Teil 2 · Vorträge", "20 Min.", "Wir schließen die Rallye ab: Stadtwache und Arzt.", "praes"],
   ["Teil 3 · Weihnachten um 1800", "35 Min.", D.ZIEL3, "baum"],
   ["Teil 4 · Gruppen für den 21.12.", "15 Min.", D.ZIEL4, "gruppe"]].forEach(([k, z, ziel, ic], i) => {
    const y = 1.15 + i * 1.48;
    rect(s, 0.5, y, 12.3, 1.4, i === 2 ? GOLDL : (i % 2 ? LIGHT2 : LIGHT), { line: i === 2 ? GOLD : "D5DCEC", lw: i === 2 ? 2 : 0.75 });
    s.addImage({ path: icon(ic), x: 0.7, y: y + 0.12, w: 0.5, h: 0.5 });
    txt(s, k, { x: 1.4, y: y + 0.07, w: 8.5, h: 0.6, fontFace: HEAD, bold: true, valign: "middle", fontSize: 24 });
    txt(s, z, { x: 10.3, y: y + 0.07, w: 2.3, h: 0.6, align: "right", valign: "middle", color: MUTED, fontSize: 24 });
    txt(s, ziel, { x: 0.7, y: y + 0.66, w: 11.9, h: 0.7, valign: "top", fontSize: 20, bold: i === 2 });
  });
  s.addNotes("Ziele und Ablauf auch an der Seitentafel. Schwerpunkt der Stunde (Teil 3): WISSEN – Weihnachtsfeier des Bildungsbürgertums um 1800, Vergleich mit heute. Teil 4 schafft die Grundlage für die Präsentationen am 21.12.");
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
// Teil 3 – Einstieg
verlauf(2, "Die Rallye ist abgeschlossen. Ihr wisst, wie die Menschen um 1790 lebten und wer zum Bürgertum gehörte. Jetzt schauen wir, wie dieses Bürgertum ein Fest feierte, das wir alle kennen.");
{
  const s = base("Weihnachten – heute", { icon: "baum", time: "1 Min." });
  txt(s, "Notiere drei Dinge, die für dich heute zu Weihnachten gehören.", { x: 0.5, y: 1.4, w: 12.3, h: 1.2, bold: true });
  [0, 1, 2].forEach((i) => { rect(s, 0.5 + i * 4.15, 2.9, 3.95, 1.6, LIGHT, { line: "D5DCEC", lw: 0.75 }); txt(s, String(i + 1), { x: 0.75 + i * 4.15, y: 3.0, w: 1, h: 0.6, bold: true, color: RED }); });
  rect(s, 0.5, 5.0, 12.3, 1.5, LIGHT2);
  txt(s, "Wie war das um 1800 – ausgerechnet bei den Bürgern, die wir gerade kennengelernt haben?", { x: 0.8, y: 5.0, w: 11.8, h: 1.5, valign: "middle", italic: true });
  s.addNotes("Allein, 1 Minute, Stichworte ins Heft. Dann 5–6 Nennungen sammeln, Lehrkraft schreibt links an die Tafel unter „heute“ (z. B. Baum, Geschenke, Familie, Essen, Kirche/Gottesdienst, Lieder, Wunschliste, Ferien, Konsum). Nicht kommentieren – wird im Zielcheck gebraucht.");
}
{
  const s = base("Um 1800: ein neues Fest", { icon: "buch", time: "4 Min." });
  txt(s, [{ text: "Friedrich Schleiermacher (1768–1834)", options: { bold: true, breakLine: true } }, { text: "evangelischer Theologe und Philosoph in Berlin", options: { color: MUTED } }], { x: 0.5, y: 1.3, w: 7.6, h: 1.3 });
  txt(s, [{ text: "„Die Weihnachtsfeier“ (1806)", options: { bold: true, breakLine: true } }, { text: "Freunde aus dem Bildungsbürgertum feiern gemeinsam Heiligabend.", options: {} }], { x: 0.5, y: 2.75, w: 7.6, h: 1.6 });
  rect(s, 8.5, 1.3, 4.3, 5.2, LIGHT2);
  txt(s, [{ text: "Wer feiert mit?", options: { bold: true, breakLine: true, fontSize: 22 } },
    ...liste(["Ernestine und Eduard (Gastgeber) mit Tochter Sofie", "Agnes und Ernst mit zwei Söhnen", "Friederike", "Caroline und Leonhardt", "später: Josef"], { space: 8, opt: { bullet: true, fontSize: 20 } })], { x: 8.75, y: 1.45, w: 3.85, h: 4.9 });
  rect(s, 0.5, 4.6, 7.6, 1.9, GOLDL, { line: GOLD, lw: 1.5 });
  txt(s, [{ text: "Gemeinsam lesen: ", options: { bold: true } }, { text: "Z. 1–12 (Text oben)." , options: { breakLine: true } }, { text: "Worum geht es in dem Buch?", options: { italic: true } }], { x: 0.8, y: 4.7, w: 7.1, h: 1.7, valign: "middle" });
  s.addNotes("Textblatt austeilen. Lehrkraft liest Z. 1–12 vor, alle lesen mit. Thema erfragen (Stichprobe, nicht vorgeben): Erwartung – die häusliche Weihnachtsfeier des Bildungsbürgertums entsteht um 1800; Schleiermacher stellt sie in einem Gespräch unter Freunden dar und prägt damit, wie bis heute gefeiert wird. An die Tafel (Mitte, oben): Thema in einem Satz.");
}
// Reihenarbeit
verlauf(3, "Wir kennen jetzt das Thema und die Figuren. Jede Reihe erschließt einen Teil der Feier. Am Ende stehen im Heft eure Zusammenfassung und zwei Belege zu einer These.");
{
  const s = base("Reihenarbeit: Die Weihnachtsfeier", { icon: "buch", time: "12 Min." });
  txt(s, "allein, Textblatt und Heft", { x: 0.5, y: 1.1, w: 5, h: 0.5, italic: true, color: MUTED, fontSize: 22 });
  [[1, "Die Bescherung"], [2, "Erziehung, Frömmigkeit, Kunst"], [3, "Was Weihnachten bedeutet"]].forEach(([r, n], i) => {
    const x = 0.5 + i * 4.15;
    rect(s, x, 1.65, 3.95, 0.95, i === 1 ? LIGHT2 : LIGHT, { line: "D5DCEC", lw: 0.75 });
    txt(s, [{ text: "Reihe " + r + " · " + D.bereich(r), options: { bold: true, breakLine: true, fontSize: 20, color: RED } }, { text: n, options: { fontSize: 20 } }], { x: x + 0.2, y: 1.7, w: 3.6, h: 0.85, valign: "middle" });
  });
  txt(s, D.AUFTRAG().map((x, i) => ({ text: (i + 1) + ". " + x, options: { breakLine: i < 2, paraSpaceAfter: 8 } })), { x: 0.6, y: 2.85, w: 12.1, h: 3.1 });
  rect(s, 0.5, 6.05, 12.3, 0.9, GOLDL, { line: GOLD, lw: 1.5 });
  txt(s, D.ZUSATZ, { x: 0.75, y: 6.05, w: 11.8, h: 0.9, valign: "middle", fontSize: 22 });
  s.addNotes("Ansage: „Jetzt arbeitet ihr allein. Jede Reihe liest nur ihren Abschnitt.“ Reihen von der Lehrkraft aus festlegen (z. B. Fenster = 1, Mitte = 2, Wand = 3)." + AV + " Kein Muster: Zusammenfassen ist bekannt. Herumgehen: Zusammenfassungen ohne Wertung, im Präsens; bei der These auf „erläutern“ achten (Textstelle + Zeile + Erklärung, wie sie die These stützt). Nach 10 Minuten: „Noch zwei Minuten – beendet euren zweiten Beleg.“");
}
// Sicherung + Zielcheck
verlauf(4, "Jede Reihe kennt jetzt ihren Teil. Jetzt setzen wir die Feier zusammen: Die Reihen tragen vor, alle notieren mit. Danach vergleicht ihr die Feier um 1800 mit eurem Weihnachten.");
{
  const s = base("Sicherung: die Feier im Zusammenhang", { time: "10 Min." });
  rect(s, 0.5, 1.2, 12.3, 1.0, GOLDL, { line: GOLD, lw: 2 });
  txt(s, [{ text: "These: ", options: { bold: true, color: "9A5B00" } }, { text: D.THESE }], { x: 0.8, y: 1.2, w: 11.8, h: 1.0, valign: "middle" });
  [[1, "Die Bescherung"], [2, "Erziehung, Frömmigkeit, Kunst"], [3, "Was Weihnachten bedeutet"]].forEach(([r, n], i) => {
    const x = 0.5 + i * 4.15;
    rect(s, x, 2.4, 3.95, 2.75, LIGHT2, { line: "D5DCEC", lw: 0.75 });
    txt(s, [{ text: "Reihe " + r, options: { bold: true, breakLine: true } }, { text: n, options: { fontSize: 20, color: MUTED } }], { x: x + 0.2, y: 2.5, w: 3.6, h: 1.0 });
    txt(s, "Belege (Zeile)", { x: x + 0.2, y: 3.7, w: 3.6, h: 0.5, italic: true, color: MUTED, fontSize: 20 });
  });
  rect(s, 0.5, 5.35, 12.3, 1.35, "FCEDEC", { line: RED, lw: 1.5 });
  txt(s, [{ text: "Alle: ", options: { bold: true, color: RED } }, { text: "Notiert zu den anderen beiden Abschnitten je drei Stichpunkte." }], { x: 0.8, y: 5.35, w: 11.8, h: 1.35, valign: "middle" });
  s.addNotes("Ablauf: Je Reihe trägt eine Person ihre Zusammenfassung vor (Stichprobe), eine zweite ergänzt; alle anderen notieren Stichpunkte. Danach je Reihe ein bis zwei Belege zur These – Lehrkraft schreibt Stelle + Zeile in die Spalte. Zum Schluss: „Stimmt die These?“ → Religion ja, Kirche nein (Zusatz). Erwartungshorizont im Tafelskript.");
}
{
  const s = base("Zielcheck: um 1800 und heute", { icon: "check", time: "7 Min." });
  txt(s, "allein, im Heft", { x: 0.5, y: 1.1, w: 5, h: 0.5, italic: true, color: MUTED, fontSize: 22 });
  txt(s, D.ZIELCHECK, { x: 0.5, y: 1.65, w: 12.3, h: 1.9, bold: true });
  txt(s, D.ZIELCHECK_HILFE, { x: 0.5, y: 3.6, w: 12.3, h: 0.8, color: MUTED, fontSize: 22 });
  rect(s, 0.5, 4.7, 12.3, 1.3, GOLDL, { line: GOLD, lw: 1.5 });
  txt(s, [{ text: "Zusatz: ", options: { bold: true, color: "9A5B00" } }, { text: D.ZUSATZ_AFB3 }], { x: 0.8, y: 4.7, w: 11.8, h: 1.3, valign: "middle" });
  s.addNotes("Ansage: „Jetzt schreibt ihr allein. Nutzt die Tafel: links heute, rechts um 1800.“" + AV + " Danach Lösungsfolie, Selbstkontrolle mit Grün. Wer keinen echten Vergleich (Gemeinsamkeit UND Unterschied) schafft, wird am Donnerstag in der Wiederholung aufgegriffen.");
}
{
  const s = base("Zielcheck – so könnte es aussehen", { icon: "check" });
  rect(s, 0.5, 1.2, 12.3, 4.95, GREENL, { line: GREEN, lw: 1.5 });
  txt(s, "Wie bei Schleiermacher ist Weihnachten heute in vielen Familien vor allem ein Fest zu Hause: Familie und Freunde feiern gemeinsam, die Kirche spielt bei der Feier selbst keine Rolle (" + D.Z("Der freundliche Saal", "die Feier auszurichten") + "). Anders ist dagegen der Blick auf die Geschenke. Bei Schleiermacher zählt die Absicht, den anderen zu erfreuen; jeder rät, wer sein Geschenk ausgesucht hat (" + D.Z("Der Wert der Geschenke", "Absicht zu erfreuen darin liegt") + "). Heute stehen oft Wunschlisten, Gutscheine und der Preis im Vordergrund. Außerdem verstehen die Figuren die Freude als religiöses Gefühl, während Weihnachten heute für viele ein Familienfest ohne Glauben ist.", { x: 0.8, y: 1.4, w: 11.8, h: 4.7, fontSize: 25, align: "justify" });
  txt(s, "Vergleicht und verbessert mit Grün: Gemeinsamkeit und Unterschied genannt? Beides am Text belegt?", { x: 0.5, y: 6.3, w: 12.3, h: 0.9, bold: true, color: GREEN, fontSize: 23 });
  s.addNotes("Andere Gesichtspunkte (Musik, Rollen von Frau und Mann, Kinder, Bildung) sind ebenso richtig, wenn Gemeinsamkeit bzw. Unterschied klar benannt und mit dem Text belegt sind. Zurück zum Ziel: „Könnt ihr die Feier um 1800 zusammenfassen und mit heute vergleichen?“");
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
