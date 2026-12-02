// Präsentation „Was ist das für ein Mensch?“ – Kleist-Einstieg, Deutsch 11, Do 3.12. (45 Min., Hospitation), 16:9, 27 pt
// Bis zur Auflösung (Folie 6) fällt der Name Kleist nicht.
const pptxgen = require("pptxgenjs");
const path = require("path");
const D = require("./daten_kleist");
const icon = (n) => path.join(__dirname, "icons", n + ".png");

const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", WHITE = "FFFFFF";
const RED = "D9534F", GOLD = "E8A33D", GOLDL = "FDF3E3", GREEN = "2E9E6B", GREENL = "EEF7F1";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Was ist das für ein Mensch?";

const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: FS, color: NAVY, margin: 0, valign: "top" }, o));
const rect = (s, x, y, w, h, fill, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.r ?? 0.08 });
function base(title, opts = {}) {
  const s = pres.addSlide();
  s.background = { color: WHITE };
  rect(s, 0, 0, 13.333, 1.0, NAVY, { r: 0 });
  let x = 0.5;
  if (opts.icon) { s.addImage({ path: icon(opts.icon), x: 0.45, y: 0.17, w: 0.66, h: 0.66 }); x = 1.3; }
  txt(s, title, { x, y: 0, w: 10.3 - x, h: 1.0, fontFace: HEAD, fontSize: 30, bold: true, color: WHITE, valign: "middle" });
  if (opts.time) { rect(s, 10.7, 0.15, 2.3, 0.7, RED, { r: 0.12 }); txt(s, opts.time, { x: 10.7, y: 0.15, w: 2.3, h: 0.7, bold: true, color: WHITE, align: "center", valign: "middle" }); }
  return s;
}
function aufgabe(titel, schritte, zeit, form, notes, muster, o = {}) {
  const s = base(titel, { time: zeit, icon: o.icon });
  txt(s, form, { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  txt(s, schritte.map((x, i) => ({ text: (i + 1) + ". " + x, options: { breakLine: i < schritte.length - 1, paraSpaceAfter: 6 } })), { x: 0.6, y: 1.6, w: 12.1, h: muster.top - 1.7 });
  const y = muster.top, h = 6.75 - muster.top;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 12.3, h, fill: { color: "FFF8EC" }, line: { color: GOLD, width: 2 } });
  txt(s, "Muster", { x: 0.7, y: y + 0.08, w: 3, h: 0.5, bold: true, color: GOLD });
  txt(s, muster.runs, { x: 0.8, y: y + 0.55, w: 11.8, h: h - 0.65, valign: "top", paraSpaceAfter: 4 });
  txt(s, o.fertig || "Fertig? Stift hinlegen.", { x: 0.5, y: 6.85, w: 12.3, h: 0.5, bold: true, color: GREEN, align: "right" });
  if (notes) s.addNotes(notes);
  return s;
}

// 1 Titel
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  s.addImage({ path: icon("brief"), x: 0.8, y: 1.2, w: 1.0, h: 1.0 });
  txt(s, "Was ist das für ein Mensch?", { x: 0.8, y: 2.5, w: 11.7, h: 1.2, fontFace: HEAD, fontSize: 48, bold: true, color: WHITE });
  txt(s, "Ein Brief aus dem Jahr 1811", { x: 0.8, y: 3.7, w: 11.7, h: 0.7, italic: true, color: "DCE3F5" });
  txt(s, "Deutsch · Klasse 11", { x: 0.8, y: 6.5, w: 11.7, h: 0.5, color: "B9C6E8" });
  s.addNotes("Arbeitsblatt (Brief) liegt umgedreht auf den Tischen, Tablets bleiben zu. Ziel und Ablauf an der Seitentafel. Anknüpfen an Montag: „Am Ende der Rallye habe ich euch angekündigt: Ihr lernt jemanden kennen, der 1777 in Frankfurt (Oder) geboren wurde. Heute ist es so weit – aber zuerst lernt ihr ihn nur durch einen Brief kennen.“");
}
// 2 Heute + Ziel
{
  const s = base("Heute");
  const V = [["Rückblick: Frankfurt (Oder) um 1790", "3 Min."], ["Ein Brief aus dem Jahr 1811", "10 Min."], ["Mini-Rallye: Stationen seines Lebens", "13 Min."], ["Sicherung und Zielcheck", "15 Min."]];
  V.forEach(([inhalt, zeit], i) => {
    const y = 1.2 + i * 0.86;
    rect(s, 0.5, y, 12.3, 0.76, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    txt(s, String(i + 1), { x: 0.75, y, w: 0.6, h: 0.76, bold: true, color: RED, valign: "middle" });
    txt(s, inhalt, { x: 1.4, y, w: 9.2, h: 0.76, valign: "middle" });
    txt(s, zeit, { x: 10.6, y, w: 2.0, h: 0.76, valign: "middle", align: "right", color: MUTED });
  });
  rect(s, 0.5, 4.85, 12.3, 1.75, LIGHT2);
  txt(s, [{ text: "Ziel: ", options: { color: RED } }, { text: D.ZIEL_ANONYM }], { x: 0.8, y: 4.85, w: 11.8, h: 1.75, valign: "middle", bold: true });
  s.addNotes("Ziel vorlesen. Es nennt noch keinen Namen – der Schreiber wird erst nach dem Brief aufgelöst. Am Ende im Zielcheck darauf zurückkommen.");
}
// 3 Rückblick
{
  const s = base("Rückblick: Frankfurt (Oder) um 1790", { time: "3 Min." });
  const F = ["Wie lebte eine Offiziersfamilie in Frankfurt (Oder) um 1790?", "Was hat euch bei den Vorträgen bisher am meisten überrascht?"];
  F.forEach((f, i) => {
    const y = 1.5 + i * 1.75;
    rect(s, 0.5, y, 12.3, 1.45, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    s.addImage({ path: icon("fragen"), x: 0.75, y: y + 0.4, w: 0.62, h: 0.62 });
    txt(s, f, { x: 1.6, y, w: 11.0, h: 1.45, valign: "middle" });
  });
  txt(s, "Antworten in Stichworten an die Tafel.", { x: 0.5, y: 5.3, w: 12.3, h: 0.6, italic: true, color: MUTED });
  s.addNotes("Vorwissen aktivieren (DI): erst 30 Sekunden still überlegen, dann Stichproben, nicht nur Freiwillige. Erwartung: Vater Offizier, Haus mit Personal, Söhne gehen zum Militär, Standesdenken. Gelenkstelle: „Genau in so eine Familie wurde der Mensch hineingeboren, dessen Brief ihr jetzt lest.“");
}
// 4 Aufgabe Brief
aufgabe("Ein Brief aus dem Jahr 1811", D.AUFGABEN_BRIEF, "5 Min.", "allein, auf dem Arbeitsblatt", "Ansage: „Dreht das Blatt um. Jetzt arbeitet ihr allein. Die Wortleiste hilft bei schwierigen Wörtern.“ Herumgehen, auf Aufgabe 1 achten (Verständnis zuerst). Nach 5 Minuten abbrechen – Aufgabe 4 darf unvollständig sein, sie wird im Gespräch geklärt.", {
  top: 4.45,
  runs: [
    { text: "Ich vermute, dass …, weil er schreibt: „…“ (Z. …).", options: { italic: true, breakLine: true } },
    { text: "Ein Zitat steht in Anführungszeichen, danach die Zeile.", options: { color: MUTED, fontSize: 24 } },
  ],
}, { icon: "brief" });
// 5 Gespräch
{
  const s = base("Was ist das für ein Mensch?");
  txt(s, "Unterrichtsgespräch – jede Aussage mit Zitat und Zeile", { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  const F = ["Wie geht es dem Schreiber?", "Wie beschreibt er sich selbst?", "In welcher Situation schreibt er diesen Brief?"];
  F.forEach((f, i) => {
    const y = 1.8 + i * 1.4;
    rect(s, 0.5, y, 12.3, 1.2, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    txt(s, String(i + 1), { x: 0.75, y, w: 0.6, h: 1.2, bold: true, color: RED, valign: "middle" });
    txt(s, f, { x: 1.4, y, w: 11.2, h: 1.2, valign: "middle" });
  });
  s.addNotes("Stichproben bei 4–6 SuS unterschiedlichen Niveaus, neutral reagieren. Tafel, linke Spalte „Im Brief“: Eigenschaft + Zitat mit Zeile (Erwartung im Tafelskript). Wird „Abschiedsbrief“ genannt: Beleg einfordern („lieber zehnmal den Tod erleiden“, Z. 6). Wird es nicht genannt: „Lest Z. 6 noch einmal – was sagt das über seine Lage?“");
}
// 6 Auflösung
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  txt(s, "DER SCHREIBER", { x: 0.8, y: 1.0, w: 11.7, h: 0.6, bold: true, color: "B9C6E8", charSpacing: 4 });
  txt(s, "Heinrich von Kleist (1777–1811)", { x: 0.8, y: 1.6, w: 11.7, h: 1.0, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE });
  txt(s, [
    { text: "geboren 1777 in Frankfurt (Oder) – Dichter", options: { breakLine: true } },
    { text: "Brief an seine Cousine Marie von Kleist, 10. November 1811", options: { breakLine: true } },
    { text: "Elf Tage später nahm er sich am Kleinen Wannsee in Berlin das Leben.", options: {} },
  ], { x: 0.8, y: 3.0, w: 11.7, h: 2.4, color: "DCE3F5", paraSpaceAfter: 12 });
  txt(s, "Jetzt prüfen wir unsere Vermutung an seinem Leben.", { x: 0.8, y: 5.9, w: 11.7, h: 0.6, italic: true, color: "B9C6E8" });
  s.addNotes("Sachlich und knapp auflösen, nicht ausschmücken, keine Details zum Hergang. SuS tragen auf dem AB ein: Kleist, Marie von Kleist, 10.11.1811. Hinweis bei Betroffenheit: Gesprächsangebot nach der Stunde, Schulsozialarbeit; Telefonseelsorge 0800 111 0 111 (anonym, rund um die Uhr). Gelenkstelle: „Ihr habt aus fünf Sätzen viel über ihn herausgelesen. Stimmt das Bild? Das prüft ihr jetzt an seinem Leben.“");
}
// 7 Modell
{
  const s = base("So formuliert ihr euren Satz", { icon: "auftrag" });
  txt(s, "Die Lehrkraft macht es vor – laut gedacht", { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  rect(s, 0.5, 1.8, 12.3, 1.25, LIGHT, { line: "D5DCEC", lw: 0.75 });
  txt(s, [{ text: "Beleg:  ", options: { bold: true, color: RED } }, { text: "„" + D.MODELL.zitat + "“ (" + D.Z(D.MODELL.zitat) + ")", options: { italic: true } }], { x: 0.8, y: 1.8, w: 11.8, h: 1.25, valign: "middle" });
  txt(s, "↓", { x: 0.5, y: 3.1, w: 12.3, h: 0.6, align: "center", bold: true, color: MUTED });
  rect(s, 0.5, 3.75, 12.3, 1.6, GOLDL, { line: GOLD, lw: 1.5 });
  txt(s, [{ text: "Satz:  ", options: { bold: true, color: GOLD } }, { text: D.MODELL.satz }], { x: 0.8, y: 3.75, w: 11.8, h: 1.6, valign: "middle" });
  txt(s, "In der Rallye ist der Beleg ein Fakt aus seinem Leben – mit Quelle.", { x: 0.5, y: 5.75, w: 12.3, h: 0.9, italic: true, color: MUTED });
  s.addNotes("Modellieren (DI): laut denken. „Ich nehme eine Stelle: ‚meine Seele ist so wund‘. Was sagt das über ihn? Er ist verletzt – nicht körperlich, seelisch. Und er reagiert stark auf alles. Also: Das zeigt, dass Kleist ein Mensch war, der … – Komma vor ‚dass‘ und vor ‚der‘.“ Diese Stelle ist damit vergeben: Im Zielcheck ein anderes Zitat nehmen.");
}
// 8 Rallye
{
  const s = aufgabe("Mini-Rallye: Stationen seines Lebens", [
    "Lest eure Stationskarte und öffnet zuerst den Startlink.",
    "Recherchiert zu zweit euren Auftrag.",
    "Schreibt jeder 2–3 Sätze ins Heft: Fakt mit Quelle + „Das zeigt, dass Kleist ein Mensch war, der …“",
  ], "13 Min.", "zu zweit recherchieren, jeder schreibt selbst ins Heft", "Ansage: „Jetzt arbeitet ihr zu zweit. Prüft unsere Vermutung an Kleists Leben. Jeder schreibt seine eigenen Sätze.“ Verteilung: Station 1, 3, 4 je drei Paare, Station 2 (abstrakt) zwei leistungsstarke Paare. Herumgehen, Hefte stichprobenartig prüfen. Nach 8 Minuten: „Noch 5 Minuten – jetzt schreiben.“", {
    top: 4.6,
    runs: [{ text: "[Fakt aus seinem Leben] (Quelle: …). Das zeigt, dass Kleist ein Mensch war, der …", options: { italic: true } }],
  }, { icon: "suche", fertig: "Fertig? Fakt mit Quelle? Komma vor „dass“ und „der“?" });
  [["kompass", "1 Lebensweg"], ["brille", "2 Kant-Krise"], ["soldat", "3 Napoleon"], ["theater", "4 Erfolg"]].forEach(([ic, n], i) => {
    const x = 0.5 + i * 3.1;
    s.addImage({ path: icon(ic), x, y: 3.6, w: 0.55, h: 0.55 });
    txt(s, n, { x: x + 0.65, y: 3.6, w: 2.4, h: 0.55, valign: "middle", bold: true });
  });
}
// 9 Sicherung
{
  const s = base("Bestätigt sich unser Eindruck?");
  txt(s, "Pro Station liest ein Paar vor – die anderen ergänzen", { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  rect(s, 0.5, 1.75, 6.0, 4.2, LIGHT2);
  txt(s, "Im Brief", { x: 0.75, y: 1.9, w: 5.5, h: 0.6, fontFace: HEAD, bold: true });
  txt(s, "Eigenschaften mit Zitat (Tafel, linke Spalte)", { x: 0.75, y: 2.6, w: 5.5, h: 3.0, color: MUTED, italic: true });
  rect(s, 6.8, 1.75, 6.0, 4.2, GREENL);
  txt(s, "In seinem Leben", { x: 7.05, y: 1.9, w: 5.5, h: 0.6, fontFace: HEAD, bold: true, color: GREEN });
  txt(s, "Belege aus den Stationen 1–4 (Tafel, rechte Spalte)", { x: 7.05, y: 2.6, w: 5.5, h: 3.0, color: MUTED, italic: true });
  txt(s, [{ text: "* Stimmt das Bild, das Kleist im Brief von sich zeichnet?", options: { bold: true } }], { x: 0.5, y: 6.2, w: 12.3, h: 0.7 });
  s.addNotes("Reihenfolge Station 1–4, je ein Paar, die anderen Paare derselben Station ergänzen. Alle hören mit Auftrag zu: eigene Sätze mit Grün ergänzen. Tafel rechte Spalte (Erwartung im Tafelskript). Abgleich mit der linken Spalte: bestätigt / erweitert. Mit * (nur bei Zeit): Selbstbild und Fakten – Kleist sieht sich als verkannt; die Fakten zeigen auch, dass er selbst vieles abbrach. Reserve: bei Zeitnot nur Stationen 1, 2, 4.");
}
// 10 Zielcheck
aufgabe("Zielcheck", [
  "Schreibe einen Satz: Was für ein Mensch war Kleist?",
  "Belege ihn mit einem Zitat aus dem Brief – nicht mit „Seele so wund“.",
  "Belege ihn mit einem Fakt aus seinem Leben.",
], "5 Min.", "allein, im Heft", "Ansage: „Jetzt arbeitet ihr allein. Tablets zu.“ Herumgehen. Danach Lösungsfolie: vergleichen und mit Grün verbessern. Wer kein Zitat oder keinen Lebensbeleg hat, wird am Montag in der Wiederholung aufgegriffen. Zurück zum Ziel: „Könnt ihr jetzt belegen, was für ein Mensch er war?“", {
  top: 3.85,
  runs: [{ text: D.ZIELCHECK_MUSTER, options: { italic: true } }],
}, { icon: "check" });
// 11 Lösung Zielcheck
{
  const s = base("Zielcheck – so könnte es aussehen", { icon: "check" });
  rect(s, 0.5, 1.3, 12.3, 3.2, GREENL, { line: GREEN, lw: 1.5 });
  txt(s, D.ZIELCHECK_LOESUNG, { x: 0.8, y: 1.3, w: 11.8, h: 3.2, valign: "middle" });
  txt(s, [
    { text: "Prüft mit Grün:", options: { bold: true, breakLine: true } },
    { text: "✓ Eigenschaft   ✓ Zitat mit Zeile   ✓ Fakt aus seinem Leben   ✓ Kommas vor „der“ und „dass“", options: {} },
  ], { x: 0.5, y: 4.8, w: 12.3, h: 1.4 });
  s.addNotes("Andere Eigenschaften und Belege sind richtig, solange Zitat und Lebensbeleg zur Eigenschaft passen. Vergleichen und mit Grün verbessern.");
}
// 12 Ausblick*
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  txt(s, "* AUSBLICK", { x: 0.8, y: 2.0, w: 11.7, h: 0.6, bold: true, color: "B9C6E8", charSpacing: 4 });
  txt(s, "Kleist schrieb eine Erzählung über einen Mann, dessen Rechtsgefühl ihn zum Äußersten treibt.", { x: 0.8, y: 2.7, w: 11.7, h: 1.8, fontFace: HEAD, fontSize: 36, bold: true, color: WHITE });
  s.addNotes("Nur bei Zeit. Titel noch nicht nennen oder kurz: „Michael Kohlhaas“ – das lesen wir als Nächstes.");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Kleist_Einstieg", "Praesentation_Kleist_Einstieg.pptx") });
