// Präsentation Mo 7.12. (Doppelstunde): Teil 1 Vorträge (Stadtwache, Arzt) + Lektüre-Hinweis, Teil 2 Bürgertum im 18. Jh.
// 16:9, 27 pt; Verlaufsfolie mit markiertem Schritt vor jeder Phase (Feedback Ausbilderin 6.12.)
const pptxgen = require("pptxgenjs");
const path = require("path");
const D = require("./daten_buergertum");
const icon = (n) => path.join(__dirname, "icons", n + ".png");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", WHITE = "FFFFFF", RED = "D9534F", GOLD = "E8A33D", GOLDL = "FDF3E3", GREEN = "2E9E6B", GREENL = "EEF7F1";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Das Bürgertum im 18. Jahrhundert";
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
// Verlaufsfolie: aktueller Schritt markiert, erledigte Schritte abgehakt, Gelenksatz unten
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
  txt(s, gelenk, { x: 0.5, y: 5.65, w: 12.3, h: 1.4, italic: true, color: "2B3550" });
  s.addNotes("Gelenkstelle – wörtlich sagen: " + gelenk + (notes ? " " + notes : ""));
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
  s.addNotes(notes);
}
const AV = " AUFGABENVERSTÄNDNIS vor dem Start: Eine Schülerin/einen Schüler fragen: „Was macht ihr als Erstes? Was steht am Ende im Heft?“ – Rückfragen klären, erst dann starten.";

// 1 Titel
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  txt(s, "Das Bürgertum im 18. Jahrhundert", { x: 0.8, y: 2.3, w: 11.7, h: 1.2, fontFace: HEAD, fontSize: 46, bold: true, color: WHITE });
  txt(s, "zwischen Adel und Volk", { x: 0.8, y: 3.5, w: 11.7, h: 0.7, italic: true, color: "DCE3F5" });
  txt(s, "Deutsch · Klasse 11", { x: 0.8, y: 6.5, w: 11.7, h: 0.5, color: "B9C6E8" });
  s.addNotes("Arbeitsblatt (Text) erst nach den Vorträgen austeilen oder umgedreht hinlegen. Bewertungsbögen Stadtwache und Arzt bereitlegen.");
}
// 2 Überblick (Doppelstunde: je ein Ziel pro Teil)
{
  const s = base("Heute: zwei Teile");
  [["Teil 1 · Vorträge", "20 Min.", D.ZIEL1, "praes"], ["Teil 2 · Das Bürgertum", "65 Min.", D.ZIEL2, "fragen"]].forEach(([k, z, ziel, ic], i) => {
    const y = 1.3 + i * 2.6;
    rect(s, 0.5, y, 12.3, 2.3, i ? LIGHT2 : LIGHT, { line: "D5DCEC", lw: 0.75 });
    s.addImage({ path: icon(ic), x: 0.75, y: y + 0.25, w: 0.6, h: 0.6 });
    txt(s, k, { x: 1.55, y: y + 0.2, w: 8.5, h: 0.7, fontFace: HEAD, bold: true, valign: "middle" });
    txt(s, z, { x: 10.3, y: y + 0.2, w: 2.3, h: 0.7, align: "right", valign: "middle", color: MUTED });
    txt(s, (i ? "Ziel: " : "") + ziel, { x: 0.75, y: y + 1.0, w: 11.8, h: 1.2, valign: "top", bold: !!i });
  });
  s.addNotes("Ziel und Ablauf auch an der Seitentafel. Leitfrage der Einheit im Hinterkopf: Was tun, wenn das Recht versagt? – Das Bürgertum ist die Gruppe, zu der Kohlhaas gehört.");
}
// Teil 1
verlauf(0, "Wir schließen heute die Rallye ab. Danach geht es um die Frage, die viele eurer Rollen verbindet: Wer war um 1790 eigentlich „Bürger“?");
{
  const s = base("Die Präsentationen gehen weiter", { icon: "praes", time: "je 3 Min." });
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
  s.addNotes("Bewertung mit dem Bewertungsraster (Bögen Stadtwache, Arzt): je 10 Punkte Inhalt, Sprache, Flüssigkeit, Interaktion; danach an jeden einzeln eine Verständnis- und eine Quellenfrage.");
}
{
  const b = base("Unsere nächste Lektüre", { icon: "buch", time: "ab Do 17.12." });
  rect(b, 0.6, 1.35, 3.0, 4.3, "FFD400", { r: 0.04 });
  for (let k = 0; k < 6; k++) b.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 2.9 + k * 0.45, w: 3.0, h: 0.2, fill: { color: "2BA7D9" }, line: { type: "none" } });
  b.addShape(pres.shapes.RECTANGLE, { x: 0.85, y: 1.6, w: 2.5, h: 1.05, fill: { color: WHITE }, line: { type: "none" } });
  txt(b, [{ text: "Heinrich von Kleist", options: { breakLine: true } }, { text: "Michael Kohlhaas", options: { bold: true } }], { x: 0.95, y: 1.65, w: 2.3, h: 0.95, fontFace: HEAD, fontSize: 16, valign: "middle" });
  txt(b, [{ text: "Heinrich von Kleist: Michael Kohlhaas", options: { bold: true, breakLine: true } }, { text: "Reclam XL – Text und Kontext (Nr. 16144), ca. 6,40 €" }], { x: 4.1, y: 1.35, w: 8.7, h: 1.6, paraSpaceAfter: 6 });
  rect(b, 4.1, 3.2, 8.7, 1.3, LIGHT2);
  txt(b, [{ text: "Auch möglich: ", options: { bold: true } }, { text: "die gelbe Reclam-Ausgabe – seiten- und zeilengleich." }], { x: 4.35, y: 3.2, w: 8.3, h: 1.3, valign: "middle" });
  rect(b, 4.1, 4.75, 8.7, 1.3, "FCEDEC", { line: RED, lw: 1.5 });
  txt(b, [{ text: "Notlösung: ", options: { bold: true, color: RED } }, { text: "Text online (z. B. Projekt Gutenberg) – andere Seitenzahlen." }], { x: 4.35, y: 4.75, w: 8.3, h: 1.3, valign: "middle" });
  txt(b, "Bitte noch nicht vorauslesen – wir beginnen gemeinsam.", { x: 0.5, y: 6.6, w: 12.3, h: 0.6, bold: true, color: GREEN });
  b.addNotes("Ansage: „Ab Donnerstag, 17.12., braucht jeder ein eigenes Buch – am besten diese Ausgabe; die gelbe Reclam-Ausgabe ist seitengleich. Bitte noch nicht vorauslesen.“");
}
// Teil 2 – Einstieg
verlauf(1, "Ihr habt Richter, Kaufleute, Lehrer, Ärzte und Soldaten vorgestellt. Viele davon waren weder Adlige noch einfache Leute. Wie nennt man diese Gruppe – und was machte sie aus?");
{
  const s = base("Zwischen Adel und Volk", { icon: "fragen", time: "5 Min." });
  rect(s, 3.9, 1.35, 5.5, 1.1, "C9D3EE"); txt(s, "Adel", { x: 3.9, y: 1.35, w: 5.5, h: 1.1, align: "center", valign: "middle", bold: true });
  rect(s, 2.9, 2.6, 7.5, 1.3, GOLDL, { line: GOLD, lw: 2 }); txt(s, "?", { x: 2.9, y: 2.6, w: 7.5, h: 1.3, align: "center", valign: "middle", bold: true, fontSize: 40, color: GOLD });
  rect(s, 1.9, 4.05, 9.5, 1.1, LIGHT); txt(s, "einfaches Volk", { x: 1.9, y: 4.05, w: 9.5, h: 1.1, align: "center", valign: "middle", bold: true });
  txt(s, "Welche Rollen aus unserer Rallye gehören in die Mitte?", { x: 0.5, y: 5.5, w: 12.3, h: 0.7, bold: true });
  s.addNotes("Kurz im Gespräch, Stichproben. Erwartung: Richter, Kaufleute, Lehrer, Arzt, reiche Familie in die Mitte; Soldat eher unten; Stadtwache, Oderschiffer, Lehrling: unsicher – genau das klärt der Text. Begriff „Bürgertum“ an die Tafel (Mitte der Pyramide). Nicht auflösen, was strittig ist.");
}
// Text + Fragen
verlauf(2, "Ob eure Einordnung stimmt, klärt jetzt ein Text. Ihr lest ihn allein und stellt ihm Fragen. Am Ende stehen fünf Fragen in eurem Heft.");
aufgabe("Fragen an den Text", [
  "Lies den Text „Das Bürgertum im 18. Jahrhundert“.",
  "Formuliere fünf Fragen, auf die der Text eine Antwort gibt – zu jedem Abschnitt mindestens eine.",
  "Schreibe die Fragen ins Heft und lass unter jeder Frage zwei Zeilen frei.",
], "15 Min.", "allein, Arbeitsblatt und Heft", "Ansage: „Jetzt arbeitet ihr allein. Die Aufgabe steht hier.“" + AV + " Herumgehen: zu einfache Fragen („Wann …?“) mit dem Tipp verbessern lassen. Typische Schwierigkeit: Fragen, auf die der Text keine Antwort gibt – Rückfrage: „Wo steht die Antwort?“", {
  top: 4.05,
  runs: [
    { text: "Frage: Warum …? · Welche …? · Wodurch …? · Wie …?", options: { breakLine: true } },
    { text: "(Platz für die Antwort deines Partners)", options: { color: MUTED, breakLine: true } },
    { text: "Tipp: Gute Fragen fragen nach Gründen und Zusammenhängen – nicht nur nach Jahreszahlen.", options: { color: MUTED, fontSize: 24 } },
  ],
}, { icon: "fragen" });
// Partnertausch
verlauf(3, "Eure Fragen sind fertig. Jetzt prüft ihr, ob sie funktionieren: Euer Partner beantwortet sie – mit Zeile.");
aufgabe("Partnertausch", [
  "Tauscht eure Hefte.",
  "Beantworte die fünf Fragen deines Partners stichwortartig – immer mit Zeile (Z. …).",
  "Gebt die Hefte zurück. Prüft die Antworten und verbessert mit Grün.",
], "12 Min.", "zu zweit, Heft", "Ansage: „Jetzt arbeitet ihr zu zweit. Tauscht die Hefte.“" + AV + " Nach 8 Minuten: „Gebt zurück und prüft mit Grün.“ Beim Herumgehen gute Fragen für die Tafel vormerken (je Abschnitt eine bis zwei).", {
  top: 4.05,
  runs: [
    { text: "Frage: Welche … galten als …?", options: { breakLine: true } },
    { text: "Antwort: …, …, … (Z. …)", options: { bold: true, breakLine: true } },
    { text: "Ohne Zeile ist die Antwort nicht belegt.", options: { color: MUTED, fontSize: 24 } },
  ],
}, { icon: "suche", fertig: "Fertig? Antworten mit Grün geprüft?" });
// Sicherung
verlauf(4, "Jetzt sammeln wir eure besten Fragen. Ich schreibe sie an die Tafel, wir beantworten sie gemeinsam – und jede Antwort braucht eine Zeile als Beleg.");
{
  const s = base("Sicherung: Antwort mit Zeile", { time: "18 Min." });
  txt(s, "Unterrichtsgespräch – an der Tafel in drei Spalten", { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  [["Wer?", "Berufe, Rand"], ["Welche Werte?", "Tugenden, Bildung, Familie"], ["Welche Macht?", "Politik, Gleichheit"]].forEach(([k, v], i) => {
    const x = 0.5 + i * 4.15;
    rect(s, x, 1.8, 3.95, 3.0, i === 1 ? GOLDL : LIGHT2, { line: "D5DCEC", lw: 0.75 });
    txt(s, k, { x: x + 0.25, y: 2.0, w: 3.5, h: 0.7, fontFace: HEAD, bold: true });
    txt(s, v, { x: x + 0.25, y: 2.8, w: 3.5, h: 1.8, color: MUTED, italic: true });
  });
  rect(s, 0.5, 5.1, 12.3, 1.3, "FCEDEC", { line: RED, lw: 1.5 });
  txt(s, [{ text: "Regel: ", options: { bold: true, color: RED } }, { text: "Erst sucht jeder die Zeile im Text – dann antwortet einer. Alle ergänzen mit Grün." }], { x: 0.8, y: 5.1, w: 11.8, h: 1.3, valign: "middle" });
  s.addNotes("Lehrkraft schreibt die Frage an (aus den Heften), alle suchen 20 Sekunden die Zeile, Stichprobe antwortet mit Zeile, Lehrkraft schreibt Antwort + Z. an. Pro Spalte 2 Fragen. Mögliche Fragen und Lösungen: siehe Tafelskript (Erwartungshorizont).");
}
// Zielcheck
verlauf(5, "Ihr wisst jetzt, wer zum Bürgertum gehörte, was es auszeichnete und warum es kaum Macht hatte. Zum Schluss prüft ihr das an eurer eigenen Rolle aus der Rallye.");
aufgabe("Zielcheck: meine Rolle und das Bürgertum", D.ZIELCHECK, "10 Min.", "allein, im Heft", "Ansage: „Jetzt arbeitet ihr allein. Nehmt eure Rolle aus der Rallye.“" + AV + " Danach Lösungsfolie; wer Lücken hat, wird am Donnerstag in der Wiederholung aufgegriffen.", {
  top: 4.95,
  runs: [
    { text: "Meine Rolle (…) war … , weil … (Z. …). Wichtig war … / Es fehlte …, weil …", options: { italic: true } },
  ],
}, { icon: "check" });
{
  const s = base("Zielcheck – so könnte es aussehen", { icon: "check" });
  rect(s, 0.5, 1.25, 12.3, 1.55, GREENL, { line: GREEN, lw: 1.5 });
  txt(s, "Arzt: gehörte zum Bürgertum – Ärzte werden ausdrücklich genannt (" + D.Z("Man erkennt sie am besten") + "–" + D.zeile("Besitzer von Manufakturen") + "). Wichtig war Bildung (" + D.Z("Wichtig war außerdem die Idee") + ").", { x: 0.8, y: 1.25, w: 11.8, h: 1.55, valign: "middle" });
  rect(s, 0.5, 2.95, 12.3, 1.55, GREENL, { line: GREEN, lw: 1.5 });
  txt(s, "Einfacher Soldat: nicht bürgerlich – er gehört zum einfachen Volk; genannt werden nur Offiziere (" + D.Z("Offiziere") + "), in Preußen meist Adlige.", { x: 0.8, y: 2.95, w: 11.8, h: 1.55, valign: "middle" });
  rect(s, 0.5, 4.65, 12.3, 1.8, LIGHT2, { line: NAVY, lw: 1.5 });
  txt(s, [{ text: "Abschlussfrage: ", options: { bold: true } }, { text: "Über Staat und Recht bestimmten Fürsten und Adel; Bürger hatten keine öffentlichen Ämter und keinen Anspruch auf Macht (" + D.Z("Politisch hatte das Bürgertum", "politische Macht") + ") – Geld änderte daran nichts." }], { x: 0.8, y: 4.65, w: 11.8, h: 1.8, valign: "middle" });
  txt(s, "Vergleicht und verbessert mit Grün.", { x: 0.5, y: 6.65, w: 12.3, h: 0.5, bold: true, color: GREEN });
  s.addNotes("Weitere Rollen siehe Tafelskript (Erwartungshorizont). Andere Einordnungen sind richtig, wenn sie mit einer passenden Zeile begründet sind. Zurück zum Ziel: „Könnt ihr erklären, wer zum Bürgertum gehörte, welche Werte es vertrat und warum es kaum Macht hatte?“");
}
// Ausblick
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  txt(s, "* AM DONNERSTAG", { x: 0.8, y: 2.0, w: 11.7, h: 0.6, bold: true, color: "B9C6E8", charSpacing: 4 });
  txt(s, "Der Staat reformiert sich: Bekommen die Bürger endlich mehr Rechte?", { x: 0.8, y: 2.7, w: 11.7, h: 1.8, fontFace: HEAD, fontSize: 36, bold: true, color: WHITE });
  s.addNotes("Nur bei Zeit. Brücke zu den Reformen (Do 10.12.) und zur Leitfrage der Einheit.");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Buergertum", "Praesentation_Buergertum.pptx") });
