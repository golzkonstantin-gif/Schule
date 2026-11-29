// Präsentation Internetrallye „Frankfurt (Oder) um 1790“ – Deutsch 11, Mo 30.11. (Doppelstunde), 16:9, durchgehend 27 pt
// Fakten Einstieg: Wikipedia „Frankfurt (Oder)“ (Einwohner 1800/1801 und 2025, Bahn 1842, Dammvorstadt = Słubice); König 1790: Friedrich Wilhelm II. (1786–1797)
const pptxgen = require("pptxgenjs");
const path = require("path");
const ROLLEN = [
  ["richter", "Richter / Jurist"], ["buergermeister", "Bürgermeister"], ["kaufleute", "Kaufleute und Händler"], ["besucher", "Besucher und Reisende"],
  ["lehrer", "Lehrer"], ["reich", "Reiche Familie"], ["soldat", "Soldat"], ["wache", "Stadtwache am Tor"],
  ["arzt", "Arzt"], ["jung", "17-Jähriger"], ["schiffer", "Oderschiffer"],
];
const icon = (n) => path.join(__dirname, "icons", n + ".png");

const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", WHITE = "FFFFFF";
const RED = "D9534F", GOLD = "E8A33D", GOLDL = "FDF3E3", GREEN = "2E9E6B", GREENL = "EEF7F1";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Frankfurt (Oder) um 1790 – Internetrallye";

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
// Aufgabenfolie: oben die Aufgabe (Schritte, Zeit, Arbeitsform), unten immer ein Muster
function aufgabe(titel, schritte, zeit, form, notes, muster, o = {}) {
  const s = base(titel, { time: zeit, icon: o.icon });
  txt(s, form, { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  txt(s, schritte.map((x, i) => ({ text: (i + 1) + ". " + x, options: { breakLine: i < schritte.length - 1, paraSpaceAfter: 6 } })), { x: 0.6, y: 1.6, w: 12.1, h: muster.top - 1.7 });
  const y = muster.top, h = 6.75 - muster.top;
  s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y, w: 12.3, h, fill: { color: "FFF8EC" }, line: { color: GOLD, width: 2 } });
  txt(s, "Muster", { x: 0.7, y: y + 0.08, w: 3, h: 0.5, bold: true, color: GOLD });
  txt(s, muster.runs, { x: 0.8, y: y + 0.55, w: 11.8, h: h - 0.65, valign: "top", paraSpaceAfter: 4 });
  txt(s, o.fertig || "Fertig? Tablet umdrehen.", { x: 0.5, y: 6.85, w: 12.3, h: 0.5, bold: true, color: GREEN, align: "right" });
  if (notes) s.addNotes(notes);
  return s;
}

// ===== 1 Titel =====
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  txt(s, "INTERNETRALLYE", { x: 0.8, y: 1.3, w: 11.7, h: 0.6, bold: true, color: "B9C6E8", charSpacing: 4 });
  txt(s, "Frankfurt (Oder) um 1790", { x: 0.8, y: 1.9, w: 11.7, h: 1.2, fontFace: HEAD, fontSize: 48, bold: true, color: WHITE });
  txt(s, "Wie lebte man damals?", { x: 0.8, y: 3.1, w: 11.7, h: 0.7, italic: true, color: "DCE3F5" });
  ROLLEN.forEach(([ic], i) => { s.addImage({ path: icon(ic), x: 0.8 + i * 1.07, y: 4.6, w: 0.8, h: 0.8 }); });
  txt(s, "Deutsch · Klasse 11", { x: 0.8, y: 6.5, w: 11.7, h: 0.5, color: "B9C6E8" });
  s.addNotes("Ankommen. Ziel und Ablauf zusätzlich an die Seitentafel schreiben. Tablets bleiben noch umgedreht.");
}

// ===== 2 Heute =====
{
  const s = base("Heute");
  const V = [["Einstieg: Frankfurt (Oder) damals – richtig oder falsch?", "10 Min."], ["Internetrallye in Partnerarbeit: 11 Rollen", "30 Min."], ["Präsentationen: ein Tag im Leben von …", "40 Min."], ["Auswertung und Zielcheck", "10 Min."]];
  V.forEach(([inhalt, zeit], i) => {
    const y = 1.3 + i * 1.12;
    rect(s, 0.5, y, 12.3, 0.95, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    txt(s, String(i + 1), { x: 0.75, y, w: 0.6, h: 0.95, bold: true, color: RED, valign: "middle" });
    txt(s, inhalt, { x: 1.4, y, w: 9.2, h: 0.95, valign: "middle" });
    txt(s, zeit, { x: 10.6, y, w: 2.0, h: 0.95, valign: "middle", align: "right", color: MUTED });
  });
  s.addNotes("Ablauf kurz vorstellen. Ansage: „Heute recherchiert ihr selbst – ich gebe nur den Rahmen vor.“");
}

// ===== 3 Ziel =====
{
  const s = base("Ziel");
  rect(s, 0.5, 1.35, 12.3, 1.9, LIGHT2);
  txt(s, "Ich kann den Alltag einer Person in Frankfurt (Oder) um 1790 beschreiben und meine Informationen mit Quellen belegen.", { x: 0.8, y: 1.35, w: 11.8, h: 1.9, valign: "middle", bold: true });
  txt(s, [{ text: "Leitfrage: ", options: { bold: true, color: RED } }, { text: "Wie lebte man in Frankfurt (Oder) um 1790?" }], { x: 0.8, y: 3.6, w: 11.8, h: 0.6 });
  txt(s, [{ text: "Wofür? ", options: { bold: true, color: RED } }, { text: "Unsere nächste Lektüre stammt aus dieser Zeit. Wer weiß, wie die Menschen damals lebten, versteht sie besser." }], { x: 0.8, y: 4.5, w: 11.8, h: 1.3 });
  s.addNotes("Ziel vorlesen. Am Ende im Zielcheck darauf zurückkommen. Kleist noch nicht nennen – das ist der Einstieg am Donnerstag.");
}

// ===== 4 Einstieg: richtig oder falsch? =====
const AUSSAGEN = [
  ["Um 1800 hatte Frankfurt (Oder) mehr Einwohner als heute.", "falsch", "Um 1800 hatte Frankfurt (Oder) weniger Einwohner als heute: rund 12.500 (mit Militär), heute rund 56.600."],
  ["Um 1790 gehörte Frankfurt (Oder) zu Preußen und wurde von einem König regiert.", "richtig", "König war Friedrich Wilhelm II. (1786–1797)."],
  ["Das heutige Słubice gehörte damals zu Frankfurt (Oder).", "richtig", "Es war bis 1945 die Dammvorstadt am Ostufer der Oder."],
  ["Man konnte mit der Eisenbahn von Berlin nach Frankfurt (Oder) fahren.", "falsch", "Man konnte noch nicht mit der Eisenbahn fahren – die Strecke wurde erst 1842 eröffnet."],
];
{
  const s = base("Frankfurt (Oder) damals – richtig oder falsch?", { time: "3 Min." });
  txt(s, "allein, im Heft: Nummer + r oder f", { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  AUSSAGEN.forEach(([a], i) => {
    const y = 1.7 + i * 1.2;
    rect(s, 0.5, y, 12.3, 1.05, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    txt(s, String(i + 1), { x: 0.75, y, w: 0.6, h: 1.05, bold: true, color: RED, valign: "middle" });
    txt(s, a, { x: 1.4, y, w: 11.2, h: 1.05, valign: "middle" });
  });
  txt(s, [{ text: "Muster: ", options: { bold: true, color: GOLD } }, { text: "1 – r  (oder f)" }], { x: 0.5, y: 6.65, w: 6, h: 0.6 });
  s.addNotes("Vorwissen aktivieren. Ansage: „Jetzt arbeitet ihr allein. Schreibt die Nummer und r oder f ins Heft.“ 3 Minuten. Danach Lösungsfolie: Aussagen nacheinander aufdecken, Kurzbegründung vorlesen, alle verbessern mit Grün.");
}
// Lösungen: je Aussage eine Folie – erst die Aussage, dann richtig/falsch mit Korrektur
AUSSAGEN.forEach(([a, l, b], i) => {
  const s = base("Lösung " + (i + 1) + " von " + AUSSAGEN.length);
  txt(s, "Aussage", { x: 0.5, y: 1.25, w: 12.3, h: 0.5, bold: true, color: MUTED });
  rect(s, 0.5, 1.8, 12.3, 1.5, LIGHT, { line: "D5DCEC", lw: 0.75 });
  txt(s, String(i + 1), { x: 0.75, y: 1.8, w: 0.6, h: 1.5, bold: true, color: RED, valign: "middle" });
  txt(s, a, { x: 1.4, y: 1.8, w: 11.2, h: 1.5, valign: "middle", italic: true });
  const ok = l === "richtig";
  rect(s, 0.5, 3.65, 3.2, 0.85, ok ? GREEN : RED, { r: 0.12 });
  txt(s, ok ? "✓ richtig" : "✗ falsch", { x: 0.5, y: 3.65, w: 3.2, h: 0.85, bold: true, color: WHITE, align: "center", valign: "middle" });
  txt(s, ok ? "Beleg" : "Korrektur", { x: 0.5, y: 4.75, w: 12.3, h: 0.5, bold: true, color: MUTED });
  rect(s, 0.5, 5.3, 12.3, 1.5, ok ? GREENL : "FCEDEC", { line: ok ? GREEN : RED, lw: 1.5 });
  txt(s, b, { x: 0.8, y: 5.3, w: 11.8, h: 1.5, valign: "middle" });
  s.addNotes((i === 0 ? "Lösungen nacheinander aufdecken. Ansage: „Vergleicht und verbessert mit Grün.“ " : "") + (ok ? "Richtig – Beleg vorlesen." : "Falsch – erst fragen: „Wie lautet die Aussage richtig?“, dann Korrektur zeigen.") + (i === AUSSAGEN.length - 1 ? " Überleitung: „Wie sah der Alltag damals aus? Das findet ihr jetzt selbst heraus.“ Quellen: Wikipedia „Frankfurt (Oder)“ (Einwohnertabelle, Bahn 1842, Dammvorstadt)." : ""));
});

// ===== 5 Die 11 Rollen =====
{
  const s = base("Eure Rollen");
  const cols = 3, w = 3.97, h = 1.3;
  ROLLEN.forEach(([ic, name], i) => {
    const c = i % cols, r = Math.floor(i / cols);
    const x = 0.5 + c * (w + 0.19), y = 1.2 + r * (h + 0.12);
    rect(s, x, y, w, h, r % 2 ? LIGHT : LIGHT2, { line: "D5DCEC", lw: 0.75 });
    s.addImage({ path: icon(ic), x: x + 0.2, y: y + 0.3, w: 0.7, h: 0.7 });
    txt(s, [{ text: (i + 1) + " ", options: { color: RED } }, { text: name }], { x: x + 0.95, y, w: w - 1.05, h, valign: "middle", bold: true });
  });
  txt(s, "Jedes Paar bekommt eine Rollenkarte.", { x: 0.5 + 2 * (w + 0.19) + 0.15, y: 1.2 + 3 * (h + 0.12), w: w - 0.15, h: h, valign: "middle", italic: true, color: MUTED });
  s.addNotes("22 SuS = 11 Paare. Rollenkarten austeilen (Losen oder Zuteilung). Ansage: „Lest zuerst eure Rollenkarte ganz durch.“");
}

// ===== 6 Aufgabe Internetrallye =====
aufgabe("Internetrallye", [
  "Lest die Rollenkarte und verteilt die Leitfragen.",
  "Recherchiert Alltag, Frankfurt-Anker und Spur.",
  "Findet 4 Funde: 2 zu Frankfurt (Oder), 1 über die Rollenkarte hinaus.",
  "Notiert zu jedem Fund die Quelle und F oder P.",
  "Bereitet eure Präsentation vor (höchstens 3 Minuten).",
], "30 Min.", "zu zweit, mit Tablet – Notizen im Heft oder auf dem Tablet", "Ansage: „Jetzt arbeitet ihr zu zweit. Alles steht auf eurer Rollenkarte.“ Herumgehen. Nach 10 Minuten: Wer feststeckt, bekommt eine Tipp-Karte. Nach 20 Minuten: Zwischencheck – jedes Paar nennt kurz zwei Funde mit Quelle. 5 Minuten vor Schluss Zeitansage: „Jetzt Präsentation vorbereiten.“", {
  top: 4.5,
  runs: [
    { text: "Bäcker mussten Mitglied einer Zunft sein, sonst durften sie in der Stadt nicht backen. ", options: {} },
    { text: "P", options: { bold: true, color: RED } },
    { text: " – Quelle: de.wikipedia.org/wiki/Zunft", options: { color: MUTED } },
  ],
}, { icon: "auftrag", fertig: "Fertig? Prüft: 4 Funde, 2 zu Frankfurt, alle mit Quelle?" });

// ===== 7 Suchtipps und KI =====
{
  const s = base("Suchtipps und KI");
  rect(s, 0.5, 1.3, 5.95, 5.4, GOLDL, { line: GOLD, lw: 1.5 });
  s.addImage({ path: icon("tipp"), x: 0.75, y: 1.5, w: 0.6, h: 0.6 });
  txt(s, "Suchtipps", { x: 1.5, y: 1.5, w: 4.8, h: 0.6, fontFace: HEAD, bold: true, valign: "middle" });
  txt(s, [
    { text: "Immer „Frankfurt (Oder)“ eingeben – sonst landet ihr in Frankfurt am Main.", options: { bullet: { indent: 22 }, breakLine: true, paraSpaceAfter: 10 } },
    { text: "Zeitraum: etwa 1770–1800.", options: { bullet: { indent: 22 }, breakLine: true, paraSpaceAfter: 10 } },
    { text: "Fachbegriffe suchen, nicht Umschreibungen.", options: { bullet: { indent: 22 } } },
  ], { x: 0.75, y: 2.3, w: 5.5, h: 4.2 });
  rect(s, 6.85, 1.3, 5.95, 5.4, "FCEDEC", { line: RED, lw: 1.5 });
  s.addImage({ path: icon("ki"), x: 7.1, y: 1.5, w: 0.6, h: 0.6 });
  txt(s, "KI darf helfen – aber …", { x: 7.85, y: 1.5, w: 4.8, h: 0.6, fontFace: HEAD, bold: true, color: RED, valign: "middle" });
  txt(s, [
    { text: "Jede Information braucht eine echte Quelle, die ihr selbst geöffnet habt.", options: { bullet: { indent: 22 }, breakLine: true, paraSpaceAfter: 10 } },
    { text: "KI erfindet gern Namen, Zahlen und Ortsdetails.", options: { bullet: { indent: 22 }, breakLine: true, paraSpaceAfter: 10 } },
    { text: "Nicht belegt? Dann nicht in die Präsentation.", options: { bullet: { indent: 22 }, bold: true } },
  ], { x: 7.1, y: 2.3, w: 5.5, h: 4.2 });
  s.addNotes("Kurz vor dem Start zeigen und während der Rallye stehen lassen. Beispiel für die Frankfurt-am-Main-Falle: Suche „Frankfurt Messe 18. Jahrhundert“ führt fast nur nach Frankfurt am Main.");
}

// ===== 8 Präsentationen =====
aufgabe("Präsentationen: ein Tag im Leben von …", [
  "Die Paare präsentieren in der Reihenfolge der Rollen 1 bis 11 – höchstens 3 Minuten.",
  "Alle anderen notieren zu jeder Rolle ein Stichwort: Was war damals anders als heute?",
], "40 Min.", "Paare präsentieren, alle anderen schreiben im Heft mit", "Reihenfolge nach Rollennummer. Zeit im Blick behalten (3 Minuten, notfalls freundlich abbrechen). Nach jeder Präsentation kurz: „Welche Quelle habt ihr genutzt?“ Die Zuhörenden schreiben mit – das ist ihr eigener Auftrag.", {
  top: 3.6,
  runs: [
    { text: "So sieht euer Heft aus:", options: { color: MUTED, breakLine: true } },
    { text: "Rolle", options: { bold: true } }, { text: "  ·  ", options: { color: MUTED } }, { text: "anders als heute", options: { bold: true, breakLine: true } },
    { text: "Bäcker", options: {} }, { text: "  ·  ", options: { color: MUTED } }, { text: "ohne Zunft kein Handwerk", options: {} },
  ],
}, { icon: "praes", fertig: "Zuhören, mitschreiben, nachfragen." });

// ===== 9 Auswertung =====
{
  const s = base("Auswertung");
  txt(s, "Unterrichtsgespräch", { x: 0.5, y: 1.12, w: 12.3, h: 0.5, italic: true, color: MUTED });
  const F = ["Wer hatte es um 1790 gut – wer hatte es schwer? Woran lag das?", "Wer hatte Macht – und wer musste gehorchen?", "Was hat euch am meisten überrascht?"];
  F.forEach((f, i) => {
    const y = 1.75 + i * 1.5;
    rect(s, 0.5, y, 12.3, 1.3, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
    s.addImage({ path: icon("fragen"), x: 0.75, y: y + 0.33, w: 0.62, h: 0.62 });
    txt(s, f, { x: 1.6, y, w: 11.0, h: 1.3, valign: "middle" });
  });
  s.addNotes("Kurzes Gespräch (ca. 5 Min.). Ziel: Stände und Machtverhältnisse sichtbar machen (Adel, Bürger, Soldaten, Gesinde; König und Beamte entscheiden). Das bereitet die Lektüre vor, ohne sie zu nennen. Antworten stichpunktartig an die Tafel.");
}

// ===== 10 Zielcheck =====
aufgabe("Zielcheck", [
  "Wähle eine Rolle, die nicht deine eigene war.",
  "Beschreibe in 2–3 Sätzen ihren Alltag um 1790.",
  "Nenne dabei einen Fakt zu Frankfurt (Oder).",
], "5 Min.", "allein, im Heft – danach mit dem Nachbarn vergleichen", "Ansage: „Jetzt arbeitet ihr allein. Stifte raus, Tablets umgedreht.“ Nach 4 Minuten: Nachbar liest und prüft, ob ein Frankfurt-Fakt dabei ist. Herumgehen; wer keinen Fakt hat, wird am Donnerstag in der Wiederholung aufgegriffen. Zurück zum Ziel: „Könnt ihr jetzt den Alltag einer Person um 1790 beschreiben?“", {
  top: 3.6,
  runs: [
    { text: "Ein Bäcker", options: { bold: true } }, { text: " in Frankfurt (Oder) um 1790 musste …  Er durfte nur …  ", options: {} },
    { text: "Besonders in Frankfurt (Oder)", options: { bold: true } }, { text: " war, dass …", options: {} },
  ],
}, { icon: "check", fertig: "Fertig? Stift hinlegen." });

// ===== 11 Ausblick =====
{
  const s = pres.addSlide();
  s.background = { color: NAVY };
  txt(s, "AM DONNERSTAG", { x: 0.8, y: 2.0, w: 11.7, h: 0.6, bold: true, color: "B9C6E8", charSpacing: 4 });
  txt(s, "Ihr lernt jemanden kennen, der 1777 in Frankfurt (Oder) geboren wurde.", { x: 0.8, y: 2.7, w: 11.7, h: 1.6, fontFace: HEAD, fontSize: 36, bold: true, color: WHITE });
  txt(s, "Was ihr heute herausgefunden habt, war seine Welt.", { x: 0.8, y: 4.5, w: 11.7, h: 0.7, italic: true, color: "DCE3F5" });
  s.addNotes("Neugier wecken, Namen nicht verraten. Wer ihn schon kennt: nicht verraten lassen.");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Internetrallye", "Praesentation_Internetrallye.pptx") });
