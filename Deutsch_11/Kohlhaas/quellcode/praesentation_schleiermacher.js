// Präsentation Do 17.12. (Einzelstunde), Teil Quelle: Schleiermacher, „Die Weihnachtsfeier“ (Halle 1806), S. 3–7 gekürzt
// 16:9, 27 pt; thematisch wie das AB (Tannengrün/Weinrot/Gold, Pergament); keine organisatorischen Floskeln, Zeitangaben bleiben;
// Verlaufsfolien bei echten Phasenwechseln mit inhaltlichem Gelenksatz; Aufgabenverständnis-Frage in den Notizen.
const pptxgen = require("pptxgenjs");
const path = require("path");
const GREEN = "2F5D46", RED = "8E2C2C", GOLD = "B8913A", PAPER = "FBF6EC", PAPER2 = "F3EAD8", INK = "1F1A12", MUTED = "6B6355", WHITE = "FFFFFF";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;
const img = (n) => path.join(__dirname, "icons", n);

const ZIEL = "Ich kann aus Schleiermachers Bescherungsszene Merkmale der Weihnachtsfeier um 1800 herausarbeiten und in den Zusammenhang des Bildungsbürgertums einordnen.";
const VERLAUF = [
  ["Die Quelle: Halle 1806 – gemeinsam lesen", "7 Min."],
  ["A1 herausarbeiten – mit Lösung", "10 Min."],
  ["A2 einordnen – mit Lösung", "8 Min."],
  ["Präsentationen am 21.12.", "20 Min."],
];
const A1 = "Arbeite aus dem Text Merkmale der Weihnachtsfeier um 1800 heraus.";
const A2 = "Ordne die Merkmale in den historischen Zusammenhang des Bildungsbürgertums um 1800 ein.";
const L1 = [
  "Feier im eigenen Haus, im festlich geschmückten Saal",
  "Schmuck aus Blumen und Grün (Efeu, Myrten) – kein Baum",
  "Bilder zum „heiligen Fest“ an den Wänden",
  "inszeniertes Licht, das die Spannung steigert",
  "die Hausfrau gestaltet und ordnet die Feier",
  "ein enger Kreis aus Familie und Freunden, Jung und Alt",
  "jeder hat seinen eigenen, geschmückten Gabenplatz",
  "Geschenke verhüllt oder versteckt",
  "Namen aus Süßem auf den Decken",
  "Geber erraten, Scherzgeschenke über Fehler und Gewohnheiten",
  "Warten nebenan – dann öffnet sich die Tür",
  "Blicke und Gefühl gelten zuerst den Menschen, nicht den Gaben",
];
const L2 = [
  ["Haus statt Kirche oder Straße", "Privatheit: Rückzug des Bürgertums ins Häusliche"],
  ["enger Kreis, „geliebte Gestalten“", "Familie und Freundschaft als Ort des Glücks"],
  ["Blicke und Gefühl vor den Gaben", "Gefühl und Innerlichkeit statt äußerer Form"],
  ["Kupferstiche, Gemälde als Geschenk", "Bildung und Kunst als bürgerliche Werte"],
  ["alles zu einem „stattlichen Ganzen“ geordnet, kleine Gaben", "Ordnung und Maß statt höfischem Prunk"],
  ["Ernestine richtet alles aus", "Rolle der Hausfrau: Gestalterin des häuslichen Glücks"],
];

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Die Weihnachtsfeier (1806)";
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: FS, color: INK, margin: 0, valign: "top" }, o));
const rect = (s, x, y, w, h, fill, o = {}) => s.addShape(o.round ? pres.shapes.ROUNDED_RECTANGLE : pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.round ? 0.06 : undefined });
const goldRule = (s, y) => { s.addShape(pres.shapes.LINE, { x: 0.5, y, w: 12.33, h: 0, line: { color: GOLD, width: 1.5 } }); s.addShape(pres.shapes.LINE, { x: 0.5, y: y + 0.06, w: 12.33, h: 0, line: { color: GOLD, width: 0.75 } }); };
function base(title, opts = {}) {
  const s = pres.addSlide(); s.background = { color: PAPER };
  txt(s, title, { x: 0.5, y: 0.25, w: opts.time ? 10.0 : 12.3, h: 0.8, fontFace: HEAD, fontSize: 32, bold: true, color: GREEN, valign: "middle" });
  if (opts.time) { rect(s, 10.75, 0.33, 2.08, 0.62, RED, { round: true }); txt(s, opts.time, { x: 10.75, y: 0.33, w: 2.08, h: 0.62, bold: true, color: WHITE, align: "center", valign: "middle", fontSize: 24 }); }
  goldRule(s, 1.12);
  return s;
}
function verlauf(aktiv, gelenk) {
  const s = base("Wo stehen wir?");
  VERLAUF.forEach(([inhalt, zeit], i) => {
    const y = 1.5 + i * 0.85, ist = i === aktiv, fertig = i < aktiv;
    rect(s, 0.5, y, 12.33, 0.72, ist ? WHITE : PAPER2, { line: ist ? GOLD : PAPER2, lw: 2.5 });
    txt(s, fertig ? "✓" : String(i + 1), { x: 0.75, y, w: 0.6, h: 0.72, bold: true, color: fertig ? GREEN : RED, valign: "middle" });
    txt(s, inhalt, { x: 1.4, y, w: 9.2, h: 0.72, valign: "middle", bold: ist, color: fertig ? MUTED : INK });
    txt(s, zeit, { x: 10.6, y, w: 2.0, h: 0.72, valign: "middle", align: "right", color: MUTED, fontSize: 22 });
  });
  txt(s, gelenk, { x: 0.5, y: 5.15, w: 12.33, h: 1.9, italic: true, color: GREEN });
  s.addNotes("Gelenksatz: " + gelenk);
}

// 1 Titel
{
  const s = pres.addSlide(); s.background = { color: GREEN };
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 1.55, w: 11.7, h: 0, line: { color: GOLD, width: 2 } });
  txt(s, "QUELLE · WEIHNACHTEN UM 1800", { x: 0.8, y: 0.9, w: 11.7, h: 0.5, bold: true, color: GOLD, fontSize: 20, charSpacing: 4 });
  txt(s, "Die Weihnachtsfeier", { x: 0.8, y: 1.9, w: 7.2, h: 1.3, fontFace: HEAD, fontSize: 54, bold: true, color: WHITE });
  txt(s, "Friedrich Schleiermacher · Ein Gespräch · Halle 1806", { x: 0.8, y: 3.25, w: 7.2, h: 0.9, fontFace: HEAD, color: "E9DFC6", fontSize: 26 });
  s.addImage({ path: img("fraktur_1806.jpg"), x: 8.3, y: 2.0, w: 4.2, h: 4.2 * 611 / 1600 });
  txt(s, "Erstausgabe 1806, S. 3", { x: 8.3, y: 2.0 + 4.2 * 611 / 1600 + 0.08, w: 4.2, h: 0.4, italic: true, color: "E9DFC6", fontSize: 16 });
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 6.6, w: 11.7, h: 0, line: { color: GOLD, width: 2 } });
  txt(s, "Deutsch · Klasse 11", { x: 0.8, y: 6.75, w: 11.7, h: 0.45, color: "C9D6CC", fontSize: 18 });
  s.addNotes("Bereitlegen: AB „Die Weihnachtsfeier“ (Quelle 1806 mit Aufgaben), grüne Stifte. Seitentafel: Ziel und Ablauf.");
}
// 2 Ziel und Ablauf
{
  const s = base("Heute");
  rect(s, 0.5, 1.45, 12.33, 1.75, WHITE, { line: GOLD, lw: 1.5 });
  txt(s, [{ text: "Ziel  ", options: { bold: true, color: RED } }, { text: ZIEL }], { x: 0.8, y: 1.55, w: 11.8, h: 1.55, valign: "middle" });
  VERLAUF.forEach(([inhalt, zeit], i) => {
    const y = 3.5 + i * 0.82;
    txt(s, String(i + 1), { x: 0.6, y, w: 0.5, h: 0.7, bold: true, color: GOLD, valign: "middle" });
    txt(s, inhalt, { x: 1.2, y, w: 9.3, h: 0.7, valign: "middle" });
    txt(s, zeit, { x: 10.6, y, w: 2.2, h: 0.7, valign: "middle", align: "right", color: MUTED, fontSize: 22 });
  });
  s.addNotes("Schwerpunkt: WISSEN – Merkmale der bürgerlichen Weihnachtsfeier um 1800 aus der Originalquelle erschließen und einordnen. Wiederholung (V): Was umfasste das Bürgertum um 1800? (7.12.) – zwei, drei Stichworte mündlich, sie werden für A2 gebraucht.");
}
// 3 Einstieg: Scan der Erstausgabe
{
  const s = base("Halle 1806", { time: "2 Min." });
  s.addImage({ path: img("scan_1806_s3.jpg"), x: 0.5, y: 1.4, w: 5.6 * 1328 / 1400, h: 5.6 });
  txt(s, [{ text: "Was für ein Text ist das –", options: { breakLine: true } }, { text: "und aus welcher Zeit?" }], { x: 6.2, y: 1.6, w: 6.6, h: 1.4, bold: true, color: GREEN });
  txt(s, [{ text: "Friedrich Schleiermacher", options: { bold: true, breakLine: true } }, { text: "Die Weihnachtsfeier. Ein Gespräch", options: { italic: true, breakLine: true } }, { text: "Halle: Schimmelpfennig und Kompagnie 1806", options: { color: MUTED, fontSize: 22 } }], { x: 6.2, y: 3.4, w: 6.6, h: 1.9 });
  rect(s, 6.2, 5.6, 6.6, 1.3, PAPER2);
  txt(s, "Erste Seite der Erstausgabe, in Fraktur gedruckt", { x: 6.4, y: 5.6, w: 6.3, h: 1.3, italic: true, color: MUTED, valign: "middle", fontSize: 22 });
  s.addNotes("Erst nur den Scan zeigen, Angaben rechts nach den Antworten aufdecken (oder mündlich). Erwartung: literarischer Text/Gespräch, Fraktur, um 1800. Schleiermacher: evangelischer Theologe und Philosoph (1768–1834), Bildungsbürger.");
}
// 4 Gemeinsam lesen
{
  const s = base("Die Weihnachtsfeier – der Anfang", { time: "5 Min." });
  rect(s, 0.5, 1.7, 12.33, 2.4, WHITE, { line: GOLD, lw: 1.5 });
  txt(s, [{ text: "„Der freundliche Saal war festlich aufgeschmükkt, alle Fenster des Hauses hatten ihre Blumen an ihn abgetreten …“", options: { italic: true } }], { x: 0.9, y: 1.8, w: 11.6, h: 2.2, valign: "middle", fontFace: HEAD });
  txt(s, "Worum geht es in der Szene – in einem Satz?", { x: 0.5, y: 4.7, w: 12.3, h: 0.9, bold: true, color: RED });
  s.addNotes("Gemeinsam lesen (z. B. absatzweise reihum, Lehrkraft beginnt). Danach Thema erfragen, Erwartung: Ein Freundeskreis des gebildeten Bürgertums wartet auf die Bescherung, die die Gastgeberin Ernestine im festlich geschmückten Saal vorbereitet hat; als sie die Tür öffnet, richtet sich alle Aufmerksamkeit zuerst auf sie.");
}
// Aufgabe 1 + Lösung
verlauf(1, "Wir wissen, worum es in der Szene geht. Jetzt erschließt ihr, wie man um 1800 Weihnachten gefeiert hat.");
function aufgabe(k, op, a, zeit, notes) {
  const s = base("Aufgabe " + k.slice(1), { time: zeit });
  rect(s, 0.5, 1.8, 1.8, 3.2, GREEN);
  txt(s, k, { x: 0.5, y: 1.8, w: 1.8, h: 3.2, fontFace: HEAD, fontSize: 48, bold: true, color: PAPER, align: "center", valign: "middle" });
  rect(s, 2.3, 1.8, 10.53, 3.2, WHITE, { line: PAPER2 });
  txt(s, [{ text: op.toUpperCase(), options: { bold: true, color: GOLD, fontSize: 20, charSpacing: 3, breakLine: true } }, { text: a, options: { fontSize: 30 } }], { x: 2.7, y: 2.0, w: 9.9, h: 2.8, valign: "middle" });
  s.addNotes(notes);
}
aufgabe("A1", "herausarbeiten", A1, "8 Min.", "AUFGABENVERSTÄNDNIS vor dem Start: „Was macht ihr als Erstes? Was steht am Ende im Heft?“ – Rückfragen klären, dann starten.");
{
  const s = base("A1 – Merkmale der Feier");
  const half = Math.ceil(L1.length / 2);
  [L1.slice(0, half), L1.slice(half)].forEach((col, c) => {
    txt(s, col.map((m, i) => ({ text: m, options: { bullet: { code: "2022" }, breakLine: i < col.length - 1, paraSpaceAfter: 8 } })), { x: 0.6 + c * 6.25, y: 1.45, w: 6.0, h: 5.8, fontSize: 22 });
  });
  s.addNotes("Erst zwei Stichproben vorlesen lassen, dann aufdecken; alle verbessern mit Grün. Andere Merkmale sind richtig, wenn sie sich aus dem Text begründen lassen.");
}
// Aufgabe 2 + Lösung
verlauf(2, "Ihr kennt jetzt die Merkmale der Feier. Jetzt ordnet ihr sie ein: Was sagen sie über das Bildungsbürgertum um 1800?");
aufgabe("A2", "einordnen", A2, "5 Min.", "AUFGABENVERSTÄNDNIS: „Womit verbindet ihr die Merkmale? Was steht am Ende im Heft?“ A2 braucht das Wissen aus der Stunde vom 7.12. (Bürgertum: Privatheit, Familie, Gefühl, Bildung, Ordnung).");
{
  const s = base("A2 – Einordnung: Bildungsbürgertum um 1800");
  L2.forEach(([m, w], i) => {
    const y = 1.45 + i * 0.93;
    rect(s, 0.5, y, 5.9, 0.82, WHITE, { line: PAPER2 });
    txt(s, m, { x: 0.7, y, w: 5.6, h: 0.82, valign: "middle", fontSize: 21 });
    txt(s, "→", { x: 6.4, y, w: 0.55, h: 0.82, align: "center", valign: "middle", color: GOLD, bold: true });
    rect(s, 6.95, y, 5.88, 0.82, PAPER2);
    txt(s, w, { x: 7.15, y, w: 5.6, h: 0.82, valign: "middle", fontSize: 21, bold: true, color: GREEN });
  });
  s.addNotes("Zwei Stichproben, dann aufdecken; verbessern mit Grün. Entscheidend ist die Verbindung Merkmal → bürgerlicher Wert mit Begründung. Zurück zum Ziel: „Könnt ihr Merkmale herausarbeiten und einordnen?“");
}
verlauf(3, "Ihr wisst jetzt, wie das Bürgertum 1806 Weihnachten gefeiert hat. Genau so genau und anschaulich führt ihr uns am 21.12. in eure Zeit.");

// Teil 4: Präsentationsauftrag 21.12. und neues Raster
{
  const s = base("Am 21.12.: Führt uns in eure Zeit", { time: "8 Min." });
  [["Quelle", "Zeigt mindestens eine Originalquelle von um 1800 – Text, Rezept, Spielbeschreibung, Liedfassung oder Bild – und erklärt sie."],
   ["Erklären", "Erklärt euren Gegenstand historisch: Wer feierte so? Was bedeutete er? Was ist heute anders?"],
   ["Erleben", "Lasst uns ihn gemeinsam erleben – nach historischer Vorlage: Originalrezept, überlieferte Schrittfolge, Spielregeln oder Liedfassung der Zeit."]].forEach(([k, v], i) => {
    const y = 1.5 + i * 1.75;
    rect(s, 0.5, y, 2.6, 1.55, GREEN);
    txt(s, k, { x: 0.5, y, w: 2.6, h: 1.55, fontFace: HEAD, bold: true, color: PAPER, align: "center", valign: "middle" });
    rect(s, 3.1, y, 9.73, 1.55, WHITE, { line: PAPER2 });
    txt(s, v, { x: 3.4, y, w: 9.2, h: 1.55, valign: "middle", fontSize: 24 });
  });
  txt(s, "Nicht irgendwas: nicht einfach tanzen, nicht einfach Kekse hinstellen.", { x: 0.5, y: 6.75, w: 12.33, h: 0.55, bold: true, color: RED, fontSize: 22 });
  s.addNotes("Maßstab ist die Szene von 1806: So genau, wie Schleiermacher die Bescherung zeigt, sollen die Gruppen ihren Gegenstand zeigen. Zeit je Gruppe: höchstens 8 Min. Vortrag + 6 Min. Mitmachen; jede/r spricht mindestens 2 Min. über einen eigenen Teil (Einzelnote).");
}
{
  const s = base("Bewertung: Einzelnote, 40 Punkte");
  [["Historische Genauigkeit und Quelle", "Originalquelle vorgestellt und erschlossen; Gegenstand zeitlich korrekt"],
   ["Erklären und Einordnen", "eigener Teil erklärt; Bezug zum Bürgertum um 1800; Unterschied zu heute"],
   ["Gemeinsam erleben", "nach historischer Vorlage, gut angeleitet, alle beteiligt, Aufwand erkennbar"],
   ["Vortrag und Führung", "frei und anschaulich; führt durch die Zeit; Zeit eingehalten; sichere Antwort auf eine Rückfrage"]].forEach(([k, v], i) => {
    const y = 1.45 + i * 1.12;
    rect(s, 0.5, y, 12.33, 1.0, i % 2 ? PAPER2 : WHITE, { line: PAPER2 });
    txt(s, k, { x: 0.7, y, w: 4.2, h: 1.0, bold: true, color: GREEN, valign: "middle", fontSize: 22 });
    txt(s, v, { x: 5.0, y, w: 6.6, h: 1.0, valign: "middle", fontSize: 20 });
    txt(s, "10", { x: 11.7, y, w: 0.95, h: 1.0, bold: true, color: RED, align: "right", valign: "middle" });
  });
  rect(s, 0.5, 6.0, 12.33, 1.05, WHITE, { line: RED, lw: 2 });
  txt(s, [{ text: "Ohne historische Vorlage ", options: { bold: true, color: RED } }, { text: "(gekaufte Kekse, beliebiger Tanz, Spiel ohne Quelle): bei „Gemeinsam erleben“ höchstens 3 Punkte." }], { x: 0.8, y: 6.0, w: 11.8, h: 1.05, valign: "middle", fontSize: 22 });
  s.addNotes("Dieses Raster ersetzt das am 14.12. ausgeteilte. Klar ansagen: schärfer, weil es um historische Genauigkeit geht – nach dem Maßstab der Schleiermacher-Szene.");
}
{
  const s = base("Plant eure Präsentation", { time: "12 Min." });
  txt(s, ["Bestimmt die Originalquelle, mit der ihr arbeitet.", "Legt fest, was wir gemeinsam erleben – und nach welcher Vorlage.", "Verteilt die Teile: Jede und jeder übernimmt einen eigenen Teil.", "Haltet fest, wer bis Montag was vorbereitet und mitbringt."].map((x, i) => ({ text: (i + 1) + "  " + x, options: { breakLine: i < 3, paraSpaceAfter: 14 } })), { x: 0.6, y: 1.6, w: 12.1, h: 4.4, fontSize: 26 });
  s.addNotes("AUFGABENVERSTÄNDNIS: „Was legt ihr als Erstes fest? Was steht am Ende auf eurer Karte?“ Herumgehen: Hat jede Gruppe eine echte Quelle um 1800? Ist jede Person einem eigenen Teil zugeordnet? Hat die Essensgruppe ein historisches Rezept (Zutatenliste wegen Allergien)?");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Weihnachten_1800", "Praesentation_Schleiermacher_1806.pptx") });
