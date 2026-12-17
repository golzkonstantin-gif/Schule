// Arbeitsblatt (1 Seite): Originalquelle F. Schleiermacher, „Die Weihnachtsfeier. Ein Gespräch“ (Halle 1806), S. 3–7, gekürzt + Aufgaben
// Aus der Fraktur der Erstausgabe (Digitalisat Bayerische Staatsbibliothek) in Antiqua übertragen; Rechtschreibung und Zeichensetzung
// des Originals (ſ → s). Oberstufenregel: nur Quelle, höchstens gekürzt, keine Worterklärungen. Blocksatz, feste Zeilen.
// Gestaltung thematisch (Wunsch 16.12.: nicht immer dasselbe Layout): Weihnachtsfarben Tannengrün/Weinrot/Gold, Fraktur-Ausschnitt
// der Erstausgabe im Kopf, Doppellinien statt Farbband, Zeilennummern außen, Aufgabenkasten unten (nur Aufgaben, keine organisatorischen Hinweise).
const fs = require("fs");
const { umbrechen } = require("./umbruch");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType, ImageRun } = require("docx");
const GREEN = "2F5D46", RED = "8E2C2C", GOLD = "B8913A", PAPER = "FBF6EC", MUTED = "6B6355";
const W = 10206, NW = 480, PT = 11.5, SZ = 23, LINE = 290;

const ABSAETZE = [
  "Der freundliche Saal war festlich aufgeschmükkt, alle Fenster des Hauses hatten ihre Blumen an ihn abgetreten; aber die Vorhänge waren nicht herunter gelassen, damit der hereinleuchtende Schnee an die Jahrszeit erinnern möchte. Was von Kupferstichen und Gemälden sich auf das heilige Fest bezog, zierte die Wände, und ein Paar schöne Blätter dieser Art waren das Geschenk der Hausfrau an ihren Gatten. Die zahlreich und hoch gestellten durchscheinenden Lampen verbreiteten ein feierliches Licht, welches doch zugleich schalkhaft mit der Neugierde spielte. Denn die bekannten Dinge zeigte es deutlich genug; das Fremde aber und Neue konnte nur langsam und bei genauer Betrachtung recht bestimmt wahrgenommen werden. So hatte es die heitere und verständige Ernestine angeordnet, damit nur allmählig die halb im Scherz halb ernsthaft aufgeregte Ungeduld sich befriedigte, und die bunten kleinen Gaben noch ein Weilchen von einem vergrößernden Schimmer umgeben blieben.",
  "Alle nämlich, die den eng verbundenen Kreis bildeten, Männer und Frauen, Jünglinge und Mädchen hatten es diesmal ihr übertragen, das, womit sie einander erfreuen wollten, einem Jeden zusammenzustellen, und so was vereinzelt unscheinbar würde, zu einem stattlichen Ganzen zu ordnen. Nun hatte sie es vollbracht. Wie man in einem Wintergarten zwischen den immergrünen Stauden die kleinen Blüthen des Galanthus und der Viole noch unter dem Schnee oder unter der schirmenden Dekke des Mooses hervorholen muß: so war Jedem sein Gebiet durch Epheu, Myrthen und Amaranthen eingehegt, und das zierlichste lag unter weißen Dekken oder bunten Tüchern verhüllt, indeß die größeren Geschenke rund umher oder unter den Tafeln mußten aufgesucht werden. Die Namenszeichen fanden sich mit eßbaren Kleinigkeiten geschrieben auf den Dekken, und Jedem lag nun ob, zu den einzelnen Gaben den Geber aufzufinden. Die Gesellschaft wartete in den anstoßenden Zimmern, und die Ungeduld gab dem Scherz, der unterdeß getrieben wurde, einen leichten Stachel. Unter dem Vorwande zu errathen oder zu verrathen, wurden Gaben ersonnen, deren Beziehung auf kleine Fehler und Gewohnheiten, auf lustige Vorfälle und lächerliche Mißverständnisse oder Verlegenheiten nicht zu verkennen waren; und wem ein kleiner Streich dieser Art gespielt war, der säumte nicht, ihn nach allen Seiten hin zu erwiedern. […]",
  "Nicht lange so öffnete Ernestine die Thüre, an der sie angelehnt stehen blieb. Allein anstatt daß die muntere Schaar begierig, wie man erwarten sollte, zu den besezten Tafeln geeilt wäre, wendeten sich in der Mitte des Saales, wo man das Ganze überschauen konnte, alle Blikke auf sie. So schön war die Anordnung und ein so vollkommner Ausdrukk ihres Sinnes, daß unbewußt und nothwendig Gefühl und Auge zu ihr hingezogen wurden. Halb im Dunkel stand sie da, und gedachte sich unbemerkt an den geliebten Gestalten und an der leichten Freude zu ergözen: aber sie war es, an der sich alles zuerst ergözte. Als hätte man das übrige schon genossen, und als wäre sie die Geberin von Allem, so sammelte man sich um sie her.",
];
const AUFGABEN = [
  ["A1", "herausarbeiten", "Arbeite aus dem Text Merkmale der Weihnachtsfeier um 1800 heraus."],
  ["A2", "einordnen", "Ordne die Merkmale in den historischen Zusammenhang des Bildungsbürgertums um 1800 ein."],
];
// Lösungsfassung (nur Lehrkraft): Merkmal (A1) unterstrichen, Farbe = bürgerlicher Wert (A2)
const WERTE = {
  P: ["2F6FB3", "Privatheit: Feier im eigenen Haus"],
  F: ["2E9E6B", "Familie und Freundschaft: der enge Kreis"],
  G: ["C0392B", "Gefühl und Innerlichkeit"],
  B: ["7B4FA0", "Bildung und Kunst"],
  O: ["D9822B", "Ordnung und Maß"],
  H: ["C2185B", "Rolle der Hausfrau"],
  W: ["8A6A3B", "Wohlstand: Zucker als Luxus"],
};
const MARKEN = [
  ["Der freundliche Saal war festlich aufgeschmükkt", "P"],
  ["alle Fenster des Hauses hatten ihre Blumen an ihn abgetreten", "P"],
  ["Was von Kupferstichen und Gemälden sich auf das heilige Fest bezog, zierte die Wände", "B"],
  ["ein Paar schöne Blätter dieser Art waren das Geschenk der Hausfrau an ihren Gatten", "B"],
  ["ein feierliches Licht, welches doch zugleich schalkhaft mit der Neugierde spielte", "G"],
  ["So hatte es die heitere und verständige Ernestine angeordnet", "H"],
  ["die bunten kleinen Gaben", "O"],
  ["den eng verbundenen Kreis bildeten, Männer und Frauen, Jünglinge und Mädchen", "F"],
  ["hatten es diesmal ihr übertragen", "H"],
  ["womit sie einander erfreuen wollten", "F"],
  ["zu einem stattlichen Ganzen zu ordnen", "O"],
  ["so war Jedem sein Gebiet durch Epheu, Myrthen und Amaranthen eingehegt", "O"],
  ["das zierlichste lag unter weißen Dekken oder bunten Tüchern verhüllt", "G"],
  ["Die Namenszeichen fanden sich mit eßbaren Kleinigkeiten geschrieben", "W"],
  ["zu den einzelnen Gaben den Geber aufzufinden", "F"],
  ["Die Gesellschaft wartete in den anstoßenden Zimmern", "G"],
  ["Gaben ersonnen, deren Beziehung auf kleine Fehler und Gewohnheiten", "F"],
  ["Nicht lange so öffnete Ernestine die Thüre", "H"],
  ["alle Blikke auf sie", "G"],
  ["Gefühl und Auge zu ihr hingezogen", "G"],
  ["an den geliebten Gestalten", "F"],
  ["Als hätte man das übrige schon genossen", "G"],
];
let nr = 0;
const BLOECKE = ABSAETZE.map((a) => umbrechen(a, PT, 478).map((z) => ({ nr: ++nr, z })));
// Markierungsbereiche je Absatz (Zeichenpositionen im Absatz; Zeilen = Absatz an Leerzeichen getrennt)
const BEREICHE = ABSAETZE.map((a) => MARKEN.filter(([ph]) => a.includes(ph)).map(([ph, k]) => { const i = a.indexOf(ph); return [i, i + ph.length, k]; }));
{ const gefunden = BEREICHE.flat().length; if (gefunden !== MARKEN.length) throw new Error("Markierung nicht gefunden: " + (MARKEN.length - gefunden)); }
function zeilenRuns(b, bi, loesung) {
  const runs = []; let off = 0;
  b.forEach((x, k) => {
    const start = ABSAETZE[bi].indexOf(x.z, off); off = start + x.z.length;
    if (!loesung) { runs.push(t(x.z, { br: k ? 1 : 0 })); return; }
    // Zeile in Stücke zerlegen
    const cuts = new Set([0, x.z.length]);
    BEREICHE[bi].forEach(([a, e]) => { if (e > start && a < start + x.z.length) { cuts.add(Math.max(0, a - start)); cuts.add(Math.min(x.z.length, e - start)); } });
    const c = [...cuts].sort((m, n) => m - n);
    c.slice(0, -1).forEach((v, j) => {
      const teil = x.z.slice(v, c[j + 1]); const g = start + v;
      const m = BEREICHE[bi].find(([a, e]) => g >= a && g < e);
      runs.push(new TextRun({ text: teil, font: "Calibri", size: SZ, break: j === 0 && k ? 1 : undefined, color: m ? WERTE[m[2]][0] : "000000", underline: m ? { type: "thick", color: WERTE[m[2]][0] } : undefined }));
    });
  });
  return runs;
}

const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noB = { top: none, bottom: none, left: none, right: none };
const rule = (c, s, st = BorderStyle.SINGLE) => ({ style: st, size: s, color: c });
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || SZ, bold: o.bold, italics: o.italics, color: o.color || "000000", break: o.br, characterSpacing: o.cs, smallCaps: o.sc });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 260, lineRule: LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 0, bottom: o.mb ?? 0, left: o.ml ?? 100, right: o.mr ?? 100 }, borders: o.borders || noB });

function bauen(loesung) {
// Kopf: Fraktur-Ausschnitt der Erstausgabe + Titel, gerahmt von goldenen Doppellinien
const IMG_W = 230, IMG_H = Math.round(230 * 611 / 1600);
const KW = [3700, W - 3700];
const kopf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: KW, borders: { top: rule(GOLD, 18, BorderStyle.DOUBLE), bottom: rule(GOLD, 18, BorderStyle.DOUBLE), left: none, right: none, insideHorizontal: none, insideVertical: none }, rows: [new TableRow({ children: [
  cell([new Paragraph({ children: [new ImageRun({ type: "jpg", data: fs.readFileSync("icons/fraktur_1806.jpg"), transformation: { width: IMG_W, height: IMG_H } })], spacing: { before: 0, after: 0 } }),
    p(t("Erstausgabe 1806, S. 3", { size: 15, italics: true, color: MUTED }), { before: 20, after: 0 })], KW[0], { mt: 110, mb: 90, ml: 0, valign: VerticalAlign.CENTER }),
  cell([
    p(t(loesung ? "LÖSUNG · NUR FÜR DIE LEHRKRAFT" : "QUELLE · WEIHNACHTEN UM 1800", { size: 17, bold: true, color: RED, cs: 40 }), { after: 40 }),
    p(t("Die Weihnachtsfeier", { font: "Cambria", size: 46, bold: true, color: GREEN }), { after: 0, line: 420 }),
    p(t("Friedrich Schleiermacher · Ein Gespräch · Halle 1806", { font: "Cambria", size: 22, color: MUTED }), { before: 20, after: 0 }),
    p(t("Anfang des Buches (S. 3–7), gekürzt", { size: 18, italics: true, color: MUTED }), { before: 10, after: 0 }),
  ], KW[1], { mt: 110, mb: 90, ml: 300, valign: VerticalAlign.CENTER }),
] })] });

// Text: Blocksatz, Zeilennummern rechts außen (jede fünfte) hinter goldener Linie
const sp = { before: 0, after: 70, line: LINE, lineRule: LineRuleType.EXACT };
const rows = BLOECKE.map((b, bi) => new TableRow({ children: [
  cell([new Paragraph({ children: zeilenRuns(b, bi, loesung), alignment: AlignmentType.BOTH, spacing: sp })], W - NW, { ml: 0, mr: 120 }),
  cell([new Paragraph({ children: b.map((x, k) => new TextRun({ text: x.nr % 5 === 0 ? String(x.nr) : " ", font: "Calibri", size: 16, color: GOLD, bold: true, break: k ? 1 : 0 })), spacing: sp })], NW, { ml: 130, mr: 0, borders: { left: rule(GOLD, 6), top: none, bottom: none, right: none } }),
] }));
const textTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W - NW, NW], rows });

const QUELLE = "Friedrich Schleiermacher: Die Weihnachtsfeier. Ein Gespräch. Halle: Schimmelpfennig und Kompagnie 1806, S. 3–7 (gekürzt; Auslassung mit […] gekennzeichnet). Digitalisat der Bayerischen Staatsbibliothek München. Aus der Fraktur übertragen; Rechtschreibung und Zeichensetzung des Originals.";

// Aufgabenkasten: Pergamentton, tannengrüner Balken links
const AW = [160, W - 160];
const aufgaben = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: AW, rows: [new TableRow({ children: [
  cell([p(t(""), { after: 0 })], AW[0], { fill: GREEN }),
  cell([
    p(t("Aufgaben", { font: "Cambria", size: 26, bold: true, color: GREEN }), { after: 60 }),
    ...AUFGABEN.map(([k, op, txt], i) => p([t(k + "  ", { bold: true, color: RED, size: 22 }), t(op + "  ", { size: 18, bold: true, color: GOLD, sc: true, cs: 20 }), t(txt, { size: 22, color: "1F1A12" })], { after: i ? 0 : 50 })),
  ], AW[1], { fill: PAPER, mt: 100, mb: 110, ml: 240, mr: 200 }),
] })] });

const LW = [160, W - 160];
const legende = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: LW, rows: [new TableRow({ children: [
  cell([p(t(""), { after: 0 })], LW[0], { fill: RED }),
  cell([
    p([t("Lösung", { font: "Cambria", size: 26, bold: true, color: RED }), t("   unterstrichen = Merkmal (A1) · Farbe = bürgerlicher Wert (A2)", { size: 18, italics: true, color: MUTED })], { after: 50 }),
    new Table({ width: { size: W - 600, type: WidthType.DXA }, columnWidths: [(W - 600) / 2, (W - 600) / 2], rows: [0, 1, 2, 3].map((r) => new TableRow({ children: [0, 1].map((c) => { const key = Object.keys(WERTE)[r * 2 + c]; return cell(key ? [p([t("▬ ", { color: WERTE[key][0], bold: true, size: 20 }), t(WERTE[key][1], { size: 19, color: WERTE[key][0], bold: true })], { after: 10 })] : [p(t(""), { after: 0 })], (W - 600) / 2, { ml: 0 }); }) })) }),
  ], LW[1], { fill: PAPER, mt: 90, mb: 90, ml: 240, mr: 200 }),
] })] });
const footer = new Footer({ children: [p(t("Deutsch 11 · Weihnachten um 1800 · Quelle: Schleiermacher 1806", { size: 15, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: SZ } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 560, bottom: 480, left: 850, right: 850, footer: 240 } } }, footers: { default: footer }, children: [
    new Paragraph({ children: [], border: { bottom: rule(GOLD, 12, BorderStyle.DOUBLE) }, spacing: { before: 0, after: 0, line: 60, lineRule: LineRuleType.EXACT } }),
    kopf,
    new Paragraph({ children: [], border: { top: rule(GOLD, 12, BorderStyle.DOUBLE) }, spacing: { before: 0, after: 140, line: 60, lineRule: LineRuleType.EXACT } }),
    textTab,
    p(t(QUELLE, { size: 15, italics: true, color: MUTED }), { before: 40, after: 120, align: AlignmentType.BOTH }),
    loesung ? legende : aufgaben,
  ] }],
});
fs.mkdirSync("../Weihnachten_1800", { recursive: true });
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Weihnachten_1800/Quelle_Schleiermacher_1806" + (loesung ? "_Loesung" : "") + ".docx", b));
}
bauen(false);
bauen(true);
console.log("Zeilen:", nr);
