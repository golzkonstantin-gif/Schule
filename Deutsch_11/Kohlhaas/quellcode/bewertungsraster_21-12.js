// Bewertungsraster für die Gruppenpräsentationen am 21.12. („Weihnachten um 1800“) – je Gruppe eine Seite (quer), nur Lehrkraft
// Einzelnote: 4 Kriterien × 10 Punkte mit Bandbeschreibungen; Deckel „ohne historische Vorlage höchstens 3“ beim Erleben;
// Spalten für bis zu 4 Personen; gruppenspezifische Erwartung aus den Gruppenkarten. Thematische Gestaltung (Weihnachtsfarben).
const fs = require("fs");
const D = require("./daten_weihnachten");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType, PageOrientation, HeightRule, ImageRun } = require("docx");
const GREEN = "2F5D46", RED = "8E2C2C", GOLD = "B8913A", PAPER = "FBF6EC", PAPER2 = "F3EAD8", MUTED = "6B6355", INK = "1F1A12";
const W = 15138;

const BAENDER = ["10–9", "8–6", "5–3", "2–0"];
const KRITERIEN = [
  { k: D.KRIT[0][0], e: D.KRIT[0][1], b: [
    "Originalquelle um 1800 vorgestellt, erschlossen und gedeutet; durchgehend zeitlich korrekt",
    "Quelle vorgestellt und erklärt; kleine Ungenauigkeiten",
    "Quelle nur gezeigt oder nicht aus der Zeit; mehrere Fehler",
    "keine Quelle; zeitlich falsch"] },
  { k: D.KRIT[1][0], e: D.KRIT[1][1], b: [
    "eigener Teil klar erklärt (wer, wann, warum); Bezug zum Bürgertum und Unterschied zu heute überzeugend",
    "verständlich erklärt; Bezug zum Bürgertum oder zu heute knapp",
    "überwiegend aufgezählt; Bezug fehlt teilweise",
    "kaum erklärt, kein Bezug"] },
  { k: D.KRIT[2][0], e: D.KRIT[2][1], b: [
    "nach historischer Vorlage, gut angeleitet, alle beteiligt; Aufwand deutlich",
    "Vorlage erkennbar; Anleitung mit kleinen Schwächen",
    "Vorlage nur teilweise; Anleitung unklar – ohne Vorlage höchstens 3",
    "kaum oder kein gemeinsames Erleben"] },
  { k: D.KRIT[3][0], e: D.KRIT[3][1], b: [
    "frei und anschaulich; führt durch die Zeit; Zeit eingehalten; Rückfrage sicher beantwortet",
    "überwiegend frei; kleine Unsicherheiten bei Zeit oder Rückfrage",
    "häufig abgelesen; Zeit deutlich verfehlt; Rückfrage unsicher",
    "abgelesen, kaum verständlich; Rückfrage nicht beantwortet"] },
];

const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const ln = (c = "D9CBB0", s = 6) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const all = (b) => ({ top: b, bottom: b, left: b, right: b });
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 18, bold: o.bold, italics: o.italics, color: o.color || INK, characterSpacing: o.cs });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, pageBreakBefore: o.pb, spacing: { before: o.before ?? 0, after: o.after ?? 30, line: o.line ?? 235, lineRule: LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.borders || all(ln()), verticalAlign: o.valign || VerticalAlign.CENTER, margins: { top: o.mt ?? 50, bottom: o.mb ?? 50, left: o.ml ?? 90, right: o.mr ?? 90 }, columnSpan: o.span });
const row = (cells, h) => new TableRow({ children: cells, cantSplit: true, height: h ? { value: h, rule: HeightRule.ATLEAST } : undefined });

// Spaltenbreiten: Kriterium | 4 Bänder | 4 Personen
const KW = 3000, BW = 1660, PW = (W - KW - 4 * BW) / 4;
const CW = [KW, BW, BW, BW, BW, PW, PW, PW, PW];
const hdr = (x, w, o = {}) => cell(p(t(x, { bold: true, color: o.color || "FFFFFF", size: o.size || 17 }), { after: 0, align: AlignmentType.CENTER }), w, { fill: o.fill || GREEN });

function seite(g, i) {
  const kopf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W - 3600, 3600], rows: [row([
    cell([
      p(t("BEWERTUNGSRASTER · PRÄSENTATIONEN AM 21.12. · NUR FÜR DIE LEHRKRAFT", { size: 15, bold: true, color: GOLD, cs: 30 }), { after: 20 }),
      p([new ImageRun({ type: "png", data: fs.readFileSync(`icons/${g.icon}.png`), transformation: { width: 24, height: 24 } }), t("  Gruppe " + g.nr + " · " + g.titel, { font: "Cambria", size: 34, bold: true, color: "FFFFFF" })], { after: 0 }),
    ], W - 3600, { fill: GREEN, borders: all(none), mt: 90, mb: 90, ml: 220 }),
    cell([
      p(t("Einzelnote · je Kriterium 10 Punkte", { size: 17, bold: true, color: GREEN }), { after: 20 }),
      p(t("Vortrag ≤ 8 Min. · Erleben ≤ 6 Min. · jede/r ≥ 2 Min.", { size: 16, color: MUTED }), { after: 20 }),
      p([t("Zeit: Vortrag ____  Erleben ____", { size: 16, color: INK })], { after: 0 }),
    ], 3600, { fill: PAPER2, borders: all(none), ml: 200 }),
  ])] });

  const erwartung = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2200, W - 2200], rows: [
    row([cell(p(t("Erwartet", { bold: true, color: RED, size: 17 }), { after: 0 }), 2200, { fill: PAPER, borders: all(ln(GOLD)) }),
      cell([p(t(g.konkret, { size: 17 }), { after: 10 }), p([t("Quelle um 1800: ", { bold: true, size: 17, color: GREEN }), t("________________________________________________", { size: 17, color: MUTED })], { after: 0 })], W - 2200, { fill: PAPER, borders: all(ln(GOLD)) })]),
  ] });

  const kopfzeile = row([
    cell(p(t("Kriterium", { bold: true, color: "FFFFFF", size: 17 }), { after: 0 }), KW, { fill: GREEN }),
    ...BAENDER.map((b) => hdr(b + " Punkte", BW)),
    ...[1, 2, 3, 4].map((n) => cell([p(t("Name " + n, { bold: true, color: GOLD, size: 15 }), { after: 30, align: AlignmentType.CENTER }), p(t("", { size: 17 }), { after: 0 })], PW, { fill: PAPER2 })),
  ], 620);
  const krit = KRITERIEN.map((c, ci) => row([
    cell([p(t(c.k, { bold: true, color: GREEN, size: 18 }), { after: 20 }), p(t(c.e, { size: 15, color: MUTED }), { after: 0 })], KW, { fill: ci % 2 ? WHITE() : PAPER }),
    ...c.b.map((b) => cell(p(t(b, { size: 15 }), { after: 0 }), BW, { valign: VerticalAlign.TOP })),
    ...[1, 2, 3, 4].map(() => cell(p(t("/ 10", { size: 15, color: "B9AE96" }), { after: 0, align: AlignmentType.RIGHT }), PW, { valign: VerticalAlign.BOTTOM })),
  ], 980));
  const deckel = row([
    cell(p([t("Deckel ", { bold: true, color: RED, size: 17 }), t("„Erleben“ ohne historische Vorlage → höchstens 3", { size: 15 })], { after: 0 }), KW + 4 * BW, { span: 5, fill: "FCEDEC" }),
    ...[1, 2, 3, 4].map(() => cell(p(t("☐", { size: 22, color: RED }), { after: 0, align: AlignmentType.CENTER }), PW, { fill: "FCEDEC" })),
  ], 420);
  const summe = row([
    cell(p(t("Summe", { bold: true, color: GREEN, size: 18 }), { after: 0 }), KW + 4 * BW, { span: 5, fill: PAPER2 }),
    ...[1, 2, 3, 4].map(() => cell(p(t("/ 40", { size: 16, bold: true, color: GREEN }), { after: 0, align: AlignmentType.RIGHT }), PW, { fill: PAPER2, valign: VerticalAlign.BOTTOM })),
  ], 480);
  const note = row([
    cell(p(t("Note", { bold: true, color: GREEN, size: 18 }), { after: 0 }), KW + 4 * BW, { span: 5, fill: PAPER2 }),
    ...[1, 2, 3, 4].map(() => cell(p(t(""), { after: 0 }), PW, { fill: PAPER2 })),
  ], 480);
  const rueck = row([
    cell([p(t("Rückfrage zum eigenen Teil / Notizen", { bold: true, color: GREEN, size: 17 }), { after: 0 })], KW + 4 * BW, { span: 5 }),
    ...[1, 2, 3, 4].map(() => cell(p(t(""), { after: 0 }), PW)),
  ], 900);
  const tab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: CW, rows: [kopfzeile, ...krit, deckel, summe, note, rueck] });
  return [
    ...(i ? [new Paragraph({ children: [], pageBreakBefore: true, spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT } })] : []),
    kopf, p(t(""), { after: 60 }), erwartung, p(t(""), { after: 60 }), tab,
  ];
}
function WHITE() { return "FFFFFF"; }

const footer = new Footer({ children: [p(t("Deutsch 11 · Weihnachten um 1800 · Bewertungsraster Präsentationen 21.12. · nur für die Lehrkraft", { size: 14, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 18 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 500, bottom: 420, left: 850, right: 850, footer: 220 } } }, footers: { default: footer },
    children: D.GRUPPEN.flatMap((g, i) => seite(g, i)) }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Weihnachten_1800/Bewertungsraster_Gruppen_21-12.docx", b));
