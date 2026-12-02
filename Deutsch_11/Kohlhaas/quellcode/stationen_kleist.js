// Stationskarten „Kleists Leben“ – Mini-Rallye in der Stunde „Was ist das für ein Mensch?“ (Do 3.12.)
// Gestaltung wie die Rollenkarten der Internetrallye (Symbole als PNG, eine A4-Seite pro Station)
const fs = require("fs");
const D = require("./daten_kleist");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, ImageRun, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", GOLD = "E8A33D", GOLDL = "FDF3E3", RED = "D9534F", GREEN = "2E9E6B";
const W = 7391; // A5 hoch, Ränder 500
const ICON = (n, s = 22) => new ImageRun({ type: "png", data: fs.readFileSync(`icons/${n}.png`), transformation: { width: s, height: s } });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noB = { top: none, bottom: none, left: none, right: none };
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 250, lineRule: LineRuleType.AUTO } });
const cell = (children, w, o = {}) => new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 100, bottom: o.mb ?? 90, left: o.ml ?? 180, right: o.mr ?? 180 }, borders: o.borders || noB });
const tbl = (widths, cells) => new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows: [new TableRow({ cantSplit: true, children: cells })] });
const box = (children, fill, line, lw = 36) => tbl([W], [cell(children, W, { fill, borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: lw, color: line } } })]);
const ih = (icon, text, color = NAVY, size = 23) => p([ICON(icon, 20), t("  " + text, { font: "Cambria", bold: true, size, color })], { after: 60 });
const gap = (a = 30) => new Paragraph({ children: [t("", { size: 10 })], spacing: { before: 0, after: a, line: 120, lineRule: LineRuleType.EXACT } });
const runs = (arr, size = 22) => arr.map(([x, b]) => t(x, { bold: b, size, color: b ? NAVY : "000000" }));
const bullet = (x) => p([t("•  ", { color: NAVY, bold: true }), t(x)], { indent: { left: 280, hanging: 200 }, after: 20 });
const chipBorders = { top: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, bottom: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, left: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" }, right: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" } };
function chips(words) {
  const all = [...words, "+ euer eigenes Suchwort"]; const w = Math.floor(W / all.length);
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: all.map(() => w), rows: [new TableRow({ children: all.map((x, k) => {
    const last = k === all.length - 1;
    return cell([p(t(x, { size: 18, bold: true, color: last ? "FFFFFF" : NAVY }), { after: 0, align: AlignmentType.CENTER })], w, { fill: last ? NAVY : LIGHT2, mt: 60, mb: 60, ml: 100, mr: 100, valign: VerticalAlign.CENTER, borders: chipBorders });
  }) })] });
}

function karte(s) {
  const HW = [1100, W - 1100 - 1150, 1150];
  const half = Math.floor((W - 160) / 2);
  return [
    tbl(HW, [
      cell([p(ICON(s.icon, 36), { after: 0, align: AlignmentType.CENTER })], HW[0], { fill: NAVY, valign: VerticalAlign.CENTER, mt: 80, mb: 80 }),
      cell([p(t("MINI-RALLYE · KLEISTS LEBEN", { size: 18, bold: true, color: "B9C6E8" }), { after: 60 }), p(t(s.titel, { font: "Cambria", size: 34, bold: true, color: "FFFFFF" }), { after: 0, line: 340 })], HW[1], { fill: NAVY, valign: VerticalAlign.CENTER, ml: 60 }),
      cell([p(t("STATION", { size: 18, bold: true, color: MUTED }), { after: 0, align: AlignmentType.CENTER }), p(t(String(s.nr), { font: "Cambria", size: 42, bold: true, color: NAVY }), { after: 0, align: AlignmentType.CENTER, line: 380 })], HW[2], { fill: LIGHT2, valign: VerticalAlign.CENTER }),
    ]),
    p(t("Prüft an Kleists Leben, ob sich unsere Vermutung aus dem Brief bestätigt: Was ist das für ein Mensch?", { italics: true, size: 21, color: "2B3550" }), { before: 80, after: 60 }),
    box([ih("auftrag", "Euer Auftrag", NAVY), p(runs(s.auftrag), { after: s.zitat ? 80 : 0 }),
      ...(s.zitat ? [p(t(s.zitat, { font: "Cambria", italics: true, size: 24 }), { after: 60 }), p(runs(s.zitatAuftrag), { after: 0 })] : []),
    ], GOLDL, GOLD),
    gap(),
    ih("fragen", "Leitfragen"),
    ...s.fragen.map(bullet),
    gap(10),
    ih("suche", "Suchwörter und Startlink"),
    chips(s.such),
    p([t("Startlink: ", { bold: true, size: 19, color: NAVY }), t(s.links.join("  ·  "), { size: 19 })], { before: 80, after: 0 }),
    gap(),
    box([
      p([ICON("auftrag", 22), t("  Euer Produkt", { font: "Cambria", bold: true, size: 23, color: NAVY }), t("     "), ICON("zeit", 20), t("  13 Min. · zu zweit suchen, jeder schreibt", { bold: true, size: 18, color: MUTED })], { after: 80 }),
      p([t("Schreibt jeder ", { size: 22 }), t("2–3 Sätze ins Heft", { bold: true, size: 22 }), t(":", { size: 22 })], { after: 60 }),
      p([t("① ", { bold: true, color: NAVY }), t("Ein Fakt aus Kleists Leben", { bold: true }), t(" – mit Quelle (URL)")], { after: 40 }),
      p([t("② ", { bold: true, color: NAVY }), t("„Das zeigt, dass Kleist ein Mensch war, der …“", { bold: true })], { after: 80 }),
      p([t("Muster:  ", { bold: true, color: GOLD, size: 20 }), t("[Fakt aus seinem Leben] (Quelle: …). Das zeigt, dass Kleist ein Mensch war, der …", { italics: true, size: 20, color: "2B3550" })], { after: 70 }),
      p([ICON("check", 20), t("  Fertig? Fakt mit Quelle? Satz „Das zeigt, dass …“ mit Komma?", { bold: true, size: 19, color: GREEN })], { after: 0 }),
    ], LIGHT, NAVY),
    gap(),
    p([ICON("tipp", 18), t("  Startlink zuerst öffnen – dort steht fast alles.   ", { size: 19 }), ICON("ki", 18), t("  KI darf helfen, aber jeder Fakt braucht eine echte Quelle.", { size: 19, color: "8A2B27" })], { before: 40, after: 0 }),
    new Paragraph({ children: [], spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT } }),
  ];
}

const footer = new Footer({ children: [p(t("Deutsch 11 · Mini-Rallye „Kleists Leben“", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 24 } } } },
  sections: D.STATIONEN.map((s) => ({ properties: { page: { size: { width: 8391, height: 11906 }, margin: { top: 450, bottom: 450, left: 500, right: 500, footer: 220 } } }, footers: { default: footer }, children: karte(s) })),
});
Packer.toBuffer(doc).then((b) => { fs.writeFileSync("../Kleist_Einstieg/Stationskarten_Kleist.docx", b); });
