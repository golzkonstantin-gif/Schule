// Präsentationen 21.12. „Weihnachten um 1800“: Auftragsblatt (alle), Gruppenkarten (je Gruppe), Bewertungsbogen (Lehrkraft)
const fs = require("fs");
const D = require("./daten_weihnachten");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, ImageRun, LineRuleType, PageOrientation, HeightRule } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", RED = "D9534F", GOLDL = "FDF3E3", GREENL = "EEF7F1";
const ICON = (n, s = 22) => new ImageRun({ type: "png", data: fs.readFileSync(`icons/${n}.png`), transformation: { width: s, height: s } });
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, pageBreakBefore: o.pb, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 40, line: o.line ?? 250, lineRule: LineRuleType.AUTO } });
const ln = (c = "B9C6E8") => ({ style: BorderStyle.SINGLE, size: 6, color: c });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const all = (b) => ({ top: b, bottom: b, left: b, right: b });
const cell = (children, w, o = {}) => new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.borders || all(ln()), verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 60, bottom: o.mb ?? 60, left: o.ml ?? 110, right: 110 }, columnSpan: o.span });
const row = (cells, o = {}) => new TableRow({ children: cells, cantSplit: true, height: o.h ? { value: o.h, rule: HeightRule.ATLEAST } : undefined });
const hdr = (x, w, o = {}) => cell(p(t(x, { bold: true, color: "FFFFFF", size: o.size || 18 }), { after: 0, align: o.center ? AlignmentType.CENTER : undefined }), w, { fill: NAVY, valign: VerticalAlign.CENTER });
const gap = (a = 100) => new Paragraph({ children: [t("", { size: 8 })], spacing: { before: 0, after: a, line: 100, lineRule: LineRuleType.EXACT } });
const banner = (W, k, titel, sub, ic) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [row([cell([
  p(t(k, { size: 17, bold: true, color: "B9C6E8" }), { after: 30 }),
  p([...(ic ? [ICON(ic, 26), t("  ")] : []), t(titel, { font: "Cambria", size: 34, bold: true, color: "FFFFFF" })], { after: 0, line: 340 }),
  ...(sub ? [p(t(sub, { size: 19, italics: true, color: "DCE3F5" }), { after: 0 })] : []),
], W, { fill: NAVY, borders: all(none), mt: 90, mb: 90, ml: 220 })])] });

// ---------- Auftragsblatt (alle) ----------
const W = 10206;
const KW = 2300;
const rahmen = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [KW, W - KW], rows: D.RAHMEN.map(([k, v], i) => row([cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), KW, { fill: i % 2 ? LIGHT : LIGHT2 }), cell(p(t(v), { after: 0 }), W - KW)])) });
const BW = [2300, 6606, 1300];
const raster = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: BW, rows: [
  row([hdr("Kriterium", BW[0]), hdr("Das wird erwartet", BW[1]), hdr("Punkte", BW[2], { center: true })]),
  ...D.KRIT.map(([k, v], i) => row([cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), BW[0], { fill: i % 2 ? LIGHT : LIGHT2, valign: VerticalAlign.CENTER }),
    cell(p(t(v, { size: 20 }), { after: 0 }), BW[1], { valign: VerticalAlign.CENTER }),
    cell(p(t("/ 10", { size: 20, color: MUTED }), { after: 0, align: AlignmentType.RIGHT }), BW[2], { valign: VerticalAlign.BOTTOM })], { h: 620 })),
  row([cell(p(t("Deckel", { bold: true, color: RED }), { after: 0 }), BW[0], { fill: "FCEDEC" }), cell(p(t(D.DECKEL, { size: 19 }), { after: 0 }), BW[1], { fill: "FCEDEC", valign: VerticalAlign.CENTER }), cell(p(t("max. 3", { bold: true, size: 19, color: RED }), { after: 0, align: AlignmentType.RIGHT }), BW[2], { fill: "FCEDEC", valign: VerticalAlign.CENTER })], { h: 520 }),
  row([cell(p(t("Gesamt", { bold: true, color: NAVY }), { after: 0 }), BW[0], { fill: GREENL }), cell(p(t("Punkte je Kriterium: " + D.BANDS.join(" · "), { size: 17, color: MUTED }), { after: 0 }), BW[1], { fill: GREENL, valign: VerticalAlign.CENTER }), cell(p(t("/ 40", { bold: true, size: 20 }), { after: 0, align: AlignmentType.RIGHT }), BW[2], { fill: GREENL })], { h: 520 }),
] });
const termine = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [3402, 3402, 3402], rows: [row([
  ["Mo 14.12.", "Thema wählen, Teile verteilen, Recherche starten"], ["Do 17.12.", "Quelle 1806, neues Raster, Präsentation planen"], ["Mo 21.12.", "Präsentation (Doppelstunde)"],
].map(([d, x], i) => cell([p(t(d, { bold: true, color: i === 2 ? RED : NAVY, size: 22 }), { after: 20, align: AlignmentType.CENTER }), p(t(x, { size: 19 }), { after: 0, align: AlignmentType.CENTER })], 3402, { fill: i === 2 ? GOLDL : LIGHT })))] });

const auftrag = [
  banner(W, "DEUTSCH 11 · PRÄSENTATIONEN AM 21.12.", "Weihnachten um 1800 – zum Anfassen", "Führt uns in eure Zeit – mit Originalquelle und gemeinsam erlebt nach historischer Vorlage. (Neues Raster, gilt ab 17.12.)", "baum"),
  gap(140),
  termine,
  gap(140),
  p(t("Das gilt für alle Gruppen", { font: "Cambria", size: 26, bold: true, color: NAVY }), { after: 60 }),
  rahmen,
  gap(140),
  p(t("Bewertung: Einzelnote (40 Punkte)", { font: "Cambria", size: 26, bold: true, color: NAVY }), { after: 60 }),
  raster,
  p(t("Bewertet wird dein eigener Teil. Nach eurer Präsentation bekommt jede und jeder eine Rückfrage zum eigenen Teil.", { size: 19, italics: true, color: MUTED }), { before: 60, after: 0 }),
];

// ---------- Gruppenkarten (A5-Hälften, zwei je Seite) ----------
const wer = () => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2500, 4500, 3206], rows: [
  row([hdr("Name", 2500), hdr("Mein Teil (Leitfrage)", 4500), hdr("Ich bringe mit", 3206)]),
  ...[0, 1, 2, 3].map(() => row([cell(p(t("")), 2500), cell(p(t("")), 4500), cell(p(t("")), 3206)], { h: 460 })),
] });
const karte = (g, pb) => [
  banner(W, "GRUPPE " + g.nr + " · PRÄSENTATION AM 21.12.", g.titel, null, g.icon),
  gap(80),
  p(t("Leitfragen – jede und jeder übernimmt mindestens eine:", { bold: true, color: NAVY }), { after: 40 }),
  ...g.fragen.map((f, i) => p([t((i + 1) + "  ", { bold: true, color: RED }), t(f, { size: 20 })], { indent: { left: 340, hanging: 340 }, after: 30 })),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [row([cell([p([t("Konkret: ", { bold: true, color: "9A5B00" }), t(g.konkret, { size: 20 })], { after: 0 })], W, { fill: GOLDL, borders: all(ln("E8A33D")) })])] }),
  gap(60),
  p([t("Suchbegriffe für den Start: ", { bold: true, color: NAVY, size: 19 }), t(g.such, { size: 19, color: MUTED })], { after: 60 }),
  p(t("Wer macht was?", { bold: true, color: NAVY }), { after: 40 }),
  wer(),
  gap(pb ? 0 : 260),
];
const karten = [];
D.GRUPPEN.forEach((g, i) => { if (i % 2 === 0) karten.push(new Paragraph({ children: [], pageBreakBefore: true, spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT } })); karten.push(...karte(g, i % 2 === 1)); });

const footA = new Footer({ children: [p(t("Deutsch 11 · Weihnachten um 1800 · Präsentationen am 21.12.", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const docA = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{
  properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 560, bottom: 520, left: 850, right: 850, footer: 260 } } }, footers: { default: footA },
  children: [...auftrag, ...karten],
}] });

// ---------- Bewertungsbogen (Lehrkraft, quer, eine Seite) ----------
const WL = 15138;
const CW = [2300, 2700, 1250, 1450, 1250, 1450, 1000, 900, 2838];
const kopfL = ["Gruppe", "Name", "Quelle/Genauigk.", "Erklären", "Erleben", "Vortrag/Führung", "Summe", "Note", "Notiz / Rückfrage"];
const rowsL = [row(kopfL.map((k, i) => hdr(k, CW[i], { center: i > 1 && i < 8, size: 17 })))];
D.GRUPPEN.forEach((g, gi) => {
  for (let k = 0; k < 4; k++) {
    rowsL.push(row(CW.map((w, i) => {
      if (i === 0) return cell(k === 0 ? p([t(g.nr + " ", { bold: true, color: RED, size: 18 }), t(g.titel, { bold: true, color: NAVY, size: 18 })], { after: 0 }) : p(t("")), w, { fill: LIGHT, borders: { top: k === 0 ? ln(NAVY) : none, bottom: k === 3 ? ln(NAVY) : none, left: ln(), right: ln() } });
      const fill = i >= 2 && i <= 5 ? undefined : (i === 6 || i === 7 ? GREENL : undefined);
      return cell(p(t(i >= 2 && i <= 5 ? "/10" : (i === 6 ? "/40" : ""), { size: 15, color: "B9C6E8" }), { after: 0, align: AlignmentType.RIGHT }), w, { fill, mt: 20, mb: 20, valign: VerticalAlign.BOTTOM, borders: { top: k === 0 ? ln(NAVY) : ln(), bottom: k === 3 ? ln(NAVY) : ln(), left: ln(), right: ln() } });
    }), { h: 420 }));
  }
});
const footL = new Footer({ children: [p(t("Bewertungsbogen Präsentationen 21.12. · Weihnachten um 1800 · Deutsch 11 · nur für die Lehrkraft", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const docL = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{
  properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 560, bottom: 480, left: 850, right: 850, footer: 240 } } }, footers: { default: footL },
  children: [
    p(t("Bewertungsbogen: Präsentationen „Weihnachten um 1800“ (Mo 21.12.)", { font: "Cambria", size: 30, bold: true, color: NAVY }), { after: 20 }),
    p(t("Einzelnote · je Kriterium 10 Punkte (10–9 sehr gut · 8–6 überwiegend · 5–3 teilweise · 2–0 kaum) · ohne historische Vorlage bei „Erleben“ höchstens 3 · Zeit je Gruppe: höchstens 8 Min. Vortrag + 6 Min. Erleben · jede/r mind. 2 Min. eigener Teil", { size: 18, color: MUTED }), { after: 100 }),
    new Table({ width: { size: WL, type: WidthType.DXA }, columnWidths: CW, rows: rowsL }),
  ],
}] });

fs.mkdirSync("../Weihnachten_1800", { recursive: true });
Packer.toBuffer(docA).then((b) => fs.writeFileSync("../Weihnachten_1800/Auftrag_Praesentationen_21-12.docx", b));
Packer.toBuffer(docL).then((b) => fs.writeFileSync("../Weihnachten_1800/Bewertungsbogen_Praesentationen_21-12.docx", b));
