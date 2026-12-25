// Arbeitsblatt Mo 4.1.: Kleist, zwei Briefe (2 Seiten, Vorder- und Rückseite). Gestaltung thematisch: „grüne Gläser“ (1801 grün, 1811 grau).
const fs = require("fs"), D = require("./daten_kleist_briefe");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, LineRuleType, ImageRun } = require("docx");
const W = 10206, NW = 560, INK = "22313F", MUTED = "66717B";
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }, noB = { top: none, bottom: none, left: none, right: none };
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 23, bold: o.bold, italics: o.i, color: o.color || "000000", break: o.br, characterSpacing: o.cs });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], alignment: o.align, pageBreakBefore: o.pb, border: o.border, spacing: { before: o.before ?? 0, after: o.after ?? 0, line: o.line ?? 250, lineRule: LineRuleType.AUTO } });
const cell = (c, w, o = {}) => new TableCell({ children: c, width: { size: w, type: WidthType.DXA }, borders: o.b || noB, verticalAlign: o.v || VerticalAlign.TOP, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, margins: { top: o.mt ?? 0, bottom: o.mb ?? 0, left: o.ml ?? 0, right: o.mr ?? 0 } });
const tab = (cw, rows) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cw, rows });
function seite({ pb, farbe, hell, bild, datum, ort, an, bl, quelle, k, auf }) {
  const sp = { before: 0, after: 80, line: 310, lineRule: LineRuleType.EXACT };
  return [
    p(t("HEINRICH VON KLEIST · BRIEFE", { size: 17, bold: true, color: farbe, cs: 40 }), { pb, after: 40 }),
    tab([7400, W - 7400], [new TableRow({ children: [
      cell([p(t(datum, { font: "Cambria", size: 52, bold: true, color: INK }), { line: 240 }), p(t(ort + " · an " + an, { font: "Cambria", size: 24, i: true, color: MUTED }), { before: 20 })], 7400, { v: VerticalAlign.CENTER }),
      cell([new Paragraph({ alignment: AlignmentType.RIGHT, children: [new ImageRun({ type: "png", data: fs.readFileSync("icons/" + bild + ".png"), transformation: { width: 134, height: 58 } })] })], W - 7400, { v: VerticalAlign.CENTER }),
    ] })]),
    p(t(" ", { size: 8 }), { after: 140, border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: farbe, space: 1 } } }),
    tab([NW, W - NW], bl.map((b) => new TableRow({ children: [
      cell([new Paragraph({ alignment: AlignmentType.RIGHT, spacing: sp, children: b.map((x, i) => t(x.nr % 5 === 0 ? String(x.nr) : " ", { size: 17, color: farbe, br: i ? 1 : 0 })) })], NW, { mr: 160 }),
      cell([new Paragraph({ alignment: AlignmentType.BOTH, spacing: sp, children: b.map((x, i) => t(x.z, { br: i ? 1 : 0 })) })], W - NW),
    ] }))),
    p(t(quelle, { size: 15, i: true, color: MUTED }), { before: 40, after: 160, align: AlignmentType.BOTH }),
    tab([900, W - 900], [new TableRow({ children: [
      cell([p(t(k, { font: "Cambria", size: 34, bold: true, color: "FFFFFF" }), { align: AlignmentType.CENTER })], 900, { fill: farbe, v: VerticalAlign.CENTER, mt: 110, mb: 110 }),
      cell([p(t(auf, { size: 24, bold: true, color: INK }))], W - 900, { fill: hell, v: VerticalAlign.CENTER, ml: 220, mr: 150, mt: 110, mb: 110 }),
    ] })]),
  ];
}
const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 23 } } } }, sections: [{
  properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 680, bottom: 560, left: 850, right: 850, footer: 260 } } },
  footers: { default: new Footer({ children: [p(t("Deutsch 11 · Heinrich von Kleist", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT })] }) },
  children: [
    ...seite({ farbe: "3F7D5B", hell: "EAF3ED", bild: "glaeser_gruen", datum: "22. März 1801", ort: "Berlin", an: "Wilhelmine von Zenge", bl: D.BL1, quelle: D.QUELLE1, k: "A1", auf: D.A1 }),
    ...seite({ pb: true, farbe: "4A5763", hell: "EDEFF1", bild: "glaeser_grau", datum: "10. November 1811", ort: "Berlin", an: "Marie von Kleist", bl: D.BL2, quelle: D.QUELLE2, k: "A2", auf: D.A2 }),
  ] }] });
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Kleist_Briefe/Arbeitsblatt_Kleist_Briefe.docx", b));
