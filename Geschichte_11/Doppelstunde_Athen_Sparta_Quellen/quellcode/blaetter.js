// Expertenkarten (A4 quer, je zwei A5-Karten: A|B und C|D) und Tabelle für die Stammgruppe (A4 quer).
// Aufruf: node blaetter.js karten OUT  |  node blaetter.js tabelle OUT
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, HeightRule, TableLayoutType, VerticalAlign } = require("docx");
const { C, lines } = require("./lib.js");
const D = require("./data.js");
const [, , ART, OUT] = process.argv;
const LOES = ART === "loesung";
const R = (t, o = {}) => new TextRun({ text: t, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || C.dark, underline: o.underline });
const P = (runs, o = {}) => new Paragraph({ alignment: o.align, spacing: { after: o.after ?? 40, before: o.before ?? 0, line: o.line },
  shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined, children: Array.isArray(runs) ? runs : [R(runs, o)] });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" }, thin = { style: BorderStyle.SINGLE, size: 4, color: C.line || "BFB5A5" };
const dash = { style: BorderStyle.DASHED, size: 6, color: "998C77" };
const PAGE = { size: { width: 16838, height: 11906 }, margin: { top: 480, bottom: 400, left: 560, right: 560 } };

function karte(k, W) {
  const q = D.QUELLEN[k];
  const out = [
    P([R("EXPERTENKARTE · GRUPPE " + k + " · " + q.kurz.toUpperCase(), { bold: true, size: 16, color: C.terra })], { after: 40 }),
    P([R(q.titel, { font: "Cambria", bold: true, size: 22 })], { after: 80 }),
    P([R("Leitfrage: ", { bold: true, size: 21, color: C.terra }), R(q.leitfrage, { bold: true, size: 21 })], { fill: C.sand, after: 100 }),
    P([R("1  Lies die Quelle allein und markiere (7 Min.): ", { bold: true, size: 19 }), R("unterstreichen", { size: 19, underline: {} }), R(" = Aussage über " + (k === "C" ? "Athen oder Sparta" : "Sparta") + "  ·  ", { size: 19 }),
      R("Wellenlinie", { size: 19, underline: { type: "wave" } }), R(" = Wertung des Verfassers.", { size: 19 })], { after: 40 }),
    P([R("2  Fülle die Karte allein aus (11 Min.): a) und b) in Stichworten mit Zeilenangaben, c) in ganzen Sätzen.", { bold: true, size: 19 })], { after: 100 }),
  ];
  D.aufgaben.forEach(([op, , f], i) => {
    out.push(P([R(String.fromCharCode(97 + i) + ")  ", { bold: true, size: 19, color: C.terra }), R(f(k), { size: 19, bold: true })], { after: 20, before: 40 }));
    out.push(lines(W - 200, i === 2 ? 7 : 4, 360));
  });
  out.push(P([R("In deiner Gruppe stellst du deine Quelle mit dieser Karte in 2 Minuten vor.", { italics: true, size: 17, color: C.muted })], { before: 80, after: 0 }));
  return out;
}
function kartenSeite(k1, k2) {
  const W = 7859;
  const cell = (children, w, b) => new TableCell({ width: { size: w, type: WidthType.DXA }, borders: { top: none, bottom: none, left: none, right: b ? dash : none }, margins: { top: 0, bottom: 0, left: b ? 0 : 280, right: b ? 280 : 0 }, children });
  return new Table({ layout: TableLayoutType.FIXED, columnWidths: [W, 15718 - W], width: { size: 15718, type: WidthType.DXA },
    rows: [new TableRow({ children: [cell(karte(k1, W - 280), W, true), cell(karte(k2, 15718 - W - 280), 15718 - W, false)] })] });
}

function tabelle() {
  const cw = [2100, 4300, 4200, 5118], W = cw.reduce((a, b) => a + b);
  const head = ["Quelle", "Verfasser (TATTEA): Haltung · Abstand · Absicht · woher sein Wissen?", "Bild von Sparta bzw. Athen", "Glaubwürdig? Tatsache ✓ / Wertung ✗ – weil …"];
  const c = (t, w, o = {}) => new TableCell({ width: { size: w, type: WidthType.DXA }, verticalAlign: o.v, shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined,
    borders: { top: thin, bottom: thin, left: thin, right: thin }, margins: { top: 60, bottom: 60, left: 100, right: 100 }, children: Array.isArray(t) ? t : [P(t, { size: o.size || 19, bold: o.bold, color: o.color, after: 0 })] });
  const rows = [new TableRow({ tableHeader: true, children: head.map((t, i) => c(t, cw[i], { fill: C.dark, bold: true, color: C.white, size: 19 })) })];
  Object.entries(D.QUELLEN).forEach(([k, q]) => rows.push(new TableRow({ cantSplit: true, height: { value: 2050, rule: LOES ? HeightRule.ATLEAST : HeightRule.EXACT },
    children: [c([P([R(k + "  ", { bold: true, size: 26, color: C.terra, font: "Cambria" }), R(q.kurz, { bold: true, size: 21 })], { after: 20 }),
      P(q.titel.split(": ")[1], { size: 16, color: C.muted, after: 0 })], cw[0], { fill: C.sand }),
      ...[1, 2, 3].map(i => c(LOES ? D.raster[k][i - 1] : "", cw[i], { size: 18 }))] })));
  return [
    P([R("GESCHICHTE · KLASSE 11 · GRUPPE" + (LOES ? " · LÖSUNG – NUR FÜR DIE LEHRKRAFT" : ""), { bold: true, size: 16, color: C.terra })], { after: 30 }),
    P([R(D.titel, { font: "Cambria", bold: true, size: 30 })], { after: 60 }),
    P([R("1  Stellt eure Quellen nacheinander vor (je 2 Min.). Die anderen füllen dabei die Zeile in Stichworten aus und fragen einmal nach: „Tatsache oder Wertung?“", { size: 20, bold: true })], { after: 100 }),
    new Table({ layout: TableLayoutType.FIXED, columnWidths: cw, width: { size: W, type: WidthType.DXA }, rows }),
    P([R("2  Beurteilt gemeinsam die Aussage: „" + D.urteil + "“ Jeder schreibt das Urteil in ganzen Sätzen ins Heft (14 Min.).", { size: 20, bold: true })], { before: 140, after: 0 }),
    ...(LOES ? [P([R("Muster-Urteil: ", { bold: true, size: 18, color: C.terra }), R(D.urteilMuster.join(" "), { size: 18 })], { before: 80, after: 0 })] : []),
  ];
}

const children = ART === "karten"
  ? [kartenSeite("A", "B"), new Paragraph({ pageBreakBefore: true, spacing: { after: 0 }, children: [] }), kartenSeite("C", "D")]
  : tabelle();
const doc = new Document({ sections: [{ properties: { page: PAGE }, children }] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
