// Arbeitsblatt (ein Blatt, doppelseitig): vorne quer Teil 1 – Verfassungsschaubild selbst zeichnen (Bausteine, Pfeilwörter, Zeichenfläche);
// hinten hoch Teil 2 – Solons Schaubild + Vergleichstabelle, Teil 3 – Reflexion ins Heft mit Satzanfängen. Tintensparend.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, VerticalAlign, HeightRule, ImageRun, PageOrientation, TabStopType, TableLayoutType } = require("docx");
const { C } = require("./lib.js");
const D = require("./data.js");
const OUT = process.argv[2];
const line = { style: BorderStyle.SINGLE, size: 4, color: "BFB5A5" }, thick = { style: BorderStyle.SINGLE, size: 16, color: C.dark }, none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const frame = { style: BorderStyle.SINGLE, size: 12, color: C.dark };
const R = (t, o = {}) => new TextRun({ text: t, font: o.font || "Calibri", size: o.size || 23, bold: o.bold, italics: o.italics, color: o.color || C.dark });
const runs = (t, o = {}) => String(t).split(/(\*\*[^*]+\*\*)/).filter(Boolean).map(x => R(x.startsWith("**") ? x.slice(2, -2) : x, { ...o, bold: x.startsWith("**") || o.bold }));
const P = (t, o = {}) => new Paragraph({ spacing: { after: o.after ?? 40, before: o.before ?? 0, line: o.line ?? 250 }, indent: o.indent, tabStops: o.tabs, keepNext: o.keepNext, children: Array.isArray(t) ? t : runs(t, o) });
const cell = (children, w, o = {}) => new TableCell({ width: { size: w, type: WidthType.DXA }, verticalAlign: o.v || VerticalAlign.TOP, margins: { top: o.m ?? 80, bottom: o.m ?? 80, left: 110, right: 110 }, borders: o.b || { top: line, bottom: line, left: line, right: line }, children });
const H = (n, t, sub) => P([R(n + "  ", { font: "Cambria", bold: true, size: 26, color: C.terra }), R(t, { font: "Cambria", bold: true, size: 26 }), ...(sub ? [R("   " + sub, { size: 18, italics: true, color: C.muted })] : [])], { after: 60, keepNext: true });
const schritte = arr => arr.map((t, i) => P([R((i + 1) + ".", { bold: true, color: C.terra }), R("\t"), ...runs(t)], { tabs: [{ type: TabStopType.LEFT, position: 320 }], indent: { left: 320, hanging: 320 }, after: 40 }));

// ---------- Vorderseite (quer): Teil 1 ----------
const WQ = 16838 - 1150, links = 4300, rechts = WQ - links - 200;
const linksInhalt = [
  ...schritte(["**Lies** den Text vom Montag noch einmal.", "**Zeichne** jeden Baustein als Kasten. Die Volksversammlung kommt nach unten.", "**Verbinde** die Kästen mit Pfeilen und **schreibe** an jeden Pfeil ein Wort.", "**Vergleicht** zu zweit: Fehlt ein Kasten oder ein Pfeil?"]),
  P("Bausteine", { bold: true, size: 22, color: C.terra, before: 120, after: 30 }),
  ...D.bausteine.map(b => P([R("☐  ", { size: 22, color: C.terra }), R(b, { size: 23 })], { after: 30, indent: { left: 340, hanging: 340 } })),
  P("Wörter für die Pfeile", { bold: true, size: 22, color: C.terra, before: 120, after: 30 }),
  P(D.pfeilwoerter.join(" · "), { size: 23 }),
  P("Achtung: Ein Pfeil ohne Wort sagt nichts.", { size: 19, italics: true, color: C.muted, before: 100 }),
];
const vorne = [
  P([R("GESCHICHTE · KLASSE 11 · " + D.titel.toUpperCase(), { bold: true, size: 16, color: C.terra }), R("\tName: ______________________", { size: 18, color: C.muted })], { tabs: [{ type: TabStopType.RIGHT, position: WQ }], after: 30 }),
  H("1", "Erstelle ein Verfassungsschaubild: Athen Mitte des 5. Jahrhunderts", "allein · 20 Min., dann zu zweit · 5 Min."),
  new Table({ layout: TableLayoutType.FIXED, columnWidths: [links, 200, rechts], width: { size: WQ, type: WidthType.DXA }, rows: [new TableRow({ height: { value: 10250, rule: HeightRule.EXACT }, children: [
    cell(linksInhalt, links, { b: { top: none, bottom: none, left: none, right: none }, m: 0 }),
    cell([P("")], 200, { b: { top: none, bottom: none, left: none, right: none } }),
    cell([P("Zeichenfläche", { size: 16, color: C.soft })], rechts, { b: { top: frame, bottom: frame, left: frame, right: frame } }),
  ] })] }),
];

// ---------- Rückseite (hoch): Teil 2 und 3 ----------
const W = 10206, cw = [2500, 2700, 2700, 2306];
const hinten = [
  H("2", "Vergleiche mit Solons Verfassung", "zu zweit · 12 Min. · Stichworte"),
  new Paragraph({ spacing: { after: 80 }, children: [new ImageRun({ data: fs.readFileSync(__dirname + "/solon.png"), transformation: { width: 680, height: 332 }, type: "png" })] }),
  new Table({ columnWidths: cw, width: { size: W, type: WidthType.DXA }, rows: [
    new TableRow({ tableHeader: true, children: ["", "Solon (594 v. Chr.)", "Athen (Mitte 5. Jh.)", "Was hat sich verändert?"].map((t, i) => cell([P(t, { bold: true, size: 20, after: 0 })], cw[i], { b: { top: line, left: line, right: line, bottom: thick }, m: 60 })) }),
    ...D.vergleich.map(([k]) => new TableRow({ cantSplit: true, height: { value: 1080, rule: HeightRule.ATLEAST }, children: [
      cell([P(k, { bold: true, size: 20, after: 0 })], cw[0]), cell([P("")], cw[1]), cell([P("")], cw[2]), cell([P("")], cw[3])] })),
  ] }),
  P("", { after: 60 }),
  H("3", "Philon fragt dich", "ins Heft · 4–5 Sätze"),
  P(D.reflexion, { size: 21, italics: true, after: 60, line: 270 }),
  P(D.satzanfaenge.join("   "), { size: 20, color: C.muted, line: 270 }),
];
const doc = new Document({ sections: [
  { properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 500, bottom: 400, left: 550, right: 550 } } }, children: vorne },
  { properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 500, left: 850, right: 850 } } }, children: hinten },
] });
Packer.toBuffer(doc).then(b => { fs.writeFileSync(OUT, b); console.log("done"); });
