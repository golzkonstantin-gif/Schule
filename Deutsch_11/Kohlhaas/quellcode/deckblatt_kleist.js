// Deckblatt für das Gesamt-PDF der Planung „Was ist das für ein Mensch?“ (Kleist-Einstieg) – zur Durchsicht nach entfallener Hospitation
const fs = require("fs");
const D = require("./daten_kleist");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", RED = "D9534F";
const W = 10206;
const S = JSON.parse(process.argv[2] || "{}"); // Seitenzahlen aus dem Zusammenfüge-Skript
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 50, line: o.line ?? 255, lineRule: LineRuleType.AUTO } });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const ln = { style: BorderStyle.SINGLE, size: 6, color: "B9C6E8" };
const cell = (children, w, o = {}) => new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.borders || { top: ln, bottom: ln, left: ln, right: ln }, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 70, bottom: o.mb ?? 70, left: 120, right: 120 } });
const H = (x) => p(t(x, { font: "Cambria", size: 26, bold: true, color: NAVY }), { before: 220, after: 80 });
const bul = (runs) => p([t("•  ", { bold: true, color: NAVY }), ...(Array.isArray(runs) ? runs : [t(runs)])], { indent: { left: 300, hanging: 200 }, after: 40 });
const kv = (rows, kw = 2400) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [kw, W - kw], rows: rows.map(([k, v]) => new TableRow({ cantSplit: true, children: [cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), kw, { fill: LIGHT }), cell(p(Array.isArray(v) ? v : t(v), { after: 0 }), W - kw)] })) });

const VERLAUF = [
  ["0–3", "Ankommen", "Anknüpfen an die Rallye; Ziel (noch anonym) und Ablauf"],
  ["3–6", "Vorwissen", "Rückblick: Wie lebte eine Offiziersfamilie in Frankfurt um 1790?"],
  ["6–11", "Informieren", "Briefauszug ohne Namen, allein: verstehen, markieren, charakterisieren, Situation vermuten"],
  ["11–16", "Informieren", "Gespräch mit Zitaten, Auflösung (Kleist, 10.11.1811), Modellsatz laut gedacht"],
  ["16–29", "Verarbeiten", "Mini-Rallye zu zweit, eine Lebensstation pro Paar, jeder schreibt eigene Sätze"],
  ["29–38", "Auswerten", "Sicherung: Brief und Leben an der Tafel abgleichen – bestätigt sich der Eindruck?"],
  ["38–44", "Auswerten", "Zielcheck allein mit Lösungsfolie; * Ausblick auf „Michael Kohlhaas“"],
];
const VW = [900, 1700, W - 2600];
const verlauf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: VW, rows: [
  new TableRow({ children: ["Min.", "Phase (AVIVA)", "Inhalt"].map((x, i) => cell(p(t(x, { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), VW[i], { fill: NAVY })) }),
  ...VERLAUF.map(([m, ph, inh], i) => new TableRow({ cantSplit: true, children: [cell(p(t(m, { bold: true, color: NAVY }), { after: 0 }), VW[0], { fill: i % 2 ? undefined : LIGHT }), cell(p(t(ph, { bold: true, color: RED }), { after: 0 }), VW[1], { fill: i % 2 ? undefined : LIGHT }), cell(p(t(inh), { after: 0 }), VW[2], { fill: i % 2 ? undefined : LIGHT })] })),
] });

const INHALT = [
  ["Tafelskript", "Verlaufsplan mit Ansagen und didaktischer Begründung, Tafelbild, Erwartungshorizont, Umgang mit dem Thema Suizid, Reserve, Reflexion (AVIVA, DI, Differenzierung, Beobachtungsschwerpunkte)", S.tafel],
  ["Arbeitsblatt", "„Ein Brief aus dem Jahr 1811“ – Briefauszug ohne Namen, Wortleiste, vier Aufgaben", S.ab],
  ["Stationskarten", "Mini-Rallye „Kleists Leben“, Stationen 1–4 (im Original A5)", S.stat],
  ["Präsentation", "12 Folien (27 pt), zwei pro Seite; Ansagen stehen im Tafelskript", S.ppt],
];
const IW = [2200, W - 2200 - 1200, 1200];
const inhalt = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: IW, rows: INHALT.map(([k, v, s]) => new TableRow({ cantSplit: true, children: [cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), IW[0], { fill: LIGHT }), cell(p(t(v, { size: 19 }), { after: 0 }), IW[1]), cell(p(t(s ? "S. " + s : "", { bold: true }), { after: 0, align: AlignmentType.RIGHT }), IW[2])] })) });

const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 21 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 600, left: 850, right: 850 } } }, children: [
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ children: [cell([
      p(t("DEUTSCH 11 · PLANUNG ZUR DURCHSICHT", { size: 18, bold: true, color: "B9C6E8" }), { after: 60 }),
      p(t("„Was ist das für ein Mensch?“", { font: "Cambria", size: 42, bold: true, color: "FFFFFF" }), { after: 20, line: 420 }),
      p(t("Erste Begegnung mit Heinrich von Kleist", { font: "Cambria", size: 28, color: "DCE3F5" }), { after: 0 }),
    ], W, { fill: NAVY, borders: { top: none, bottom: none, left: none, right: none }, mt: 220, mb: 220 })] })] }),
    p(t("Einzelstunde (45 Min.) · geplant für Do 3.12. · Planungsmodell AVIVA · 22 Schülerinnen und Schüler", { color: MUTED }), { before: 120, after: 100 }),
    kv([
      ["Ziel (Schülersatz)", [t(D.ZIEL, { bold: true })]],
      ["Stundenziel", "Die SuS charakterisieren Heinrich von Kleist, indem sie aus einem Briefauszug Eigenschaften des Schreibers ableiten, diese als Vermutung formulieren und an recherchierten Lebensstationen überprüfen."],
      ["Prüfaufgabe", "Zielcheck: ein Satz „Kleist war ein Mensch, der …“ mit Zitat aus dem Brief und Fakt aus seinem Leben."],
    ]),
    H("Einordnung in die Reihe"),
    bul([t("Vorher (Mo 30.11., Doppelstunde): ", { bold: true }), t("Internetrallye „Frankfurt (Oder) um 1790“ – 11 Rollen, Alltag der Zeit mit regionalem Bezug, Vorträge.")]),
    bul([t("Diese Stunde: ", { bold: true }), t("Kleist als Person – über seinen Brief vom 10.11.1811 und Stationen seines Lebens (Herkunft aus Frankfurt, Krise, Napoleon, fehlende Anerkennung).")]),
    bul([t("Danach: ", { bold: true }), t("Lektüre „Michael Kohlhaas“ (Leitfrage der Einheit: Was tun, wenn das Recht versagt?).")]),
    H("Verlauf in Kürze"),
    verlauf,
    H("Inhalt dieses Dokuments"),
    inhalt,
  ] }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync(process.argv[3] || "../Kleist_Einstieg/Deckblatt.docx", b));
