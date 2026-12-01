const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, PageOrientation, TabStopType, LeaderType } = require("docx");
const E = require("./daten.js"); const MIX = E.MIX; const LET = E.LETTER;
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT2 = "EAF0FA", GOLD = "E8A33D", GOLDL = "FFF6E0", GREEN = "1B5E3A", RED = "D9534F";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 0 }, tabStops: o.tabs });
const bd = (c, s = 6, st = BorderStyle.SINGLE) => ({ style: st, size: s, color: c });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const nb = { top: none, bottom: none, left: none, right: none };
const cell = (ch, o) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: o.w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.b || nb, verticalAlign: o.v || VerticalAlign.CENTER, margins: { top: 20, bottom: 20, left: o.ml ?? 100, right: 80 } });
const page = (children) => ({ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 500, bottom: 400, left: 900, right: 500 } } }, children });
const N = E.length; const NUM = 500, BOXW = 9900, RH = N === 5 ? 1900 : 1010;

function kopf(titel, sub) {
  const band = new Table({ width: { size: 10400, type: WidthType.DXA }, columnWidths: [10400], rows: [new TableRow({ height: { value: 90, rule: "exact" }, children: [cell(p(t("", { size: 2 })), { w: 10400, fill: GOLD })] })] });
  return [band, p([t("GESCHICHTE 8D · FRANZÖSISCHE REVOLUTION   ", { size: 16, bold: true, color: MUTED }), t("Name: ______________________________", { size: 18, color: MUTED })], { before: 60, after: 20 }),
    p([t(titel, { font: "Cambria", size: 32, bold: true, color: NAVY }), t("   " + sub, { size: 19, color: MUTED })], { after: 80 })];
}
function numCell(n, w) { return cell(p(t(String(n), { font: "Cambria", size: 26, bold: true, color: "FFFFFF" }), { align: AlignmentType.CENTER }), { w, fill: NAVY, b: nb, ml: 0 }); }

// Blatt mit leeren Feldern (loesung: Felder gefüllt)
function blatt(loesung) {
  const rows = [];
  for (let r = 0; r < N; r++) {
    const a = r + 1;
    const box = (n) => cell(loesung ? p([t("(" + LET[n] + ")  " + E[n - 1][0] + ": ", { bold: true, size: 20, color: GREEN }), t(E[n - 1][1], { size: 20, color: GREEN, italics: true })]) : p(t(r === 0 && n === 1 ? "" : "", { size: 10 })), { w: BOXW, b: { top: bd("8A97B8", 6, BorderStyle.DASHED), bottom: bd("8A97B8", 6, BorderStyle.DASHED), left: bd("8A97B8", 6, BorderStyle.DASHED), right: bd("8A97B8", 6, BorderStyle.DASHED) }, fill: "FFFFFF" });
    rows.push(new TableRow({ height: { value: RH, rule: "exact" }, children: [numCell(a, NUM), box(a)] }));
  }
  const tb = new Table({ width: { size: NUM + BOXW, type: WidthType.DXA }, columnWidths: [NUM, BOXW], rows });
  const sent = (l) => p([t(l, { size: 22 }), t("\t")], { tabs: [{ type: TabStopType.RIGHT, position: 10300, leader: LeaderType.UNDERSCORE }], before: 160, after: 60 });
  const foot = loesung
    ? p([t("deshalb-Pfeile (Beispiele): ", { bold: true, size: 20, color: RED }), t("14. Juli (3) → 4. August (4): Die Aufstände zeigen, dass der König nicht mehr alles kontrolliert, deshalb geben Klerus und Adel nach.   17. Juni (1) → 20. Juni (2): Er erkennt die Nationalversammlung nicht an, deshalb lässt er den Saal sperren.   Sätze zur Prüfaufgabe (Beispiel): Klerus und Adel gaben nach, weil sie Angst vor weiteren Aufständen hatten. Nach dem Sturm auf die Bastille war der König nicht mehr sicher, deshalb musste er nachgeben.", { size: 20, color: MUTED })], { before: 100 })
    : p([t("Klebe die Schnipsel erst nach der Kontrolle auf. Dann zeichnet ihr gemeinsam „deshalb“-Pfeile ein und schreibt zwei Sätze (unten).", { size: 19, italics: true, color: MUTED })], { before: 100 });
  return [...kopf(loesung ? "Lösung: Der Weg zur Menschenrechtserklärung" : "Der Weg zur Menschenrechtserklärung", loesung ? "(für die Lehrkraft)" : (N === 5 ? "vom 17. Juni bis zum 26. August 1789" : "von 1715 bis 1789")), tb, foot, ...(loesung ? [] : [sent("Klerus und Adel gaben nach, weil"), sent("Nach dem Sturm auf die Bastille ..., deshalb")])];
}
// Schnipselblatt (gemischt), Schnittlinien gestrichelt
function schnipsel() {
  const SW = 9800, SH = N === 5 ? 1260 : 930, FS = N === 5 ? 24 : 23, LS = N === 5 ? 38 : 34;
  const rows = [];
  for (let r = 0; r < N; r++) {
    const mk = (i) => { const e = E[MIX[i] - 1]; return cell([p([t(LET[MIX[i]] + "   ", { font: "Cambria", bold: true, size: LS, color: "D9534F" }), ...(N === 5 ? [] : [t(e[0] + ": ", { bold: true, size: FS, color: NAVY })]), t(e[1], { size: FS })]), ...(N === 5 ? [p([t("Datum: ", { size: 26, bold: true, color: "000000" }), t("\t", { size: 26, bold: true, color: "000000" })], { tabs: [{ type: TabStopType.LEFT, position: 5200, leader: LeaderType.UNDERSCORE }], before: 100 })] : [])], { w: SW, b: { top: bd("5B6B8C", 6, BorderStyle.DASHED), bottom: bd("5B6B8C", 6, BorderStyle.DASHED), left: bd("5B6B8C", 6, BorderStyle.DASHED), right: bd("5B6B8C", 6, BorderStyle.DASHED) }, fill: "FFFFFF" }); };
    rows.push(new TableRow({ height: { value: SH, rule: "exact" }, children: [mk(r)] }));
  }
  const tb = new Table({ width: { size: SW, type: WidthType.DXA }, columnWidths: [SW], rows, alignment: AlignmentType.CENTER });
  if (N === 5) {
    // zwei Sätze pro A4-Blatt (zwei Personen), in der Mitte teilen
    const nameLine = () => p([t("Schnipsel   ", { font: "Cambria", size: 26, bold: true, color: NAVY }), t("Name: ______________________________", { size: 20, color: "000000" })], { before: 60, after: 60 });
    const cutLine = p([t("✂ - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -", { size: 18, color: MUTED })], { before: 120, after: 80, align: AlignmentType.CENTER });
    const tb2 = new Table({ width: { size: SW, type: WidthType.DXA }, columnWidths: [SW], rows: rows.map((r) => r), alignment: AlignmentType.CENTER });
    return [...kopf("", "").slice(0, 1), nameLine(), tb, cutLine, nameLine(), tb2];
  }
  return [...kopf("Schnipsel", ""), tb];
}
async function save(name, children) {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [page(children)] });
  fs.writeFileSync("../" + name, await Packer.toBuffer(doc)); console.log(name);
}
(async () => {
  await save("Uebersicht_Blatt_Vorgeschichte_8D.docx", blatt(false));
  await save("Uebersicht_Schnipsel_Vorgeschichte_8D.docx", schnipsel());
  await save("Loesung_Uebersicht_Vorgeschichte_8D.docx", blatt(true));
})();
