const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign } = require("docx");
const KL = process.argv[2] || "8C";
const NAVY = "1E2761", MUTED = "5B6B8C", ACC = "8C1D18", ACCL = "F7ECF0", L1 = "F4F7FD";
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], spacing: { before: o.before ?? 0, after: o.after ?? 30 }, indent: o.indent });
const sd = (c, s = 6, st = "SINGLE") => ({ style: BorderStyle[st], size: s, color: c });
const nb = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const NB = { top: nb, bottom: nb, left: nb, right: nb };
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.b || NB, margins: { top: o.m ?? 70, bottom: o.m ?? 70, left: 140, right: 140 }, verticalAlign: o.va });
const W = 10700, CW = (W - 300) / 2;
const blk = (nr, titel, n, items) => [p([t(nr + "  " + titel, { bold: true, size: 21, color: "FFFFFF" }), t("  (" + n + ")", { size: 18, color: "F7ECF0" })], { before: 50, after: 20 }), ...items.map((x) => p(t("• " + x, { size: 21 }), { after: 18, indent: { left: 140 } }))];
const headP = (arr) => arr; // Kopf in farbiger Zelle
const head = (nr, titel, n) => table1(cell([p([t(nr + "  " + titel, { bold: true, size: 21, color: "FFFFFF" }), t("   " + n, { size: 18, color: "F7ECF0" })], { after: 0 })], CW, { fill: ACC, m: 40 }));
function table1(c) { return new Table({ width: { size: CW, type: WidthType.DXA }, columnWidths: [CW], rows: [new TableRow({ children: [c] })] }); }
const items = (arr) => arr.map((x) => p(t("• " + x, { size: 23 }), { after: 26, indent: { left: 140 } }));
const left = [
  p(t("Briefkopf: Paris, den … August 1794 · Lieber …, · … · Dein … (erfundener Name)", { size: 18, italics: true, color: MUTED }), { after: 50 }),
  head("1", "Anlass", "2 Sätze"), ...items(["Ich schreibe dir, weil …", "Du hast gefragt, wie es …", "Seit Januar 1793 …", "In den letzten Monaten …"]),
  head("2", "Verlauf", "4 Sätze"), ...items(["Zuerst wurde der König …", "Danach begann der Krieg gegen …, deshalb …", "Im Herbst 1793 begann der Terror, …", "Im April 1794 ließ Robespierre …", "Schließlich stürzten die Abgeordneten …"]),
  p(t("Zeitwörter: zuerst · danach · im Herbst · im April · schließlich", { size: 18, italics: true, color: MUTED }), { before: 40 }),
];
const right = [
  head("3", "Hoffnungen und Enttäuschungen", "3 Sätze"), ...items(["1789 hoffte ich auf …", "Erfüllt hat sich, dass …, denn …", "Enttäuscht hat mich, dass …, denn …", "Besonders verbittert war ich, als …"]),
  p(t("Hoffnungen von 1789: Brot · gleiche Rechte · Mitsprache · Sicherheit", { size: 18, italics: true, color: MUTED }), { after: 50 }),
  head("4", "Urteil über den Terror", "2 Sätze"), ...items(["Ich finde den Terror (nicht) vertretbar, weil …", "Mein Maßstab ist …", "Ein Beispiel dafür ist …", "Der Terror war wirksam, aber …"]),
  p(t("Maßstab (wähle): Recht auf Leben und Sicherheit · Gleichheit vor dem Gesetz", { size: 18, italics: true, color: MUTED }), { after: 50 }),
  head("5", "Schluss", "1 Satz"), ...items(["Ich hoffe, dass …", "Schreib mir bald, …", "Es grüßt dich herzlich dein …"]),
];
const one = () => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [CW + 150, CW + 150], rows: [
  new TableRow({ children: [cell([p([t("Hilfen für deinen Brief", { bold: true, size: 26, color: ACC, font: "Cambria" }), t("   Wähle aus und ergänze mit eigenen Worten. Es sind nur Anfänge.", { size: 18, color: MUTED })], { after: 0 })], W, { b: { top: nb, left: nb, right: nb, bottom: sd(ACC, 12) }, m: 40 })].slice(0, 1), cantSplit: true }),
].concat([]) });
// Besser: eine Tabelle mit Kopfzeile (verbunden) und zwei Spalten
const sn = () => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W / 2, W / 2],
  borders: { top: sd("5B6B8C", 6, "DASHED"), bottom: sd("5B6B8C", 6, "DASHED"), left: sd("5B6B8C", 6, "DASHED"), right: sd("5B6B8C", 6, "DASHED"), insideHorizontal: nb, insideVertical: nb },
  rows: [
    new TableRow({ children: [new TableCell({ columnSpan: 2, width: { size: W, type: WidthType.DXA }, borders: NB, margins: { top: 60, bottom: 20, left: 140, right: 140 }, children: [p([t("Hilfen für deinen Brief", { bold: true, size: 26, color: ACC, font: "Cambria" }), t("    Wähle aus und ergänze mit eigenen Worten. Es sind nur Anfänge.", { size: 18, color: MUTED })], { after: 0 })] })] }),
    new TableRow({ children: [new TableCell({ width: { size: W / 2, type: WidthType.DXA }, borders: NB, margins: { top: 20, bottom: 60, left: 140, right: 100 }, children: [...left].map((x) => x) }), new TableCell({ width: { size: W / 2, type: WidthType.DXA }, borders: NB, margins: { top: 20, bottom: 60, left: 100, right: 140 }, children: right })] }),
  ] });
// left/right enthalten Tabellen (head) -> in TableCell erlaubt
(async () => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 450, bottom: 450, left: 600, right: 600 } } }, children: [sn(), p(t(" "), { before: 220, after: 220 }), sn()] }] });
  fs.writeFileSync("../Schnipsel_Hilfen_Brief_Stunde7_" + KL + ".docx", await Packer.toBuffer(doc)); console.log("ok");
})();
