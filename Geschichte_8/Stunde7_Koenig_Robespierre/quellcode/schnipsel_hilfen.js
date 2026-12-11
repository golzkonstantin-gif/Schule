const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType } = require("docx");
const KL = process.argv[2] || "8C";
const MUTED = "5B6B8C", ACC = "8C1D18", L1 = "F4F7FD";
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 23, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], spacing: { before: o.before ?? 0, after: o.after ?? 30 } });
const sd = (c, s = 6) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const nb = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const NB = { top: nb, bottom: nb, left: nb, right: nb };
const W = 10700, C1 = 2500, C2 = W - C1;
const rows = [
  ["1", "Anlass", "2 Sätze", ["Ich schreibe dir, weil …", "Du hast gefragt, wie es …", "In den letzten Monaten …"], ""],
  ["2", "Verlauf", "4 Sätze", ["Zuerst …", "Danach …", "Das hatte zur Folge, dass …", "Später …", "Schließlich …"], "Deine Ereignisse findest du auf dem Zeitstrahl."],
  ["3", "Hoffnungen und Enttäuschungen", "3 Sätze", ["1789 hoffte ich auf …", "Erfüllt hat sich, dass …, denn …", "Enttäuscht hat mich, dass …, denn …"], "Hoffnungen von 1789: Brot · gleiche Rechte · Mitsprache · Sicherheit"],
  ["4", "Urteil über den Terror", "2 Sätze", ["Ich finde den Terror (nicht) vertretbar, weil …", "Mein Maßstab ist …", "Ein Beispiel dafür ist …"], "Maßstab (wähle): Recht auf Leben und Sicherheit · Gleichheit vor dem Gesetz"],
  ["5", "Schluss", "1 Satz", ["Ich hoffe, dass …", "Schreib mir bald, …", "Es grüßt dich herzlich dein …"], ""],
];
const chips = (items) => new Table({ width: { size: C2 - 340, type: WidthType.DXA }, columnWidths: [C2 - 340], borders: { top: nb, bottom: nb, left: nb, right: nb, insideHorizontal: nb, insideVertical: nb }, rows: items.map((x) => new TableRow({ cantSplit: true, children: [new TableCell({ width: { size: C2 - 340, type: WidthType.DXA }, shading: { fill: "FFFFFF", type: ShadingType.CLEAR, color: "auto" }, borders: { top: sd("C5CEE6", 6), bottom: sd("C5CEE6", 6), right: sd("C5CEE6", 6), left: sd(ACC, 24) }, margins: { top: 15, bottom: 15, left: 140, right: 100 }, children: [p(t(x, { size: 22 }), { after: 0 })] })] })) });
const sn = () => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [C1, C2], rows: [
  new TableRow({ children: [new TableCell({ columnSpan: 2, width: { size: W, type: WidthType.DXA }, borders: NB, margins: { top: 40, bottom: 60, left: 0, right: 0 }, children: [p([t("Hilfen für deinen Brief", { bold: true, size: 30, color: ACC, font: "Cambria" }), t("     Wähle aus und ergänze mit eigenen Worten. Es sind nur Anfänge.", { size: 19, color: MUTED })], { after: 0 }), p(t("Briefkopf: Paris, den … August 1794 · Lieber …, · … · Dein … (erfundener Name)", { size: 19, italics: true, color: MUTED }), { after: 0 })] })] }),
  ...rows.map(([nr, titel, n, items, tipp], i) => new TableRow({ cantSplit: true, children: [
    new TableCell({ width: { size: C1, type: WidthType.DXA }, shading: { fill: ACC, type: ShadingType.CLEAR, color: "auto" }, borders: { top: sd("FFFFFF", 12), bottom: sd("FFFFFF", 12), left: nb, right: nb }, margins: { top: 45, bottom: 45, left: 140, right: 100 }, children: [p([t(nr + "  ", { bold: true, size: 28, color: "FFFFFF", font: "Cambria" }), t(titel, { bold: true, size: 21, color: "FFFFFF" })], { after: 10 }), p(t(n, { size: 19, color: "F7ECF0" }), { after: 0 })] }),
    new TableCell({ width: { size: C2, type: WidthType.DXA }, shading: { fill: L1, type: ShadingType.CLEAR, color: "auto" }, borders: { top: sd("FFFFFF", 12), bottom: sd("FFFFFF", 12), left: nb, right: nb }, margins: { top: 45, bottom: 45, left: 180, right: 140 }, children: [chips(items), ...(tipp ? [p(t(tipp, { size: 18, italics: true, color: MUTED }), { before: 50, after: 0 })] : [])] }),
  ] })),
] });
(async () => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 23 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 450, bottom: 450, left: 600, right: 600 } } }, children: [sn(), p(t("- - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - - -", { size: 16, color: "A0A8BC" }), { before: 160, after: 160 }), sn()] }] });
  fs.writeFileSync("../Schnipsel_Hilfen_Brief_Stunde7_" + KL + ".docx", await Packer.toBuffer(doc)); console.log("ok");
})();
