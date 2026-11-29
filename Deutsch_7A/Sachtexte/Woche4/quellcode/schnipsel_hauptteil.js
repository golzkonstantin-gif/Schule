// Schnipsel zur Stunde „Hauptteil eines Sachtexts“. Ohne Farbflächen, ohne Zeitangaben.
// MODE=merk: Merksatz-Schnipsel für alle (4 pro A4, einkleben) · MODE=hilfe: Hilfe-Schnipsel „Worüber kann ich schreiben?“ (2 pro A4, nur bei Bedarf)
// PL=1: Handreichung Polnisch für S-PL – beide Schnipsel zweisprachig auf einem A4-Blatt.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, HeightRule } = require("docx");
const D = require("./hauptteil_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", GRAY = "9AA3B5", PLC = "5B4A8A";
const PLM = process.env.PL === "1", MODE = process.env.MODE || "merk";
const COLS = [NAVY, RED, GREEN];
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.it, color: o.color || "000000" });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 20 }, indent: o.indent });
const pl = (x, o = {}) => PLM ? [p(t(x, { size: o.size || 17, it: true, color: PLC }), { after: o.after ?? 20, indent: o.indent })] : [];
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const NB = bs(b(BorderStyle.NONE, 0, "FFFFFF"));
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, borders: o.borders || NB, margins: { top: o.m ?? 60, bottom: o.m ?? 60, left: o.ml ?? 100, right: o.ml ?? 100 } });
const table = (cols, rows) => new Table({ columnWidths: cols, width: { size: cols.reduce((a, c) => a + c, 0), type: WidthType.DXA }, rows });
const CUT = bs(b(BorderStyle.DASHED, 6, GRAY));
const W = 11906 - 1000, IN = W - 300;
const frame = (children, h) => table([W], [new TableRow({ height: h ? { value: h, rule: HeightRule.ATLEAST } : undefined, cantSplit: true, children: [cell(children, W, { borders: CUT, m: 110, ml: 150 })] })]);
const gap = () => p(t("✂", { size: 16, color: GRAY }), { before: 40, after: 40 });

function merk() {
  const cw = Math.floor(IN / 3);
  return [
    p([t("Der Hauptteil eines Sachtexts", { bold: true, size: 26, color: NAVY, font: "Cambria" }), t("   Merksatz", { size: 18, it: true, color: MUTED })], { after: 50 }),
    table([IN], [new TableRow({ children: [cell([p(t(D.KERN, { bold: true, size: 20 }), { after: PLM ? 20 : 0 }), ...pl(D.KERN_PL, { after: 0 })], IN, { borders: bs(b(BorderStyle.SINGLE, 12, RED)), m: 50 })] })]),
    p(t(""), { after: 40 }),
    table([cw, cw, IN - 2 * cw], [new TableRow({ children: D.MERK.map(([h, sub, plx, xs], i) => cell([
      p(t(`${i + 1}  ${h}`, { bold: true, size: 20, color: COLS[i] }), { after: 10 }),
      p(t(sub, { size: 17, it: true, color: MUTED }), { after: 20 }),
      ...pl(plx, { after: 20 }),
      ...xs.map((x) => p(t("• " + x, { size: 18 }), { after: 10 })),
    ], i < 2 ? cw : IN - 2 * cw, { borders: bs(b(BorderStyle.SINGLE, 8, COLS[i])), m: 50, ml: 80 })) })]),
    p([t("Verknüpfen: ", { bold: true, size: 18, color: NAVY }), t("zuerst · dann · danach · außerdem · deshalb · am Ende", { size: 18 })], { before: 50, after: 0 }),
  ];
}
function hilfe() {
  const hw = Math.floor(IN / 2);
  const bc = (k) => {
    const [name, qs] = D.BAUST[k];
    return cell([
      p(t(name, { bold: true, size: PLM ? 24 : 30, color: NAVY, font: "Cambria" }), { after: 60 }),
      ...qs.flatMap(([q, qp]) => [p(t("? " + q, { size: PLM ? 21 : 25 }), { after: PLM ? 0 : 90 }), ...pl(qp, { indent: { left: 220 }, after: 30 })]),
    ], hw, { borders: bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), m: PLM ? 90 : 160, ml: PLM ? 100 : 150 });
  };
  return [
    p([t("Worüber kann ich schreiben?", { bold: true, size: PLM ? 28 : 34, color: NAVY, font: "Cambria" }), t("   Leitfragen zum Hauptteil", { size: 18, it: true, color: MUTED })], { after: 40 }),
    ...pl("O czym mogę pisać? Pytania pomocnicze do części głównej.", { after: 30 }),
    p([t("1 ", { bold: true, size: 21, color: NAVY }), t("Wähle einen Baustein.   ", { size: 21 }), t("2 ", { bold: true, size: 21, color: NAVY }), t("Beantworte die Leitfragen in Stichwörtern im Heft.   ", { size: 21 }), t("3 ", { bold: true, size: 21, color: NAVY }), t("Mach aus den Stichwörtern Sätze.", { size: 21 })], { after: 20 }),
    ...pl("1 Wybierz jeden temat. 2 Odpowiedz na pytania słowami-kluczami w zeszycie. 3 Ze słów-kluczy zrób zdania (po niemiecku).", { after: 30 }),
    p(t(""), { after: 30 }),
    table([hw, IN - hw], [0, 2].map((k) => new TableRow({ cantSplit: true, children: [bc(k), bc(k + 1)] }))),
  ];
}
let children, name;
if (PLM) {
  children = [p(t("Cel: " + D.ZIEL_PL, { size: 18, it: true, color: PLC }), { after: 20 }), p(t("Przebieg: Leseband · trzy cechy części głównej · piszesz akapit o swoim sporcie w zeszycie (po niemiecku) · * drugi akapit · sprawdzenie celu (Zielcheck).", { size: 18, it: true, color: PLC }), { after: 80 }), frame(merk()), gap(), frame(hilfe())];
  name = "Handreichung_Polnisch_Hauptteil";
} else if (MODE === "merk") {
  children = [0, 1, 2, 3].flatMap((i) => [frame(merk(), 3700), ...(i < 3 ? [gap()] : [])]);
  name = "Schnipsel_Merksatz_Hauptteil";
} else {
  children = [frame(hilfe(), 7600), gap(), frame(hilfe(), 7600)];
  name = "Schnipsel_Hilfe_Leitfragen_Hauptteil";
}
const props = { page: { size: { width: 11906, height: 16838 }, margin: { top: 450, bottom: 350, left: 500, right: 500 } } };
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{ properties: props, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + name + ".docx", buf));
