const { C, W, t, p, table, save, bx, sd } = require("./lib.js");
const { TableCell, WidthType, BorderStyle, ShadingType } = require("docx");
const V = require("./themen.js");
const G = "B7791F", GL = "FCF3E0";
const dash = { style: BorderStyle.DASHED, size: 8, color: "7A7A7A" };
const B = { top: dash, bottom: dash, left: dash, right: dash };
const CW = Math.floor(W / 3);
const card = (i) => {
  const kids = [];
  if (V[i]) {
    const [a, b, qs] = V[i];
    kids.push(p([t((i + 1) + "  ", { font: "Cambria", bold: true, size: 36, color: G }), t(a, { bold: true, size: 23, color: C.NAVY })], { after: 50 }));
    kids.push(p(t(b, { italics: true, size: 20 }), { after: 70 }));
    qs.forEach((q) => kids.push(p(t("• " + q, { size: 19 }), { after: 30 })));
    kids.push(p(t("Namen: ____________________", { size: 18, color: C.MUTED }), { before: 80, after: 0 }));
  } else kids.push(p(t(""), { after: 0 }));
  return new TableCell({ children: kids, width: { size: CW, type: WidthType.DXA }, borders: B, shading: V[i] ? { fill: i % 2 ? "FFFFFF" : GL, type: ShadingType.CLEAR, color: "auto" } : undefined, margins: { top: 100, bottom: 100, left: 130, right: 130 } });
};
const rows = [0, 1, 2].map((r) => [0, 1, 2].map((c) => card(r * 3 + c)));
const { TableRow, Table } = require("docx");
const tbl = new Table({ width: { size: CW * 3, type: WidthType.DXA }, columnWidths: [CW, CW, CW], rows: rows.map((r) => new TableRow({ children: r, height: { value: 4900, rule: "exact" }, cantSplit: true })) });
(async () => save("Schnipsel_Vortragsthemen_8C.docx", [p(t("Vortragsthemen · Geschichte 8C · ausschneiden und auslegen", { size: 16, color: C.MUTED }), { after: 40 }), tbl], "Vortragsthemen-Schnipsel", { top: 500, bottom: 300, left: 600, right: 600 }))();
