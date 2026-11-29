// Schreibblatt „Hauptteil eines Sachtexts“: je Sportart ein A4-Blatt beidseitig (S. 1 Hilfen, S. 2 Schreiben). Ohne Farbflächen, ohne Zeitangaben.
// Standard: drei Fassungen (Judo, Handball, Gewichtheben) in einer Datei. PL=1: Handreichung Polnisch für S-PL (Handball), zweisprachig.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, PageBreak } = require("docx");
const D = require("./hauptteil_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", GRAY = "9AA3B5", PLC = "5B4A8A";
const PLM = process.env.PL === "1";
const COLS = [NAVY, RED, GREEN];
const K = PLM ? 1 : 1.22, z = (n) => Math.round(n * K);
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.it, color: o.color || "000000" });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 30, line: o.line }, indent: o.indent, pageBreakBefore: o.pb });
const pl = (x, o = {}) => PLM ? [p(t(x, { size: o.size || 18, it: true, color: PLC }), { after: o.after ?? 20, indent: o.indent })] : [];
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const NB = bs(b(BorderStyle.NONE, 0, "FFFFFF"));
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, borders: o.borders || NB, margins: { top: o.m ?? 60, bottom: o.m ?? 60, left: o.ml ?? 110, right: o.ml ?? 110 } });
const table = (cols, rows) => new Table({ columnWidths: cols, width: { size: cols.reduce((a, c) => a + c, 0), type: WidthType.DXA }, rows });
const W = 11906 - 1300;
const line = (n, len = 92) => Array.from({ length: n }, () => p(t("_".repeat(len), { color: GRAY, size: 21 }), { after: 0, line: 560 }));
const head = (x, size = Math.round(23 * (process.env.PL === "1" ? 1 : 1.15)), col = NAVY, before = 120) => p(t(x, { bold: true, size, color: col, font: "Cambria" }), { before, after: 40 });

function blatt(sport, first) {
  const out = [];
  // ---------- Seite 1: Hilfen ----------
  out.push(p([t("Der Hauptteil eines Sachtexts", { bold: true, size: z(32), color: NAVY, font: "Cambria" }), t("   Schreibhilfe · " + sport, { size: z(22), it: true, color: MUTED })], { after: 60, pb: !first }));
  if (PLM) out.push(...pl("Cel: " + D.ZIEL_PL + " Przebieg: Leseband · trzy cechy części głównej · wybierasz jeden temat (Baustein), notujesz słowa-klucze, piszesz akapit po niemiecku · * drugi akapit · sprawdzenie z listą kontrolną.", { after: 60 }));
  out.push(table([W], [new TableRow({ children: [cell([
    p(t(D.KERN, { bold: true, size: z(22) }), { after: PLM ? 20 : 0 }),
    ...pl(D.KERN_PL, { after: 0 }),
  ], W, { borders: bs(b(BorderStyle.SINGLE, 12, RED)), m: 80 })] })]));
  out.push(head("Drei Merkmale – mit Satzanfängen"));
  const cw = Math.floor(W / 3);
  out.push(table([cw, cw, W - 2 * cw], [new TableRow({ children: D.MERK.map(([h, sub, plx, xs], i) => cell([
    p([t(`${i + 1}  `, { bold: true, size: z(22), color: COLS[i] }), t(h, { bold: true, size: z(22), color: COLS[i] })], { after: 10 }),
    p(t(sub, { size: z(18), it: true, color: MUTED }), { after: 30 }),
    ...pl(plx, { after: 30 }),
    ...xs.map((x) => p(t("• " + x, { size: z(20) }), { after: z(25) })),
  ], i < 2 ? cw : W - 2 * cw, { borders: bs(b(BorderStyle.SINGLE, 8, COLS[i])) })) })]));
  out.push(p([t("Verknüpfen: ", { bold: true, size: z(20), color: NAVY }), t("zuerst · dann · danach · außerdem · deshalb · am Ende", { size: z(20) })], { before: 60, after: 0 }));
  out.push(head("Bausteine – wähle einen (* zweiter Absatz: einen anderen)"));
  if (PLM) out.push(...pl("Wybierz jeden temat. Pytania pomagają ci znaleźć treść. Słowa w „Wortspeicher“ to terminy fachowe twojego sportu.", { after: 40 }));
  const hw = Math.floor(W / 2);
  const bcell = (k) => {
    const [name, qs] = D.BAUST[k];
    return cell([
      p(t(name, { bold: true, size: z(23), color: NAVY, font: "Cambria" }), { after: 30 }),
      ...qs.flatMap(([q, qp]) => [p(t("? " + q, { size: z(19) }), { after: PLM ? 0 : 40 }), ...pl(qp, { size: z(17), after: 15, indent: { left: 200 } })]),
      ...(PLM ? [p([t("Wortspeicher: ", { bold: true, size: 18, color: RED }), t(D.WORT[sport][k].join(" · "), { size: 18 })], { before: 50, after: 0 })]
        : [p(t("Wortspeicher " + sport, { bold: true, size: 21, color: RED }), { before: 80, after: 20 }), ...D.WORT[sport][k].map((w) => p(t("– " + w, { size: 21 }), { after: 10, indent: { left: 150 } }))]),
    ], hw, { borders: bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), m: z(70) });
  };
  out.push(table([hw, W - hw], [0, 2].map((k) => new TableRow({ cantSplit: true, children: [bcell(k), bcell(k + 1)] }))));
  // ---------- Seite 2: Schreiben ----------
  out.push(p([t("Mein Hauptteil", { bold: true, size: 30, color: NAVY, font: "Cambria" }), t("   " + sport + "   Name: ______________________", { size: 21, color: MUTED })], { after: 80, pb: true }));
  out.push(p([t("1  Baustein ankreuzen:   ", { bold: true, size: 21, color: NAVY }), ...D.BAUST.map(([n]) => t("☐ " + n + "     ", { size: 21 }))], { after: 20 }));
  out.push(...pl("Zaznacz temat. Najlepiej taki, który zapowiedziałeś/zapowiedziałaś we wstępie (Überblick).", { after: 40 }));
  out.push(p(t("2  Stichwörter zu den Leitfragen:", { bold: true, size: 21, color: NAVY }), { before: 60, after: 0 }));
  out.push(...pl("Zapisz słowa-klucze (po niemiecku), nie całe zdania.", { after: 0 }));
  out.push(...line(2));
  out.push(p(t("3  Absatz schreiben (4–6 Sätze, Präsens):", { bold: true, size: 21, color: NAVY }), { before: 100, after: 0 }));
  out.push(...pl("Napisz akapit (4–6 zdań, w czasie teraźniejszym) z trzema cechami.", { after: 0 }));
  out.push(p([t("Teilüberschrift: ", { bold: true, size: 21 }), t("_".repeat(72), { color: GRAY })], { after: 0, line: 560 }));
  out.push(...line(PLM ? 7 : 10));
  out.push(p(t("* 4  Zweiter Absatz zu einem anderen Baustein:", { bold: true, size: 21, color: NAVY }), { before: 100, after: 0 }));
  out.push(p([t("Teilüberschrift: ", { bold: true, size: 21 }), t("_".repeat(72), { color: GRAY })], { after: 0, line: 560 }));
  out.push(...line(PLM ? 5 : 7));
  out.push(p(t("Checkliste (✓ / ✗)", { bold: true, size: 21, color: NAVY }), { before: 120, after: 30 }));
  out.push(...D.CHECK.flatMap(([x, y]) => [p([t("☐  ", { size: 21 }), t(x, { size: 20 })], { after: PLM ? 0 : 20 }), ...pl(y, { size: 17, indent: { left: 360 }, after: 15 })]));
  return out;
}
const sports = PLM ? ["Handball"] : ["Judo", "Handball", "Gewichtheben"];
const children = sports.flatMap((s, i) => blatt(s, i === 0));
const props = { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 500, left: 650, right: 650 } } };
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: props, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + (PLM ? "Handreichung_Polnisch_Hauptteil_Handball" : "Schreibblatt_Hauptteil_3_Fassungen") + ".docx", buf));
