// AB „Weltsprachen – ein Interview“ (LB S. 186). A4, ohne Farbflächen, ohne Zeitangaben. PL=1: Handreichung Polnisch (eigene Seite).
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle } = require("docx");
const D = require("./interview_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", GRAY = "9AA3B5", PLC = "5B4A8A", BLUE = "3F7CC4";
const PLM = process.env.PL === "1";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.it, color: o.color || "000000", underline: o.u ? {} : undefined });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 30, line: o.line }, indent: o.indent, keepNext: o.keepNext });
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const W = 11906 - 1300;
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, borders: o.borders || bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), margins: { top: o.m ?? 50, bottom: o.m ?? 50, left: 100, right: 100 } });
const box = (children, col = NAVY, sz = 8) => new Table({ columnWidths: [W], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ children: [cell(children, W, { borders: bs(b(BorderStyle.SINGLE, sz, col)), m: 70 })] })] });
const hd = (x, col = NAVY) => p(t(x, { bold: true, size: 22, color: col, font: "Cambria" }), { before: 100, after: 40, keepNext: true });
const rich = (s, size) => s.split(/(\{[BK]:[^}]+\})/).filter(Boolean).map((seg) => { const m = seg.match(/^\{([BK]):(.+)\}$/); if (!m) return t(seg, { size }); return m[1] === "B" ? t(m[2], { size, bold: true, color: BLUE, u: true }) : t(m[2], { size, bold: true, color: RED }); });

let children;
if (!PLM) {
  const muster = D.MUSTER.map(([sp, x]) => p([t((sp === "E" ? "Prof. Dr. ____________" : sp) + ": ", { bold: true, size: 23, color: sp === "E" ? GREEN : NAVY }), ...rich(x, 21)], { after: 50, indent: { left: 0 } }));
  const sw = [1500, 2600, W - 4100];
  const stich = new Table({ columnWidths: sw, width: { size: W, type: WidthType.DXA }, rows: D.STICH.map(([a, bb, xs]) => new TableRow({ cantSplit: true, children: [
    cell([p(t(a, { bold: true, size: 22, color: NAVY }), { after: 0 })], sw[0]),
    cell([p(t(bb, { bold: true, size: 22 }), { after: 0 })], sw[1]),
    cell(xs.map((x) => p(t("• " + x, { size: 21 }), { after: 10 })), sw[2]),
  ] })) });
  const cw = Math.floor(W / 3);
  const spr = new Table({ columnWidths: [cw, cw, W - 2 * cw], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ children: [
    cell([p(t("Reporter fragt und leitet über", { bold: true, size: 21, color: NAVY }), { after: 20 }), ...D.REPORTER.map((x) => p(t("• " + x, { size: 20 }), { after: 10 }))], cw, { borders: bs(b(BorderStyle.SINGLE, 8, NAVY)) }),
    cell([p(t("Experte antwortet", { bold: true, size: 21, color: GREEN }), { after: 20 }), ...D.EXPERTE.map((x) => p(t("• " + x, { size: 20 }), { after: 10 }))], cw, { borders: bs(b(BorderStyle.SINGLE, 8, GREEN)) }),
    cell([p(t("Gedankliche Brücken (LB S. 186)", { bold: true, size: 21, color: BLUE }), { after: 20 }), ...D.BRUECKEN.map(([w, e]) => p([t(w, { bold: true, size: 20, color: BLUE }), t(" – " + e, { size: 20 })], { after: 10 })), p(t("Sie verbinden Fragen und Antworten miteinander.", { size: 19, it: true, color: MUTED }), { before: 20, after: 0 })], W - 2 * cw, { borders: bs(b(BorderStyle.SINGLE, 8, BLUE)) }),
  ] })] });
  children = [
    p([t("Weltsprachen – ein Interview", { bold: true, size: 34, color: NAVY, font: "Cambria" }), t("   LB S. 186", { size: 21, it: true, color: MUTED })], { after: 60 }),
    ...D.AUFTRAG.map((x, i) => p([t(`${i + 1}. `, { bold: true, size: 22, color: NAVY }), t(x, { bold: true, size: 22, color: NAVY })], { after: 20 })),
    hd("Muster: So beginnt das Interview"),
    box(muster, NAVY, 8),
    hd("Stichpunkte für dein Interview"),
    stich,
    p([t("Worterklärungen: ", { bold: true, size: 20, color: MUTED }), ...D.WORT.flatMap(([w, e], i) => [t(w, { bold: true, size: 20 }), t(" = " + e + (i < D.WORT.length - 1 ? " · " : ""), { size: 20 })])], { before: 40, after: 0 }),
    hd("Sprachkasten"),
    spr,
    p([t("Achte auf: ", { bold: true, size: 21, color: RED }), t("Komma vor dass · Substantive groß (die Theorie, die Verbreitung) · Name mit Doppelpunkt, keine Anführungszeichen · Frage mit Fragezeichen · Präsens.", { size: 21 })], { before: 60, after: 20 }),
    p([t("Abschluss: ", { bold: true, size: 21, color: NAVY }), t(D.SCHLUSS.join("   ·   "), { size: 21 })], { after: 0 }),
  ];
} else {
  const plp = (x, o = {}) => p(t(x, { size: 19, it: true, color: PLC }), { after: o.after ?? 40, indent: o.indent });
  const VOK = [["das Interview, die Interviews", "wywiad"], ["der Reporter / die Reporterin", "reporter / reporterka"], ["der Experte / die Expertin", "ekspert / ekspertka"], ["die Weltsprache, -n", "język światowy"], ["die Muttersprache, -n", "język ojczysty"], ["die Fremdsprache, -n", "język obcy"], ["die Amtssprache, -n", "język urzędowy"], ["die Verkehrssprache, -n", "język komunikacji międzynarodowej (lingua franca)"], ["die Theorie, -n · der Denkansatz, -ansätze", "teoria · sposób myślenia"], ["die Verbreitung", "rozpowszechnienie"], ["die Weltbevölkerung", "ludność świata"], ["vom Aussterben bedroht", "zagrożony wymarciem"], ["schätzen", "szacować"]];
  children = [
    p([t("Handreichung · Weltsprachen – ein Interview", { bold: true, size: 28, color: NAVY, font: "Cambria" }), t("   LB S. 186", { size: 18, it: true, color: MUTED })], { after: 60 }),
    p([t("Cel: ", { bold: true, size: 19, color: PLC }), t(D.ZIEL_PL, { size: 19, it: true, color: PLC })], { after: 30 }),
    plp("Przebieg: Leseband · wzór wywiadu (na karcie pracy) · piszesz sama dalej w zeszycie · w parach: porównujecie i czytacie w rolach · Zielcheck."),
    p(t("Was ist zu tun? / Co masz zrobić?", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 80, after: 30 }),
    ...D.AUFTRAG.flatMap((x, i) => [p([t(`${i + 1}. `, { bold: true, size: 20, color: NAVY }), t(x, { size: 20 })], { after: 0 }), plp(D.AUFTRAG_PL[i], { indent: { left: 300 } })]),
    plp("Wywiad to rozmowa: reporter zadaje pytania, ekspert odpowiada. Zapis: imię + dwukropek, bez cudzysłowu. Ekspert mówi tylko to, co jest w tekście (wymyślić można tylko imię)."),
    plp("Gedankliche Brücken = „mosty myślowe“, słowa łączące: dazu (do tego), auch (też), außerdem (poza tym), deshalb (dlatego). Reporter używa ich, żeby przejść do następnego pytania."),
    plp("Uwaga: przed „dass“ zawsze przecinek: „Die Theorie besagt, dass …“."),
    p(t("Wörter / Słówka", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 80, after: 30 }),
    ...VOK.map(([de, pl]) => p([t(de, { bold: true, size: 19 }), t("  –  " + pl, { size: 18, it: true, color: PLC })], { after: 15 })),
  ];
}
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 500, left: 650, right: 650 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + (PLM ? "Handreichung_Polnisch_Interview_Weltsprachen" : "AB_Interview_Weltsprachen") + ".docx", buf));
