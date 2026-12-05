// AB „Weltsprachen – ein Interview“ (LB S. 186), Stand 5.12.: Muster in eigenen Worten, Hinweis „Nicht abschreiben“ mit Beispielpaar,
// Wortkasten (Theorie, Amtssprache, Verkehrssprache), verbindliches Gerüst mit Pflicht-Bausteinen zum Abhaken. Ohne Farbflächen, ohne Zeitangaben.
// PL=1: Handreichung Polnisch.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle } = require("docx");
const D = require("./interview_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", PLC = "5B4A8A", BLUE = "3F7CC4";
const PLM = process.env.PL === "1";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.it, color: o.color || "000000", underline: o.u ? {} : undefined });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 30, line: o.line }, indent: o.indent, keepNext: o.keepNext });
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const W = 11906 - 1200;
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, borders: o.borders || bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), margins: { top: o.m ?? 45, bottom: o.m ?? 45, left: 100, right: 100 } });
const box = (children, col = NAVY, sz = 8) => new Table({ columnWidths: [W], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ cantSplit: true, children: [cell(children, W, { borders: bs(b(BorderStyle.SINGLE, sz, col)), m: 60 })] })] });
const hd = (x, col = NAVY) => p(t(x, { bold: true, size: 23, color: col, font: "Cambria" }), { before: 90, after: 40, keepNext: true });
const rich = (s, size) => s.split(/(\{[BK]:[^}]+\})/).filter(Boolean).map((seg) => { const m = seg.match(/^\{([BK]):(.+)\}$/); if (!m) return t(seg, { size }); return m[1] === "B" ? t(m[2], { size, bold: true, color: BLUE, u: true }) : t(m[2], { size, bold: true, color: RED }); });
const EXP = "Prof. Dr. ____________";

let children;
if (!PLM) {
  const muster = D.MUSTER.map(([sp, x]) => p([t((sp === "E" ? EXP : "Reporter") + ": ", { bold: true, size: 21, color: sp === "E" ? GREEN : NAVY }), ...rich(x, 21)], { after: 40 }));
  const gw = [1450, 3300, W - 4750];
  const ger = new Table({ columnWidths: gw, width: { size: W, type: WidthType.DXA }, rows: [
    new TableRow({ children: [["Abschnitt", NAVY], ["Reporter fragt", NAVY], ["Experte antwortet – Pflicht-Bausteine ☐", GREEN]].map(([x, c], i) => cell([p(t(x, { bold: true, size: 20, color: c }), { after: 0 })], gw[i])) }),
    ...D.GERUEST.map(([a, q, xs, st]) => new TableRow({ cantSplit: true, children: [
      cell([p(t((st ? "* " : "") + a, { bold: true, size: 21, color: NAVY }), { after: 0 })], gw[0]),
      cell([p(t(q, { size: 21 }), { after: 0 })], gw[1]),
      cell(xs.map((x) => p([t("☐  ", { size: 21 }), t(x, { size: 21 })], { after: 15 })), gw[2]),
    ] })),
  ] });
  children = [
    p([t("Weltsprachen – ein Interview", { bold: true, size: 32, color: NAVY, font: "Cambria" }), t("   LB S. 186", { size: 19, it: true, color: MUTED })], { after: 50 }),
    ...D.AUFTRAG.map((x, i) => p([t(`${i + 1}. `, { bold: true, size: 21, color: NAVY }), t(x, { bold: true, size: 21, color: NAVY })], { after: 20 })),
    hd("Muster: So beginnt das Interview"),
    box(muster, NAVY, 8),
    p(t(""), { after: 60 }),
    box([
      p(t(D.EIGENE.text, { bold: true, size: 21 }), { after: 40 }),
      p([t("✗ abgeschrieben: ", { bold: true, size: 20, color: RED }), t(D.EIGENE.falsch, { size: 20 })], { after: 15 }),
      p([t("✓ eigene Worte: ", { bold: true, size: 20, color: GREEN }), t(D.EIGENE.richtig, { size: 20 })], { after: 0 }),
    ], RED, 14),
    hd("Fremdwörter erklären"),
    ...D.WORT.map(([w, e]) => p([t(w + " – ", { bold: true, size: 20 }), t(e, { size: 20 })], { after: 25 })),
    hd("Dein Interview: Pflicht-Bausteine in dieser Reihenfolge"),
    ger,
    p([t("Gedankliche Brücken: ", { bold: true, size: 19, color: BLUE }), t(D.BRUECKEN.map(([w, e]) => `${w} (${e})`).join(" · "), { size: 19 })], { before: 50, after: 15 }),
    p([t("Achte auf: ", { bold: true, size: 19, color: RED }), t("Komma vor dass · Substantive groß · Name mit Doppelpunkt, keine Anführungszeichen · Fragezeichen · Präsens.", { size: 19 })], { after: 0 }),
  ];
} else {
  const plp = (x, o = {}) => p(t(x, { size: 19, it: true, color: PLC }), { after: o.after ?? 40, indent: o.indent });
  const VOK = [["das Interview, die Interviews", "wywiad"], ["der Reporter / der Experte", "reporter / ekspert"], ["die Weltsprache, -n", "język światowy"], ["die Muttersprache · die Fremdsprache", "język ojczysty · język obcy"], ["die Verbreitung", "rozpowszechnienie"], ["geografisch · der Kontinent, -e", "geograficzny · kontynent"], ["die Wirtschaft · die Kultur", "gospodarka · kultura"], ["vom Aussterben bedroht", "zagrożony wymarciem"], ["schätzen", "szacować"]];
  children = [
    p([t("Handreichung · Weltsprachen – ein Interview", { bold: true, size: 28, color: NAVY, font: "Cambria" }), t("   LB S. 186", { size: 18, it: true, color: MUTED })], { after: 60 }),
    p([t("Cel: ", { bold: true, size: 19, color: PLC }), t(D.ZIEL_PL, { size: 19, it: true, color: PLC })], { after: 30 }),
    plp("Przebieg: Leseband · wzór wywiadu · piszesz sama dalej w zeszycie według schematu (Pflicht-Bausteine) · w parach: porównujecie, szukacie przepisanych zdań, czytacie w rolach · Zielcheck."),
    p(t("Was ist zu tun? / Co masz zrobić?", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 80, after: 30 }),
    ...D.AUFTRAG.flatMap((x, i) => [p([t(`${i + 1}. `, { bold: true, size: 20, color: NAVY }), t(x, { size: 20 })], { after: 0 }), plp(D.AUFTRAG_PL[i], { indent: { left: 300 } })]),
    p(t("Nicht abschreiben!", { bold: true, size: 21, color: RED }), { before: 60, after: 10 }),
    plp(D.EIGENE.pl),
    plp("Pflicht-Bausteine = obowiązkowe początki zdań. Każdy musi pojawić się w twoim wywiadzie, potem go odhaczasz (✓). Treść (o czym mówi teoria) znajdujesz sama w tekście."),
    plp("Gedankliche Brücken = słowa łączące: dazu (do tego), auch (też), außerdem (poza tym), deshalb (dlatego). Przed „dass“ zawsze przecinek."),
    p(t("Fremdwörter / Wyrazy obce", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 60, after: 20 }),
    ...D.WORT.map(([w, , pl]) => p([t(w, { bold: true, size: 19 }), t("  –  " + pl, { size: 18, it: true, color: PLC })], { after: 15 })),
    p(t("Wörter / Słówka", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 60, after: 20 }),
    ...VOK.map(([de, pl]) => p([t(de, { bold: true, size: 19 }), t("  –  " + pl, { size: 18, it: true, color: PLC })], { after: 15 })),
  ];
}
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 550, bottom: 450, left: 600, right: 600 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + (PLM ? "Handreichung_Polnisch_Interview_Weltsprachen" : "AB_Interview_Weltsprachen") + ".docx", buf));
