// AB „Weltsprachen – ein Interview“ (LB S. 186), Stand 5.12.: Muster in eigenen Worten, Hinweis „Nicht abschreiben“ mit Beispielpaar, S. 2 Interview mit inhaltssteuernden Reporterfragen, freien Zeilen, Wendungen als Angebot und Checkliste;
// Wortkasten (Theorie, Amtssprache, Verkehrssprache). Ohne Farbflächen, ohne Zeitangaben.
// PL=1: Handreichung Polnisch.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, TabStopType, LeaderType } = require("docx");
const D = require("./interview_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", PLC = "5B4A8A", BLUE = "3F7CC4";
const PLM = process.env.PL === "1";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.it, color: o.color || "000000", underline: o.u ? {} : undefined });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 30, line: o.line }, indent: o.indent, keepNext: o.keepNext, pageBreakBefore: o.pb, tabStops: o.tabs });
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
  const muster = D.MUSTER.map(([sp, x]) => p([t((sp === "E" ? EXP : "Reporter") + ": ", { bold: true, size: 26, color: sp === "E" ? GREEN : NAVY }), ...rich(x, 26)], { after: 40 }));
  // Schreibteil „Mein Interview“ – vollständig auf S. 2. Stand 5.12.: Reporterfragen steuern den Inhalt, freie Zeilen, Wendungen als Angebot, Checkliste.
  const TAB = [{ type: TabStopType.RIGHT, position: W, leader: LeaderType.UNDERSCORE }];
  const LH = 660;
  const ln = (runs, o = {}) => p([...runs, t("\t", { size: 21, color: "9AA3B5" })], { tabs: TAB, line: LH, after: 0, indent: o.indent });
  const lnQ = (pre, post) => p([t("Reporter: ", { bold: true, size: 21, color: NAVY }), t(pre, { size: 21 }), t("\t", { size: 21 }), t(post, { size: 21 })], { tabs: [{ type: TabStopType.RIGHT, position: W - 200, leader: LeaderType.UNDERSCORE }], line: LH, after: 0 });
  const schreib = [
    p([t("Mein Interview", { bold: true, size: 30, color: NAVY, font: "Cambria" }), t("   Weltsprachen · LB S. 186", { size: 19, it: true, color: MUTED })], { pb: true, after: 40, keepNext: true }),
    p([t("Mein Experte: Prof. Dr. ", { bold: true, size: 22, color: GREEN }), t("\t", { size: 22 })], { tabs: [{ type: TabStopType.LEFT, position: 7600, leader: LeaderType.UNDERSCORE }], line: LH, after: 20 }),
    p(t("… Dazu gibt es mehrere Theorien. Es sind drei.  (Ende des Musters – hier geht es weiter)", { size: 19, it: true, color: MUTED }), { after: 40 }),
  ];
  // je Abschnitt: Reporterfrage (steuert den Inhalt) über die ganze Breite, darunter links freie Schreibzeilen, rechts „Das kannst du verwenden“ (2–3 Wendungen)
  const RW = 3000, LW = W - RW;
  const lnL = () => p(t("\t", { size: 21 }), { tabs: [{ type: TabStopType.RIGHT, position: LW - 220, leader: LeaderType.UNDERSCORE }], line: LH, after: 0 });
  const NOB = bs(b(BorderStyle.NONE, 0, "FFFFFF"));
  D.INTERVIEW.forEach(([a, q, xs, st, n, nach]) => {
    schreib.push(p(t((st ? "* " : "") + a, { bold: true, size: 22, color: NAVY, font: "Cambria" }), { before: 80, after: 10, keepNext: true }));
    if (q.includes("…")) { const [pre, post] = q.split("…"); schreib.push(lnQ(pre, post)); }
    else schreib.push(p([t("Reporter: ", { bold: true, size: 21, color: NAVY }), t(q, { size: 21 })], { after: 20, keepNext: true }));
    schreib.push(new Table({ columnWidths: [LW, RW], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ cantSplit: true, children: [
      new TableCell({ width: { size: LW, type: WidthType.DXA }, borders: NOB, margins: { top: 0, bottom: 0, left: 0, right: 100 }, children: [
        p([t("Experte: ", { bold: true, size: 21, color: GREEN }), t("\t", { size: 21 })], { tabs: [{ type: TabStopType.RIGHT, position: LW - 220, leader: LeaderType.UNDERSCORE }], line: LH, after: 0 }),
        ...Array.from({ length: n - 1 }, lnL),
      ] }),
      new TableCell({ width: { size: RW, type: WidthType.DXA }, borders: { top: NOB.top, bottom: NOB.bottom, right: NOB.right, left: b(BorderStyle.SINGLE, 6, "B9C6E8") }, margins: { top: 60, bottom: 40, left: 140, right: 40 }, children: [
        p(t("Das kannst du verwenden:", { size: 17, it: true, color: MUTED }), { after: 30 }),
        ...xs.map((x) => p(t(x, { size: 19, color: MUTED }), { after: 30 })),
      ] }),
    ] })] }));
    if (nach) schreib.push(p([t("Reporter: ", { bold: true, size: 21, color: NAVY }), t(nach, { size: 21 })], { before: 40, after: 0 }));
  });
  schreib.push(p(t("Checkliste – prüfe dein Interview", { bold: true, size: 22, color: RED, font: "Cambria" }), { before: 120, after: 30, keepNext: true }));
  D.CHECKLISTE.forEach(([x]) => schreib.push(p([t("☐  ", { size: 21 }), t(x, { size: 20 })], { after: 15 })));
  children = [
    p([t("Weltsprachen – ein Interview", { bold: true, size: 37, color: NAVY, font: "Cambria" }), t("   LB S. 186", { size: 24, it: true, color: MUTED })], { after: 50 }),
    ...D.AUFTRAG.map((x, i) => p([t(`${i + 1}. `, { bold: true, size: 26, color: NAVY }), t(x, { bold: true, size: 26, color: NAVY })], { after: 20 })),
    hd("Muster: So beginnt das Interview"),
    box(muster, NAVY, 8),
    p(t(""), { after: 60 }),
    box([
      p(t(D.EIGENE.text, { bold: true, size: 26 }), { after: 40 }),
      p([t("✗ abgeschrieben: ", { bold: true, size: 25, color: RED }), t(D.EIGENE.falsch, { size: 25 })], { after: 15 }),
      p([t("✓ eigene Worte: ", { bold: true, size: 25, color: GREEN }), t(D.EIGENE.richtig, { size: 25 })], { after: 0 }),
    ], RED, 14),
    hd("Fremdwörter erklären"),
    ...D.WORT.map(([w, e]) => p([t(w + " – ", { bold: true, size: 25 }), t(e, { size: 25 })], { after: 25 })),
    ...schreib,
  ];
} else {
  const plp = (x, o = {}) => p(t(x, { size: 19, it: true, color: PLC }), { after: o.after ?? 40, indent: o.indent });
  const VOK = [["das Interview, die Interviews", "wywiad"], ["der Reporter / der Experte", "reporter / ekspert"], ["die Weltsprache, -n", "język światowy"], ["die Muttersprache · die Fremdsprache", "język ojczysty · język obcy"], ["die Verbreitung", "rozpowszechnienie"], ["geografisch · der Kontinent, -e", "geograficzny · kontynent"], ["die Wirtschaft · die Kultur", "gospodarka · kultura"], ["vom Aussterben bedroht", "zagrożony wymarciem"], ["schätzen", "szacować"]];
  children = [
    p([t("Handreichung · Weltsprachen – ein Interview", { bold: true, size: 28, color: NAVY, font: "Cambria" }), t("   LB S. 186", { size: 18, it: true, color: MUTED })], { after: 60 }),
    p([t("Cel: ", { bold: true, size: 19, color: PLC }), t(D.ZIEL_PL, { size: 19, it: true, color: PLC })], { after: 30 }),
    plp("Przebieg: Leseband · wzór wywiadu · piszesz sama wywiad na stronie 2 (odpowiadasz na pytania reportera) · w parach: porównujecie, szukacie przepisanych zdań, czytacie w rolach · Zielcheck."),
    p(t("Was ist zu tun? / Co masz zrobić?", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 80, after: 30 }),
    ...D.AUFTRAG.flatMap((x, i) => [p([t(`${i + 1}. `, { bold: true, size: 20, color: NAVY }), t(x, { size: 20 })], { after: 0 }), plp(D.AUFTRAG_PL[i], { indent: { left: 300 } })]),
    p(t("Nicht abschreiben!", { bold: true, size: 21, color: RED }), { before: 60, after: 10 }),
    plp(D.EIGENE.pl),
    plp("Pytania reportera pokazują, co musi być w odpowiedzi. Po prawej są zwroty (Das kannst du verwenden) – możesz ich użyć, ale nie musisz. Na końcu sprawdź listę kontrolną: co najmniej 2 słowa łączące, wyjaśnione wyrazy obce, własne słowa, przecinek przed „dass“."),
    plp("Gedankliche Brücken = słowa łączące: dazu (do tego), auch (też), außerdem (poza tym), deshalb (dlatego). Przed „dass“ zawsze przecinek."),
    p(t("Fremdwörter / Wyrazy obce", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 60, after: 20 }),
    ...D.WORT.map(([w, , pl]) => p([t(w, { bold: true, size: 19 }), t("  –  " + pl, { size: 18, it: true, color: PLC })], { after: 15 })),
    p(t("Wörter / Słówka", { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 60, after: 20 }),
    ...VOK.map(([de, pl]) => p([t(de, { bold: true, size: 19 }), t("  –  " + pl, { size: 18, it: true, color: PLC })], { after: 15 })),
  ];
}
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 550, bottom: 450, left: 600, right: 600 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + (PLM ? "Handreichung_Polnisch_Interview_Weltsprachen" : "AB_Interview_Weltsprachen") + ".docx", buf));
