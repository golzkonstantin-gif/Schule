// Fehlerdetektiv: Sachtext mit 15 Fehlern (Zahl je Fehlerart vorgegeben). Ohne Farbflächen, ohne Zeitangaben.
// MODE=schnipsel: Schnipsel für die Klasse (2 pro A4) · MODE=ab: Arbeitsblatt (1 Seite) · MODE=loesung: Lösung · PL=1: Arbeitsblatt mit polnischer Aufgabe + Worterklärungen. Eine allgemeine Fassung für alle (Rückmeldung 3.12.).
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, AlignmentType } = require("docx");
const D = require("./fehlertext_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", GRAY = "9AA3B5", PLC = "5B4A8A";
const PLM = process.env.PL === "1", MODE = PLM ? "ab" : (process.env.MODE || "ab"), SOL = MODE === "loesung";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 22, bold: o.bold, italics: o.it, color: o.color || "000000", superScript: o.sup, strike: o.strike });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], alignment: o.align, spacing: { before: o.before || 0, after: o.after ?? 40, line: o.line }, pageBreakBefore: o.pb, keepNext: o.keepNext });
const plp = (x, o = {}) => p(t(x, { size: 18, it: true, color: PLC }), { after: o.after ?? 40, before: o.before });
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, borders: o.borders || bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), margins: { top: 50, bottom: 50, left: 100, right: 100 } });
const W = 11906 - 1400;
const ART = Object.fromEntries(D.ARTEN.map((a) => [a[0], a]));

function blatt(sport, first) {
  const F = D.FT[sport];
  const out = [];
  out.push(p([t(SOL ? "Lösung · Fehlerdetektiv" : "Fehlerdetektiv: Finde die 15 Fehler", { bold: true, size: 32, color: NAVY, font: "Cambria" }), t("   Sachtext", { size: 20, it: true, color: MUTED })], { after: 80, pb: !first }));
  if (!SOL) {
    const steps = ["Lies den Text einmal ganz.", "Streiche jedes falsche Wort durch und schreibe es richtig darüber. Setze fehlende Kommas ein.", "Zähle mit: Trage in die Tabelle ein, wie viele Fehler jeder Art du gefunden hast."];
    const stepsPL = ["Przeczytaj cały tekst.", "Skreśl każde błędne słowo i napisz je poprawnie nad nim. Wstaw brakujące przecinki.", "Licz: wpisz do tabeli, ile błędów każdego rodzaju znalazłeś/znalazłaś."];
    steps.forEach((x, i) => { out.push(p([t(`${i + 1}. `, { bold: true, color: NAVY }), t(x, { bold: true, color: NAVY })], { after: PLM ? 0 : 30 })); if (PLM) out.push(plp(stepsPL[i], { after: 30 })); });
    const cw = [700, 5300, 1700, 1700];
    const hdr = (x) => cell([p(t(x, { bold: true, size: 19, color: NAVY }), { after: 0 })], 0);
    const rows = [new TableRow({ children: ["", "Fehlerart", "im Text", "gefunden"].map((x, i) => new TableCell({ children: [p(t(x, { bold: true, size: 19, color: NAVY }), { after: 0, align: i > 1 ? AlignmentType.CENTER : undefined })], width: { size: cw[i], type: WidthType.DXA }, borders: bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), margins: { top: 40, bottom: 40, left: 100, right: 100 } })) })];
    D.ARTEN.forEach(([k, z, name, n, pl]) => rows.push(new TableRow({ children: [
      cell([p(t(z, { bold: true, size: 22, color: z === "Z" ? GREEN : RED }), { after: 0, align: AlignmentType.CENTER })], cw[0]),
      cell([p(t(name, { size: 20 }), { after: 0 }), ...(PLM ? [p(t(pl, { size: 17, it: true, color: PLC }), { after: 0 })] : [])], cw[1]),
      cell([p(t(String(n), { bold: true, size: 22 }), { after: 0, align: AlignmentType.CENTER })], cw[2]),
      cell([p(t("", { size: 22 }), { after: 0 })], cw[3]),
    ] })));
    rows.push(new TableRow({ children: [cell([p(t(""), { after: 0 })], cw[0]), cell([p(t("Summe", { bold: true, size: 20 }), { after: 0 })], cw[1]), cell([p(t("15", { bold: true, size: 22 }), { after: 0, align: AlignmentType.CENTER })], cw[2]), cell([p(t(""), { after: 0 })], cw[3])] }));
    out.push(new Table({ columnWidths: cw, width: { size: cw.reduce((a, c) => a + c, 0), type: WidthType.DXA }, rows }));
    out.push(p([t("Tipp: ", { bold: true, size: 18, color: RED }), t("Signalwort davor (das, beim, zum, schnelles …)? → groß.   Passt „dieses“ oder „welches“? → das, sonst dass.", { size: 18, color: MUTED })], { before: 60, after: 40 }));
    if (PLM) out.push(plp("Słowa: unterschätzt = niedoceniany · sich erholen = odpoczywać, regenerować się · der Tiefschlaf = sen głęboki · das Wachstumshormon = hormon wzrostu · ausschütten = wydzielać · das Gehirn = mózg · der Bildschirm = ekran · verlorene Zeit = stracony czas.", { after: 40 }));
  } else {
    out.push(p(t("Verbesserungen rot, Nummer hochgestellt. Kommas: rot mit Nummer.", { size: 18, it: true, color: MUTED }), { after: 60 }));
  }
  // Text
  out.push(p(t(F.titel, { bold: true, size: 28, font: "Cambria", color: NAVY }), { before: 120, after: 40 }));
  let runs = [], nr = 0;
  const flush = () => { if (runs.length) out.push(p(runs, { line: SOL ? 400 : (PLM ? 560 : 680), after: 60 })); runs = []; };
  F.seg.forEach((x) => {
    if (typeof x === "string") runs.push(t(x, { size: SOL ? 24 : 26 }));
    else if (x[0] === "#") { flush(); out.push(p(t(x[1], { bold: true, size: 25, font: "Cambria" }), { before: 60, after: 0, keepNext: true })); }
    else {
      nr++;
      if (!SOL) runs.push(t(x[0], { size: 26 }));
      else runs.push(t(x[1], { size: 24, bold: true, color: RED }), t(String(nr), { size: 24, sup: true, bold: true, color: RED }));
    }
  });
  flush();
  if (SOL) {
    nr = 0;
    out.push(p(t("Übersicht", { bold: true, size: 22, color: NAVY, font: "Cambria" }), { before: 120, after: 30 }));
    const errs = F.seg.filter((x) => Array.isArray(x) && x[0] !== "#");
    const line = errs.map((x, i) => `${i + 1} ${x[2] === "K" ? "Komma" : x[0] + " → " + x[1]} (${ART[x[2]][1]})`);
    for (let i = 0; i < 15; i += 5) out.push(p(t(line.slice(i, i + 5).join("   ·   "), { size: 19 }), { after: 30 }));
    out.push(p(t("R: Substantiv klein 2, 3, 7, 9, 13 · Verb als Substantiv 4, 6, 11, 14 · das/dass 1, 8, 12   ·   Z: Komma 5, 10, 15", { size: 19, bold: true }), { before: 40, after: 0 }));
  }
  return out;
}
// Schnipsel (Standard für die Klasse): zwei gleiche Schnipsel pro A4 hoch, kompakt.
function schnipsel() {
  const F = D.FT.Schlaf, IN = W - 300, out = [];
  out.push(p([t("Fehlerdetektiv: Finde die 15 Fehler", { bold: true, size: 26, color: NAVY, font: "Cambria" })], { after: 30 }));
  out.push(p([t("1. ", { bold: true, size: 19, color: NAVY }), t("Lies den Text.  ", { bold: true, size: 19, color: NAVY }), t("2. ", { bold: true, size: 19, color: NAVY }), t("Streiche falsche Wörter durch und schreibe sie richtig darüber. Setze fehlende Kommas ein.  ", { bold: true, size: 19, color: NAVY }), t("3. ", { bold: true, size: 19, color: NAVY }), t("Zähle mit.", { bold: true, size: 19, color: NAVY })], { after: 40 }));
  const cw = Math.floor(IN / 4);
  out.push(new Table({ columnWidths: [cw, cw, cw, IN - 3 * cw], width: { size: IN, type: WidthType.DXA }, rows: [new TableRow({ children: D.ARTEN.map(([k, z, name, n], i) => new TableCell({ width: { size: i < 3 ? cw : IN - 3 * cw, type: WidthType.DXA }, borders: bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), margins: { top: 30, bottom: 30, left: 80, right: 80 }, children: [
    p([t(z + "  ", { bold: true, size: 18, color: z === "Z" ? GREEN : RED }), t(name.replace(" (Signalwort!)", "").replace(" (vor weil, wenn, dass)", " vor weil/wenn/dass"), { size: 16 })], { after: 10 }),
    p([t(n + " Fehler", { bold: true, size: 18 }), t("   gefunden: ____", { size: 17, color: MUTED })], { after: 0 }),
  ] })) })] }));
  out.push(p(t(F.titel, { bold: true, size: 22, font: "Cambria", color: NAVY }), { before: 70, after: 0 }));
  let runs = [];
  const flush = () => { if (runs.length) out.push(p(runs, { line: 490, after: 20 })); runs = []; };
  F.seg.forEach((x) => {
    if (typeof x === "string") runs.push(t(x, { size: 21 }));
    else if (x[0] === "#") { flush(); out.push(p(t(x[1], { bold: true, size: 21, font: "Cambria" }), { before: 20, after: 0, keepNext: true })); }
    else runs.push(t(x[0], { size: 21 }));
  });
  flush();
  return out;
}
const sports = ["Schlaf"];
const SN = MODE === "schnipsel";
const frame = () => new Table({ columnWidths: [W], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ cantSplit: true, children: [new TableCell({ width: { size: W, type: WidthType.DXA }, borders: bs(b(BorderStyle.DASHED, 6, GRAY)), margins: { top: 90, bottom: 90, left: 150, right: 150 }, children: schnipsel() })] })] });
const children = SN ? [frame(), p(t("✂", { size: 16, color: GRAY }), { before: 20, after: 20 }), frame()] : sports.flatMap((s, i) => blatt(s, i === 0));
const name = SN ? "Schnipsel_Fehlerdetektiv_Schlaf" : PLM ? "Handreichung_Polnisch_Fehlerdetektiv" : SOL ? "Fehlerdetektiv_Sachtext_Schlaf_Loesung" : "Fehlerdetektiv_Sachtext_Schlaf";
const props = { page: { size: { width: 11906, height: 16838 }, margin: SN ? { top: 400, bottom: 300, left: 700, right: 700 } : { top: 650, bottom: 550, left: 700, right: 700 } } };
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 22 } } } }, sections: [{ properties: props, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + name + ".docx", buf));
