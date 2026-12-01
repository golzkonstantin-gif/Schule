// Doppelstunde Schluss + Sprachtraining Nominalisierung. Ohne Farbflächen, ohne Zeitangaben.
// MODE=merk: Merksätze Schluss + Nominalisierung (2 pro A4) · MODE=ft: Fehlertext Ü2 in drei Fassungen (je Seite 3 gleiche Schnipsel)
// PL=1: Handreichung Polnisch für S-PL (ein A4-Blatt).
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, HeightRule } = require("docx");
const D = require("./schluss_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", GRAY = "9AA3B5", PLC = "5B4A8A";
const PLM = process.env.PL === "1", MODE = process.env.MODE || "merk";
const COLS = [NAVY, RED, GREEN];
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.it, color: o.color || "000000" });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 20, line: o.line }, indent: o.indent, pageBreakBefore: o.pb });
const plp = (x, o = {}) => p(t(x, { size: o.size || 18, it: true, color: PLC }), { after: o.after ?? 30, indent: o.indent, before: o.before });
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const NB = bs(b(BorderStyle.NONE, 0, "FFFFFF"));
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, borders: o.borders || NB, margins: { top: o.m ?? 60, bottom: o.m ?? 60, left: o.ml ?? 100, right: o.ml ?? 100 } });
const table = (cols, rows) => new Table({ columnWidths: cols, width: { size: cols.reduce((a, c) => a + c, 0), type: WidthType.DXA }, rows });
const CUT = bs(b(BorderStyle.DASHED, 6, GRAY));
const W = 11906 - 1000, IN = W - 300;
const frame = (children, h) => table([W], [new TableRow({ height: h ? { value: h, rule: HeightRule.ATLEAST } : undefined, cantSplit: true, children: [cell(children, W, { borders: CUT, m: 110, ml: 150 })] })]);
const gap = () => p(t("✂", { size: 16, color: GRAY }), { before: 30, after: 30 });
const redBox = (children) => table([IN], [new TableRow({ children: [cell(children, IN, { borders: bs(b(BorderStyle.SINGLE, 12, RED)), m: 50 })] })]);

function merkSchluss() {
  const cw = Math.floor(IN / 3);
  return [
    p([t("Merksatz: Der Schluss eines Sachtexts", { bold: true, size: 24, color: NAVY, font: "Cambria" })], { after: 40 }),
    redBox([p(t(D.KERN_S, { bold: true, size: 20 }), { after: 0 })]),
    p(t(""), { after: 30 }),
    table([cw, cw, IN - 2 * cw], [new TableRow({ children: D.MERK_S.map(([h, sub, , xs], i) => cell([
      p(t(`${i + 1}  ${h}`, { bold: true, size: 19, color: COLS[i] }), { after: 10 }),
      p(t(sub, { size: 16, it: true, color: MUTED }), { after: 20 }),
      ...xs.map((x) => p(t("• " + x, { size: 18 }), { after: 10 })),
    ], i < 2 ? cw : IN - 2 * cw, { borders: bs(b(BorderStyle.SINGLE, 8, COLS[i])), m: 50, ml: 80 })) })]),
    p([t("Test: ", { bold: true, size: 18, color: RED }), t("Steht im Schluss etwas Neues? Dann gehört es in den Hauptteil.", { size: 18 })], { before: 40, after: 0 }),
  ];
}
function merkNom() {
  const c1 = 2300, c2 = IN - c1;
  return [
    p([t("Sprachtraining: Verben als Substantive", { bold: true, size: 24, color: NAVY, font: "Cambria" })], { before: 140, after: 40 }),
    redBox([p(t(D.KERN_N, { bold: true, size: 20 }), { after: 0 })]),
    p(t("Signalwörter", { bold: true, size: 19, color: NAVY }), { before: 60, after: 20 }),
    table([c1, c2], D.SIGNAL.map(([a, ex]) => new TableRow({ children: [cell([p(t(a, { bold: true, size: 19 }), { after: 0 })], c1, { m: 20 }), cell([p(t(ex, { size: 19 }), { after: 0 })], c2, { m: 20 })] }))),
    p([t("Test: ", { bold: true, size: 18, color: RED }), t("Steht ein Signalwort davor? → groß.   ", { size: 18 }), t("Wofür? ", { bold: true, size: 18, color: RED }), t("Typischer Fehler in Klassenarbeiten. Englisch: running → das Laufen.", { size: 18 })], { before: 50, after: 0 }),
  ];
}
function fehlertext(sport) {
  const F = D.FT[sport];
  const runs = [];
  F.teile.forEach((x) => { if (Array.isArray(x)) runs.push(t(x[0], { size: 24 })); else runs.push(t(x, { size: 24 })); });
  return [
    p([t("Ü2  Fehlertext: " + F.titel, { bold: true, size: 24, color: NAVY, font: "Cambria" })], { after: 40 }),
    p([t("Im Text sind ", { size: 20 }), t("fünf", { bold: true, size: 20 }), t(" Verben kleingeschrieben, obwohl sie als Substantiv gebraucht werden.", { size: 20 })], { after: 10 }),
    p(t("1. Unterstreiche das Signalwort.   2. Streiche das falsche Wort durch und schreibe es richtig darüber.", { bold: true, size: 20, color: NAVY }), { after: 60 }),
    p(runs, { line: 720, after: 40 }),
  ];
}

let children, name;
if (PLM) {
  const hd = (x) => p(t(x, { bold: true, size: 21, color: NAVY, font: "Cambria" }), { before: 100, after: 30 });
  const de = (x, o = {}) => p(t(x, { size: 19, bold: o.bold }), { after: o.after ?? 10, indent: o.indent });
  children = [
    p([t("Handreichung · Schluss und Sprachtraining", { bold: true, size: 26, color: NAVY, font: "Cambria" }), t("   pomoc dla ciebie – dodatkowo do materiałów klasy", { size: 17, it: true, color: MUTED })], { after: 60 }),
    p([t("Cel – część 1: ", { bold: true, size: 18, color: PLC }), t(D.Z1_PL, { size: 18, it: true, color: PLC })], { after: 10 }),
    p([t("Cel – część 2: ", { bold: true, size: 18, color: PLC }), t(D.Z2_PL, { size: 18, it: true, color: PLC })], { after: 30 }),
    plp("Przebieg: Leseband · kończysz akapity części głównej · zakończenie (der Schluss) – 3 cechy · piszesz zakończenie w zeszycie · korekta w parach (Partnerkorrektur) · Sprachtraining: czasowniki jako rzeczowniki · Ü1, Ü2, * Ü3 · Zielcheck."),
    hd("1  der Schluss, die Schlüsse – zakończenie"),
    plp(D.KERN_S_PL),
    ...D.MERK_S.flatMap(([h, , plx], i) => [de(`${i + 1}  ${h}`, { bold: true, after: 0 }), plp(plx, { indent: { left: 300 }, after: 15 })]),
    plp("Zadanie: Napisz zakończenie (2–3 zdania) do swojego tekstu w zeszycie. Użyj początków zdań z karteczki (Schnipsel).", { before: 30 }),
    hd("2  die Partnerkorrektur – korekta w parach"),
    plp("Wymieniacie się zeszytami. Szukasz tylko tych czterech rodzajów błędów. Nie poprawiasz! Ołówkiem piszesz na marginesie w tej linijce: R (die Rechtschreibung – ortografia) albo Z (das Zeichen – interpunkcja). Potem każdy sam szuka błędu w swojej linijce i poprawia na zielono."),
    ...D.FEHLER.flatMap(([k, h, , plx]) => [de(`${k}  ${h}`, { bold: true, after: 0 }), plp(plx, { indent: { left: 300 }, after: 15 })]),
    hd("3  die Nominalisierung, die Nominalisierungen – czasownik jako rzeczownik"),
    plp(D.KERN_N_PL),
    de("das Signalwort, die Signalwörter – słowo-sygnał:", { bold: true }),
    ...D.SIGNAL.map(([a, ex, plx]) => p([t(a + ": ", { bold: true, size: 19 }), t(ex + "  ", { size: 19 }), t("– " + plx, { size: 17, it: true, color: PLC })], { after: 10, indent: { left: 300 } })),
    hd("4  Zadania"),
    plp("Ü1: Duże czy małe? Napisz słowo poprawnie w zeszycie. Jeśli wielką literą – dopisz słowo-sygnał, np. „a) Zocken (beim)“."),
    plp("Ü2 (Fehlertext): W tekście jest pięć błędów. 1. Podkreśl słowo-sygnał. 2. Skreśl złe słowo i napisz poprawnie nad nim. Uwaga: jeden czasownik bez sygnału zostaje małą literą."),
    plp("* Ü3: Sprawdź swój własny tekst: podkreśl słowa-sygnały. Czy czasownik po nich jest wielką literą? Popraw na zielono."),
    plp("Zielcheck: trzy krótkie zadania w zeszycie, potem sprawdzenie na zielono."),
  ];
  name = "Handreichung_Polnisch_Schluss_Nominalisierung";
} else if (MODE === "merk") {
  children = [frame([...merkSchluss(), ...merkNom()], 7400), gap(), frame([...merkSchluss(), ...merkNom()], 7400)];
  name = "Schnipsel_Merksaetze_Schluss_Nominalisierung";
} else {
  children = ["Judo", "Handball", "Gewichtheben"].flatMap((s, si) => [0, 1, 2].flatMap((i) => [
    ...(i === 0 && si > 0 ? [p(t(""), { pb: true, after: 0 })] : []),
    frame(fehlertext(s), 4900), ...(i < 2 ? [gap()] : []),
  ]));
  name = "Schnipsel_Fehlertext_Nominalisierung_3_Fassungen";
}
const props = { page: { size: { width: 11906, height: 16838 }, margin: { top: 450, bottom: 350, left: 500, right: 500 } } };
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{ properties: props, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + name + ".docx", buf));
