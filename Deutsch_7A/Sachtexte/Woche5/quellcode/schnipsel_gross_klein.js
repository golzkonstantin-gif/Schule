// Schnipsel „Groß oder klein?“: Substantive, Artikel, Verben, Personalpronomen – 12 Substantive fälschlich klein.
// 24 Wortgruppen statt Text (Wunsch 4.12.), allgemein (nicht sportartspezifisch). Ohne Farbflächen, ohne Zeitangaben.
// MODE=schnipsel (2 pro A4) · MODE=loesung (Lösung, 2 pro A4) · PL=1: Fassung für S-PL (Aufgabe + Merkhilfe auf Polnisch, Worterklärungen).
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GRAY = "9AA3B5", PLC = "5B4A8A";
const PLM = process.env.PL === "1", SOL = !PLM && process.env.MODE === "loesung";
// Wortgruppen statt Text (Wunsch 4.12.). {falsch|richtig} = Fehler; sonst richtig.
const ITEMS = ["der {wecker|Wecker}", "ich laufe", "ein {ball|Ball}", "die Schule", "wir trainieren", "eine {pause|Pause}", "das {handy|Handy}", "er wirft", "der Trainer", "ein {spiel|Spiel}", "sie lacht", "die {tafel|Tafel}", "wir lesen ein {buch|Buch}", "du gewinnst", "eine Tasche", "er packt die {jacke|Jacke}", "ihr schreibt einen {satz|Satz}", "das Tor", "ich treffe einen {freund|Freund}", "es regnet", "die {lehrerin|Lehrerin} erklärt", "ein {fehler|Fehler}", "sie spielen", "der Abend"];
const TEXT = ITEMS.join(" ");
const N = (TEXT.match(/\{/g) || []).length;
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.it, color: o.color || "000000", superScript: o.sup });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 30, line: o.line } });
const plp = (x, o = {}) => PLM ? [p(t(x, { size: 17, it: true, color: PLC }), { after: o.after ?? 30 })] : [];
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const W = 11906 - 1400, IN = W - 300;
const box = (children, border) => new Table({ columnWidths: [IN], width: { size: IN, type: WidthType.DXA }, rows: [new TableRow({ children: [new TableCell({ width: { size: IN, type: WidthType.DXA }, borders: bs(border), margins: { top: 60, bottom: 60, left: 120, right: 120 }, children })] })] });

function schnipsel() {
  const out = [];
  out.push(p([t(SOL ? "Lösung · Groß oder klein?" : "Groß oder klein? Finde die " + N + " Fehler", { bold: true, size: 28, color: NAVY, font: "Cambria" }), t(SOL ? "   Verbesserungen rot, richtige Wortgruppen ✓. Vergleiche und verbessere mit Grün." : "   In " + N + " der " + ITEMS.length + " Wortgruppen ist ein Substantiv kleingeschrieben.", { size: 19, it: true, color: MUTED })], { after: 60 }));
  if (!SOL) {
    out.push(box([
      p([t("Groß: ", { bold: true, size: 20, color: RED }), t("Substantive (der Ball, eine Pause) und jeder Satzanfang.", { size: 20 })], { after: 10 }),
      ...plp("Wielką literą: rzeczowniki (po niemiecku wszystkie!) i początek zdania."),
      p([t("Klein: ", { bold: true, size: 20, color: NAVY }), t("Artikel (der, die, das, ein, eine) · Verben (laufen, ich laufe) · Personalpronomen (ich, du, er, sie, es, wir, ihr).", { size: 20 })], { after: 10 }),
      ...plp("Małą literą: rodzajniki, czasowniki, zaimki osobowe."),
      p([t("Test (Artikelprobe): ", { bold: true, size: 20, color: RED }), t("Kann ich der, die, das oder ein, eine davorsetzen? → Substantiv → groß.", { size: 20 })], { after: 0 }),
      ...plp("Test: czy mogę postawić przed słowem der/die/das albo ein/eine? → rzeczownik → wielka litera.", { after: 0 }),
    ], b(BorderStyle.SINGLE, 12, RED)));
    out.push(p([t("1. ", { bold: true, size: 20, color: NAVY }), t("Kreise die Artikel ein und prüfe das Wort danach.  ", { bold: true, size: 20, color: NAVY }), t("2. ", { bold: true, size: 20, color: NAVY }), t("Mach bei unsicheren Wörtern die Artikelprobe.  ", { bold: true, size: 20, color: NAVY }), t("3. ", { bold: true, size: 20, color: NAVY }), t("Streiche falsche Wörter durch und schreibe sie richtig darüber. Ist alles richtig: ✓.", { bold: true, size: 20, color: NAVY })], { before: 80, after: 40 }));
    out.push(...plp("1. Zakreśl rodzajniki i sprawdź słowo po nich. 2. Przy niepewnych słowach zrób test z rodzajnikiem. 3. Skreśl błędne słowa i napisz je poprawnie nad nimi. Jeśli wszystko dobrze: ✓."));
  }
  let nr = 0;
  const COLS = 3, cw = Math.floor(IN / COLS);
  const cellOf = (item, i) => {
    const runs = [t(`${i + 1}  `, { size: 19, bold: true, color: MUTED })];
    let wrong = false;
    item.split(/(\{[^}]+\})/).filter(Boolean).forEach((seg) => {
      const m = seg.match(/^\{(.+)\|(.+)\}$/);
      if (!m) runs.push(t(seg, { size: 26 }));
      else if (!SOL) runs.push(t(m[1], { size: 26 }));
      else { wrong = true; nr++; runs.push(t(m[2], { size: 26, bold: true, color: RED })); }
    });
    if (SOL && !wrong) runs.push(t("   ✓", { size: 24, bold: true, color: "2E9E6B" }));
    return new TableCell({ width: { size: cw, type: WidthType.DXA }, borders: bs(b(BorderStyle.SINGLE, 4, "C9D3EA")), margins: { top: SOL ? 60 : 300, bottom: 60, left: 100, right: 80 }, children: [p(runs, { after: 0 })] });
  };
  const rows = [];
  for (let r = 0; r < ITEMS.length / COLS; r++) rows.push(new TableRow({ cantSplit: true, children: [0, 1, 2].map((c) => cellOf(ITEMS[r * COLS + c], r * COLS + c)) }));
  out.push(new Table({ columnWidths: Array(COLS).fill(cw), width: { size: cw * COLS, type: WidthType.DXA }, rows }));
  if (PLM) out.push(...plp("Słowa: der Wecker = budzik · die Tafel = tablica · die Jacke = kurtka · es regnet = pada deszcz.", { after: 0 }));
  return out;
}
const frame = () => new Table({ columnWidths: [W], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ cantSplit: true, children: [new TableCell({ width: { size: W, type: WidthType.DXA }, borders: bs(b(BorderStyle.DASHED, 6, GRAY)), margins: { top: 110, bottom: 110, left: 150, right: 150 }, children: schnipsel() })] })] });
const children = PLM ? [frame()] : [frame(), p(t("✂", { size: 16, color: GRAY }), { before: 40, after: 40 }), frame()];
const name = PLM ? "Handreichung_Polnisch_Gross_oder_klein" : SOL ? "Schnipsel_Gross_oder_klein_Loesung" : "Schnipsel_Gross_oder_klein";
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 500, bottom: 400, left: 700, right: 700 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + name + ".docx", buf));
