const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, PageOrientation, Footer, PageNumber, PageBreak } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", GOLD = "C98A1E", L1 = "F4F7FD", L2 = "EAF0FA", GOLDL = "FFF6E0";
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 19, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 0 } });
const sd = (c, s = 6) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const bx = (c, s) => ({ top: sd(c, s), bottom: sd(c, s), left: sd(c, s), right: sd(c, s) });
const nb = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const cell = (ch, w, o = {}) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.b || bx("B8C2DB", 6), margins: { top: 50, bottom: 50, left: 90, right: 90 }, verticalAlign: o.v || VerticalAlign.TOP, columnSpan: o.span });
const W = [450, 3500, 5300, 1050, 1050, 1050, 1000, 2200]; const TOT = W.reduce((a, b) => a + b, 0);
const th = (txt, i) => cell(p(t(txt, { bold: true, size: 18, color: "FFFFFF" }), { align: i >= 3 && i <= 6 ? AlignmentType.CENTER : AlignmentType.LEFT }), W[i], { fill: NAVY, b: bx(NAVY, 6), v: VerticalAlign.CENTER });
const BOX = "☐";
const Q = (nr, frage, antwort, pt) => new TableRow({ cantSplit: true, children: [
  cell(p(t(String(nr), { bold: true, size: 22, color: GOLD })), W[0], { fill: L1 }), cell(p(t(frage, { size: 19, bold: true })), W[1]), cell(p(t(antwort, { size: 18, color: "1B5E3A" })), W[2], { fill: "F6FBF7" }),
  cell(p(t(BOX, { size: 30 }), { align: AlignmentType.CENTER }), W[3], { v: VerticalAlign.CENTER }), cell(p(t(BOX, { size: 30 }), { align: AlignmentType.CENTER }), W[4], { v: VerticalAlign.CENTER }), cell(p(t(BOX, { size: 30 }), { align: AlignmentType.CENTER }), W[5], { v: VerticalAlign.CENTER }),
  cell(p(t("___ / " + pt, { size: 18 }), { align: AlignmentType.CENTER }), W[6], { v: VerticalAlign.CENTER }), cell(p(t("")), W[7])] });
const sect = (txt) => new TableRow({ cantSplit: true, children: [cell(p(t(txt, { bold: true, size: 22, color: NAVY, font: "Cambria" })), TOT, { fill: L2, span: 8 })] });
const rows = [
  new TableRow({ tableHeader: true, children: ["Nr.", "Frage", "Erwartete Antwort (Stichworte)", "richtig", "mit Hilfe", "nicht gefunden", "Punkte", "Notiz"].map(th) }),
  sect("A  Absolutismus"),
  Q(1, "Was bedeutet „Absolutismus“?", "Herrschaftsform in Europa (17./18. Jh.): ein einzelner Monarch (König, Fürst) herrscht allein und uneingeschränkt (absolut); niemand kann ihn stoppen. 1 P: Monarch herrscht allein; 1 P: uneingeschränkt.", 2),
  Q(2, "Passt die Aussage „Ein Parlament muss jeder Steuererhöhung des Königs zustimmen“ zum Absolutismus? Warum (nicht)?", "Passt nicht: Ein Parlament würde die Macht des Königs begrenzen.", 1),
  Q(3, "Nenne die fünf Säulen, auf die Ludwig XIV. seine Macht stützte.", "Verwaltung und Justiz · Adel und Hof (Versailles) · Wirtschaft (Merkantilismus) · Religion (Gottesgnadentum) · Heer (stehendes Heer). 5 genannt: 3 P, 3 bis 4: 2 P, 1 bis 2: 1 P.", 3),
  Q(4, "Wähle eine Säule und erkläre, wie der König damit seine Macht sichert.", "Beispiele: Verwaltung und Justiz: Beamte handeln in seinem Namen, lettres de cachet, Kontrolle über das Land. Adel und Hof: Vorrechte und Feste, der Adel leistet keinen Widerstand. Wirtschaft: Staat lenkt die Wirtschaft, Geld für Hof, Beamte, Heer. Religion: Gottesgnadentum, 1685 ein König, ein Glaube. Heer: Berufssoldaten, Macht mit Gewalt durchsetzen. 1 P Merkmal, 2 P Wirkung.", 3),
  Q(5, "Wahr oder falsch? Ludwig XIV. verzichtete auf Söldner und baute ein stehendes Heer auf.", "Wahr.", 1),
  Q(6, "Wahr oder falsch? Ludwig XIV. erlaubte den Protestanten die freie Religionsausübung.", "Falsch: 1685 beendete er die religiöse Toleranz, ein König, ein Glaube. 1 P Kreuz, 1 P Begründung.", 2),
  Q(7, "Wahr oder falsch? Die Beamten Ludwigs XIV. waren dem Adel zum Gehorsam verpflichtet.", "Falsch: Sie handelten im Namen des Königs und waren ihm zum Gehorsam verpflichtet.", 2),
  Q(8, "Zusatz: Was ist Merkantilismus?", "Der Staat lenkt die Wirtschaft; es sollen mehr fertige Waren (Manufakturen) ins Ausland verkauft als von dort eingeführt werden (Zölle, Kolonien). Zusatzpunkt.", "+1"),
  sect("B  Die drei Stände"),
  Q(9, "Nenne die drei Stände und ordne die Zahlen zu: ca. 150 000, ca. 500 000, ca. 20 000 000.", "Klerus ca. 150 000 · Adel ca. 500 000 · Dritter Stand (Bauern und Bürger) ca. 20 000 000. 1 P je Stand.", 3),
  Q(10, "Welche Vorrechte hatten Klerus und Adel?", "Klerus: keine Steuern zahlen, eigene Gerichte. Adel: keine Steuern zahlen, alleiniges Jagdrecht. Dritter Stand: keine Vorrechte. 1 P je Stand mit Vorrechten.", 2),
  Q(11, "Welche Pflichten hatten die Stände?", "Klerus: für die Armen sorgen. Adel: verwaltende Aufgaben im Staat übernehmen. Dritter Stand (Bauern und Bürger): Steuern und hohe Abgaben zahlen, im Krieg Soldaten stellen. 1 P bei zwei Ständen richtig, 2 P bei allen drei.", 2),
  Q(12, "Wahr oder falsch? Der Klerus musste den Kirchenzehnt an den Dritten Stand (Bauern und Bürger) zahlen.", "Falsch: Umgekehrt, der Dritte Stand zahlte dem Klerus den Kirchenzehnt (10 % vom Einkommen). 1 P Kreuz, 1 P Begründung.", 2),
  Q(13, "Wahr oder falsch? Der Adel hatte das alleinige Jagdrecht.", "Wahr.", 1),
  Q(14, "Wahr oder falsch? Der Dritte Stand (Bauern und Bürger) musste hohe Pachtgebühren an die Grundherren zahlen.", "Wahr.", 1),
  Q(15, "Wahr oder falsch? Der Adel musste hohe Steuern an den König zahlen.", "Falsch: Der Adel war steuerfrei (Vorrecht), Steuern zahlte der Dritte Stand. 1 P Kreuz, 1 P Begründung.", 2),
  Q(16, "Wahr oder falsch? Ranghohe Posten in der Armee erhielten ausschließlich Adlige.", "Wahr.", 1),
  Q(17, "Wer durfte politisch mitbestimmen, wer war ausgeschlossen?", "Der Adel bestimmte das politische Geschehen mit (der Klerus musste nicht genannt werden); der Dritte Stand (Bauern und Bürger) war von der Mitbestimmung ausgeschlossen. 1 P je Teil.", 2),
];
const iB = rows.findIndex((r, i) => i > 0 && r.options && false) ;
const splitAt = rows.length - 10; // Abschnitt B beginnt bei Zeile (Header + Abschnitt A + 8 Fragen)
const mkTable = (rs) => new Table({ width: { size: TOT, type: WidthType.DXA }, columnWidths: W, rows: rs });
const tbA = mkTable(rows.slice(0, 10)); // Kopf, Abschnitt A, Fragen 1 bis 8
const tbB = mkTable([rows[0], ...rows.slice(10)]); // Kopf, Abschnitt B, Fragen 9 bis 17
const band = new Table({ width: { size: TOT, type: WidthType.DXA }, columnWidths: [TOT], rows: [new TableRow({ height: { value: 90, rule: "exact" }, children: [cell(p(t("", { size: 2 })), TOT, { fill: GOLD, b: { top: nb, bottom: nb, left: nb, right: nb } })] })] });
const footer = new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Mündliche Nachprüfung Absolutismus und Stände · Seite ", PageNumber.CURRENT] })] })] });
const d = [band,
  p([t("GESCHICHTE · KLASSE 8   ", { size: 17, bold: true, color: MUTED }), t("Name: ______________________________   Klasse: ________   Datum: ____________", { size: 19 })], { before: 60, after: 20 }),
  p([t("Mündliche Nachprüfung: Absolutismus und Stände", { font: "Cambria", size: 34, bold: true, color: NAVY }), t("   Fragekatalog für die Lehrkraft", { size: 20, color: MUTED })], { after: 40 }),
  p(t("Vorgehen: Frage stellen, ohne zu helfen. Findet die Person die Antwort allein, kreuze „richtig“ an. Hilft ein gezielter Hinweis (zum Beispiel das Stichwort „Säule“ oder „Steuern“), kreuze „mit Hilfe“ an (halbe Punktzahl, abgerundet). Sonst „nicht gefunden“. Die Antworten stehen in der grünen Spalte. Grundlage: Test und Lernübersicht zu Absolutismus und Stände.", { size: 18, italics: true, color: MUTED }), { after: 80 }),
  tbA,
  new Paragraph({ children: [new PageBreak()], spacing: { after: 0 } }),
  tbB,
  p([t("Gesamt: ______ / 30  (+ 1 Zusatzpunkt)", { bold: true, size: 22 }), t("      Note: ______", { bold: true, size: 22 })], { before: 80, after: 20 }),
  new Paragraph({ children: [new TextRun({ text: "Punkte und Notenschlüssel (30 Punkte, Prozentschlüssel wie im Test; der Zusatzpunkt wird addiert)", font: "Cambria", size: 22, bold: true, color: NAVY })], spacing: { before: 140, after: 60 } }),
  new Table({ width: { size: 11200, type: WidthType.DXA }, columnWidths: [1600, 1600, 1600, 1600, 1600, 1600, 1600], rows: [["Note", "1", "2", "3", "4", "5", "6"], ["Punkte", "30 – 28", "27 – 25", "24 – 21", "20 – 15", "14 – 9", "8 – 0"], ["Prozent", "ab 92 %", "ab 81 %", "ab 67 %", "ab 50 %", "ab 30 %", "unter 30 %"]].map((r, i) => new TableRow({ cantSplit: true, children: r.map((c, j) => cell(p(t(c, { bold: i === 0 || j === 0, size: 18, color: i === 0 ? "FFFFFF" : "000000" }), { align: AlignmentType.CENTER }), 1600, { fill: i === 0 ? NAVY : (j === 0 ? L1 : "FFFFFF"), b: bx(i === 0 ? NAVY : "B8C2DB", 6) })) })) }),
  p(t("Hinweis: Der Schlüssel ist ein Vorschlag (üblicher Prozentschlüssel) und kann an die schulinterne Vorgabe angepasst werden.", { size: 17, italics: true, color: MUTED }), { before: 40 }),
  p(t("Bemerkung: ____________________________________________________________________________________________________________", { size: 19 }), { before: 40 })];
(async () => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 19 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 500, bottom: 500, left: 600, right: 600 } } }, footers: { default: footer }, children: d }] });
  fs.writeFileSync("../Fragekatalog_Nachpruefung_Absolutismus_Staende.docx", await Packer.toBuffer(doc)); console.log("ok");
})();
