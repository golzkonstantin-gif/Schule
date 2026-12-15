const fs = require("fs");
const { UnderlineType, Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, ImageRun, TabStopType, LeaderType, Footer, PageBreak } = require("docx");
const D = require("./daten.js");
const KL = process.argv[2] || "8C";
const NAVY = "1E2761", MUTED = "5B6B8C", ACC = "8C1D18", ACCL = "F7ECF0", L1 = "F4F7FD", GREEN = "1B5E3A", W = 10700;
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 40, line: o.line }, keepNext: o.keepNext, tabStops: o.tabs, indent: o.indent });
const sd = (c, s = 8) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const nb = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const bx = (c, s) => ({ top: sd(c, s), bottom: sd(c, s), left: sd(c, s), right: sd(c, s) });
const NB = { top: nb, bottom: nb, left: nb, right: nb };
const cell = (ch, w, o = {}) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.b || bx("C5CEE6", 6), margins: { top: o.m ?? 60, bottom: o.m ?? 60, left: 140, right: 140 }, verticalAlign: o.va });
const table = (ws, rows) => new Table({ width: { size: ws.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: ws, rows: rows.map((r) => new TableRow({ children: r, cantSplit: true })) });
const ICON = () => new ImageRun({ type: "png", data: fs.readFileSync("../material/icon_krone.png"), transformation: { width: 46, height: 46 } });
const footer = (x) => new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Geschichte " + KL + " · Stunde 7 · " + x] })] })] });
const kopf = (titel, sub, nameZeile = true, extra = "") => [
  table([W], [[cell(p(t("", { size: 2 })), W, { fill: ACC, b: NB })]]),
  table([900, W - 900], [[cell(p(ICON()), 900, { b: NB }), cell([p(t(titel, { font: "Cambria", size: 34, bold: true, color: ACC }), { after: 10 }), p(t(sub, { size: 19, color: MUTED }), { after: 0 })], W - 900, { b: NB, va: "center" })]]),
  ...(nameZeile ? [p([t("Name: ______________________________", { size: 19, color: MUTED }), t(extra, { size: 19, color: MUTED })], { before: 40, after: 70 })] : []),
];
const save = async (name, children, ft, margin) => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: margin || { top: 500, bottom: 450, left: 600, right: 600 } } }, footers: { default: footer(ft) }, children }] });
  fs.writeFileSync("../" + name, await Packer.toBuffer(doc)); console.log("ok", name);
};
const GAP = "________________";
const runsFor = (txt, loes) => txt.split(/(\{[^}]+\}|<h>.*?<\/h>|<e>.*?<\/e>)/).filter(Boolean).map((x) => {
  if (/^\{/.test(x)) return loes ? t(x.slice(1, -1), { size: 24, bold: true, color: GREEN }) : t(GAP, { size: 24, color: MUTED });
  if (/^<h>/.test(x)) return new TextRun({ text: x.slice(3, -4), font: "Calibri", size: 24, underline: loes ? { type: UnderlineType.SINGLE, color: GREEN } : undefined, color: loes ? GREEN : "000000" });
  if (/^<e>/.test(x)) return new TextRun({ text: x.slice(3, -4), font: "Calibri", size: 24, underline: loes ? { type: UnderlineType.WAVE, color: ACC } : undefined, color: loes ? ACC : "000000" });
  return t(x, { size: 24 });
});
const sym = { "H": "2E9E6B", "E": ACC, "H/E": "B7791F" };

(async () => {
  // ---------- Zeitstrahl (leer / Lösung) ----------
  for (const loes of [false, true]) {
    const z = [...kopf("Von der Verfassung bis zum Sturz Robespierres", loes ? "Zeitstrahl · Lösung (Lehrkraft)" : "Zeitstrahl · Hör zu und trage die fehlenden Wörter ein. Die Wörter stehen unten und auf der Folie.")];
    z.push(p(t(loes ? "Lösung (Lehrkraft): Die Lückenwörter stehen fett und grün." : "Höre zu und trage in jede Lücke das passende Wort ein. Jedes Wort aus dem Kasten wird gebraucht.", { size: 19, color: MUTED }), { after: 70 }));
    if (!loes) {
      const alle = [...D.woerter].sort((a, b) => a.localeCompare(b, "de"));
      while (alle.length % 5) alle.push("");
      const cw = W / 5, rows = [];
      for (let i = 0; i < alle.length; i += 5) rows.push(alle.slice(i, i + 5).map((w) => cell(p(t(w, { size: 24, bold: true, color: NAVY }), { align: AlignmentType.CENTER, after: 0 }), cw, { fill: L1, b: { top: nb, bottom: nb, left: nb, right: nb }, m: 50 })));
      z.push(p(t("Wörter zur Auswahl (jedes Wort passt genau einmal, „Abgeordneten“ brauchst du zweimal)", { bold: true, size: 20, color: ACC }), { after: 30, keepNext: true }));
      z.push(table(Array(5).fill(cw), rows));
      z.push(p(t("", { size: 8 }), { after: 60 }));
    }
    D.gruppen.forEach(([i0, i1], k) => {
      const [n, tit] = D.vorlese[k];
      z.push(table([W], [[cell(p([t("Abschnitt " + n + "  ", { font: "Cambria", bold: true, size: 23, color: "FFFFFF" }), t(tit, { bold: true, size: 21, color: "FFFFFF" })], { after: 0 }), W, { fill: NAVY, b: NB, m: 55 })]]));
      const body = D.zs.slice(i0, i1).map(([dat, satz], j, arr) => p([t(dat + "  ", { bold: true, size: 24, color: ACC }), ...runsFor(satz, loes)], { align: AlignmentType.BOTH, line: 330, after: j < arr.length - 1 ? 60 : 0 }));
      z.push(table([W], [[cell(body, W, { fill: L1, b: { top: nb, bottom: nb, right: nb, left: sd(ACC, 24) }, m: 100 })]]));
      z.push(p(t("", { size: 6 }), { after: 40 }));
    });
    await save((loes ? "Loesung_Zeitstrahl_Stunde7_" : "Zeitstrahl_Stunde7_") + KL + ".docx", z, "Zeitstrahl");
  }

  // ---------- Brief-Blatt ----------
  const b = [...kopf("Dein Brief aus Paris, August 1794", "Schreibe einen Brief aus der Sicht eines Pariser Handwerkers an einen Verwandten auf dem Land. Mindestens 12 Sätze in fünf Absätzen.", true, "")];
  const L = [{ type: TabStopType.RIGHT, position: W - 300, leader: LeaderType.UNDERSCORE }];
  const aufg = [["1", "Nenne den Anlass deines Briefes.", "2 Sätze"], ["2", "Berichte, wie die Revolution seit 1791 verlief.", "4 Sätze"], ["3", "Erkläre, welche Hoffnungen von 1789 sich erfüllt haben und welche nicht.", "3 Sätze"], ["4", "Beurteile den Terror: War er mit den Menschenrechten vereinbar? Begründe mit einem Beispiel.*", "2 Sätze"], ["5", "Schließe mit einer Hoffnung und einem Gruß.", "1 Satz"]];
  b.push(table([W], [[cell(aufg.map(([n, x, z]) => p([t(n + "   ", { bold: true, size: 23, color: ACC }), t(x, { size: 21, bold: true, color: NAVY }), t("  (" + z + ")", { size: 19, color: MUTED })], { after: 50 })), W, { fill: L1, b: { top: nb, bottom: nb, right: nb, left: sd(ACC, 24) }, m: 100 })]]));
  b.push(p(t("", { size: 8 }), { after: 40 }));
  for (let i = 0; i < 17; i++) b.push(p(t("\t"), { tabs: L, before: 190, after: 0 }));
  await save("Brief_Blatt_Stunde7_" + KL + ".docx", b, "Brief");

  // ---------- Vorlesetext ----------
  const v = [...kopf("Vorlesetext: Von der Verfassung bis zum Sturz Robespierres", "Für die Lehrkraft · fünf Abschnitte, nach jedem Abschnitt Pause zum Eintragen (etwa 40 Sekunden)", false)];
  D.vorlese.forEach(([n, tit, body]) => {
    v.push(p([t("Abschnitt " + n + "  ", { font: "Cambria", bold: true, size: 26, color: ACC }), t(tit, { bold: true, size: 23, color: NAVY })], { before: 120, after: 30, keepNext: true }));
    v.push(table([W], [[cell(p(t(body, { size: 24 }), { align: AlignmentType.BOTH, line: 320, after: 0 }), W, { fill: L1, b: { top: nb, bottom: nb, right: nb, left: sd(ACC, 24) }, m: 100 })]]));
    const zeilen = D.zs.filter((z) => body.length && (D.gruppen[Number(n) - 1][0] <= D.zs.indexOf(z) && D.zs.indexOf(z) < D.gruppen[Number(n) - 1][1]));
    v.push(p(t("Eintragen (Wörter): " + zeilen.flatMap((z) => [...z[1].matchAll(/\{([^}]+)\}/g)].map((m) => m[1])).join(" · "), { size: 19, italics: true, color: MUTED }), { before: 30, after: 20 }));
  });
  await save("Vorlesetext_Stunde7_" + KL + ".docx", v, "Vorlesetext");

  // ---------- Erwartungshorizont Brief ----------
  const e = [...kopf("Erwartungshorizont: Brief aus Paris", "Lehrkraft · Beispielbrief und Raster (20 Punkte, freiwillige Abgabe, Punkte nur auf Wunsch)", false)];
  e.push(p(t("Beispielbrief (eine mögliche Lösung)", { bold: true, size: 24, color: NAVY, font: "Cambria" }), { before: 60, after: 40 }));
  D.brief.forEach((x) => e.push(Array.isArray(x) ? p(t(x[0], { size: 21 }), { after: 70, align: AlignmentType.BOTH }) : p(t(x, { size: 21, italics: true }), { after: 40 })));
  e.push(p(t("Raster", { bold: true, size: 24, color: NAVY, font: "Cambria" }), { before: 100, after: 40 }));
  const hdr = (x, w) => cell(p(t(x, { bold: true, size: 19, color: "FFFFFF" }), { after: 0 }), w, { fill: NAVY });
  const c = (x, w, o) => cell(p(t(x, { size: 19 }), { after: 0 }), w, o);
  e.push(table([2300, 700, 7700], [[hdr("Kriterium", 2300), hdr("P", 700), hdr("Woran erkennbar (Erwartung)", 7700)],
    [c("Formalia", 2300, { fill: L1 }), c("4", 700), c("Ort und Datum (1), Anrede (1), Schlussformel mit Gruß und erfundenem Namen (1), Absätze (1).", 7700)],
    [c("Verlauf", 2300, { fill: L1 }), c("6", 700), c("Vier Ereignisse in richtiger Reihenfolge (je 1 P, nach Zeitstrahl: Verfassung, Krieg, Tuilerien, Republik, Hinrichtung des Königs, Terror, Danton, Sturz Robespierres), mindestens zwei Zeitwörter wie zuerst, danach, später, schließlich (1 P), mindestens zwei Zeitangaben, z. B. Jahr oder Monat (1 P).", 7700)],
    [c("Hoffnungen und Enttäuschungen", 2300, { fill: L1 }), c("6", 700), c("Zwei Hoffnungen von 1789 genannt (2 P: Brot, gleiche Rechte, Mitsprache, Sicherheit). Eine erfüllte Hoffnung mit passendem Ereignis (2 P), zum Beispiel Mitsprache, denn der König ist weg und die Republik gilt. Eine enttäuschte Hoffnung mit passendem Ereignis (2 P), zum Beispiel Brot, denn es blieb knapp; Sicherheit, denn Krieg und Terror.", 7700)],
    [c("Urteil mit Maßstab", 2300, { fill: L1 }), c("4", 700), c("Position (1 P: mit den Menschenrechten vereinbar oder nicht). Maßstab genannt (1 P: Menschenrechte von 1789, z. B. unschuldig bis zum Beweis der Schuld, keine willkürliche Verhaftung, Gleichheit vor dem Gesetz). Beleg (1 P: Ereignis, z. B. Gesetz über die Verdächtigen, Gericht ohne Verteidiger, Danton). Begründung mit „weil“ (1 P). Der Maßstab ist vorgegeben; auch „teils/teils“ ist gut, wenn begründet.", 7700)]]));
  e.push(p(t("Rückmeldung in drei Stufen (keine Selbsteinschätzung)", { bold: true, size: 22, color: NAVY }), { before: 100, after: 30 }));
  [["Stufe 1 (0 bis 8 P)", "Ich kann einen Brief aufbauen und Ereignisse in der richtigen Reihenfolge nennen."], ["Stufe 2 (9 bis 14 P)", "Ich kann zusätzlich Hoffnungen und Enttäuschungen mit Ereignissen belegen."], ["Stufe 3 (15 bis 20 P)", "Ich kann zusätzlich den Terror nach einem Maßstab beurteilen und begründen."]].forEach(([a, x]) => e.push(p([t(a + ": ", { bold: true, size: 21 }), t(x, { size: 21 })], { after: 20 })));
  e.push(p(t("Hinweis zur Prüfung: Der Brief ist eine fiktive Quelle, keine Quelle der Zeit. Vereinfachungen: Der Wohlfahrtsausschuss entsteht 1793; „sechs von zehn Opfern“ nach der Statistik im Lehrbuch (S. 121, Lohnempfänger 31,25 %, Bauern 28,5 %); „etwa 17.000 Hingerichtete“ ist ein gerundeter Forschungswert, bitte mit den Zahlen im Lehrbuch abgleichen.", { size: 18, italics: true, color: MUTED }), { before: 80 }));
  await save("Erwartungshorizont_Brief_Stunde7_" + KL + ".docx", e, "Erwartungshorizont");
})();
