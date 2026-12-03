const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, TabStopType, LeaderType, Footer, PageNumber, PageBreak } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", L1 = "F4F7FD", L2 = "EAF0FA", GREEN = "1B5E3A", RED = "D9534F";
const W = 10500;
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 50 }, keepNext: o.keepNext, indent: o.indent, tabStops: o.tabs });
const sd = (c, s = 6) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const nb = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const NB = { top: nb, bottom: nb, left: nb, right: nb };
const bx = (c, s) => ({ top: sd(c, s), bottom: sd(c, s), left: sd(c, s), right: sd(c, s) });
const cell = (ch, w, o = {}) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.b || bx("B8C2DB", 6), margins: { top: 40, bottom: 40, left: 100, right: 100 }, verticalAlign: o.v || VerticalAlign.TOP });
const table = (ws, rows) => new Table({ width: { size: ws.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: ws, rows: rows.map((r) => new TableRow({ children: r, cantSplit: true })) });
const lineT = [{ type: TabStopType.RIGHT, position: W - 100, leader: LeaderType.UNDERSCORE }];
const wl = (n = 1) => Array.from({ length: n }, () => p(t("\t"), { tabs: lineT, after: 10, before: 130 }));
const tricolore = () => table([3500, 3500, 3500], [[cell(p(t("", { size: 2 })), 3500, { fill: "1F4E9C", b: NB }), cell(p(t("", { size: 2 })), 3500, { fill: "B9C6E8", b: NB }), cell(p(t("", { size: 2 })), 3500, { fill: "D9534F", b: NB })]]);
const head = (nr, titel, pt) => p([t(nr + "  ", { font: "Cambria", bold: true, size: 26, color: NAVY }), t(titel, { bold: true, size: 23, color: NAVY }), t("   (" + pt + ")", { size: 19, color: MUTED })], { before: 100, after: 40, keepNext: true });
const sub = (label, text) => p([t(label + " ", { bold: true }), t(text)], { after: 20, keepNext: true });

// ---------- Inhalte je Gruppe ----------
const G = {
  A: {
    ereignisse: [["a", "Der Sturm auf die Bastille"], ["b", "Der Verzicht auf die Vorrechte"], ["c", "Die Eröffnung der Generalstände"], ["d", "Der Ballhausschwur"], ["e", "Die Erklärung der Menschen- und Bürgerrechte"]],
    daten: "26. August 1789  ·  14. Juli 1789  ·  5. Mai 1789  ·  4. August 1789  ·  20. Juni 1789",
    lösungDaten: ["14. Juli 1789", "4. August 1789", "5. Mai 1789", "20. Juni 1789", "26. August 1789"],
    aussagen: [["Der Krieg in Amerika machte die Finanzen Frankreichs schlechter.", "wahr", ""], ["Im Jahr 1787 stimmten Adel und Klerus zu, auch Steuern zu zahlen.", "falsch", "Der Plan scheiterte: Adel und Klerus wollten keine Steuern zahlen."], ["Die Generalstände wurden 1789 zum ersten Mal einberufen.", "falsch", "Sie hatten seit 1614 nicht mehr getagt."], ["Bei der Abstimmung nach Ständen konnte der Dritte Stand (Bauern und Bürger) überstimmt werden.", "wahr", ""]],
    ereignisTitel: "Der Sturm auf die Bastille (14. Juli 1789)",
    a3: ["a) Beschreibe, was am 14. Juli 1789 in Paris geschah, und nenne einen Grund.", "b) Bilanz: Was bewirkte der Sturm auf die Bastille? Was kostete er?", "c) Beurteile: War der Sturm ein wirksamer und zugleich gerechtfertigter Schritt? Nenne einen Maßstab und begründe."],
    l3: ["Die Menschen in Paris stürmen die Bastille (Festung und Gefängnis des Königs). Grund: Hunger, Brot teuer, Angst vor den Soldaten um Paris.", "Bewirkte: Der König zieht Soldaten ab, zeigt, dass er nicht mehr alles kontrolliert; Aufstände im Land. Kostete: Tote, Gewalt.", "Offen, mit Maßstab (wirksam, gerecht, verantwortbar): zum Beispiel wirksam, weil der König nachgeben musste, aber nicht gerechtfertigt, weil es Opfer gab: wirksam heißt nicht gerechtfertigt."],
    artikel: ["Artikel 3 (gekürzt):", "Der Ursprung jeder Herrschaft liegt bei der Nation, also beim Volk."], artikelNr: 3, begriff: "Volkssouveränität", vorher: "Der König bestimmte allein.",
    wortliste: "Nationalversammlung  ·  Generalstände  ·  Verfassung  ·  begrenzt  ·  vergrößert  ·  konstitutionelle  ·  absolute  ·  Republik",
  },
  B: {
    ereignisse: [["a", "Der Ballhausschwur"], ["b", "Die Erklärung der Menschen- und Bürgerrechte"], ["c", "Der Sturm auf die Bastille"], ["d", "Die Eröffnung der Generalstände"], ["e", "Der Verzicht auf die Vorrechte"]],
    daten: "4. August 1789  ·  5. Mai 1789  ·  26. August 1789  ·  20. Juni 1789  ·  14. Juli 1789",
    lösungDaten: ["20. Juni 1789", "26. August 1789", "14. Juli 1789", "5. Mai 1789", "4. August 1789"],
    aussagen: [["Eine schlechte Ernte machte 1788 das Brot teurer.", "wahr", ""], ["Der König kündigte die Generalstände an, weil der Staat zu viel Geld hatte.", "falsch", "Der Staat hatte hohe Schulden, der Staatsbankrott drohte."], ["Der Dritte Stand (Bauern und Bürger) erklärte sich am 17. Juni zur Nationalversammlung.", "wahr", ""], ["Bei der Abstimmung nach Köpfen hatte der Dritte Stand (580 Abgeordnete) weniger Stimmen als Klerus (290) und Adel (270) zusammen.", "falsch", "580 sind mehr als 290 plus 270 (560): Nach Köpfen hätte der Dritte Stand die Mehrheit."]],
    ereignisTitel: "Der Ballhausschwur (20. Juni 1789)",
    a3: ["a) Beschreibe, was am 20. Juni 1789 in Versailles geschah, und nenne einen Grund.", "b) Bilanz: Was bewirkte der Ballhausschwur? Worin unterschied er sich vom Sturm auf die Bastille?", "c) Beurteile: War der Ballhausschwur ein wirksamer und zugleich gerechtfertigter Schritt? Nenne einen Maßstab und begründe."],
    l3: ["Der König lässt den Sitzungssaal sperren, die Abgeordneten schwören im Ballhaus, nicht auseinanderzugehen, bis es eine Verfassung gibt. Grund: Der Dritte Stand hatte sich zur Nationalversammlung erklärt, der König erkennt sie nicht an.", "Bewirkte: Die Versammlung bleibt zusammen, die Nationalversammlung wird zum Gegenspieler des Königs. Unterschied: gewaltlos, kein Blutvergießen.", "Offen, mit Maßstab (wirksam, gerecht, verantwortbar): zum Beispiel wirksam, weil die Versammlung zusammenblieb, und gerechtfertigt, weil ohne Gewalt und für Mitsprache."],
    artikel: ["Artikel 11 (gekürzt):", "Jeder darf frei sagen, schreiben und drucken, was er denkt."], artikelNr: 11, begriff: "Meinungsfreiheit", vorher: "Der König kontrollierte, was gedruckt wurde (Zensur).",
    wortliste: "begrenzt  ·  Republik  ·  absolute  ·  Verfassung  ·  Generalstände  ·  vergrößert  ·  Nationalversammlung  ·  konstitutionelle",
  },
};
// ---------- Test ----------
function testDoc(g) {
  const D = G[g]; const d = [];
  d.push(tricolore());
  d.push(p([t("GESCHICHTE · KLASSE 8   ", { size: 16, bold: true, color: MUTED }), t("Name: ______________________________   Datum: ____________   Punkte: ___ / 25 (+1)", { size: 19 })], { before: 40, after: 10 }));
  d.push(p([t("Test: Die Französische Revolution bis 1791", { font: "Cambria", size: 32, bold: true, color: NAVY }), t("   Gruppe " + g, { size: 26, bold: true, color: RED })], { after: 20 }));
  d.push(p(t("Arbeitszeit: 30 Minuten. Schreibe in ganzen Sätzen und verwende Fachbegriffe. Daten sind vorgegeben.", { size: 19, italics: true, color: MUTED }), { after: 50 }));
  // Aufgabe 1
  d.push(head("1", "Die Ereignisse und ihre Daten", "5 Punkte"));
  d.push(table([6200, 4300], [[cell([p(t("Schreibe zu jedem Ereignis das passende Datum.", { size: 19, italics: true }), { after: 30 }), ...D.ereignisse.map(([l, e]) => p([t(l + ")  " + e + "\t", { size: 20 })], { tabs: [{ type: TabStopType.RIGHT, position: 6000, leader: LeaderType.UNDERSCORE }], after: 30, before: 50 }))], 6200, { b: NB }), cell([p(t("Daten (durcheinander):", { bold: true, size: 19, color: NAVY }), { after: 30 }), p(t(D.daten, { size: 20 }), { after: 0 })], 4300, { fill: L1, b: bx("B8C2DB", 6), v: VerticalAlign.CENTER })]]));
  // Aufgabe 2
  d.push(head("2", "Vorgeschichte: Wahr oder falsch?", "6 Punkte"));
  d.push(p(t("Kreuze an. Bei „falsch“ musst du die Aussage begründen oder verbessern.", { size: 19, italics: true, color: MUTED }), { after: 30 }));
  d.push(table([4400, 800, 800, 4500], [[cell(p(t("Aussage", { bold: true, size: 19 })), 4400, { fill: L2 }), cell(p(t("wahr", { bold: true, size: 19 }), { align: AlignmentType.CENTER }), 800, { fill: L2 }), cell(p(t("falsch", { bold: true, size: 19 }), { align: AlignmentType.CENTER }), 800, { fill: L2 }), cell(p(t("Begründung (nur bei falsch)", { bold: true, size: 19 })), 4500, { fill: L2 })], ...D.aussagen.map(([a]) => [cell(p(t(a, { size: 19 })), 4400), cell(p(t("☐", { size: 24 }), { align: AlignmentType.CENTER }), 800, { v: VerticalAlign.CENTER }), cell(p(t("☐", { size: 24 }), { align: AlignmentType.CENTER }), 800, { v: VerticalAlign.CENTER }), cell(p(t("")), 4500)])]));
  // Aufgabe 3
  d.push(head("3", D.ereignisTitel, "6 Punkte"));
  D.a3.forEach((q, i) => { d.push(p(t(q, { size: 20 }), { after: 10, keepNext: true })); d.push(...wl(i === 2 ? 3 : 2)); });
  // Aufgabe 4
  d.push(head("4", "Verzicht auf die Vorrechte und Menschenrechte", "4 Punkte"));
  d.push(p([t(D.artikel[0] + " ", { bold: true, size: 19, color: NAVY }), t("„" + D.artikel[1] + "“", { italics: true, size: 20 })], { after: 20 }));
  d.push(p(t("a) Gib den Artikel in eigenen Worten wieder.", { size: 20 }), { after: 5, keepNext: true })); d.push(...wl(1));
  d.push(p([t("b) Welcher heutige Begriff passt? Kreuze an:  ", { size: 20 }), t("☐ Gleichheit   ☐ Meinungsfreiheit   ☐ Eigentumsrecht   ☐ Volkssouveränität", { size: 20 })], { after: 10, before: 40 }));
  d.push(p(t("c) Was war vorher anders?", { size: 20 }), { after: 5, keepNext: true })); d.push(...wl(1));
  d.push(p(t("d) Warum gaben Klerus und Adel am 4. August 1789 nach?", { size: 20 }), { after: 5, before: 40, keepNext: true })); d.push(...wl(2));
  // Aufgabe 5
  d.push(new Paragraph({ children: [new PageBreak()], spacing: { after: 0 } }));
  d.push(head("5", "Die Verfassung von 1791", "4 Punkte"));
  d.push(p(t("Ergänze die Lücken mit Wörtern aus dem Kasten (nicht alle werden gebraucht).", { size: 19, italics: true, color: MUTED }), { after: 20 }));
  d.push(table([W], [[cell(p(t(D.wortliste, { size: 20 })), W, { fill: L1 })]]));
  d.push(p(t("Im September 1791 beschließt die ______________________________ die erste ______________________ Frankreichs. Der König bleibt, aber seine Macht wird ______________________. Frankreich ist jetzt eine ______________________ Monarchie.", { size: 21 }), { before: 80, after: 40 }));
  d.push(p([t("Zusatzaufgabe (1 Zusatzpunkt): ", { bold: true, size: 20 }), t("Nenne eine Enttäuschung an der Verfassung von 1791 aus Sicht der Bauern.", { size: 20 })], { before: 60, after: 10 }));
  d.push(...wl(3));
  return d;
}
const footer = (g) => new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Test Französische Revolution · Gruppe " + g + " · Seite ", PageNumber.CURRENT] })] })] });
async function save(name, children, g) {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 500, bottom: 500, left: 700, right: 700 } } }, footers: { default: footer(g || "") }, children }] });
  fs.writeFileSync("../" + name, await Packer.toBuffer(doc)); console.log(name);
}
// ---------- Erwartungshorizont ----------
function erwartung() {
  const d = [tricolore(), p(t("ERWARTUNGSHORIZONT · FÜR DIE LEHRKRAFT", { size: 17, bold: true, color: MUTED }), { before: 40, after: 10 }), p(t("Test: Die Französische Revolution bis 1791 (Gruppe A und B)", { font: "Cambria", size: 30, bold: true, color: NAVY }), { after: 40 }), p(t("25 Punkte plus 1 Zusatzpunkt, 30 Minuten. Formulierungen dürfen abweichen, entscheidend ist der Inhalt. Folgefehler werden nicht doppelt bestraft. Gruppe A prüft den Sturm auf die Bastille und Artikel 3, Gruppe B den Ballhausschwur und Artikel 11 (gleiche Schwierigkeit, gleiche Punkte). Die Gruppen sitzen abwechselnd.", { size: 20 }), { after: 80 })];
  ["A", "B"].forEach((g) => {
    const D = G[g];
    d.push(p(t("Gruppe " + g, { font: "Cambria", size: 26, bold: true, color: RED }), { before: 100, after: 40, keepNext: true }));
    d.push(table([2400, 8100], [
      [cell(p(t("1 Daten (5 P)", { bold: true, size: 19 })), 2400, { fill: L2 }), cell(p(t(D.ereignisse.map(([l], i) => l + ") " + D.lösungDaten[i]).join("   ·   ") + ". 1 P je Datum.", { size: 19, color: GREEN })), 8100)],
      [cell(p(t("2 Wahr oder falsch (6 P)", { bold: true, size: 19 })), 2400, { fill: L2 }), cell(D.aussagen.map(([a, l, b], i) => p(t(String.fromCharCode(97 + i) + ") " + l + (b ? ": " + b : "") + (l === "wahr" ? " (1 P)" : " (1 P Kreuz, 1 P Begründung)"), { size: 19, color: GREEN }), { after: 10 })), 8100)],
      [cell(p(t("3 " + D.ereignisTitel + " (6 P)", { bold: true, size: 19 })), 2400, { fill: L2 }), cell(D.l3.map((l, i) => p(t(String.fromCharCode(97 + i) + ") " + l + " (2 P: 1 P Inhalt, 1 P Begründung oder Beleg)", { size: 19, color: GREEN }), { after: 10 })), 8100)],
      [cell(p(t("4 Menschenrechte (4 P)", { bold: true, size: 19 })), 2400, { fill: L2 }), cell([p(t("a) Artikel " + D.artikelNr + " in eigenen Worten (1 P). b) " + D.begriff + " (1 P). c) Vorher: " + D.vorher + " (1 P). d) Klerus und Adel gaben nach, weil sie Angst vor weiteren Aufständen hatten, nicht freiwillig (1 P).", { size: 19, color: GREEN }))], 8100)],
      [cell(p(t("5 Verfassung (4 P)", { bold: true, size: 19 })), 2400, { fill: L2 }), cell(p(t("Nationalversammlung · Verfassung · begrenzt · konstitutionelle (je 1 P).", { size: 19, color: GREEN })), 8100)],
      [cell(p(t("Zusatz (+1 P)", { bold: true, size: 19 })), 2400, { fill: L2 }), cell(p(t("Zum Beispiel: Nur etwa 4,3 von 26 Millionen dürfen wählen (Aktivbürger); Frauen und arme Männer ausgeschlossen; Bauern ohne Steuern sind Passivbürger; der König bleibt.", { size: 19, color: GREEN })), 8100)],
    ]));
  });
  d.push(new Paragraph({ children: [new PageBreak()], spacing: { after: 0 } }));
  d.push(p(t("Notenschlüssel (25 Punkte, Prozentschlüssel; der Zusatzpunkt wird addiert)", { font: "Cambria", size: 24, bold: true, color: NAVY }), { before: 140, after: 40, keepNext: true }));
  d.push(table([1500, 1500, 1500, 1500, 1500, 1500, 1500], [["Note", "1", "2", "3", "4", "5", "6"], ["Punkte", "25 – 23", "22 – 21", "20 – 17", "16 – 13", "12 – 8", "7 – 0"], ["Prozent", "ab 92 %", "ab 81 %", "ab 67 %", "ab 50 %", "ab 30 %", "unter 30 %"]].map((r, i) => r.map((c, j) => cell(p(t(c, { bold: i === 0 || j === 0, size: 19, color: i === 0 ? "FFFFFF" : "000000" }), { align: AlignmentType.CENTER }), 1500, { fill: i === 0 ? NAVY : j === 0 ? L1 : "FFFFFF" })))));
  d.push(p(t("Hinweis: Der Schlüssel ist ein Vorschlag und kann an die schulinterne Vorgabe angepasst werden. Vereinfachungen: Daten sind vorgegeben, keine Zahlen abgefragt. Für die 8D gilt derselbe Test (Termin 9.12.).", { size: 18, italics: true, color: MUTED }), { before: 60 }));
  return d;
}
(async () => {
  await save("Test_Franzoesische_Revolution_Gruppe_A.docx", testDoc("A"), "A");
  await save("Test_Franzoesische_Revolution_Gruppe_B.docx", testDoc("B"), "B");
  await save("Erwartungshorizont_Test_Franzoesische_Revolution.docx", erwartung(), "");
})();
