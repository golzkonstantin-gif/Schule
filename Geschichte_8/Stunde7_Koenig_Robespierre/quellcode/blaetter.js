const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, ImageRun, TabStopType, LeaderType, Footer, PageBreak } = require("docx");
const D = require("./daten.js");
const KL = process.argv[2] || "8C";            // 8C oder 8D
const NAVY = "1E2761", MUTED = "5B6B8C", ACC = "8C1D18", ACCL = "F7ECF0", L1 = "F4F7FD", GREEN = "1B5E3A", W = 10700;
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 40, line: o.line }, keepNext: o.keepNext, tabStops: o.tabs, indent: o.indent });
const sd = (c, s = 8) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const nb = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const bx = (c, s) => ({ top: sd(c, s), bottom: sd(c, s), left: sd(c, s), right: sd(c, s) });
const NB = { top: nb, bottom: nb, left: nb, right: nb };
const cell = (ch, w, o = {}) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.b || bx("C5CEE6", 6), margins: { top: 60, bottom: 60, left: 140, right: 140 }, verticalAlign: o.va });
const table = (ws, rows) => new Table({ width: { size: ws.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: ws, rows: rows.map((r) => new TableRow({ children: r, cantSplit: true })) });
const ICON = () => new ImageRun({ type: "png", data: fs.readFileSync("../material/icon_krone.png"), transformation: { width: 46, height: 46 } });
const footer = (x) => new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Geschichte " + KL + " · Stunde 7 · " + x] })] })] });
const kopf = (titel, sub, nameZeile = true, extra = "") => [
  table([W], [[cell(p(t("", { size: 2 })), W, { fill: ACC, b: NB })]]),
  table([900, W - 900], [[cell(p(ICON()), 900, { b: NB }), cell([p(t(titel, { font: "Cambria", size: 34, bold: true, color: ACC }), { after: 10 }), p(t(sub, { size: 19, color: MUTED }), { after: 0 })], W - 900, { b: NB, va: "center" })]]),
  ...(nameZeile ? [p([t("Name: ______________________________", { size: 19, color: MUTED }), t(extra, { size: 19, color: MUTED })], { before: 40, after: 70 })] : []),
];
const save = async (name, children, ft) => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 500, bottom: 450, left: 600, right: 600 } } }, footers: { default: footer(ft) }, children }] });
  fs.writeFileSync("../" + name, await Packer.toBuffer(doc)); console.log("ok", name);
};
const wl = (n) => Array.from({ length: n }, () => p(t("\t"), { tabs: [{ type: TabStopType.RIGHT, position: W - 400, leader: LeaderType.UNDERSCORE }], before: 130, after: 10 }));

// ---------- 1 Zeitstrahl-Blatt ----------
(async () => {
  const z = [...kopf("Vom König zur Republik und zum Terror", "Zeitstrahl · Trage zu jedem Datum ein Stichwort ein (was geschah? Wer? Wo?).")];
  D.zeitstrahl.forEach(([dat, ev]) => {
    z.push(table([2500, 8200], [[cell(p(t(dat, { bold: true, size: 24, color: "FFFFFF" }), { align: AlignmentType.CENTER, after: 0 }), 2500, { fill: NAVY, b: { top: nb, bottom: nb, left: nb, right: sd(ACC, 24) }, va: "center" }), cell([p(t(ev, { size: 17, color: MUTED, italics: true }), { after: 0 }), ...wl(2)], 8200, { b: { top: nb, bottom: nb, left: nb, right: nb } })]]));
    z.push(p(t("", { size: 6 }), { after: 30 }));
  });
  await save("Zeitstrahl_Stunde7_" + KL + ".docx", z, "Zeitstrahl");

  // ---------- 2 Text ----------
  const x = [...kopf("Warum wurde der König hingerichtet? Warum Robespierre?", "Arbeitstext · Lies Abschnitt für Abschnitt und markiere die Gründe. Schreibe die Frage an den Rand: Warum?", false)];
  D.text.forEach(([b, tit, body]) => {
    x.push(p([t(b + "  ", { font: "Cambria", bold: true, size: 28, color: ACC }), t(tit, { bold: true, size: 23, color: NAVY })], { before: 100, after: 30, keepNext: true }));
    x.push(table([W], [[cell(p(t(body, { size: 24 }), { align: AlignmentType.BOTH, line: 300, after: 0 }), W, { fill: L1, b: { top: nb, bottom: nb, right: nb, left: sd(ACC, 24) } })]]));
  });
  await save("Text_Stunde7_" + KL + ".docx", x, "Arbeitstext");

  // ---------- 3 Abgabe (+ Lösung) ----------
  for (const loes of [false, true]) {
    const mark = (on) => (loes && on ? "☒ " : "☐ ");
    const col = (on) => (loes && on ? GREEN : "000000");
    const crit = (nr, frage, optionen, oks, fund) => [p(t(frage, { size: 21, bold: true, color: NAVY }), { before: 40, after: 30 }), ...optionen.map(([o, ab], i) => p([t(mark(oks.includes(i)) + o, { size: 21, bold: loes && oks.includes(i), color: col(oks.includes(i)) }), t(loes && oks.includes(i) ? "   (Abschnitt " + ab + ")" : "   → Abschnitt ____", { size: 19, color: loes && oks.includes(i) ? GREEN : MUTED })], { indent: { left: 200 }, after: 30 }))];
    const block = (nr, titel, pt, kids) => table([W], [[cell([p([t(nr + "  ", { font: "Cambria", bold: true, size: 26, color: ACC }), t(titel, { bold: true, size: 22, color: NAVY }), t("   (" + pt + " Punkte)", { size: 18, color: MUTED })], { after: 40 }), ...kids], W, { b: bx("C5CEE6", 8) })]]);
    const gap = () => p(t("", { size: 2 }), { after: 10 });
    const a = [...kopf("Warum wurden der König und Robespierre hingerichtet?", loes ? "Lösung und Erwartung (Lehrkraft)" : "Freiwillige Abgabe · 30 Punkte · Benutze den Text und deinen Zeitstrahl.", true, "\t\tPunkte: ___ / 30")];
    a.push(block("1", "Gründe für die Hinrichtung des Königs", 6, [
      p(t("Kreuze die 3 Aussagen an, die im Text als Gründe genannt werden. Schreibe dazu, in welchem Abschnitt du es gefunden hast (3 Punkte für richtige Kreuze, 3 Punkte für die Abschnitte).", { size: 19, color: MUTED }), { after: 30 }),
      ...crit(1, "Der König wurde hingerichtet, weil …", [["er heimlich aus Paris geflohen war und die Revolution abgelehnt hatte", "A"], ["er die Steuern erhöht hatte", "–"], ["der Verdacht bestand, er arbeite mit dem Feind zusammen (Briefe im „Eisernen Schrank“)", "C"], ["er den Krieg gegen Österreich gewonnen hatte", "–"], ["der Konvent die Revolution in Gefahr sah, solange er lebte", "C"], ["die Verfassung von 1791 ihn dazu verpflichtete", "–"]], [0, 2, 4])]), gap());
    a.push(block("2", "Gründe für den Sturz und die Hinrichtung Robespierres", 6, [
      p(t("Kreuze die 3 Aussagen an, die im Text als Gründe genannt werden. Schreibe dazu den Abschnitt (3 Punkte für richtige Kreuze, 3 Punkte für die Abschnitte).", { size: 19, color: MUTED }), { after: 30 }),
      ...crit(2, "Robespierre wurde gestürzt, weil …", [["die Abgeordneten fürchteten, auf seiner nächsten Liste zu stehen", "E"], ["er Frankreich einem fremden König unterstellt hatte", "–"], ["die Gefahr von außen nach den Siegen gering war und der Terror nicht mehr nötig schien", "E"], ["er die Republik abgeschafft hatte", "–"], ["er sogar Mitstreiter wie Danton hatte hinrichten lassen", "D"], ["das Volk den König zurückhaben wollte", "–"]], [0, 2, 4])]), gap());
    a.push(block("3", "Zwei Antworten in ganzen Sätzen", 6, [
      p(t("Schreibe zu jeder Frage einen vollständigen Satz mit „weil“ oder „deshalb“ und nenne den Abschnitt des Belegs. Je Antwort: 1 Punkt Grund, 1 Punkt Beleg (Abschnitt), 1 Punkt Verbindung.", { size: 19, color: MUTED }), { after: 30 }),
      p(t("a) Der König wurde hingerichtet, weil …", { size: 21, bold: true }), { after: 10 }), ...(loes ? [p(t("Erwartung (eines von): Er hatte die Revolution abgelehnt und war geflohen; man verdächtigte ihn des Verrats (Briefe, Krieg); solange er lebte, schien die Revolution in Gefahr. Beleg A oder C.", { size: 19, italics: true, color: GREEN }), { after: 30 })] : wl(2)),
      p(t("b) Robespierre wurde hingerichtet, weil …", { size: 21, bold: true }), { before: 40, after: 10 }), ...(loes ? [p(t("Erwartung (eines von): Abgeordnete fürchteten, die Nächsten zu sein; der Terror schien nach den Siegen nicht mehr nötig; er hatte Mitstreiter (Danton) beseitigen lassen. Beleg D oder E.", { size: 19, italics: true, color: GREEN }), { after: 30 })] : wl(2))]), gap());
    a.push(new Paragraph({ children: [new PageBreak()], spacing: { after: 0 } }));
    a.push(...kopf("Warum wurden der König und Robespierre hingerichtet?", loes ? "Lösung und Erwartung (Lehrkraft), Seite 2" : "Seite 2", true));
    a.push(block("4", "Ein berühmter Satz", 4, [
      p(t("„Die Revolution frisst ihre eigenen Kinder.“", { size: 24, italics: true, bold: true, color: ACC }), { after: 40 }),
      p(t("Erkläre den Satz am Beispiel von Robespierre (2 Punkte) und nenne ein zweites Beispiel (der König oder Danton, 2 Punkte).", { size: 19, color: MUTED }), { after: 30 }),
      p(t("Der Satz passt auf Robespierre, weil …", { size: 21, bold: true }), { after: 10 }), ...(loes ? [p(t("Erwartung: Er hatte den Terror eingeführt und viele Gegner und Mitstreiter hinrichten lassen („Die Revolution muss gerettet werden“), am Ende traf es ihn selbst. 1 P Zusammenhang, 1 P Beleg.", { size: 19, italics: true, color: GREEN }), { after: 30 })] : wl(2)),
      p(t("Ein zweites Beispiel ist …, weil …", { size: 21, bold: true }), { before: 40, after: 10 }), ...(loes ? [p(t("Erwartung: der König (Revolution fordert ihn) oder Danton (wollte Terror beenden, wurde selbst hingerichtet), mit Begründung. 2 P.", { size: 19, italics: true, color: GREEN }), { after: 30 })] : wl(2))]), gap());
    a.push(block("5", "Hoffnungen und Enttäuschungen", 4, [
      p(t("Stell dir vor, du bist 1794 ein Bauer oder Handwerker im Dritten Stand (Bauern und Bürger). 1789 hattest du vier Hoffnungen: Brot, gleiche Rechte, Mitsprache, Sicherheit (kein Krieg, keine Angst). Wähle aus diesen vier je eine Hoffnung und prüfe mit einem Ereignis aus dem Text, ob sie sich bis 1794 erfüllt hat. Je Teil: 1 Punkt für die gewählte Hoffnung, 1 Punkt für das Ereignis als Beleg (mit Abschnitt).", { size: 19, color: MUTED }), { after: 30 }),
      p(t("a) Erfüllt hat sich meine Hoffnung auf …, denn (Abschnitt ____) …", { size: 21, bold: true }), { after: 10 }), ...(loes ? [p(t("Erwartung (Hoffnung plus Ereignis, eines von): gleiche Rechte, denn die Vorrechte von Klerus und Adel sind abgeschafft und der König ist abgesetzt (B); Mitsprache, denn fast alle Männer durften den Konvent wählen (B); Sicherheit, denn nach dem Sturz Robespierres endet der Terror (E).", { size: 19, italics: true, color: GREEN }), { after: 30 })] : wl(2)),
      p(t("b) Nicht erfüllt hat sich meine Hoffnung auf …, denn (Abschnitt ____) …", { size: 21, bold: true }), { before: 40, after: 10 }), ...(loes ? [p(t("Erwartung (Hoffnung plus Ereignis, eines von): Brot, denn es blieb knapp und teuer (B, D); Sicherheit, denn Krieg, Aufstände und der Terror trafen vor allem Arbeiter und Bauern (A, D); Mitsprache oder gleiche Rechte, denn das Revolutionsgericht verurteilte fast ohne Verteidigung (D).", { size: 19, italics: true, color: GREEN }), { after: 30 })] : wl(2))]), gap());
    a.push(block("6", "Urteil mit Maßstab", 4, [
      p(t("1789 erklärte die Revolution: Alle Menschen haben gleiche Rechte, zum Beispiel Gleichheit vor dem Gesetz und das Recht auf Leben. Beurteile, ob das Vorgehen gegen den König (Prozess, Todesurteil) zu diesem Maßstab passt. Denke an den Satz der Verteidiger in Abschnitt C. (4 Punkte: Position, Maßstab, Beleg, „weil“.) Ziehe auch ein, was die Menschen sich erhofft hatten.", { size: 19, color: MUTED }), { after: 30 }),
      p(t("Ich finde, das Vorgehen gegen den König passt (nicht) zu den Menschenrechten, weil …", { size: 21, bold: true }), { after: 10 }), ...(loes ? [p(t("Erwartung (offen): Position; Maßstab (Gleichheit vor dem Gesetz, faires Verfahren, Recht auf Leben); Beleg (Verfassung von 1791: König unverletzlich; Briefe; Mehrheitsurteil); Begründung mit „weil“. Auch eine Position, die sagt „teilweise“, ist gut.", { size: 19, italics: true, color: GREEN }), { after: 30 })] : wl(5))]), gap());
    a.push(block("★", "Beurteilung (Lehrkraft)", 30, [p(t("Stufe 1 (0 bis 13 P): Ich kann Gründe im Text finden und zuordnen.   Stufe 2 (14 bis 22 P): Ich kann zusätzlich Ursachen in ganzen Sätzen begründen und erklären, warum Menschen zufrieden oder enttäuscht waren.   Stufe 3 (23 bis 30 P): Ich kann zusätzlich ein Urteil mit Maßstab begründen.", { size: 19 }), { after: 20 }), p(t("Stufe: ☐ 1   ☐ 2   ☐ 3      Rückmeldung: ______________________________________________", { size: 19 }))]));
    await save((loes ? "Loesung_Abgabe_Stunde7_" : "Abgabe_Stunde7_") + KL + ".docx", a, "Freiwillige Abgabe");
  }
})();
