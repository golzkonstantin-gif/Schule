const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, Footer } = require("docx");
const KL = process.argv[2] || "8C";
const DATUM = KL === "8C" ? "Freitag, 11.12." : "Mittwoch, 16.12.";
const NAVY = "1E2761", MUTED = "5B6B8C", ACC = "8C1D18", L1 = "F4F7FD", W = 10700;
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], spacing: { before: o.before ?? 0, after: o.after ?? 50 }, keepNext: o.keepNext, indent: o.indent });
const sd = (c, s = 6) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const bx = (c) => ({ top: sd(c), bottom: sd(c), left: sd(c), right: sd(c) });
const cell = (ch, w, o = {}) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: bx("C5CEE6"), margins: { top: 60, bottom: 60, left: 120, right: 120 } });
const table = (ws, rows) => new Table({ width: { size: ws.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: ws, rows: rows.map((r) => new TableRow({ children: r })) });
const h = (x) => p(t(x, { font: "Cambria", bold: true, size: 26, color: NAVY }), { before: 140, after: 50, keepNext: true });
const say = (x) => p([t("Ansage: ", { bold: true, color: ACC }), t("„" + x + "“", { italics: true })], { after: 30 });
const li = (x, b) => p([t((b ? b + " " : "• ")), t(x)], { indent: { left: 200 }, after: 25 });
const warum = (x) => p([t("Warum: ", { bold: true, color: MUTED, size: 19 }), t(x, { size: 19, color: MUTED, italics: true })], { after: 30 });
const dient = (x) => p([t("Dient: ", { bold: true, color: MUTED, size: 19 }), t(x, { size: 19, color: MUTED })], { after: 30 });
const d = [];
d.push(p(t("Tafelskript · Geschichte " + KL + " · Stunde 7 · " + DATUM, { size: 17, bold: true, color: MUTED }), { after: 10 }));
d.push(p(t("Von der Verfassung bis zum Sturz Robespierres", { font: "Cambria", size: 36, bold: true, color: ACC }), { after: 60 }));
d.push(table([2200, 8500], [
  [cell(p(t("Ziel", { bold: true }), { after: 0 }), 2200, { fill: L1 }), cell(p(t("Ich kann den Weg von der Verfassung 1791 bis zum Sturz Robespierres wiedergeben und in einem Brief aus Sicht eines Handwerkers Hoffnungen und Enttäuschungen belegen. (Ziele 1 bis 4, Ziel 4 mit Stern)", { size: 20 }), { after: 0 }), 8500)],
  [cell(p(t("Woran erkenne ich es?", { bold: true }), { after: 0 }), 2200, { fill: L1 }), cell(p(t("Der Zeitstrahl ist ausgefüllt, Stichproben bei drei bis vier Personen. Der Brief nach Raster (20 Punkte, freiwillig). Mündliche Antwort auf den Satz der Revolution.", { size: 20 }), { after: 0 }), 8500)],
  [cell(p(t("Beitrag zur Reihe", { bold: true }), { after: 0 }), 2200, { fill: L1 }), cell(p(t("Der Weg erklärt, warum aus der Revolution der Terror wurde. Stunde 8 vertieft den Terror (Statistik, Karikatur, Sach- und Werturteil).", { size: 20 }), { after: 0 }), 8500)],
  [cell(p(t("Mindestziel", { bold: true }), { after: 0 }), 2200, { fill: L1 }), cell(p(t("Zeitstrahl ausgefüllt und Brief mit Anlass, Verlauf, Hoffnungen und Gruß. Der Absatz „Urteil“ ist mit * markiert und entfällt bei Zeitnot.", { size: 20 }), { after: 0 }), 8500)],
  [cell(p(t("Material", { bold: true }), { after: 0 }), 2200, { fill: L1 }), cell(p(t("Folien (11), Vorlesetext, Zeitstrahl-Blatt (je Person), Schnipsel „Hilfen für deinen Brief“ (zwei pro A4), Brief-Blatt oder Heft, Erwartungshorizont, Lösung Zeitstrahl.", { size: 20 }), { after: 0 }), 8500)],
]));
d.push(h("Verlauf (45 Minuten)"));
const rows = [
  ["3 Min.", "A + V", "Folie 1 und 2: Ziele und Ablauf (an der Seitentafel). Folie 3: Falschbehauptung, allein ins Heft („stimmt nicht, weil …“), zwei bis drei Stichproben. Folie 4: Auflösung (maximal 1 Minute).", "Stifte liegen. Ihr hört nur zu. / Lest die Aussage. Schreibt ins Heft: stimmt oder stimmt nicht, und warum.", "Z1 (Vorwissen). Lösung: falsch, der König behält Macht (Regierung, aufschiebendes Veto). Gelenkstelle: „Das war 1791. Wie lange hält dieser Kompromiss?“"],
  ["14 Min.", "I", "Folie 5: Wörter. Vier Abschnitte vorlesen (Vorlesetext), nach jedem etwa 1 Minute Eintragen. Folie 6: so kontrollieren und markieren wir (30 Sekunden). Folie 7 bis 10: Kontrolle und Markieren in einem Durchgang, je 1 Minute: Lücken mit Grün verbessern, danach „Unterstreicht gerade, was eine Hoffnung ausdrückt. Markiert mit Wellenlinie, was Enttäuschung oder Angst ausdrückt.“ Pro Folie eine Stichprobe mit Begründung. Folie 11: Frage „Welche Hoffnungen hatten die Menschen? Welche Enttäuschungen und Ängste kamen dazu?“ (1 Minute, Partner, drei bis vier Stichproben). Folie 12: Auflösung zum Vergleichen; Gelenkstelle zum Brief, Absatz 3. Die Frage nach den zwei Hinrichtungen entfällt.", "Stifte liegen. Ihr hört nur zu. / Ich lese vor. Danach tragt ihr die Wörter ein. / Vergleicht und verbessert mit Grün.", "Z1. Warum: Direktes Vorgehen, weil das Vorwissen zu Krieg, Republik und Terror gering ist; Hilfe: Wortspeicher ohne Ablenker, Datum vorgegeben; Lückenwörter bewusst gut schreibbar; Hoffnung (gerade Linie) und Enttäuschung oder Angst (Wellenlinie) markieren die Schüler selbst im fertigen Satz, wichtig ist die Begründung. Bei Zeitnot: Abschnitt 1 verkürzen, nicht die Kontrolle."],
  ["5 Min.", "V", "Folie 13 und 14: Auftrag, Aufbau (fünf Absätze, mindestens 12 Sätze), Kriterien. Schnipsel austeilen und einkleben.", "Jetzt arbeitet ihr allein. Die Aufgabe steht auf der Folie. / Ich zeige euch, woran ich den Brief bewerte.", "Z2, Z3. Raster mit drei Stufen vorstellen, Punkte nur auf Wunsch. Warum: Selbstständig, weil Verlauf und Hoffnungen jetzt angewendet werden."],
  ["17 Min.", "V", "Brief schreiben. Lehrkraft geht durch die Reihen (Heft-Stichprobe, Formalia prüfen, Hilfen auf dem Schnipsel). Wer fertig ist, liest den Brief anhand der Kriterienfolie durch (stille Kontrolle).", "Jetzt arbeitet ihr allein. Fertig? Stift hinlegen.", "Z2, Z3, Z4*. Übungsphase endet 5 Minuten vor Schluss, auch wenn nicht alle fertig sind. Abgabe darf bis zur nächsten Stunde mitgenommen werden."],
  ["6 Min.", "A", "Folie 15: Zitat „Die Revolution frisst ihre eigenen Kinder.“ mündlich (4 Personen). Folie 16: Ziele prüfen, Abgabe freiwillig mit Name.", "Stifte liegen. Ihr hört nur zu. / Passt der Satz auf Robespierre? Ich finde, …, weil …", "Z4, Rückgriff auf alle Ziele. Auswerten wird nie gestrichen. Argumente: Terror eingeführt, am Ende traf es ihn; Danton; ‚Rettung der Revolution‘ als Begründung beider Hinrichtungen. Wirksam heißt nicht gerechtfertigt."],
];
d.push(table([900, 700, 3500, 2800, 2800], [[cell(p(t("Zeit", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 900, { fill: NAVY }), cell(p(t("Phase", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 700, { fill: NAVY }), cell(p(t("Was die Klasse tut", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 3500, { fill: NAVY }), cell(p(t("Wörtliche Ansage", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 2800, { fill: NAVY }), cell(p(t("Ziel, Warum", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 2800, { fill: NAVY })],
  ...rows.map((r, i) => r.map((x, j) => cell(p(t(x, { size: 18, bold: j === 1 }), { after: 0 }), [900, 700, 3500, 2800, 2800][j], { fill: i % 2 ? undefined : L1 })))]));
d.push(h("Vorlesetext und Lösung des Zeitstrahls"));
d.push(li("Der Vorlesetext (vier Abschnitte) liegt als eigenes Blatt vor (Vorlesetext_Stunde7). Leise und mit Pausen lesen, Stimmung betonen (Hoffnung, Angst, Aufatmen)."));
d.push(li("Lösung des Zeitstrahls: Abgeordneten, Verfassung · Österreich · Schloss, König · Republik · Paris · Terror, Gericht · Danton · Abgeordneten, hingerichtet. Schwere Namen (Robespierre, Guillotine) sind bewusst keine Lücken; „Guillotine“ nennst du beim Vorlesen."));
d.push(h("Brief: Hinweise für die Lehrkraft"));
d.push(li("Maßstab (Urteil): Recht auf Leben und Sicherheit oder Gleichheit vor dem Gesetz. Wirksam heißt nicht gerechtfertigt; Gewalt wird beschrieben, nicht gutgeheißen."));
d.push(li("Die Hoffnungen von 1789 (Brot, gleiche Rechte, Mitsprache, Sicherheit) stehen auf dem Schnipsel. Erfüllt: König weg, Republik, Mitsprache (fast alle Männer wählen den Konvent). Enttäuscht: Brot knapp, Krieg und Terror. Dazu der Beispielbrief im Erwartungshorizont."));
d.push(h("Prüfhinweise (Vereinfachungen)"));
d.push(li("Der Brief ist eine fiktive Quelle, keine Quelle der Zeit. Die Markierung ist eine Einschätzung der Schüler, kein Quellenbefund. Lösungsvorschlag siehe Lösungsblatt Zeitstrahl (gerade: Sept. 1791, Aug. 1792, Sept. 1792, Jan. 1793 teils, Juli 1794; Wellenlinie: Apr. 1792, Jan. 1793 teils, 1793, Apr. 1794)."));
d.push(li("Der Wohlfahrtsausschuss und das Gesetz über die Verdächtigen sind auf das Wesentliche verkürzt. „Sechs von zehn Opfern“ nach der Statistik im Lehrbuch (S. 121: Lohnempfänger 31,25 %, Bauern 28,5 %). Die Flucht nach Varennes steht nur als Nebensatz in Abschnitt 1."));
d.push(li("Das Zitat wird oft Pierre Vergniaud zugeschrieben, bekannt wurde es durch Büchners „Dantons Tod“. Nur als „oft zugeschrieben“ nennen."));
d.push(h("Notfallplan und Zeit"));
d.push(li("Kommt die Klasse mit dem Eintragen nicht mit: Wortspeicher stehen lassen, nach Abschnitt 3 Kontrolle anschließen. Zeitstrahl hat Vorrang vor dem Brief."));
d.push(li("Fehlt Zeit für den Brief: Absatz 4 (Urteil) entfällt (Stern). Abgabe darf zur nächsten Stunde mitgebracht werden. Die Auswertung (Folie 15 und 16) bleibt immer."));
d.push(li("Laute Klasse: Aufträge nur schriftlich auf der Folie, Flüsterstufe beim Vergleichen („Nur dein Partner hört dich.“)."));
d.push(h("So sieht das Heft am Ende aus"));
d.push(li("Datum, Überschrift, Zeile zur Falschbehauptung (stimmt nicht, weil …), eingeklebter Zeitstrahl und Schnipsel „Hilfen für deinen Brief“, Brief (Blatt oder Heft)."));
(async () => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 600, left: 600, right: 600 } } }, footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Tafelskript · Geschichte " + KL + " · Stunde 7"] })] })] }) }, children: d }] });
  fs.writeFileSync("../Tafelskript_Stunde7_" + KL + ".docx", await Packer.toBuffer(doc)); console.log("ok");
})();
