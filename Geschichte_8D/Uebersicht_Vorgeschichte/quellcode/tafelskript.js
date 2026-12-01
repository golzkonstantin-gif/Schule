const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, PageNumber } = require("docx");
const E = require("./daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", RED = "D9534F", GREEN = "1B5E3A", W = 10206;
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [r], spacing: { before: o.before ?? 0, after: o.after ?? 80 }, keepNext: o.keepNext, indent: o.indent });
const sd = (c) => ({ style: BorderStyle.SINGLE, size: 6, color: c });
const bx = (c) => ({ top: sd(c), bottom: sd(c), left: sd(c), right: sd(c) });
const cell = (ch, w, fill) => new TableCell({ children: Array.isArray(ch) ? ch : [ch], width: { size: w, type: WidthType.DXA }, shading: fill ? { fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: bx("B8C2DB"), margins: { top: 60, bottom: 60, left: 100, right: 100 }, verticalAlign: VerticalAlign.TOP });
const table = (ws, rows) => new Table({ width: { size: ws.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: ws, rows: rows.map((r) => new TableRow({ children: r.map((x, i) => { const [c, f] = Array.isArray(x) ? x : [x]; return cell(typeof c === "string" ? p(t(c, { size: 20, bold: f === "h" }), { after: 0 }) : c, ws[i], f === "h" ? "EAF0FA" : f); }), cantSplit: true })) });
const h1 = (s) => p(t(s, { font: "Cambria", size: 36, bold: true, color: NAVY }), { after: 60 });
const h3 = (s) => p(t(s, { font: "Cambria", size: 24, bold: true, color: NAVY }), { before: 160, after: 60, keepNext: true });
const kv = (k, v) => p([t(k + " ", { bold: true, color: NAVY }), t(v)], { after: 50 });
const say = (s) => p([t("Ansage: ", { bold: true, color: RED, size: 20 }), t("„" + s + "“", { italics: true })], { after: 50 });
const dient = (s) => p([t("Dient Ziel: ", { bold: true, color: GREEN, size: 19 }), t(s, { color: GREEN, size: 19 })], { after: 50 });
const li = (s) => p(t("•  " + s, { size: 21 }), { indent: { left: 280 }, after: 40 });
const footer = new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Tafelskript Übersicht Vorgeschichte · 8D · Seite ", PageNumber.CURRENT] })] })] });
const d = [];
d.push(p(t("GESCHICHTE · KLASSE 8D · FRANZÖSISCHE REVOLUTION", { size: 18, bold: true, color: MUTED }), { after: 20 }), h1("Übersicht: Der Weg zur Menschenrechtserklärung"));
d.push(p(t("Baustein für den Anfang der Stunde 5 (Wiederholung der Stunden 1 bis 4, etwa 6 Minuten, fünf Ereignisse). Er ersetzt die übliche Wiederholung und bleibt Lernhilfe für Test 1 (kein Hilfsmittel im Test).", { size: 21 }), { after: 100 }));
d.push(table([2600, 7606], [
  [["Ziel (Ich kann …)", "h"], "… die Ereignisse vom 17. Juni bis zur Menschenrechtserklärung (26. August 1789) in die richtige Reihenfolge bringen und mit „weil“ oder „deshalb“ erklären, wie sie zusammenhängen."],
  [["Prüfaufgabe: Woran erkenne ich es?", "h"], "Die Reihenfolge stimmt nach der Kontrolle (Blatt, Stichprobe im Blatt). Zwei Sätze im Heft: „Klerus und Adel gaben nach, weil …“ und „Nach dem Sturm auf die Bastille …, deshalb …“."],
  [["Beitrag zur Reihe", "h"], "Die Übersicht kontextualisiert die Vorgeschichte (Absolutismus, Schulden, Generalstände, Nationalversammlung, Ballhaus, Bastille, 4. und 26. August) und wird zur Grundlage für Test 1 und das Gesamturteil in Stunde 11."],
  [["Mindestziel", "h"], "Reihenfolge richtig (Felder 1 bis 5) und ein Pfeil mit „deshalb“. Die zwei Sätze im Heft laufen im Zweifel mündlich (*)."],
  [["Vorgehen", "h"], "Direktes Vorgehen, weil das Vorwissen geordnet werden muss (Wiederholung als Aktivierung: allein, zu zweit, Plenum). Kontrolle gemeinsam, erst danach kleben."],
]));
d.push(h3("Zeitplan (6 Minuten, AVIVA: Vorwissen aktivieren)"));
d.push(table([900, 6000, 3306], [
  [["Min.", "h"], ["Schritt", "h"], ["Arbeitsform", "h"]],
  ["2", "Ordnen: 5 Schnipsel legen (Folie 1)", "zu zweit, Flüsterstufe"],
  ["1,5", "Kontrolle gemeinsam (Folie 2, Verbessern mit Grün)", "Plenum, Stichproben"],
  ["1", "Aufkleben", "allein"],
  ["1", "zwei „deshalb“-Pfeile (Folie 3), Sätze im Heft (Folie 4)", "Plenum, allein"],
]));
d.push(p(t("Sollbruchstellen: Satz im Heft nur mündlich; Pfeile nur 11 zu 13 (der wichtigste Übergang). Die Phase „Auswerten“ der Stunde 5 wird nie gestrichen; hier wird nur gekürzt.", { size: 20, color: MUTED }), { before: 60 }));
d.push(h3("Ablauf mit Ansagen"));
d.push(p(t("1  Ordnen (Folie 1, 2 Minuten)", { bold: true, color: NAVY, size: 23 }), { keepNext: true }), say("Stifte liegen. Ihr hört nur zu. Jetzt arbeitet ihr zu zweit. Flüsterstufe. Nur dein Partner hört dich. Die Aufgabe steht an der Tafel."), dient("Reihenfolge (Ziel, erster Teil)."), li("Jede Person hat Blatt und Schnipsel (5 Streifen mit Buchstaben A bis E, gemischt, ohne Datum: Die Klasse deutet die Ereignisse und aktiviert so ihr Vorwissen). Schnipsel legen, nicht kleben."), li("Durch die Reihen gehen, nichts verraten. Wer fertig ist: „Stift hinlegen.“"), li("Warum ohne Datum: Bei nur fünf Schnipseln müssen die Schüler jedes Ereignis tiefer reflektieren und aus dem Vorwissen einordnen (Idee der Lehrkraft, 1.12.). Warnung vor dem Fehler: 17. Juni (Nationalversammlung) kommt vor dem 20. Juni (Ballhausschwur); der Sturm auf die Bastille (14. Juli) kommt vor dem 4. August."));
d.push(p(t("2  Kontrolle (Folie 2, 1,5 Minuten)", { bold: true, color: NAVY, size: 23 }), { keepNext: true, before: 100 }), say("Stifte liegen. Ihr hört nur zu. Vergleicht und verbessert mit Grün."), dient("Reihenfolge, Zusammenhang."), li("Die Buchstaben auf den Schnipseln ergeben in der richtigen Reihenfolge das Lösungswort RECHT (Feld 1 bis 5: R, E, C, H, T): So kontrollieren die Schüler selbst. Auf jedem Schnipsel ist Platz für das Datum; es wird nach der Kontrolle eingetragen (Folie 2). Gelenk: „Warum passt das Wort RECHT? Recht statt Vorrechte.“ Felder 1 bis 5 aufdecken. Stichprobe bei 2 bis 3 Personen: „Warum steht es vor dem nächsten?“ (kurze Antwort, unbenotet)."), li("Wer alles richtig hatte, hebt nichts hoch. Verbessert wird nur am Blatt, noch nicht geklebt."));
d.push(p(t("3  Kleben (0,5 Minuten)", { bold: true, color: NAVY, size: 23 }), { keepNext: true, before: 100 }), say("Jetzt klebt ihr auf. Stifte liegen erst danach."), dient("Übersicht entsteht (Lernhilfe für Test 1)."), li("Kleber bereit. Falsch Geklebtes entsteht so nicht."));
d.push(p(t("4  „deshalb“ und Sätze (Folien 3 und 4, 1 Minute)", { bold: true, color: NAVY, size: 23 }), { keepNext: true, before: 100 }), say("Jetzt zeichnen wir zwei Pfeile ein. … Jetzt arbeitet ihr allein. Die Aufgabe steht an der Tafel."), dient("Zusammenhang erklären (Ziel, zweiter Teil)."), li("Pfeile gemeinsam: 1 zu 2 (Versammlung nicht anerkannt, deshalb Saal gesperrt, deshalb Ballhausschwur) und 3 zu 4 (Bastille und Aufstände im Land zeigen, dass der König nicht mehr alles kontrolliert, deshalb geben Klerus und Adel nach)."), li("Zwei Sätze im Heft. Erwartung (Auswahl): „Klerus und Adel gaben nach, weil sie Angst vor weiteren Aufständen hatten.“ „Nach dem Sturm auf die Bastille war der König nicht mehr sicher, deshalb musste er nachgeben.“"));
d.push(h3("Lösung (Lösungsblatt: Loesung_Uebersicht_Vorgeschichte_8D)"));
d.push(table([700, 2300, 7206], [[["Nr.", "h"], ["Datum", "h"], ["Ereignis (Buchstabe)", "h"]], ...E.map((e, i) => [String(i + 1), e[0], e[1] + " (" + E.LETTER[i + 1] + ")"])]));
d.push(h3("Zum Prüfen (Vereinfachungen und offene Punkte)"));
d.push(li("Auswahl für die 8D (Lehrkraft, 1.12.): nur fünf Ereignisse (17. Juni, Ballhausschwur, Bastille, 4. August, 26. August), weil die Stunde kurz ist. Das fünfte, „wichtige“ Ereignis ist der 17. Juni (Nationalversammlung); tauschbar gegen den 5. Mai (Generalstände)."));
d.push(li("Daten aus den Texten der Stunden 1 bis 4 (8C und 8D gleich): 17. und 20. Juni, 14. Juli, 4. und 26. August. Die Aufstände im Sommer (Bauern greifen Schlösser an) sind kein eigenes Feld; im Gespräch zu Pfeil 3 zu 4 kurz nennen."));
d.push(li("Ballhausschwur: Der König lässt den Saal sperren, die Abgeordneten schwören im Ballhaus, nicht auseinanderzugehen, bis es eine Verfassung gibt (wie im Partnerpuzzle, Text A). Bitte gegenlesen."));
d.push(li("Vereinfachung: Die Ereignisse stehen als einfache Reihe. In Wirklichkeit liefen Aufstände, Versammlung und Hof zugleich ab; die Pfeile zeigen nur die wichtigsten Zusammenhänge."));
d.push(h3("Material und Vorbereitung (Materialliste)"));
d.push(table([4400, 5806], [
  [["Material", "h"], ["Menge und Hinweis", "h"]],
  ["Uebersicht_Blatt_Vorgeschichte_8D", "26-mal, A4 hoch, einseitig (24 Schüler plus Reserve)"],
  ["Uebersicht_Schnipsel_Vorgeschichte_8D", "13-mal, A4 hoch (zwei Sätze Schnipsel pro Blatt, in der Mitte teilen). Die Schüler schneiden die Streifen selbst aus (Schere pro Person); die Lehrkraft schneidet nichts vor."],
  ["Praesentation_Uebersicht_Vorgeschichte_8D", "4 Folien (27 Punkt), Notizen mit Ansagen und Lösung; die Folien kommen an den Anfang von Stunde 5"],
  ["Kleber, grüne Stifte", "pro Person; Kleber auf dem Pult als Reserve"],
  ["Loesung_Uebersicht_Vorgeschichte_8D", "für die Lehrkraft"],
]));
d.push(h3("So sieht das Blatt am Ende aus"));
d.push(p(t("5 Felder in der richtigen Reihenfolge beklebt, falsche Reihen mit Grün verbessert, zwei „deshalb“-Pfeile eingezeichnet, zwei Sätze auf dem Blatt zur Prüfaufgabe.", { size: 21 })));
d.push(h3("Nach der Stunde festhalten (Reflexionslog)"));
d.push(li("Wie lange brauchte die Klasse zum Ordnen? Wo gab es Verwechslungen (17. und 20. Juni)? Wie lief die gemeinsame Kontrolle (Lautstärke, Stichproben)?"));
d.push(li("Gelang der Übergang Bastille zu 4. August? Wie viel Zeit blieb für die Verfassung (Stunde 5)?"));
(async () => {
  const doc = new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1000, bottom: 850, left: 850, right: 850 } } }, footers: { default: footer }, children: d }] });
  fs.writeFileSync("../Tafelskript_Uebersicht_Vorgeschichte_8D.docx", await Packer.toBuffer(doc)); console.log("ok");
})();
