// Tafelskript Mo 4.1. (Doppelstunde): Kleist, zwei Briefe. Mit ausgewiesenem Lehrkraftanteil (80/20).
const fs = require("fs"), D = require("./daten_kleist_briefe");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, PageOrientation, Footer, PageNumber } = require("docx");
const INK = "22313F", GR = "3F7D5B", HELL = "EAF3ED", MUT = "66717B", W = 15138;
const t = (x, o = {}) => new TextRun({ text: x, font: o.font || "Calibri", size: o.size || 20, bold: o.b, italics: o.i, color: o.c || "000000" });
const p = (r, o = {}) => new Paragraph({ children: Array.isArray(r) ? r : [typeof r === "string" ? t(r) : r], alignment: o.align, keepNext: o.kn, pageBreakBefore: o.pb, indent: o.ind, spacing: { before: o.before ?? 0, after: o.after ?? 0, line: 250 } });
const l = { style: BorderStyle.SINGLE, size: 6, color: "C5D3CB" }, B = { top: l, bottom: l, left: l, right: l };
const cell = (c, w, fill) => new TableCell({ children: Array.isArray(c) ? c : [typeof c === "string" ? p(c) : c], width: { size: w, type: WidthType.DXA }, borders: B, shading: fill ? { fill, type: ShadingType.CLEAR, color: "auto" } : undefined, margins: { top: 60, bottom: 60, left: 100, right: 100 } });
const tab = (cw, kopf, zeilen) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cw, rows: [...(kopf ? [new TableRow({ tableHeader: true, children: kopf.map((k, i) => cell(p(t(k, { b: true, c: "FFFFFF" })), cw[i], INK)) })] : []), ...zeilen.map((z) => new TableRow({ cantSplit: true, children: z.map((c, i) => cell(i === 0 && typeof c === "string" ? p(t(c, { b: true, c: GR })) : c, cw[i], i === 0 ? HELL : undefined)) }))] });
const H = (x, pb) => p(t(x, { font: "Cambria", size: 28, b: true, c: INK }), { before: pb ? 0 : 220, after: 90, kn: true, pb });
const bul = (k, x) => p([t("•  ", { b: true, c: GR }), ...(k ? [t(k + ": ", { b: true })] : []), t(x)], { ind: { left: 300, hanging: 200 }, after: 40 });
const V = [
  ["0–3", "A  Rückblick", "nennt bürgerliche Werte um 1800; eine Person sammelt an der Tafel", "Ziel und Ablauf", "1–3", 1],
  ["3–8", "V  Grüne Gläser", "bezieht Stellung zu „Dann ist die Welt eben grün.“", "stellt das Gedankenexperiment vor, löst es nicht auf", "4", 2],
  ["8–18", "I  Brief 1801, Kernaussage", "liest den Brief laut, absatzweise; schreibt die Kernaussage in einem Satz, vergleicht drei Sätze; stimmt über Satz A und B ab", "Gelenksatz; reagiert auf die Abstimmung", "5–7", 2],
  ["18–33", "V  A1", "analysiert die Sprache schriftlich", "Aufgabenverständnis; geht herum", "8", 1],
  ["33–43", "V  Auswertung A1", "zwei tragen ihre Deutung vor, die Klasse prüft die Belege", "Lösungsfolie; Nachfrage zur Reisebitte", "9", 3],
  ["43–50", "I  Brief 1811", "stellt Fragen; liest den Brief laut", "Gelenksatz; spricht Kleists Selbsttötung und die Kürzung an, lässt einen Moment Stille", "10–11", 3],
  ["50–64", "V  A2", "einigt sich in Vierergruppen auf Gesichtspunkte (4), vergleicht schriftlich (10)", "Aufgabenverständnis; geht herum", "12", 1],
  ["64–75", "V  Auswertung A2", "zwei lesen vor, die Klasse prüft am Text und ergänzt", "Lösungsfolie, eine Nachfrage", "13", 3],
  ["75–90", "A  Erster Satz, A3", "deutet den letzten Satz des Briefs, liest den ersten Satz der Novelle, schreibt eine Hypothese (8), prüft drei Hypothesen", "Gelenkfrage; hält die drei Hypothesen fest; sammelt alle Blätter ein", "14–16", 2],
];
const summe = V.reduce((a, v) => a + v[5], 0); if (summe !== 18) throw new Error("Anteil " + summe);
const doc = new Document({ sections: [{ properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 650, bottom: 550, left: 850, right: 850, footer: 300 } } },
  footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUT, children: ["Tafelskript · Kleist, zwei Briefe · Deutsch 11 · Seite ", PageNumber.CURRENT] })] })] }) },
  children: [
    p(t("Tafelskript: Heinrich von Kleist, zwei Briefe", { font: "Cambria", size: 36, b: true, c: INK })), p(t("Deutsch 11 · Mo 4.1. · Doppelstunde (90 Min.) · AVIVA", { c: MUT }), { after: 140 }),
    tab([2600, W - 2600], null, [
      ["Schwerpunkt", "KOMPETENZ: Briefe untersuchen und vergleichen."], ["Ziel", D.ZIEL], ["Aufgaben", "A1: " + D.A1 + "  A2: " + D.A2 + "  A3 (Zielcheck): " + D.A3],
      ["Leitproblem", "Was geschieht mit einem Menschen, dem seine Gewissheiten zerbrechen?"],
      ["Material", "AB mit beiden Briefen (Vorder- und Rückseite), Präsentation (16 Folien), lose Blätter für A3, Plakat oder Tafelfläche für drei Hypothesen, Bücher „Michael Kohlhaas“"],
      ["Anteil Lehrkraft", summe + " von 90 Minuten = 20 %"],
      ["Vorher klären", "Mit der Mentorin besprechen, wie Kleists Selbsttötung angesprochen wird. Gibt es in der Klasse jemanden, den das Thema persönlich betrifft?"],
    ]),
    H("Während die Klasse schreibt"),
    bul("Hefte", "Wenn der Kopf frei ist, in zwei, drei Hefte schauen und danach entscheiden, wer beginnt. Keine Pflicht."),
    bul("Verstanden", "Jemand überträgt das Bild auf den Verstand: Wir können nie prüfen, ob etwas wirklich wahr ist."),
    bul("Nur abgeschrieben", "Jemand bleibt beim Bild („alles sieht grün aus“). Nachfrage: „Wofür stehen die Gläser?“"),
    H("Zwei Prüfmomente für die ganze Klasse"),
    tab([2900, 6638, 5600], ["Wann", "Was", "Gelungen, wenn"], [
      ["Minute 18, alle", "Abstimmung: erst A oder B notieren, dann Hand heben; eine Person begründet am Text", "die meisten B wählen; sonst erst klären, dann A1"],
      ["Ende, alle", "Hypothesen (A3) einsammeln und in drei Stapel sortieren", "zwei Drittel im Stapel „erreicht“ liegen"],
    ]),
    bul("Zur Abstimmung", "Richtig ist B. A („" + D.SATZ_A + "“) ist ein echtes Missverständnis: Kleist bestreitet nicht, dass es Wahrheit gibt, sondern dass wir sie sicher erkennen können (" + D.Z1("Wir können nicht entscheiden", "nur so scheint") + ")."),
    bul("Erreicht", "Die Hypothese erklärt den Widerspruch „rechtschaffen“ und „entsetzlich“ und stützt sich auf einen Brief."),
    bul("Teilweise", "Der Widerspruch ist erklärt, der Bezug zu einem Brief fehlt."), bul("Noch nicht", "Nur der erste Satz ist wiedergegeben. Hier setzt die Wiederholung der nächsten Stunde an."),
    H("Verlaufsplan", true), tab([1100, 2500, 5338, 3900, 1000, 1300], ["Min.", "Phase", "Die Klasse", "Die Lehrkraft", "Folien", "davon LK"], V.map((v) => [v[0], p(t(v[1], { b: true })), v[2], v[3], v[4], v[5] + " Min."])),
    p([t("Zeitmarke Minute 33: ", { b: true }), t("Ist A1 noch nicht fertig geschrieben, nur einen Beitrag auswerten.   "), t("Zeitmarke Minute 50: ", { b: true }), t("Ist der Brief von 1811 noch nicht gelesen, A2 mündlich in den Gruppen. A3 bleibt in jedem Fall.")], { before: 80 }),
    H("Gelenksätze"),
    bul("Vor Brief 1801", "„Für euch war das eben ein Gedankenspiel. Einem 23-Jährigen in Berlin zerbricht daran sein ganzer Lebensplan. Er schreibt es seiner Verlobten.“"),
    bul("Vor Brief 1811", "„1801 verliert Kleist den Glauben an die Wahrheit. Zehn Jahre später schreibt er wieder an eine Vertraute. Ihr prüft, was sich in seinem Blick auf sich selbst verändert hat.“"),
    bul("Vor dem ersten Satz", "„Zwei Briefe, zweimal geht ein Halt verloren. Welche Gefahr sieht Kleist 1811 für einen treuen Bürger? Mit eurer Antwort lest ihr, wie seine Novelle beginnt.“"),
    H("Kleists Selbsttötung ansprechen"),
    bul("Formulierung", "„Elf Tage nach diesem Brief hat Kleist sich das Leben genommen. In den Stellen, die auf eurem Blatt fehlen, schreibt er darüber. Ich habe sie bewusst weggelassen. Wenn euch das Thema nahegeht, sprecht mich an.“"),
    bul("Danach", "Einen Moment Stille lassen. „Möchte jemand etwas dazu sagen oder fragen?“ Erst dann den Brief lesen."),
    bul("Vermeiden", "Einzelheiten zu den Umständen, Verklärung zum Künstlerschicksal, die Darstellung als Ausweg oder als Folge einer einzigen Ursache."),
    bul("Hilfe", "TelefonSeelsorge 0800 111 0 111 (Folie 11), Schulsozialarbeit oder Schulpsychologie."),
    H("Kernaussage 1801", true), p(D.KERN_L),
    H("Erwartungshorizont A1"), p(t("Deutung: " + D.DEUTUNG, { b: true }), { after: 80 }), tab([2700, 5000, 5938, 1500], ["Mittel", "Beispiel", "Wirkung", "Beleg"], D.L1), bul("Kriterium", "Zwei Belege, die mit der Deutung verbunden sind, zählen mehr als eine lange Liste von Mitteln."), bul("Nachfrage", "„" + D.NACHFRAGE + "“ (" + D.Z1("laß mich reisen") + ") Beides ist vertretbar: Das Leid kann echt sein und zugleich die Bitte stützen."),
    H("Erwartungshorizont A2"), tab([2700, 5000, 7438], ["Gesichtspunkt", "1801", "1811"], D.L2),
    bul("Letzter Satz von 1811", "Wer dem König treu ist, kann „von ihm selbst gerichtet, an den Galgen kommen“ (" + D.Z2("Die Zeit ist ja", "Galgen") + "). Die Bürger halten sich an ihre Tugenden, die Obrigkeit nicht an das Recht."),
    H("Mögliche Richtung für A3 (keine Musterlösung)", true), p(D.L3, { after: 50 }), bul("Kriterien", "Die Hypothese erklärt den Widerspruch „rechtschaffen“ und „entsetzlich“, stützt sich auf mindestens einen Brief und lässt sich am weiteren Text prüfen."),
    bul("Fachlicher Hinweis", "Die Novelle erschien 1810, vor dem zweiten Brief. Der Brief zeigt ein verwandtes Problem, er erklärt die Novelle nicht. Aussagen wie „Kohlhaas ist Kleist“ zurückfragen."),
    H("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"),
    bul("AVIVA", "A und V: bürgerliche Werte und Gedankenexperiment; I und V: erst Kernaussage, dann Analyse, danach Vergleich; A: Hypothese als Zielcheck."),
    bul("Mentorin, 80/20", "Vorlesen, Sammeln und Prüfen liegen bei der Klasse. Der Lehrkraftanteil ist je Phase ausgewiesen."),
    bul("Mentorin, 7.12. und 14.12.", "Originalquellen, nur gekürzt, ohne Worterklärungen. Keine Aufgabe lässt sich aus einem Satz des Textes abschreiben."),
    bul("Ausbilderin", "Ein Schwerpunkt für alle Aufgaben, Verlaufsfolien mit Gelenksatz, Aufgabenverständnis vor jeder Schreibphase."),
    bul("Direkte Instruktion", "Transparentes Ziel, kurze Impulse, Rückmeldung am Text und über Lösungsfolien direkt nach jeder Aufgabe."),
    bul("Differenzierung", "A1 lässt die Zahl der sprachlichen Mittel offen; der Austausch über Gesichtspunkte stützt vor A2, der letzte Satz von 1811 fordert die Stärkeren."),
    bul("Reflexion der Lehrkraft, 25.12.", "Zwei Prüfmomente erfassen die ganze Klasse, nicht nur die Vortragenden."),
    bul("Beobachten", "Trägt die Kernaussage nach zehn Minuten? Steht bei A1 eine Deutung oder eine Liste? Reden in den Vierergruppen alle? Stimmt der Anteil von 18 Minuten? Wie reagiert die Klasse auf den Hinweis zu 1811?"),
    H("Direkt nach der Stunde: drei Sätze"),
    bul("1", "Was hat mich überrascht?  ______________________________________________________________"), bul("2", "Wo hat die Klasse mehr gekonnt als erwartet, wo weniger?  ________________________________"), bul("3", "Was würde ich beim nächsten Mal weglassen?  ____________________________________________"),
  ] }] });
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Kleist_Briefe/Tafelskript_Kleist_Briefe.docx", b));
