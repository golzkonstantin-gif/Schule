// Tafelskript Mo 14.12. (Doppelstunde): Klausurrückgabe – Vorträge – Weihnachten um 1800 (Schwerpunkt WISSEN) – Gruppenauftrag 21.12.
// Teil 3: ein Sachtext für alle, gemeinsam gelesen; Operatoren vorab klären; A1 zusammenfassen, A2 These erläutern, Zusatz erörtern; kein Zielcheck
const fs = require("fs");
const D = require("./daten_weihnachten");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, PageOrientation, Footer, PageNumber, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", RED = "D9534F", GOLDL = "FDF3E3", GREEN = "2E9E6B", GREENL = "EEF7F1";
const W = 15138;
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, pageBreakBefore: o.pb, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 50, line: 252, lineRule: LineRuleType.AUTO } });
const ln = { style: BorderStyle.SINGLE, size: 6, color: "B9C6E8" };
const all = { top: ln, bottom: ln, left: ln, right: ln };
const cell = (children, w, o = {}) => new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: all, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: 60, bottom: 60, left: 100, right: 100 }, columnSpan: o.span });
const row = (cells) => new TableRow({ children: cells, cantSplit: true });
const hdr = (x, w) => cell(p(t(x, { bold: true, color: "FFFFFF", size: 18 }), { after: 0 }), w, { fill: NAVY });
const H1 = (x, o = {}) => p(t(x, { font: "Cambria", size: 28, bold: true, color: NAVY }), { before: o.before ?? 200, after: 80, keepNext: true, pb: o.pb });
const H2 = (x) => p(t(x, { font: "Cambria", size: 23, bold: true, color: NAVY }), { before: 120, after: 50, keepNext: true });
const bul = (runs) => p([t("•  ", { bold: true, color: NAVY }), ...(Array.isArray(runs) ? runs : [t(runs)])], { indent: { left: 300, hanging: 200 }, after: 30 });
const an = (x) => t("„" + x + "“", { italics: true, color: "2B3550" });
const AVQ = "Aufgabenverständnis: „Was macht ihr als Erstes? Was steht am Ende im Heft?“ – Rückfragen klären, dann starten.";
const kv = (rows, kw = 2600) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [kw, W - kw], rows: rows.map(([k, v]) => row([cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), kw, { fill: LIGHT }), cell(p(Array.isArray(v) ? v : t(v), { after: 0 }), W - kw)])) });

// Verlaufsplan: [Zeit, Phase, Klasse, Ansage/Gelenksatz, Medien, Warum]
const VW = [850, 1500, 3500, 4400, 2100, 2788];
const V = [
  ["0–3", "A  Ankommen", "hören zu", "Heute vier Teile: Klausuren, die letzten Vorträge, Weihnachten um 1800 – und ihr wählt euer Thema für den 21.12.", "Folien 1–2; Seitentafel: Ziele, Ablauf", "Transparenz: je ein Ziel pro Teil"],
  ["3–13", "Teil 1  Klausuren", "lesen die Korrekturzeichen mit; lesen ihre Klausur", "Ihr bekommt heute eure Klausuren zurück. Damit ihr eure Korrektur lesen könnt, schauen wir zuerst auf die Korrekturzeichen.", "Folien 3–5; Klausuren", "Zeichen vor dem Austeilen klären; Einzelgespräche nach der Stunde"],
  ["13–33", "Teil 2  Vorträge", "zwei Paare tragen vor; alle notieren „anders als heute“", "Klausuren sind weggepackt. Jetzt schließen wir die Rallye ab … Achtet darauf, was um 1790 anders war als heute – das brauchen wir gleich wieder.", "Folien 6–7; Bewertungsbögen Stadtwache, Arzt", "Abschluss der Rallye; Hinweis: Kohlhaas ab Januar"],
  ["33–36", "V  Vorwissen", "notieren 3 Dinge (heute); Nennungen an die Tafel", "Die Rallye ist abgeschlossen … Jetzt schauen wir, wie dieses Bürgertum ein Fest feierte, das wir alle kennen.", "Folien 8–9; Tafel links „heute“", "eigene Vorstellungen als Kontrastfolie (Absatz 5, Zusatz)"],
  ["36–45", "I  Gemeinsam lesen", "lesen reihum je einen Absatz vor; nennen nach jedem Absatz die Kernaussage in einem Satz; nennen am Ende das Thema", "Wir lesen reihum je einen Absatz. Nach jedem Absatz: Was ist die Kernaussage – in einem Satz?", "Folie 10; Textblatt; Tafel Mitte: Kernaussagen (1)–(5)", "Text nicht vereinfacht, gemeinsam erschlossen; Zusammenfassung entsteht schrittweise gemeinsam; Thema von den SuS (Mentorin)"],
  ["45–49", "I  Operatoren klären", "erklären, was zusammenfassen, erläutern, erörtern verlangen; vergleichen mit der Folie", "Aus euren Kernaussagen steht das Gerüst des Textes an der Tafel. Bevor ihr schreibt, klären wir, was die Operatoren genau verlangen. – Was verlangt ‚zusammenfassen‘? Was ist der Unterschied zu ‚erläutern‘?", "Folien 11–13", "Hilfe zum Aufgabenverständnis statt Vereinfachung (Entscheidung 7.12.); Operatoren vorab klären (Rückmeldung 13.12.)"],
  ["49–62", "V  A1 und A2", "schreiben allein: Zusammenfassung (5–6 Sätze), Erläuterung der These an zwei Beispielen; Schnelle: Zusatz (erörtern)", "Jetzt arbeitet ihr allein. Die Aufgaben stehen hier. – " + AVQ, "Folie 14; Textblatt, Heft", "eine Erarbeitungsphase; hoher Schreibanteil; Operatoren mit Gegenstand (These) statt versteckter W-Frage"],
  ["62–70", "A  Besprechung", "zwei lesen A1 vor, Klasse prüft am Operator; Lösungsfolie, verbessern mit Grün; dasselbe für A2", "Ihr habt zusammengefasst und erläutert. Jetzt prüfen wir beides: Zwei lesen vor, alle vergleichen mit der Lösung und verbessern mit Grün.", "Folien 15–17", "Prüfung am Operator macht die Kriterien bewusst; A2 prüft das Ziel (kein Zielcheck in dieser Stunde)"],
  ["70–88", "Teil 4  Gruppen", "wählen ein Thema (Namen an die Tafel); lesen die Gruppenkarte; verteilen die Teile; beginnen die Recherche", "Ihr wisst jetzt, wie das Bürgertum um 1800 feierte. Am 21.12. zeigt ihr das ganz konkret … Heute wählt ihr euer Thema und plant, wer was macht. – Aufgabenverständnis: „Was macht ihr als Erstes? Was steht am Ende auf eurer Karte?“", "Folien 18–22; Auftragsblatt (18×), Gruppenkarten, Zusatzquelle Schleiermacher (Gruppen 1, 5); Tablets; Tafel rechts: Gruppen", "Wahl stärkt die Motivation; Rahmen und Raster vorab; „Wer macht was?“ sichert die Einzelnote"],
  ["*88–90", "Puffer", "recherchieren weiter", "Notiert, was ihr bis Donnerstag mitbringt.", "Tablets", "Do 17.12. folgt weitere Recherchezeit"],
];
const verlauf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: VW, rows: [
  row([hdr("Zeit", VW[0]), hdr("Phase", VW[1]), hdr("Was die Klasse tut", VW[2]), hdr("Ansage / Gelenksatz (wörtlich)", VW[3]), hdr("Medien / Tafel", VW[4]), hdr("Warum", VW[5])]),
  ...V.map(([z, ph, kl, a, m, w]) => row([cell(p(t(z, { bold: true, color: NAVY }), { after: 0 }), VW[0], { fill: LIGHT }), cell(p(t(ph, { bold: true, color: RED }), { after: 0 }), VW[1], { fill: LIGHT }), cell(p(t(kl), { after: 0 }), VW[2]), cell(p(an(a), { after: 0 }), VW[3]), cell(p(t(m, { color: MUTED }), { after: 0 }), VW[4]), cell(p(t(w, { size: 18 }), { after: 0 }), VW[5])])),
] });

// Tafelbild
const TW = [3200, 8738, 3200];
const tafel = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: TW, rows: [
  row([cell(p(t("Heute", { bold: true, color: NAVY }), { after: 0 }), TW[0], { fill: LIGHT }), cell(p(t(D.TITEL, { font: "Cambria", bold: true, size: 22, color: NAVY }), { after: 0, align: AlignmentType.CENTER }), TW[1], { fill: LIGHT2 }), cell(p(t("Gruppen 21.12.", { bold: true, color: NAVY }), { after: 0 }), TW[2], { fill: LIGHT })]),
  row([
    cell([p(t("(Nennungen der SuS, z. B.)", { italics: true, color: MUTED, size: 18 })), ...["Baum, Lichter", "Geschenke, Wunschliste", "Familie, Essen", "Gottesdienst (manche)", "Lieder, Filme", "Ferien, Konsum"].map((x) => p(t("– " + x, { size: 19 }), { after: 20 }))], TW[0]),
    cell([
      p(t("Kernaussagen (entstehen beim Lesen):", { italics: true, color: MUTED, size: 18 }), { after: 40 }),
      ...D.KERN.map((k, i) => p([t("(" + (i + 1) + ") ", { bold: true, color: RED, size: 19 }), t(k, { size: 19 })], { after: 40, indent: { left: 360, hanging: 360 } })),
      p([t("Thema: ", { bold: true }), t("Wie das Bürgertum um 1800 aus den Werten der Aufklärung die häusliche Weihnachtsfeier entwickelte – und was davon bis heute geblieben ist.", { size: 19 })], { before: 60, after: 0 }),
    ], TW[1]),
    cell([...D.GRUPPEN.map((g) => p([t(g.nr + " ", { bold: true, color: RED, size: 19 }), t(g.titel + ": ", { size: 19 }), t("…, …, …", { color: MUTED, size: 19 })], { after: 40 })), p(t("je 3–4 · höchstens 4", { italics: true, color: MUTED, size: 18 }), { before: 40 })], TW[2]),
  ]),
] });

// Erwartungshorizont A2
const EW = [2600, 10538, 2000];
const ehA2 = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: EW, rows: [
  row([hdr("Wert", EW[0]), hdr("Beispiel und Erklärung (Erläuterung)", EW[1]), hdr("Beleg", EW[2])]),
  ...D.EH_A2.map(([k, e, s1, s2]) => row([cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), EW[0], { fill: LIGHT }), cell(p(t(e, { size: 19 }), { after: 0 }), EW[1]), cell(p(t(D.Z(s1, s2), { bold: true }), { after: 0 }), EW[2])])),
] });

const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 650, bottom: 550, left: 850, right: 850, footer: 300 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Tafelskript · Weihnachten um 1800 · Deutsch 11 · Seite ", PageNumber.CURRENT] })] })] }) },
    children: [
      p(t("Tafelskript: Klausurrückgabe, Vorträge und „Weihnachten um 1800“", { font: "Cambria", size: 34, bold: true, color: NAVY }), { after: 20 }),
      p(t("Deutsch 11 · Mo 14.12. · Doppelstunde (90 Min.) · 18 SuS · AVIVA", { color: MUTED, size: 19 }), { after: 120 }),
      kv([
        ["Schwerpunkt", [t("WISSEN", { bold: true, color: RED }), t(" (Teil 3) – wie das Bürgertum um 1800 Weihnachten feierte und welche Werte sich darin zeigen. Aufgaben und Besprechung prüfen nur das. Teil 1, 2 und 4 sind Rückgabe, Abschluss der Rallye und Organisation.")]],
        ["Ziele", [t("Teil 3: ", { bold: true }), t(D.ZIEL3 + "  "), t("Teil 4: ", { bold: true }), t(D.ZIEL4)]],
        ["Aufgaben", "A1: " + D.A1 + "  A2: " + D.A2 + "  " + D.ZUSATZ],
        ["Kein Zielcheck", "Entscheidung der Lehrkraft (13.12.): In dieser Stunde kein eigener Zielcheck. Die Besprechung von A2 mit Lösungsfolie prüft das Ziel; die Erörterung ist Zusatzaufgabe."],
        ["Mindestziel", "Klausurrückgabe, beide Vorträge, gemeinsames Lesen mit Kernaussagen, Operatoren, A1 und A2 mit Besprechung, Gruppenwahl mit Karten. Mit *: Puffer für die Recherche."],
        ["Material", "Klausuren · Bewertungsbögen Stadtwache, Arzt · Textblatt „" + D.TITEL + "“ (18×, 1 S., 33 Zeilen) · Auftragsblatt 21.12. (18×) · Gruppenkarten (5 × 1) · Zusatzquelle Schleiermacher (Gruppen 1 und 5) · Bewertungsbogen 21.12. · Präsentation (22 Folien) · Tablets · grüne Stifte"],
        ["Text", "Eigener Sachtext (5 Absätze); Zitate aus Schleiermachers „Die Weihnachtsfeier“ (1806) nach der ZUM-Zusammenfassung (S. Häcker, CC BY-SA 4.0). Fakten geprüft (u. a. Rübenzucker ab 1801 in Preußen, Weihnachtsbaum zuerst im städtischen Bürgertum)."],
        ["Beitrag zur Reihe", "Fortsetzung der Stunde vom 7.12.: Das Bürgertum ohne politische Macht lebt seine Werte (Familie, Bildung, Gefühl, Religion ohne Kirche) im Privaten – an Weihnachten sichtbar. Der 21.12. macht das anschaulich. Kohlhaas (Lektüre) beginnt im Januar."],
      ]),
      H1("Verlaufsplan"),
      p(t("Vor jedem Phasenwechsel die Verlaufsfolie zeigen (aktueller Schritt markiert) und den Gelenksatz sagen. Vor jeder Arbeitsphase das Aufgabenverständnis sichern. Oberstufe: keine „Fertig?“-Hinweise, kein Muster (Zusammenfassen und Erläutern sind bekannt; stattdessen Operatoren klären).", { italics: true, color: MUTED, size: 18 }), { after: 60 }),
      verlauf,
      H1("Teil 1: Klausurrückgabe (10 Min.)", { pb: true, before: 0 }),
      bul("Korrekturzeichen nach MBJS-Liste (zwei Folien): nicht vorlesen – die in dieser Klausur häufigsten Zeichen mündlich mit je einem Beispiel nennen."),
      bul("Austeilen, kurze Lesezeit. Fragen zur Bewertung einzeln nach der Stunde, nicht im Plenum."),
      bul([t("Ansage: ", { bold: true }), an("Klausuren weg – jetzt hören wir die letzten beiden Vorträge.")]),
      H1("Tafelbild (Endstand)"),
      tafel,
      H1("Operatoren klären (vor A1 und A2)", { pb: true, before: 0 }),
      bul("Erst fragen, dann die Folie aufdecken: „Was verlangt ‚zusammenfassen‘? Was ist der Unterschied zu ‚erläutern‘? Was muss beim ‚erörtern‘ am Ende stehen?“"),
      ...D.OPERATOREN.map((o) => bul([t(o.op + " (" + o.afb + "): ", { bold: true }), t(o.soll + ". "), t("Nicht: " + o.nicht + ".", { color: MUTED })])),
      H1("Erwartungshorizont"),
      H2("A1: Zusammenfassung (Beispiel)"),
      p(t(D.EH_A1, { size: 20 }), { align: AlignmentType.BOTH, after: 60 }),
      bul("Kriterien: Einleitungssatz nach TATTE vollständig (Textsorte: Sachtext · Autor: nach Sabine Häcker · Titel · Thema als ganzer Satz · Erscheinungsjahr 2026); alle fünf Absätze erfasst; eigene Worte; Präsens; verbundene Sätze statt Liste; keine Zitate, keine Wertung."),
      H2("A2: These erläutern – zwei der folgenden Beispiele"),
      ehA2,
      bul("Kriterium: Stelle mit Zeile UND Erklärung, wie sie die These stützt. Nur aufgezählte Beispiele erfüllen den Operator nicht."),
      H2("Zusatz: „" + D.THESE_E + "“ erörtern"),
      bul([t("Dafür: ", { bold: true }), t(D.EH_E.pro.map(([a, s1, s2]) => a + " (" + D.Z(s1, s2) + ")").join(" "))]),
      bul([t("Dagegen: ", { bold: true }), t(D.EH_E.contra.map(([a, s1, s2]) => a + " (" + D.Z(s1, s2) + ")").join(" "))]),
      bul([t("Urteil (Beispiel): ", { bold: true }), t(D.EH_E.urteil)]),
      H1("Teil 4: Gruppen für den 21.12. (20 Min.)"),
      bul("Themen an die Tafel (rechts), SuS tragen sich ein, höchstens 4 je Thema (18 SuS: dreimal 4, zweimal 3). Bei Gedränge kurz verhandeln lassen, sonst Los."),
      bul("Auftragsblatt an alle (Rahmen + Raster), Gruppenkarte je Gruppe (Leitfragen, „Konkret“, Suchbegriffe, Tabelle „Wer macht was?“). Gruppen 1 (Ablauf) und 5 (Lieder) bekommen zusätzlich die Schleiermacher-Zusammenfassung."),
      bul("Herumgehen: Hat jede Person einen eigenen Teil (Einzelnote)? Essensgruppe: Rezept und Zutatenliste? Tanz und Lied: Musik bzw. Text? Spiele: Regeln kurz und klar?"),
      bul("Bewertung am 21.12. mit dem Bewertungsbogen (eine Seite quer, alle Gruppen): je Person 4 × 10 Punkte, Rückfrage zum eigenen Teil."),
      H1("Reserve und Zeit"),
      bul("Vorträge dauern länger: Kernaussagen beim Lesen knapper (Lehrkraft fasst Absatz 4 und 5 selbst zusammen); Besprechung nur je ein Beispiel."),
      bul("Teil 4 mindestens: Wahl und Karten austeilen – die Recherche geht am Do 17.12. weiter."),
      H1("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"),
      bul([t("AVIVA: ", { bold: true }), t("A – Überblick mit vier Teilen und je einem Ziel; V – Vorstellungen von heute als Kontrastfolie, Anknüpfen an die Bürgertum-Stunde; I – gemeinsames Lesen mit Kernaussagen, Operatoren klären; V – A1 und A2 schriftlich; A – Besprechung am Operator mit Lösungsfolie.")]),
      bul([t("Rückmeldungen der Lehrkraft (13.12.): ", { bold: true }), t("ein Text für alle, gemeinsam gelesen; vor den Aufgaben klären, was der Operator verlangt; keine versteckten W-Fragen (These als Gegenstand); kein Zielcheck, Erörterung als Zusatz; Klausurrückgabe 10 Minuten.")]),
      bul([t("Rückmeldung der Mentorin (7.12.): ", { bold: true }), t("Text nicht vereinfacht und gemeinsam gelesen; Thema und Kernaussagen von den SuS; Zusammenfassung schrittweise gemeinsam vorbereitet; Operatoren aus allen Anforderungsbereichen; hoher Schreibanteil; knappe Zeiten; keine „Fertig?“-Hinweise; Methodenwechsel.")]),
      bul([t("Feedback der Ausbilderin (6.12.): ", { bold: true }), t("ein Schwerpunkt (Wissen) für Ziel und Aufgaben; Verlaufsfolien bei echten Phasenwechseln mit Gelenksatz; Aufgabenverständnis vor jeder Arbeitsphase; eine Erarbeitungsphase im inhaltlichen Teil.")]),
      bul([t("DI: ", { bold: true }), t("Ziel und Relevanz zu Beginn; Ich (Operatoren erklären), Wir (gemeinsam lesen, Kernaussagen), Ihr (A1, A2); Rückmeldung über Vorlesen, Prüfung am Operator und Lösungsfolie.")]),
      bul([t("Differenzierung: ", { bold: true }), t("Kernaussagen an der Tafel als Stütze für A1; Zusatz (Erörterung, AFB III) für Schnelle; im Gruppenauftrag Leitfragen unterschiedlicher Schwierigkeit.")]),
      bul([t("Beobachtungsschwerpunkte: ", { bold: true }), t("Gelingen die Kernaussagen beim Lesen ohne Hilfe? Hilft die Operator-Klärung (Erläuterungen mit Erklärung statt Aufzählung)? Schreiben die SuS A1 in eigenen Worten oder schreiben sie die Tafel ab? Reicht die Zeit für die Gruppenwahl?")]),
      p(t(D.QUELLE, { color: MUTED, size: 17, italics: true }), { before: 140, after: 0 }),
    ],
  }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Weihnachten_1800/Tafelskript_Weihnachten_1800.docx", b));
