// Tafelskript Mo 14.12. (Doppelstunde): Klausurrückgabe – Vorträge – Weihnachten um 1800 (Schwerpunkt WISSEN) – Gruppenauftrag 21.12.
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
const G = D.VERLAUF;
const V = [
  ["0–3", "A  Ankommen", "hören zu", "Heute vier Teile: Klausuren, die letzten Vorträge, Weihnachten um 1800 – und ihr wählt euer Thema für den 21.12.", "Folien 1–2; Seitentafel: Ziele, Ablauf", "Transparenz: je ein Ziel pro Teil"],
  ["3–15", "Teil 1  Klausuren", "lesen die Korrekturzeichen mit; lesen ihre Klausur (5 Min.)", "Ihr bekommt heute eure Klausuren zurück. Damit ihr eure Korrektur lesen könnt, schauen wir zuerst auf die Korrekturzeichen.", "Folien 3–5; Klausuren", "Zeichen vor dem Austeilen klären, sonst liest niemand mit; Einzelgespräche nach der Stunde"],
  ["15–35", "Teil 2  Vorträge", "zwei Paare tragen vor; alle notieren „anders als heute“", "Klausuren sind weggepackt. Jetzt schließen wir die Rallye ab … Achtet darauf, was um 1790 anders war als heute – das brauchen wir gleich wieder.", "Folien 6–7; Bewertungsbögen Stadtwache, Arzt", "Abschluss der Rallye; „anders als heute“ bereitet den Vergleich in Teil 3 vor; Hinweis: Kohlhaas ab Januar"],
  ["35–40", "V  Vorwissen", "notieren 3 Dinge (heute); Nennungen an die Tafel; lesen Z. 1–12 mit; nennen das Thema", "Die Rallye ist abgeschlossen … Jetzt schauen wir, wie dieses Bürgertum ein Fest feierte, das wir alle kennen. – Worum geht es in dem Buch?", "Folien 8–10; Textblatt; Tafel links „heute“", "Thema von den SuS nennen lassen (Mentorin); eigene Vorstellungen als Kontrastfolie"],
  ["40–52", "I/V  Reihenarbeit", "lesen allein den Abschnitt ihrer Reihe; fassen zusammen; erläutern die These an zwei Stellen", "Wir kennen jetzt das Thema und die Figuren. Jede Reihe erschließt einen Teil der Feier. Am Ende stehen im Heft eure Zusammenfassung und zwei Belege zu einer These. – " + AVQ, "Folien 11–12; Textblatt, Heft", "Text in Teilen nach Reihen (Mentorin); Operatoren mit Gegenstand (These) statt versteckter W-Frage; hoher Schreibanteil"],
  ["52–62", "V/A  Sicherung", "Reihen tragen vor (eine/r fasst zusammen, eine/r ergänzt); alle notieren Stichpunkte zu den anderen Abschnitten; Belege an die Tafel", "Jede Reihe kennt jetzt ihren Teil. Jetzt setzen wir die Feier zusammen: Die Reihen tragen vor, alle notieren mit. Danach vergleicht ihr die Feier um 1800 mit eurem Weihnachten.", "Folien 13–14; Tafel Mitte", "Gesamtzusammenfassung schrittweise gemeinsam; Auftrag für alle (Stichpunkte); These am Ende differenzieren: Religion ja, Kirche nein"],
  ["62–70", "A  Zielcheck", "schreiben allein einen Vergleichsabsatz; kontrollieren mit Lösungsfolie, verbessern mit Grün", "Ihr schreibt jetzt allein: Vergleicht die Feier bei Schleiermacher mit eurem Weihnachten – zwei Gesichtspunkte, ein Absatz. – " + AVQ, "Folien 15–16; Heft", "prüft genau das Ziel (Feier um 1800 kennen und mit heute vergleichen); Lehrkraft geht herum"],
  ["70–85", "Teil 4  Gruppen", "wählen ein Thema (Namen an die Tafel); lesen die Gruppenkarte; verteilen die Teile; beginnen die Recherche", "Ihr wisst jetzt, wie das Bürgertum um 1800 feierte. Am 21.12. zeigt ihr das ganz konkret … Heute wählt ihr euer Thema und plant, wer was macht. – Aufgabenverständnis: „Was macht ihr als Erstes? Was steht am Ende auf eurer Karte?“", "Folien 17–21; Auftragsblatt (18×), Gruppenkarten (je 1), Tablets; Tafel rechts: Gruppen", "Wahl stärkt die Motivation; Rahmen und Raster vorab (Klassenregel); „Wer macht was?“ sichert die Einzelnote"],
  ["*85–90", "Puffer", "recherchieren weiter", "Notiert, was ihr bis Donnerstag mitbringt.", "Tablets", "Do 17.12. folgt weitere Recherchezeit"],
];
const verlauf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: VW, rows: [
  row([hdr("Zeit", VW[0]), hdr("Phase", VW[1]), hdr("Was die Klasse tut", VW[2]), hdr("Ansage / Gelenksatz (wörtlich)", VW[3]), hdr("Medien / Tafel", VW[4]), hdr("Warum", VW[5])]),
  ...V.map(([z, ph, kl, a, m, w]) => row([cell(p(t(z, { bold: true, color: NAVY }), { after: 0 }), VW[0], { fill: LIGHT }), cell(p(t(ph, { bold: true, color: RED }), { after: 0 }), VW[1], { fill: LIGHT }), cell(p(t(kl), { after: 0 }), VW[2]), cell(p(an(a), { after: 0 }), VW[3]), cell(p(t(m, { color: MUTED }), { after: 0 }), VW[4]), cell(p(t(w, { size: 18 }), { after: 0 }), VW[5])])),
] });

// Tafelbild
const TW = [3400, 8338, 3400];
const belegZeilen = (e) => e.belege.slice(0, 2).map(([b, s1, s2]) => p(t("• " + b + " (" + D.Z(s1, s2) + ")", { size: 18 }), { after: 30 }));
const tafel = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: TW, rows: [
  row([cell(p(t("Heute", { bold: true, color: NAVY }), { after: 0 }), TW[0], { fill: LIGHT }), cell(p(t("Weihnachten um 1800 – Schleiermacher, „Die Weihnachtsfeier“ (1806)", { font: "Cambria", bold: true, size: 22, color: NAVY }), { after: 0, align: AlignmentType.CENTER }), TW[1], { fill: LIGHT2 }), cell(p(t("Gruppen 21.12.", { bold: true, color: NAVY }), { after: 0 }), TW[2], { fill: LIGHT })]),
  row([
    cell([p(t("(Nennungen der SuS, z. B.)", { italics: true, color: MUTED, size: 18 })), ...["Baum, Lichter", "Geschenke, Wunschliste", "Familie, Essen", "Gottesdienst (manche)", "Lieder, Filme", "Ferien, Konsum"].map((x) => p(t("– " + x, { size: 19 }), { after: 20 }))], TW[0]),
    cell([
      p([t("Thema: ", { bold: true }), t("Um 1800 entsteht die häusliche Weihnachtsfeier des Bildungsbürgertums; Schleiermacher zeigt sie im Gespräch unter Freunden und prägt, wie bis heute gefeiert wird.", { size: 19 })], { after: 60 }),
      p([t("These: ", { bold: true, color: "9A5B00" }), t(D.THESE, { size: 19 })], { after: 60 }),
      ...D.EH.flatMap((e) => [p(t("Reihe " + e.reihe, { bold: true, color: RED, size: 19 }), { after: 10 }), ...belegZeilen(e)]),
      p([t("Fazit: ", { bold: true, color: GREEN }), t("Religion ja – Kirche nein: gefeiert wird zu Hause, mit Gefühl, Geschenken und Musik statt Gottesdienst und Lehre.", { size: 19 })], { before: 40, after: 0 }),
    ], TW[1]),
    cell([...D.GRUPPEN.map((g) => p([t(g.nr + " ", { bold: true, color: RED, size: 19 }), t(g.titel + ": ", { size: 19 }), t("…, …, …", { color: MUTED, size: 19 })], { after: 40 })), p(t("je 3–4 · höchstens 4", { italics: true, color: MUTED, size: 18 }), { before: 40 })], TW[2]),
  ]),
] });

// Erwartungshorizont
const EW = [900, 6200, 6038, 2000];
const eh = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: EW, rows: [
  row([hdr("Reihe", EW[0]), hdr("Zusammenfassung (Beispiel, 3–4 Sätze)", EW[1]), hdr("These erläutern: Stelle und Erklärung", EW[2]), hdr("Beleg", EW[3])]),
  ...D.EH.map((e) => row([
    cell([p(t(String(e.reihe), { bold: true, color: RED, size: 26 }), { after: 10, align: AlignmentType.CENTER }), p(t(D.bereich(e.reihe), { size: 16, color: MUTED }), { after: 0, align: AlignmentType.CENTER })], EW[0], { fill: LIGHT }),
    cell(p(t(e.summe, { size: 19 }), { after: 0, align: AlignmentType.BOTH }), EW[1]),
    cell([...e.belege.map(([b]) => p(t("• " + b, { size: 19 }), { after: 30 })), p([t("Zusatz (Einschränkung): ", { bold: true, size: 18, color: "9A5B00" }), t(e.gegen, { size: 18 })], { before: 40, after: 0 })], EW[2]),
    cell(e.belege.map(([, s1, s2]) => p(t(D.Z(s1, s2), { bold: true, size: 19 }), { after: 30 })), EW[3]),
  ])),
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
        ["Schwerpunkt", [t("WISSEN", { bold: true, color: RED }), t(" (Teil 3) – wie das Bildungsbürgertum um 1800 Weihnachten feierte und was sich davon bis heute erhalten oder verändert hat. Ziel, Aufgaben und Zielcheck prüfen nur das. Teil 1, 2 und 4 sind Rückgabe, Abschluss der Rallye und Organisation.")]],
        ["Ziele", [t("Teil 3: ", { bold: true }), t(D.ZIEL3 + "  "), t("Teil 4: ", { bold: true }), t(D.ZIEL4)]],
        ["Prüfaufgabe", D.ZIELCHECK + " (Zusatz, AFB III: " + D.ZUSATZ_AFB3 + ")"],
        ["Mindestziel", "Klausurrückgabe, beide Vorträge, Reihenarbeit, Sicherung (mind. ein Beleg je Reihe), Zielcheck, Gruppenwahl mit Karten. Mit *: Puffer für die Recherche."],
        ["Material", "Klausuren · Bewertungsbögen Stadtwache, Arzt · Textblatt „Die Weihnachtsfeier“ (18×, 3 S., 106 Zeilen) · Auftragsblatt 21.12. (18×) · Gruppenkarten (5 × 1) · Bewertungsbogen 21.12. · Präsentation (21 Folien) · Tablets · grüne Stifte"],
        ["Text", "Zusammenfassung von Schleiermachers „Die Weihnachtsfeier“ (1806) aus ZUM-Unterrichten (S. Häcker, CC BY-SA 4.0), nicht vereinfacht, nur berichtigt (Seitenangaben, Fußnoten, Tippfehler). Abschnitte etwa gleich lang (Reihe 1: " + D.bereich(1) + ", Reihe 2: " + D.bereich(2) + ", Reihe 3: " + D.bereich(3) + ")."],
        ["Beitrag zur Reihe", "Fortsetzung der Stunde vom 7.12.: Das Bürgertum ohne politische Macht lebt seine Werte (Familie, Bildung, Gefühl, Religion ohne Kirche) im Privaten – an Weihnachten sichtbar. Der 21.12. macht das anschaulich. Kohlhaas (Lektüre) beginnt im Januar."],
      ]),
      H1("Verlaufsplan"),
      p(t("Vor jedem Phasenwechsel die Verlaufsfolie zeigen (aktueller Schritt markiert) und den Gelenksatz sagen. Vor jeder Arbeitsphase das Aufgabenverständnis sichern. Oberstufe: keine „Fertig?“-Hinweise, kein Muster (Zusammenfassen ist bekannt).", { italics: true, color: MUTED, size: 18 }), { after: 60 }),
      verlauf,
      H1("Teil 1: Klausurrückgabe", { pb: true, before: 0 }),
      bul("Korrekturzeichen nach MBJS-Liste (zwei Folien): Inhalt/Argumentation und Sprache/Form. Nicht vorlesen – die in dieser Klausur häufigsten Zeichen mündlich mit je einem Beispiel nennen."),
      bul("Austeilen, 5 Minuten Lesezeit. Fragen zur Bewertung einzeln nach der Stunde, nicht im Plenum."),
      bul([t("Ansage: ", { bold: true }), an("Klausuren weg – jetzt hören wir die letzten beiden Vorträge.")]),
      H1("Tafelbild (Endstand)"),
      tafel,
      H1("Erwartungshorizont Reihenarbeit", { pb: true, before: 0 }),
      eh,
      H2("Zielcheck: Erwartung"),
      bul("Zwei Gesichtspunkte; je Gesichtspunkt wird klar gesagt, ob es eine Gemeinsamkeit oder einen Unterschied gibt, und die Feier um 1800 wird mit dem Text belegt (Zeile oder genaue Stelle)."),
      bul([t("Beispiel: ", { bold: true }), t("Wie bei Schleiermacher ist Weihnachten heute in vielen Familien vor allem ein Fest zu Hause; die Kirche spielt bei der Feier selbst keine Rolle (" + D.Z("Der freundliche Saal", "die Feier auszurichten") + "). Anders ist der Blick auf die Geschenke: Bei Schleiermacher zählt die Absicht zu erfreuen (" + D.Z("Der Wert der Geschenke", "Absicht zu erfreuen darin liegt") + "), heute oft Wunschliste und Preis. Die Figuren verstehen die Freude als religiöses Gefühl (" + D.Z("Agnes bestätigt") + "), für viele ist Weihnachten heute ein Familienfest ohne Glauben.")]),
      bul("Weitere Gesichtspunkte: Musik (Hausmusik, Klavier – heute Playlist/Konzert), Rollen von Frau und Mann (Frauen als „Seele“ des Festes), Kinder (liebevolle Erziehung, Mädchen bekommen Bildung)."),
      H2("Zusatz (AFB III): „Unser heutiges Weihnachten wurde um 1800 erfunden.“"),
      bul([t("Dafür: ", { bold: true }), t("häusliche Feier im Familienkreis, Bescherung am Gabentisch, Geschenke als persönliche Zuwendung, Weihnachtsbaum zuerst im städtischen Bürgertum; Schleiermachers Buch prägte die Feier (" + D.Z("Sein Buch prägte") + ").")]),
      bul([t("Dagegen: ", { bold: true }), t("Das christliche Fest, Krippe und viele Lieder (z. B. „Vom Himmel hoch“, 1535) sind älter; Bräuche wie die Weihnachtsknechte stammen aus der Volkskultur; Weihnachtsmann, Konsum und Medien kamen später.")]),
      bul([t("Fazit: ", { bold: true }), t("Nicht das Fest, aber seine bürgerliche Form als Familienfest entstand um 1800.")]),
      H1("Teil 4: Gruppen für den 21.12."),
      bul("Themen an die Tafel (rechts), SuS tragen sich ein, höchstens 4 je Thema (18 SuS: dreimal 4, zweimal 3). Bei Gedränge kurz verhandeln lassen, sonst Los."),
      bul("Auftragsblatt an alle (Rahmen + Raster), Gruppenkarte je Gruppe (Leitfragen, „Konkret“, Suchbegriffe, Tabelle „Wer macht was?“)."),
      bul("Herumgehen: Hat jede Person einen eigenen Teil (Einzelnote)? Essensgruppe: Rezept und Zutatenliste? Tanz und Lied: Musik bzw. Text? Spiele: Regeln kurz und klar?"),
      bul("Bewertung am 21.12. mit dem Bewertungsbogen (eine Seite quer, alle Gruppen): je Person 4 × 10 Punkte, Rückfrage zum eigenen Teil."),
      H1("Reserve und Zeit"),
      bul("Vorträge oder Klausurrückgabe dauern länger: Sicherung kürzen (je Reihe eine Zusammenfassung, Belege nur mündlich). Der Zielcheck wird nicht gestrichen."),
      bul("Teil 4 mindestens: Wahl und Karten austeilen – die Recherche geht am Do 17.12. weiter."),
      bul("Wer in der Reihenarbeit früher fertig ist: Zusatz (Einschränkung der These)."),
      H1("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"),
      bul([t("AVIVA: ", { bold: true }), t("A – Überblick mit vier Teilen und je einem Ziel; V – Vorstellungen von heute als Kontrastfolie, Anknüpfen an die Bürgertum-Stunde; I – Text in drei Teilen nach Reihen; V – Zusammenfassen und These erläutern (schriftlich); A – Zielcheck „vergleichen“ mit Lösungsfolie.")]),
      bul([t("Rückmeldung der Mentorin (7.12.): ", { bold: true }), t("Text nicht vereinfacht und gemeinsam in Teilen erschlossen; Thema erfragt; Operatoren mit Gegenstand (zusammenfassen, erläutern einer These, vergleichen, erörtern) – keine versteckten W-Fragen (Rückmeldung 13.12.); hoher Schreibanteil; Gesamtzusammenfassung schrittweise gemeinsam; mehr Stoff, knappe Zeiten; keine „Fertig?“-Hinweise; Methodenwechsel (Plenum, Einzelarbeit, Reihen, Gruppen).")]),
      bul([t("Feedback der Ausbilderin (6.12.): ", { bold: true }), t("ein Schwerpunkt (Wissen) für Ziel, Aufgaben und Zielcheck; Verlaufsfolien bei echten Phasenwechseln mit Gelenksatz; Aufgabenverständnis vor jeder Arbeitsphase; höchstens eine Erarbeitungsphase im inhaltlichen Teil.")]),
      bul([t("DI: ", { bold: true }), t("Ziel und Relevanz zu Beginn; Ich (Vorspann gemeinsam, Thema), Wir (Sicherung mit Belegen), Ihr (Reihenarbeit, Zielcheck); Rückmeldung über Lösungsfolie und Herumgehen.")]),
      bul([t("Differenzierung: ", { bold: true }), t("Zusatz in der Reihenarbeit (These einschränken) und im Zielcheck (Erörterung, AFB III); Gesichtspunkte im Zielcheck frei wählbar; im Gruppenauftrag Leitfragen unterschiedlicher Schwierigkeit.")]),
      bul([t("Beobachtungsschwerpunkte: ", { bold: true }), t("Gelingen die Zusammenfassungen ohne Muster? Erläutern die SuS die These (Stelle + Zeile + Erklärung) oder zitieren sie nur? Enthält der Zielcheck einen echten Vergleich? Reicht die Zeit für die Gruppenwahl? Wirken die Reihenteile gleich schwer?")]),
      p(t(D.QUELLE, { color: MUTED, size: 17, italics: true }), { before: 140, after: 0 }),
    ],
  }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Weihnachten_1800/Tafelskript_Weihnachten_1800.docx", b));
