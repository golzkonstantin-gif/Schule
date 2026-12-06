// Tafelskript Mo 7.12. (Doppelstunde): Vorträge + Bürgertum im 18. Jahrhundert – Schwerpunkt WISSEN
const fs = require("fs");
const D = require("./daten_buergertum");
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
const bul = (runs) => p([t("•  ", { bold: true, color: NAVY }), ...(Array.isArray(runs) ? runs : [t(runs)])], { indent: { left: 300, hanging: 200 }, after: 30 });
const an = (x) => t("„" + x + "“", { italics: true, color: "2B3550" });
const AVQ = "Aufgabenverständnis: „Was macht ihr als Erstes? Was steht am Ende im Heft?“ – Rückfragen klären, dann starten.";

const kv = (rows, kw = 2600) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [kw, W - kw], rows: rows.map(([k, v]) => row([cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), kw, { fill: LIGHT }), cell(p(Array.isArray(v) ? v : t(v), { after: 0 }), W - kw)])) });

// Verlaufsplan: [Zeit, Phase, Klasse, Ansage/Gelenksatz, Medien, Warum]
const VW = [850, 1500, 3600, 4300, 2100, 2788];
const V = [
  ["0–4", "A  Ankommen", "hören zu", "Heute zwei Teile: Wir schließen die Rallye ab – danach geht es um das Bürgertum.", "Folien 1–2; Seitentafel: Ziel, Ablauf", "Transparenz: je ein Ziel pro Teil"],
  ["4–20", "Teil 1  Vorträge", "zwei Paare tragen vor; alle anderen notieren „anders als heute“", "Wir schließen heute die Rallye ab. … (Folie 3) – nach jedem Vortrag: eine Inhalts- und eine Quellenfrage an jeden.", "Folien 3–4; Bewertungsbögen Stadtwache, Arzt", "Bewertung nach Raster; Nachfragen sichern Verständnis und Quellen"],
  ["20–22", "Hinweis Lektüre", "notieren die Ausgabe", "Ab Do 17.12. braucht jeder ein eigenes Buch … Bitte noch nicht vorauslesen.", "Folie 5", "Organisation, damit am 17.12. alle das Buch haben"],
  ["22–27", "V  Vorwissen", "ordnen Rallye-Rollen in Adel / ? / Volk ein (Gespräch, Stichproben)", "Ihr habt Richter, Kaufleute, Lehrer, Ärzte und Soldaten vorgestellt. Viele davon waren weder Adlige noch einfache Leute. Wie nennt man diese Gruppe?", "Folien 6–7; Tafel: Pyramide, Mitte „Bürgertum“", "Anknüpfen an die Rallye; Strittiges (Stadtwache, Soldat) bewusst offen lassen – der Text klärt es"],
  ["27–42", "I/V  Text und Fragen", "lesen allein; formulieren 5 Fragen (mind. 1 je Abschnitt), lassen Platz für Antworten", "Ob eure Einordnung stimmt, klärt jetzt ein Text. Ihr lest ihn allein und stellt ihm Fragen. Am Ende stehen fünf Fragen in eurem Heft. – " + AVQ, "Folien 8–9; AB Text", "Erarbeitung allein (Klassenregel); Fragen formulieren zwingt zum Verstehen; Muster gibt Frageanfänge vor"],
  ["42–54", "V  Partnertausch", "beantworten die Fragen des Partners mit Zeile; prüfen zurück mit Grün", "Eure Fragen sind fertig. Jetzt prüft ihr, ob sie funktionieren: Euer Partner beantwortet sie – mit Zeile. – " + AVQ, "Folien 10–11; Heft", "Partnerarbeit hier zielführend: echte Rückmeldung auf die eigenen Fragen; Lehrkraft merkt gute Fragen für die Tafel vor"],
  ["54–72", "A  Sicherung", "suchen zu jeder Tafel-Frage die Zeile; einer antwortet; alle ergänzen mit Grün", "Jetzt sammeln wir eure besten Fragen. Ich schreibe sie an die Tafel, wir beantworten sie gemeinsam – und jede Antwort braucht eine Zeile als Beleg.", "Folien 12–13; Tafel: drei Spalten", "alle aktiv (erst jeder sucht, dann Stichprobe); Belegpflicht hält am Text"],
  ["72–84", "A  Zielcheck", "ordnen allein die eigene Rallye-Rolle ein, nennen einen Wert, beantworten die Abschlussfrage; vergleichen mit Lösungsfolie", "Ihr wisst jetzt, wer zum Bürgertum gehörte, was es auszeichnete und warum es kaum Macht hatte. Zum Schluss prüft ihr das an eurer eigenen Rolle. – " + AVQ, "Folien 14–16; Heft", "prüft genau das Ziel (Wer – Werte – Macht), rein inhaltlich"],
  ["*84–90", "Ausblick", "hören zu", "Der Staat reformiert sich: Bekommen die Bürger endlich mehr Rechte?", "Folie 17", "Brücke zu Do 10.12. (Reformen)"],
];
const verlauf = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: VW, rows: [
  row([hdr("Zeit", VW[0]), hdr("Phase", VW[1]), hdr("Was die Klasse tut", VW[2]), hdr("Ansage / Gelenksatz (wörtlich)", VW[3]), hdr("Medien / Tafel", VW[4]), hdr("Warum", VW[5])]),
  ...V.map(([z, ph, kl, a, m, w]) => row([cell(p(t(z, { bold: true, color: NAVY }), { after: 0 }), VW[0], { fill: LIGHT }), cell(p(t(ph, { bold: true, color: RED }), { after: 0 }), VW[1], { fill: LIGHT }), cell(p(t(kl), { after: 0 }), VW[2]), cell(p(an(a), { after: 0 }), VW[3]), cell(p(t(m, { color: MUTED }), { after: 0 }), VW[4]), cell(p(t(w, { size: 18 }), { after: 0 }), VW[5])])),
] });

// Tafelbild
const TW = [Math.floor(W / 3), Math.floor(W / 3), W - 2 * Math.floor(W / 3)];
const spalte = (nr) => D.EH_FRAGEN.filter((f) => f[0] === nr).slice(0, 2).map(([, f, a, s1, s2]) => [p(t(f, { bold: true, size: 19 }), { after: 20 }), p(t("→ " + a + " (" + D.Z(s1, s2) + ")", { size: 19 }), { after: 80 })]).flat();
const tafel = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: TW, rows: [
  row([cell(p(t("Das Bürgertum im 18. Jahrhundert – zwischen Adel und Volk", { font: "Cambria", bold: true, size: 24, color: NAVY }), { after: 0, align: AlignmentType.CENTER }), W, { span: 3, fill: LIGHT2 })]),
  row([cell(p(t("Wer?", { bold: true, color: NAVY }), { after: 0 }), TW[0], { fill: LIGHT }), cell(p(t("Welche Werte?", { bold: true, color: NAVY }), { after: 0 }), TW[1], { fill: GOLDL }), cell(p(t("Welche Macht?", { bold: true, color: NAVY }), { after: 0 }), TW[2], { fill: LIGHT })]),
  row([cell(spalte("1"), TW[0]), cell(spalte("2"), TW[1]), cell(spalte("3"), TW[2])]),
] });

// Erwartungshorizont Fragen
const EW = [700, 5200, 7038, 2200];
const ehF = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: EW, rows: [
  row([hdr("Abschn.", EW[0]), hdr("mögliche Frage", EW[1]), hdr("Antwort", EW[2]), hdr("Beleg", EW[3])]),
  ...D.EH_FRAGEN.map(([a, f, ant, s1, s2]) => row([cell(p(t(a, { bold: true, color: NAVY }), { after: 0, align: AlignmentType.CENTER }), EW[0], { fill: LIGHT }), cell(p(t(f), { after: 0 }), EW[1]), cell(p(t(ant), { after: 0 }), EW[2]), cell(p(t(D.Z(s1, s2), { bold: true }), { after: 0 }), EW[3])])),
] });
// Rollen
const RW = [3200, 2400, 7338, 2200];
const ehR = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: RW, rows: [
  row([hdr("Rolle (Rallye)", RW[0]), hdr("Einordnung", RW[1]), hdr("Begründung", RW[2]), hdr("Beleg", RW[3])]),
  ...D.ROLLEN.map(([r, e, b, s]) => row([cell(p(t(r, { bold: true, color: NAVY }), { after: 0 }), RW[0], { fill: LIGHT }), cell(p(t(e, { bold: true, color: e === "Bürgertum" ? GREEN : (e.startsWith("nicht") ? RED : "9A5B00") }), { after: 0 }), RW[1]), cell(p(t(b), { after: 0 }), RW[2]), cell(p(t(D.Z(s)), { after: 0 }), RW[3])])),
] });

const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 650, bottom: 550, left: 850, right: 850, footer: 300 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Tafelskript · Bürgertum · Deutsch 11 · Seite ", PageNumber.CURRENT] })] })] }) },
    children: [
      p(t("Tafelskript: Vorträge und „Das Bürgertum im 18. Jahrhundert“", { font: "Cambria", size: 34, bold: true, color: NAVY }), { after: 20 }),
      p(t("Deutsch 11 · Mo 7.12. · Doppelstunde (90 Min.) · AVIVA", { color: MUTED, size: 19 }), { after: 120 }),
      kv([
        ["Schwerpunkt", [t("WISSEN", { bold: true, color: RED }), t(" – wer zum Bürgertum gehörte, welche Werte es vertrat, warum es kaum politische Macht hatte. Ziel, Aufgaben und Zielcheck prüfen nur das.")]],
        ["Ziel Teil 2", [t(D.ZIEL2, { bold: true })]],
        ["Prüfaufgabe", "Zielcheck: eigene Rallye-Rolle einordnen (mit Zeile), einen bürgerlichen Wert nennen, Abschlussfrage zur Macht."],
        ["Mindestziel", "Vorträge, Text mit 5 Fragen, Sicherung (mind. eine Frage je Spalte), Zielcheck. Mit *: Ausblick."],
        ["Material", "Bewertungsbögen Stadtwache und Arzt · AB „Das Bürgertum im 18. Jahrhundert“ (22×, vereinfachter Text nach Scherpe, 35 Zeilen) · Präsentation (17 Folien) · Hefte, grüne Stifte"],
        ["Beitrag zur Reihe", "Kohlhaas ist Bürger (Rosshändler) und steht einem Junker gegenüber: Bürgerliche Werte (Redlichkeit, Pflicht) ohne politische Macht sind der Hintergrund der Leitfrage „Was tun, wenn das Recht versagt?“. Do 10.12.: Reformen."],
      ]),
      H1("Verlaufsplan"),
      p(t("Vor jeder Phase die Verlaufsfolie zeigen (aktueller Schritt markiert) und den Gelenksatz sagen. Vor jeder Arbeitsphase das Aufgabenverständnis sichern.", { italics: true, color: MUTED, size: 18 }), { after: 60 }),
      verlauf,
      H1("Tafelbild (Endstand)", { pb: true, before: 0 }),
      p(t("Links oben als Einstieg: Pyramide Adel – Bürgertum – einfaches Volk. Darunter drei Spalten; die Fragen stammen aus den Heften der Klasse – die Beispiele zeigen den Endstand mit je zwei Fragen.", { color: MUTED, size: 18 }), { after: 60 }),
      tafel,
      H1("Erwartungshorizont: mögliche Fragen der Klasse"),
      ehF,
      H1("Erwartungshorizont: Rallye-Rollen und Bürgerlichkeit (Zielcheck)", { pb: true, before: 0 }),
      ehR,
      p(t("Andere Einordnungen sind richtig, wenn sie mit einer passenden Zeile begründet sind (z. B. Stadtwache als Bürger, wenn sie Bürgerrecht hat). Abschlussfrage: Über Staat und Recht bestimmten Fürsten und Adel; Bürger hatten keine öffentlichen Ämter und keinen Anspruch auf Macht (" + D.Z("Politisch hatte das Bürgertum", "politische Macht") + ") – Geld änderte daran nichts.", { size: 19 }), { before: 80 }),
      H1("Reserve und Zeit"),
      bul("Vorträge dauern länger: Partnertausch auf 8 Minuten kürzen (nur 3 Fragen tauschen)."),
      bul("Sicherung: mindestens eine Frage je Spalte; weitere nur mündlich. Der Zielcheck wird nie gestrichen."),
      bul("Wer früher fertig ist: eine sechste Frage zu Abschnitt 3 (Macht) formulieren."),
      H1("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"),
      bul([t("Feedback der Ausbilderin (6.12.): ", { bold: true }), t("ein Schwerpunkt (Wissen) für Ziel, Aufgaben und Zielcheck; Verlaufsfolie mit markiertem Schritt vor jeder Phase und Gelenksätze im Wortlaut; Aufgabenverständnis vor jeder Arbeitsphase; weniger Stoff (Text vereinfacht und auf 35 Zeilen gekürzt).")]),
      bul([t("DI: ", { bold: true }), t("Muster mit Frageanfängen (Ich), Partnertausch als angeleitete Übung (Wir/Ihr), gemeinsame Sicherung mit Belegpflicht, Zielcheck allein mit Lösungsfolie.")]),
      bul([t("Differenzierung: ", { bold: true }), t("Wortleiste; Frageanfänge im Muster; Erweiterung für Schnelle (Frage zur Macht); Zielcheck an der eigenen Rolle (individueller Zugang).")]),
      bul([t("Beobachtungsschwerpunkte: ", { bold: true }), t("Gelingen Fragen, auf die der Text antwortet? Nennen die SuS die Zeile von selbst? Reicht die Zeit nach den Vorträgen? Können alle ihre Rolle begründet einordnen?")]),
      p(t("Hinweis: Der Text ist eine eigene, vereinfachte Fassung nach K. R. Scherpe (Unterrichtsmodell, Baustein 2, AB 2), kein Originalwortlaut.", { color: MUTED, size: 17, italics: true }), { before: 140, after: 0 }),
    ],
  }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Buergertum/Tafelskript_Buergertum.docx", b));
