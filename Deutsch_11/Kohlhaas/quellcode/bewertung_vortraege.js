// Bewertungsraster Vorträge Internetrallye „Frankfurt (Oder) um 1790“ – noch offene Rollen (Mo 7.12.)
// Seite 1: Kriterien (je 10 Punkte: Inhalt, Sprache, Flüssigkeit, Interaktion) + Regel für die Nachfragen
// Seiten 2–6: Bewertungsbogen je Rolle mit vorbereiteten Verständnis- und Quellenfragen (Erwartung für die Lehrkraft)
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, ImageRun, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", RED = "D9534F", GOLD = "E8A33D", GOLDL = "FDF3E3", GREEN = "2E9E6B", GREENL = "EEF7F1";
const W = 10206;
const ICON = (n, s = 22) => new ImageRun({ type: "png", data: fs.readFileSync(`icons/${n}.png`), transformation: { width: s, height: s } });
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 40, line: o.line ?? 245, lineRule: LineRuleType.AUTO } });
const ln = (c = "B9C6E8") => ({ style: BorderStyle.SINGLE, size: 6, color: c });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const all = (b) => ({ top: b, bottom: b, left: b, right: b });
const cell = (children, w, o = {}) => new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.borders || all(ln()), verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 60, bottom: o.mb ?? 60, left: 100, right: 100 }, columnSpan: o.span });
const row = (cells, o = {}) => new TableRow({ children: cells, cantSplit: true, height: o.h ? { value: o.h, rule: "atLeast" } : undefined });
const hdr = (x, w, o = {}) => cell(p(t(x, { bold: true, color: "FFFFFF", size: 18 }), { after: 0, align: o.center ? AlignmentType.CENTER : undefined }), w, { fill: NAVY, valign: VerticalAlign.CENTER });
const gap = (a = 120) => new Paragraph({ children: [t("", { size: 8 })], spacing: { before: 0, after: a, line: 100, lineRule: LineRuleType.EXACT } });

const KRIT = [
  ["Inhalt", "fragen", [
    "Alltag der Figur anschaulich und sachlich richtig; mind. 4 Funde, davon 2 zu Frankfurt (Oder) und 1 über die Rollenkarte hinaus; F/P unterschieden; „Das hat uns überrascht“",
    "Alltag überwiegend richtig; Anforderungen weitgehend erfüllt (z. B. nur 1 Frankfurt-Fund oder kein eigener Fund)",
    "lückenhaft oder teilweise falsch; überwiegend die Rollenkarte wiederholt",
    "kaum Inhalt oder sachlich falsch"]],
  ["Sprache", "brief", [
    "Fachbegriffe richtig verwendet und erklärt; eigene Worte; sprachlich korrekt und präzise",
    "Fachbegriffe meist richtig; überwiegend eigene Worte; kleine Fehler",
    "Fachbegriffe unklar oder nicht erklärt; Formulierungen wirken übernommen; mehrere Fehler",
    "schwer verständlich; fremde Formulierungen abgelesen"]],
  ["Flüssigkeit", "praes", [
    "frei mit Stichpunkten; angemessenes Tempo und Pausen; Blickkontakt; Zeit eingehalten (höchstens 3 Min.)",
    "überwiegend frei; kleine Stockungen",
    "häufig abgelesen; viele Stockungen; Zeit deutlich über- oder unterschritten",
    "vollständig abgelesen, kaum verständlich"]],
  ["Interaktion", "check", [
    "Publikum einbezogen (Frage, Bild, Beispiel); Partner ergänzen sich, Anteile ausgewogen; sicherer Umgang mit Nachfragen",
    "Publikum teilweise einbezogen; Anteile überwiegend ausgewogen",
    "kaum Kontakt zum Publikum; Partner sprechen nebeneinanderher",
    "kein Bezug zum Publikum; einer trägt alles"]],
];
const BANDS = ["10–9", "8–6", "5–3", "2–0"];

const QUELLFRAGEN = [
  "Nennt eure wichtigste Quelle. Welche Information habt ihr von dort?",
  "Welcher Fund gilt für Frankfurt (F), welcher allgemein für Preußen (P) – woher wisst ihr das?",
  "Habt ihr KI genutzt? Wenn ja: Wie habt ihr die Information überprüft?",
];

const ROLLEN = [
  { nr: 5, icon: "lehrer", rolle: "Lehrer", fragen: [
    ["Was legte das Generallandschulreglement fest – und galt das wirklich für alle Kinder?", "1763: allgemeine Schulpflicht (etwa vom 5. bis 13./14. Lebensjahr); auf dem Land oft schlecht umgesetzt (Armut, Kinder arbeiten mit)."],
    ["Wer ging in die Garnisonschule – und was ist heute in dem Gebäude?", "Kinder einfacher Soldaten, Freischule; 1777 von Leopold von Braunschweig bezahlt; heute das Kleist-Museum."],
    ["Warum hatten Kinder aus adligen oder reichen Familien oft einen Hauslehrer?", "Stand und Geld: Privatunterricht statt einfacher Schule, Vorbereitung auf Militär oder Universität."],
  ] },
  { nr: 7, icon: "soldat", rolle: "Soldat", fragen: [
    ["Wer gehörte zu den „Militärpersonen“?", "Soldaten und Offiziere, dazu ihre Frauen und Kinder (1801: davon rund 1.650 aktive Militärpersonen)."],
    ["Erklärt das Kantonsystem in eigenen Worten.", "Jedes Regiment hatte einen Bezirk (Kanton), aus dem es junge Männer einziehen durfte; viele Ausnahmen (z. B. Adel, bestimmte Bürger); dazu angeworbene Ausländer."],
    ["Was war ein Freiwächter – und warum gab es das?", "Soldat, der außerhalb von Wache und Exerzieren einen zivilen Beruf ausübte; der Sold reichte kaum zum Leben."],
  ] },
  { nr: 8, icon: "wache", rolle: "Stadtwache am Tor", fragen: [
    ["Erklärt die Akzise in eigenen Worten – und warum war sie unbeliebt?", "Verbrauchssteuer bzw. Binnenzoll auf Lebensmittel, Getränke und Waren, am Stadttor vom Torschreiber erhoben; verteuerte den Alltag, deshalb Schmuggel."],
    ["Woher hat die Dammvorstadt ihren Namen – und was ist sie heute?", "Vorstadt am Oderdamm auf dem Ostufer; heute die polnische Stadt Słubice (seit 1945)."],
    ["Gibt es heute etwas, das der Akzise ähnelt?", "Verbrauchssteuern (z. B. Tabak, Alkohol, Energie), Mehrwertsteuer, Zoll an der EU-Außengrenze – aber nicht mehr am Stadttor."],
  ] },
  { nr: 9, icon: "arzt", rolle: "Arzt", fragen: [
    ["Wer war Johann Georg Krünitz – und warum ist sein Werk für uns interessant?", "Arzt, 1749 in Frankfurt (Oder) promoviert, praktizierte dort; seine „Oeconomische Encyclopädie“ (242 Bände) beschreibt den Alltag seiner Zeit."],
    ["Was ist der Unterschied zwischen einem Arzt und einem Bader?", "Arzt: Universitätsstudium, teuer. Bader/Wundarzt: handwerklich ausgebildet (Wunden, Zähne, Aderlass, Badestube), für einfache Leute."],
    ["Was ist ein Aderlass – und warum hielt man ihn für sinnvoll?", "Gezielte Blutentnahme; nach der Lehre von den Körpersäften sollte sie das Gleichgewicht im Körper wiederherstellen."],
  ] },
  { nr: 10, icon: "jung", rolle: "17-Jähriger", fragen: [
    ["Wer waren die zwei Brüder – und was studierten sie?", "Wilhelm und Alexander von Humboldt (1787/88 in Frankfurt); Wilhelm Rechtswissenschaft, Alexander Kameralistik; wohnten beim Prediger Löffler."],
    ["Was war ein Karzer – und wofür kam man hinein?", "Arrestzelle der Universität (eigene Gerichtsbarkeit); z. B. für Raufereien, Duelle, Schulden, Ruhestörung."],
    ["Was ist die Walz – und wer ging auf Wanderschaft?", "Handwerksgesellen ziehen nach der Lehre von Ort zu Ort, um dazuzulernen; Teil der Zunftordnung."],
  ] },
];

// ===== Seite 1: Kriterien =====
const KW = [1900, ...BANDS.map(() => Math.floor((W - 1900) / 4))];
KW[4] = W - 1900 - 3 * KW[1];
const kritTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: KW, rows: [
  row([hdr("Kriterium (je 10 P.)", KW[0]), ...BANDS.map((b, i) => hdr(b + " Punkte", KW[i + 1], { center: true }))]),
  ...KRIT.map(([k, ic, d]) => row([
    cell(p([ICON(ic, 18), t("  " + k, { bold: true, size: 22, color: NAVY })], { after: 0 }), KW[0], { fill: LIGHT, valign: VerticalAlign.CENTER }),
    ...d.map((x, i) => cell(p(t(x, { size: 18 }), { after: 0 }), KW[i + 1], { fill: i === 0 ? GREENL : undefined })),
  ])),
] });

const seite1 = [
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [row([cell([
    p(t("INTERNETRALLYE · FRANKFURT (ODER) UM 1790", { size: 17, bold: true, color: "B9C6E8" }), { after: 40 }),
    p(t("Bewertungsraster für die Vorträge", { font: "Cambria", size: 38, bold: true, color: "FFFFFF" }), { after: 0, line: 380 }),
  ], W, { fill: NAVY, borders: all(none), mt: 120, mb: 120 })])] }),
  p(t("Jeder Schüler wird einzeln bewertet: 4 Kriterien × 10 Punkte = 40 Punkte. Dazu kommen zwei Nachfragen, die jedem einzeln gestellt werden.", { size: 21 }), { before: 160, after: 120 }),
  kritTab,
  gap(200),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [row([cell([
    p([ICON("ki", 20), t("  Nachfragen nach dem Vortrag – an jeden Schüler einzeln", { font: "Cambria", bold: true, size: 24, color: RED })], { after: 80 }),
    p([t("1  Verständnisfrage: ", { bold: true }), t("eine Frage zum Inhalt, die zeigt, ob der Schüler verstanden hat, was er vorträgt (vorbereitete Fragen je Rolle auf den folgenden Seiten; spontan auch: „Erklärt uns ein Fachwort aus eurem Vortrag in eigenen Worten.“).")], { after: 60 }),
    p([t("2  Quellenfrage: ", { bold: true }), t("Woher stammt die Information? Was gilt für Frankfurt, was für Preußen allgemein? Wurde KI genutzt, und wie wurde geprüft?")], { after: 100 }),
    p([t("Regel: ", { bold: true, color: RED }), t("Kann ein Schüler die Verständnisfrage oder die Quellenfrage nicht beantworten, wird ", { }), t("Inhalt höchstens mit 5 Punkten", { bold: true }), t(" bewertet. Wer einen Inhalt vorträgt, muss ihn erklären und belegen können.")], { after: 0 }),
  ], W, { fill: "FCEDEC", borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 36, color: RED } }, mt: 120, mb: 120 })])] }),
  gap(160),
  p(t("Die Kriterien entsprechen dem Auftrag auf den Rollenkarten (4 Funde, 2 zu Frankfurt, 1 über die Rollenkarte hinaus, Quelle und F/P, „Das hat uns überrascht“, höchstens 3 Minuten). Vor den restlichen Vorträgen kann diese Seite der Klasse gezeigt werden.", { size: 18, italics: true, color: MUTED }), { after: 0 }),
];

// ===== Bewertungsbogen je Rolle =====
function bogen(r) {
  const BW = [2300, W - 2300 - 2 * 1500, 1500, 1500];
  const kurz = { Inhalt: "Alltag, 4 Funde (2× F, 1× eigener), F/P, Überraschung", Sprache: "Fachbegriffe erklärt, eigene Worte, korrekt", Flüssigkeit: "frei, Tempo, Blickkontakt, ≤ 3 Min.", Interaktion: "Publikum, Partner ergänzen sich, Nachfragen" };
  const QW = [W - 2 * 1500, 1500, 1500];
  return [
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [1300, W - 1300 - 1500, 1500], rows: [row([
      cell(p(ICON(r.icon, 40), { after: 0, align: AlignmentType.CENTER }), 1300, { fill: NAVY, borders: all(none), valign: VerticalAlign.CENTER }),
      cell([p(t("BEWERTUNG VORTRAG · INTERNETRALLYE", { size: 17, bold: true, color: "B9C6E8" }), { after: 40 }), p(t(r.rolle, { font: "Cambria", size: 38, bold: true, color: "FFFFFF" }), { after: 0, line: 360 })], W - 2800, { fill: NAVY, borders: all(none), valign: VerticalAlign.CENTER }),
      cell([p(t("ROLLE", { size: 17, bold: true, color: MUTED }), { after: 0, align: AlignmentType.CENTER }), p(t(String(r.nr), { font: "Cambria", size: 44, bold: true, color: NAVY }), { after: 0, align: AlignmentType.CENTER })], 1500, { fill: LIGHT2, borders: all(none), valign: VerticalAlign.CENTER }),
    ])] }),
    p([t("Datum: ", { bold: true }), t("____________", { color: MUTED }), t("      Schüler A: ", { bold: true }), t("_______________________", { color: MUTED }), t("      Schüler B: ", { bold: true }), t("_______________________", { color: MUTED })], { before: 160, after: 140 }),
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: BW, rows: [
      row([hdr("Kriterium", BW[0]), hdr("worauf achten", BW[1]), hdr("A  (/10)", BW[2], { center: true }), hdr("B  (/10)", BW[3], { center: true })]),
      ...KRIT.map(([k, ic]) => row([cell(p([ICON(ic, 16), t("  " + k, { bold: true, color: NAVY })], { after: 0 }), BW[0], { fill: LIGHT, valign: VerticalAlign.CENTER }), cell(p(t(kurz[k], { size: 18, color: MUTED }), { after: 0 }), BW[1], { valign: VerticalAlign.CENTER }), cell(p(t(""), { after: 0 }), BW[2]), cell(p(t(""), { after: 0 }), BW[3])], { h: 520 })),
      row([cell(p(t("Summe", { bold: true, color: NAVY }), { after: 0 }), BW[0], { fill: LIGHT2 }), cell(p(t("Inhalt höchstens 5, wenn eine Nachfrage nicht beantwortet wird", { size: 17, italics: true, color: RED }), { after: 0 }), BW[1], { fill: LIGHT2, valign: VerticalAlign.CENTER }), cell(p(t("/40", { bold: true, color: MUTED }), { after: 0, align: AlignmentType.RIGHT }), BW[2], { fill: LIGHT2 }), cell(p(t("/40", { bold: true, color: MUTED }), { after: 0, align: AlignmentType.RIGHT }), BW[3], { fill: LIGHT2 })], { h: 520 }),
    ] }),
    gap(200),
    p([ICON("fragen", 20), t("  Verständnisfragen – je Schüler eine", { font: "Cambria", bold: true, size: 24, color: NAVY })], { after: 60, keepNext: true }),
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: QW, rows: [
      row([hdr("Frage · erwartete Antwort", QW[0]), hdr("A  ✓ / ~ / ✗", QW[1], { center: true }), hdr("B  ✓ / ~ / ✗", QW[2], { center: true })]),
      ...r.fragen.map(([f, e]) => row([cell([p(t(f, { bold: true }), { after: 30 }), p(t("Erwartung: " + e, { size: 17, color: MUTED }), { after: 0 })], QW[0]), cell(p(t(""), { after: 0 }), QW[1]), cell(p(t(""), { after: 0 }), QW[2])])),
      row([cell(p([t("spontan: ", { bold: true }), t("„Erklärt uns ein Fachwort aus eurem Vortrag in eigenen Worten.“ Wort: ________________", { italics: true })], { after: 0 }), QW[0]), cell(p(t(""), { after: 0 }), QW[1]), cell(p(t(""), { after: 0 }), QW[2])]),
    ] }),
    gap(200),
    p([ICON("suche", 20), t("  Quellenfrage – je Schüler eine", { font: "Cambria", bold: true, size: 24, color: NAVY })], { after: 60, keepNext: true }),
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: QW, rows: [
      row([hdr("Frage", QW[0]), hdr("A  ✓ / ~ / ✗", QW[1], { center: true }), hdr("B  ✓ / ~ / ✗", QW[2], { center: true })]),
      ...QUELLFRAGEN.map((f) => row([cell(p(t(f), { after: 0 }), QW[0]), cell(p(t(""), { after: 0 }), QW[1]), cell(p(t(""), { after: 0 }), QW[2])])),
    ] }),
    gap(200),
    p(t("Bemerkungen", { font: "Cambria", bold: true, size: 22, color: NAVY }), { after: 40 }),
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: Array.from({ length: 7 }, () => new TableRow({ height: { value: 440, rule: "exact" }, children: [new TableCell({ children: [p(t(""), { after: 0 })], width: { size: W, type: WidthType.DXA }, borders: { top: none, left: none, right: none, bottom: { style: BorderStyle.SINGLE, size: 6, color: "9AA6C2" } } })] })) }),
    new Paragraph({ children: [], spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT } }),
  ];
}

const footer = new Footer({ children: [p(t("Deutsch 11 · Bewertung der Vorträge · Internetrallye „Frankfurt (Oder) um 1790“", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const page = { size: { width: 11906, height: 16838 }, margin: { top: 650, bottom: 550, left: 850, right: 850, footer: 280 } };
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{ properties: { page }, footers: { default: footer }, children: seite1 }, ...ROLLEN.map((r) => ({ properties: { page }, footers: { default: footer }, children: bogen(r) }))],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Internetrallye/Bewertungsraster_Vortraege.docx", b));
