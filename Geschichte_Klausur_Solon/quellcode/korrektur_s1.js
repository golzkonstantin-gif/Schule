const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
  AlignmentType, UnderlineType, PageBreak, Footer, PageNumber, VerticalAlign,
} = require("docx");

const NAVY = "1E2761", MUTED = "5B6B8C", RED = "C0392B", GREEN = "2E9E6B", AMBER = "B8860B";
const W = 10206;
const OUT = path.join(__dirname, "..");

const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || "000000", superScript: o.sup, underline: o.wave ? { type: UnderlineType.WAVE, color: RED } : undefined });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 100, line: o.line }, keepNext: o.keepNext, indent: o.indent });
const h1 = (x) => p(t(x, { font: "Cambria", size: 36, bold: true, color: NAVY }), { after: 40 });
const h2 = (x) => p(t(x, { font: "Cambria", size: 26, bold: true, color: NAVY }), { before: 200, after: 80, keepNext: true });
const kicker = (x) => p(t(x.toUpperCase(), { size: 17, color: MUTED, bold: true }), { after: 20 });

// ---------- Korrigierter Text (Transkription) ----------
// [[Text|Zeichen]]  Text leer = nur Zeichen (z. B. fehlender Beleg); Text "^" = fehlendes Satzzeichen
const abs = [
`[[Circa 600 Jahre|ug]] vor Christus [[hat|T]] in Athen Solon der [[Reformat (?)|R]] [[geherrscht|I/f]]. Waren seine Bürger jedoch [[Gleichberechtigt|R]]? Diese Quelle [[Historischer|R]] [[Schrift|Fs]][[,|Z]] [[handelt um|Ww]] Solons politisches Wirken. Der Titel lautet „Fragment 36 (nach der Zählung von West)“[[^|Z]] Sie ist geschrieben von Solon[[^|Z]] der Gesetzgeber[[^|Z]] selbst um circa 594 v. [[chr.|R]] und gerichtet an gebildete historisch [[Interessierte|R]] Leser.`,

`Dieser Text[[,|Z]] [[handelt um|Ww, W]] Solons Reformen. Solon schreibt, wie er die Bürger von ihren Schulden befreit (Z. 2)[[^|Z]] „Von ihr habe ich die [[Schuldsteine|uv]] entfernt,…“. Außerdem äußert er, dass er für die [[reichen|R]][[,|Z]] sowie für die [[armen|R]] [[gleiche Rechte|ug]] und Gesetze [[schaffte|M]][[.|Z]] (Z.9-10) „Für die Mächtigen und für die Schwachen schuf ich gleichermaßen Gesetze und bestimmte für jeden ein angemessenes Recht.“ Dazu schreibt er noch[[^|Z]] wie er die [[versklavten|R]] aus anderen Ländern [[wieder|Ww]] [[zurück kaufte|R]]. (Z.3-5) „Viele Athener[[^|Z]] die in der Fremde verkauft worden waren, führte ich in ihre Heimat zurück. Manche von ihnen sprachen nach langer Zeit nicht einmal mehr die Sprache ihrer Heimat.“ [[Zusammenfassend|Zg]] schreibt Solon über seine [[neuen Veränderungen|Ww]][[^|Z]] [[seit dem|R]] er an die Macht kam.`,

`[[Zu diesem Wissen hinzuzufügen kam Solon|S]] ca. 594 v. Chr. an die Macht. Er schuf die Schuldknechtschaft ab[[|Bl]], was bedeutet, [[dass selbst wenn die Bürger ihre Schulden nicht abbezahlen konnten, wurden sie nicht versklavt|S, Z]]. Außerdem [[kaufte er die Sklaven|W]], die ins Ausland verkauft wurden[[^|Z]] zurück und führte Schuldenerlass ein. Dies bedeutet, dass er [[sozusagen|Ww]] die Schulden von den Bürgern strich[[^|Z]] so dass sie keine Schulden hatten, die sie abzahlen mussten. Zudem war Solon noch ein [[sozusagen|Ww]] Streitschlichter. Wenn es Probleme gab[[^|Z]] versuchte er diese zu lösen[[^|Z]] und zwar [[friedlich|Bl]], sodass kein Bürgerkrieg entstand. [[Dazu|Zg]] teilte er die Bürger nach [[ihren Vermögen|G]] auf[[|uv]]. Er gründete den „Rat der 400“[[^|Z]] sodass nicht nur die Adligen [[Aufgaben|ug]] hatten[[^|Z]] sondern auch [[Beispielsweise|R]] die Bauern. Dieses Prinzip [[funktioniert|T]] [[so, die|S]] Bürger aus [[wohlhabenen|R]] Familien beziehungsweise die Adligen gehörten zu den Archonten, die wiederum bewachten [[die Areopage|I/f, G]], sie hatten [[mitbestimm Rechte|R]] in [[politischen Aussagen|Ww]], jedoch durften nur ehemalige Archonten [[Areopag werden|Ww]]. In den Rat der 400 und [[Geschworenengeriche|R]] durften die [[ärmeren Bürger|ug]] beitreten. [[Deshalb sagt man dazu auch Timokratie|Lg, Df]]. Dies war [[schonmal|R]] ein großer Schritt weiter zur Demokratie[[|Bg]], jedoch hatten [[die Adlige|G]] immer noch mehr Vorteile und Rechte als die Bauern.`,

`Schließlich [[wollen wir wissen|Ww]][[^|Z]] was Solon mit diesem Text bewirken möchte und auf welche Seite er sich positioniert. Solon blickt in diesem Text auf seine politische [[Wirkung|Ww]] zurück. Er möchte [[aussagen|Ww]], dass er [[ein Fortschritt|G]] gemacht hat und Athen sich seitdem [[weiter entwickelt|R]] hat[[^|Z]] als er [[Herrscher|I/f]] wurde. Solon positioniert sich [[daher|Zg]] auch positiv gegenüber der Gleichberechtigung[[|Bl]]. Er wollte[[^|Z]] [[das|R]] die Bauern / die[[^|Z]] die kein großes Vermögen haben auch [[eine Chance haben zum politischen Mitsprache Recht|A, R]][[|Bl]]. [[Daher|Zg]] kann man auf sachlicher Ebene sagen, dass Solon teilweise Gleichberechtigung einführte. Denn die Adligen hatten [[immernoch|R]] [[bessere beziehungsweise einen höheren Posten|S, Ww]] als die mit weniger Vermögen[[|Bl]]. Auch wenn man [[diese Zeit mit der heutigen Zeit vergleicht|W, Lg]], erkennt man deutlich, dass noch ein großer Schritt zur Gleichberechtigung gefehlt hat. Denn trotz der teilweisen Gleichberechtigung Adliger und Bauern[[,|Z]] hatten die Frauen [[keinen politischen Mitbestimmungsrecht|G]], wenn sie überhaupt Rechte hatten[[|uv]]. [[Daher ist meine Meinung, dass|S, W]] Solon schon einen guten Schritt in [[richtung Demokratie|R, Th]] machte[[^|Z]] jedoch fehlt noch sehr viel zur Gleichberechtigung.`,

`[[Alles in einem|Ww]] lässt sich sagen, dass Solon mit [[seinen|G]] Text darstellen wollte[[^|Z]] wie gut er Athens Politik [[weiternach|R]] vorne [[bringt|T]]. [[Was er auch zum Teil tat.|S]] Er setzte sich für Gleichberechtigung ein, jedoch entstand noch keine Demokratie[[^|Z]] sondern eher eine Timokratie[[|Th]].`,
];

const counts = {};
const markRegex = /\[\[([^|\]]*)\|([^\]]*)\]\]/g;
function renderParagraph(src) {
  const runs = []; let last = 0, m;
  markRegex.lastIndex = 0;
  while ((m = markRegex.exec(src))) {
    if (m.index > last) runs.push(t(src.slice(last, m.index)));
    const [_, txt, signs] = m;
    if (txt === "^") runs.push(t("∧", { bold: true, color: RED }));
    else if (txt === "") runs.push(t("▸", { bold: true, color: RED, size: 16 }));
    else if (txt === "," || txt === ".") runs.push(t(txt, { color: RED, bold: true, wave: true }));
    else runs.push(t(txt, { color: RED, wave: true }));
    runs.push(t(signs, { sup: true, bold: true, color: RED, size: 19 }));
    signs.split(",").map(s => s.trim()).forEach(s => { counts[s] = (counts[s] || 0) + 1; });
    last = m.index + m[0].length;
  }
  if (last < src.length) runs.push(t(src.slice(last)));
  return p(runs, { after: 140, line: 295 });
}
const textParas = abs.map(renderParagraph);

// ---------- Tabellen-Helfer ----------
const bd = (c = "9AA5C0") => ({ style: BorderStyle.SINGLE, size: 4, color: c });
const borders = { top: bd(), bottom: bd(), left: bd(), right: bd() };
const cell = (kids, w, o = {}) => new TableCell({
  children: kids, width: { size: w, type: WidthType.DXA }, borders, verticalAlign: o.v || VerticalAlign.TOP,
  margins: { top: 20, bottom: 20, left: 90, right: 90 }, columnSpan: o.span,
});
const cp = (runs, o = {}) => p(runs, { after: o.after ?? 30, align: o.align });
const table = (widths, rows) => new Table({
  width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows,
});

// ---------- EWH ----------
const OK = "☑", HALF = "◐", NO = "☐";
const mark = (s) => t(s, { size: 20, bold: true, color: s === OK ? GREEN : s === HALF ? AMBER : RED });
const ewhW = [3300, 5206, 1700];
function head(label, pts) {
  return new TableRow({ children: [
    cell([cp(t(label, { bold: true, color: NAVY, size: 22 }))], ewhW[0] + ewhW[1], { span: 2 }),
    cell([cp(t(pts, { bold: true, color: NAVY, size: 22 }), { align: AlignmentType.CENTER })], ewhW[2]),
  ] });
}
function crit(title, sub, points) {
  // sub: array of [mark, text]
  const left = [cp(t(title, { bold: true }))];
  const mid = sub.map(([m, x]) => cp([mark(m), t("  " + x, { size: 17 })], { after: 10 }));
  return new TableRow({ children: [
    cell(left, ewhW[0]), cell(mid, ewhW[1]), cell([cp(t(points, { bold: true, size: 24 }), { align: AlignmentType.CENTER })], ewhW[2], { v: VerticalAlign.CENTER }),
  ] });
}
const ewhRows = [
  head("AFB I: Sach- und Problemerschließung (30 %)", "18 P"),
  crit("(A) Themenfrage (Bezugsrahmen)", [
    [HALF, "Einleitung fragt „Waren seine Bürger jedoch gleichberechtigt?“. Die Themenfrage zu Solon als Reformer wird nicht benannt."],
    [OK, "Der Aufsatz kehrt im Urteil zur Gleichberechtigung zurück."],
  ], "2 / 2"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: „Fragment 36 (nach West)“"],
    [OK, "Autor: „Solon der Gesetzgeber“"],
    [OK, "Thema: „Solons politisches Wirken“"],
    [NO, "Textsorte: nur „Quelle historischer Schrift“. Subjektive Quelle / politisches Gedicht (Elegie) fehlt."],
    [OK, "Entstehung: „um circa 594 v. Chr.“"],
    [HALF, "Adressat: „gebildete, historisch interessierte Leser“ (erwartet: Nachwelt)"],
  ], "4 / 6"),
  crit("(C) Inhalt mit Belegen", [
    [OK, "Schulden erlassen (Z. 2): Zitat „Schuldsteine entfernt“"],
    [OK, "Rückführung von Sklaven (Z. 4): Zitat (Z. 3–5)"],
    [HALF, "Abschaffung der Schuldknechtschaft (Z. 5f.): erklärt, aber ohne Zeilenbeleg"],
    [OK, "Angemessenes Recht für alle (Z. 8ff.): Zitat (Z. 9–10). Aber „gleiche Rechte“ ist ungenau."],
    [HALF, "Frieden durch seine Regierung (Z. 10ff.): nur „Streitschlichter“ im Kontext, ohne Zeile / Zitat"],
  ], "6 / 10"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: „wie gut er Athens Politik nach vorne bringt“"],
    [HALF, "Betonung eigener Leistungen / Erfolge (Abs. 4, knapp)"],
    [HALF, "Kritische Betrachtung: nur „was er auch zum Teil tat“, ohne Hinweis auf die Subjektivität der Quelle"],
    [NO, "Rechtfertigung seines Handelns und seiner Reformen"],
    [NO, "Hervorhebung gegenüber anderen Machthabern (Z. 10)"],
  ], "1 / 4"),
  crit("(A/B/C/F) Historischer Kontext", [
    [HALF, "Timokratie genannt, mit Vermögensaufteilung verknüpft. Vier Steuerklassen fehlen, Begründung fehlerhaft (Lg)."],
    [OK, "Aufhebung der Schuldknechtschaft erklärt"],
    [OK, "Schuldenerlass und Rückkauf von Sklaven erklärt"],
    [NO, "Neuverteilung des Landes"],
    [OK, "Zeitliche Einordnung: ca. 594 v. Chr."],
    [HALF, "Zusätzlich: Rat der 400, Areopag, Archonten, Geschworenengerichte (teils unscharf: I/f, ug)"],
  ], "2,5 / 6"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [HALF, "Timokratie, Adel gegen Bauern und Frauen einbezogen. Quellenbezug im Urteil dünn."],
  ], "1 / 2"),
  crit("Begründetes Urteil zur Themenfrage", [
    [HALF, "„guter Schritt in Richtung Demokratie, aber es fehlt viel zur Gleichberechtigung“: erkennbar, aber nicht an der Themenfrage formuliert (Th)."],
  ], "1 / 2"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Mitbestimmung für Bauern, Fortschritt gegenüber dem Adel (Abs. 3–4)"],
    [NO, "Pro: Aufhebung der Schuldknechtschaft / Gesetze für Mächtige und Schwache (im Urteil nicht genutzt)"],
    [OK, "Contra: Adel behält mehr Einfluss"],
    [HALF, "Contra: Ausschluss von Gruppen (nur Frauen; Sklaven und Metöken fehlen)"],
    [HALF, "Contra: Mitbestimmung nach Vermögen (nur angedeutet)"],
  ], "4,5 / 6"),
];
const ewhTable = table(ewhW, ewhRows);

// ---------- Fehlerübersicht ----------
const legend = {
  "I/f": "inhaltlich/fachlich falsch", Lg: "Verstoß gegen (fachliche) Logik", Th: "Thema/Aufgabenstellung nicht beachtet",
  Bg: "fehlende/falsche Begründung", Zg: "Zusammenhang unklar", Bl: "fehlender Beleg / fehlerhafter Materialbezug",
  Df: "Definition fehlerhaft", Fs: "Fachsprache nicht angewandt/fehlerhaft", ug: "ungenau", uv: "unvollständig",
  R: "Rechtschreibung", G: "Grammatik", M: "Modus", T: "Tempus", Z: "Interpunktion",
  Ww: "ungeschickte/falsche Wortwahl", A: "ungeschickter Ausdruck", W: "unbegründete Wiederholung", S: "ungeschickter Satzbau",
};
const order = ["I/f", "Lg", "Th", "Bg", "Zg", "Bl", "Df", "Fs", "ug", "uv", "R", "G", "M", "T", "Z", "Ww", "A", "W", "S"];
const fw = [1200, 6006, 1500, 1500];
const sumF = order.filter(k => "I/f Lg Th Bg Zg Bl Df Fs ug uv".includes(k)).reduce((a, k) => a + (counts[k] || 0), 0);
const sumS = order.filter(k => !"I/f Lg Th Bg Zg Bl Df Fs ug uv".includes(k)).reduce((a, k) => a + (counts[k] || 0), 0);
const rows = [new TableRow({ tableHeader: true, children: [
  cell([cp(t("Zeichen", { bold: true, color: NAVY }))], fw[0]),
  cell([cp(t("Bedeutung", { bold: true, color: NAVY }))], fw[1]),
  cell([cp(t("Ebene", { bold: true, color: NAVY }))], fw[2]),
  cell([cp(t("Anzahl", { bold: true, color: NAVY }), { align: AlignmentType.CENTER })], fw[3]),
] })];
order.forEach(k => {
  if (!counts[k]) return;
  const fach = "I/f Lg Th Bg Zg Bl Df Fs ug uv".split(" ").includes(k);
  rows.push(new TableRow({ children: [
    cell([cp(t(k, { bold: true, color: RED }))], fw[0]),
    cell([cp(t(legend[k]))], fw[1]),
    cell([cp(t(fach ? "fachlich" : "sprachlich", { color: MUTED }))], fw[2]),
    cell([cp(t(String(counts[k])), { align: AlignmentType.CENTER })], fw[3]),
  ] }));
});
rows.push(new TableRow({ children: [
  cell([cp(t("Summe", { bold: true }))], fw[0] + fw[1], { span: 2 }),
  cell([cp(t(`fachlich ${sumF}`, { size: 19 })), cp(t(`sprachlich ${sumS}`, { size: 19 }))], fw[2]),
  cell([cp(t(String(sumF + sumS), { bold: true }), { align: AlignmentType.CENTER })], fw[3]),
] }));
const fehlerTable = table(fw, rows);

// ---------- Dokument ----------
const bullet = (txt) => p([t("•  ", { color: NAVY, bold: true }), t(txt)], { after: 50, indent: { left: 300, hanging: 220 } });
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S1: korrigierte Fassung und EWH"),
  p(t("Name: S1", { color: MUTED }), { after: 160 }),

  h2("1  Korrigierter Text"),
  p([t("Die Arbeit ist aus dem Scan abgeschrieben (Streichungen der Schülerin bzw. des Schülers weggelassen, Rechtschreibung und Zeichensetzung unverändert). ", { size: 18, color: MUTED }),
     t("Rot und wellig unterstrichen", { size: 18, color: RED }), t(" = Fehler, hochgestelltes Kürzel = Korrekturzeichen (MBJS, Anlage 3). ", { size: 18, color: MUTED }),
     t("∧", { size: 18, color: RED, bold: true }), t(" = fehlendes Satzzeichen, ", { size: 18, color: MUTED }),
     t("▸", { size: 16, color: RED, bold: true }), t(" = fehlender Beleg bzw. fehlende Angabe an dieser Stelle. (?) = Handschrift unsicher gelesen.", { size: 18, color: MUTED })], { after: 160 }),
  ...textParas,

  new Paragraph({ children: [new PageBreak()] }),
  h2("2  Auswertung der Korrekturzeichen"),
  fehlerTable,
  p(t("Die Zahlen zählen die gesetzten Zeichen im Text oben. Bei Mehrfachzeichen an einer Stelle zählt jedes Zeichen.", { size: 17, color: MUTED }), { before: 60, after: 160 }),
  h2("3  Rückmeldung"),
  p(t("Das hat gut funktioniert", { bold: true, color: GREEN }), { after: 40 }),
  bullet("Wörtliche Zitate mit korrekter Zeilenangabe (Z. 2, 3–5, 9–10)."),
  bullet("Schuldknechtschaft und Schuldenerlass sind sauber in eigenen Worten erklärt."),
  bullet("Zusatzwissen (Rat der 400, Areopag, Archonten, Geschworenengerichte) zeigt Kontextkenntnis."),
  bullet("Das Urteil ist differenziert: Fortschritt, Grenzen, Ausschluss der Frauen, klare Position."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 80, after: 40 }),
  bullet("Themenfrage in der Einleitung benennen und im Urteil wörtlich beantworten („Reformer im Zeichen der Gleichberechtigung?“)."),
  bullet("TATTEA vollständig: Textsorte (subjektive Quelle, politisches Gedicht / Elegie) und Adressat (Nachwelt) benennen."),
  bullet("Alle Kernaussagen mit Zeilenbeleg: Schuldknechtschaft (Z. 5f.) und Frieden (Z. 10ff.) fehlen."),
  bullet("Position und Absicht: Subjektivität der Quelle ansprechen, Rechtfertigung und Abgrenzung (Z. 10) ergänzen."),
  bullet("Fachlich genau: Solon war kein „Herrscher“. Timokratie = Vorrechte nach Vermögen (vier Klassen). Die Theten waren nicht im Rat der 400."),
  bullet("Sprache: Kommasetzung (Nebensätze, Appositionen, „dass“/„sodass“/„sondern“) und Nominalisierungen („die Reichen“, „die Armen“)."),

  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH"),
  p(t("Name: S1", { color: MUTED }), { after: 60 }),
  p([mark(OK), t(" erfüllt   ", { size: 19 }), mark(HALF), t(" teilweise   ", { size: 19 }), mark(NO), t(" fehlt", { size: 19 }), t("     Punkte sind Vorschläge der Korrektur, die Entscheidung liegt bei der Lehrkraft. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 17, color: MUTED })], { after: 100 }),
  ewhTable,
  p([t("Summe (Vorschlag):  ", { bold: true, color: NAVY, size: 24 }),
     t("AFB I 12/18  ·  AFB II 3/10  ·  AFB III 6/10  =  ", { size: 22 }),
     t("21/38 P", { bold: true, size: 24 })], { before: 140, after: 60 }),
  p(t("Bewertung der Sprachverwendung nach Korrekturzeichen: siehe Abschnitt 2. Ein Punktabzug dafür ist hier nicht berechnet.", { size: 18, color: MUTED }), { after: 0 }),
];

const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 21 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 760, bottom: 760, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S1 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children,
  }],
});
Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(path.join(OUT, "Korrektur_S1_Solon.docx"), buf);
  console.log("ok", JSON.stringify(counts));
});
