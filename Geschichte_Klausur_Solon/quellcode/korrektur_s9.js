const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
  AlignmentType, UnderlineType, PageBreak, Footer, PageNumber, VerticalAlign, HeightRule,
} = require("docx");

const NAVY = "1E2761", MUTED = "5B6B8C", RED = "C0392B", GREEN = "2E9E6B", AMBER = "B8860B", GREY = "8A8A8A";
const OUT = path.join(__dirname, "..");

const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || "000000", superScript: o.sup, strike: o.strike, underline: o.wave ? { type: UnderlineType.WAVE, color: RED } : undefined });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 100, line: o.line }, keepNext: o.keepNext, indent: o.indent });
const h1 = (x) => p(t(x, { font: "Cambria", size: 34, bold: true, color: NAVY }), { after: 40 });
const h2 = (x) => p(t(x, { font: "Cambria", size: 25, bold: true, color: NAVY }), { before: 160, after: 70, keepNext: true });
const kicker = (x) => p(t(x.toUpperCase(), { size: 16, color: MUTED, bold: true }), { after: 20 });
const bd = (c = "9AA5C0") => ({ style: BorderStyle.SINGLE, size: 4, color: c });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const lightB = { top: bd("D5DAE8"), bottom: bd("D5DAE8"), left: bd("D5DAE8"), right: bd("D5DAE8") };
const borders = { top: bd(), bottom: bd(), left: bd(), right: bd() };
const cell = (kids, w, o = {}) => new TableCell({
  children: kids, width: { size: w, type: WidthType.DXA }, borders: o.light ? lightB : borders, verticalAlign: o.v || VerticalAlign.TOP,
  margins: { top: o.mt ?? 20, bottom: o.mt ?? 20, left: 80, right: 80 }, columnSpan: o.span,
});
const cp = (runs, o = {}) => p(runs, { after: o.after ?? 0, align: o.align, line: o.line });
const table = (widths, rows) => new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows });

// ---------- Transkription nach Originalseiten und Heftzeilen ----------
// [[Text|Zeichen]] Fehler; Text "^" fehlendes Satzzeichen; Text "" nur Zeichen; ~~x~~ Streichung der Schülerin/des Schülers
// Zeile: [Nr, Text, EWH-Bezug]
const pages = [
  { title: "Seite 1 des Originals", sub: "Zeilen 1–28 (Datum 25.11.2026)", lines: [
    ["1", "In dem Gedicht, geschrieben 594 v. Chr. von Solon, geht es", "✓ B: Entstehung (594), Autor"],
    ["2", "um Solons Reformen. Dieses Gedicht stammt aus dem Frag-", "✓ B: Thema (Reformen)"],
    ["3", "ment 36 (nach der Zählung von West), Verse 1-27, welches", "✓ B: Titel (Fragment 36)"],
    ["4", "ein Gedicht aus der griechischen Antike ist, [[wo|B]] Solon auf", "◐ B: Textsorte (Gedicht)"],
    ["5", "sein politisches Wirken blickt. Der folgende Text [[handelt|G]]", "✓ B: Thema (politisches Wirken)"],
    ["6", "[[um|G]] die Themenfrage, ob Solon ein Reformer im Zeichen", "✓ A: Themenfrage"],
    ["7", "der Gleichberechtigung sei.", "✓ A: Themenfrage"],
    ["8", "Solon ist von seinen Reformen sehr überzeugt[[,|Z]] und", "✓ D: Selbstdarstellung"],
    ["9", "denkt, kein anderer hätte es besser [[hinbekommen|A]].", "✓ D: Hervorhebung gegenüber anderen"],
    ["10", "Dies erkennt man zum Beispiel in Zeile 3-6, wo er er-", "✓ C: Rückführung (Z.3–6)"],
    ["11", "zählt, dass er verkaufte Athener in ihre Heimat [[zurück brachte|R]]", "✓ C: Rückführung von Sklaven"],
    ["12", "und andere von der Knechtschaft befreite. Ein", "✓ C: Schuldknechtschaft"],
    ["13", "anderes Beispiel sieht man in den Zeilen 10-12[[,|Z]] er schrei-", "✓ C: Frieden (Z.10–12)"],
    ["14", "bt, dass jemand anderes nur [[durcheinander gebracht|R]]", "✓ D: Hervorhebung (kein anderer)"],
    ["15", "hätte, aber er sich wie ein Grenzstein zwischen die", "✓ C: Frieden / Schlichter"],
    ["16", "streitenden Parteien stellte (aus Material M1). Durch", "✓ C: Frieden (Beleg M1)"],
    ["17", "[[Seine|R]] Reformen wurden die Schuldsteine entfernt (Z.2),", "✓ C: Schuldenerlass (Z.2)"],
    ["18", "oder auch Sklaven befreit (Z.3). Außerdem hat er die", "✓ C: Rückführung (Z.3)"],
    ["19", "Schuldknechtschaft beendet (Z.6), [[erfüllte|T]][[^|Z]] was er ver-", "✓ C: Schuldknechtschaft (Z.6)"],
    ["20", "sprochen hatte (Z.8) und hat für jeden Bürger ein", "✓ D: Position (Versprechen erfüllt)"],
    ["21", "angemessenes Recht aufgestellt (Z.9-10).", "✓ C: Recht für alle (Z.9–10)"],
    ["22", "Im [[folgenden|R]] wird ein Urteil zur Themenfrage formuliert.", "Urteil"],
    ["23", "[[Für ein Zeichen|A]] der Gleichberechtigung spricht, dass er", "✓ Urteil: Pro"],
    ["24", "den Bürgern viel [[gutes|R]] getan hat, [[z.B|Z]] wie oben schon er-", "✓ Urteil: Pro (Hilfe für die Bürger)"],
    ["25", "wähnt, dass er die Schuldknechtschaft abgeschafft hat-", "✓ Urteil: Pro (Schuldknechtschaft)"],
    ["26", "te oder auch versklavte Menschen befreite. Anderer-", "✓ Urteil: Pro"],
    ["27", "seits kommt er zum Ende der Quelle schon etwas arro-", "◐ D: kritische Betrachtung"],
    ["28", "gant [[rüber|A]][[|Bl]], weil er so von sich überzeugt ist und denkt", "◐ D: kritische Betrachtung (ohne Beleg)"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–11", lines: [
    ["1", "niemand anderes sei so gut wie er.", "◐ D: Hervorhebung"],
    ["2", "Zusammenfassend kann man sagen, dass es teilweise", "✓ Urteil: Teilurteil"],
    ["3", "[[treffend|Ww]] ist, weil er einerseits [[gutes|R]] für die Bürger macht,", "✓ Urteil: Pro"],
    ["4", "aber (er) andererseits arrogant ist und vielleicht nur Macht", "◐ D: Absicht (Macht)"],
    ["5", "gewinnen wollte.", "◐ D: Absicht"],
    ["6", "[[Im Vergleich zu heute ist es sehr schwer existiert|Zg]]", "◐ Urteil: Vergleich mit heute (unklar)"],
    ["7", "[[eine Gleichberechtigung.|Zg]]", ""],
    ["8", "[[Solon ist ein Reformer|W]], der sehr überzeugt von sich", "Urteil (Wiederholung des Fazits)"],
    ["9", "ist und auch den Bürgern [[gutes|R]] tut. [[Aber wegen seiner|Bg]]", "◐ Urteil: Begründung (persönliche Art)"],
    ["10", "[[arroganten Art|Bg]][[,|Z]] trifft die Themenfrage nur zum Teil", "✓ Urteil: Teilurteil"],
    ["11", "zu.", ""],
  ] },
];

// ---------- Markup rendern ----------
const counts = {};
const tok = /\[\[([^|\]]*)\|([^\]]*)\]\]|~~(.*?)~~/g;
function renderLine(src) {
  const runs = []; let last = 0, m; tok.lastIndex = 0;
  while ((m = tok.exec(src))) {
    if (m.index > last) runs.push(t(src.slice(last, m.index)));
    if (m[3] !== undefined) runs.push(t(m[3], { strike: true, color: GREY }));
    else {
      const [_, txt, signs] = m;
      if (txt === "^") runs.push(t("∧", { bold: true, color: RED }));
      else if (txt === "") runs.push(t("▸", { bold: true, color: RED, size: 15 }));
      else if (txt === "," || txt === ".") runs.push(t(txt, { color: RED, bold: true, wave: true }));
      else runs.push(t(txt, { color: RED, wave: true }));
      runs.push(t(signs, { sup: true, bold: true, color: RED, size: 18 }));
      signs.split(",").map(s => s.trim()).forEach(s => { counts[s] = (counts[s] || 0) + 1; });
    }
    last = m.index + m[0].length;
  }
  if (last < src.length) runs.push(t(src.slice(last)));
  return runs;
}
const tagColor = (s) => s.includes("✗") ? RED : s.includes("◐") ? AMBER : s.includes("✓") ? GREEN : MUTED;
const cw = [560, 6350, 3296];
function pageTable(pg) {
  const rows = pg.lines.map(([n, txt, tag]) => new TableRow({ children: [
    cell([cp(t(n, { size: 17, color: MUTED, bold: true }), { align: AlignmentType.CENTER })], cw[0], { light: true, v: VerticalAlign.CENTER }),
    cell([cp(renderLine(txt))], cw[1], { light: true, v: VerticalAlign.CENTER }),
    cell([cp(t(tag, { size: 15, color: tagColor(tag) }))], cw[2], { light: true, v: VerticalAlign.CENTER }),
  ] }));
  return table(cw, [new TableRow({ tableHeader: true, children: [
    cell([cp(t("Z.", { size: 16, bold: true, color: NAVY }), { align: AlignmentType.CENTER })], cw[0]),
    cell([cp(t("Text des Originals mit Korrekturzeichen", { size: 16, bold: true, color: NAVY }))], cw[1]),
    cell([cp(t("EWH-Bezug (✓ erfüllt · ◐ teilweise · ✗ fehlt)", { size: 16, bold: true, color: NAVY }))], cw[2]),
  ] }), ...rows]);
}
const pageTables = pages.map(pageTable);   // füllt counts

// ---------- Auswertung ----------
const legend = {
  "I/f": "inhaltlich/fachlich falsch", Lg: "Verstoß gegen (fachliche) Logik", Bg: "fehlende/falsche Begründung", Zg: "Zusammenhang unklar",
  Bl: "fehlender Beleg / fehlerhafter Materialbezug", Df: "Definition fehlerhaft", Fs: "Fachsprache nicht angewandt/fehlerhaft", ug: "ungenau", uv: "unvollständig",
  R: "Rechtschreibung", G: "Grammatik", M: "Modus", T: "Tempus", V: "Auslassungsfehler", Z: "Interpunktion",
  Ww: "ungeschickte/falsche Wortwahl", A: "ungeschickter Ausdruck", W: "unbegründete Wiederholung", S: "ungeschickter Satzbau", B: "unklare Beziehungen im Satz", St: "Struktur / Abschnittsgestaltung",
};
const FACH = "I/f Lg Bg Zg Bl Df Fs ug uv".split(" ");
const order = ["I/f", "Lg", "Bg", "Zg", "Bl", "Df", "Fs", "ug", "uv", "R", "G", "M", "T", "V", "Z", "Ww", "A", "W", "S", "B", "St"];
const fw = [1000, 5706, 1500, 2000];
const sum = (f) => order.filter(f).reduce((a, k) => a + (counts[k] || 0), 0);
const sumF = sum(k => FACH.includes(k)), sumS = sum(k => !FACH.includes(k));
const frows = [new TableRow({ tableHeader: true, children: [
  cell([cp(t("Zeichen", { bold: true, color: NAVY }))], fw[0]), cell([cp(t("Bedeutung", { bold: true, color: NAVY }))], fw[1]),
  cell([cp(t("Ebene", { bold: true, color: NAVY }))], fw[2]), cell([cp(t("Anzahl", { bold: true, color: NAVY }), { align: AlignmentType.CENTER })], fw[3]),
] })];
order.forEach(k => { if (!counts[k]) return; frows.push(new TableRow({ children: [
  cell([cp(t(k, { bold: true, color: RED }))], fw[0]), cell([cp(t(legend[k]))], fw[1]),
  cell([cp(t(FACH.includes(k) ? "fachlich" : "sprachlich", { color: MUTED }))], fw[2]),
  cell([cp(t(String(counts[k])), { align: AlignmentType.CENTER })], fw[3]),
] })); });
frows.push(new TableRow({ children: [
  cell([cp(t("Summe", { bold: true }))], fw[0] + fw[1], { span: 2 }),
  cell([cp(t(`fachlich ${sumF}`, { size: 18 })), cp(t(`sprachlich ${sumS}`, { size: 18 }))], fw[2]),
  cell([cp(t(String(sumF + sumS), { bold: true }), { align: AlignmentType.CENTER })], fw[3]),
] }));

const bullet = (txt) => p([t("•  ", { color: NAVY, bold: true }), t(txt)], { after: 40, indent: { left: 300, hanging: 220 } });

// ---------- EWH ----------
const OK = "✓", HALF = "◐", NO = "✗";
const mk = (s) => t(s, { size: 20, bold: true, color: s === OK ? GREEN : s === HALF ? AMBER : RED });
const ew = [2900, 5606, 1700];
const head = (label, pts) => new TableRow({ children: [
  cell([cp(t(label, { bold: true, color: NAVY, size: 21 }))], ew[0] + ew[1], { span: 2 }),
  cell([cp(t(pts, { bold: true, color: NAVY, size: 21 }), { align: AlignmentType.CENTER })], ew[2]),
] });
const crit = (title, sub, max, vorschlag) => new TableRow({ children: [
  cell([cp(t(title, { bold: true, size: 19 }))], ew[0], { mt: 30 }),
  cell(sub.map(([m, x, f]) => cp([mk(m), t("  " + x, { size: 17 }), t(f ? "  " + f : "", { size: 16, color: MUTED })], { after: 8 })), ew[1], { mt: 30 }),
  cell([
    cp(t(" ", { size: 28 })),
    cp(t(`          / ${max}`, { bold: true, size: 22 }), { align: AlignmentType.CENTER }),
    cp(t(`Vorschlag: ${vorschlag}`, { size: 14, color: GREY }), { align: AlignmentType.CENTER }),
  ], ew[2], { v: VerticalAlign.CENTER, mt: 30 }),
] });
const ewh = table(ew, [
  head("AFB I: Sach- und Problemerschließung (30 %)", "18 P"),
  crit("(A) Inhaltlicher Bezugsrahmen / Themenfrage", [
    [OK, "Themenfrage benannt: „ob Solon ein Reformer im Zeichen der Gleichberechtigung sei“", "S.1 Z.6–7"],
    [OK, "Aufsatz greift sie im Fazit wieder auf („trifft die Themenfrage nur zum Teil zu“)", "S.2 Z.8–11"],
  ], 2, "2"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: Fragment 36 (nach West), V. 1–27", "S.1 Z.2–3"],
    [OK, "Autor: Solon", "S.1 Z.1"],
    [OK, "Thema: Reformen, politisches Wirken", "S.1 Z.2, Z.4–5"],
    [HALF, "Textsorte: „Gedicht aus der griechischen Antike“ (Elegie / subjektive Quelle fehlt)", "S.1 Z.4"],
    [OK, "Entstehung: 594 v. Chr.", "S.1 Z.1"],
    [NO, "Adressat nicht genannt", ""],
  ], 6, "4"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [OK, "Schulden erlassen (Z.2): „Schuldsteine entfernt“, Z.2", "S.1 Z.17"],
    [OK, "Rückführung von Sklaven (Z.4): Z.3–6 bzw. Z.3", "S.1 Z.10–12, Z.18"],
    [OK, "Abschaffung der Schuldknechtschaft (Z.5f.): Z.6", "S.1 Z.19"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): Z.9–10", "S.1 Z.20–21"],
    [OK, "Frieden / Schlichter (Z.10ff.): „Grenzstein zwischen die streitenden Parteien“, Z.10–12 (M1)", "S.1 Z.13–16"],
  ], 10, "6"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: „sehr überzeugt“, erfüllte, was er versprochen hatte", "S.1 Z.8, Z.19–20"],
    [OK, "Hervorhebung gegenüber anderen: „kein anderer hätte es besser hinbekommen“ (Z.10–12)", "S.1 Z.9, Z.13–16"],
    [HALF, "Absicht: „vielleicht nur Macht gewinnen wollte“ (nur angedeutet)", "S.2 Z.4–5"],
    [HALF, "Kritische Betrachtung: „arrogant“, ohne Beleg und ohne Prüfung der Richtigkeit", "S.1 Z.27–S.2 Z.1"],
  ], 4, "0"),
  crit("(A/B/C/F) Historischer Kontext", [
    [NO, "Timokratie / vier Vermögensklassen nicht genannt", ""],
    [NO, "Ämter nach Einkommen / Ernte nicht genannt", ""],
    [OK, "Schuldknechtschaft abgeschafft; Verkaufte zurückgeführt", "S.1 Z.10–12, Z.18–19"],
    [NO, "Neuverteilung des Landes, Adel und Mitbestimmung nicht genannt", ""],
    [OK, "Zeitliche Einordnung: 594 v. Chr., griechische Antike", "S.1 Z.1, Z.4"],
  ], 6, "0"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [HALF, "Quelle einbezogen (Verweis auf oben), Kontext (Adel, Vermögensklassen, Ausgeschlossene) fehlt", "S.1 Z.22–28"],
  ], 2, "1"),
  crit("Begründetes Urteil zur Themenfrage", [
    [HALF, "Eindeutiges Teilurteil, Begründung über Solons Art („arrogant“) statt über Gleichberechtigung", "S.2 Z.2–5, Z.8–11"],
  ], 2, "1"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Schuldknechtschaft abgeschafft, Versklavte befreit, Gutes für die Bürger", "S.1 Z.23–26"],
    [HALF, "Contra: arrogante Art, Macht gewinnen (persönliches, kein Sachargument)", "S.1 Z.27–S.2 Z.5"],
    [HALF, "Vergleich mit heute: Satz unklar", "S.2 Z.6–7"],
    [NO, "Contra: Mitbestimmung nach Vermögen, Ausschluss von Frauen, Sklaven, Metöken, Adel behält Einfluss", ""],
  ], 6, "1"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S9: korrigierte Fassung und EWH"),
  p(t("Name: S9", { color: MUTED }), { after: 60 }),
  p([t("Aufbau wie im Original: Seite für Seite, Zeile für Zeile (Heftzeilen). ", { size: 17, color: MUTED }),
     t("Rot wellig", { size: 17, color: RED }), t(" = Fehler mit hochgestelltem Korrekturzeichen (MBJS Anlage 3); ", { size: 17, color: MUTED }),
     t("∧", { size: 17, color: RED, bold: true }), t(" = fehlendes Satzzeichen, ", { size: 17, color: MUTED }),
     t("▸", { size: 15, color: RED, bold: true }), t(" = fehlender Beleg bzw. fehlende Angabe; ", { size: 17, color: MUTED }),
     t("grau durchgestrichen", { size: 17, color: GREY, strike: true }), t(" = Streichung der Schülerin bzw. des Schülers; (?) bzw. [?] = Lesart unsicher (Groß- und Kleinschreibung der Handschrift teils schwer erkennbar); „21a“ = Einschub zwischen den Zeilen; X1/X2 = Einfügemarken des Originals.", { size: 17, color: MUTED })], { after: 100 }),
  h2(`${pages[0].title} (${pages[0].sub})`),
  pageTables[0],
  new Paragraph({ children: [new PageBreak()] }),
  h2(`${pages[1].title} (${pages[1].sub})`),
  pageTables[1],
  new Paragraph({ children: [new PageBreak()] }),
  h2("Auswertung der Korrekturzeichen"),
  table(fw, frows),
  p(t("Gezählt werden die gesetzten Zeichen in den Tabellen oben. Bei Mehrfachzeichen an einer Stelle zählt jedes Zeichen.", { size: 16, color: MUTED }), { before: 50, after: 100 }),
  h2("Rückmeldung"),
  p(t("Das hat gut funktioniert", { bold: true, color: GREEN }), { after: 30 }),
  bullet("Sehr gute Einleitung: Titel (Fragment 36 nach West, V. 1–27), Autor, Entstehung, Thema und Themenfrage sind genannt. Die Themenfrage wird im Fazit wieder aufgegriffen."),
  bullet("Der Quelleninhalt ist vollständig und mit Zeilenangaben belegt (Z.2, 3, 6, 8, 9–10, 10–12), dazu der Verweis auf M1 und das Bild „Grenzstein“."),
  bullet("Die Selbstdarstellung wird erkannt („sehr überzeugt“, „kein anderer hätte es besser hinbekommen“) und kritisch betrachtet. Das Teilurteil ist eindeutig."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Der historische Kontext fehlt fast ganz: Timokratie / Vermögensklassen, Ämter nach Einkommen, Adel, Mitbestimmung. Er wird auch im Urteil nicht genutzt."),
  bullet("Die Begründung des Urteils stützt sich auf Solons Art („arrogant“) statt auf die Gleichberechtigung (Wer hatte welche Rechte?). Der Ausschluss von Frauen, Sklaven und Fremden fehlt als Argument. Der Satz zum Vergleich mit heute ist unklar."),
  bullet("Textsorte genauer (politische Elegie, subjektive Quelle) und Adressat (Nachwelt) ergänzen. Die Kritik („arrogant“, „Macht gewinnen“) mit einer Textstelle belegen."),
  bullet("Sprache: überwiegend sicher. Auf Groß-/Kleinschreibung („Gutes“, „Im Folgenden“, „Seine“), Zusammenschreibung und die Kommasetzung achten."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S9", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 12/18 · AFB II 0/10 · AFB III 3/10 = ", { size: 20 }), t("15/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S9 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S9_Solon.docx" : "Korrektur_S9_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
