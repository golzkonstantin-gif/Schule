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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–27 (Kopf: „Geschichte“, 25.11.26)", lines: [
    ["1", "Das Gedicht „Solon, Fragment 36“[[^|Z]] geschrieben", "✓ B: Titel; ◐ B: Textsorte (nur „Gedicht“)"],
    ["2", "von Solon aus etwa 594 v. Chr., handelt von", "✓ B: Autor, Entstehung (594)"],
    ["3", "den Reformen Solons und [[gesellschaftlichen|ug]]", "✓ B: Thema"],
    ["4", "Themen und ist an gebildete, [[adlige|I/f]]", "◐ B: Adressat (erwartet: Nachwelt)"],
    ["5", "Leser adressiert.", "◐ B: Adressat"],
    ["6", "Aus dem ~~Text~~ Gedicht lässt sich schließen,", "✓ D: Selbstdarstellung"],
    ["7", "dass Solon überzeugt und zufrieden mit", "✓ D: Selbstdarstellung"],
    ["8", "seiner Politik ~~war~~ ist. „Als Zeugin meiner Taten", "✓ D: Selbstdarstellung"],
    ["9", "kann ich die schwarze Erde anrufen, die", "✓ D: Selbstdarstellung"],
    ["10", "Mutter der olympischen Götter.“ (Z.1-2)", "✓ D: Selbstdarstellung (Z.1–2)"],
    ["11", "Solon sieht sich als Retter und Helden. „Viele", "✓ D: „Retter und Held“"],
    ["12", "Athener, die in die Fremde verkauft worden", "✓ C: Rückführung (Zitat)"],
    ["13", "waren, führte ich in die Heimat zurück.“[[|Bl]]", "✓ C: Rückführung (Zeile Z.4 fehlt)"],
    ["14", "Solons Reformen erschufen [[erstmals|I/f]]", ""],
    ["15", "Gesetze in Athen, außerdem schaffte ~~er~~", ""],
    ["16", "~~Die~~ er die [[Schuldenknechtschaft|R]] ab[[|Bl]], ~~und~~", "◐ C: Schuldknechtschaft (Beleg Z.5f. fehlt)"],
    ["17", "kaufte [[verksklavte|R]] Bürger frei und ~~teilte~~", "✓ Kontext: Rückkauf"],
    ["18", "teilte das Volk in 4 Vermögensklassen ein.", "◐ Kontext: vier Klassen (nur eine benannt)"],
    ["19", "Bürger [[dürften|M]] ~~erstmals~~ mitbestimmen,", "Kontext: Mitbestimmung"],
    ["20", "aber nicht jeder [[dürfte|M]] Ämter übernehmen.", "✓ Kontext: Ämter"],
    ["21", "Nur Fünfhundertscheffler [[dürften|M]] Ämter", "✓ Kontext: Ämter nur für Fünfhundertscheffler"],
    ["22", "wie Archont ~~werden~~ [[übernehmen|W]] und", "✓ Kontext: Archont"],
    ["23", "so behielt der Adel zum großen Teil", "✓ Urteil: Contra (Adel behält Macht)"],
    ["24", "[[ihre|G]] Macht. Die Reformen sollten das", "◐ D: Absicht der Reformen"],
    ["25", "bürgerliche Volk zufrieden stellen und", "◐ D: Absicht der Reformen"],
    ["26", "einen Krieg um die Macht zu(?) verhindern.", "✓ C: Frieden"],
    ["27", "„Ich aber stellte mich zwischen die", "✓ C: Frieden (Zitat)"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–22", lines: [
    ["1", "streitenden Parteien wie ein Grenzstein.“", "✓ C: Frieden"],
    ["2", "(Z.11-12)", "✓ C: Frieden (Z.11–12)"],
    ["3", "Zusammenfassend lässt sich sagen, dass", "Urteil"],
    ["4", "Solon einen ~~wichtigen~~ ersten Schritt in Richtung", "✓ Urteil: Pro (erster Schritt)"],
    ["5", "Demokratie ~~getan hat~~ gemacht hat.", "✓ Urteil: Pro"],
    ["6", "[[Seine Änderung|W]] in der Politik sollte das", "Wiederholung von S.1 Z.24–26"],
    ["7", "Volk zufrieden stellen und einen Aufstand", ""],
    ["8", "verhindern. [[Trotz alle dem|R]] behielt der", ""],
    ["9", "Adel die Macht.", "✓ Urteil: Contra (Adel behält Macht)"],
    ["10", "Aus heutiger Sicht kann man sagen, dass", "✓ Urteil: Werturteil (heute)"],
    ["11", "Solons Politik keine Demokratie war, da", "✓ Urteil: Werturteil (heute)"],
    ["12", "[[nicht jeder und besonders nicht alle|Lg]] die gleichen", "✓ Urteil: Contra"],
    ["13", "Rechte [[hatte|G]]. Frauen, ~~Und~~ Sklaven und", "✓ Contra: Ausschluss (Frauen, Sklaven)"],
    ["14", "Fremde besaßen keine Rechte, ~~und~~ die", "✓ Contra: Ausschluss (Fremde)"],
    ["15", "meisten Rechte besaßen die, die am", "✓ Contra: Rechte nach Vermögen"],
    ["16", "meisten ~~Geld hatten~~ Reichtum besaßen. Solon betrieb eine", "✓ Contra: Rechte nach Vermögen"],
    ["17", "Timokratie, also ~~mehr~~ wer mehr [[besitz|R]]", "✓ Kontext: Timokratie"],
    ["18", "[[hat|V, Z]] auch die meiste Macht. Somit war", "✓ Kontext: Timokratie (Besitz = Macht)"],
    ["19", "er kein Reformer im ~~Namen~~ Zeichen der", "✓ Urteil zur Themenfrage"],
    ["20", "Gleichberechtigung, sondern sorgte dafür,", "✓ Urteil zur Themenfrage"],
    ["21", "dass der Adel [[ihre|G]] Macht behielt und das", "✓ Urteil: Contra"],
    ["22", "Volk keinen Aufstand [[anfängt|T]].", ""],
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
    [NO, "Themenfrage wird in der Einleitung nicht benannt", "S.1 Z.1–5"],
    [HALF, "Aufsatz berücksichtigt sie im Urteil: „kein Reformer im Zeichen der Gleichberechtigung“", "S.2 Z.19–20"],
  ], 2, "1"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: „Solon, Fragment 36“", "S.1 Z.1"],
    [OK, "Autor: Solon", "S.1 Z.1–2"],
    [OK, "Thema: Reformen Solons und gesellschaftliche Themen", "S.1 Z.2–4"],
    [HALF, "Textsorte: nur „Gedicht“ (politisch / subjektive Quelle fehlt)", "S.1 Z.1"],
    [OK, "Entstehung: etwa 594 v. Chr.", "S.1 Z.2"],
    [HALF, "Adressat: „gebildete, adlige Leser“ (erwartet: Nachwelt)", "S.1 Z.4–5"],
  ], 6, "4"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [NO, "Schulden erlassen (Z.2): nicht genannt", ""],
    [OK, "Rückführung von Sklaven (Z.4): wörtliches Zitat, Zeilenangabe fehlt; „kaufte versklavte Bürger frei“", "S.1 Z.11–13, Z.17"],
    [HALF, "Abschaffung der Schuldknechtschaft (Z.5f.): genannt, ohne Beleg", "S.1 Z.15–17"],
    [NO, "Angemessenes Recht für alle (Z.8ff.): nicht genannt", ""],
    [OK, "Frieden / Schlichter (Z.10ff.): Zitat „zwischen die streitenden Parteien wie ein Grenzstein“ (Z.11–12), Krieg um die Macht verhindern", "S.1 Z.26–S.2 Z.2"],
  ], 10, "3,5"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: „überzeugt und zufrieden“, „Retter und Held“ (Zitat Z.1–2)", "S.1 Z.6–11"],
    [HALF, "Absicht: Reformen sollen das Volk zufrieden stellen und Krieg verhindern (Absicht der Reformen, nicht des Verfassers)", "S.1 Z.24–26; S.2 Z.6–8"],
    [NO, "Hervorhebung gegenüber anderen (Z.10)", ""],
    [NO, "Kritische Betrachtung der Richtigkeit; Rechtfertigung", ""],
  ], 4, "1"),
  crit("(A/B/C/F) Historischer Kontext", [
    [OK, "Timokratie: „wer mehr Besitz hat, hat auch die meiste Macht“", "S.2 Z.16–18"],
    [HALF, "Vier Vermögensklassen genannt, nur die Fünfhundertscheffler benannt; Ernte nicht erklärt", "S.1 Z.18, Z.21"],
    [OK, "Ämter (Archont) nur für Fünfhundertscheffler, Mitbestimmung für alle Bürger", "S.1 Z.19–23"],
    [OK, "Schuldknechtschaft abgeschafft, Versklavte freigekauft", "S.1 Z.15–17"],
    [NO, "Schuldenerlass; Neuverteilung des Landes", ""],
    [OK, "Zeitliche Einordnung: etwa 594 v. Chr.", "S.1 Z.2"],
  ], 6, "4,5"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [HALF, "Kontext einbezogen (Timokratie, Adel, Ausgeschlossene); Quellenbezug im Urteil fehlt", "S.2 Z.3–22"],
  ], 2, "1,5"),
  crit("Begründetes Urteil zur Themenfrage", [
    [OK, "Eindeutig: „kein Reformer im Zeichen der Gleichberechtigung“, dazu „erster Schritt in Richtung Demokratie“ und Werturteil „aus heutiger Sicht“", "S.2 Z.3–22"],
  ], 2, "2"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: erster Schritt in Richtung Demokratie, Bürger dürfen mitbestimmen", "S.1 Z.19; S.2 Z.4–5"],
    [OK, "Contra: Adel behält die Macht, Ämter nur für Fünfhundertscheffler", "S.1 Z.20–24; S.2 Z.8–9"],
    [OK, "Contra: Timokratie, Rechte und Macht nach Besitz", "S.2 Z.15–18"],
    [OK, "Contra: Frauen, Sklaven und Fremde ohne Rechte", "S.2 Z.12–14"],
    [NO, "Pro: Schuldknechtschaft / Gesetze für Mächtige und Schwache im Urteil nicht genutzt", ""],
  ], 6, "5"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S6: korrigierte Fassung und EWH"),
  p(t("Name: S6", { color: MUTED }), { after: 60 }),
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
  bullet("Knapp und klar gegliedert. Die beiden Zitate (Z.1–2 und Z.11–12) passen und sind richtig gedeutet („Retter und Held“, Grenzstein zwischen den Parteien)."),
  bullet("Das Urteil ist eindeutig („kein Reformer im Zeichen der Gleichberechtigung“) und enthält vier Argumente: Adel behält die Macht, Timokratie, Frauen, Sklaven und Fremde. Das Sachurteil („erster Schritt“) steht neben dem Werturteil („aus heutiger Sicht“)."),
  bullet("Die Timokratie wird treffend erklärt („wer mehr Besitz hat, hat auch die meiste Macht“). Die Ämter sind richtig zugeordnet (Archont nur für Fünfhundertscheffler)."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Einleitung: Themenfrage benennen. Textsorte genauer (politisches Gedicht, subjektive Quelle). Adressat ist die Nachwelt, nicht „adlige Leser“."),
  bullet("Inhalt vollständig und belegt: Schuldenerlass (Z.2) und „Recht für alle“ (Z.8ff.) fehlen. Zeilenangaben bei Rückführung (Z.4) und Schuldknechtschaft (Z.5f.)."),
  bullet("Position und Absicht des Verfassers statt der Absicht der Reformen. Die Selbstdarstellung kritisch prüfen (stimmt „Retter und Held“?) und die Abgrenzung (Z.10) ansprechen."),
  bullet("Fachlich: „erschufen erstmals Gesetze“ stimmt nicht (Drakon hatte schon Gesetze). Die vier Klassen benennen. Sprache: „dürften“ statt „durften“, „der Adel … seine Macht“, Tempus, Auslassung („hat auch“)."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S6", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 8/18 · AFB II 5/10 · AFB III 8/10 = ", { size: 20 }), t("21/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S6 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S6_Solon.docx" : "Korrektur_S6_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
