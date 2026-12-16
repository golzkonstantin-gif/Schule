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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–26 (Kopf: „Klausur“, 25.11.26)", lines: [
    ["1", "In der [[Erzählung|Fs]] „Solon, Fragment 36“ [[Der|St]]", "◐ B: Titel; ✗ B: Textsorte (Erzählung)"],
    ["2", "ein [[informierender|Fs]] Text ist, stammt aus", "✗ B: Textsorte (informierender Text)"],
    ["3", "den politischen Elegien des athenischen", "✓ B: Textsorte (politische Elegie)"],
    ["4", "Gesetzgebers. Es geht um die Reformen von", "◐ B: Autor (Solon erst Z.4–5); ✓ B: Thema"],
    ["5", "Solon (um 594 v. Chr.)[[^|Z]] [[Die um 594 v.|St]]", "✓ B: Entstehung (594)"],
    ["6", "Chr[[^|Z]] entstand. Dieser Text wurde für ge-", "✓ B: Entstehung (Wiederholung)"],
    ["7", "bildete Leser geschrieben.", "◐ B: Adressat (erwartet: Nachwelt)"],
    ["8", "[[Der verfassers|G]] vom Text [[bevorzugt seine|A]]", "✓ D: Selbstdarstellung"],
    ["9", "Taten[[^|Z]] da er vielen Menschen geholfen", "✓ D: Selbstdarstellung (positiv)"],
    ["10", "hat.[[|Bl]] Er hat die Schuldknechtschaft", "◐ C: Schuldknechtschaft"],
    ["11", "[[verbannt|Ww]] , also Bauern durften nicht", "Kontext: Abschaffung der Schuldknechtschaft"],
    ["12", "mehr versklavt werden, [[wen|R]] sie [[schulden|R]]", "✓ Kontext: Schuldknechtschaft"],
    ["13", "hatten, zudem hat er die Bürger in", ""],
    ["14", "4 [[klassen|R]] eingeteilt, durch deren [[vermö-|R]]", "◐ Kontext: vier Klassen (nicht benannt)"],
    ["15", "[[gen|R]] [[und Solon wollte|St]] die Bürgerkrise", "✓ D: Absicht (Bürgerkrise beseitigen)"],
    ["16", "beseitigen, [[sogenant|R]] eine Timokratie[[.|Z]]", "✓ Kontext: Timokratie (nicht erklärt)"],
    ["17", "[[In folgenden|G]] Z. 3-4 wird [[mit geteilt|R]] [[das|R]]", "✓ C: Rückführung (Z.3–4)"],
    ["18", "viele Athener die verkauft wurden, wurd-", "✓ C: Rückführung"],
    ["19", "en wieder [[zurück geholt|R]]. Dadurch [[könn-|G]]", "✓ C: Rückführung; ◐ Kontext: Rückkauf"],
    ["20", "[[ten|G]] keiner mehr verkauft werden[[^|Z]]", "✓ C: Rückführung"],
    ["21", "nur [[wen er man|St]] [[schulden|R]] hatte. In Zeile", "✓ C: Schuldknechtschaft (Z.5–6)"],
    ["22", "5-6 wird mitgeteilt, [[die, die|R]] in un-", "✓ C: Schuldknechtschaft (Z.5–6)"],
    ["23", "würdiger Knechtschaft lebten wurden", "✓ C: Schuldknechtschaft"],
    ["24", "befreit, das heißt, die in [[schuldknecht|R]]", "✓ C: Schuldknechtschaft"],
    ["25", "[[leben|T]] wurden befreit. [[In folgenden|G]]", ""],
    ["26", "Z. 8-10 steht [[das|R]], er für die mächt-", "✓ C: Recht für alle (Z.8–10)"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–26", lines: [
    ["1", "igen und schwachen ein [[gleichmä-|Ww]]", "✓ C: Recht für alle (Z.8–10)"],
    ["2", "[[ßiges|Ww]] Gesetz erschaffen hat mit angemessen(?)", "✓ C: Recht für alle (Z.8–10)"],
    ["3", "Dadurch durfte jeder wählen[[^|Z]] aber", "◐ Kontext: Mitbestimmung"],
    ["4", "nur die Männer[[^|Z]] die [[über 21|Fs]] wa-", "✗ nicht in der Quelle / Kontext: Wahlalter"],
    ["5", "ren, Frauen, Sklaven[[,|Z]] oder [[Personen|Ww]]", "✓ Urteil: Contra (Ausschluss Frauen, Sklaven)"],
    ["6", "von außen durften nicht bei den", "✓ Urteil: Contra (Ausschluss)"],
    ["7", "Wahlen teilnehmen. In der letzten", "✓ Urteil: Contra"],
    ["8", "Zeile 12 wird verdeutlicht[[^|Z]] [[das|R]] er", "✓ C: Frieden (Z.12)"],
    ["9", "sich zwischen den zwei streitenden", "✓ C: Frieden (Z.12)"],
    ["10", "Parteien [[stellte|G]]. [[Nur so|A]] [[letz endlich|R]]", "✓ C: Frieden"],
    ["11", "kam es dazu[[^|Z]] [[das|R]] Solon um 594 v[[^|Z]]", "✓ Kontext: Solon um 594 gewählt"],
    ["12", "Chr[[^|Z]] gewählt wurde[[^|Z]] da es zwischen", "✓ Kontext: Bürgerkonflikt"],
    ["13", "den Reichen und den Armen ein [[Bürger konflikt|R]]", "✓ Kontext: Gegensatz Arm / Reich"],
    ["14", "gab.", ""],
    ["15", "Heutzutage sieht alles [[anderes|G]] aus,", "✓ Urteil: Vergleich mit heute"],
    ["16", "da es keine Timokratie ist [[sondern,|Z]]", "✓ Urteil: Timokratie – Demokratie"],
    ["17", "eine Demokratie. Ob Reich oder [[Arme|G]][[^|Z]]", "✓ Urteil: Vergleich mit heute"],
    ["18", "jeder hat die gleiche Chance sich", ""],
    ["19", "weiter zu entwickeln. Selbst Frauen", ""],
    ["20", "dürfen [[mit wählen|R]] und haben gen-", "✓ Urteil: Frauen heute gleichberechtigt"],
    ["21", "au die gleichen Rechte wie Männer.", ""],
    ["22", "Niemand wird mehr verurteilt [[für wer es ist|G]]", ""],
    ["23", "und was er macht.", ""],
    ["24", "Fazit [[aus dem ganz|G]] [[ist, damals|St]]", "✓ Urteil: Fazit"],
    ["25", "haben die Reformen von Solon", "✓ Urteil: Pro (Reformen)"],
    ["26", "[[auch für|A]] [[Positive|R]] [[ereignisse|R]]", "✓ Urteil: Pro (Reformen)"],
  ] },
  { title: "Seite 3 des Originals", sub: "Zeilen 1–8", lines: [
    ["1", "geschaffen, da niemand mehr für", "✓ Urteil: Pro (Schuldknechtschaft)"],
    ["2", "Schulden versklavt wurde", "✓ Urteil: Pro"],
    ["3", "und den Bauern [[finanziel|R]] [[geholfen wurden|G]]", "✓ Urteil: Pro (Hilfe für Bauern)"],
    ["4", "ist. Dies hat die Bürgerkrise beruhigt[[^|Z]] aber", "✓ Urteil: Pro (Bürgerkrise beruhigt)"],
    ["5", "wenn[[,|Z]] man es heute machen würde[[^|Z]]", "◐ Urteil: Bezug zu heute"],
    ["6", "könnte es [[garnicht|R]] mehr funktionieren,", ""],
    ["7", "da man seine Rechte [[kennt|M]] und", "◐ Urteil: Begründung (heute)"],
    ["8", "sich durchsetzen würde", ""],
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
  R: "Rechtschreibung", G: "Grammatik", M: "Modus", T: "Tempus", Z: "Interpunktion",
  Ww: "ungeschickte/falsche Wortwahl", A: "ungeschickter Ausdruck", W: "unbegründete Wiederholung", S: "ungeschickter Satzbau", B: "unklare Beziehungen im Satz", St: "Struktur / Abschnittsgestaltung",
};
const FACH = "I/f Lg Bg Zg Bl Df Fs ug uv".split(" ");
const order = ["I/f", "Lg", "Bg", "Zg", "Bl", "Df", "Fs", "ug", "uv", "R", "G", "M", "T", "Z", "Ww", "A", "W", "S", "B", "St"];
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
    [NO, "Themenfrage wird in der Einleitung nicht benannt", "S.1 Z.1–7"],
    [NO, "Das Fazit ist nicht auf die Themenfrage bezogen (nur „positive Ereignisse“)", "S.2 Z.24–S.3 Z.8"],
  ], 2, "0"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [HALF, "Titel: „Solon, Fragment 36“ (als „Erzählung“ bezeichnet)", "S.1 Z.1"],
    [HALF, "Autor: „athenischer Gesetzgeber“, Solon wird erst später genannt", "S.1 Z.3–5"],
    [OK, "Thema: Reformen von Solon", "S.1 Z.4–5"],
    [HALF, "Textsorte: „politische Elegien“ richtig, aber „informierender Text“ und „Erzählung“ falsch", "S.1 Z.1–3"],
    [OK, "Entstehung: um 594 v. Chr.", "S.1 Z.5–6"],
    [HALF, "Adressat: „gebildete Leser“ (erwartet: Nachwelt)", "S.1 Z.6–7"],
  ], 6, "3"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [NO, "Schulden erlassen (Z.2): nicht genannt", ""],
    [OK, "Rückführung von Sklaven (Z.4): Zeilenangabe, Paraphrase", "S.1 Z.17–20"],
    [OK, "Abschaffung der Schuldknechtschaft (Z.5f.): Zeilenangabe, Paraphrase", "S.1 Z.21–25"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): Zeilenangabe, Paraphrase", "S.1 Z.25–S.2 Z.2"],
    [OK, "Frieden / Schlichter (Z.10ff.): Zeilenangabe (Z.12), Paraphrase", "S.2 Z.7–10"],
  ], 10, "6,5"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: bevorzugt seine Taten, weil er vielen geholfen hat", "S.1 Z.8–10"],
    [OK, "Absicht: Bürgerkrise beseitigen", "S.1 Z.14–16"],
    [NO, "Hervorhebung gegenüber anderen (Z.10)", ""],
    [NO, "Kritische Betrachtung der Richtigkeit; Rechtfertigung", ""],
  ], 4, "1"),
  crit("(A/B/C/F) Historischer Kontext", [
    [HALF, "Timokratie genannt („sogenannt eine Timokratie“), nicht erklärt", "S.1 Z.16"],
    [HALF, "Vier Vermögensklassen genannt, nicht benannt; Ernte, Ämter nicht erklärt", "S.1 Z.13–15"],
    [OK, "Schuldknechtschaft abgeschafft; Rückführung der Verkauften", "S.1 Z.10–25"],
    [NO, "Schuldenerlass; Neuverteilung des Landes", ""],
    [OK, "Zeitliche Einordnung: um 594 v. Chr.; Bürgerkonflikt Arm gegen Reich", "S.1 Z.5; S.2 Z.10–14"],
  ], 6, "1,5"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [HALF, "Kontext einbezogen (Bürgerkonflikt, Ausschluss von Frauen und Sklaven); Quellenbezug im Fazit gering", "S.2 Z.3–14, Z.24–S.3 Z.8"],
  ], 2, "1"),
  crit("Begründetes Urteil zur Themenfrage", [
    [HALF, "Fazit: Reformen schufen „positive Ereignisse“; Bezug zur Themenfrage (Reformer im Zeichen der Gleichberechtigung) fehlt", "S.2 Z.24–S.3 Z.8"],
  ], 2, "1"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: niemand wird mehr für Schulden versklavt, Bauern wird geholfen", "S.3 Z.1–3"],
    [OK, "Pro: Bürgerkrise beruhigt", "S.3 Z.4"],
    [HALF, "Contra: Frauen, Sklaven und Fremde ohne Wahlrecht (im Kontext genannt, nicht als Argument gewertet)", "S.2 Z.3–7"],
    [HALF, "Vergleich mit heute (Demokratie, gleiche Rechte), Urteil „würde heute nicht mehr funktionieren“", "S.2 Z.15–23; S.3 Z.5–8"],
    [NO, "Contra: Mitbestimmung nach Vermögen, Adel behält Einfluss", ""],
  ], 6, "4"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S7: korrigierte Fassung und EWH"),
  p(t("Name: S7", { color: MUTED }), { after: 60 }),
  p([t("Aufbau wie im Original: Seite für Seite, Zeile für Zeile (Heftzeilen). ", { size: 17, color: MUTED }),
     t("Rot wellig", { size: 17, color: RED }), t(" = Fehler mit hochgestelltem Korrekturzeichen (MBJS Anlage 3); ", { size: 17, color: MUTED }),
     t("∧", { size: 17, color: RED, bold: true }), t(" = fehlendes Satzzeichen, ", { size: 17, color: MUTED }),
     t("▸", { size: 15, color: RED, bold: true }), t(" = fehlender Beleg bzw. fehlende Angabe; ", { size: 17, color: MUTED }),
     t("grau durchgestrichen", { size: 17, color: GREY, strike: true }), t(" = Streichung der Schülerin bzw. des Schülers; (?) = Lesart unsicher; „21a“ = Einschub zwischen den Zeilen; X1/X2 = Einfügemarken des Originals.", { size: 17, color: MUTED })], { after: 100 }),
  h2(`${pages[0].title} (${pages[0].sub})`),
  pageTables[0],
  new Paragraph({ children: [new PageBreak()] }),
  h2(`${pages[1].title} (${pages[1].sub})`),
  pageTables[1],
  h2(`${pages[2].title} (${pages[2].sub})`),
  pageTables[2],
  new Paragraph({ children: [new PageBreak()] }),
  h2("Auswertung der Korrekturzeichen"),
  table(fw, frows),
  p(t("Gezählt werden die gesetzten Zeichen in den Tabellen oben. Bei Mehrfachzeichen an einer Stelle zählt jedes Zeichen.", { size: 16, color: MUTED }), { before: 50, after: 100 }),
  h2("Rückmeldung"),
  p(t("Das hat gut funktioniert", { bold: true, color: GREEN }), { after: 30 }),
  bullet("Der Inhalt der Quelle wird vollständig mit Zeilenangaben (Z.3–4, Z.5–6, Z.8–10, Z.12) wiedergegeben; die Reihenfolge folgt dem Text. Die Zeilenangaben sind ein klarer Pluspunkt."),
  bullet("Position und Absicht werden erkannt („bevorzugt seine Taten“, „wollte die Bürgerkrise beseitigen“). Die Timokratie und die vier Klassen werden genannt."),
  bullet("Der Vergleich mit heute (Demokratie, gleiche Rechte, Frauen dürfen wählen) und die Pro-Begründung (niemand mehr für Schulden versklavt, bürgerliche Krise beruhigt) sind eigenständige Gedanken."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Einleitung: Textsorte richtig bestimmen (politisches Gedicht / Elegie, keine „Erzählung“ und kein „informierender Text“), Autor Solon nennen, Themenfrage benennen und im Fazit wieder aufgreifen."),
  bullet("Fachlich: Das Wahlalter „über 21“ steht nicht in der Quelle und ist nicht belegt. Die Timokratie erklären (Rechte nach Vermögen, Ämter nur für die Reichen). Schuldenerlass und Land fehlen."),
  bullet("Urteil: mit Pro und Contra zur Themenfrage argumentieren; der Adel behält Einfluss und die Mitbestimmung hängt am Vermögen. Der Ausschluss von Frauen und Sklaven steht im Kontext, wird aber nicht als Argument genutzt."),
  bullet("Sprache: Rechtschreibung („dass“, „wenn“, „Schulden“), Kommasetzung (Nebensätze), Satzbau (unvollständige Sätze, S.1 Z.1 und Z.5) und Ausdruck. Hier lohnt eine Überarbeitung."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S7", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 9/18 · AFB II 2/10 · AFB III 6/10 = ", { size: 20 }), t("17/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S7 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S7_Solon.docx" : "Korrektur_S7_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
