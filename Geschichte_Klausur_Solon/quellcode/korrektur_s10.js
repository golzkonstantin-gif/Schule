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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–28 (Datum 26.11.26; Handschrift schwer lesbar, Lesungen teils unsicher)", lines: [
    ["1", "In der historischen Quelle aus Solons Fragment 36 Verse 1-27, stammend aus den", "✓ B: Titel (Fragment 36, V. 1–27)"],
    ["2", "politischen Elegien aus der griechischen Antike um 594 v. Chr.[[^|Z]] welches von Solon für gebildete", "✓ B: Textsorte (politische Elegie), Entstehung (594)"],
    ["3", "historische Leser geschrieben wurde (?)[[^|Z]] geht es darum dass Solon für seine Taten stand, [[der im Text|St]]", "◐ B: Autor, Adressat (gebildete Leser); ◐ B: Thema"],
    ["4", "Z. 10-11 „hätte ein anderer die Macht erhalten, so hätte er das Volk nicht", "✓ D: Selbstdarstellung, Hervorhebung (Zitat Z.10–11)"],
    ["5", "zurückgehalten / bevor er alles durcheinandergebracht hätte“ sagt[[^|Z]] was uns zeigt[[^|Z]] dass", "✓ D: Selbstdarstellung"],
    ["6", "Solon von seinen Taten überzeugt war. Solon hatte mit seiner Reform die", "✓ D: Position („überzeugt“)"],
    ["7", "Schuldknechtschaft [[verabschiedet|Ww]] und die verkauften Sklaven zurückgekauft[[|Bl]],", "✓ C: Schuldknechtschaft, Rückführung (ohne Zeile)"],
    ["8", "außerdem entzog er dem Adel Macht[[^|Z]] weil dadurch nun auch Theten [[bspw.|A]] wählen", "✓ Kontext: Theten, Mitbestimmung"],
    ["9", "durften. Solon hatte mit seiner Reform Gleichberechtigung erreicht[[^|Z]] wie er", "◐ Urteil: Position Solons"],
    ["10", "auch selber schreibt in Z. 9 „für jeden ein angemessenes Recht“. [[Zum wesentlichen|R]]", "✓ C: Recht für alle (Zitat Z.9)"],
    ["11", "veränderte sich durch die Reform [[das|R]] es keine Sklaven oder", "✓ Kontext: Schuldknechtschaft abgeschafft"],
    ["12", "Schuldknechtschaft mehr gab [[dem Adel entzogen damit auch|St]] [[macht|R]]", "◐ Kontext: Adel verliert Macht"],
    ["13", "[[da sie nun richtige Arbeiter brauchten und keine Schulden mehr vergeben|Zg]]", "◐ Kontext: Schulden (Erlass)"],
    ["14", "konnten, dafür behielten sie das Land[[^|Z]] [[was die ärmeren also die Theten und|Zg]]", "◐ Kontext: Land"],
    ["15", "[[Bauern arm hieß|Zg]][[^|Z]] doch dafür durften sie nun an [[wahlen|R]] [[Teil nehmen|R]].", "✓ Kontext: Wahlrecht für Theten"],
    ["16", "Um das [[wesentliche|R]], gesellschaftliche und [[politische|R]][[^|Z]] was geändert wurde", "Zusammenfassung"],
    ["17", "zusammenzufassen[[^|Z]] es bestand nun das gleiche Recht, sowie Strafen für", "✓ C: Recht für alle (gleiches Recht, gleiche Strafen)"],
    ["18", "[[Alle|R]].", ""],
    ["19", "[[zur|R]] Themenfrage „Solon – ein Reformer im Zeichen der Gleichberechtigung?“", "✓ A: Themenfrage (erst im Urteil)"],
    ["20", "kann man aus damaliger [[sicht|R]], also 594 v. Chr[[^|Z]] sagen [[das|R]] dies erreicht wurde", "✓ Urteil: Sicht der Zeit"],
    ["21", "da Bauern aus Schulden und Schuldknechtschaft befreit wurden, und der", "✓ Urteil: Pro (Schuldknechtschaft)"],
    ["22", "Adel dadurch an Macht verloren hat sowie durch das [[wahlrecht|R]] was nun", "✓ Urteil: Pro (Adel verliert Macht, Wahlrecht)"],
    ["23", "auch für Theten und Bauern galt.", "✓ Urteil: Pro (Wahlrecht)"],
    ["24", "Aus der heutigen [[sicht|R]] ~~ist~~ hat Solons Reform nur [[Teilweise|R]] ein [[zeichen|R]]", "✓ Urteil: heutige Sicht"],
    ["25", "für die Gleichberechtigung gesetzt[[^|Z]] da er keine Frauen einbezogen hat in die", "✓ Urteil: Contra (Frauen ausgeschlossen)"],
    ["26", "[[wahlen|R]] oder die Bauern und Theten in die [[ämter|R]] oder [[gerichte|R]] eingesetzt", "✓ Urteil: Contra (Ämter nur für Reiche)"],
    ["27", "hat[[^|Z]] wodurch die Armen Theten und Bauern arm blieben und die [[ständigen|Ww]] 500", "✓ Urteil: Contra (Vermögen entscheidet)"],
    ["28", "Scheffler [[Reich|R]] blieben[[^|Z]] was er damit aber [[nicht wollte|Lg]] war die [[verhinderung|R]]", "◐ D: Absicht (Bürgerkrieg)"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–11", lines: [
    ["1", "eines Bürgerkriegs oder das [[hinauszögern|R]] des Bürgerkriegs. [[Für die Reform solon steht|G]]", "✓ C: Frieden (Bürgerkrieg verhindert)"],
    ["2", "aber auch noch aus heutiger [[sicht|R]] [[das|R]] [[man alle|G]] ob Theten oder 500 Scheffler", "✓ Urteil: Pro (alle frei, gleiche Rechte)"],
    ["3", "frei waren und wählen durften sowie die gleichen Strafen erhielten. Zusammen-", "✓ Urteil: Pro"],
    ["4", "fassend würde ich [[deutlich|A]] gemessen [[am heutigen Standard|A]] sagen[[^|Z]] Er hat mit seiner", "✓ Urteil: Teilurteil"],
    ["5", "Politik nur [[Teilweise|R]] Gleichberechtigung geschaffen[[^|Z]] was er aber schuf ist der", "✓ Urteil: Teilurteil"],
    ["6", "Grundbaustein der heutigen Politik.", "✓ Urteil: Ausblick Demokratie"],
    ["7", "[[Allgemein zusammengefasst|W]] kann man sagen[[^|Z]] Solon war davon überzeugt", "✓ D: Position (überzeugt)"],
    ["8", "mit seiner Reform Gleichberechtigung zu schaffen[[^|Z]] [[was aus damaliger (?) nicht stimmt|Lg]]", "◐ Urteil: Widerspruch zu S.1 Z.20"],
    ["9", "aber aus heutiger [[nicht nur Teilweise|Lg]] dennoch hat er einen Bürgerkrieg", "✓ C: Frieden / D: Absicht"],
    ["10", "hinausgezögert (verhindert) und [[dem|G]] Grundstein für die heutige Demokratie", "✓ Urteil: Ausblick Demokratie"],
    ["11", "gelegt.", ""],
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
    [NO, "Themenfrage wird in der Einleitung nicht benannt", "S.1 Z.1–4"],
    [OK, "Themenfrage vor dem Urteil benannt: „Solon – ein Reformer im Zeichen der Gleichberechtigung?“", "S.1 Z.19"],
  ], 2, "1"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: Fragment 36, V. 1–27", "S.1 Z.1"],
    [HALF, "Autor: Solon, nur beiläufig („von Solon … geschrieben“)", "S.1 Z.2–3"],
    [HALF, "Thema: „darum, dass Solon für seine Taten stand“ (Reformen erst später)", "S.1 Z.3"],
    [OK, "Textsorte: politische Elegien", "S.1 Z.1–2"],
    [OK, "Entstehung: um 594 v. Chr., griechische Antike", "S.1 Z.2"],
    [OK, "Adressat: „gebildete historische Leser“", "S.1 Z.2–3"],
  ], 6, "4"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [HALF, "Schulden erlassen (Z.2): nur „aus Schulden befreit“, keine Zeile", "S.1 Z.21"],
    [HALF, "Rückführung von Sklaven (Z.4): „Sklaven zurückgekauft“, keine Zeile", "S.1 Z.7"],
    [HALF, "Abschaffung der Schuldknechtschaft (Z.5f.): genannt, keine Zeile", "S.1 Z.6–7"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): Zitat „für jeden ein angemessenes Recht“ (Z.9)", "S.1 Z.10"],
    [OK, "Frieden / Schlichter (Z.10ff.): Zitat Z.10–11, Bürgerkrieg verhindert", "S.1 Z.4–5; S.2 Z.1, Z.9–10"],
  ], 10, "5"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: „von seinen Taten überzeugt“", "S.1 Z.6; S.2 Z.7"],
    [OK, "Hervorhebung gegenüber anderen: Zitat „hätte ein anderer die Macht erhalten …“ (Z.10–11)", "S.1 Z.3–5"],
    [HALF, "Absicht: Bürgerkrieg verhindern (Satz S.1 Z.28 widersprüchlich)", "S.1 Z.28–S.2 Z.1; S.2 Z.9"],
    [HALF, "Kritische Betrachtung: Prüfung der Richtigkeit nur über Vergleich mit heute", "S.1 Z.24–S.2 Z.6"],
  ], 4, "1,5"),
  crit("(A/B/C/F) Historischer Kontext", [
    [NO, "Timokratie nicht genannt", ""],
    [OK, "Theten und 500 Scheffler benannt; Ämter und Gerichte nur für die Reichen", "S.1 Z.8, Z.26–28"],
    [OK, "Wahlrecht für Theten und Bauern; Adel verliert Macht", "S.1 Z.8–9, Z.14–15, Z.22–23"],
    [OK, "Schuldknechtschaft abgeschafft, Versklavte zurückgekauft; Land bleibt beim Adel (unklar formuliert)", "S.1 Z.6–7, Z.11–14"],
    [OK, "Zeitliche Einordnung: um 594 v. Chr.", "S.1 Z.2, Z.20"],
  ], 6, "0"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [OK, "Quelle und Kontext (Wahlrecht, Ämter, 500 Scheffler, Frauen) einbezogen", "S.1 Z.19–S.2 Z.6"],
  ], 2, "2"),
  crit("Begründetes Urteil zur Themenfrage", [
    [OK, "Urteil getrennt nach damaliger und heutiger Sicht, Teilurteil („nur teilweise“) begründet; Fazit widerspricht sich teilweise", "S.1 Z.19–S.2 Z.11"],
  ], 2, "1"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Bauern aus Schulden und Schuldknechtschaft befreit", "S.1 Z.21"],
    [OK, "Pro: Wahlrecht auch für Theten und Bauern, Adel verliert Macht", "S.1 Z.22–23"],
    [OK, "Contra: Frauen ausgeschlossen, Theten und Bauern nicht in Ämter und Gerichte", "S.1 Z.25–26"],
    [OK, "Contra: Arme bleiben arm, 500 Scheffler bleiben reich", "S.1 Z.27–28"],
    [HALF, "Ausblick: Grundstein der heutigen Demokratie", "S.2 Z.6, Z.10–11"],
  ], 6, "5"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S10: korrigierte Fassung und EWH"),
  p(t("Name: S10", { color: MUTED }), { after: 60 }),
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
  bullet("Sehr gute Kontextkenntnis: Theten und 500 Scheffler werden benannt, Wahlrecht, Ämter und Gerichte, Adel und Frauen sind einbezogen. Das Urteil trennt zwischen damaliger und heutiger Sicht."),
  bullet("Zwei wörtliche Zitate mit Zeilenangaben (Z.9 und Z.10–11) werden sinnvoll genutzt, um Gleichberechtigung und Selbstdarstellung zu belegen."),
  bullet("Pro und Contra sind mit je zwei Argumenten ausgeführt; der Ausblick „Grundbaustein der heutigen Politik“ schließt das Urteil ab."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Einleitung: Themenfrage nennen, Autor und Thema klar benennen, Sätze nicht verschachteln („geht es darum, dass Solon für seine Taten stand, der im Text …“)."),
  bullet("Zeilenangaben auch bei Schuldenerlass, Rückführung und Abschaffung der Schuldknechtschaft ergänzen (Z.2, 4, 5f.). Timokratie benennen. Die Begründung für den Land- und Machtverlust des Adels (S.1 Z.11–15) ist schwer nachvollziehbar (Zg)."),
  bullet("Das Urteil widerspricht sich in Teilen (S.1 Z.20 „erreicht“, S.2 Z.8 „stimmt nicht“; „nicht nur Teilweise“) und das Fazit wiederholt sich. Die Absicht (Bürgerkrieg verhindern) klar formulieren."),
  bullet("Sprache: Groß- und Kleinschreibung (Sicht, Wahlen, Ämter, Teilweise), dass/das, Kommas vor Nebensätzen (Z) und Satzbau überarbeiten. Die Handschrift ist sehr klein und schwer lesbar."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S10", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 10/18 · AFB II 1/10 · AFB III 8/10 = ", { size: 20 }), t("19/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S10 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S10_Solon.docx" : "Korrektur_S10_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
