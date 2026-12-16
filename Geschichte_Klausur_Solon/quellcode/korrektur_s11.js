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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–28 (Seitenzahl „1“; Randzeichen der Lehrkraft nicht übernommen, eigene Korrektur)", lines: [
    ["1", "Die [[Interpretation zeigt|A]] die Themenfrage: Solon –", "✓ A: Themenfrage"],
    ["2", "ein Reformer im Zeichen der Gleichberechtigung?", "✓ A: Themenfrage"],
    ["3", "Ich beurteile das Material, das politische Selbstverständnis", ""],
    ["4", "des Verfassers, die Änderungen im politischen Sinne und", ""],
    ["5", "stelle ein begründetes Urteil anhand dieser Themenfrage auf.", ""],
    ["6", "Die Quelle Solon über seine Reformen wurde um 594 v. Chr.", "◐ B: Titel; ✓ B: Entstehung (594)"],
    ["7", "von Solon verfasst und ist ein [[informierender Text|Fs]].", "✓ B: Autor; ✗ B: Textsorte (informierender Text)"],
    ["8", "Die Quelle handelt von Solons Taten als Gesetzgeber und", "✓ B: Thema"],
    ["9", "wie er Gutes bewirkt. Sie richtet sich an gebildete", "◐ B: Adressat (erwartet: Nachwelt)"],
    ["10", "Leser.", "◐ B: Adressat"],
    ["11", "[[In (Z. 1-3)|G]] schreibt Solon, dass er durch sein politisches", "◐ C: Wirken (Z.1–3)"],
    ["12", "Wirken [[wesentliches|R]] in Athen verändert hat.", ""],
    ["13", "Er berichtet, wie er viele Athener, die [[abgeschoben|Ww]]", "✓ C: Rückführung (Z.3–6)"],
    ["14", "worden sind, in ihre Heimat zurückführte. Außerdem", "✓ C: Rückführung"],
    ["15", "hält er fest, [[dass es|G]] Menschen, die in unwürdiger", "✓ C: Schuldknechtschaft (Z.3–6)"],
    ["16", "Knechtschaft lebten, befreite (Z. 3-6).", "✓ C: Schuldknechtschaft (Z.3–6)"],
    ["17", "Er sagt zusätzlich, dass er es durch die Macht des", "◐ D: Selbstdarstellung (Z.7–8)"],
    ["18", "Gesetzes erreicht [[hatte|T]] und dass er das erfüllt hat, was", "◐ D: Selbstdarstellung (Versprechen erfüllt)"],
    ["19", "er den Athenern versprochen hat (Z. 7-8).", "◐ D: Selbstdarstellung"],
    ["20", "In (Z. 8-12) [[verfasst|Ww]] Solon, dass er für die Reichen", "✓ C: Recht für alle (Z.8–12)"],
    ["21", "und Armen gleiche Gesetze [[gemacht|A]] hat. Außerdem", "✓ C: Gesetze für Mächtige und Schwache"],
    ["22", "schreibt er, dass[[^|Z]] wenn ein anderer seine Macht bekommen", "✓ D: Hervorhebung gegenüber anderen (Z.10)"],
    ["23", "hätte, dieser nicht in der Lage wäre, Gutes für das Volk", "✓ D: Hervorhebung gegenüber anderen"],
    ["24", "zu tun, wie es Solon selbst tat.", "✓ D: Hervorhebung"],
    ["25", "Die Kernaussage dieser Quelle ist, dass Solon sich", "✓ D: Selbstdarstellung (Kernaussage)"],
    ["26", "als perfekter Gesetzgeber Athens sieht.[[|Bl]]", "✓ D: Selbstdarstellung (ohne Zeilenbeleg)"],
    ["27", "Er kommt zu dieser Annahme, weil er die ~~Schu~~", "Begründung der Kernaussage"],
    ["28", "Schuldknechtschaft zum Teil abgeschafft hat und weil er", "✓ Kontext: Schuldknechtschaft"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–28", lines: [
    ["1", "[[abgeschobene|Ww]] Athener in ihre Heimat zurückführte.", "✓ Kontext: Rückführung / Rückkauf"],
    ["2", "Dies waren [[wesentliche Veränderung|G]] in der gesellschaftlichen", "✓ Kontext: gesellschaftliche Ordnung"],
    ["3", "Ordnung, er hat aber noch ein [[Verfassungsschaubild|Fs]] eingeführt.", "◐ Kontext: Vermögensklassen (Fachbegriff fehlt)"],
    ["4", "Dieses ~~Verfassungsscha~~ Verfassungsschaubild [[basierte im politischen|A]]", "✓ Kontext: Rechte nach Besitz"],
    ["5", "[[Sinne|A]] und hing vom Besitz ab. Um zu erläutern: Je mehr", "✓ Kontext: Timokratie (Besitz = Macht)"],
    ["6", "Geld [[du|A]] hast, desto mehr konntest [[du|A]] bestimmen. Solon", "✓ Kontext: Timokratie"],
    ["7", "[[herrschte|I/f]] also [[Timokratisch|R]]. Diese Reform wirkt also", "✓ Kontext: Timokratie (benannt)"],
    ["8", "doch nicht so, als wäre Solon ein perfekter [[Herrscher|I/f]]", "◐ D: kritische Betrachtung der Selbstdarstellung"],
    ["9", "gewesen.", ""],
    ["10", "Solon ist zum Teil ein Reformer im Zeichen der Gleichberechti-", "✓ Urteil: Teilurteil zur Themenfrage"],
    ["11", "gung, weil er die Schuldknechtschaft abgeschafft und", "✓ Urteil: Pro (Schuldknechtschaft)"],
    ["12", "Athener zurück in ihre Heimat [[führte|T]]. Diese gesellschaft-", "✓ Urteil: Pro (Rückführung)"],
    ["13", "lichen Taten sprechen auch [[für seine Aussagen|A]] und die", "✓ Urteil: Quellenbezug"],
    ["14", "Themenfrage. Im politischen Sinne ist jedoch das", "✓ Urteil: Contra"],
    ["15", "Verfassungsschaubild ungleichberechtigt, [[weil es vom Besitz|S]]", "✓ Urteil: Contra (Mitbestimmung nach Vermögen)"],
    ["16", "[[abhing, wie man mitbestimmen durfte|S]].[[|Bl]]", "✓ Urteil: Contra (Mitbestimmung nach Vermögen)"],
    ["17", "Gemessen am Maßstab der heutigen Gleichheit, halte ich", "✓ Urteil: Vergleich mit heute"],
    ["18", "Solons Reformen für ~~als~~ unvollständig. Die Abschaffung der", "✓ Urteil: Teilurteil"],
    ["19", "Schuldknechtschaft und die Rettung der [[abgeschobenen|Ww]] Athener", "✓ Urteil: Pro"],
    ["20", "waren gesellschaftlich wichtig, aber das Verfassungsschaubild", "✓ Urteil: Pro / Contra"],
    ["21", "ist auf jeden Fall nicht gleichberechtigt. [[Zu allem erst|R]]", "✓ Urteil: Contra"],
    ["22", "konnten Frauen überhaupt nicht mitbestimmen und hatten keine", "✓ Urteil: Contra (Ausschluss der Frauen)"],
    ["23", "Rechte, [[was sie heute dürfen und unverständlich wäre|B]].", "✓ Urteil: Vergleich mit heute"],
    ["24", "[[Dazu kommt, dass das Verfassungsschaubild vom Besitz abhing|W]],", "Wiederholung von Z.14–16"],
    ["25", "[[weil es heutzutage völlig egal ist|Lg]], [[wieviel|R]] Geld du hast", "◐ Urteil: Vergleich mit heute (Begründung unlogisch)"],
    ["26", "in der Politik. Außerdem würde es [[doch so gar kein Sinn|A]]", "◐ Urteil: Bewertung"],
    ["27", "machen, [[wie Solon sich dies eingeführt hatte|S]].", ""],
    ["28", "Alles in allem lässt sich sagen, dass Solon kein perfekter", "✓ Urteil: Fazit"],
  ] },
  { title: "Seite 3 des Originals", sub: "Zeilen 1–4 (Seitenzahl „2“)", lines: [
    ["1", "Reformer im Zeichen der Gleichberechtigung ist, aber", "✓ Urteil: Fazit zur Themenfrage"],
    ["2", "Gutes für Athen bewirkt. ~~Man~~ Man kann sagen, [[er war|M]]", "✓ Urteil: Fazit"],
    ["3", "auf einem guten Weg für Gleichberechtigung durch", "✓ Urteil: Fazit"],
    ["4", "seine Taten, aber nicht perfekt.", ""],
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
    [OK, "Themenfrage benannt: „Solon – ein Reformer im Zeichen der Gleichberechtigung?“", "S.1 Z.1–2"],
    [OK, "Aufsatz bezieht sich im Urteil darauf", "S.2 Z.10–16; S.3 Z.1–4"],
  ], 2, "2"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [HALF, "Titel: „Solon über seine Reformen“ (Fragment 36 nicht genannt)", "S.1 Z.6"],
    [OK, "Autor: Solon", "S.1 Z.7"],
    [OK, "Thema: Solons Taten als Gesetzgeber", "S.1 Z.8"],
    [NO, "Textsorte: „informierender Text“ (erwartet: subjektive Quelle, politisches Gedicht)", "S.1 Z.7"],
    [OK, "Entstehung: um 594 v. Chr.", "S.1 Z.6"],
    [HALF, "Adressat: „gebildete Leser“ (erwartet: Nachwelt)", "S.1 Z.9–10"],
  ], 6, "3"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [NO, "Schulden erlassen (Z.2): nicht genannt", ""],
    [OK, "Rückführung von Sklaven (Z.4): Zeilenangabe Z.3–6, Paraphrase", "S.1 Z.13–14"],
    [OK, "Abschaffung der Schuldknechtschaft (Z.5f.): Zeilenangabe Z.3–6", "S.1 Z.15–16"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): gleiche Gesetze für Reiche und Arme (Z.8–12)", "S.1 Z.20–21"],
    [NO, "Frieden / Schlichter (Z.10ff.): nicht genannt", ""],
  ], 10, "4,5"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: „perfekter Gesetzgeber“, Versprechen erfüllt (Z.7–8)", "S.1 Z.17–19, Z.25–26"],
    [OK, "Hervorhebung gegenüber anderen (Z.10): „wenn ein anderer … nicht in der Lage wäre“", "S.1 Z.22–24"],
    [NO, "Absicht des Verfassers nicht benannt", ""],
    [HALF, "Kritische Betrachtung: „perfekter Herrscher“ wird mit dem Besitz-Prinzip in Frage gestellt", "S.2 Z.7–9"],
  ], 4, "1,5"),
  crit("(A/B/C/F) Historischer Kontext", [
    [OK, "Timokratie benannt und erklärt: „je mehr Geld, desto mehr bestimmen“", "S.2 Z.3–7"],
    [NO, "Vier Vermögensklassen / Ämter nach Einkommen nicht genannt", ""],
    [OK, "Schuldknechtschaft abgeschafft, abgeschobene Athener zurückgeführt", "S.1 Z.27–S.2 Z.1"],
    [NO, "Neuverteilung des Landes, Schuldenerlass nicht genannt", ""],
    [OK, "Zeitliche Einordnung: um 594 v. Chr.", "S.1 Z.6"],
  ], 6, "1,5"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [OK, "Quelle (Schuldknechtschaft, Rückführung) und Kontext (Timokratie, Frauen) einbezogen", "S.2 Z.10–23"],
  ], 2, "1,5"),
  crit("Begründetes Urteil zur Themenfrage", [
    [OK, "Teilurteil („zum Teil ein Reformer“, „unvollständig“), begründet; Fazit „auf einem guten Weg“", "S.2 Z.10; S.3 Z.1–4"],
  ], 2, "2"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Schuldknechtschaft abgeschafft, Rückführung (gesellschaftlich wichtig)", "S.2 Z.11–13, Z.18–20"],
    [OK, "Contra: Mitbestimmung nach Besitz", "S.2 Z.14–16"],
    [OK, "Contra: Frauen ohne Rechte, gemessen am heutigen Maßstab", "S.2 Z.21–23"],
    [HALF, "Contra: heute egal, wie viel Geld jemand hat (Begründung unlogisch)", "S.2 Z.24–27"],
    [NO, "Pro: Gesetze für Mächtige und Schwache im Urteil nicht genutzt", ""],
  ], 6, "5"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S11: korrigierte Fassung und EWH"),
  p(t("Name: S11", { color: MUTED }), { after: 60 }),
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
  bullet("Klarer Aufbau mit Themenfrage am Anfang, Quelleninhalt mit Zeilenangaben (Z.1–3, 3–6, 7–8, 8–12) und einem eigenen Urteilsteil. Das Fazit greift die Themenfrage wieder auf."),
  bullet("Der Kontext ist gut genutzt: Die Timokratie wird benannt und treffend erklärt („je mehr Geld, desto mehr bestimmen“). Daraus wird ein tragfähiges Contra-Argument."),
  bullet("Das Urteil ist abgewogen („zum Teil ein Reformer“) und hat Pro, Contra und den Maßstab der heutigen Gleichheit (Frauen ohne Rechte). Die Selbstdarstellung wird erkannt und kritisch geprüft."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Einleitung: Textsorte richtig bestimmen (politisches Gedicht / Elegie, subjektive Quelle), Fragment 36 nennen, Adressat Nachwelt. Der Arbeitsauftrag (S.1 Z.3–5) muss nicht wiederholt werden."),
  bullet("Inhalt: Schuldenerlass (Z.2) und Frieden / Schlichter (Z.10ff.) fehlen. Absicht des Verfassers benennen. Fachbegriffe verwenden (Vermögensklassen statt „Verfassungsschaubild“, Solon als Gesetzgeber statt „Herrscher“). Vier Klassen und Ämter nennen."),
  bullet("Urteil: Das Argument „wenn es heute egal ist, wie viel Geld jemand hat“ steht als Begründung („weil“) und ist logisch nicht tragfähig. Der Besitz-Gedanke wiederholt sich (S.2 Z.14–16 und Z.24). Argumente mit Beleg aus der Quelle stützen."),
  bullet("Sprache: Ausdruck (du-Form, „doch so gar kein Sinn“), Fachbegriff „abgeschoben“ (die Quelle spricht von Verkauf in die Fremde), Tempus in Nebensätzen („hatte“, „führte“) und Satzbau überarbeiten."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S11", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 9/18 · AFB II 3/10 · AFB III 8/10 = ", { size: 20 }), t("20/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S11 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S11_Solon.docx" : "Korrektur_S11_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
