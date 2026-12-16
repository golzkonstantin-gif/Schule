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
  { title: "Seite 1 des Originals", sub: "Heftzeilen 1–32", lines: [
    ["1", "In dem 6. Jahrhundert gab es in Athen [[gewisse|ug]]", "Bezugsrahmen (Krisen)"],
    ["2", "Krisen. [[Solon wollte|ug]] durch seine Gesetze[[^|Z]] [[das|R]] sich", ""],
    ["3", "jeder [[Gleichberechtigt|R]] fühlt. So stellt sich die Frage:", "✓ A: Themenfrage"],
    ["4", "Solon - ein Reformer im Zeichen der Gleichberechti-", "✓ A: Themenfrage"],
    ["5", "gung? In [[der|G]] vorliegenden politischen Elegien (ein Gedicht", "◐ B: Textsorte (subjektiv fehlt)"],
    ["6", "aus der griechischen Antike), geschrieben von Solon, geht", "✓ B: Autor"],
    ["7", "es um die Reformen[[^|Z]] die Solon im Jahr 594 v.Chr.", "✓ B: Entstehung; Kontext: 594"],
    ["8", "in Athen [[erschuf|Ww]] und durchsetzte. Die Quelle[[^|Z]] welche", ""],
    ["9", "als eine [[historische Schrift|Fs]] [[verfasst ist|S]] ~~heißt~~ aus Solon,", "✓ B: Titel"],
    ["10", "Fragment 36 (nach der ~~Z~~ [[zählung|R]] von West). Solon", "✓ B: Titel"],
    ["11", "schrieb es in Athen und richtete es an gebildete", "◐ B: Adressat"],
    ["12", "und historisch ~~I~~ interessierte Leser.", "◐ B: Adressat (erwartet: Nachwelt)"],
    ["13", "[[In dem|W]] ~~Text~~ [[vorliegendem|G]] Text erklärt Solon,", ""],
    ["14", "dass er der einzige sei, der viele Athener aus der", "✓ D: Selbstdarstellung"],
    ["15", "Sklaverei ~~befreite~~ der Adeligen [[befreite|M]]. (Z.3) Er [[hat|T]]", "✓ C: Rückführung (Z.3)"],
    ["16", "sie nicht nur befreit, sondern brachte sie in ihre (Z.4-5)", "✓ C: Rückführung (Z.4–5)"],
    ["17", "Heimat zurück[[^|Z]] wo sie wieder ihre Sprache erlernten. ~~Dazu~~", "✓ C: Rückführung"],
    ["18", "Er ~~schuf~~ [[erschuf|Ww]], dass es für die Schwachen und", "✓ C: Recht für alle"],
    ["19", "[[den Mächtigen|G]] die gleichen Gesetze gelten, indem", "✓ C: Recht für alle"],
    ["20", "er Recht und Gewalt miteinander [[verband|M]] (Z.6-9).", "✓ C: Recht für alle (Z.6–9)"],
    ["21", "Er meint, dass[[^|Z]] wenn er nicht an der Macht gewesen", "✓ C: Frieden"],
    ["21a", "so hätte [[derjenige|Zg]] das Volk nicht zurückhalten können.  (Einschub)", "✓ C: Frieden / D"],
    ["22", "wäre, „~~so hätte er das Volk nicht zurückgehalten und~~", ""],
    ["23", "~~nicht aufgehört“~~ (Z.11). [[In der Zeit|Ww]] war Solon der", "✓ C: Frieden (Z.11)"],
    ["24", "„[[Grenzstein|uv]]“ (Z.12)[[,|Z]] und stellte sich [[dazwischen|ug]]. Solon", "✓ C: Frieden (Z.12)"],
    ["25", "sah es als [[Selbstverständnis|Ww]][[^|Z]] die ~~Bau~~ Athener zu", ""],
    ["26", "~~verzeihen~~ befreien: [[„Zuvor war sie versklavt, nun ist sie|B]]", "◐ C: Schuldknechtschaft"],
    ["27", "frei.“[[.|Z]][[|Bl]] Diese Aussage bezieht er ~~zuvor~~ auf ~~sei~~ die", "◐ C: Schuldknechtschaft (Z. fehlt)"],
    ["28", "[[Mutter der Olympischen Götter|uv]]. Solon erklärt außerdem,", "◐ (Gaia/Erde nicht benannt)"],
    ["29", "dass er [[die befreie|S]][[^|Z]] die unter unwürdiger Knechtschaft", "◐ C: Schuldknechtschaft"],
    ["30", "~~…~~ leben (Z.6). Dies erreichte er durch die Macht des Ge-", ""],
    ["31", "setzes (Z.7). Die Dinge[[^|Z]] die Solon veränderte[[^|Z]] waren", ""],
    ["32", "X1: Solon meint[[^|Z]] [[das|R]] nur er das alles hätte machen können und kein anderer. Z(10-12)", "✓ D: Abgrenzung (Z.10–12). Einschub X1: gehört nach „(Z.7).“ in Z.31 [Stelle erschlossen]"],
  ] },
  { title: "Seite 2 des Originals", sub: "Heftzeilen 1–31", lines: [
    ["1", "[[zum einen|Zg]], dass er die Schuldknechtschaft beenden", "◐ C: Schuldknechtschaft"],
    ["2", "konnte[[|Bl]]. Er hat den Bauern[[^|Z]] die sich bei den Adeligen", "(Z.5f. nicht belegt)"],
    ["3", "verschuldeten[[^|Z]] [[freigekauft|I/f]]. Durch Solon ist ~~…~~ die Timo-", "✗ C: Schuldenerlass (Z.2) fehlt"],
    ["4", "kratie entstanden. Dort hieß es[[^|Z]] wer z.B. mehr Geld", "✓ Kontext: Timokratie"],
    ["5", "hat[[^|Z]] [[durfte auch mehr|ug]]. Wenn ein Bauer mehr Geld", "✓ Kontext: Timokratie"],
    ["6", "oder Macht ~~…~~ als ein Adeliger hat(?)[[^|Z]] [[durfte dieser|S]]", "Urteil: Contra Vermögen"],
    ["7", "mehr nur, weil er mehr besitzt. Er konnte den ~~…~~", "Urteil: Contra Vermögen"],
    ["8", "drohenden Bürgerkrieg ~~&~~ [[und stoppen|S]] die Krise in Athen", "✓ C: Frieden"],
    ["9", "entschärfen[[|Bl]]. Solon sorgte dafür, dass die Bauern ~~…~~", "Urteil: Pro Bauern"],
    ["10", "[[mehr Rechte|ug]] bekamen. Worum er sich aber nicht", "Urteil: Pro Bauern"],
    ["11", "kümmerte[[^|Z]] waren die Frauen im 6. Jahrhundert.", "Urteil: Contra Frauen"],
    ["12", "Die Frauen durften trotz Solons [[Herrschaft|I/f]] [[immer-|R]]", "Urteil: Contra Frauen"],
    ["13", "noch [[nicht so viel wie die Männer|ug]] zu dieser Zeit.", "Urteil: Contra Frauen"],
    ["14", "[[Er konnte so|Zg, Bg]] die wirtschaftliche ~~…~~ Ungleich-", ""],
    ["15", "heit zum Teil lösen.   → X2: Einschub auf S. 3, Z.1–5", "Kontext (Einschub X2 → S. 3)"],
    ["16", "[[In der Sicht der heutigen Zeit|A, St]] im Vergleich zur damaligen", "◐ Urteil (Sachurteil)"],
    ["17", "Zeit konnte Solon schon [[viele Dinge|ug]] beeinflussen und", "◐ Urteil"],
    ["18", "[[konnte|W]] wie oben schon genannt[[^|Z]] die Krise nicht lösen,", "◐ Urteil"],
    ["19", "aber sie zumindest entschärfen. Er konnte durch die", "Urteil: Pro Timokratie"],
    ["20", "Timokratie den Bauern [[eine gewisse Macht|ug]] geben und", "Urteil: Pro Timokratie"],
    ["21", "~~…~~ [[den Adeligen dadurch zeigen, wie sich die Bauern|Bg, Lg]]", ""],
    ["22", "in der Schuldknechtschaft gefühlt haben. ~~Seine~~ Solons Gesetze", ""],
    ["23", "waren ~~…~~ [[nicht auf den Bezug auf Frauen,|S]]", "Urteil: Gesetze nicht für Frauen"],
    ["24", "dass diese ~~…~~ mit Männern gleichberechtigt ~~sind~~ werden, sondern", "Urteil: Gesetze nicht für Frauen"],
    ["25", "nur auf den Bezug [[der Adel und Bauern|G]]. [[Im Blick|A]]", ""],
    ["26", "[[auf heutiger Sicht|G]] gilt teilweise schon [[das|R]][[^|Z]] wer mehr", "Urteil: heutiger Vergleich"],
    ["27", "Geld hat, hat mehr Macht[[^|Z]] aber nicht mehr Rechte.", "Urteil: heutiger Vergleich"],
    ["28", "Die Reichen haben [[dadurch mehr Besitz|W, Lg]][[^|Z]] aber nicht", ""],
    ["29", "mehr Recht. Außerdem haben in der heutigen Zeit", "Urteil: heutiger Vergleich"],
    ["30", "die Frauen [[das selbe|R]] Recht wie Männer z.B.", "Urteil: heutiger Vergleich"],
    ["31", "[[wählen|A]].", "✗ Fazit zur Themenfrage fehlt"],
  ] },
  { title: "Seite 3 des Originals", sub: "Heftzeilen 1–5 (Einschub X2, gehört nach S. 2, Z.15)", lines: [
    ["1", "[[|St]]Solon [[hat|T]] das Volk in [[Staatsklassen|Fs]] eingeteilt[[|uv]]. Es gab", "◐ Kontext: Steuerklassen"],
    ["2", "die Ritter, [[Fünfhundertschäffler|R]], die Theten und die ~~Hoplithen~~ [[Hopliten|Fs]].", "✓ Kontext: vier Klassen"],
    ["3", "~~Und~~ Nur [[manche Bürger|ug]] [[dürften|M]] zum [[Archont|G]] werden", "Kontext: Archont/Areopag"],
    ["4", "und somit in den Areopag ~~ein~~ gehen. Es durfte auch nicht", "Urteil: Adel behält Vorrechte"],
    ["5", "jeder alles[[|ug]].", ""],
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
    [OK, "Themenfrage benannt: „Solon – ein Reformer im Zeichen der Gleichberechtigung?“", "S.1 Z.3–5"],
    [OK, "Krisen in Athen als Rahmen; Aufsatz bleibt bei der Frage", "S.1 Z.1–3; S.2"],
  ], 2, "2"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: Fragment 36 (nach der Zählung von West)", "S.1 Z.9–10"],
    [OK, "Autor: Solon", "S.1 Z.6, Z.10"],
    [OK, "Thema: Solons Reformen in Athen", "S.1 Z.6–8"],
    [HALF, "Textsorte: politische Elegie / Gedicht; „subjektive Quelle“ fehlt", "S.1 Z.5–6"],
    [OK, "Entstehung: 594 v. Chr., Ort Athen", "S.1 Z.7–8, Z.11"],
    [HALF, "Adressat: „gebildete und historisch interessierte Leser“ (erwartet: Nachwelt)", "S.1 Z.11–12"],
  ], 6, "5"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [NO, "Schulden erlassen (Z.2): nicht genannt („freigekauft“ ist kein Schuldenerlass)", "S.2 Z.2–3"],
    [OK, "Rückführung von Sklaven (Z.4): Z.3 und Z.4–5", "S.1 Z.14–17"],
    [HALF, "Abschaffung der Schuldknechtschaft (Z.5f.): „beenden konnte“ ohne Beleg; Zitat „Zuvor war sie versklavt …“ ohne Zeile", "S.2 Z.1; S.1 Z.26–31"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): gleiche Gesetze, Recht und Gewalt (Z.6–9)", "S.1 Z.18–20"],
    [OK, "Frieden / Schlichter (Z.10ff.): Z.11, „Grenzstein“ Z.12; Bürgerkrieg verhindert", "S.1 Z.21–24; S.2 Z.8–9"],
  ], 10, "6,5"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: „der einzige“, „nur er … kein anderer“", "S.1 Z.13–14, Z.32"],
    [OK, "Hervorhebung gegenüber anderen Machthabern (Z.10–12)", "S.1 Z.32"],
    [NO, "Kritische Betrachtung der Richtigkeit (subjektive Quelle)", ""],
    [NO, "Rechtfertigung seines Handelns; Absicht wird nicht ausdrücklich benannt", ""],
  ], 4, "1"),
  crit("(A/B/C/F) Historischer Kontext", [
    [OK, "Timokratie: wer mehr Geld/Besitz hat, darf mehr", "S.2 Z.3–7"],
    [HALF, "Vier Klassen genannt, aber „Staatsklassen“; Kriterium Ernte/Steuer fehlt", "S.3 Z.1–2"],
    [HALF, "Aufhebung der Schuldknechtschaft: genannt, Begriff nicht erklärt", "S.2 Z.1–3"],
    [OK, "Rückkauf von Sklaven", "S.1 Z.14–17"],
    [NO, "Schuldenerlass; Neuverteilung des Landes", ""],
    [OK, "Zeitliche Einordnung ca. 594 v. Chr.", "S.1 Z.7"],
    [HALF, "Zusätzlich: Archont/Areopag (S.3 Z.3–4), Krise/Bürgerkrieg (S.2 Z.7–9)", ""],
  ], 6, "4"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [HALF, "Kontext einbezogen (Timokratie, Frauen, heute); Quellenbezug im Urteil dünn", "S.2 Z.16–31"],
  ], 2, "1,5"),
  crit("Begründetes Urteil zur Themenfrage", [
    [HALF, "Nur implizit („Krise nicht lösen, aber entschärfen“; Gesetze nur für Adel und Bauern). Kein ausdrückliches Fazit zur Themenfrage.", "S.2 Z.16–19, Z.22–25"],
  ], 2, "0,5"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Bauern erhalten mehr Rechte / Macht; Schuldknechtschaft beendet", "S.2 Z.1–3, Z.9–10, Z.19–20"],
    [OK, "Contra: Frauen ausgeschlossen (mit Vergleich zu heute: Wahlrecht)", "S.2 Z.10–13, Z.22–25, Z.29–31"],
    [OK, "Contra: Mitbestimmung nach Vermögen (auch heute: Macht, aber nicht mehr Rechte)", "S.2 Z.4–7, Z.25–28"],
    [HALF, "Contra: nur manche Bürger können Archont werden (Vorrechte, ungenau)", "S.3 Z.3–5"],
    [NO, "Pro: Gesetze für Mächtige und Schwache (nur im Inhalt, nicht im Urteil genutzt)", ""],
  ], 6, "5"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S2: korrigierte Fassung und EWH"),
  p(t("Name: S2", { color: MUTED }), { after: 60 }),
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
  new Paragraph({ children: [new PageBreak()] }),
  h2(`${pages[2].title} (${pages[2].sub})`),
  pageTables[2],
  h2("Auswertung der Korrekturzeichen"),
  table(fw, frows),
  p(t("Gezählt werden die gesetzten Zeichen in den Tabellen oben. Bei Mehrfachzeichen an einer Stelle zählt jedes Zeichen.", { size: 16, color: MUTED }), { before: 50, after: 100 }),
  h2("Rückmeldung"),
  p(t("Das hat gut funktioniert", { bold: true, color: GREEN }), { after: 30 }),
  bullet("Durchgängige Zeilenbelege (Z.3, 4–5, 6–9, 7, 10–12, 11, 12). Die Quelle wird weitgehend in indirekter Rede mit Konjunktiv wiedergegeben („sei“, „befreie“, „hätte“)."),
  bullet("Die Metapher „Zuvor war sie versklavt, nun ist sie frei“ wird richtig auf die Mutter der Olympischen Götter bezogen, das zeigt Quellenverständnis."),
  bullet("Alle vier Steuerklassen werden genannt. Der Vergleich mit heute (Frauen, Wahlrecht; Geld und Macht) zeigt Transfer."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Ausdrückliches Fazit zur Themenfrage („Solon war ein Reformer … in Teilen, weil …“) und Urteil bündeln statt verstreut im Text."),
  bullet("Schuldenerlass (Z.2) ergänzen. Schuldknechtschaft belegen (Z.5f.). Begriffe erklären (Grenzstein, Timokratie, Steuerklassen statt „Staatsklassen“)."),
  bullet("Position und Absicht benennen und die Subjektivität der Quelle ansprechen (Selbstdarstellung, Rechtfertigung)."),
  bullet("Sprache: Kommas vor Relativ- und dass-Sätzen, „das/dass“, Satzbau bei verschachtelten Sätzen. Den Kontext (Staatsklassen) nicht nachträglich anhängen, sondern im Text einplanen."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S2", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 13/18 · AFB II 5/10 · AFB III 7/10 = ", { size: 20 }), t("25/38 P", { bold: true, size: 22 })], { before: 100, after: 40 }),
  p(t("Sprachverwendung: siehe Auswertung der Korrekturzeichen. Ein Punktabzug dafür ist nicht berechnet.", { size: 16, color: MUTED }), { after: 0 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S2 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S2_Solon.docx" : "Korrektur_S2_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
