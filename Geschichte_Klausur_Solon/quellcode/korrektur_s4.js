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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–28", lines: [
    ["1", "Der [[Informierende|R]] [[Text|Fs]], nach der Zählung von West,", "✗ B: Textsorte („informierend“)"],
    ["2", "geschrieben von Solon, aus Fragment 36[[^|Z]] informiert über", "✓ B: Autor, Titel"],
    ["3", "das [[Politische|R]] Wirken Solons und richtet sich an", "✓ B: Thema"],
    ["4", "gebildete Leser und Historiker.", "◐ B: Adressat (erwartet: Nachwelt)"],
    ["5", "Im [[folgenden|R]] wird beurteilt[[^|Z]] ob die [[Politische|R]]", "✗ A: Themenfrage nicht benannt"],
    ["5a", "Einschub über Z.5–6, unleserlich: „wie die …“ / „… Zustände kann.“ [?]", ""],
    ["6", "[[selbstverständlichkeit|R, Fs]] Solons [[gerechtfertigt ist|Th]].", "✗ A: andere Fragestellung als Themenfrage"],
    ["7", "Als Archont und Gesetzgeber in Athen tat Solon", "✓ B: Autor (Archont, Gesetzgeber)"],
    ["8", "viele gute [[Sachen|Ww]][[^|Z]] die seine Selbstverständlichkeit", "◐ D: Position (positiv)"],
    ["9", "bewiesen[[^|Z]] wie z.B. die Befreiung der Bauern aus", "◐ C: Schuldknechtschaft"],
    ["10", "der [[Schuldknechtschaft|W]] und dem Verbot der Schuld-", "◐ C: Schuldknechtschaft"],
    ["11", "knechtschaft[[|Bl]], was dazu führte, dass der Adel keine", "◐ C: Schuldknechtschaft (Beleg Z.5f. fehlt)"],
    ["12", "Bürger und Bauern mehr versklaven konnte. Zudem", "Kontext"],
    ["13", "führte Solon 4 Vermögensklassen ein, die dafür sorgten,", "✓ Kontext: Vermögensklassen"],
    ["14", "dass jeder Bürger [[Klagen|R]] konnte und in der Volksversammlung", "Kontext: Volksversammlung"],
    ["15", "[[wahr|R]]. Laut Solon hätte das Volk alles [[durcheinander|R]]", "✓ C: Frieden"],
    ["16", "gebracht, deshalb stellte er sich mit seiner Politik dazwischen", "✓ C: Frieden"],
    ["17", "wie ein Grenzstein (Z.11-12).", "✓ C: Frieden (Z.11–12)"],
    ["18", "In diesem Text werden die wesentlichen Veränderungen", ""],
    ["19", "der [[Gesellschaftlichen|R]] und politischen Ordnung durch Solons", ""],
    ["20", "Reformen [[Erläutert|R]].", ""],
    ["21", "[[Durch Solons Reformen|W]][[,|Z]] befreite er verschuldete Bauern,", "◐ C: Schulden / Schuldknechtschaft (Wdh.)"],
    ["22", "strich ihre Schulden[[|Bl]] und schaffte die Schuldknechtschaft", "◐ C: Schuldenerlass (Beleg Z.2 fehlt)"],
    ["23", "ab, was er durch die Macht des Gesetzes erreichte (Z.7) und", "✓ C: Schuldknechtschaft (Z.7)"],
    ["24", "was dazu führte[[^|Z]] dass der Adel keinen mehr [[verknechten|Ww]]", ""],
    ["25", "konnte. Außerdem führte er 4 Vermögensklassen ein. [[Die|S]]", "✓ Kontext: 4 Vermögensklassen"],
    ["26", "500 Scheffler, Ritter, [[Hopliten|Fs]] und Theten[[^|Z]] die [[nachdem|R]] Reichtum", "✓ Kontext: Klassen benannt"],
    ["27", "ein angemessenes Recht erhielten. Durch diese Klassen war", "◐ C: Recht für alle (ohne Zeile)"],
    ["28", "es auch für [[Arme|R]] Bürger möglich an die Volksversammlung zu", "Kontext: Volksversammlung"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–28", lines: [
    ["1", "kommen. Diese Reformen schränkten die Vormachtstellung", "Kontext: Mitsprache aller Bürger"],
    ["2", "des Adels ein[[^|Z]] indem alle Bürger ein Mitspracherecht [[haben|T]]", "Kontext"],
    ["3", "und [[nicht nur noch|Ww]] der Adel.", ""],
    ["4", "~~Der Verfasser ist~~", ""],
    ["5", "In diesen Text werde ich beurteilen, ob Solon ein", "✓ A: Themenfrage (erst im Urteil)"],
    ["6", "Reformer im Zeichen der Gleichberechtigung war.", "✓ A: Themenfrage"],
    ["7", "Dafür, dass er im Zeichen der Gleichberechtigung handelte[[^|Z]]", "Urteil: Pro"],
    ["8", "steht, dass er 4 Vermögensklassen einführte, die dafür sorgten,", "✓ Urteil: Pro Vermögensklassen"],
    ["9", "dass auch [[Arme|R]] Bürger in der Volksversammlung [[wahren|R]],", "✓ Urteil: Pro Mitbestimmung"],
    ["10", "womit nicht mehr nur der Adel über die Gesetze bestimmte.", "✓ Urteil: Pro Mitbestimmung"],
    ["11", "Eine weitere Sache dafür ist, dass er die Schulden der", "✓ Urteil: Pro Schulden"],
    ["12", "[[Bauern strich und sie aus der Schuldknechtschaft|W]]", "✓ Urteil: Pro Schuldknechtschaft"],
    ["13", "befreite, die er auch zusätzlich abschaffte, was", "✓ Urteil: Pro Schuldknechtschaft"],
    ["14", "bewirkte, dass der Adel niemanden mehr versklaven", "✓ Urteil: Pro Schuldknechtschaft"],
    ["15", "[[kann|T]]. Allerdings hatte der Adel trotz der Vermögens-", "✓ Urteil: Contra Adel behält Einfluss"],
    ["16", "klassen [[immernoch|R]] einen großen Einfluss[[^|Z]] da nur", "✓ Urteil: Contra"],
    ["17", "die [[reichen|R]] z.B. zum Areopag und [[Archonten werden|G]]", "✓ Urteil: Contra (Areopag, Archonten)"],
    ["18", "konnten.", ""],
    ["19", "Abschließend kann man also sagen, dass Solon", "✓ Urteil (Sachurteil)"],
    ["20", "einen richtigen Schritt zur Gleichberechtigung gemacht", "✓ Urteil (Sachurteil)"],
    ["21", "hat. [[Allerdings ist es, weil|S]] die Klassen nach Vermögen", "✓ Urteil: Contra Vermögensklassen"],
    ["22", "eingeteilt sind[[^|Z]] keine Gleichberechtigung in [[den|G]] Rolle der", "✓ Urteil: Contra Vermögensklassen"],
    ["23", "Bürger.", ""],
    ["24", "Aus heutiger Sicht der Gleichberechtigung und", "✓ Urteil: Werturteil (heute)"],
    ["25", "der Menschenrechte wäre Solon kein Reformer", "✓ Urteil zur Themenfrage"],
    ["26", "im Zeichen der [[Gleichberechtigung|W]], weil nicht jeder", "✓ Urteil zur Themenfrage"],
    ["27", "Bürger das gleiche Recht hatte und nach Vermögen", "✓ Urteil: Contra Vermögen"],
    ["28", "eingeteilt wurde[[|uv]].", "✗ Contra: Frauen / Sklaven fehlen"],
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
    [NO, "Einleitung stellt eine andere Frage („ob die politische Selbstverständlichkeit gerechtfertigt ist“)", "S.1 Z.5–6"],
    [OK, "Themenfrage wörtlich benannt, aber erst im Urteilsteil", "S.2 Z.5–6"],
  ], 2, "1"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: Fragment 36, „nach der Zählung von West“", "S.1 Z.1–2"],
    [OK, "Autor: Solon (Archont und Gesetzgeber)", "S.1 Z.2, Z.7"],
    [OK, "Thema: politisches Wirken Solons", "S.1 Z.3"],
    [NO, "Textsorte: „informierender Text“ (erwartet: subjektive Quelle, politisches Gedicht)", "S.1 Z.1"],
    [NO, "Entstehungskontext: ca. 594 v. Chr. fehlt", ""],
    [HALF, "Adressat: „gebildete Leser und Historiker“ (erwartet: Nachwelt)", "S.1 Z.3–4"],
  ], 6, "3"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [HALF, "Schulden erlassen (Z.2): „strich ihre Schulden“, ohne Zeilenbeleg", "S.1 Z.22; S.2 Z.11"],
    [NO, "Rückführung von Sklaven (Z.4): nicht genannt", ""],
    [OK, "Abschaffung der Schuldknechtschaft (Z.5f.): „durch die Macht des Gesetzes“ (Z.7)", "S.1 Z.9–11, Z.21–23"],
    [HALF, "Angemessenes Recht für alle (Z.8ff.): „ein angemessenes Recht erhielten“, ohne Zeilenbeleg", "S.1 Z.26–27"],
    [OK, "Frieden / Schlichter (Z.10ff.): „Grenzstein“ (Z.11–12)", "S.1 Z.15–17"],
  ], 10, "5"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [HALF, "Positive Darstellung: „viele gute Sachen“ (Begriff „Selbstverständlichkeit“ statt Selbstverständnis); Distanz durch „Laut Solon“", "S.1 Z.7–9, Z.15"],
    [NO, "Hervorhebung gegenüber anderen Machthabern (Z.10)", ""],
    [NO, "Kritische Betrachtung der Richtigkeit (subjektive Quelle)", ""],
    [NO, "Absicht / Rechtfertigung nicht benannt", ""],
  ], 4, "0"),
  crit("(A/B/C/F) Historischer Kontext", [
    [HALF, "Vermögensklassen: alle vier benannt (500 Scheffler, Ritter, Hopliten, Theten). Der Begriff „Timokratie“ fehlt. Ernte/Steuer nicht erklärt.", "S.1 Z.13, Z.25–27"],
    [OK, "Vermögen = Beteiligung (Volksversammlung für Arme; Areopag / Archonten nur Reiche)", "S.1 Z.27–S.2 Z.3; S.2 Z.15–18"],
    [OK, "Aufhebung der Schuldknechtschaft: Verbot, Adel kann nicht mehr versklaven", "S.1 Z.9–12, Z.21–24"],
    [OK, "Schuldenerlass", "S.1 Z.22"],
    [NO, "Neuverteilung des Landes; Rückkauf von Sklaven", ""],
    [NO, "Zeitliche Einordnung ca. 594 v. Chr. fehlt", ""],
  ], 6, "4"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [OK, "Quelle (Schulden, Schuldknechtschaft) und Kontext (Klassen, Areopag, Archonten) einbezogen", "S.2 Z.7–18"],
  ], 2, "1,5"),
  crit("Begründetes Urteil zur Themenfrage", [
    [OK, "Sachurteil „richtiger Schritt zur Gleichberechtigung“, Werturteil „aus heutiger Sicht kein Reformer im Zeichen der Gleichberechtigung“", "S.2 Z.19–28"],
  ], 2, "2"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Vermögensklassen, Arme in der Volksversammlung, Adel bestimmt nicht mehr allein", "S.2 Z.7–10"],
    [OK, "Pro: Schulden gestrichen, Schuldknechtschaft abgeschafft, Adel kann niemanden mehr versklaven", "S.2 Z.11–14"],
    [OK, "Contra: Adel behält Einfluss (Areopag, Archonten nur für Reiche)", "S.2 Z.15–18"],
    [OK, "Contra: Einteilung nach Vermögen ist keine Gleichberechtigung", "S.2 Z.21–23, Z.26–28"],
    [NO, "Contra: Ausschluss von Frauen / Sklaven / Metöken; Pro: Gesetze für Mächtige und Schwache", ""],
  ], 6, "6"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S4: korrigierte Fassung und EWH"),
  p(t("Name: S4", { color: MUTED }), { after: 60 }),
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
  bullet("Das Urteil ist stark: vier ausgeführte Argumente (zwei dafür, zwei dagegen), Quelle und Kontext einbezogen und ein Sachurteil getrennt vom Werturteil („aus heutiger Sicht“)."),
  bullet("Alle vier Vermögensklassen sind benannt. Der Zusammenhang von Vermögen, Volksversammlung, Areopag und Archonten ist richtig."),
  bullet("Zeilenbelege bei der Schuldknechtschaft (Z.7) und beim Frieden (Z.11–12). „Laut Solon“ hält Distanz zur Quelle."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Einleitung: Themenfrage („Reformer im Zeichen der Gleichberechtigung?“) schon dort benennen. TATTEA vollständig: Textsorte (politisches Gedicht, subjektive Quelle), Entstehung 594 v. Chr., Adressat Nachwelt."),
  bullet("Position und Absicht des Verfassers (Selbstdarstellung, Rechtfertigung, Abgrenzung Z.10) analysieren und die Subjektivität der Quelle kritisch ansprechen. „Selbstverständnis“ statt „Selbstverständlichkeit“."),
  bullet("Die Reformen stehen im Text dreimal. Besser einmal mit Belegen (Z.2, Z.4, Z.5f., Z.8ff.) und dann die Analyse. Rückführung der Sklaven und der Begriff Timokratie fehlen."),
  bullet("Im Urteil auch Frauen, Sklaven und Metöken nennen. Sprache: Kommas (Relativ- und dass-Sätze), Groß- und Kleinschreibung (Adjektive, Nominalisierungen), „war / wahr / wahren“."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S4", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 9/18 · AFB II 4/10 · AFB III 9/10 = ", { size: 20 }), t("22/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S4 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S4_Solon.docx" : "Korrektur_S4_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
