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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–29 (Kopf: „Geschichte Quellenanalyse“)", lines: [
    ["1", "Die [[Historische|R]] Quelle „Solon über seine Reformen“", "◐ B: Titel (abweichende Bezeichnung)"],
    ["2", "wurde von Solon um 594 v. Chr[[^|Z]] geschrieben. [[In den historischen|St]]", "✓ B: Autor, Entstehung (594)"],
    ["3", "Quelle aus den politischen Elegien geht es um die Macht", "✓ B: Textsorte (politische Elegie); ✓ B: Thema"],
    ["4", "der Gesetze[[^|Z]] die er [[geschrieben|A]] hat und mit denen", "✓ B: Thema"],
    ["5", "er die [[Schuldenknechtschaft|R]] abgeschafft hat. Mit dem", "✓ B: Thema (Schuldknechtschaft)"],
    ["6", "Gedicht wollte er damals gebildete Leser und [[heutige|A]]", "✓ D: Absicht; ◐ B: Adressat"],
    ["7", "historische Leser ~~und~~ von seiner [[gut gebrauchten|A]] Macht", "✓ D: Absicht (überzeugen)"],
    ["8", "überzeugen.", "✓ D: Absicht"],
    ["9", "Mit dem Text kann man die Frage beantworten ob Solon", "✓ A: Themenfrage"],
    ["10", "ein Reformer im Zeichen der Gleichberechtigung war.", "✓ A: Themenfrage"],
    ["11", "Der Autor war der [[meinung|R]][[^|Z]] dass er sich zwischen", "✓ D: Selbstdarstellung (Meinung des Autors)"],
    ["12", "die Armen und den Adel gestellt hat[[^|Z]] da er Recht und", "✓ C: Frieden / Schlichter"],
    ["13", "Gewalt miteinander verband. (Z. 7-8) Außerdem sagte", "✓ C: Frieden (Zeilenangabe)"],
    ["14", "er[[^|Z]] dass nun viele[[^|Z]] die zuvor versklavt waren[[^|Z]] [[nun|W]] frei", "✓ C: Rückführung (Z.2–4)"],
    ["15", "sind[[^|Z]] da er die Schulden [[entfernte|Ww]]. (Z. 2-4) Er", "✓ C: Schuldenerlass (Z.2–4)"],
    ["16", "befreite viele[[^|Z]] die in unwürdiger Knechtschaft lebten[[^|Z]]", "✓ C: Schuldknechtschaft (Z.4–6)"],
    ["17", "obwohl sie nach so langer Zeit teilweise ihre eigene", "✓ C: Rückführung (Z.4–6)"],
    ["18", "Sprache [[nicht mehr konnten|A]][[^|Z]] (Z. 4-6) Er sagte[[^|Z]]", "✓ C: Rückführung; ✓ C: Zeilenbeleg"],
    ["19", "dass er für jeden ein angemessenes Recht bestimmt", "✓ C: Recht für alle (Z.8–10)"],
    ["20", "hatte[[^|Z]] da er sowohl für die ärmeren Bürger als auch", "✓ C: Recht für alle"],
    ["21", "den Adel gleiche Gesetze festlegte[[^|Z]] die für beide gelten.", "✓ C: Gesetze für Mächtige und Schwache"],
    ["22", "(Z. 8-10) Durch Solons Reformen konnte er den", "✓ C: Beleg (Z.8–10)"],
    ["23", "Konflikt zwischen Arm und Adel lösen[[^|Z]] da er ein", "✓ Kontext: Bürgerkonflikt Arm – Adel"],
    ["24", "Wahlrecht nach [[Steuerklassen|Fs]] einführte[[^|Z]] wodurch auch", "✓ Kontext: Vermögensklassen / Mitbestimmung"],
    ["25", "ärmere Bürger an Volksversammlungen teilnehmen", "✓ Kontext: Mitbestimmung"],
    ["26", "~~lassen~~ konnten. Außerdem schrieb er [[auch|W]] Gesetze", "✓ Urteil: Pro"],
    ["27", "die den Adel einschränkten[[^|Z]] [[in dem|R]] er das Volksgericht", "✓ Kontext: Einschränkung des Adels (Volksgericht)"],
    ["28", "einführte[[^|Z]] konnten Bürger [[Richter entscheidungen|R]] überprüfen", "✓ Urteil: Pro (Volksgericht)"],
    ["29", "lassen.", ""],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–22", lines: [
    ["1", "Im Vergleich zu heute ist das System der Volksversam-", "✓ Urteil: Vergleich mit heute"],
    ["2", "mlungen und [[wahlen|R]] jedoch ~~eher~~ ziemlich [[unausgeprägt|A]][[^|Z]]", "✓ Urteil: Vergleich mit heute"],
    ["3", "da Frauen, [[Jugendliche und Kinder|Lg]] noch nicht wählen", "✓ Urteil: Contra (Ausschluss der Frauen)"],
    ["4", "oder erst im System aufsteigen durften. Auch [[in Bezug|G]]", "✓ Urteil: Contra"],
    ["5", "Gleichberechtigung wurde der Adel damals zwar durch", "✓ Urteil: Vergleich (Rechte der Reichen)"],
    ["6", "die Gesetze eingeschränkt[[^|Z]] doch im Vergleich zu", "✓ Urteil: Vergleich mit heute"],
    ["7", "heute hatten die Reichen damals noch mehr", ""],
    ["8", "Rechte und Privilegien. ~~Solon war der meinung~~", ""],
    ["9", "~~das er~~", ""],
    ["10", "Solon war der Meinung[[^|Z]] dass er ein Reformer", "✓ Urteil: Pro (Position Solons)"],
    ["11", "im Zeichen der Gleichberechtigung war[[^|Z]] denn er", "✓ Urteil: Pro"],
    ["12", "schaffte die [[Schuldenknechtschaft|R]] ab und kaufte", "✓ Urteil: Pro (Schuldknechtschaft abgeschafft)"],
    ["13", "die verklavten zurück. (Z. 3-6) Dagegen spricht", "✓ Urteil: Pro (Rückkauf, Z.3–6)"],
    ["14", "jedoch[[^|Z]] dass [[das das|R]] Wahlrecht nach [[Steuerklassen|Fs]] geregelt", "✓ Urteil: Contra (Wahlrecht nach Vermögen)"],
    ["15", "war[[^|Z]] wodurch der Adel an der Macht blieb[[^|Z]] da nur", "✓ Urteil: Contra (Adel behält Macht)"],
    ["16", "die Leute mit 500 Scheffel [[Aeropag|R]] also ~~She~~ [[Chell|St]](?)", "✓ Kontext: 500 Scheffel, Areopag"],
    ["17", "werden konnten. Dadurch kann man die Frage[[^|Z]]", "✓ Urteil: begründetes Urteil"],
    ["18", "ob Solon ein Reformer im Zeichen der Gleichberechtigung", "✓ Urteil: Bezug zur Themenfrage"],
    ["19", "war[[^|Z]] nur teilweise bestätigen[[^|Z]] da er sehr viel", "✓ Urteil: Teilurteil"],
    ["20", "für die Gleichberechtigung getan hatte[[^|Z]] aber im", "✓ Urteil: Abwägung"],
    ["21", "Endeffekt doch der Adel an der Macht blieb. Dadurch", "✓ Urteil: Contra"],
    ["22", "hat er aber den Grundstein für die Demokratie gelegt.", "✓ Urteil: Ausblick Demokratie"],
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
    [OK, "Themenfrage benannt: „ob Solon ein Reformer im Zeichen der Gleichberechtigung war“", "S.1 Z.9–10"],
    [OK, "Aufsatz greift sie im Urteil wieder auf", "S.2 Z.17–19"],
  ], 2, "2"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [HALF, "Titel: „Solon über seine Reformen“ (Fragment 36 nicht genannt)", "S.1 Z.1"],
    [OK, "Autor: Solon", "S.1 Z.2"],
    [OK, "Thema: Macht der Gesetze, Abschaffung der Schuldknechtschaft", "S.1 Z.3–5"],
    [HALF, "Textsorte: „politische Elegien“, „Gedicht“ (subjektive Quelle fehlt)", "S.1 Z.3, Z.6"],
    [OK, "Entstehung: um 594 v. Chr.", "S.1 Z.2"],
    [OK, "Adressat: „gebildete Leser und heutige Leser“ (Nachwelt)", "S.1 Z.6–7"],
  ], 6, "5"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [OK, "Schulden erlassen (Z.2): „die Schulden entfernte“, Zeilenangabe Z.2–4", "S.1 Z.14–15"],
    [OK, "Rückführung von Sklaven (Z.4): Zeilenangabe Z.4–6", "S.1 Z.16–18"],
    [OK, "Abschaffung der Schuldknechtschaft (Z.5f.): „unwürdige Knechtschaft“, Z.4–6", "S.1 Z.16–18"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): Zeilenangabe Z.8–10", "S.1 Z.19–22"],
    [HALF, "Frieden / Schlichter (Z.10ff.): inhaltlich richtig, Zeilenangabe Z.7–8 abweichend; kein Zitat", "S.1 Z.11–13"],
  ], 10, "8"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Selbstdarstellung: „der Autor war der Meinung“, „gut gebrauchte Macht“", "S.1 Z.7, Z.11–13"],
    [OK, "Absicht: gebildete Leser von seiner Macht überzeugen", "S.1 Z.6–8"],
    [NO, "Hervorhebung gegenüber anderen (Z.10)", ""],
    [HALF, "Kritische Betrachtung: Position Solons wird im Urteil gegen die Folgen (Adel behält Macht) geprüft", "S.2 Z.10–22"],
  ], 4, "1,5"),
  crit("(A/B/C/F) Historischer Kontext", [
    [HALF, "Timokratie nicht genannt; Wahlrecht nach Vermögensklassen („Steuerklassen“) beschrieben", "S.1 Z.23–25; S.2 Z.14"],
    [OK, "Ämter nur für Leute mit 500 Scheffel (Areopag)", "S.2 Z.15–17"],
    [OK, "Schuldknechtschaft abgeschafft, Versklavte zurückgekauft", "S.2 Z.12–13"],
    [OK, "Konflikt Arm – Adel; Einschränkung des Adels (Volksgericht)", "S.1 Z.23–29"],
    [OK, "Zeitliche Einordnung: um 594 v. Chr.", "S.1 Z.2"],
  ], 6, "3,5"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [OK, "Urteil mit Quelle (Z.3–6) und Kontext (Steuerklassen, Areopag, Volksgericht)", "S.2 Z.10–17"],
  ], 2, "1,5"),
  crit("Begründetes Urteil zur Themenfrage", [
    [OK, "„nur teilweise bestätigen“, begründet mit Fortschritt und Machterhalt des Adels", "S.2 Z.17–22"],
  ], 2, "2"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Schuldknechtschaft abgeschafft, Versklavte zurückgekauft", "S.2 Z.10–13"],
    [OK, "Pro: Gesetze für Arme und Adel, Volksgericht, Einschränkung des Adels", "S.1 Z.19–29"],
    [OK, "Contra: Wahlrecht nach Vermögen, Adel behält die Macht", "S.2 Z.13–16, Z.20–21"],
    [HALF, "Vergleich mit heute: Frauen, Reiche und Privilegien; Grundstein der Demokratie", "S.2 Z.1–9, Z.21–22"],
    [NO, "Contra: Ausschluss der Sklaven / Metöken nicht genannt", ""],
  ], 6, "5,5"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S8: korrigierte Fassung und EWH"),
  p(t("Name: S8", { color: MUTED }), { after: 60 }),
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
  bullet("Starke Struktur: Einleitung mit Merkmalen und Themenfrage, Inhalt der Quelle mit durchgehenden Zeilenangaben (Z.2–4, 4–6, 8–10), dann Urteil. Alle fünf Inhaltspunkte des EWH sind genannt."),
  bullet("Der Kontext ist sicher eingebunden (Wahlrecht nach Vermögen, 500 Scheffel / Areopag, Volksgericht) und wird zur Begründung genutzt."),
  bullet("Das Urteil ist differenziert („nur teilweise bestätigen“) und sauber begründet; der Rückbezug auf die Themenfrage und der Ausblick („Grundstein für die Demokratie“) runden es ab."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Beim Titel „Fragment 36“ nennen, bei der Textsorte „subjektive Quelle“ ergänzen. Wörtlich zitieren statt nur umschreiben (Belege mit Zitat in Anführungszeichen)."),
  bullet("Fachbegriffe: „Steuerklassen“ durch Vermögens-/Zensusklassen ersetzen und die Timokratie benennen. Den Ausschluss der Sklaven und Fremden als Argument ergänzen. Die Aussage „Kinder durften noch nicht wählen“ taugt nicht als Gegensatz zu heute (Lg)."),
  bullet("Sprache: Die Kommasetzung vor Nebensätzen (dass, da, wodurch, die) fehlt fast durchgehend (Z). Rechtschreibung (R) und Ausdruck („gut gebrauchte Macht“, „nicht mehr konnten“) überarbeiten."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S8", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 15/18 · AFB II 5/10 · AFB III 9/10 = ", { size: 20 }), t("29/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S8 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S8_Solon.docx" : "Korrektur_S8_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
