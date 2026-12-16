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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–27 (Überschrift „Geschichte Klausur“)", lines: [
    ["1", "In der vorliegenden ~~Schrift~~ [[historischen Schrift|Fs]] (Gedicht)", "◐ B: Textsorte"],
    ["2", "„Solon über seine Reformen“, [[aus Solon|Ww]], [[Fragament|R]] 36[[^|Z]]", "✓ B: Titel"],
    ["3", "nach der Zählung von West, geht es um Solons", "✓ B: Titel, Thema"],
    ["4", "Reformen. Die Quelle ist an gebildete Leser und [[für Solon selbst|ug]]", "◐ B: Adressat"],
    ["5", "[[adressiert|Ww]]. Da die Quelle aus 594 v. Chr.", "✓ B: Entstehung (594)"],
    ["6", "stammt, [[ist sie zuverlässig|Lg, I/f]].", "✗ D: Quellenkritik (Fehlschluss)"],
    ["7", "Es stellt sich die Frage, ob Solon ein Reformer im Zeichen", "✓ A: Themenfrage"],
    ["8", "der Gleichberechtigung war.", "✓ A: Themenfrage"],
    ["9", "Das politische Selbstverständnis des Verfassers war, dass", "✓ D: Selbstdarstellung"],
    ["10", "er Gesetze [[erschief|R]], die für jeden gut waren und Vorteile", "✓ C: Recht für alle"],
    ["11", "brachten (Z. 9-10). ~~Außerdem, hat er sein Versprechen~~", "✓ C: Recht für alle (Z.9–10)"],
    ["12", "~~eingehalten~~ [[Das|Zg]] konnte er erreichen, indem er die Gewalt", "✓ C: Gewalt und Recht"],
    ["13", "und das Recht miteinander [[verbunden hatte|T]]. (Z. 7-8).", "✓ C: Gewalt und Recht (Z.7–8)"],
    ["14", "Für Solon war es wichtig, dass beide Parteien [[halbwegs|Ww]]", "✓ C: Frieden"],
    ["15", "miteinander [[klar kamen|R]]. (Z. 12). Außerdem ist er selbstüberzeugt", "✓ C: Frieden (Z.12); D"],
    ["16", "und sagt, dass ein anderer das nicht [[hinbekommen|Ww]] [[hatte|M]][[|Bl]].", "✓ D: Abgrenzung (Beleg Z.10 fehlt)"],
    ["17", "~~Solon hat einen~~ [[Im Folgenden lässt sich sagen|A]], dass", ""],
    ["18", "Solons Reformen wesentliche Veränderungen der gesell-", ""],
    ["19", "schaftlichen und politischen Ordnung gebracht [[hat|G]].", ""],
    ["20", "Vor Solons Zeit ~~waren die Burg~~ war das Volk nicht mehr", "Kontext: Vorgeschichte"],
    ["21", "zufrieden mit der ~~…~~ Aristokratie von [[Draton|R, ug]],", "Kontext: Drakon"],
    ["22", "weshalb Solon dann der „Schlichter“ sein sollte. Solon", "✓ C: Frieden; B: Autor"],
    ["23", "schuf ab da die Timokratie ein(?) ~~…~~[[^|Z]] er führte die [[Volksversammlung|ug]]", "✓ Kontext: Timokratie"],
    ["24", "und [[die 4 Klassen|uv]] ein, die nach Scheffel unterteilt wurden.", "◐ Kontext: vier Klassen / Scheffel"],
    ["25", "~~…~~ Ab da entschied der Besitz, [[heißt|Ww]][[^|Z]] wer hat[[^|Z]]", "✓ Kontext: Besitz = Beteiligung"],
    ["26", "der darf mehr. Und [[jenachdem|R]] wie reich [[du|A]] warst, [[desto|S]]", "✓ Kontext"],
    ["27", "höher gestellt warst du auch. Ab 500 Scheffel konntest du", "✓ Kontext: Archont ab 500 Scheffel"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–28", lines: [
    ["1", "sogar als Archont gewählt [[werden,.|Z]] [[Die jenigen|R]][[^|Z]] die aber", "✓ Kontext: Archont"],
    ["2", "nur unter 200 Scheffel [[verdient|Ww]] haben[[^|Z]] konnten wenigstens", "✓ Kontext: unter 200 Scheffel"],
    ["3", "klagen und abstimmen. → So hat Solon die politische", "✓ Kontext: Beteiligung der Ärmeren"],
    ["4", "Ordnung etwas gerechter gemacht. Jetzt entschied(en) ~~nicht~~ nicht", ""],
    ["5", "mehr nur die Adeligen, sondern auch die reicheren Leute", ""],
    ["6", "aus dem Volk.", ""],
    ["7", "Gesellschaftliche Veränderungen[[^|Z]] die Solon ~~die S~~ geschaffen", "Kontext: gesellschaftl. Veränderungen"],
    ["8", "hat[[^|Z]] waren z. B. dass[[,|Z]] er alle Schulden [[beglichen|Fs]] hat[[|Bl]]", "◐ C: Schuldenerlass (Beleg Z.2 fehlt)"],
    ["9", "und alle Sklaven[[^|Z]] die [[ans|G]] Ausland verkauft wurden,", "◐ C: Rückführung (Beleg Z.4 fehlt)"],
    ["10", "[[hatte|T]] er [[zurück gekauft|R]][[|Bl]]. Ebenso [[hatte|T]] er die Leute", "◐ C: Rückführung"],
    ["11", "aus der Schuldknechtschaft befreit[[|Bl]], was aber wiederum die", "◐ C: Schuldknechtschaft (Beleg Z.5f. fehlt)"],
    ["12", "Adeligen [[sauer gemacht|Ww]] hat. Außerdem hat Solon aus", "Kontext: Folgen"],
    ["13", "Athen eine Art [[export Wirtschaft|R]] gemacht. Jetzt wurde", ""],
    ["14", "Wein oder Olivenöl [[ans|G]] Ausland geliefert, was vielen Leuten", ""],
    ["15", "Geld eingebracht hat. Trotzdem waren am Ende die", ""],
    ["16", "Parteien [[nicht zu 100%|Ww]][[.|Z]] zufrieden, denn den Bauern", ""],
    ["17", "fehlte immer noch ihr Land und den Adeligen wurden all", "◐ Kontext: Neuverteilung des Landes"],
    ["18", "ihre Sklaven genommen.", ""],
    ["19", "Gemessen an [[damaliger Zeit|G]], war Solon ein Reformer", "✓ Urteil: Sachurteil (damals)"],
    ["20", "der Gleichberechtigung. Denn er hat dafür gesorgt, dass", "✓ Urteil: Pro Mitbestimmung"],
    ["21", "nicht nur die Adeligen über die Politik bestimmten,", "✓ Urteil: Pro Mitbestimmung"],
    ["22", "sondern auch ~~die~~ das Volk. Er hat aus einer", "✓ Urteil: Pro Mitbestimmung"],
    ["23", "Aristokratie (Herrschaft des Adels) eine Timokratie", "✓ Kontext: Begriffe erklärt"],
    ["24", "(Herrschaft des Besitzes) gemacht. ~~Denn~~ Ab da", "✓ Kontext: Begriffe erklärt"],
    ["25", "hatten die Leute[[^|Z]] die reicher waren, [[genau so|R]] viel", "Urteil: Pro Timokratie"],
    ["26", "Recht wie [[ein Adel|Ww]]. Aber [[auch|W]] [[eben|Ww]] diejenigen[[^|Z]] die", "Urteil: Pro Timokratie"],
    ["27", "nur unter 200 [[Scheffler|R]] hatten, konnten auch", "Urteil: Pro (Ärmere)"],
    ["28", "bei der Volksversammlung abstimmen und klagen.", "Urteil: Pro (Ärmere)"],
  ] },
  { title: "Seite 3 des Originals", sub: "Zeilen 1–10", lines: [
    ["1", "Gemessen am ~~Maßstab~~ heutigen Maßstab der", "✓ Urteil: Werturteil (heute)"],
    ["2", "Gleichberechtigung hat Solon teilweise versagt.", "✓ Urteil zur Themenfrage"],
    ["3", "Zwar konnten nun alle Bürger abstimmen und klagen,", "✓ Urteil: Contra Besitz"],
    ["4", "[[jedoch hing es trotzdem|S]] auch vom Besitz ab, wer [[mehr darf|ug]]", "✓ Urteil: Contra Besitz"],
    ["5", "und wer weniger darf. Und das ist ~~…~~ aus heutiger Sicht", "✓ Urteil: Contra Besitz"],
    ["6", "keine Gleichberechtigung. Dazu kommt noch, dass", "✓ Urteil: Contra Frauen"],
    ["7", "Frauen ~~und~~ ~~ja~~ auch komplett ausgeschlossen blieben[[|uv]].", "◐ Contra: andere Gruppen fehlen"],
    ["8", "Denn Frauen hatten damals nicht das Recht[[^|Z]] politisch [[mitbestimmen zu dürfen|A]].", "✓ Urteil: Contra Frauen"],
    ["9", "[[Was|S]] aus heutiger Sicht bei", ""],
    ["10", "unserer Demokratie unvorstellbar wäre.", ""],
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
    [OK, "Themenfrage benannt: „ob Solon ein Reformer im Zeichen der Gleichberechtigung war“", "S.1 Z.7–8"],
    [OK, "Aufsatz bleibt bei der Frage (Sach- und Werturteil am Ende)", "S.2 Z.19; S.3"],
  ], 2, "2"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: „Solon über seine Reformen“, Fragment 36 (nach West)", "S.1 Z.2–3"],
    [OK, "Autor: Solon", "S.1 Z.2, Z.5"],
    [OK, "Thema: Solons Reformen", "S.1 Z.3–4"],
    [HALF, "Textsorte: „historische Schrift (Gedicht)“; politisch / subjektive Quelle fehlt", "S.1 Z.1"],
    [OK, "Entstehung: 594 v. Chr.", "S.1 Z.5"],
    [HALF, "Adressat: „gebildete Leser“ (erwartet: Nachwelt); „für Solon selbst“ ungenau", "S.1 Z.4–5"],
  ], 6, "4"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [HALF, "Schulden erlassen (Z.2): genannt („beglichen“), ohne Zeilenbeleg", "S.2 Z.8"],
    [HALF, "Rückführung von Sklaven (Z.4): genannt, ohne Zeilenbeleg", "S.2 Z.9–10"],
    [HALF, "Abschaffung der Schuldknechtschaft (Z.5f.): genannt, ohne Zeilenbeleg", "S.2 Z.10–11"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): Gesetze für jeden (Z.9–10), Gewalt und Recht (Z.7–8)", "S.1 Z.9–13"],
    [OK, "Frieden / Schlichter (Z.10ff.): beide Parteien (Z.12), „Schlichter“", "S.1 Z.14–15, Z.22"],
  ], 10, "5"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Positive Selbstdarstellung: „politisches Selbstverständnis“, „selbstüberzeugt“", "S.1 Z.9–10, Z.15"],
    [OK, "Hervorhebung gegenüber anderen: „ein anderer hätte das nicht hinbekommen“ (Beleg fehlt)", "S.1 Z.16"],
    [NO, "Kritische Betrachtung: Schluss „aus 594 v. Chr., also zuverlässig“ ist ein Fehlschluss (subjektive Quelle)", "S.1 Z.5–6"],
    [NO, "Rechtfertigung seines Handelns; Absicht nicht ausdrücklich benannt", ""],
  ], 4, "1"),
  crit("(A/B/C/F) Historischer Kontext", [
    [OK, "Timokratie erklärt („Herrschaft des Besitzes“), Scheffel-Grenzen (500: Archont; unter 200: abstimmen, klagen)", "S.1 Z.23–S.2 Z.3; S.2 Z.23–28"],
    [HALF, "Vier Klassen: nur „4 Klassen nach Scheffel“, die Klassen sind nicht benannt", "S.1 Z.24"],
    [OK, "Schuldenerlass, Rückkauf von Sklaven, Befreiung aus der Schuldknechtschaft (Begriff nicht erklärt)", "S.2 Z.8–11"],
    [HALF, "Neuverteilung des Landes: „den Bauern fehlte immer noch ihr Land“", "S.2 Z.17"],
    [OK, "Zeitliche Einordnung 594 v. Chr.; Vorgeschichte (Drakon, Unzufriedenheit des Volkes)", "S.1 Z.5, Z.20–22"],
    [OK, "Zusätzlich: Exportwirtschaft (Wein, Olivenöl), Unzufriedenheit der Gruppen", "S.2 Z.12–18"],
  ], 6, "5,5"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [HALF, "Kontext stark einbezogen (Timokratie, Besitz, Frauen); Quellenbezug im Urteil fehlt", "S.2 Z.19–28; S.3"],
  ], 2, "1,5"),
  crit("Begründetes Urteil zur Themenfrage", [
    [OK, "Differenziert: damals Reformer der Gleichberechtigung, am heutigen Maßstab „teilweise versagt“", "S.2 Z.19; S.3 Z.1–2"],
  ], 2, "2"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Mitbestimmung des Volkes, Aristokratie wird Timokratie", "S.2 Z.20–28"],
    [OK, "Contra: Rechte hängen weiter vom Besitz ab", "S.3 Z.3–6"],
    [OK, "Contra: Frauen ausgeschlossen (mit Begründung)", "S.3 Z.6–10"],
    [HALF, "Pro: Schuldknechtschaft / Schulden (nur im Kontext, nicht im Urteil)", "S.2 Z.8–11"],
    [NO, "Contra: Ausschluss von Sklaven / Metöken; Pro: Interessenausgleich", ""],
  ], 6, "5,5"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S3: korrigierte Fassung und EWH"),
  p(t("Name: S3", { color: MUTED }), { after: 60 }),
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
  bullet("Klare Gliederung: Einleitung mit Themenfrage, Position des Verfassers, historischer Kontext, Urteil."),
  bullet("Zeilenbelege bei Recht für alle (Z.9–10), Gewalt und Recht (Z.7–8) und Frieden (Z.12)."),
  bullet("Timokratie und Aristokratie werden erklärt. Die Scheffel-Grenzen (500: Archont; unter 200: abstimmen und klagen) sind genau."),
  bullet("Differenziertes Urteil mit zwei Maßstäben: damals Reformer, am heutigen Maßstab „teilweise versagt“. Die Argumente sind ausgeführt und begründet."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Quellenkritik: „aus 594 v. Chr., also zuverlässig“ ist ein Fehlschluss. Die Quelle ist subjektiv (Selbstdarstellung, Rechtfertigung)."),
  bullet("Belege für Schuldenerlass (Z.2), Rückführung (Z.4) und Schuldknechtschaft (Z.5f.) ergänzen. Textsorte genauer (politische Elegie, subjektive Quelle), Adressat Nachwelt."),
  bullet("Die vier Klassen benennen. Die Quelle im Urteil einbeziehen."),
  bullet("Sprache: Kommas bei Relativsätzen, Tempus (Plusquamperfekt), Umgangssprache („halbwegs“, „hinbekommen“, „sauer gemacht“), Zusammen- und Getrenntschreibung."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S3", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 11/18 · AFB II 6/10 · AFB III 9/10 = ", { size: 20 }), t("26/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S3 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S3_Solon.docx" : "Korrektur_S3_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
