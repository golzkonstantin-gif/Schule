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
  { title: "Seite 1 des Originals", sub: "Zeilen 1–27 und Fußnote", lines: [
    ["1", "Das Gedicht „Solon über seine Reformen“[[,|Z]] wurde", "✓ B: Titel"],
    ["2", "um 594 vor Christus aus Solons Fragment 36 [[aus|S]]", "✓ B: Entstehung (594), Titel"],
    ["3", "[[einen|G]] seiner Elegien [[veröffentlicht|ug]]. Das Gedicht wurde", "✓ B: Textsorte (Gedicht, Elegie)"],
    ["4", "sinngemäß auf [[deutsch|R]] übersetzt. Der Text handelt", ""],
    ["5", "von [[Solon's|R]] Blick auf sein politisches Wirken, [[spricht|S]]", "✓ B: Thema"],
    ["6", "[[dadurch|Zg]] das Volk nicht aktiv an, jedoch kann man sein", "◐ B: Adressat"],
    ["7", "Gedicht für interessierte Leser als [[Sichteinlage(?)|Ww]] ver-", "◐ B: Adressat (erwartet: Nachwelt)"],
    ["8", "wenden. Die Themenfrage ist „Solon – ein Reformer im", "✓ A: Themenfrage"],
    ["9", "Zeichen der Gleichberechtigung“[[^|Z]] [[im folgenden|R]] Text[[,|Z]]", "✓ A: Themenfrage"],
    ["10", "werde ich mich ausführlich mit der [[Themenfrage|W]] ausei-", "✓ A: Aufsatz bezieht sich auf die Frage"],
    ["11", "nandersetzen und [[pro und contra Argumente|R]] nennen.", "✓ A: Pro und Contra angekündigt"],
    ["12", "[[Solon – ein Reformer im Zeichen der Gleichberechtigung|W]][[^|Z]]", ""],
    ["13", "ist eine umstrittene Frage. Einerseits hat Solon [[viel Gutes|Ww]]", "Urteil: Pro"],
    ["14", "getan für das [[antike Griechenland|ug]]. Er entfernte Schulden-", "✓ C: Schulden (Z.2)"],
    ["15", "steine, [[sprich|Ww]][[^|Z]] er [[hat|T]] den Bürgern eine neue Chance", "✓ C: Schuldenerlass (Beleg: Fn. 1 vgl. Z.2–3)"],
    ["16", "gegeben und sorgte für Gerechtigkeit[[^|Z]] welche mit der Zeit", "Urteil: Pro Gerechtigkeit"],
    ["17", "[[der Timokratie sich stark verbesserte|S]]. Zudem kaufte er", "Kontext: Timokratie"],
    ["18", "Versklavte(?) frei. In der langen Zeit verlernten einige", "✓ C: Rückführung (Z.4)"],
    ["19", "sogar ihre Heimatsprache[[,|Z]] all das tat er[[^|Z]] um alte Fehler", "✓ C: Rückführung (Z.4–5)"],
    ["20", "durch die strengen Bestrafungen [[Drakon's|R]] [[zu beheben|Zg]] (vgl.", "Kontext: Drakon"],
    ["21", "Z. 3-5). Nicht zu vergessen sei, wie viel er für die", "✓ C: Rückführung (vgl. Z.3–5)"],
    ["22", "Gleichberechtigung [[wirklich opferte|Bg]][[^|Z]] wie z.B. Leute[[^|Z]] die", ""],
    ["23", "unter unwürdiger Knechtschaft lebten, [[zu befreien|S]][[|Bl]].", "◐ C: Schuldknechtschaft (Beleg Z. fehlt)"],
    ["24", "Er brachte das antike Griechenland und das Gesetz", ""],
    ["25", "durch seine Aktionen [[extrem voran!|Ww]] Ohne Solons großen", ""],
    ["26", "Schritt [[wären wir heute nicht in der Demokratie|Lg]][[^|Z]] in der", "Randnotiz „Fazit“ im Kästchen [?]"],
    ["27", "wir leben. Er [[befreite|W]] Leute aus der Schuldknechtschaft ¹", "✓ C: Schuldknechtschaft (Fn. 1: vgl. Z.2–3)"],
    ["Fn", "¹ vgl. Z. 2-3", "Fußnote"],
  ] },
  { title: "Seite 2 des Originals", sub: "Zeilen 1–22 und Fußnoten", lines: [
    ["1", "und half ihnen einen neuen Weg einzuschlagen.", "Urteil: Pro"],
    ["2", "Jedoch gab es auch [[Sachen|Ww]][[^|Z]] die nicht gut liefen.", "Urteil: Contra"],
    ["3", "Die [[Timokratie war ein Gesetz|Df]], bei welchem ent-", "◐ Kontext: Timokratie (Begriff falsch erklärt)"],
    ["4", "schied[[^|Z]] [[wie viel Rechte|G]] man hat anhand des ~~Reich~~ >Besitz-", "✓ Kontext: Besitz = Rechte"],
    ["5", "tums. In seinem Gedicht macht er klar, dass er für", "✓ C: Recht für alle"],
    ["6", "alle einigermaßen(?) die gleichen Gesetze und für jeden ein", "✓ C: Recht für alle"],
    ["7", "laut ihm passendes Recht gab.² In Wahrheit war es", "✓ C: Recht für alle (Fn. 2: Z.7–8); D"],
    ["8", "jedoch nicht so fair wie aus [[seinem Betracht|A]]. Es war", "✓ D: kritische Betrachtung"],
    ["9", "entscheidend[[^|Z]] wie viele Scheffel man [[besitzt|T]] ~~und~~", "✓ Kontext: Scheffel"],
    ["10", "~~Wetten~~ [[um davon abhängig zu machen|S]][[^|Z]] welchen", "✓ Kontext: Besitz bestimmt den Platz"],
    ["11", "Platz man in der Gesellschaft einnimmt. Ob Geschworenengericht,", "✓ Kontext: Ämter"],
    ["12", "[[Rat der 400, Archont oder Areopag|S]]. Der Text ist klar", "✓ Kontext: Ämter nach Besitz"],
    ["13", "und deutlich aus seiner Sicht geschrieben, was man", "✓ D: Subjektivität der Quelle"],
    ["14", "daran [[erkennt|W]], dass er die Ungleichheit nicht erkennt", "✓ D: kritische Betrachtung"],
    ["15", "und nur seine Erfolge sieht. Der Text ist sehr persön-", "✓ D: Betonung eigener Erfolge"],
    ["16", "lich und gefühlvoll verfasst. Die erste Strophe bzw. [[Zeile|Fs]]", "✓ B: Textsorte (subjektiv)"],
    ["17", "lässt sich inhaltlich zusammenfassen, dass er", ""],
    ["18", "die Mutter der Olympischen Götter als Zeugin seiner", "Quelle: Z.1–2"],
    ["19", "Taten hat.³ Zudem ist er noch der Meinung, dass er", "Quelle: Z.1–2 (Fn. 3)"],
    ["20", "das Volk [[aufhielt|M]][[^|Z]] bevor ein anderer alles verrissen(?) hätte", "✓ D: Abgrenzung; ◐ C: Frieden"],
    ["21", "(vgl. Z. 11). [[Was|S]] man klar in Frage setzen kann.", "✓ D: kritische Betrachtung (Z.11)"],
    ["22", "~~Die wesentlichen Veränderungen waren einerseits~~", ""],
    ["Fn", "² vgl. Z. 7-8      ³ vgl. Z. 1-2", "Fußnoten"],
  ] },
  { title: "Seite 3 des Originals", sub: "Zeilen 1–14 und Fußnote", lines: [
    ["1", "Anhand der oben genannten Argumente[[,|Z]] lässt sich", "Urteil: Fazit"],
    ["2", "die wesentliche Veränderung durch Solons Reformen", ""],
    ["3", "erläutern. Solon wandte sich [[teilweise stark|Ww]] von", ""],
    ["4", "Drakons Gesetzen ab.[[①|Zg]] Dies wird deutlich, als er", "Kontext: Drakon"],
    ["5", "die Schuldknechtschaft [[ablegte|Ww]] und Versklavte in ihre", "Kontext (Wiederholung)"],
    ["6", "Heimat [[zurück brachte|R]]. Er hat viel Gutes für den", ""],
    ["7", "Anfang der Demokratie getan. Jedoch lebten die Leute", "Urteil: Contra"],
    ["8", "in der Timokratie[[^|Z]] da ihre Rechte von ihrem Besitz", "✓ Urteil: Contra Besitz"],
    ["9", "abhängig waren. Die [[Bauern (Theten)|I/f]] konnten in der damaligen", "✓ Urteil: Contra Theten"],
    ["10", "Regierung nicht den selben [[Posten|Ww]] einnehmen wie die", "✓ Urteil: Contra Ämterzugang"],
    ["11", "Ritter. Abschließend lässt sich sagen, dass Solon", "✗ Urteil zur Themenfrage fehlt"],
    ["12", "[[essentiell|Ww]] [[war für unser heutiges Leben|Th, Lg]]. Er [[hatte|T]]", "✗ Gleichberechtigung wird nicht genannt"],
    ["13", "einiges noch nicht „richtig“ gemacht, doch [[verbesserte|S]]", ""],
    ["14", "auf jeden Fall die vorherige Lage.", ""],
    ["Fn", "① der Aristokratie ab", "Fußnote (Zusammenhang unklar)"],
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
    [OK, "Themenfrage wörtlich benannt", "S.1 Z.8–9"],
    [OK, "Aufsatz bezieht sich auf die Frage, Pro und Contra werden angekündigt", "S.1 Z.9–11"],
  ], 2, "1"),
  crit("(B) Formale Merkmale (TATTEA)", [
    [OK, "Titel: „Solon über seine Reformen“, Fragment 36", "S.1 Z.1–2"],
    [OK, "Autor: Solon", "S.1 Z.2"],
    [OK, "Thema: Solons Blick auf sein politisches Wirken", "S.1 Z.4–5"],
    [OK, "Textsorte: Gedicht (Elegie); später „persönlich und gefühlvoll“, aus seiner Sicht", "S.1 Z.3; S.2 Z.13–16"],
    [OK, "Entstehung: um 594 v. Chr.", "S.1 Z.2"],
    [HALF, "Adressat: „interessierte Leser“ (erwartet: Nachwelt)", "S.1 Z.6–7"],
  ], 6, "4"),
  crit("(C) Inhalt der Quelle (mit Belegen)", [
    [OK, "Schulden erlassen (Z.2): „entfernte Schuldensteine“; Beleg erst über Fußnote 1", "S.1 Z.14–15, Z.27"],
    [OK, "Rückführung von Sklaven (Z.4): „kaufte Versklavte frei“, Heimatsprache (vgl. Z.3–5)", "S.1 Z.17–21"],
    [OK, "Abschaffung der Schuldknechtschaft (Z.5f.): „befreite Leute aus der Schuldknechtschaft“ (Fn. 1: Z.2–3)", "S.1 Z.22–23, Z.27"],
    [OK, "Angemessenes Recht für alle (Z.8ff.): „für jeden ein passendes Recht“ (Fn. 2: Z.7–8)", "S.2 Z.5–7"],
    [HALF, "Frieden / Konflikte gelöst (Z.10ff.): „das Volk aufhielt, bevor ein anderer …“ (vgl. Z.11), ohne Hinweis auf Schlichtung", "S.2 Z.19–21"],
  ], 10, "9"),
  head("AFB II: Sach- und Problemanalyse (40 %)", "10 P"),
  crit("(D) Position des Verfassers, Richtigkeit, Absichten", [
    [OK, "Selbstdarstellung: „sieht nur seine Erfolge“, Text aus seiner Sicht", "S.2 Z.13–15"],
    [OK, "Hervorhebung gegenüber anderen („bevor ein anderer alles …“)", "S.2 Z.19–21"],
    [OK, "Kritische Betrachtung: „In Wahrheit nicht so fair“, „erkennt die Ungleichheit nicht“, „in Frage setzen“", "S.2 Z.7–8, Z.13–15, Z.21"],
    [NO, "Absicht / Rechtfertigung nicht ausdrücklich benannt", ""],
  ], 4, "2,5"),
  crit("(A/B/C/F) Historischer Kontext", [
    [HALF, "Timokratie: Rechte nach Besitz richtig, aber „Timokratie war ein Gesetz“ (Df)", "S.2 Z.3–5"],
    [OK, "Scheffel bestimmen den Platz: Geschworenengericht, Rat der 400, Archont, Areopag", "S.2 Z.9–12"],
    [NO, "Vier Steuerklassen nicht benannt (nur Ritter und Theten)", "S.3 Z.9–11"],
    [OK, "Schuldknechtschaft aufgehoben, Schuldenerlass, Rückkauf von Sklaven", "S.1 Z.14–23; S.3 Z.5–6"],
    [NO, "Neuverteilung des Landes", ""],
    [OK, "Zeitliche Einordnung 594 v. Chr.; zusätzlich Drakon", "S.1 Z.2, Z.19–20; S.3 Z.3–4"],
  ], 6, "4"),
  head("AFB III: Urteil (30 %)", "10 P"),
  crit("Urteil unter Einbezug von Quelle und Kontext", [
    [OK, "Argumente stützen sich auf Quelle (Z.7–8, Z.11) und Kontext (Scheffel, Ämter, Theten)", "S.1 Z.12–S.3 Z.10"],
  ], 2, "1,5"),
  crit("Begründetes Urteil zur Themenfrage", [
    [HALF, "Fazit nur allgemein („essentiell für unser heutiges Leben“, „einiges nicht richtig gemacht“); Gleichberechtigung wird nicht beantwortet", "S.3 Z.11–14"],
  ], 2, "0,5"),
  crit("Mind. 3 ausgeführte Argumente", [
    [OK, "Pro: Schuldensteine entfernt, neue Chance, Gerechtigkeit", "S.1 Z.13–16"],
    [OK, "Pro: Versklavte freigekauft, Schuldknechtschaft beendet, neuer Weg", "S.1 Z.17–23, Z.27–S.2 Z.1"],
    [OK, "Contra: Besitz (Scheffel) bestimmt den Platz und die Rechte", "S.2 Z.2–12"],
    [OK, "Contra: Text einseitig, Ungleichheit wird nicht erkannt", "S.2 Z.13–15"],
    [OK, "Contra: Theten haben nicht die gleichen Ämter wie die Ritter", "S.3 Z.7–10"],
    [NO, "Contra: Ausschluss von Frauen / Sklaven / Metöken", ""],
  ], 6, "5"),
]);

// ---------- Dokument ----------
const children = [
  kicker("Geschichte · Klausur · Quelle: Solon, Fragment 36"),
  h1("Arbeit S5: korrigierte Fassung und EWH"),
  p(t("Name: S5", { color: MUTED }), { after: 60 }),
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
  bullet("Sehr gute Quellenarbeit: alle fünf Kernaussagen mit Fußnoten „vgl. Z. …“ belegt, auch die Zeilen für Rückführung und Recht für alle."),
  bullet("Echte Quellenkritik („In Wahrheit nicht so fair“, „sieht nur seine Erfolge“, „kann man klar in Frage setzen“) und Hinweis auf die persönliche Sicht."),
  bullet("Kontext genau: Scheffel bestimmen den Platz, mit Geschworenengericht, Rat der 400, Archont und Areopag. Pro und Contra werden angekündigt und eingehalten."),
  p(t("Daran lässt sich gezielt arbeiten", { bold: true, color: RED }), { before: 70, after: 30 }),
  bullet("Das Fazit muss die Themenfrage beantworten („Reformer im Zeichen der Gleichberechtigung?“). „Essentiell für unser heutiges Leben“ ist überhöht, ohne Bezug zur Gleichberechtigung."),
  bullet("Timokratie ist eine politische Ordnung, kein Gesetz. Die vier Klassen benennen. „Bauern (Theten)“ stimmt nicht, die Theten sind die Arbeiter."),
  bullet("Quellenanalyse und Pro/Contra-Argumente trennen. Befreiung, Schuldknechtschaft und Rückführung stehen mehrfach. Die Absicht (Rechtfertigung) benennen. Im Contra auch Frauen, Sklaven und Metöken nennen."),
  bullet("Sprache: Kommas (Nebensätze, Relativsätze), kein Apostroph beim Genitiv („Solons“, „Drakons“), Umgangssprache („sprich“, „Sachen“, „extrem voran“), Satzfragmente und Wiederholungen."),
  new Paragraph({ children: [new PageBreak()] }),
  kicker("Erwartungshorizont"),
  h1("Ausgefüllter EWH (Punkte zum Eintragen)"),
  p(t("Name: S5", { color: MUTED }), { after: 40 }),
  p([mk(OK), t(" erfüllt   ", { size: 18 }), mk(HALF), t(" teilweise   ", { size: 18 }), mk(NO), t(" fehlt   ", { size: 18 }), t("Fundstellen in grau: S. = Seite des Originals, Z. = Heftzeile. Das Punktefeld bleibt für deine Eintragung frei, der Vorschlag steht klein darunter. Vorschläge nach Regel der Kollegin: nur Erklärtes zählt.", { size: 16, color: MUTED })], { after: 80 }),
  ewh,
  p([t("Summe der Vorschläge:  ", { bold: true, color: NAVY, size: 22 }), t("AFB I 14/18 · AFB II 6/10 · AFB III 7/10 = ", { size: 20 }), t("27/38 P", { bold: true, size: 22 }), t("   (ohne Abzug für die Sprache)", { size: 16, color: MUTED })], { before: 100, after: 40 }),
];

const ONLY = process.env.EWH_ONLY === "1";
if (ONLY) { const i = children.map(c => c instanceof Paragraph && c.options && 0).length; }
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 700, left: 850, right: 850 } } },
    footers: { default: new Footer({ children: [p([t("Arbeit S5 · Solon, Fragment 36 · Seite ", { size: 16, color: MUTED }), new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED, font: "Calibri" })], { align: AlignmentType.CENTER, after: 0 })] }) },
    children: ONLY ? children.slice(children.length - 7) : children,
  }],
});
Packer.toBuffer(doc).then(buf => { fs.writeFileSync(path.join(OUT, ONLY ? "EWH_S5_Solon.docx" : "Korrektur_S5_Solon.docx"), buf); console.log("ok", JSON.stringify(counts), sumF, sumS); });
