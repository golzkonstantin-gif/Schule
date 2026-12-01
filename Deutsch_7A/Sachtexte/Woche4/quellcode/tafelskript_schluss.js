const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle,
  ShadingType, AlignmentType, VerticalAlign, HeightRule, PageBreak, Header, Footer, TabStopType,
  PageNumber,
} = require("docx");

const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", BOARD = "F3F6F1";
const C = { hv: "D9534F", mv: "2E9E6B", p2: "E8A33D", inf: "3F7CC4" };
const W = 10206;

const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 22, bold: o.bold, italics: o.italics, color: o.color || "000000", underline: o.u ? {} : undefined });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before ?? 0, after: o.after ?? 100, line: o.line }, keepNext: o.keepNext, indent: o.indent });
const h1 = (text) => p(t(text, { font: "Cambria", size: 40, bold: true, color: NAVY }), { after: 60 });
const kicker = (text) => p(t(text.toUpperCase(), { size: 18, color: MUTED, bold: true }), { after: 20 });
const h2 = (label, text, after = 80) => p([t(label + "  ", { font: "Cambria", size: 26, bold: true, color: C.hv }), t(text, { font: "Cambria", size: 26, bold: true, color: NAVY })], { before: 200, after, keepNext: true });
const h3 = (text, col = NAVY) => p(t(text, { font: "Cambria", size: 23, bold: true, color: col }), { before: 120, after: 60, keepNext: true });
const gap = (n = 80) => p(t(""), { after: n });
const br = () => new Paragraph({ children: [new PageBreak()] });

const none = { style: BorderStyle.NONE, size: 0, color: NAVY };
const noBorders = { top: none, bottom: none, left: none, right: none };
const solid = (c = NAVY, s = 8) => ({ style: BorderStyle.SINGLE, size: s, color: c });
const allBorders = (b) => ({ top: b, bottom: b, left: b, right: b });
const dashed = { style: BorderStyle.DASHED, size: 8, color: "7A869E" };
const thin = allBorders(solid("B9C6E8", 6));

function cell(children, o = {}) {
  return new TableCell({
    children: Array.isArray(children) ? children : [children],
    width: { size: o.w, type: WidthType.DXA },
    shading: undefined, // Tinte sparen: keine Farbflächen im Druck
    borders: o.borders || thin,
    verticalAlign: o.valign || VerticalAlign.CENTER,
    margins: { top: o.m ?? 60, bottom: o.m ?? 60, left: o.ml ?? 100, right: 100 },
    columnSpan: o.span,
  });
}
const table = (widths, rows) => new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows });
const row = (cells, h, rule = HeightRule.ATLEAST) => new TableRow({ children: cells, height: h ? { value: h, rule } : undefined, cantSplit: true });
const hdr = (txt, w, fill = NAVY, size = 20) => cell(p(t(txt, { bold: true, color: NAVY, size }), { align: AlignmentType.CENTER, after: 0 }), { w, fill });
const tc = (txt, w, o = {}) => cell(p(Array.isArray(txt) ? txt : t(txt, { size: o.size || 21, bold: o.bold, color: o.color, font: o.font, italics: o.it }), { after: 0, align: o.align }), { w, fill: o.fill });

// simple grid table: header + rows of strings/runs
function grid(widths, head, rows, o = {}) {
  return table(widths, [
    row(head.map((h, i) => hdr(h, widths[i], o.headFill ? o.headFill[i] : NAVY)), 420),
    ...rows.map((r) => row(r.map((v, i) => tc(v, widths[i], { font: o.fonts && o.fonts[i], align: o.align && o.align[i], bold: o.bold && o.bold[i], color: o.colors && o.colors[i] })), o.h || 460)),
  ]);
}

function box(children, fill = LIGHT2, border) {
  return table([W], [row([cell(children, { w: W, fill, borders: border || allBorders(solid("B9C6E8", 8)), m: 140, ml: 180 })])]);
}
// Merksatz box
function merk(nr, title, runs) {
  return box([
    p([t(`Merksatz ${nr} · `, { bold: true, color: C.hv, size: 20 }), t(title, { bold: true, color: NAVY, size: 22, font: "Cambria" })], { after: 60 }),
    ...runs.map((r) => p(r, { after: 40 })),
  ], LIGHT2);
}
// Tafel box
function tafel(title, children) {
  return table([W], [
    row([cell(p(t("TAFEL · " + title, { bold: true, color: NAVY, size: 18 }), { after: 0 }), { w: W, fill: "3D4A3F", borders: allBorders(solid("3D4A3F", 12)) })]),
    row([cell(children, { w: W, fill: BOARD, borders: allBorders(solid("3D4A3F", 12)), m: 140, ml: 200 })]),
  ]);
}
const R = (s) => t(s, { bold: true, color: C.hv, font: "Cambria", size: 22 });
const Y = (s) => t(s, { bold: true, color: "C98A1E", font: "Cambria", size: 22 });
const B = (s) => t(s, { bold: true, color: C.inf, font: "Cambria", size: 22 });
const N = (s, o = {}) => t(s, Object.assign({ font: "Cambria", size: 22 }, o));
const S = (s, o = {}) => t(s, Object.assign({ size: 21 }, o));


// ================================================================
// Gemeinsame Bausteine für Tafelskripte
// ================================================================

const header = (label) => new Header({
  children: [new Paragraph({
    tabStops: [{ type: TabStopType.RIGHT, position: W }],
    children: [t("Deutsch · Klasse 7A · " + label, { size: 17, color: MUTED }), t("\tfür die Lehrkraft", { size: 17, color: MUTED })],
  })],
});
const footer = (label) => new Footer({
  children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: [label + " · Seite ", PageNumber.CURRENT] })] })],
});

// ---------- Was die Klasse gerade tut (nur zur Planung) ----------
const LABELS = {
  zuhoeren: "hört zu", gemeinsam: "macht mündlich mit", abschreiben: "schreibt ab", luecken: "arbeitet allein",
  tafel: "kommt an die Tafel", kontrolle: "kontrolliert", partner: "arbeitet zu zweit", fertig: "gibt ab", gruppe: "arbeitet in der Gruppe",
};
function labelCell(m, w) {
  return cell([
    p(t("Klasse", { size: 16, color: MUTED }), { after: 10 }),
    p(t(LABELS[m], { bold: true, color: NAVY, size: 20 }), { after: 0 }),
  ], { w, fill: LIGHT, borders: allBorders(solid("D5DDEE", 6)), m: 100, valign: VerticalAlign.TOP });
}

// Schritt: Modus + Inhalt
const BW = 1700, CW = W - BW;
function step(m, parts) {
  const children = [];
  if (parts.say) children.push(p([t("Ansage: ", { bold: true, size: 20, color: C.hv }), t("„" + parts.say + "“", { italics: true, size: 21 })], { after: 60 }));
  (parts.do || []).forEach((d) => children.push(p(Array.isArray(d) ? d : S(d), { after: 50 })));
  if (parts.board) { children.push(...[].concat(parts.board)); children.push(p(t(""), { after: 20 })); }
  if (parts.sol) children.push(p([t("Lösung: ", { bold: true, size: 19, color: MUTED }), t(parts.sol, { size: 19, color: MUTED })], { after: 0 }));
  if (children.length && !parts.sol && !parts.board) children[children.length - 1] = children[children.length - 1];
  return table([BW, CW], [row([labelCell(m, BW), cell(children, { w: CW, borders: allBorders(solid("D5DDEE", 6)), m: 100, ml: 160, valign: VerticalAlign.TOP })])]);
}
const steps = (arr) => arr.flatMap((s) => [step(s[0], s[1]), p(t(""), { after: 40 })]);

// Tafel-Kasten (innerhalb eines Schritts)
const TW = CW - 340;
function board(title, children) {
  return table([TW], [
    row([cell(p(t("TAFEL · " + title, { bold: true, color: NAVY, size: 16 }), { after: 0 }), { w: TW, fill: "3D4A3F", borders: allBorders(solid("3D4A3F", 12)), m: 30 })]),
    row([cell(children, { w: TW, fill: BOARD, borders: allBorders(solid("3D4A3F", 12)), m: 100, ml: 160 })]),
  ]);
}
const bl = (runs, o = {}) => p(Array.isArray(runs) ? runs : [N(runs)], Object.assign({ after: 30 }, o));
// Merksatz steht auf der Folie (nicht an der Tafel)
function folie(title, children) {
  return table([TW], [
    row([cell(p(t("FOLIE · " + title, { bold: true, color: NAVY, size: 16 }), { after: 0 }), { w: TW, fill: NAVY, borders: allBorders(solid(NAVY, 12)), m: 30 })]),
    row([cell(children, { w: TW, fill: LIGHT, borders: allBorders(solid(NAVY, 12)), m: 100, ml: 160 })]),
  ]);
}
const merkBoard = (nr, title, runs) => folie(`Merksatz ${nr} – abschreiben, rot umrahmen`, [
  p([t(title, { bold: true, color: C.hv, font: "Cambria", size: 22 })], { after: 40 }),
  p(runs, { after: 0 }),
]);
// Übung an der Tafel – immer im gleichen Format
function auftrag(title, todo, lines, meta) {
  return board("rechts · " + title, [
    ...todo.map((x, i) => p([t(`${i + 1}. `, { bold: true, color: NAVY, size: 21 }), t(x, { bold: true, color: NAVY, size: 21 })], { after: 30 })),
    p(t(""), { after: 30 }),
    ...lines,
    p(t(""), { after: 30 }),
    p([t("Zeit: ", { bold: true, size: 19, color: "3D4A3F" }), t(meta, { size: 19, color: "3D4A3F" }), t("     Fertig? Stift hinlegen und noch einmal durchlesen.", { size: 19, italics: true, color: "3D4A3F" })], { after: 0 }),
  ]);
}
function phase(nr, title, min) {
  return p([t(`${nr}  `, { font: "Cambria", size: 28, bold: true, color: C.hv }), t(title, { font: "Cambria", size: 28, bold: true, color: NAVY }), t(`   ${min} Min.`, { size: 20, bold: true, color: "C77C12" })], { before: 200, after: 100, keepNext: true });
}



// Tafelskript Doppelstunde (90 Min.): Teil 1 Absätze fertig + Schluss · Teil 2 Partnerkorrektur + Sprachtraining Nominalisierung – AVIVA, mit Präsentation. Ohne Farbflächen.
const D = require("./schluss_daten.js");
const avivaPhase = (k, title, min) => p([t(`${k}  `, { font: "Cambria", size: 28, bold: true, color: C.hv }), t(title, { font: "Cambria", size: 28, bold: true, color: NAVY }), t(`   ${min} Min.`, { size: 20, bold: true, color: "C77C12" })], { before: 200, after: 100, keepNext: true });
const doc = [];
doc.push(kicker("Tafelskript für die Lehrkraft · Doppelstunde (90 Min.) · AVIVA · mit Präsentation (20 Folien)"), h1("Der letzte Schliff – Schluss und Sprachtraining"));
doc.push(box([p([S("Bezug: ", { bold: true }), S("Letzte Stunde: Hauptteil zur eigenen Sportart – die Absätze wurden nicht fertig, deshalb zuerst Weiterschreiben (Wiederholung). Der Schluss folgt dem bewährten Muster: drei Merkmale als Vorgabe, Beispiel aus dem Tischtennis, wenig Input. In den Texten fallen typische Fehler auf: Substantive klein, Verben als Substantive klein, das/dass, fehlendes Komma vor weil/wenn/dass – sie stehen für die Partnerkorrektur an der Tafel. Das Sprachtraining vertieft den häufigsten Fehler: Verben als Substantive (Nominalisierung) mit Signalwort. Am Ende prüfen die Schüler (*) ihren eigenen Text noch einmal darauf.")], { after: 0 })]));
doc.push(p([S("Ziel Teil 1: ", { bold: true }), S(D.Z1, { italics: true })], { before: 120, after: 20 }));
doc.push(p([S("Ziel Teil 2: ", { bold: true }), S(D.Z2, { italics: true })], { after: 40 }));
doc.push(p([S("Antwort auf „Was habt ihr heute gelernt?“: ", { bold: true }), S("„Ein Schluss fasst zusammen, knüpft an die Einleitung an und gibt einen Ausblick. Und: Wenn vor einem Verb ein Signalwort wie beim, das oder zum steht, ist es ein Substantiv und wird großgeschrieben.“")], { after: 80 }));
doc.push(board("Seitentafel links · vor der Stunde anschreiben, bleibt stehen", [
  p([t("Teil 1 – Ziel: ", { bold: true, size: 20, color: NAVY }), t(D.Z1, { size: 20, italics: true })], { after: 30 }),
  p([t("Teil 2 – Ziel: ", { bold: true, size: 20, color: NAVY }), t(D.Z2, { size: 20, italics: true })], { after: 40 }),
  ...["Leseband", "Hauptteil fertig schreiben", "Schluss: Merksatz und Schreiben", "Partnerkorrektur", "Sprachtraining: Verben als Substantive – Ü1, Ü2", "* Ü3 eigenen Text prüfen", "Zielcheck"].map((a, i) => p(t(`${i + 1}  ${a}`, { size: 20 }), { after: 10 })),
]));
doc.push(p(t(""), { after: 40 }));
doc.push(board("Tafel Mitte · vor Teil 2 anschreiben, bleibt bis zum Ende stehen: Darauf achtet ihr", [
  ...D.FEHLER.map(([k, h, ex]) => p([t(k + "  ", { bold: true, size: 22, color: k === "Z" ? C.mv : C.hv, font: "Cambria" }), t(h + ":  ", { bold: true, size: 21 }), t(ex, { size: 20 })], { after: 40 })),
  p(t("R = Rechtschreibung · Z = Zeichensetzung · mit Bleistift an den Rand – nicht selbst verbessern", { size: 19, italics: true, color: MUTED }), { before: 40, after: 0 }),
]));
doc.push(p(t(""), { after: 40 }));
doc.push(h3("Ablauf"));
doc.push(grid([800, 900, 1200, 3300, 4006], ["Zeit", "AVIVA", "Folie", "Phase", "Alle Schüler …"], [
  ["3′", "A", "1–2", "Ablauf der Doppelstunde, zwei Ziele", "hören zu"],
  ["10′", "V", "3", "Leseband", "lesen mit der angesagten Methode"],
  ["15′", "V", "4–5", "Hauptteil fertig schreiben (Wiederholung)", "schreiben allein im Heft; Leitfragen auf Folie 5"],
  ["4′", "I", "6–7", "Merksatz Schluss + Beispiel Tischtennis", "kleben den Schnipsel ein, ordnen Farben zu"],
  ["12′", "V", "8", "Schluss schreiben", "schreiben allein im Heft"],
  ["13′", "V", "9–11", "Teil 2: Partnerkorrektur (4 Fehlerarten)", "prüfen zu zweit (R/Z am Rand), verbessern allein mit Grün"],
  ["5′", "I", "12–13", "Sprachtraining: entdecken → Merksatz", "nennen das Signalwort, kleben den Schnipsel ein"],
  ["8′", "V", "14–15", "Ü1 Groß oder klein? + Lösung", "lösen allein, verbessern mit Grün"],
  ["10′", "V", "16–17", "Ü2 Fehlertext (eigene Sportart) + Lösung", "lösen allein auf dem Schnipsel, verbessern mit Grün"],
  ["*", "V", "18", "* Ü3 eigenen Text prüfen", "Schnelle prüfen ihren Sachtext"],
  ["8′", "A", "19–20", "Zielcheck + Lösung", "lösen allein, verbessern mit Grün"],
], { bold: [true, true, false, true, false], colors: [C.hv, C.hv, MUTED, NAVY, null], h: 300 }));
doc.push(p([S("Zeit: ", { bold: true, color: C.hv }), S("88 Min. Puffer: * Ü3 entfällt oder wird Hausaufgabe. Wenn Teil 1 länger dauert: Ü1 nur a–d, Lösung für e–h zeigen.")], { before: 80, after: 60 }));
doc.push(h3("So sieht das Heft am Ende aus"));
doc.push(table([2300, 7906], [
  ["Hauptteil", "Absatz bzw. Absätze fertig, mit Teilüberschrift"],
  ["Schluss", "Merksatz-Schnipsel (oben) eingeklebt · Schluss (2–3 Sätze)"],
  ["Korrektur", "R/Z am Rand (Bleistift, vom Partner) · Verbesserungen mit Grün"],
  ["Sprachtraining", "Überschrift „Sprachtraining: Verben als Substantive“ · Merksatz-Schnipsel (unten) · Ü1 a–h · Ü2-Schnipsel eingeklebt · Zielcheck"],
].map(([a, b]) => row([tc(a, 2300, { bold: true }), tc(b, 7906)]))));
doc.push(p([S("Material: ", { bold: true }), S("Präsentation „Doppelstunde_Schluss_Sprachtraining.pptx“ · Schnipsel „Schnipsel_Merksaetze_Schluss_Nominalisierung“ (2 pro A4, für alle) · „Schnipsel_Fehlertext_Nominalisierung_3_Fassungen“ (je Seite 3 Schnipsel: Judo, Handball, Gewichtheben – nach Sportart sortieren) · Hilfe-Schnipsel „Schnipsel_Hilfe_Leitfragen_Hauptteil“ (bei Bedarf) · Bleistifte · Leseband-Texte · Handreichung Polnisch für S-PL („Handreichung_Polnisch_Schluss_Nominalisierung“; sie bekommt den Fehlertext Handball).")], { before: 80, after: 60 }));

doc.push(p(t("TEIL 1 · SCHREIBEN", { bold: true, size: 22, color: MUTED }), { before: 160, after: 0 }));
doc.push(avivaPhase("A", "Ankommen: Ablauf und Ziele", 3));
doc.push(...steps([["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. Heute macht ihr euren Sachtext fertig: Absätze zu Ende, dann der Schluss. Danach prüft ihr gegenseitig die Rechtschreibung, und im Sprachtraining geht es um einen Fehler, den viele von euch gemacht haben.", do: ["Folie 1–2. Auf die Ziele an der Seitentafel zeigen."] }]]));
doc.push(avivaPhase("V", "Vorwissen aktivieren: Leseband", 10));
doc.push(...steps([["partner", { say: "Nehmt euren Leseband-Text. Heute lest ihr mit der Methode … (ansagen). Nach jedem Abschnitt fasst ihr in einem Satz zusammen, worum es ging.", do: ["Folie 3. Methode nach Methodenkarte, an der Tafel benennen."] }]]));
doc.push(avivaPhase("V", "Hauptteil fertig schreiben (Wiederholung)", 15));
doc.push(...steps([["luecken", { say: "Jetzt arbeitet ihr allein. Lest euren Absatz durch und prüft die drei Merkmale: Teilüberschrift, Fachbegriff erklärt, Beispiel oder Zahl. Schreibt zu Ende oder ergänzt, was fehlt. Wer fertig ist: zweiter Absatz. Fertig? Stift hinlegen.", do: ["Folie 4, dann Folie 5 (Leitfragen) stehen lassen. Hilfe-Schnipsel bei Bedarf.", "Zuerst zu denen, die letzte Stunde Hilfe brauchten."] }]]));
doc.push(avivaPhase("I", "Informieren: der Schluss", 4));
doc.push(...steps([
  ["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. Auch der Schluss hat drei Merkmale: Erstens fasst er das Wichtigste zusammen. Zweitens schlägt er den Bogen zur Einleitung. Drittens gibt er einen Ausblick oder Tipp. Und: nichts Neues, zwei bis drei Sätze. Klebt den Schnipsel ein – den oberen Teil brauchen wir jetzt.", do: ["Folie 6. Merksatz-Schnipsel austeilen."] }],
  ["gemeinsam", { say: "Hier ein Beispiel aus meinem Sport. Welche Farbe gehört zu welchem Merkmal?", sol: "blau: zusammenfassen („Tischtennis ist also …“) · rot: Bogen zur Einleitung (Frage vom Anfang beantwortet) · grün: Tipp (Probetraining)", do: ["Folie 7. Zwei Antworten, dann weiter."] }],
]));
doc.push(avivaPhase("V", "Verarbeiten: Schluss schreiben", 12));
doc.push(...steps([["luecken", { say: "Jetzt arbeitet ihr allein. Die Aufgabe steht vorne. Lest eure Einleitung: Woran könnt ihr anknüpfen? Schreibt zwei bis drei Sätze ins Heft mit den drei Merkmalen. Nutzt die Satzanfänge. Fertig? Stift hinlegen.", do: ["Folie 8. Häufige Fehler: neue Informationen · Meinung statt Ausblick · zu lang."] }]]));

doc.push(p(t("TEIL 2 · ÜBERARBEITEN", { bold: true, size: 22, color: MUTED }), { before: 200, after: 0 }));
doc.push(avivaPhase("V", "Partnerkorrektur: vier typische Fehler", 13));
doc.push(...steps([
  ["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. In euren Texten habe ich vier Fehler oft gesehen. Sie stehen an der Tafel: Substantive groß, Verben als Substantive groß, das oder dass, Komma vor weil, wenn, dass.", do: ["Folie 9–10. Tafelbild Mitte (siehe oben) zeigen."] }],
  ["partner", { say: "Tauscht die Hefte. Lest den Sachtext eures Partners und achtet nur auf diese vier Fehler. Schreibt mit Bleistift R oder Z an den Rand der Zeile. Verbessert nicht selbst! Sechs Minuten.", do: ["Folie 11. Herumgehen; bei Zweifel ein ? an den Rand."] }],
  ["kontrolle", { say: "Gebt die Hefte zurück. Jetzt arbeitet ihr allein: Sucht den Fehler in jeder markierten Zeile und verbessert mit Grün. Fertig? Stift hinlegen.", do: ["Wer einen Fehler nicht findet: Partner kurz fragen."] }],
]));
doc.push(avivaPhase("I", "Sprachtraining: Verben als Substantive", 5));
doc.push(...steps([
  ["gemeinsam", { say: "Jetzt schreibt ihr die Überschrift ab: Sprachtraining: Verben als Substantive. Stifte liegen. Seht euch die Sätze an. Einmal klein, einmal groß – was steht vor dem großgeschriebenen Verb?", sol: "Beim Aufschlagen – beim · Das Trainieren – das → Signalwort davor → das Verb ist ein Substantiv → groß", do: ["Folie 12."] }],
  ["zuhoeren", { say: "Das ist die Regel: Steht ein Signalwort davor, wird das Verb zum Substantiv und großgeschrieben. Signalwörter sind Artikel, Präposition mit Artikel wie beim und zum, Possessivpronomen und Adjektive. Den Merksatz habt ihr schon – unterer Teil des Schnipsels.", do: ["Folie 13. Englisch: running → das Laufen. Für S-PL: biegać → bieganie."] }],
]));
doc.push(avivaPhase("V", "Ü1 Groß oder klein?", 8));
doc.push(...steps([
  ["luecken", { say: "Jetzt arbeitet ihr allein. Die Aufgabe steht vorne. Schreibt das Wort richtig ins Heft, bei Großschreibung mit Signalwort. Fünf Minuten. Fertig? Stift hinlegen.", sol: D.UE1.map(([, w, sig], i) => `${String.fromCharCode(97 + i)}) ${w}${sig ? " (" + sig + ")" : " – klein"}`).join(" · "), do: ["Folie 14."] }],
  ["kontrolle", { say: "Vergleicht und verbessert mit Grün.", do: ["Folie 15. Bei klein nachfragen: Warum? – Kein Signalwort, das Verb ist das Prädikat."] }],
]));
doc.push(avivaPhase("V", "Ü2 Fehlertext in der eigenen Sportart", 10));
doc.push(...steps([
  ["luecken", { say: "Jetzt arbeitet ihr allein. Jeder bekommt einen Text zu seiner Sportart. Fünf Verben sind falsch kleingeschrieben. Unterstreicht das Signalwort, streicht das Wort durch und schreibt es richtig darüber. Fertig? Stift hinlegen.", sol: "1 mit dem Aufwärmen · 2 beim Fallen / Passen / Reißen · 3 Das Werfen / Werfen / Stoßen · 4 Zum Abschließen · 5 Schnelles Reagieren / Schnelles Umschalten / Sauberes Arbeiten · Falle (bleibt klein): verbeugen / besprechen / tragen … ein", do: ["Folie 16. Schnipsel nach Sportart austeilen."] }],
  ["kontrolle", { say: "Wer nennt Fehler 1 mit Signalwort? Alle prüfen in ihrer Spalte mit und verbessern mit Grün.", do: ["Folie 17: drei Fassungen nebeneinander, gleiche Nummern."] }],
]));
doc.push(avivaPhase("V", "* Ü3 Eigenen Text prüfen", "*"));
doc.push(...steps([["luecken", { say: "Wer fertig ist: Sucht in eurem Sachtext Verben mit Signalwort. Unterstreicht das Signalwort und prüft die Großschreibung. Verbessert mit Grün.", do: ["Folie 18. Optional."] }]]));
doc.push(avivaPhase("A", "Auswerten: Zielcheck", 8));
doc.push(...steps([
  ["luecken", { say: "Zielcheck. Jetzt arbeitet ihr allein im Heft. Fünf Minuten.", sol: D.ZC.map(([, a], i) => `${i + 1} ${a}`).join(" · "), do: ["Folie 19."] }],
  ["kontrolle", { say: "Vergleicht und verbessert mit Grün. Haben wir die Ziele erreicht?", do: ["Folie 20. Notieren, wer bei 2 oder 3 noch Fehler hat – in der nächsten Stunde gezielt aufgreifen."] }],
]));

// ---------- Reflexion ----------
doc.pop(); // letzten Abstandsabsatz entfernen (sonst Leerseite vor der Reflexion)
const bul = (head, txt) => p([S("• ", { bold: true, color: C.hv }), ...(head ? [S(head + " ", { bold: true })] : []), S(txt)], { after: 40, indent: { left: 240, hanging: 240 } });
const refHead = (txt, col) => p(t(txt, { font: "Cambria", size: 22, bold: true, color: col }), { before: 140, after: 50, keepNext: true });
doc.push(new Paragraph({ pageBreakBefore: true, children: [t("FÜR DIE LEHRKRAFT · REFLEXION VOR UND NACH DER STUNDE", { size: 18, color: MUTED, bold: true })], spacing: { after: 20 } }), h3("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"));
doc.push(refHead("1  AVIVA – Struktur und Transparenz", C.hv));
doc.push(bul("Ankommen:", "Überblicksfolie der Doppelstunde mit zwei Teilen, Zeiten und je einem Ich-Ziel."));
doc.push(bul("Vorwissen aktivieren:", "Leseband und echte Wiederholung: Was letzte Stunde nicht fertig wurde (Hauptteil), wird zuerst abgeschlossen."));
doc.push(bul("Informieren:", "Knapp: drei Merkmale des Schlusses als Vorgabe; Sprachtraining erst entdecken, dann Merksatz (Schnipsel, nicht abschreiben)."));
doc.push(bul("Verarbeiten:", "Schreiben – Überarbeiten – üben – auf den eigenen Text zurück (* Ü3): Sprachnutzung wird ausdrücklich reflektiert."));
doc.push(bul("Auswerten:", "Zielcheck mit drei kurzen Aufgaben zu beiden Zielen, Lösungsfolie, Verbessern mit Grün."));
doc.push(refHead("2  Direkte Instruktion (DI)", NAVY));
doc.push(bul("Ziel und Relevanz:", "Zwei überprüfbare Ziele; Relevanz: fertiger eigener Text, Rechtschreibung in der KA, Bezug zum Englischen (running)."));
doc.push(bul("Ich – Wir – Ihr:", "Beispiel Tischtennis (Ich), Signalwort gemeinsam entdecken (Wir), Ü1/Ü2 und Schreiben allein (Ihr)."));
doc.push(bul("Rückmeldung:", "Partnerkorrektur mit Korrekturzeichen, Lösungsfolien für Ü1, Ü2 (drei Fassungen nebeneinander) und Zielcheck."));
doc.push(bul("Klarheit:", "Feste Ansagen, gleiches Übungsformat, vier Fehlerarten bleiben an der Tafel; keine Zeitangaben auf den Schnipseln."));
doc.push(refHead("3  Differenzierung", "2A8C8C"));
doc.push(bul("", "Leitfragen auf Folie 5 und Hilfe-Schnipsel bei Bedarf; Satzanfänge für den Schluss; Fehlertext in drei gleich aufgebauten Fassungen (Sportbezug individuell); * Ü3 für Schnelle."));
doc.push(bul("", "Partnerkorrektur nur markieren (R/Z), damit der Verfasser selbst sucht."));
doc.push(bul("", "S-PL: Handreichung mit Zielen, Ablauf, Merkmalen des Schlusses, Fehlerarten und Nominalisierung auf Polnisch (Analogie biegać → bieganie; Hinweis: im Deutschen alle Substantive groß); Fehlertext Handball; keine Lösungen."));
doc.push(refHead("4  Beobachtungsschwerpunkte", MUTED));
doc.push(bul("", "Werden die Absätze fertig, und wie viel Zeit bleibt für den Schluss?"));
doc.push(bul("", "Finden die Partner die Fehler? Werden die markierten Fehler selbst verbessert?"));
doc.push(bul("", "Erkennen die Schüler die Falle (Verb ohne Signalwort bleibt klein)?"));

const pageProps = { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 800, left: 850, right: 850, header: 400, footer: 400 } } };
const styles = { default: { document: { run: { font: "Calibri", size: 22 } } } };
Packer.toBuffer(new Document({ styles, sections: [{ properties: pageProps, headers: { default: header("Sachtexte · Schluss und Sprachtraining") }, footers: { default: footer("Tafelskript") }, children: doc }] })).then((buf) => fs.writeFileSync(__dirname + "/../Tafelskript_Doppelstunde_Schluss_Sprachtraining.docx", buf));
