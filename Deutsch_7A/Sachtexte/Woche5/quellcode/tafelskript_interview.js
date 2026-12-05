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



// Tafelskript Einzelstunde (45 Min.): Leseband · Sachtext „Weltsprachen“ (LB S. 186) als Interview – AVIVA, mit Präsentation. Ohne Farbflächen.
const D = require("./interview_daten.js");
const avivaPhase = (k, title, min) => p([t(`${k}  `, { font: "Cambria", size: 28, bold: true, color: C.hv }), t(title, { font: "Cambria", size: 28, bold: true, color: NAVY }), t(`   ${min} Min.`, { size: 20, bold: true, color: "C77C12" })], { before: 200, after: 100, keepNext: true });
const doc = [];
doc.push(kicker("Tafelskript für die Lehrkraft · Einzelstunde (45 Min.) · AVIVA · mit Präsentation (9 Folien)"), h1("Frag die Expertin! – Weltsprachen als Interview"));
doc.push(box([p([S("Bezug: ", { bold: true }), S("Der Text „Weltsprachen“ (LB S. 186, Z. 1–43) ist bekannt. Heute wird er in ein Interview umgeschrieben – das prüft, ob die Informationen verstanden sind (KA 3: Informationen entnehmen). Rückmeldung der Lehrkraft (5.12.) umgesetzt: Die Schüler arbeiten die drei Theorien selbst aus dem Text heraus (keine Inhalts-Stichpunkte); die Reporterfragen steuern, was vorkommen muss; Wendungen stehen nur als Angebot (2–3 pro Abschnitt) in einer Randspalte, verbindlich ist eine kurze Checkliste (Rückmeldung: Satzanfänge in jeder Zeile waren sprachlich zu eng); der Reporter fragt „Was ist eigentlich eine Theorie?“ – die Fremdwörter Theorie, Amtssprache, Verkehrssprache stehen schülerfreundlich erklärt auf dem AB; ausdrücklicher Hinweis „Nicht abschreiben, eigene Worte“ mit Beispielpaar. LB-Aufgabe 2 (gedankliche Brücken: dazu, auch, außerdem, deshalb) ist Teil der Checkliste (mind. 2); das Komma vor dass kommt mehrfach vor. Absprachen: erst allein, dann zu zweit; Muster am selben Text; keine Höflichkeitsform „Sie“; Namen der Experten wählen die Schüler selbst.")], { after: 0 })]));
doc.push(p([S("Ziel: ", { bold: true }), S(D.ZIEL, { italics: true })], { before: 120, after: 40 }));
doc.push(p([S("Antwort auf „Was habt ihr heute gelernt?“: ", { bold: true }), S("„Ich habe die Informationen aus dem Sachtext in eigenen Worten als Interview erklärt: drei Theorien, und was eine Theorie, eine Amtssprache und eine Verkehrssprache ist. Mit dazu, außerdem und deshalb verbindet man Fragen und Antworten.“")], { after: 80 }));
doc.push(board("Seitentafel links · vor der Stunde anschreiben, bleibt stehen", [
  p([t("Ziel: ", { bold: true, size: 20, color: NAVY }), t(D.ZIEL, { size: 20, italics: true })], { after: 40 }),
  ...["Leseband", "Vom Sachtext zum Interview: das Muster", "Allein: Interview weiterschreiben (* Theorie 3)", "Zu zweit: abgeschriebene Sätze umformulieren, in Rollen lesen", "Zielcheck"].map((a, i) => p(t(`${i + 1}  ${a}`, { size: 20 }), { after: 10 })),
]));
doc.push(p(t(""), { after: 40 }));
doc.push(h3("Ablauf"));
doc.push(grid([800, 900, 1200, 3300, 4006], ["Zeit", "AVIVA", "Folie", "Phase", "Alle Schüler …"], [
  ["2′", "A", "1–2", "Ziel und Ablauf", "hören zu"],
  ["10′", "V", "3", "Leseband", "lesen mit der angesagten Methode"],
  ["4′", "I", "4–5", "Vom Sachtext zum Interview: Muster", "lesen das Muster mit, zwei lesen in Rollen vor"],
  ["20′", "V", "6–7", "Allein: Interview weiterschreiben", "beantworten die Reporterfragen auf dem AB, holen Inhalte aus dem Text, prüfen mit Checkliste"],
  ["6′", "V", "8", "Zu zweit: umformulieren, verbessern, spielen", "suchen abgeschriebene Sätze, verbessern mit Grün, lesen in Rollen"],
  ["3′", "A", "9", "Zielcheck", "prüfen ein vorgelesenes Interview mit drei Fragen"],
], { bold: [true, true, false, true, false], colors: [C.hv, C.hv, MUTED, NAVY, null], h: 320 }));
doc.push(p([S("Zeit: ", { bold: true, color: C.hv }), S("45 Min. Theorie 3 und Abschluss sind * – wer nicht fertig wird, schreibt sie in der nächsten Stunde. Wenn es eng wird: Rollenlesen erst im Zielcheck.")], { before: 80, after: 60 }));
doc.push(h3("So sieht das Heft am Ende aus (AB beidseitig, eingeklebt oder eingeheftet)"));
doc.push(table([2300, 7906], [
  ["Überschrift", "Weltsprachen – ein Interview (LB S. 186) · Datum – das AB wird darunter eingeklebt bzw. eingeheftet"],
  ["Interview", "auf dem AB bei „Mein Interview“: Expertenname · „Was ist eine Theorie?“ · Theorien 1 und 2 (* 3) · * Abschluss (kurze Zusammenfassung) · Checkliste abgehakt"],
  ["Verbesserung", "mit Grün nach der Partnerphase"],
].map(([a, b]) => row([tc(a, 2300, { bold: true }), tc(b, 7906)]))));
doc.push(p([S("Material: ", { bold: true }), S("Präsentation „Stunde_Interview_Weltsprachen.pptx“ · AB „AB_Interview_Weltsprachen“ (A4 beidseitig: S. 1 Auftrag, Muster, Hinweis „Nicht abschreiben“ mit Beispielpaar, Fremdwörter; S. 2 das ganze Interview: Reporterfragen, freie Schreibzeilen, Randspalte mit Wendungen, Checkliste – geschrieben wird direkt auf dem AB) · Lehrbuch S. 186 · Leseband-Texte · Handreichung Polnisch für S-PL („Handreichung_Polnisch_Interview_Weltsprachen“).")], { before: 80, after: 60 }));

doc.push(avivaPhase("A", "Ankommen: Ziel und Ablauf", 2));
doc.push(...steps([["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. Den Text ‚Weltsprachen‘ kennt ihr. Heute macht ihr daraus ein Interview: Ein Reporter fragt, ein Experte antwortet. Erst schreibt jeder allein, dann arbeitet ihr zu zweit.", do: ["Folie 1–2."] }]]));
doc.push(avivaPhase("V", "Vorwissen aktivieren: Leseband", 10));
doc.push(...steps([["partner", { say: "Nehmt euren Leseband-Text. Heute lest ihr mit der Methode … (ansagen). Nach jedem Abschnitt fasst ihr in einem Satz zusammen, worum es ging.", do: ["Folie 3. Methode nach Methodenkarte, an der Tafel benennen."] }]]));
doc.push(avivaPhase("I", "Informieren: vom Sachtext zum Interview", 4));
doc.push(...steps([
  ["gemeinsam", { say: "Ich teile das Arbeitsblatt aus. Lest das Muster mit. Wer liest den Reporter, wer den Experten?", do: ["AB austeilen. Folie 5 (Ausschnitt vom AB): zwei Schüler lesen das Muster in Rollen vor."] }],
  ["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. Vier Dinge sind wichtig: Erstens steht vor jedem Beitrag der Name mit Doppelpunkt, ohne Anführungszeichen – den Namen erfindet ihr, Experten haben meist einen Titel. Zweitens: Die Fragen des Reporters zeigen, was in eure Antwort gehört. Rechts stehen Wendungen, die ihr verwenden könnt. Drittens erklärt der Experte die Fremdwörter: Theorie, Amtssprache, Verkehrssprache. Viertens – das Wichtigste: Nicht abschreiben! Der Experte erklärt in eigenen Worten. Seht euch das Beispiel im roten Kasten an.", sol: "Im Muster: „Dazu“ (gedankliche Brücke, blau) · „schätzt, dass“ (Komma vor dass, rot) · Beispielpaar: abgeschrieben ✗ / eigene Worte ✓", do: ["Folie 4."] }],
]));
doc.push(avivaPhase("V", "Verarbeiten: allein weiterschreiben", 20));
doc.push(...steps([["luecken", { say: "Jetzt arbeitet ihr allein. Die Aufgabe steht vorne. Gebt eurem Experten bei ‚Mein Interview‘ einen Namen. Dann schreibt ihr direkt auf dem AB weiter: erst ‚Was ist eigentlich eine Theorie?‘, dann die Theorien. Beantwortet die Fragen des Reporters. Die Inhalte findet ihr im Text, Zeile 12 bis 43 – erklärt sie in eigenen Worten. Theorie 3 und der Abschluss sind Stern – im Abschluss fasst der Experte das Wichtigste kurz zusammen. Am Ende prüft ihr mit der Checkliste. Fertig? Stift hinlegen und noch einmal durchlesen.", sol: "z. B. Reporter: Was ist eigentlich eine Theorie? – Experte: Eine Theorie ist eine begründete Erklärung von Wissenschaftlern. Man kann auch sagen: ein Denkansatz. · Reporter: Was besagt die erste Theorie? – Experte: Die erste Theorie besagt, dass eine Weltsprache sehr viele Sprecherinnen und Sprecher hat. Dazu zählt man die Menschen mit dieser Muttersprache und auch die, die sie als Fremdsprache gelernt haben. · Reporter: Und außerdem? Was sagt die zweite Theorie? – Experte: Nach der zweiten Theorie ist die Verbreitung entscheidend. Das heißt, man schaut, in wie vielen Ländern und auf wie vielen Kontinenten die Sprache gesprochen wird. Weiterhin zählt, in wie vielen Ländern sie Amtssprache ist. Mit Amtssprache meint man … · * Reporter: Heißt das, dass viele Sprecher genügen? – Experte: Nein. Die dritte Theorie untersucht, wie wichtig eine Sprache international ist. Mit Verkehrssprache meint man … Deshalb gilt eine Sprache mit vielen Sprechern, die selten international verwendet wird, nicht als Weltsprache. · * Reporter: Zum Schluss: Was ist das Wichtigste, das unsere Zuschauer über Weltsprachen wissen sollten? – Experte: Kurz gesagt: Ob eine Sprache eine Weltsprache ist, hängt nicht nur davon ab, wie viele Menschen sie sprechen. Wichtig ist auch, wo sie gesprochen wird und ob sie international benutzt wird. – Reporter: Vielen Dank für das Gespräch!", do: ["Folie 6, dann Folie 7 (Reporterfragen und Checkliste) stehen lassen. Herumgehen. Häufige Fehler: Sätze aus dem Text abgeschrieben (auf das Beispielpaar zeigen) · Antwort trifft die Frage nicht (z. B. Fremdsprachler vergessen) · erfundene Fakten · fehlendes Komma vor dass."] }]]));
doc.push(avivaPhase("V", "Verarbeiten: zu zweit umformulieren und spielen", 6));
doc.push(...steps([["partner", { say: "Jetzt arbeitet ihr zu zweit. Lest euch eure Interviews vor. Sucht abgeschriebene Sätze und formuliert sie gemeinsam um. Prüft mit der Checkliste. Verbessert mit Grün. Dann lest ihr ein Interview mit verteilten Rollen.", do: ["Folie 8. Zwei Paare für den Zielcheck auswählen."] }]]));
doc.push(avivaPhase("A", "Auswerten: Zielcheck", 3));
doc.push(...steps([["kontrolle", { say: "Zielcheck. Ein Paar liest vor. Alle prüfen mit den drei Fragen: Fragen beantwortet? In eigenen Worten? Checkliste erfüllt? Haken oder Kreuz – und begründet.", do: ["Folie 9. Notieren, wem etwas fehlt."] }]]));

doc.pop();
const bul = (head, txt) => p([S("• ", { bold: true, color: C.hv }), ...(head ? [S(head + " ", { bold: true })] : []), S(txt)], { after: 40, indent: { left: 240, hanging: 240 } });
const refHead = (txt, col) => p(t(txt, { font: "Cambria", size: 22, bold: true, color: col }), { before: 140, after: 50, keepNext: true });
doc.push(new Paragraph({ pageBreakBefore: true, children: [t("FÜR DIE LEHRKRAFT · REFLEXION VOR UND NACH DER STUNDE", { size: 18, color: MUTED, bold: true })], spacing: { after: 20 } }), h3("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"));
doc.push(refHead("1  AVIVA – Struktur und Transparenz", C.hv));
doc.push(bul("Ankommen:", "Ziel als „Ich kann …“ und Ablauf an der Seitentafel."));
doc.push(bul("Vorwissen aktivieren:", "Leseband; der bekannte Text wird nicht neu gelesen, sondern für das Interview genutzt."));
doc.push(bul("Informieren:", "Knapp: Muster am selben Text, vier Merkmale – Schwerpunkt „eigene Worte“ mit Beispielpaar (wie bei Beleg/Verbesserung)."));
doc.push(bul("Verarbeiten:", "Erst allein, dann zu zweit (Absprache). Die Schüler arbeiten die Theorien selbst heraus; der Inhalt wird über die Reporterfragen gesteuert, die Sprache bleibt frei (Wendungen als Angebot, Checkliste) – Rückmeldungen 5.12."));
doc.push(bul("Auswerten:", "Zielcheck mit drei Fragen genau zum Ziel."));
doc.push(refHead("2  Direkte Instruktion (DI)", NAVY));
doc.push(bul("Ziel und Relevanz:", "Informationen entnehmen und umformen – Kern der KA 3."));
doc.push(bul("Ich – Wir – Ihr:", "Muster (Ich), gemeinsam in Rollen lesen (Wir), allein schreiben (Ihr), dann Partnerprüfung."));
doc.push(bul("Rückmeldung:", "Partnervergleich mit Prüffragen, Rollenlesen, Zielcheck."));
doc.push(bul("Klarheit:", "Feste Ansagen, gleiches Übungsformat, keine Zeitangaben auf dem AB."));
doc.push(refHead("3  Differenzierung", "2A8C8C"));
doc.push(bul("", "Reporterfragen geben vor, was vorkommen muss, ohne den Inhalt zu verraten; 2–3 Wendungen pro Abschnitt als Angebot; Fremdwörter schülerfreundlich erklärt; Theorie 3 und Abschluss als *; Rechtschreibhinweise aus den letzten Stunden (Komma vor dass, Substantive groß)."));
doc.push(bul("", "S-PL: Handreichung mit Ziel, Ablauf, Aufgabe und Erklärungen auf Polnisch, Wortliste zum Text; keine Lösungen."));
doc.push(refHead("4  Beobachtungsschwerpunkte", MUTED));
doc.push(bul("", "Formulieren die Schüler in eigenen Worten, oder schreiben sie Sätze aus dem Text ab? Hilft das Beispielpaar?"));
doc.push(bul("", "Treffen die Antworten die Reporterfragen? Werden die Wendungen genutzt oder eigene gefunden? Gelingt die Erklärung der Fremdwörter?"));
doc.push(bul("", "Werden die gedanklichen Brücken als Überleitungen genutzt?"));
doc.push(bul("", "Sitzt das Komma vor dass inzwischen besser? Wie ist die Arbeitshaltung?"));

const pageProps = { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 800, left: 850, right: 850, header: 400, footer: 400 } } };
const styles = { default: { document: { run: { font: "Calibri", size: 22 } } } };
Packer.toBuffer(new Document({ styles, sections: [{ properties: pageProps, headers: { default: header("Sachtexte · Weltsprachen als Interview") }, footers: { default: footer("Tafelskript") }, children: doc }] })).then((buf) => fs.writeFileSync(__dirname + "/../Tafelskript_Interview_Weltsprachen.docx", buf));
