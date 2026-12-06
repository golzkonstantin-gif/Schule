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



// Tafelskript Einzelstunde (45 Min.): Leseband · Sachtext „Weltsprachen“ (LB S. 186) als Interview – AVIVA, mit Präsentation (7 Folien).
// Stand 6.12.: kein AB – Arbeitsauftrag auf Folie 5, geschrieben wird ins Heft. Ohne Farbflächen.
const D = require("./interview_daten.js");
const avivaPhase = (k, title, min) => p([t(`${k}  `, { font: "Cambria", size: 28, bold: true, color: C.hv }), t(title, { font: "Cambria", size: 28, bold: true, color: NAVY }), t(`   ${min} Min.`, { size: 20, bold: true, color: "C77C12" })], { before: 200, after: 100, keepNext: true });
const doc = [];
doc.push(kicker("Tafelskript für die Lehrkraft · Einzelstunde (45 Min.) · AVIVA · mit Präsentation (7 Folien) · kein Arbeitsblatt"), h1("Frag die Expertin! – Weltsprachen als Interview"));
doc.push(box([p([S("Bezug: ", { bold: true }), S("Der Text „Weltsprachen“ (LB S. 186, Z. 1–43) ist bekannt. Heute wird er in ein Interview umgeschrieben – das prüft, ob die Informationen verstanden sind (KA 3: Informationen entnehmen). Absprachen mit der Lehrkraft: schlank, ohne AB – der Arbeitsauftrag steht auf einer Folie, geschrieben wird ins Heft; die Schüler arbeiten die drei Theorien selbst heraus; die Reporterfragen steuern den Inhalt; ausdrücklich „eigene Worte statt abschreiben“ (Beispielpaar); Fremdwörter (Theorie, Amtssprache, Verkehrssprache) werden erklärt; LB-Aufgabe 2 (gedankliche Brücken) und das Komma vor dass sind Prüfkriterien; erst allein, dann zu zweit; Namen der Experten wählen die Schüler selbst (Experten haben meist einen Titel).")], { after: 0 })]));
doc.push(p([S("Ziel: ", { bold: true }), S(D.ZIEL, { italics: true })], { before: 120, after: 40 }));
doc.push(p([S("Antwort auf „Was habt ihr heute gelernt?“: ", { bold: true }), S("„Ich habe die Informationen aus dem Sachtext in eigenen Worten als Interview erklärt: drei Theorien, und was eine Theorie, eine Amtssprache und eine Verkehrssprache ist. Mit dazu, außerdem und deshalb verbindet man Fragen und Antworten.“")], { after: 80 }));
doc.push(board("Seitentafel links · vor der Stunde anschreiben, bleibt stehen", [
  p([t("Ziel: ", { bold: true, size: 20, color: NAVY }), t(D.ZIEL, { size: 20, italics: true })], { after: 40 }),
  ...["Leseband", "Muster: So beginnt das Interview", "Allein: Interview ins Heft schreiben (* Theorie 3, * Schluss)", "Zu zweit: vergleichen, umformulieren, in Rollen lesen", "Zielcheck"].map((a, i) => p(t(`${i + 1}  ${a}`, { size: 20 }), { after: 10 })),
]));
doc.push(p(t(""), { after: 40 }));
doc.push(h3("Ablauf"));
doc.push(grid([800, 900, 1200, 3300, 4006], ["Zeit", "AVIVA", "Folie", "Phase", "Alle Schüler …"], [
  ["2′", "A", "1–2", "Ziel und Ablauf", "hören zu"],
  ["10′", "V", "3", "Leseband", "lesen mit der angesagten Methode"],
  ["4′", "I", "4", "Muster + „Nicht abschreiben!“", "lesen mit, zwei lesen in Rollen vor"],
  ["20′", "V", "5", "Allein: Interview ins Heft", "beantworten die Reporterfragen in eigenen Worten, holen die Inhalte aus dem Text"],
  ["6′", "V", "6", "Zu zweit: umformulieren, verbessern, spielen", "suchen abgeschriebene Sätze, prüfen Schritt 4, verbessern mit Grün, lesen in Rollen"],
  ["3′", "A", "7", "Zielcheck", "prüfen ein vorgelesenes Interview mit drei Fragen"],
], { bold: [true, true, false, true, false], colors: [C.hv, C.hv, MUTED, NAVY, null], h: 320 }));
doc.push(p([S("Zeit: ", { bold: true, color: C.hv }), S("45 Min. Theorie 3 und Schlussfrage sind * – wer nicht fertig wird, schreibt sie in der nächsten Stunde. Wenn es eng wird: Rollenlesen erst im Zielcheck.")], { before: 80, after: 60 }));
doc.push(h3("So sieht das Heft am Ende aus"));
doc.push(table([2300, 7906], [
  ["Überschrift", "Weltsprachen – ein Interview (LB S. 186) · Datum"],
  ["Interview", "Experte mit Namen und Titel · Reporter: Was ist eine Theorie? · Theorie 1 · Theorie 2 · * Theorie 3 · * Zum Schluss: das Wichtigste (kurze Zusammenfassung)"],
  ["Verbesserung", "mit Grün nach der Partnerphase"],
].map(([a, b]) => row([tc(a, 2300, { bold: true }), tc(b, 7906)]))));
doc.push(p([S("Material: ", { bold: true }), S("Präsentation „Stunde_Interview_Weltsprachen.pptx“ (Arbeitsauftrag auf Folie 5, mit Fremdwort-Erklärungen) · Lehrbuch S. 186 · Heft · Leseband-Texte · Handreichung Polnisch für S-PL („Handreichung_Polnisch_Interview_Weltsprachen“). Kein Arbeitsblatt.")], { before: 80, after: 60 }));

doc.push(avivaPhase("A", "Ankommen: Ziel und Ablauf", 2));
doc.push(...steps([["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. Den Text ‚Weltsprachen‘ kennt ihr. Heute macht ihr daraus ein Interview: Ein Reporter fragt, ein Experte erklärt – in eigenen Worten. Erst schreibt jeder allein ins Heft, dann arbeitet ihr zu zweit.", do: ["Folie 1–2."] }]]));
doc.push(avivaPhase("V", "Vorwissen aktivieren: Leseband", 10));
doc.push(...steps([["partner", { say: "Nehmt euren Leseband-Text. Heute lest ihr mit der Methode … (ansagen). Nach jedem Abschnitt fasst ihr in einem Satz zusammen, worum es ging.", do: ["Folie 3. Methode nach Methodenkarte, an der Tafel benennen."] }]]));
doc.push(avivaPhase("I", "Informieren: So beginnt das Interview", 4));
doc.push(...steps([
  ["gemeinsam", { say: "Seht euch den Anfang an. Wer liest den Reporter, wer den Experten?", do: ["Folie 4. Zwei Schüler lesen das Muster in Rollen vor."] }],
  ["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. Vor jedem Beitrag steht der Name mit Doppelpunkt, ohne Anführungszeichen. Den Namen erfindet ihr – Experten haben meist einen Titel. Und das Wichtigste: Nicht abschreiben! Seht euch den roten Kasten an. Oben steht der Satz aus dem Text, unten dasselbe in eigenen Worten. So schreibt euer Experte.", sol: "Im Muster: „Dazu“ = gedankliche Brücke (LB-Aufgabe 2) · „schätzt, dass“ = Komma vor dass", do: ["Folie 4, roter Kasten."] }],
]));
doc.push(avivaPhase("V", "Verarbeiten: allein ins Heft schreiben", 20));
doc.push(...steps([["luecken", { say: "Jetzt arbeitet ihr allein. Die Aufgabe steht vorne. Schreibt die Überschrift: Weltsprachen – ein Interview. Gebt eurem Experten einen Namen. Dann stellt der Reporter die Fragen von Schritt 2, und der Experte antwortet in eigenen Worten – nur mit dem, was im Text steht, Zeile 12 bis 43. Unten auf der Folie sind die Fremdwörter erklärt. Theorie 3 und die Schlussfrage sind Stern. Am Ende prüft ihr mit Schritt 4. Fertig? Stift hinlegen und noch einmal durchlesen.", sol: "z. B. Reporter: Was ist eigentlich eine Theorie? – Experte: Eine Theorie ist eine begründete Erklärung von Wissenschaftlern, ein Denkansatz. · Reporter: Was besagt die erste Theorie? – Experte: Die erste Theorie besagt, dass eine Weltsprache sehr viele Sprecherinnen und Sprecher hat. Dazu zählen Menschen mit dieser Muttersprache und auch die, die sie als Fremdsprache gelernt haben. · Reporter: Und außerdem? Was sagt die zweite Theorie? – Experte: Nach der zweiten Theorie ist die Verbreitung entscheidend: in wie vielen Ländern und auf wie vielen Kontinenten die Sprache gesprochen wird. Außerdem zählt, wo sie Amtssprache ist, also die offizielle Sprache eines Staates. · * Reporter: Heißt das, dass viele Sprecher genügen? – Experte: Nein. Die dritte Theorie untersucht, wie wichtig eine Sprache international ist, zum Beispiel in Wirtschaft und Kultur. Mit Verkehrssprache meint man … Deshalb ist eine Sprache mit vielen Sprechern, die international selten benutzt wird, keine Weltsprache. · * Reporter: Zum Schluss: Was ist das Wichtigste? – Experte: Kurz gesagt: Ob eine Sprache eine Weltsprache ist, hängt nicht nur von der Zahl der Sprecher ab, sondern auch davon, wo und wie international sie benutzt wird. – Reporter: Vielen Dank für das Gespräch!", do: ["Folie 5 bleibt stehen. Herumgehen. Häufige Fehler: Sätze aus dem Text abgeschrieben (auf Folie 4 zurückverweisen) · Antwort trifft die Frage nicht (z. B. bei Theorie 1 die Fremdsprachler vergessen) · erfundene Fakten · Anführungszeichen · fehlendes Komma vor dass."] }]]));
doc.push(avivaPhase("V", "Verarbeiten: zu zweit umformulieren und spielen", 6));
doc.push(...steps([["partner", { say: "Jetzt arbeitet ihr zu zweit. Lest euch eure Interviews vor. Sucht abgeschriebene Sätze und formuliert sie gemeinsam um. Prüft mit Schritt 4: gedankliche Brücken und Komma vor dass. Verbessert mit Grün. Dann lest ihr ein Interview mit verteilten Rollen.", do: ["Folie 6. Zwei Paare für den Zielcheck auswählen."] }]]));
doc.push(avivaPhase("A", "Auswerten: Zielcheck", 3));
doc.push(...steps([["kontrolle", { say: "Zielcheck. Ein Paar liest vor. Alle prüfen mit den drei Fragen: Alle Fragen beantwortet? In eigenen Worten? Brücken und Komma? Haken oder Kreuz – und begründet.", do: ["Folie 7. Notieren, wem etwas fehlt – in der nächsten Stunde gezielt aufgreifen."] }]]));

doc.pop();
const bul = (head, txt) => p([S("• ", { bold: true, color: C.hv }), ...(head ? [S(head + " ", { bold: true })] : []), S(txt)], { after: 40, indent: { left: 240, hanging: 240 } });
const refHead = (txt, col) => p(t(txt, { font: "Cambria", size: 22, bold: true, color: col }), { before: 140, after: 50, keepNext: true });
doc.push(new Paragraph({ pageBreakBefore: true, children: [t("FÜR DIE LEHRKRAFT · REFLEXION VOR UND NACH DER STUNDE", { size: 18, color: MUTED, bold: true })], spacing: { after: 20 } }), h3("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"));
doc.push(refHead("1  AVIVA – Struktur und Transparenz", C.hv));
doc.push(bul("Ankommen:", "Ziel als „Ich kann …“ und Ablauf an der Seitentafel."));
doc.push(bul("Vorwissen aktivieren:", "Leseband; der bekannte Text wird nicht neu gelesen, sondern für das Interview genutzt."));
doc.push(bul("Informieren:", "Knapp: Muster am selben Text, Schwerpunkt „eigene Worte“ mit Beispielpaar (wie bei Beleg/Verbesserung)."));
doc.push(bul("Verarbeiten:", "Schlank (Rückmeldung 6.12.): ein Arbeitsauftrag auf einer Folie statt AB, Heft. Die Reporterfragen steuern den Inhalt, die Sprache bleibt frei; erst allein, dann zu zweit."));
doc.push(bul("Auswerten:", "Zielcheck mit drei Fragen genau zum Ziel."));
doc.push(refHead("2  Direkte Instruktion (DI)", NAVY));
doc.push(bul("Ziel und Relevanz:", "Informationen entnehmen und in eigenen Worten wiedergeben – Kern der KA 3; die Schlussfrage verlangt eine kurze Zusammenfassung."));
doc.push(bul("Ich – Wir – Ihr:", "Muster (Ich), gemeinsam in Rollen lesen (Wir), allein schreiben (Ihr), dann Partnerprüfung."));
doc.push(bul("Rückmeldung:", "Partnerphase (abgeschriebene Sätze umformulieren, Schritt 4 prüfen), Rollenlesen, Zielcheck."));
doc.push(bul("Klarheit:", "Feste Ansagen, Auftrag im gewohnten Format (nummerierte Schritte, Zeit, Arbeitsform, „Fertig? Stift hinlegen“); die Folie bleibt beim Schreiben stehen."));
doc.push(refHead("3  Differenzierung", "2A8C8C"));
doc.push(bul("", "Reporterfragen geben vor, was vorkommen muss; Fremdwörter auf der Folie erklärt; Theorie 3 und Schlussfrage als *."));
doc.push(bul("", "S-PL: Handreichung mit Ziel, Ablauf, Auftrag (deutsch im Wortlaut der Folie, darunter Polnisch), Hinweis „Nicht abschreiben“, Fremdwörter und Wortliste; keine Lösungen."));
doc.push(refHead("4  Beobachtungsschwerpunkte", MUTED));
doc.push(bul("", "Reicht der Auftrag auf der Folie, oder fehlt den Schülern eine Struktur im Heft?"));
doc.push(bul("", "Formulieren die Schüler in eigenen Worten, oder schreiben sie Sätze aus dem Text ab?"));
doc.push(bul("", "Treffen die Antworten die Reporterfragen? Gelingt die Erklärung der Fremdwörter? Wie ist die Arbeitshaltung?"));

const pageProps = { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 800, left: 850, right: 850, header: 400, footer: 400 } } };
const styles = { default: { document: { run: { font: "Calibri", size: 22 } } } };
Packer.toBuffer(new Document({ styles, sections: [{ properties: pageProps, headers: { default: header("Sachtexte · Weltsprachen als Interview") }, footers: { default: footer("Tafelskript") }, children: doc }] })).then((buf) => fs.writeFileSync(__dirname + "/../Tafelskript_Interview_Weltsprachen.docx", buf));
