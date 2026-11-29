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



// Tafelskript Hauptteil (Einzelstunde, 45 Min.): Leseband · drei Merkmale (knapp) · Hauptteil zur eigenen Sportart schreiben – AVIVA, mit Präsentation. Ohne Farbflächen.
const D = require("./hauptteil_daten.js");
const avivaPhase = (k, title, min) => p([t(`${k}  `, { font: "Cambria", size: 28, bold: true, color: C.hv }), t(title, { font: "Cambria", size: 28, bold: true, color: NAVY }), t(`   ${min} Min.`, { size: 20, bold: true, color: "C77C12" })], { before: 200, after: 100, keepNext: true });
const doc = [];
doc.push(kicker("Tafelskript für die Lehrkraft · Einzelstunde (45 Min.) · AVIVA · mit Präsentation (8 Folien)"), h1("Jetzt wird’s konkret – der Hauptteil"));
doc.push(box([p([S("Bezug: ", { bold: true }), S("Letzte Stunde: Einleitung zur eigenen Sportart geschrieben (Thema nennen, Interesse wecken, Überblick geben). Rückmeldung: Die drei Merkmale wurden direkt als Vorgabe genutzt und abgewandelt – das funktioniert, deshalb heute genauso drei Merkmale für den Hauptteil. Aber: Manche wussten nicht, was sie schreiben sollen. Deshalb heute: Stichwörter vor dem Schreiben und ein Hilfe-Schnipsel mit Leitfragen (allgemein, für alle Sportarten), den die Lehrkraft nur bei Bedarf ausgibt. Wunsch der Lehrkraft: wenig Input, schnell ins Schreiben. Brücke zur Einleitung: Was im Überblick angekündigt ist, wird jetzt geschrieben.")], { after: 0 })]));
doc.push(p([S("Ziel: ", { bold: true }), S(D.ZIEL, { italics: true })], { before: 120, after: 40 }));
doc.push(p([S("Antwort auf „Was habt ihr heute gelernt?“: ", { bold: true }), S("„Im Hauptteil schreibt man zu jedem Unterthema einen Absatz mit Teilüberschrift, erklärt die Fachbegriffe und gibt ein Beispiel oder eine Zahl. Ich habe so einen Absatz über meine Sportart geschrieben.“")], { after: 80 }));
doc.push(board("Seitentafel links · vor der Stunde anschreiben, bleibt stehen", [
  p([t("Ziel: ", { bold: true, size: 20, color: NAVY }), t(D.ZIEL, { size: 20, italics: true })], { after: 40 }),
  ...["Leseband", "Drei Merkmale des Hauptteils", "Schreiben: ein Absatz zu meiner Sportart", "* zweiter Absatz", "Zielcheck"].map((a, i) => p(t(`${i + 1}  ${a}`, { size: 20 }), { after: 10 })),
]));
doc.push(p(t(""), { after: 40 }));
doc.push(h3("Ablauf"));
doc.push(grid([800, 900, 1200, 3300, 4006], ["Zeit", "AVIVA", "Folie", "Phase", "Alle Schüler …"], [
  ["2′", "A", "1–2", "Ziel und Ablauf", "hören zu"],
  ["10′", "V", "3", "Leseband", "lesen mit der angesagten Methode"],
  ["4′", "I", "4–5", "Drei Merkmale + Beispiel Tischtennis", "lesen mit, ordnen die Farben den Merkmalen zu"],
  ["24′", "V", "6–7", "Hauptteil schreiben (Baustein, Stichwörter, Absatz)", "schreiben allein ins Heft (Stichwörter, Absatz); * zweiter Absatz"],
  ["5′", "A", "8", "Zielcheck: prüfen und vorlesen", "prüfen den eigenen Absatz mit drei Fragen, prüfen beim Vorlesen mit"],
], { bold: [true, true, false, true, false], colors: [C.hv, C.hv, MUTED, NAVY, null], h: 320 }));
doc.push(p([S("Zeit: ", { bold: true, color: C.hv }), S("45 Min. Der zweite Absatz ist * – wer nicht fertig wird, schreibt ihn in der nächsten Stunde. Wenn es eng wird: nur ein Schüler liest vor.")], { before: 80, after: 60 }));
doc.push(h3("So sieht das Heft am Ende aus"));
doc.push(table([2300, 7906], [
  ["Schnipsel", "Merksatz Hauptteil (drei Merkmale mit Satzanfängen), eingeklebt unter der Einleitung"],
  ["Stichwörter", "zum gewählten Unterthema (ggf. mit Hilfe-Schnipsel)"],
  ["Hauptteil", "Absatz mit Teilüberschrift (4–6 Sätze), * zweiter Absatz, am Rand ✓/✗ zu den drei Fragen"],
].map(([a, b]) => row([tc(a, 2300, { bold: true }), tc(b, 7906)]))));
doc.push(p([S("Material: ", { bold: true }), S("Präsentation „Stunde_Hauptteil_Sachtext.pptx“ · Schnipsel „Schnipsel_Merksatz_Hauptteil“ (4 pro A4, für alle) · Hilfe-Schnipsel „Schnipsel_Hilfe_Leitfragen_Hauptteil“ (2 pro A4, nur bei Bedarf, ca. 6–8 Stück bereithalten) · Einleitungen der letzten Stunde · Leseband-Texte · Handreichung Polnisch für S-PL („Handreichung_Polnisch_Hauptteil“: Merksatz- und Hilfe-Schnipsel zweisprachig auf einem A4-Blatt – ersetzt bei ihr beide Schnipsel).")], { before: 80, after: 60 }));

doc.push(avivaPhase("A", "Ankommen: Ziel und Ablauf", 2));
doc.push(...steps([["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. Nach dem Leseband zeige ich euch kurz drei Merkmale. Dann schreibt ihr den Hauptteil zu eurer Sportart – die meiste Zeit gehört heute euch.", do: ["Folie 1–2. Merksatz- und Hilfe-Schnipsel bereitlegen."] }]]));

doc.push(avivaPhase("V", "Vorwissen aktivieren: Leseband", 10));
doc.push(...steps([["partner", { say: "Nehmt euren Leseband-Text. Heute lest ihr mit der Methode … (ansagen). Nach jedem Abschnitt fasst ihr in einem Satz zusammen, worum es ging. Stopp-Signal: Stifte und Texte liegen, Blick nach vorn.", do: ["Folie 3. Methode nach Methodenkarte, an der Tafel benennen."] }]]));

doc.push(avivaPhase("I", "Informieren: drei Merkmale des Hauptteils", 4));
doc.push(...steps([
  ["zuhoeren", { say: "Stifte liegen. Ihr hört nur zu. In der Einleitung habt ihr im Überblick angekündigt, was kommt. Das schreibt ihr jetzt im Hauptteil. Dafür gibt es wieder drei Merkmale: Erstens ein Absatz mit Teilüberschrift – ein Unterthema pro Absatz. Zweitens Fakten und Fachbegriffe – und die erklärt ihr. Drittens ein Beispiel oder eine Zahl. Die Satzanfänge stehen auf dem Schnipsel. Klebt ihn unter eure Einleitung.", do: ["Folie 4. Merksatz-Schnipsel austeilen, einkleben lassen (nicht abschreiben)."] }],
  ["gemeinsam", { say: "Hier ein Beispiel aus meinem Sport, Tischtennis. Welche Farbe gehört zu welchem Merkmal?", sol: "blau: Teilüberschrift „Das Training“ + Unterthema (Dauer, Ablauf) · rot: Fachbegriff „Balleimertraining“ wird erklärt · grün: Beispiel und Zahlen (100 Vorhandschläge, acht- bis zehnmal pro Woche)", do: ["Folie 5. Nur zwei, drei Antworten, dann sofort weiter."] }],
]));

doc.push(avivaPhase("V", "Verarbeiten: Hauptteil zur eigenen Sportart schreiben", 24));
doc.push(...steps([
  ["luecken", { say: "Jetzt arbeitet ihr allein. Die Aufgabe steht vorne. Erstens: Lest euren Überblick-Satz aus der Einleitung und wählt ein Unterthema daraus. Zweitens: Notiert im Heft Stichwörter – was wisst ihr darüber? Drittens: Schreibt den Absatz ins Heft – Teilüberschrift und vier bis sechs Sätze mit den drei Merkmalen. Wer fertig ist: zweiter Absatz zu einem anderen Unterthema. Wer nicht weiß, worüber er schreiben soll, meldet sich – dafür habe ich Leitfragen. Fertig? Stift hinlegen und noch einmal durchlesen.", do: ["Folie 6 (Auftrag mit Beispiel klein unten) und Folie 7 (Leitfragen zu den vier Bausteinen) bleiben im Wechsel stehen – nach dem Start auf Folie 7 schalten.", "Herumgehen, zuerst zu denen, die letztes Mal Hilfe brauchten. Wer nicht anfängt oder sich meldet, bekommt den Hilfe-Schnipsel „Worüber kann ich schreiben?“: „Wähle einen Baustein und beantworte die Leitfragen in Stichwörtern.“ Wer im Überblick nichts angekündigt hat, wählt frei.", "Nach ca. 5 Minuten prüfen: Haben alle Stichwörter? Erst dann ausformulieren lassen.", "Häufige Fehler: mehrere Unterthemen in einem Absatz · Fachbegriff ohne Erklärung („Ich mache Randori.“) · Erzählung im Präteritum („Letztes Mal habe ich …“) statt sachlich im Präsens."] }],
]));

doc.push(avivaPhase("A", "Auswerten: Zielcheck", 5));
doc.push(...steps([["kontrolle", { say: "Zielcheck. Prüft zuerst euren eigenen Absatz mit den drei Fragen auf der Folie: Haken oder Kreuz an den Rand. Dann liest jemand vor, alle prüfen mit den drei Fragen.", sol: "Pro Frage ✓/✗ mit Begründung („Der Fachbegriff Ippon wird erklärt: …“).", do: ["Folie 8. Ein bis zwei Schüler lesen vor (verschiedene Sportarten). Notieren, wem noch ein Merkmal fehlt – in der nächsten Stunde gezielt aufgreifen.", "Ausblick: Schluss des Sachtexts."] }]]));

// ---------- Reflexion ----------
const bul = (head, txt) => p([S("• ", { bold: true, color: C.hv }), ...(head ? [S(head + " ", { bold: true })] : []), S(txt)], { after: 40, indent: { left: 240, hanging: 240 } });
const refHead = (txt, col) => p(t(txt, { font: "Cambria", size: 22, bold: true, color: col }), { before: 140, after: 50, keepNext: true });
doc.push(new Paragraph({ pageBreakBefore: true, children: [t("FÜR DIE LEHRKRAFT · REFLEXION VOR UND NACH DER STUNDE", { size: 18, color: MUTED, bold: true })], spacing: { after: 20 } }), h3("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung"));
doc.push(refHead("1  AVIVA – Struktur und Transparenz", C.hv));
doc.push(bul("Ankommen:", "Ziel als „Ich kann …“ und Ablauf an der Seitentafel, zweiter Absatz mit * markiert."));
doc.push(bul("Vorwissen aktivieren:", "Leseband; die Wiederholung der Einleitung steckt im ersten Arbeitsschritt (Überblick-Satz lesen → Baustein wählen)."));
doc.push(bul("Informieren:", "Rückmeldung 29.11. umgesetzt: knapp und konkret, drei Merkmale als direkt nutzbare Vorgabe wie bei der Einleitung, ein Beispiel – ca. 4 Minuten."));
doc.push(bul("Verarbeiten:", "Mehr als die Hälfte der Stunde Schreibzeit; erst Stichwörter, dann ausformulieren."));
doc.push(bul("Auswerten:", "Zielcheck mit genau den drei Merkmalen (Selbstprüfung ✓/✗ + Vorlesen)."));
doc.push(refHead("2  Direkte Instruktion (DI)", NAVY));
doc.push(bul("Ziel und Relevanz:", "Ein überprüfbares Ziel; Relevanz: Der Hauptteil enthält die Information, die in der KA 3 entnommen und zusammengefasst wird."));
doc.push(bul("Ich – Wir – Ihr:", "Merkmale und Beispiel (Ich), Farben zuordnen (Wir), eigener Absatz (Ihr)."));
doc.push(bul("Rückmeldung:", "Lehrkraft geht herum (zuerst zu denen, die Hilfe brauchten), Selbstprüfung mit drei Fragen, Vorlesen."));
doc.push(bul("Klarheit:", "Feste Ansagen, Auftrag bleibt auf Folie 6 stehen, keine Zeitangaben auf den Schnipseln."));
doc.push(refHead("3  Differenzierung", "2A8C8C"));
doc.push(bul("", "Rückmeldung 29.11. umgesetzt („Was soll ich schreiben?“): Hilfe-Schnipsel mit vier Bausteinen (Training, Wettkampf, Regeln und Ablauf, Ausrüstung) und je vier Leitfragen – allgemein für alle Sportarten, nur bei Bedarf ausgegeben. Für alle: Satzanfänge je Merkmal, Stichwörter vor dem Schreiben. * zweiter Absatz für Schnelle."));
doc.push(bul("", "S-PL: Merksatz- und Hilfe-Schnipsel zweisprachig auf einem Blatt (bekommt die Leitfragen von Anfang an): Ziel, Ablauf, Merksatz und Leitfragen auch auf Polnisch; Satzanfänge deutsch. Sie schreibt auf Deutsch; keine Lösungen."));
doc.push(refHead("4  Beobachtungsschwerpunkte", MUTED));
doc.push(bul("", "Kommen alle ins Schreiben? Wie viele brauchen den Hilfe-Schnipsel, und reicht er? Wer braucht trotzdem Hilfe?"));
doc.push(bul("", "Bleibt jeder Absatz bei einem Unterthema? Werden Fachbegriffe wirklich erklärt?"));
doc.push(bul("", "Sachlich und im Präsens – oder rutschen Erlebnisse (Präteritum/Perfekt) hinein?"));

const pageProps = { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 800, left: 850, right: 850, header: 400, footer: 400 } } };
const styles = { default: { document: { run: { font: "Calibri", size: 22 } } } };
Packer.toBuffer(new Document({ styles, sections: [{ properties: pageProps, headers: { default: header("Sachtexte · Hauptteil") }, footers: { default: footer("Tafelskript") }, children: doc }] })).then((buf) => fs.writeFileSync(__dirname + "/../Tafelskript_Hauptteil_Sachtext.docx", buf));
