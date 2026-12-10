// Vertretungsstunde 10.12.: „Eine Grafik auswerten“ (LB S. 188, Balkendiagramm „Die meistgesprochenen Sprachen weltweit“).
// MODE=klasse: Aufgabenblatt für die Klasse (1 Seite, auch zum Projizieren) · MODE=vertretung: Hinweise + Lösungen für die Vertretungslehrkraft
// PL=1: Handreichung Polnisch für S-PL. Ohne Farbflächen; Zeiten nur im Blatt für die Vertretungslehrkraft.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", PLC = "5B4A8A", BLUE = "3F7CC4";
const PLM = process.env.PL === "1", MODE = PLM ? "pl" : (process.env.MODE || "klasse");
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 23, bold: o.bold, italics: o.it, color: o.color || "000000" });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 50, line: o.line }, indent: o.indent, keepNext: o.keepNext });
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const W = 11906 - 1500;
const box = (children, col) => new Table({ columnWidths: [W], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ cantSplit: true, children: [new TableCell({ width: { size: W, type: WidthType.DXA }, borders: bs(b(BorderStyle.SINGLE, 10, col)), margins: { top: 90, bottom: 90, left: 160, right: 160 }, children })] })] });
const hd = (x, col = NAVY) => p(t(x, { bold: true, size: 26, color: col, font: "Cambria" }), { before: 140, after: 50, keepNext: true });
const steps = (xs, size = 23) => xs.map((x, i) => p([t(`${i + 1}. `, { bold: true, size, color: NAVY }), t(x, { size })], { after: 40, indent: { left: 340, hanging: 340 } }));
const ZIEL = "Ich kann ein Balkendiagramm auswerten und seinen Inhalt in ganzen Sätzen zusammenfassen.";
const WERTE = [["Englisch", "1270"], ["Mandarin-Chinesisch", "1120"], ["Hindi", "640"], ["Spanisch", "540"], ["Französisch", "280"], ["Hocharabisch", "275"], ["Bengalisch", "265"], ["Russisch", "260"], ["Portugiesisch", "250"], ["Indonesisch", "200"]];

let children, name;
if (MODE === "klasse") {
  children = [
    p([t("Eine Grafik auswerten", { bold: true, size: 36, color: NAVY, font: "Cambria" }), t("   Lehrbuch S. 188 · Heft", { size: 21, it: true, color: MUTED })], { after: 60 }),
    box([p([t("Ziel: ", { bold: true, color: RED }), t(ZIEL, { it: true })], { after: 0 })], RED),
    p([t("Schreibt die Überschrift ins Heft: ", { bold: true }), t("Eine Grafik auswerten – Die meistgesprochenen Sprachen weltweit")], { before: 120, after: 20 }),
    hd("0  Methode lesen"),
    ...steps(["Lies im Lehrbuch den Kasten „Methode: Grafiken auswerten“ (S. 188 unten).", "Merke dir die drei Schritte: genau betrachten – Zahlen untersuchen – in ganzen Sätzen zusammenfassen."]),
    hd("1  Das Diagramm untersuchen (Aufgabe 1)"),
    ...steps(["Sieh dir das Balkendiagramm auf S. 188 genau an: Überschrift, Achsen, Quelle.", "Beantworte die vier Fragen aus Aufgabe 1 in ganzen Sätzen im Heft.", "Nenne bei den drei höchsten Werten die Sprache und die ungefähre Zahl (z. B. „ca. … Millionen“)."]),
    hd("2  Die Grafik zusammenfassen (Aufgabe 2)"),
    ...steps(["Schreibe eine Zusammenfassung der Grafik ins Heft. Nutze die Satzanfänge aus Aufgabe 2.", "Schreibe im Präsens und in ganzen Sätzen.", "Formuliere zum Schluss ein Fazit: Was überrascht (nicht)? Begründe mit „Denn …“."]),
    box([
      p([t("Prüfe deine Zusammenfassung: ", { bold: true, color: GREEN })], { after: 20 }),
      p(t("Thema und Quelle genannt? · die drei höchsten Werte mit Zahl? · Fazit mit Begründung? · Komma vor „dass“?", { size: 22 }), { after: 0 }),
    ], GREEN),
    hd("3  Grafik und Text verbinden"),
    ...steps(["Erinnere dich an den Text „Weltsprachen“ (S. 186): Dort werden drei Theorien genannt, was eine Weltsprache ist.", "Entscheide: Zu welcher der drei Theorien passt dieses Diagramm?", "Begründe deine Entscheidung in zwei Sätzen im Heft."]),
    p([t("Fertig? ", { bold: true }), t("Lies deine Sätze noch einmal und verbessere mit Grün.", { it: true })], { before: 140, after: 0 }),
  ];
  name = "Vertretung_10-12_Grafik_auswerten_Aufgaben";
} else if (MODE === "vertretung") {
  const sz = 21;
  children = [
    p([t("Vertretungsstunde Deutsch 7A · Eine Grafik auswerten", { bold: true, size: 30, color: NAVY, font: "Cambria" })], { after: 30 }),
    p(t("Hinweise für die Vertretungslehrkraft · Einzelstunde (45 Min.) · Material: Lehrbuch S. 188, Heft, Aufgabenblatt (austeilen oder projizieren)", { size: 19, it: true, color: MUTED }), { after: 100 }),
    hd("Ablauf"),
    ...[
      ["5′", "Begrüßung, Aufgabenblatt austeilen bzw. projizieren, Ziel vorlesen. Überschrift ins Heft."],
      ["3′", "0 Methode: Methodenkasten auf S. 188 still lesen lassen."],
      ["10′", "1 Diagramm untersuchen: vier Fragen in ganzen Sätzen (allein)."],
      ["15′", "2 Zusammenfassung schreiben mit den Satzanfängen aus dem LB (allein), dann mit dem grünen Prüfkasten selbst prüfen."],
      ["5′", "3 Grafik und Text verbinden: Zu welcher Theorie aus „Weltsprachen“ (S. 186) passt das Diagramm? Begründung in zwei Sätzen (allein)."],
      ["5′", "Zwei bis drei Schüler lesen ihre Zusammenfassung vor; die Klasse vergleicht mit der Lösung unten (vorlesen oder an die Tafel schreiben), alle verbessern mit Grün."],
      ["2′", "Hefte geschlossen lassen bzw. Zusammenfassungen einsammeln (wenn möglich), damit die Fachlehrkraft sie ansehen kann."],
    ].map(([z, x]) => p([t(z + "  ", { bold: true, size: sz, color: RED }), t(x, { size: sz })], { after: 30, indent: { left: 500, hanging: 500 } })),
    p([t("Hinweis: ", { bold: true, size: sz }), t("Wer früher fertig ist, liest die eigenen Sätze noch einmal und verbessert mit Grün. S-PL (Schülerin mit Polnisch als Herkunftssprache) bekommt zusätzlich die Handreichung auf Polnisch.", { size: sz })], { before: 60, after: 0 }),
    hd("Lösung Aufgabe 1"),
    ...[
      "Worüber? Über die zehn meistgesprochenen Sprachen der Welt.",
      "Welche Zahlen? Die Anzahl der Sprecherinnen und Sprecher in Millionen – Muttersprache und Zweitsprache zusammen.",
      "Woher? Aus der Datenbank „Ethnologue“ des Instituts „SIL International“, Jahr 2020.",
      "Höchste Werte: Englisch (ca. 1270 Mio.), Mandarin-Chinesisch (ca. 1120 Mio.), Hindi (ca. 640 Mio.).",
    ].map((x) => p(t("• " + x, { size: sz }), { after: 20, indent: { left: 240, hanging: 240 } })),
    p([t("Alle Werte (abgelesen, ca. in Mio.): ", { bold: true, size: 19, color: MUTED }), t(WERTE.map(([a, v]) => `${a} ${v}`).join(" · "), { size: 19, color: MUTED })], { before: 30, after: 0 }),
    hd("Beispiel-Zusammenfassung Aufgabe 2"),
    box([p(t("Die Grafik stellt die zehn meistgesprochenen Sprachen der Welt dar. Sie gibt an, wie viele Menschen diese Sprachen als Mutter- oder Zweitsprache sprechen. Die Zahlen stammen aus der Datenbank „Ethnologue“ aus dem Jahr 2020. Der höchste Wert ist Englisch mit etwa 1270 Millionen Sprecherinnen und Sprechern. Am zweithäufigsten wird Mandarin-Chinesisch gesprochen (ca. 1120 Millionen). An dritter Stelle steht Hindi mit ca. 640 Millionen, gefolgt von Spanisch und Französisch. Insgesamt überrascht nicht, dass sich unter den zehn meistgesprochenen Sprachen lediglich fünf europäische Sprachen befinden (Englisch, Spanisch, Französisch, Russisch, Portugiesisch). Denn sehr viele Menschen leben in Asien, zum Beispiel in China und Indien.", { size: sz }), { after: 0, line: 300 })], NAVY),
    p([t("Lösung Aufgabe 3 (Bezug „Weltsprachen“, S. 186): ", { bold: true, size: sz }), t("Das Diagramm passt zur ersten Theorie – sie misst eine Weltsprache an der Zahl der Sprecherinnen und Sprecher (Mutter- und Fremd- bzw. Zweitsprache).", { size: sz })], { before: 100, after: 0 }),
  ];
  name = "Vertretung_10-12_Grafik_auswerten_Hinweise_Loesung";
} else {
  const plp = (x) => p(t(x, { size: 20, it: true, color: PLC }), { after: 40 });
  const VOK = [["die Grafik, -en · das Diagramm, -e", "grafika · wykres"], ["das Balkendiagramm, -e", "wykres słupkowy"], ["der Balken, -", "słupek"], ["die Sprecherin / der Sprecher", "osoba mówiąca (danym językiem)"], ["die Muttersprache · die Zweitsprache", "język ojczysty · drugi język"], ["die Quelle, -n", "źródło"], ["der Wert, -e · der höchste Wert", "wartość · najwyższa wartość"], ["die Million, -en (Mio.)", "milion"], ["auswerten · zusammenfassen", "analizować · streszczać"], ["das Fazit · überraschen", "wniosek · zaskakiwać"]];
  children = [
    p([t("Handreichung · Eine Grafik auswerten", { bold: true, size: 28, color: NAVY, font: "Cambria" }), t("   LB S. 188", { size: 18, it: true, color: MUTED })], { after: 60 }),
    plp("Cel: Potrafię przeanalizować wykres słupkowy i streścić jego treść pełnymi zdaniami (po niemiecku)."),
    plp("Zadanie 0: Przeczytaj w podręczniku ramkę „Methode: Grafiken auswerten“: 1. dokładnie obejrzyj wykres (tytuł, osie, źródło), 2. zbadaj liczby, 3. streść wyniki pełnymi zdaniami."),
    plp("Zadanie 1: Odpowiedz w zeszycie pełnymi zdaniami na 4 pytania: O czym informuje wykres? Jakie liczby są pokazane? Skąd pochodzą liczby? Które trzy wartości są najwyższe? (język + ok. liczba milionów)"),
    plp("Zadanie 2: Napisz streszczenie wykresu. Użyj początków zdań z podręcznika (Die Grafik stellt … dar. …). Pisz w czasie teraźniejszym (Präsens). Na końcu wniosek: Co (nie) zaskakuje? Uzasadnij: „Denn …“. Przed „dass“ przecinek."),
    plp("Zadanie 3: Przypomnij sobie tekst „Weltsprachen“ (s. 186) – są tam trzy teorie, czym jest język światowy. Do której teorii pasuje wykres? Uzasadnij w zeszycie w dwóch zdaniach (po niemiecku)."),
    p(t("Wörter / Słówka", { bold: true, size: 22, color: NAVY, font: "Cambria" }), { before: 80, after: 30 }),
    ...VOK.map(([de, pl]) => p([t(de, { bold: true, size: 21 }), t("  –  " + pl, { size: 20, it: true, color: PLC })], { after: 20 })),
  ];
  name = "Handreichung_Polnisch_10-12_Grafik_auswerten";
}
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 23 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 600, left: 750, right: 750 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../" + name + ".docx", buf));
