const pptxgen = require("pptxgenjs");
const path = require("path");
const NAVY = "1E2761", LIGHT = "EAF0FA", PALE = "F4F7FD", GREY = "5B6B8C", GREEN = "2E9E6B", RED = "D9534F", AMBER = "E8A33D", BLUE = "3F7CC4";
const H = "Cambria", B = "Calibri";
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.33 x 7.5
pres.title = "Auswertung Klausur Solon, Fragment 36";

const base = (title, kicker) => {
  const s = pres.addSlide();
  s.background = { color: "FFFFFF" };
  s.addShape(pres.ShapeType.rect, { x: 0, y: 0, w: 13.33, h: 0.18, fill: { color: NAVY }, line: { color: NAVY } });
  if (kicker) s.addText(kicker, { x: 0.6, y: 0.35, w: 9, h: 0.3, fontFace: B, fontSize: 13, color: GREY, bold: true, charSpacing: 2 });
  s.addText(title, { x: 0.6, y: 0.65, w: 12.1, h: 0.9, fontFace: H, fontSize: 32, bold: true, color: NAVY, valign: "top" });
  return s;
};
const card = (s, x, y, w, h, color, head, body, o = {}) => {
  s.addShape(pres.ShapeType.rect, { x, y, w, h, fill: { color: o.fill || PALE }, line: { color: o.line || LIGHT, width: 1 } });
  s.addShape(pres.ShapeType.rect, { x, y, w: 0.1, h, fill: { color }, line: { color } });
  s.addText(head, { x: x + 0.3, y: y + 0.12, w: w - 0.5, h: 0.5, fontFace: H, fontSize: o.hs || 20, bold: true, color: NAVY, valign: "top" });
  s.addText(body, { x: x + 0.3, y: y + 0.65, w: w - 0.5, h: h - 0.75, fontFace: B, fontSize: o.bs || 16, color: "222B45", valign: "top", paraSpaceAfter: 6 });
};

// 1 Titel
{
  const s = pres.addSlide(); s.background = { color: NAVY };
  s.addText("GESCHICHTE · KLAUSURAUSWERTUNG", { x: 0.9, y: 1.3, w: 11, h: 0.4, fontFace: B, fontSize: 16, color: "AEBBE0", bold: true, charSpacing: 3 });
  s.addText("Solon, Fragment 36", { x: 0.9, y: 1.9, w: 11.5, h: 1.1, fontFace: H, fontSize: 54, bold: true, color: "FFFFFF" });
  s.addText("Was lief gut, wo fehlten Punkte, was wurde vernachlässigt?", { x: 0.9, y: 3.1, w: 11.5, h: 0.8, fontFace: H, fontSize: 28, color: "FFFFFF" });
  s.addShape(pres.ShapeType.rect, { x: 0.9, y: 4.3, w: 1.6, h: 0.06, fill: { color: AMBER }, line: { color: AMBER } });
  s.addText("Themenfrage: Solon – ein Reformer im Zeichen der Gleichberechtigung?\nAuswertung der ganzen Klasse, ohne Einzelergebnisse", { x: 0.9, y: 4.6, w: 11.5, h: 1.0, fontFace: B, fontSize: 18, color: "AEBBE0" });
  s.addNotes("Einstieg: Es geht um die Klasse als Ganzes, nicht um einzelne Ergebnisse. Einzelrückmeldungen gibt es getrennt mit den Arbeiten.");
}

// 2 Ziel und Ablauf
{
  const s = base("Ziel und Ablauf", "HEUTE");
  s.addShape(pres.ShapeType.rect, { x: 0.6, y: 1.7, w: 12.1, h: 1.3, fill: { color: NAVY }, line: { color: NAVY } });
  s.addText("Ich kann erklären, wo in der Klausur Punkte erreicht wurden, wo sie fehlten und was ich beim nächsten Mal anders mache.", { x: 0.9, y: 1.75, w: 11.5, h: 1.2, fontFace: H, fontSize: 24, color: "FFFFFF", valign: "middle" });
  const steps = ["Überblick: Was wurde verlangt?", "Das lief gut", "Das wurde vernachlässigt (vier Schwerpunkte)", "Sprache: häufigste Fehler", "Zielcheck allein im Heft *"];
  s.addText(steps.map((t, i) => ({ text: `${i + 1}   ${t}`, options: { breakLine: true } })), { x: 0.9, y: 3.4, w: 11, h: 2.8, fontFace: B, fontSize: 24, color: NAVY, paraSpaceAfter: 12 });
  s.addText("* falls die Zeit nicht reicht", { x: 0.9, y: 6.5, w: 6, h: 0.4, fontFace: B, fontSize: 14, color: GREY });
  s.addNotes("Ziel und Ablauf laut vorlesen. Am Ende (Zielcheck) wird auf das Ziel zurückgegriffen: Haben wir es erreicht?");
}

// 3 Drei Anforderungsbereiche
{
  const s = base("Was wurde verlangt? Drei Anforderungsbereiche", "ÜBERBLICK");
  const cols = [
    ["AFB I", "Quelle erschließen", "30 %", BLUE, "Themenfrage nennen, formale Merkmale der Quelle beschreiben, Inhalt mit Belegen wiedergeben"],
    ["AFB II", "Quelle analysieren", "40 %", AMBER, "Position und Absicht des Verfassers herausarbeiten, historischen Kontext erklären"],
    ["AFB III", "Urteil begründen", "30 %", GREEN, "Mit Quelle und Kontext ein begründetes Urteil zur Themenfrage fällen, mindestens drei ausgeführte Argumente"],
  ];
  cols.forEach(([a, b, c, col, d], i) => {
    const x = 0.6 + i * 4.1;
    s.addShape(pres.ShapeType.rect, { x, y: 1.8, w: 3.9, h: 4.6, fill: { color: PALE }, line: { color: LIGHT } });
    s.addShape(pres.ShapeType.rect, { x, y: 1.8, w: 3.9, h: 0.12, fill: { color: col }, line: { color: col } });
    s.addText(a, { x: x + 0.3, y: 2.05, w: 2, h: 0.6, fontFace: H, fontSize: 30, bold: true, color: NAVY });
    s.addText(c, { x: x + 2.4, y: 2.1, w: 1.3, h: 0.5, fontFace: B, fontSize: 20, bold: true, color: GREY, align: "right" });
    s.addText(b, { x: x + 0.3, y: 2.7, w: 3.4, h: 0.5, fontFace: H, fontSize: 22, color: NAVY });
    s.addText(d, { x: x + 0.3, y: 3.4, w: 3.4, h: 2.8, fontFace: B, fontSize: 20, color: "222B45", valign: "top" });
  });
  s.addNotes("Gewichtung laut EWH: 30/40/30. Betonen: AFB II hat das größte Gewicht, und genau dort lag der Schwerpunkt der Schwierigkeiten.");
}

// 4 Gesamtbild
{
  const s = base("Gesamtbild: Urteil gelungen, Analyse schwach", "ÜBERBLICK");
  s.addChart(pres.charts.BAR, [{ name: "Durchschnitt in Notenpunkten", labels: ["AFB I\nQuelle erschließen", "AFB II\nQuelle analysieren", "AFB III\nUrteil begründen"], values: [8.1, 4.6, 10.1] }], {
    x: 0.6, y: 1.7, w: 7.4, h: 5.2, barDir: "col", chartColors: [BLUE, AMBER, GREEN], valAxisMaxVal: 15, valAxisMinVal: 0, valAxisMajorUnit: 5,
    showValue: true, dataLabelFontSize: 18, dataLabelFontBold: true, dataLabelColor: NAVY, dataLabelFormatCode: "0.0",
    catAxisLabelFontSize: 15, catAxisLabelColor: NAVY, valAxisLabelFontSize: 13, valAxisLabelColor: GREY,
    valGridLine: { color: "E2E8F4", size: 0.75 }, catGridLine: { style: "none" }, showLegend: false,
    showTitle: true, title: "Durchschnitt der Klasse in Notenpunkten (0 bis 15)", titleFontSize: 15, titleColor: GREY, barGapWidthPct: 60,
  });
  s.addText([
    { text: "AFB III ist die Stärke der Klasse.", options: { bold: true, color: GREEN, breakLine: true } },
    { text: "Die Urteile waren überwiegend begründet und differenziert.", options: { breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "AFB II ist die Baustelle.", options: { bold: true, color: "B7791F", breakLine: true } },
    { text: "Position, Absicht und Kontext wurden häufig nur genannt, nicht erklärt.", options: { breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "AFB I liegt im Mittelfeld.", options: { bold: true, color: BLUE, breakLine: true } },
    { text: "Inhalt und Belege stehen, Textsorte und Erklärungen fehlen oft." },
  ], { x: 8.4, y: 2.0, w: 4.4, h: 4.4, fontFace: B, fontSize: 19, color: "222B45", valign: "top" });
  s.addNotes("Nur Klassenmittel, keine Einzelwerte. AFB II hat 40 % Gewicht, deshalb drückt die schwache Analyse das Gesamtergebnis am stärksten.");
}

// 5 Das lief gut
{
  const s = base("Das lief gut", "STÄRKEN");
  const g = [
    ["Aufbau", "Einleitung, Hauptteil und Urteil waren in fast allen Arbeiten erkennbar. Titel, Autor und Entstehungszeit wurden meist genannt."],
    ["Belege", "Zitate mit Zeilenangabe wurden in den meisten Arbeiten sicher gesetzt, besonders bei Frieden, Rückführung und „Recht für alle“."],
    ["Differenziertes Urteil", "Viele trennten „damals“ und „heute“ und kamen zu einem Teilurteil: Fortschritt ja, Gleichberechtigung nur zum Teil."],
    ["Gute Gegenargumente", "Ausschluss der Frauen, Rechte nach Vermögen, der Adel behält Einfluss: Diese Contra-Punkte standen in fast allen Arbeiten."],
  ];
  g.forEach(([h, b], i) => card(s, 0.6 + (i % 2) * 6.15, 1.8 + Math.floor(i / 2) * 2.5, 5.95, 2.3, GREEN, h, b, { bs: 19, hs: 22 }));
  s.addNotes("Positiv beginnen und konkret loben: Die Klasse kann belegen und kann abwägen. Das sind die Grundlagen für alles Weitere.");
}

// 6 Vernachlässigt 1
{
  const s = base("Vernachlässigt (1): Die Quelle genau erschließen", "AFB I");
  const r = [
    ["Textsorte und Adressat", "Oft nur „Quelle“ oder „Gedicht“, bei manchen sogar „Erzählung“. Als Leser stand meist „gebildete Leser“.", "politisches Gedicht (Elegie), subjektive Quelle; Adressat: die Nachwelt"],
    ["Zitat ohne Erklärung", "Textstellen wurden abgeschrieben oder fast wörtlich umschrieben, aber nicht gedeutet.", "Zitat + Zeile + „Das bedeutet …“ in eigenen Worten"],
    ["Themenfrage", "Bei etwa einem Drittel der Arbeiten fehlte sie in der Einleitung oder kam erst im Urteil.", "Themenfrage im ersten Absatz nennen, im Urteil beantworten"],
  ];
  r.forEach(([h, p1, p2], i) => {
    const y = 1.75 + i * 1.75;
    s.addShape(pres.ShapeType.rect, { x: 0.6, y, w: 12.1, h: 1.6, fill: { color: PALE }, line: { color: LIGHT } });
    s.addText(h, { x: 0.8, y: y + 0.1, w: 3.3, h: 1.4, fontFace: H, fontSize: 21, bold: true, color: NAVY, valign: "middle" });
    s.addText([{ text: "Was oft fehlte:  ", options: { bold: true, color: RED } }, { text: p1 }], { x: 4.2, y: y + 0.1, w: 4.4, h: 1.4, fontFace: B, fontSize: 16.5, color: "222B45", valign: "middle" });
    s.addText([{ text: "So geht es:  ", options: { bold: true, color: GREEN } }, { text: p2 }], { x: 8.8, y: y + 0.1, w: 3.8, h: 1.4, fontFace: B, fontSize: 16.5, color: "222B45", valign: "middle" });
  });
  s.addNotes("Es geht um Genauigkeit, nicht um Mehrwissen. Textsorte und Adressat sind schnelle Punkte. Beim Zitat betonen: Abschreiben zeigt nicht, dass man verstanden hat.");
}

// 7 Vernachlässigt 2
{
  const s = base("Vernachlässigt (2): Position und Absicht des Verfassers", "AFB II");
  s.addText("Hier ist die Klasse am häufigsten bei „beschreiben“ stehen geblieben. Gefragt war „analysieren“.", { x: 0.6, y: 1.55, w: 12.1, h: 0.6, fontFace: B, fontSize: 18, color: GREY });
  card(s, 0.6, 2.3, 5.9, 2.2, RED, "Beschreiben: kaum Punkte", "„Solon ist von seinen Taten überzeugt.“\n„Solon sagt, dass kein anderer es besser gekonnt hätte.“", { hs: 20, bs: 18 });
  card(s, 6.8, 2.3, 5.9, 2.2, GREEN, "Analysieren: Punkte", "„Solon will sich vor den Athenern rechtfertigen und zeigen, dass seine Reformen gelungen sind. Deshalb betont er, dass kein anderer den Frieden gehalten hätte (Z. 10–12).“", { hs: 20, bs: 17 });
  s.addText("Vier mögliche Absichten", { x: 0.6, y: 4.75, w: 6, h: 0.4, fontFace: H, fontSize: 18, bold: true, color: NAVY });
  ["sich rechtfertigen", "den Leser überzeugen", "sich der Taten rühmen", "Kritik ausblenden"].forEach((t, i) => {
    s.addShape(pres.ShapeType.roundRect, { x: 0.6 + i * 3.08, y: 5.25, w: 2.9, h: 0.65, rectRadius: 0.1, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText(t, { x: 0.6 + i * 3.08, y: 5.25, w: 2.9, h: 0.65, fontFace: B, fontSize: 16, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
  });
  s.addText("Quellenkritik: Solon schreibt über sich selbst. Was erzählt er, was lässt er weg? Ist alles richtig? („alle“ meint nur Bürger)", { x: 0.6, y: 6.2, w: 12.1, h: 0.8, fontFace: B, fontSize: 17, color: "222B45" });
  s.addNotes("Kernbotschaft: Eine Absicht beantwortet „Wozu schreibt er das?“. Haltung beschreiben („überzeugt“) reicht nicht. Quellenkritik (subjektive Quelle, Auslassungen) kam fast nie vor.");
}

// 8 Vernachlässigt 3
{
  const s = base("Vernachlässigt (3): Kontext erklären statt nennen", "AFB II");
  s.addText("„Timokratie“ stand oft im Text. Es fehlte meist die Erklärung, wie sie funktioniert:", { x: 0.6, y: 1.55, w: 12.1, h: 0.6, fontFace: B, fontSize: 18, color: GREY });
  s.addText("Vermögen (Ernte)  →  Klasse  →  Rechte und Ämter", { x: 0.6, y: 2.15, w: 12.1, h: 0.6, fontFace: H, fontSize: 26, bold: true, color: NAVY });
  const k = [["1. Klasse", "Fünfhundertscheffler", "höchste Ämter, z. B. Archont", NAVY], ["2. Klasse", "Ritter", "hohe Ämter", "34509A"], ["3. Klasse", "Jochbauern (Zeugiten)", "niedrigere Ämter", "5B79C4"], ["4. Klasse", "Theten (Arbeiter)", "Volksversammlung und Gericht, aber kein Amt", "8EA6DB"]];
  k.forEach(([a, b, c, col], i) => {
    const w = 12.1 - i * 0.9;
    s.addShape(pres.ShapeType.rect, { x: 0.6, y: 3.0 + i * 0.95, w, h: 0.85, fill: { color: col }, line: { color: col } });
    s.addText([{ text: `${a}  ·  ${b}`, options: { bold: true, breakLine: true } }, { text: c, options: { fontSize: 15 } }], { x: 0.85, y: 3.0 + i * 0.95, w: w - 0.4, h: 0.85, fontFace: B, fontSize: 18, color: "FFFFFF", valign: "middle" });
  });
  s.addText("Auch oft vergessen: Zeitliche Einordnung (um 594 v. Chr.) und die Folge, dass der Adel viel Einfluss behielt.", { x: 0.6, y: 6.85, w: 12.1, h: 0.45, fontFace: B, fontSize: 15, color: GREY });
  s.addNotes("Die vier Klassen waren in etwa der Hälfte der Arbeiten benannt, selten mit den Rechten verknüpft. Schuldenerlass und Rückkauf von Sklaven wurden im Kontext nicht gewertet.");
}

// 9 Vernachlässigt 4
{
  const s = base("Vernachlässigt (4): Argumente ausführen", "AFB III");
  s.addText("Viele Argumente wurden genannt, aber nicht ausgeführt. Ein ausgeführtes Argument hat vier Bausteine:", { x: 0.6, y: 1.55, w: 12.1, h: 0.6, fontFace: B, fontSize: 18, color: GREY });
  const st = [["1", "Behauptung", "Frauen waren ausgeschlossen."], ["2", "Begründung", "Sie durften weder wählen noch mitbestimmen."], ["3", "Beleg", "Solon schuf zwar Recht „für jeden“ (Z. 9f.), meinte aber nur Männer."], ["4", "Bezug", "Damit ist Gleichberechtigung nicht erreicht."]];
  st.forEach(([n, h, t], i) => {
    const x = 0.6 + i * 3.08;
    s.addShape(pres.ShapeType.rect, { x, y: 2.4, w: 2.9, h: 2.6, fill: { color: PALE }, line: { color: LIGHT } });
    s.addShape(pres.ShapeType.ellipse, { x: x + 0.2, y: 2.55, w: 0.6, h: 0.6, fill: { color: NAVY }, line: { color: NAVY } });
    s.addText(n, { x: x + 0.2, y: 2.55, w: 0.6, h: 0.6, fontFace: H, fontSize: 20, bold: true, color: "FFFFFF", align: "center", valign: "middle" });
    s.addText(h, { x: x + 0.95, y: 2.55, w: 1.9, h: 0.6, fontFace: H, fontSize: 19, bold: true, color: NAVY, valign: "middle" });
    s.addText(t, { x: x + 0.2, y: 3.3, w: 2.55, h: 1.6, fontFace: B, fontSize: 18, color: "222B45", valign: "top" });
  });
  s.addText([{ text: "Häufige Stolpersteine:  ", options: { bold: true, color: RED } }, { text: "Argumente ohne Bezug zur Themenfrage (z. B. „Solon wirkt arrogant“), Frauen genannt, aber Sklaven und Metöken vergessen, Fazit widerspricht dem Urteil davor." }], { x: 0.6, y: 5.4, w: 12.1, h: 1.2, fontFace: B, fontSize: 18, color: "222B45", valign: "top" });
  s.addNotes("Das Beispiel ist bewusst ein Muster, keine Schülerlösung. Die vier Bausteine anschließend an einem eigenen Argument üben (Partnerarbeit).");
}

// 10 Sprache
{
  const s = base("Sprache: Was am häufigsten angestrichen wurde", "KORREKTURZEICHEN");
  s.addChart(pres.charts.BAR, [{ name: "Anzahl", labels: ["Zeichensetzung (Z)", "Rechtschreibung (R)", "Wortwahl (Ww)", "Grammatik (G)", "Ausdruck (A)", "Satzbau (S)"], values: [165, 131, 51, 43, 30, 27] }], {
    x: 0.6, y: 1.65, w: 7.6, h: 5.3, barDir: "bar", chartColors: [NAVY], showValue: true, dataLabelFontSize: 15, dataLabelColor: NAVY, dataLabelFontBold: true,
    catAxisLabelFontSize: 15, catAxisLabelColor: NAVY, catAxisOrientation: "maxMin", valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showLegend: false, showTitle: true, title: "Alle Arbeiten zusammen, Anzahl der Zeichen", titleFontSize: 14, titleColor: GREY, barGapWidthPct: 45,
  });
  s.addText([
    { text: "Zeichensetzung und Rechtschreibung machen zusammen fast die Hälfte aller Korrekturzeichen aus.", options: { bold: true, color: NAVY, breakLine: true } },
    { text: " ", options: { breakLine: true } },
    { text: "Die häufigsten Fehlerstellen", options: { bold: true, color: GREY, breakLine: true } },
    { text: "•  Komma vor Nebensätzen (weil, dass, sodass, wenn)", options: { breakLine: true } },
    { text: "•  Komma bei Einschüben und Aufzählungen", options: { breakLine: true } },
    { text: "•  Groß- und Kleinschreibung (die Reichen, die Armen, Sicht)", options: { breakLine: true } },
    { text: "•  das / dass", options: { breakLine: true } },
  ], { x: 8.5, y: 1.9, w: 4.3, h: 4.8, fontFace: B, fontSize: 17, color: "222B45", valign: "top", paraSpaceAfter: 6 });
  s.addNotes("Nicht predigen: Die Fehler sind systematisch und damit gut trainierbar. Sprachliche Zeichen fließen nicht in die AFB-Punkte ein; das Thema bekommt eine eigene Übungsphase.");
}

// 11 Zielcheck
{
  const s = base("Zielcheck: Allein im Heft", "ICH KANN …");
  s.addText("Löse die drei Aufgaben allein. Danach vergleichst du mit der Lösungsfolie und verbesserst mit Grün.", { x: 0.6, y: 1.55, w: 12.1, h: 0.6, fontFace: B, fontSize: 18, color: GREY });
  const a = [
    ["1", "Nenne die Textsorte und den Adressaten von Solons Fragment 36."],
    ["2", "Entscheide: Ist der Satz „Solon ist stolz auf seine Reformen.“ eine Beschreibung oder eine Absicht? Formuliere eine Absicht in einem Satz."],
    ["3", "Mache aus „Der Adel behielt Einfluss.“ ein ausgeführtes Argument in drei Sätzen (Behauptung, Begründung mit Beleg, Bezug zur Themenfrage)."],
  ];
  a.forEach(([n, t], i) => {
    const y = 2.4 + i * 1.5;
    s.addShape(pres.ShapeType.rect, { x: 0.6, y, w: 12.1, h: 1.3, fill: { color: PALE }, line: { color: LIGHT } });
    s.addShape(pres.ShapeType.ellipse, { x: 0.85, y: y + 0.3, w: 0.7, h: 0.7, fill: { color: AMBER }, line: { color: AMBER } });
    s.addText(n, { x: 0.85, y: y + 0.3, w: 0.7, h: 0.7, fontFace: H, fontSize: 24, bold: true, color: NAVY, align: "center", valign: "middle" });
    s.addText(t, { x: 1.85, y: y + 0.1, w: 10.7, h: 1.1, fontFace: B, fontSize: 20, color: "222B45", valign: "middle" });
  });
  s.addNotes("Die Lehrkraft geht herum. Wer noch Fehler hat, wird in der Wiederholung der nächsten Stunde gezielt aufgegriffen. Danach auf das Stundenziel zurückkommen: Haben wir es erreicht?");
}

// 12 Lösungen
{
  const s = base("Lösungen zum Zielcheck", "VERGLEICHEN UND VERBESSERN");
  const l = [
    ["1", "Textsorte: politisches Gedicht (Elegie), subjektive Quelle. Adressat: die Nachwelt."],
    ["2", "Beschreibung. Mögliche Absicht: „Solon will sich rechtfertigen und seine Reformen als gelungen darstellen.“"],
    ["3", "Beispiel: „Der Adel behielt Einfluss. Die Ämter hingen vom Vermögen ab, und nur die Reichen konnten Archont werden. Damit blieb die Macht ungleich verteilt, Gleichberechtigung wurde nur teilweise erreicht.“"],
  ];
  l.forEach(([n, t], i) => {
    const y = 1.8 + i * 1.65;
    s.addShape(pres.ShapeType.rect, { x: 0.6, y, w: 12.1, h: 1.45, fill: { color: PALE }, line: { color: LIGHT } });
    s.addShape(pres.ShapeType.rect, { x: 0.6, y, w: 0.1, h: 1.45, fill: { color: GREEN }, line: { color: GREEN } });
    s.addText(n, { x: 0.9, y, w: 0.6, h: 1.45, fontFace: H, fontSize: 26, bold: true, color: NAVY, valign: "middle" });
    s.addText(t, { x: 1.6, y: y + 0.05, w: 10.9, h: 1.35, fontFace: B, fontSize: 19, color: "222B45", valign: "middle" });
  });
  s.addNotes("Zurück zum Stundenziel: Wer alle drei Aufgaben lösen konnte, hat die drei Schwerpunkte der Auswertung verstanden.");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Auswertung_Klausur_Solon.pptx") }).then(() => console.log("ok"));
