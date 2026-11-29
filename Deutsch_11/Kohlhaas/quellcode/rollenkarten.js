// Rollenkarten Internetrallye „Frankfurt (Oder) um 1790“ – Deutsch 11, Einstieg Kleist (Mo 30.11.)
// Aufbau je Rollenkarte: Rolle + Situation · Frankfurt-Anker (offene Frage) · Spur · Leitfragen Alltag · Suchwörter · Auftrag · KI-Regel
// Fakten der Anker/Spuren geprüft an: Kleist-Route der Stadt Frankfurt (Oder), Wikipedia „Frankfurt (Oder)“ (Geschichte, Einwohner),
// Viadrina-Broschüre „Prominente ehemalige Studenten“, Uni Potsdam (jüdische Gemeinde). Stand 29.11.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer, ImageRun, LineRuleType } = require("docx");
const ICON = (n, s = 22) => new ImageRun({ type: "png", data: fs.readFileSync(`icons/${n}.png`), transformation: { width: s, height: s } });
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", GOLD = "E8A33D", GOLDL = "FDF3E3", RED = "D9534F";
const W = 10206; // A4 hoch, Ränder 850
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 23, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, pageBreakBefore: o.pb, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 240, lineRule: LineRuleType.AUTO } });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const box = (children, fill, line, o = {}) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ cantSplit: true, children: [new TableCell({ children, width: { size: W, type: WidthType.DXA }, shading: { fill, type: ShadingType.CLEAR, color: "auto" }, margins: { top: 90, bottom: 60, left: 160, right: 160 }, borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: o.lw || 24, color: line } } })] })] });
const h = (x, color = NAVY) => p(t(x, { font: "Cambria", bold: true, size: 26, color }), { after: 60 });
const bullet = (x) => p([t("•  ", { color: NAVY, bold: true }), ...(Array.isArray(x) ? x : [t(x)])], { indent: { left: 280, hanging: 200 }, after: 10 });
const num = (n, x) => p([t(n + "  ", { bold: true, color: NAVY }), ...(Array.isArray(x) ? x : [t(x)])], { indent: { left: 300, hanging: 300 }, after: 15 });
const gap = (a = 40) => new Paragraph({ children: [t("", { size: 10 })], run: { size: 10 }, spacing: { before: 0, after: a, line: 120, lineRule: LineRuleType.EXACT } });

const ROLLEN = [
  {
    nr: 1, icon: "richter", rolle: "Richter / Jurist",
    situation: "Ihr seid Jurist in Frankfurt (Oder) um 1790 – vielleicht Professor an der Juristischen Fakultät der Universität, vielleicht Richter am Gericht.",
    anker: "Gerichte schickten ihre Akten an Juristenfakultäten wie die in Frankfurt (Oder), damit die Professoren dort ein Urteil fällten. Wie funktionierte diese „Aktenversendung“ – und warum machte man das?",
    spur: "Ein ehemaliger Student der Frankfurter Universität schrieb am großen preußischen Gesetzbuch von 1794 mit.",
    fragen: ["Welche Fälle kamen vor Gericht (Diebstahl, Schulden, Streit, Gewalt)?", "Welche Strafen gab es – und welche gab es in Preußen nicht mehr?", "Galt das Recht für alle gleich – für Adlige, Bürger, Bauern, Soldaten?", "Wie viel Macht hatte der König über Urteile?", "Wie sah der Arbeitstag eines Juristen aus, was verdiente er?"],
    such: ["Allgemeines Landrecht", "Aktenversendung", "Müller-Arnold-Fall"],
  },
  {
    nr: 2, icon: "buergermeister", rolle: "Bürgermeister",
    situation: "Ihr gehört zum Magistrat, der Stadtregierung von Frankfurt (Oder) um 1790.",
    anker: "1759, im Siebenjährigen Krieg, forderten fremde Truppen eine riesige Geldsumme von der Stadt. Wie ging der Oberbürgermeister damit um – und was bedeutete das für die Bürger?",
    spur: "Im April 1785 brach bei einem Oderhochwasser der Damm.",
    fragen: ["Welche Probleme hatte eine Stadt damals (Feuer, Hochwasser, Seuchen, Armut, Soldaten in der Stadt)?", "Wie viel durfte die Stadt selbst entscheiden – und was bestimmten der König und seine Beamten?", "Woher hatte die Stadt ihr Geld?", "Wie sah der Arbeitstag eines Bürgermeisters aus?", "Wer durfte überhaupt mitbestimmen?"],
    such: ["Magistrat", "Einquartierung", "Städteordnung 1808 – was war vorher?"],
  },
  {
    nr: 3, icon: "kaufleute", rolle: "Kaufleute und Händler",
    situation: "Ihr seid Händler auf der Messe in Frankfurt (Oder) um 1790.",
    anker: "Um 1800 schrieb ein Gelehrter über die Frankfurter Messe, dort fänden sich „vorzüglich pohlnische Juden ein, die unter andern mit ukrainischen Schaf-Fellen handeln“. Wer kam zur Messe, mit welchen Waren – und warum gerade nach Frankfurt (Oder)?",
    spur: "Jüdischen Händlern war der Aufenthalt in Frankfurt (Oder) nur zu Markt und Messe erlaubt.",
    fragen: ["Wie oft im Jahr war Messe, und wie lief sie ab?", "Wie kamen die Waren in die Stadt (Fluss, Fuhrwerk) – und wie lange dauerte das?", "Welche Abgaben musste man zahlen? Womit bezahlte man?", "Wo schliefen und aßen die Händler?", "Wer war die Konkurrenz?"],
    such: ["Messe Frankfurt (Oder) Geschichte", "Pelzhandel", "Seidenbau", "Akzise"],
  },
  {
    nr: 4, icon: "besucher", rolle: "Besucher und Reisende",
    situation: "Ihr reist um 1790 nach Frankfurt (Oder) und bleibt einige Tage.",
    anker: "Nördlich der Oderbrücke wurde 1787 ein Denkmal für einen Mann errichtet, der zwei Jahre zuvor in der Oder ertrunken war. Wer war das – und warum wurde er wie ein Held verehrt?",
    spur: "Die Stadt hatte eine Universität, die 1811 nach Breslau verlegt wurde.",
    fragen: ["Warum reiste man nach Frankfurt (Oder) (Messe, Universität, Verwandte, Weg nach Osten)?", "Wie reiste man – wie lange dauerte die Fahrt von Berlin, was kostete sie, was war gefährlich?", "Wo übernachtete man?", "Was gab es zu sehen?", "Welchen Ruf hatte die Stadt?"],
    such: ["Postkutsche", "Reisebericht 18. Jahrhundert", "Marienkirche Frankfurt (Oder)"],
  },
  {
    nr: 5, icon: "lehrer", rolle: "Lehrer",
    situation: "Ihr seid Lehrer in Frankfurt (Oder) um 1790.",
    anker: "1777 wurde in Frankfurt (Oder) eine Schule für die Kinder einfacher Soldaten gebaut. Das Gebäude steht noch heute. Was ist heute darin – und wie lernten Kinder dort?",
    spur: "Heinrich von Kleist hatte als Kind einen Hauslehrer, der später Rektor einer Frankfurter Schule wurde.",
    fragen: ["Wer ging zur Schule – Mädchen und Jungen, Arme und Reiche?", "Was wurde gelernt, und wie lange?", "Wer wurde Lehrer? Wie war er ausgebildet, was verdiente er?", "Wie streng ging es zu?", "Welche Schulen gab es (einfache Schule, Lateinschule, Hauslehrer)?"],
    such: ["Generallandschulreglement", "Garnisonschule", "Lateinschule", "Hauslehrer"],
  },
  {
    nr: 6, icon: "reich", rolle: "Reiche Familie",
    situation: "Ihr gehört zu einer reichen Kaufmanns- und Unternehmerfamilie in Frankfurt (Oder) um 1790.",
    anker: "Auf Befehl des Königs entstand in Frankfurt (Oder) eine Seidenfabrik; an der Oder wurden über 1.500 Maulbeerbäume gepflanzt. Wer verdiente an solchen Fabriken – und wie lebte eine reiche Unternehmer- oder Kaufmannsfamilie?",
    spur: "1775 weihte die Frankfurter Schützengilde ein eigenes Vereinshaus am anderen Oderufer ein.",
    fragen: ["Woher kam das Geld (Handel, Fabrik, Häuser, Erbe)?", "Wie viele Bedienstete gab es, und was taten sie?", "Wie wurden die Kinder erzogen? Was wurde aus Söhnen, was aus Töchtern?", "Wen durfte man heiraten?", "Was unterschied reiche Bürger vom Adel?"],
    such: ["Seidenbau", "Manufaktur", "Gesinde", "Ständegesellschaft"],
  },
  {
    nr: 7, icon: "soldat", rolle: "Soldat",
    situation: "Ihr seid einfacher Soldat im Regiment, das in Frankfurt (Oder) stationiert ist, um 1790.",
    anker: "Um 1800 zählte man in Frankfurt (Oder) rund 10.500 Zivilpersonen und über 2.000 „Militärpersonen“. Wer gehörte dazu – und wo wohnten sie?",
    spur: "1759 fand ganz in der Nähe von Frankfurt (Oder) eine große Schlacht statt.",
    fragen: ["Wie wurde man Soldat – freiwillig, geworben, gezwungen?", "Wie sahen Ausbildung und Strafen aus?", "Reichte der Sold zum Leben? Was taten Soldaten, wenn sie keinen Dienst hatten?", "Hatten Soldaten Familie?", "Warum flohen manche – und was passierte dann?"],
    such: ["Kantonsystem", "Freiwächter", "Spießrutenlaufen", "Fahnenflucht"],
  },
  {
    nr: 8, icon: "wache", rolle: "Stadtwache am Tor",
    situation: "Ihr arbeitet am Stadttor von Frankfurt (Oder) um 1790.",
    anker: "An den Toren preußischer Städte wurde eine Steuer auf Waren erhoben. Was genau wurde kontrolliert – und wie versuchten Leute, die Steuer zu umgehen?",
    spur: "Frankfurt (Oder) hatte Vorstädte, z. B. die Gubener Vorstadt und die Dammvorstadt. Woher kommen die Namen?",
    fragen: ["Wann wurde das Tor geöffnet und geschlossen?", "Wer durfte hinein, wer nicht?", "Auf welche Waren wurde Steuer erhoben?", "Wie beliebt waren die Leute am Tor?", "Wer passte nachts in der Stadt auf?"],
    such: ["Akzise (darin: Torschreiber)", "Nachtwächter", "Schmuggel", "Stadtmauer Frankfurt (Oder)"],
  },
  {
    nr: 9, icon: "arzt", rolle: "Arzt",
    situation: "Ihr seid Arzt in Frankfurt (Oder) um 1790.",
    anker: "An der Universität Frankfurt (Oder) konnte man Medizin studieren. Ein Arzt, der hier promovierte und praktizierte, schrieb später eine riesige Enzyklopädie über den Alltag seiner Zeit. Wer war das?",
    spur: "Schon 1668 wurde in Frankfurt (Oder) eine Bluttransfusion versucht – vom Lamm auf einen Menschen.",
    fragen: ["Wer konnte sich einen Arzt leisten – und wer ging zum Bader oder Wundarzt?", "Welche Krankheiten waren besonders gefährlich?", "Wie wurde behandelt?", "Wer half bei Geburten?", "Was wusste man noch nicht?"],
    such: ["Stadtphysikus", "Bader", "Aderlass", "Pocken / Inokulation"],
  },
  {
    nr: 10, icon: "jung", rolle: "17-Jähriger",
    situation: "Ihr seid 17 Jahre alt, Frankfurt (Oder) um 1790. Entscheidet: Student, Lehrling oder junger Soldat – oder vergleicht die drei Wege.",
    anker: "1787 schrieben sich zwei Brüder an der Universität Frankfurt (Oder) ein, die später weltberühmt wurden. Wer waren sie, wo wohnten sie – und wie lebten Studenten damals?",
    spur: "Die Universität hatte ein eigenes Gefängnis für Studenten.",
    fragen: ["Wer durfte studieren – und wer nicht?", "Wie sah der Tag eines Lehrlings aus?", "Wann galt man als erwachsen?", "Was machte man in der Freizeit, womit bekam man Ärger?", "Wie sehr bestimmte die Herkunft den Lebensweg?"],
    such: ["Brandenburgische Universität Frankfurt", "Karzer", "Zunft", "Walz"],
  },
  {
    nr: 11, icon: "schiffer", rolle: "Oderschiffer",
    situation: "Ihr seid Schiffer auf der Oder und bringt Waren nach Frankfurt (Oder), um 1790.",
    anker: "Schon 1668 wurde ganz in der Nähe von Frankfurt (Oder) ein Kanal fertig, der die Oder mit der Spree verband. Wohin konnte man von Frankfurt aus mit dem Schiff fahren – und was wurde transportiert?",
    spur: "Nach einer großen Schlacht 1759 wurden Teile dieses Kanals zerstört.",
    fragen: ["Wie bewegte man ein Schiff flussaufwärts, wenn der Wind nicht half?", "Was wurde geladen – und für wen?", "Wie lange dauerte eine Fahrt?", "Welche Gefahren gab es (Hochwasser, Eis, niedriges Wasser)?", "Wo schlief man unterwegs, und wovon lebte die Familie?"],
    such: ["Friedrich-Wilhelm-Kanal", "Binnenschifffahrt", "Treideln", "Oder"],
  },
];

function cellOf(children, w, o = {}) {
  return new TableCell({ children, width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: o.mt ?? 90, bottom: o.mb ?? 80, left: o.ml ?? 160, right: o.mr ?? 160 }, borders: o.borders || { top: none, bottom: none, left: none, right: none }, columnSpan: o.span });
}
const tbl = (widths, cells) => new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, rows: [new TableRow({ cantSplit: true, children: cells })] });
const ih = (icon, text, color = NAVY, size = 27) => p([ICON(icon, 24), t("  " + text, { font: "Cambria", bold: true, size, color })], { after: 40 });
const chip = (x) => cellOf([p(t(x, { size: 22, bold: true, color: NAVY }), { after: 0, align: AlignmentType.CENTER })], 0, { fill: LIGHT2, mt: 60, mb: 60, ml: 100, mr: 100, valign: VerticalAlign.CENTER, borders: { top: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, bottom: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, left: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" }, right: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" } } });
const checkItem = (x) => p([t("☐  ", { size: 24, color: NAVY }), ...(Array.isArray(x) ? x : [t(x, { size: 22 })])], { after: 20 });

function suchChips(words) {
  const all = [...words, "+ euer eigenes Suchwort"];
  const w = Math.floor(W / all.length);
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: all.map(() => w), rows: [new TableRow({ children: all.map((x, k) => {
    const c = chip(x); if (k === all.length - 1) return cellOf([p(t(x, { size: 22, bold: true, color: "FFFFFF" }), { after: 0, align: AlignmentType.CENTER })], w, { fill: NAVY, mt: 60, mb: 60, ml: 100, mr: 100, valign: VerticalAlign.CENTER, borders: { top: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, bottom: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, left: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" }, right: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" } } });
    return cellOf(c.options ? c.options.children : [p(t(x, { size: 22, bold: true, color: NAVY }), { after: 0, align: AlignmentType.CENTER })], w, { fill: LIGHT2, mt: 60, mb: 60, ml: 100, mr: 100, valign: VerticalAlign.CENTER, borders: { top: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, bottom: { style: BorderStyle.SINGLE, size: 24, color: "FFFFFF" }, left: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" }, right: { style: BorderStyle.SINGLE, size: 48, color: "FFFFFF" } } });
  }) })] });
}

function karte(r, i) {
  const HW = [1500, W - 1500 - 1600, 1600];
  const half = Math.floor((W - 200) / 2);
  return [
    // Kopf: Symbol · Titel · Rollennummer
    tbl(HW, [
      cellOf([p(ICON(r.icon, 44), { after: 0, align: AlignmentType.CENTER })], HW[0], { fill: NAVY, valign: VerticalAlign.CENTER, mt: 60, mb: 60 }),
      cellOf([p(t("INTERNETRALLYE · FRANKFURT (ODER) UM 1790", { size: 18, bold: true, color: "B9C6E8" }), { after: 60 }), p(t(r.rolle, { font: "Cambria", size: 46, bold: true, color: "FFFFFF" }), { after: 0, line: 420 })], HW[1], { fill: NAVY, valign: VerticalAlign.CENTER, ml: 60 }),
      cellOf([p(t("ROLLE", { size: 18, bold: true, color: MUTED }), { after: 0, align: AlignmentType.CENTER }), p(t(String(r.nr), { font: "Cambria", size: 52, bold: true, color: NAVY }), { after: 0, align: AlignmentType.CENTER, line: 440 })], HW[2], { fill: LIGHT2, valign: VerticalAlign.CENTER }),
    ]),
    p(t(r.situation, { italics: true, size: 23, color: "2B3550" }), { before: 110, after: 110 }),
    // Anker + Spur
    box([
      ih("anker", "Frankfurt-Anker", "9A5B00"),
      p(t(r.anker, { size: 23 }), { after: 80 }),
      p([ICON("spur", 20), t("  Spur: ", { bold: true, color: "9A5B00" }), t(r.spur)], { after: 50 }),
      p(t("→ Findet heraus, was dahintersteckt.", { size: 21, italics: true, color: MUTED }), { after: 0 }),
    ], GOLDL, GOLD, { lw: 36 }),
    gap(120),
    // Leitfragen
    ih("fragen", "Leitfragen zum Alltag"),
    ...r.fragen.map(bullet),
    p(t("Allgemeine Informationen zu Preußen um 1790 sind erlaubt – kennzeichnet sie mit P.", { size: 21, italics: true, color: MUTED }), { before: 10, after: 80 }),
    // Suchwörter als Kacheln
    ih("suche", "Suchwörter"),
    suchChips(r.such),
    gap(140),
    // Auftrag
    box([
      p([ICON("auftrag", 24), t("  Euer Auftrag", { font: "Cambria", bold: true, size: 27, color: NAVY }), t("     "), ICON("zeit", 20), t("  30 Minuten · Partnerarbeit", { bold: true, size: 22, color: MUTED })], { after: 80 }),
      num("1", "Lest die Rollenkarte und verteilt die Leitfragen."),
      num("2", "Recherchiert den Alltag eurer Figur und geht dem Frankfurt-Anker und der Spur nach."),
      num("3", [t("Recherchiert "), t("mindestens 4 Funde", { bold: true }), t(", davon "), t("mindestens 2 zu Frankfurt (Oder)", { bold: true }), t(". Ein Fund ist eine Information, die ihr selbst gefunden habt – was schon auf der Rollenkarte steht, zählt nicht. "), t("Mindestens 1 Fund", { bold: true }), t(" geht über die Rollenkarte hinaus: eine eigene Frage oder ein eigenes Suchwort.")]),
      num("4", [t("Notiert zu jedem Fund die "), t("Quelle", { bold: true }), t(" und "), t("F", { bold: true }), t(" (gilt für Frankfurt) oder "), t("P", { bold: true }), t(" (allgemein Preußen).")]),
      num("5", "Bereitet eure Präsentation vor."),
    ], LIGHT, NAVY, { lw: 36 }),
    gap(140),
    // Präsentation + Check nebeneinander
    tbl([half, 200, W - half - 200], [
      cellOf([
        ih("praes", "Eure Präsentation", NAVY, 25),
        p([t("Form frei · ", { size: 22 }), t("höchstens 3 Minuten", { bold: true, size: 22 })], { after: 70 }),
        checkItem("der Alltag eurer Figur"),
        checkItem("mindestens 2 Frankfurt-Funde"),
        checkItem("„Das hat uns überrascht“"),
        checkItem("eure Quellen"),
      ], half, { fill: LIGHT, borders: { top: { style: BorderStyle.SINGLE, size: 24, color: NAVY }, bottom: none, left: none, right: none } }),
      cellOf([p(t(""))], 200),
      cellOf([
        ih("check", "Fertig?", "2E7D4F", 25),
        checkItem("4 Funde"),
        checkItem("davon 2 zu Frankfurt (Oder)"),
        checkItem("1 Fund über die Rollenkarte hinaus"),
        checkItem("alle mit Quelle und F / P"),
      ], W - half - 200, { fill: "EEF7F1", borders: { top: { style: BorderStyle.SINGLE, size: 24, color: "2E9E6B" }, bottom: none, left: none, right: none } }),
    ]),
    gap(140),
    // Suchtipps + KI nebeneinander
    tbl([half, 200, W - half - 200], [
      cellOf([
        ih("tipp", "Suchtipps", NAVY, 25),
        p(t("Immer „Frankfurt (Oder)“ eingeben – sonst landet ihr in Frankfurt am Main.", { size: 21 }), { after: 40 }),
        p(t("Zeitraum: etwa 1770–1800.", { size: 21 }), { after: 40 }),
        p(t("Nach 10 Minuten nicht weiter? Holt euch eine Tipp-Karte.", { size: 21 }), { after: 0 }),
      ], half, { borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: GOLD } } }),
      cellOf([p(t(""))], 200),
      cellOf([
        ih("ki", "KI darf helfen – aber …", RED, 25),
        p(t("Jede Information braucht eine echte Quelle, die ihr selbst geöffnet habt. KI erfindet gern Namen, Zahlen und Ortsdetails, besonders bei kleineren Städten wie Frankfurt (Oder).", { size: 21 }), { after: 40 }),
        p(t("Nicht belegt? Dann nicht in die Präsentation.", { size: 21, bold: true }), { after: 0 }),
      ], W - half - 200, { borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: 24, color: RED } } }),
    ]),
    new Paragraph({ children: [], spacing: { before: 0, after: 0, line: 20, lineRule: LineRuleType.EXACT } }),
  ];
}

const footer = new Footer({ children: [p(t("Deutsch 11 · Internetrallye „Frankfurt (Oder) um 1790“", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 24 } } } },
  sections: ROLLEN.map((r, i) => ({ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 560, bottom: 480, left: 850, right: 850, footer: 280 } } }, footers: { default: footer }, children: karte(r, i) })),
});
Packer.toBuffer(doc).then((b) => { fs.mkdirSync("../Internetrallye", { recursive: true }); fs.writeFileSync("../Internetrallye/Rollenkarten_Internetrallye.docx", b); });
