// Rollenkarten Internetrallye „Frankfurt (Oder) um 1790“ – Deutsch 11, Einstieg Kleist (Mo 30.11.)
// Aufbau je Rollenkarte: Rolle + Situation · Frankfurt-Anker (offene Frage) · Spur · Leitfragen Alltag · Suchwörter · Auftrag · KI-Regel
// Fakten der Anker/Spuren geprüft an: Kleist-Route der Stadt Frankfurt (Oder), Wikipedia „Frankfurt (Oder)“ (Geschichte, Einwohner),
// Viadrina-Broschüre „Prominente ehemalige Studenten“, Uni Potsdam (jüdische Gemeinde). Stand 29.11.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, Footer } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", GOLD = "E8A33D", GOLDL = "FDF3E3", RED = "D9534F";
const W = 10206; // A4 hoch, Ränder 850
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 24, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, pageBreakBefore: o.pb, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 60, line: o.line ?? 264 } });
const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const box = (children, fill, line, o = {}) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W], rows: [new TableRow({ cantSplit: true, children: [new TableCell({ children, width: { size: W, type: WidthType.DXA }, shading: { fill, type: ShadingType.CLEAR, color: "auto" }, margins: { top: 90, bottom: 60, left: 160, right: 160 }, borders: { top: none, bottom: none, right: none, left: { style: BorderStyle.SINGLE, size: o.lw || 24, color: line } } })] })] });
const h = (x, color = NAVY) => p(t(x, { font: "Cambria", bold: true, size: 26, color }), { after: 60 });
const bullet = (x) => p([t("•  ", { color: NAVY, bold: true }), ...(Array.isArray(x) ? x : [t(x)])], { indent: { left: 280, hanging: 200 }, after: 50 });
const num = (n, x) => p([t(n + "  ", { bold: true, color: NAVY }), ...(Array.isArray(x) ? x : [t(x)])], { indent: { left: 300, hanging: 300 }, after: 50 });
const gap = (a = 160) => p(t(""), { after: a, line: 200 });

const ROLLEN = [
  {
    nr: 1, rolle: "Richter / Jurist",
    situation: "Ihr seid Jurist in Frankfurt (Oder) um 1790 – vielleicht Professor an der Juristischen Fakultät der Universität, vielleicht Richter am Gericht.",
    anker: "Gerichte schickten ihre Akten an Juristenfakultäten wie die in Frankfurt (Oder), damit die Professoren dort ein Urteil fällten. Wie funktionierte diese „Aktenversendung“ – und warum machte man das?",
    spur: "Ein ehemaliger Student der Frankfurter Universität schrieb am großen preußischen Gesetzbuch von 1794 mit.",
    fragen: ["Welche Fälle kamen vor Gericht (Diebstahl, Schulden, Streit, Gewalt)?", "Welche Strafen gab es – und welche gab es in Preußen nicht mehr?", "Galt das Recht für alle gleich – für Adlige, Bürger, Bauern, Soldaten?", "Wie viel Macht hatte der König über Urteile?", "Wie sah der Arbeitstag eines Juristen aus, was verdiente er?"],
    such: ["Allgemeines Landrecht", "Aktenversendung", "Müller-Arnold-Fall"],
  },
  {
    nr: 2, rolle: "Bürgermeister",
    situation: "Ihr gehört zum Magistrat, der Stadtregierung von Frankfurt (Oder) um 1790.",
    anker: "1759, im Siebenjährigen Krieg, forderten fremde Truppen eine riesige Geldsumme von der Stadt. Wie ging der Oberbürgermeister damit um – und was bedeutete das für die Bürger?",
    spur: "Im April 1785 brach bei einem Oderhochwasser der Damm.",
    fragen: ["Welche Probleme hatte eine Stadt damals (Feuer, Hochwasser, Seuchen, Armut, Soldaten in der Stadt)?", "Wie viel durfte die Stadt selbst entscheiden – und was bestimmten der König und seine Beamten?", "Woher hatte die Stadt ihr Geld?", "Wie sah der Arbeitstag eines Bürgermeisters aus?", "Wer durfte überhaupt mitbestimmen?"],
    such: ["Magistrat", "Einquartierung", "Preußische Städteordnung (Tipp: Was änderte sich 1808 – wie war es also vorher?)"],
  },
  {
    nr: 3, rolle: "Kaufleute und Händler",
    situation: "Ihr seid Händler auf der Messe in Frankfurt (Oder) um 1790.",
    anker: "Um 1800 schrieb ein Gelehrter über die Frankfurter Messe, dort fänden sich „vorzüglich pohlnische Juden ein, die unter andern mit ukrainischen Schaf-Fellen handeln“. Wer kam zur Messe, mit welchen Waren – und warum gerade nach Frankfurt (Oder)?",
    spur: "Jüdischen Händlern war der Aufenthalt in Frankfurt (Oder) nur zu Markt und Messe erlaubt.",
    fragen: ["Wie oft im Jahr war Messe, und wie lief sie ab?", "Wie kamen die Waren in die Stadt (Fluss, Fuhrwerk) – und wie lange dauerte das?", "Welche Abgaben musste man zahlen? Womit bezahlte man?", "Wo schliefen und aßen die Händler?", "Wer war die Konkurrenz?"],
    such: ["Messe Frankfurt (Oder) Geschichte", "Pelzhandel", "Seidenbau", "Akzise"],
  },
  {
    nr: 4, rolle: "Besucher und Reisende",
    situation: "Ihr reist um 1790 nach Frankfurt (Oder) und bleibt einige Tage.",
    anker: "Nördlich der Oderbrücke wurde 1787 ein Denkmal für einen Mann errichtet, der zwei Jahre zuvor in der Oder ertrunken war. Wer war das – und warum wurde er wie ein Held verehrt?",
    spur: "Die Stadt hatte eine Universität, die 1811 nach Breslau verlegt wurde.",
    fragen: ["Warum reiste man nach Frankfurt (Oder) (Messe, Universität, Verwandte, Weg nach Osten)?", "Wie reiste man – wie lange dauerte die Fahrt von Berlin, was kostete sie, was war gefährlich?", "Wo übernachtete man?", "Was gab es zu sehen?", "Welchen Ruf hatte die Stadt?"],
    such: ["Postkutsche", "Reisebericht 18. Jahrhundert", "Marienkirche Frankfurt (Oder)"],
  },
  {
    nr: 5, rolle: "Lehrer",
    situation: "Ihr seid Lehrer in Frankfurt (Oder) um 1790.",
    anker: "1777 wurde in Frankfurt (Oder) eine Schule für die Kinder einfacher Soldaten gebaut. Das Gebäude steht noch heute. Was ist heute darin – und wie lernten Kinder dort?",
    spur: "Heinrich von Kleist hatte als Kind einen Hauslehrer, der später Rektor einer Frankfurter Schule wurde.",
    fragen: ["Wer ging zur Schule – Mädchen und Jungen, Arme und Reiche?", "Was wurde gelernt, und wie lange?", "Wer wurde Lehrer? Wie war er ausgebildet, was verdiente er?", "Wie streng ging es zu?", "Welche Schulen gab es (einfache Schule, Lateinschule, Hauslehrer)?"],
    such: ["Generallandschulreglement", "Garnisonschule", "Lateinschule", "Hauslehrer"],
  },
  {
    nr: 6, rolle: "Reiche Familie",
    situation: "Ihr gehört zu einer reichen Kaufmanns- und Unternehmerfamilie in Frankfurt (Oder) um 1790.",
    anker: "Auf Befehl des Königs entstand in Frankfurt (Oder) eine Seidenfabrik; an der Oder wurden über 1.500 Maulbeerbäume gepflanzt. Wer verdiente an solchen Fabriken – und wie lebte eine reiche Unternehmer- oder Kaufmannsfamilie?",
    spur: "1775 weihte die Frankfurter Schützengilde ein eigenes Vereinshaus am anderen Oderufer ein.",
    fragen: ["Woher kam das Geld (Handel, Fabrik, Häuser, Erbe)?", "Wie viele Bedienstete gab es, und was taten sie?", "Wie wurden die Kinder erzogen? Was wurde aus Söhnen, was aus Töchtern?", "Wen durfte man heiraten?", "Was unterschied reiche Bürger vom Adel?"],
    such: ["Seidenbau", "Manufaktur", "Gesinde", "Ständegesellschaft"],
  },
  {
    nr: 7, rolle: "Soldat",
    situation: "Ihr seid einfacher Soldat im Regiment, das in Frankfurt (Oder) stationiert ist, um 1790.",
    anker: "Um 1800 zählte man in Frankfurt (Oder) rund 10.500 Zivilpersonen und über 2.000 „Militärpersonen“. Wer gehörte dazu – und wo wohnten sie?",
    spur: "1759 fand ganz in der Nähe von Frankfurt (Oder) eine große Schlacht statt.",
    fragen: ["Wie wurde man Soldat – freiwillig, geworben, gezwungen?", "Wie sahen Ausbildung und Strafen aus?", "Reichte der Sold zum Leben? Was taten Soldaten, wenn sie keinen Dienst hatten?", "Hatten Soldaten Familie?", "Warum flohen manche – und was passierte dann?"],
    such: ["Kantonsystem", "Freiwächter", "Spießrutenlaufen", "Fahnenflucht"],
  },
  {
    nr: 8, rolle: "Stadtwache am Tor",
    situation: "Ihr arbeitet am Stadttor von Frankfurt (Oder) um 1790.",
    anker: "An den Toren preußischer Städte wurde eine Steuer auf Waren erhoben. Was genau wurde kontrolliert – und wie versuchten Leute, die Steuer zu umgehen?",
    spur: "Frankfurt (Oder) hatte Vorstädte, z. B. die Gubener Vorstadt und die Dammvorstadt. Woher kommen die Namen?",
    fragen: ["Wann wurde das Tor geöffnet und geschlossen?", "Wer durfte hinein, wer nicht?", "Auf welche Waren wurde Steuer erhoben?", "Wie beliebt waren die Leute am Tor?", "Wer passte nachts in der Stadt auf?"],
    such: ["Akzise (darin: Torschreiber)", "Nachtwächter", "Schmuggel", "Stadtmauer Frankfurt (Oder)"],
  },
  {
    nr: 9, rolle: "Arzt",
    situation: "Ihr seid Arzt in Frankfurt (Oder) um 1790.",
    anker: "An der Universität Frankfurt (Oder) konnte man Medizin studieren. Ein Arzt, der hier promovierte und praktizierte, schrieb später eine riesige Enzyklopädie über den Alltag seiner Zeit. Wer war das?",
    spur: "Schon 1668 wurde in Frankfurt (Oder) eine Bluttransfusion versucht – vom Lamm auf einen Menschen.",
    fragen: ["Wer konnte sich einen Arzt leisten – und wer ging zum Bader oder Wundarzt?", "Welche Krankheiten waren besonders gefährlich?", "Wie wurde behandelt?", "Wer half bei Geburten?", "Was wusste man noch nicht?"],
    such: ["Stadtphysikus", "Bader", "Aderlass", "Pocken / Inokulation"],
  },
  {
    nr: 10, rolle: "17-Jähriger",
    situation: "Ihr seid 17 Jahre alt, Frankfurt (Oder) um 1790. Entscheidet: Student, Lehrling oder junger Soldat – oder vergleicht die drei Wege.",
    anker: "1787 schrieben sich zwei Brüder an der Universität Frankfurt (Oder) ein, die später weltberühmt wurden. Wer waren sie, wo wohnten sie – und wie lebten Studenten damals?",
    spur: "Die Universität hatte ein eigenes Gefängnis für Studenten.",
    fragen: ["Wer durfte studieren – und wer nicht?", "Wie sah der Tag eines Lehrlings aus?", "Wann galt man als erwachsen?", "Was machte man in der Freizeit, womit bekam man Ärger?", "Wie sehr bestimmte die Herkunft den Lebensweg?"],
    such: ["Brandenburgische Universität Frankfurt", "Karzer", "Zunft", "Walz"],
  },
];

function karte(r, i) {
  return [
    // Kopf
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W - 1700, 1700], rows: [new TableRow({ children: [
      new TableCell({ children: [p(t("Internetrallye · Frankfurt (Oder) um 1790", { size: 18, color: "DCE3F5" }), { after: 60 }), p(t(r.rolle, { font: "Cambria", size: 40, bold: true, color: "FFFFFF" }), { after: 0, line: 400 })], width: { size: W - 1700, type: WidthType.DXA }, shading: { fill: NAVY, type: ShadingType.CLEAR, color: "auto" }, margins: { top: 100, bottom: 100, left: 200, right: 100 }, borders: { top: none, bottom: none, left: none, right: none }, verticalAlign: VerticalAlign.CENTER }),
      new TableCell({ children: [p(t("Rolle " + r.nr, { size: 22, bold: true, color: NAVY }), { after: 0, align: AlignmentType.CENTER })], width: { size: 1700, type: WidthType.DXA }, shading: { fill: LIGHT2, type: ShadingType.CLEAR, color: "auto" }, borders: { top: none, bottom: none, left: none, right: none }, verticalAlign: VerticalAlign.CENTER }),
    ] })] }),
    p(t(r.situation, { italics: true }), { before: 160, after: 160 }),
    box([
      p([t("Frankfurt-Anker  ", { font: "Cambria", bold: true, size: 26, color: "9A5B00" })], { after: 30 }),
      p(t(r.anker), { after: 70 }),
      p([t("Spur: ", { bold: true, color: "9A5B00" }), t(r.spur)], { after: 30 }),
      p(t("→ Findet heraus, was dahintersteckt.", { size: 21, italics: true, color: MUTED }), { after: 0 }),
    ], GOLDL, GOLD),
    gap(80),
    h("Leitfragen zum Alltag"),
    ...r.fragen.map(bullet),
    p(t("Allgemeine Informationen zu Preußen um 1790 sind erlaubt – kennzeichnet sie mit P.", { size: 21, italics: true, color: MUTED }), { before: 20, after: 100 }),
    h("Suchwörter"),
    p([t(r.such.join("  ·  ")), t("  ·  + mindestens ein eigenes Suchwort", { bold: true, color: NAVY })], { after: 120 }),
    box([
      p(t("Euer Auftrag  ·  Partnerarbeit  ·  40 Minuten", { font: "Cambria", bold: true, size: 26, color: NAVY }), { after: 60 }),
      num("1", "Lest die Rollenkarte und verteilt die Leitfragen."),
      num("2", "Recherchiert den Alltag eurer Figur und geht dem Frankfurt-Anker und der Spur nach."),
      num("3", [t("Recherchiert "), t("mindestens 4 Funde", { bold: true }), t(", davon "), t("mindestens 2 zu Frankfurt (Oder)", { bold: true }), t(". Ein Fund ist eine Information, die ihr selbst gefunden habt – was schon auf der Rollenkarte steht, zählt nicht. "), t("Mindestens 1 Fund", { bold: true }), t(" geht über die Rollenkarte hinaus: eine eigene Frage oder ein eigenes Suchwort.")]),
      num("4", [t("Notiert zu jedem Fund die "), t("Quelle", { bold: true }), t(" und "), t("F", { bold: true }), t(" (gilt für Frankfurt) oder "), t("P", { bold: true }), t(" (allgemein Preußen).")]),
      num("5", [t("Bereitet eine Präsentation vor – die Form wählt ihr, "), t("höchstens 3 Minuten", { bold: true }), t(". Sie enthält: den Alltag eurer Figur · eure Frankfurt-Funde · „Das hat uns überrascht“ · eure Quellen.")]),
      p(t("Fertig? Prüft: 4 Funde, 2 davon zu Frankfurt, 1 über die Rollenkarte hinaus, alle mit Quelle?", { size: 21, italics: true, color: MUTED }), { before: 30, after: 0 }),
    ], LIGHT, NAVY),
    gap(80),
    box([
      p([t("Suchtipps  ", { bold: true, color: NAVY }), t("Immer „Frankfurt (Oder)“ eingeben – sonst landet ihr in Frankfurt am Main. Zeitraum: etwa 1770–1800. Kommt ihr nach 10 Minuten nicht weiter? Holt euch eine Tipp-Karte.", { size: 22 })], { after: 50 }),
      p([t("KI  ", { bold: true, color: RED }), t("darf helfen – für Ideen, Suchwörter und Erklärungen. Aber: Jede Information braucht eine echte Quelle, die ihr selbst geöffnet habt. KI erfindet gern Namen, Zahlen und Ortsdetails, besonders bei kleineren Städten wie Frankfurt (Oder). Was ihr nicht belegen könnt, kommt nicht in die Präsentation.", { size: 22 })], { after: 0 }),
    ], "FFFFFF", RED, { lw: 18 }),
    ...(i < ROLLEN.length - 1 ? [p(t(""), { pb: true, after: 0 })] : []),
  ];
}

const footer = new Footer({ children: [p(t("Deutsch 11 · Einstieg Kleist · Internetrallye „Frankfurt (Oder) um 1790“", { size: 16, color: MUTED }), { align: AlignmentType.RIGHT, after: 0 })] });
const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 24 } } } },
  sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 600, left: 850, right: 850, footer: 300 } } }, footers: { default: footer }, children: ROLLEN.flatMap(karte) }],
});
Packer.toBuffer(doc).then((b) => { fs.mkdirSync("../Internetrallye", { recursive: true }); fs.writeFileSync("../Internetrallye/Rollenkarten_Internetrallye.docx", b); });
