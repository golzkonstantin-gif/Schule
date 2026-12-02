// Tafelskript „Was ist das für ein Mensch?“ – Kleist-Einstieg, Deutsch 11, Do 3.12. (45 Min., Hospitation)
const fs = require("fs");
const D = require("./daten_kleist");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType, AlignmentType, VerticalAlign, PageOrientation, Footer, PageNumber, LineRuleType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", RED = "D9534F", GOLD = "E8A33D", GOLDL = "FDF3E3", GREEN = "2E9E6B", GREENL = "EEF7F1";
const W = 15138; // A4 quer, Ränder 850
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.italics, color: o.color || "000000" });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, keepNext: o.keepNext, pageBreakBefore: o.pb, indent: o.indent, spacing: { before: o.before ?? 0, after: o.after ?? 50, line: o.line ?? 252, lineRule: LineRuleType.AUTO } });
const line = (c = "B9C6E8") => ({ style: BorderStyle.SINGLE, size: 6, color: c });
const all = (b) => ({ top: b, bottom: b, left: b, right: b });
const cell = (children, w, o = {}) => new TableCell({ children: Array.isArray(children) ? children : [children], width: { size: w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: "auto" } : undefined, borders: o.borders || all(line()), verticalAlign: o.valign || VerticalAlign.TOP, margins: { top: 60, bottom: 60, left: 100, right: 100 }, columnSpan: o.span });
const row = (cells) => new TableRow({ children: cells, cantSplit: true });
const hdr = (x, w) => cell(p(t(x, { bold: true, color: "FFFFFF", size: 18 }), { after: 0 }), w, { fill: NAVY });
const H1 = (x, o = {}) => p(t(x, { font: "Cambria", size: 28, bold: true, color: NAVY }), { before: o.before ?? 200, after: 80, keepNext: true, pb: o.pb });
const H2 = (x) => p(t(x, { font: "Cambria", size: 23, bold: true, color: NAVY }), { before: 140, after: 50, keepNext: true });
const bul = (runs) => p([t("•  ", { bold: true, color: NAVY }), ...(Array.isArray(runs) ? runs : [t(runs)])], { indent: { left: 300, hanging: 200 }, after: 30 });
const kv = (rows, kw = 2600) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [kw, W - kw], rows: rows.map(([k, v]) => row([cell(p(t(k, { bold: true, color: NAVY }), { after: 0 }), kw, { fill: LIGHT }), cell(Array.isArray(v) ? v : p(t(v), { after: 0 }), W - kw)])) });
const ansage = (x) => t("„" + x + "“", { italics: true, color: "2B3550" });

// ===== Verlaufsplan =====
const VW = [900, 1500, 3500, 3900, 2400, 2938];
const VERLAUF = [
  ["0–3", "A  Ankommen", "hören zu; Brief liegt umgedreht auf dem Tisch", "Am Montag habe ich euch angekündigt: Ihr lernt jemanden kennen, der 1777 in Frankfurt (Oder) geboren wurde. Heute lernt ihr ihn zuerst nur durch einen Brief kennen.", "Folien 1–2; Seitentafel: Ziel (anonym) und Ablauf", "direkt: Ziel und Ablauf transparent, Anschluss an die Rallye (Neugier)"],
  ["3–6", "V  Vorwissen aktivieren", "überlegen 30 Sek. still, antworten (Stichproben)", "Wie lebte eine Offiziersfamilie in Frankfurt um 1790? Was hat euch bei den Vorträgen überrascht?", "Folie 3; Tafel: Stichworte", "direkt (DI): Vorwissen aktiv wiederholen; Gelenkstelle: „Genau in so eine Familie wurde der Schreiber hineingeboren.“"],
  ["6–11", "I  Informieren: Brief", "lesen allein; Aufgaben 1–4 auf dem AB (verstehen → markieren → charakterisieren → vermuten)", "Dreht das Blatt um. Jetzt arbeitet ihr allein. Die Wortleiste hilft bei schwierigen Wörtern.", "AB „Ein Brief aus dem Jahr 1811“; Folie 4 (Aufgabe + Muster)", "indirekt, aber eng geführt: Textverständnis zuerst (Lehre aus „Vor dem Gesetz“), kurzer Auszug mit Wortleiste"],
  ["11–16", "I  Gespräch, Auflösung, Modell", "nennen Eigenschaften mit Zitat; vermuten die Situation; tragen Verfasser, Empfängerin, Datum ein", "Jede Aussage mit Zitat und Zeile. – (nach der Auflösung) Ihr habt aus fünf Sätzen viel herausgelesen. Stimmt das Bild? – Ich zeige euch, wie ihr euren Satz formuliert.", "Folien 5–7; Tafel links „Im Brief“", "direkt: Stichproben statt Freiwilliger; sachliche Auflösung; Modellieren mit lautem Denken (DI: Ich-Phase)"],
  ["16–29", "V  Verarbeiten: Mini-Rallye", "recherchieren zu zweit eine Station; jeder schreibt 2–3 Sätze ins Heft (Fakt + Quelle + „Das zeigt, dass …“)", "Jetzt arbeitet ihr zu zweit. Prüft unsere Vermutung an Kleists Leben. Jeder schreibt seine eigenen Sätze. – (nach 8 Min.) Noch 5 Minuten – jetzt schreiben.", "Stationskarten 1–4 (A5); Tablets; Folie 8", "indirekt (Ihr-Phase): Partnerarbeit begründet (Recherche, Quellen gegenseitig prüfen); eigenes Produkt je Schüler gegen Leerlauf"],
  ["29–38", "A  Auswerten: Sicherung", "je Station liest ein Paar vor, die anderen ergänzen; alle ergänzen ihre Sätze mit Grün", "Bestätigt sich unser Eindruck? Hört zu und ergänzt eure Sätze mit Grün.", "Folie 9; Tafel rechts „In seinem Leben“", "Wir-Phase: Abgleich Vermutung – Fakten (Vorher-Nachher); * Selbstbild und Fakten"],
  ["38–44", "A  Zielcheck", "schreiben allein einen Satz mit Zitat und Lebensbeleg; vergleichen mit der Lösungsfolie, verbessern mit Grün", "Jetzt arbeitet ihr allein. Tablets zu. – Vergleicht und verbessert mit Grün.", "Folien 10–11; Heft", "Überprüfbarkeit: jeder zeigt das Ziel; Lösungsfolie statt nur Partnercheck"],
  ["*44–45", "Ausblick", "hören zu", "Kleist schrieb eine Erzählung über einen Mann, dessen Rechtsgefühl ihn zum Äußersten treibt.", "Folie 12", "Brücke zu „Michael Kohlhaas“ (entfällt bei Zeitnot)"],
];
const verlaufTab = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: VW, rows: [
  row([hdr("Zeit", VW[0]), hdr("Phase (AVIVA)", VW[1]), hdr("Was die Klasse tut", VW[2]), hdr("Ansage (wörtlich)", VW[3]), hdr("Tafel / Medien", VW[4]), hdr("Warum (direkt / indirekt)", VW[5])]),
  ...VERLAUF.map(([z, ph, kl, an, me, wa], i) => row([
    cell(p(t(z, { bold: true, color: NAVY }), { after: 0 }), VW[0], { fill: LIGHT }),
    cell(p(t(ph, { bold: true, color: RED }), { after: 0 }), VW[1], { fill: LIGHT }),
    cell(p(t(kl), { after: 0 }), VW[2]), cell(p(ansage(an), { after: 0 }), VW[3]),
    cell(p(t(me, { color: MUTED }), { after: 0 }), VW[4]), cell(p(t(wa, { size: 18 }), { after: 0 }), VW[5]),
  ])),
] });

// ===== Tafelbild =====
const TW = [Math.floor(W / 2), W - Math.floor(W / 2)];
const tafel = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: TW, rows: [
  row([cell(p(t("Was ist das für ein Mensch? – Heinrich von Kleist (1777–1811)", { font: "Cambria", bold: true, size: 24, color: NAVY }), { after: 0, align: AlignmentType.CENTER }), W, { span: 2, fill: LIGHT2 })]),
  row([cell(p(t("Im Brief (10.11.1811)", { bold: true, color: NAVY }), { after: 0 }), TW[0], { fill: LIGHT }), cell(p(t("In seinem Leben", { bold: true, color: GREEN }), { after: 0 }), TW[1], { fill: GREENL })]),
  row([
    cell(D.EH_BRIEF.map(([zit, eig, st]) => p([t(zit + " (" + D.Z(st) + ") "), t("→ " + eig, { bold: true })], { after: 40 })).concat([p([t("Situation: ", { bold: true }), t("Abschiedsbrief – „lieber zehnmal den Tod erleiden“ (" + D.Z("lieber zehnmal den Tod") + ")")], { after: 0 })]), TW[0]),
    cell(D.STATIONEN.map((s) => p([t(s.nr + " " + s.titel + ": ", { bold: true }), t("→ " + s.zeigt)], { after: 40 })), TW[1]),
  ]),
  row([cell(p([t("Kleist war ein Mensch, der …", { bold: true, italics: true }), t("   (Zielcheck im Heft)", { color: MUTED })], { after: 0 }), W, { span: 2 })]),
] });

// ===== Erwartungshorizont Brief =====
const EW = [4200, 1400, W - 5600];
const ehBrief = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: EW, rows: [
  row([hdr("Stelle im Brief", EW[0]), hdr("Zeile", EW[1]), hdr("Eigenschaft / Deutung", EW[2])]),
  ...D.EH_BRIEF.map(([zit, eig, st]) => row([cell(p(t(zit), { after: 0 }), EW[0]), cell(p(t(D.Z(st)), { after: 0 }), EW[1]), cell(p(t(eig), { after: 0 }), EW[2])])),
] });

// ===== Erwartungshorizont Stationen =====
const SW = [2800, 7600, W - 10400];
const ehStat = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: SW, rows: [
  row([hdr("Station", SW[0]), hdr("Erwartete Fakten (geprüft: Wikipedia „Heinrich von Kleist“ u. a.)", SW[1]), hdr("„Das zeigt, dass …“ · Bezug zum Brief", SW[2])]),
  ...D.STATIONEN.map((s) => row([
    cell([p(t(s.nr + " " + s.titel, { bold: true, color: NAVY }), { after: 30 }), p(t("Paare: " + D.VERTEILUNG[s.nr], { color: MUTED, size: 18 }), { after: 0 })], SW[0], { fill: LIGHT }),
    cell(s.eh.map((x) => bul(x)), SW[1]),
    cell([p([t("zeigt: ", { bold: true }), t(s.zeigt)], { after: 40 }), p([t("Brief: ", { bold: true }), t(s.brief)], { after: 0 })], SW[2]),
  ])),
] });

// ===== Reflexion =====
const REFL_AVIVA = [
  ["Ankommen", "Ziel als „Ich kann …“ (zunächst anonym) und Ablauf auf Folie und Seitentafel; Anschluss an die Ankündigung vom Montag."],
  ["Vorwissen", "Rallye-Wissen (Offiziersfamilie, Stände) aktiv abgefragt – erst still überlegen, dann Stichproben."],
  ["Informieren", "Kurzer Auszug (16 Zeilen) mit Wortleiste; erst verstehen (Aufgabe 1), dann deuten. Modell vor dem Schreiben (lautes Denken)."],
  ["Verarbeiten", "Eine Station pro Paar, ein Produkt pro Schüler; Aufgabe + Muster auf Karte und Folie."],
  ["Auswerten", "Sicherung als Abgleich Vermutung – Fakten; Zielcheck allein mit Lösungsfolie; wird nie gestrichen (Stern nur bei Ausblick und Perspektivfrage)."],
];
const REFL_DI = [
  ["Ziel und Relevanz", "Ziel genannt, nicht erraten; Relevanz über die Person (Frankfurter, nächste Lektüre)."],
  ["Ich – Wir – Ihr", "Ich: Modellsatz laut gedacht (Folie 7). Wir: Gespräch zum Brief, Sicherung. Ihr: Rallye und Zielcheck allein."],
  ["Rückmeldung", "Stichproben im Gespräch; Hefte beim Herumgehen; Lösungsfolie im Zielcheck; Lücken werden am Montag aufgegriffen."],
  ["Klarheit", "Gleiche Satzstruktur in Modell, Rallye und Zielcheck; feste Ansagen bei jedem Wechsel; Aufgaben mit Operator."],
];

const doc = new Document({
  styles: { default: { document: { run: { font: "Calibri", size: 20 } } } },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838, orientation: PageOrientation.LANDSCAPE }, margin: { top: 650, bottom: 550, left: 850, right: 850, footer: 300 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ font: "Calibri", size: 16, color: MUTED, children: ["Tafelskript · Kleist-Einstieg · Deutsch 11 · Seite ", PageNumber.CURRENT] })] })] }) },
    children: [
      p(t("Tafelskript: „Was ist das für ein Mensch?“ – Erste Begegnung mit Heinrich von Kleist", { font: "Cambria", size: 34, bold: true, color: NAVY }), { after: 20 }),
      p(t("Deutsch 11 · Do 3.12. · Einzelstunde (45 Min.) · Hospitation · Planungsmodell AVIVA", { color: MUTED, size: 19 }), { after: 120 }),
      kv([
        ["Ziel (Schülersatz)", [p(t(D.ZIEL, { bold: true }), { after: 20 }), p(t("Zu Beginn anonym: " + D.ZIEL_ANONYM, { color: MUTED, size: 18 }), { after: 0 })]],
        ["Stundenziel (Entwurf)", "Die SuS charakterisieren Heinrich von Kleist, indem sie aus einem Briefauszug Eigenschaften des Schreibers ableiten, diese als Vermutung formulieren und an recherchierten Lebensstationen überprüfen."],
        ["Teilziele", [bul("Die SuS leiten aus dem Briefauszug Eigenschaften des Schreibers ab und belegen sie mit einem Zitat."), bul("Die SuS überprüfen ihre Vermutung an einer recherchierten Lebensstation und geben die Quelle an."), bul("Die SuS formulieren eine begründete Aussage über Kleist mit Zitat und Lebensbeleg (Zielcheck).")]],
        ["Prüfaufgabe", "Zielcheck: ein Satz „Kleist war ein Mensch, der …“ mit Zitat (Zeile) und Fakt aus seinem Leben."],
        ["Mindestziel", "Brief bearbeitet, eine Station pro Paar, Sicherung von mindestens drei Stationen, Zielcheck. Mit * : vierte Station in der Sicherung, Perspektivfrage, Ausblick."],
        ["Beitrag zur Reihe", "Einstieg in die Kohlhaas-Einheit: Kleist als Person (Herkunft aus Frankfurt, Anschluss an die Rallye „Frankfurt (Oder) um 1790“); Rechts- und Ehrgefühl, Kompromisslosigkeit und Scheitern bereiten die Lektüre vor."],
        ["Material", "AB „Ein Brief aus dem Jahr 1811“ (22×, umgedreht auf den Tischen) · Stationskarten 1–4 (A5; St. 1, 3, 4 je 3×, St. 2 2×) · Tablets · Präsentation (12 Folien, 27 pt) · Seitentafel: Ziel (anonym), Ablauf"],
      ]),
      H1("Verlaufsplan"),
      verlaufTab,
      H1("Tafelbild (Endstand)", { pb: true, before: 0 }),
      tafel,
      p(t("Linke Spalte entsteht im Gespräch nach dem Brief, rechte Spalte in der Sicherung. Die Klasse übernimmt das Tafelbild nicht – die eigenen Sätze im Heft halten den Inhalt fest.", { color: MUTED, italics: true, size: 18 }), { before: 60 }),
      H1("Erwartungshorizont: Brief"),
      ehBrief,
      H2("Aufgaben 1 und 4 – mögliche Antworten"),
      bul([t("1: ", { bold: true }), t("Dem Schreiber geht es sehr schlecht: Er fühlt sich verletzt, von seiner Familie nicht anerkannt und wertlos.")]),
      bul([t("4: ", { bold: true }), t("Ich vermute, dass es ein Abschiedsbrief ist, weil er schreibt, er wolle „lieber zehnmal den Tod erleiden“ (" + D.Z("lieber zehnmal den Tod") + "). Auch möglich: Er schreibt in einer tiefen Krise nach einem Streit mit der Familie (Mittagstafel in Frankfurt, " + D.Z("Mittagstafel") + ").")]),
      H1("Erwartungshorizont: Stationen", { pb: true, before: 0 }),
      ehStat,
      H2("Zielcheck – Musterlösung (Folie 11)"),
      p(t(D.ZIELCHECK_LOESUNG, { italics: true }), { after: 40 }),
      p(t("Andere Eigenschaften sind richtig, wenn Zitat und Lebensbeleg dazu passen. Das Modellzitat „Seele so wund“ zählt im Zielcheck nicht.", { color: MUTED, size: 18 }), { after: 0 }),
      H1("Umgang mit dem Thema Suizid"),
      bul("Die Klasse darf selbst vermuten, dass es ein Abschiedsbrief ist (Entscheidung der Lehrkraft). Aufgelöst wird sachlich und knapp: „Elf Tage später nahm er sich am Kleinen Wannsee das Leben.“ Keine Details zum Hergang, keine Romantisierung („Tod als Ausweg“)."),
      bul("Schwerpunkt bleibt die Leitfrage: Was für ein Mensch – und wie kam es zu dieser Lage? Die Stationen erklären Unruhe, Krise, politische Enttäuschung und fehlende Anerkennung."),
      bul("Bei Betroffenheit: Gesprächsangebot nach der Stunde, Schulsozialarbeit; Telefonseelsorge 0800 111 0 111 oder 0800 111 0 222 (anonym, rund um die Uhr)."),
      H1("Reserve und Zeit"),
      bul("Zeitnot in der Rallye: Sicherung nur Stationen 1, 2 und 4; Perspektivfrage und Ausblick entfallen. Der Zielcheck wird nie gestrichen."),
      bul("WLAN fällt aus: Die Stationskarten nennen die Startartikel; ausgedruckte Wikipedia-Abschnitte als Notfall bereithalten (ggf. selbst drucken)."),
      bul("Brief dauert länger: Aufgabe 4 darf unvollständig bleiben, sie wird im Gespräch geklärt."),
      H1("Umsetzung der Erkenntnisse zur Unterrichtsverbesserung", { pb: true, before: 0 }),
      H2("Nach AVIVA"),
      kv(REFL_AVIVA, 2200),
      H2("Nach Direkter Instruktion"),
      kv(REFL_DI, 2200),
      H2("Bezug zu den Lücken in Deutsch 11 (Reflexionslog)"),
      bul([t("Zeitmanagement: ", { bold: true }), t("weniger Stoff (kurzer Auszug, eine Station pro Paar, 4 statt 5 Stationen), Mindestziel und Stern-Phasen festgelegt.")]),
      bul([t("Überprüfbarer Lernzuwachs: ", { bold: true }), t("Zielcheck mit Lösungsfolie statt mündlichem Rückblick; Vorher-Nachher über Vermutung und Fakten.")]),
      bul([t("Textschwierigkeit und Kontext: ", { bold: true }), t("Wortleiste, Aufgabe 1 sichert das Verständnis; Kontext (Frankfurt um 1790) aus der Rallye vorhanden.")]),
      bul([t("Arbeitsaufträge ohne Dopplungen: ", { bold: true }), t("Brief → Eigenschaften (ableiten), Rallye → Belege (prüfen), Zielcheck → verbinden.")]),
      bul([t("Partnerarbeit: ", { bold: true }), t("nur in der Recherche, mit eigenem Produkt für jeden Schüler.")]),
      H2("Differenzierung"),
      bul("Stationen nach Schwierigkeit verteilt: Station 2 (Kant-Krise, abstrakt) an zwei leistungsstarke Paare; Station 1 ist am zugänglichsten."),
      bul("Wortleiste und Satzmuster als Hilfe für alle; das Satzmuster („der …, dass …“) übt zugleich das Komma vor Nebensätzen (Baustelle der Klasse)."),
      bul("Erweiterung für Schnelle: Quellenkritik an Station 2 (Begriff „Kant-Krise“ umstritten) und die Perspektivfrage (*)."),
      H2("Beobachtungsschwerpunkte für die Rückmeldung"),
      bul("Reicht die Zeit für Brief und Rallye? Wird der Zielcheck erreicht?"),
      bul("Verstehen die SuS den Brief mit der Wortleiste (Aufgabe 1)?"),
      bul("Arbeiten die Paare in der Rallye oder wird gequatscht? Schreibt jeder selbst?"),
      bul("Gelingt der Satz „Das zeigt, dass …“ nach dem Modell ohne weitere Hilfe – mit Komma?"),
      bul("Wie reagiert die Klasse auf die Auflösung (Thema Suizid)?"),
      p(t("Hinweis: Der Briefwortlaut folgt der Vorlage der Lehrkraft (gekürzt mit […]). Vor dem Einsatz mit einer Werkausgabe abgleichen. Fakten der Stationen geprüft am Wikipedia-Artikel „Heinrich von Kleist“ (Stand 2.12.); das Bündnis Preußens mit Frankreich (Anfang 1812) ist nicht eigens geprüft.", { color: MUTED, size: 17, italics: true }), { before: 160, after: 0 }),
    ],
  }],
});
Packer.toBuffer(doc).then((b) => fs.writeFileSync("../Kleist_Einstieg/Tafelskript_Kleist_Einstieg.docx", b));
