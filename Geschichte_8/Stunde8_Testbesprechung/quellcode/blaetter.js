const { C, W, t, p, cell, table, kopf, save, lines, NB, bx } = require("./lib.js");
const { Paragraph } = require("docx");
// Text mit **fett rot** für Verbindungswörter
const rich = (s, o = {}) => s.split(/(\*\*[^*]+\*\*)/).filter(Boolean).map((x) => /^\*\*/.test(x) ? t(x.slice(2, -2), { size: o.size || 20, bold: true, color: C.RED }) : t(x, { size: o.size || 20, color: o.color }));
const arrow = () => cell(p(t("→", { size: 30, bold: true, color: C.PET }), { align: "center", after: 0 }), 260, { b: NB, va: "center", ml: 0 });
const KW = [2480, 260, 2480, 260, 2480, 260, 2480];
const labels = [["1 Grund", "D6E4F5"], ["2 Auslöser", "FCEBC9"], ["3 Handlung", "F7DCDC"], ["4 Folge", "DDF0E4"]];
const kette = (inhalt, fragen, nl) => {
  const cs = [];
  labels.forEach(([lab, fill], i) => {
    const kids = [p(t(lab, { bold: true, size: 20, color: C.NAVY }), { after: 30 })];
    if (fragen) kids.push(p(t(fragen[i], { italics: true, size: 17, color: C.MUTED }), { after: 20 }));
    if (inhalt) kids.push(p(rich(inhalt[i], { size: 18 }), { after: 0 })); else kids.push(...lines(nl || 3, 17));
    cs.push(cell(kids, 2480, { fill, va: "top" })); if (i < 3) cs.push(arrow());
  });
  return table(KW, [cs]);
};
(async () => {
  // ---------- Blatt 1: Zusammenhänge darstellen ----------
  const a = [...kopf("Zusammenhänge darstellen", "Wie aus „weil die Bürger unzufrieden waren“ eine richtige Erklärung wird · zum Einkleben und Üben")];
  a.push(table([W], [[cell([
    p([t("Kernsatz: ", { bold: true, color: C.RED, size: 22 }), t("Ein Zusammenhang hat einen Grund und eine Folge. Ich frage: Warum? Und: Was kam dabei heraus? Beides verbinde ich mit weil, deshalb oder dadurch.", { bold: true, size: 22 })], { after: 50 }),
    p([t("Beispiel: ", { bold: true, size: 20 }), ...rich("Die Pariser stürmten die Bastille, **weil** sie Waffen gegen die Soldaten des Königs brauchten. **Dadurch** gab der König nach.")], { after: 40 }),
    p([t("Test: ", { bold: true, size: 20 }), t("Kann ich hinter meinem Satz noch „Warum?“ fragen? Dann fehlt ein Glied. „Unzufrieden“ ist ein Gefühl, kein Grund.", { size: 20 })], { after: 0 }),
  ], W, { b: bx(C.RED, 14), fill: C.REDL, m: 100 })]]));
  a.push(p(t("Modell: Der Sturm auf die Bastille (14. Juli 1789)", { font: "Cambria", bold: true, size: 24, color: C.NAVY }), { before: 100, after: 50 }));
  a.push(kette(["Brot war teuer, die Menschen in Paris waren wütend auf die Macht des Königs.", "Der König entließ einen beliebten Minister und ließ Soldaten um Paris ziehen. Die Pariser fürchteten einen Angriff.", "Die Pariser suchten Waffen und Pulver und stürmten die Bastille.", "Die Festung fiel. Der König zog die Soldaten ab und gab nach."]));
  a.push(p(rich("Mustersatz: Weil das Brot teuer war und der König Soldaten um Paris zog, brauchten die Pariser Waffen. **Deshalb** stürmten sie die Bastille. **Dadurch** gab der König nach.", { size: 19 }), { before: 40, after: 60 }));
  a.push(p(t("Übung 1 (mit Hilfe): Der Ballhausschwur (20. Juni 1789)", { font: "Cambria", bold: true, size: 24, color: C.NAVY }), { before: 80, after: 50 }));
  a.push(kette(null, ["Was hatte der Dritte Stand am 17. Juni getan?", "Wie reagierte der König?", "Wohin gingen die Abgeordneten, was schworen sie?", "Was konnte der König nicht erreichen?"], 4));
  a.push(p(t("Übung 2 (allein): Warum verzichteten Klerus und Adel am 4. August auf ihre Vorrechte?", { font: "Cambria", bold: true, size: 24, color: C.NAVY }), { before: 110, after: 50 }));
  a.push(table([W], [[cell([p(t("Schreibe zwei bis drei Sätze und verbinde Grund und Folge.", { italics: true, size: 19, color: C.MUTED }), { after: 10 }), ...lines(3, 85)], W, { fill: C.L1, m: 90 })]]));
  a.push(p(t("Satzanfänge", { bold: true, size: 20, color: C.PET }), { before: 90, after: 30 }));
  a.push(table([W / 3, W / 3, W / 3].map((x) => Math.floor(x)).concat([]).slice(0, 3).map((x, i) => i === 2 ? W - 2 * Math.floor(W / 3) : x), [[
    cell([p(t("Grund nennen", { bold: true, size: 18, color: C.MUTED }), { after: 20 }), p(t("… , weil …", { size: 20 }), { after: 10 }), p(t("Der Grund war, dass …", { size: 20 }), { after: 10 }), p(t("Als … , reagierte …", { size: 20 }), { after: 0 })], Math.floor(W / 3), { fill: "D6E4F5" }),
    cell([p(t("Folge verbinden", { bold: true, size: 18, color: C.MUTED }), { after: 20 }), p(t("Deshalb …", { size: 20 }), { after: 10 }), p(t("Dadurch …", { size: 20 }), { after: 10 }), p(t("Das führte dazu, dass …", { size: 20 }), { after: 0 })], Math.floor(W / 3), { fill: "DDF0E4" }),
    cell([p(t("Reihenfolge zeigen", { bold: true, size: 18, color: C.MUTED }), { after: 20 }), p(t("Zuerst … , danach …", { size: 20 }), { after: 10 }), p(t("Nachdem … , …", { size: 20 }), { after: 10 }), p(t("Am Ende …", { size: 20 }), { after: 0 })], W - 2 * Math.floor(W / 3), { fill: "FCEBC9" }),
  ]]));
  await save("AB_Zusammenhaenge_darstellen_Stunde8_8C.docx", a, "Zusammenhänge darstellen");

  // ---------- Blatt 2: Übersicht Test 1 und Test 2 ----------
  const rowsT1 = [
    ["1", "Daten zuordnen", "Zeitstrahl immer wieder: 5. Mai, 20. Juni, 14. Juli, 4. August, 26. August", "16.10. bis 27.11."],
    ["2", "Vorgeschichte: wahr oder falsch", "Zeitleiste bis zum 5. Mai, Krieg in Amerika und Schulden, Zahlen und Abstimmung nach Ständen und nach Köpfen, Übersicht Vorgeschichte (Schnipsel legen)", "16.10. und 27.11."],
    ["3", "Bastille und Ballhausschwur", "Dritter Stand erklärt sich zur Nationalversammlung, Ballhausschwur, Bastille als Partnerpuzzle: Ursachen und Reihenfolge", "06.11. und 20.11."],
    ["4", "Verzicht auf die Vorrechte und Menschenrechte", "Arbeitsblatt zu den Artikeln 1, 2, 3, 4, 6, 10 und 11; Ende der Vorrechte am 4. August", "13.11."],
    ["5", "Die Verfassung von 1791", "Merksatz konstitutionelle Monarchie, Schaubild, Aktiv- und Passivbürger", "27.11."],
  ];
  const b = [...kopf("Test 1 zurück, Test 2 voraus", "Alles im Test war Unterrichtsgegenstand · zum Einkleben")];
  b.push(p(t("Test 1: Wo hatten wir das im Unterricht?", { font: "Cambria", bold: true, size: 26, color: C.NAVY }), { after: 50 }));
  rowsT1.forEach(([n, ti, was, wann], i) => b.push(table([700, 2900, 5200, 1900], [[
    cell(p(t(n, { font: "Cambria", bold: true, size: 30, color: "FFFFFF" }), { align: "center", after: 0 }), 700, { fill: C.PET, va: "center", b: NB }),
    cell(p(t(ti, { bold: true, size: 20 }), { after: 0 }), 2900, { fill: i % 2 ? "FFFFFF" : C.L1, va: "center", b: NB }),
    cell(p(t(was, { size: 18 }), { after: 0 }), 5200, { fill: i % 2 ? "FFFFFF" : C.L1, va: "center", b: NB }),
    cell(p(t(wann, { size: 18, bold: true, color: C.MUTED }), { after: 0, align: "right" }), 1900, { fill: i % 2 ? "FFFFFF" : C.L1, va: "center", b: NB }),
  ]])));
  b.push(p(t("Test 2: Das kommt dran (Termin im Januar, wird angesagt)", { font: "Cambria", bold: true, size: 26, color: C.NAVY }), { before: 150, after: 50 }));
  const th = [["Von der Verfassung bis Robespierre", "Flucht und Verrat des Königs, Krieg, Republik, Hinrichtung des Königs. Dein Zeitstrahl und dein Brief helfen dir."], ["Jakobinerherrschaft und Terror", "Warum der Terror begann, was er bedeutete und warum er gegen die Menschenrechte von 1789 verstieß."], ["Ende der Revolution und Napoleon", "Wie die Revolution endete und wie Napoleon aufstieg."]];
  th.forEach(([a1, b1], i) => b.push(table([700, 3600, 6400], [[cell(p(t(String(7 + i), { font: "Cambria", bold: true, size: 26, color: "FFFFFF" }), { align: "center", after: 0 }), 700, { fill: C.NAVY, va: "center", b: NB }), cell(p(t(a1, { bold: true, size: 20 }), { after: 0 }), 3600, { fill: i % 2 ? "FFFFFF" : C.L1, va: "center", b: NB }), cell(p(t(b1, { size: 18 }), { after: 0 }), 6400, { fill: i % 2 ? "FFFFFF" : C.L1, va: "center", b: NB })]])));
  b.push(p(t("Daran erkennst du die Aufgaben:", { bold: true, size: 20, color: C.PET }), { before: 100, after: 30 }));
  [["Daten sind vorgegeben.", "Du musst sie nur richtig zuordnen."], ["Zusammenhänge darstellen.", "Grund und Folge, verbunden mit weil, deshalb oder dadurch."], ["Sachurteil.", "Was wollten die Menschen, und was ist herausgekommen? Nenne einen Beleg."], ["Werturteil.", "Beurteile nach einem Maßstab, den du nennst und begründest."]].forEach(([x, y]) => b.push(p([t("☐ ", { size: 20 }), t(x + " ", { bold: true, size: 20 }), t(y, { size: 20 })], { after: 25, indent: { left: 200 } })));
  b.push(p(t("So bereitest du dich vor: Zeitstrahl durchlesen, zu jedem Ereignis einen Satz mit „weil“ oder „deshalb“ sagen, dem Partner vorlesen.", { italics: true, size: 19, color: C.MUTED }), { before: 70, after: 0 }));
  await save("Uebersicht_Test1_Test2_Stunde8_8C.docx", b, "Test 1 zurück, Test 2 voraus");

  // ---------- Blatt 3: Lösungen Test 1 ----------
  const L = [
    ["1 Daten", "a) 14. Juli 1789 · b) 4. August 1789 · c) 5. Mai 1789 · d) 20. Juni 1789 · e) 26. August 1789", "a) 20. Juni 1789 · b) 26. August 1789 · c) 14. Juli 1789 · d) 5. Mai 1789 · e) 4. August 1789"],
    ["2 Wahr oder falsch", "a) wahr · b) falsch: Der Plan scheiterte, Adel und Klerus wollten keine Steuern zahlen. · c) falsch: Seit 1614 hatten sie nicht mehr getagt. · d) wahr", "a) wahr · b) falsch: Der Staat hatte hohe Schulden, der Bankrott drohte. · c) wahr · d) falsch: 580 sind mehr als 290 plus 270: Nach Köpfen hätte der Dritte Stand die Mehrheit."],
    ["3a Ablauf", "Die Pariser stürmen die Bastille, um Waffen und Pulver zu holen. Die Festung fällt, es gibt Tote.", "Der König lässt den Saal sperren. Die Abgeordneten weichen ins Ballhaus aus und schwören, nicht auseinanderzugehen, bis es eine Verfassung gibt."],
    ["3b Ursachen (weil, deshalb)", "Weil das Brot teuer war und die Pariser Angst vor den Soldaten um Paris hatten, brauchten sie Waffen. Deshalb stürmten sie die Bastille.", "Weil sich der Dritte Stand zur Nationalversammlung erklärt hatte und der König das nicht anerkannte, ließ er den Saal sperren. Deshalb wichen die Abgeordneten ins Ballhaus aus."],
    ["3c Sachurteil", "Ziel: sich vor den Soldaten schützen, ein Zeichen setzen. Beleg: Der König zog die Soldaten ab und gab nach. Das Ziel wurde erreicht.", "Ziel: zusammenbleiben und eine Verfassung schaffen. Beleg: Der König konnte die Versammlung nicht auflösen, sie arbeitete weiter."],
    ["4 Menschenrechte", "a) Die Herrschaft geht vom Volk aus. b) Volkssouveränität. c) Vorher bestimmte der König allein. d) Klerus und Adel gaben nach, weil sie Angst vor weiteren Aufständen hatten, nicht freiwillig.", "a) Jeder darf frei seine Meinung sagen und drucken. b) Meinungsfreiheit. c) Vorher kontrollierte der König, was gedruckt wurde (Zensur). d) wie bei A."],
    ["5 Verfassung", "Nationalversammlung · Verfassung · begrenzt · konstitutionelle", "Nationalversammlung · Verfassung · begrenzt · konstitutionelle"],
    ["Zusatz", "Nur etwa 4,3 von 26 Millionen durften wählen (Aktivbürger). Frauen und arme Männer waren ausgeschlossen.", "wie bei A"],
  ];
  const c = [...kopf("Lösungen zum Test 1", "Gruppe A und Gruppe B · Verbessere mit Grün und vergleiche mit deinen Antworten", true)];
  c.push(table([2000, 4350, 4350], [[cell(p(t("Aufgabe", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 2000, { fill: C.PET }), cell(p(t("Gruppe A", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 4350, { fill: C.PET }), cell(p(t("Gruppe B", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 4350, { fill: C.PET })],
    ...L.map(([x, y, z], i) => [cell(p(t(x, { bold: true, size: 18 }), { after: 0 }), 2000, { fill: i % 2 ? undefined : C.L1 }), cell(p(t(y, { size: 18 }), { after: 0 }), 4350, { fill: i % 2 ? undefined : C.L1 }), cell(p(t(z, { size: 18 }), { after: 0 }), 4350, { fill: i % 2 ? undefined : C.L1 })])]));
  c.push(p(t("Formulierungen dürfen abweichen, wichtig ist der Inhalt. Aufgabe 3b und 4d: Achte darauf, dass Grund und Folge mit weil oder deshalb verbunden sind.", { italics: true, size: 18, color: C.MUTED }), { before: 70, after: 0 }));
  await save("Loesungen_Test1_fuer_Klasse_Stunde8_8C.docx", c, "Lösungen Test 1");

  // ---------- Lehrkraft: Vortragsthemen ----------
  const V = [
    ["Olympe de Gouges: Auch Frauen haben Rechte", "Warum schrieb sie 1791 eine eigene Erklärung, und was ist daraus geworden?", "Menschenrechte, Wahlrecht 1791 (Stunde 4, 5)"],
    ["Haiti: Menschenrechte für alle?", "Was bedeutete die Erklärung von 1789 für Sklaven in den Kolonien?", "Menschenrechte (Stunde 4), Werturteil"],
    ["Die Marseillaise: Vom Marschlied zur Hymne", "Warum singen Soldaten und Bürger dieses Lied, und was sagt der Text?", "Krieg 1792, Symbole der Revolution"],
    ["Sansculotten: Handwerker, die Paris bewegten", "Wer waren sie, was wollten sie, wie wirkten sie auf die Politik?", "Brief (Stunde 7), Terror (Stunde 8)"],
    ["Marie Antoinette: Königin im Visier", "Warum wurde sie zur Feindin der Revolution, und wie endete ihr Weg?", "Flucht, Krieg, Hinrichtung (Stunde 7)"],
    ["Die Schreckensherrschaft: Rettung oder Verrat der Revolution?", "Wie funktionierte der Terror 1793 und 1794, und wie beurteilst du ihn nach einem Maßstab deiner Wahl?", "Terror (Stunde 8), Menschenrechte, Werturteil"],
    ["Die Guillotine: Erfindung und Einsatz", "Warum wurde sie erfunden, und wie wurde sie zum Symbol des Terrors?", "Terror (Stunde 8); beschreiben, nicht gutheißen"],
    ["Danton und Robespierre: Zwei Revolutionäre, ein Streit", "Was trennte sie, und warum musste Danton sterben?", "Terror (Stunde 8)"],
    ["Napoleon: Vom Offizier zum Kaiser", "Wie nutzte er die Lage nach der Revolution?", "Ende der Revolution (Stunde 9)"],
  ];
  const v = [p(t("Vorschläge für Vortragsthemen · Geschichte 8C · Lehrkraft", { size: 17, bold: true, color: C.MUTED }), { after: 10 }), p(t("Vortrag zu zweit oder zu dritt", { font: "Cambria", size: 36, bold: true, color: C.PET }), { after: 60 })];
  v.push(table([3700, 4200, 2800], [[cell(p(t("Thema", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 3700, { fill: C.PET }), cell(p(t("Leitfrage", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 4200, { fill: C.PET }), cell(p(t("Bezug zur Reihe", { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), 2800, { fill: C.PET })],
    ...V.map(([a1, b1, c1], i) => [cell(p(t(a1, { bold: true, size: 19 }), { after: 0 }), 3700, { fill: i % 2 ? undefined : C.L1 }), cell(p(t(b1, { size: 18 }), { after: 0 }), 4200, { fill: i % 2 ? undefined : C.L1 }), cell(p(t(c1, { size: 18, color: C.MUTED }), { after: 0 }), 2800, { fill: i % 2 ? undefined : C.L1 })])]));
  v.push(p(t("Vorschlag zur Bewertung (Raster mit drei „Ich kann …“-Stufen, vor dem Vortrag vorstellen, keine Selbsteinschätzung)", { font: "Cambria", bold: true, size: 24, color: C.NAVY }), { before: 140, after: 50 }));
  [["Stufe 1", "Ich kann die wichtigsten Fakten zu meinem Thema ordnen und vortragen."], ["Stufe 2", "Ich kann zusätzlich Zusammenhänge darstellen: Grund und Folge, verbunden mit weil, deshalb, dadurch."], ["Stufe 3", "Ich kann zusätzlich erklären, welche Bedeutung mein Thema für die Revolution hat (Beispiel: Was änderte sich dadurch?)."]].forEach(([a1, b1], i) => v.push(table([1400, 9300], [[cell(p(t(a1, { bold: true, size: 20, color: "FFFFFF" }), { after: 0 }), 1400, { fill: [C.PET, C.NAVY, C.RED][i], b: NB }), cell(p(t(b1, { size: 20 }), { after: 0 }), 9300, { fill: C.L1, b: NB })]])));
  v.push(p(t("Hinweise", { font: "Cambria", bold: true, size: 24, color: C.NAVY }), { before: 140, after: 40 }));
  ["Acht der neun Themen stehen auf der Folie 16 (Vorschlag, die Lehrkraft entscheidet, Folie kann angepasst werden); Napoleon als Reserve, weil Stunde 9 noch aussteht. Schreckensherrschaft und Guillotine sind eng verwandt: entweder zwei Gruppen (Gesamtbild und Symbol) oder ein Thema.", "Länge, Termin und Medien (Plakat, Folie, Kurzvortrag) legt die Lehrkraft fest. Vorschlag: 6 bis 8 Minuten, Termine nach den Weihnachtsferien, Quellen angeben, Lehrbuch S. 110 bis 129 als Einstieg.", "Der Redeanteil soll ausgeglichen sein (jede Person etwa gleich lang); das steht in der Handreichung und gehört zur Vortragsweise.", "Das Raster greift die Diagnose des Tests auf: Zusammenhänge darstellen ist Stufe 2.", "Prüfen, welche Themen zur Zeit bis Januar passen (Stunden 8 und 9 laufen noch)."].forEach((x) => v.push(p([t("• " + x, { size: 20 })], { after: 30, indent: { left: 200 } })));
  await save("Vortragsthemen_Vorschlaege_Lehrkraft_8C.docx", v, "Vortragsthemen");
})();
