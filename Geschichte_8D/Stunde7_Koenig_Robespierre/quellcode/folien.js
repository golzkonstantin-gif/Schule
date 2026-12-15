const pptxgen = require("pptxgenjs");
const D = require("./daten.js");
const KL = process.argv[2] || "8C";
const pres = new pptxgen(); pres.layout = "LAYOUT_WIDE"; pres.title = "Stunde 7: Verfassung bis Robespierre (" + KL + ")";
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", ICE = "CADCFC", WHITE = "FFFFFF", RED = "D9534F", ACC = "8C1D18", ACCL = "F7ECF0", GREEN = "2E9E6B";
const HEAD = "Cambria", BODY = "Calibri", AVIVA = ["A", "V", "I", "V", "A"];
let pg = 0;
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: 27, color: NAVY, margin: 0, valign: "top" }, o));
const box = (s, x, y, w, h, fill, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: o.line ? { color: o.line, width: 1.5 } : { type: "none" } });
const circ = (s, n, x, y, d, col) => { s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: col }, line: { type: "none" } }); txt(s, String(n), { x, y, w: d, h: d, fontSize: 18, bold: true, color: WHITE, align: "center", valign: "middle" }); };
function slide(kicker, title, idx, notes) {
  const s = pres.addSlide(); pg++; s.background = { color: WHITE };
  txt(s, kicker.toUpperCase(), { x: 0.6, y: 0.35, w: 9, h: 0.3, fontSize: 13, color: MUTED, charSpacing: 2, bold: true });
  AVIVA.forEach((l, i) => { const x = 10.0 + i * 0.55; s.addShape(pres.shapes.OVAL, { x, y: 0.3, w: 0.44, h: 0.44, fill: { color: i === idx ? RED : LIGHT2 }, line: { type: "none" } }); txt(s, l, { x, y: 0.3, w: 0.44, h: 0.44, fontSize: 14, bold: true, color: i === idx ? WHITE : MUTED, align: "center", valign: "middle" }); });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.72, w: 1.2, h: 0.05, fill: { color: ACC }, line: { type: "none" } });
  txt(s, title, { x: 0.6, y: 0.85, w: 12.1, h: 0.7, fontFace: HEAD, fontSize: 34, bold: true });
  txt(s, "Von der Verfassung bis Robespierre · Geschichte " + KL, { x: 0.6, y: 7.12, w: 6, h: 0.25, fontSize: 10, color: MUTED }); txt(s, String(pg), { x: 12.2, y: 7.12, w: 0.5, h: 0.25, fontSize: 10, color: MUTED, align: "right" });
  if (notes) s.addNotes(notes);
  return s;
}
const bar = (s, runs) => { box(s, 0.6, 6.25, 12.15, 0.8, NAVY); s.addText(runs, { isTextBox: true, x: 0.9, y: 6.25, w: 11.6, h: 0.8, fontFace: BODY, fontSize: 27, color: WHITE, valign: "middle", margin: 0 }); };
const meta = (s, m) => bar(s, [{ text: "Zeit: ", options: { bold: true } }, { text: m + "      ", options: {} }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: ICE } }]);

// 1 Ziele
{ const s = slide("Ankommen · Ziele", "Das schaffen wir heute", 0, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Die Ziele stehen auch an der Seitentafel, Ziel 4 mit Stern. Die Klasse liest still mit.");
  box(s, 0.6, 1.7, 12.15, 4.35, LIGHT2);
  ["Ich kann den Weg von der Verfassung 1791 bis zum Sturz Robespierres am Zeitstrahl wiedergeben.", "Ich kann einen Brief aus Sicht eines Pariser Handwerkers aufbauen.", "Ich kann Hoffnungen und Enttäuschungen der Menschen mit Ereignissen belegen.", "Ich kann den Terror nach einem Maßstab meiner Wahl beurteilen.*"].forEach((st, i) => { circ(s, i + 1, 0.85, 1.95 + i * 1.02, 0.5, i === 3 ? RED : NAVY); txt(s, st, { x: 1.65, y: 1.85 + i * 1.02, w: 10.9, h: 0.95, bold: true, valign: "middle" }); });
  bar(s, [{ text: "Heute: ", options: { bold: true } }, { text: "Warum frisst die Revolution ihre Kinder?", options: {} }]); }
// 2 Ablauf
{ const s = slide("Ankommen · Ablauf", "So läuft die Stunde", 0, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Phasen und Zeiten nennen. * wird bei Zeitnot mündlich.");
  [["Cartoon", "Was tun mit dem König? (3 Min.)"], ["Hören und eintragen", "Zeitstrahl bis Robespierre (16 Min.)"], ["Brief schreiben", "freiwillig abgeben (20 Min.)"], ["Auswerten", "Ziele prüfen, Satz der Revolution (6 Min.)"]].forEach(([a, b], i) => { box(s, 0.6, 1.75 + i * 1.1, 12.15, 0.95, i % 2 ? WHITE : LIGHT, { line: LIGHT2 }); circ(s, i + 1, 0.8, 1.97 + i * 1.1, 0.5, NAVY); txt(s, a, { x: 1.6, y: 1.75 + i * 1.1, w: 4.6, h: 0.95, bold: true, valign: "middle" }); txt(s, b, { x: 6.3, y: 1.75 + i * 1.1, w: 6.3, h: 0.95, valign: "middle", color: MUTED }); });
  bar(s, [{ text: "Brief: ", options: { bold: true } }, { text: "Absatz 4 (Urteil) ist mit * markiert.", options: {} }]); }
// 3 Cartoon (Problematisierung)
{ const s = slide("Vorwissen aktivieren · Cartoon", "Herbst 1792: Und jetzt?", 1, "Ansage: „Stifte liegen. Ihr hört nur zu. Der König ist abgesetzt und gefangen. Schaut euch den Cartoon an: Drei Abgeordnete und Bürger beraten, was mit dem König geschehen soll. Schreibt ins Heft: Was würdet ihr mit dem König machen, und warum?“ (1 Minute, allein, ein Satz). Dann zwei bis drei Stichproben mit kurzen Antworten (unbenotet, kein Gespräch), Ideen als Stichwörter an die Seitentafel (z. B. freilassen, ausweisen, einsperren, vor Gericht). Aktiviert Vorwissen: König abgesetzt (10. August), Verfassung 1791, Krieg. Der Cartoon ist selbst gezeichnet und keine historische Quelle; die Aussagen fassen die Argumente der Zeit zusammen. Er ersetzt die Wiederholung; Ziel 1 (Verlauf) wird in „Informieren“ geübt, die Frage wird am Ende von Abschnitt 3 wieder aufgegriffen.");
  s.addImage({ path: "../material/cartoon_koenig.png", x: 0.6, y: 1.65, w: 12.15, h: 4.447 });
  bar(s, [{ text: "Ins Heft: ", options: { bold: true } }, { text: "Ich würde den König …, weil …", options: {} }]); }
// 4 Jede Lösung hat ein Problem
{ const s = slide("Vorwissen aktivieren · Problem", "Jede Lösung hat ein Problem", 1, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Die Ideen der Klasse an der Seitentafel mit den Karten vergleichen: Jede Möglichkeit hat einen Haken. Mehrere Antworten sind möglich. Gelenkstelle: „Was der Konvent entschieden hat und warum, hören wir jetzt. Achtet auf die Wörter für euren Zeitstrahl.“ (maximal 1 Minute, nicht diskutieren). Vereinfachung: Die Optionen sind zusammengefasst, im Konvent gab es mehr Positionen.");
  [["Freilassen", "Er könnte sich mit den Feinden Frankreichs verbünden."], ["Ins Ausland schicken", "Er könnte dort den Krieg gegen uns vorbereiten."], ["Weiter einsperren", "Er bleibt die Hoffnung der Gegner und kostet Geld."], ["Vor Gericht stellen", "Die Verfassung sagt: Der König ist unverletzlich."]].forEach(([a, b], i) => { const x = 0.6 + (i % 2) * 6.15, y = 1.65 + Math.floor(i / 2) * 2.2; box(s, x, y, 6.0, 2.05, i % 3 ? WHITE : LIGHT, { line: ACC }); txt(s, a, { x: x + 0.25, y: y + 0.1, w: 5.5, h: 0.6, bold: true, color: ACC, valign: "middle" }); txt(s, b, { x: x + 0.25, y: y + 0.75, w: 5.5, h: 1.2 }); });
  bar(s, [{ text: "Frage: ", options: { bold: true } }, { text: "Was hat der Konvent entschieden?", options: {} }]); }
// 4 So trägst du ein
{ const s = slide("Informieren · Hören", "Hör zu und trage ein", 2, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Dann: „Ich lese euch die Geschichte in fünf Abschnitten vor. Nach jedem Abschnitt habt ihr etwa 30 Sekunden Zeit, die Wörter einzutragen. Die Wörter stehen rechts.“ Das Blatt hat zehn Zeilen: Datum, Satz mit Lücken  Das Ausschnittbild zeigt das Blatt (aus dem fertigen Blatt gerendert). Wortspeicher bleibt während des gesamten Vorlesens stehen. Ein Wort (Abgeordneten) kommt zweimal vor.");
  s.addImage({ path: "../material/ausschnitte/zeitstrahl_kopf_zeilen.png", x: 0.6, y: 1.65, w: 4.5, h: 2.65 });
  txt(s, "Fünf Abschnitte, dazwischen Zeit zum Eintragen.", { x: 0.6, y: 4.5, w: 4.4, h: 1.5, fontSize: 27 });
  box(s, 5.2, 1.6, 7.55, 4.45, LIGHT2); txt(s, "Wörter", { x: 5.4, y: 1.63, w: 5, h: 0.5, bold: true, color: ACC });
  const all = [...D.woerter, ...D.ablenker].sort((a, b) => a.localeCompare(b, "de"));
  txt(s, all.slice(0, 7).join("\n"), { x: 5.4, y: 2.15, w: 3.75, h: 3.85, fontSize: 27, lineSpacingMultiple: 0.95 });
  txt(s, all.slice(7).join("\n"), { x: 9.2, y: 2.15, w: 3.5, h: 3.85, fontSize: 27, lineSpacingMultiple: 0.95 });
  bar(s, [{ text: "Hinweis: ", options: { bold: true } }, { text: "Ein Wort brauchst du zweimal.", options: {} }]); }
// 5, 6 Kontrolle
const kontr = (z0, z1, nr) => { const s = slide("Informieren · Kontrolle", "Kontrolle (" + nr + " von 6)", 2, "Ansage: „Vergleicht und verbessert mit Grün.“ Nur die Lücken prüfen, je Folie etwa 30 Sekunden. Stichproben: eine Person liest eine Zeile vor (unbenotet, getrennt von mündlichen Noten). Ziel 1.");
  D.zs.slice(z0, z1).forEach(([dat, satz], i) => { const y = 1.65 + i * 2.3; box(s, 0.6, y, 2.9, 2.1, NAVY); txt(s, dat, { x: 0.6, y, w: 2.9, h: 2.1, fontSize: 24, bold: true, color: WHITE, align: "center", valign: "middle" });
    box(s, 3.6, y, 9.15, 2.1, i % 2 ? WHITE : LIGHT, { line: LIGHT2 });
    const parts = satz.split(/(\{[^}]+\})/).filter(Boolean).map((x) => /^\{/.test(x) ? { text: x.slice(1, -1), options: { bold: true, color: GREEN } } : { text: x, options: {} });
    s.addText(parts, { isTextBox: true, x: 3.75, y, w: 8.9, h: 2.1, fontFace: BODY, fontSize: 27, color: NAVY, margin: 0, valign: "middle" });
  });
  meta(s, "30 Sekunden: Lücken mit Grün verbessern."); };
kontr(0, 2, 1); kontr(2, 4, 2); kontr(4, 6, 3); kontr(6, 8, 4); kontr(8, 10, 5); kontr(10, 12, 6);
// Hoffnungen und Enttäuschungen: Frage
{ const s = slide("Informieren · Auswertung", "Hoffnungen und Enttäuschungen", 2, "Ansage: „Stifte liegen. Ihr hört nur zu. Schaut auf euren Zeitstrahl. Nennt eine Hoffnung und eine Enttäuschung oder Angst, mit dem Zeitpunkt.“ (1 Minute, kurz mit dem Partner, dann drei bis vier Stichproben, unbenotet, an die Tafelseite sammeln). Danach Auflösung auf der nächsten Folie zeigen und vergleichen. Ziel 3, Grundlage für Absatz 3 des Briefes.");
  box(s, 0.6, 1.7, 12.15, 1.45, ACCL, { line: ACC });
  txt(s, "Welche Hoffnungen hatten die Menschen? Welche Enttäuschungen und Ängste kamen dazu?", { x: 0.9, y: 1.7, w: 11.6, h: 1.45, fontFace: HEAD, bold: true, valign: "middle" });
  txt(s, [{ text: "Schau auf deinen Zeitstrahl.", options: { breakLine: true } }, { text: "Nenne je eine Hoffnung und eine Enttäuschung oder Angst, mit dem Zeitpunkt.", options: { breakLine: true } }, { text: "Ich hoffe …  /  Enttäuscht hat …", options: { italic: true, color: ACC } }], { x: 0.9, y: 3.45, w: 11.6, h: 2.4, paraSpaceAfter: 8 });
  meta(s, "1 Minute, mit dem Partner."); }
// Hoffnungen und Enttäuschungen: Auflösung
{ const s = slide("Informieren · Auswertung", "Auflösung: Hoffnungen und Enttäuschungen", 2, "Ansage: „Stifte liegen. Ihr hört nur zu. Vergleicht mit euren Antworten.“ Ablesen und mit den Schülerantworten vergleichen. Wichtige Aussage: Fast jede Hoffnung wurde von einer Enttäuschung oder Angst begleitet. Gelenkstelle: „Genau das kommt in euren Brief, in Absatz 3: Was hat sich erfüllt, was nicht?“ Alle Angaben stehen im Text und auf dem Lösungsblatt Zeitstrahl.");
  const kol = [["Hoffnung", GREEN, ["1791: Ruhe und Brot", "Aug. 1792: Sieg über den König", "Sept. 1792: gleiche Rechte, Mitsprache", "1794: Aufatmen nach dem Terror"]], ["Enttäuschung und Angst", ACC, ["1791: Handwerker dürfen nicht wählen", "1792: Niederlagen im Krieg, Angst", "1793: Hinrichtung (entsetzt), Brot knapp", "1794: Danton hingerichtet, jeder hat Angst"]]];
  kol.forEach(([h, c, arr], j) => { const x = 0.6 + j * 6.2; box(s, x, 1.65, 5.95, 0.7, c); txt(s, h, { x: x + 0.25, y: 1.65, w: 5.5, h: 0.7, bold: true, color: WHITE, valign: "middle" }); box(s, x, 2.4, 5.95, 3.7, j ? ACCL : LIGHT, { line: c }); arr.forEach((a, i) => txt(s, a, { x: x + 0.25, y: 2.5 + i * 0.9, w: 5.5, h: 0.85, valign: "middle", fontSize: 27 })); });
  bar(s, [{ text: "Im Brief, Absatz 3: ", options: { bold: true } }, { text: "Was hat sich erfüllt, was nicht?", options: {} }]); }
// Terror und Menschenrechte: Frage
{ const s = slide("Informieren · Auswertung", "Terror und Menschenrechte", 2, "Ansage: „Stifte liegen. Ihr hört nur zu. Ihr kennt die Menschenrechte von 1789 aus der letzten Stunde. Schaut auf euren Zeitstrahl: Welche zwei Rechte hat der Terror verletzt? Nennt je ein Beispiel.“ (1 Minute, mit dem Partner, dann zwei bis drei Stichproben, unbenotet). Danach die Auflösung zeigen. Ziel 4: Die Menschenrechte von 1789 sind ein möglicher Maßstab; die Schüler wählen ihren Maßstab im Brief selbst. Wirksam heißt nicht gerechtfertigt; Gewalt wird beschrieben, nicht gutgeheißen.");
  box(s, 0.6, 1.7, 12.15, 1.45, ACCL, { line: ACC });
  txt(s, "1789 galten die Menschenrechte. Welche hat der Terror verletzt?", { x: 0.9, y: 1.7, w: 11.6, h: 1.45, fontFace: HEAD, bold: true, valign: "middle" });
  [["Artikel 7", "Niemand darf willkürlich verhaftet werden."], ["Artikel 9", "Jeder gilt als unschuldig, bis seine Schuld bewiesen ist."], ["Artikel 6", "Vor dem Gesetz sind alle gleich."]].forEach(([a, b], i) => { const y = 3.35 + i * 0.95; box(s, 0.6, y, 12.15, 0.82, i % 2 ? WHITE : LIGHT, { line: LIGHT2 }); txt(s, a, { x: 0.85, y, w: 2.3, h: 0.82, bold: true, color: ACC, valign: "middle" }); txt(s, b, { x: 3.2, y, w: 9.4, h: 0.82, valign: "middle" }); });
  meta(s, "1 Minute, mit dem Partner."); }
// Terror und Menschenrechte: Auflösung
{ const s = slide("Informieren · Auswertung", "Auflösung: 1789 versprochen, 1794 Wirklichkeit", 2, "Ansage: „Stifte liegen. Ihr hört nur zu. Vergleicht mit euren Antworten.“ Ablesen. Wichtige Aussage: Die Revolution hat die Rechte, mit denen sie angetreten ist, selbst gebrochen, und das traf vor allem Arbeiter und Bauern. Gelenkstelle: „Die Menschenrechte sind ein möglicher Maßstab. Im Brief, Absatz 4, beurteilt ihr den Terror nach einem Maßstab eurer Wahl: War er vertretbar?“ Mögliche Maßstäbe (nur mündlich nennen, wenn die Klasse nachfragt): Menschenrechte von 1789; Rettung der Revolution und des Landes im Krieg (Wirksamkeit); die Opfer, vor allem Arbeiter und Bauern; die Ziele der Revolution (Freiheit, Gleichheit). Wirksam heißt nicht gerechtfertigt. Prüfhinweis: Das Gesetz über die Verdächtigen und das Gesetz vom Juni 1794 sind auf das Wesentliche verkürzt.");
  box(s, 0.6, 1.65, 5.95, 0.7, NAVY); txt(s, "1789 versprochen", { x: 0.85, y: 1.65, w: 5.5, h: 0.7, bold: true, color: WHITE, valign: "middle" });
  box(s, 6.8, 1.65, 5.95, 0.7, ACC); txt(s, "1793 und 1794 Wirklichkeit", { x: 7.05, y: 1.65, w: 5.5, h: 0.7, bold: true, color: WHITE, valign: "middle" });
  [["Keine willkürliche Verhaftung", "Fast jeder kann als Verdächtiger verhaftet werden"], ["Unschuldig bis zum Beweis", "Oft nach kurzem Prozess zum Tod verurteilt"], ["Gleiches Recht für alle", "Ab Juni 1794 keine Verteidiger mehr"]].forEach(([a, b], i) => { const y = 2.5 + i * 1.2; box(s, 0.6, y, 5.95, 1.08, LIGHT, { line: LIGHT2 }); txt(s, a, { x: 0.85, y, w: 5.5, h: 1.08, valign: "middle" }); box(s, 6.8, y, 5.95, 1.08, ACCL, { line: ACC }); txt(s, b, { x: 7.05, y, w: 5.5, h: 1.08, valign: "middle" }); });
  bar(s, [{ text: "Im Brief, Absatz 4: ", options: { bold: true } }, { text: "War der Terror vertretbar? Nach welchem Maßstab?", options: {} }]); }
// 7 Auftrag
{ const s = slide("Verarbeiten · Brief", "Schreibe einen Brief aus Paris, August 1794", 3, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Auftrag in einem Satz vorlesen, die Operatoren betonen (berichte, erkläre, beurteile); dann die fünf Absätze an den Kästen zeigen: „Schreibe einen Brief aus der Sicht eines Pariser Handwerkers aus dem Dritten Stand (Bauern und Bürger) an einen Verwandten auf dem Land. Nenne, berichte, erkläre, beurteile, schließe.“ Mindestens 12 Sätze in fünf Absätzen, Name erfunden. Der Schnipsel „Formulierungshilfen“ wird ausgeteilt und eingeklebt (nur Satzanfänge, keine Inhalte). Absatz 4 ist mit * markiert. Dann: „Jetzt zeige ich euch, woran ich euren Brief bewerte.“ Prüfhinweis: Der Maßstab ist frei wählbar (z. B. Menschenrechte, Rettung der Revolution, Opfer, Ziele der Revolution); er muss genannt und begründet werden.");
  box(s, 0.6, 1.65, 12.15, 2.35, ACCL, { line: ACC });
  txt(s, [{ text: "Schreibe als Pariser Handwerker einen Brief an einen Verwandten auf dem Land: ", options: { bold: true } }, { text: "Berichte, wie die Revolution seit 1791 verlief, erkläre, welche Hoffnungen sich erfüllten und welche nicht, und beurteile den Terror: War er vertretbar? Nenne deinen Maßstab.", options: {} }], { x: 0.9, y: 1.65, w: 11.6, h: 2.35, valign: "middle" });
  [["Anlass", "2 Sätze"], ["Verlauf", "4 Sätze"], ["Hoffnungen", "3 Sätze"], ["Urteil*", "2 Sätze"], ["Schluss", "1 Satz"]].forEach(([a, b], i) => { const x = 0.6 + i * 2.47; box(s, x, 4.2, 2.3, 1.7, i % 2 ? WHITE : LIGHT, { line: LIGHT2 }); circ(s, i + 1, x + 0.9, 4.3, 0.5, NAVY); txt(s, a, { x, y: 4.9, w: 2.3, h: 0.5, bold: true, align: "center" }); txt(s, b, { x, y: 5.38, w: 2.3, h: 0.5, align: "center", color: ACC, bold: true }); });
  bar(s, [{ text: "16 Minuten. ", options: { bold: true } }, { text: "Mindestens 12 Sätze in fünf Absätzen.", options: {} }]); }
// 8 Kriterien
{ const s = slide("Verarbeiten · Brief", "Daran bewerte ich deinen Brief (20 Punkte)", 3, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Raster vorlesen. Punkte gibt es nur, wenn ihr abgebt und es wollt. Stufe 1 (0 bis 8): Ich kann einen Brief aufbauen und Ereignisse nennen. Stufe 2 (9 bis 14): Ich kann zusätzlich Hoffnungen und Enttäuschungen belegen. Stufe 3 (15 bis 20): Ich kann zusätzlich den Terror nach einem Maßstab beurteilen. Keine Selbsteinschätzung.");
  [["Formalia", "4 P", "Ort und Datum, Anrede, Gruß mit erfundenem Namen, Absätze"], ["Verlauf", "6 P", "vier Ereignisse in richtiger Reihenfolge, Zeitwörter, Zeitangaben"], ["Hoffnung und Enttäuschung", "6 P", "zwei Hoffnungen, je ein Ereignis als Beleg"], ["Urteil mit Maßstab*", "4 P", "Position, Maßstab deiner Wahl, Beleg, „weil“"]].forEach(([a, p, d], i) => { const x = 0.6 + (i % 2) * 6.15, y = 1.65 + Math.floor(i / 2) * 2.2; box(s, x, y, 6.0, 2.05, i % 2 ? WHITE : LIGHT, { line: ACC }); txt(s, a, { x: x + 0.2, y: y + 0.08, w: 4.9, h: 0.6, bold: true, color: ACC, valign: "middle" }); txt(s, p, { x: x + 5.0, y: y + 0.08, w: 0.85, h: 0.6, bold: true, align: "right", valign: "middle" }); txt(s, d, { x: x + 0.2, y: y + 0.7, w: 5.6, h: 1.3 }); });
  bar(s, [{ text: "Rückmeldung: ", options: { bold: true } }, { text: "Stufe 1 (0 bis 8) · Stufe 2 (9 bis 14) · Stufe 3 (15 bis 20)", options: {} }]); }
// 9 Auswerten Zitat
{ const s = slide("Auswerten · Aha", "Warum frisst die Revolution ihre Kinder?", 4, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Zitat zeigen, Klasse antwortet mündlich (Blitzlicht, gezielt aufrufen, 4 Personen unterschiedlicher Niveaus): „Passt der Satz auf Robespierre? Ich finde, …, weil …“. Mögliche Argumente: Er hatte den Terror eingeführt, am Ende traf es ihn; er ließ Danton hinrichten; der König und Robespierre wurden mit dem Argument ‚Rettung der Revolution‘ beseitigt. Herkunft: Der Gedanke wird oft Pierre Vergniaud zugeschrieben, bekannt wurde er durch Büchners ‚Dantons Tod‘. Wirksam heißt nicht gerechtfertigt. Ziel 3 und 4.");
  box(s, 0.9, 1.85, 11.55, 2.2, ACCL, { line: ACC });
  txt(s, "„Die Revolution frisst ihre eigenen Kinder.“", { x: 1.2, y: 1.85, w: 11, h: 2.2, fontFace: HEAD, bold: true, italic: true, valign: "middle", align: "center", fontSize: 36 });
  txt(s, "Passt der Satz auf Robespierre?", { x: 0.9, y: 4.3, w: 11.5, h: 0.7, bold: true });
  txt(s, "Ich finde, …, weil …", { x: 0.9, y: 5.05, w: 11.5, h: 0.7, color: ACC, bold: true });
  meta(s, "3 Minuten, mündlich."); }
// 10 Ziele prüfen
{ const s = slide("Auswerten · Ziele prüfen", "Haben wir das Ziel erreicht?", 4, "Ansage: „Stifte liegen. Ihr hört nur zu.“ Rückgriff auf die Ziele vom Anfang. Wer abgeben will: Brief mit Name abgeben (heute oder zur nächsten Stunde). Rückmeldung nach den drei Stufen in der nächsten Stunde. Ziel 4 (Urteil) ist mit * markiert und wird bei Zeitnot nicht verlangt.");
  box(s, 0.6, 1.7, 12.15, 4.35, LIGHT2);
  ["Ich kann den Weg von der Verfassung 1791 bis zum Sturz Robespierres am Zeitstrahl wiedergeben.", "Ich kann einen Brief aus Sicht eines Pariser Handwerkers aufbauen.", "Ich kann Hoffnungen und Enttäuschungen der Menschen mit Ereignissen belegen.", "Ich kann den Terror nach einem Maßstab meiner Wahl beurteilen.*"].forEach((st, i) => { circ(s, i + 1, 0.85, 1.95 + i * 1.02, 0.5, i === 3 ? RED : NAVY); txt(s, st, { x: 1.65, y: 1.85 + i * 1.02, w: 10.9, h: 0.95, bold: true, valign: "middle" }); });
  bar(s, [{ text: "Abgabe: ", options: { bold: true } }, { text: "freiwillig, mit Namen.", options: {} }]); }
pres.writeFile({ fileName: "../Praesentation_Stunde7_" + KL + ".pptx" }).then(() => console.log("ok"));
