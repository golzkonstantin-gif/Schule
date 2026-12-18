const fs = require("fs");
const { C, W, t, p, cell, table, save, NB } = require("./lib.js");
const { ImageRun } = require("docx");
const G = "B7791F", GL = "FCF3E0";
const hd = (x) => p(t(x, { font: "Cambria", bold: true, size: 26, color: C.NAVY }), { before: 120, after: 40 });
const d = [
  table([W], [[cell(p(t("", { size: 2 })), W, { fill: G, b: NB })]]),
  table([900, W - 900], [[cell(p(new ImageRun({ type: "png", data: fs.readFileSync("../material/icon_kette.png"), transformation: { width: 46, height: 46 } })), 900, { b: NB }), cell([p(t("Reihenfolge der Vorträge", { font: "Cambria", size: 34, bold: true, color: G }), { after: 10 }), p(t("Geschichte 8C · Vorschlag der Planung, Lehrkraft entscheidet", { size: 19, color: C.MUTED }), { after: 0 })], W - 900, { b: NB, va: "center" })]]),
  hd("1  Empfohlene Reihenfolge der Themen"),
  p(t("Die Vorträge folgen dem Gang der Revolution (Ereignisse von 1791 bis 1799). So hören die Zuhörer die Themen in der richtigen Reihenfolge und können Zusammenhänge herstellen. Gewählte Themen werden einfach nach ihrer Nummer sortiert.", { size: 19 }), { after: 60 }),
];
const R = [
  ["1", "Olympe de Gouges", "1791", "Stunde 7 (gehalten)", "Knüpft an Menschenrechte und Verfassung 1791 an."],
  ["2", "Haiti: Menschenrechte für alle?", "ab 1791", "Stunde 7 (gehalten)", "Setzt die Frage nach den Menschenrechten fort."],
  ["3", "Die Marseillaise", "1792", "Stunde 7 (gehalten)", "Gehört zum Krieg 1792."],
  ["4", "Sansculotten", "1792 bis 1794", "Stunde 7 (gehalten)", "Verbindet Brief (Stunde 7) und Terror."],
  ["5", "Marie Antoinette", "bis 1793", "Stunde 7 (gehalten)", "Passt zu Flucht, Krieg und Hinrichtung des Königs."],
  ["6", "Die Schreckensherrschaft", "1793 bis 1794", "nach Stunde 8", "Erst nach der Unterrichtsstunde zum Terror."],
  ["7", "Die Guillotine", "1792, Symbol 1793/94", "nach Stunde 8", "Gehört zum Terror, sinnvoll direkt nach Thema 6."],
  ["8", "Danton und Robespierre", "1794", "nach Stunde 8", "Zeigt das Ende des Terrors."],
  ["9", "Napoleon", "ab 1799", "nach Stunde 9", "Ende der Revolution; erst nach dem Unterricht dazu."],
];
const WS = [600, 3200, 1700, 1900, 3300];
const H = (x, w) => cell(p(t(x, { bold: true, color: "FFFFFF", size: 19 }), { after: 0 }), w, { fill: G });
d.push(table(WS, [[H("Nr.", WS[0]), H("Thema", WS[1]), H("Zeit", WS[2]), H("Frühestens", WS[3]), H("Begründung", WS[4])], ...R.map((r, i) => r.map((x, j) => cell(p(t(x, { size: 18, bold: j < 2 }), { after: 0 }), WS[j], { fill: i % 2 ? undefined : GL })))]));
d.push(hd("2  Vortragsplan (eintragen, wenn die Themen gewählt sind)"));
const PW = [700, 3300, 3900, 2800];
d.push(table(PW, [[H("Platz", PW[0]), H("Thema (Nr. und Name)", PW[1]), H("Namen (2 bis 3 Personen)", PW[2]), H("Termin", PW[3])], ...[1, 2, 3, 4, 5, 6].map((n) => [cell(p(t(String(n), { bold: true, size: 22 }), { after: 0, align: "center" }), PW[0], { fill: GL, va: "center" }), cell(p(t(" "), { after: 0 }), PW[1], { m: 110 }), cell(p(t(" "), { after: 0 }), PW[2], { m: 110 }), cell(p(t(["08.01.", "08.01.", "15.01.", "15.01.", "22.01.", "22.01."][n - 1], { size: 20, color: C.MUTED }), { after: 0 }), PW[3], { m: 110 })])]));
d.push(hd("3  Hinweise zur Durchführung"));
["Bei 12 Personen und Gruppen aus 2 bis 3 Personen entstehen vier bis sechs Vorträge. Für Platz 1 bis 6 reichen also die Themen, die tatsächlich gewählt werden.", "Erster Termin ist der 08.01. (Plätze 1 und 2), danach 15.01. und 22.01. (je zwei Vorträge). Am 08.01. läuft auch Stunde 8 (Terror): Die Vorträge stehen am Stundenanfang (etwa 15 Minuten), Stunde 8 wird entsprechend gestrafft. Am 08.01. können nur die Themen 1 bis 5 gehalten werden, weil Terror und Napoleon noch nicht behandelt sind; die Gruppen mit diesen Themen gehen zuerst.", "Terror-Themen (6 bis 8) erst nach Stunde 8, Napoleon (9) erst nach Stunde 9. Fehlt noch das Unterrichtswissen, rückt das Thema in der Reihenfolge nach hinten.", "Wählen zwei Gruppen dasselbe Thema, entscheidet das Los; die andere Gruppe nimmt das Nachbarthema (Schreckensherrschaft und Guillotine ergänzen sich).", "Redeanteil: In jeder Gruppe spricht jede Person etwa gleich lang. Raster und Handreichung stehen auf dem Schnipsel „Vortrag und Präsentation“.", "Die Termine sind ein Vorschlag. Test 2 liegt voraussichtlich am 22.01.: Dann am 22.01. keine Vorträge oder nur ein Vortrag vor dem Test. Wer an einem Termin fehlt, rückt auf den nächsten Platz."].forEach((x) => d.push(p(t("• " + x, { size: 20 }), { after: 30, indent: { left: 200 } })));
(async () => save("Reihenfolge_Vortraege_8C.docx", d, "Reihenfolge der Vorträge"))();
