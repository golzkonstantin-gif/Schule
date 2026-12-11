const pptxgen = require("pptxgenjs");
const KL = process.argv[2] || "8C";
const pres = new pptxgen(); pres.layout = "LAYOUT_WIDE"; pres.title = "Stunde 7: Brief (" + KL + ")";
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", ICE = "CADCFC", WHITE = "FFFFFF", RED = "D9534F", ACC = "8C1D18", ACCL = "F7ECF0", GREEN = "2E9E6B";
const HEAD = "Cambria", BODY = "Calibri", AVIVA = ["A", "V", "I", "V", "A"];
let pg = 0;
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: 27, color: NAVY, margin: 0, valign: "top" }, o));
const box = (s, x, y, w, h, fill, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: o.line ? { color: o.line, width: 1.5 } : { type: "none" } });
const circ = (s, n, x, y, d, col) => { s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: col }, line: { type: "none" } }); txt(s, String(n), { x, y, w: d, h: d, fontSize: 18, bold: true, color: WHITE, align: "center", valign: "middle" }); };
function slide(kicker, title, notes) {
  const s = pres.addSlide(); pg++; s.background = { color: WHITE };
  txt(s, kicker.toUpperCase(), { x: 0.6, y: 0.35, w: 9, h: 0.3, fontSize: 13, color: MUTED, charSpacing: 2, bold: true });
  AVIVA.forEach((l, i) => { const x = 10.0 + i * 0.55; s.addShape(pres.shapes.OVAL, { x, y: 0.3, w: 0.44, h: 0.44, fill: { color: i === 3 ? RED : LIGHT2 }, line: { type: "none" } }); txt(s, l, { x, y: 0.3, w: 0.44, h: 0.44, fontSize: 14, bold: true, color: i === 3 ? WHITE : MUTED, align: "center", valign: "middle" }); });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.72, w: 1.2, h: 0.05, fill: { color: ACC }, line: { type: "none" } });
  txt(s, title, { x: 0.6, y: 0.85, w: 12.1, h: 0.7, fontFace: HEAD, fontSize: 34, bold: true });
  txt(s, "Brief · Geschichte " + KL, { x: 0.6, y: 7.12, w: 6, h: 0.25, fontSize: 10, color: MUTED }); txt(s, String(pg), { x: 12.2, y: 7.12, w: 0.5, h: 0.25, fontSize: 10, color: MUTED, align: "right" });
  if (notes) s.addNotes(notes);
  return s;
}
const bar = (s, runs) => { box(s, 0.6, 6.25, 12.15, 0.8, NAVY); s.addText(runs, { isTextBox: true, x: 0.9, y: 6.25, w: 11.6, h: 0.8, fontFace: BODY, fontSize: 27, color: WHITE, valign: "middle", margin: 0 }); };

// 1 Auftrag und Aufbau
{ const s = slide("Verarbeiten · Brief", "Dein Brief aus Paris, August 1794",
  "Ansage: „Stifte liegen. Ihr hört nur zu.“ Auftrag vorlesen: Du bist ein Pariser Handwerker aus dem Dritten Stand (Bauern und Bürger). Du schreibst Anfang August 1794 an einen Verwandten auf dem Land, der von Paris wenig mitbekommen hat. Mindestens 12 Sätze in fünf Absätzen, Name erfunden. Die Absätze nennen: Anlass, Verlauf, Hoffnungen, Urteil, Gruß. Dann: „Jetzt zeige ich euch, woran ich euren Brief bewerte.“ (2 Minuten)");
  box(s, 0.6, 1.65, 12.15, 1.05, ACCL, { line: ACC });
  txt(s, [{ text: "Du bist Handwerker in Paris und schreibst einem Verwandten auf dem Land. ", options: { bold: true } }, { text: "Mindestens 12 Sätze.", options: {} }], { x: 0.85, y: 1.65, w: 11.7, h: 1.05, valign: "middle" });
  [["Anlass", "2 Sätze"], ["Verlauf", "4 Sätze"], ["Hoffnungen und Enttäuschungen", "3 Sätze"], ["Urteil über den Terror", "2 Sätze"], ["Schluss und Gruß", "1 Satz"]].forEach(([a, b], i) => { box(s, 0.6, 2.85 + i * 0.66, 12.15, 0.58, i % 2 ? WHITE : LIGHT, { line: LIGHT2 }); circ(s, i + 1, 0.75, 2.9 + i * 0.66, 0.48, NAVY); txt(s, a, { x: 1.45, y: 2.85 + i * 0.66, w: 8.3, h: 0.58, bold: true, valign: "middle" }); txt(s, b, { x: 9.8, y: 2.85 + i * 0.66, w: 2.8, h: 0.58, align: "right", valign: "middle", color: ACC, bold: true }); });
  bar(s, [{ text: "Zeit: ", options: { bold: true } }, { text: "20 Minuten.      ", options: {} }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: ICE } }]); }

// 2 Kriterien
{ const s = slide("Verarbeiten · Brief", "Daran bewerte ich deinen Brief (20 Punkte)",
  "Ansage: „Stifte liegen. Ihr hört nur zu.“ Raster vorlesen. Betonen: Punkte gibt es nur, wenn ihr abgebt und es wollt. Rückmeldung in drei Stufen. Stufe 1 (0 bis 8 Punkte): Ich kann einen Brief aufbauen und Ereignisse nennen. Stufe 2 (9 bis 14): Ich kann zusätzlich Verlauf und Hoffnungen verbinden. Stufe 3 (15 bis 20): Ich kann zusätzlich ein Urteil mit Maßstab begründen. Keine Selbsteinschätzung der Schüler. Wer fertig ist, liest den Brief anhand dieses Rasters selbst noch einmal durch (Stille Kontrolle), ohne sich zu benoten.");
  const K = [["Formalia", "4 P", "Ort und Datum, Anrede, Gruß mit erfundenem Namen, Absätze"], ["Verlauf", "6 P", "vier Ereignisse in richtiger Reihenfolge, Zeitwörter, Zeitangaben"], ["Hoffnung und Enttäuschung", "6 P", "zwei Hoffnungen, eine erfüllt (mit Ereignis), eine enttäuscht (mit Ereignis)"], ["Urteil mit Maßstab", "4 P", "Position, Maßstab, Beleg, „weil“"]];
  K.forEach(([a, p, d], i) => { const x = 0.6 + (i % 2) * 6.15, y = 1.65 + Math.floor(i / 2) * 2.2; box(s, x, y, 6.0, 2.05, i % 2 ? WHITE : LIGHT, { line: ACC }); txt(s, a, { x: x + 0.2, y: y + 0.08, w: 4.9, h: 0.6, bold: true, color: ACC, valign: "middle" }); txt(s, p, { x: x + 5.0, y: y + 0.08, w: 0.85, h: 0.6, bold: true, align: "right", valign: "middle" }); txt(s, d, { x: x + 0.2, y: y + 0.7, w: 5.6, h: 1.3 }); });
  bar(s, [{ text: "Rückmeldung: ", options: { bold: true } }, { text: "Stufe 1 (0 bis 8) · Stufe 2 (9 bis 14) · Stufe 3 (15 bis 20)", options: {} }]); }

// Satzanfänge-Folien
function sa(title, kicker, notes, blocks) {
  const s = slide(kicker, title, notes);
  let y = 1.65; const rowH = 0.52;
  blocks.forEach(([head, sub, items]) => {
    box(s, 0.6, y, 12.15, 0.5, ACC); txt(s, [{ text: head, options: { bold: true, color: WHITE } }, { text: "   " + sub, options: { color: ICE, fontSize: 27 } }], { x: 0.85, y, w: 11.7, h: 0.5, valign: "middle" }); y += 0.58;
    items.forEach((it, i) => { box(s, 0.6, y, 12.15, rowH, i % 2 ? WHITE : LIGHT, { line: LIGHT2 }); txt(s, it, { x: 0.9, y, w: 11.6, h: rowH, valign: "middle" }); y += rowH + 0.04; });
    y += 0.12;
  });
  return s;
}
sa("Hilfen: Anlass und Verlauf", "Verarbeiten · Satzanfänge", "Satzanfänge sind Bausteine, keine fertigen Sätze. Jeder wählt aus und ergänzt mit eigenen Worten. Die Zeitwörter (zuerst, danach, schließlich) helfen beim Verlauf. Alle vier Anfänge pro Absatz sind Angebote.", [
  ["1  Anlass", "(2 Sätze)", ["Ich schreibe dir, weil …", "Du hast gefragt, wie es …", "Seit Januar 1793 …", "In den letzten Monaten …"]],
  ["2  Verlauf", "(4 Sätze)", ["Zuerst wurde der König …", "Danach begann der Krieg gegen …, deshalb …", "Im Herbst 1793 begann der Terror, …", "Schließlich stürzten die Abgeordneten …"]]]);
sa("Hilfen: Hoffnungen und Enttäuschungen", "Verarbeiten · Satzanfänge", "Hoffnungen von 1789: Brot, gleiche Rechte, Mitsprache, Sicherheit. Pro Brief reichen zwei Hoffnungen: eine erfüllt, eine enttäuscht, jeweils mit einem Ereignis als Beleg.", [
  ["3  Hoffnungen und Enttäuschungen", "(3 Sätze)", ["1789 hoffte ich auf …", "Erfüllt hat sich, dass …, denn …", "Enttäuscht hat mich, dass …, denn …", "Besonders verbittert war ich, als …"]]]).addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.6, y: 4.55, w: 12.15, h: 1.5, rectRadius: 0.08, fill: { color: ACCL }, line: { color: ACC, width: 1.5 } });
{ const s4 = pres.slides[pres.slides.length - 1]; txt(s4, [{ text: "Die Hoffnungen von 1789: ", options: { bold: true, color: ACC } }, { text: "Brot · gleiche Rechte · Mitsprache · Sicherheit. Wähle zwei: eine erfüllt, eine enttäuscht.", options: {} }], { x: 0.9, y: 4.55, w: 11.6, h: 1.5, valign: "middle" }); }
sa("Hilfen: Urteil und Gruß", "Verarbeiten · Satzanfänge", "Maßstab zur Wahl: Recht auf Leben und Sicherheit oder Gleichheit vor dem Gesetz (faires Verfahren). Wirksam heißt nicht gerechtfertigt. Der Beleg ist ein Ereignis aus dem Zeitstrahl (zum Beispiel Danton oder das Gericht ohne Verteidigung).", [
  ["4  Urteil", "(2 Sätze)", ["Ich finde den Terror (nicht) vertretbar, weil …", "Mein Maßstab ist das Recht auf … / die Gleichheit vor dem Gesetz.", "Ein Beispiel dafür ist …", "Der Terror war wirksam, aber …"]],
  ["5  Schluss", "(1 Satz)", ["Ich hoffe, dass …", "Schreib mir bald, …", "Es grüßt dich herzlich dein …"]]]);
pres.writeFile({ fileName: "../Praesentation_Brief_Stunde7_" + KL + ".pptx" }).then(() => console.log("ok"));
