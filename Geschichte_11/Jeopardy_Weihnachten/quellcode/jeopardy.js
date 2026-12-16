// Jeopardy vor den Ferien (Geschichte 11): klickbares Spielbrett in PowerPoint, 2 Teams, 5 Kategorien × 100–500, zwei Doppel-Joker.
// Brett (Folie 2) → Frage → Antwort → zurück zum Brett. Klickflächen = transparente Bilder mit Folien-Link (zuverlässiger als Text-Links).
const pptxgen = require("pptxgenjs");
const OUT = process.argv[2];
const C = { dark: "2B2318", terra: "AD4426", sand: "F4ECDE", gold: "D9A441", muted: "5A5044", white: "FFFFFF" };
const H = "Cambria", B = "Calibri";
const LEER = "image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVR4nGNgAAIAAAUAAXpeqz8AAAAASUVORK5CYII=";
const K = [
  ["Geschichte", [
    ["In welchem Jahr fiel die Berliner Mauer?", "1989 (9. November)"],
    ["Wer war der erste Bundeskanzler der Bundesrepublik Deutschland?", "Konrad Adenauer"],
    ["Welches Ereignis am 14. Juli 1789 gilt als Beginn der Französischen Revolution?", "Der Sturm auf die Bastille"],
    ["Wer veröffentlichte 1517 die 95 Thesen in Wittenberg?", "Martin Luther"],
    ["In welchem Jahr wurde der letzte weströmische Kaiser abgesetzt?", "476 n. Chr. (Romulus Augustulus)"]]],
  ["Unterricht", [
    ["Wie hießen die Unfreien in Sparta, die das Land bebauten?", "Heloten"],
    ["Wie wurden in Athen im 5. Jahrhundert die meisten Ämter besetzt?", "durch das Los"],
    ["Wie heißt das „Scherbengericht“, mit dem Athen einen Bürger für zehn Jahre verbannen konnte?", "Ostrakismos"],
    ["Wofür steht TATTEA?", "Titel – Autor – Textsorte – Thema – Entstehungszeit und -ort – Adressat"],
    ["Welcher Athener bewunderte Sparta so sehr, dass er dort auf einem Landgut lebte?", "Xenophon"]]],
  ["Allgemein-\nwissen", [
    ["Wie viele Bundesländer hat Deutschland?", "16"],
    ["Welcher Planet ist der Sonne am nächsten?", "Merkur"],
    ["Wie heißt die Hauptstadt von Australien?", "Canberra"],
    ["Welches chemische Element hat das Zeichen „Au“?", "Gold"],
    ["Wie viele Knochen hat ein erwachsener Mensch ungefähr?", "206"]]],
  ["Sport", [
    ["Wie viele Spieler einer Fußballmannschaft stehen gleichzeitig auf dem Platz?", "11"],
    ["Wie viele Ringe hat das olympische Symbol?", "5"],
    ["In welcher Sportart gibt es den „Slam Dunk“?", "Basketball"],
    ["In welcher deutschen Stadt fanden 1972 Olympische Sommerspiele statt?", "München"],
    ["In welcher Höhe hängt ein Basketballkorb?", "3,05 Meter"]]],
  ["Antike\nheute", [
    ["Welcher Lauf erinnert an den Boten, der 490 v. Chr. eine Siegesnachricht nach Athen gebracht haben soll?", "Der Marathon"],
    ["Aus welcher Sprache kommt das Wort „Demokratie“ – und was bedeutet es?", "Griechisch: „Herrschaft des Volkes“ (dēmos = Volk, kratos = Herrschaft)"],
    ["An welchem Ort fanden in der Antike die Olympischen Spiele statt?", "In Olympia (auf der Peloponnes)"],
    ["Was meinen wir heute, wenn etwas „spartanisch“ ist?", "sehr einfach, karg, ohne Luxus – wie das Leben der Spartiaten"],
    ["Woher kommt das Wort „Idiot“?", "Griechisch idiōtēs: ein Privatmann, der sich nicht um die öffentlichen Angelegenheiten der Polis kümmert"]]],
];
const JOKER = new Set(["0-3", "4-2"]); // Geschichte 400, Antike heute 300
const pres = new pptxgen(); pres.layout = "LAYOUT_16x9"; pres.title = "Jeopardy";
const txt = (s, t, o) => s.addText(t, { isTextBox: true, fontFace: B, color: C.dark, margin: 0, fontSize: 27, valign: "middle", ...o });
const link = (s, x, y, w, h, slide) => s.addImage({ data: LEER, x, y, w, h, hyperlink: { slide, tooltip: "" } });
function knopf(s, t, slide, x, y, w, fill = C.terra) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.7, rectRadius: 0.08, fill: { color: fill }, line: { color: fill } });
  txt(s, t, { x, y, w, h: 0.7, align: "center", bold: true, color: C.white }); link(s, x, y, w, 0.7, slide); }
const frageNr = (c, v) => 3 + (c * 5 + v) * 2;
const BRETT = 2;

// 1 Titel und Regeln
{ const s = pres.addSlide(); s.background = { color: C.dark };
  txt(s, "JEOPARDY", { x: 0.6, y: 0.4, w: 8.8, h: 1.0, fontFace: H, fontSize: 54, bold: true, color: C.gold });
  txt(s, ["Zwei Teams wählen abwechselnd ein Feld.", "Falsch? Das andere Team darf antworten.", "Doppel-Joker: Setzt bis zur Hälfte eurer Punkte.", "Die Punkte stehen an der Tafel."].map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < 3 } })),
    { x: 0.6, y: 1.6, w: 8.8, h: 3.0, color: C.white, valign: "top", paraSpaceAfter: 8 });
  knopf(s, "Los geht's!", BRETT, 3.5, 4.65, 3.0, C.gold);
  s.addNotes("Klick auf „Los geht's!“ führt zum Spielbrett. Im Brett ein Feld anklicken → Frage → „Antwort“ → „Zum Brett“. Benutzte Felder bitte an der Tafel abhaken (PowerPoint markiert sie nicht)."); }

// 2 Spielbrett
{ const s = pres.addSlide(); s.background = { color: C.dark };
  const w = 1.84, gx = 0.12, x0 = 0.12;
  K.forEach(([kat, fragen], c) => { const x = x0 + c * (w + 0.06);
    s.addShape(pres.shapes.RECTANGLE, { x, y: 0.12, w, h: 0.95, fill: { color: C.terra }, line: { color: C.terra } });
    txt(s, kat, { x, y: 0.12, w, h: 0.95, align: "center", bold: true, color: C.white, fontSize: 27 });
    fragen.forEach((_, v) => { const y = 1.15 + v * 0.88;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w, h: 0.8, fill: { color: C.sand }, line: { color: C.gold, width: 1.5 } });
      txt(s, String((v + 1) * 100), { x, y, w, h: 0.8, align: "center", bold: true, color: C.terra, fontSize: 32, fontFace: H });
      link(s, x, y, w, 0.8, frageNr(c, v)); }); });
  s.addNotes("Spielbrett: Feld anklicken. Benutzte Felder an der Tafel abhaken."); }

// Fragen und Antworten
K.forEach(([kat, fragen], c) => fragen.forEach(([f, a], v) => {
  const punkte = (v + 1) * 100, name = kat.replace("-\n", "").replace("\n", " "), joker = JOKER.has(c + "-" + v);
  const q = pres.addSlide(); q.background = { color: C.sand };
  txt(q, name + " · " + punkte, { x: 0.45, y: 0.2, w: 9.1, h: 0.7, bold: true, color: C.terra, fontFace: H, fontSize: 32 });
  if (joker) { q.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y: 0.95, w: 9.1, h: 0.75, rectRadius: 0.08, fill: { color: C.gold }, line: { color: C.gold } });
    txt(q, "DOPPEL-JOKER! Setzt bis zur Hälfte eurer Punkte.", { x: 0.45, y: 0.95, w: 9.1, h: 0.75, align: "center", bold: true }); }
  txt(q, f, { x: 0.45, y: joker ? 1.85 : 1.1, w: 9.1, h: joker ? 2.5 : 3.25, bold: true, fontSize: 32, align: "center" });
  knopf(q, "Antwort", frageNr(c, v) + 1, 3.5, 4.6, 3.0);
  q.addNotes("Antwort: " + a + (joker ? "\nDoppel-Joker: Das Team setzt vorher bis zur Hälfte seiner Punkte (mindestens 100). Richtig = Einsatz dazu, falsch = Einsatz weg." : ""));
  const r = pres.addSlide(); r.background = { color: C.dark };
  txt(r, name + " · " + punkte, { x: 0.45, y: 0.2, w: 9.1, h: 0.7, bold: true, color: C.gold, fontFace: H, fontSize: 32 });
  txt(r, a, { x: 0.45, y: 1.1, w: 9.1, h: 3.25, bold: true, fontSize: 32, align: "center", color: C.white });
  knopf(r, "Zum Brett", BRETT, 3.5, 4.6, 3.0, C.gold);
}));

// Schluss
{ const s = pres.addSlide(); s.background = { color: C.dark };
  txt(s, "Frohe Weihnachten und schöne Ferien!", { x: 0.6, y: 1.6, w: 8.8, h: 2.0, fontFace: H, fontSize: 44, bold: true, color: C.gold, align: "center" }); }
// Kein Weiterblättern per Mausklick: nur die Knöpfe/Felder führen weiter (verhindert, dass ein Fehlklick die nächste Frage zeigt).
const fs = require("fs"), JSZip = require("jszip");
pres.writeFile({ fileName: OUT }).then(async () => {
  const zip = await JSZip.loadAsync(fs.readFileSync(OUT));
  for (const f of Object.keys(zip.files).filter(f => /^ppt\/slides\/slide\d+\.xml$/.test(f))) {
    let x = await zip.file(f).async("string");
    if (!x.includes("<p:transition")) x = x.replace("</p:clrMapOvr>", "</p:clrMapOvr><p:transition advClick=\"0\"/>");
    zip.file(f, x); }
  fs.writeFileSync(OUT, await zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  console.log("done"); });
