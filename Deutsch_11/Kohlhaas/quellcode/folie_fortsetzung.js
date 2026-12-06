// Eine Folie: Fortsetzung der Rallye-Vorträge (Mo 7.12.) – 16:9, 27 pt
const pptxgen = require("pptxgenjs");
const path = require("path");
const icon = (n) => path.join(__dirname, "icons", n + ".png");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", WHITE = "FFFFFF", RED = "D9534F", GOLD = "E8A33D", GREEN = "2E9E6B";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;
const OFFEN = [[8, "wache", "Stadtwache am Tor"], [9, "arzt", "Arzt"]]; // Stand 6.12.: nur noch zwei Vorträge offen

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Präsentationen – Fortsetzung und Lektüre";
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: FS, color: NAVY, margin: 0, valign: "top" }, o));
const rect = (s, x, y, w, h, fill, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.r ?? 0.08 });

const s = pres.addSlide();
s.background = { color: WHITE };
rect(s, 0, 0, 13.333, 1.0, NAVY, { r: 0 });
s.addImage({ path: icon("praes"), x: 0.45, y: 0.17, w: 0.66, h: 0.66 });
txt(s, "Die Präsentationen gehen weiter", { x: 1.3, y: 0, w: 9.0, h: 1.0, fontFace: HEAD, fontSize: 30, bold: true, color: WHITE, valign: "middle" });
rect(s, 10.7, 0.15, 2.3, 0.7, RED, { r: 0.12 });
txt(s, "je 3 Min.", { x: 10.7, y: 0.15, w: 2.3, h: 0.7, bold: true, color: WHITE, align: "center", valign: "middle" });

// Reihenfolge
txt(s, "Reihenfolge", { x: 0.5, y: 1.2, w: 6, h: 0.5, bold: true, color: MUTED });
OFFEN.forEach(([nr, ic, name], i) => {
  const y = 1.75 + i * 0.86;
  rect(s, 0.5, y, 6.1, 0.76, i % 2 ? WHITE : LIGHT, { line: "D5DCEC", lw: 0.75 });
  s.addImage({ path: icon(ic), x: 0.68, y: y + 0.12, w: 0.52, h: 0.52 });
  txt(s, [{ text: nr + "  ", options: { color: RED, bold: true } }, { text: name, options: { bold: true } }], { x: 1.4, y, w: 5.1, h: 0.76, valign: "middle" });
});

// Aufträge
rect(s, 6.9, 1.2, 5.9, 2.55, LIGHT2);
txt(s, [{ text: "Alle anderen", options: { bold: true, breakLine: true } }, { text: "notieren zu jeder Rolle ein Stichwort: Was war damals anders als heute?", options: {} }], { x: 7.15, y: 1.35, w: 5.45, h: 2.3 });
rect(s, 6.9, 3.95, 5.9, 2.8, "FCEDEC", { line: RED, lw: 1.5 });
txt(s, [{ text: "Nach jedem Vortrag", options: { bold: true, color: RED, breakLine: true } }, { text: "bekommt jeder eine Frage zum Inhalt und eine Frage zu den Quellen.", options: {} }], { x: 7.15, y: 4.1, w: 5.45, h: 2.5 });
txt(s, "Vortragende: Rollenkarte und Quellen bereithalten.", { x: 0.5, y: 6.75, w: 12.3, h: 0.5, bold: true, color: GREEN });

s.addNotes("Ansage: „Die Präsentationen vom letzten Montag gehen weiter – in dieser Reihenfolge. Alle anderen schreiben im Heft mit.“ Bewertung mit dem Bewertungsraster (Bewertungsraster_Vortraege): je 10 Punkte Inhalt, Sprache, Flüssigkeit, Interaktion; danach an jeden Schüler einzeln eine Verständnis- und eine Quellenfrage (vorbereitete Fragen auf dem Bogen der Rolle). Optional vorher Seite 1 des Rasters (Kriterien) zeigen.");

// ===== Folie 2: Lektüre besorgen =====
{
  const b = pres.addSlide();
  b.background = { color: WHITE };
  rect(b, 0, 0, 13.333, 1.0, NAVY, { r: 0 });
  b.addImage({ path: icon("buch"), x: 0.45, y: 0.17, w: 0.66, h: 0.66 });
  txt(b, "Unsere nächste Lektüre", { x: 1.3, y: 0, w: 8.5, h: 1.0, fontFace: HEAD, fontSize: 30, bold: true, color: WHITE, valign: "middle" });
  rect(b, 10.2, 0.15, 2.8, 0.7, RED, { r: 0.12 });
  txt(b, "ab Do 17.12.", { x: 10.2, y: 0.15, w: 2.8, h: 0.7, bold: true, color: WHITE, align: "center", valign: "middle" });
  rect(b, 0.6, 1.35, 3.0, 4.3, "FFD400", { r: 0.04 });
  for (let k = 0; k < 6; k++) b.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 2.9 + k * 0.45, w: 3.0, h: 0.2, fill: { color: "2BA7D9" }, line: { type: "none" } });
  b.addShape(pres.shapes.RECTANGLE, { x: 0.85, y: 1.6, w: 2.5, h: 1.05, fill: { color: WHITE }, line: { type: "none" } });
  txt(b, [{ text: "Heinrich von Kleist", options: { breakLine: true } }, { text: "Michael Kohlhaas", options: { bold: true } }], { x: 0.95, y: 1.65, w: 2.3, h: 0.95, fontFace: HEAD, fontSize: 16, valign: "middle" });
  txt(b, "Reclam XL · Text und Kontext", { x: 0.6, y: 5.75, w: 3.0, h: 0.4, fontSize: 14, color: MUTED, align: "center" });
  txt(b, [
    { text: "Heinrich von Kleist: Michael Kohlhaas", options: { bold: true, breakLine: true } },
    { text: "Reclam XL – Text und Kontext (Nr. 16144), ca. 6,40 €", options: { breakLine: true } },
    { text: "mit Worterklärungen und Materialien", options: { color: MUTED } },
  ], { x: 4.1, y: 1.35, w: 8.7, h: 1.8, paraSpaceAfter: 6 });
  rect(b, 4.1, 3.3, 8.7, 1.35, LIGHT2);
  txt(b, [{ text: "Auch möglich: ", options: { bold: true } }, { text: "die gelbe Reclam-Ausgabe – seiten- und zeilengleich." }], { x: 4.35, y: 3.3, w: 8.3, h: 1.35, valign: "middle" });
  rect(b, 4.1, 4.85, 8.7, 1.35, "FCEDEC", { line: RED, lw: 1.5 });
  txt(b, [{ text: "Notlösung: ", options: { bold: true, color: RED } }, { text: "Text online (z. B. Projekt Gutenberg) – Achtung: andere Seitenzahlen." }], { x: 4.35, y: 4.85, w: 8.3, h: 1.35, valign: "middle" });
  txt(b, "Bitte noch nicht vorauslesen – wir beginnen gemeinsam.", { x: 0.5, y: 6.6, w: 12.3, h: 0.6, bold: true, color: GREEN });
  b.addNotes("Ansage: „Für unsere nächste Lektüre braucht jeder ab Donnerstag, 17.12., ein eigenes Buch – am besten genau diese Ausgabe, damit wir alle dieselben Seitenzahlen haben. Die gelbe Reclam-Ausgabe geht auch, sie ist seitengleich. Bitte noch nicht vorauslesen – wir beginnen gemeinsam.“ Angaben laut Produktbeschreibung (Reclam XL Nr. 16144, Hrsg. Kellermann/Scholz; seiten- und zeilengleich mit der Universal-Bibliothek). Notlösung: Online-Text (gemeinfrei), Seitenzahlen weichen ab.");
}

pres.writeFile({ fileName: path.join(__dirname, "..", "Internetrallye", "Folie_Fortsetzung_Praesentationen.pptx") });
