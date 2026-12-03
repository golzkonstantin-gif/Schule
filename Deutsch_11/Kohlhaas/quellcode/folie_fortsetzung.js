// Eine Folie: Fortsetzung der Rallye-Vorträge (Mo 7.12.) – 16:9, 27 pt
const pptxgen = require("pptxgenjs");
const path = require("path");
const icon = (n) => path.join(__dirname, "icons", n + ".png");
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", WHITE = "FFFFFF", RED = "D9534F", GOLD = "E8A33D", GREEN = "2E9E6B";
const HEAD = "Cambria", BODY = "Calibri", FS = 27;
const OFFEN = [[5, "lehrer", "Lehrer"], [7, "soldat", "Soldat"], [8, "wache", "Stadtwache am Tor"], [9, "arzt", "Arzt"], [10, "jung", "17-Jähriger"]];

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Präsentationen – Fortsetzung";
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

pres.writeFile({ fileName: path.join(__dirname, "..", "Internetrallye", "Folie_Fortsetzung_Praesentationen.pptx") });
