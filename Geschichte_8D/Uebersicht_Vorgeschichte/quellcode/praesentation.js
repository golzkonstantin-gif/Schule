const pptxgen = require("pptxgenjs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Übersicht Vorgeschichte (8D)";
const NAVY = "1E2761", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", ICE = "CADCFC", WHITE = "FFFFFF", RED = "D9534F", GOLD = "E8A33D", GREEN = "2E9E6B";
const HEAD = "Cambria", BODY = "Calibri", AVIVA = ["A", "V", "I", "V", "A"];
let pageNo = 0;
const txt = (s, text, o) => s.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: 18, color: NAVY, margin: 0, valign: "top" }, o));
const box = (s, x, y, w, h, fill, o = {}) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill }, line: o.line ? { color: o.line, width: 1.5 } : { type: "none" } });
const circ = (s, n, x, y, d, col) => { s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: col }, line: { type: "none" } }); txt(s, String(n), { x, y, w: d, h: d, fontSize: 18, bold: true, color: WHITE, align: "center", valign: "middle" }); };
function slide(kicker, title, notes) {
  const s = pres.addSlide(); pageNo++; s.background = { color: WHITE };
  txt(s, kicker.toUpperCase(), { x: 0.6, y: 0.35, w: 9, h: 0.3, fontSize: 13, color: MUTED, charSpacing: 2, bold: true });
  AVIVA.forEach((l, i) => { const x = 10.0 + i * 0.55; s.addShape(pres.shapes.OVAL, { x, y: 0.3, w: 0.44, h: 0.44, fill: { color: i === 1 ? RED : LIGHT2 }, line: { type: "none" } }); txt(s, l, { x, y: 0.3, w: 0.44, h: 0.44, fontSize: 14, bold: true, color: i === 1 ? WHITE : MUTED, align: "center", valign: "middle" }); });
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 0.72, w: 1.2, h: 0.05, fill: { color: GOLD }, line: { type: "none" } });
  txt(s, title, { x: 0.6, y: 0.85, w: 12.1, h: 0.7, fontFace: HEAD, fontSize: 34, bold: true });
  txt(s, "Übersicht · Geschichte 8D", { x: 0.6, y: 7.12, w: 6, h: 0.25, fontSize: 10, color: MUTED });
  if (notes) s.addNotes(notes);
  return s;
}
const bar = (s, runs) => { box(s, 0.6, 6.25, 12.15, 0.8, NAVY); s.addText(runs, { isTextBox: true, x: 0.9, y: 6.25, w: 11.6, h: 0.8, fontFace: BODY, fontSize: 27, color: WHITE, valign: "middle", margin: 0 }); };
const LET = require("./daten.js").LETTER;
const SHORT = [["17. Juni 1789", "Nationalversammlung"], ["20. Juni 1789", "Ballhausschwur"], ["14. Juli 1789", "Sturm auf die Bastille"], ["4. August 1789", "Vorrechte abgeschafft"], ["26. August 1789", "Erklärung der Menschenrechte"]];
// Fortschrittsleiste: 14 Punkte, bis "upto" gefüllt
function dots(s, upto, from) { for (let i = 1; i <= 5; i++) { const x = 0.6 + (i - 1) * 2.6; s.addShape(pres.shapes.OVAL, { x, y: 1.62, w: 0.3, h: 0.3, fill: { color: i >= from && i <= upto ? RED : i < from ? NAVY : LIGHT2 }, line: { type: "none" } }); } s.addShape(pres.shapes.LINE, { x: 0.75, y: 1.77, w: 10.4, h: 0, line: { color: ICE, width: 1 } }); }

// 1 Auftrag
{
  const s = slide("Vorwissen aktivieren · Übung 1", "Die Vorgeschichte in der richtigen Reihenfolge",
    "Dient dem Ziel „Ich kann die Ereignisse von 1715 bis zur Menschenrechtserklärung in die richtige Reihenfolge bringen“. Ansage: „Stifte liegen. Ihr hört nur zu. Jetzt arbeitet ihr zu zweit. Flüsterstufe. Nur dein Partner hört dich. Die Aufgabe steht an der Tafel.“ Jede Person hat Blatt und Schnipsel. Die Schnipsel haben kein Datum: Die Klasse muss die Ereignisse deuten und ihr Vorwissen nutzen. Legt, nicht kleben. Durch die Reihen gehen, nichts verraten. Wer fertig ist: Stift hinlegen.");
  box(s, 0.6, 1.7, 12.15, 3.3, LIGHT2);
  ["Lege die 5 Schnipsel in die richtige Reihenfolge.", "Begründe deinem Partner: Warum kommt dieses Ereignis vor dem nächsten?", "Die Buchstaben ergeben in der richtigen Reihenfolge ein Lösungswort. Noch nicht kleben."].forEach((st, i) => { circ(s, i + 1, 0.85, 1.95 + i * 1.0, 0.5, NAVY); txt(s, st, { x: 1.65, y: 1.95 + i * 1.0, w: 10.8, h: 0.9, fontSize: 27, bold: true }); });
  bar(s, [{ text: "Zeit: ", options: { bold: true } }, { text: "3 Min. · zu zweit · Flüsterstufe      ", options: {} }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: ICE } }]);
}
// 2 bis 4 Kontrolle
const groups = [[1, 5, "Kontrolle: Felder 1 bis 5", "Aufdecken, Feld für Feld. Frage bei jedem Feld: „Warum steht es vor dem nächsten?“ Stichproben 2 bis 3 Personen. 17. Juni vor 20. Juni: Der König erkennt die Versammlung nicht an. 14. Juli: Aufstände und Bastille, 4. August: Der König kontrolliert nicht mehr alles. Verbessern mit Grün (noch nicht kleben)."]];
groups.forEach(([a, b, title, note]) => {
  const s = slide("Vorwissen aktivieren · Kontrolle", title, "Ansage: „Stifte liegen. Ihr hört nur zu. Vergleicht und verbessert mit Grün.“ " + note);
  dots(s, b, a);
  const n = b - a + 1, rh = 0.78;
  for (let i = 0; i < n; i++) {
    const k = a + i - 1, y = 2.1 + i * rh;
    box(s, 0.6, y, 12.15, rh - 0.1, i % 2 ? WHITE : LIGHT, { line: LIGHT2 });
    circ(s, k + 1, 0.75, y + 0.12, 0.5, NAVY);
    txt(s, SHORT[k][0], { x: 1.5, y, w: 3.6, h: rh - 0.1, fontSize: 27, bold: true, color: RED, valign: "middle" });
    circ(s, LET[k + 1], 12.1, y + 0.09, 0.5, RED); txt(s, SHORT[k][1], { x: 5.2, y, w: 6.8, h: rh - 0.1, fontSize: 27, fontFace: HEAD, valign: "middle" });
  }
  bar(s, [{ text: "Jetzt: ", options: { bold: true } }, { text: "Lösungswort RECHT. Schreibe das Datum auf jeden Schnipsel.", options: {} }]);
});
// 5 Kleben und deshalb
{
  const s = slide("Vorwissen aktivieren · Zusammenhang", "Jetzt kleben, dann: Wie hängt das zusammen?",
    "Ansage: „Jetzt klebt ihr auf. Stifte liegen erst danach.“ (0,5 Min.) Danach zwei Pfeile gemeinsam. Erwartung: 1 zu 2: Der König erkennt die Nationalversammlung nicht an, deshalb sperrt er den Saal, deshalb der Ballhausschwur. 3 zu 4: Bastille und Aufstände zeigen, dass der König nicht mehr alles kontrolliert, deshalb geben Klerus und Adel nach (aus Angst vor weiteren Aufständen). Danach zwei Sätze (Folie 6).");
  [["1  17. Juni →  2  20. Juni", "Warum der Ballhausschwur?"], ["3  Bastille →  4  4. August", "Warum geben Klerus und Adel nach?"]].forEach(([l, q], i) => {
    const y = 1.8 + i * 1.7;
    box(s, 0.6, y, 12.15, 1.5, LIGHT2); txt(s, l, { x: 0.9, y, w: 5.4, h: 1.5, fontSize: 27, bold: true, color: RED, valign: "middle" }); txt(s, "deshalb: " + q, { x: 6.4, y, w: 6.2, h: 1.5, fontSize: 27, fontFace: HEAD, valign: "middle" });
  });
  bar(s, [{ text: "Jetzt: ", options: { bold: true } }, { text: "Zeichne die zwei Pfeile mit „deshalb“.", options: {} }]);
}
// 6 Pruefaufgabe
{
  const s = slide("Vorwissen aktivieren · Prüfaufgabe", "Warum gaben Klerus und Adel am 4. August nach?",
    "Dient dem Ziel „erklären, warum die Ereignisse aufeinander folgen“. Ansage: „Jetzt arbeitet ihr allein. Die Aufgabe steht an der Tafel.“ 1 Minute ins Heft. Stichprobe bei 2 bis 3 Personen. Erwartung (Auswahl): Klerus und Adel gaben nach, weil sie Angst vor weiteren Aufständen hatten. Nach dem Sturm auf die Bastille war der König nicht mehr sicher, deshalb musste er nachgeben. Bei Zeitnot nur mündlich. Danach: Gelenk zur Stunde: „Das war der Weg bis 1789. Heute: für wen galten diese Rechte?“");
  box(s, 0.6, 1.7, 12.15, 3.6, LIGHT2);
  ["Schreibe zwei Sätze ins Heft.", "Klerus und Adel gaben nach, weil …", "Nach dem Sturm auf die Bastille …, deshalb …"].forEach((st, i) => { circ(s, i + 1, 0.85, 1.95 + i * 1.05, 0.5, i === 0 ? NAVY : RED); txt(s, st, { x: 1.65, y: 1.95 + i * 1.05, w: 10.8, h: 0.9, fontSize: 27, bold: i === 0, fontFace: i === 0 ? BODY : HEAD }); });
  bar(s, [{ text: "Zeit: ", options: { bold: true } }, { text: "1 Min. · allein · leise      ", options: {} }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: ICE } }]);
}
pres.writeFile({ fileName: "../Praesentation_Uebersicht_Vorgeschichte_8D.pptx" }).then(() => console.log("ok"));
