const pptxgen = require("pptxgenjs");
const fs = require("fs");
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "Blitzlesen: Welche Insel ist das?";
const NAVY = "1E2761", NAVY2 = "24306E", MUTED = "5B6B8C", LIGHT = "F4F7FD", LIGHT2 = "EAF0FA", ICE = "CADCFC", WHITE = "FFFFFF";
const RED = "D9534F", GREEN = "2E9E6B", YEL = "E8A33D", BLUE = "3F7CC4", VIO = "7A5BA6", TEAL_ = "2A8C8C";
const HEAD = "Cambria", BODY = "Calibri";
let FOOT = "Mittwoch, 4.11. · Deutsch 7A";
let pageNo = 1;
function txt(slide, text, o) {
  slide.addText(text, Object.assign({ isTextBox: true, fontFace: BODY, fontSize: 16, color: NAVY, margin: 0, valign: "top" }, o));
}
function base(kicker, title, notes) {
  const s = pres.addSlide();
  pageNo++;
  s.background = { color: WHITE };
  txt(s, kicker.toUpperCase(), { x: 0.6, y: 0.4, w: 9, h: 0.3, fontSize: 12, color: MUTED, charSpacing: 2 });
  txt(s, title, { x: 0.6, y: 0.72, w: 12.1, h: 0.7, fontFace: HEAD, fontSize: 32, bold: true });
  txt(s, FOOT, { x: 0.6, y: 7.0, w: 7, h: 0.25, fontSize: 10, color: MUTED });
  txt(s, String(pageNo), { x: 12.2, y: 7.0, w: 0.5, h: 0.25, fontSize: 10, color: MUTED, align: "right" });
  if (notes) s.addNotes(notes);
  return s;
}
function box(s, x, y, w, h, fill, o = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: o.line ? { color: o.line, width: o.lw || 1.5 } : { type: "none" }, rectRadius: o.r ?? 0.08 });
}
function darkBg(s) {
  s.background = { color: NAVY };
  s.addShape(pres.shapes.OVAL, { x: 10.6, y: -1.6, w: 4.6, h: 4.6, fill: { color: NAVY2 }, line: { type: "none" } });
  s.addShape(pres.shapes.OVAL, { x: -1.5, y: 4.6, w: 4.0, h: 4.0, fill: { color: NAVY2 }, line: { type: "none" } });
}
function num(s, n, x, y, col = NAVY, d = 0.5) {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: col }, line: { type: "none" } });
  txt(s, String(n), { x, y, w: d, h: d, fontSize: d * 32, bold: true, color: WHITE, align: "center", valign: "middle" });
}
// Übung im festen Format: Nummer + Titel, nummerierte Schritte, Zeit, Arbeitsform, „Fertig? Stift hinlegen“
function uebung(kicker, title, steps, meta, notes, extra) {
  const s = base(kicker, title, notes);
  steps.forEach((st, i) => {
    const y = 1.75 + i * 0.8;
    num(s, i + 1, 0.6, y);
    txt(s, st, { x: 1.3, y: y + 0.04, w: 11.3, h: 0.7, fontSize: 21, bold: true });
  });
  if (extra) extra(s, 1.75 + steps.length * 0.8 + 0.1);
  box(s, 0.6, 6.25, 12.1, 0.55, LIGHT2);
  txt(s, [{ text: "Zeit: ", options: { bold: true } }, { text: meta + "      " }, { text: "Fertig? Stift hinlegen.", options: { italic: true, color: MUTED } }], { x: 0.85, y: 6.33, w: 11.7, h: 0.4, fontSize: 16 });
  return s;
}

function section(nr, title, sub, col) {
  const s = pres.addSlide();
  darkBg(s);
  box(s, 0.9, 2.05, 2.2, 0.42, col, { r: 0.21 });
  txt(s, "TEIL " + nr, { x: 0.9, y: 2.05, w: 2.2, h: 0.42, fontSize: 12, bold: true, color: WHITE, align: "center", valign: "middle" });
  txt(s, title, { x: 0.9, y: 2.65, w: 12, h: 1.0, fontFace: HEAD, fontSize: 40, bold: true, color: WHITE });
  txt(s, sub, { x: 0.9, y: 3.75, w: 11.5, h: 0.5, fontSize: 20, italic: true, color: ICE });
  pageNo++;
  return s;
}

// ================= Blitzlesen (Methodenkarte Lesetraining): Leseband Woche 5 „Rügen oder Hiddensee?“ =================
// Quelle: Transkript „Woche 5 Rügen oder Hiddensee 10“ (Werbezeile entfernt; „Nikolajkamp“ → „Nikolaikamp“ korrigiert).
// Blitz-Folien wechseln im Präsentationsmodus automatisch (Zeiten siehe SEK); ein Klick schaltet früher weiter.
// Die automatische Weiterschaltung wird nach dem Erzeugen per Python in die Folien-XML geschrieben (blitz_timing.py).
FOOT = "Deutsch 7A · Leseband · Blitzlesen";
const SEK = { silben: 3, woerter: 2, gruppen: 3, saetze: null }; // Sätze: Zeit nach Länge
const TIMING = []; // [Foliennummer, Sekunden]
let slideNo = 0;
const add = (fn) => { const s = pres.addSlide(); slideNo++; fn(s); return s; };

const SILBEN = ["See-pferd-chen", "Kra-ni-che", "Vo-gel-schutz-ge-bie-te", "Schutz-pa-tron", "See-fah-rer", "Künst-ler", "Hoch-land", "Steil-küs-te", "Wahr-zei-chen", "Leucht-turm", "Dorn-busch", "Sand-dorn", "Vi-ta-mi-ne", "Ge-trän-ke", "Sturm-hoch-was-ser"];
const GRUPPEN = ["in der Ostsee", "aus der Luft", "auf dem Weg nach Süden", "ein Kloster", "nach dem heiligen Nikolaus", "der Schutzpatron der Seefahrer", "die Ruhe lieben", "Autos sind verboten", "die schöne Steilküste", "das Wahrzeichen der Insel", "kleine orange Früchte", "17 Kilometer lang", "nur 250 Meter breit", "im Jahr 1864"];
const TEXT = "Diese sonnige und windige Insel liegt in der Ostsee. Aus der Luft sieht sie aus wie ein Seepferdchen. Kraniche auf ihrem Weg nach Süden machen hier Rast. Die Vogelschutzgebiete dürfen nicht betreten werden. Früher stand auf der Insel ein Kloster. Es hieß Nikolaikamp nach dem heiligen Nikolaus. Dieser war nämlich der Schutzpatron der Seefahrer. Der Ort Kloster erinnert noch daran. Viele Künstler verbringen hier den Sommer. Sie lieben die Ruhe, denn Autos sind auf der Insel verboten. Bei Kloster beginnt das Hochland mit seiner schönen Steilküste. Das Hochland heißt Dornbusch. Hier steht das Wahrzeichen der Insel, der Leuchtturm Dornbusch. Ein dorniger Busch ist auf der Insel besonders verbreitet, der Sanddorn. Die kleinen orangen Früchte enthalten viele Vitamine. Daraus werden Getränke, Torten und Eis hergestellt. Die Insel ist 17 Kilometer lang, aber an der schmalsten Stelle nur 250 Meter breit. Hier ist sie schon einmal in zwei Teile zerbrochen. Das war bei einem Sturmhochwasser im Jahr 1864.";
const SAETZE = TEXT.match(/[^.]+\./g).map((x) => x.trim());

// Titel
add((s) => {
  darkBg(s);
  txt(s, "DEUTSCH 7A · LESEBAND · METHODE BLITZLESEN", { x: 0.9, y: 2.0, w: 11, h: 0.4, fontSize: 14, color: ICE, charSpacing: 2 });
  txt(s, "Rügen oder Hiddensee?", { x: 0.9, y: 2.5, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE });
  txt(s, "Blitzlesen – am Ende löst ihr das Rätsel: Welche Insel ist das?", { x: 0.9, y: 3.6, w: 11.5, h: 0.5, fontSize: 22, italic: true, color: ICE });
});
// Ablauf
{ slideNo++;
  const t2 = base("Leseband · Methode", "So geht Blitzlesen", "Methodenkarte Lesetraining: Blitzlesen. Ziel: Lesegeschwindigkeit und Worterkennung. Die Blitz-Folien wechseln im Präsentationsmodus automatisch (Silben 3 s, Wörter 2 s, Wortgruppen 3 s, Sätze je nach Länge). Wer lieber selbst steuert: Präsentation → „Neue Anzeigedauern verwenden“ ausschalten, dann mit Klick weiter und Zeit stoppen.");
  box(t2, 0.6, 1.55, 12.1, 1.0, WHITE, { line: RED, lw: 2.5 });
  txt(t2, [{ text: "Ziel: ", options: { bold: true, color: RED } }, { text: "Ich kann Wörter und Sätze schnell erkennen und flüssig vorlesen.", options: { italic: true } }], { x: 0.9, y: 1.65, w: 11.6, h: 0.8, fontSize: 20, valign: "middle" });
  ["Das Wort erscheint nur kurz.", "Alle lesen es sofort gemeinsam laut vor – so schnell wie möglich.", "Es wird schwerer: Silben → Wörter → Wortgruppen → Sätze.", "Zum Schluss: Welche Insel ist das – Rügen oder Hiddensee? Achtet auf die Hinweise!"].forEach((a, i) => {
    const y = 2.9 + i * 0.8;
    num(t2, i + 1, 0.6, y, NAVY, 0.5);
    txt(t2, a, { x: 1.3, y: y + 0.04, w: 11.3, h: 0.5, fontSize: 21, bold: true });
  });
}
// Rundentitel + Blitzfolien
function runde(nr, titel, sub, items, sek, fs) {
  add((s) => {
    darkBg(s);
    box(s, 0.9, 2.05, 2.2, 0.42, RED, { r: 0.21 });
    txt(s, "RUNDE " + nr, { x: 0.9, y: 2.05, w: 2.2, h: 0.42, fontSize: 12, bold: true, color: WHITE, align: "center", valign: "middle" });
    txt(s, titel, { x: 0.9, y: 2.65, w: 12, h: 1.0, fontFace: HEAD, fontSize: 40, bold: true, color: WHITE });
    txt(s, sub, { x: 0.9, y: 3.75, w: 11.5, h: 0.5, fontSize: 20, italic: true, color: ICE });
    txt(s, "Klick → Start", { x: 0.9, y: 5.6, w: 11.5, h: 0.4, fontSize: 16, color: ICE });
  });
  items.forEach((it, i) => add((s) => {
    s.background = { color: WHITE };
    txt(s, `Runde ${nr} · ${i + 1}/${items.length}`, { x: 0.6, y: 0.35, w: 4, h: 0.3, fontSize: 12, color: MUTED });
    txt(s, it, { x: 0.5, y: 1.2, w: 12.33, h: 4.9, fontFace: BODY, fontSize: fs(it), bold: true, color: NAVY, align: "center", valign: "middle" });
    const t = sek || Math.min(9, Math.max(3, Math.round(it.split(/\s+/).length * 0.45 + 1.5)));
    TIMING.push([slideNo, t]);
  }));
}
runde(1, "Silben", "Lest die Silben gemeinsam – dann das ganze Wort.", SILBEN, SEK.silben, () => 66);
runde(2, "Wörter", "Jetzt schneller: das ganze Wort.", SILBEN.map((w) => w.replace(/-/g, "")), SEK.woerter, () => 72);
runde(3, "Wortgruppen", "Erkennt mehrere Wörter auf einen Blick.", GRUPPEN, SEK.gruppen, () => 60);
runde(4, "Sätze", "Lest den ganzen Satz flüssig vor.", SAETZE, null, (x) => (x.length > 80 ? 42 : x.length > 50 ? 50 : 58));
// Rätsel
add((s) => {
  darkBg(s);
  txt(s, "Welche Insel ist das?", { x: 0.9, y: 1.8, w: 11.5, h: 1.0, fontFace: HEAD, fontSize: 44, bold: true, color: WHITE, align: "center" });
  txt(s, "Rügen  oder  Hiddensee?", { x: 0.9, y: 3.0, w: 11.5, h: 0.9, fontSize: 36, bold: true, color: ICE, align: "center" });
  txt(s, "Nennt zwei Hinweise aus dem Text, die eure Antwort begründen.", { x: 0.9, y: 4.4, w: 11.5, h: 0.6, fontSize: 20, italic: true, color: ICE, align: "center" });
});
{ slideNo++;
  const t2 = base("Leseband · Auflösung", "Hiddensee!", "Begründung mit Hinweisen aus dem Text: Autos verboten · Leuchtturm Dornbusch · Ort Kloster · 17 km lang, an der schmalsten Stelle 250 m. Rügen ist viel größer und hat viel Autoverkehr.");
  txt(t2, "Hinweise aus dem Text:", { x: 0.6, y: 1.6, w: 12, h: 0.5, fontSize: 22, bold: true, color: NAVY });
  ["Autos sind auf der Insel verboten.", "Das Wahrzeichen ist der Leuchtturm Dornbusch.", "Es gibt einen Ort namens Kloster.", "17 Kilometer lang, an der schmalsten Stelle nur 250 Meter breit."].forEach((a, i) => {
    const y = 2.3 + i * 0.85;
    num(t2, "✓", 0.6, y, GREEN, 0.5);
    txt(t2, a, { x: 1.3, y: y + 0.04, w: 11.3, h: 0.5, fontSize: 22 });
  });
  txt(t2, "Rügen ist viel größer – dort fahren überall Autos.", { x: 0.6, y: 5.9, w: 12.1, h: 0.5, fontSize: 18, italic: true, color: MUTED, align: "center" });
}
pres.writeFile({ fileName: __dirname + "/../Blitzlesen_Woche5_Hiddensee.pptx" }).then(() => {
  fs.writeFileSync(__dirname + "/blitz_timing.json", JSON.stringify(TIMING));
});
