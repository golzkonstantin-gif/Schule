// Testdatei für den Folien-Timer: 1 Min., 2 Min., 7 Min., zwei Timer nacheinander (1 + 1 Min.).
const pptxgen = require("pptxgenjs");
const T = require("../pptx_timer.js");
const OUT = process.argv[2];
const pres = new pptxgen(); pres.layout = "LAYOUT_16x9"; pres.title = "Timer-Test";
const timer = T.create(pres);
const C = { dark: "2B2318", terra: "AD4426", muted: "5A5044" };
function folie(titel, text, timers) {
  const s = pres.addSlide();
  s.addText(titel, { x: 0.45, y: 0.3, w: 9.1, h: 0.9, fontFace: "Cambria", fontSize: 34, bold: true, color: C.dark, margin: 0 });
  s.addText(text, { x: 0.45, y: 1.4, w: 9.1, h: 2.6, fontFace: "Calibri", fontSize: 27, color: C.dark, margin: 0, valign: "top" });
  s.slideNumber = { x: 9.3, y: 5.3, w: 0.4, h: 0.25, fontFace: "Calibri", fontSize: 12, color: "998C77", align: "right" };
  timers.forEach(t => timer.add(s, t));
}
folie("Test 1: Timer 1 Minute", "Klicke einmal: Der Balken unten läuft in 1 Minute ab, rechts steht „noch 1 Min.“, danach „Stopp!“.", [{ min: 1 }]);
folie("Test 2: Timer 2 Minuten", "Klicke einmal. Nach 1 Minute springt die Anzeige von „noch 2 Min.“ auf „noch 1 Min.“.", [{ min: 2 }]);
folie("Test 3: Timer 7 Minuten", "So würde es in der Expertenphase aussehen. Läuft der Balken die vollen 7 Minuten?", [{ min: 7 }]);
folie("Test 4: zwei Timer nacheinander", "Erster Klick: „Lesen“ (1 Min.). Zweiter Klick: „Karte“ (1 Min.) – so für Phasen mit zwei Schritten.", [{ min: 1, label: "Lesen" }, { min: 1, label: "Karte" }]);
pres.writeFile({ fileName: OUT }).then(() => timer.finish(OUT)).then(() => console.log("done"));
