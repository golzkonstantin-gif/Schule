// Folien „Wem können wir trauen? – Glaubwürdigkeit bepunkten“ (Einzelstunde, 45 Min.). Schlank: je Phase eine Folie „Jetzt – Am Ende – Danach“, Moderation in den Notizen.
const D = require("./data.js");
const T = require("./thukydides.js");
const pptxgen = require("pptxgenjs");
const OUT = process.argv[2];
const C = { dark: "2B2318", terra: "AD4426", sand: "F4ECDE", gold: "D9A441", muted: "5A5044", soft: "998C77", white: "FFFFFF", green: "3C783C" };
const pres = new pptxgen(); pres.layout = "LAYOUT_16x9"; pres.title = D.titel;
const H = "Cambria", B = "Calibri", MIN = 27, TITLE = 34, PH = ["A", "V", "I", "V", "A"];
const txt = (s, text, o) => s.addText(text, { isTextBox: true, fontFace: B, color: C.dark, margin: 0, valign: "top", fontSize: MIN, ...o });
const num = s => { s.slideNumber = { x: 9.3, y: 5.3, w: 0.4, h: 0.25, fontFace: B, fontSize: 12, color: C.soft, align: "right" }; };
function aviva(s, k) { PH.forEach((l, i) => s.addText(l, { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.06, x: 7.15 + i * 0.5, y: 0.12, w: 0.44, h: 0.44,
  fill: { color: i === k ? C.terra : C.sand }, color: i === k ? C.white : C.soft, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 })); }
const tag = (s, t, fill = C.dark, color = C.white) => s.addText(t, { isTextBox: true, shape: pres.shapes.ROUNDED_RECTANGLE, rectRadius: 0.08, x: 6.55, y: 0.66, w: 3.0, h: 0.5,
  fill: { color: fill }, color, fontFace: B, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
const loesung = s => tag(s, "Lösung", C.gold, C.dark);
const title = (s, t, k) => { aviva(s, k); txt(s, t, { x: 0.45, y: 0.15, w: 6.0, h: 1.05, fontSize: TITLE, bold: true, fontFace: H, valign: "middle" }); };
function panel(s, t, x, y, w, h, o = {}) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.06, fill: { color: o.fill || C.white }, line: { color: o.line || C.terra, width: o.lw || 2 } });
  txt(s, t, { x: x + 0.2, y, w: w - 0.4, h, color: o.color || C.dark, bold: o.bold, valign: "middle", align: o.align, italic: o.italic });
}
function steps(s, items, y, gap, h = 0.55) { items.forEach((t, i) => {
  s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + i * gap + (h - 0.5) / 2, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
  txt(s, t, { x: 1.1, y: y + i * gap, w: 8.45, h, valign: "middle" }); }); }
const verstehen = (s, y = 4.35) => panel(s, "Vor dem Start: Was macht ihr als Erstes? Was habt ihr am Ende?", 0.45, y, 9.1, 0.95, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
const slide = (bg = C.white) => { const s = pres.addSlide(); s.background = { color: bg }; return s; };
function verlauf(k, gelenk, phase) {
  const s = slide(); title(s, "Wo stehen wir?", phase); tag(s, "Verlauf");
  D.verlauf.forEach((t, i) => { const y = 1.3 + i * 0.8, aktiv = i === k, fertig = i < k;
    s.addText(fertig ? "✓" : String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.07, w: 0.56, h: 0.56, fill: { color: aktiv ? C.terra : fertig ? C.sand : C.white }, line: { color: aktiv ? C.terra : C.soft, width: 2 }, color: aktiv ? C.white : C.muted, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.2, y, w: 8.35, h: 0.7, valign: "middle", bold: aktiv, color: aktiv ? C.terra : fertig ? C.soft : C.dark }); });
  num(s); s.addNotes("Gelenksatz: " + gelenk); }
const bild = (s, path, notes) => { s.addImage({ path, x: 0.95, y: 1.25, w: 8.1, h: 4.25 }); num(s); s.addNotes(notes); };

// Moderation in den Notizen, immer gleich gegliedert: ZEIT – SAGEN (wörtlich) – TUN – FRAGEN (Stichproben) – WARNUNG – ÜBERGANG (Gelenksatz).
const notiz = o => [
  o.zeit && "ZEIT: " + o.zeit,
  o.sagen && "SAGEN: " + o.sagen,
  o.tun && "TUN: " + o.tun,
  o.fragen && "FRAGEN (Stichproben, neutral reagieren): " + o.fragen,
  o.warnung && "WARNUNG VOR DEM FEHLER: " + o.warnung,
  o.uebergang && "ÜBERGANG: " + o.uebergang,
].filter(Boolean).join("\n\n");
// Phasenfolie: Jetzt (Schritte) – Am Ende – Danach.
function phase(nr, name, k, zeit, schritte, amEnde, danach, notes) {
  const s = slide(); title(s, "Phase " + nr + ": " + name, k); tag(s, zeit);
  schritte.forEach((t, i) => { const y = 1.3 + i * 0.62;
    s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.03, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.1, y, w: 8.45, h: 0.56, valign: "middle" }); });
  txt(s, [{ text: "Am Ende: ", options: { bold: true, color: C.terra } }, { text: amEnde }], { x: 0.45, y: 3.85, w: 9.1, h: 0.5, valign: "middle" });
  panel(s, "Danach: " + danach, 0.45, 4.45, 9.1, 0.8, { fill: C.dark, line: C.dark, color: C.gold, bold: true });
  num(s); s.addNotes(notiz(notes)); return s; }

// 1 Ziel und Ablauf
{ const s = slide(); aviva(s, 0);
  txt(s, "Wem können wir trauen?", { x: 0.45, y: 0.15, w: 6.6, h: 1.05, fontSize: TITLE, bold: true, fontFace: H, valign: "middle" });
  txt(s, D.ziel, { x: 0.45, y: 1.3, w: 9.1, h: 0.95, bold: true, color: C.terra, valign: "middle" });
  D.phasen.forEach(([t, m], i) => { const y = 2.5 + i * 0.68;
    s.addText(String(i + 1), { isTextBox: true, shape: pres.shapes.OVAL, x: 0.45, y: y + 0.02, w: 0.5, h: 0.5, fill: { color: C.terra }, color: C.white, fontFace: H, fontSize: MIN, bold: true, align: "center", valign: "middle", margin: 0 });
    txt(s, t, { x: 1.1, y, w: 6.5, h: 0.55, valign: "middle" });
    txt(s, m + " Min.", { x: 7.6, y, w: 1.95, h: 0.55, valign: "middle", align: "right", color: C.muted }); });
  num(s); s.addNotes(notiz({ zeit: "0–2 Min. · Ankommen (A)",
    tun: "Die Gruppen sitzen wieder wie in der Doppelstunde (Tische 1–3). Quellenblätter, Expertenkarte und Tabelle aus dem Heft liegen bereit.",
    sagen: "„Letztes Mal habt ihr die vier Quellen in der Gruppe besprochen. Heute entscheidet ihr: Wie glaubwürdig ist jede Quelle? Dafür vergebt ihr Punkte – und begründet sie. " + D.ziel + "“",
    uebergang: "„Zuerst prüfen wir, ob ihr die vier Autoren noch kennt – ohne das könnt ihr nicht bepunkten.“" })); }

// 2 Phase 1
phase(1, "Wiederholung", 1, "allein · 4 Min.",
  ["Korrigiere die zwei Behauptungen im Heft. (2 Min.)", "Vergleiche mit der Lösung. (2 Min.)"],
  "zwei korrigierte Sätze im Heft", "Kriterien für Glaubwürdigkeit finden",
  { zeit: "2–6 Min. · Vorwissen (V), Wissens-Check", sagen: "„Hefter zu. Korrigiert jede Behauptung in einem Satz.“",
    fragen: "nach der Lösung: „Woher hat Plutarch sein Wissen?“ – „Warum lobt ein Athener Sparta?“" });
// 3 Behauptungen
{ const s = slide(); title(s, "Stimmt das?", 1); tag(s, "allein · 2 Min.");
  D.falsch.forEach(([f], i) => panel(s, f, 0.45, 1.5 + i * 1.5, 9.1, 1.2, { line: C.soft }));
  num(s); s.addNotes(notiz({ tun: "Herumgehen, im Heft mitlesen." })); }
// 4 Lösung
{ const s = slide(); title(s, "Lösung", 1); loesung(s);
  D.falsch.forEach(([, r], i) => panel(s, r, 0.45, 1.5 + i * 1.5, 9.1, 1.2, { line: C.green }));
  num(s); s.addNotes(notiz({ uebergang: "„Die Perikles-Rede hat Thukydides geschrieben. Er hat als einer der Ersten aufgeschrieben, wie man die Wahrheit über die Vergangenheit findet. Aus seinem Text erarbeitet ihr jetzt selbst die Kriterien, mit denen ihr danach die Quellen bepunktet.“" })); }

// 5 Phase 2
phase(2, "Kriterien", 2, "10 Min.",
  ["Lies Thukydides allein und markiere. (4 Min.)", "Notiere vier Kriterien mit Zeilen. (2 Min.)", "Vergleicht sie mit dem Raster. (4 Min.)"],
  "Kriterien im Heft, Raster verstanden", "Gruppe: Bepunktet die Quellen A–D",
  { zeit: "6–16 Min. · Informieren (I) – erst erarbeitet, dann gesichert",
    tun: "Blatt Thukydides_Kriterien austeilen. Aufgabenverständnis: „Was macht ihr als Erstes? Was steht am Ende im Heft?“ Nach 6 Min.: Stichproben (je ein Kriterium mit Zeile), dann Folie 6, dann Raster austeilen und Folie 7.",
    sagen: "„Herausarbeiten heißt: Thukydides schreibt keine Liste – ihr erschließt aus dem Text, worauf er achtet.“",
    warnung: "Nicht die Beispiele (Hipparchos, Spartas Könige) als Kriterium notieren – sondern was Thukydides daraus folgert." });
// 6 Kriterien bei Thukydides
{ const s = slide(); title(s, "Thukydides' Kriterien", 2); loesung(s);
  [["selbst dabei, nicht vom Erstbesten", "Abstand"], ["einer Seite gewogen", "Haltung"], ["Dichter übertreiben, Erzähler gefallen", "Absicht"], ["nachprüfen statt übernehmen", "Tatsachen"], ["Zeugen berichten nicht dasselbe", "vergleichen"]].forEach(([a, b], i) => {
    const y = 1.3 + i * 0.8;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.7, rectRadius: 0.06, fill: { color: C.sand }, line: { color: C.sand } });
    txt(s, "„" + a + "“", { x: 0.65, y, w: 6.2, h: 0.7, valign: "middle", italic: true });
    txt(s, "→ " + b, { x: 6.9, y, w: 2.6, h: 0.7, valign: "middle", bold: true, color: C.terra }); });
  num(s); s.addNotes(notiz({ zeit: "12–14 Min.",
    sagen: "„Was ihr gefunden habt, steckt in unserem Raster: Abstand, Haltung, Absicht, Tatsachen. Und Thukydides vergleicht Zeugen – das macht ihr gleich, wenn ihr die vier Quellen nebeneinanderlegt.“",
    tun: "Erwartete Kriterien mit Zeilen: " + T.kriterien.map(([k, z, r]) => k + " (" + z + ") → " + r).join(" · ") })); }
// 7 Raster
{ const s = slide(); title(s, "Das Raster", 2); tag(s, "Werkzeug");
  const rows = [["", "2 Punkte", "0 Punkte"], ["Abstand", "Augenzeuge", "Jahrhunderte später"], ["Haltung", "prüfend", "Bewunderer, Gegner"], ["Absicht", "erklären", "loben, abwerten"], ["Tatsachen", "konkret", "nur Wertungen"], ["Was fehlt?", "nichts: 0", "Lücke: −1"]];
  rows.forEach(([a, b, c], i) => { const y = 1.25 + i * 0.68;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.62, fill: { color: i ? C.sand : C.dark }, line: { color: C.white, width: 1 } });
    txt(s, a, { x: 0.6, y, w: 2.6, h: 0.62, bold: true, valign: "middle", color: i ? C.terra : C.white });
    txt(s, b, { x: 3.25, y, w: 2.9, h: 0.62, valign: "middle", bold: !i, color: i ? C.dark : C.gold });
    txt(s, c, { x: 6.2, y, w: 3.3, h: 0.62, valign: "middle", bold: !i, color: i ? C.dark : C.gold }); });
  num(s); s.addNotes(notiz({ zeit: "14–15 Min.",
    sagen: "„Das Raster fasst Thukydides' Kriterien in Punkte. Abstand: War er dabei? Haltung: Ist er Partei? Absicht: Will er erklären oder loben? Tatsachen: Gibt es Überprüfbares? Dazwischen gibt es immer 1 Punkt. Und für jede wichtige Lücke zieht ihr einen Punkt ab. Höchstens 8 Punkte.“",
    warnung: "Die Zahl allein zählt nicht – jede Punktzahl braucht einen Grund aus der Quelle.",
    fragen: "„Wie viele Punkte gibt es beim Abstand für Plutarch?“ (0: 500 Jahre später)" })); }
// 8 Beispiel
{ const s = slide(); title(s, "Beispiel: Pseudo-Xenophon", 2); loesung(s);
  D.modell.forEach(([a, p, g], i) => { const y = 1.25 + i * 0.68, last = i === D.modell.length - 1;
    s.addShape(pres.shapes.RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.62, fill: { color: last ? C.dark : C.sand }, line: { color: C.white, width: 1 } });
    txt(s, a, { x: 0.6, y, w: 2.6, h: 0.62, bold: true, valign: "middle", color: last ? C.gold : C.terra });
    txt(s, p, { x: 3.25, y, w: 0.8, h: 0.62, bold: true, valign: "middle", align: "center", color: last ? C.gold : C.dark });
    txt(s, g, { x: 4.2, y, w: 5.3, h: 0.62, valign: "middle", color: last ? C.white : C.dark }); });
  num(s); s.addNotes(notiz({ zeit: "15–16 Min. · Modell, kurz",
    sagen: "„Ein Beispiel, das ihr kennt: Pseudo-Xenophon. Er lebt in Athen – Abstand 2. Gegner der Demokratie – Haltung 0. Streitschrift – Absicht 0. Einige Tatsachen, viel Wertung – 1. Zusammen 3 von 8.“",
    uebergang: "„So bepunktet ihr jetzt in eurer Gruppe die Quellen A bis D. Am Ende hat jeder ein ausgefülltes Raster und einen Begründungssatz.“" })); }

// 8 Phase 3
phase(3, "Gruppe", 3, "Gruppe · 15 Min.",
  ["Bepunktet zusammen die Quellen A–D. (10 Min.)", "Ordnet die Quellen nach Punkten. (1 Min.)", "Schreibe allein deinen Begründungssatz. (4 Min.)"],
  "Raster mit Punkten und dein Satz", "Wir vergleichen die Punkte aller Gruppen",
  { zeit: "16–31 Min. · Verarbeiten (V), Gruppe",
    sagen: "„Jeder Experte schlägt für seine Quelle Punkte vor und begründet sie; die Gruppe entscheidet. Tragt die Punkte ins Raster ein. Dann ordnet ihr die Quellen. Zum Schluss schreibt jeder allein: " + D.satzanfang + "“",
    tun: "Aufgabenverständnis: „Was macht ihr als Erstes? Was habt ihr am Ende?“ Herumgehen; bei „Was fehlt?“ nachfragen: „Wer kommt in eurer Quelle nicht vor?“",
    warnung: "Nicht nur addieren: Jede Punktzahl braucht einen Grund aus der Quelle." });

// 9 Phase 4
phase(4, "Auswerten", 4, "Plenum · 14 Min.",
  ["Nennt eure Punkte – ich trage sie ein. (3 Min.)", "Begründet die Unterschiede. (3 Min.)", "Schreibe allein deinen Rat. (5 Min.)"],
  "dein Rat im Heft", "Präsentationen zum Peloponnesischen Krieg",
  { zeit: "31–45 Min. · Auswerten (A) – nie streichen; 31–34 Punkte eintragen, 34–37 Unterschiede begründen",
    tun: "Tafeltabelle (Gruppe 1–3 × Quelle A–D, Summen) – jede Gruppe nennt vom Platz aus ihre Summen, du trägst ein. Abweichungen markieren.",
    fragen: D.diskussion.join("  ") });
// 10 Mögliche Bepunktung
{ const s = slide(); title(s, "Eine mögliche Bepunktung", 4); loesung(s);
  const kurz = { A: "Augenzeuge, aber Lob; Heloten fehlen", B: "500 Jahre später, zweite Hand", C: "Lobrede im Krieg; Lücken", D: "prüft mit Zahlen; Rückschau" };
  D.quellen.forEach(([k, n], i) => { const y = 1.3 + i * 0.98;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.45, y, w: 9.1, h: 0.86, rectRadius: 0.06, fill: { color: k === "D" ? C.dark : C.sand }, line: { color: C.sand } });
    txt(s, k + " " + n, { x: 0.65, y, w: 3.0, h: 0.86, bold: true, valign: "middle", color: k === "D" ? C.gold : C.terra });
    txt(s, D.erwartung[k][5], { x: 3.6, y, w: 0.7, h: 0.86, bold: true, valign: "middle", align: "center", color: k === "D" ? C.gold : C.dark });
    txt(s, kurz[k], { x: 4.4, y, w: 5.05, h: 0.86, valign: "middle", color: k === "D" ? C.white : C.dark }); });
  num(s); s.addNotes(notiz({ zeit: "37–38 Min.",
    sagen: "„Das ist eine mögliche Bepunktung, keine einzig richtige. Entscheidend ist: Habt ihr jede Zahl begründet? Und: Punkte sagen nicht alles – Plutarch hat zwar mehr Punkte als Xenophon, aber sein Wissen stammt von Xenophon und Aristoteles.“" })); }
// 11 Dein Rat
{ const s = slide(); title(s, "Dein Rat", 4); tag(s, "allein · 5 Min.");
  txt(s, D.abschluss, { x: 0.45, y: 1.3, w: 9.1, h: 2.6, bold: true, valign: "middle" });
  panel(s, "„Ich rate dir, …, weil …“ – nutze deine Punkte als Beleg.", 0.45, 4.1, 9.1, 1.1, { fill: C.sand, line: C.sand });
  num(s); s.addNotes(notiz({ zeit: "38–45 Min. · 38–43 schreiben, 43–45 zwei vorlesen, Folie 1: Ziel erreicht?",
    sagen: "„Jetzt allein: Berate deinen Mitschüler – und nutze eure Punkte als Beleg.“",
    fragen: "Prüfkriterien: Position (Rat) – Sachargument (Punkte, Abstand, Absicht, Lücken) – „weil“." })); }

pres.writeFile({ fileName: OUT }).then(() => console.log("done"));
