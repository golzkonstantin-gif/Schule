// Diktat „Konzentration kann man trainieren“ – Schwerpunkte: Substantive, Substantivierungen, Komma + dass.
// MODE=lehrkraft (Standard): Ablauf, Diktiertext mit Abschnitten, Korrekturhilfe, Zählbogen, Kopiervorlage Fehleranalyse.
// PL=1: Lückendiktat für S-PL (Signalwort sichtbar, Lücke für das substantivierte Wort; Lücken für „, dass“ bzw. „das“) mit polnischen Hinweisen.
// Markup: {N:Signal|Wort} Substantivierung · {D} = „, dass“ · {d:Das} = das (Artikel/Pronomen, Kontrast) · | = Diktierabschnitt · ¶ = Absatz
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, BorderStyle, AlignmentType } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", GREEN = "2E9E6B", GRAY = "9AA3B5", PLC = "5B4A8A";
const PLM = process.env.PL === "1";
const TITEL = "Konzentration kann man trainieren";
const TEXT = "Viele Sportler wissen{D} gute Leistungen kein Zufall sind.| Hinter jedem Erfolg steckt hartes Training.| {d:Das} gilt nicht nur für die Halle,| sondern auch für die Schule.| {N:Beim|Lesen}, {N:beim|Schreiben} und {N:beim|Rechnen}| braucht man ebenfalls Ausdauer und Aufmerksamkeit.¶" +
  "Forscher haben herausgefunden{D} {d:das} Gehirn| wie ein Muskel funktioniert.| Wer regelmäßig übt,| verbessert seine Fähigkeiten.| {N:Das|Wichtigste} ist dabei{D} man sich nicht ablenken lässt.| {d:Das} Handy liegt {N:beim|Lernen}| am besten in einem anderen Zimmer.| Auch kurze Pausen sind wichtig,| damit {d:das} Gehirn sich erholen kann.¶" +
  "Trainer betonen oft{D} Fehler {N:zum|Lernen} gehören.| Ein Fehler, den man erkennt,| ist eine Chance.| Durch {N:das genaue|Überprüfen} der eigenen Arbeit| wird man sicherer.| Am Ende zählt nicht,| wie schnell man fertig ist.| Entscheidend ist{D} man sorgfältig arbeitet.| Wer {d:das} verstanden hat,| wird merken{D} sich die Mühe| im Wettkampf und im Unterricht lohnt.";
const plain = TEXT.replace(/\{D\}/g, ", dass").replace(/\{d:([^}]+)\}/g, "$1").replace(/\{N:([^|]+)\|([^}]+)\}/g, "$1 $2").replace(/[|¶]/g, "");
const WORDS = plain.split(/\s+/).filter((w) => /[A-Za-zÄÖÜäöüß]/.test(w)).length;
const cnt = { N: (TEXT.match(/\{N:/g) || []).length, D: (TEXT.match(/\{D\}/g) || []).length, d: (TEXT.match(/\{d:/g) || []).length };
const SUBST = ["Konzentration", "Sportler", "Leistungen", "Zufall", "Erfolg", "Training", "Halle", "Schule", "Ausdauer", "Aufmerksamkeit", "Forscher", "Gehirn", "Muskel", "Fähigkeiten", "Handy", "Zimmer", "Pausen", "Trainer", "Fehler", "Chance", "Arbeit", "Ende", "Mühe", "Wettkampf", "Unterricht"];

const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 22, bold: o.bold, italics: o.it, color: o.color || "000000", underline: o.u ? {} : undefined });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], alignment: o.align, spacing: { before: o.before || 0, after: o.after ?? 60, line: o.line }, pageBreakBefore: o.pb, indent: o.indent, keepNext: o.keepNext });
const h = (x, o = {}) => p(t(x, { bold: true, size: o.size || 24, color: NAVY, font: "Cambria" }), { before: o.before ?? 160, after: 60, pb: o.pb, keepNext: true });
const b = (style, size, color) => ({ style, size, color });
const bs = (x) => ({ top: x, bottom: x, left: x, right: x });
const W = 11906 - 1600;
const cell = (ch, w, o = {}) => new TableCell({ children: ch, width: { size: w, type: WidthType.DXA }, borders: o.borders || bs(b(BorderStyle.SINGLE, 6, "B9C6E8")), margins: { top: 50, bottom: 50, left: 100, right: 100 } });
const table = (cols, rows) => new Table({ columnWidths: cols, width: { size: cols.reduce((a, c) => a + c, 0), type: WidthType.DXA }, rows: rows.map((r) => new TableRow({ cantSplit: true, children: r.map((c, i) => cell(Array.isArray(c) ? c : typeof c === "string" ? [p(t(c, { size: 20 }), { after: 0 })] : [c], cols[i])) })) });

// Text rendern: mode = "diktat" (mit /), "korrektur" (Schwerpunkte farbig), "luecke" (Lückendiktat)
function render(mode, size = 24, line = 420) {
  return TEXT.split("¶").map((par) => {
    const runs = [];
    par.split(/(\{[^}]+\}|\|)/).filter((x) => x !== "").forEach((seg) => {
      if (seg === "|") { if (mode === "diktat") runs.push(t(" /", { size, bold: true, color: RED })); return; }
      let m;
      if (seg === "{D}") {
        if (mode === "luecke") runs.push(t(" ________", { size, color: GRAY }));
        else if (mode === "korrektur") runs.push(t(",", { size, bold: true, color: RED }), t(" dass", { size, bold: true, color: GREEN }));
        else runs.push(t(", dass", { size }));
      } else if ((m = seg.match(/^\{d:(.+)\}$/))) {
        if (mode === "luecke") runs.push(t("______", { size, color: GRAY }));
        else if (mode === "korrektur") runs.push(t(m[1], { size, u: true, color: NAVY }));
        else runs.push(t(m[1], { size }));
      } else if ((m = seg.match(/^\{N:(.+)\|(.+)\}$/))) {
        if (mode === "luecke") runs.push(t(m[1] + " ", { size }), t("____________", { size, color: GRAY }));
        else if (mode === "korrektur") runs.push(t(m[1] + " ", { size, bold: true, color: RED }), t(m[2], { size, bold: true, color: RED }));
        else runs.push(t(m[1] + " " + m[2], { size }));
      } else runs.push(t(seg, { size }));
    });
    return p(runs, { line, after: 120 });
  });
}

let children, name;
if (!PLM) {
  children = [
    p([t("Diktat: " + TITEL, { bold: true, size: 34, color: NAVY, font: "Cambria" })], { after: 40 }),
    p(t(`Für die Lehrkraft · ${WORDS} Wörter · Schwerpunkte: Substantive, Substantivierungen (${cnt.N}), Komma + dass (${cnt.D}); Kontrast „das“ (${cnt.d})`, { size: 19, it: true, color: MUTED }), { after: 120 }),
    h("Ablauf", { before: 0 }),
    ...[
      ["Stifte liegen. ", "Den ganzen Text einmal vorlesen – die Klasse hört nur zu."],
      ["Diktieren ", "in den markierten Abschnitten ( / ), jeden Abschnitt zweimal. Kommas nicht ansagen (Schwerpunkt), Punkte und Absätze ansagen."],
      ["Noch einmal ganz vorlesen. ", "Die Klasse liest mit und ergänzt Fehlendes."],
      ["Prüfzeit (5 Min.) in Durchgängen: ", "1. Signalwörter (das, beim, zum) markieren → Wort danach groß? 2. Jedes „das“/„dass“ prüfen: Passt „dieses“ oder „welches“? → das, sonst dass. 3. Vor jedem „dass“: Komma? 4. Artikelprobe bei allen anderen Substantiven."],
      ["Danach: ", "Einsammeln. Berichtigung mit der Fehleranalyse (Kopiervorlage, letzte Seite)."],
    ].map(([a, x], i) => p([t(`${i + 1}  `, { bold: true, color: RED }), t(a, { bold: true }), t(x)], { after: 50, indent: { left: 300, hanging: 300 } })),
    p([t("Bewertung: ", { bold: true, size: 19, color: MUTED }), t("nach den Vorgaben der Fachkonferenz. Der Zählbogen auf Seite 2 trennt die Schwerpunktfehler von sonstigen Fehlern – so ist sichtbar, ob die geübten Regeln sitzen.", { size: 19, color: MUTED })], { before: 80, after: 0 }),
    h("Diktiertext"),
    p(t(TITEL, { bold: true, size: 26, font: "Cambria" }), { after: 60 }),
    ...render("diktat", 24, 440),
    // Seite 2: Korrekturhilfe
    h("Korrekturhilfe", { pb: true, before: 0 }),
    p([t("Substantivierung ", { bold: true, size: 19, color: RED }), t("·  ", { size: 19 }), t(", ", { bold: true, size: 19, color: RED }), t("dass ", { bold: true, size: 19, color: GREEN }), t("(Komma rot) ·  ", { size: 19 }), t("das", { size: 19, u: true, color: NAVY }), t(" (Artikel/Pronomen, Kontrast) · alle anderen Substantive sind normal gesetzt und stehen unten in der Liste.", { size: 19 })], { after: 80 }),
    p(t(TITEL, { bold: true, size: 24, font: "Cambria" }), { after: 40 }),
    ...render("korrektur", 22, 360),
    p([t(`Substantive (${SUBST.length} + Überschrift): `, { bold: true, size: 19 }), t(SUBST.join(", "), { size: 19 })], { before: 60, after: 40 }),
    p([t(`Substantivierungen (${cnt.N}): `, { bold: true, size: 19, color: RED }), t([...TEXT.matchAll(/\{N:([^|]+)\|([^}]+)\}/g)].map((m) => m[1] + " " + m[2]).join(", "), { size: 19 })], { after: 40 }),
    p([t(`dass mit Komma (${cnt.D}): `, { bold: true, size: 19, color: GREEN }), t("wissen, dass · herausgefunden, dass · dabei, dass · betonen oft, dass · Entscheidend ist, dass · merken, dass", { size: 19 })], { after: 40 }),
    p([t(`das (${cnt.d}): `, { bold: true, size: 19, color: NAVY }), t("Das gilt · dass das Gehirn · Das Handy · damit das Gehirn · Wer das verstanden hat (+ Das Wichtigste, das genaue Überprüfen)", { size: 19 })], { after: 80 }),
    h("Zählbogen (pro Heft)", { before: 100, size: 22 }),
    table([3800, 1600, 4900], [
      [p(t("Fehlerart", { bold: true, size: 20, color: NAVY }), { after: 0 }), p(t("Anzahl", { bold: true, size: 20, color: NAVY }), { after: 0 }), p(t("Beispiel aus dem Heft", { bold: true, size: 20, color: NAVY }), { after: 0 })],
      ["Substantiv klein", "", ""], ["Substantivierung klein", "", ""], ["das/dass verwechselt", "", ""], ["Komma vor dass fehlt", "", ""], ["sonstige Fehler", "", ""],
    ]),
    // Seite 3: Kopiervorlage Fehleranalyse (3 pro A4)
    h("Kopiervorlage: Meine Fehleranalyse (3 pro A4)", { pb: true, before: 0, size: 20 }),
    ...[0, 1, 2].flatMap((i) => [
      new Table({ columnWidths: [W], width: { size: W, type: WidthType.DXA }, rows: [new TableRow({ cantSplit: true, children: [cell([
        p([t("Meine Fehleranalyse · Diktat", { bold: true, size: 24, color: NAVY, font: "Cambria" }), t("   Zähle deine Fehler und schreibe die Wörter richtig mit Regel.", { size: 18, it: true, color: MUTED })], { after: 60 }),
        table([3000, 1100, 5900], [
          [p(t("Fehlerart", { bold: true, size: 19, color: NAVY }), { after: 0 }), p(t("Anzahl", { bold: true, size: 19, color: NAVY }), { after: 0 }), p(t("richtig + Regel (z. B. beim Lesen – Signalwort beim)", { bold: true, size: 19, color: NAVY }), { after: 0 })],
          ["Substantiv klein", "", ""], ["Substantivierung klein", "", ""], ["das/dass", "", ""], ["Komma vor dass", "", ""], ["sonstige", "", ""],
        ]),
        p([t("Darauf achte ich beim nächsten Mal: ", { bold: true, size: 19 }), t("_".repeat(62), { color: GRAY, size: 19 })], { before: 100, after: 0 }),
      ], W, { borders: bs(b(BorderStyle.DASHED, 6, GRAY)) })] })] }),
      ...(i < 2 ? [p(t("✂", { size: 16, color: GRAY }), { before: 40, after: 40 })] : []),
    ]),
  ];
  name = "Diktat_Konzentration_Lehrkraft";
} else {
  const plp = (x, o = {}) => p(t(x, { size: 19, it: true, color: PLC }), { after: o.after ?? 60 });
  children = [
    p([t("Lückendiktat: " + TITEL, { bold: true, size: 30, color: NAVY, font: "Cambria" })], { after: 60 }),
    p(t("Hör gut zu und schreibe die fehlenden Wörter in die Lücken.", { bold: true, size: 21, color: NAVY }), { after: 10 }),
    plp("Słuchaj uważnie i wpisz brakujące słowa w luki. Nauczyciel czyta cały tekst."),
    plp("• Po słowie-sygnale (beim, zum, das, das genaue …) czasownik/przymiotnik jest rzeczownikiem → wielka litera: beim Lesen, das Wichtigste."),
    plp("• Długa luka „________“: tu brakuje „, dass“ – wpisz też przecinek! Krótka luka „______“: „das“ albo „dass“? Test: pasuje „dieses/welches“? → das, inaczej dass."),
    p(t(TITEL, { bold: true, size: 26, font: "Cambria" }), { before: 80, after: 60 }),
    ...render("luecke", 24, 560),
    plp("Słowa: der Zufall = przypadek · die Ausdauer = wytrzymałość · die Aufmerksamkeit = uwaga · ablenken = rozpraszać · überprüfen = sprawdzać · sorgfältig = starannie · die Mühe = trud.", { after: 0 }),
  ];
  name = "Handreichung_Polnisch_Lueckendiktat";
}
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 22 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 600, left: 800, right: 800 } } }, children }] }))
  .then((buf) => { fs.writeFileSync(__dirname + "/../" + name + ".docx", buf); console.log(name, "Wörter:", WORDS, JSON.stringify(cnt)); });
