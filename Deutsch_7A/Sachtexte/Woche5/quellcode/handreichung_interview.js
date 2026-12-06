// Handreichung Polnisch für S-PL: „Weltsprachen – ein Interview“ (LB S. 186). Stand 6.12.: kein AB, Arbeitsauftrag auf der Folie, Heft.
// Deutsches bleibt deutsch (Auftrag im Wortlaut der Folie, Fachbegriffe), Erklärungen auf Polnisch, keine Lösungen. Ohne Farbflächen.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const D = require("./interview_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", RED = "D9534F", PLC = "5B4A8A";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.it, color: o.color || "000000" });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 30 }, indent: o.indent });
const plp = (x, o = {}) => p(t(x, { size: 19, it: true, color: PLC }), { after: o.after ?? 40, indent: o.indent });
const hd = (x) => p(t(x, { bold: true, size: 22, color: NAVY, font: "Cambria" }), { before: 100, after: 30 });
const VOK = [["das Interview, die Interviews", "wywiad"], ["der Reporter / der Experte", "reporter / ekspert"], ["die Weltsprache, -n", "język światowy"], ["die Muttersprache · die Fremdsprache", "język ojczysty · język obcy"], ["die Verbreitung", "rozpowszechnienie"], ["geografisch · der Kontinent, -e", "geograficzny · kontynent"], ["die Wirtschaft · die Kultur", "gospodarka · kultura"], ["vom Aussterben bedroht", "zagrożony wymarciem"], ["schätzen", "szacować"]];
const children = [
  p([t("Handreichung · Weltsprachen – ein Interview", { bold: true, size: 28, color: NAVY, font: "Cambria" }), t("   LB S. 186", { size: 18, it: true, color: MUTED })], { after: 60 }),
  p([t("Cel: ", { bold: true, size: 19, color: PLC }), t(D.ZIEL_PL, { size: 19, it: true, color: PLC })], { after: 30 }),
  plp("Przebieg: Leseband · wzór wywiadu (na slajdzie) · piszesz sama wywiad w zeszycie · w parach: porównujecie, szukacie przepisanych zdań, czytacie w rolach · Zielcheck."),
  hd("Arbeitsauftrag (Folie) / Zadanie"),
  p(t("Schreibe ein Interview: Weltsprachen (LB S. 186, Z. 12–43)", { bold: true, size: 20, color: NAVY }), { after: 30 }),
  ...D.AUFTRAG_FOLIE.flatMap((x, i) => [p([t(`${i + 1}. `, { bold: true, size: 20, color: NAVY }), t(x, { size: 20 })], { after: 0 }), plp(D.AUFTRAG_FOLIE_PL[i], { indent: { left: 300 } })]),
  plp("Wywiad to rozmowa: reporter pyta, ekspert odpowiada. Zapis w zeszycie: imię + dwukropek, bez cudzysłowu (np. „Reporter: …“). Wymyślić możesz tylko imię eksperta – wszystkie informacje są z tekstu."),
  p(t("Nicht abschreiben!", { bold: true, size: 21, color: RED }), { before: 60, after: 10 }),
  plp(D.EIGENE.pl),
  plp("Gedankliche Brücken = słowa łączące: dazu (do tego), auch (też), außerdem (poza tym), deshalb (dlatego). Przed „dass“ zawsze przecinek."),
  hd("Fremdwörter / Wyrazy obce"),
  ...D.WORT.map(([w, , pl]) => p([t(w, { bold: true, size: 19 }), t("  –  " + pl, { size: 18, it: true, color: PLC })], { after: 15 })),
  hd("Wörter / Słówka"),
  ...VOK.map(([de, pl]) => p([t(de, { bold: true, size: 19 }), t("  –  " + pl, { size: 18, it: true, color: PLC })], { after: 15 })),
];
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 600, bottom: 500, left: 700, right: 700 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../Handreichung_Polnisch_Interview_Weltsprachen.docx", buf));
