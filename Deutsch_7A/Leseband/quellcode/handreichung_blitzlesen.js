// Handreichung Polnisch für S-PL: Blitzlesen „Rügen oder Hiddensee?“ (Leseband Woche 5). Wörter deutsch mit Artikel, Erklärungen polnisch.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const NAVY = "1E2761", MUTED = "5B6B8C", PLC = "5B4A8A";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 20, bold: o.bold, italics: o.it, color: o.color || "000000" });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 30 } });
const plp = (x) => p(t(x, { size: 19, it: true, color: PLC }), { after: 40 });
const VOK = [["die Insel, -n", "wyspa"], ["die Ostsee", "Morze Bałtyckie"], ["das Seepferdchen, -", "konik morski"], ["der Kranich, -e · Rast machen", "żuraw · robić postój"], ["das Vogelschutzgebiet, -e", "rezerwat ptaków"], ["das Kloster, Klöster", "klasztor"], ["der Schutzpatron · der Seefahrer, -", "patron · żeglarz"], ["der Künstler, -", "artysta"], ["verboten", "zabroniony"], ["das Hochland · die Steilküste", "wyżyna · wybrzeże klifowe"], ["das Wahrzeichen, -", "symbol (miejsca)"], ["der Leuchtturm, -türme", "latarnia morska"], ["der Dornbusch · der Sanddorn", "krzak ciernisty · rokitnik"], ["die Frucht, Früchte · das Vitamin, -e", "owoc · witamina"], ["das Getränk, -e · die Torte, -n", "napój · tort"], ["schmal · zerbrechen", "wąski · rozpaść się"], ["das Sturmhochwasser", "powódź sztormowa"]];
const children = [
  p([t("Handreichung · Blitzlesen: Rügen oder Hiddensee?", { bold: true, size: 26, color: NAVY, font: "Cambria" }), t("   Leseband", { size: 18, it: true, color: MUTED })], { after: 60 }),
  plp("Cel: ćwiczysz szybkie czytanie i rozpoznawanie słów."),
  plp("Jak to działa: Na slajdzie pojawia się słowo, grupa słów albo zdanie – tylko na kilka sekund. Wszyscy razem czytają je głośno i jak najszybciej. Najpierw sylaby (See-pferd-chen), potem całe słowa, grupy słów i zdania. Na końcu zagadka: Która to wyspa – Rügen czy Hiddensee? Szukaj wskazówek w tekście."),
  plp("Wskazówka: przeczytaj słówka przed lekcją – wtedy łatwiej rozpoznasz je na slajdzie."),
  p(t("Wörter / Słówka", { bold: true, size: 22, color: NAVY, font: "Cambria" }), { before: 80, after: 30 }),
  ...VOK.map(([de, pl]) => p([t(de, { bold: true, size: 20 }), t("  –  " + pl, { size: 19, it: true, color: PLC })], { after: 20 })),
];
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 20 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 600, left: 800, right: 800 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../Handreichung_Polnisch_Blitzlesen_Hiddensee.docx", buf));
