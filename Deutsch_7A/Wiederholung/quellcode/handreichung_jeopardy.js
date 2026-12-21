// Handreichung Polnisch für S-PL zum Deutsch-Jeopardy: Spielregeln und Kategorien auf Polnisch, Fachbegriffe deutsch mit polnischer Erklärung. Keine Lösungen.
const fs = require("fs");
const { Document, Packer, Paragraph, TextRun } = require("docx");
const D = require(process.env.DATA || "./jeopardy_daten.js");
const NAVY = "1E2761", MUTED = "5B6B8C", PLC = "5B4A8A";
const t = (text, o = {}) => new TextRun({ text, font: o.font || "Calibri", size: o.size || 21, bold: o.bold, italics: o.it, color: o.color || "000000" });
const p = (ch, o = {}) => new Paragraph({ children: Array.isArray(ch) ? ch : [ch], spacing: { before: o.before || 0, after: o.after ?? 40 }, indent: o.indent });
const hd = (x) => p(t(x, { bold: true, size: 23, color: NAVY, font: "Cambria" }), { before: 100, after: 30 });
const plp = (x, ind) => p(t(x, { it: true, color: PLC, size: 20 }), { after: 30, indent: ind ? { left: 300 } : undefined });
const KAT_PL = {
  Zeitformen: "Partizip II, czasowniki posiłkowe (haben, sein, werden), Präteritum, Plusquamperfekt, Futur I.",
  Balladen: "trzy rodzaje literackie (Lyrik, Epik, Dramatik), Vers i Strophe, rodzaje rymów, ballada „John Maynard“.",
  Sachtexte: "budowa tekstu informacyjnego, czas Präsens, funkcje tekstów, tekst „Weltsprachen“, analiza wykresu.",
  Rechtschreibung: "wielka litera przy rzeczownikach i rzeczownikach odczasownikowych, das czy dass, przecinek przed „dass“.",
  Sprachtraining: "forma osobowa czasownika (finit), spójniki podrzędne (Subjunktionen), szyk zdania podrzędnego, tryb rozkazujący.",
};
const VOK = [["das Team, -s", "drużyna"], ["die Kategorie, -n", "kategoria"], ["der Punkt, -e", "punkt"], ["das Antwortblatt", "kartka na odpowiedzi"], ["Stifte hoch!", "Długopisy w górę! (koniec czasu)"], ["begründen · die Begründung", "uzasadnić · uzasadnienie"], ["der Einsatz", "stawka (ile punktów stawiacie)"], ["das Finale", "finał"]];
const children = [
  p([t("Handreichung · " + (D.TITEL || "Deutsch-Jeopardy"), { bold: true, size: 28, color: NAVY, font: "Cambria" }), t("   Wiederholung", { size: 18, it: true, color: MUTED })], { after: 60 }),
  plp(D.INTRO_PL || "Dziś powtarzamy materiał z całego półrocza w formie gry „Jeopardy“. Grasz w drużynie – możesz się naradzać z drużyną."),
  hd("Spielregeln / Zasady gry"),
  ...["Gracie w 4 drużynach. Każda drużyna ma jedną kartkę na odpowiedzi (Antwortblatt).", "Drużyna wybiera kategorię i liczbę punktów (100–500). Drużyny wybierają po kolei.", "Wszystkie drużyny rozwiązują każde zadanie: cicho się naradzacie i zapisujecie odpowiedź po niemiecku. Czas: " + (D.ZEIT || 30) + " sekund.", "„Stifte hoch!“ – wszystkie drużyny pokazują kartki.", "Każda drużyna z poprawną odpowiedzią dostaje punkty. Jeśli w zadaniu jest „Begründe“, trzeba też napisać uzasadnienie.", "Finał: Najpierw zapisujecie, ile punktów stawiacie (Einsatz). Dobra odpowiedź → punkty dochodzą, zła → punkty przepadają. " + (D.FINALE.pl || "W finale piszecie jedno zdanie z „dass“, rzeczownikiem odczasownikowym (np. das Laufen) i czasownikiem w Perfekt.")].map((x, i) => plp(`${i + 1}. ${x}`)),
  hd("Kategorien / Kategorie"),
  ...D.KAT.map((k) => p([t(k.name, { bold: true, size: 21 }), t("  (" + k.pl + "): " + (k.opis || KAT_PL[k.name]), { it: true, color: PLC, size: 20 })], { after: 30 })),
  hd("Wörter / Słówka"),
  ...VOK.map(([de, pl]) => p([t(de, { bold: true }), t("  –  " + pl, { it: true, color: PLC, size: 20 })], { after: 20 })),
  plp("Wskazówka: Jeśli nie rozumiesz zadania, zapytaj swoją drużynę albo nauczyciela. Odpowiadasz po niemiecku.", false),
];
Packer.toBuffer(new Document({ styles: { default: { document: { run: { font: "Calibri", size: 21 } } } }, sections: [{ properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 700, bottom: 600, left: 800, right: 800 } } }, children }] }))
  .then((buf) => fs.writeFileSync(__dirname + "/../Handreichung_Polnisch_" + (D.DATEI || "Jeopardy").replace(/_Deutsch_7A$/, "") + ".docx", buf));
