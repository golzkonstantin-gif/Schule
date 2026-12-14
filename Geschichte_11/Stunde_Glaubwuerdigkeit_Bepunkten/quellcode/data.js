// Einzelstunde „Wem können wir trauen? – Glaubwürdigkeit bepunkten“ (Fortsetzung der Doppelstunde Athen–Sparta, 45 Min.).
// Schwerpunkt Kompetenz: Sachurteil 4a – Glaubwürdigkeit kriteriengeleitet bewerten (TATTEA + „Was fehlt?“).
module.exports = {
  titel: "Wem können wir trauen? – Glaubwürdigkeit bepunkten",
  schwerpunkt: "Kompetenz: Glaubwürdigkeit kriteriengeleitet beurteilen (Sachurteil, Schritt 4a)",
  ziel: "Ich kann die Glaubwürdigkeit antiker Quellen mit Kriterien bewerten und mein Urteil begründen.",
  phasen: [["Wiederholung: die vier Autoren", "6"], ["Werkzeug: das Raster", "5"], ["Gruppe: bepunkten", "15"], ["Auswerten: dein Rat", "17"]],
  falsch: [
    ["Plutarch war Augenzeuge der spartanischen Erziehung.", "Nein: Er schrieb rund 500 Jahre später – aus zweiter Hand (Xenophon, Aristoteles)."],
    ["Xenophon war als Athener ein Gegner Spartas.", "Nein: Er bewunderte Sparta und lebte von einem Landgut der Spartaner."],
    ["Die Perikles-Rede gibt genau wieder, was Perikles sagte.", "Nein: Den Wortlaut hat Thukydides gestaltet – eine Lobrede im Krieg."],
    ["Aristoteles schrieb, um Sparta zu loben.", "Nein: Er prüfte Verfassungen und kritisierte Sparta mit Zahlen."],
  ],
  // Raster: Kriterium, TATTEA-Bezug, Stufen
  kriterien: [
    ["Abstand", "Entstehungszeit", "2 Augenzeuge · 1 Zeitgenosse / zweite Hand · 0 Jahrhunderte später"],
    ["Haltung", "Autor", "2 prüfend, keine Partei · 1 leicht parteiisch · 0 Bewunderer oder Gegner"],
    ["Absicht", "Textsorte, Adressat", "2 erklären · 1 gemischt · 0 loben oder abwerten"],
    ["Tatsachen", "Inhalt", "2 konkrete, überprüfbare Angaben · 1 einige · 0 fast nur Wertungen"],
    ["Was fehlt?", "Lücken", "0 nichts Wesentliches · −1 Wichtiges verschwiegen"],
  ],
  quellen: [["A", "Xenophon"], ["B", "Plutarch"], ["C", "Perikles-Rede"], ["D", "Aristoteles"]],
  // Modell: Pseudo-Xenophon (bekannt aus der Probeklausur)
  modell: [["Abstand", "2", "Zeitgenosse in Athen"], ["Haltung", "0", "Gegner der Demokratie"], ["Absicht", "0", "Streitschrift: abwerten"],
    ["Tatsachen", "1", "einige, viel Wertung"], ["Was fehlt?", "0", "nichts Eindeutiges"], ["Summe", "3", "von 8 Punkten"]],
  // Erwartung (Orientierung, keine feste Lösung): [Abstand, Haltung, Absicht, Tatsachen, Fehlt, Summe, Begründung]
  erwartung: {
    A: ["2", "0", "0", "1", "−1", "2", "Augenzeuge, aber Bewunderer und Nutznießer; Lobschrift; Heloten fehlen."],
    B: ["0", "1", "1", "1", "0", "3", "500 Jahre später, zweite Hand (Xenophon, Aristoteles); bewundert Lykurg, rückt aber von der Krypteia ab."],
    C: ["1", "0", "0", "1", "−1", "1", "Zeitgenössisch, aber Wortlaut von Thukydides; Lobrede im Krieg gegen Sparta; Ausgeschlossene verschwiegen."],
    D: ["1", "2", "2", "2", "0", "7", "Rückblick, aber prüfend, keine Partei; Zahlen und Gründe – Kritiker aus der Rückschau."],
  },
  ranking: "D Aristoteles (7) – B Plutarch (3) – A Xenophon (2) – C Perikles-Rede (1)",
  diskussion: [
    "Warum bekommt der Augenzeuge Xenophon so wenig Punkte? → Nähe allein reicht nicht; Haltung und Absicht wiegen schwer.",
    "Bekommt Aristoteles 2 Punkte bei „Haltung“, obwohl er kritisiert? → Kritik mit Belegen ist Prüfen, nicht Parteinahme – vertretbar sind 1 oder 2.",
    "Ist Plutarch besser als Xenophon, obwohl er 500 Jahre später schreibt? → Punktzahl ja, aber: Er hat sein Wissen von Xenophon und Aristoteles – also kein eigener Beleg.",
  ],
  satzanfang: "„Am glaubwürdigsten ist …, weil …; trotzdem …“",
  abschluss: "Dein Mitschüler bereitet seine Präsentation zum Peloponnesischen Krieg vor. Er will für Sparta nur Plutarch und für Athen nur die Perikles-Rede verwenden. Berate ihn begründet.",
  argumente: [
    "Plutarch: 500 Jahre später, zweite Hand – wenig Punkte beim Abstand; kein eigener Beleg.",
    "Perikles-Rede: Lobrede im Krieg, Wortlaut von Thukydides – niedrigste Punktzahl.",
    "Beide verschweigen etwas bzw. sind parteiisch – nicht als einzige Quellen geeignet.",
    "Rat: Aristoteles dazunehmen (höchste Punktzahl) und Quellen mit unterschiedlicher Haltung vergleichen.",
    "Rat: Tatsachen übernehmen, Wertungen als Meinung des Autors kennzeichnen.",
  ],
};
