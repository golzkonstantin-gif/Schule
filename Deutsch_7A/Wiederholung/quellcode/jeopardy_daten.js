// Jeopardy Deutsch 7A – Wiederholung des bisherigen Stoffs (Verben/Zeitformen, Balladen, Sachtexte, Rechtschreibung, Sprachtraining).
// Gegenüber der Klasse „Sprachtraining“, nie „Grammatik“. Jede Frage: [Aufgabe, Lösung, Erklärung für die Notizen/Lösungsfolie]
module.exports = {
  KAT: [
    {
      name: "Zeitformen", pl: "Czasy", col: "D9534F",
      q: [
        ["Bilde das Partizip II von „laufen“.", "gelaufen", "Perfekt mit „sein“: Ich bin gelaufen."],
        ["Mit welchen zwei Hilfsverben bildet man das Perfekt?", "haben und sein", "Ich habe trainiert. · Ich bin gelaufen."],
        ["Setze ins Präteritum: „Ich gewinne den Kampf.“", "Ich gewann den Kampf.", "Starkes Verb: gewinnen – gewann – gewonnen."],
        ["In welcher Zeitform steht der Nebensatz? „Nachdem wir trainiert hatten, gingen wir duschen.“ Begründe.", "Plusquamperfekt", "hatten (Hilfsverb im Präteritum) + trainiert (Partizip II). Es passiert vor dem Duschen: Vorvergangenheit."],
        ["Setze ins Futur I: „Wir spielen am Samstag gegen Kiel.“", "Wir werden am Samstag gegen Kiel spielen.", "Futur I = werden + Infinitiv."],
      ],
    },
    {
      name: "Balladen", pl: "Ballady", col: "7A5BA6",
      q: [
        ["Goethe nannte die Ballade das „Ur-Ei“ der Dichtung. Welche drei Gattungen stecken in ihr?", "Lyrik, Epik und Dramatik", "Lyrik: Verse, Strophen, Reim · Epik: ein Erzähler erzählt eine Handlung · Dramatik: Figuren sprechen unmittelbar."],
        ["Wie heißt eine einzelne Zeile in einem Gedicht?", "der Vers", "Mehrere Verse bilden eine Strophe."],
        ["Das Reimschema abab heißt …", "Kreuzreim", "aabb = Paarreim · abba = umarmender Reim."],
        ["Wie heißt das Schiff in „John Maynard“, und wohin fährt es?", "die „Schwalbe“ – über den Eriesee von Detroit nach Buffalo", "John Maynard ist der Steuermann und rettet die Passagiere."],
        ["Woran erkennt man das Dramatische in einer Ballade? Begründe.", "Die Figuren sprechen unmittelbar miteinander – wie in einer Szene, ohne dass ein Erzähler sie einleitet.", "Wörtliche Rede allein reicht nicht: Wird sie vom Erzähler eingeleitet („sagte er“), ist das Epik."],
      ],
    },
    {
      name: "Sachtexte", pl: "Teksty informacyjne", col: "3F7CC4",
      q: [
        ["Aus welchen drei Teilen besteht ein Sachtext?", "Einleitung, Hauptteil, Schluss", "So habt ihr auch euren Sachtext zur eigenen Sportart aufgebaut."],
        ["Welche Zeitform verwendet man in Sachtexten meistens?", "das Präsens", "Sachtexte beschreiben, was allgemein gilt: Beim Judo trägt man einen Judogi."],
        ["Nenne zwei Funktionen von Sachtexten.", "z. B. informieren, erklären, anleiten (auffordern)", "Anleiten: Bedienungsanleitung, Trainingsplan – oft mit Imperativ."],
        ["Text „Weltsprachen“: Nenne zwei der drei Theorien, was eine Weltsprache ist.", "viele Sprecher (Mutter- und Fremdsprache) · Verbreitung in vielen Ländern / Amtssprache · internationale Bedeutung / Verkehrssprache", "Zwei davon reichen."],
        ["Mit welchen drei Schritten wertet man eine Grafik aus?", "genau betrachten – Zahlen untersuchen – in ganzen Sätzen zusammenfassen", "Methodenkasten LB S. 188."],
      ],
    },
    {
      name: "Rechtschreibung", pl: "Ortografia", col: "E8A33D",
      q: [
        ["Groß oder klein? Schreibe richtig: „beim training“", "beim Training", "Training ist ein Substantiv. Artikelprobe: das Training (beim = bei dem)."],
        ["„das“ oder „dass“? „Ich weiß, ___ wir heute gewinnen.“ Begründe.", "dass", "Ersatzprobe: „dieses“ oder „welches“ passt nicht → dass."],
        ["Setze richtig ein: „Das ___ (laufen) fällt mir leicht.“ Begründe.", "Laufen", "Nominalisierung: Vor dem Verb steht ein Artikel (das) → groß."],
        ["Finde den Fehler: „Das wichtigste ist das Training.“", "Das Wichtigste ist das Training.", "Adjektiv als Substantiv (das Wichtigste) → groß. Lieblingsfehler eurer Lehrkraft!"],
        ["Setze das fehlende Komma: „Der Trainer sagt dass wir morgen früher kommen sollen.“", "Der Trainer sagt, dass wir morgen früher kommen sollen.", "Vor „dass“ steht immer ein Komma."],
      ],
    },
    {
      name: "Sprachtraining", pl: "Trening językowy", col: "2E9E6B",
      q: [
        ["Wie heißt die Verbform, die sich nach der Person richtet (ich laufe, du läufst)?", "die finite Verbform (das finite Verb)", "Infinite Formen ändern sich nicht: laufen, gelaufen."],
        ["Nenne drei Subjunktionen.", "z. B. weil, dass, wenn, als, obwohl, nachdem", "Subjunktionen leiten einen Nebensatz ein."],
        ["Wo steht das finite Verb in einem Nebensatz mit Subjunktion?", "am Ende", "…, weil ich heute Training habe."],
        ["Bilde den Imperativ (du) von „laufen“.", "Lauf! (auch: Laufe!)", "Imperativ = Aufforderung, z. B. in Anleitungen: Lauf schneller!"],
        ["Verbinde mit „weil“: „Ich bin müde. Ich habe lange trainiert.“", "Ich bin müde, weil ich lange trainiert habe.", "Komma vor „weil“, finites Verb (habe) ans Ende."],
      ],
    },
  ],
  FINALE: {
    aufgabe: "Schreibt einen Satz, in dem vorkommen: ein „dass“, eine Nominalisierung und ein Verb im Perfekt. Der Satz muss fehlerfrei sein.",
    beispiel: "Unser Trainer hat gesagt, dass das Aufwärmen wichtig ist.",
    kriterien: ["„dass“ mit Komma davor", "Nominalisierung groß (das Aufwärmen)", "Perfekt: haben/sein + Partizip II (hat gesagt)", "keine weiteren Fehler"],
  },
};
