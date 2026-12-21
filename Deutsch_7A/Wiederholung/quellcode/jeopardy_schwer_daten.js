// Jeopardy „Profi“ Deutsch 7A – allgemeiner und schwieriger (Rückmeldung 21.12.: die erste Fassung war zu einfach).
// Nicht an einzelne Stunden gebunden: Satzbau, Rechtschreibung/Zeichensetzung, Redewendungen, Stilmittel, Sprache allgemein.
// Gegenüber der Klasse „Sprachtraining“, nie „Grammatik“. Jede Frage: [Aufgabe, Lösung, Erklärung]
module.exports = {
  TITEL: "Deutsch-Jeopardy: Profi-Runde",
  KICKER: "DEUTSCH 7A · FÜR PROFIS",
  DATEI: "Jeopardy_Profi_Deutsch_7A",
  ZEIT: 45,
  INTRO_PL: "Dziś gramy w trudniejszą wersję gry „Jeopardy“ – pytania z całej lekcji niemieckiego (budowa zdania, ortografia, przysłowia, środki stylistyczne, wiedza o języku). Grasz w drużynie – możesz się naradzać z drużyną.",
  KAT: [
    {
      name: "Satzbau", pl: "Budowa zdania", col: "D9534F",
      opis: "części mowy, części zdania (podmiot, dopełnienie), strona bierna (Passiv), mowa zależna (Konjunktiv I).",
      q: [
        ["Bestimme die Wortart jedes Wortes: „Leider verlor sie knapp.“", "Leider: Adverb · verlor: Verb · sie: Personalpronomen · knapp: Adjektiv", "„knapp“ ist ein Adjektiv, das hier beim Verb steht (adverbial gebraucht)."],
        ["Was ist das Subjekt? „Den Pokal überreichte gestern der Bürgermeister.“ Begründe.", "der Bürgermeister", "Frage: Wer überreichte? → der Bürgermeister. „Den Pokal“ steht vorne, ist aber Akkusativobjekt (Wen?)."],
        ["Welches Satzglied ist „dem Trainer“? „Sie schenkte dem Trainer ein Buch.“", "Dativobjekt", "Frage: Wem schenkte sie ein Buch? → dem Trainer. „ein Buch“ ist das Akkusativobjekt."],
        ["Setze ins Passiv: „Die Schiedsrichterin pfeift das Spiel an.“", "Das Spiel wird von der Schiedsrichterin angepfiffen.", "Passiv = werden + Partizip II. Das Akkusativobjekt wird zum Subjekt."],
        ["Setze in die indirekte Rede: Der Trainer sagt: „Ich bin zufrieden.“", "Der Trainer sagt, er sei zufrieden.", "Indirekte Rede mit Konjunktiv I: er sei (nicht: er ist). So zeigt man, dass man nur wiedergibt, was jemand gesagt hat."],
      ],
    },
    {
      name: "Rechtschreibung", pl: "Ortografia", col: "E8A33D",
      opis: "wielka litera (także po „etwas“, „beim“), przecinki, seit czy seid, pisownia pór dnia, interpunkcja w mowie niezależnej.",
      q: [
        ["Im Satz sind 2 Fehler. Schreibe ihn richtig: „Nach dem essen kaufte er noch etwas schönes.“", "Nach dem Essen kaufte er noch etwas Schönes.", "Nominalisierung nach Artikel (dem Essen) und nach „etwas“ (etwas Schönes) → groß."],
        ["Setze alle Kommas: „Als der Regen aufhörte gingen wir los obwohl es noch kalt war.“", "Als der Regen aufhörte, gingen wir los, obwohl es noch kalt war.", "Zwei Nebensätze (als …, obwohl …) – jeder wird mit Komma vom Hauptsatz getrennt."],
        ["„seit“ oder „seid“? „___ wann ___ ihr schon hier?“ Begründe.", "Seit wann seid ihr schon hier?", "seit = Zeitangabe (seit gestern) · seid = Verb „sein“ (ihr seid)."],
        ["Im Satz sind 2 Fehler. Schreibe ihn richtig: „Wir treffen uns heute morgen und am montag abend.“", "Wir treffen uns heute Morgen und am Montagabend.", "Nach heute, gestern, morgen wird die Tageszeit großgeschrieben (heute Morgen). Wochentag + Tageszeit schreibt man zusammen (der Montagabend)."],
        ["Setze die Zeichen der wörtlichen Rede: Kommst du mit fragte sie ich habe zwei Karten", "„Kommst du mit?“, fragte sie. „Ich habe zwei Karten.“", "Fragezeichen bleibt in der Rede, danach Komma vor dem Begleitsatz. Neue Rede: neue Anführungszeichen."],
      ],
    },
    {
      name: "Redewendungen", pl: "Związki frazeologiczne", col: "7A5BA6",
      opis: "znaczenie powiedzeń i zwrotów, synonimy i antonimy, eufemizm.",
      q: [
        ["Was bedeutet „jemandem einen Bären aufbinden“?", "jemandem eine Lüge erzählen, ihm etwas Unwahres weismachen", "Mit Bären hat das nichts zu tun – die Bedeutung ist übertragen."],
        ["Was bedeutet „Tomaten auf den Augen haben“?", "etwas Offensichtliches nicht sehen", "z. B.: „Hast du Tomaten auf den Augen? Der Ball liegt direkt vor dir!“"],
        ["Nenne zu „schnell“ ein Synonym und ein Antonym.", "Synonym: z. B. rasch, flink, zügig · Antonym: langsam", "Synonym = Wort mit gleicher Bedeutung · Antonym = Gegenteil."],
        ["Was bedeutet „etwas auf die lange Bank schieben“?", "etwas aufschieben, nicht gleich erledigen", "z. B. die Hausaufgaben immer weiter verschieben."],
        ["Was ist ein Euphemismus? Nenne ein Beispiel.", "ein beschönigender Ausdruck, z. B. „Preisanpassung“ statt Preiserhöhung, „vollschlank“ statt dick", "Man verwendet ihn, um etwas Unangenehmes freundlicher klingen zu lassen."],
      ],
    },
    {
      name: "Stilmittel", pl: "Środki stylistyczne", col: "3F7CC4",
      opis: "porównanie, metafora, personifikacja, aliteracja, pytanie retoryczne.",
      q: [
        ["Welches Stilmittel? „Er ist stark wie ein Bär.“", "Vergleich", "Zwei Dinge werden mit „wie“ (oder „als“) verglichen."],
        ["Welches Stilmittel? „Sie hat ein Herz aus Stein.“ Begründe.", "Metapher", "Ein bildhafter Ausdruck ohne „wie“: Gemeint ist, dass sie gefühllos ist."],
        ["Welches Stilmittel? „Die Sonne lacht.“", "Personifikation (Vermenschlichung)", "Etwas Nicht-Menschliches bekommt menschliche Eigenschaften."],
        ["Welches Stilmittel? „Milch macht müde Männer munter.“ Erkläre es.", "Alliteration", "Mehrere Wörter hintereinander beginnen mit demselben Laut – beliebt in Werbung und Überschriften."],
        ["Was ist eine rhetorische Frage? Nenne ein Beispiel.", "eine Frage, auf die man keine Antwort erwartet, z. B. „Wer will schon verlieren?“", "Sie verstärkt eine Aussage: Gemeint ist „Niemand will verlieren“."],
      ],
    },
    {
      name: "Sprachwissen", pl: "Wiedza o języku", col: "2E9E6B",
      opis: "przypadki, alfabet, kraje niemieckojęzyczne, braci Grimm, Goethe.",
      q: [
        ["Wie heißen die vier Fälle im Deutschen?", "Nominativ, Genitiv, Dativ, Akkusativ", "Fragen: Wer? · Wessen? · Wem? · Wen?"],
        ["Wer gab die Sammlung „Kinder- und Hausmärchen“ heraus?", "die Brüder Grimm (Jacob und Wilhelm Grimm)", "Darin stehen u. a. „Rotkäppchen“ und „Hänsel und Gretel“."],
        ["Setze richtig ein: „Wegen ___ (das Wetter) fiel das Training aus.“ Welcher Fall ist das?", "wegen des Wetters · Genitiv", "Nach „wegen“ steht in der Schriftsprache der Genitiv (Wessen?)."],
        ["Nenne drei Länder, in denen Deutsch Amtssprache ist.", "z. B. Deutschland, Österreich, Schweiz, Liechtenstein, Luxemburg, Belgien", "In der Schweiz, in Luxemburg und Belgien ist Deutsch eine von mehreren Amtssprachen."],
        ["Welcher Dichter schrieb „Faust“ und die Ballade „Erlkönig“?", "Johann Wolfgang von Goethe", "Goethe nannte die Ballade auch das „Ur-Ei“ der Dichtung."],
      ],
    },
  ],
  FINALE: {
    aufgabe: "In diesem Satz sind 4 Fehler. Schreibt ihn richtig: „Der Trainer meinte das wir beim nächsten mal besser sein müssen, weil wir haben schlecht gespielt.“",
    label: "Lösung",
    beispiel: "Der Trainer meinte, dass wir beim nächsten Mal besser sein müssen, weil wir schlecht gespielt haben.",
    kriterien: ["Komma vor „dass“", "„dass“ statt „das“", "beim nächsten Mal (groß)", "weil-Satz: finites Verb ans Ende (… gespielt haben)"],
    notiz: "Lösung: Der Trainer meinte, dass wir beim nächsten Mal besser sein müssen, weil wir schlecht gespielt haben. – Nur ein Satz mit allen 4 Verbesserungen zählt als richtig.",
    pl: "W finale w jednym zdaniu są 4 błędy. Znajdźcie je i napiszcie zdanie poprawnie.",
  },
};
