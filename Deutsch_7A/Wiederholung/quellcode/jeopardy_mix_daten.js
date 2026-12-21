// Jeopardy „Quer durchs Wissen“ Deutsch 7A – gemischte Kategorien, schwieriger (Absprache 21.12.):
// Allgemeinwissen · Sport (allgemein) · Deutschunterricht (schwerste Aufgaben der Profi-Runde) · Film, Musik & Medien · Geografie.
// Jede Frage: [Aufgabe, Lösung, Erklärung]
module.exports = {
  TITEL: "Jeopardy: Quer durchs Wissen",
  KICKER: "DEUTSCH 7A · JEOPARDY",
  DATEI: "Jeopardy_Mix_Deutsch_7A",
  ZEIT: 45,
  INTRO_PL: "Dziś gramy w „Jeopardy“ z pytaniami z różnych dziedzin: wiedza ogólna, sport, lekcje niemieckiego, film/muzyka/media i geografia. Grasz w drużynie – możesz się naradzać z drużyną.",
  KAT: [
    {
      name: "Allgemeinwissen", pl: "Wiedza ogólna", col: "1F8A8A",
      opis: "pytania z różnych dziedzin: Niemcy, czas, ciało człowieka, kosmos.",
      q: [
        ["Wie viele Bundesländer hat Deutschland?", "16", "z. B. Berlin, Bayern, Nordrhein-Westfalen …"],
        ["Wie viele Minuten hat ein Tag?", "1440 Minuten", "24 Stunden × 60 Minuten = 1440 Minuten."],
        ["Welches ist das größte Organ des Menschen?", "die Haut", "Sie ist bei Erwachsenen etwa 1,5 bis 2 m² groß."],
        ["Welcher Planet ist der Sonne am nächsten?", "Merkur", "Reihenfolge: Merkur, Venus, Erde, Mars, Jupiter, Saturn, Uranus, Neptun."],
        ["Wie lange braucht das Sonnenlicht bis zur Erde: etwa 8 Sekunden, 8 Minuten oder 8 Stunden?", "etwa 8 Minuten", "Genauer: rund 8 Minuten und 20 Sekunden für ca. 150 Millionen Kilometer."],
      ],
    },
    {
      name: "Sport", pl: "Sport", col: "D9534F",
      opis: "zasady gry, igrzyska olimpijskie, maraton, tenis stołowy.",
      q: [
        ["Wie viele Spielerinnen oder Spieler einer Handballmannschaft stehen gleichzeitig auf dem Feld?", "7 (6 Feldspieler und 1 Torwart)", "Beim Fußball sind es 11, beim Basketball 5."],
        ["Alle wie viele Jahre finden Olympische Sommerspiele statt – und in welcher Stadt 2028?", "alle 4 Jahre · Los Angeles", "2024 waren sie in Paris."],
        ["Wie lang ist ein Marathon genau?", "42,195 km", "Die krumme Zahl gilt seit den Olympischen Spielen 1908 in London."],
        ["Wofür stehen die fünf olympischen Ringe?", "für die fünf Erdteile (Kontinente), die durch den Sport verbunden sind", "Afrika, Amerika, Asien, Europa und Ozeanien."],
        ["Tischtennis: Bis wie viele Punkte geht ein Satz – und was gilt beim Stand von 10:10?", "bis 11 Punkte · bei 10:10 gewinnt, wer zuerst 2 Punkte Vorsprung hat", "Früher ging ein Satz bis 21 Punkte."],
      ],
    },
    {
      name: "Deutschunterricht", pl: "Lekcje niemieckiego", col: "E8A33D",
      opis: "środki stylistyczne, seit czy seid, przecinki, strona bierna (Passiv), mowa zależna (Konjunktiv I).",
      q: [
        ["Welches Stilmittel? „Die Sonne lacht.“", "Personifikation (Vermenschlichung)", "Etwas Nicht-Menschliches bekommt menschliche Eigenschaften."],
        ["„seit“ oder „seid“? „___ wann ___ ihr schon hier?“ Begründe.", "Seit wann seid ihr schon hier?", "seit = Zeitangabe (seit gestern) · seid = Verb „sein“ (ihr seid)."],
        ["Setze alle Kommas: „Als der Regen aufhörte gingen wir los obwohl es noch kalt war.“", "Als der Regen aufhörte, gingen wir los, obwohl es noch kalt war.", "Zwei Nebensätze (als …, obwohl …) – jeder wird mit Komma vom Hauptsatz getrennt."],
        ["Setze ins Passiv: „Die Schiedsrichterin pfeift das Spiel an.“", "Das Spiel wird von der Schiedsrichterin angepfiffen.", "Passiv = werden + Partizip II. Das Akkusativobjekt wird zum Subjekt."],
        ["Setze in die indirekte Rede: Der Trainer sagt: „Ich bin zufrieden.“", "Der Trainer sagt, er sei zufrieden.", "Indirekte Rede mit Konjunktiv I: er sei (nicht: er ist)."],
      ],
    },
    {
      name: "Film, Musik & Medien", pl: "Film, muzyka i media", col: "7A5BA6",
      opis: "internet, muzyka, książki i filmy, sztuczna inteligencja, muzyka klasyczna.",
      q: [
        ["Wofür steht die Abkürzung „www“?", "World Wide Web", "Das Web wurde 1989 von Tim Berners-Lee am CERN in der Schweiz erfunden."],
        ["Aus welchem Land kommt die Band ABBA („Dancing Queen“)?", "Schweden", "ABBA gewann 1974 den Eurovision Song Contest."],
        ["Wie heißt der Zauberschüler aus den Büchern von J. K. Rowling – und wie heißt seine Schule?", "Harry Potter · Hogwarts", "Die Bücher wurden auch verfilmt."],
        ["Wofür steht „KI“ – und wie heißt die Abkürzung auf Englisch?", "Künstliche Intelligenz · AI (Artificial Intelligence)", "Beispiele: Sprachassistenten, Chatbots, Übersetzungsprogramme."],
        ["Wer komponierte die „Ode an die Freude“, die heute die Europahymne ist?", "Ludwig van Beethoven", "Sie stammt aus seiner 9. Sinfonie; der Text ist von Friedrich Schiller."],
      ],
    },
    {
      name: "Geografie", pl: "Geografia", col: "2E9E6B",
      opis: "stolice, góry, sąsiedzi Niemiec, rzeki Europy, oceany i kontynenty.",
      q: [
        ["Wie heißt die Hauptstadt der Schweiz?", "Bern", "Nicht Zürich – Zürich ist nur die größte Stadt."],
        ["Wie heißt der höchste Berg Deutschlands – und wie hoch ist er ungefähr?", "die Zugspitze · knapp 3000 m (2962 m)", "Sie liegt in Bayern an der Grenze zu Österreich."],
        ["Deutschland hat neun Nachbarländer. Nenne fünf.", "Dänemark, Polen, Tschechien, Österreich, Schweiz, Frankreich, Luxemburg, Belgien, Niederlande", "Fünf richtige reichen."],
        ["Durch welche vier Hauptstädte fließt die Donau?", "Wien, Bratislava, Budapest, Belgrad", "Die Donau ist nach der Wolga der zweitlängste Fluss Europas."],
        ["Welcher ist der größte Ozean der Erde – und welcher der flächenmäßig größte Kontinent?", "der Pazifik (Pazifischer Ozean) · Asien", "Der Pazifik ist größer als alle Landflächen der Erde zusammen."],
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
