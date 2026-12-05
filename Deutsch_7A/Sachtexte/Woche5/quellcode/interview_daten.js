// Interview „Weltsprachen“ (LB S. 186): gemeinsame Daten für AB, Folien, Tafelskript, Handreichung.
module.exports = {
  ZIEL: "Ich kann die Informationen aus dem Text „Weltsprachen“ in ein Interview umschreiben: Der Reporter fragt und leitet mit Verknüpfungswörtern über, der Experte antwortet nur mit Informationen aus dem Text.",
  ZIEL_PL: "Potrafię przerobić informacje z tekstu „Weltsprachen“ na wywiad: reporter pyta i łączy pytania słowami łączącymi, ekspert odpowiada tylko informacjami z tekstu.",
  AUFTRAG: [
    "Lies das Muster. Gib deinem Experten einen Namen – Experten haben meist einen Titel (Prof. Dr. …).",
    "Schreibe das Interview im Heft weiter: je eine Frage und Antwort zu den drei Theorien, dann ein Abschluss. Nutze die Stichpunkte und den Sprachkasten.",
    "Zu zweit: Vergleicht, verbessert mit Grün und lest euer Interview mit verteilten Rollen.",
  ],
  AUFTRAG_PL: [
    "Przeczytaj wzór. Nadaj ekspertowi imię i nazwisko – eksperci mają zwykle tytuł (Prof. Dr. …).",
    "Pisz wywiad dalej w zeszycie: do każdej z trzech teorii jedno pytanie i jedna odpowiedź, potem zakończenie. Korzystaj z haseł i ramki językowej.",
    "W parach: porównajcie, poprawcie na zielono i przeczytajcie wywiad z podziałem na role.",
  ],
  // Muster: [Sprecher, Text]; {B:…} = gedankliche Brücke, {K:, dass} = Komma + dass
  MUSTER: [
    ["Reporter", "Herzlich willkommen zu unserem Gespräch! Heute geht es um Weltsprachen. Erste Frage: Wie viele Sprachen gibt es überhaupt auf der Welt?"],
    ["E", "Laut Wikipedia schätzt man die Zahl auf 7079 Sprachen. {B:Dazu} muss man wissen{K:, dass} die Hälfte der Weltbevölkerung eine der 23 meistgesprochenen Sprachen spricht."],
    ["Reporter", "Und was ist mit den anderen Sprachen?"],
    ["E", "Ein Drittel aller Sprachen ist vom Aussterben bedroht."],
    ["Reporter", "Das klingt erschreckend. Welche Sprachen gelten denn als Weltsprachen?"],
    ["E", "{B:Dazu} gibt es mehrere Theorien, also Denkansätze. Es sind drei."],
  ],
  STICH: [
    ["1. Theorie", "Zahl der Sprecherinnen und Sprecher", ["hohe Anzahl von Sprecherinnen und Sprechern", "zählen: Menschen mit dieser Muttersprache", "auch: Menschen, die sie als Fremdsprache gelernt haben"]],
    ["2. Theorie", "geografische Verbreitung", ["in wie vielen Ländern und auf wie vielen Kontinenten gesprochen", "in wie vielen Ländern Amtssprache"]],
    ["3. Theorie", "internationale Bedeutung", ["Rolle als Verkehrssprache: internationale Kontakte, Wirtschaft, Kultur", "viele Sprecher, aber selten international verwendet → keine Weltsprache"]],
    ["Abschluss", "Dank und Verabschiedung", ["keine neuen Informationen", "kurz und freundlich"]],
  ],
  WORT: [["Amtssprache", "Sprache von Behörden, Gesetzen und Ämtern"], ["Verkehrssprache", "Sprache, mit der sich Menschen mit verschiedenen Muttersprachen verständigen"]],
  REPORTER: ["Was besagt die … Theorie?", "Wer zählt zu …?", "Und außerdem …?", "Was bedeutet …?", "Heißt das, dass …?", "Warum gilt … deshalb nicht …?"],
  EXPERTE: ["Die … Theorie besagt, dass …", "Man geht davon aus, dass …", "Dazu zählt man …", "Außerdem …", "Deshalb …", "Mit … meint man …"],
  SCHLUSS: ["Zum Schluss: …?", "Vielen Dank für …", "Gern, … (Experte)", "Ich hoffe, dass …"],
  BRUECKEN: [["dazu", "zu diesem Punkt"], ["auch", "zusätzlich"], ["außerdem", "noch etwas anderes"], ["deshalb", "Folge / Grund"]],
  CHECK: [["Alle drei Theorien?", "Kommt jede Theorie mit Frage und Antwort vor?"], ["Nur aus dem Text?", "Steht nichts Erfundenes drin (außer dem Namen)?"], ["Gedankliche Brücke?", "Leitet der Reporter mit dazu, außerdem, deshalb … über?"]],
};
