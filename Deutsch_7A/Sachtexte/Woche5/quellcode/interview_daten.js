// Interview „Weltsprachen“ (LB S. 186): gemeinsame Daten für AB, Folien, Tafelskript, Handreichung.
// Stand 5.12. (Rückmeldungen): Theorien selbst herausarbeiten (keine Inhalts-Stichpunkte); Inhalt über Reporterfragen steuern, Wendungen nur als Angebot, Checkliste;
// „Was ist eine Theorie?“ mit Wortkasten (Fremdwörter erklären), Hinweis „eigene Worte statt abschreiben“ mit Beispielpaar.
module.exports = {
  ZIEL: "Ich kann die Informationen aus dem Text „Weltsprachen“ in eigenen Worten als Interview wiedergeben: Der Reporter fragt, der Experte erklärt die drei Theorien und die Fremdwörter.",
  ZIEL_PL: "Potrafię własnymi słowami przedstawić informacje z tekstu „Weltsprachen“ jako wywiad: reporter pyta, ekspert wyjaśnia trzy teorie i trudne słowa obcego pochodzenia.",
  AUFTRAG: [
    "Lies das Muster. Gib deinem Experten bei „Mein Interview“ einen Namen – Experten haben meist einen Titel (Prof. Dr. …).",
    "Schreibe das Interview auf Seite 2: Beantworte die Fragen des Reporters in eigenen Worten. Die Inhalte findest du im Text (Z. 12–43). Rechts stehen Wendungen, die du verwenden kannst. Prüfe am Ende mit der Checkliste.",
    "Zu zweit: Lest euch eure Interviews vor. Sucht abgeschriebene Sätze und formuliert sie um. Verbessert mit Grün und lest in Rollen.",
  ],
  AUFTRAG_PL: [
    "Przeczytaj wzór. W części „Mein Interview“ nadaj ekspertowi imię i nazwisko – eksperci mają zwykle tytuł (Prof. Dr. …).",
    "Napisz wywiad na stronie 2: odpowiedz własnymi słowami na pytania reportera. Treść znajdziesz w tekście (wiersze 12–43). Po prawej są zwroty, których możesz użyć. Na końcu sprawdź listę kontrolną (Checkliste).",
    "W parach: przeczytajcie sobie wywiady. Szukajcie zdań przepisanych z tekstu i sformułujcie je inaczej. Poprawcie na zielono i przeczytajcie w rolach.",
  ],
  // Muster in eigenen Worten. {B:…} gedankliche Brücke · {K:…} Komma + dass
  MUSTER: [
    ["R", "Herzlich willkommen zu unserem Gespräch! Heute geht es um Weltsprachen. Erste Frage: Wie viele Sprachen gibt es überhaupt auf der Welt?"],
    ["E", "Wikipedia schätzt{K:, dass} es ungefähr 7079 Sprachen gibt. {B:Dazu} kommt etwas Spannendes: Die Hälfte aller Menschen spricht eine der 23 größten Sprachen."],
    ["R", "Und was ist mit den anderen Sprachen?"],
    ["E", "Ungefähr ein Drittel aller Sprachen könnte bald verschwinden."],
    ["R", "Welche Sprachen nennt man denn Weltsprachen?"],
    ["E", "{B:Dazu} gibt es mehrere Theorien. Es sind drei."],
  ],
  EIGENE: {
    text: "Nicht abschreiben! Der Experte erklärt in eigenen Worten – so, wie du es jemandem erklärst, der den Text nicht kennt. Fachwörter aus dem Text darfst du übernehmen, ganze Sätze nicht.",
    falsch: "„Laut Internetportal Wikipedia wird die Anzahl der Sprachen weltweit auf 7079 geschätzt.“",
    richtig: "„Wikipedia schätzt, dass es auf der Welt ungefähr 7079 Sprachen gibt.“",
    pl: "Nie przepisuj! Ekspert wyjaśnia własnymi słowami – tak, jak tłumaczysz komuś, kto nie zna tekstu. Słowa fachowe możesz przejąć, całych zdań nie.",
  },
  WORT: [
    ["die Theorie", "eine gut begründete Erklärung, die sich Wissenschaftler überlegen, um etwas zu verstehen. Zum selben Thema kann es mehrere Theorien geben. Im Text heißt es auch: ein Denkansatz.", "teoria – dobrze uzasadnione wyjaśnienie naukowców; może być kilka teorii na ten sam temat"],
    ["die Amtssprache", "die Sprache, die ein Staat offiziell benutzt – zum Beispiel für Gesetze, in Ämtern und in der Schule.", "język urzędowy – język, którego państwo oficjalnie używa"],
    ["die Verkehrssprache", "eine Sprache, mit der sich Menschen mit verschiedenen Muttersprachen verständigen.", "język, którym porozumiewają się ludzie o różnych językach ojczystych"],
  ],
  // Interview S. 2 (Stand 5.12.): Reporterfragen steuern den Inhalt; freie Zeilen; 2–3 Wendungen als Angebot (Randspalte).
  // [Abschnitt, Reporterfrage (… = selbst ergänzen), Wendungen, stern, Schreibzeilen, (gedruckter Schlusssatz des Reporters)]
  // Abschluss (Rückmeldung 5.12.): feste Schlussfrage, die eine kurze Zusammenfassung verlangt (Bezug KA 3).
  INTERVIEW: [
    ["Fremdwort", "Was ist eigentlich eine Theorie? Und warum gibt es mehrere davon?", ["Eine Theorie ist …", "Man kann auch sagen: …"], false, 4],
    ["1. Theorie", "Was besagt die erste Theorie – und wer zählt alles zu den Sprechern einer Sprache?", ["Die erste Theorie besagt, dass …", "Dazu zählt man …", "Auch …"], false, 5],
    ["2. Theorie", "Und außerdem? Worauf achtet die zweite Theorie – und was hat die Amtssprache damit zu tun?", ["Nach der zweiten Theorie …", "Das heißt, …", "Mit Amtssprache meint man …"], false, 5],
    ["3. Theorie", "Heißt das, dass eine Sprache mit vielen Sprechern automatisch eine Weltsprache ist?", ["Nein. Die dritte Theorie …", "Mit Verkehrssprache meint man …", "Deshalb …"], true, 5],
    ["Abschluss", "Zum Schluss: Was ist das Wichtigste, das unsere Zuschauer über Weltsprachen wissen sollten?", ["Kurz gesagt: …", "Am wichtigsten ist, dass …"], true, 3, "Vielen Dank für das Gespräch!"],
  ],
  CHECKLISTE: [
    ["Ich habe mindestens 2 gedankliche Brücken benutzt (dazu, auch, außerdem, deshalb).", "Użyłem/użyłam co najmniej 2 słów łączących."],
    ["Ich habe die Fremdwörter erklärt: Theorie, Amtssprache, Verkehrssprache.", "Wyjaśniłem/wyjaśniłam wyrazy obce."],
    ["Ich habe in eigenen Worten geschrieben – kein Satz ist abgeschrieben.", "Pisałem/pisałam własnymi słowami."],
    ["Vor „dass“ steht immer ein Komma.", "Przed „dass“ zawsze przecinek."],
  ],
  BRUECKEN: [["dazu", "zu diesem Punkt"], ["auch", "zusätzlich"], ["außerdem", "noch etwas anderes"], ["deshalb", "Folge / Grund"]],
  CHECK: [["Fragen beantwortet?", "Steht in jeder Antwort, wonach der Reporter fragt?"], ["In eigenen Worten?", "Kein Satz aus dem Text abgeschrieben?"], ["Checkliste erfüllt?", "Brücken, Fremdwörter erklärt, Komma vor dass?"]],
};
