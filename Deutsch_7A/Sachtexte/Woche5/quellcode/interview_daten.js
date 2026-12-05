// Interview „Weltsprachen“ (LB S. 186): gemeinsame Daten für AB, Folien, Tafelskript, Handreichung.
// Stand 5.12. (Rückmeldung): Theorien selbst herausarbeiten (keine Inhalts-Stichpunkte), verbindliches Gerüst mit Pflicht-Bausteinen,
// „Was ist eine Theorie?“ mit Wortkasten (Fremdwörter erklären), Hinweis „eigene Worte statt abschreiben“ mit Beispielpaar.
module.exports = {
  ZIEL: "Ich kann die Informationen aus dem Text „Weltsprachen“ in eigenen Worten als Interview wiedergeben: Der Reporter fragt, der Experte erklärt die drei Theorien und die Fremdwörter.",
  ZIEL_PL: "Potrafię własnymi słowami przedstawić informacje z tekstu „Weltsprachen“ jako wywiad: reporter pyta, ekspert wyjaśnia trzy teorie i trudne słowa obcego pochodzenia.",
  AUFTRAG: [
    "Lies das Muster. Gib deinem Experten bei „Mein Interview“ einen Namen – Experten haben meist einen Titel (Prof. Dr. …).",
    "Schreibe das Interview bei „Mein Interview“ weiter. Jeder Pflicht-Baustein beginnt eine Zeile: Schreibe ihn in eigenen Worten zu Ende und hake ihn ab. Die Inhalte findest du im Text (Z. 12–43).",
    "Zu zweit: Lest euch eure Interviews vor. Sucht abgeschriebene Sätze und formuliert sie um. Verbessert mit Grün und lest in Rollen.",
  ],
  AUFTRAG_PL: [
    "Przeczytaj wzór. W części „Mein Interview“ nadaj ekspertowi imię i nazwisko – eksperci mają zwykle tytuł (Prof. Dr. …).",
    "Pisz wywiad dalej w części „Mein Interview“. Każdy obowiązkowy element (Pflicht-Baustein) zaczyna linijkę: dokończ go własnymi słowami i odhacz. Treść znajdziesz w tekście (wiersze 12–43).",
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
  // Gerüst: [Abschnitt, Reporter-Frage, [Pflicht-Bausteine Experte], stern]
  GERUEST: [
    ["Fremdwort", "Was ist eigentlich eine Theorie?", ["Eine Theorie ist …", "Man kann auch sagen: …"], false],
    ["1. Theorie", "Was besagt die erste Theorie?", ["Die erste Theorie besagt, dass …", "Dazu zählt man …", "Auch …"], false],
    ["2. Theorie", "Und außerdem? Was sagt die zweite Theorie?", ["Nach der zweiten Theorie ist … entscheidend.", "Das heißt, …", "Weiterhin …", "Mit Amtssprache meint man …"], false],
    ["3. Theorie", "Heißt das, dass …?", ["Nein. Die dritte Theorie untersucht, …", "Mit Verkehrssprache meint man …", "Deshalb …"], true],
    ["Abschluss", "Zum Schluss: …?", ["… (kurze Antwort)", "Reporter: Vielen Dank für …"], false],
  ],
  BRUECKEN: [["dazu", "zu diesem Punkt"], ["auch", "zusätzlich"], ["außerdem", "noch etwas anderes"], ["deshalb", "Folge / Grund"]],
  CHECK: [["Alle Pflicht-Bausteine?", "Ist jeder Baustein benutzt und abgehakt?"], ["In eigenen Worten?", "Kein Satz aus dem Text abgeschrieben?"], ["Nur aus dem Text?", "Nichts erfunden – außer dem Namen?"]],
};
