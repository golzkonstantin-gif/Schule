// Gemeinsame Daten für die Stunde „Hauptteil eines Sachtexts“: Merkmale, Bausteine mit Leitfragen (allgemein, für alle Sportarten).
module.exports = {
  ZIEL: "Ich kann den Hauptteil eines Sachtexts zu meiner Sportart schreiben: Jeder Absatz hat eine Teilüberschrift, erklärt Fakten und Fachbegriffe und bringt ein Beispiel.",
  ZIEL_PL: "Potrafię napisać część główną tekstu informacyjnego o moim sporcie: każdy akapit ma podtytuł, wyjaśnia fakty i terminy fachowe i podaje przykład.",
  KERN: "Der Hauptteil folgt auf die Einleitung. Er informiert genau über die Themen, die im Überblick angekündigt sind – in Absätzen, sachlich und im Präsens.",
  KERN_PL: "Część główna (der Hauptteil) jest po wstępie. Dokładnie informuje o tematach zapowiedzianych we wstępie – w akapitach, rzeczowo, w czasie teraźniejszym (Präsens).",
  MERK: [
    ["Absatz mit Teilüberschrift", "ein Unterthema pro Absatz", "Akapit z podtytułem: jeden akapit = jeden podtemat", ["Im Training geht es vor allem um …", "Ein Wettkampf läuft so ab: Zuerst …", "Die wichtigste Regel lautet: …", "Zur Ausrüstung gehört …"]],
    ["Fakten und Fachbegriffe", "Fachbegriffe kurz erklären", "Fakty i terminy fachowe – wyjaśnij je krótko", ["… bedeutet …", "Mit … meint man …", "… nennt man …", "Das ist …, also …"]],
    ["Beispiel oder Zahl", "konkret machen", "Przykład lub liczba – żeby było konkretnie", ["Zum Beispiel …", "… dauert … Minuten.", "Pro … gibt es …", "Wenn …, dann …"]],
  ],
  BAUST: [
    ["Training", [["Wie oft und wie lange trainierst du?", "Jak często i jak długo trenujesz?"], ["Wie läuft ein Training ab (Aufwärmen – Hauptteil – Abschluss)?", "Jak przebiega trening (rozgrzewka – część główna – zakończenie)?"], ["Was wird trainiert: Technik, Kraft, Ausdauer?", "Co się trenuje: technikę, siłę, wytrzymałość?"], ["Was macht die Trainerin oder der Trainer?", "Co robi trener lub trenerka?"]]],
    ["Wettkampf", [["Wie bereitest du dich auf einen Wettkampf vor?", "Jak przygotowujesz się do zawodów?"], ["Wie läuft ein Wettkampf ab?", "Jak przebiegają zawody?"], ["Wie gewinnt man?", "Jak się wygrywa?"], ["Welche Klassen, Ligen oder Turniere gibt es?", "Jakie są kategorie, ligi lub turnieje?"]]],
    ["Regeln und Ablauf", [["Was ist das Ziel?", "Jaki jest cel?"], ["Wie lange dauert ein Kampf, ein Spiel oder ein Versuch?", "Ile trwa walka, mecz lub podejście?"], ["Welche Regeln sind am wichtigsten?", "Które zasady są najważniejsze?"], ["Was ist verboten? Welche Strafen gibt es?", "Co jest zabronione? Jakie są kary?"]]],
    ["Ausrüstung", [["Was braucht man für deinen Sport?", "Czego potrzeba do twojego sportu?"], ["Wozu dient jedes Teil?", "Do czego służy każda rzecz?"], ["Welche Vorschriften gibt es (Farbe, Größe, Gewicht)?", "Jakie są przepisy (kolor, rozmiar, waga)?"], ["Was ist für Anfänger wichtig?", "Co jest ważne dla początkujących?"]]],
  ],
  CHECK: [
    ["Die Teilüberschrift passt zum Inhalt des Absatzes.", "Podtytuł pasuje do treści akapitu."],
    ["Mindestens ein Fachbegriff ist erklärt.", "Co najmniej jeden termin fachowy jest wyjaśniony."],
    ["Es gibt ein Beispiel oder eine Zahl.", "Jest przykład lub liczba."],
    ["Sachlich, im Präsens, passt zum Überblick in der Einleitung.", "Rzeczowo, w czasie teraźniejszym, pasuje do zapowiedzi we wstępie."],
  ],
  MUSTER: [
    ["Das Training", "h"],
    ["Ein Tischtennistraining dauert meist zwei Stunden. Zuerst wärmen sich die Spieler auf, danach folgen Technikübungen und Balleimertraining. ", 1],
    ["Beim Balleimertraining spielt der Trainer viele Bälle schnell hintereinander zu, sodass man einen Schlag sehr oft wiederholt. ", 2],
    ["Zum Beispiel spielt man 100 Vorhandschläge hintereinander. Viele Leistungsspieler trainieren acht- bis zehnmal pro Woche.", 3],
  ],
};
