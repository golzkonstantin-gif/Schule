// Gemeinsame Daten für die Stunde „Hauptteil eines Sachtexts“: Merkmale, Bausteine mit Leitfragen, Wortspeicher je Sportart.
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
  WORT: {
    Judo: [
      ["das Randori (Übungskampf)", "die Fallschule", "das Uchikomi (Wurf üben, ohne zu werfen)", "das Aufwärmen", "das Dojo (Trainingshalle)", "die Kraftausdauer"],
      ["die Gewichtsklasse", "das Wiegen", "die Kampfzeit (4 Minuten)", "der Golden Score (Verlängerung)", "der Kampfrichter", "die Hoffnungsrunde"],
      ["der Ippon (sofortiger Sieg)", "das Waza-ari (Wertung)", "der Haltegriff (Osaekomi)", "das Shido (Strafe)", "„Hajime!“ (Beginnt!)", "„Matte!“ (Stopp!)"],
      ["der Judogi (Judoanzug)", "der Gürtel (Obi)", "die Gürtelfarbe (Kyu-Grad)", "weißer und blauer Judogi", "die Tatami (Matte)", "barfuß"],
    ],
    Handball: [
      ["das Wurftraining", "das Passspiel", "das Abwehrtraining", "der Spielzug", "das Torwarttraining", "die Athletik"],
      ["die Liga", "der Spieltag", "die Tabelle", "das Heimspiel / Auswärtsspiel", "der Pokal", "die Aufstellung"],
      ["die Spielzeit (2 × 30 Minuten bei Erwachsenen)", "der Torraum (6-Meter-Raum)", "der Siebenmeter", "der Freiwurf (9-Meter-Linie)", "die Schrittregel (höchstens drei Schritte)", "die Zeitstrafe (2 Minuten)"],
      ["das Trikot", "die Hallenschuhe", "das Harz (Haftmittel)", "der Ball (Größe 1–3)", "die Knieschoner", "die Torwartausrüstung"],
    ],
    Gewichtheben: [
      ["die Technikübung", "die Kniebeuge", "der Zug (Reißzug, Stoßzug)", "der Satz und die Wiederholung", "die Beweglichkeit", "der Trainingsplan"],
      ["die Gewichtsklasse", "das Wiegen", "drei Versuche pro Disziplin", "der Zweikampf (Reißen + Stoßen)", "die Anfangslast", "die Wettkampfbühne"],
      ["das Reißen (in einem Zug über den Kopf)", "das Stoßen (Umsetzen und Ausstoßen)", "gültig / ungültig", "drei Kampfrichter", "das Signal zum Absetzen", "eine Minute pro Versuch"],
      ["die Langhantel (20 kg / 15 kg)", "die Hantelscheiben", "der Verschluss", "die Gewichtheberschuhe (mit Absatz)", "der Gürtel", "die Magnesia"],
    ],
  },
  CHECK: [
    ["Die Teilüberschrift passt zum Inhalt des Absatzes.", "Podtytuł pasuje do treści akapitu."],
    ["Mindestens ein Fachbegriff ist erklärt.", "Co najmniej jeden termin fachowy jest wyjaśniony."],
    ["Es gibt ein Beispiel oder eine Zahl.", "Jest przykład lub liczba."],
    ["Sachlich, im Präsens, passt zum Überblick in der Einleitung.", "Rzeczowo, w czasie teraźniejszym, pasuje do zapowiedzi we wstępie."],
  ],
  MUSTER: [
    ["Das Training", "h"],
    ["Ein Schwimmtraining dauert meist zwei Stunden. Zuerst schwimmen sich die Sportler ein, danach folgen Technik- und Intervallübungen. ", 1],
    ["Bei einem Intervall schwimmt man eine Strecke mehrmals schnell und macht dazwischen kurze Pausen. ", 2],
    ["Zum Beispiel schwimmt man zehnmal 100 Meter mit je 20 Sekunden Pause. Viele Leistungsschwimmer trainieren neunmal pro Woche.", 3],
  ],
};
