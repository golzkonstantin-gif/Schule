// Gemeinsame Daten: Doppelstunde „Schluss + Partnerkorrektur + Sprachtraining Nominalisierung“.
module.exports = {
  Z1: "Ich kann den Schluss eines Sachtexts schreiben: Er fasst zusammen, schlägt den Bogen zur Einleitung und gibt einen Ausblick.",
  Z2: "Ich kann Verben, die als Substantiv gebraucht werden, am Signalwort erkennen und großschreiben.",
  Z1_PL: "Potrafię napisać zakończenie tekstu informacyjnego: podsumowuje, nawiązuje do wstępu i daje perspektywę na przyszłość (Ausblick).",
  Z2_PL: "Potrafię rozpoznać czasowniki użyte jako rzeczowniki po słowie-sygnale (Signalwort) i pisać je wielką literą.",
  // Schluss
  KERN_S: "Der Schluss rundet den Sachtext ab. Er bringt nichts Neues. Er ist kurz (2–3 Sätze), sachlich und im Präsens.",
  KERN_S_PL: "Zakończenie (der Schluss) zamyka tekst. Nie wnosi nic nowego. Jest krótkie (2–3 zdania), rzeczowe i w czasie teraźniejszym (Präsens).",
  MERK_S: [
    ["Das Wichtigste zusammenfassen", "in einem Satz", "Podsumuj najważniejsze w jednym zdaniu.", ["Insgesamt zeigt sich, dass …", "… ist also mehr als …", "Zusammengefasst: …", "Das Wichtigste ist …"]],
    ["Bogen zur Einleitung", "an den Anfang anknüpfen", "Nawiąż do wstępu, np. odpowiedz na pytanie z początku.", ["Die Frage vom Anfang lässt sich jetzt beantworten: …", "Jetzt weißt du, …", "Wie am Anfang gesagt, …", "Damit ist klar, …"]],
    ["Ausblick oder Tipp", "nach vorn schauen", "Spójrz w przyszłość albo daj radę czytelnikowi.", ["Wer … ausprobieren möchte, …", "Ein Probetraining gibt es …", "In Zukunft …", "Vielleicht siehst du … bald …"]],
  ],
  MUSTER_S: {
    titel: "Tischtennis – schneller als man denkt",
    einl: "aus der Einleitung: „Ist Tischtennis nur ein Spiel für den Urlaub?“",
    teile: [
      ["Tischtennis ist also ein Sport, der Technik, Schnelligkeit und Konzentration verlangt. ", 1],
      ["Die Frage vom Anfang ist damit beantwortet: Mit dem Spiel im Urlaub hat Leistungs-Tischtennis wenig zu tun. ", 2],
      ["Wer es selbst ausprobieren möchte, kann in fast jedem Verein ein Probetraining machen.", 3],
    ],
  },
  // Partnerkorrektur: vier Fehlerarten (Tafel)
  FEHLER: [
    ["R", "Substantive groß", "das training → das Training · der trainer → der Trainer", "Rzeczowniki zawsze wielką literą (po niemiecku wszystkie!)."],
    ["R", "Verben als Substantive groß", "beim werfen → beim Werfen · das aufwärmen → das Aufwärmen", "Czasownik użyty jako rzeczownik też wielką literą."],
    ["R", "das oder dass", "Ich weiß, das ich … → Ich weiß, dass ich …   Test: Passt „dieses“ oder „welches“? → das", "„das“ = rodzajnik/zaimek (zastąpisz „dieses/welches“), „dass“ = spójnik."],
    ["Z", "Komma vor weil, wenn, dass", "Ich trainiere viel weil … → Ich trainiere viel, weil …", "Przecinek przed weil, wenn, dass."],
  ],
  // Nominalisierung
  ENTDECKEN: [
    ["Wir schlagen im Training oft auf.", "Beim Aufschlagen wirft man den Ball mindestens 16 Zentimeter hoch."],
    ["Viele Spieler trainieren täglich.", "Das Trainieren am Tisch dauert oft zwei Stunden."],
  ],
  KERN_N: "Verben können als Substantive gebraucht werden (Nominalisierung). Dann schreibt man sie groß. Man erkennt sie an einem Signalwort davor.",
  KERN_N_PL: "Czasownik może być użyty jako rzeczownik (die Nominalisierung), jak po polsku „biegać → bieganie“. Wtedy po niemiecku piszemy go wielką literą. Rozpoznasz go po słowie-sygnale (Signalwort) przed nim.",
  SIGNAL: [
    ["Artikel", "das Laufen · ein lautes Rufen", "rodzajnik: der, die, das, ein"],
    ["Präposition + Artikel", "beim Werfen · zum Aufwärmen · nach dem Essen", "przyimek + rodzajnik (beim = bei dem, zum = zu dem)"],
    ["Possessivpronomen", "mein Zögern · sein Springen", "zaimek dzierżawczy: mein, dein, sein, ihr …"],
    ["Adjektiv", "schnelles Laufen · lautes Rufen", "przymiotnik przed słowem"],
  ],
  UE1: [
    ["Beim (ZOCKEN) vergesse ich oft die Zeit.", "Zocken", "beim"],
    ["Am Wochenende (ZOCKEN) wir online.", "zocken", ""],
    ["Das (CHATTEN) im Unterricht ist verboten.", "Chatten", "das"],
    ["Wir (CHATTEN) jeden Abend.", "chatten", ""],
    ["Nach dem (ESSEN) packe ich meine Sporttasche.", "Essen", "dem"],
    ["Lautes (RUFEN) stört die Konzentration.", "Rufen", "lautes"],
    ["Mein (ZÖGERN) hat mich den Punkt gekostet.", "Zögern", "mein"],
    ["Vor dem Spiel (DEHNEN) wir uns.", "dehnen", ""],
  ],
  // Fehlertext: gleiche Struktur in drei Fassungen – je 5 Fehler (mit dem / beim / Das / Zum / Adjektiv), 1 Falle (Verb bleibt klein)
  FT: {
    Judo: { titel: "Ein Training im Judo", teile: ["Ein Judotraining beginnt immer mit dem ", ["aufwärmen", "dem", "Aufwärmen"], ". Danach üben wir die Fallschule, denn beim ", ["fallen", "beim", "Fallen"], " darf man sich nicht verletzen. ", ["Das", null], " ", ["werfen", "Das", "Werfen"], " üben wir zuerst langsam mit einem Partner. ", ["Zum", null], " ", ["abschließen", "Zum", "Abschließen"], " machen wir Randori, also freie Übungskämpfe. ", ["Schnelles", null], " ", ["reagieren", "Schnelles", "Reagieren"], " ist dabei besonders wichtig. Am Ende verbeugen wir uns vor dem Trainer."], falle: "verbeugen" },
    Handball: { titel: "Ein Training im Handball", teile: ["Ein Handballtraining beginnt immer mit dem ", ["aufwärmen", "dem", "Aufwärmen"], ". Danach üben wir Pässe, denn beim ", ["passen", "beim", "Passen"], " entstehen die meisten Ballverluste. ", ["Das", null], " ", ["werfen", "Das", "Werfen"], " aufs Tor trainieren wir in kleinen Gruppen. ", ["Zum", null], " ", ["abschließen", "Zum", "Abschließen"], " spielen wir ein Trainingsspiel. ", ["Schnelles", null], " ", ["umschalten", "Schnelles", "Umschalten"], " von Abwehr auf Angriff ist dabei besonders wichtig. Am Ende besprechen wir das Spiel mit der Trainerin."], falle: "besprechen" },
    Gewichtheben: { titel: "Ein Training im Gewichtheben", teile: ["Ein Training im Gewichtheben beginnt immer mit dem ", ["aufwärmen", "dem", "Aufwärmen"], ". Danach üben wir die Technik, denn beim ", ["reißen", "beim", "Reißen"], " muss jede Bewegung stimmen. ", ["Das", null], " ", ["stoßen", "Das", "Stoßen"], " trainieren wir zuerst mit der leeren Hantel. ", ["Zum", null], " ", ["abschließen", "Zum", "Abschließen"], " machen wir Kniebeugen für die Beinkraft. ", ["Sauberes", null], " ", ["arbeiten", "Sauberes", "Arbeiten"], " ist dabei wichtiger als viel Gewicht. Am Ende tragen wir die Ergebnisse in den Trainingsplan ein."], falle: "tragen … ein" },
  },
  ZC: [
    ["Nenne zwei Merkmale eines guten Schlusses.", "zwei von: das Wichtigste zusammenfassen · Bogen zur Einleitung · Ausblick oder Tipp · kurz, nichts Neues"],
    ["Groß oder klein? Schreibe das Wort richtig. a) Vor dem (SPRINGEN) dehne ich mich.  b) Wir (SPRINGEN) über die Hürde.", "a) Springen (Signalwort: dem)  b) springen (kein Signalwort)"],
    ["Schreibe einen Satz mit (WERFEN) als Nominalisierung. Unterstreiche das Signalwort.", "z. B. Beim Werfen muss der Arm locker sein. – Signalwort: beim"],
  ],
};
