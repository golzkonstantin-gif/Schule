// Fehlertext „Fehlerdetektiv“: drei Fassungen, gleiche Struktur – 15 Fehler an denselben Stellen (Nr. 1–15).
// Fehlerarten: S = Substantiv klein (5) · N = Verb als Substantiv klein (4) · D = das statt dass (3) · K = fehlendes Komma (3).
// Segment: String = richtiger Text; [falsch, richtig, Art] = Fehler; ["#", Text] = Teilüberschrift.
const S = (w, r) => [w, r, "S"], N = (w, r) => [w, r, "N"], D = () => ["das", "dass", "D"], K = () => ["", ",", "K"];
module.exports = {
  ARTEN: [
    ["S", "R", "Substantiv kleingeschrieben", 5, "rzeczownik małą literą"],
    ["N", "R", "Verb als Substantiv kleingeschrieben (Signalwort!)", 4, "czasownik jako rzeczownik małą literą"],
    ["D", "R", "„das“ statt „dass“", 3, "„das“ zamiast „dass“"],
    ["K", "Z", "Komma fehlt (vor weil, wenn, dass)", 3, "brak przecinka (przed weil, wenn, dass)"],
  ],
  FT: {
    Judo: { titel: "Judo – sanft und doch stark", seg: [
      "Wusstest du, ", D(), " Judo „sanfter Weg“ bedeutet? In diesem ", S("text", "Text"), " erfährst du, wie ein Training abläuft und welche Regeln im Wettkampf gelten.",
      ["#", "Das Training"],
      "Ein Training dauert meist zwei ", S("stunden", "Stunden"), ". Zuerst steht das ", N("aufwärmen", "Aufwärmen"), " auf dem Plan. Danach üben wir die Fallschule", K(), " weil man sich beim ", N("fallen", "Fallen"), " nicht verletzen darf. Beim Randori kämpfen zwei Partner frei gegeneinander. Der ", S("trainer", "Trainer"), " achtet darauf, ", D(), " niemand unkontrolliert wirft.",
      ["#", "Der Wettkampf"],
      "Im Wettkampf tritt man in seiner ", S("gewichtsklasse", "Gewichtsklasse"), " an. Ein Kampf dauert vier Minuten. Wer einen Ippon erzielt, gewinnt sofort. Das ist die beste Wertung im Judo. Der Kampf geht in die Verlängerung", K(), " wenn es unentschieden steht. Schnelles ", N("reagieren", "Reagieren"), " entscheidet dann oft über den Sieg.",
      ["#", "Fazit"],
      "Viele denken, ", D(), " Judo nur ein Freizeitsport ist. Doch Judo verlangt Technik, Kraft und ", S("ausdauer", "Ausdauer"), ". Zum ", N("ausprobieren", "Ausprobieren"), " bietet fast jeder Verein ein Probetraining an. Wichtig ist nur", K(), " dass man den Partner respektiert.",
    ] },
    Handball: { titel: "Handball – schnell und hart", seg: [
      "Wusstest du, ", D(), " Handball zu den schnellsten Mannschaftssportarten gehört? In diesem ", S("text", "Text"), " erfährst du, wie ein Training abläuft und welche Regeln im Spiel gelten.",
      ["#", "Das Training"],
      "Ein Training dauert meist zwei ", S("stunden", "Stunden"), ". Zuerst steht das ", N("aufwärmen", "Aufwärmen"), " auf dem Plan. Danach üben wir Pässe", K(), " weil beim ", N("passen", "Passen"), " die meisten Ballverluste entstehen. Im Abschlussspiel treten zwei Teams gegeneinander an. Die ", S("trainerin", "Trainerin"), " achtet darauf, ", D(), " jeder seine Position hält.",
      ["#", "Das Spiel"],
      "Jede ", S("mannschaft", "Mannschaft"), " hat sieben Spieler auf dem Feld. Ein Spiel dauert bei Erwachsenen zweimal dreißig Minuten. Den Torraum darf nur der Torwart betreten. Das ist der Bereich sechs Meter vor dem Tor. Es gibt eine Zeitstrafe", K(), " wenn ein Spieler grob foult. Schnelles ", N("umschalten", "Umschalten"), " entscheidet oft über den Sieg.",
      ["#", "Fazit"],
      "Viele denken, ", D(), " Handball nur ein Kampfspiel ist. Doch Handball verlangt Technik, Taktik und ", S("ausdauer", "Ausdauer"), ". Zum ", N("ausprobieren", "Ausprobieren"), " bietet fast jeder Verein ein Probetraining an. Wichtig ist nur", K(), " dass man im Team zusammenhält.",
    ] },
    Gewichtheben: { titel: "Gewichtheben – Kraft mit Köpfchen", seg: [
      "Wusstest du, ", D(), " Gewichtheben schon seit 1896 olympisch ist? In diesem ", S("text", "Text"), " erfährst du, wie ein Training abläuft und welche Regeln im Wettkampf gelten.",
      ["#", "Das Training"],
      "Ein Training dauert meist zwei ", S("stunden", "Stunden"), ". Zuerst steht das ", N("aufwärmen", "Aufwärmen"), " auf dem Plan. Danach üben wir die Technik mit der leeren Hantel", K(), " weil beim ", N("reißen", "Reißen"), " jede Bewegung stimmen muss. Später kommen schwerere Gewichte dazu. Der ", S("trainer", "Trainer"), " achtet darauf, ", D(), " niemand mit falscher Technik hebt.",
      ["#", "Der Wettkampf"],
      "Im Wettkampf tritt man in seiner ", S("gewichtsklasse", "Gewichtsklasse"), " an. Jeder Heber hat drei Versuche im Reißen und drei im Stoßen. Das ist die Grundlage für den Zweikampf. Ein Versuch ist ungültig", K(), " wenn die Hantel nicht ruhig über dem Kopf gehalten wird. Sauberes ", N("arbeiten", "Arbeiten"), " entscheidet oft über den Sieg.",
      ["#", "Fazit"],
      "Viele denken, ", D(), " Gewichtheben nur Kraft braucht. Doch Gewichtheben verlangt Technik, Schnelligkeit und ", S("beweglichkeit", "Beweglichkeit"), ". Zum ", N("ausprobieren", "Ausprobieren"), " bietet fast jeder Verein ein Probetraining an. Wichtig ist nur", K(), " dass man mit einem Trainer beginnt.",
    ] },
  },
};
