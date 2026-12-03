// Fehlertext „Fehlerdetektiv“: eine allgemeine Fassung für alle (Thema Schlaf) – 15 Fehler (Nr. 1–15).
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
    Schlaf: { titel: "Schlaf – das unterschätzte Training", seg: [
      "Wusstest du, ", D(), " Jugendliche acht bis zehn Stunden Schlaf brauchen? In diesem ", S("text", "Text"), " erfährst du, was im Schlaf passiert und wie du besser schlafen kannst.",
      ["#", "Was im Schlaf passiert"],
      "Im Schlaf erholt sich der ganze ", S("körper", "Körper"), ". Besonders wichtig ist das ", N("regenerieren", "Regenerieren"), " der Muskeln. Im Tiefschlaf schüttet der Körper Wachstumshormone aus", K(), " weil er dann Zellen repariert. Auch beim ", N("lernen", "Lernen"), " hilft der Schlaf: Das Gehirn speichert nachts, was man tagsüber geübt hat. Viele ", S("forscher", "Forscher"), " sind sich sicher, ", D(), " guter Schlaf die Leistung verbessert.",
      ["#", "Was den Schlaf stört"],
      "Ein häufiges ", S("problem", "Problem"), " ist das Handy im Bett. Das Licht des Bildschirms hält wach. Man schläft schlechter ein", K(), " wenn man kurz vor dem Schlafen noch am Bildschirm sitzt. Spätes ", N("essen", "Essen"), " stört den Schlaf ebenfalls.",
      ["#", "Fazit"],
      "Viele denken, ", D(), " Schlaf verlorene Zeit ist. Doch wer genug schläft, hat mehr ", S("energie", "Energie"), " im Training und in der Schule. Zum ", N("einschlafen", "Einschlafen"), " helfen feste Zeiten und ein dunkles Zimmer. Am wichtigsten ist", K(), " dass man jeden Tag ungefähr zur gleichen Zeit ins Bett geht.",
    ] },
  },
};
