// Daten für Mo 7.12. (Doppelstunde): Teil 1 Vorträge (Stadtwache, Arzt), Teil 2 Bürgertum im 18. Jahrhundert
// Text: eigene, vereinfachte Fassung NACH Klaus R. Scherpe, „Die Situation des Bürgertums im 18. Jahrhundert“
// (Unterrichtsmodell, Baustein 2, AB 2) – inhaltlich zusammengefasst, nicht abgeschrieben. Schwerpunkt der Stunde: WISSEN.

const ABSCHNITTE = [
  { titel: "1  Das Bürgertum: keine einheitliche Gruppe", text: "Im 18. Jahrhundert gab es in Deutschland kein einheitliches Bürgertum. In Frankreich und England waren bürgerliche Kaufleute und Unternehmer früh wirtschaftlich stark geworden. In Deutschland dagegen hatte der Dreißigjährige Krieg die Entwicklung lange gebremst. Nur in einigen reichen Handelsstädten konnten Kaufleute und alte Stadtfamilien ihre Stellung ausbauen. Deutschland war in viele kleine Staaten aufgeteilt, und deren Landesfürsten banden gebildete Bürger lieber als Beamte an ihre Verwaltung. Zwischen dem privilegierten Adel und dem einfachen Volk lagen deshalb sehr verschiedene Gruppen, die man unsicher „mittlere Stände“ nannte. Man erkennt sie am besten an ihren Berufen: Beamte und Juristen in der Verwaltung, Pfarrer, Ärzte, Offiziere, Professoren, Lehrer, Kaufleute, Bankiers und Besitzer von Manufakturen. Sie lebten vor allem in Residenz-, Garnisons-, Universitäts- und Handelsstädten. Am Rand standen Krämer, Handwerker und Dienstpersonal: Sie galten nicht als vollwertige Bürger, lasen aber zum Teil dieselben Bücher." },
  { titel: "2  Fleiß, Bildung, Familie: die bürgerlichen Werte", text: "Was diese Gruppen verband, war weniger der Beruf als eine gemeinsame Lebensweise. Als bürgerlich galten Aufrichtigkeit, Redlichkeit, Gelassenheit, Großmut und vor allem Fleiß. Dazu kamen Sparsamkeit, Gewissenhaftigkeit und Pflichtbewusstsein, also Tugenden, die man im Beruf brauchte. Ein Bürger sollte durch seine Arbeit zeigen, dass er ein nützliches Mitglied der Gesellschaft ist. Wichtig war außerdem die Idee, sich ein Leben lang zu bilden und zu „vervollkommnen“: durch Wissen, Lesen und die Beschäftigung mit Kunst und Moral. Halt fand der Bürger in der Vernunft, nicht mehr allein in der Kirche oder im Willen des Fürsten. Mit der Vernunft wollte er die Welt erklären und ordnen; was ihr nicht entsprach, galt als falsch und „unvernünftig“. So stärkte die Vernunft das Selbstbewusstsein der Bürger gegenüber Kirche und Fürsten. Sein Glück suchte er vor allem im Privaten: in der Familie, im Freundeskreis und im gesicherten Besitz. Vorbild war der „gute Familienvater“, der auch Mitgefühl mit Schwachen und Armen zeigt." },
  { titel: "3  Ohne politische Macht", text: "Politisch hatte das Bürgertum kaum Einfluss. Über Staat und Recht bestimmten die Fürsten und der Adel; die Bürger standen bis zum Ende des 18. Jahrhunderts abseits der öffentlichen Ämter und ohne Anspruch auf politische Macht. Die Idee, dass alle Menschen von Natur aus gleich sind, konnten sie im Staat nicht durchsetzen. Deshalb lebten sie diese Gleichheit vor allem moralisch aus: in ihrem Verhalten und in ihrem Selbstbewusstsein gegenüber dem Adel. Den Widerspruch zwischen Eigennutz im Geschäft und Verantwortung für die Gemeinschaft glichen sie durch Wohltätigkeit aus. Weil die Wirtschaft in Deutschland rückständiger war als in England, prägten nicht vor allem die Kaufleute das bürgerliche Selbstbewusstsein, sondern Gebildete: Gelehrte, Schriftsteller und Künstler. Sie wandten sich gegen eine starre Kirche und gegen die Willkür der Fürsten." },
];

// Umbruch nach echter Schriftbreite (Calibri 11,5 pt, Textspalte des Arbeitsblatts ≈ 462 pt) – für Blocksatz
const { umbrechen: umbr } = require("./umbruch");
const umbrechen = (text) => umbr(text, 11.5, 462);
// Zeilen fortlaufend über alle Abschnitte nummeriert
let nr = 0;
const BLOECKE = ABSCHNITTE.map((a) => ({ titel: a.titel, zeilen: umbrechen(a.text).map((z) => ({ nr: ++nr, z })) }));
const ALLE = BLOECKE.flatMap((b) => b.zeilen);
function zeile(stelle) {
  const flat = ALLE.map((x) => x.z).join(" "); const i = flat.indexOf(stelle);
  if (i < 0) throw new Error("Stelle nicht gefunden: " + stelle);
  let pos = 0; for (const x of ALLE) { pos += x.z.length + 1; if (i < pos) return x.nr; }
}
const Z = (s, bis) => "Z. " + zeile(s) + (bis ? "–" + zeile(bis) : "");

const WORTLEISTE = [
  ["privilegiert", "mit Vorrechten ausgestattet"], ["der Stand (die Stände)", "Gruppe, in die man hineingeboren wird"],
  ["die Manufaktur", "Großbetrieb mit Handarbeit"], ["die Residenzstadt", "Stadt, in der der Fürst wohnt und regiert"],
  ["die Tugend", "gute, vorbildliche Eigenschaft"], ["die Willkür", "Entscheidung nach Lust und Laune, ohne Regeln"],
];

const ZIEL1 = "Wir schließen die Rallye ab: Stadtwache und Arzt.";
const ZIEL2 = "Ich kann erklären, wer im 18. Jahrhundert zum Bürgertum gehörte, welche Werte es vertrat und warum es kaum politische Macht hatte.";

// Verlauf (für die Verlaufsfolien)
const VERLAUF = [
  ["Vorträge: Stadtwache und Arzt", "20 Min."],
  ["Wer war weder Adliger noch einfacher Mann?", "5 Min."],
  ["Text lesen und 5 Fragen formulieren", "15 Min."],
  ["Partnertausch: Fragen beantworten und prüfen", "12 Min."],
  ["Sicherung an der Tafel – Antwort mit Zeile", "18 Min."],
  ["Zielcheck: meine Rolle und das Bürgertum", "12 Min."],
];

// Erwartungshorizont: mögliche Fragen der SuS (mit Antwort und Zeile)
const EH_FRAGEN = [
  ["1", "Warum gab es in Deutschland kein einheitliches Bürgertum?", "Dreißigjähriger Krieg bremste die Entwicklung; viele kleine Staaten, deren Fürsten Gebildete als Beamte an sich banden; sehr verschiedene Gruppen", "kein einheitliches Bürgertum", "an ihre Verwaltung"],
  ["1", "Welche Berufe zählten zum Bürgertum?", "Beamte/Juristen, Pfarrer, Ärzte, Offiziere, Professoren, Lehrer, Kaufleute, Bankiers, Manufakturbesitzer", "Man erkennt sie am besten", "Besitzer von Manufakturen"],
  ["1", "Wer stand am Rand des Bürgertums?", "Krämer, Handwerker, Dienstpersonal – keine vollwertigen Bürger, aber teils Leser", "Am Rand standen", "dieselben Bücher"],
  ["2", "Welche Tugenden galten als bürgerlich?", "Aufrichtigkeit, Redlichkeit, Gelassenheit, Großmut, Fleiß; Sparsamkeit, Gewissenhaftigkeit, Pflichtbewusstsein", "Als bürgerlich galten", "Pflichtbewusstsein"],
  ["2", "Wodurch sollte ein Bürger seinen Wert zeigen?", "durch Arbeit als nützliches Mitglied der Gesellschaft; durch lebenslange Bildung", "Ein Bürger sollte durch seine Arbeit", "„vervollkommnen“"],
  ["2", "Welche Rolle spielte die Vernunft für den Bürger?", "Halt statt Kirche und Fürst; Welt erklären und ordnen; Unpassendes galt als „unvernünftig“; stärkte das Selbstbewusstsein", "Halt fand der Bürger", "gegenüber Kirche und Fürsten"],
  ["2", "Wo suchte der Bürger sein Glück?", "im Privaten: Familie, Freundeskreis, gesicherter Besitz; Vorbild „guter Familienvater“", "Sein Glück suchte er", "Schwachen und Armen"],
  ["3", "Warum hatte das Bürgertum kaum politische Macht?", "Fürsten und Adel bestimmten über Staat und Recht; Bürger ohne öffentliche Ämter", "Politisch hatte das Bürgertum", "politische Macht"],
  ["3", "Wie gingen Bürger damit um, dass sie Gleichheit nicht durchsetzen konnten?", "lebten sie moralisch aus: Verhalten, Selbstbewusstsein gegenüber dem Adel", "Die Idee, dass alle Menschen", "gegenüber dem Adel"],
  ["3", "Wer prägte in Deutschland das bürgerliche Selbstbewusstsein – und warum?", "Gebildete (Gelehrte, Schriftsteller, Künstler), weil die Wirtschaft rückständiger war als in England", "Weil die Wirtschaft in Deutschland", "Schriftsteller und Künstler"],
];

// Rollen der Rallye und Bürgerlichkeit (Erwartung für den Zielcheck)
const ROLLEN = [
  ["Richter / Jurist", "Bürgertum", "Juristen und Beamte in der Verwaltung", "Man erkennt sie am besten"],
  ["Bürgermeister", "Bürgertum", "Stadtbürger, verwaltet die Stadt – aber ohne Macht über Staat und Recht", "Politisch hatte das Bürgertum"],
  ["Kaufleute und Händler", "Bürgertum", "Kaufleute, Fleiß und Sparsamkeit; in Deutschland schwächer als in England", "Weil die Wirtschaft in Deutschland"],
  ["Besucher und Reisende", "je nach Person", "abhängig vom Beruf; Bildungsreise als bürgerliches Ideal (Vervollkommnung)", "Wichtig war außerdem die Idee"],
  ["Lehrer", "Bürgertum", "Lehrer gehören dazu; Bildung als bürgerlicher Wert", "Man erkennt sie am besten"],
  ["Reiche Familie (Kaufleute/Unternehmer)", "Bürgertum", "Manufakturbesitzer; Glück im Privaten, Familienvater als Vorbild", "Sein Glück suchte er"],
  ["Soldat (einfacher Soldat)", "nicht bürgerlich", "einfaches Volk; nur Offiziere werden genannt (in Preußen meist adlig)", "Offiziere"],
  ["Stadtwache am Tor", "Grenzfall", "kleiner städtischer Bediensteter – zwischen Bürgertum und Volk", "Am Rand standen"],
  ["Arzt", "Bürgertum", "Ärzte gehören dazu; Bildung, Nützlichkeit", "Man erkennt sie am besten"],
  ["17-Jähriger", "je nach Weg", "Student: bürgerlich (Bildung); Lehrling/Handwerker: am Rand; Soldat: Volk", "Am Rand standen"],
  ["Oderschiffer", "nicht bürgerlich / Grenzfall", "Gewerbe und Handarbeit, eher einfaches Volk", "Am Rand standen"],
];

const ZIELCHECK = [
  "Ordne deine Rolle aus der Rallye ein: Bürgertum, Grenzfall oder nicht bürgerlich? Begründe mit einer Zeile aus dem Text.",
  "Nenne einen bürgerlichen Wert, der für deine Rolle wichtig war – oder erkläre, warum er fehlte.",
  "Abschlussfrage: Warum konnte selbst ein reicher Kaufmann um 1790 kaum politisch mitbestimmen?",
];

module.exports = { ABSCHNITTE, BLOECKE, ALLE, zeile, Z, WORTLEISTE, ZIEL1, ZIEL2, VERLAUF, EH_FRAGEN, ROLLEN, ZIELCHECK };
