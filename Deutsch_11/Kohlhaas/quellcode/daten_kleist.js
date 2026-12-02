// Daten für die Stunde „Kleist – was ist das für ein Mensch?“ (Do 3.12., 45 Min., Hospitation)
// Brief: Heinrich von Kleist an Marie von Kleist, 10. November 1811 (Datum bestätigt im Wikipedia-Artikel „Heinrich von Kleist“).
// Wortlaut nach der Vorlage der Lehrkraft, gekürzt mit […]. Vor dem Einsatz mit einer Werkausgabe abgleichen.

const SAETZE = [
  "[…] meine Seele ist so wund, daß mir, ich möchte fast sagen, wenn ich die Nase aus dem Fenster stecke, das Tageslicht wehe tut, das mir darauf schimmert.",
  "Dadurch daß ich mit Schönheit und Sitte, seit meiner frühsten Jugend an, in meinen Gedanken und Schreibereien, unaufhörlichen Umgang gepflogen, bin ich so empfindlich geworden, daß mich die kleinsten Angriffe […] doppelt und dreifach schmerzen.",
  "So versichre ich Dich, wollte ich doch lieber zehnmal den Tod erleiden, als noch einmal wieder erleben, was ich das letztemal in Frankfurt an der Mittagstafel zwischen meinen beiden Schwestern […] empfunden habe […].",
  "Ich habe meine Geschwister immer […] von Herzen lieb gehabt; so wenig ich davon gesprochen habe, so gewiß ist es, daß es einer meiner herzlichsten und innigsten Wünsche war, ihnen einmal, durch meine Arbeiten und Werke, recht viel Freude und Ehre zu machen.",
  "[…] aber der Gedanke, das Verdienst, das ich doch zuletzt, es sei nun groß oder klein, habe, gar nicht anerkannt zu sehn, und mich von ihnen als ein ganz nichtsnutziges Glied der menschlichen Gesellschaft, das keiner Teilnahme mehr wert sei, betrachtet zu sehn, ist mir überaus schmerzhaft […].",
];
const TEXT = SAETZE.join(" ");

// Zeilenumbruch für das Arbeitsblatt (feste Zeilen, damit die Zeilennummern im Tafelskript stimmen)
function umbrechen(text, breite) {
  const woerter = text.split(" "), zeilen = []; let z = "";
  for (const w of woerter) { if ((z + " " + w).trim().length > breite) { zeilen.push(z.trim()); z = w; } else z += " " + w; }
  if (z.trim()) zeilen.push(z.trim());
  return zeilen;
}
const ZEILEN = umbrechen(TEXT, 78);
// Zeilennummer, in der eine Stelle beginnt
function zeile(stelle) {
  const flat = ZEILEN.join(" "); const i = flat.indexOf(stelle);
  if (i < 0) throw new Error("Stelle nicht gefunden: " + stelle);
  let pos = 0; for (let k = 0; k < ZEILEN.length; k++) { pos += ZEILEN[k].length + 1; if (i < pos) return k + 1; }
}
const Z = (stelle) => "Z. " + zeile(stelle);

const WORTLEISTE = [
  ["mit etwas Umgang pflegen (gepflogen)", "sich ständig mit etwas beschäftigen"],
  ["die Sitte", "Moral, Anstand, gutes Verhalten"],
  ["jemanden versichern", "jemandem fest zusagen, beteuern"],
  ["das Verdienst", "eine Leistung, die Anerkennung verdient"],
  ["das Glied", "hier: das Mitglied"],
  ["die Teilnahme", "hier: das Mitgefühl, die Anteilnahme"],
];

const ZIEL_ANONYM = "Ich kann an einem Zitat aus einem Brief und an einer Station aus dem Leben des Schreibers belegen, was für ein Mensch er war.";
const ZIEL = "Ich kann an einem Zitat aus Kleists Brief und an einer Station seines Lebens belegen, was für ein Mensch er war.";
const LEITFRAGE = "Was ist das für ein Mensch?";

const AUFGABEN_BRIEF = [
  "Fasse in einem Satz zusammen, wie es dem Schreiber geht.",
  "Markiere, wie der Schreiber sich selbst beschreibt.",
  "Vervollständige: „Der Schreiber ist ein Mensch, der …“",
  "Vermute, in welcher Situation er diesen Brief schreibt. Belege deine Vermutung mit einem Zitat.",
];

// Erwartungshorizont zum Brief (mit Zeilennummern)
const EH_BRIEF = [
  ["„meine Seele ist so wund“, Tageslicht „tut wehe“", "verletzlich, tief erschöpft, leidet", "meine Seele ist so wund"],
  ["„so empfindlich geworden“, „doppelt und dreifach schmerzen“", "überempfindlich, sensibel", "so empfindlich geworden"],
  ["„lieber zehnmal den Tod erleiden“ – Mittagstafel in Frankfurt", "verletzt durch die Familie, verzweifelt", "lieber zehnmal den Tod"],
  ["„Freude und Ehre zu machen“ durch „Arbeiten und Werke“", "ehrgeizig, will die Familie stolz machen", "Freude und Ehre"],
  ["„gar nicht anerkannt“, „nichtsnutziges Glied der menschlichen Gesellschaft“", "nicht anerkannt, fühlt sich wertlos und ausgestoßen", "nichtsnutziges Glied"],
];

const STATIONEN = [
  {
    nr: 1, icon: "kompass", titel: "Ein Leben ohne festen Platz",
    auftrag: [["Stelle", true], [" Kleists wichtigste Lebensstationen in der richtigen Reihenfolge ", false], ["dar", true], [". Was fällt dir an diesem Lebensweg auf?", false]],
    fragen: ["Wie oft wechselt Kleist Beruf und Ort?", "Was bricht er ab – und warum?"],
    such: ["Heinrich von Kleist Leben", "Garderegiment Potsdam", "Viadrina"],
    links: ["de.wikipedia.org/wiki/Heinrich_von_Kleist"],
    eh: ["1777 in Frankfurt (Oder) geboren, Offiziersfamilie; der Vater stirbt 1788, danach Erziehung in Berlin.", "1792 Eintritt ins Garderegiment in Potsdam, Rheinfeldzug; 1797 Leutnant – trotz wachsender Zweifel am Soldatendasein.", "1799 Entlassung auf eigenen Wunsch, Studium an der Universität in Frankfurt (Oder).", "Danach Verlobung und Reisen (u. a. Paris, Schweiz), Staatsdienst in Königsberg (1804–1807), später Berlin (1809–1811)."],
    zeigt: "ruhelos, suchend; bricht mit der Familientradition (Militär), kommt nirgends an",
    brief: "„seit meiner frühsten Jugend an“, Wunsch, der Familie „Freude und Ehre“ zu machen",
  },
  {
    nr: 2, icon: "brille", titel: "Die „Kant-Krise“",
    auftrag: [["Erläutere", true], [", was man unter Kleists „Kant-Krise“ (1801) versteht und was sie für seinen Lebensplan bedeutete.", false]],
    fragen: ["Was war Kleists Lebensziel vorher?", "Warum bricht es zusammen?"],
    such: ["Kleist Kant-Krise", "Kleist Brief an Wilhelmine 22. März 1801"],
    links: ["de.wikipedia.org/wiki/Heinrich_von_Kleist (Abschnitt zu 1801)"],
    eh: ["Kleist folgt einem streng vernunftorientierten Lebensplan (Bildung, Wahrheit).", "Nach der Lektüre Kants sieht er ihn in Frage gestellt. Brief an Wilhelmine, 22. März 1801: „Wir können nicht entscheiden, ob das was wir Wahrheit nennen, wahrhaftig Wahrheit ist oder ob es uns nur so scheint […] Mein einziges, mein höchstes Ziel ist gesunken, ich habe nun keines mehr.“", "Er bricht den Plan ab und wendet sich der Dichtung zu.", "Zusatz: Der Begriff „Kant-Krise“ ist in der Forschung umstritten (Kritiker: nachträgliche Rechtfertigung einer Phase des Scheiterns)."],
    zeigt: "radikal, alles oder nichts; ein Zweifel erschüttert sein ganzes Leben",
    brief: "„so empfindlich geworden“, „Seele so wund“",
  },
  {
    nr: 3, icon: "soldat", titel: "Kleist und Napoleon",
    auftrag: [["Stelle", true], [" Preußens Lage zwischen 1806 und 1811 kurz ", false], ["dar", true], [" und ", false], ["erkläre", true], [", wie Kleist darauf reagierte.", false]],
    zitat: "„Die Allianz, die der König jetzt mit den Franzosen schließt, ist auch nicht eben gemacht mich im Leben festzuhalten.“ (aus demselben Brief)",
    zitatAuftrag: [["Erkläre", true], [" mit deinen Ergebnissen diese Stelle aus dem Brief.", false]],
    fragen: ["Was geschah 1806 mit Preußen?", "Was erlebte Kleist selbst 1807?"],
    such: ["Schlacht bei Jena und Auerstedt", "Kleist Hermannsschlacht", "Katechismus der Deutschen"],
    links: ["de.wikipedia.org/wiki/Heinrich_von_Kleist", "de.wikipedia.org/wiki/Schlacht_bei_Jena_und_Auerstedt"],
    eh: ["1806 Niederlage Preußens gegen Napoleon (Jena und Auerstedt), französische Besatzung.", "Januar 1807: Kleist wird als angeblicher Spion verhaftet und in Frankreich gefangen gehalten (Fort de Joux, Châlons).", "1808/09 „Die Hermannsschlacht“ und politische Schriften gegen Napoleon (u. a. „Katechismus der Deutschen“, 1809).", "Das Bündnis des preußischen Königs mit Frankreich (Anfang 1812 geschlossen) empfindet er als Verrat – ein Grund mehr zu verzweifeln."],
    zeigt: "leidenschaftlicher, kompromissloser Patriot; Treue und Ehre gehen ihm über alles",
    brief: "Allianz-Stelle (Stationskarte)",
  },
  {
    nr: 4, icon: "theater", titel: "Erfolg und Misserfolg",
    auftrag: [["Erläutere", true], [", wie Kleists Werke und seine Zeitung zu seinen Lebzeiten aufgenommen wurden.", false]],
    fragen: ["Was geschah 1808 in Weimar?", "Warum endeten die „Berliner Abendblätter“?"],
    such: ["Der zerbrochne Krug Uraufführung Weimar", "Goethe", "Berliner Abendblätter"],
    links: ["de.wikipedia.org/wiki/Der_zerbrochne_Krug", "de.wikipedia.org/wiki/Berliner_Abendblätter"],
    eh: ["Uraufführung des Lustspiels „Der zerbrochne Krug“ am 2. März 1808 in Weimar unter Goethe: als „langatmig und sperrig“ empfunden – Kleists Schicksal als Bühnenautor seiner Zeit „weitgehend besiegelt“.", "„Berliner Abendblätter“ ab Oktober 1810: tägliches Blatt, Publikumsmagnet waren Polizeiberichte; im Frühjahr 1811 musste die Herausgabe eingestellt werden.", "Am Ende ist Kleist nahezu mittellos und schreibt Bittbriefe (u. a. an den König)."],
    zeigt: "ehrgeizig, braucht Anerkennung, leidet an Misserfolgen",
    brief: "„das Verdienst […] gar nicht anerkannt zu sehn“, „nichtsnutziges Glied“",
  },
];
// Verteilung bei 11 Paaren: Station 2 (abstrakt) an zwei leistungsstarke Paare
const VERTEILUNG = { 1: 3, 2: 2, 3: 3, 4: 3 };

const MODELL = { zitat: "meine Seele ist so wund", satz: "Das zeigt, dass Kleist ein Mensch war, der tief verletzt war und sehr empfindlich auf seine Umwelt reagierte." };
const ZIELCHECK_MUSTER = "Kleist war ein Mensch, der … Das zeigt sich im Brief an der Stelle „…“ (Z. …) und in seinem Leben daran, dass …";
const ZIELCHECK_LOESUNG = "Kleist war ein Mensch, der Anerkennung brauchte und an Misserfolgen litt. Das zeigt sich im Brief an der Stelle, an der er schreibt, seine Familie betrachte ihn als „ganz nichtsnutziges Glied der menschlichen Gesellschaft“ (" + Z("nichtsnutziges Glied") + "), und in seinem Leben daran, dass sein Lustspiel „Der zerbrochne Krug“ 1808 in Weimar durchfiel.";

module.exports = { SAETZE, TEXT, ZEILEN, zeile, Z, WORTLEISTE, ZIEL_ANONYM, ZIEL, LEITFRAGE, AUFGABEN_BRIEF, EH_BRIEF, STATIONEN, VERTEILUNG, MODELL, ZIELCHECK_MUSTER, ZIELCHECK_LOESUNG };
