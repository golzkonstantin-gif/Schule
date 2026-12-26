// Daten Mo 4.1. (Doppelstunde): Kleist – zwei Briefe (22.3.1801 an Wilhelmine von Zenge, 10.11.1811 an Marie von Kleist)
// Wortlaut: Heinrich von Kleist, Briefe, München: Hanser 1961 (Projekt Gutenberg), abgeglichen am 25.12. Nur gekürzt mit […].
// ACHTUNG Brief 1811: Die Passagen zum „Entschluß zu sterben“ sind ausgelassen; die Lehrkraft sagt das der Klasse offen.
// Schwerpunkt: KOMPETENZ (Briefe untersuchen und vergleichen).
const { umbrechen } = require("./umbruch");
const PT = 11.5, BREITE = 470;
const BRIEF1 = [
  "Ich hatte schon als Knabe (mich dünkt am Rhein durch eine Schrift von Wieland) mir den Gedanken angeeignet, daß die Vervollkommnung der Zweck der Schöpfung wäre. Ich glaubte, daß wir einst nach dem Tode von der Stufe der Vervollkommnung, die wir auf diesem Sterne erreichten, auf einem andern weiter fortschreiten würden, und daß wir den Schatz von Wahrheiten, den wir hier sammelten, auch dort einst brauchen könnten. Aus diesen Gedanken bildete sich so nach und nach eine eigne Religion, und das Bestreben, nie auf einen Augenblick hienieden still zu stehen, und immer unaufhörlich einem höhern Grade von Bildung entgegenzuschreiten, ward bald das einzige Prinzip meiner Tätigkeit. Bildung schien mir das einzige Ziel, das des Bestrebens, Wahrheit der einzige Reichtum, der des Besitzes würdig ist. – Ich weiß nicht, liebe Wilhelmine, ob Du diese zwei Gedanken: Wahrheit und Bildung, mit einer solchen Heiligkeit denken kannst, als ich – Das freilich, würde doch nötig sein, wenn Du den Verfolg dieser Geschichte meiner Seele verstehen willst. Mir waren sie so heilig, daß ich diesen beiden Zwecken, Wahrheit zu sammeln, und Bildung mir zu erwerben, die kostbarsten Opfer brachte – Du kennst sie. – Doch ich muß mich kurz fassen.",
  "Vor kurzem ward ich mit der neueren sogenannten Kantischen Philosophie bekannt – und Dir muß ich jetzt daraus einen Gedanken mitteilen, indem ich nicht fürchten darf, daß er Dich so tief, so schmerzhaft erschüttern wird, als mich. […]",
  "Wenn alle Menschen statt der Augen grüne Gläser hätten, so würden sie urteilen müssen, die Gegenstände, welche sie dadurch erblicken, sind grün – und nie würden sie entscheiden können, ob ihr Auge ihnen die Dinge zeigt, wie sie sind, oder ob es nicht etwas zu ihnen hinzutut, was nicht ihnen, sondern dem Auge gehört. So ist es mit dem Verstande. Wir können nicht entscheiden, ob das, was wir Wahrheit nennen, wahrhaft Wahrheit ist, oder ob es uns nur so scheint. Ist das letzte, so ist die Wahrheit, die wir hier sammeln, nach dem Tode nicht mehr – und alles Bestreben, ein Eigentum sich zu erwerben, das uns auch in das Grab folgt, ist vergeblich –",
  "Ach, Wilhelmine, wenn die Spitze dieses Gedankens Dein Herz nicht trifft, so lächle nicht über einen andern, der sich tief in seinem heiligsten Innern davon verwundet fühlt. Mein einziges, mein höchstes Ziel ist gesunken, und ich habe nun keines mehr –",
  "Seit diese Überzeugung, nämlich, daß hienieden keine Wahrheit zu finden ist, vor meine Seele trat, habe ich nicht wieder ein Buch angerührt. Ich bin untätig in meinem Zimmer umhergegangen, ich habe mich an das offne Fenster gesetzt, ich bin hinausgelaufen ins Freie, eine innerliche Unruhe trieb mich zuletzt in Tabagien und Kaffeehäuser, ich habe Schauspiele und Konzerte besucht, um mich zu zerstreuen, ich habe sogar, um mich zu betäuben, eine Torheit begangen, die Dir Carl lieber erzählen mag, als ich; und dennoch war der einzige Gedanke, den meine Seele in diesem äußeren Tumulte mit glühender Angst bearbeitete, immer nur dieser: dein einziges, dein höchstes Ziel ist gesunken – […]",
  "Liebe Wilhelmine, laß mich reisen. Arbeiten kann ich nicht, das ist nicht möglich, ich weiß nicht zu welchem Zwecke. […]"
];
const BRIEF2 = [
  "[…] Dadurch daß ich mit Schönheit und Sitte, seit meiner frühsten Jugend an, in meinen Gedanken und Schreibereien, unaufhörlichen Umgang gepflogen, bin ich so empfindlich geworden, daß mich die kleinsten Angriffe, denen das Gefühl jedes Menschen nach dem Lauf der Dinge hienieden ausgesetzt ist, doppelt und dreifach schmerzen. […]",
  "Ich habe meine Geschwister immer, zum Teil wegen ihrer gutgearteten Persönlichkeiten, zum Teil wegen der Freundschaft, die sie für mich hatten, von Herzen lieb gehabt; so wenig ich davon gesprochen habe, so gewiß ist es, daß es einer meiner herzlichsten und innigsten Wünsche war, ihnen einmal, durch meine Arbeiten und Werke, recht viel Freude und Ehre zu machen. Nun ist es zwar wahr, es war in den letzten Zeiten, von mancher Seite her, gefährlich, sich mit mir einzulassen, und ich klage sie desto weniger an, sich von mir zurückgezogen zu haben, je mehr ich die Not des Ganzen bedenke, die zum Teil auch auf ihren Schultern ruhte; aber der Gedanke, das Verdienst, das ich doch zuletzt, es sei nun groß oder klein, habe, gar nicht anerkannt zu sehn, und mich von ihnen als ein ganz nichtsnutziges Glied der menschlichen Gesellschaft, das keiner Teilnahme mehr wert sei, betrachtet zu sehn, ist mir überaus schmerzhaft, wahrhaftig, es raubt mir nicht nur die Freuden, die ich von der Zukunft hoffte, sondern es vergiftet mir auch die Vergangenheit. […]",
  "Die Allianz, die der König jetzt mit den Franzosen schließt, […]. Was soll man doch, wenn der König diese Allianz abschließt, länger bei ihm machen? Die Zeit ist ja vor der Tür, wo man wegen der Treue gegen ihn, der Aufopferung und Standhaftigkeit und aller andern bürgerlichen Tugenden, von ihm selbst gerichtet, an den Galgen kommen kann."
];
const machen = (abs) => { let nr = 0; return abs.map((a) => umbrechen(a, PT, BREITE).map((z) => ({ nr: ++nr, z }))); };
const BL1 = machen(BRIEF1), BL2 = machen(BRIEF2);
const Zf = (bl) => (a, b) => { const all = bl.flat(), flat = all.map((x) => x.z).join(" "); const f = (st) => { const i = flat.indexOf(st); if (i < 0) throw new Error("Stelle fehlt: " + st); let p = 0; for (const x of all) { p += x.z.length + 1; if (i < p) return x.nr; } }; const x = f(a), y = b ? f(b) : x; return "Z. " + x + (y !== x ? "–" + y : ""); };
const Z1 = Zf(BL1), Z2 = Zf(BL2);
const QUELLE1 = "Heinrich von Kleist: Brief an Wilhelmine von Zenge, Berlin, 22. März 1801. Aus: H. v. Kleist: Briefe. München: Hanser 1961 (Projekt Gutenberg). Gekürzt; Auslassungen mit […].";
const QUELLE2 = "Heinrich von Kleist: Brief an Marie von Kleist, Berlin, 10. November 1811. Aus: H. v. Kleist: Briefe. München: Hanser 1961 (Projekt Gutenberg). Gekürzt; Auslassungen mit […].";
const ERSTER_SATZ = "An den Ufern der Havel lebte, um die Mitte des sechzehnten Jahrhunderts, ein Roßhändler, namens Michael Kohlhaas, Sohn eines Schulmeisters, einer der rechtschaffensten zugleich und entsetzlichsten Menschen seiner Zeit.";
const ZIEL = "Ich kann untersuchen, wie Kleist in zwei Briefen den Verlust von Halt darstellt, und daraus eine begründete Erwartung an die Novelle ableiten.";
const A1 = "Analysiere die sprachliche Gestaltung der Erschütterung im Brief von 1801.";
const A2 = "Vergleiche Kleists Selbstkundgabe in den Briefen von 1801 und 1811.";
const A3 = "Formuliere eine begründete Deutungshypothese zu Michael Kohlhaas.";
const KERN = "Fasse Kleists Gedankengang in einem Satz zusammen.";
const KERN_L = "Weil wir nie prüfen können, ob unser Verstand die Dinge zeigt, wie sie sind, ist für Kleist keine sichere Wahrheit möglich, und damit verliert er das Ziel seines Lebens.";
const SATZ_A = "Kleist erkennt, dass alle Menschen die Welt grün sehen.";
const SATZ_B = "Kleist erkennt, dass wir nie wissen können, ob etwas wirklich wahr ist.";
const NACHFRAGE = "Kurz darauf bittet Kleist: „laß mich reisen“. Ist die Erschütterung nur Selbstkundgabe oder auch ein Appell?";
const DEUTUNG = "Kleist stellt den Verlust der Wahrheit wie den Verlust eines Glaubens dar: Der Gedanke verwundet ihn und nimmt seinem Leben die Richtung.";
const VERLAUF = [["Einstieg: grüne Gläser", "8 Min."], ["Der Brief von 1801", "35 Min."], ["Der Brief von 1811", "32 Min."], ["Der erste Satz der Novelle", "15 Min."]];
// [Kurzform Folie, Beispiel, Wirkung, Beleg]
const L1 = [
  ["Gedankenexperiment", "„Wenn alle Menschen statt der Augen grüne Gläser hätten …“", "macht den abstrakten Zweifel sinnlich vorstellbar; niemand ist ausgenommen", Z1("Wenn alle Menschen", "sondern dem Auge gehört")],
  ["religiöse Sprache", "„Heiligkeit“, „heilig“, „Opfer“, „eigne Religion“", "Wahrheit und Bildung waren ihm ein Glaube; ihr Verlust wirkt wie ein Glaubensverlust", Z1("eigne Religion", "kostbarsten Opfer")],
  ["Metaphern der Verletzung", "„Spitze dieses Gedankens“, „verwundet“", "der Gedanke wird zur Waffe, die Erkenntnis schmerzt körperlich", Z1("wenn die Spitze", "davon verwundet")],
  ["Reihung mit „ich“", "„Ich bin untätig …, ich habe mich …, ich bin hinausgelaufen …“", "Unruhe ohne Richtung: viel Bewegung, kein Ziel", Z1("Ich bin untätig", "eine Torheit begangen")],
  ["Wiederholung und Superlativ", "„mein einziges, mein höchstes Ziel“ – „dein einziges, dein höchstes Ziel“", "der Gedanke kreist; mit dem „dein“ spricht Kleist zu sich selbst", Z1("Mein einziges, mein höchstes", "dein höchstes Ziel ist gesunken")],
];
const L2 = [
  ["Verlorener Halt", "Wahrheit und Bildung", "Anerkennung durch die Geschwister, Vertrauen in den König"],
  ["Ursache", "ein Gedanke in ihm selbst", "das Verhalten anderer Menschen und die Politik"],
  ["Selbstbild", "der Suchende ohne Ziel", "der Verkannte, den die Geschwister für „nichtsnutzig“ halten"],
  ["Ton", "aufgewühlt, stockend", "bilanzierend, bitter"],
  ["Gemeinsam", "hohes Ideal, große Verletzbarkeit", "hohes Ideal, große Verletzbarkeit"],
];
const L3 = "Kohlhaas könnte an einem Ideal festhalten, das die Welt enttäuscht. In den Briefen verliert ein Mensch so seinen Halt. Weil er „rechtschaffen“ ist, trifft ihn Unrecht besonders hart. „Entsetzlich“ würde er dann nicht trotz, sondern wegen seiner Rechtschaffenheit.";
module.exports = { PT, BL1, BL2, Z1, Z2, QUELLE1, QUELLE2, ERSTER_SATZ, ZIEL, A1, A2, A3, KERN, KERN_L, SATZ_A, SATZ_B, NACHFRAGE, DEUTUNG, VERLAUF, L1, L2, L3 };
