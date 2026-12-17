// Daten für Mo 14.12. (Doppelstunde): Klausurrückgabe – Vorträge (Stadtwache, Arzt) – Weihnachten um 1800 – Gruppenauftrag 21.12.
// Teil 3 (Schwerpunkt WISSEN): eigener Sachtext für alle, gemeinsam gelesen; Operatoren vorab klären; A1 zusammenfassen, A2 These erläutern,
// Zusatz: These erörtern. Kein Zielcheck in dieser Stunde (Entscheidung der Lehrkraft 13.12.).
// Zusatzquelle für die Gruppen: ZUM-Zusammenfassung von Schleiermachers „Die Weihnachtsfeier“ (CC BY-SA 4.0).

const { umbrechen: umbr } = require("./umbruch");
const PT = 11.5, BREITE = 462;

const TITEL = "Ein Fest für die Familie – wie das Bürgertum um 1800 Weihnachten neu erfand";
const AUTOR = "nach Sabine Häcker";
const JAHR = "2026";
const QUELLE = "Sachtext nach Sabine Häcker: „Geschenke und Besinnlichkeit: Weihnachten feiert die Ideale der Aufklärung“, ZUM-Unterrichten (unterrichten.zum.de), 2026, CC BY-SA 4.0 – für den Unterricht bearbeitet. Zitate aus F. Schleiermacher, „Die Weihnachtsfeier“ (1806).";
const TATTE = "In dem Sachtext „" + TITEL + "“ " + AUTOR + " aus dem Jahr " + JAHR + " geht es darum, wie das Bürgertum um 1800 aus den Werten der Aufklärung die häusliche Weihnachtsfeier entwickelte, die Weihnachten bis heute prägt.";
const TEXT = [
  "Noch im 18. Jahrhundert war Weihnachten vor allem ein Fest der Kirche und der Straße. Man ging in die Kirche zum Weihnachtsgottesdienst, und in vielen Orten zogen in den Tagen um das Fest verkleidete Gruppen von Haus zu Haus, sangen, machten Lärm und baten um Essen und Trinken. Beschenkt wurden vor allem Kinder, oft mit Äpfeln und Nüssen. Gebildeten Bürgern erschienen viele dieser Bräuche als roh und abergläubisch.",
  "Hinter dieser Ablehnung stand die Aufklärung. Ihre Anhänger wollten die Welt mit der Vernunft erklären und lehnten es ab, dass die Kirche über Denken und Leben der Menschen bestimmte. Religion sollte eine Sache des eigenen Gefühls und Gewissens sein, nicht der Formen und Vorschriften. Zugleich zog sich das Bürgertum, das politisch kaum mitbestimmen durfte, ins Private zurück. Die Familie, in der man aus Liebe heiratete, wurde zum Ort des Glücks. Kindheit galt stärker als eigener Lebensabschnitt, den man mit Zuwendung und Bildung fördern sollte.",
  "Aus diesen Werten entstand eine neue Feier. Am Heiligabend versammelte sich die Familie, oft mit engen Freunden, in der festlich geschmückten Stube. Auf einem Gabentisch lagen für jeden die Geschenke bereit, beleuchtet von Kerzen. Erst nach und nach kam der geschmückte Tannenbaum hinzu, den sich zunächst nur wohlhabende Familien in den Städten leisteten. Geschenke sollten zeigen, dass man an den anderen gedacht hatte; vieles wurde selbst gemacht. Süßes Gebäck war ein Luxus, denn Zucker war teuer. Erst der Rübenzucker, den man ab 1801 in Preußen herzustellen begann, machte ihn im Laufe des 19. Jahrhunderts erschwinglich. Gemeinsames Singen und Hausmusik am Klavier gehörten dazu.",
  "Wie diese Feier gemeint war, zeigt der Theologe Friedrich Schleiermacher in seinem Buch „Die Weihnachtsfeier“ (1806). Darin feiert eine Gruppe gebildeter Freunde den Heiligabend und spricht über Erziehung, Liebe und Glauben. Die Figuren sind sich einig, dass Frömmigkeit etwas Innerliches sein müsse und kein „kaltes Formelwesen“. Nicht Predigt und Lehre, sondern die gemeinsame Freude mache das Fest religiös. Ein Gast beendet alle Reden mit dem Satz: „Ich bin nicht gekommen, Reden zu halten, sondern mich zu freuen mit euch.“",
  "Vieles davon ist uns heute vertraut: Heiligabend als Familienfest, die Bescherung, Baum, Lichter und Lieder. Doch die neue Feier war zunächst auch ein Zeichen der Abgrenzung. Wer sich Kerzen, Zucker und eine geheizte „gute Stube“ leisten konnte, zeigte, dass er zum Bürgertum gehörte. Tagelöhner, Dienstboten und arme Familien feierten anders oder kaum. Erst im Laufe des 19. Jahrhunderts setzte sich das bürgerliche Weihnachten in allen Schichten durch. Und während die Bürger um 1800 Innerlichkeit und Bescheidenheit betonten, ist Weihnachten heute die wichtigste Verkaufszeit des Handels.",
];
let nr = 0;
const ABSAETZE = TEXT.map((txt, a) => umbr(txt, PT, BREITE - 22).map((z) => ({ nr: ++nr, z, abs: a + 1 })));
const ALLE = ABSAETZE.flat();
function zeile(stelle) {
  let pos = 0; const flat = ALLE.map((x) => x.z).join(" "); const i = flat.indexOf(stelle);
  if (i < 0) throw new Error("Stelle nicht gefunden: " + stelle);
  for (const x of ALLE) { pos += x.z.length + 1; if (i < pos) return x.nr; }
}
const Z = (s, bis) => "Z. " + zeile(s) + (bis && zeile(bis) !== zeile(s) ? "–" + zeile(bis) : "");
const absZ = (a) => { const b = ABSAETZE[a - 1]; return "Z. " + b[0].nr + "–" + b[b.length - 1].nr; };

// Kernaussagen je Absatz (entstehen beim gemeinsamen Lesen an der Tafel – Erwartung)
const KERN = [
  "Vor 1800 war Weihnachten ein Fest der Kirche und der Straße; gebildete Bürger lehnten die Volksbräuche als roh und abergläubisch ab.",
  "Grundlage der neuen Feier sind die Aufklärung (Vernunft, Religion als Gefühl statt kirchlicher Vorschrift) und der Rückzug des Bürgertums ins Private (Liebe, Familie, Kindheit).",
  "Es entsteht die häusliche Feier: Bescherung am Gabentisch mit Kerzen, später der Baum, persönliche Geschenke, teures Gebäck und Hausmusik.",
  "Schleiermacher deutet die Feier 1806: Religiös wird das Fest durch innere Freude und Gemeinschaft, nicht durch kirchliche Formen.",
  "Die bürgerliche Feier prägt Weihnachten bis heute, war aber zunächst ein Zeichen sozialer Abgrenzung; heute ist das Fest stark kommerziell.",
];

const THESE = "Die Weihnachtsfeier um 1800 setzt die Werte des Bürgertums und der Aufklärung um.";
const THESE_E = "Unser heutiges Weihnachten wurde um 1800 erfunden.";
const ZIEL3 = "Ich kann zusammenfassen, wie das Bürgertum um 1800 Weihnachten feierte, und an Beispielen erläutern, dass die Feier bürgerliche Werte umsetzt.";
const ZIEL4 = "Ich weiß, was ich am 21.12. präsentiere, und habe mit der Recherche begonnen.";

const VERLAUF = [
  ["Klausurrückgabe und Korrekturzeichen", "10 Min."],
  ["Vorträge: Stadtwache und Arzt", "20 Min."],
  ["Weihnachten heute – und um 1800: gemeinsam lesen", "12 Min."],
  ["Operatoren klären, A1 und A2 bearbeiten", "17 Min."],
  ["Besprechung: Zusammenfassung und These", "8 Min."],
  ["Gruppen für den 21.12.: wählen, planen, starten", "20 Min."],
];

// Operatoren (nach der Operatorenliste für das Abitur, sinngemäß)
const OPERATOREN = [
  { op: "zusammenfassen", afb: "AFB I", soll: "Einleitungssatz nach TATTE (Textsorte, Autor, Titel, Thema, Erscheinungsjahr); dann die wesentlichen Aussagen knapp, geordnet, in eigenen Worten; im Präsens", nicht: "Thema nur als Stichwort; Zitate, Einzelheiten, eigene Meinung" },
  { op: "erläutern", afb: "AFB II", soll: "eine These verständlich machen: Beispiel aus dem Text (mit Zeile) nennen und erklären, wie es die These stützt („Das zeigt …, weil …“)", nicht: "nur Beispiele aufzählen oder die These wiederholen" },
  { op: "erörtern", afb: "AFB III", soll: "Argumente für und gegen eine These abwägen und zu einem begründeten Urteil kommen", nicht: "nur eine Seite darstellen; Urteil ohne Begründung" },
];

const A1 = "Fasse den Text in fünf bis sechs Sätzen zusammen. Beginne mit einem Einleitungssatz nach TATTE.";
const A2 = "Erläutere an zwei Beispielen aus dem Text die These: „" + THESE + "“";
const ZUSATZ = "Zusatz: Erörtere die These „" + THESE_E + "“ Absatz 5 liefert Argumente für beide Seiten.";

// Erwartungshorizont
const EH_A1 = TATTE + " Vor 1800 war Weihnachten ein kirchliches und öffentliches Fest mit Volksbräuchen, die gebildete Bürger als roh und abergläubisch ablehnten. Grundlage der neuen Feier waren die Ideen der Aufklärung und der Rückzug des politisch machtlosen Bürgertums in Familie und Privatleben. So entstand die Bescherung im Familienkreis mit Gabentisch, Kerzen, später dem Weihnachtsbaum, persönlichen Geschenken, teurem Gebäck und Hausmusik. Schleiermacher deutet diese Feier 1806 als religiös, weil sie innere Freude und Gemeinschaft statt kirchlicher Formen in den Mittelpunkt stellt. Die bürgerliche Feier prägt Weihnachten bis heute, war aber zunächst ein Zeichen sozialer Abgrenzung.";
const EH_A2 = [
  ["Familie und Privatleben", "Gefeiert wird nicht in Kirche oder Straße, sondern im Familienkreis in der Stube. Das setzt den bürgerlichen Rückzug ins Private um, in dem die Familie als Ort des Glücks gilt.", "Am Heiligabend versammelte sich", "festlich geschmückten Stube"],
  ["Gefühl und Zuwendung", "Geschenke sollen zeigen, dass man an den anderen gedacht hat, und sind oft selbst gemacht. Das entspricht der Liebe und Zuwendung, die in der bürgerlichen Familie zählt.", "Geschenke sollten zeigen", "selbst gemacht"],
  ["Religion ohne Kirche (Aufklärung)", "Bei Schleiermacher macht innere Freude das Fest religiös, nicht Predigt und Lehre. Das setzt die aufklärerische Forderung um, Religion sei Gefühl und Gewissen statt kirchlicher Vorschrift.", "Die Figuren sind sich einig", "das Fest religiös"],
  ["Bildung", "Hausmusik am Klavier gehört zur Feier; Musik und Bildung sind Kennzeichen des Bildungsbürgertums.", "Gemeinsames Singen", "gehörten dazu"],
  ["Abgrenzung nach unten", "Kerzen, Zucker und die „gute Stube“ zeigen, dass man zum Bürgertum gehört – die Feier ist auch ein Standeszeichen.", "Wer sich Kerzen", "zum Bürgertum gehörte"],
];
const EH_E = {
  pro: [["Familienfest, Bescherung, Baum, Lichter und Lieder stammen aus der bürgerlichen Feier.", "Vieles davon ist uns heute", "Lichter und Lieder"], ["Die häusliche Feier „entstand“ erst aus den Werten um 1800.", "Aus diesen Werten entstand"]],
  contra: [["Weihnachten als christliches Fest mit Gottesdienst gab es schon vorher.", "Man ging in die Kirche"], ["Für alle Schichten setzte es sich erst im 19. Jahrhundert durch.", "Erst im Laufe des 19. Jahrhunderts setzte"], ["Heute ist Weihnachten stark kommerziell – das widerspricht der bürgerlichen Bescheidenheit.", "Und während die Bürger", "Verkaufszeit des Handels"]],
  urteil: "Nicht das Fest, aber seine Form als Familienfest mit Bescherung wurde um 1800 im Bürgertum geprägt; allgemein und in seiner heutigen, kommerziellen Gestalt ist es jünger.",
};

const ZUM_ABSCHNITTE = [
  { titel: "Ein neues Fest – und ein Buch darüber", reihe: 0, absaetze: [
    "Zu Schleiermachers Zeit entstand die häusliche Weihnachtsfeier. Er war begeistert von dieser neuen Mode und schrieb ein Buch darüber, wie und wieso dieses neue Fest gefeiert wird. Sein Buch prägte die Art, wie das Bildungsbürgertum Weihnachten feierte – und wie es noch heute in vielen Familien gefeiert wird. Denn so wie viele Ideen der Aufklärung derart überzeugend waren, dass sie bis heute die Grundlage unserer Kultur und unserer freiheitlich-demokratischen Grundordnung bilden, ist auch die Weihnachtsfeier aus dieser Zeit in vielen Familien Teil ihrer Kultur.",
    "In seinem Buch beschreibt Schleiermacher, wie eine Gruppe von Freunden miteinander den Heiligabend feiert. Gastgeber sind Ernestine und Eduard mit ihrer Tochter Sofie. Zu Besuch sind die schwangere Agnes mit ihrem Mann Ernst und den beiden Söhnen sowie Friederike und das Ehepaar Caroline und Leonhardt. Sie alle gehören zum Bildungsbürgertum und sind evangelisch, vertreten aber unterschiedliche Positionen zu verschiedenen Themen. Indem Schleiermacher die Figuren miteinander diskutieren lässt, stellt er die Haltungen und Argumente des damaligen gesellschaftspolitischen Diskurses vor.",
  ] },
  { titel: "Die Bescherung", reihe: 1, absaetze: [
    "Der freundliche Saal ist festlich geschmückt. Alle Blumen aus dem ganzen Haus sind geholt worden und die Vorhänge sind offen, damit der hereinleuchtende Schnee an die Jahreszeit erinnert. Die Flammen der zahlreichen Lampen verbreiten ein feierliches Licht.",
    "Ernestine, die Gastgeberin, hat zur Bescherung alles hübsch arrangiert: Die Geschenke liegen für jeden an einem Platz, hübsch mit Efeu dekoriert und in weißen oder bunten Tüchern verhüllt. Die kleinen Gaben liegen auf dem Tisch, die größeren stehen unter der Tafel. An den Namensschildchen sind essbare Süßigkeiten angebracht.",
    "Die Gesellschaft, ein eng verbundener Kreis, wartet ungeduldig nebenan. Dann öffnet Ernestine die Tür und schaut auf ihre Familie und Freunde. Sofie umfasst ihre Mutter liebevoll, ihr Mann Eduard küsst sie auf das Augenlid und alle bedanken sich herzlich, dass sie es dieses Jahr übernommen hatte, die Feier auszurichten.",
    "Die Bescherung beginnt und jeder muss bei seinem Geschenk raten, wer es wohl ausgesucht hat und warum. Die Frauen können treffsicher den jeweiligen Geber ausmachen, die Männer irren sich oft. „So ist es wohl“, sagt Leonhardt, „dass die Frauen uns in diesen kleinen Dingen an Scharfsinn übertreffen.“ Friederike entgegnet, dass den Frauen dabei eine gewisse Ungeschicklichkeit von Männern in die Hände spiele. „Ihr liebt die geraden Wege und könnt weniger gut um die Ecke denken.“ – „Beides ist notwendig und ergänzt sich!“, fügt Caroline hinzu.",
    "Sofie widmet sich zuerst den süßen, gebackenen Namenszeichen und erbettelt sie von den anderen, denn sie liebt Süßigkeiten. Am meisten freut das Mädchen sich über die Klaviernoten, die sie von ihren Eltern geschenkt bekommen hat. Es sind religiöse Kompositionen über Weihnachten und sie läuft begeistert zum Vater hin, um in leidenschaftlicher Dankbarkeit ihn mit Küssen zu überdecken.",
    "Sofie hatte befürchtet, Muster zum Stricken und Sticken zu bekommen, denn sie hat eine Abneigung gegen weibliche Arbeiten – Musik hingegen liebt sie, und ganz besonders Musik im Kirchenstil. Wie nun Weihnachten eigentlich das Kinderfest ist, so konnte ihr kein lieberes Geschenk scheinen als dieses.",
    "Die Krippenszene veranlasst Sofie, ihre Mutter zu fragen: „O Mutter, ist es nicht wegen des göttlichen Kindleins, dass die Mütter Knaben lieber haben?“ Die Mutter hebt sie auf und küsst sie. Etwas später sagt Ernestine verneinend, sie könne in der Tochter die gleiche Offenbarung des Göttlichen verehren wie Maria in dem Sohn, und drückt damit aus, dass sie keinesfalls einen Sohn vorziehen würde.",
    "Die Gesellschaft versammelt sich zum Tee. Ernst spricht darüber, wie dankbar er ist, dass er und Agnes ein drittes Kind erwarten, und sagt zu seiner Frau: „Ich schließe dich aufs Neue wie ein Geschenk des heutigen Tags in meine Arme, du Geliebte!“ Ernst spricht über die Liebe und meint, dass die Liebe, wie jede echte Begeisterung, nie veraltet. Er verweist auf Ernestines Gefühl gegenüber Sofie. Ernestine gesteht, wie sehr sie ihre Tochter liebt: Sie fühle sich überschüttet mit der Fülle des Schönen und Liebenswürdigen.",
  ] },
  { titel: "Erziehung, Frömmigkeit und Kunst", reihe: 2, absaetze: [
    "Die Freundesgruppe kommt nun auf Kindererziehung zu sprechen und ist sich einig darin, dass man mit Kindern liebevoll und zärtlich umgehen soll. Betont wird, dass die Mütter eine engere Bindung zu Kindern haben. Kritisiert wird, dass die Väter oft mehr auf Tapferkeit und Tüchtigkeit, besonders bei den Jungen, achten, verbunden mit Anstrengung und Versagung; sie können sich aber an dem mütterlichen Tun fleißig orientieren, um eine unrichtige Ansicht zu korrigieren. Eduard betont anerkennend, dass die Aufgabe der Mütter ein heiliger Dienst sei.",
    "Leonhardt, der sich bewusst ist, dass die anderen ihn als Ungläubigen verspotten, kommt nun auf die religiöse Erziehung von Kindern zu sprechen und sagt, dass ihn Sofies kindliche Frömmigkeit rührt und besorgt. Man ist sich einig, dass Frömmigkeit positiv zu sehen ist, Frömmlinge jedoch werden kritisch gesehen. Denn Religion solle nichts Förmliches sein, kein Gebet zu bestimmten Zeiten, keine festen Andachtsstunden – sondern dem Gefühl folgen, wenn es jemandem so zu Mute ist. Frömmigkeit muss ein Innerliches sein, kein kaltes Formelwesen mit leeren Worten und eingedorrten Gebräuchen. In Bezug auf Sofies Beziehung zur Religion beruhigt Eduard seinen Freund mit dem Argument, dass das Mädchen gar nicht gern zur Kirche gehe.",
    "Leonhardt ist nicht überzeugt und kritisiert, dass die Eltern ihrer Tochter sogar die Bibel zu lesen geben: Wunderlich verworrene Bilder könnten sich festsetzen und das Mirakulöse könnte den Aberglauben nähren. Die Bibel den Kindern in die Hände zu geben, für welche sie niemals gemacht war, dies ist das Ärgste, meint Leonhardt. Wieder beruhigt Eduard ihn und erzählt, dass Sofie die Weihnachtsgeschichte wie ein Märchen sieht und die Bibelgeschichten keinesfalls buchstäblich glaubt.",
    "Caroline fügt hinzu, dass Sofie gern malt, von Kunst im Protestantismus aber oft nicht viel gehalten wird. Ein Kunstverständnis fehle im Protestantismus leider, wird beklagt. Dem Katholizismus wird zugutegehalten, dass dort die Künste auf die Religion angewendet werden. Zum Thema Kunst vertritt Leonhardt eine eigene Meinung: Die Künste sollen unabhängig für sich leben, sich ihre eigene Welt bildend. „Ich bin als Christ sehr unkünstlerisch, und als Künstler sehr unchristlich“, erklärt er.",
    "Eduard sagt, dass die Religion am besten mit Musik ausgedrückt werden könne. Musik mache, sehr viel besser als Worte, Religion erlebbar. Und Musik brauche keine Worte, um verstanden zu werden. Es ist auch gewiss wahr, was jemand gesagt hat, dass die Kirchenmusik nicht des Gesanges, wohl aber der Worte entbehren könnte. Sie ist verständlich genug durch ihren Charakter. Friederike beteiligt sich nicht mit Worten an dem Gespräch, sondern begleitet die Erzählungen gekonnt improvisierend auf dem Klavier.",
  ] },
  { titel: "Was Weihnachten bedeutet", reihe: 3, absaetze: [
    "Eduard kommt auf Weihnachten zu sprechen: „Was ist die schöne Sitte der Wechselgeschenke wohl anderes als reine Darstellung der religiösen Freude?“ Der Weihnachtsabend erzeuge das Zurückgehen in das Gefühl der Kindheit, die heitere Freude an der neuen Welt, die wir dem gefeierten Kinde verdanken. Der Wert der Geschenke liege darin, dass die Absicht zu erfreuen darin liegt, bestätigt Caroline. Das religiöse Gefühl könne nicht durch Worte erzeugt werden, sondern durch das Erlebnis reiner Heiterkeit. Agnes bestätigt, dass jede heitere Freude Religion ist.",
    "Die Frauen und Mädchen werden als die Seele von Festen wie Weihnachten bezeichnet, denn sie halten die Tradition und auch die Religion aufrecht. Es wird von der besonderen Mutterliebe und dem besonderen Mutterschmerz gesprochen. Caroline erzählt die berührende Geschichte von einer Freundin, deren Kind an Weihnachten sterbenskrank war, und welchen Trost die tief religiöse Mutter in dem Glauben fand, dass ihr kleiner Sohn in den Himmel kommen würde.",
    "Das Gespräch wird unterbrochen, als einige Bekannte vorbeischauen, die sich als Weihnachtsknechte* verkleidet haben. Sie bringen Kleinigkeiten für die Kinder, bekommen von Sofie deren Spielwerk gezeigt und dann einen kleinen Imbiss.",
    "Nun wird der Vorschlag gemacht, dass, nachdem zuvor die Frauen Situationen von vergangenen Weihnachtsfesten erzählt haben, jetzt die Männer sprechen, und zwar über das Weihnachtsfest. „Hat das Fest doch so viele Seiten, dass jeder es verherrlichen kann, wie er am liebsten will“, meint Friederike.",
    "Leonhardt stellt in seiner Rede die Funktion des Festes heraus, dass durch gewisse zu bestimmten Zeiten wiederkehrende Handlungen und Gebräuche das Andenken großer Begebenheiten gesichert und erhalten werde. Das Andenken an die Geburt Christi werde durch das Fest besser erhalten als durch die Schrift. Ernst meint, dass die Erscheinung des Erlösers die Quelle aller Freude in der christlichen Welt ist und dass diese Weihnachtsfreude zu Ehren Jesu Christi auf die Geschenke übergeht. Deshalb ist jeder mit dem Zubereiten eines Geschenkes beschäftigt, und in diesem Bewusstsein liegt der Zauber. Und dass alle sich überall gleichzeitig beschenken, das macht an Weihnachten die Freude aus.",
    "Nun ist Eduard an der Reihe. Er meint, dass es nicht darum gehe, wo und wie das Jesuskind geboren wurde, sondern um das Erkennen des Göttlichen in der menschlichen Natur.",
    "Während die Männer ihre Meinung zur Diskussion gestellt haben, ist noch ein weiterer Gast gekommen, Josef. Ernst fordert ihn auf, ebenfalls eine Rede über das Weihnachtsfest zu halten. „Keineswegs“, sagt Josef, „lasst uns heiter sein.“ Josef setzt dem Debattieren ein Ende: „Ich bin nicht gekommen, Reden zu halten, sondern mich zu freuen mit euch.“",
  ] },
];
const ANMERKUNG = "* Weihnachtsknechte: Bekannte, die sich als Knecht Ruprecht, Josef o. Ä. verkleiden, am Weihnachtsabend von Haus zu Haus ziehen, einen Spruch oder Segen aufsagen und dafür bewirtet werden.";
const ZUM_QUELLE = "Text: Zusammenfassung von F. Schleiermacher, „Die Weihnachtsfeier“ (1806), aus: Sabine Häcker, „Geschenke und Besinnlichkeit: Weihnachten feiert die Ideale der Aufklärung“, ZUM-Unterrichten (unterrichten.zum.de), CC BY-SA 4.0; leicht bearbeitet (Seitenangaben und Anmerkungen weggelassen, Schreibweise vereinheitlicht).";
let znr = 0;
const ZUM_BLOECKE = ZUM_ABSCHNITTE.map((a) => ({ ...a, absaetze: a.absaetze.map((txt) => umbr(txt, 11, 470).map((z) => ({ nr: ++znr, z }))) }));

// Korrekturzeichen (MBJS, Anlage 3, 08.06.2023)
const KZ_INHALT = [
  ["I/f", "inhaltlich/fachlich falsch"], ["Lg", "Verstoß gegen (fachliche) Logik"], ["Th", "Thema/Aufgabenstellung nicht beachtet"],
  ["Bg", "fehlende/falsche Begründung"], ["Zg", "Zusammenhang unklar"], ["Bl", "fehlender Beleg, falsch zitiert, fehlerhafter Materialbezug"],
  ["Df", "Definition fehlerhaft"], ["Fs", "Fachsprache nicht angewandt oder fehlerhaft"], ["Ff", "Folgefehler"],
  ["s.o.", "Wiederholungsfehler"], ["ug", "ungenau"], ["uv", "unvollständig"],
];
const KZ_SPRACHE = [
  ["R", "Rechtschreibung (auch Silbentrennung)"], ["G", "Grammatik"], ["M", "Modus falsch gebraucht"], ["T", "Tempus falsch gebraucht"],
  ["V", "Auslassung"], ["Z", "Zeichensetzung"], ["Ww", "ungeschickte/falsche Wortwahl"], ["A", "ungeschickter Ausdruck (Wortgruppe, Satz)"],
  ["W", "unbegründete Wiederholung"], ["S", "Satzbau"], ["B", "Bezug im Satz oder zwischen Sätzen unklar"], ["Zi", "falsch zitiert"],
  ["ul", "unleserlich"], ["St", "Struktur/Absätze fehlen"],
];

// Gruppen für den 21.12.
const GRUPPEN = [
  { nr: 1, icon: "kalender", titel: "Der Ablauf des Festes", fragen: [
    "Wie lief der Heiligabend in einem bürgerlichen Haus um 1800 ab – von der Vorbereitung bis zur Bescherung?",
    "Welche Bräuche waren neu (Gabentisch, Lichter, Weihnachtsbaum) – und wer konnte sie sich leisten?",
    "Welche Rolle spielten Kirchgang, Christkind, Knecht Ruprecht und die Weihnachtsknechte?",
    "Wie feierten einfache Leute auf dem Land oder in der Stadt – im Unterschied zum Bürgertum?",
  ], konkret: "einen Gabentisch oder Ablauf um 1800 nach einer Quelle nachstellen (z. B. Schleiermachers Szene, zeitgenössische Bilder)",
    such: "Bescherung · Weihnachtsbaum (Geschichte) · Christkind · Knecht Ruprecht · Weihnachten im Biedermeier · Zusatzquelle: Schleiermacher-Zusammenfassung (Blatt)" },
  { nr: 2, icon: "essen", titel: "Essen, Gebäck und Süßigkeiten", fragen: [
    "Was kam um 1800 zu Weihnachten auf den Tisch – in reichen und in armen Familien?",
    "Welches Weihnachtsgebäck gab es schon (z. B. Lebkuchen, Stollen, Springerle, Pfeffernüsse)?",
    "Warum waren Zucker und Süßigkeiten etwas Besonderes – und was änderte der Rübenzucker (erste Fabrik 1801 in Preußen)?",
    "Was verraten Sofies „süße, gebackene Namenszeichen“ über ihre Familie?",
  ], konkret: "ein Gebäck nach historischem Rezept selbst backen und zum Probieren mitbringen – mit Rezept und Zutatenliste (Allergien!)",
    such: "Lebkuchen · Christstollen · Springerle · Rübenzucker · Franz Carl Achard · Weihnachtsgebäck" },
  { nr: 3, icon: "spiel", titel: "Spiele", fragen: [
    "Welche Gesellschafts- und Familienspiele spielte man um 1800 an Winterabenden?",
    "Welche Spiele waren für Kinder, welche für Erwachsene gedacht – und welche Regeln hatten sie?",
    "Was haben die Spiele mit bürgerlicher Geselligkeit und Bildung zu tun (z. B. Rätsel, Scharaden)?",
    "Welche Spiele kennt man heute noch – vielleicht unter anderem Namen?",
  ], konkret: "zwei Spiele nach Originalbeschreibung vorstellen und eines mit der Klasse spielen (Regeln aus der Quelle, klar angeleitet)",
    such: "Pfänderspiel · Blindekuh · Scharade · Gänsespiel · Gesellschaftsspiel (Geschichte)" },
  { nr: 4, icon: "tanz", titel: "Tänze", fragen: [
    "Welche Tänze tanzte man um 1800 in Bürgerhäusern und auf Bällen?",
    "Was war am Walzer neu – und warum galt er manchen als anstößig?",
    "Wie unterschieden sich Gesellschaftstänze (z. B. Contredanse, Ecossaise, Polonaise) vom höfischen Menuett?",
    "Was sagt die Art zu tanzen über die Gesellschaft (Adel – Bürgertum, Paare – Gruppe)?",
  ], konkret: "einen Tanz nach überlieferter Beschreibung vorführen und eine Schrittfolge mit der Klasse tanzen (passende Musik mitbringen)",
    such: "Walzer (Geschichte) · Contredanse · Ecossaise · Polonaise · Menuett · Ländler" },
  { nr: 5, icon: "musik", titel: "Lieder und Hausmusik", fragen: [
    "Welche Weihnachtslieder sang man um 1800 schon – und welche bekannten Lieder sind jünger (z. B. „Stille Nacht“, 1818; „O Tannenbaum“, 1824)?",
    "Warum gehörten Hausmusik und Klavier zum Bürgertum (vgl. Sofies Klaviernoten und Friederike am Klavier)?",
    "Was ist das Besondere an einem der Lieder (Entstehung, Text, Melodie)?",
    "Warum gibt es so viele Lieder zu Weihnachten, aber kaum zu Ostern?",
  ], konkret: "ein Lied in der Fassung um 1800 vorstellen und mit der Klasse singen (Text austeilen oder zeigen; vorspielen, wer ein Instrument spielt)",
    such: "Vom Himmel hoch, da komm ich her · Es ist ein Ros entsprungen · Stille Nacht · Hausmusik · Weihnachtslied · Zusatzquelle: Schleiermacher-Zusammenfassung (Blatt)" },
];

const RAHMEN = [
  ["Termin", "Mo 21.12., Doppelstunde."],
  ["Auftrag", "Führt uns in eure Zeit: so genau und anschaulich, wie Schleiermacher 1806 die Bescherung zeigt."],
  ["Originalquelle", "mindestens eine Quelle von um 1800 (Text, Rezept, Spielbeschreibung, Liedfassung, Bild) zeigen und erklären."],
  ["Erleben", "gemeinsam nachmachen – nach historischer Vorlage (Originalrezept, überlieferte Schrittfolge, Spielregeln, Liedfassung der Zeit). Nicht einfach tanzen, nicht einfach Kekse hinstellen."],
  ["Zeit", "je Gruppe höchstens 8 Minuten Vortrag + höchstens 6 Minuten gemeinsames Erleben."],
  ["Jede und jeder", "spricht mindestens 2 Minuten über einen eigenen Teil – es gibt eine Einzelnote."],
  ["Quellen", "alle Quellen am Ende nennen. KI nur zum Suchen – jede Information in einer Quelle prüfen."],
  ["Mitbringen", "Gebäck nur mit Zutatenliste (Allergien!). Musik, Bilder oder Folien vorher testen."],
];

// Bewertung (Einzelnote) – je 10 Punkte; neues Raster ab 17.12. (ersetzt das vom 14.12.)
const KRIT = [
  ["Historische Genauigkeit und Quelle", "Originalquelle von um 1800 vorgestellt und erschlossen; Gegenstand zeitlich korrekt"],
  ["Erklären und Einordnen", "eigener Teil erklärt (wer, wann, warum); Bezug zum Bürgertum um 1800; Unterschied zu heute"],
  ["Gemeinsam erleben", "nach historischer Vorlage nachgebildet; gut angeleitet, alle beteiligt; Aufwand erkennbar"],
  ["Vortrag und Führung", "frei und anschaulich; führt durch die Zeit; Zeit eingehalten; sichere Antwort auf eine Rückfrage zum eigenen Teil"],
];
const DECKEL = "Ohne historische Vorlage (gekaufte Kekse, beliebiger Tanz, Spiel ohne Quelle): beim Kriterium „Gemeinsam erleben“ höchstens 3 Punkte.";
const BANDS = ["10–9 sehr gut erfüllt", "8–6 überwiegend erfüllt", "5–3 teilweise erfüllt", "2–0 kaum erfüllt"];

module.exports = { TITEL, AUTOR, JAHR, TATTE, QUELLE, TEXT, ABSAETZE, ALLE, zeile, Z, absZ, PT, KERN, THESE, THESE_E, ZIEL3, ZIEL4, VERLAUF, OPERATOREN, A1, A2, ZUSATZ, EH_A1, EH_A2, EH_E,
  ZUM_ABSCHNITTE, ZUM_BLOECKE, ANMERKUNG, ZUM_QUELLE, KZ_INHALT, KZ_SPRACHE, GRUPPEN, RAHMEN, KRIT, DECKEL, BANDS };
