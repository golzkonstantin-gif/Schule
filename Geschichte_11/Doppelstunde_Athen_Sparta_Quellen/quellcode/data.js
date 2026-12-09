// Doppelstunde „Athen und Sparta – wem können wir trauen?“ (Mi 9.12., 90 Min.)
// Schwerpunkt Kompetenz: Glaubwürdigkeit beurteilen = Sachurteil, Schritt 4a; TATTEA als Prüfraster. Gruppenpuzzle (14 Schüler).
// Quellentexte: eigene Übersetzung nach dem griechischen Text, gekürzt – vor dem Druck mit einer Schulausgabe abgleichen.
const BREITE = 84;
function umbrechen(text, w) {
  const out = []; let cur = "";
  for (const wort of text.split(" ")) { if ((cur + " " + wort).trim().length > w) { out.push(cur); cur = wort; } else cur = (cur ? cur + " " : "") + wort; }
  out.push(cur); return out;
}

const QUELLEN = {
  A: {
    kurz: "Xenophon", personen: 3,
    titel: "Xenophon: Die Verfassung der Lakedaimonier (um 380 v. Chr.)",
    einleitung: "Xenophon (um 430 – um 355 v. Chr.) stammte aus einer wohlhabenden Athener Familie und war Schüler des Philosophen Sokrates. Später kämpfte er an der Seite des spartanischen Königs Agesilaos, auch gegen Athen. Deshalb wurde er aus Athen verbannt und lebte rund zwanzig Jahre auf einem Landgut, das ihm die Spartaner geschenkt hatten. Nach antiker Überlieferung ließ er seine Söhne in Sparta erziehen. – Lakedaimonier = Spartaner; Lykurg = sagenhafter Gesetzgeber Spartas.",
    nachweis: "Xenophon, Lakedaimonion politeia 1,1–2; 2,1–8; 14,1–7. Eigene Übersetzung, gekürzt.",
    absaetze: [
      "(1,1) Als ich einmal darüber nachdachte, dass Sparta, obwohl es zu den Städten mit den wenigsten Einwohnern gehört, sich als die mächtigste und berühmteste Griechenlands erwiesen hat, wunderte ich mich, wie das wohl zugegangen sei. Als ich aber die Einrichtungen der Spartiaten betrachtete, wunderte ich mich nicht mehr. (1,2) Lykurg, der ihnen die Gesetze gab, durch deren Befolgung sie glücklich wurden, bewundere ich und halte ihn für überaus weise. […]",
      "(2,1) Die übrigen Griechen stellen ihren Söhnen, sobald diese verstehen, was man ihnen sagt, sogleich Sklaven als Aufseher zur Seite und schicken sie zu Lehrern. […] Außerdem verweichlichen sie die Füße der Knaben durch Sandalen und verzärteln ihre Körper durch wechselnde Kleidung. (2,2) Lykurg dagegen setzte über die Knaben einen Mann aus den höchsten Ämtern. Er gab ihm die Macht, die Knaben zu versammeln und streng zu bestrafen, wenn einer nachlässig war, und stellte ihm junge Männer mit Peitschen zur Seite. So herrscht dort große Scheu, verbunden mit großem Gehorsam. (2,3) Statt die Füße durch Sandalen zu verweichlichen, ordnete er an, sie durch Barfußgehen zu kräftigen. (2,4) Und statt sie durch Kleider zu verzärteln, bestimmte er, dass sie das ganze Jahr über nur ein einziges Gewand trügen. […]",
      "(2,6) Damit sie vom Hunger nicht allzu sehr geplagt würden, erlaubte er ihnen, manches zu stehlen. […] (2,8) Wer dabei erwischt wurde, bekam viele Schläge, weil er schlecht gestohlen hatte.",
      "(14,1) Wenn mich aber jemand fragt, ob mir die Gesetze des Lykurg auch heute noch unverändert zu bestehen scheinen, so kann ich das, beim Zeus, nicht mehr mit Zuversicht sagen. […] (14,3) Ich weiß, dass sie früher fürchteten, im Besitz von Gold gesehen zu werden; jetzt aber gibt es welche, die sich sogar damit brüsten. […] (14,7) Es ist also kein Wunder, wenn man ihnen Vorwürfe macht, da sie offenkundig weder dem Gott noch den Gesetzen des Lykurg gehorchen.",
    ],
    leitfrage: "Ein Athener lobt Sparta. Warum – und kann man ihm trauen?",
    bild: "von Sparta",
  },
  B: {
    kurz: "Plutarch", personen: 4,
    titel: "Plutarch: Leben des Lykurgos (um 100 n. Chr.)",
    einleitung: "Plutarch (um 45 – um 120 n. Chr.) stammte aus Chaironeia in Mittelgriechenland, das damals zum Römischen Reich gehörte, und war Priester im Heiligtum von Delphi. Er verfasste Lebensbeschreibungen berühmter Griechen und Römer. Dafür stützte er sich auf ältere, heute oft verlorene Schriften, unter anderem von Xenophon und Aristoteles. – Lykurg = sagenhafter Gesetzgeber Spartas.",
    nachweis: "Plutarch, Lykurgos 1,1; 16,1–2.10; 28,1–2.11–12. Eigene Übersetzung, gekürzt.",
    absaetze: [
      "(1,1) Über den Gesetzgeber Lykurg lässt sich überhaupt nichts sagen, was unbestritten wäre: Über seine Herkunft, seine Reisen und seinen Tod, vor allem aber über sein Wirken als Gesetzgeber gibt es ganz unterschiedliche Berichte. Am wenigsten aber ist man sich über die Zeit einig, in der er lebte.",
      "(16,1) Ein neugeborenes Kind aufzuziehen, stand nicht im Belieben des Vaters. Er brachte es an einen Ort, an dem die Ältesten seiner Phyle saßen. Sie untersuchten das Kind, und wenn es wohlgebaut und kräftig war, befahlen sie, es aufzuziehen. War es aber schwächlich und missgestaltet, schickten sie es an einen Abgrund am Taygetos-Gebirge. Denn sie meinten, ein Leben, das von Anfang an nicht auf Gesundheit und Kraft angelegt sei, nütze weder ihm selbst noch der Stadt. […] (16,10) Lesen und Schreiben lernten sie nur so viel wie nötig. Die ganze übrige Erziehung zielte darauf, gut zu gehorchen, Mühsal zu ertragen und im Kampf zu siegen.",
      "(28,1) In all dem findet sich keine Spur von Ungerechtigkeit oder Habgier, die manche den Gesetzen des Lykurg vorwerfen. Sie sagen, diese Gesetze reichten wohl aus, um tapfer zu machen, aber nicht, um gerecht zu machen. Diesen Vorwurf stützt vor allem die sogenannte Krypteia, wenn sie denn wirklich eine Einrichtung des Lykurg war, wie Aristoteles berichtet. (28,2) Sie war von folgender Art: Die Behörden schickten von Zeit zu Zeit die verständigsten jungen Männer aufs Land, jeden nur mit einem Dolch und dem nötigsten Proviant. Tagsüber verbargen sie sich an abgelegenen Orten, nachts aber kamen sie auf die Wege und töteten jeden Heloten, den sie ergriffen. […]",
      "(28,11) Deshalb sagen manche zu Recht, in Sparta sei der Freie am freiesten und der Sklave am meisten Sklave. (28,12) Ich aber glaube nicht, dass Lykurg eine so abscheuliche Einrichtung wie die Krypteia geschaffen hat. […] Ich vermute vielmehr, dass die Spartiaten erst später so grausam wurden, besonders nach dem großen Erdbeben (464 v. Chr.), als sich die Heloten gegen sie erhoben.",
    ],
    leitfrage: "Was kann jemand über Sparta wissen, der 500 Jahre später schreibt?",
    bild: "von Sparta",
  },
  C: {
    kurz: "Perikles-Rede", personen: 3,
    titel: "Thukydides: Die Gefallenenrede des Perikles (431/30 v. Chr.)",
    einleitung: "Thukydides (um 460 – um 400 v. Chr.) war ein athenischer Feldherr. Nach einer Niederlage wurde er 424 v. Chr. verbannt. Er schrieb die Geschichte des Peloponnesischen Krieges (431–404 v. Chr.) zwischen Athen und Sparta. Darin gibt er die Rede wieder, die Perikles im Winter 431/30 v. Chr. auf einer öffentlichen Trauerfeier für die ersten athenischen Gefallenen des Krieges hielt. – Lakedaimonier = Spartaner.",
    nachweis: "Thukydides, Der Peloponnesische Krieg 2,37,1–2; 2,39,1–2; 2,41,1; 1,22,1. Eigene Übersetzung, gekürzt.",
    absaetze: [
      "(2,37,1) Wir leben unter einer Verfassung, die nicht die Gesetze der Nachbarn nachahmt; eher sind wir selbst für manche ein Vorbild, als dass wir andere nachahmen. Mit Namen heißt sie Demokratie, weil sie nicht auf wenige, sondern auf die Mehrheit ausgerichtet ist. Vor dem Gesetz haben in privaten Streitigkeiten alle das gleiche Recht. Bei öffentlichen Aufgaben aber wird jeder danach vorgezogen, worin er sich auszeichnet – nicht nach seiner Herkunft, sondern nach seiner Tüchtigkeit. Und wer arm ist, aber der Stadt etwas Gutes leisten kann, wird nicht durch sein geringes Ansehen daran gehindert. (2) Frei leben wir im Staat und ebenso im alltäglichen Umgang ohne Misstrauen: Wir ärgern uns nicht über den Nachbarn, wenn er tut, was ihm gefällt. […]",
      "(2,39,1) Auch in der Vorbereitung auf den Krieg unterscheiden wir uns von unseren Gegnern: Unsere Stadt halten wir für alle offen, und niemals weisen wir Fremde aus, um sie von etwas fernzuhalten, was sie lernen oder sehen könnten. […] Bei der Erziehung streben jene schon von Jugend an durch mühsame Übung nach Mannhaftigkeit; wir aber leben ungezwungen und gehen doch nicht weniger mutig den gleichen Gefahren entgegen. (2) Ein Beweis: Die Lakedaimonier ziehen nicht allein, sondern mit allen ihren Verbündeten gegen unser Land; wir aber dringen allein in das Land der anderen ein. […]",
      "(2,41,1) Zusammenfassend sage ich: Unsere ganze Stadt ist die Schule Griechenlands.",
      "Thukydides über die Reden in seinem Werk (1,22,1): Den genauen Wortlaut der Reden im Gedächtnis zu behalten, war schwierig, für mich selbst wie für meine Gewährsleute. Ich habe die Reden deshalb so wiedergegeben, wie meiner Meinung nach jeder Redner in der jeweiligen Lage das Notwendige am ehesten gesagt hätte, und mich dabei möglichst eng an den Gesamtsinn des tatsächlich Gesagten gehalten.",
    ],
    leitfrage: "Wie viel erfahren wir über Sparta aus einer Rede, die Athen lobt?",
    bild: "von Athen und von Sparta",
  },
  D: {
    kurz: "Aristoteles", personen: 4,
    titel: "Aristoteles: Politik, Buch 2, Kapitel 9 (um 330 v. Chr.)",
    einleitung: "Aristoteles (384–322 v. Chr.) stammte aus Stageira in Nordgriechenland. Er lebte und lehrte lange in Athen, ohne athenischer Bürger zu sein, und war Lehrer Alexanders des Großen. Mit seinen Schülern sammelte er die Verfassungen von über 150 Staaten. In der „Politik“ fragt er, welche Verfassung die beste ist, und prüft dazu auch Verfassungen, die als vorbildlich gelten. Sparta war 371 v. Chr. von Theben besiegt worden und hatte danach Messenien verloren.",
    nachweis: "Aristoteles, Politik 2,9 (1269a–1271b). Eigene Übersetzung, gekürzt.",
    absaetze: [
      "(1269a) Dass in einem gut geordneten Staat die Bürger von der Arbeit für das Lebensnotwendige frei sein müssen, darin stimmt man überein. Wie das aber zu bewerkstelligen ist, ist nicht leicht zu sehen. […] Denn die Heloten haben die Spartaner oft angegriffen; sie lauern gleichsam ständig auf deren Unglück. […]",
      "(1270a) Die einen besitzen ein übermäßig großes Vermögen, die anderen ein ganz kleines; deshalb ist das Land in die Hände weniger gelangt. […] Vom gesamten Land gehören fast zwei Fünftel Frauen. […] So kam es, dass das Land zwar 1500 Reiter und 30 000 Schwerbewaffnete ernähren könnte, die Zahl der Spartiaten aber nicht einmal tausend betrug. […] Die Stadt hat nicht einen einzigen Schlag überstanden, sondern ist am Mangel an Männern zugrunde gegangen.",
      "(1270b) Schlecht geregelt ist auch das Ephorat. Diese Behörde entscheidet über die wichtigsten Dinge, die Ephoren kommen aber aus dem ganzen Volk. So gelangen oft ganz arme Leute in dieses Amt, die wegen ihrer Armut bestechlich sind. […]",
      "(1271a) Auch die Speisegemeinschaften sind nicht gut geregelt. […] Viele sind ganz arm und können den Beitrag nicht aufbringen. Nach altem Brauch aber gilt: Wer ihn nicht zahlen kann, hat keinen Anteil am Bürgerrecht. […]",
      "(1271b) Die ganze Ordnung der Gesetze ist auf einen Teil der Tugend ausgerichtet, die kriegerische, denn sie ist nützlich, um zu herrschen. Deshalb blieben die Spartaner stark, solange sie Krieg führten. Sie gingen aber zugrunde, als sie die Herrschaft gewonnen hatten, weil sie nicht verstanden, Muße zu haben, und keine andere Übung kannten, die wichtiger wäre als der Krieg.",
    ],
    leitfrage: "Warum ging Sparta nach Aristoteles zugrunde – und wie verlässlich ist seine Begründung?",
    bild: "von Sparta",
  },
};

// Zeilen je Quelle (fortlaufend über die Absätze) und Zeilenfinder
for (const q of Object.values(QUELLEN)) {
  q.zeilen = q.absaetze.map(a => umbrechen(a, BREITE));
  q.alle = q.zeilen.flat();
}
const zeileVon = (k, s) => { const q = QUELLEN[k]; let n = 0;
  for (let a = 0; a < q.absaetze.length; a++) { const i = q.absaetze[a].indexOf(s);
    if (i >= 0) { let pos = 0; for (let z = 0; z < q.zeilen[a].length; z++) { pos += q.zeilen[a][z].length + 1; if (i < pos) return n + z + 1; } }
    n += q.zeilen[a].length; }
  throw new Error(k + ": nicht gefunden: " + s); };
const Z = (k, von, bis) => { const a = zeileVon(k, von), b = bis ? zeileVon(k, bis) : a; return a === b ? `Z. ${a}` : b === a + 1 ? `Z. ${a}f.` : `Z. ${a}–${b}`; };

// Lösungen der Expertenkarte (nur Lehrkraft): [Aufgabe 1, Aufgabe 2, Aufgabe 3]
const loesung = {
  A: [
    `Sparta ist trotz weniger Einwohner die mächtigste Stadt Griechenlands (${Z("A", "Als ich einmal", "nicht mehr")}); Grund sind die Gesetze des „überaus weisen“ Lykurg. Staatliche Erziehung mit Aufseher, Strafen und Peitschenträgern erzeugt Gehorsam (${Z("A", "Lykurg dagegen", "großem Gehorsam")}); Abhärtung durch Barfußgehen, ein Gewand, Hunger und erlaubtes Stehlen (${Z("A", "Statt die Füße", "schlecht gestohlen")}) – positiv, als Gegenbild zu den „verweichlichten“ übrigen Griechen. Aber: Heute verfallen die Gesetze, manche brüsten sich mit Gold (${Z("A", "Wenn mich aber", "Lykurg gehorchen")}).`,
    "Autor: Athener, aber Bewunderer und Nutznießer Spartas (Landgut, Söhne in Sparta erzogen, gegen Athen gekämpft) → parteiisch für Sparta. Entstehungszeit: um 380 v. Chr., Zeitgenosse, kannte Sparta aus eigener Anschauung (lebte dort, Söhne in der agoge) → geringer Abstand, Wissen aus erster Hand. Textsorte/Adressat: Lobschrift auf die spartanische Verfassung für griechische Leser → will Lykurgs Ordnung als Vorbild zeigen.",
    `Glaubwürdig sind die Tatsachen zur Erziehung (Aufsicht, Strafen, Abhärtung): Er war Augenzeuge, und Plutarch (B) und die Perikles-Rede (C) berichten unabhängig Ähnliches. Nicht glaubwürdig sind die Wertungen („glücklich“, „überaus weise“, „verweichlichen“ – ${Z("A", "bewundere ich")}). Für ihn spricht, dass er den Verfall selbst zugibt (Kap. 14). Gegen ihn spricht, was er verschweigt: Die Heloten, auf deren Arbeit alles beruht, kommen nicht vor. → Für Sachinformationen brauchbar, als Bewertung parteiisch.`,
  ],
  B: [
    `Über Lykurg ist nichts sicher (${Z("B", "Über den Gesetzgeber", "in der er lebte")}). Sparta erscheint als harter Staat: Neugeborene werden von den Ältesten geprüft, schwache ausgesetzt (${Z("B", "Ein neugeborenes Kind", "noch der Stadt")}); Erziehung zu Gehorsam, Ausdauer und Kampf, kaum Bildung (${Z("B", "Lesen und Schreiben", "im Kampf zu siegen")}); Krypteia: junge Männer töten nachts Heloten (${Z("B", "Sie war von folgender Art", "den sie ergriffen")}); „der Freie am freiesten, der Sklave am meisten Sklave“ (${Z("B", "Deshalb sagen manche")}). Lykurg selbst erscheint gerecht.`,
    `Autor: Grieche der Römerzeit, Priester in Delphi, Bewunderer Lykurgs. Entstehungszeit: um 100 n. Chr., rund 500 Jahre nach Spartas Blütezeit → großer Abstand, nur aus zweiter Hand: stützt sich laut Einleitung auf Xenophon und Aristoteles (beruft sich auf Aristoteles, ${Z("B", "wie Aristoteles berichtet")}; gibt Unsicherheit selbst zu). Textsorte: Lebensbeschreibung eines berühmten Mannes → will Lykurg als großen, gerechten Gesetzgeber zeigen und Grausamkeit von ihm fernhalten (${Z("B", "Ich aber glaube nicht", "gegen sie erhoben")}).`,
    "Glaubwürdig ist, was er aus älteren Quellen übernimmt: Krypteia und harte Erziehung (Achtung: Die Krypteia hat er von Aristoteles – kein eigener, unabhängiger Beleg; die harte Erziehung berichten auch Xenophon und die Perikles-Rede). Nicht glaubwürdig ist seine eigene Wertung, Lykurg sei nicht verantwortlich und die Spartiaten seien „erst später“ grausam geworden: eine Vermutung ohne Beleg, mit der Absicht, Lykurg zu entlasten. → Großer Abstand und Bewunderung: nur mit Vorsicht, am besten im Abgleich mit älteren Quellen nutzen.",
  ],
  C: [
    `Athen: Demokratie als Vorbild für andere, Gleichheit vor dem Gesetz, Ämter nach Tüchtigkeit statt Herkunft, auch Arme können mitwirken (${Z("C", "Wir leben unter", "daran gehindert")}); Freiheit und Toleranz im Alltag (${Z("C", "Frei leben wir", "was ihm gefällt")}); offene Stadt, „Schule Griechenlands“ (${Z("C", "Zusammenfassend")}). Sparta (indirekt, „jene“): weist Fremde aus, erzieht durch mühsamen Drill, braucht für Angriffe alle Verbündeten (${Z("C", "Auch in der Vorbereitung", "Land der anderen ein")}).`,
    `Autor: Thukydides, Athener und Feldherr, Zeitgenosse; Redner Perikles, führender Politiker Athens. Entstehungszeit: 431/30 v. Chr., im ersten Kriegsjahr gegen Sparta; Wissen aus eigener Erinnerung und von Gewährsleuten; den Wortlaut hat Thukydides selbst gestaltet (${Z("C", "Thukydides über die Reden", "tatsächlich Gesagten gehalten")}). Textsorte/Adressat: Trauer- und Lobrede vor athenischen Bürgern → Mut machen, Athen überhöhen, Sparta als Gegenbild abwerten.`,
    "Glaubwürdig sind die Tatsachen über Sparta (Fremdenausweisung, harte Erziehung): Perikles nennt sie nur nebenbei, und Xenophon und Plutarch berichten die harte Erziehung ebenfalls. Über Athen: auch Arme in Ämtern (Diäten, aus der Athen-Stunde bekannt). Nicht glaubwürdig als Beschreibung sind die Wertungen („Vorbild“, „Schule Griechenlands“, „ungezwungen und doch mutig“): Selbstlob im Krieg. Verschwiegen wird, dass Frauen, Sklaven und Metöken ausgeschlossen waren. Zudem ist der Wortlaut nicht gesichert. → Aufschlussreich für das Selbstbild Athens, als Bild Spartas einseitig.",
  ],
  D: [
    `Sparta mit schweren Mängeln: Heloten als ständige Gefahr (${Z("D", "Denn die Heloten", "deren Unglück")}); Besitz sehr ungleich, Land in den Händen weniger, zwei Fünftel gehören Frauen, nicht einmal 1000 Spartiaten → Untergang durch Männermangel (${Z("D", "Die einen besitzen", "zugrunde gegangen")}); Ephoren oft arm und bestechlich (${Z("D", "Schlecht geregelt", "bestechlich sind")}); wer den Beitrag zur Speisegemeinschaft nicht zahlt, verliert das Bürgerrecht (${Z("D", "Viele sind ganz arm", "am Bürgerrecht")}); einseitig auf Krieg ausgerichtet (${Z("D", "Die ganze Ordnung", "als der Krieg")}).`,
    "Autor: Philosoph, kein athenischer Bürger, weder Partei Athens noch Spartas; sammelte über 150 Verfassungen – Wissen aus eigener Forschung, nicht als Augenzeuge der Blütezeit. Entstehungszeit: um 330 v. Chr., nach Spartas Niederlage 371 → Rückblick, kennt den Ausgang. Textsorte/Adressat: wissenschaftliche Abhandlung über die beste Verfassung für Schüler und Gelehrte → prüfen und Ursachen erklären, nicht loben.",
    "Glaubwürdig: konkrete Zahlen und Tatsachen (Heloten-Aufstände, wenige Spartiaten, Verlust des Bürgerrechts bei fehlendem Beitrag, Land im Besitz von Frauen); die Heloten-Gefahr erklärt auch die Krypteia bei Plutarch (B), der sich allerdings auf Aristoteles stützt. Die Wertungen („schlecht geregelt“, „nicht verstanden, Muße zu haben“) sind begründet, aber Urteile eines Kritikers aus der Rückschau, die den Niedergang kennt. → Vergleichsweise die glaubwürdigste Quelle, aber nicht neutral: Er sucht Fehler, um die beste Verfassung zu finden.",
  ],
};

module.exports = {
  QUELLEN, zeileVon, Z, loesung, BREITE,
  titel: "Athen und Sparta – wem können wir trauen?",
  untertitel: "Antike Quellen auf dem Prüfstand",
  leitfrage: "Sparta und Athen – wem können wir trauen?",
  schwerpunkt: "Kompetenz: die Glaubwürdigkeit einer Quelle beurteilen (Sachurteil, Schritt 4a)",
  ziel: "Ich kann beurteilen, wie glaubwürdig antike Aussagen über Sparta und Athen sind.",
  verlauf: ["Wissen prüfen: Sparta und Athen", "Werkzeug: TATTEA prüft Glaubwürdigkeit", "Allein: eine Quelle prüfen", "Gruppe: gemeinsames Urteil", "Urteil: Wem können wir trauen?"],
  falsch: [
    ["In der Volksversammlung Athens durften alle Einwohner abstimmen.", "Nur männliche Bürger ab 18 – nicht Frauen, Sklaven, Metöken."],
    ["Die wichtigsten Ämter Athens wurden gewählt.", "Die meisten Ämter wurden gelost, auch die Archonten; gewählt nur Strategen und Finanzverwalter."],
    ["Arme Athener konnten sich ein Amt nicht leisten.", "Seit Perikles gab es Diäten (Tagegelder) – auch Arme konnten Ämter übernehmen."],
  ],
  tattea: [
    ["Autor", "Haltung?", "Bewunderer, Gegner oder Prüfer?"],
    ["Entstehungszeit und -ort", "Abstand?", "Augenzeuge oder aus zweiter Hand?"],
    ["Textsorte und Adressat", "Absicht?", "loben, abwerten oder erklären?"],
    ["+ Tatsache oder Wertung?", "", "Tatsache im Sparta- bzw. Athen-Text nachprüfen"],
  ],
  aufgaben: [
    ["beschreiben", "wiedergeben, was im Text steht – geordnet, mit Zeilen, noch ohne eigene Meinung",
      k => `Beschreibe, welches Bild der Verfasser ${QUELLEN[k].bild} zeichnet.`],
    ["erläutern", "Zusammenhänge erklären: Warum schreibt er so? Nutze die Einleitung.",
      () => "Erläutere, wie Haltung, Abstand und Absicht des Verfassers dieses Bild prägen und woher er sein Wissen hat (TATTEA: Autor – Entstehungszeit – Textsorte und Adressat)."],
    ["beurteilen", "begründet entscheiden – mit Belegen aus der Quelle und aus TATTEA",
      () => "Beurteile die Glaubwürdigkeit der Quelle (Sachurteil, Schritt 4a). Unterscheide dabei Tatsachen und Wertungen und berücksichtige, was der Verfasser verschweigt."],
  ],
  // Modell an Pseudo-Xenophon (bekannt aus der Probeklausur; Zeilen wie auf dem Quellenblatt dort)
  modell: {
    quelle: "Pseudo-Xenophon: Über den Staat der Athener (430–424 v. Chr.)",
    stelle1: ["Z. 6f.", "„… weil nur das Volk es ist, das die Schiffe treibt und dadurch der Stadt ihre Machtstellung verschafft …“"],
    stelle2: ["Z. 23f.", "„… beim Volke aber Mangel an Bildung und Selbstzucht am größten und Gemeinheit …“"],
    denken: [
      ["Autor", "ein Adliger und Gegner der Demokratie – kein neutraler Zeuge."],
      ["Entstehungszeit", "zur Zeit des Perikles in Athen – er kennt die Demokratie aus eigener Anschauung."],
      ["Textsorte", "politische Streitschrift – er will die Demokratie schlechtmachen."],
      ["Tatsache", "Das Volk rudert die Schiffe (Z. 6f.): gegen seine Absicht zugegeben, und die Theten waren Ruderer. → glaubwürdig"],
      ["Wertung", "„Das Volk ist ungebildet und gemein“ (Z. 23f.): passt zu seiner Absicht. → nicht glaubwürdig"],
    ],
    urteil: [
      "Der Verfasser ist ein adliger Gegner der Demokratie und schreibt zur Zeit des Perikles: Er kennt Athen, ist aber parteiisch.",
      "Glaubwürdig ist, was er gegen seine Absicht zugibt: Das Volk rudert die Flotte (Z. 6f.).",
      "Nicht glaubwürdig ist seine Wertung, das Volk sei gemein (Z. 23f.).",
    ],
    warnung: "Parteiisch heißt nicht wertlos: Auch ein Gegner liefert brauchbare Tatsachen.",
  },
  pruef: [
    ["Ein Athener lobt Sparta. Glaubwürdiger oder weniger glaubwürdig?", "Es kommt auf seine Absicht an: Ein Lob gegen die eigene Stadt fällt auf – man muss fragen, warum er Sparta lobt (Nutznießer?)."],
    ["Woran erkennst du eine Wertung?", "Lob- oder Tadelwörter („weise“, „gemein“, „schlecht geregelt“) und Urteile statt überprüfbarer Angaben."],
  ],
  // Tafelbild / Lösung der Stammgruppen-Tabelle (kurz)
  tafel: {
    A: ["Athener, Bewunderer Spartas · Augenzeuge · Lobschrift", "streng, gehorsam, abgehärtet – Vorbild; heute Verfall", "Erziehung ✓ (Augenzeuge; auch B, C) · Lob ✗ · Heloten fehlen"],
    B: ["Grieche der Römerzeit · 500 Jahre später, zweite Hand · Biografie", "Aussetzung, Drill, Krypteia – Lykurg aber gerecht", "Krypteia ✓? nur nach Aristoteles – kein eigener Beleg · Entlastung Lykurgs ✗ (Vermutung)"],
    C: ["Athener im Krieg · Rede, Wortlaut von Thukydides · Lobrede", "Athen offen, frei, gleich; Sparta abgeschottet, Drill", "harte Erziehung Spartas ✓ (auch A, B) · Selbstlob ✗ · Ausgeschlossene verschwiegen"],
    D: ["Philosoph, kein Athener · Rückblick nach 371 · Abhandlung", "ungleich, Männermangel, Heloten-Gefahr, nur Krieg", "Zahlen, Gründe ✓ (prüfende Absicht) · Kritiker aus Rückschau"],
  },
  // Ausgefülltes Raster (Erwartung für die Gruppentabelle): [Verfasser, Bild, Glaubwürdig?]
  raster: {
    A: [`Athener, aber Bewunderer und Nutznießer Spartas (Landgut, Söhne in Sparta) · Zeitgenosse, Augenzeuge – Wissen aus erster Hand · Lobschrift: Lykurgs Ordnung als Vorbild`,
      `Sparta trotz weniger Einwohner mächtig (${Z("A", "Als ich einmal", "nicht mehr")}) · staatliche Erziehung mit Strafen, Gehorsam, Abhärtung (${Z("A", "Lykurg dagegen", "schlecht gestohlen")}) · heute Verfall, Gold (${Z("A", "Wenn mich aber", "Lykurg gehorchen")})`,
      "✓ Tatsachen zur Erziehung (Augenzeuge; auch C berichtet harte Erziehung) · ✗ Lob: „glücklich“, „überaus weise“ · Lücke: Heloten fehlen · für ihn spricht: gibt Verfall zu"],
    B: [`Grieche der Römerzeit, Priester, Bewunderer Lykurgs · ca. 500 Jahre nach Spartas Blütezeit – zweite Hand: stützt sich auf Xenophon und Aristoteles (${Z("B", "wie Aristoteles berichtet")}) · Lebensbeschreibung: Lykurg als großer Gesetzgeber`,
      `Aussetzung schwacher Kinder (${Z("B", "Ein neugeborenes Kind", "noch der Stadt")}) · Erziehung zu Gehorsam und Kampf · Krypteia: Tötung von Heloten (${Z("B", "Sie war von folgender Art", "den sie ergriffen")}) · Lykurg selbst gerecht`,
      `Krypteia nur nach Aristoteles – kein eigener Beleg · Erziehung von Xenophon übernommen · ✗ Vermutung „erst später grausam“ (${Z("B", "Ich aber glaube nicht", "gegen sie erhoben")}) soll Lykurg entlasten · selbst: nichts ist unbestritten (${Z("B", "Über den Gesetzgeber", "in der er lebte")})`],
    C: [`Thukydides: Athener, Feldherr, Zeitgenosse; Redner Perikles · 431/30 v. Chr., im Krieg gegen Sparta · Wissen aus Erinnerung und von Gewährsleuten, Wortlaut selbst gestaltet (${Z("C", "Thukydides über die Reden", "tatsächlich Gesagten gehalten")}) · Trauer- und Lobrede: Mut machen`,
      `Athen: Vorbild, Gleichheit vor dem Gesetz, Ämter nach Tüchtigkeit, auch Arme, frei und offen, „Schule Griechenlands“ · Sparta („jene“): weist Fremde aus, mühsamer Drill, braucht Verbündete (${Z("C", "Auch in der Vorbereitung", "Land der anderen ein")})`,
      "✓ Tatsachen über Sparta nebenbei genannt (Fremdenausweisung, harte Erziehung – auch bei A) · ✗ Selbstlob im Krieg („Vorbild“, „Schule Griechenlands“) · Lücke: Frauen, Sklaven, Metöken ausgeschlossen · Wortlaut nicht gesichert"],
    D: ["Philosoph, kein athenischer Bürger, weder für Athen noch für Sparta Partei · um 330 v. Chr., Rückblick nach Spartas Niederlage 371 · Wissen aus eigener Forschung (über 150 Verfassungen) · Abhandlung über die beste Verfassung: prüfen, nicht loben",
      `Heloten als ständige Gefahr · Besitz ungleich, Land in wenigen Händen, zwei Fünftel bei Frauen · nicht einmal 1000 Spartiaten → Untergang (${Z("D", "Die einen besitzen", "zugrunde gegangen")}) · arme, bestechliche Ephoren · Verlust des Bürgerrechts · nur auf Krieg ausgerichtet`,
      "✓ konkrete Zahlen und Tatsachen; Heloten-Gefahr passt zur Krypteia bei B · Wertungen („schlecht geregelt“) begründet · aber: Kritiker aus der Rückschau, sucht Fehler · vergleichsweise am glaubwürdigsten"],
  },
  stolpersteine: {
    A: ["„Er war dabei, also stimmt alles.“ → Augenzeuge heißt nicht neutral: Er ist Nutznießer Spartas.", "„Ein Athener ist gegen Sparta.“ → Einleitung lesen: verbannt, Landgut von Sparta.", "Übersehen, was fehlt: Die Heloten kommen nicht vor."],
    B: ["„Alt = nah dran.“ → 100 n. Chr. ist rund 500 Jahre nach Spartas Blütezeit.", "Lykurgs Gesetze und Plutarchs eigene Meinung verwechseln → ab „Ich aber glaube nicht“ spricht Plutarch selbst.", "„Die Krypteia ist erfunden.“ → Er bezweifelt nur, dass Lykurg sie eingeführt hat."],
    C: ["„Perikles hat genau das gesagt.“ → Den Wortlaut hat Thukydides gestaltet (1,22).", "„jene“ nicht als Spartaner erkannt → Abschnitt 2,39: Gegner = Lakedaimonier.", "Rede mit Bericht verwechseln → Trauerrede im Krieg soll Mut machen."],
    D: ["„Aristoteles ist Athener.“ → Er lebte in Athen, war aber kein Bürger.", "„Kritik = unglaubwürdig.“ → Seine Kritik ist mit Zahlen begründet; er will prüfen, nicht abwerten.", "„Frauen besitzen Land“ als Fehler ansehen → passt zur Sparta-Stunde."],
  },
  hilfen: {
    A: [`Lies ${Z("A", "Wenn mich aber", "Lykurg gehorchen")}: Was gibt er hier zu?`, "Wem verdankt Xenophon sein Landgut – und wer fehlt in seinem Bild von Sparta?", "„Glaubwürdig ist …, weil er Augenzeuge war; nicht glaubwürdig ist …, weil …“"],
    B: [`Lies ${Z("B", "Über den Gesetzgeber", "in der er lebte")} und ${Z("B", "Ich aber glaube nicht", "gegen sie erhoben")}.`, "Was weiß Plutarch sicher – und was vermutet er nur? Woran erkennst du das?", "„Plutarch übernimmt …; seine eigene Vermutung, dass …, ist nicht belegt, weil …“"],
    C: [`Lies ${Z("C", "Thukydides über die Reden", "tatsächlich Gesagten gehalten")} und ${Z("C", "Auch in der Vorbereitung", "Land der anderen ein")}.`, "Vor wem spricht Perikles – und was will er bei den Trauernden erreichen?", "„Über Sparta glaubwürdig ist …, weil Perikles es nur nebenbei nennt; als Wertung zu sehen ist …, weil …“"],
    D: [`Lies ${Z("D", "Die einen besitzen", "zugrunde gegangen")}.`, "Welche Angaben sind überprüfbare Zahlen und Tatsachen – und welche sind seine Erklärung dafür?", "„Glaubwürdig sind seine Angaben zu …, weil …; dennoch ist er nicht neutral, weil …“"],
  },
  check: "Was an deiner Quelle ist glaubwürdig, was nicht – und warum?",
  aha: [
    "Das positivste Bild von Sparta zeichnet ausgerechnet ein Athener: Xenophon.",
    "Kein Spartaner schreibt über Sparta: Unser Bild stammt von Bewunderern, Gegnern und Späteren.",
    "Auch unser Sparta-Text entsteht so: Die Forschung gleicht unabhängige Quellen ab.",
  ],
  merksatz: "Zwei Zeugen, von denen einer beim anderen abschreibt, sind nur ein Zeuge.",
  urteil: "Was mehrere antike Autoren übereinstimmend über Sparta berichten, ist gesichert.",
  urteilMuster: [
    "Die Aussage trifft nur teilweise zu. Die harte Erziehung berichten Xenophon und die Perikles-Rede unabhängig voneinander – das ist gut gestützt.",
    "Plutarch zählt nicht als weiterer Beleg, denn er kennt Xenophon; die Krypteia hat er nur von Aristoteles: zwei Autoren, ein Beleg.",
    "Und alle schreiben von außen, keiner als Spartaner.",
  ],
  urteilArgumente: [
    "Pro: Die harte staatliche Erziehung berichten Xenophon (Augenzeuge, Bewunderer), die Perikles-Rede (Gegner) und Plutarch – Quellen mit ganz unterschiedlicher Haltung.",
    "Pro: Die Unterdrückung der Heloten und die Gefahr durch sie erscheinen bei Plutarch und Aristoteles.",
    "Contra: Plutarch hat die Krypteia von Aristoteles übernommen (B, „wie Aristoteles berichtet“) – das ist kein zweiter, unabhängiger Beleg.",
    "Contra: Auch für die Erziehung ist Plutarch kein eigener Beleg – er kennt Xenophon (Einleitung B).",
    "Lehrerwissen: Platon (Nomoi 633b) beschreibt die Krypteia nur als Abhärtung (barfuß, ohne Bett, Tag und Nacht unterwegs) – ohne Tötungen. Ob regelmäßig getötet wurde, ist in der Forschung umstritten; sicher ist nur, dass es die Krypteia gab. Nur mündlich, wenn eine Gruppe nach der Krypteia fragt.",
    "Contra: Alle Autoren sind Nicht-Spartaner; ein gemeinsames Außenbild („Kriegerstaat“) kann alle prägen.",
    "Contra: Übereinstimmung in Wertungen (streng, hart) belegt nichts; prüfen lassen sich nur Tatsachen.",
    "Urteil: teilweise richtig – gesichert ist, was unabhängige Quellen mit unterschiedlicher Haltung als Tatsache berichten.",
  ],
  abschluss: "Dein Mitschüler bereitet seine Präsentation zum Peloponnesischen Krieg vor. Er will für Sparta nur Plutarch und für Athen nur die Perikles-Rede verwenden. Berate ihn begründet.",
  argumente: [
    "Plutarch schreibt rund 500 Jahre später und aus zweiter Hand – für die Zeit des Krieges kein Augenzeuge.",
    "Plutarch bewundert Lykurg und will ihn entlasten – seine Wertungen sind nicht neutral.",
    "Die Perikles-Rede ist eine Lobrede im Krieg: Sie zeigt das Selbstbild Athens, keine neutrale Beschreibung.",
    "Den Wortlaut der Rede hat Thukydides gestaltet – sie gibt nicht genau wieder, was Perikles sagte.",
    "Beide Quellen verschweigen etwas (Heloten bzw. Ausgeschlossene in Athen).",
    "Rat: mehrere Quellen mit unterschiedlicher Perspektive vergleichen (z. B. Aristoteles dazunehmen) und Tatsachen von Wertungen trennen.",
    "Rat: Tatsachen aus den Quellen mit dem Lehrbuch abgleichen – was dort bestätigt wird, kann er übernehmen.",
  ],
};
