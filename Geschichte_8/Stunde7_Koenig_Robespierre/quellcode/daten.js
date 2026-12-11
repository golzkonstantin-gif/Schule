// Gemeinsame Daten 8C und 8D (gleicher Wortlaut)
const zs = [
  ["September 1791", "Die {Abgeordneten} beschließen die erste {Verfassung}. <h>Viele hoffen auf Ruhe und Brot.</h>"],
  ["April 1792", "Frankreich erklärt {Österreich} den Krieg. Die ersten Schlachten gehen verloren. <e>Die Menschen haben Angst.</e>"],
  ["10. August 1792", "Pariser stürmen das {Schloss} des Königs. Der {König} wird abgesetzt. <h>Viele sehen einen Sieg.</h>"],
  ["22. September 1792", "Frankreich wird zur {Republik}. <h>Viele hoffen auf gleiche Rechte und Mitsprache.</h>"],
  ["21. Januar 1793", "Der König wird in {Paris} hingerichtet. <h>Die einen jubeln,</h> <e>die anderen sind entsetzt.</e>"],
  ["1793", "Der Wohlfahrtsausschuss unter Robespierre beginnt den {Terror}. Gegner kommen vor ein {Gericht}. <e>Das Brot bleibt knapp, die Menschen haben Angst.</e>"],
  ["April 1794", "Robespierre lässt {Danton} hinrichten. <e>Jetzt hat jeder Angst.</e>"],
  ["27./28. Juli 1794", "Die {Abgeordneten} stürzen Robespierre. Er wird {hingerichtet}. <h>Viele atmen auf.</h>"],
];
const woerter = [...new Set(zs.flatMap((z) => [...z[1].matchAll(/\{([^}]+)\}/g)].map((m) => m[1])))];
const ablenker = ["Bastille", "Generalstände"];
const vorlese = [
  ["1", "Von der Verfassung zum Krieg", "1789 hatten die Menschen viel erwartet: Brot, gleiche Rechte und ein Mitspracherecht. Im September 1791 beschlossen die Abgeordneten die erste Verfassung. Der König schwor darauf, seine Macht war nun begrenzt. Viele hofften: Jetzt kehrt Ruhe ein, und es gibt genug Brot. Doch Handwerker und Tagelöhner durften nicht wählen, weil sie zu wenig Steuern zahlten. Außerdem hatte der König im Juni versucht, heimlich ins Ausland zu fliehen. Viele fragten sich: Meint er es ernst mit der Revolution? Im April 1792 erklärte Frankreich Österreich den Krieg, denn die Revolutionäre fürchteten einen Angriff der Fürsten Europas. Doch die ersten Schlachten gingen verloren. In Paris hieß es: Der König verrät unsere Pläne. Die Menschen bekamen Angst."],
  ["2", "Das Ende der Monarchie", "Die Feinde rückten näher, und das Brot wurde teurer. Am 10. August 1792 stürmten bewaffnete Pariser das Schloss des Königs, die Tuilerien. Sie wollten nicht länger abwarten. Der König wurde abgesetzt und gefangen genommen. Für viele Handwerker und Bauern war das ein Sieg, denn der König, der sich der Revolution so lange widersetzt hatte, war weg. Am 22. September 1792 rief der neue Konvent die Republik aus. Nun hofften viele auf gleiche Rechte, auf Mitsprache und auf Brot. Doch die Hoffnung hatte einen Preis: Der gefangene König war ein Problem, solange er lebte."],
  ["3", "Hinrichtung des Königs und Terror", "Im Schloss fand man Briefe des Königs an Gegner der Revolution. Der Konvent klagte ihn wegen Verrats an. Seine Gegner sagten: Solange der König lebt, ist die Revolution in Gefahr. Seine Verteidiger sagten: Nach der Verfassung ist der König unverletzlich. Die Mehrheit stimmte für den Tod. Am 21. Januar 1793 wurde Ludwig XVI. in Paris hingerichtet. Die einen jubelten, die anderen waren entsetzt. Danach kämpfte Frankreich gegen mehrere Staaten, im Land gab es Aufstände, und das Brot blieb knapp. 1793 bekam der Wohlfahrtsausschuss fast unbegrenzte Macht. Zu ihm gehörte Robespierre, der Anführer der Jakobiner. Er sagte: Der Terror rettet die Revolution. Wer verdächtig war, konnte verhaftet werden. Ein Gericht verurteilte ihn fast ohne Verteidigung, oft zum Tod. Etwa sechs von zehn Opfern waren Arbeiter und Bauern. Die Menschen hatten Angst."],
  ["4", "Der Sturz Robespierres", "Im April 1794 ließ Robespierre sogar Danton hinrichten, einen alten Mitstreiter, der den Terror beenden wollte. Nun hatte jeder Angst. Im Sommer 1794 hatte Frankreich seine Feinde besiegt, und der Terror schien nicht mehr nötig. Viele Abgeordnete fürchteten, auf Robespierres nächster Liste zu stehen. Am 27. Juli 1794 stürzten sie ihn, am 28. Juli wurde er hingerichtet. Der Terror endete, und viele Pariser atmeten auf. Die Hoffnung von 1789 auf Freiheit und Gleichheit war für viele bitter enttäuscht worden. Später sagte man: Die Revolution frisst ihre eigenen Kinder."],
];
const brief = [
  "Paris, den 3. August 1794",
  "Lieber Cousin Jacques,",
  ["Ich schreibe dir, weil in Paris in den letzten Monaten so viel geschehen ist, dass du auf dem Land kaum etwas davon erfahren hast. Seit der Verfassung von 1791 habe ich vieles erlebt, das ich dir erzählen muss."],
  ["Zuerst erklärte Frankreich Österreich den Krieg, und im August 1792 stürmten die Pariser die Tuilerien. Danach riefen die Abgeordneten die Republik aus, und im Januar 1793 wurde der König hingerichtet. Das hatte zur Folge, dass der Wohlfahrtsausschuss unter Robespierre den Terror einführte. Später ließ Robespierre sogar Danton hinrichten. Schließlich stürzten ihn die Abgeordneten am 27. Juli 1794, und er wurde hingerichtet."],
  ["1789 hoffte ich auf Brot und gleiche Rechte. Erfüllt hat sich, dass es keinen König mehr gibt, denn seit der Republik haben Handwerker wie ich mehr Mitsprache. Enttäuscht hat mich, dass das Brot knapp und teuer blieb, denn der Krieg und die Aufstände kosteten viel."],
  ["Ich finde den Terror nicht vertretbar, weil er das Recht auf Leben verletzte. Ein Beispiel dafür ist Danton, den Robespierre hinrichten ließ, obwohl er den Terror beenden wollte."],
  ["Ich hoffe, dass endlich Ruhe einkehrt. Es grüßt dich herzlich dein Pierre."],
];
module.exports = { zs, woerter, ablenker, vorlese, brief };
