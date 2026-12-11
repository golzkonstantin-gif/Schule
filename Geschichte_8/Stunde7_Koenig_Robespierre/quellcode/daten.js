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
  ["1", "Von der Verfassung zum Krieg", "Im September 1791 beschlossen die Abgeordneten die Verfassung, und König Ludwig XVI. schwor darauf. Frankreich war jetzt eine konstitutionelle Monarchie, die Macht des Königs war begrenzt. Viele Menschen hofften: Jetzt kehrt Ruhe ein, und es gibt genug Brot. Aber der König hatte im Juni versucht, heimlich zu fliehen. Viele fragten sich, ob er es mit der Revolution ernst meint. Im April 1792 erklärte Frankreich Österreich den Krieg. Dort lebte die Familie der Königin. Die französischen Soldaten verloren die ersten Schlachten. In Paris hieß es bald: Der König verrät unsere Pläne an den Feind. Die Menschen bekamen Angst und wurden wütend."],
  ["2", "Das Ende der Monarchie", "Am 10. August 1792 stürmten bewaffnete Pariser das Schloss des Königs, die Tuilerien. Der König wurde abgesetzt und gefangen genommen. Für viele Handwerker und Bauern war das ein Sieg: Der König, der sich der Revolution so lange widersetzt hatte, war weg. Am 22. September 1792 rief der neue Konvent die Republik aus. Frankreich hatte jetzt keinen König mehr. Viele hofften nun auf gleiche Rechte, auf Mitsprache und auf Brot. Aber das Brot blieb knapp und teuer."],
  ["3", "Hinrichtung des Königs und Terror", "Im Schloss fand man Briefe des Königs an Gegner der Revolution. Der Konvent klagte ihn wegen Verrats an. Seine Gegner sagten: Solange der König lebt, ist die Revolution in Gefahr. Seine Verteidiger sagten: Nach der Verfassung ist der König unverletzlich. Die Mehrheit stimmte für den Tod. Am 21. Januar 1793 wurde Ludwig XVI. mit der Guillotine hingerichtet. Die einen jubelten, die anderen waren entsetzt. Danach kämpfte Frankreich gegen mehrere Staaten, im Land gab es Aufstände, und das Brot blieb knapp. 1793 bekam der Wohlfahrtsausschuss fast unbegrenzte Macht. Zu ihm gehörte Robespierre, der Anführer der Jakobiner. Er sagte: Der Terror rettet die Revolution. Nach dem Gesetz über die Verdächtigen konnte jeder verhaftet werden, den man des Verrats verdächtigte. Ein Gericht verurteilte ihn fast ohne Verteidigung, oft zum Tod. Etwa sechs von zehn Opfern waren Arbeiter und Bauern. Viele hatten Angst."],
  ["4", "Der Sturz Robespierres", "Im April 1794 ließ Robespierre sogar Danton hinrichten, einen alten Mitstreiter, der den Terror beenden wollte. Nun hatte jeder Angst. Im Sommer 1794 hatte Frankreich seine Feinde besiegt, der Terror schien nicht mehr nötig. Viele Abgeordnete fürchteten, auf Robespierres nächster Liste zu stehen. Am 27. Juli 1794 stürzten sie ihn, am 28. Juli wurde er hingerichtet. Der Terror endete, und viele Pariser atmeten auf. Später sagte man: Die Revolution frisst ihre eigenen Kinder."],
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
