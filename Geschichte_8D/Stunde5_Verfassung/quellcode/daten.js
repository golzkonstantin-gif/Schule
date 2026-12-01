// 14 Ereignisse, Lösungsreihenfolge. Daten wie in Stunde 1 bis 4 (8C und 8D gleich).
module.exports = [
  ["17. Juni 1789", "Der Dritte Stand (Bauern und Bürger) erklärt sich zur Nationalversammlung."],
  ["20. Juni 1789", "Der König lässt den Saal sperren, die Abgeordneten schwören im Ballhaus, nicht auseinanderzugehen, bis es eine Verfassung gibt."],
  ["14. Juli 1789", "Die Menschen in Paris stürmen die Bastille, die Festung und das Gefängnis des Königs."],
  ["4. August 1789", "Die Nationalversammlung schafft die Vorrechte von Klerus und Adel ab."],
  ["26. August 1789", "Die Nationalversammlung beschließt die Erklärung der Menschen- und Bürgerrechte."],
];
// Mischung für das Schnipselblatt (Position im Blatt -> Nummer der Lösung)
module.exports.MIX = [4, 2, 5, 1, 3];

// Buchstabe je Ereignis (Position im gemischten Schnipselblatt, von oben nach unten A bis N)
// Fünf Ereignisse: Die Buchstaben ergeben in der richtigen Reihenfolge das Lösungswort RECHT
module.exports.WORT = "RECHT";
module.exports.LETTER = module.exports.MIX.reduce((o, k, i) => { o[k] = module.exports.WORT[k - 1]; return o; }, {});
