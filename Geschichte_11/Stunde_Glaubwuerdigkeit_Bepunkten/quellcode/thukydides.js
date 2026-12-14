// Thukydides 1,20–22 (Methodenkapitel) – Grundlage, um Kriterien für Glaubwürdigkeit zu erarbeiten. Eigene Übersetzung, gekürzt (vor dem Druck abgleichen).
const BREITE = 84;
function umbrechen(text, w) { const out = []; let cur = "";
  for (const wort of text.split(" ")) { if ((cur + " " + wort).trim().length > w) { out.push(cur); cur = wort; } else cur = (cur ? cur + " " : "") + wort; }
  out.push(cur); return out; }
const T = {
  titel: "Thukydides: Wie findet man die Wahrheit? (um 400 v. Chr.)",
  einleitung: "Thukydides (um 460 – um 400 v. Chr.), athenischer Feldherr, schrieb die Geschichte des Peloponnesischen Krieges zwischen Athen und Sparta – auch die Perikles-Rede aus der letzten Stunde stammt aus diesem Werk. Zu Beginn erklärt er, wie er gearbeitet hat. – Hipparchos und Hippias waren Söhne des Tyrannen Peisistratos; Harmodios und Aristogeiton töteten 514 v. Chr. Hipparchos und wurden in Athen als „Tyrannenmörder“ verehrt. Lakedaimonier = Spartaner.",
  nachweis: "Thukydides, Der Peloponnesische Krieg 1,20,1–3; 1,21,1; 1,22,2–4. Eigene Übersetzung, gekürzt.",
  absaetze: [
    "(1,20,1) Es ist schwer, jedem Zeugnis über die alte Zeit zu glauben. Denn die Menschen übernehmen die Überlieferungen über die Vergangenheit voneinander ungeprüft, auch wenn sie ihre eigene Heimat betreffen. (2) So glaubt die Menge der Athener, Hipparchos sei als Tyrann von Harmodios und Aristogeiton getötet worden; sie wissen nicht, dass Hippias als ältester Sohn des Peisistratos die Herrschaft innehatte. […] (3) Auch vieles andere, was noch heute besteht, glauben die übrigen Griechen falsch, etwa dass die Könige der Lakedaimonier nicht mit einer, sondern mit zwei Stimmen abstimmen. So wenig Mühe geben sich die meisten bei der Suche nach der Wahrheit; sie wenden sich lieber dem zu, was gerade zur Hand ist.",
    "(1,21,1) Wer meiner Darstellung folgt, wird weder den Dichtern mehr glauben, die die Ereignisse verherrlichen und übertreiben, noch den Geschichtenerzählern, die mehr darauf aus sind, den Zuhörern zu gefallen, als die Wahrheit zu sagen – Dinge, die sich nicht nachprüfen lassen und die im Lauf der Zeit ins Sagenhafte abgeglitten sind.",
    "(1,22,2) Die Ereignisse des Krieges aber habe ich nicht so aufgeschrieben, wie ich sie vom Erstbesten erfuhr, und auch nicht so, wie es mir richtig schien. Ich habe nur aufgeschrieben, wobei ich selbst dabei war, und was ich von anderen erfuhr, habe ich in jedem einzelnen Fall so genau wie möglich nachgeprüft. (3) Mühsam war diese Untersuchung, weil die Augenzeugen der einzelnen Ereignisse nicht dasselbe über dasselbe berichteten, sondern jeder so, wie er einer der beiden Seiten gewogen war oder wie er sich erinnerte. (4) Zum Zuhören wird meine Darstellung, weil das Sagenhafte fehlt, vielleicht weniger unterhaltsam sein. […] Sie ist als Besitz für immer verfasst, nicht als Prunkstück für den Augenblick.",
  ],
  aufgabe: "Arbeite heraus, woran Thukydides erkennt, ob ein Bericht glaubwürdig ist. Notiere mindestens vier Kriterien mit Zeilenangabe.",
  operator: "herausarbeiten = aus dem Text erschließen, was nicht wörtlich als Liste dasteht",
};
T.zeilen = T.absaetze.map(a => umbrechen(a, BREITE));
const zeileVon = s => { let n = 0; for (let a = 0; a < T.absaetze.length; a++) { const i = T.absaetze[a].indexOf(s);
  if (i >= 0) { let pos = 0; for (let z = 0; z < T.zeilen[a].length; z++) { pos += T.zeilen[a][z].length + 1; if (i < pos) return n + z + 1; } } n += T.zeilen[a].length; }
  throw new Error("nicht gefunden: " + s); };
const Z = (von, bis) => { const a = zeileVon(von), b = bis ? zeileVon(bis) : a; return a === b ? `Z. ${a}` : b === a + 1 ? `Z. ${a}f.` : `Z. ${a}–${b}`; };
// Erwartete Kriterien: [Kriterium bei Thukydides, Zeilen, Raster-Kriterium]
T.kriterien = [
  ["Überlieferungen nicht ungeprüft übernehmen – auch nicht über die eigene Stadt", Z("Denn die Menschen", "eigene Heimat betreffen"), "Tatsachen"],
  ["selbst dabei gewesen (Augenzeuge) statt „vom Erstbesten“ gehört", Z("Ich habe nur aufgeschrieben", "selbst dabei war"), "Abstand"],
  ["Berichte anderer nachprüfen", Z("was ich von anderen erfuhr", "nachgeprüft"), "Tatsachen"],
  ["Zeugen sind parteiisch: „einer der beiden Seiten gewogen“", Z("jeder so, wie er einer", "gewogen war"), "Haltung"],
  ["Gedächtnis täuscht", Z("wie er sich erinnerte"), "Abstand"],
  ["Absicht: Dichter übertreiben, Erzähler wollen gefallen", Z("den Dichtern mehr glauben", "die Wahrheit zu sagen"), "Absicht"],
  ["Zeugen vergleichen: Sie berichten nicht dasselbe", Z("nicht dasselbe über dasselbe"), "Vergleich mehrerer Quellen"],
  ["je länger her, desto sagenhafter", Z("im Lauf der Zeit"), "Abstand"],
];
T.Z = Z;
module.exports = T;
