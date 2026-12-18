const fs = require("fs");
const { C, W, t, p, cell, table, save, NB } = require("./lib.js");
const { ImageRun } = require("docx");
const G = "B7791F", GL = "FCF3E0";
const ico = () => new ImageRun({ type: "png", data: fs.readFileSync("../material/icon_kette.png"), transformation: { width: 46, height: 46 } });
const h = (x) => p(t(x, { font: "Cambria", bold: true, size: 26, color: C.NAVY }), { before: 120, after: 40 });
const d = [
  table([W], [[cell(p(t("", { size: 2 })), W, { fill: G, b: NB })]]),
  table([900, W - 900], [[cell(p(ico()), 900, { b: NB }), cell([p(t("Deine Präsentation (PowerPoint)", { font: "Cambria", size: 34, bold: true, color: G }), { after: 10 }), p(t("Handreichung: Umfang und Kriterien · Geschichte 8C", { size: 19, color: C.MUTED }), { after: 0 })], W - 900, { b: NB, va: "center" })]]),
  p(t("Name(n): ______________________________   Thema: ______________________   Abgabe bis: ______________", { size: 19, color: C.MUTED }), { before: 40, after: 60 }),
  h("Umfang: 6 bis 7 Folien (für einen Vortrag von 6 bis 8 Minuten)"),
];
[["1", "Titel", "Thema, Namen, Leitfrage als Frage."], ["2–5", "Inhalt", "Je Teilfrage eine Folie (zwei bis vier Folien). Wenig Text, ein Bild, eine Karte, ein Zeitstrahl oder eine Quelle."], ["6", "Antwort", "Antwort auf die Leitfrage in ein bis zwei Sätzen. Dazu: Was änderte sich dadurch? (Bedeutung)"], ["7", "Quellen", "Woher stammen Texte und Bilder? Buchseite oder Internetseite mit Namen."]].forEach(([n, a, b], i) => d.push(table([900, 1800, W - 2700], [[cell(p(t(n, { font: "Cambria", bold: true, size: 24, color: "FFFFFF" }), { align: "center", after: 0 }), 900, { fill: G, va: "center", b: NB }), cell(p(t(a, { bold: true, size: 21 }), { after: 0 }), 1800, { fill: i % 2 ? "FFFFFF" : GL, va: "center", b: NB }), cell(p(t(b, { size: 19 }), { after: 0 }), W - 2700, { fill: i % 2 ? "FFFFFF" : GL, va: "center", b: NB })]])));
d.push(h("Regeln für lesbare Folien"));
["Pro Folie höchstens etwa 30 Wörter, Stichwörter statt ganzer Sätze (du sprichst, die Folie unterstützt).", "Schrift mindestens 28 Punkt, damit man sie in der letzten Reihe liest. Dunkle Schrift auf hellem Grund.", "Mindestens zwei Bilder, Karten oder Quellen insgesamt, mit Angabe, woher sie stammen.", "Daten und Namen nur, wenn sie wichtig sind. Zahlen prüfst du an zwei Stellen.", "Für Stufe 2: mindestens eine Folie zeigt einen Zusammenhang als Kette oder Zeitstrahl: Grund → Auslöser → Handlung → Folge."].forEach((x) => d.push(p(t("• " + x, { size: 20 }), { after: 25, indent: { left: 200 } })));
d.push(h("Daran messen wir deine Folien (3 Stufen)"));
[["Stufe 1", C.PET, "Ich kann Folien übersichtlich und lesbar gestalten: wenig Text, große Schrift, passende Bilder, richtige Fakten."], ["Stufe 2", C.NAVY, "Ich kann zusätzlich einen Zusammenhang sichtbar machen (Kette, Pfeile, Zeitstrahl) und alle Quellen angeben."], ["Stufe 3", C.RED, "Ich kann zusätzlich die Leitfrage auf einer eigenen Folie beantworten und die Bedeutung des Themas begründen."]].forEach(([a, col, b]) => d.push(table([1300, W - 1300], [[cell(p(t(a, { bold: true, size: 21, color: "FFFFFF" }), { after: 0 }), 1300, { fill: col, va: "center", b: NB }), cell(p(t(b, { size: 20 }), { after: 0 }), W - 1300, { fill: C.L1, b: NB })]])));
d.push(p(t("Die Rückmeldung gibt die Lehrkraft, eine Selbsteinschätzung gibt es nicht. Der Vortrag selbst wird nach dem Raster der anderen Handreichung bewertet; dort zählt auch ein ausgeglichener Redeanteil.", { size: 19, italics: true, color: C.MUTED }), { before: 60, after: 40 }));
d.push(h("Checkliste vor der Abgabe"));
["Titelfolie mit Leitfrage und Namen", "Jede Folie höchstens etwa 30 Wörter, Schrift mindestens 28 Punkt", "Mindestens zwei Bilder, Karten oder Quellen mit Angabe", "Eine Folie mit Kette oder Zeitstrahl", "Ergebnisfolie mit Antwort auf die Leitfrage", "Quellenfolie am Ende", "Probe gesprochen: Die Zeit stimmt, der Redeanteil ist ausgeglichen (jede Person etwa gleich lang)"].forEach((x) => d.push(p(t("☐ " + x, { size: 20 }), { after: 25, indent: { left: 200 } })));
d.push(p(t("Umfang, Abgabetermin und Dateiformat sind ein Vorschlag der Planung; die Lehrkraft legt sie fest (Felder oben).", { italics: true, size: 17, color: C.MUTED }), { before: 70, after: 0 }));
(async () => save("Handreichung_Praesentation_Umfang_Kriterien_8C.docx", d, "Handreichung Präsentation"))();
