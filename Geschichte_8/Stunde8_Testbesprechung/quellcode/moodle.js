const { chromium } = require("playwright");
const V = require("./themen.js");
const COL = ["#0F6E6E", "#1E2761", "#B7791F", "#8C1D18", "#2E7D5B", "#5B3F8C", "#0F6E6E", "#8C1D18", "#1E2761"];
const frueh = ["Stunde 7", "Stunde 7", "Stunde 7", "Stunde 7", "Stunde 7", "nach Stunde 8", "nach Stunde 8", "nach Stunde 8", "nach Stunde 9"];
const st = (n, c, x) => `<div class="st"><div class="sb" style="background:${c}">Stufe ${n}</div><div class="sx">${x}</div></div>`;
const css = `@page{size:A4;margin:0}*{box-sizing:border-box;margin:0;padding:0}body{font-family:Carlito,Calibri,sans-serif;color:#1E2761;font-size:10.5pt}
.pg{width:210mm;height:297mm;padding:12mm 14mm;position:relative;page-break-after:always;overflow:hidden}
.band{background:#B7791F;color:#fff;border-radius:2mm;padding:4mm 5mm;display:flex;align-items:center;gap:4mm;margin-bottom:5mm}
.h1{font-family:Caladea,Cambria,serif;font-weight:bold;font-size:20pt}.sub{font-size:10pt;opacity:.95}
.h2{font-family:Caladea,Cambria,serif;font-weight:bold;font-size:14pt;margin:4mm 0 2.5mm;color:#1E2761}
.term{display:flex;gap:3mm}.tc{flex:1;border:0.4mm solid #B7791F;border-radius:2mm;padding:3mm;background:#FCF9F2}.tc b{font-size:15pt;color:#B7791F;font-family:Caladea,serif}
.tm{display:flex;gap:3mm;align-items:flex-start;margin-bottom:3.6mm;padding-bottom:3.6mm;font-size:11.5pt;border-bottom:0.2mm solid #D5DCEC}.n{flex:none;width:7.5mm;height:7.5mm;border-radius:50%;color:#fff;font-weight:bold;text-align:center;line-height:7.5mm;font-size:11pt}
.st{display:flex;gap:2mm;margin-bottom:1.8mm}.sb{flex:none;width:16mm;color:#fff;font-weight:bold;border-radius:1mm;display:flex;align-items:center;justify-content:center;font-size:10pt}.sx{flex:1;background:#F4F7FD;border-radius:1mm;padding:1.6mm 2.4mm;line-height:1.2}
.box{border:0.4mm solid #8C1D18;background:#F7ECF0;border-radius:2mm;padding:2.5mm 3mm;color:#8C1D18;font-weight:bold;margin:2mm 0}
ul{padding-left:5mm}li{margin-bottom:1.2mm;line-height:1.2}.small{font-size:9pt;color:#5B6B8C}`;
const band = (t, s) => `<div class="band"><svg viewBox="0 0 48 48" width="12mm" height="12mm" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round"><rect x="3" y="14" width="24" height="20" rx="10"/><rect x="21" y="14" width="24" height="20" rx="10"/></svg><div><div class="h1">${t}</div><div class="sub">${s}</div></div></div>`;
const p1 = `<div class="pg">${band("Vorträge zur Französischen Revolution", "Geschichte 8C · Themen und Termine")}
<div class="h2" style="margin-top:0">Termine</div>
<div class="term"><div class="tc"><b>08.01.</b><br>Platz 1 und 2<br><span class="small">nur Themen 1 bis 5, am Stundenanfang</span></div><div class="tc"><b>15.01.</b><br>Platz 3 und 4<br><span class="small">Themen 1 bis 8</span></div><div class="tc"><b>22.01.</b><br>Platz 5 und 6<br><span class="small">alle Themen</span></div></div>
<div class="small" style="margin-top:2mm">Die Vorträge folgen der Reihenfolge der Themennummern. Pro Termin halten zwei Gruppen ihren Vortrag. Themenwahl: Tragt euch bis zur nächsten Stunde mit Thema und Namen ein.</div>
<div class="h2">Themen (2 bis 3 Personen pro Gruppe)</div>
${V.map((v, i) => `<div class="tm"><div class="n" style="background:${COL[i]}">${i + 1}</div><div><b>${v[0]}</b> ${i>4?`<span class="small">· frühestens ${frueh[i]}</span>`:""}<br><i>${v[1]}</i></div></div>`).join("")}</div>`;
const p2 = `<div class="pg">${band("Kriterien", "Vortrag und Präsentation · Geschichte 8C")}
<div class="h2" style="margin-top:0">So läuft dein Vortrag</div>
<ul><li>Wählt ein Thema und beantwortet die <b>Leitfrage</b>. Dauer: etwa 6 bis 8 Minuten.</li><li>Material: Lehrbuch S. 110 bis 129 und die Unterrichtsblätter. Schreibt auf, woher jede Information stammt.</li><li>Teilt die Teilfragen unter euch auf.</li></ul>
<div class="box">Der Redeanteil ist ausgeglichen: Jede Person spricht etwa gleich lang.</div>
<div class="h2">Daran messen wir den Vortrag</div>
${st(1, "#0F6E6E", "Ich kann die wichtigsten Fakten richtig und in sinnvoller Reihenfolge vortragen.")}${st(2, "#1E2761", "Zusätzlich: Ich kann Zusammenhänge darstellen (Grund und Folge, verbunden mit weil, deshalb, dadurch).")}${st(3, "#8C1D18", "Zusätzlich: Ich kann erklären, welche Bedeutung das Thema für die Revolution hat (Was änderte sich dadurch?).")}
<div class="small" style="margin-top:1.5mm"><b>Vortragsweise:</b> frei sprechen (nicht ablesen), laut und deutlich, Blickkontakt, ausgeglichener Redeanteil, Quellen genannt.</div>
<div class="h2">Präsentation: 6 bis 7 Folien</div>
<ul><li><b>Folie 1</b> Titel mit Leitfrage und Namen · <b>Folien 2 bis 5</b> je Teilfrage eine Folie · <b>Folie 6</b> Antwort auf die Leitfrage und Bedeutung · <b>Folie 7</b> Quellen</li><li>Höchstens etwa 30 Wörter pro Folie, Stichwörter statt ganzer Sätze, Schrift mindestens 28 Punkt.</li><li>Mindestens zwei Bilder, Karten oder Quellen, mit Angabe, woher sie stammen.</li><li><b>Bilder nicht nur zeigen:</b> auf Details zeigen, sagen, was zu sehen ist, den Bezug zur Leitfrage herstellen und der Klasse eine Frage zum Bild stellen.</li><li>Eine Folie zeigt einen Zusammenhang als Kette: Grund → Auslöser → Handlung → Folge.</li></ul>
<div class="h2" style="margin-top:3mm">Daran messen wir die Folien</div>
${st(1, "#0F6E6E", "Ich kann Folien übersichtlich und lesbar gestalten, mit richtigen Fakten.")}${st(2, "#1E2761", "Zusätzlich: Ich kann einen Zusammenhang sichtbar machen, Quellen angeben und Bilder erklären.")}${st(3, "#8C1D18", "Zusätzlich: Ich kann die Leitfrage auf einer eigenen Folie beantworten und die Bedeutung begründen.")}
<div class="h2">Satzanfänge als Hilfe</div><div class="sx" style="background:#F4F7FD;border-radius:1mm;padding:2mm 3mm">… , weil … · Deshalb … · Dadurch … · Der Grund war, dass … · Dadurch änderte sich, dass … · Das war wichtig, weil …</div></div>`;
(async () => { const b = await chromium.launch(); const pg = await b.newPage(); await pg.setContent(`<html lang="de"><head><meta charset="utf-8"><style>${css}</style></head><body>${p1}${p2}</body></html>`); await pg.pdf({ path: "../Moodle_Vortraege_Themen_Kriterien_Termine_8C.pdf", format: "A4", printBackground: true, margin: { top: 0, bottom: 0, left: 0, right: 0 } }); await b.close(); console.log("ok"); })();
