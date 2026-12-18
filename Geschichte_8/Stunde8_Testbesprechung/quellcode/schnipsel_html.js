const fs = require("fs");
const { chromium } = require("playwright");
const V = require("./themen.js");
const COL = ["#0F6E6E", "#1E2761", "#B7791F", "#8C1D18", "#2E7D5B", "#5B3F8C", "#0F6E6E", "#8C1D18", "#1E2761"];
const IC = [
  '<path d="M8 10h32v20H24l-8 8v-8H8z" fill="none"/><path d="M15 17h18M15 23h12"/>',
  '<rect x="4" y="16" width="20" height="14" rx="7" fill="none" transform="rotate(-20 14 23)"/><rect x="24" y="22" width="20" height="14" rx="7" fill="none" transform="rotate(-20 34 29)"/><path d="M22 14l-2-6M28 12l4-5M17 20l-7-1"/>',
  '<circle cx="15" cy="36" r="5" fill="#fff"/><path d="M20 36V10l16 6"/><circle cx="33" cy="32" r="5" fill="#fff"/><path d="M38 32V16"/>',
  '<path d="M8 38c0-22 12-28 24-26 6 1 8 6 8 10-5-3-9-1-9 5l9 11z" fill="none"/>',
  '<path d="M6 36L10 14l10 12 4-16 4 16 10-12 4 22z" fill="none"/><path d="M6 40h36"/>',
  '<path d="M24 6L44 40H4z" fill="none"/><path d="M24 18v12"/><circle cx="24" cy="35" r="1.5" fill="#fff"/>',
  '<path d="M10 42V8h28v34M10 8h28M10 42h28" fill="none"/><path d="M16 14l16 8-16 2z" fill="#fff"/>',
  '<circle cx="14" cy="16" r="6" fill="none"/><circle cx="34" cy="16" r="6" fill="none"/><path d="M6 34c2-8 14-8 16 0M26 34c2-8 14-8 16 0"/><path d="M20 40l4-6 4 6" />',
  '<path d="M4 30C14 6 34 6 44 30c-10-6-30-6-40 0z" fill="none"/><path d="M12 30l-3 8M36 30l3 8"/>',
];
const svg = (i) => `<svg viewBox="0 0 48 48" width="100%" height="100%" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round" stroke-linejoin="round">${IC[i]}</svg>`;
const css = `@page{size:A4;margin:0}*{box-sizing:border-box;margin:0;padding:0}body{font-family:Carlito,Calibri,sans-serif;color:#1E2761;width:210mm;height:297mm;position:relative}
.sheet{position:absolute;left:9mm;top:9mm;display:grid}.card{border:0.4mm dashed #888;position:relative;overflow:hidden}
.band{display:flex;align-items:center;color:#fff}.ic{flex:none}.num{font-family:Caladea,Cambria,serif;font-weight:bold;color:#fff}
.t{font-family:Caladea,Cambria,serif;font-weight:bold;line-height:1.12}
.cut{position:absolute;font-size:7pt;color:#888;left:9mm;top:3mm}`;
const themen = V.map((v, i) => `<div class="card" style="background:${i % 2 ? "#fff" : "#FCF9F2"}">
<div class="band" style="background:${COL[i]};height:25mm;padding:0 3.5mm;gap:3mm"><div class="ic" style="width:14mm;height:14mm">${svg(i)}</div><div class="t" style="font-size:13pt;flex:1">${v[0].split(":")[0].replace("Schreckensherrschaft","Schreckens&shy;herrschaft")}</div><div class="num" style="font-size:30pt">${i + 1}</div></div>
<div style="padding:3.2mm 3.5mm"><div style="font-size:10.5pt;font-weight:bold;margin-bottom:1.5mm;color:${COL[i]}">${v[0].includes(":") ? v[0].split(":").slice(1).join(":").trim() : ""}</div><div style="font-size:10pt;font-style:italic;line-height:1.2;border-left:1.2mm solid ${COL[i]};padding-left:2.2mm;margin-bottom:3mm">${v[1]}</div>
${v[2].map((q, k) => `<div style="display:flex;gap:2mm;margin-bottom:1.6mm;font-size:9.5pt;line-height:1.18"><div style="flex:none;width:4.6mm;height:4.6mm;border-radius:50%;background:${COL[i]};color:#fff;font-size:8pt;font-weight:bold;text-align:center;line-height:4.6mm">${k + 1}</div><div>${q}</div></div>`).join("")}</div>
<div style="position:absolute;left:3.5mm;right:3.5mm;bottom:3mm;font-size:9pt;color:#5B6B8C"><div style="display:flex;gap:2mm;align-items:flex-end">Namen:<div style="flex:1;border-bottom:0.3mm solid #9AA5C0;height:5mm"></div></div><div style="border-bottom:0.3mm solid #9AA5C0;height:5mm"></div></div></div>`).join("");
const html1 = `<html lang="de"><head><meta charset="utf-8"><style>${css}</style></head><body><div class="sheet" style="grid-template-columns:repeat(3,64mm);grid-auto-rows:93mm">${themen}</div></body></html>`;
// Präsentation
const mini = (n, hatch) => `<div style="width:9.2mm;height:6.4mm;border:0.5mm solid #1E2761;border-radius:0.8mm;background:${hatch ? "#EAF0FA" : "#fff"};font-size:8pt;font-weight:bold;text-align:center;line-height:5.4mm">${n}</div>`;
const step = (n, c, tx) => `<div style="display:flex;gap:2mm;align-items:stretch;margin-bottom:1.6mm"><div style="flex:none;width:17mm;background:${c};color:#fff;font-weight:bold;font-size:10pt;display:flex;align-items:center;justify-content:center;border-radius:1mm">Stufe ${n}</div><div style="font-size:10.5pt;line-height:1.2;background:#F4F7FD;padding:1.4mm 2mm;border-radius:1mm;flex:1">${tx}</div></div>`;
const head = (c, ic, txt) => `<div class="band" style="background:${c};height:17mm;padding:0 4mm;gap:3mm"><div style="width:10mm;height:10mm">${ic}</div><div class="t" style="font-size:15pt">${txt}</div></div>`;
const P1 = `<div class="card" style="background:#FCF9F2">${head("#B7791F", '<svg viewBox="0 0 48 48" fill="none" stroke="#fff" stroke-width="3"><rect x="6" y="10" width="36" height="24" rx="2"/><path d="M18 42h12M24 34v8"/></svg>', "1  Umfang: 6 bis 7 Folien")}
<div style="padding:4mm;zoom:1.3"><div style="display:flex;gap:1.6mm;margin-bottom:1.5mm">${[1, 2, 3, 4, 5, 6, 7].map((n) => mini(n, n >= 2 && n <= 5)).join("")}</div>
<div style="font-size:9pt;color:#5B6B8C;margin-bottom:3mm">Eine Folie pro Aufgabe</div>
${[["1", "Titel mit Leitfrage und Namen"], ["2–5", "je Teilfrage eine Folie"], ["6", "Antwort auf die Leitfrage und Bedeutung: Was änderte sich dadurch?"], ["7", "Quellen (Buchseite, Internetseite)"]].map(([a, b]) => `<div style="display:flex;gap:2mm;margin-bottom:2mm;font-size:10.5pt;line-height:1.2"><b style="flex:none;width:9mm;color:#B7791F">${a}</b><div>${b}</div></div>`).join("")}
<div style="margin-top:4mm;background:#F7ECF0;border:0.5mm solid #8C1D18;border-radius:1.5mm;padding:2.5mm;font-size:11pt;font-weight:bold;color:#8C1D18">Redeanteil ausgeglichen: Jede Person spricht etwa gleich lang. Verteilt die Folien so, dass es klappt.</div></div></div>`;
const P2 = `<div class="card">${head("#0F6E6E", '<svg viewBox="0 0 48 48" fill="none" stroke="#fff" stroke-width="3" stroke-linecap="round"><circle cx="20" cy="20" r="12"/><path d="M29 29l12 12"/></svg>', "2  So werden Folien lesbar")}
<div style="padding:4mm;zoom:1.22;font-size:10.5pt;line-height:1.2">
<div style="display:flex;gap:3mm;margin-bottom:3mm"><div style="flex:1;border:0.5mm solid #0F6E6E;border-radius:1.5mm;padding:2mm;text-align:center"><div style="font-size:20pt;font-weight:bold">≈ 30</div>Wörter pro Folie, Stichwörter</div><div style="flex:1;border:0.5mm solid #0F6E6E;border-radius:1.5mm;padding:2mm;text-align:center"><div style="font-size:20pt;font-weight:bold">28 pt</div>Schrift mindestens, dunkel auf hell</div></div>
<div style="margin-bottom:3mm">Mindestens <b>zwei Bilder, Karten oder Quellen</b> mit Angabe, woher sie stammen.</div>
<div style="background:#E6F2F2;border-radius:1.5mm;padding:2.5mm;margin-bottom:3mm"><b>Jedes Bild erklären:</b><div style="display:flex;gap:1.5mm;margin-top:1.5mm;align-items:center"><span style="background:#0F6E6E;color:#fff;border-radius:1mm;padding:1mm 2mm;font-weight:bold">Zeigen</span>auf Details<span>→</span><span style="background:#0F6E6E;color:#fff;border-radius:1mm;padding:1mm 2mm;font-weight:bold">Sagen</span>was zu sehen ist</div><div style="display:flex;gap:1.5mm;margin-top:1.5mm;align-items:center"><span>→</span><span style="background:#0F6E6E;color:#fff;border-radius:1mm;padding:1mm 2mm;font-weight:bold">Bezug</span>zur Leitfrage<span>→</span><span style="background:#0F6E6E;color:#fff;border-radius:1mm;padding:1mm 2mm;font-weight:bold">Fragen</span>an die Klasse</div></div>
<div>Eine Folie zeigt einen Zusammenhang:<div style="display:flex;gap:1.2mm;margin-top:1.5mm;font-size:9.5pt;font-weight:bold">${["Grund", "Auslöser", "Handlung", "Folge"].map((x, k) => `<div style="flex:1;text-align:center;border-radius:1mm;padding:1.5mm 0;background:${["#D6E4F5", "#FCEBC9", "#F7DCDC", "#DDF0E4"][k]}">${x}</div>`).join('<span style="align-self:center">→</span>')}</div></div></div></div>`;
const P3 = `<div class="card" style="background:#F9FAFD">${head("#1E2761", '<svg viewBox="0 0 48 48" fill="none" stroke="#fff" stroke-width="3" stroke-linejoin="round"><path d="M6 40h12V28h12V16h12v24"/></svg>', "3  Daran messen wir die Folien")}
<div style="padding:4mm;zoom:1.2">${step(1, "#0F6E6E", "Ich kann Folien übersichtlich und lesbar gestalten, mit richtigen Fakten.")}${step(2, "#1E2761", "Zusätzlich: Ich kann einen Zusammenhang sichtbar machen, Quellen angeben und Bilder erklären (Details zeigen, Bezug herstellen).")}${step(3, "#8C1D18", "Zusätzlich: Ich kann die Leitfrage auf einer eigenen Folie beantworten und die Bedeutung begründen.")}</div></div>`;
const P4 = `<div class="card" style="background:#FCF9F2">${head("#8C1D18", '<svg viewBox="0 0 48 48" fill="none" stroke="#fff" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"><path d="M8 26l10 10L40 12"/></svg>', "4  Checkliste vor der Präsentation")}
<div style="padding:4mm;zoom:1.35;font-size:10.5pt;line-height:1.2">${["Titelfolie mit Leitfrage und Namen", "Höchstens etwa 30 Wörter, mindestens 28 Punkt", "Mindestens zwei Bilder oder Quellen mit Angabe", "Zu jedem Bild: gezeigt, erklärt, Frage gestellt", "Eine Folie mit Kette oder Zeitstrahl", "Ergebnisfolie mit Antwort", "Quellenfolie am Ende", "Probe gesprochen: Zeit stimmt, Redeanteil ausgeglichen"].map((x) => `<div style="display:flex;gap:2.5mm;margin-bottom:2.3mm;align-items:center"><div style="flex:none;width:4.6mm;height:4.6mm;border:0.5mm solid #8C1D18;border-radius:0.8mm"></div>${x}</div>`).join("")}</div></div>`;
const html2 = `<html lang="de"><head><meta charset="utf-8"><style>${css}</style></head><body><div class="sheet" style="grid-template-columns:repeat(2,96mm);grid-auto-rows:139.5mm">${P1}${P2}${P3}${P4}</div></body></html>`;
(async () => {
  const b = await chromium.launch(); const pg = await b.newPage();
  for (const [h, f] of [[html1, "Schnipsel_Vortragsthemen_8C"], [html2, "Schnipsel_Praesentation_8C"]]) {
    await pg.setContent(h); await pg.pdf({ path: "../" + f + ".pdf", format: "A4", printBackground: true, margin: { top: 0, bottom: 0, left: 0, right: 0 } }); console.log(f);
  }
  await b.close();
})();
