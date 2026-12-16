const d=require("docx");const fs=require("fs");
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle}=d;
const NAVY="1E2761",MUTED="5B6B8C";
const b={style:BorderStyle.SINGLE,size:4,color:"8A94AD"};const bd={top:b,bottom:b,left:b,right:b};
const run=(t,o={})=>new TextRun({text:t,size:o.size||19,font:"Calibri",bold:o.bold,color:o.color});
const cell=(t,w,o={})=>new TableCell({width:{size:w,type:WidthType.DXA},borders:bd,margins:{top:50,bottom:50,left:80,right:80},children:String(t).split("\n").map(l=>new Paragraph({spacing:{after:20},children:[run(l,o)]}))});
const W=[1750,2650,3300,1500];
const hd=(t)=>new TableRow({children:t.map((x,i)=>cell(x,W[i],{bold:true,color:NAVY}))});
const rows=[
["(A) Themenfrage\n2 P","Themenfrage steht in der Einleitung und wird im Urteil aufgegriffen","1 P Einleitung, 1 P Bezug im Urteil. Steht sie nur im Urteil: 1 P.","Beide Stellen zählen getrennt."],
["(B) TATTEA\n6 × 1 P","Merkmal genannt, aber unvollständig","Voll = 1. Teilweise, falsch oder fehlt = 0.","Titel „Fragment 36“ = 1, nur Quellenname = 0."],
["","Textsorte","„Politisches Gedicht / Elegie“ oder „subjektive Quelle“ = 1. „Gedicht“ allein, „Erzählung“, „informierender Text“ = 0.","Falsche Textsorte gibt keinen Punkt."],
["","Adressat","Nachwelt / spätere Leser = 1. „Gebildete / adlige Leser“ = 0.","Zeitgenossen zählen nicht."],
["(C) Inhalt\n5 × 2 P","Aspekt mit Beleg und Erklärung","1 P Beleg (Zeile oder Zitat) + 1 P Erklärung in eigenen Worten (Bedeutung, Grund oder Folge). Aspekt fehlt = 0.","Was sich selbst erklärt, zählt."],
["","Nur Zitat oder Umschreibung","Zitat ohne Erklärung = 1. Umschreibung nah am Wortlaut ohne Erklärung = Beleg 1 + 0,5.","Abschreiben gibt keinen Erklärungspunkt."],
["","Zeilenangabe ungenau","Bis ± 2 Zeilen gilt der Beleg als erbracht.","Handschrift, Zählweise."],
["(D) Absichten\n4 P","Absicht des Textes","Je ausdrücklich erklärte Absicht 1 P: sich rechtfertigen, den Leser überzeugen, sich der Taten rühmen, Kritik ausblenden. Nur angedeutet = 0,5.","Absicht des Verfassers, nicht der Reformen."],
["","Haltung statt Absicht","„Solon ist überzeugt“, „arrogant“, „Absicht der Reformen (Volk zufrieden stellen)“ = 0.","Beschreiben ist keine Absichtsanalyse."],
["Kontext\n6 P","Timokratie als System","Nur gewertet, wenn erklärt wird, wie Vermögen die Rechte bestimmt: Timokratie 2, Vermögensklassen 1,5 (alle vier benannt; Teile 0,5), Ämter und Rechte je Klasse 1,5, zeitliche Einordnung / Krise 1.","Einzelfakten ohne System = 0."],
["","Nicht gewertet","Schuldenerlass und Rückkauf von Sklaven (kursiv im EWH) zählen im Kontext nicht.","Wurde nicht unterrichtet."],
["","Fachbegriff falsch, Inhalt richtig","Inhalt zählt. Fehler wird als Fs markiert, kein Inhaltsabzug.","Z. B. „Steuerklassen“, „Hopliten“."],
["Urteil\n2 + 2 P","Quelle + Kontext","Beide im Urteil erklärt genutzt = 2. Nur eines = 1.","Quelle allein reicht nicht."],
["","Begründetes Urteil","Eindeutig, begründet, auf die Themenfrage bezogen = 2. Teilurteil („teilweise“) gleichwertig, wenn begründet. Kein Bezug zur Themenfrage oder Widerspruch = 1.","Kein Pluspunkt für eine Seite."],
["Argumente\n3 × 2 P","Ausgeführtes Argument","2 P: Behauptung + Begründung + Bezug zur Gleichberechtigung (mit Beleg). Nur genannt = 1. Ohne Bezug zur Gleichberechtigung (z. B. „Solon ist arrogant“) = 0.","Genannt heißt nicht ausgeführt."],
["","Pro / Contra, Wiederholung","Für 6 P mindestens ein Pro und ein Contra. Ohne beide Seiten höchstens 4 P. Wiederholte Argumente zählen einmal. Vergleich mit heute zählt, wenn er Gleichberechtigung betrifft.","Bezug zur Themenfrage nötig."],
];
const tbl=new Table({width:{size:9200,type:WidthType.DXA},columnWidths:W,rows:[hd(["Kriterium","Fall","Entscheidung (Vorschlag)","Hinweis"]),...rows.map(r=>new TableRow({children:r.map((x,i)=>cell(x,W[i],{bold:i==0}))}))]});
const H=(t,s)=>new Paragraph({spacing:{before:s||160,after:70},children:[run(t,{bold:true,size:24,color:NAVY})]});
const doc=new Document({sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:700,bottom:650,left:1100,right:1100}}},children:[
 new Paragraph({children:[run("Geschichte · Klausur Solon, Fragment 36",{size:17,color:MUTED})]}),
 new Paragraph({spacing:{after:60},children:[new TextRun({text:"Auslegung des EWH: Entscheidungen für alle Arbeiten",bold:true,size:34,font:"Cambria",color:NAVY})]}),
 new Paragraph({spacing:{after:80},children:[run("Vorschläge, die du vorab festlegst und dann bei jeder Arbeit gleich anwendest. Punkte: AFB I 18, AFB II 10, AFB III 10, zusammen 38. Grundsatz (Regel der Parallelklasse): Punkte gibt es nur für das, was sich ohne Nachfrage selbst erklärt. Genannte Begriffe, Zitate und Behauptungen ohne Erklärung zählen 0.",{size:19})]}),
 tbl,
 H("Allgemeine Entscheidungen"),
 ...["Teilpunkte: Halbpunkte je Kriterium erlaubt, die Summe je AFB wird abgerundet.","Sprache: im EWH gibt es keinen Sprachabzug. Entscheide, ob die Sprache getrennt (Teilnote oder Abzug nach Fachvorgabe) einfließt, und wende das bei allen an.","Doppelungen: Was zweimal geschrieben steht, zählt nur einmal.","Unleserliche Stellen: im Zweifel zugunsten der Schülerin oder des Schülers, aber nicht als Fehler zählen.","Dokumentation: Jede Abweichung von dieser Liste kurz am Rand vermerken, damit die Note erklärbar bleibt."].map(t=>new Paragraph({spacing:{after:40},indent:{left:280,hanging:200},children:[run("•  "+t)]}))
]}]});
Packer.toBuffer(doc).then(x=>{fs.writeFileSync("Auslegung_EWH.docx",x);console.log("ok")});
