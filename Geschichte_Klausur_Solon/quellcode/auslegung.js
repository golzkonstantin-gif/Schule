const d=require("docx");const fs=require("fs");
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle}=d;
const NAVY="1E2761",MUTED="5B6B8C";
const b={style:BorderStyle.SINGLE,size:4,color:"8A94AD"};const bd={top:b,bottom:b,left:b,right:b};
const run=(t,o={})=>new TextRun({text:t,size:o.size||19,font:"Calibri",bold:o.bold,color:o.color});
const cell=(t,w,o={})=>new TableCell({width:{size:w,type:WidthType.DXA},borders:bd,margins:{top:50,bottom:50,left:80,right:80},children:String(t).split("\n").map(l=>new Paragraph({spacing:{after:20},children:[run(l,o)]}))});
const W=[1750,2650,3300,1500];
const hd=(t)=>new TableRow({children:t.map((x,i)=>cell(x,W[i],{bold:true,color:NAVY}))});
const rows=[
["(A) Themenfrage\n2 P","Themenfrage steht in Einleitung und wird im Urteil aufgegriffen","1 P Einleitung, 1 P Bezug im Urteil. Steht sie nur im Urteil: 1 P.","Beide Stellen zählen getrennt."],
["(B) TATTEA\n6 × 1 P","Merkmal genannt, aber unvollständig","Voll = 1, teilweise = 0,5, falsch oder fehlt = 0. Summe aufrunden.","Titel: „Fragment 36“ = voll, nur Quellenname = halb."],
["","Textsorte","„Gedicht“ oder „Elegie“ ohne „politisch / subjektiv“ = 0,5. „Erzählung“, „informierender Text“ = 0.","Falsche Textsorte gibt keinen Punkt."],
["","Adressat","Nachwelt / heutige Leser = 1. „Gebildete / adlige Leser“ = 0,5.","Zeitgenossen nur teilweise."],
["(C) Inhalt\n5 × 2 P","Aspekt genannt","Mit Zeilenangabe oder Zitat = 2. Ohne Beleg = 1. Fehlt = 0.","Paraphrase mit richtiger Zeile = Zitat."],
["","Zeilenangabe ungenau","Bis ± 2 Zeilen gilt der Beleg als erbracht.","Handschrift, Zählweise."],
["","Frieden / Schlichter (Z.10ff.)","Inhalt richtig, Zeile abweichend = 2. Fehlt der Aspekt = 0.","Bild „Grenzstein“ ist kein Muss."],
["(D) Verfasser\n4 × 2 P","Absicht","Absicht des Verfassers = 2. Nur Absicht der Reformen („Volk zufrieden stellen“) = 1.","Verfasser ≠ Reformen."],
["","Selbstdarstellung / Hervorhebung (Z.10)","Je Aspekt 2, wenn mit Textstelle belegt, sonst 1.","Hervorhebung ist ein eigener Aspekt."],
["","Kritische Betrachtung","Richtigkeit oder Subjektivität der Quelle geprüft = 2. Nur Behauptung („arrogant“) = 1.","Beleg nötig."],
["Kontext\n6 × 2 P","Timokratie","Benannt und erklärt = 2. Nur benannt = 1. Erklärt ohne Begriff = 1.","„Timokratie“ ist Fachbegriff."],
["","Vermögensklassen","Alle vier benannt = 2. Genannt („vier Klassen“) = 1. Nur Teile (z. B. nur Fünfhundertscheffler) = 1.","Namen: Pentakosiomedimnoi, Hippeis, Zeugiten, Theten."],
["","Fachbegriff falsch, Inhalt richtig","Inhalt zählt voll. Fehler wird als Fs markiert, kein Inhaltsabzug.","Z. B. „Steuerklassen“, „Hopliten“, „herrschte“."],
["","Ämter, Ernte, Land, Schuldenerlass","Je Aspekt 2 (genannt und erklärt) oder 1 (genannt).","Ernte-Staffel, Land und Schuldenerlass einzeln."],
["Urteil\n4 + 4 P","Quelle + Kontext","Beide genutzt = 4. Nur eines = 2.","Quelle allein reicht nicht."],
["","Begründetes Urteil","Eindeutig und begründet = 4. Teilurteil („teilweise“) ist gleichwertig, wenn begründet. Widerspruch im Fazit = höchstens 2.","Kein Pluspunkt für eine Seite."],
["Argumente\n3 × 4 P","Ausgeführtes Argument","Behauptung + Begründung + Beleg/Beispiel = 4. Ohne Beleg = 3. Nur Behauptung = 1 bis 2.","Beleg: Quelle oder Kontext."],
["","Persönliche Eigenschaften","„Solon ist arrogant“ zählt höchstens 1, wenn kein Bezug zur Gleichberechtigung hergestellt wird.","Themenbezug nötig."],
["","Pro / Contra, Wiederholung","Für 12 P mindestens ein Pro und ein Contra. Wiederholte Argumente zählen einmal. Vergleich mit heute zählt, wenn er Gleichberechtigung betrifft.","Ohne beide Seiten höchstens 8 P."],
];
const tbl=new Table({width:{size:9200,type:WidthType.DXA},columnWidths:W,rows:[hd(["Kriterium","Fall","Entscheidung (Vorschlag)","Hinweis"]),...rows.map(r=>new TableRow({children:r.map((x,i)=>cell(x,W[i],{bold:i==0}))}))]});
const H=(t,s)=>new Paragraph({spacing:{before:s||160,after:70},children:[run(t,{bold:true,size:24,color:NAVY})]});
const doc=new Document({sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:700,bottom:650,left:1100,right:1100}}},children:[
 new Paragraph({children:[run("Geschichte · Klausur Solon, Fragment 36",{size:17,color:MUTED})]}),
 new Paragraph({spacing:{after:60},children:[new TextRun({text:"Auslegung des EWH: Entscheidungen für alle Arbeiten",bold:true,size:34,font:"Cambria",color:NAVY})]}),
 new Paragraph({spacing:{after:80},children:[run("Vorschläge, die du vorab festlegst und dann bei jeder Arbeit gleich anwendest. Punkte: AFB I 18, AFB II 20, AFB III 20, zusammen 58.",{size:19})]}),
 tbl,
 H("Allgemeine Entscheidungen"),
 ...["Teilpunkte: nur ganze oder halbe Punkte. Gesamt je Kriterium aufrunden.","Sprache: im EWH gibt es keinen Sprachabzug. Entscheide, ob die Sprache getrennt (Teilnote oder Abzug nach Fachvorgabe) einfließt, und wende das bei allen an.","Doppelungen: Was zweimal geschrieben steht, zählt nur einmal.","Unleserliche Stellen: im Zweifel zugunsten der Schülerin oder des Schülers, aber nicht als Fehler zählen.","Dokumentation: Jede Abweichung von dieser Liste kurz am Rand vermerken, damit die Note erklärbar bleibt."].map(t=>new Paragraph({spacing:{after:40},indent:{left:280,hanging:200},children:[run("•  "+t)]}))
]}]});
Packer.toBuffer(doc).then(x=>{fs.writeFileSync("Auslegung_EWH.docx",x);console.log("ok")});
