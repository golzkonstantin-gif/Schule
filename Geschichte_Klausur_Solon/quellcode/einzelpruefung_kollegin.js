const d=require("docx");const fs=require("fs");
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle,PageOrientation}=d;
const NAVY="1E2761",MUTED="5B6B8C";
const G=[[15,95],[14,90],[13,85],[12,80],[11,75],[10,70],[9,65],[8,60],[7,55],[6,50],[5,45],[4,36],[3,27],[2,18],[1,9],[0,0]];
const NT={15:"1+",14:"1",13:"1-",12:"2+",11:"2",10:"2-",9:"3+",8:"3",7:"3-",6:"4+",5:"4",4:"4-",3:"5+",2:"5",1:"5-",0:"6"};
const npf=(x,m)=>{for(const [n,p] of G) if(x>=Math.ceil(p*m/100-1e-9)) return n;};
// A,B,C, D,K, Q,U,Arg
const W=[["S1",2,4,6,1,2.5,1,1,4.5,"Textsorte und Adressat fehlen. C: Rückführung und Recht nur paraphrasiert, Schuldknechtschaft und Frieden ohne Zeile. D: nur Rühmen („wie gut er Athen voranbringt“), Subjektivität fehlt. Kontext: Timokratie erklärt, aber ohne vier Klassen und mit Fehlern. Quellenbezug im Urteil dünn."],
["S2",2,5,6.5,1,4,1.5,0.5,5,"Schuldenerlass fehlt, Rückführung und Recht nur paraphrasiert. D: nur Selbstlob („der einzige“), keine Rechtfertigung oder Überzeugungsabsicht. Kontext: Timokratie und Klassen genannt, Ämter knapp. Kein Fazit zur Themenfrage."],
["S3",2,4,5,1,5.5,1.5,2,5.5,"Quelle als „zuverlässig, weil 594“ (Kritik fehlt), Belege bei Schulden und Rückführung fehlen. Kontext stark: Timokratie, Scheffel, Ämter, Volksversammlung. Urteil klar, Argumente erklärt."],
["S4",1,3,5,0,4,1.5,2,6,"Textsorte falsch, Themenfrage nicht in der Einleitung, Rückführung fehlt. D: keine Absicht des Textes erklärt. Kontext: Vermögensklassen und Rechte erklärt (Timokratie nicht benannt). Urteil klar, Argumente erklärt."],
["S5",1,4,9,2.5,4,1.5,0.5,5,"Beste Absichtsanalyse: „nur seine Erfolge sieht“, Ungleichheit nicht erkannt (Rühmen, Kritik ausblenden). Kontext: Timokratie und Ämter, Klassen nicht benannt. Fazit ohne Themenfrage."],
["S6",1,4,3.5,1,4.5,1.5,2,5,"Zitate ohne Zeile und Deutung, Schulden und Recht für alle fehlen. D: „Retter und Held“ = Rühmen, Absicht der Reformen zählt nicht. Kontext: Fünfhundertscheffler und Ämter, Timokratie erst im Schluss. Urteil klar."],
["S7",0,3,6.5,1,1.5,1,1,4,"Themenfrage fehlt, Textsorte falsch. D: nur „bevorzugt seine Taten“. Kontext: Timokratie genannt, nicht erklärt, Ämter fehlen. Fazit ohne Bezug zur Gleichberechtigung, Argumente nur genannt."],
["S8",2,5,8,1.5,3.5,1.5,2,5.5,"Gute Belege. D: „von seiner Macht überzeugen“ ausdrücklich als Absicht. Kontext: Wahlrecht nach Steuerklassen, 500 Scheffel und Areopag, Timokratie nicht benannt. Frauen und Jugendliche nur kurz."],
["S9",2,4,6,0,0,1,1,1,"Wie im Beispiel: Belege ohne Erklärung, D und Kontext 0, Argument „arrogant“ passt nicht zur Gleichberechtigung."],
["S10",1,4,5,1.5,0,2,1,5,"Wie im Beispiel: Rechtfertigung angedeutet (1,5), Kontext 0, weil die Timokratie nicht als System erklärt wird. Urteil in sich widersprüchlich, Argumente gut erklärt."],
["S11",2,3,4.5,1.5,1.5,1.5,2,5,"Textsorte falsch, Schulden und Frieden fehlen. D: „perfekter Gesetzgeber“ = Rühmen, Kritik angedeutet. Kontext: Timokratie („je mehr Geld, desto mehr bestimmen“), keine Klassen und Ämter. Urteil gut begründet."]];
const f=x=>String(x).replace(".",",");
const b={style:BorderStyle.SINGLE,size:4,color:"8A94AD"};const bd={top:b,bottom:b,left:b,right:b};
const run=(t,o={})=>new TextRun({text:String(t),size:o.size||18,font:"Calibri",bold:o.bold,color:o.color});
const cell=(t,w,o={})=>new TableCell({width:{size:w,type:WidthType.DXA},borders:bd,margins:{top:40,bottom:40,left:60,right:60},children:[new Paragraph({alignment:o.left?AlignmentType.LEFT:AlignmentType.CENTER,children:[run(t,o)]})]});
const cw=[700,560,560,560,780,560,700,780,560,560,560,780,760,640,640];
const hd=["Arbeit","A /2","B /6","C /10","AFB I /18","D /4","Kontext /6","AFB II /10","Q+K /2","Urteil /2","Arg. /6","AFB III /10","Summe /38","Note","NP"];
const rows=[new TableRow({children:hd.map((t,i)=>cell(t,cw[i],{bold:true,color:NAVY,size:16}))})];
let sum=0;const tot=[];const npl=[];
for(const [n,A,B,C,D,K,Q,U,Ar] of W){const a1=Math.floor(A+B+C),a2=Math.floor(D+K),a3=Math.floor(Q+U+Ar),t=a1+a2+a3;const np=npf(t,38);sum+=np;tot.push(t);npl.push([n,a1,a2,a3]);
 rows.push(new TableRow({children:[n,A,B,C,a1,D,K,a2,Q,U,Ar,a3,t,NT[np],np].map(v=>typeof v==="number"?f(v):v).map((v,i)=>cell(v,cw[i],{bold:[0,4,7,11,12,13].includes(i)}))}));}
const mean=(sum/W.length).toFixed(1);
const H=(t)=>new Paragraph({spacing:{before:140,after:60},children:[run(t,{bold:true,size:24,color:NAVY})]});
const P=(t,o={})=>new Paragraph({spacing:{after:50},children:[run(t,{size:19,...o})]});
const notes=W.map(w=>new Paragraph({spacing:{after:40},indent:{left:260,hanging:260},children:[run(w[0]+":  ",{bold:true,size:18,color:NAVY}),run(w[9],{size:18})]}));
const doc=new Document({sections:[{properties:{page:{size:{width:11906,height:16838,orientation:PageOrientation.LANDSCAPE},margin:{top:700,bottom:600,left:800,right:800}}},children:[
 new Paragraph({children:[run("Geschichte · Klausur Solon, Fragment 36",{size:17,color:MUTED})]}),
 new Paragraph({spacing:{after:60},children:[new TextRun({text:"Einzelprüfung aller AFB nach den Regeln der Kollegin",bold:true,size:32,font:"Cambria",color:NAVY})]}),
 P("38 Punkte: AFB I 18 (A 2, B 6, C 10), AFB II 10 (D 4, Kontext 6), AFB III 10 (Quelle+Kontext 2, Urteil 2, Argumente 6). Regel der Kollegin: Punkte nur für das, was sich ohne Nachfrage selbst erklärt. Genannte Begriffe, Zitate und Behauptungen ohne Erklärung zählen 0. C: 1 P Beleg (Zeile/Zitat) + 1 P Erklärung, reine Umschreibung zählt 0,5. D: nur die Absicht des Textes (Rechtfertigen, Überzeugen, Rühmen, Kritik ausblenden), je ausdrücklich erklärt; Absicht der Reformen zählt nicht. Kontext: Timokratie als System erklärt (Vermögen, Klassen, Ämter), Einzelfakten allein nicht; Schuldenerlass, Rückkauf nicht gewertet. III: Argument 2 P nur mit Begründung und Bezug zur Gleichberechtigung. Halbpunkte werden je AFB abgerundet."),
 new Table({width:{size:cw.reduce((a,b)=>a+b),type:WidthType.DXA},columnWidths:cw,rows}),
 P(`Schnitt der elf Arbeiten: ${mean.replace(".",",")} Notenpunkte (Summe /38). NP = Notenpunkte.`,{bold:true,color:NAVY}),
 H("Notenpunkte je AFB (NP) und Gewichtung 30/40/30"),
 new Table({width:{size:5600,type:WidthType.DXA},columnWidths:[900,1200,1200,1200,1100],rows:[new TableRow({children:["Arbeit","AFB I","AFB II","AFB III","gewichtet"].map((t,i)=>cell(t,[900,1200,1200,1200,1100][i],{bold:true,color:NAVY,size:16}))}),...npl.map(([n,x,y,z])=>{const a=npf(x,18),b=npf(y,10),c=npf(z,10);return new TableRow({children:[n,a,b,c,f((0.3*a+0.4*b+0.3*c).toFixed(1))].map((v,i)=>cell(v,[900,1200,1200,1200,1100][i],{bold:i==0}))});})]}),
 P("Prüfung an den Beispielen der Kollegin (NP I / II / III): S9 sie 10 / 0 / 4, hier 9 / 0 / 3. S10 sie 6 / 0 / 11, hier 7 / 1 / 12. Deine Tabelle: S9 14 / 8 / 3, S10 9 / 10 / 12.",{size:18}),
 P(`Vergleich der Fassungen (Schnitt der Summe in NP): großzügig 10,6; streng 8,9; nach Kollegin ${mean.replace(".",",")}. Deine Klasse laut Tabelle 9,9, Parallelklasse 6,6.`,{bold:true,color:NAVY}),
 H("Was jeweils Punkte kostet"),...notes,
 P("Alle Werte sind Vorschläge zum Gegenprüfen am Original. Unsichere Lesungen der Handschrift stehen in den Korrekturdateien mit (?).",{color:MUTED,size:17})
]}]});
Packer.toBuffer(doc).then(x=>{fs.writeFileSync("Einzelpruefung_AFB_Kollegin.docx",x);console.log("ok",mean,tot.join(","))});
