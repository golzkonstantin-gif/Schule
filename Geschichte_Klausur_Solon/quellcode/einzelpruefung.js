const d=require("docx");const fs=require("fs");
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle,PageOrientation}=d;
const NAVY="1E2761",MUTED="5B6B8C";
const G=[[15,95],[14,90],[13,85],[12,80],[11,75],[10,70],[9,65],[8,60],[7,55],[6,50],[5,45],[4,36],[3,27],[2,18],[1,9],[0,0]];
const NT={15:"1+",14:"1",13:"1-",12:"2+",11:"2",10:"2-",9:"3+",8:"3",7:"3-",6:"4+",5:"4",4:"4-",3:"5+",2:"5",1:"5-",0:"6"};
const npf=(x,m)=>{for(const [n,p] of G) if(x>=Math.ceil(p*m/100-1e-9)) return n;};
// A,B,C, D,K, Q,U,Arg
const W=[["S1",2,5,8,3,5,1,1,4,"Kein Beleg bei Schuldknechtschaft und Frieden; Hervorhebung fehlt; Urteil knapp (Contra nur angedeutet)."],
["S2",2,6,8,2,5,2,1,6,"Schuldenerlass fehlt; Absicht und Kritik fehlen; Urteil nur implizit; Staatsklassen, nicht Vermögensklassen."],
["S3",2,5,7,3,5,2,2,6,"Zeilenbelege fehlen bei drei Aspekten; Textsorte und Adressat ungenau; Klassen nicht benannt, keine Kritik an der Selbstdarstellung."],
["S4",2,4,6,2,4,2,2,6,"Rückführung fehlt; Textsorte falsch, Entstehung fehlt; Timokratie nicht benannt; Quelle kaum kritisch geprüft."],
["S5",1,5,10,3,4,2,1,6,"Fazit beantwortet die Themenfrage nicht; „Timokratie war ein Gesetz“; Klassen nicht benannt."],
["S6",1,5,4,2,5,1,2,6,"Schuldenerlass und Recht für alle fehlen; Zitate ohne Deutung; Themenfrage erst im Urteil; Quellenbezug im Urteil gering."],
["S7",0,5,8,2,3,1,1,4,"Themenfrage fehlt in Einleitung und Fazit; Textsorte falsch; Timokratie nur genannt; Argumente nur genannt (Frauen, Vergleich heute)."],
["S8",2,6,9,3,4,2,2,6,"Titel ohne Fragment 36; Zeilenbeleg Frieden falsch; Timokratie nicht genannt; Klassen nicht benannt."],
["S9",2,5,8,3,2,1,1,4,"Kontext fehlt fast ganz; Contra über Solons Art statt über Gleichberechtigung; Satz zum Vergleich mit heute unklar."],
["S10",1,5,7,3,4,2,2,6,"Themenfrage fehlt in Einleitung; mehrere Aspekte ohne Zeilenbeleg; Timokratie nicht genannt."],
["S11",2,4,5,3,4,2,2,6,"Textsorte falsch; Schuldenerlass und Frieden fehlen; Fachbegriffe (abgeschoben, Verfassungsschaubild)."]];
const b={style:BorderStyle.SINGLE,size:4,color:"8A94AD"};const bd={top:b,bottom:b,left:b,right:b};
const run=(t,o={})=>new TextRun({text:String(t),size:o.size||18,font:"Calibri",bold:o.bold,color:o.color});
const cell=(t,w,o={})=>new TableCell({width:{size:w,type:WidthType.DXA},borders:bd,margins:{top:40,bottom:40,left:60,right:60},children:[new Paragraph({alignment:o.left?AlignmentType.LEFT:AlignmentType.CENTER,children:[run(t,o)]})]});
const cw=[700,560,560,560,780,560,700,780,560,560,560,780,760,640,640];
const hd=["Arbeit","A /2","B /6","C /10","AFB I /18","D /4","Kontext /6","AFB II /10","Q+K /2","Urteil /2","Arg. /6","AFB III /10","Summe /38","Note","NP"];
const rows=[new TableRow({children:hd.map((t,i)=>cell(t,cw[i],{bold:true,color:NAVY,size:16}))})];
let sum=0;const tot=[];
for(const [n,A,B,C,D,K,Q,U,Ar] of W){const a1=A+B+C,a2=D+K,a3=Q+U+Ar,t=a1+a2+a3;const np=npf(t,38);sum+=np;tot.push(t);
 rows.push(new TableRow({children:[n,A,B,C,a1,D,K,a2,Q,U,Ar,a3,t,NT[np],np].map((v,i)=>cell(v,cw[i],{bold:[0,4,7,11,12,13].includes(i)}))}));}
const mean=(sum/W.length).toFixed(1);
const H=(t)=>new Paragraph({spacing:{before:140,after:60},children:[run(t,{bold:true,size:24,color:NAVY})]});
const P=(t,o={})=>new Paragraph({spacing:{after:50},children:[run(t,{size:19,...o})]});
const notes=W.map(w=>new Paragraph({spacing:{after:40},indent:{left:260,hanging:260},children:[run(w[0]+":  ",{bold:true,size:18,color:NAVY}),run(w[9],{size:18})]}));
const doc=new Document({sections:[{properties:{page:{size:{width:11906,height:16838,orientation:PageOrientation.LANDSCAPE},margin:{top:700,bottom:600,left:800,right:800}}},children:[
 new Paragraph({children:[run("Geschichte · Klausur Solon, Fragment 36",{size:17,color:MUTED})]}),
 new Paragraph({spacing:{after:60},children:[new TextRun({text:"Einzelprüfung aller AFB nach der Auslegungsliste und ihren Regeln",bold:true,size:32,font:"Cambria",color:NAVY})]}),
 P("38 Punkte: AFB I 18 (A 2, B 6, C 10), AFB II 10 (D 4, Kontext 6), AFB III 10 (Quelle+Kontext 2, Urteil 2, Argumente 6). C: je Aspekt 1 P Beleg und 1 P Erklärung in eigenen Worten (Zitat ohne Deutung: Erklärung 0,5). Kontext ohne die kursiven Zusätze (Schuldenerlass, Rückkauf). Argumente: 2 P je ausgeführtem, erklärtem Argument, 1 P nur genannt, höchstens 3 Argumente zählen."),
 new Table({width:{size:cw.reduce((a,b)=>a+b),type:WidthType.DXA},columnWidths:cw,rows}),
 P(`Schnitt der elf Arbeiten: ${mean} Notenpunkte (Summe /38). NP = Notenpunkte.`,{bold:true,color:NAVY}),
 H("Was jeweils Punkte kostet"),...notes,
 P("Alle Werte sind Vorschläge zum Gegenprüfen am Original. Unsichere Lesungen der Handschrift stehen in den Korrekturdateien mit (?).",{color:MUTED,size:17})
]}]});
Packer.toBuffer(doc).then(x=>{fs.writeFileSync("Einzelpruefung_AFB.docx",x);console.log("ok",mean,tot.join(","))});
