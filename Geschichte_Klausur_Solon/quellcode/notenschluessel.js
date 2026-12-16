const d=require("docx");const fs=require("fs");
const {Document,Packer,Paragraph,TextRun,Table,TableRow,TableCell,WidthType,AlignmentType,BorderStyle}=d;
const NAVY="1E2761",MUTED="5B6B8C";
const G=[["1+",95],["1",90],["1-",85],["2+",80],["2",75],["2-",70],["3+",65],["3",60],["3-",55],["4+",50],["4",45],["4-",36],["5+",27],["5",18],["5-",9],["6",0]];
const th=(m,p)=>Math.ceil(p*m/100-1e-9);
const b={style:BorderStyle.SINGLE,size:4,color:"8A94AD"};const bd={top:b,bottom:b,left:b,right:b};
const cell=(t,w,o={})=>new TableCell({width:{size:w,type:WidthType.DXA},borders:bd,margins:{top:50,bottom:50,left:70,right:70},children:[new Paragraph({alignment:o.left?AlignmentType.LEFT:AlignmentType.CENTER,children:[new TextRun({text:String(t),bold:!!o.bold,size:o.size||21,font:"Calibri",color:o.color})]})]});
const H=(t)=>new Paragraph({spacing:{before:160,after:80},children:[new TextRun({text:t,bold:true,size:26,font:"Cambria",color:NAVY})]});
const P=(t,o={})=>new Paragraph({spacing:{after:60},children:[new TextRun({text:t,size:20,font:"Calibri",color:o.color,bold:o.bold})]});
const W=[1000,1300,1700,1700,1700,1800];
const key=new Table({width:{size:9200,type:WidthType.DXA},columnWidths:W,rows:[
 new TableRow({children:["Note","ab %","AFB I (/18)","AFB II (/10)","AFB III (/10)","Gesamt (/38)"].map((t,i)=>cell(t,W[i],{bold:true,color:NAVY}))}),
 ...G.map(([n,p])=>new TableRow({children:[n,p+" %",th(18,p),th(10,p),th(10,p),th(38,p)].map((t,i)=>cell(t,W[i],{bold:i==0}))}))]});
const W2=[900,900,900,900,1000,1000,1000,1200,1400];
const hd=["Arbeit","AFB I /18","AFB II /10","AFB III /10","Summe /38","Note AFB I","Note AFB II","Note AFB III","Gesamtnote"];
const rows=[];for(let i=1;i<=11;i++)rows.push(new TableRow({height:{value:520,rule:"atLeast"},children:["S"+i,"","","","","","","",""].map((t,j)=>cell(t,W2[j],{bold:j==0}))}));
const eval_=new Table({width:{size:9200,type:WidthType.DXA},columnWidths:W2,rows:[new TableRow({children:hd.map((t,i)=>cell(t,W2[i],{bold:true,color:NAVY,size:17}))}),...rows]});
const doc=new Document({sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:800,bottom:700,left:1300,right:1300}}},children:[
 new Paragraph({children:[new TextRun({text:"Geschichte · Klausur Solon, Fragment 36",size:18,font:"Calibri",color:MUTED})]}),
 new Paragraph({spacing:{after:80},children:[new TextRun({text:"Notenschlüssel je Anforderungsbereich",bold:true,size:36,font:"Cambria",color:NAVY})]}),
 P("Punktegrenzen aus dem Prozentschlüssel, aufgerundet auf ganze Punkte. Max. 18 P (AFB I), 10 P (AFB II), 10 P (AFB III), zusammen 38 P."),
 key,
 H("So kommt das Gesamtergebnis zustande"),
 P("1.  Jeden AFB einzeln bepunkten und mit der Tabelle in eine AFB-Note übersetzen."),
 P("2.  Gesamtergebnis (Standard): Punkte der drei AFB addieren (max. 38 P) und in der Spalte „Gesamt“ ablesen."),
 P("3.  Gesamtergebnis gewichtet (nur wenn so gewollt): Prozent je AFB × Gewicht, also AFB I zu 30 %, AFB II zu 40 %, AFB III zu 30 %, dann „ab %“ ablesen."),
 P("Hinweis: Bei 4+ und 4 ist die Grenze in AFB I, II und III gleich (9 bzw. 5 P). Dort entscheidet die Gesamtpunktzahl. Ebenso bei 1 und 1- in AFB II und III (9 P) sowie 2+ und 2 (8 P).",{color:MUTED}),
 new Paragraph({pageBreakBefore:true,spacing:{after:80},children:[new TextRun({text:"Auswertungsliste",bold:true,size:32,font:"Cambria",color:NAVY})]}),
 P("Punkte der Arbeiten hier eintragen (die Vorschläge stehen im jeweiligen EWH)."),
 eval_
]}]});
Packer.toBuffer(doc).then(x=>{fs.writeFileSync("Notenschluessel_AFB.docx",x);console.log("ok")});
