const { Document, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign } = require('docx');
const { txt, para, fmtVal, fmtDate, fmtTrajanje, makeHeaderLandscape, makeFooter,
  FONT, DARK, GRAY, MID, BORDER_C } = require('./helpers');

const HEADER_BG = "EFEFEF";
const TABLE_W = 14739;
const COL = [4236, 2663, 1210, 1452, 5178];
const thinB = { style: BorderStyle.SINGLE, size: 2, color: BORDER_C };
const allBorders = { top: thinB, bottom: thinB, left: thinB, right: thinB };

function hCell(text, w) {
  return new TableCell({
    width:{size:w,type:WidthType.DXA}, borders:allBorders,
    shading:{fill:HEADER_BG,type:ShadingType.CLEAR},
    margins:{top:70,bottom:70,left:100,right:80}, verticalAlign:VerticalAlign.CENTER,
    children:[para(txt(text,{bold:true,size:17,color:DARK}))],
  });
}
function dCell(content, w) {
  return new TableCell({
    width:{size:w,type:WidthType.DXA}, borders:allBorders,
    margins:{top:70,bottom:70,left:100,right:80}, verticalAlign:VerticalAlign.TOP,
    children:Array.isArray(content)?content:[para(txt(content||'–',{size:17,color:DARK}))],
  });
}

function makePopisUsluga(projekti, params={}, logoData) {
  const firma = params.firma || "Exstructa d.o.o.";
  const direktor = params.direktor || "Siniša Radaković";
  const oib_dir = params.oib_direktor || "78182131115";
  const adr_dir = params.adresa_direktora || "Ulica Ivana Cankara 19, Zagreb";
  const oib_firma = params.oib_firma || "30281373044";
  const adr_firma = params.adresa_firma || "Prilaz Ivana Visina 5, 10000 Zagreb";
  const narucitelj = params.narucitelj || "[NAZIV NARUČITELJA]";
  const adr_nar = params.adresa_narucitelja || "";
  const predmet = params.predmet || "[PREDMET NABAVE]";
  const ev_broj = params.ev_broj || "";
  const datum = params.datum || new Date().toLocaleDateString('hr-HR');
  const grad = params.grad || "Zagreb";

  const children = [];
  children.push(para(txt('NARUČITELJ:',{bold:true,size:20}),{after:0}));
  children.push(para(txt(narucitelj.toUpperCase(),{bold:true,size:20}),{after:0}));
  if(adr_nar) children.push(para(txt(adr_nar,{size:20}),{after:120}));
  children.push(new Paragraph({spacing:{before:0,after:200},children:[
    txt('PREDMET NABAVE: ',{bold:true,size:19}),txt(predmet,{size:19}),
    ...(ev_broj?[txt(', EVIDENCIJSKI BROJ NABAVE: ',{bold:true,size:19}),txt(ev_broj,{size:19})]:[]),
  ]}));
  children.push(para(txt('Popis izvršenih usluga',{bold:true,size:24}),{align:AlignmentType.CENTER,after:200}));
  children.push(new Paragraph({spacing:{before:0,after:120},children:[
    txt('Pod punom materijalnom, kaznenom i moralnom odgovornošću, ja, '),
    txt(direktor.toUpperCase(),{bold:true}),
    txt(' iz '+grad.toUpperCase()+', '+adr_dir+', OIB: '+oib_dir),
  ]}));
  children.push(para(txt('(ime i prezime, adresa prebivališta, OIB ili nacionalni identifikacijski broj prema mjestu prebivališta)',{italic:true,size:17,color:MID}),{after:120}));
  children.push(new Paragraph({spacing:{before:0,after:120},children:[
    txt('u svojstvu osobe ovlaštene za zastupanje gospodarskog subjekta '),
    txt(firma.toUpperCase(),{bold:true}),
    txt(', '+adr_firma+', OIB: '+oib_firma),
  ]}));
  children.push(para(txt('(naziv ili tvrtka, sjedište, OIB ili nacionalni identifikacijski broj prema mjestu sjedišta gospodarskog subjekta)',{italic:true,size:17,color:MID}),{after:120}));
  children.push(para(txt('izjavljujem da je predmetni gospodarski subjekt u godini u kojoj je započeo postupak nabave i tijekom tri godine koje prethode toj godini izvršio usluge iste ili slične predmetu nabave.',{color:DARK}),{after:200}));

  const tableRows = [new TableRow({tableHeader:true,children:[
    hCell('Predmet usluge i opis izvršenih usluga iz kojeg je vidljivo da se radi o uslugama istim ili sličnim predmetu nabave',COL[0]),
    hCell('Druga ugovorna strana (naziv, sjedište, kontakt osoba i njezin direktan kontakt telefon ili adresa elektroničke pošte)',COL[1]),
    hCell('Vrijednost izvršenih usluga (bez PDV-a u EUR)',COL[2]),
    hCell('Razdoblje pružanja usluga',COL[3]),
    hCell('Naziv i adresa izvršitelja/pružatelja usluge',COL[4]),
  ]})];

  projekti.forEach(p=>{
    const opisEl=[];
    opisEl.push(para(txt(p.naziv,{bold:true,size:17,color:DARK}),{after:60}));
    if(p.broj_ugovora) opisEl.push(para(txt('Broj ugovora: '+p.broj_ugovora,{size:15,color:MID}),{after:60}));
    if(p.opis_radova){
      p.opis_radova.split('\n').filter(l=>l.trim()).forEach(l=>
        opisEl.push(para(txt('– '+l.trim(),{size:16,color:DARK}),{after:20}))
      );
    }else if(p.napomena){
      opisEl.push(para(txt(p.napomena,{size:16,color:DARK}),{after:40}));
    }
    const kontEl=[];
    kontEl.push(para(txt(p.investitor||'–',{bold:true,size:17,color:DARK}),{after:40}));
    if(p.investitor_adresa) kontEl.push(para(txt(p.investitor_adresa,{size:16,color:DARK}),{after:30}));
    if(p.kontakt_osoba) kontEl.push(para(txt(p.kontakt_osoba,{size:16,color:DARK}),{after:20}));
    if(p.kontakt_tel) kontEl.push(para(txt('tel: '+p.kontakt_tel,{size:16,color:DARK}),{after:20}));
    if(p.kontakt_email) kontEl.push(para(txt(p.kontakt_email,{size:16,color:DARK}),{after:0}));
    const izvEl=[
      para(txt(firma,{bold:true,size:17,color:DARK}),{after:30}),
      para(txt(adr_firma,{size:16,color:DARK}),{after:20}),
      para(txt('OIB: '+oib_firma,{size:16,color:DARK}),{after:30}),
      para(txt('Kontakt: '+direktor,{size:16,color:MID}),{after:0}),
    ];
    tableRows.push(new TableRow({children:[
      dCell(opisEl,COL[0]),dCell(kontEl,COL[1]),
      dCell(fmtVal(p.vrijednost_usluge||p.vrijednost),COL[2]),
      dCell(fmtTrajanje(p.od,p.do),COL[3]),
      dCell(izvEl,COL[4]),
    ]}));
  });

  children.push(new Table({width:{size:TABLE_W,type:WidthType.DXA},columnWidths:COL,rows:tableRows}));
  children.push(para(txt(''),{before:200}));
  children.push(para(txt('U '+grad+', '+datum+'.',{size:20,color:DARK}),{after:0}));

  return new Document({
    styles:{default:{document:{run:{font:FONT,size:20,color:DARK}}}},
    sections:[{
      properties:{page:{
        size:{width:16838,height:11906},
        margin:{top:1134,right:1800,bottom:849,left:800,header:600,footer:360},
      }},
      headers:{default:makeHeaderLandscape(firma,logoData)},
      footers:{default:makeFooter(true)},
      children,
    }]
  });
}

module.exports = { makePopisUsluga };
