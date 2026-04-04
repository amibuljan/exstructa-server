const { Document, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign } = require('docx');
const { txt, para, fmtVal, fmtDate, fmtTrajanje, getYear, makeHeader, makeFooter,
  FONT, DARK, GRAY, MID, BORDER_C } = require('./helpers');

const HEADER_BG = "EFEFEF";
const thinB = { style: BorderStyle.SINGLE, size: 2, color: BORDER_C };
const allBorders = { top: thinB, bottom: thinB, left: thinB, right: thinB };
const PAGE_W = 11906; const PAGE_H = 16838;
const M_TOP=1134; const M_RIGHT=1800; const M_BOT=849; const M_LEFT=800;
const CONTENT_W = PAGE_W - M_LEFT - M_RIGHT;

function lCell(text, w) {
  return new TableCell({
    width:{size:w,type:WidthType.DXA}, borders:allBorders,
    shading:{fill:HEADER_BG,type:ShadingType.CLEAR},
    margins:{top:70,bottom:70,left:120,right:80}, verticalAlign:VerticalAlign.TOP,
    children:[para(txt(text,{bold:true,size:18,color:DARK}))],
  });
}
function vCell(content, w, span) {
  return new TableCell({
    width:{size:w,type:WidthType.DXA}, borders:allBorders,
    margins:{top:70,bottom:70,left:120,right:80}, verticalAlign:VerticalAlign.TOP,
    columnSpan:span||1,
    children:Array.isArray(content)?content:[para(txt(content||'–',{size:18,color:DARK}))],
  });
}

function makeCV(inzenjer, projekti, params={}, logoData) {
  const firma = params.firma || "Exstructa d.o.o.";
  const pozicija = params.pozicija || inzenjer.pozicija || "[Pozicija na natječaju]";
  const W = CONTENT_W;
  const W_L = 3200; const W_V = W - W_L;

  const children = [];
  children.push(para(txt('ŽIVOTOPIS',{bold:true,size:28,color:DARK}),{align:AlignmentType.CENTER,before:200,after:60}));
  children.push(para(txt('Obrazac – Životopis stručnjaka',{size:18,color:MID,italic:true}),{align:AlignmentType.CENTER,after:240}));
  children.push(para(txt('Osobni podaci',{bold:true,size:20,color:DARK}),{before:0,after:120,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:BORDER_C,space:3}}}));

  const osobniRows = [
    new TableRow({children:[lCell('Ime i prezime',W_L),vCell(inzenjer.ime||'–',W_V)]}),
    new TableRow({children:[lCell('Pozicija na natječaju',W_L),vCell(pozicija,W_V)]}),
    new TableRow({children:[lCell('Struka i razina obrazovanja',W_L),vCell(inzenjer.obrazovanje||'–',W_V)]}),
    new TableRow({children:[lCell('Godine iskustva',W_L),vCell(inzenjer.godine_iskustva?inzenjer.godine_iskustva+' godina':'–',W_V)]}),
    new TableRow({children:[lCell('Licenca / strukovni broj',W_L),vCell(inzenjer.licenca||'–',W_V)]}),
  ];
  children.push(new Table({width:{size:W,type:WidthType.DXA},columnWidths:[W_L,W_V],rows:osobniRows}));

  children.push(para(txt('Relevantni podaci o specifičnom iskustvu',{bold:true,size:20,color:DARK}),{before:280,after:120,border:{bottom:{style:BorderStyle.SINGLE,size:4,color:BORDER_C,space:3}}}));
  children.push(para(txt('(projekti relevantni za predmetni natječaj, od najnovijeg prema starijem)',{italic:true,size:17,color:MID}),{after:160}));

  const projW_L=3500; const projW_V=W-projW_L;

  projekti.forEach((p,idx)=>{
    const uloge=Array.isArray(p.inzenjeri_uloge)?p.inzenjeri_uloge:[];
    const ulogeInz=uloge.filter(u=>u.ime===inzenjer.ime).map(u=>u.uloga).filter(Boolean);
    const ulogaTxt=ulogeInz.length>0?ulogeInz.join(', '):pozicija||'–';

    children.push(para(txt(`Ugovor br. ${idx+1}:`,{bold:true,size:19,color:DARK}),{before:idx===0?0:160,after:80}));

    const projRows=[
      new TableRow({children:[lCell('Naziv izvršenog ugovora',projW_L),vCell([
        para(txt(p.naziv,{bold:true,size:18,color:DARK}),{after:40}),
        ...(p.broj_ugovora?[para(txt('Br. ugovora: '+p.broj_ugovora,{size:16,color:MID}),{after:0})]:[]),
      ],projW_V)]}),
      new TableRow({children:[lCell('Uloga stručnjaka',projW_L),vCell(ulogaTxt,projW_V)]}),
      new TableRow({children:[lCell('Naručitelj / investitor',projW_L),vCell([
        para(txt(p.investitor||'–',{bold:true,size:18,color:DARK}),{after:30}),
        ...(p.investitor_adresa?[para(txt(p.investitor_adresa,{size:17,color:DARK}),{after:20})]:[]),
        ...(p.kontakt_osoba?[para(txt('Kontakt: '+p.kontakt_osoba,{size:17,color:DARK}),{after:20})]:[]),
        ...(p.kontakt_tel?[para(txt('tel: '+p.kontakt_tel,{size:17,color:DARK}),{after:20})]:[]),
        ...(p.kontakt_email?[para(txt(p.kontakt_email,{size:17,color:DARK}),{after:0})]:[]),
      ],projW_V)]}),
      new TableRow({children:[lCell('Lokacija',projW_L),vCell(p.lokacija||'–',projW_V)]}),
      ...(p.povrsina?[new TableRow({children:[lCell('Površina objekta (m²)',projW_L),vCell(Number(p.povrsina).toLocaleString('hr-HR')+' m²',projW_V)]})]:[]),
      ...(p.vrijednost?[new TableRow({children:[lCell('Vrijednost radova',projW_L),vCell(fmtVal(p.vrijednost)+' bez PDV-a',projW_V)]})]:[]),
      ...(p.vrijednost_usluge?[new TableRow({children:[lCell('Vrijednost usluge',projW_L),vCell(fmtVal(p.vrijednost_usluge)+' bez PDV-a',projW_V)]})]:[]),
      new TableRow({children:[lCell('Razdoblje',projW_L),vCell(fmtTrajanje(p.od,p.do),projW_V)]}),
      ...(p.napomena?[new TableRow({children:[lCell('Opis projekta',projW_L),vCell(p.napomena,projW_V)]})]:[]),
    ];
    children.push(new Table({width:{size:W,type:WidthType.DXA},columnWidths:[projW_L,projW_V],rows:projRows}));
  });

  children.push(para(txt('Izjava:',{bold:true,size:18,color:DARK}),{before:280,after:80}));
  children.push(para(txt('Pod kaznenom i materijalnom odgovornošću izjavljujem da su sve navedene informacije u ovom životopisu istinite i točne.',{size:18,color:DARK}),{after:400}));
  children.push(para(txt('Potpis stručnjaka: ______________________________',{size:18,color:DARK}),{after:0}));

  return new Document({
    styles:{default:{document:{run:{font:FONT,size:20,color:DARK}}}},
    sections:[{
      properties:{page:{size:{width:PAGE_W,height:PAGE_H},margin:{top:M_TOP,right:M_RIGHT,bottom:M_BOT,left:M_LEFT,header:600,footer:360}}},
      headers:{default:makeHeader(firma,logoData)},
      footers:{default:makeFooter()},
      children,
    }]
  });
}

module.exports = { makeCV };
