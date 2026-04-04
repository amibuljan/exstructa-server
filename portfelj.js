const { Document, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  AlignmentType, BorderStyle, WidthType, ShadingType, VerticalAlign, PageBreak } = require('docx');
const { txt, para, fmtVal, fmtDate, fmtTrajanje, getYear, makeHeader, makeFooter,
  FONT, DARK, GRAY, MID, BORDER_C } = require('./helpers');

const LIGHT_GRAY = "F5F5F5";
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

function makePortfelj(projekti, params={}, logoData) {
  const firma = params.firma || "Exstructa d.o.o.";
  const naslov = params.naslov || "Portfelj projekata";
  const sf = params.fields ? params.fields.split(',') : ['kategorija','uloga','trajanje','status','investitor','vrijednost','usluga','opis'];
  const datum = new Date().toLocaleDateString('hr-HR', { year:'numeric', month:'long' });

  function makeCover() {
    const els = [para(txt(''), { before: 2800 })];
    if (logoData) {
      els.push(new Paragraph({
        alignment: AlignmentType.CENTER, spacing: { before: 0, after: 80 },
        children: [new ImageRun({ data: logoData, type: "jpeg", transformation: { width: 200, height: 32 } })],
      }));
    }
    els.push(para(txt('Konzultantske usluge u graditeljstvu', { size: 18, color: GRAY, italic: true }), {
      align: AlignmentType.CENTER, before: 0, after: 600,
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "83CE00", space: 6 } }
    }));
    els.push(para(txt(''), { before: 1400 }));
    els.push(para(txt(naslov.toUpperCase(), { bold: true, size: 34, color: DARK }), { align: AlignmentType.CENTER, before: 0, after: 120 }));
    els.push(para(txt(datum, { size: 20, color: GRAY }), { align: AlignmentType.CENTER }));
    els.push(new Paragraph({ children: [new PageBreak()] }));
    return els;
  }

  function makeONama() {
    return [
      para(txt('O nama', { bold: true, size: 26, color: DARK }), { before: 200, after: 80 }),
      para(txt(''), { border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: BORDER_C, space: 4 } }, after: 180 }),
      para(txt('Tvrtka Exstructa d.o.o. bavi se konzultantskim uslugama u graditeljstvu – pripremom i vođenjem projekata, izradom analiza i studija, vođenjem i provedbom postupaka nabave, procjenom troškova izgradnje/sanacije/rekonstrukcije, stručnim nadzorom, monitoringom te drugim srodnim uslugama.', { color: DARK }), { after: 120 }),
      para(txt('Tvrtku su u svibnju 2013. osnovali Darko Jukić i Siniša Radaković, diplomirani inženjeri građevinarstva. Od osnivanja do danas broj zaposlenih narastao je na četrnaest, od kojih trinaest diplomiranih inženjera.', { color: DARK }), { after: 200 }),
      new Paragraph({ children: [new PageBreak()] }),
    ];
  }

  function infoRow2(l1, v1, l2, v2, W) {
    const W1=Math.round(W*0.19); const W2=Math.round(W*0.31);
    return new TableRow({ children: [
      new TableCell({ width:{size:W1,type:WidthType.DXA}, borders:noBorders, shading:{fill:LIGHT_GRAY,type:ShadingType.CLEAR}, margins:{top:60,bottom:60,left:120,right:80}, children:[para(txt(l1,{bold:true,size:18,color:GRAY}))]}),
      new TableCell({ width:{size:W2,type:WidthType.DXA}, borders:noBorders, margins:{top:60,bottom:60,left:120,right:80}, children:[para(txt(v1||'–',{size:18,color:DARK}))]}),
      new TableCell({ width:{size:W1,type:WidthType.DXA}, borders:noBorders, shading:{fill:LIGHT_GRAY,type:ShadingType.CLEAR}, margins:{top:60,bottom:60,left:120,right:80}, children:[para(txt(l2,{bold:true,size:18,color:GRAY}))]}),
      new TableCell({ width:{size:W2,type:WidthType.DXA}, borders:noBorders, margins:{top:60,bottom:60,left:120,right:80}, children:[para(txt(v2||'–',{size:18,color:DARK}))]}),
    ]});
  }

  function infoRow1(label, value, W) {
    const W1=Math.round(W*0.25); const W2=W-W1;
    return new TableRow({ children: [
      new TableCell({ width:{size:W1,type:WidthType.DXA}, borders:noBorders, shading:{fill:LIGHT_GRAY,type:ShadingType.CLEAR}, margins:{top:60,bottom:60,left:120,right:80}, children:[para(txt(label,{bold:true,size:18,color:GRAY}))]}),
      new TableCell({ width:{size:W2,type:WidthType.DXA}, borders:noBorders, margins:{top:60,bottom:60,left:120,right:80}, columnSpan:3, children:[para(txt(value||'–',{size:18,color:DARK}))]}),
    ]});
  }

  function makeProjekat(p) {
    const W = 9026;
    const uloge = Array.isArray(p.inzenjeri_uloge) ? p.inzenjeri_uloge : [];
    const ulogeTxt = uloge.map(u=>u.ime+(u.uloga?' ('+u.uloga+')':'')).join(', ');
    const rows = [];

    if(sf.includes('kategorija')&&sf.includes('uloga')) rows.push(infoRow2('Kategorija',p.kategorija,'Vrsta usluge',p.uloga_firme||p.tip,W));
    else if(sf.includes('kategorija')) rows.push(infoRow1('Kategorija',p.kategorija,W));
    else if(sf.includes('uloga')) rows.push(infoRow1('Vrsta usluge',p.uloga_firme||p.tip,W));

    if(sf.includes('trajanje')&&sf.includes('status')) rows.push(infoRow2('Trajanje',fmtTrajanje(p.od,p.do),'Status',p.status||'–',W));
    else if(sf.includes('trajanje')) rows.push(infoRow1('Trajanje',fmtTrajanje(p.od,p.do),W));
    else if(sf.includes('status')) rows.push(infoRow1('Status',p.status||'–',W));

    if(sf.includes('investitor')) rows.push(infoRow1('Naručitelj',p.investitor,W));

    if(sf.includes('vrijednost')&&sf.includes('usluga')) rows.push(infoRow2('Vrijed. projekta',fmtVal(p.vrijednost),'Vrijed. usluge',fmtVal(p.vrijednost_usluge),W));
    else if(sf.includes('vrijednost')) rows.push(infoRow1('Vrijednost projekta',fmtVal(p.vrijednost),W));
    else if(sf.includes('usluga')) rows.push(infoRow1('Vrijednost usluge',fmtVal(p.vrijednost_usluge),W));

    if(sf.includes('povrsina')&&sf.includes('eu')) rows.push(infoRow2('Površina objekta',p.povrsina?p.povrsina.toLocaleString('hr-HR')+' m²':'–','EU sufinanciranje',p.eu_sufinanciranje?'DA':'NE',W));
    else if(sf.includes('povrsina')) rows.push(infoRow1('Površina objekta',p.povrsina?p.povrsina.toLocaleString('hr-HR')+' m²':'–',W));
    else if(sf.includes('eu')) rows.push(infoRow1('EU sufinanciranje',p.eu_sufinanciranje?'DA':'NE',W));

    if(sf.includes('tim')&&uloge.length>0) rows.push(infoRow1('Tim stručnjaka',ulogeTxt,W));
    if(sf.includes('ugovor')&&p.broj_ugovora) rows.push(infoRow1('Broj ugovora',p.broj_ugovora,W));

    const els = [
      para(txt(p.naziv,{bold:true,size:22,color:DARK}),{before:280,after:60}),
      para(txt((p.lokacija||'')+(p.kategorija?'  ·  '+p.kategorija:''),{size:17,color:GRAY,italic:true}),{before:0,after:120,border:{bottom:{style:BorderStyle.SINGLE,size:2,color:BORDER_C,space:3}}}),
    ];

    if(rows.length>0){
      const colW=[Math.round(W*0.19),Math.round(W*0.31),Math.round(W*0.19),W-Math.round(W*0.19)*2-Math.round(W*0.31)];
      els.push(new Table({width:{size:W,type:WidthType.DXA},columnWidths:colW,rows}));
    }

    // Opis projekta - prikazuje se samo ako je 'opis' odabran
    if(sf.includes('opis') && p.napomena){
      els.push(para(txt('Opis projekta',{bold:true,size:18,color:GRAY}),{before:140,after:60}));
      els.push(para(txt(p.napomena,{size:18,color:DARK}),{before:0,after:160}));
    }

    return els;
  }

  const children = [];
  makeCover().forEach(e=>children.push(e));
  makeONama().forEach(e=>children.push(e));
  projekti.forEach((p,i)=>{
    makeProjekat(p).forEach(e=>children.push(e));
    if(i<projekti.length-1) children.push(new Paragraph({children:[new PageBreak()]}));
  });

  return new Document({
    styles:{default:{document:{run:{font:FONT,size:20,color:DARK}}}},
    sections:[{
      properties:{page:{size:{width:11906,height:16838},margin:{top:1000,right:1000,bottom:1000,left:1000}}},
      headers:{default:makeHeader(firma,logoData)},
      footers:{default:makeFooter()},
      children,
    }]
  });
}

module.exports = { makePortfelj };
