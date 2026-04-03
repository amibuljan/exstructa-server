const { Paragraph, TextRun, Header, Footer, ImageRun, BorderStyle, TabStopType, AlignmentType } = require('docx');

const FONT = "Segoe UI";
const GREEN = "83CE00";
const DARK = "1A1A1A";
const GRAY = "535353";
const MID = "777777";
const BORDER_C = "AAAAAA";

function txt(text, opts={}) {
  const o = { text: text||'', font: FONT, size: opts.size||20, color: opts.color||DARK };
  if (opts.bold) o.bold = true;
  if (opts.italic) o.italics = true;
  return new TextRun(o);
}

function para(children, opts={}) {
  return new Paragraph({
    children: Array.isArray(children) ? children : [children],
    alignment: opts.align || AlignmentType.LEFT,
    spacing: { before: opts.before||0, after: opts.after||80 },
    border: opts.border || undefined,
    tabStops: opts.tabStops || undefined,
  });
}

function fmtVal(v) { if(!v) return '–'; return Number(v).toLocaleString('hr-HR') + ' EUR'; }

function fmtDate(m) {
  if(!m) return '';
  const [y,mo] = m.split('-');
  const mj=['sij.','velj.','ožu.','tra.','svi.','lip.','srp.','kol.','ruj.','lis.','stu.','pro.'];
  return mj[parseInt(mo)-1]+' '+y;
}

function fmtTrajanje(od, d) {
  if(!od) return '–';
  return fmtDate(od)+(d?' – '+fmtDate(d):' – u tijeku');
}

function getYear(m) { return m ? parseInt(m.split('-')[0]) : null; }

function makeHeader(firma, logoData) {
  const children = [];
  if (logoData) {
    children.push(new ImageRun({ data: logoData, type: "jpeg", transformation: { width: 130, height: 21 } }));
  }
  children.push(txt('\t', { size: 18 }));
  children.push(txt(firma || 'Exstructa d.o.o.', { size: 16, color: MID }));
  return new Header({
    children: [new Paragraph({
      border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: GREEN, space: 6 } },
      spacing: { after: 0 },
      tabStops: [{ type: TabStopType.RIGHT, position: 9026 }],
      children,
    })],
  });
}

function makeHeaderLandscape(firma, logoData) {
  const children = [];
  if (logoData) {
    children.push(new ImageRun({ data: logoData, type: "jpeg", transformation: { width: 147, height: 24 } }));
  }
  children.push(txt('\t', { size: 18 }));
  children.push(txt(firma || 'Exstructa d.o.o.', { size: 16, color: MID }));
  return new Header({
    children: [new Paragraph({
      border: { bottom: { style: BorderStyle.SINGLE, size: 14, color: GREEN, space: 6 } },
      spacing: { after: 0 },
      tabStops: [{ type: TabStopType.RIGHT, position: 12104 }],
      children,
    })],
  });
}

function makeFooter(landscape) {
  return new Footer({
    children: [new Paragraph({
      border: { top: { style: BorderStyle.SINGLE, size: 2, color: BORDER_C, space: 4 } },
      spacing: { before: 60, after: 0 },
      children: [txt('EXSTRUCTA d.o.o. za građenje i trgovinu  ·  Prilaz Ivana Visina 5, 10 000 Zagreb  ·  OIB: 30281373044  ·  Tel/Fax: 01/4657 264  ·  exstructa@exstructa.hr  ·  www.exstructa.hr', { size: landscape ? 14 : 15, color: MID })],
    })],
  });
}

module.exports = { txt, para, fmtVal, fmtDate, fmtTrajanje, getYear, makeHeader, makeHeaderLandscape, makeFooter, FONT, GREEN, DARK, GRAY, MID, BORDER_C };
