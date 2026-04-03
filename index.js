const express = require('express');
const cors = require('cors');
const { Packer } = require('docx');
const fs = require('fs');
const path = require('path');

const app = express();
app.use(cors());
app.use(express.json({ limit: '10mb' }));

// Logo base64 - učitavamo iz filea ako postoji
let logoData = null;
const logoPath = path.join(__dirname, 'logo.jpeg');
if (fs.existsSync(logoPath)) {
  logoData = fs.readFileSync(logoPath);
}

const { makePortfelj } = require('./generators/portfelj');
const { makePopisUsluga } = require('./generators/popis');
const { makeCV } = require('./generators/cv');

app.get('/', (req, res) => res.json({ status: 'ok', version: '1.0.0' }));

app.post('/portfelj', async (req, res) => {
  try {
    const { projekti, params } = req.body;
    if (!projekti?.length) return res.status(400).json({ error: 'Nema projekata' });
    const doc = makePortfelj(projekti, params, logoData);
    const buffer = await Packer.toBuffer(doc);
    const filename = `Exstructa_Portfelj_${Date.now()}.docx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.send(buffer);
  } catch(e) {
    console.error('Portfelj error:', e);
    res.status(500).json({ error: e.message });
  }
});

app.post('/popis', async (req, res) => {
  try {
    const { projekti, params } = req.body;
    if (!projekti?.length) return res.status(400).json({ error: 'Nema projekata' });
    const doc = makePopisUsluga(projekti, params, logoData);
    const buffer = await Packer.toBuffer(doc);
    const filename = `Exstructa_Popis_Usluga_${Date.now()}.docx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.send(buffer);
  } catch(e) {
    console.error('Popis error:', e);
    res.status(500).json({ error: e.message });
  }
});

app.post('/cv', async (req, res) => {
  try {
    const { inzenjer, projekti, params } = req.body;
    if (!inzenjer) return res.status(400).json({ error: 'Nema podataka o inženjeru' });
    const doc = makeCV(inzenjer, projekti || [], params, logoData);
    const buffer = await Packer.toBuffer(doc);
    const ime = inzenjer.ime?.replace(/\s+/g, '_') || 'Inzenjer';
    const filename = `CV_${ime}_${Date.now()}.docx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    res.send(buffer);
  } catch(e) {
    console.error('CV error:', e);
    res.status(500).json({ error: e.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server pokrenut na portu ${PORT}`));
