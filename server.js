const express = require('express');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const app = express();
const PORT = process.env.PORT || 3000;
const FILE = path.join(__dirname, 'data', 'leads.xlsx');
app.use(express.json());
app.use(express.urlencoded({ extended: true }));
//app.use(express.urlencoded({ extended: false, limit: '10kb' }));
const PASSWORD = process.env.ADMIN_PASSWORD;

if (!PASSWORD) {
  throw new Error('ADMIN_PASSWORD is missing in Render Environment Variables');
}
function adminOnly(req, res, next) {
  const auth = req.headers.authorization || '';

  if (!auth.startsWith('Basic ')) {
    res.set('WWW-Authenticate', 'Basic realm="Leads"');
    return res.status(401).send('Login required');
  }

  try {
    const decoded = Buffer.from(auth.slice(6), 'base64').toString('utf8');
    const separator = decoded.indexOf(':');

    if (separator === -1) {
      throw new Error('Invalid credentials');
    }

    const username = decoded.slice(0, separator);
    const password = decoded.slice(separator + 1);

    if (username === 'admin' && password === PASSWORD) {
      return next();
    }
  } catch (err) {
    console.error('Authentication parsing failed');
  }

  res.set('WWW-Authenticate', 'Basic realm="Leads"');
  return res.status(401).send('Invalid username or password');
}

app.use('/report.html', adminOnly);
app.use(express.static(path.join(__dirname, 'publish')));

// Opens the Excel file and makes sure every column and lead ID exists.
async function openSheet() {
  const book = new ExcelJS.Workbook();
  if (fs.existsSync(FILE)) await book.xlsx.readFile(FILE);
  const sheet = book.getWorksheet('Leads') || book.addWorksheet('Leads');
  ['Date', 'Name', 'Email', 'Mobile', 'Lead ID', 'Next follow-up', 'Remark', 'Label'].forEach((title, i) => {
    sheet.getCell(1, i + 1).value = title;
    sheet.getColumn(i + 1).width = [24, 28, 34, 16, 40, 18, 50, 10][i];
  });
  sheet.getRow(1).font = { bold: true };
  let changed = false;
  sheet.eachRow(row => {
    if (!row.getCell(5).value) { row.getCell(5).value = crypto.randomUUID(); changed = true; }
  });
  // Second sheet: one row per follow-up, linked to its lead by ID.
  let history = book.getWorksheet('Followups');
  if (!history) {
    history = book.addWorksheet('Followups');
    history.addRow(['Saved on', 'Lead ID', 'Name', 'Next follow-up', 'Remark', 'Label']).font = { bold: true };
    [24, 40, 28, 18, 50, 10].forEach((w, i) => (history.getColumn(i + 1).width = w));
    // Keep follow-ups that were saved before history existed.
    sheet.eachRow((row, n) => {
      const [name, id, followUp, remark, label] = [2, 5, 6, 7, 8].map(i => String(row.getCell(i).value ?? ''));
      if (n > 1 && (followUp || remark || label)) history.addRow(['', id, name, followUp, remark, label]);
    });
    changed = true;
  }
  return { book, sheet, history, changed };
}

async function writeBook(book) {
  fs.mkdirSync(path.dirname(FILE), { recursive: true });
  await book.xlsx.writeFile(FILE);
}

async function saveLead({ name, email, mobile }) {
  const { book, sheet } = await openSheet();
  sheet.addRow([new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }), name, email, mobile, crypto.randomUUID()]);
  await writeBook(book);
}

// Saves run one at a time so two visitors can't overwrite each other.
let queue = Promise.resolve();

app.post('/register', async (req, res) => {
  const [name, email, mobile] = ['name', 'email', 'mobile'].map(k => String(req.body[k] || '').trim());
  const valid = name && name.length <= 80 && email.length <= 120 &&
    /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) && /^[6-9]\d{9}$/.test(mobile);
  if (!valid) {
    return res.status(400).send('Enter your name, a valid email and a 10-digit mobile number. Press Back to try again.');
  }
  try {
    const job = queue.then(() => saveLead({ name, email, mobile }));
    queue = job.catch(() => {});
    await job;
    res.redirect('/thank-you.html');
  } catch (err) {
    console.error(err);
    res.status(500).send('Your details were not saved. Press Back and try again in a minute.');
  }
});

// ---- Leads report (admin only) ----
app.get('/report', (req, res) => res.redirect('/report.html'));

// Opens the leads file, gives older rows an ID, and runs the work in the save queue.
function withLeads(work) {
  const job = queue.then(async () => {
    if (!fs.existsSync(FILE)) return work(null);
    const book = new ExcelJS.Workbook();
    await book.xlsx.readFile(FILE);
    const sheet = book.getWorksheet('Leads');
    let changed = false;
    ['Lead ID', 'Next follow-up', 'Remark', 'Label'].forEach((title, i) => {
      const cell = sheet.getCell(1, i + 5);
      if (cell.value !== title) { cell.value = title; cell.font = { bold: true }; changed = true; }
    });
    [40, 18, 50, 10].forEach((w, i) => (sheet.getColumn(i + 5).width = w));
    sheet.eachRow(row => {
      if (!row.getCell(5).value) { row.getCell(5).value = crypto.randomUUID(); changed = true; }
    });
    const result = work(sheet);
    if (changed || result === true) await book.xlsx.writeFile(FILE);
    return result;
  });
  queue = job.catch(() => {});
  return job;
}

// Runs one file job at a time.
function inQueue(task) {
  const job = queue.then(task);
  queue = job.catch(() => {});
  return job;
}

app.get('/api/leads', adminOnly, async (req, res) => {
  try {
    const leads = await inQueue(async () => {
      if (!fs.existsSync(FILE)) return [];
      const { book, sheet, history, changed } = await openSheet();
      if (changed) await writeBook(book);
      const rows = [];
      sheet.eachRow((row, n) => {
        if (n === 1) return;
        const [date, name, email, mobile, id, followUp, remark, label] =
          Array.from({ length: 8 }, (_, i) => String(row.getCell(i + 1).value ?? ''));
        const entries = [];
        history.eachRow((h, i) => {
          const [savedOn, leadId, , next, note, tag] = Array.from({ length: 6 }, (_, c) => String(h.getCell(c + 1).value ?? ''));
          if (i > 1 && leadId === id) entries.unshift({ savedOn, followUp: next, remark: note, label: tag });
        });
        rows.unshift({ date, name, email, mobile, id, followUp, remark, label, history: entries });
      });
      return rows;
    });
    res.json(leads);
  } catch (err) {
    console.error(err);
    res.status(500).json([]);
  }
});

app.post('/api/leads/:id', adminOnly, express.json({ limit: '10kb' }), async (req, res) => {
  const { followUp = '', remark = '', label = '' } = req.body || {};
  const valid = req.is('application/json') && /^(\d{4}-\d{2}-\d{2})?$/.test(followUp) &&
    typeof remark === 'string' && remark.length <= 500 && ['', 'Hot', 'Cold'].includes(label);
  if (!valid) return res.sendStatus(400);
  try {
    const found = await inQueue(async () => {
      const { book, sheet, history } = await openSheet();
      let match;
      sheet.eachRow(row => { if (row.getCell(5).value === req.params.id) match = row; });
      if (!match) return false;
      match.getCell(6).value = followUp;
      match.getCell(7).value = remark.trim();
      match.getCell(8).value = label;
      history.addRow([new Date().toLocaleString('en-IN', { timeZone: 'Asia/Kolkata' }),
        req.params.id, match.getCell(2).value, followUp, remark.trim(), label]);
      await writeBook(book);
      return true;
    });
    res.sendStatus(found ? 204 : 404);
  } catch (err) {
    console.error(err);
    res.sendStatus(500);
  }
});

app.get('/report/download', adminOnly, (req, res) => {
  if (!fs.existsSync(FILE)) return res.status(404).send('No leads yet.');
  res.download(FILE);
});

// Main website
app.get('/', (req, res) => {
  res.sendFile(path.join(__dirname, 'publish', 'index.html'));
});

// Start server for Render
app.listen(PORT, '0.0.0.0', () => {
  console.log(`Server running on port ${PORT}`);
});
