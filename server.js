'use strict';
const express = require('express');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const ExcelJS = require('exceljs');

const PORT = 3003;
const ADMIN_EMAIL = 'admin@janasevabank.in';
const DATA_DIR = path.join(__dirname, 'data');
fs.mkdirSync(DATA_DIR, { recursive: true });
const DB_FILE = path.join(DATA_DIR, 'responses.json');

// ---------- Branches (email -> branch name used in the sheet) ----------
const BRANCHES = {
  'admin@janasevabank.in': '99_HeadOffice',
  'borivali_west@janasevabank.in': 'Borivali West',
  'dahisar_east@janasevabank.in': 'Dahisar',
  'kandivali_west@janasevabank.in': 'Kandivali West',
  'borivali_east@janasevabank.in': 'Borivali East',
  'charkop@janasevabank.in': 'Charkop',
  'malad_west@janasevabank.in': 'Malad West',
  'kandivali_east@janasevabank.in': 'Kandivali East',
  'bhayander_east@janasevabank.in': 'Bhayander East',
  'goregaon_east@janasevabank.in': 'Goregaon East',
  'goregaon_west@janasevabank.in': 'Goregaon West',
  'andheri_west@janasevabank.in': 'Andheri West',
  'virar_west@janasevabank.in': 'Virar West',
  'vasai_west@janasevabank.in': 'Vasai West',
};
const PRINTER_TYPES = ['Dot Matrix_Statement', 'Passbook', 'LaserJet'];

// ---------- Fields & rules (from the "Branch Printers Review" sheet) ----------
const COND = ['Good', 'Satisfactory', 'Poor', 'Not Working'];
const FREQ = ['Monthly', 'Quarterly', 'Occasionally', 'Frequently'];
const YN = ['Yes', 'No'];
const REC = ['Continue using', 'Repair', 'Replace'];
const FIELDS = [
  { key: 'makeModel', header: 'Make and Model', type: 'text', required: true, max: 100 },
  { key: 'serialNumber', header: 'Serial Number', type: 'text', required: false, max: 60 },
  { key: 'purchaseDate', header: 'Original Purchase Date', type: 'date', required: true },
  { key: 'purchaseCost', header: 'Original Purchase Cost, if available', type: 'number' },
  { key: 'condition', header: 'Current Working Condition – Good / Satisfactory / Poor / Not Working', label: 'Current Working Condition', type: 'select', options: COND, required: true },
  { key: 'repairCount', header: 'Approximate Number of Repairs during the Last 1 Year', type: 'integer', required: true },
  { key: 'repairDetails', header: 'Details/Nature of Repairs carried out during the Last 1 Year', type: 'textarea', requiredIfRepairs: true, max: 1000 },
  { key: 'repairCost', header: 'Approximate Repair/Maintenance Expenditure during the Last 1 Year', type: 'number', required: true },
  { key: 'breakdownFrequency', header: 'Average Frequency of Breakdown – Monthly / Quarterly / Occasionally / Frequently', label: 'Average Frequency of Breakdown', type: 'select', options: FREQ, required: true },
  { key: 'sparesAvailable', header: 'Whether Spare Parts are Easily Available – Yes / No', label: 'Spare Parts Easily Available?', type: 'select', options: YN, required: true },
  { key: 'underWarranty', header: 'Whether the Printer is Currently Under Warranty/AMC – Yes / No', label: 'Currently Under Warranty/AMC?', type: 'select', options: YN, required: true },
  { key: 'recurringIssues', header: 'Any recurring technical problems or issues faced', type: 'textarea', max: 1000 },
  { key: 'impact', header: 'Impact of Printer Breakdown on Branch Operations, if any', type: 'textarea', max: 1000 },
  { key: 'recommendation', header: "Branch's Recommendation – Continue using / Repair / Replace", label: "Branch's Recommendation", type: 'select', options: REC, required: true },
  { key: 'remarks', header: 'Any other remarks or suggestions', type: 'textarea', max: 1000 },
];

function validatePrinter(p, i) {
  const errs = [];
  const add = (f, m) => errs.push({ index: i, field: f, message: m });
  if (!p || typeof p !== 'object') return [{ index: i, field: '', message: 'Invalid entry' }];
  if (!PRINTER_TYPES.includes(p.printerType)) add('printerType', 'Invalid printer type');
  const repairs = Number(p.repairCount);
  for (const f of FIELDS) {
    let v = p[f.key];
    v = v === undefined || v === null ? '' : String(v).trim();
    const label = f.label || f.header;
    const need = f.required || (f.requiredIfRepairs && repairs > 0);
    if (!v) { if (need) add(f.key, `${label} is required`); continue; }
    if (f.type === 'select' && !f.options.includes(v)) add(f.key, `${label}: choose a valid option`);
    else if (f.type === 'integer' && !/^\d{1,4}$/.test(v)) add(f.key, `${label}: enter a whole number (0 or more)`);
    else if (f.type === 'number' && !(/^\d{1,9}(\.\d{1,2})?$/.test(v))) add(f.key, `${label}: enter a valid amount (0 or more)`);
    else if (f.type === 'date') {
      const d = new Date(v + 'T00:00:00Z');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(v) || isNaN(d)) add(f.key, `${label}: enter a valid date`);
      else if (d > new Date()) add(f.key, `${label} cannot be in the future`);
      else if (d.getUTCFullYear() < 1990) add(f.key, `${label}: year looks too old`);
    } else if ((f.type === 'text' || f.type === 'textarea') && v.length > f.max) add(f.key, `${label}: too long (max ${f.max})`);
  }
  if (repairs === 0 && Number(p.repairCost) > 0 && /^\d+$/.test(String(p.repairCount).trim()))
    add('repairCost', 'Expenditure must be 0 when there were no repairs');
  return errs;
}

// ---------- Storage (JSON file, atomic writes, serialized) ----------
function readDb() {
  try { return JSON.parse(fs.readFileSync(DB_FILE, 'utf8')); } catch { return { submissions: {} }; }
}
let writeChain = Promise.resolve();
function saveSubmission(email, record) {
  writeChain = writeChain.then(() => {
    const db = readDb();
    db.submissions[email] = record;
    const tmp = DB_FILE + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(db, null, 2));
    fs.renameSync(tmp, DB_FILE);
  });
  return writeChain;
}

// ---------- Admin auth (stateless signed cookie) ----------
function loadOrCreate(file, make) {
  const p = path.join(DATA_DIR, file);
  if (fs.existsSync(p)) return fs.readFileSync(p, 'utf8').trim();
  const v = make(); fs.writeFileSync(p, v, { mode: 0o600 }); return v;
}
const SECRET = loadOrCreate('session.key', () => crypto.randomBytes(32).toString('hex'));
let ADMIN_PASSWORD = process.env.ADMIN_PASSWORD;
let generated = false;
if (!ADMIN_PASSWORD) {
  const existed = fs.existsSync(path.join(DATA_DIR, 'admin-password.txt'));
  ADMIN_PASSWORD = loadOrCreate('admin-password.txt', () => crypto.randomBytes(6).toString('base64url'));
  generated = !existed;
}
const sign = (s) => crypto.createHmac('sha256', SECRET).update(s).digest('base64url');
const safeEq = (a, b) => { const x = Buffer.from(a), y = Buffer.from(b); return x.length === y.length && crypto.timingSafeEqual(x, y); };
function makeToken() { const exp = String(Date.now() + 8 * 3600 * 1000); return exp + '.' + sign(exp); }
function isAdmin(req) {
  const m = /(?:^|;\s*)adm=([^;]+)/.exec(req.headers.cookie || '');
  if (!m) return false;
  const [exp, sig] = m[1].split('.');
  return !!exp && !!sig && safeEq(sig, sign(exp)) && Number(exp) > Date.now();
}
const requireAdmin = (req, res, next) => (isAdmin(req) ? next() : res.status(401).json({ error: 'Admin login required' }));

const attempts = new Map(); // ip -> {n, t}
function loginAllowed(ip) {
  const a = attempts.get(ip);
  if (!a || Date.now() - a.t > 15 * 60 * 1000) { attempts.set(ip, { n: 0, t: Date.now() }); return true; }
  return a.n < 5;
}

// ---------- App ----------
const app = express();
app.disable('x-powered-by');
app.use((req, res, next) => {
  res.set({ 'X-Content-Type-Options': 'nosniff', 'X-Frame-Options': 'DENY', 'Cache-Control': 'no-store' });
  next();
});
app.use(express.json({ limit: '200kb' }));
app.get('/admin', (req, res) => res.sendFile(path.join(__dirname, 'public', 'admin.html')));
app.use(express.static(path.join(__dirname, 'public'), { index: 'index.html' }));

app.get('/api/config', (req, res) => {
  res.json({ emails: Object.keys(BRANCHES), printerTypes: PRINTER_TYPES, fields: FIELDS, adminEmail: ADMIN_EMAIL });
});

app.post('/api/admin/login', (req, res) => {
  const ip = req.ip;
  if (!loginAllowed(ip)) return res.status(429).json({ error: 'Too many attempts. Try again in 15 minutes.' });
  const pw = String((req.body || {}).password || '');
  if (!safeEq(pw, ADMIN_PASSWORD)) {
    attempts.get(ip).n++;
    return res.status(401).json({ error: 'Incorrect password' });
  }
  attempts.delete(ip);
  res.set('Set-Cookie', `adm=${makeToken()}; HttpOnly; SameSite=Strict; Path=/; Max-Age=28800`);
  res.json({ ok: true });
});

app.post('/api/admin/logout', (req, res) => {
  res.set('Set-Cookie', 'adm=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0');
  res.json({ ok: true });
});

app.get('/api/admin/session', (req, res) => res.json({ admin: isAdmin(req) }));

app.get('/api/branch', (req, res) => {
  const email = String(req.query.email || '');
  if (!BRANCHES[email]) return res.status(400).json({ error: 'Unknown email' });
  const rec = readDb().submissions[email];
  res.json({ branch: BRANCHES[email], submittedAt: rec ? rec.submittedAt : null, printers: rec ? rec.printers : null });
});

app.post('/api/submit', async (req, res) => {
  const { email, printers } = req.body || {};
  if (!BRANCHES[email]) return res.status(400).json({ error: 'Unknown email' });
  if (!Array.isArray(printers) || printers.length < 1 || printers.length > 20)
    return res.status(400).json({ error: 'Provide between 1 and 20 printers' });
  // Every printer type must be reported at least once
  for (const t of PRINTER_TYPES)
    if (!printers.some((p) => p && p.printerType === t)) return res.status(400).json({ error: `Missing printer type: ${t}` });
  let errors = [];
  printers.forEach((p, i) => errors.push(...validatePrinter(p, i)));
  const seen = new Map();
  printers.forEach((p, i) => {
    const s = String((p && p.serialNumber) || '').trim().toLowerCase();
    if (!s) return;
    if (seen.has(s)) errors.push({ index: i, field: 'serialNumber', message: 'Duplicate serial number in this submission' });
    seen.set(s, i);
  });
  if (errors.length) return res.status(422).json({ error: 'Please fix the highlighted fields', errors });
  const clean = printers.map((p) => {
    const o = { printerType: p.printerType };
    FIELDS.forEach((f) => { o[f.key] = String(p[f.key] ?? '').trim(); });
    if (Number(o.repairCount) === 0) { o.repairDetails = o.repairDetails || 'N/A'; }
    return o;
  });
  await saveSubmission(email, { submittedAt: new Date().toISOString(), printers: clean });
  res.json({ ok: true });
});

app.get('/api/admin/status', requireAdmin, (req, res) => {
  const subs = readDb().submissions;
  res.json({ submitted: Object.keys(subs).filter((e) => BRANCHES[e]).length, total: Object.keys(BRANCHES).length });
});

app.get('/api/admin/download', requireAdmin, async (req, res) => {
  const subs = readDb().submissions;
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Branch Printers Review Portal';
  const ws = wb.addWorksheet('Printers Review', { views: [{ state: 'frozen', ySplit: 1, xSplit: 2 }] });
  const cols = [{ header: 'Branch', key: 'branch', width: 18 }, { header: 'Printer Type', key: 'printerType', width: 22 }];
  FIELDS.forEach((f) => cols.push({ header: f.header, key: f.key, width: f.type === 'textarea' ? 40 : 24 }));
  cols.push({ header: 'Submitted By (Email)', key: 'email', width: 32 }, { header: 'Submitted At', key: 'submittedAt', width: 20 });
  ws.columns = cols;
  const ptOrder = (t) => PRINTER_TYPES.indexOf(t);
  Object.keys(BRANCHES).forEach((email) => {
    const rec = subs[email]; if (!rec) return;
    [...rec.printers].sort((a, b) => ptOrder(a.printerType) - ptOrder(b.printerType)).forEach((p) => {
      const row = { branch: BRANCHES[email], printerType: p.printerType, email, submittedAt: new Date(rec.submittedAt) };
      FIELDS.forEach((f) => {
        const v = p[f.key];
        if (v === '' || v === undefined) row[f.key] = '';
        else if (f.type === 'date') row[f.key] = new Date(v + 'T00:00:00Z');
        else if (f.type === 'number' || f.type === 'integer') row[f.key] = Number(v);
        else row[f.key] = v;
      });
      ws.addRow(row);
    });
  });
  const hdr = ws.getRow(1);
  hdr.height = 62;
  hdr.eachCell((c) => {
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
    c.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
  });
  ws.eachRow((row, n) => { if (n > 1) row.eachCell((c) => { c.alignment = { wrapText: true, vertical: 'top' }; }); });
  ws.getColumn('purchaseDate').numFmt = 'dd-mmm-yyyy';
  ws.getColumn('submittedAt').numFmt = 'dd-mmm-yyyy hh:mm';
  ['purchaseCost', 'repairCost'].forEach((k) => { ws.getColumn(k).numFmt = '#,##0.00'; });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };

  const st = wb.addWorksheet('Submission Status');
  st.columns = [{ header: 'Branch', key: 'b', width: 20 }, { header: 'Email', key: 'e', width: 34 }, { header: 'Status', key: 's', width: 14 }, { header: 'Submitted At', key: 't', width: 20 }];
  Object.keys(BRANCHES).forEach((e) => {
    const r = subs[e];
    st.addRow({ b: BRANCHES[e], e, s: r ? 'Submitted' : 'Pending', t: r ? new Date(r.submittedAt) : '' });
  });
  st.getColumn('t').numFmt = 'dd-mmm-yyyy hh:mm';
  st.getRow(1).font = { bold: true };

  const stamp = new Date().toISOString().slice(0, 10);
  res.set({
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': `attachment; filename="Branch_Printers_Review_${stamp}.xlsx"`,
  });
  await wb.xlsx.write(res);
  res.end();
});

app.listen(PORT, () => {
  console.log(`Branch Printers Review portal running on http://localhost:${PORT}`);
  if (generated) console.log(`Admin password (also saved in data/admin-password.txt): ${ADMIN_PASSWORD}`);
  else if (!process.env.ADMIN_PASSWORD) console.log('Admin password is stored in data/admin-password.txt');
});
