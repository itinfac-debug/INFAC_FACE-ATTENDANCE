const https = require('https');
const fs = require('fs');
const path = require('path');
const express = require('express');
const session = require('express-session');
const sqlite3 = require('sqlite3').verbose();
const bodyParser = require('body-parser');
const cookieParser = require('cookie-parser');
const XLSX = require('xlsx');
const multer = require('multer');

const app = express();
const DB_FILE = path.join(__dirname, 'attendance.db');
const UPLOAD_DIR = path.join(__dirname, 'uploads');
if (!fs.existsSync(UPLOAD_DIR)) fs.mkdirSync(UPLOAD_DIR);

const upload = multer({ dest: UPLOAD_DIR });
const db = new sqlite3.Database(DB_FILE);

db.serialize(() => {
  db.run(`CREATE TABLE IF NOT EXISTS employees(empId TEXT PRIMARY KEY, name TEXT, designation TEXT)`);
  db.run(`CREATE TABLE IF NOT EXISTS attendance(id INTEGER PRIMARY KEY AUTOINCREMENT, empId TEXT, date TEXT, inTime TEXT, outTime TEXT, inPhoto TEXT, outPhoto TEXT)`);
  db.run(`CREATE TABLE IF NOT EXISTS users(u TEXT PRIMARY KEY, p TEXT)`);
  db.get(`SELECT 1 FROM users WHERE u='admin'`, (e, r) => { if (!r) db.run(`INSERT INTO users VALUES('infap','Inf@2026')`) });
});

app.use(bodyParser.json({ limit: '5mb' }));
app.use(bodyParser.urlencoded({ extended: true, limit: '5mb' }));
app.use(cookieParser());
app.use(session({ secret: 'attn-secret-v78', resave: false, saveUninitialized: false, cookie: { secure: false }}));
app.use(express.static(path.join(__dirname, 'public')));
app.use('/uploads', express.static(UPLOAD_DIR));

const auth = (req, res, next) => req.session.u? next() : res.status(401).json({ ok: false });

app.get('/', (req,res)=> res.sendFile(path.join(__dirname,'public','index.html')));
app.get('/admin.html', auth, (req,res)=> res.sendFile(path.join(__dirname,'public','admin.html')));
app.get('/scan.html', (req,res)=> res.sendFile(path.join(__dirname,'public','scan.html')));

app.post('/api/login', (req, res) => {
  const { u, p } = req.body;
  db.get(`SELECT * FROM users WHERE u=? AND p=?`, [u, p], (e, r) => {
    if (r) { req.session.u = u; res.json({ ok: true }); } else res.json({ ok: false });
  });
});
app.get('/api/logout', (req, res) => req.session.destroy(() => res.redirect('/')));

// UPLOAD v7.8 - TRIMS HEADERS + SHOWS WHAT IT FOUND
app.post('/api/employees/upload', auth, upload.single('file'), (req, res) => {
  try {
    const wb = XLSX.readFile(req.file.path);
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '', raw: false });
    if(rows.length===0) return res.json({ ok: false, msg: 'Excel is empty' });
    
    const stmt = db.prepare(`INSERT OR REPLACE INTO employees(empId,name,designation) VALUES(?,?,?)`);
    let count = 0;
    rows.forEach(r => {
      const clean = {};
      Object.keys(r).forEach(k => clean[k.trim().toLowerCase()] = String(r[k]).trim());
      
      const empId = clean.empid || clean['employee id'];
      const name = clean.name || clean['employee name'] || clean['full name'];
      const dept = clean.dept || clean.department;
      if(empId && name) { stmt.run(empId, name, dept); count++; }
    });
    stmt.finalize();
    fs.unlinkSync(req.file.path);
    res.json({ ok: true, msg: `Uploaded ${count} rows. Check Employees List.` });
  } catch (err) { res.json({ ok: false, msg: err.message }); }
});

app.get('/api/employees', auth, (req, res) => {
  db.all(`SELECT * FROM employees ORDER BY empId`, [], (e, r) => res.json(r));
});

// AUTO IN/OUT Logic.
app.post('/api/attendance/auto', async (req, res) => {
  const { empId, photo } = req.body;
  const today = new Date().toISOString().slice(0, 10).split('-').reverse().join('-');
  const nowStr = new Date().toLocaleTimeString('en-GB', { hour12: false });

  db.get(`SELECT * FROM employees WHERE empId=?`, [empId], (e, emp) => {
    if (e ||!emp) return res.json({ ok: false, msg: 'Emp ID Not Found' });
    db.get(`SELECT * FROM attendance WHERE empId=? AND date=?`, [empId, today], (e, row) => {
      if(e) return res.json({ ok: false, msg: e.message });
      if (!row ||!row.inTime) {
        db.run(`INSERT INTO attendance(empId,date,inTime,inPhoto) VALUES(?,?,?,?)`, [empId, today, nowStr, photo], function(err){
          if(err) return res.json({ ok: false, msg: err.message });
          res.json({ ok: true, msg: `IN Marked ✅ ${emp.name}` });
        });
        return;
      }
      if (row.outTime) return res.json({ ok: false, msg: 'OUT already marked' });
      const inTime = new Date(`${today.split('-').reverse().join('-')}T${row.inTime}`);
      const diffMin = (new Date() - inTime) / 60000;
      if (diffMin < 30) return res.json({ ok: false, msg: `Wait ${Math.ceil(30 - diffMin)} min for OUT` });
      db.run(`UPDATE attendance SET outTime=?, outPhoto=? WHERE id=?`, [nowStr, photo, row.id], function(err){
        if(err) return res.json({ ok: false, msg: err.message });
        res.json({ ok: true, msg: `OUT Marked ✅ ${emp.name}` });
      });
    });
  });
});

// EXPORT - FIXED [IN] [OUT]
app.get('/api/export', auth, (req, res) => {
  const date = req.query.date;
  const sql = `SELECT a.empId as EmpID, e.name as Name, e.designation as Dept, a.date as Date, a.inTime as [IN], a.outTime as [OUT] FROM attendance a LEFT JOIN employees e ON e.empId=a.empId WHERE a.date=? ORDER BY a.id DESC`;
  db.all(sql, [date], (e, rows) => {
    if(e) return res.status(500).send('SQLITE_ERROR: '+e.message);
    if(!rows || rows.length===0) return res.status(404).send(`No attendance found for ${date}`);
    const wb = XLSX.utils.book_new(); 
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Attendance');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename=Attendance_${date}.xlsx`);
    res.send(XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' }));
  });
});

// EXPORT DATE RANGE - FIXED DD-MM-YYYY
app.get('/api/export-range', auth, (req, res) => {
  const from = req.query.from; // DD-MM-YYYY
  const to = req.query.to; // DD-MM-YYYY
  
  let sql;
  let params;
  if(from === to){
    // Same date = use = instead of BETWEEN
    sql = `SELECT a.empId as EmpID, e.name as Name, e.designation as Dept, a.date as Date, a.inTime as [IN], a.outTime as [OUT] FROM attendance a LEFT JOIN employees e ON e.empId=a.empId WHERE a.date=? ORDER BY a.id`;
    params = [from];
  } else {
    // Different dates = need YYYY-MM-DD for BETWEEN
    const fromDB = from.split('-').reverse().join('-');
    const toDB = to.split('-').reverse().join('-');
    sql = `SELECT a.empId as EmpID, e.name as Name, e.designation as Dept, a.date as Date, a.inTime as [IN], a.outTime as [OUT] FROM attendance a LEFT JOIN employees e ON e.empId=a.empId WHERE date(a.date, 'dd-MM-yyyy') BETWEEN date(?) AND date(?) ORDER BY a.date, a.id`;
    params = [fromDB, toDB];
  }

  db.all(sql, params, (e, rows) => {
    if(e) return res.status(500).send('SQLITE_ERROR: '+e.message);
    if(!rows || rows.length===0) return res.status(404).send(`No attendance found from ${req.query.from} to ${req.query.to}`);

    const wb = XLSX.utils.book_new(); 
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, 'Attendance');
    const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename=Attendance_${req.query.from}_to_${req.query.to}.xlsx`);
    res.send(buf);
  });
});

const options = { key: fs.readFileSync('key.pem'), cert: fs.readFileSync('cert.pem') };
https.createServer(options, app).listen(3000, '0.0.0.0', () => console.log('HTTPS Server on https://192.168.50.165:3000'));