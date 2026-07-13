const express = require('express');
const session = require('express-session');
const sqlite3 = require('sqlite3').verbose();
const ExcelJS = require('exceljs');
const bodyParser = require('body-parser');
const multer = require('multer');
const XLSX = require('xlsx');

const app = express();
const PORT = 3000;
const ADMIN_PASSWORD = 'InFact@2026';
const COMPANY_START_HHMM = '08:30';
const COMPANY_END_HHMM = '17:00';
const MIN_WORK_MINS = 10;

app.use(bodyParser.json());
app.use(session({ secret: 'attendance_secret_2026', resave: false, saveUninitialized: false, cookie: { maxAge: 12*60*60*1000, httpOnly: true } }));

const db = new sqlite3.Database('./attendance.db');
db.run(`CREATE TABLE IF NOT EXISTS employees(empid TEXT PRIMARY KEY, name TEXT, dept TEXT)`);
db.run(`CREATE TABLE IF NOT EXISTS attendance(id INTEGER PRIMARY KEY AUTOINCREMENT, empid TEXT, name TEXT, dept TEXT, date TEXT, in_time TEXT, out_time TEXT, total_mins INTEGER, late_mins INTEGER, early_mins INTEGER, lat REAL, lon REAL)`);

app.get('/',(req,res)=>{
  res.send(`<!doctype html><html><head><meta name=viewport content='width=device-width,initial-scale=1'>
  <title>INFACT Attendance</title>
  <style>body{font-family:'Segoe UI',Arial;background:#000;margin:0;text-align:center;color:#fff;display:flex;align-items:center;justify-content:center;height:100vh;overflow:hidden}
.box{width:100%;max-width:800px;padding:40px} h1{color:#00ffff;font-size:56px;margin:0 0 30px;letter-spacing:2px}
  input{font-size:40px;padding:24px;width:100%;box-sizing:border-box;border-radius:16px;border:4px solid #00ffff;background:#111;color:#00ff00;text-align:center;text-transform:uppercase;outline:none}
  #msg{font-size:36px;font-weight:bold;min-height:80px;margin-top:30px;padding:24px;border-radius:16px;transition:all 0.3s}
.in{background:#00aa00;color:#fff}.out{background:#0077ff;color:#fff}.err{background:#cc0000;color:#fff}.wait{background:#333;color:#aaa}.big{font-size:64px}</style></head><body>
  <div class=box><h1>📍 INFACT ATTENDANCE</h1><input id=empid placeholder='SCAN QR / BARCODE HERE' autofocus autocomplete="off"><div id=msg class=wait>Ready to Scan</div></div>
  <script>
  const empBox=document.getElementById('empid');const msgBox=document.getElementById('msg');let lastScan='';let userLat=null,userLon=null;
  navigator.geolocation.getCurrentPosition(p=>{userLat=p.coords.latitude;userLon=p.coords.longitude;},()=>{});
  function beep(){new Audio("data:audio/wav;base64,UklGRiQAAABXQVZFZm10IBAAAAABAAEAESsAAAB6AAACABAAZGF0YQAAAAA=").play();}
  function showMsg(text,type){msgBox.innerText=text;msgBox.className=type+' big';if(type==='in'||type==='out')beep();}
  function punch(id){id=id.toUpperCase().trim();if(!id||id===lastScan)return;lastScan=id;showMsg('PROCESSING...','wait');
  fetch('/api/punch',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({empid:id,lat:userLat,lon:userLon})})
.then(r=>r.json()).then(d=>{if(d.ok){showMsg(d.action==='IN'?'✅ IN: '+d.name+' '+d.time:'🔚 OUT: '+d.name+' '+d.time,d.action==='IN'?'in':'out');}
  else{showMsg('❌ '+(d.error||'Error'),'err');}setTimeout(()=>{empBox.value='';lastScan='';showMsg('Ready to Scan','wait');empBox.focus();},1500);})
.catch(()=>{showMsg('❌ NETWORK ERROR','err');setTimeout(()=>{empBox.value='';lastScan='';showMsg('Ready to Scan','wait');empBox.focus();},1500);});}
  empBox.addEventListener('keypress',e=>{if(e.key==='Enter'){punch(empBox.value);}});window.onload=()=>empBox.focus();document.body.onclick=()=>empBox.focus();
  </script></body></html>`);
});

app.get('/login',(req,res)=>{
  res.send(`<!doctype html><html><head><title>Admin Login</title><style>body{font-family:Arial;background:#000;color:#fff;display:flex;align-items:center;justify-content:center;height:100vh;margin:0}
.box{background:#111;padding:40px;border-radius:12px;text-align:center;width:300px;box-shadow:0 0 20px #00ffff44}input{font-size:18px;padding:12px;width:100%;margin:10px 0;border-radius:6px;border:0;background:#222;color:#0f0;text-align:center;outline:none}
button{font-size:18px;padding:12px;width:100%;border-radius:6px;border:0;background:#00ffff;color:#000;font-weight:bold;cursor:pointer}</style></head><body>
<div class=box><h1>🔐 Admin Login</h1><input id=pass type=password placeholder='PASSWORD: InFact@2026' autofocus><button onclick=login()>Login</button><p id=err style=color:red;margin-top:10px></p></div>
<script>function login(){fetch('/api/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({password:document.getElementById('pass').value})})
.then(r=>r.json()).then(d=>{if(d.ok)location.href='/admin';else document.getElementById('err').innerText='❌ Wrong Password';});}
document.getElementById('pass').addEventListener('keypress',e=>{if(e.key==='Enter')login();});</script></body></html>`);
});

// ========= 3. ADMIN PANEL WITH EMP LIST =========
// ========= 3. ADMIN PANEL WITH EMP LIST =========
app.get('/admin', (req,res)=>{
  if(req.session.role!== 'admin') return res.redirect('/login');
  res.send(`<!doctype html><html><head><meta name=viewport content='width=device-width,initial-scale=1'>
  <title>Admin - INFACT Attendance</title><style>body{font-family:Arial;background:#f2f2f2;padding:20px;margin:0}
.box{max-width:800px;margin:auto;background:#fff;padding:24px;border-radius:12px;box-shadow:0 2px 8px #0001}
  input,button{font-size:16px;padding:12px;margin:8px 0;width:100%;box-sizing:border-box;border-radius:6px;border:1px solid #ccc}
  button{background:#d00;color:#fff;border:0;font-weight:bold;cursor:pointer}button:hover{opacity:0.9}h1{margin-top:0}
  table{width:100%;border-collapse:collapse;margin-top:10px;font-size:14px}th,td{border:1px solid #ddd;padding:8px;text-align:left}th{background:#eee}</style></head><body>
  <div class=box><h1>Admin Panel</h1><button onclick="logout()">Logout</button>
  <h3>1. Upload Employees Excel</h3><p style="font-size:13px;color:#555;margin:0 0 10px">Columns must be: EmpID, Name, Dept</p>
  <input type=file id=file accept=.xlsx,.csv><button onclick=upload()>Upload Employees</button>
  <div id=empList></div>
  <h3>2. Export Attendance Report</h3><input type=date id=date><button onclick=exportDay()>Export Excel DD-MM-YYYY</button>
  <p id=msg style="font-weight:bold;margin-top:15px"></p></div>
  <script>
  function logout(){fetch('/api/logout',{method:'POST'}).then(()=>location.href='/');}
  function loadEmps(){fetch('/api/employees',{credentials:'include'}).then(r=>r.json()).then(d=>{
    if(d.ok){let html='<h3>Uploaded Employees: '+d.data.length+'</h3><table><tr><th>EmpID</th><th>Name</th><th>Dept</th></tr>';
    d.data.forEach(e=>{html+='<tr><td>'+e.empid+'</td><td>'+e.name+'</td><td>'+e.dept+'</td></tr>'});html+='</table>';document.getElementById('empList').innerHTML=html;}
  });}
  function upload(){const f=document.getElementById('file').files[0];if(!f)return alert('Select file');const fd=new FormData();fd.append('file',f);
  fetch('/api/upload',{method:'POST',body:fd}).then(r=>r.json()).then(d=>{document.getElementById('msg').innerText=d.ok?'✅ Uploaded: '+d.count+' Employees':'❌ Error: '+d.error;if(d.ok)loadEmps();});}
  async function exportDay(){const d=document.getElementById('date').value;if(!d)return alert('Pick date');
  document.getElementById('msg').innerText='Generating Excel...';
  const res=await fetch('/api/export?date='+d,{credentials:'include'});if(!res.ok){document.getElementById('msg').innerText='❌ Export Failed: Login again';return;}
  const blob=await res.blob();const url=URL.createObjectURL(blob);const a=document.createElement('a');a.href=url;a.download='Attendance_'+d+'.xlsx';document.body.appendChild(a);a.click();a.remove();URL.revokeObjectURL(url);
  document.getElementById('msg').innerText='✅ Downloaded';}
  window.onload=loadEmps;</script></body></html>`);
});

function toMins(hhmm){ const [h,m]=hhmm.split(':').map(Number); return h*60+m; }
function minsToHrs(mins){ return mins? (mins/60).toFixed(2) : ''; }

app.post('/api/punch',(req,res)=>{
  const id = (req.body.empid||'').trim().toUpperCase();
  const {lat, lon} = req.body;
  const now = new Date();
  const dateStr = now.toLocaleDateString('en-GB');
  const timeStr = now.toLocaleTimeString('en-GB', {hour12:false}).slice(0,5);
  const nowMins = toMins(timeStr);

  db.get('SELECT * FROM employees WHERE empid=?', [id], (err, emp)=>{
    if(err||!emp) return res.json({ok:false,error:'EmpID not found'});
    db.get('SELECT * FROM attendance WHERE empid=? AND date=? AND out_time IS NULL ORDER BY id DESC LIMIT 1', [id,dateStr], (e,row)=>{
      if(row){
        const inMins = toMins(row.in_time);
        const workedMins = nowMins - inMins;
        if(workedMins < MIN_WORK_MINS) return res.json({ok:false,error:`Cannot OUT. Min ${MIN_WORK_MINS} mins required.`});
        const endMins = toMins(COMPANY_END_HHMM);
        const earlyMins = Math.max(0, endMins - nowMins);
        db.run('UPDATE attendance SET out_time=?, total_mins=?, early_mins=?, lat=?, lon=? WHERE id=?', [timeStr, workedMins, earlyMins, lat, lon, row.id], (err2)=>{
          if(err2) return res.json({ok:false,error:err2.message});
          res.json({ok:true, action:'OUT', time:timeStr, name:emp.name});
        });
      } else {
        const startMins = toMins(COMPANY_START_HHMM);
        const lateMins = Math.max(0, nowMins - startMins);
        db.run('INSERT INTO attendance(empid,name,dept,date,in_time,late_mins,lat,lon) VALUES(?,?,?,?,?,?,?,?)',
          [id,emp.name,emp.dept,dateStr,timeStr,lateMins,lat,lon], (err3)=>{
          if(err3) return res.json({ok:false,error:err3.message});
          res.json({ok:true, action:'IN', time:timeStr, name:emp.name});
        });
      }
    });
  });
});

app.post('/api/login',(req,res)=>{
  if(req.body.password===ADMIN_PASSWORD){ req.session.role='admin'; res.json({ok:true}); }
  else { res.json({ok:false}); }
});
app.post('/api/logout',(req,res)=>{ req.session.destroy(()=>res.json({ok:true})); });

// ========= API EMP LIST =========
app.get('/api/employees',(req,res)=>{
  if(req.session.role!== 'admin') return res.status(401).json({ok:false});
  db.all('SELECT * FROM employees ORDER BY empid ASC',[],(err,rows)=>{
    if(err) return res.json({ok:false});
    res.json({ok:true,data:rows});
  });
});

const upload = multer({ storage: multer.memoryStorage() });
app.post('/api/upload', (req,res,next)=>{
  if(req.session.role!== 'admin') return res.status(401).json({ok:false,error:'Unauthorized'});
  next();
}, upload.single('file'), (req,res)=>{
  try{
    const wb=XLSX.read(req.file.buffer,{type:'buffer'});
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows=XLSX.utils.sheet_to_json(sheet, {defval:'', raw:false});

    if(rows.length===0) return res.json({ok:false,error:'Empty file or no data rows'});

    const stmt=db.prepare('INSERT OR REPLACE INTO employees(empid,name,dept) VALUES(?,?,?)');
    let count=0;
    rows.forEach(r=>{
      // FIX: Make headers case/space insensitive
      const get = (obj, keys) => {
        const k = Object.keys(obj).find(key => keys.includes(key.trim().toLowerCase()));
        return k? String(obj[k]).trim() : '';
      };
      const empid = get(r, ['empid','emp id']).toUpperCase();
      const name = get(r, ['name','employee name','emp name']);
      const dept = get(r, ['dept','department']);
      if(empid && name) { stmt.run(empid,name,dept); count++; }
    });
    stmt.finalize();
    res.json({ok:true,count:count});
  }catch(e){
    res.json({ok:false,error:e.message});
  }
});

app.get('/api/export', (req,res)=>{
  if(req.session.role!== 'admin') return res.status(403).send('Unauthorized');
  const date=req.query.date;
  if(!date) return res.status(400).send('Date required');
  const dateStr=new Date(date).toLocaleDateString('en-GB');
  const sheetName = 'Attendance_' + date.replaceAll('-','_');
  db.all(`SELECT a.*, COALESCE(e.name, a.name) as empname FROM attendance a LEFT JOIN employees e ON a.empid=e.empid WHERE a.date=? ORDER BY a.empid ASC`,[dateStr],async(err,rows)=>{
    if(err)return res.status(500).send('DB Error');
    const wb=new ExcelJS.Workbook();
    const ws=wb.addWorksheet(sheetName);
    ws.addRow(['EmpID','Name','Dept','Date','IN Time','OUT Time','Total Hrs','Late Mins','Early Going Mins','Lat','Lon']);
    rows.forEach(r=>{
      ws.addRow([r.empid,r.empname||'',r.dept,r.date,r.in_time,r.out_time||'Not OUT',minsToHrs(r.total_mins),r.late_mins||0,r.early_mins||0,r.lat||'',r.lon||'']);
    });
    styleSheet(ws);
    res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition',`attachment; filename=Attendance_${dateStr}.xlsx`);
    await wb.xlsx.write(res);
    res.end();
  });
});

function styleSheet(ws){
  ws.getRow(1).font={bold:true,color:{argb:'FFFFFFFF'},size:11};
  ws.getRow(1).fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF0000FF'}};
  ws.views=[{state:'frozen',ySplit:1}];
  ws.columns.forEach(col=>{col.width=15});
  ws.getRow(1).height=20;
}

app.listen(PORT,'0.0.0.0',()=>console.log(`INFACT Attendance running on http://0.0.0.0:${PORT}`));