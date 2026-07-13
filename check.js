const sqlite3 = require('sqlite3').verbose();
const db = new sqlite3.Database('./attendance.db');

db.all("SELECT date, empId, inTime, outTime FROM attendance ORDER BY date DESC LIMIT 10", [], (err, rows) => {
  if(err){console.error(err); return;}
  console.log("=== ATTENDANCE DATA IN DB ===");
  console.table(rows);
  if(rows.length===0) console.log("DB is EMPTY. No punches found.");
  db.close();
});