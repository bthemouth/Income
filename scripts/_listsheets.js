const fs = require('fs');
const XLSX = require('xlsx');
const srcFile = process.argv[2];
const raw = fs.readFileSync(srcFile, 'utf8');
const json = JSON.parse(raw);
const buf = Buffer.from(json.content, 'base64');
// save the xlsx for inspection
fs.writeFileSync('data/abril2026.xlsx', buf);
const wb = XLSX.read(buf, { type:'buffer' });
console.log('Sheet count:', wb.SheetNames.length);
console.log('Sheets:', JSON.stringify(wb.SheetNames));
