const fs   = require('fs');
const XLSX = require('xlsx');

const srcFile = process.argv[2] || 'data/abril2026.xlsx';
const buf = fs.readFileSync(srcFile);
const wb  = XLSX.read(buf, { type: 'buffer', cellDates: true });

console.log('Sheets:', wb.SheetNames.join(', '), '\n');

// Inspect first day sheet
const daySheet = wb.SheetNames.find(n => /^Dia\s+1$/i.test(n));
if (!daySheet) { console.log('No "Dia 1" sheet found'); process.exit(1); }

const ws   = wb.Sheets[daySheet];
const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

console.log(`=== ${daySheet} — rows 0–30 (header area) ===`);
for (let i = 0; i <= Math.min(30, rows.length - 1); i++) {
  const cells = rows[i];
  if (!cells) continue;
  // Only print rows with at least one non-null value
  const vals = cells.slice(0, 15).map(v => v === null ? '·' : String(v).slice(0, 20));
  if (vals.some(v => v !== '·')) console.log(`  row ${String(i).padStart(2)}: [${vals.join(' | ')}]`);
}

console.log('\n=== Patient rows (28–58), first block (cols 0–9) ===');
for (let i = 28; i <= Math.min(58, rows.length - 1); i++) {
  const r = rows[i];
  if (!r) continue;
  const cols = r.slice(0, 10).map(v => v === null ? '·' : String(v).slice(0, 18));
  if (cols.some(v => v !== '·')) console.log(`  row ${i}: [${cols.join(' | ')}]`);
}

// Also look for non-day sheets (summary sheet)
const otherSheets = wb.SheetNames.filter(n => !/^Dia\s+\d+$/i.test(n));
console.log('\n=== Non-day sheets ===');
otherSheets.forEach(n => {
  const ws2  = wb.Sheets[n];
  const rows2 = XLSX.utils.sheet_to_json(ws2, { header: 1, defval: null });
  console.log(`\n  Sheet: "${n}" (${rows2.length} rows)`);
  for (let i = 0; i < Math.min(20, rows2.length); i++) {
    const cells = rows2[i];
    if (!cells) continue;
    const vals = cells.slice(0, 12).map(v => v === null ? '·' : String(v).slice(0, 20));
    if (vals.some(v => v !== '·')) console.log(`    row ${String(i).padStart(2)}: [${vals.join(' | ')}]`);
  }
});
