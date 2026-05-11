require('dotenv').config({ path: require('path').join(__dirname, '..', '.env') });
const fs      = require('fs');
const ExcelJS = require('exceljs');

// ─── SUPABASE ────────────────────────────────────────────────────────────────
const BASE    = process.env.SUPABASE_URL + '/rest/v1';
const HEADERS = {
  apikey:        process.env.SUPABASE_KEY,
  Authorization: `Bearer ${process.env.SUPABASE_KEY}`,
  'Content-Type': 'application/json',
  Prefer:        'return=minimal',
};

async function sbDelete(table, qs) {
  const r = await fetch(`${BASE}/${table}${qs}`, { method: 'DELETE', headers: HEADERS });
  if (!r.ok) throw new Error(`DELETE ${table}: ${await r.text()}`);
}

async function sbInsert(table, rows) {
  const CHUNK = 500;
  for (let i = 0; i < rows.length; i += CHUNK) {
    const r = await fetch(`${BASE}/${table}`, {
      method: 'POST',
      headers: HEADERS,
      body: JSON.stringify(rows.slice(i, i + CHUNK)),
    });
    if (!r.ok) throw new Error(`INSERT ${table}: ${await r.text()}`);
    process.stdout.write(`  ${Math.min(i + CHUNK, rows.length)}/${rows.length} rows\r`);
  }
  process.stdout.write('\n');
}

// ─── SPREADSHEET CONSTANTS ───────────────────────────────────────────────────
const DOC_OFFSETS     = [1, 11, 21, 31, 41, 51, 61, 71, 81, 91];
const HAS_LAB_OFFSETS = new Set([1, 11, 21, 31, 41, 51, 61]);

const DOCTOR_NAME_ROW = 26; // 0-indexed (row 27 in spreadsheet)
const PATIENT_START   = 28; // 0-indexed (row 29)
const PATIENT_END     = 58; // 0-indexed (row 59)

const DOCTOR_MAP = {
  'Dr. Bernardo':          'Dr. Bernardo Caria',
  'Dr Bernardo':           'Dr. Bernardo Caria',
  'Bernardo':              'Dr. Bernardo Caria',
  'Dra Vânia':             'Dra Vania',
  'Dra. Vânia':            'Dra Vania',
  'Vânia':                 'Dra Vania',
  'Vania':                 'Dra Vania',
  'Dra Adriana':           'Dra Adriana Guimarães',
  'Dra. Adriana':          'Dra Adriana Guimarães',
  'Adriana':               'Dra Adriana Guimarães',
  'Adriana Guimarães':     'Dra Adriana Guimarães',
  'Dr. Telmo':             'Dr. Telmo Oliveira',
  'Dr Telmo':              'Dr. Telmo Oliveira',
  'Telmo':                 'Dr. Telmo Oliveira',
  'Dr. Telmo Oliveira':    'Dr. Telmo Oliveira',
  'Dr. Ricardo':           'Dr. Ricardo Melo',
  'Dr Ricardo':            'Dr. Ricardo Melo',
  'Ricardo':               'Dr. Ricardo Melo',
  'Dr. Ricardo Melo':      'Dr. Ricardo Melo',
  'Dra Francisca':         'Dra Francisca',
  'Dra. Francisca':        'Dra Francisca',
  'Francisca':             'Dra Francisca',
  'Dra Andreia':           'Dra Andreia',
  'Dra. Andreia':          'Dra Andreia',
  'Andreia':               'Dra Andreia',
  'Dra Rita':              'Dra Rita',
  'Dra. Rita':             'Dra Rita',
  'Rita':                  'Dra Rita',
};

const STOP_WORDS  = ['verificado', 'total recebido', 'total'];
const _warnedDocs = new Set();

// ─── HELPERS ─────────────────────────────────────────────────────────────────
function normDoc(raw) {
  if (!raw) return null;
  const s = String(raw).trim();
  if (DOCTOR_MAP[s]) return DOCTOR_MAP[s];
  if (!_warnedDocs.has(s)) {
    console.warn(`  [WARN] Unknown doctor name: "${s}" — add to DOCTOR_MAP`);
    _warnedDocs.add(s);
  }
  return s;
}

function toNum(v) {
  if (v === null || v === undefined || v === '') return 0;
  const n = typeof v === 'number' ? v : parseFloat(String(v).replace(',', '.'));
  return isNaN(n) ? 0 : n;
}

function isStop(v) {
  if (!v) return false;
  const s = String(v).toLowerCase().trim();
  return STOP_WORDS.some(w => s.startsWith(w));
}

function str(v) {
  return v !== null && v !== undefined && String(v).trim() !== '' ? String(v).trim() : null;
}

// ─── EXCELJS → 2D ARRAY ──────────────────────────────────────────────────────
const MAX_COLS = 100; // 10 doctor blocks × 10 cols each

function cellVal(raw) {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'object' && 'result' in raw) return raw.result ?? null;
  if (typeof raw === 'object' && 'richText' in raw) return raw.richText.map(r => r.text).join('');
  return raw;
}

function sheetToMatrix(ws) {
  const matrix = [];
  ws.eachRow({ includeEmpty: true }, (row, rowNum) => {
    while (matrix.length < rowNum - 1) matrix.push(new Array(MAX_COLS).fill(null));
    const data = new Array(MAX_COLS).fill(null);
    for (let c = 1; c <= MAX_COLS; c++) {
      data[c - 1] = cellVal(row.getCell(c).value);
    }
    matrix.push(data);
  });
  return matrix;
}

// ─── READ WORKBOOK ────────────────────────────────────────────────────────────
async function readWorkbook(buf) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  return wb;
}

// ─── PARSE CONSULTATION SUMMARY SHEET ────────────────────────────────────────
// Sheet: "RESUMO MENSAL CONSULTAS"
// Structure: row 4 has headers (two AGENDADAS groups — first is Novos Planos, second is Consultas)
//            rows 6+ have daily data with date in col B
// Consultas columns (H-L, 0-indexed 7-11): Agendadas, Realizadas, Desmarcadas, Anuladas, Faltou
function parseConsultSheet(wb) {
  const sheet = wb.worksheets.find(ws =>
    ws.name.toUpperCase().includes('RESUMO MENSAL CONSULTAS')
  );

  if (!sheet) {
    const names = wb.worksheets.map(ws => ws.name).join(', ');
    console.log(`[consult] Sheet "RESUMO MENSAL CONSULTAS" not found. Sheets: ${names}`);
    return null;
  }

  console.log(`[consult] Parsing sheet: "${sheet.name}"`);
  const rows = sheetToMatrix(sheet);

  // Find the header row: look for row with two "AGENDADAS" cells
  let colAg = -1, colReal = -1, colDesm = -1, colAn = -1, colFalt = -1;

  for (let r = 0; r < Math.min(10, rows.length); r++) {
    const row = rows[r];
    let agCount = 0;
    for (let c = 0; c < row.length; c++) {
      if (!row[c]) continue;
      const s = String(row[c]).toUpperCase().trim();
      if (s === 'AGENDADAS') {
        agCount++;
        if (agCount === 2) {
          // Second AGENDADAS = start of CONSULTAS section
          colAg   = c;
          colReal = c + 1;
          colDesm = c + 2;
          colAn   = c + 3;
          colFalt = c + 4;
          break;
        }
      }
    }
    if (colAg >= 0) break;
  }

  if (colAg < 0) {
    console.log('[consult] Could not locate CONSULTAS header columns');
    return null;
  }

  console.log(`[consult] Consultas cols → ag:${colAg} real:${colReal} desm:${colDesm} an:${colAn} falt:${colFalt}`);

  // Sum daily rows — a row is a data row if col B (index 1) is non-empty
  const result = { agendadas: 0, realizadas: 0, desmarcadas: 0, anuladas: 0, faltas: 0 };

  for (let r = 5; r < rows.length; r++) {
    const row = rows[r];
    if (!row || !row[1] || String(row[1]).trim() === '') continue;
    result.agendadas   += toNum(row[colAg]);
    result.realizadas  += toNum(row[colReal]);
    result.desmarcadas += toNum(row[colDesm]);
    result.anuladas    += toNum(row[colAn]);
    result.faltas      += toNum(row[colFalt]);
  }

  console.log(`  → ag:${result.agendadas} real:${result.realizadas} desm:${result.desmarcadas} an:${result.anuladas} falt:${result.faltas}`);
  return result;
}

// ─── PARSE ───────────────────────────────────────────────────────────────────
function parseDaySheet(ws, dateStr) {
  const rows = sheetToMatrix(ws);
if (rows.length <= DOCTOR_NAME_ROW) return [];

  const nameRow = rows[DOCTOR_NAME_ROW];
  const txns    = [];

  for (const offset of DOC_OFFSETS) {
    const rawName = nameRow[offset];
    if (!rawName || String(rawName).trim() === '') continue;

    const medico = normDoc(rawName);
    const hasLab = HAS_LAB_OFFSETS.has(offset);

    for (let r = PATIENT_START; r <= PATIENT_END && r < rows.length; r++) {
      const row = rows[r];
      if (!row) continue;
      const paciente = row[offset];
      if (!paciente || String(paciente).trim() === '') continue;
      if (isStop(paciente)) break;

      const tratamento = str(row[offset + 1]);
      const valor_pago = toNum(row[offset + 2]);
      const produzido  = toNum(row[offset + 3]);

      let laboratorio, tipo_venda, tipo_faturacao, faturado, especialidade;

      if (hasLab) {
        laboratorio    = toNum(row[offset + 4]);
        tipo_venda     = str(row[offset + 5]);
        tipo_faturacao = str(row[offset + 6]);
        faturado       = row[offset + 7] ? String(row[offset + 7]).trim().toUpperCase() === 'S' : false;
        especialidade  = str(row[offset + 8]);
      } else {
        laboratorio    = 0;
        tipo_venda     = str(row[offset + 4]);
        tipo_faturacao = str(row[offset + 5]);
        faturado       = row[offset + 6] ? String(row[offset + 6]).trim().toUpperCase() === 'S' : false;
        especialidade  = str(row[offset + 7]);
      }

      txns.push({
        data: dateStr,
        medico,
        paciente: String(paciente).trim(),
        tratamento,
        valor_pago,
        produzido,
        laboratorio,
        tipo_venda,
        tipo_faturacao,
        faturado,
        especialidade,
      });
    }
  }

  return txns;
}

function parseWorkbook(wb, yearMonth) {
  const [year, month] = yearMonth.split('-').map(Number);
  const all       = [];
  const daySheets = wb.worksheets.filter(ws => /^Dia\s+\d+$/i.test(ws.name));

  console.log(`Processing ${daySheets.length} day sheets…`);

  for (const ws of daySheets) {
    const day     = parseInt(ws.name.match(/\d+/)[0], 10);
    const dateStr = `${year}-${String(month).padStart(2,'0')}-${String(day).padStart(2,'0')}`;
    const txns    = parseDaySheet(ws, dateStr);
    if (txns.length) console.log(`  ${ws.name}: ${txns.length} transactions`);
    all.push(...txns);
  }

  return all;
}

// ─── MAIN ────────────────────────────────────────────────────────────────────
async function main() {
  const [,, srcFile, yearMonth, flag] = process.argv;
  const dryRun = flag === '--dry';

  if (!srcFile || !yearMonth || !/^\d{4}-\d{2}$/.test(yearMonth)) {
    console.error('Usage: node scripts/sync.js <file.xlsx> <YYYY-MM> [--dry]');
    process.exit(1);
  }

  console.log(`\n=== Sync ${yearMonth}${dryRun ? ' (DRY RUN)' : ''} ===\n`);

  let buf;
  if (srcFile.endsWith('.xlsx') || srcFile.endsWith('.xls')) {
    buf = fs.readFileSync(srcFile);
  } else {
    const json = JSON.parse(fs.readFileSync(srcFile, 'utf8'));
    buf = Buffer.from(json.content, 'base64');
  }

  const wb = await readWorkbook(buf);
  console.log(`Sheets: ${wb.worksheets.map(ws => ws.name).join(', ')}\n`);

  const transactions = parseWorkbook(wb, yearMonth);

  const byDoc = {};
  for (const t of transactions) {
    if (!byDoc[t.medico]) byDoc[t.medico] = { count: 0, pago: 0, prod: 0, lab: 0 };
    byDoc[t.medico].count++;
    byDoc[t.medico].pago += t.valor_pago;
    byDoc[t.medico].prod += t.produzido;
    byDoc[t.medico].lab  += t.laboratorio;
  }

  console.log('\n─── Per-doctor totals ──────────────────────────────────────');
  for (const [doc, s] of Object.entries(byDoc)) {
    console.log(`  ${doc.padEnd(30)} patients=${s.count}  pago=€${s.pago.toFixed(0)}  prod=€${s.prod.toFixed(0)}  lab=€${s.lab.toFixed(0)}`);
  }
  const grandPago = transactions.reduce((s, t) => s + t.valor_pago, 0);
  const grandProd = transactions.reduce((s, t) => s + t.produzido, 0);
  const grandLab  = transactions.reduce((s, t) => s + t.laboratorio, 0);
  console.log(`  ${'TOTAL'.padEnd(30)} patients=${transactions.length}  pago=€${grandPago.toFixed(0)}  prod=€${grandProd.toFixed(0)}  lab=€${grandLab.toFixed(0)}`);
  console.log('────────────────────────────────────────────────────────────\n');

  if (dryRun) { console.log('Dry run — Supabase not touched.\n'); return; }
  if (!transactions.length) { console.log('No transactions. Aborting.\n'); process.exit(0); }

  const [year, month] = yearMonth.split('-').map(Number);
  const startDate = `${year}-${String(month).padStart(2,'0')}-01`;
  const lastDay   = new Date(year, month, 0).getDate();
  const endDate   = `${year}-${String(month).padStart(2,'0')}-${String(lastDay).padStart(2,'0')}`;

  console.log(`Deleting existing rows for ${startDate}–${endDate}…`);
  await sbDelete('clinica_transacoes', `?data=gte.${startDate}&data=lte.${endDate}`);

  console.log(`Inserting ${transactions.length} transactions…`);
  await sbInsert('clinica_transacoes', transactions);

  console.log('Done.\n');
}

if (require.main === module) {
  main().catch(err => { console.error('ERROR:', err.message); process.exit(1); });
}

module.exports = { readWorkbook, parseWorkbook, parseConsultSheet };
