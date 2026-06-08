require('dotenv').config();
const express = require('express');
const path    = require('path');
const { google } = require('googleapis');
const { readWorkbook, parseWorkbook, parseConsultSheet } = require('./scripts/sync');

const app  = express();
const PORT = process.env.PORT || 3000;

const BASE    = process.env.SUPABASE_URL + '/rest/v1';
const HEADERS = {
  apikey:        process.env.SUPABASE_KEY,
  Authorization: `Bearer ${process.env.SUPABASE_KEY}`,
  'Content-Type': 'application/json',
};

const DRIVE_FOLDER_ID = process.env.GOOGLE_DRIVE_FOLDER_ID || '0AJNYbpl2UzDTUk9PVA';

const DOCTOR_RATES = {
  'Dr. Bernardo Caria':    { default: 0.35 },
  'Dr. Telmo Oliveira':    { default: 0.375 },
  'Dra Adriana Guimarães': { default: 0.35 },
  'Dra Vania':             { default: 0.40 },
  // Francisca: 35% até Abril 2026, 40% a partir de Maio 2026
  'Dra Francisca':         { default: 0.35, from: { '2026-05': 0.40 } },
  'Dr. Ricardo Melo':      { default: 0.35 },
  'Dra Andreia':           { default: 0.35 },
  'Dra Rita':              { default: 0.35 },
};

function getDoctorRate(medico, mesMes) {
  const cfg = DOCTOR_RATES[medico];
  if (!cfg) return null;
  const mesStr = mesMes.slice(0, 7); // YYYY-MM
  if (cfg.from) {
    for (const [fromMes, rate] of Object.entries(cfg.from).sort().reverse()) {
      if (mesStr >= fromMes) return rate;
    }
  }
  return cfg.default;
}

function calcPagamento(medico, mesMes, producao, lab) {
  const rate = getDoctorRate(medico, mesMes);
  if (rate === null) return null; // taxa desconhecida — não sobrescrever
  return Math.round((producao * rate - lab * 0.5) * 100) / 100;
}

const PT_MONTHS = ['','janeiro','fevereiro','março','abril','maio','junho',
                   'julho','agosto','setembro','outubro','novembro','dezembro'];

const PT_MONTHS_LOOKUP = {
  'janeiro':1,'fevereiro':2,'março':3,'abril':4,'maio':5,'junho':6,
  'julho':7,'agosto':8,'setembro':9,'outubro':10,'novembro':11,'dezembro':12,
};

function fileIdFromUrl(url) {
  const m = url.match(/\/d\/([a-zA-Z0-9_-]+)/);
  return m ? m[1] : url.trim(); // fallback: treat the input as a raw file ID
}

function mesFromFilename(name) {
  const lower = name.toLowerCase();
  const yearMatch = name.match(/\d{4}/);
  if (!yearMatch) return null;
  for (const [pt, num] of Object.entries(PT_MONTHS_LOOKUP)) {
    if (lower.includes(pt))
      return `${yearMatch[0]}-${String(num).padStart(2,'0')}`;
  }
  return null;
}

// shared sync logic used by both /api/sync and /api/import
async function runSync(fileId, mes) {
  const [year, month] = mes.split('-').map(Number);
  const mesMes    = `${year}-${String(month).padStart(2,'0')}-01`;
  const startDate = mesMes;
  const lastDay   = new Date(year, month, 0).getDate();
  const endDate   = `${year}-${String(month).padStart(2,'0')}-${String(lastDay).padStart(2,'0')}`;

  const buf          = await downloadDriveFileAsXlsx(fileId);
  const wb           = await readWorkbook(buf);
  const transactions = parseWorkbook(wb, mes);
  const consult      = parseConsultSheet(wb);

  if (!transactions.length) throw new Error('Nenhuma transacção encontrada no ficheiro');

  await sbDelete('clinica_transacoes', `?data=gte.${startDate}&data=lte.${endDate}`);
  await sbInsert('clinica_transacoes', transactions);

  const byDay = {};
  for (const t of transactions) {
    if (!byDay[t.data]) byDay[t.data] = { vendas: 0, producao: 0 };
    byDay[t.data].vendas   += t.valor_pago;
    byDay[t.data].producao += t.produzido;
  }
  await sbUpsert('clinica_metricas_diarias',
    Object.entries(byDay).map(([data, d]) => ({ data, vendas: d.vendas, producao: d.producao })),
    'data'
  );

  const byDoc = {};
  for (const t of transactions) {
    if (!byDoc[t.medico]) byDoc[t.medico] = { vendas: 0, producao: 0, lab: 0, dias: new Set() };
    byDoc[t.medico].vendas   += t.valor_pago;
    byDoc[t.medico].producao += t.produzido;
    byDoc[t.medico].lab      += t.laboratorio;
    if (t.produzido > 0) byDoc[t.medico].dias.add(t.data);
  }
  await sbUpsert('clinica_medico_mensal',
    Object.entries(byDoc).map(([medico, d]) => {
      const pag = calcPagamento(medico, mesMes, d.producao, d.lab);
      if (pag === null) console.warn(`  [WARN] Taxa desconhecida para "${medico}" — pagamento_medico a 0`);
      return {
        mes: mesMes, medico,
        vendas_total: d.vendas, producao_total: d.producao,
        laboratorio: d.lab, dias_producao: d.dias.size, dias_vendas: d.dias.size,
        pagamento_medico: pag ?? 0,
      };
    }),
    'mes,medico'
  );

  const totalVendas = transactions.reduce((s,t) => s+t.valor_pago, 0);
  const totalProd   = transactions.reduce((s,t) => s+t.produzido, 0);
  const totalLab    = transactions.reduce((s,t) => s+t.laboratorio, 0);
  const byTipo = {};
  for (const t of transactions)
    if (t.tipo_venda) byTipo[t.tipo_venda] = (byTipo[t.tipo_venda]||0) + t.valor_pago;

  const medicos    = await query('clinica_medico_mensal', `?mes=eq.${mesMes}`);
  const totalPagar = medicos.reduce((s,m) => s+(+(m.pagamento_medico)||0), 0);
  const pctFat     = totalProd > 0 ? totalPagar/totalProd*100 : 0;

  const consultRow = consult ? {
    consultas_agendadas:   consult.agendadas   ?? 0,
    consultas_realizadas:  consult.realizadas  ?? 0,
    consultas_desmarcadas: consult.desmarcadas ?? 0,
    consultas_anuladas:    consult.anuladas    ?? 0,
    faltas:                consult.faltas      ?? 0,
  } : {};

  await sbUpsert('clinica_resumo_mensal', [{
    mes: mesMes, vendas_total: totalVendas, producao_total: totalProd,
    pagamento_laboratorio: totalLab, total_pagar_dentistas: totalPagar, pct_faturacao: pctFat,
    tratamento_tratamento: byTipo['Tratamento a tratamento']||0,
    financiamento: byTipo['Financiamento']||0,
    prestacoes: byTipo['Prestação']||0,
    pronto_pagamento: byTipo['Pronto pagamento']||0,
    ...consultRow,
  }], 'mes');

  return { mes: mesMes, transactions: transactions.length, doctors: Object.keys(byDoc).length };
}

// ── Supabase helpers ─────────────────────────────────────────────────────────
async function query(table, qs = '') {
  const res = await fetch(`${BASE}/${table}${qs}`, { headers: HEADERS });
  if (!res.ok) throw new Error(`Supabase error on ${table}: ${await res.text()}`);
  return res.json();
}

async function sbDelete(table, qs) {
  const r = await fetch(`${BASE}/${table}${qs}`, { method: 'DELETE', headers: HEADERS });
  if (!r.ok) throw new Error(`DELETE ${table}: ${await r.text()}`);
}

async function sbInsert(table, rows) {
  const CHUNK = 500;
  for (let i = 0; i < rows.length; i += CHUNK) {
    const r = await fetch(`${BASE}/${table}`, {
      method: 'POST',
      headers: { ...HEADERS, Prefer: 'return=minimal' },
      body: JSON.stringify(rows.slice(i, i + CHUNK)),
    });
    if (!r.ok) throw new Error(`INSERT ${table}: ${await r.text()}`);
  }
}

async function sbUpsert(table, rows, onConflict) {
  if (!rows.length) return;
  const r = await fetch(`${BASE}/${table}?on_conflict=${onConflict}`, {
    method: 'POST',
    headers: { ...HEADERS, Prefer: 'resolution=merge-duplicates,return=minimal' },
    body: JSON.stringify(rows),
  });
  if (!r.ok) throw new Error(`UPSERT ${table}: ${await r.text()}`);
}

// ── Google Drive helpers ──────────────────────────────────────────────────────
function getOAuth2Client() {
  const client = new google.auth.OAuth2(
    process.env.GOOGLE_CLIENT_ID,
    process.env.GOOGLE_CLIENT_SECRET,
    'http://localhost:3099/callback'
  );
  client.setCredentials({ refresh_token: process.env.GOOGLE_REFRESH_TOKEN });
  return client;
}

async function findDriveFile(year, month) {
  const monthPt = PT_MONTHS[month];
  const drive = google.drive({ version: 'v3', auth: getOAuth2Client() });
  const { data } = await drive.files.list({
    q: `'${DRIVE_FOLDER_ID}' in parents and name contains '${monthPt}' and name contains '${year}' and trashed = false`,
    fields: 'files(id, name, modifiedTime)',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true,
  });
  if (!data.files.length)
    throw new Error(`Ficheiro não encontrado para ${monthPt} ${year} na pasta Drive`);
  return data.files[0];
}

async function downloadDriveFileAsXlsx(fileId) {
  const drive = google.drive({ version: 'v3', auth: getOAuth2Client() });
  const res = await drive.files.export(
    { fileId, mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' },
    { responseType: 'arraybuffer' }
  );
  return Buffer.from(res.data);
}

app.use(express.static(path.join(__dirname, 'public')));

app.get('/', (req, res) => res.sendFile(path.join(__dirname, 'public', 'dashboard.html')));

// GET /api/months
app.get('/api/months', async (req, res) => {
  try {
    const data = await query('clinica_resumo_mensal', '?select=mes&order=mes.desc');
    res.json(data);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// GET /api/dashboard?mes=2026-04-01
app.get('/api/dashboard', async (req, res) => {
  const { mes } = req.query;
  if (!mes) return res.status(400).json({ error: 'mes parameter required (YYYY-MM-DD)' });

  try {
    const [sy, sm] = mes.split('-').map(Number);
    const start    = mes;
    const lastDay  = new Date(sy, sm, 0).getDate();
    const end      = `${sy}-${String(sm).padStart(2,'0')}-${String(lastDay).padStart(2,'0')}`;

    const [resumoArr, diario, medicos, transacoes] = await Promise.all([
      query('clinica_resumo_mensal',    `?mes=eq.${mes}&limit=1`),
      query('clinica_metricas_diarias', `?data=gte.${start}&data=lte.${end}&order=data.asc`),
      query('clinica_medico_mensal',    `?mes=eq.${mes}&order=producao_total.desc`),
      query('clinica_transacoes',       `?data=gte.${start}&data=lte.${end}&select=medico,valor_pago,produzido,laboratorio`),
    ]);

    if (!resumoArr || resumoArr.length === 0)
      return res.status(404).json({ error: 'No data for this month' });

    // Aggregate patient counts + lab per doctor from transaction rows
    const docStats = {};
    for (const t of transacoes) {
      if (!docStats[t.medico]) docStats[t.medico] = { pacientes: 0, lab: 0 };
      docStats[t.medico].pacientes++;
      docStats[t.medico].lab += +(t.laboratorio || 0);
    }

    // Merge into medicos array
    const medicosEnriched = medicos.map(m => ({
      ...m,
      pacientes:   (docStats[m.medico] || {}).pacientes || 0,
      lab_txn:     (docStats[m.medico] || {}).lab       || 0,
    }));

    res.json({ resumo: resumoArr[0], diario, medicos: medicosEnriched });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

function driveConfigured() {
  return process.env.GOOGLE_CLIENT_ID && process.env.GOOGLE_REFRESH_TOKEN;
}

// POST /api/sync?mes=2026-04  — re-sync a month already in the DB
app.post('/api/sync', async (req, res) => {
  const { mes } = req.query;
  if (!mes || !/^\d{4}-\d{2}$/.test(mes))
    return res.status(400).json({ error: 'mes required (YYYY-MM)' });
  if (!driveConfigured())
    return res.status(503).json({ error: 'Google Drive não configurado' });
  try {
    const [year, month] = mes.split('-').map(Number);
    console.log(`[sync] A procurar ${PT_MONTHS[month]} ${year}…`);
    const file   = await findDriveFile(year, month);
    console.log(`[sync] Encontrado: ${file.name}`);
    const result = await runSync(file.id, mes);
    res.json({ ok: true, file: file.name, ...result });
  } catch (err) {
    console.error('[sync] Erro:', err.message);
    res.status(500).json({ error: err.message });
  }
});

// POST /api/import?url=<drive-url>  — import any month by Drive link
app.post('/api/import', async (req, res) => {
  const { url } = req.query;
  if (!url) return res.status(400).json({ error: 'url required' });
  if (!driveConfigured())
    return res.status(503).json({ error: 'Google Drive não configurado' });
  try {
    const fileId = fileIdFromUrl(url);
    const drive  = google.drive({ version: 'v3', auth: getOAuth2Client() });
    const { data: meta } = await drive.files.get({ fileId, fields: 'id,name', supportsAllDrives: true });
    const mes = mesFromFilename(meta.name);
    if (!mes) return res.status(422).json({ error: `Não foi possível detectar o mês no nome: "${meta.name}"` });
    console.log(`[import] ${meta.name} → ${mes}`);
    const result = await runSync(fileId, mes);
    res.json({ ok: true, file: meta.name, ...result });
  } catch (err) {
    console.error('[import] Erro:', err.message);
    res.status(500).json({ error: err.message });
  }
});

// GET /api/yearly?ano=2026
app.get('/api/yearly', async (req, res) => {
  const { ano } = req.query;
  if (!ano || !/^\d{4}$/.test(ano))
    return res.status(400).json({ error: 'ano required (YYYY)' });
  try {
    const start = `${ano}-01-01`;
    const end   = `${ano}-12-31`;
    const [resumos, medicos, txns] = await Promise.all([
      query('clinica_resumo_mensal', `?mes=gte.${start}&mes=lte.${end}&order=mes.asc`),
      query('clinica_medico_mensal', `?mes=gte.${start}&mes=lte.${end}&order=mes.asc`),
      query('clinica_transacoes',    `?data=gte.${start}&data=lte.${end}&select=medico`),
    ]);
    const pacByDoc = {};
    for (const t of txns) pacByDoc[t.medico] = (pacByDoc[t.medico] || 0) + 1;
    const medicosEnriched = medicos.map(m => ({ ...m, pacientes: pacByDoc[m.medico] || 0 }));
    res.json({ resumos, medicos: medicosEnriched });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/config', (req, res) => {
  res.json({ expensesUrl: process.env.EXPENSES_URL || 'http://localhost:3000' });
});

app.listen(PORT, () => {
  console.log(`Dashboard → http://localhost:${PORT}`);
});
