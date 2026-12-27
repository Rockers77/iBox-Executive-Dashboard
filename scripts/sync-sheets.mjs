#!/usr/bin/env node
/**
 * Syncs Google Sheets ("Dashboard 2") into data/sheets.json for GitHub Pages.
 *
 * Modes (checked in order):
 *  1. --from-dir <dir>              Read pre-exported CSVs from a local directory.
 *  2. GOOGLE_SERVICE_ACCOUNT_JSON   Read private/shared Google Sheet via Sheets API v4 (zero deps).
 *  3. Public GViz CSV fallback      Read shared Google Sheet ("Anyone with the link can view").
 *
 * Only columns actually used by gas/Code.gs are retained (customer emails, phone numbers,
 * IMEIs, and card numbers are intentionally excluded from data/sheets.json).
 */
import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, '..');
const SPREADSHEET_ID = process.env.SPREADSHEET_ID || '1oOqQJw0H3hk3Za1bTrgevljFBx2BGJWWjJXVZfJzZJQ';
const OUT_FILE = path.join(ROOT, 'data', 'sheets.json');

const REQUIRED_TABS = ['Data Sales', 'Data Payment', 'Breakdown', 'Stock', 'Target', 'Staff'];
const OPTIONAL_TABS = ['Calendar Events', 'Target Pace Settings', 'Stock History'];

// Columns kept per tab (keeps data/sheets.json compact & excludes PII such as emails/phones/card numbers).
const KEEP_COLUMNS = {
  'Data Sales': [
    'Order Date', 'POS', 'ERO', 'Customer Name', 'Article Desc', 'Type 2', 'Brand',
    'Item Group', 'Item Group 2', 'item_group_desc', 'Cat Apple', 'Quantity', 'Price', 'Discount', 'SRP', 'Gross'
  ],
  'Data Payment': [
    'Transaction Date', 'POS Number / Order Number', 'PAYMENT', 'TYPE 2',
    'Main Issuer Desc.', 'Bank Name', 'Amount main Issuer', 'Customer Name', 'Promotion Name'
  ],
  'Stock': [
    'Material', 'Material description', 'Plant', 'Name 1', 'Unrestricted',
    'ATP Reservation/Unprocessed Sales', 'Actual Inventory', 'Base Unit of Measure',
    'Material Group', 'Material Group Desc.', 'MCH 1 Description', 'MCH 2 Description', 'Brand', 'Brand Name'
  ]
};

function parseCSV(text) {
  const rows = [];
  let row = [], field = '', inQuotes = false;
  const clean = text.replace(/^\uFEFF/, '');
  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (inQuotes) {
      if (ch === '"' && clean[i + 1] === '"') { field += '"'; i++; }
      else if (ch === '"') inQuotes = false;
      else field += ch;
    } else if (ch === '"') {
      inQuotes = true;
    } else if (ch === ',') {
      row.push(field); field = '';
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && clean[i + 1] === '\n') i++;
      row.push(field); rows.push(row); row = []; field = '';
    } else {
      field += ch;
    }
  }
  if (field.length > 0 || row.length > 0) { row.push(field); rows.push(row); }
  return rows;
}

function projectColumns(tabName, matrix) {
  const keep = KEEP_COLUMNS[tabName];
  if (!keep || !matrix.length) return matrix;
  const headers = matrix[0].map((h) => String(h || '').trim());
  const lower = headers.map((h) => h.toLowerCase());
  const indices = [];
  const outHeaders = [];
  for (const col of keep) {
    const idx = lower.indexOf(col.toLowerCase());
    if (idx !== -1) { indices.push(idx); outHeaders.push(headers[idx]); }
  }
  if (!indices.length) return matrix;
  const out = [outHeaders];
  for (let r = 1; r < matrix.length; r++) {
    const src = matrix[r];
    if (!src || src.every((v) => v === '' || v == null)) continue;
    out.push(indices.map((i) => (src[i] == null ? '' : src[i])));
  }
  return out;
}

function base64Url(input) {
  return Buffer.from(input).toString('base64').replace(/=/g, '').replace(/\+/g, '-').replace(/\//g, '_');
}

async function getServiceAccountToken(sa) {
  const now = Math.floor(Date.now() / 1000);
  const header = base64Url(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const claim = base64Url(JSON.stringify({
    iss: sa.client_email,
    scope: 'https://www.googleapis.com/auth/spreadsheets.readonly',
    aud: 'https://oauth2.googleapis.com/token',
    iat: now,
    exp: now + 3600
  }));
  const signer = crypto.createSign('RSA-SHA256');
  signer.update(`${header}.${claim}`);
  const signature = signer.sign(sa.private_key, 'base64').replace(/=/g, '').replace(/\+/g, '-').replace(/\//g, '_');
  const res = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer',
      assertion: `${header}.${claim}.${signature}`
    })
  });
  if (!res.ok) throw new Error(`OAuth token error (${res.status}): ${await res.text()}`);
  const json = await res.json();
  return json.access_token;
}

async function fetchViaSheetsApi(saJson) {
  const sa = JSON.parse(saJson);
  const token = await getServiceAccountToken(sa);
  const metaRes = await fetch(
    `https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}?fields=sheets.properties.title`,
    { headers: { Authorization: `Bearer ${token}` } }
  );
  if (!metaRes.ok) throw new Error(`Sheets metadata error (${metaRes.status}): ${await metaRes.text()}`);
  const meta = await metaRes.json();
  const available = new Set((meta.sheets || []).map((s) => s.properties.title));
  const tabsToRead = [...REQUIRED_TABS, ...OPTIONAL_TABS].filter((t) => available.has(t));
  const sheets = {};
  for (const tab of tabsToRead) {
    const range = encodeURIComponent(`'${tab}'`);
    const url = `https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${range}?valueRenderOption=FORMATTED_VALUE`;
    const r = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    if (!r.ok) throw new Error(`Failed reading tab "${tab}" (${r.status}): ${await r.text()}`);
    const body = await r.json();
    sheets[tab] = projectColumns(tab, body.values || []);
    console.log(`  ✓ ${tab}: ${sheets[tab].length} rows`);
  }
  return sheets;
}

// Exact sheet GIDs from "Dashboard 2" so we can use Google Sheets' native raw CSV export
// (export?format=csv&gid=...) which preserves every cell verbatim without GViz type inference.
const SHEET_GIDS = {
  'Data Sales': 0,
  'Data Payment': 1394249856,
  'Breakdown': 1180759227,
  'Stock': 1056443316,
  'Target': 1573388575,
  'Staff': 67353883
};

const REQUIRED_HEADERS = {
  'Data Sales': ['Order Date', 'Gross', 'SRP'],
  'Data Payment': ['Transaction Date', 'Amount main Issuer'],
  'Stock': ['Material']
};

function trimMatrix(matrix) {
  const cleaned = matrix.map((row) => {
    let end = row.length;
    while (end > 0 && (row[end - 1] === '' || row[end - 1] == null)) end--;
    return row.slice(0, end);
  });
  let lastNonEmpty = cleaned.length;
  while (lastNonEmpty > 0 && cleaned[lastNonEmpty - 1].length === 0) lastNonEmpty--;
  return cleaned.slice(0, lastNonEmpty);
}

function assertValidHeaders(tabName, matrix) {
  const needed = REQUIRED_HEADERS[tabName];
  if (!needed) return;
  const headers = (matrix[0] || []).map((h) => String(h || '').trim().toLowerCase());
  const missing = needed.filter((col) => !headers.includes(col.toLowerCase()));
  if (missing.length) {
    throw new Error(`Validasi gagal pada tab "${tabName}": header wajib hilang (${missing.join(', ')}).`);
  }
}

async function fetchViaPublicCsv() {
  const sheets = {};
  for (const tab of REQUIRED_TABS) {
    const gid = SHEET_GIDS[tab];
    const url = gid !== undefined
      ? `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/export?format=csv&gid=${gid}`
      : `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/gviz/tq?tqx=out:csv&headers=1&sheet=${encodeURIComponent(tab)}`;
    const r = await fetch(url, { redirect: 'follow' });
    const ct = r.headers.get('content-type') || '';
    const text = await r.text();
    if (!r.ok || ct.includes('text/html') || /^\s*<!doctype html/i.test(text)) {
      throw new Error(
        `Sheet "${tab}" tidak dapat diakses secara publik (HTTP ${r.status}). ` +
        'Tambahkan secret GOOGLE_SERVICE_ACCOUNT_JSON di GitHub Actions, atau atur akses Google Sheet ke "Anyone with the link (Viewer)".'
      );
    }
    const parsed = trimMatrix(parseCSV(text));
    const projected = projectColumns(tab, parsed);
    assertValidHeaders(tab, projected);
    sheets[tab] = projected;
    console.log(`  ✓ ${tab}: ${sheets[tab].length} rows`);
  }
  return sheets;
}

function readFromDir(dir) {
  const sheets = {};
  for (const tab of [...REQUIRED_TABS, ...OPTIONAL_TABS]) {
    const fp = path.join(dir, `${tab}.csv`);
    if (!fs.existsSync(fp)) {
      if (REQUIRED_TABS.includes(tab)) throw new Error(`Missing required CSV: ${fp}`);
      continue;
    }
    sheets[tab] = projectColumns(tab, parseCSV(fs.readFileSync(fp, 'utf8')));
    console.log(`  ✓ ${tab}: ${sheets[tab].length} rows`);
  }
  return sheets;
}

async function main() {
  const fromIdx = process.argv.indexOf('--from-dir');
  let sheets;
  let mode;
  if (fromIdx !== -1 && process.argv[fromIdx + 1]) {
    mode = 'local-csv';
    console.log(`Syncing from local CSV dir: ${process.argv[fromIdx + 1]}`);
    sheets = readFromDir(process.argv[fromIdx + 1]);
  } else if (process.env.GOOGLE_SERVICE_ACCOUNT_JSON) {
    mode = 'service-account';
    console.log('Syncing via Google Sheets API v4 (Service Account)…');
    sheets = await fetchViaSheetsApi(process.env.GOOGLE_SERVICE_ACCOUNT_JSON);
  } else {
    mode = 'public-csv';
    console.log('Syncing via public Google Sheets CSV endpoint…');
    sheets = await fetchViaPublicCsv();
  }

  fs.mkdirSync(path.dirname(OUT_FILE), { recursive: true });
  const payload = {
    spreadsheetId: SPREADSHEET_ID,
    syncedAt: new Date().toISOString(),
    syncMode: mode,
    sheets
  };
  fs.writeFileSync(OUT_FILE, JSON.stringify(payload));
  const kb = Math.round(fs.statSync(OUT_FILE).size / 1024);
  console.log(`Wrote ${path.relative(ROOT, OUT_FILE)} (${kb} KB)`);
}

main().catch((err) => {
  console.error('Sync failed:', err.message);
  process.exit(1);
});
