#!/usr/bin/env node
/**
 * Builds the static GitHub Pages bundle from gas/ source files:
 *  - assets/styles.css      (extracted from gas/Styles.html)
 *  - assets/gas-engine.js   (browser SpreadsheetApp shim + verbatim gas/Code.gs)
 *  - index.html             (compiled gas/Index.html with static serverCall bridge)
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, '..');
const GAS_DIR = path.join(ROOT, 'gas');

function readGas(name) {
  return fs.readFileSync(path.join(GAS_DIR, name), 'utf8');
}

// 1. Extract Styles.html -> assets/styles.css
const stylesRaw = readGas('Styles.html')
  .replace(/^\s*<style[^>]*>\s*/i, '')
  .replace(/\s*<\/style>\s*$/i, '');
fs.mkdirSync(path.join(ROOT, 'assets'), { recursive: true });
fs.writeFileSync(path.join(ROOT, 'assets', 'styles.css'), stylesRaw + '\n');

// 2. Build assets/gas-engine.js (browser shim + verbatim gas/Code.gs)
const codeGs = readGas('Code.gs');
const engineJs = `/* Auto-generated from gas/Code.gs by scripts/build-static.mjs */
(function (global) {
  'use strict';

  var SHEETS_DATA = null;
  var LOAD_PROMISE = null;
  var PHOTO_STORE_KEY = 'ibox_bi_static_photos_v1';

  function loadLocalPhotos() {
    try { return JSON.parse(localStorage.getItem(PHOTO_STORE_KEY) || '{}'); } catch (e) { return {}; }
  }
  function saveLocalPhoto(key, dataUrl) {
    try {
      var map = loadLocalPhotos();
      map[String(key || '').toLowerCase()] = dataUrl;
      localStorage.setItem(PHOTO_STORE_KEY, JSON.stringify(map));
    } catch (e) {}
  }

  function makeSheet(name, matrix) {
    var rows = Array.isArray(matrix) ? matrix : [];
    var maxCols = rows.reduce(function (m, r) { return Math.max(m, (r || []).length); }, 0);
    return {
      getName: function () { return name; },
      getLastRow: function () { return rows.length; },
      getLastColumn: function () { return maxCols; },
      getDataRange: function () {
        return {
          getValues: function () { return rows.map(function (r) { return r.slice(); }); },
          getDisplayValues: function () { return rows.map(function (r) { return r.map(function (v) { return v == null ? '' : String(v); }); }); }
        };
      },
      getRange: function (r, c, nr, nc) {
        var r0 = Math.max(0, (r || 1) - 1);
        var c0 = Math.max(0, (c || 1) - 1);
        var numR = nr || 1;
        var numC = nc || 1;
        return {
          getValues: function () {
            var out = [];
            for (var i = 0; i < numR; i++) {
              var src = rows[r0 + i] || [];
              var line = [];
              for (var j = 0; j < numC; j++) line.push(src[c0 + j] !== undefined ? src[c0 + j] : '');
              out.push(line);
            }
            return out;
          },
          setValue: function (val) {
            while (rows.length <= r0) rows.push([]);
            rows[r0][c0] = val;
          }
        };
      }
    };
  }

  // Minimal Google Apps Script runtime shim for static GitHub Pages execution
  var SpreadsheetApp = {
    openById: function () {
      var map = (SHEETS_DATA && SHEETS_DATA.sheets) || {};
      var lowerMap = {};
      Object.keys(map).forEach(function (k) { lowerMap[k.toLowerCase()] = k; });
      return {
        getSpreadsheetTimeZone: function () { return 'Asia/Makassar'; },
        getSheetByName: function (name) {
          if (!name) return null;
          var key = map[name] ? name : lowerMap[String(name).toLowerCase()];
          return key ? makeSheet(key, map[key]) : null;
        },
        getSheets: function () {
          return Object.keys(map).map(function (k) { return makeSheet(k, map[k]); });
        }
      };
    },
    flush: function () {}
  };

  var MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  var MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  function pad2(n) { return String(n).padStart(2, '0'); }

  var Utilities = {
    formatDate: function (date, tz, pattern) {
      var d = date instanceof Date ? date : new Date(date);
      if (isNaN(d.getTime())) return '';
      var Y = d.getFullYear(), M = d.getMonth(), D = d.getDate(), h = d.getHours(), m = d.getMinutes(), s = d.getSeconds();
      return String(pattern)
        .replace(/yyyy/g, String(Y))
        .replace(/MMMM/g, MONTHS_LONG[M])
        .replace(/MMM/g, MONTHS_SHORT[M])
        .replace(/MM/g, pad2(M + 1))
        .replace(/dd/g, pad2(D))
        .replace(/HH/g, pad2(h))
        .replace(/mm/g, pad2(m))
        .replace(/ss/g, pad2(s));
    },
    base64Decode: function () { return []; },
    base64Encode: function () { return ''; },
    newBlob: function (bytes, mime, name) { return { bytes: bytes, mime: mime, name: name }; }
  };

  var CacheService = {
    getScriptCache: function () {
      return { get: function () { return null; }, put: function () {} };
    }
  };
  var PropertiesService = {
    getScriptProperties: function () {
      return { getProperty: function () { return null; }, setProperty: function () {} };
    }
  };
  var DriveApp = {
    getFolderById: function () { throw new Error('Static mode'); },
    getFileById: function () { throw new Error('Static mode'); },
    Access: { ANYONE_WITH_LINK: 'ANYONE_WITH_LINK' },
    Permission: { VIEW: 'VIEW' }
  };
  var Session = {
    getActiveUser: function () { return { getEmail: function () { return ''; } }; }
  };
  var HtmlService = {
    createTemplateFromFile: function () { return {}; },
    createHtmlOutputFromFile: function () { return { getContent: function () { return ''; } }; },
    XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' }
  };

  /* ---- Begin verbatim gas/Code.gs ---- */
${codeGs}
  /* ---- End verbatim gas/Code.gs ---- */

  // Override photo resolution for browser static mode (uses lh3.googleusercontent.com + localStorage overrides)
  var origDrivePhotoToDataUrl_ = typeof drivePhotoToDataUrl_ === 'function' ? drivePhotoToDataUrl_ : null;
  function browserPhotoUrl_(value, nameOrNik) {
    var local = loadLocalPhotos();
    if (nameOrNik && local[String(nameOrNik).toLowerCase()]) return local[String(nameOrNik).toLowerCase()];
    var s = String(value || '').trim();
    if (!s) return '';
    if (/^data:image\\//i.test(s)) return s;
    var m = s.match(/\\/file\\/d\\/([a-zA-Z0-9_-]{20,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
    if (m) return 'https://lh3.googleusercontent.com/d/' + m[1] + '=w600';
    return s;
  }

  var LIVE_SPREADSHEET_ID = '1oOqQJw0H3hk3Za1bTrgevljFBx2BGJWWjJXVZfJzZJQ';
  var LIVE_TABS = [
    { name: 'Data Sales',   gid: 0,          headers: 1 },
    { name: 'Data Payment', gid: 1394249856, headers: 1 },
    { name: 'Breakdown',    gid: 1180759227, headers: 0 },
    { name: 'Stock',        gid: 1056443316, headers: 1 },
    { name: 'Target',       gid: 1573388575, headers: 1 },
    { name: 'Staff',        gid: 67353883,   headers: 1 }
  ];
  var gvizSeq = 0;

  function gvizCellValue(cell) {
    if (!cell) return '';
    var v = cell.v;
    if (v === undefined || v === null) return cell.f != null ? String(cell.f) : '';
    if (v instanceof Date && !isNaN(v.getTime())) {
      return v.getFullYear() + '-' + pad2(v.getMonth() + 1) + '-' + pad2(v.getDate());
    }
    if (typeof v === 'string') {
      var dm = v.match(/^Date\\((\\d+),(\\d+),(\\d+)/);
      if (dm) return dm[1] + '-' + pad2(Number(dm[2]) + 1) + '-' + pad2(Number(dm[3]));
      return v;
    }
    if (typeof v === 'number') return Number.isFinite(v) ? v : '';
    return cell.f != null ? String(cell.f) : String(v);
  }

  function trimMatrix(rows) {
    var cleaned = rows.map(function (row) {
      var end = row.length;
      while (end > 0 && (row[end - 1] === '' || row[end - 1] == null)) end--;
      return row.slice(0, end);
    });
    var last = cleaned.length;
    while (last > 0 && cleaned[last - 1].length === 0) last--;
    return cleaned.slice(0, last);
  }

  function fetchGvizTab(tab) {
    return new Promise(function (resolve, reject) {
      if (typeof document === 'undefined' || !document.head) {
        reject(new Error('DOM tidak tersedia untuk live sync.'));
        return;
      }
      var cbName = '__iboxGvizCb_' + (++gvizSeq) + '_' + Math.floor(Math.random() * 1e6);
      var script = document.createElement('script');
      var done = false;
      var timer = setTimeout(function () {
        if (done) return;
        done = true;
        cleanup();
        reject(new Error('Timeout membaca tab "' + tab.name + '" dari Google Sheets.'));
      }, 15000);

      function cleanup() {
        clearTimeout(timer);
        try { delete global[cbName]; } catch (e) { global[cbName] = undefined; }
        if (script && script.parentNode) script.parentNode.removeChild(script);
      }

      global[cbName] = function (resp) {
        if (done) return;
        done = true;
        cleanup();
        try {
          if (!resp || resp.status !== 'ok' || !resp.table) {
            throw new Error('Respon Google Sheets tidak valid pada tab "' + tab.name + '".');
          }
          var cols = resp.table.cols || [];
          var rows = resp.table.rows || [];
          var matrix = [];
          if (tab.headers === 1) {
            matrix.push(cols.map(function (c) { return c && c.label != null ? String(c.label).trim() : ''; }));
          }
          for (var r = 0; r < rows.length; r++) {
            var cells = (rows[r] && rows[r].c) || [];
            var line = [];
            for (var c = 0; c < cols.length; c++) {
              line.push(gvizCellValue(cells[c]));
            }
            matrix.push(line);
          }
          resolve(trimMatrix(matrix));
        } catch (err) {
          reject(err);
        }
      };

      script.async = true;
      script.onerror = function () {
        if (done) return;
        done = true;
        cleanup();
        reject(new Error('Gagal memuat tab "' + tab.name + '" secara langsung dari Google Sheets.'));
      };
      script.src =
        'https://docs.google.com/spreadsheets/d/' + LIVE_SPREADSHEET_ID +
        '/gviz/tq?tqx=' + encodeURIComponent('out:json;responseHandler:' + cbName) +
        '&gid=' + tab.gid +
        '&headers=' + tab.headers +
        '&_=' + Date.now();
      document.head.appendChild(script);
    });
  }

  function validateLiveSheets(sheets) {
    var checks = {
      'Data Sales': ['order date', 'gross', 'srp'],
      'Data Payment': ['transaction date', 'amount main issuer'],
      'Stock': ['material']
    };
    Object.keys(checks).forEach(function (tabName) {
      var matrix = sheets[tabName];
      if (!matrix || matrix.length < 2) throw new Error('Tab "' + tabName + '" kosong.');
      var headers = matrix[0].map(function (h) { return String(h || '').trim().toLowerCase(); });
      checks[tabName].forEach(function (req) {
        if (headers.indexOf(req) === -1) throw new Error('Header "' + req + '" tidak ditemukan di "' + tabName + '".');
      });
    });
    if (!sheets['Breakdown'] || sheets['Breakdown'].length < 10) {
      throw new Error('Tab "Breakdown" tidak lengkap.');
    }
    return sheets;
  }

  function fetchLiveSheets() {
    return Promise.all(LIVE_TABS.map(function (tab) {
      return fetchGvizTab(tab).then(function (matrix) { return { name: tab.name, matrix: matrix }; });
    })).then(function (results) {
      var sheets = {};
      results.forEach(function (item) { sheets[item.name] = item.matrix; });
      validateLiveSheets(sheets);
      return {
        spreadsheetId: LIVE_SPREADSHEET_ID,
        syncedAt: new Date().toISOString(),
        syncMode: 'live-sheets',
        sheets: sheets
      };
    });
  }

  function fetchSnapshotSheets() {
    return fetch('./data/sheets.json?t=' + Date.now(), { cache: 'no-store' })
      .then(function (r) {
        if (!r.ok) throw new Error('Gagal memuat data/sheets.json (HTTP ' + r.status + ').');
        return r.json();
      })
      .then(function (json) {
        json.syncMode = json.syncMode || 'snapshot';
        return json;
      });
  }

  function ensureLoaded(force) {
    if (SHEETS_DATA && !force) return Promise.resolve(SHEETS_DATA);
    if (LOAD_PROMISE && !force) return LOAD_PROMISE;
    var hasDom = typeof document !== 'undefined' && !!document.head;
    var loader = hasDom
      ? fetchLiveSheets().catch(function (err) {
          console.warn('[iBox BI] Live Google Sheets fallback ke snapshot:', err && err.message ? err.message : err);
          return fetchSnapshotSheets();
        })
      : fetchSnapshotSheets();
    LOAD_PROMISE = loader
      .then(function (json) {
        SHEETS_DATA = json;
        return json;
      })
      .finally(function () { LOAD_PROMISE = null; });
    return LOAD_PROMISE;
  }

  var API = {
    getAppConfig: function () {
      var res = getAppConfig();
      if (res && SHEETS_DATA) {
        if (SHEETS_DATA.syncedAt) res.syncedAt = SHEETS_DATA.syncedAt;
        res.syncMode = SHEETS_DATA.syncMode || 'snapshot';
      }
      return res;
    },
    getDashboardData: function (f) {
      var res = getDashboardData(f);
      if (res && SHEETS_DATA) {
        if (SHEETS_DATA.syncedAt) res.lastUpdated = SHEETS_DATA.syncedAt;
        res.syncMode = SHEETS_DATA.syncMode || 'snapshot';
      }
      return res;
    },
    getStaffData: function (f) {
      var res = getStaffData(f);
      if (res && Array.isArray(res.data)) {
        res.data.forEach(function (p) {
          var resolved = browserPhotoUrl_(p.photoUrl, p.nik) || browserPhotoUrl_(p.photoUrl, p.name);
          p.photoUrl = resolved;
          p.photoAvailable = !!resolved;
        });
      }
      return res;
    },
    getStaffDetail: getStaffDetail,
    getBreakdownData: getBreakdownData,
    getPaymentData: getPaymentData,
    getStockData: getStockData,
    getTargetData: getTargetData,
    getAboutData: function () {
      var res = getAboutData();
      if (res && res.profile) {
        res.profile.photoUrl = browserPhotoUrl_(res.profile.photoUrl, 'fadlan');
      }
      return res;
    },
    searchDashboard: searchDashboard,
    uploadStaffPhoto: function (payload) {
      if (!payload || !payload.dataUrl) return { ok: false, error: 'Foto tidak valid.' };
      if (payload.nik) saveLocalPhoto(payload.nik, payload.dataUrl);
      if (payload.name) saveLocalPhoto(payload.name, payload.dataUrl);
      return {
        ok: true,
        name: payload.name,
        photoUrl: payload.dataUrl,
        sharingEnabled: true,
        message: 'Foto disimpan di browser (mode GitHub Pages). Untuk simpan permanen ke Google Drive, unggah lewat versi Apps Script.'
      };
    }
  };

  global.__IBOX_STATIC_ENGINE__ = {
    reload: function () { return ensureLoaded(true); },
    getSyncMode: function () { return (SHEETS_DATA && SHEETS_DATA.syncMode) || 'snapshot'; },
    call: function (name, args) {
      return ensureLoaded(false).then(function () {
        if (!API[name]) throw new Error('Endpoint tidak ditemukan: ' + name);
        return API[name].apply(null, args || []);
      });
    }
  };
})(window);
`;
fs.writeFileSync(path.join(ROOT, 'assets', 'gas-engine.js'), engineJs);

const cssHash = crypto.createHash('sha256').update(stylesRaw).digest('hex').slice(0, 8);
const jsHash = crypto.createHash('sha256').update(engineJs).digest('hex').slice(0, 8);

// 3. Compile gas/Index.html -> root index.html
let html = readGas('Index.html');
html = html.replace(/<base target="_top">\s*/i, '');
html = html.replace(/<\?!=\s*include\('Styles'\);\s*\?>/i, `<link rel="stylesheet" href="./assets/styles.css?v=${cssHash}">`);
html = html.replace(/<\?!=\s*include\('([^']+)'\);\s*\?>/g, (_, name) => {
  if (name === 'Scripts') {
    let scriptContent = readGas('Scripts.html');
    // Bridge serverCall() to __IBOX_STATIC_ENGINE__ when running outside Google Apps Script
    scriptContent = scriptContent.replace(
      /if\s*\(typeof google === 'undefined' \|\| !google\.script \|\| !google\.script\.run\)\s*\{[\s\S]*?return;\s*\}/,
      `if (typeof google === 'undefined' || !google.script || !google.script.run) {
        if (window.__IBOX_STATIC_ENGINE__) {
          window.__IBOX_STATIC_ENGINE__.call(name, args).then(resolve, reject);
          return;
        }
        reject(new Error('Data engine tidak tersedia.'));
        return;
      }`
    );
    // Live-sync directly from Google Sheets when clicking the Refresh button in static mode
    scriptContent = scriptContent.replace(
      /\$\('refreshButton'\)\.addEventListener\('click',\s*\(\)\s*=>\s*\{[\s\S]*?else loadDashboard\(true\);\s*\}\);/,
      `$('refreshButton').addEventListener('click', async () => {
      if (typeof google === 'undefined' && window.__IBOX_STATIC_ENGINE__) {
        setRefreshing(true);
        let syncInfo = null;
        try {
          syncInfo = await window.__IBOX_STATIC_ENGINE__.reload();
          if (state.page === 'payment') await loadPayment(state.paymentPage);
          else if (state.page === 'staff') await loadStaff();
          else if (state.page === 'breakdown') await loadBreakdown();
          else if (state.page === 'stock') await loadStock(state.stockPage);
          else if (state.page === 'targets') await loadTarget();
          else if (state.page === 'about') await loadAbout();
          else await loadDashboard(false);
          if (syncInfo && syncInfo.syncMode === 'live-sheets') {
            toast('Data live berhasil diperbarui langsung dari Google Sheets.');
          } else {
            toast('Data diperbarui dari snapshot terakhir.');
          }
        } catch (err) {
          toast((err && err.message) || 'Gagal memperbarui data.', 'error');
        } finally {
          setRefreshing(false);
        }
        return;
      }
      if (state.page === 'payment') loadPayment(state.paymentPage);
      else if (state.page === 'staff') loadStaff();
      else if (state.page === 'breakdown') loadBreakdown();
      else if (state.page === 'stock') loadStock(state.stockPage);
      else if (state.page === 'targets') loadTarget();
      else if (state.page === 'about') loadAbout();
      else loadDashboard(true);
    });`
    );
    // Show "Live Sheets" badge in sourceStatus when running live in static mode
    scriptContent = scriptContent.replace(
      /\$\('sourceStatus'\)\.textContent = 'Connected · ' \+ formatNumber\(data\.source\.salesRowsRead\) \+ ' sales rows';/,
      `const modePrefix = (window.__IBOX_STATIC_ENGINE__ && window.__IBOX_STATIC_ENGINE__.getSyncMode() === 'live-sheets') ? 'Live Sheets · ' : 'Connected · ';
    $('sourceStatus').textContent = modePrefix + formatNumber(data.source.salesRowsRead) + ' sales rows';`
    );
    return `<script src="./assets/gas-engine.js?v=${jsHash}"></script>\n` + scriptContent;
  }
  return readGas(name + '.html');
});

fs.writeFileSync(path.join(ROOT, 'index.html'), html);
console.log('Built static site: index.html, assets/styles.css, assets/gas-engine.js');
