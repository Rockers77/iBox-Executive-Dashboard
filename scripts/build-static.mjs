#!/usr/bin/env node
/**
 * Builds the static GitHub Pages bundle from gas/ source files:
 *  - assets/styles.css      (extracted from gas/Styles.html)
 *  - assets/gas-engine.js   (browser SpreadsheetApp shim + verbatim gas/Code.gs)
 *  - index.html             (compiled gas/Index.html with static serverCall bridge)
 */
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

  function ensureLoaded(force) {
    if (SHEETS_DATA && !force) return Promise.resolve(SHEETS_DATA);
    if (LOAD_PROMISE && !force) return LOAD_PROMISE;
    LOAD_PROMISE = fetch('./data/sheets.json?t=' + Date.now(), { cache: 'no-store' })
      .then(function (r) {
        if (!r.ok) throw new Error('Gagal memuat data/sheets.json (HTTP ' + r.status + ').');
        return r.json();
      })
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
      if (res && SHEETS_DATA && SHEETS_DATA.syncedAt) res.syncedAt = SHEETS_DATA.syncedAt;
      return res;
    },
    getDashboardData: function (f) {
      var res = getDashboardData(f);
      if (res && SHEETS_DATA && SHEETS_DATA.syncedAt) res.lastUpdated = SHEETS_DATA.syncedAt;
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

// 3. Compile gas/Index.html -> root index.html
let html = readGas('Index.html');
html = html.replace(/<base target="_top">\s*/i, '');
html = html.replace(/<\?!=\s*include\('Styles'\);\s*\?>/i, '<link rel="stylesheet" href="./assets/styles.css">');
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
    // Also force fresh JSON fetch when clicking the Refresh button in static mode
    scriptContent = scriptContent.replace(
      /\$\('refreshButton'\)\.addEventListener\('click',\s*\(\)\s*=>\s*\{/,
      `$('refreshButton').addEventListener('click', async () => {
      if (typeof google === 'undefined' && window.__IBOX_STATIC_ENGINE__) {
        try { await window.__IBOX_STATIC_ENGINE__.reload(); } catch (e) {}
      }`
    );
    return '<script src="./assets/gas-engine.js"></script>\n' + scriptContent;
  }
  return readGas(name + '.html');
});

fs.writeFileSync(path.join(ROOT, 'index.html'), html);
console.log('Built static site: index.html, assets/styles.css, assets/gas-engine.js');
