/* Auto-generated from gas/Code.gs by scripts/build-static.mjs */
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
/************************************************************
 * IBOX BUSINESS INTELLIGENCE DASHBOARD
 * Google Apps Script backend — read-only source integration
 * Source spreadsheet: Dashboard 2
 * Sheets: Data Sales, Data Payment, Breakdown, Stock, Target, Staff
 ************************************************************/

const APP = Object.freeze({
  SPREADSHEET_ID: '1oOqQJw0H3hk3Za1bTrgevljFBx2BGJWWjJXVZfJzZJQ',
  SPREADSHEET_NAME: 'Dashboard 2',
  SHEETS: { SALES: 'Data Sales', PAYMENT: 'Data Payment', BREAKDOWN: 'Breakdown', STOCK: 'Stock', TARGET: 'Target', STAFF: 'Staff' },
  OPTIONAL_SHEETS: { EVENTS: 'Calendar Events', PACE: 'Target Pace Settings', STOCK_HISTORY: 'Stock History' },
  STORE_PLANT: 'X089',
  STAFF_PHOTO_FOLDER_ID: '1Ulji031Enu_p8ZrtKHZZlGVgpFhRzxze',
  ABOUT_PHOTO_URL: '',
  TARGET_SCALE: 1000, // Target and Breakdown exports are in thousands; convert to IDR to match Data Sales.
  TIME_ZONE: 'Asia/Makassar',
  DEFAULT_METRIC: 'Gross',
  DEFAULT_PAGE_SIZE: 15,
  MAX_PAGE_SIZE: 100
});

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('iBox Business Intelligence Dashboard')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getAppConfig() {
  const sheets = Object.keys(APP.SHEETS).map(function(key) { return APP.SHEETS[key]; });
  return {
    ok: true,
    appName: 'iBox Business Intelligence Dashboard',
    spreadsheetName: APP.SPREADSHEET_NAME,
    sourceUrl: 'https://docs.google.com/spreadsheets/d/' + APP.SPREADSHEET_ID + '/edit',
    sheets: sheets,
    metrics: ['Gross', 'SRP'],
    defaultMetric: APP.DEFAULT_METRIC,
    storePlant: APP.STORE_PLANT,
    about: { name: 'Fadlan', role: 'Store Leader', photoUrl: APP.ABOUT_PHOTO_URL || '' },
    unavailable: [
      { key: 'staff-management', label: 'Staff Management', reason: 'Direktori staff saat ini bersifat read-only dari sheet Staff.' },
      { key: 'data', label: 'Data Management', reason: 'Fitur import dan pengelolaan data belum diaktifkan.' },
      { key: 'settings', label: 'Settings', reason: 'Belum tersedia sheet Settings.' },
      { key: 'vas', label: 'VAS', reason: 'Belum tersedia sumber data VAS.' }
    ],
    timeZone: APP.TIME_ZONE,
    optionalSheets: APP.OPTIONAL_SHEETS,
    dailyReport: { triggerFunction: 'setupDailyPdfReportTrigger', defaultTime: '21:30', timeZone: APP.TIME_ZONE }
  };
}

/* ----------------------- Dashboard API ----------------------- */
function getDashboardData(filters) {
  try {
    filters = filters || {};
    const sales = readSales_();
    if (!sales.records.length) return { ok: true, empty: true, message: 'Tidak ada transaksi dengan tanggal valid pada Data Sales.' };

    const metric = normalizeMetric_(filters.metric);
    const period = resolvePeriod_(filters, sales.records);
    const previous = previousPeriod_(period);
    const currentRows = filterSales_(sales.records, period, filters.staff);
    const previousRows = filterSales_(sales.records, previous, filters.staff);
    const summary = summarizeSales_(currentRows, metric);
    const previousSummary = summarizeSales_(previousRows, metric);
    const staffRanking = aggregateSalesBy_(currentRows, metric, 'staff');
    const category = aggregateSalesBy_(currentRows, metric, 'itemGroup');
    const products = aggregateSalesBy_(currentRows, metric, 'product').slice(0, 10);
    const daily = aggregateSalesByDate_(currentRows, metric);
    const monthly = aggregateSalesByMonth_(sales.records, metric);

    const monthPeriod = monthlyPeriodForFilter_(filters, period, sales.records);
    const monthRows = filterSales_(sales.records, monthPeriod, null);
    const previousMonth = previousMonthPeriod_(monthPeriod);
    const previousMonthRows = filterSales_(sales.records, previousMonth, null);
    const monthlyActual = summarizeSales_(monthRows, metric).totalSales;
    const monthlyPrevious = summarizeSales_(previousMonthRows, metric).totalSales;
    const targetSource = readTarget_();
    const staffSource = readStaffMaster_();
    const eventRows = readCalendarEvents_();
    const paceSettings = readPaceSettings_();
    const monthlyTarget = buildMonthlyTarget_(targetSource, monthlyActual, monthPeriod, sales.records);
    monthlyTarget.pace = buildTargetPace_(targetSource, monthlyTarget, monthPeriod, sales.records, eventRows, paceSettings);

    const weekPeriod = weeklyPeriodForFilter_(filters, period, sales.records);
    const fourWeek = buildFourWeekComparison_(sales.records, metric, weekPeriod.start, weekPeriod.end);
    const weeklyActual = fourWeek.currentTotal;
    const weeklyPrevious = fourWeek.previousTotal;

    const monthlyComparison = {
      currentLabel: Utilities.formatDate(monthPeriod.start, APP.TIME_ZONE, 'MMM yyyy'),
      previousLabel: Utilities.formatDate(previousMonth.start, APP.TIME_ZONE, 'MMM yyyy'),
      current: monthlyActual,
      previous: monthlyPrevious,
      estimate: monthlyTarget.estimate,
      change: percentChange_(monthlyActual, monthlyPrevious),
      estimateChange: percentChange_(monthlyTarget.estimate, monthlyPrevious),
      chart: [
        { label: Utilities.formatDate(previousMonth.start, APP.TIME_ZONE, 'MMM yyyy'), value: monthlyPrevious },
        { label: Utilities.formatDate(monthPeriod.start, APP.TIME_ZONE, 'MMM yyyy'), value: monthlyActual }
      ],
      datasets: [
        { label: 'Bulan lalu', data: [monthlyPrevious, null], color: '#77717e', stack: 'previous' },
        { label: 'Aktual bulan berjalan', data: [null, monthlyActual], color: '#a98bf9', stack: 'current' },
        { label: 'Sisa proyeksi', data: [null, Math.max(0, Number(monthlyTarget.estimate || 0) - monthlyActual)], color: 'rgba(198,166,240,.05)', borderColor: '#c6a6f0', borderDash: [6, 4], borderWidth: 2, stack: 'current' }
      ]
    };

    const dailyComparison = buildDailyTrendComparison_(monthRows, previousMonthRows, metric, monthPeriod, monthlyTarget, eventRows, monthlyTarget.pace);
    const anomalies = dailyComparison.filter(function(point) { return point.anomaly; });
    const payment = readPayments_();
    const paymentRows = payment.records.filter(function(row) { return inPeriod_(row.date, period.start, period.end); });
    const paymentSummary = summarizePayments_(paymentRows);
    const paymentTrend = aggregatePaymentsByDate_(paymentRows);
    const paymentMixTrend = buildPaymentMixTrend_(paymentRows);
    const breakdown = readBreakdown_();
    const periods = getPeriodOptions_(sales.records);

    // Build 4 individual ISO weeks (Monday–Sunday) ending at the selected period end for proper 4-week WoW comparison
    const anchorEnd = dayEnd_(period.end || sales.maxDate);
    const latestMonday = mondayOf_(anchorEnd);
    const wowWeeksRaw = [];
    for (let wIdx = 4; wIdx >= 0; wIdx--) {
      const wStart = new Date(latestMonday);
      wStart.setDate(wStart.getDate() - wIdx * 7);
      const wEndFull = new Date(wStart);
      wEndFull.setDate(wEndFull.getDate() + 6);
      const wEnd = wIdx === 0 && anchorEnd.getTime() < dayEnd_(wEndFull).getTime() ? dayStart_(anchorEnd) : wEndFull;
      const wRows = filterSales_(sales.records, { start: dayStart_(wStart), end: dayEnd_(wEnd) }, null);
      const wSum = summarizeSales_(wRows, metric);
      const isoW = isoWeekNumber_(wStart);
      wowWeeksRaw.push({
        label: 'W' + isoW,
        range: Utilities.formatDate(wStart, APP.TIME_ZONE, 'dd MMM') + ' – ' + Utilities.formatDate(wEnd, APP.TIME_ZONE, 'dd MMM'),
        start: isoDate_(wStart),
        end: isoDate_(wEnd),
        value: wSum.totalSales,
        transactions: wSum.transactionCount,
        quantity: wSum.quantity
      });
    }
    const wowWeeks = wowWeeksRaw.slice(1).map(function(wk, i) {
      const prevVal = wowWeeksRaw[i].value;
      return Object.assign({}, wk, { change: percentChange_(wk.value, prevVal) });
    });
    const latestWowChange = wowWeeks.length >= 2 ? wowWeeks[wowWeeks.length - 1].change : percentChange_(weeklyActual, weeklyPrevious);

    // Build store-wide Operator performance (Indosat, Telkomsel, XL) from breakdown & targets
    const opDefs = [
      { key: 'indosat', label: 'Indosat', color: '#f5d76d' },
      { key: 'telkomsel', label: 'Telkomsel', color: '#f87171' },
      { key: 'xl', label: 'XL', color: '#57c8e9' }
    ];
    const targetCatMap = {};
    (targetSource.categories || []).forEach(function(tc) {
      targetCatMap[normalizeHeader_(tc.category)] = Number(tc.target || 0);
    });
    const opRows = opDefs.map(function(def) {
      let mtd = 0, staffTargetSum = 0, estClosing = 0, qty = 0;
      let topStaff = null;
      (breakdown.staff || []).forEach(function(st) {
        const k = (st.kpis || []).find(function(item) { return normalizeHeader_(item.category) === def.key; });
        if (!k) return;
        const km = Number(k.mtd || 0);
        const kt = Number(k.target || 0);
        const ke = Number(k.estimatedClosing || 0);
        const kq = Number(k.quantity || 0);
        mtd += km;
        staffTargetSum += kt;
        estClosing += ke;
        qty += kq;
        if (!topStaff || km > topStaff.mtd) topStaff = { name: st.name, mtd: km, qty: kq };
      });
      const storeTgt = targetCatMap[def.key] > 0 ? targetCatMap[def.key] : staffTargetSum;
      const achPct = storeTgt > 0 ? mtd / storeTgt : 0;
      const estPct = storeTgt > 0 ? estClosing / storeTgt : 0;
      return {
        key: def.key,
        label: def.label,
        color: def.color,
        mtd: mtd,
        target: storeTgt,
        estimatedClosing: estClosing,
        achievement: achPct,
        estimatedPercent: estPct,
        gap: storeTgt - mtd,
        quantity: qty,
        topStaff: topStaff && topStaff.mtd > 0 ? topStaff : null
      };
    });
    const opTotalMtd = opRows.reduce(function(s, x) { return s + x.mtd; }, 0);
    const opTotalTarget = opRows.reduce(function(s, x) { return s + x.target; }, 0);
    const opTotalQty = opRows.reduce(function(s, x) { return s + x.quantity; }, 0);
    opRows.forEach(function(x) { x.share = opTotalMtd > 0 ? x.mtd / opTotalMtd : 0; });
    const operatorPerformance = {
      totalMtd: opTotalMtd,
      totalTarget: opTotalTarget,
      totalQuantity: opTotalQty,
      achievement: opTotalTarget > 0 ? opTotalMtd / opTotalTarget : 0,
      operators: opRows
    };

    return {
      ok: true,
      empty: currentRows.length === 0,
      source: {
        spreadsheet: APP.SPREADSHEET_NAME,
        salesSheet: APP.SHEETS.SALES,
        paymentSheet: APP.SHEETS.PAYMENT,
        breakdownSheet: APP.SHEETS.BREAKDOWN,
        stockSheet: APP.SHEETS.STOCK,
        targetSheet: APP.SHEETS.TARGET,
        staffSheet: APP.SHEETS.STAFF,
        salesRowsRead: sales.records.length,
        paymentRowsRead: payment.records.length,
        filteredSalesRows: currentRows.length
      },
      lastUpdated: new Date().toISOString(),
      period: {
        mode: period.mode,
        month: period.monthKey || Utilities.formatDate(period.start, APP.TIME_ZONE, 'yyyy-MM'),
        weekStart: period.weekStart ? isoDate_(period.weekStart) : null,
        start: isoDate_(period.start), end: isoDate_(period.end),
        label: periodLabel_(period.start, period.end),
        earliestAvailableDate: isoDate_(sales.minDate), latestAvailableDate: isoDate_(sales.maxDate)
      },
      periodOptions: periods,
      metric: metric,
      summary: summary,
      previousPeriod: { start: isoDate_(previous.start), end: isoDate_(previous.end), summary: previousSummary },
      comparison: {
        salesChange: percentChange_(summary.totalSales, previousSummary.totalSales),
        transactionsChange: percentChange_(summary.transactionCount, previousSummary.transactionCount),
        mom: monthlyComparison,
        wow: {
          currentLabel: fourWeek.currentLabel,
          previousLabel: fourWeek.previousLabel,
          current: weeklyActual,
          previous: weeklyPrevious,
          change: percentChange_(weeklyActual, weeklyPrevious),
          latestWeekChange: latestWowChange,
          currentRange: fourWeek.currentRange,
          previousRange: fourWeek.previousRange,
          weeks: wowWeeks,
          chart: wowWeeks.map(function(w) { return { label: w.label, range: w.range, value: w.value, change: w.change }; })
        }
      },
      operatorPerformance: operatorPerformance,
      monthlyTarget: monthlyTarget,
      paymentSummary: paymentSummary,
      charts: {
        salesTrend: daily,
        dailyComparison: dailyComparison,
        monthlyTrend: monthly,
        categoryDistribution: category,
        productRanking: products,
        staffRanking: staffRanking,
        paymentDistribution: paymentSummary.byMethod,
        paymentTrend: paymentTrend,
        paymentMixTrend: paymentMixTrend,
        mom: monthlyComparison.chart,
        wow: [
          { label: '4 minggu sebelumnya', value: weeklyPrevious },
          { label: '4 minggu terakhir', value: weeklyActual }
        ],
        monthlyTarget: [
          { label: 'Actual MTD', value: monthlyActual },
          { label: 'Estimated Closing', value: monthlyTarget.estimate || 0 },
          { label: 'Target', value: monthlyTarget.target || 0 }
        ]
      },
      staffBreakdown: breakdown.staff,
      calendarEvents: eventRows,
      anomalies: anomalies,
      dataQuality: {
        salesRowsWithoutValidDate: sales.invalidDateRows,
        paymentRowsWithoutValidDate: payment.invalidDateRows,
        salesRowsMissingGrossOrSrp: sales.invalidAmountRows,
        anomalyDays: anomalies.length
      },
      availability: {
        monthlyTarget: targetSource.available,
        stock: true,
        staffPhoto: !!staffSource.photoColumn,
        staffMaster: true,
        vas: false,
        events: eventRows.length > 0,
        paceSettings: paceSettings.available,
        stockHistory: readOptionalRows_(APP.OPTIONAL_SHEETS.STOCK_HISTORY).available
      },
      notes: {
        targetPeriod: targetSource.hasPeriod ? 'Kolom periode terdeteksi pada sheet Target; pastikan periodenya sesuai dengan bulan terpilih. Nilai target telah dikonversi dari ribuan ke Rupiah penuh.' : 'Sheet Target belum memiliki kolom periode. Target saat ini dipakai sebagai acuan untuk bulan terpilih. Nilai target telah dikonversi dari ribuan ke Rupiah penuh.',
        staffPhoto: staffSource.photoColumn ? 'Foto staff dibaca dari kolom ' + staffSource.photoColumn + '.' : 'Foto staff diambil dari folder Drive atau kolom Foto pada sheet Staff.',
        targetValue: targetSource.storeTarget == null ? 'Target Store tidak ditemukan pada sheet Target.' : 'Target Store dibaca dari baris TOTAL CATEGORY; pastikan periode target sesuai dengan bulan yang dianalisis.',
        pace: monthlyTarget.pace && monthlyTarget.pace.weighted ? 'Target harian tersisa dialokasikan memakai bobot tanggal pada Target Pace Settings dan event bertipe Payday.' : 'Target harian memakai pembagian rata karena belum ada bobot akhir pekan/tanggal gajian pada Target Pace Settings.',
        events: eventRows.length ? 'Marker kalender dan grafik dibaca dari sheet Calendar Events.' : 'Tambahkan sheet Calendar Events untuk marker tanggal merah, promo, launch produk, dan tanggal gajian.'
      }
    };
  } catch (err) { return errorResponse_(err); }
}

/* ----------------------- Staff API ----------------------- */
function getStaffData(filters) {
  try {
    filters = filters || {};
    const sales = readSales_();
    if (!sales.records.length) return { ok: true, data: [], period: null, categoryOptions: [], reconciliation: null };
    const metric = normalizeMetric_(filters.metric);
    const period = resolvePeriod_(filters, sales.records);
    const allRows = filterSales_(sales.records, period, null);
    const selectedCategory = safeString_(filters.category);
    const rows = selectedCategory
      ? allRows.filter(function(r) { return normalizeHeader_(staffCategoryLabel_(r)) === normalizeHeader_(selectedCategory); })
      : allRows;
    const ranking = aggregateSalesBy_(rows, metric, 'staff');
    const breakdown = readBreakdown_();
    const master = readStaffMaster_();
    const folderPhotos = readFolderPhotoMap_();
    const salesByName = {};
    ranking.forEach(function(person) { salesByName[normalizePerson_(person.label)] = person; });
    const breakdownByName = {};
    breakdown.staff.forEach(function(person) { breakdownByName[normalizePerson_(person.name)] = person; });
    const masterByName = {};
    master.records.forEach(function(person) { masterByName[normalizePerson_(person.name)] = person; });
    const allNames = {};
    if (master.records.length) master.records.forEach(function(p) { allNames[normalizePerson_(p.name)] = p.name; });
    else ranking.forEach(function(p) { allNames[normalizePerson_(p.label)] = p.label; });

    const dates = [];
    for (let cursor = dayStart_(period.start); cursor.getTime() <= dayStart_(period.end).getTime(); cursor.setDate(cursor.getDate() + 1)) dates.push(isoDate_(cursor));
    const storeTotal = summarizeSales_(rows, metric).totalSales;
    const rosterCount = Math.max(1, Object.keys(allNames).length);
    const teamAverage = storeTotal / rosterCount;

    const data = Object.keys(allNames).map(function(key) {
      const name = allNames[key];
      const person = salesByName[key] || { label: name, value: 0, transactionCount: 0, quantity: 0 };
      const masterPerson = masterByName[key] || {};
      const personBreakdown = breakdownByName[key] || null;
      const overall = personBreakdown && personBreakdown.kpis.find(function(k) { return normalizeHeader_(k.category) === 'overall revenue'; });
      const personRows = rows.filter(function(r) { return normalizePerson_(r.staff) === key; });
      const categoryRows = personRows.map(function(r) { return Object.assign({}, r, { staffCategory: staffCategoryLabel_(r) }); });
      const categoryPerformance = aggregateSalesBy_(categoryRows, metric, 'staffCategory').map(function(item) {
        return { label: item.label, value: item.value, quantity: item.quantity, transactionCount: item.transactionCount, share: person.value ? item.value / person.value : 0 };
      });
      const categoryKpi = selectedCategory ? findBreakdownTargetForCategory_(personBreakdown ? personBreakdown.kpis : [], selectedCategory) : null;
      const effectiveKpi = selectedCategory ? (categoryKpi || null) : (overall || null);
      const targetValue = effectiveKpi && Number(effectiveKpi.target) > 0 ? Number(effectiveKpi.target) : null;
      const daily = aggregateSalesByDate_(personRows, metric);
      const dailyMap = {};
      daily.forEach(function(item) { dailyMap[item.date] = item.value; });
      const achievementRate = targetValue ? Number(person.value || 0) / targetValue : null;
      const vsTeamAverage = teamAverage ? Number(person.value || 0) / teamAverage - 1 : null;
      return {
        name: name,
        nik: masterPerson.nik || '',
        rank: 0,
        sales: person.value,
        transactionCount: person.transactionCount,
        quantity: person.quantity,
        averageTransactionValue: person.transactionCount ? person.value / person.transactionCount : null,
        overallKpi: overall || null,
        targetKpi: effectiveKpi || null,
        breakdownKpis: personBreakdown ? personBreakdown.kpis : [],
        categoryPerformance: categoryPerformance,
        hasBreakdown: !!personBreakdown,
        achievementRate: achievementRate,
        teamAverage: teamAverage,
        vsTeamAverage: vsTeamAverage,
        performanceStatus: staffPerformanceStatus_(achievementRate, vsTeamAverage, person.value),
        dailyTrend: dates.map(function(date) { return { date: date, value: Number(dailyMap[date] || 0) }; }),
        photoUrl: drivePhotoToDataUrl_(masterPerson.photoUrl || findFolderPhotoUrl_(name, folderPhotos) || ''),
        photoAvailable: !!(masterPerson.photoUrl || findFolderPhotoUrl_(name, folderPhotos)),
        role: masterPerson.role || 'ERO',
        status: masterPerson.status || 'Not listed'
      };
    }).sort(function(a, b) { return b.sales - a.sales || a.name.localeCompare(b.name); });
    data.forEach(function(p, index) { p.rank = index + 1; });

    const rosterSales = data.reduce(function(sum, person) { return sum + Number(person.sales || 0); }, 0);
    const delta = storeTotal - rosterSales;
    const categories = uniqueSorted_(allRows.map(function(r) { return staffCategoryLabel_(r); })).filter(function(x) { return x && x !== 'Other'; });

    // Build year-safe weekly leaderboard buckets (keyed by ISO Monday start date YYYY-MM-DD so weeks never collide across years)
    const targetByKey = {};
    data.forEach(function(p) {
      const kpi = p.targetKpi || p.overallKpi || null;
      targetByKey[normalizePerson_(p.name)] = kpi && Number(kpi.target) > 0 ? Number(kpi.target) : null;
    });
    const scopedHistoryRows = selectedCategory
      ? sales.records.filter(function(r) { return normalizeHeader_(staffCategoryLabel_(r)) === normalizeHeader_(selectedCategory); })
      : sales.records;
    const weekBuckets = {};
    scopedHistoryRows.forEach(function(r) {
      if (!r.date) return;
      const monday = mondayOf_(r.date);
      const weekKey = isoDate_(monday);
      if (!weekBuckets[weekKey]) weekBuckets[weekKey] = { monday: monday, rows: [] };
      weekBuckets[weekKey].rows.push(r);
    });
    const maxSalesDate = maxDate_(sales.records);
    const yearsMap = {};
    const weeksList = Object.keys(weekBuckets).sort().reverse().map(function(weekKey) {
      const bucket = weekBuckets[weekKey];
      const monday = bucket.monday;
      const sunday = new Date(monday); sunday.setDate(sunday.getDate() + 6);
      const isLatestWeek = maxSalesDate >= monday && maxSalesDate <= dayEnd_(sunday);
      const endDate = isLatestWeek ? dayStart_(maxSalesDate) : sunday;
      const isoYear = isoWeekYear_(monday);
      const isoWeek = isoWeekNumber_(monday);
      yearsMap[isoYear] = true;
      const weekDates = [];
      for (let cursor = dayStart_(monday); cursor.getTime() <= endDate.getTime(); cursor.setDate(cursor.getDate() + 1)) {
        weekDates.push(isoDate_(cursor));
      }
      const weekRanking = aggregateSalesBy_(bucket.rows, metric, 'staff');
      const weekSalesByName = {};
      weekRanking.forEach(function(person) { weekSalesByName[normalizePerson_(person.label)] = person; });
      const weekStoreTotal = summarizeSales_(bucket.rows, metric).totalSales;
      const weekTeamAverage = weekStoreTotal / rosterCount;
      const weekStaff = Object.keys(allNames).map(function(key) {
        const name = allNames[key];
        const person = weekSalesByName[key] || { label: name, value: 0, transactionCount: 0, quantity: 0 };
        const personRows = bucket.rows.filter(function(r) { return normalizePerson_(r.staff) === key; });
        const dailyMap = {};
        aggregateSalesByDate_(personRows, metric).forEach(function(item) { dailyMap[item.date] = item.value; });
        const targetVal = targetByKey[key] || null;
        const ach = targetVal ? Number(person.value || 0) / targetVal : null;
        const vsAvg = weekTeamAverage ? Number(person.value || 0) / weekTeamAverage - 1 : null;
        return {
          name: name,
          sales: person.value,
          transactionCount: person.transactionCount,
          quantity: person.quantity,
          averageTransactionValue: person.transactionCount ? person.value / person.transactionCount : null,
          teamAverage: weekTeamAverage,
          vsTeamAverage: vsAvg,
          achievementRate: ach,
          performanceStatus: staffPerformanceStatus_(ach, vsAvg, person.value),
          dailyTrend: weekDates.map(function(date) { return { date: date, value: Number(dailyMap[date] || 0) }; })
        };
      });
      const sameYear = monday.getFullYear() === endDate.getFullYear();
      const sameMonth = sameYear && monday.getMonth() === endDate.getMonth();
      const shortRange = sameMonth
        ? Utilities.formatDate(monday, APP.TIME_ZONE, 'dd') + '–' + Utilities.formatDate(endDate, APP.TIME_ZONE, 'dd MMM yyyy')
        : (sameYear
          ? Utilities.formatDate(monday, APP.TIME_ZONE, 'dd MMM') + '–' + Utilities.formatDate(endDate, APP.TIME_ZONE, 'dd MMM yyyy')
          : Utilities.formatDate(monday, APP.TIME_ZONE, 'dd MMM yyyy') + '–' + Utilities.formatDate(endDate, APP.TIME_ZONE, 'dd MMM yyyy'));
      return {
        key: weekKey,
        start: weekKey,
        end: isoDate_(endDate),
        year: isoYear,
        weekNumber: isoWeek,
        label: 'W' + String(isoWeek).padStart(2, '0') + ' · ' + isoYear,
        shortRange: shortRange,
        periodLabel: periodLabel_(monday, endDate),
        storeTotal: weekStoreTotal,
        teamAverage: weekTeamAverage,
        staff: weekStaff
      };
    });
    const availableYears = Object.keys(yearsMap).map(Number).sort(function(a, b) { return b - a; });
    const periodYear = isoWeekYear_(period.end);
    const activeYear = availableYears.indexOf(periodYear) !== -1 ? periodYear : (availableYears[0] || period.end.getFullYear());

    return {
      ok: true,
      data: data,
      weeklyLeaderboard: {
        years: availableYears,
        activeYear: activeYear,
        weeks: weeksList
      },
      categoryOptions: categories,
      selectedCategory: selectedCategory,
      teamAverageSales: teamAverage,
      reconciliation: {
        storeTotal: storeTotal,
        rosterSales: rosterSales,
        delta: delta,
        balanced: Math.abs(delta) < 1,
        staffCount: data.length,
        note: Math.abs(delta) < 1
          ? 'Total roster Staff sama dengan total toko untuk kategori dan periode yang dipilih.'
          : (delta > 0
            ? 'Ada omzet toko yang belum teralokasi ke nama yang terdaftar di master Staff.'
            : 'Total omzet roster melebihi total toko; periksa kemungkinan duplikasi nama atau cakupan periode.')
      },
      breakdownStaff: breakdown.staff.map(function(p) { return p.name; }),
      period: { start: isoDate_(period.start), end: isoDate_(period.end), label: periodLabel_(period.start, period.end) },
      metric: metric,
      photoColumn: master.photoColumn || '',
      note: master.photoColumn ? 'Foto staff dibaca dari kolom ' + master.photoColumn + ' atau folder foto Drive.' : 'Foto dapat dibaca dari folder foto Drive atau ditambahkan melalui halaman Staff.'
    };
  } catch (err) { return errorResponse_(err); }
}

/** Upload a staff portrait to Drive and write its link to the Staff sheet. */
function uploadStaffPhoto(payload) {
  try {
    payload = payload || {};
    const name = safeString_(payload.name);
    const nik = safeString_(payload.nik);
    const dataUrl = safeString_(payload.dataUrl);
    const fileName = safeString_(payload.fileName) || 'staff-photo';
    const mimeType = safeString_(payload.mimeType).toLowerCase();
    const allowed = ['image/jpeg', 'image/png', 'image/webp'];
    if (!name && !nik) throw new Error('Staff tidak teridentifikasi. Pilih staff terlebih dahulu.');
    if (!dataUrl || dataUrl.indexOf('base64,') === -1) throw new Error('File foto tidak valid.');
    if (allowed.indexOf(mimeType) === -1) throw new Error('Format foto harus JPG, PNG, atau WEBP.');
    const base64 = dataUrl.substring(dataUrl.indexOf('base64,') + 7);
    if (base64.length > 8 * 1024 * 1024) throw new Error('Ukuran foto terlalu besar. Maksimal sekitar 6 MB.');

    const sheet = getSheet_(APP.SHEETS.STAFF);
    const lastCol = Math.max(1, sheet.getLastColumn());
    const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function(v) { return safeString_(v); });
    const idx = headerIndex_(headers);
    const nameCol = idx[normalizeHeader_('Nama')] != null ? idx[normalizeHeader_('Nama')] : idx[normalizeHeader_('Name')];
    const nikCol = idx[normalizeHeader_('NIK')] != null ? idx[normalizeHeader_('NIK')] : idx[normalizeHeader_('Employee ID')];
    if (nameCol == null) throw new Error('Header Nama/Name tidak ditemukan di sheet Staff.');

    let photoCol = null;
    ['Foto URL', 'Photo URL', 'Image URL', 'Profile Photo', 'Foto', 'Photo'].some(function(label) {
      const found = idx[normalizeHeader_(label)];
      if (found != null) { photoCol = found + 1; return true; }
      return false;
    });
    if (photoCol == null) {
      photoCol = lastCol + 1;
      sheet.getRange(1, photoCol).setValue('Foto URL');
    }

    const lastRow = sheet.getLastRow();
    const values = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, Math.max(lastCol, photoCol)).getValues() : [];
    let targetRow = -1;
    for (let i = 0; i < values.length; i++) {
      const rowName = safeString_(values[i][nameCol]);
      const rowNik = nikCol == null ? '' : safeString_(values[i][nikCol]);
      const nikMatches = nik && rowNik && rowNik.toLowerCase() === nik.toLowerCase();
      const nameMatches = name && normalizePerson_(rowName) === normalizePerson_(name);
      if (nikMatches || (!nik && nameMatches) || (nik && !rowNik && nameMatches)) { targetRow = i + 2; break; }
    }
    if (targetRow < 0) throw new Error('Staff tidak ditemukan pada sheet Staff. Periksa NIK atau nama staff.');

    const folder = getStaffPhotoFolder_();
    const bytes = Utilities.base64Decode(base64);
    const extension = mimeType === 'image/png' ? 'png' : (mimeType === 'image/webp' ? 'webp' : 'jpg');
    const safeName = fileName.replace(/[^a-zA-Z0-9._-]/g, '_').replace(/\.(jpg|jpeg|png|webp)$/i, '');
    const blob = Utilities.newBlob(bytes, mimeType, safeName + '.' + extension);
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (sharingError) {
      // Optional: photo is streamed through Apps Script via drivePhotoToDataUrl_, so public link sharing is not required.
    }
    const driveUrl = 'https://drive.google.com/file/d/' + file.getId() + '/view';
    const dataPhotoUrl = 'data:' + mimeType + ';base64,' + base64;
    try {
      if (dataPhotoUrl.length < 95000) CacheService.getScriptCache().put('img_' + file.getId(), dataPhotoUrl, 21600);
    } catch (cacheErr) {}
    sheet.getRange(targetRow, photoCol).setValue(driveUrl);
    SpreadsheetApp.flush();
    return { ok: true, name: name, photoUrl: dataPhotoUrl, driveUrl: driveUrl, fileId: file.getId(), sharingEnabled: true, message: 'Foto staff berhasil diunggah dan tersimpan di Google Drive.' };
  } catch (err) { return errorResponse_(err); }
}

function getStaffPhotoFolder_() {
  if (APP.STAFF_PHOTO_FOLDER_ID) {
    try { return DriveApp.getFolderById(APP.STAFF_PHOTO_FOLDER_ID); }
    catch (folderError) { throw new Error('Folder foto staff tidak dapat diakses. Pastikan akun pemilik deployment memiliki akses ke folder Google Drive yang diberikan. Detail: ' + folderError.message); }
  }
  const props = PropertiesService.getScriptProperties();
  const key = 'IBOX_STAFF_PHOTO_FOLDER_ID';
  const savedId = props.getProperty(key);
  if (savedId) {
    try { return DriveApp.getFolderById(savedId); } catch (err) { console.warn('Saved staff photo folder is unavailable; creating a new folder.'); }
  }
  const folder = DriveApp.createFolder('iBox BI - Staff Photos');
  props.setProperty(key, folder.getId());
  return folder;
}

function getStaffDetail(staffName, filters) {
  try {
    if (!staffName) throw new Error('Nama staff tidak boleh kosong.');
    filters = filters || {};
    const sales = readSales_();
    const metric = normalizeMetric_(filters.metric);
    const period = resolvePeriod_(filters, sales.records);
    const name = normalizePerson_(staffName);
    const rows = filterSales_(sales.records, period, staffName).filter(function(r) {
      return normalizePerson_(r.staff) === name;
    });
    const summary = summarizeSales_(rows, metric);
    const daily = aggregateSalesByDate_(rows, metric);
    const groups = aggregateSalesBy_(rows, metric, 'itemGroup');
    const breakdown = readBreakdown_();
    const person = breakdown.staff.find(function(p) { return normalizePerson_(p.name) === name; }) || null;
    return {
      ok: true,
      staff: { name: staffName, summary: summary, daily: daily, categories: groups, breakdown: person ? person.kpis : [] },
      period: { start: isoDate_(period.start), end: isoDate_(period.end), label: periodLabel_(period.start, period.end) },
      metric: metric
    };
  } catch (err) { return errorResponse_(err); }
}

/* ----------------------- Breakdown API ----------------------- */
function getBreakdownData() {
  try {
    const data = readBreakdown_();
    return { ok: true, title: data.title, subtitle: data.subtitle, staff: data.staff, staffCount: data.staff.length, lastUpdated: new Date().toISOString() };
  } catch (err) { return errorResponse_(err); }
}

/* ----------------------- Payment API ----------------------- */
function getPaymentData(filters) {
  try {
    filters = filters || {};
    const payment = readPayments_();
    if (!payment.records.length) return { ok: true, empty: true, summary: null, data: [], pagination: { page: 1, totalPages: 1, totalRecords: 0 }, type2Options: [], methods: [], financingShareTrend: [] };
    const period = resolvePeriod_(filters, payment.records);
    const periodRows = payment.records.filter(function(r) { return inPeriod_(r.date, period.start, period.end); });
    const allMethodOptions = uniqueSorted_(payment.records.map(function(r) { return r.paymentMethod; }));
    const type2Options = uniqueSorted_(payment.records.map(function(r) { return r.paymentType; }));
    let rows = periodRows.slice();
    if (filters.paymentMethod) rows = rows.filter(function(r) { return r.paymentMethod.toLowerCase() === String(filters.paymentMethod).toLowerCase(); });
    if (filters.paymentType) rows = rows.filter(function(r) { return r.paymentType.toLowerCase() === String(filters.paymentType).toLowerCase(); });
    const summary = summarizePayments_(rows);
    const search = String(filters.search || '').trim().toLowerCase();
    if (search) rows = rows.filter(function(r) {
      return [r.transactionId, r.paymentMethod, r.paymentType, r.bank, r.customer, r.promotion].join(' ').toLowerCase().indexOf(search) !== -1;
    });
    rows.sort(function(a, b) { return b.date.getTime() - a.date.getTime(); });
    const page = Math.max(1, Number(filters.page) || 1);
    const pageSize = clampPageSize_(filters.pageSize);
    const totalRecords = rows.length;
    const totalPages = Math.max(1, Math.ceil(totalRecords / pageSize));
    const offset = (page - 1) * pageSize;
    const monthPeriod = monthlyPeriodForFilter_(filters, period, payment.records);
    return {
      ok: true,
      summary: summary,
      methods: allMethodOptions,
      type2Options: type2Options,
      trend: aggregatePaymentsByDate_(periodRows),
      financingShareTrend: buildPaymentMixTrend_(periodRows),
      financing: getFinancingAnalytics_(payment.records, monthPeriod),
      data: rows.slice(offset, offset + pageSize).map(function(r) {
        return { date: isoDate_(r.date), transactionId: r.transactionId, paymentMethod: r.paymentMethod, paymentType: r.paymentType, bank: r.bank, amount: r.amount, customer: r.customer, promotion: r.promotion };
      }),
      pagination: { page: page, pageSize: pageSize, totalRecords: totalRecords, totalPages: totalPages },
      period: { start: isoDate_(period.start), end: isoDate_(period.end), label: periodLabel_(period.start, period.end) }
    };
  } catch (err) { return errorResponse_(err); }
}

/* ----------------------- Stock / Target / About APIs ----------------------- */
function getStockData(filters) {
  try {
    filters = filters || {};
    const stock = readStock_();
    const sales = readSales_();
    const plants = uniqueSorted_(stock.records.map(function(r) { return r.plant; }));
    const plant = safeString_(filters.plant) || APP.STORE_PLANT;
    let rows = stock.records.filter(function(r) { return !plant || r.plant === plant; }).map(function(r) {
      const category = classifyAppleStock_(r);
      return category ? Object.assign({}, r, { category: category }) : null;
    }).filter(Boolean);

    const maxSalesDate = maxDate_(sales.records);
    const salesStart = maxSalesDate ? new Date(maxSalesDate) : null;
    if (salesStart) salesStart.setDate(salesStart.getDate() - 29);
    const recentSales = maxSalesDate ? sales.records.filter(function(r) { return r.date >= dayStart_(salesStart) && r.date <= dayEnd_(maxSalesDate); }) : [];
    const salesByProduct = {};
    recentSales.forEach(function(r) {
      const key = normalizeProductKey_(r.product);
      if (!key) return;
      if (!salesByProduct[key]) salesByProduct[key] = { qty: 0, revenue: 0, transactions: {} };
      salesByProduct[key].qty += Number(r.quantity || 0);
      salesByProduct[key].revenue += Number(r.gross || 0);
      if (r.transactionId) salesByProduct[key].transactions[r.transactionId] = true;
    });

    const topSellerKeys = {};
    Object.keys(salesByProduct).filter(function(key) { return Number(salesByProduct[key].qty || 0) > 0; }).sort(function(a, b) { return Number(salesByProduct[b].qty || 0) - Number(salesByProduct[a].qty || 0); }).slice(0, 10).forEach(function(key) { topSellerKeys[key] = true; });
    const stockHistory = readStockHistory_();
    const historyByMaterial = {};
    stockHistory.records.forEach(function(item) { historyByMaterial[item.material + '|' + item.plant] = item; });
    rows = rows.map(function(r) {
      const key = normalizeProductKey_(r.description);
      const matched = key ? salesByProduct[key] : null;
      const sales30d = matched ? matched.qty : null;
      const revenue30d = matched ? matched.revenue : 0;
      const avgDailySales = sales30d != null ? Math.max(0, sales30d) / 30 : null;
      const stockUnits = Number(r.actual != null ? r.actual : (r.unrestricted || 0));
      const dos = avgDailySales != null && avgDailySales > 0 ? stockUnits / avgDailySales : null;
      const history = historyByMaterial[r.material + '|' + r.plant] || historyByMaterial[r.material + '|'] || null;
      const stockAsOfDate = parseDate_(Utilities.formatDate(new Date(), APP.TIME_ZONE, 'yyyy-MM-dd'));
      const agingDays = history && history.lastMovementDate && stockAsOfDate ? Math.max(0, Math.floor((dayStart_(stockAsOfDate) - dayStart_(history.lastMovementDate)) / 86400000)) : null;
      const slowMoving = stockUnits > 0 && sales30d != null && (sales30d <= 0 || (dos != null && dos >= 60));
      const isTopSeller = !!(key && topSellerKeys[key]);
      let alert = 'Normal';
      if (stockUnits <= 0 && isTopSeller) alert = 'Top seller · stock habis';
      else if (dos != null && dos <= 7) alert = 'Kritis · DOS ≤ 7 hari';
      else if (slowMoving) alert = dos != null && dos >= 60 ? 'Slow moving · DOS ≥ 60 hari' : 'Slow moving · 30 hari';
      else if (dos != null && dos <= 14) alert = 'Perlu dipantau';
      else if (agingDays != null && agingDays >= 90) alert = 'Aging ≥ 90 hari';
      return Object.assign({}, r, {
        sales30d: sales30d,
        revenue30d: revenue30d,
        avgDailySales: avgDailySales,
        dos: dos,
        salesMatchAvailable: !!matched,
        salesTransactions30d: matched ? Object.keys(matched.transactions).length : 0,
        agingDays: agingDays,
        slowMoving: slowMoving,
        isTopSeller: isTopSeller,
        alert: alert
      });
    });

    const query = safeString_(filters.search).toLowerCase();
    if (query) rows = rows.filter(function(r) { return [r.category, r.material, r.description, r.brandName, r.groupDesc, r.plantName, r.alert].join(' ').toLowerCase().indexOf(query) !== -1; });
    const summary = rows.reduce(function(acc, r) {
      acc.items++;
      acc.unrestricted += Number(r.unrestricted || 0);
      acc.reserved += Number(r.reserved || 0);
      acc.actual += Number(r.actual || 0);
      if (Number(r.actual || 0) <= 0) acc.outOfStock++;
      if (r.dos != null && r.dos <= 7) acc.lowDos++;
      else if (r.dos != null && r.dos <= 14) acc.watchDos++;
      if (r.slowMoving) acc.slowMoving++;
      if (r.isTopSeller && r.dos != null && r.dos <= 7) acc.topSellerAlerts++;
      if (r.agingDays != null && r.agingDays >= 90) acc.aging90++;
      if (r.salesMatchAvailable) {
        acc.salesMatched++;
        acc.totalSales30d += Number(r.sales30d || 0);
        acc.totalRevenue30d += Number(r.revenue30d || 0);
      }
      return acc;
    }, { items: 0, unrestricted: 0, reserved: 0, actual: 0, outOfStock: 0, lowDos: 0, watchDos: 0, slowMoving: 0, topSellerAlerts: 0, aging90: 0, salesMatched: 0, totalSales30d: 0, totalRevenue30d: 0 });
    summary.avgDailyStoreSales = summary.totalSales30d > 0 ? summary.totalSales30d / 30 : 0;
    summary.storeDos = summary.avgDailyStoreSales > 0 ? summary.actual / summary.avgDailyStoreSales : null;

    const catMap = {};
    rows.forEach(function(r) {
      const k = r.category || 'Lainnya';
      if (!catMap[k]) catMap[k] = { label: k, items: 0, actual: 0, unrestricted: 0, reserved: 0, sales30d: 0 };
      catMap[k].items++;
      catMap[k].actual += Number(r.actual || 0);
      catMap[k].unrestricted += Number(r.unrestricted || 0);
      catMap[k].reserved += Number(r.reserved || 0);
      if (r.sales30d != null) catMap[k].sales30d += Number(r.sales30d || 0);
    });
    const byCategory = Object.keys(catMap).map(function(k) {
      const c = catMap[k];
      c.dos = c.sales30d > 0 ? c.actual / (c.sales30d / 30) : null;
      return c;
    }).sort(function(a, b) { return b.actual - a.actual; });

    const page = Math.max(1, Number(filters.page) || 1), pageSize = clampPageSize_(filters.pageSize || 30);
    const totalRecords = rows.length, totalPages = Math.max(1, Math.ceil(totalRecords / pageSize));
    const topSellers = rows.filter(function(r) { return Number(r.sales30d || 0) > 0; })
      .sort(function(a, b) { return (Number(b.sales30d || 0) - Number(a.sales30d || 0)) || (Number(b.revenue30d || 0) - Number(a.revenue30d || 0)); })
      .slice(0, 10);
    const lowDosList = rows.filter(function(r) { return r.dos != null && r.dos <= 7; })
      .sort(function(a, b) { return Number(a.dos) - Number(b.dos); })
      .slice(0, 6);
    const slowMovingList = rows.filter(function(r) { return r.slowMoving; })
      .sort(function(a, b) { return Number(b.dos || 9999) - Number(a.dos || 9999); })
      .slice(0, 6);

    return {
      ok: true,
      plant: plant,
      plantOptions: plants,
      summary: summary,
      byCategory: byCategory,
      topSellers: topSellers,
      lowDosList: lowDosList,
      slowMovingList: slowMovingList,
      salesWindow: { start: salesStart ? isoDate_(salesStart) : null, end: maxSalesDate ? isoDate_(maxSalesDate) : null, days: 30 },
      agingDataAvailable: stockHistory.available && stockHistory.records.length > 0,
      agingNote: stockHistory.available && stockHistory.records.length ? 'Umur stok dihitung dari tanggal pergerakan terakhir pada Stock History.' : 'Umur stok kalender memerlukan sheet Stock History; indikator slow-moving berbasis DOS tetap dihitung dari penjualan 30 hari jika produk berhasil dicocokkan.',
      data: rows.sort(function(a, b) { return a.description.localeCompare(b.description); }).slice((page - 1) * pageSize, page * pageSize),
      pagination: { page: page, pageSize: pageSize, totalRecords: totalRecords, totalPages: totalPages },
      source: { sheet: APP.SHEETS.STOCK, rowsRead: stock.records.length, salesRowsMatched: summary.salesMatched, salesMatchMethod: 'normalized exact product description', salesReferenceDate: maxSalesDate ? isoDate_(maxSalesDate) : null }
    };
  } catch (err) { return errorResponse_(err); }
}

function getTargetData() {
  try {
    const target = readTarget_();
    return { ok: true, target: target, lastUpdated: new Date().toISOString() };
  } catch (err) { return errorResponse_(err); }
}

function getAboutData() {
  try {
    const staff = readStaffMaster_();
    const folderPhotos = readFolderPhotoMap_();
    const fadlan = staff.records.find(function(p) { return normalizePerson_(p.name).indexOf('fadlan') === 0 || normalizePerson_(p.name).indexOf('fadlan') > -1; });
    const fadlanPhoto = (fadlan && fadlan.photoUrl) || findFolderPhotoUrl_('Fadlan', folderPhotos) || APP.ABOUT_PHOTO_URL || '';
    return {
      ok: true,
      profile: {
        name: 'Fadlan', role: 'Store Leader',
        photoUrl: drivePhotoToDataUrl_(fadlanPhoto),
        photoNote: fadlanPhoto ? '' : 'Foto Fadlan belum ditemukan di folder foto. Pastikan nama file memuat kata Fadlan atau isi APP.ABOUT_PHOTO_URL dengan URL foto yang dapat diakses oleh Web App.',
        quote: 'Berani berbeda, konsisten berkarya',
        history: [
          { period: 'Jul 2022 – Des 2023', role: 'ERO' },
          { period: 'Jan 2024 – Nov 2025', role: 'Store Trainer' },
          { period: 'Des 2025 – Present', role: 'Store Leader' }
        ]
      }
    };
  } catch (err) { return errorResponse_(err); }
}

/* ----------------------- Sales API ----------------------- */
function getSalesTableData(filters) {
  try {
    filters = filters || {};
    const sales = readSales_();
    if (!sales.records.length) return { ok: true, data: [], pagination: { page: 1, totalPages: 1, totalRecords: 0 } };
    const metric = normalizeMetric_(filters.metric);
    const period = resolvePeriod_(filters, sales.records);
    let rows = filterSales_(sales.records, period, filters.staff);
    const search = String(filters.search || '').trim().toLowerCase();
    if (search) rows = rows.filter(function(r) {
      return [r.transactionId, r.staff, r.customer, r.product, r.brand, r.itemGroup].join(' ').toLowerCase().indexOf(search) !== -1;
    });
    rows.sort(function(a, b) { return b.date.getTime() - a.date.getTime(); });
    const page = Math.max(1, Number(filters.page) || 1);
    const pageSize = clampPageSize_(filters.pageSize);
    const totalRecords = rows.length;
    const totalPages = Math.max(1, Math.ceil(totalRecords / pageSize));
    const offset = (page - 1) * pageSize;
    return {
      ok: true,
      metric: metric,
      data: rows.slice(offset, offset + pageSize).map(function(r) {
        return { date: isoDate_(r.date), transactionId: r.transactionId, staff: r.staff, customer: r.customer, product: r.product, brand: r.brand, category: r.itemGroup, quantity: r.quantity, gross: r.gross, srp: r.srp, selectedAmount: metric === 'SRP' ? r.srp : r.gross };
      }),
      pagination: { page: page, pageSize: pageSize, totalRecords: totalRecords, totalPages: totalPages },
      period: { start: isoDate_(period.start), end: isoDate_(period.end), label: periodLabel_(period.start, period.end) }
    };
  } catch (err) { return errorResponse_(err); }
}

/* ----------------------- Global Search API ----------------------- */
function searchDashboard(query) {
  try {
    const q = String(query || '').trim().toLowerCase();
    if (q.length < 2) return { ok: true, results: [] };
    const sales = readSales_();
    const staff = aggregateSalesBy_(sales.records, 'Gross', 'staff');
    const staffMatches = staff.filter(function(x) { return x.label.toLowerCase().indexOf(q) !== -1; }).slice(0, 4).map(function(x) { return { type: 'Staff', label: x.label, detail: 'Sales ' + formatCurrency_(x.value), page: 'staff' }; });
    const productMatches = sales.records.filter(function(x) { return [x.product, x.brand, x.itemGroup].join(' ').toLowerCase().indexOf(q) !== -1; }).slice(0, 4).map(function(x) { return { type: 'Product / Sales', label: x.product || x.brand || 'Sales item', detail: x.staff + ' · ' + isoDate_(x.date) + ' · ' + formatCurrency_(x.gross), page: 'executive' }; });
    const salesMatches = sales.records.filter(function(x) { return [x.transactionId, x.customer].join(' ').toLowerCase().indexOf(q) !== -1; }).slice(0, 4).map(function(x) { return { type: 'Sales transaction', label: x.transactionId, detail: x.staff + ' · ' + isoDate_(x.date) + ' · ' + formatCurrency_(x.gross), page: 'executive' }; });
    const payments = readPayments_();
    const paymentMatches = payments.records.filter(function(x) { return [x.transactionId, x.paymentMethod, x.paymentType, x.bank, x.customer, x.promotion].join(' ').toLowerCase().indexOf(q) !== -1; }).slice(0, 4).map(function(x) { return { type: 'Payment', label: x.transactionId, detail: x.paymentMethod + ' · ' + isoDate_(x.date) + ' · ' + formatCurrency_(x.amount), page: 'payment' }; });
    return { ok: true, results: staffMatches.concat(productMatches, salesMatches, paymentMatches).slice(0, 10) };
  } catch (err) { return errorResponse_(err); }
}

/* ----------------------- Source readers ----------------------- */
function getSpreadsheet_() { return SpreadsheetApp.openById(APP.SPREADSHEET_ID); }
function getSheet_(name) {
  const sheet = getSpreadsheet_().getSheetByName(name);
  if (!sheet) throw new Error('Sheet "' + name + '" tidak ditemukan pada ' + APP.SPREADSHEET_NAME + '.');
  return sheet;
}
function readRows_(name) {
  const sheet = getSheet_(name);
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 1) return { headers: [], rows: [] };
  const values = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  const headers = values[0].map(function(v) { return String(v == null ? '' : v).trim(); });
  return { headers: headers, rows: values.slice(1) };
}
function headerIndex_(headers) {
  const index = {};
  headers.forEach(function(h, i) { index[normalizeHeader_(h)] = i; });
  return index;
}
function pick_(row, index, aliases) {
  for (let i = 0; i < aliases.length; i++) {
    const key = normalizeHeader_(aliases[i]);
    if (Object.prototype.hasOwnProperty.call(index, key)) return row[index[key]];
  }
  return null;
}
function requiredHeaders_(index, aliases, sheetName) {
  const missing = aliases.filter(function(a) { return !Object.prototype.hasOwnProperty.call(index, normalizeHeader_(a)); });
  if (missing.length) throw new Error('Header wajib tidak ditemukan di ' + sheetName + ': ' + missing.join(', '));
}

function readSales_() {
  const table = readRows_(APP.SHEETS.SALES);
  const idx = headerIndex_(table.headers);
  requiredHeaders_(idx, ['Order Date', 'ERO', 'POS', 'Gross', 'SRP'], APP.SHEETS.SALES);
  let invalidDateRows = 0;
  let invalidAmountRows = 0;
  const records = table.rows.map(function(row, i) {
    const date = parseDate_(pick_(row, idx, ['Order Date']));
    const gross = parseAmount_(pick_(row, idx, ['Gross']));
    const srp = parseAmount_(pick_(row, idx, ['SRP']));
    if (!date) invalidDateRows++;
    if (gross === null || srp === null) invalidAmountRows++;
    return {
      date: date,
      transactionId: safeString_(pick_(row, idx, ['POS'])) || 'ROW-' + (i + 2),
      staff: normalizeStaff_(pick_(row, idx, ['ERO'])),
      customer: safeString_(pick_(row, idx, ['Customer Name'])),
      product: safeString_(pick_(row, idx, ['Article Desc', 'Type 2'])),
      brand: safeString_(pick_(row, idx, ['Brand'])),
      itemGroup: safeString_(pick_(row, idx, ['Item Group'])),
      itemGroup2: safeString_(pick_(row, idx, ['Item Group 2'])),
      itemGroupDesc: safeString_(pick_(row, idx, ['item_group_desc', 'Item Group Description'])),
      appleCategory: safeString_(pick_(row, idx, ['Cat Apple'])),
      quantity: parseAmount_(pick_(row, idx, ['Quantity'])),
      price: parseAmount_(pick_(row, idx, ['Price'])),
      discount: parseAmount_(pick_(row, idx, ['Discount'])),
      srp: srp,
      gross: gross
    };
  }).filter(function(r) { return r.date !== null; });
  return { records: records, invalidDateRows: invalidDateRows, invalidAmountRows: invalidAmountRows, minDate: minDate_(records), maxDate: maxDate_(records) };
}

function readPayments_() {
  const table = readRows_(APP.SHEETS.PAYMENT);
  const idx = headerIndex_(table.headers);
  requiredHeaders_(idx, ['Transaction Date', 'POS Number / Order Number', 'PAYMENT', 'Amount main Issuer'], APP.SHEETS.PAYMENT);
  let invalidDateRows = 0;
  const records = table.rows.map(function(row, i) {
    const date = parseDate_(pick_(row, idx, ['Transaction Date']));
    if (!date) invalidDateRows++;
    return {
      date: date,
      transactionId: safeString_(pick_(row, idx, ['POS Number / Order Number'])) || 'PAY-' + (i + 2),
      paymentMethod: safeString_(pick_(row, idx, ['PAYMENT'])) || 'Tidak diketahui',
      paymentType: safeString_(pick_(row, idx, ['TYPE 2'])),
      issuer: safeString_(pick_(row, idx, ['Main Issuer Desc.', 'Bank Name'])),
      amount: parseAmount_(pick_(row, idx, ['Amount main Issuer'])),
      bank: safeString_(pick_(row, idx, ['Bank Name', 'Main Issuer Desc.'])),
      customer: safeString_(pick_(row, idx, ['Customer Name'])),
      promotion: safeString_(pick_(row, idx, ['Promotion Name']))
    };
  }).filter(function(r) { return r.date !== null; });
  return { records: records, invalidDateRows: invalidDateRows, minDate: minDate_(records), maxDate: maxDate_(records) };
}

function readStaffMaster_() {
  const table = readRows_(APP.SHEETS.STAFF);
  const idx = headerIndex_(table.headers);
  const nameIndex = idx[normalizeHeader_('Nama')] != null ? idx[normalizeHeader_('Nama')] : idx[normalizeHeader_('Name')];
  if (nameIndex == null) throw new Error('Header Nama/Name tidak ditemukan di sheet Staff.');
  const photoAliases = ['Foto URL', 'Photo URL', 'Image URL', 'Profile Photo', 'Foto', 'Photo'];
  let photoColumn = '';
  for (let i = 0; i < photoAliases.length; i++) if (idx[normalizeHeader_(photoAliases[i])] != null) { photoColumn = photoAliases[i]; break; }
  const records = table.rows.map(function(row) {
    const name = safeString_(row[nameIndex]);
    if (!name) return null;
    const photoRaw = photoColumn ? safeString_(pick_(row, idx, [photoColumn])) : '';
    return {
      nik: safeString_(pick_(row, idx, ['NIK', 'Employee ID'])),
      name: name,
      role: safeString_(pick_(row, idx, ['Posisi', 'Position', 'Jabatan', 'Role'])),
      status: safeString_(pick_(row, idx, ['Status', 'Employment Status'])),
      photoUrl: normalizePhotoUrl_(photoRaw)
    };
  }).filter(Boolean);
  return { records: records, headers: table.headers, photoColumn: photoColumn };
}


/** Read portrait files from the user-provided Drive folder. Matching is by filename. */
function readFolderPhotoMap_() {
  const map = {};
  if (!APP.STAFF_PHOTO_FOLDER_ID) return map;
  try {
    const folder = DriveApp.getFolderById(APP.STAFF_PHOTO_FOLDER_ID);
    const files = folder.getFiles();
    while (files.hasNext()) {
      const file = files.next();
      const mime = safeString_(file.getMimeType()).toLowerCase();
      if (mime.indexOf('image/') !== 0) continue;
      const fileName = safeString_(file.getName());
      const key = normalizePhotoName_(fileName);
      if (!key) continue;
      map[key] = {
        name: fileName,
        url: 'https://drive.google.com/uc?export=view&id=' + file.getId(),
        updated: file.getLastUpdated ? file.getLastUpdated().getTime() : 0
      };
    }
  } catch (err) {
    console.warn('Folder foto staff tidak dapat dibaca: ' + err.message);
  }
  return map;
}

function normalizePhotoName_(value) {
  return safeString_(value)
    .replace(/\.(jpe?g|png|webp|gif|heic)$/i, '')
    .toLowerCase()
    .replace(/\b(foto|photo|profile|portrait|staff|employee|ibox)\b/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .replace(/\s+/g, ' ');
}

function findFolderPhotoUrl_(personName, photoMap) {
  photoMap = photoMap || {};
  const target = normalizePhotoName_(personName);
  if (!target) return '';
  if (photoMap[target]) return photoMap[target].url;
  const targetTokens = target.split(' ').filter(function(t) { return t.length > 1; });
  let best = null, bestScore = 0;
  Object.keys(photoMap).forEach(function(key) {
    if (!key) return;
    if (key.length >= 4 && (target.indexOf(key) >= 0 || key.indexOf(target) >= 0)) {
      const score = Math.min(key.length, target.length) + 100;
      if (score > bestScore) { bestScore = score; best = photoMap[key]; }
      return;
    }
    const tokens = key.split(' ').filter(function(t) { return t.length > 1; });
    const matches = targetTokens.filter(function(t) { return tokens.indexOf(t) >= 0; }).length;
    if (matches > bestScore) { bestScore = matches; best = photoMap[key]; }
  });
  return best && bestScore >= (targetTokens.length > 1 ? 2 : 1) ? best.url : '';
}

function readStock_() {
  const table = readRows_(APP.SHEETS.STOCK);
  const idx = headerIndex_(table.headers);
  requiredHeaders_(idx, ['Material', 'Material description', 'Plant'], APP.SHEETS.STOCK);
  const records = table.rows.map(function(row) {
    const material = safeString_(pick_(row, idx, ['Material']));
    if (!material) return null;
    return {
      material: material,
      description: safeString_(pick_(row, idx, ['Material description', 'Description'])),
      plant: safeString_(pick_(row, idx, ['Plant'])),
      plantName: safeString_(pick_(row, idx, ['Name 1', 'Plant Name'])),
      unrestricted: parseAmount_(pick_(row, idx, ['Unrestricted'] )) || 0,
      reserved: parseAmount_(pick_(row, idx, ['ATP Reservation/Unprocessed Sales', 'Reserved'])) || 0,
      actual: parseAmount_(pick_(row, idx, ['Actual Inventory', 'Stock'])),
      unit: safeString_(pick_(row, idx, ['Base Unit of Measure', 'Unit'])),
      group: safeString_(pick_(row, idx, ['Material Group'])),
      groupDesc: safeString_(pick_(row, idx, ['Material Group Desc.'])),
      mch1Description: safeString_(pick_(row, idx, ['MCH 1 Description'])),
      mch2Description: safeString_(pick_(row, idx, ['MCH 2 Description'])),
      brand: safeString_(pick_(row, idx, ['Brand'])),
      brandName: safeString_(pick_(row, idx, ['Brand Name']))
    };
  }).filter(Boolean);
  return { records: records, headers: table.headers };
}

function readTarget_() {
  const table = readRows_(APP.SHEETS.TARGET);
  if (!table.headers.length) return { available: false, storeTarget: null, categories: [], staff: [], headers: [] };
  const headers = table.headers;
  const idx = headerIndex_(headers);
  const categoryRows = [];
  const staffRows = [];
  let storeTarget = null;
  let staffOverallTotal = null;
  table.rows.forEach(function(row) {
    const category = safeString_(pick_(row, idx, ['Category']));
    const targetValue = parseAmount_(pick_(row, idx, ['Target Store']));
    if (category && normalizeHeader_(category) === 'total category') storeTarget = scaleAmount_(targetValue);
    else if (category && normalizeHeader_(category) !== 'grand total' && targetValue !== null) {
      categoryRows.push({ category: category, group: safeString_(pick_(row, idx, ['Group'])), target: scaleAmount_(targetValue) });
    }
    const staffName = safeString_(pick_(row, idx, ['Nama Staff', 'Staff Name']));
    if (staffName && normalizeHeader_(staffName) === 'grand total') staffOverallTotal = scaleAmount_(parseAmount_(pick_(row, idx, ['Overall'])));
    else if (staffName) {
      const categoryTargets = {};
      headers.forEach(function(h, col) {
        if (col >= 6 && h) {
          const value = parseAmount_(row[col]);
          if (value !== null) categoryTargets[h] = scaleAmount_(value);
        }
      });
      staffRows.push({ name: staffName, overall: scaleAmount_(parseAmount_(pick_(row, idx, ['Overall']))), categories: categoryTargets });
    }
  });
  if (storeTarget === null && categoryRows.length) storeTarget = categoryRows.reduce(function(sum, r) { return sum + r.target; }, 0);
  return {
    available: true, headers: headers, categories: categoryRows, staff: staffRows,
    storeTarget: storeTarget, staffOverallTotal: staffOverallTotal,
    hasPeriod: !!(idx[normalizeHeader_('Month')] != null || idx[normalizeHeader_('Period')] != null || idx[normalizeHeader_('Tanggal')] != null),
    periodNote: (idx[normalizeHeader_('Month')] != null || idx[normalizeHeader_('Period')] != null || idx[normalizeHeader_('Tanggal')] != null)
      ? 'Kolom periode terdeteksi pada sheet Target. Pastikan target yang tersimpan memang untuk periode yang sedang dipilih. Nilai target dikonversi dari ribuan ke Rupiah penuh (×1.000).'
      : 'Sheet Target saat ini tidak memiliki kolom periode/bulan. Target berlaku sebagai nilai acuan tunggal sampai diperbarui. Nilai target dikonversi dari ribuan ke Rupiah penuh (×1.000).'
  };
}

function staffCategoryLabel_(record) {
  const primary = safeString_(record.itemGroup).toLowerCase();
  const secondary = safeString_(record.itemGroup2).toLowerCase();
  const apple = safeString_(record.appleCategory).toLowerCase();
  const detail = safeString_(record.itemGroupDesc).toLowerCase();
  if (detail.indexOf('tecprotec') !== -1 || primary === 'boltech' || secondary === 'boltech') return 'TecProtec';
  if (primary === 'operator' || secondary === 'operator' || detail.indexOf('postpaid-') !== -1 || detail.indexOf('prepaid-') !== -1) return 'Operator';
  if (primary === 'accessories' || secondary === 'accessories' || apple === 'accessories') return 'Aksesoris';
  if (apple === 'iphone' || secondary === 'handphone' || detail.indexOf('smartphone-') === 0) return 'Smartphone';
  if (apple === 'ipad' || secondary === 'tablet' || detail.indexOf('tablet-') === 0) return 'Tablet';
  if (apple === 'macbook' || apple === 'imac' || secondary === 'laptop' || detail.indexOf('laptop-') === 0) return 'Laptop';
  if (apple === 'watch' || detail.indexOf('smart watch-') === 0) return 'Watch';
  return 'Other';
}

function classifyAppleStock_(record) {
  // Prefer the spreadsheet's actual product taxonomy. Matching product names alone
  // would incorrectly include iPhone/iPad cases, tempered glass, watch bands and chargers.
  const group = safeString_(record.groupDesc).toLowerCase();
  if (group === 'smartphone-aple' || group === 'mblphns-demo-apple') return 'iPhone';
  if (group === 'tablet-apple' || group === 'tablet-demo-apple') return 'iPad';
  if (group === 'laptop-aple') return 'MacBook';
  if (group === 'smart watch-aple' || group === 'wearable-demo-app') return 'Apple Watch';
  return '';
}

function normalizePhotoUrl_(value) {
  const s = safeString_(value);
  if (!s) return '';
  const match = s.match(/drive\.google\.com\/file\/d\/([a-zA-Z0-9_-]+)/) || s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) return 'https://drive.google.com/uc?export=view&id=' + match[1];
  return s;
}

function drivePhotoToDataUrl_(value) {
  const s = safeString_(value);
  if (!s) return '';
  if (/^data:image\//i.test(s)) return s;
  const isUrl = /^https?:\/\//i.test(s);
  const isDrive = !isUrl || /drive\.google\.com|docs\.google\.com|googleusercontent\.com/i.test(s);
  const match = s.match(/\/file\/d\/([a-zA-Z0-9_-]{20,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{20,})/) || (!isUrl && s.match(/^([a-zA-Z0-9_-]{25,})$/));
  if (!isDrive || !match) return s;
  const id = match[1];
  const cache = CacheService.getScriptCache();
  try {
    const hit = cache.get('img_' + id);
    if (hit) return hit;
  } catch (e) {}
  try {
    const blob = DriveApp.getFileById(id).getBlob();
    const ct = blob.getContentType() || 'image/jpeg';
    const dataUrl = 'data:' + ct + ';base64,' + Utilities.base64Encode(blob.getBytes());
    try { if (dataUrl.length < 95000) cache.put('img_' + id, dataUrl, 21600); } catch (e) {}
    return dataUrl;
  } catch (e) {
    return 'https://lh3.googleusercontent.com/d/' + id;
  }
}

function aggregateStockBy_(rows, field) {
  const groups = {};
  rows.forEach(function(r) {
    const label = safeString_(r[field]) || 'Tidak diketahui';
    if (!groups[label]) groups[label] = { label: label, actual: 0, unrestricted: 0, items: 0 };
    groups[label].actual += Number(r.actual || 0);
    groups[label].unrestricted += Number(r.unrestricted || 0);
    groups[label].items++;
  });
  return Object.keys(groups).map(function(k) { return groups[k]; }).sort(function(a,b) { return b.actual-a.actual; });
}

function readBreakdown_() {
  const table = readRows_(APP.SHEETS.BREAKDOWN);
  const values = [table.headers].concat(table.rows);
  const title = values[0] ? safeString_(values[0][0]) : '';
  const subtitle = values[1] ? safeString_(values[1][0]) : '';
  const staff = [];
  for (let i = 0; i < values.length - 1; i++) {
    const name = safeString_(values[i][0]);
    if (!name || normalizeHeader_(values[i + 1][0]) !== 'kategori / kpi') continue;
    const defaultCols = ['Kategori / KPI', 'Fokus', 'Target', 'MtD', 'Qty', 'AR', 'Est Closing', '% Est', 'Status'];
    const rawHeaderRow = values[i + 1] || [];
    const headerLen = Math.max(rawHeaderRow.length, defaultCols.length);
    const headers = [];
    for (let c = 0; c < headerLen; c++) {
      headers.push(safeString_(rawHeaderRow[c]) || defaultCols[c] || '');
    }
    const idx = headerIndex_(headers);
    const kpis = [];
    for (let j = i + 2; j < values.length; j++) {
      const category = safeString_(values[j][0]);
      if (!category) break;
      if (j + 1 < values.length && normalizeHeader_(values[j + 1][0]) === 'kategori / kpi') break;
      kpis.push({
        category: category,
        focus: safeString_(pick_(values[j], idx, ['Fokus'])),
        target: scaleAmount_(parseAmount_(pick_(values[j], idx, ['Target']))),
        mtd: scaleAmount_(parseAmount_(pick_(values[j], idx, ['MtD']))),
        quantity: parseAmount_(pick_(values[j], idx, ['Qty'])),
        ar: parsePercent_(pick_(values[j], idx, ['AR'])),
        estimatedClosing: scaleAmount_(parseAmount_(pick_(values[j], idx, ['Est Closing']))),
        estimatedPercent: parsePercent_(pick_(values[j], idx, ['% Est'])),
        status: safeString_(pick_(values[j], idx, ['Status']))
      });
    }
    staff.push({ name: name, kpis: kpis });
  }
  // Map any unmatched block header (e.g. typo "Status" on row 56) to remaining staff from Staff sheet
  try {
    const master = readStaffMaster_().list || [];
    const known = master.map(function(s) { return s.name; }).filter(Boolean);
    const used = {};
    staff.forEach(function(b) {
      const hit = known.filter(function(n) { return normalizePerson_(n) === normalizePerson_(b.name); })[0];
      if (hit) { b.name = hit; used[normalizePerson_(hit)] = true; }
    });
    const remaining = known.filter(function(n) { return !used[normalizePerson_(n)]; });
    staff.forEach(function(b) {
      if (!used[normalizePerson_(b.name)] && remaining.length) {
        b.name = remaining.shift();
        used[normalizePerson_(b.name)] = true;
      }
    });
  } catch (e) {}
  return { title: title, subtitle: subtitle, staff: staff };
}

/* ----------------------- Aggregation ----------------------- */
function normalizeMetric_(metric) { return String(metric || APP.DEFAULT_METRIC).toUpperCase() === 'SRP' ? 'SRP' : 'Gross'; }
function amountFor_(row, metric) { return metric === 'SRP' ? row.srp : row.gross; }
function summarizeSales_(rows, metric) {
  let totalSales = 0, quantity = 0, validAmountRows = 0;
  const transactions = {};
  rows.forEach(function(r) {
    const value = amountFor_(r, metric);
    if (value !== null && Number.isFinite(value)) { totalSales += value; validAmountRows++; }
    if (r.quantity !== null) quantity += r.quantity;
    if (r.transactionId) transactions[r.transactionId] = true;
  });
  const transactionCount = Object.keys(transactions).length;
  return { totalSales: totalSales, transactionRows: rows.length, validAmountRows: validAmountRows, quantity: quantity, transactionCount: transactionCount, averageTransactionValue: transactionCount ? totalSales / transactionCount : null };
}
function aggregateSalesBy_(rows, metric, field) {
  const groups = {};
  rows.forEach(function(r) {
    const label = safeString_(r[field]) || 'Tidak terklasifikasi';
    const value = amountFor_(r, metric);
    if (!groups[label]) groups[label] = { label: label, value: 0, rows: 0, quantity: 0, transactions: {} };
    if (value !== null) groups[label].value += value;
    if (r.quantity !== null) groups[label].quantity += r.quantity;
    groups[label].rows++;
    groups[label].transactions[r.transactionId] = true;
  });
  return Object.keys(groups).map(function(key) {
    const item = groups[key];
    item.transactionCount = Object.keys(item.transactions).length;
    delete item.transactions;
    return item;
  }).sort(function(a, b) { return b.value - a.value; });
}
function aggregateSalesByDate_(rows, metric) {
  const groups = {};
  rows.forEach(function(r) {
    const value = amountFor_(r, metric);
    if (value === null) return;
    const key = isoDate_(r.date);
    groups[key] = (groups[key] || 0) + value;
  });
  return Object.keys(groups).sort().map(function(k) { return { date: k, value: groups[k] }; });
}
function aggregateSalesByMonth_(rows, metric) {
  const groups = {};
  rows.forEach(function(r) {
    const value = amountFor_(r, metric);
    if (value === null) return;
    const key = Utilities.formatDate(r.date, APP.TIME_ZONE, 'yyyy-MM');
    groups[key] = (groups[key] || 0) + value;
  });
  return Object.keys(groups).sort().map(function(k) { return { month: k, value: groups[k] }; });
}
function summarizePayments_(rows) {
  let total = 0;
  const transactions = {}, methods = {};
  rows.forEach(function(r) {
    if (r.amount !== null) total += r.amount;
    if (r.transactionId) transactions[r.transactionId] = true;
    const key = paymentMethodLabel_(r.paymentMethod);
    if (!methods[key]) methods[key] = { label: key, value: 0, rows: 0, transactions: {} };
    if (r.amount !== null) methods[key].value += r.amount;
    methods[key].rows++;
    if (r.transactionId) methods[key].transactions[r.transactionId] = true;
  });
  const byMethod = Object.keys(methods).map(function(k) {
    const m = methods[k];
    return { label: m.label, value: m.value, rows: m.rows, transactionCount: Object.keys(m.transactions).length };
  }).sort(function(a, b) { return b.value - a.value; });
  return { totalAmount: total, rows: rows.length, transactionCount: Object.keys(transactions).length, byMethod: byMethod };
}
function aggregatePaymentsByDate_(rows) {
  const groups = {};
  rows.forEach(function(r) { if (r.amount === null) return; const k = isoDate_(r.date); groups[k] = (groups[k] || 0) + r.amount; });
  return Object.keys(groups).sort().map(function(k) { return { date: k, value: groups[k] }; });
}

/* ----------------------- Period / filter helpers ----------------------- */
function resolvePeriod_(filters, records) {
  if (!records || !records.length) throw new Error('Data tidak memiliki tanggal yang valid.');
  filters = filters || {};
  const min = minDate_(records), max = maxDate_(records);
  const mode = filters.periodMode || (filters.from || filters.to ? 'custom' : 'month');
  if (mode === 'month') {
    const monthKey = safeString_(filters.month) || Utilities.formatDate(max, APP.TIME_ZONE, 'yyyy-MM');
    const parts = monthKey.split('-');
    const year = Number(parts[0]), month = Number(parts[1]);
    if (!year || !month || month < 1 || month > 12) throw new Error('Format bulan tidak valid.');
    const start = new Date(year, month - 1, 1);
    const endMonth = new Date(year, month, 0);
    const isLatestMonth = max.getFullYear() === year && max.getMonth() === month - 1;
    return { start: dayStart_(start), end: dayEnd_(isLatestMonth ? max : endMonth), mode: 'month', monthKey: monthKey };
  }
  if (mode === 'week') {
    const weekStart = parseDate_(filters.weekStart) || mondayOf_(max);
    const sunday = new Date(weekStart); sunday.setDate(sunday.getDate() + 6);
    const isLatestWeek = max >= weekStart && max <= dayEnd_(sunday);
    return { start: dayStart_(weekStart), end: dayEnd_(isLatestWeek ? max : sunday), mode: 'week', weekStart: dayStart_(weekStart) };
  }
  let start = filters.from ? parseDate_(filters.from) : min;
  let end = filters.to ? parseDate_(filters.to) : max;
  if (filters.allHistory === true) { start = min; end = max; }
  start = dayStart_(start); end = dayEnd_(end);
  if (start.getTime() > end.getTime()) throw new Error('Tanggal mulai tidak boleh melewati tanggal akhir.');
  return { start: start, end: end, mode: 'custom' };
}
function previousPeriod_(period) {
  if (period.mode === 'month') return previousMonthPeriod_(period);
  if (period.mode === 'week') return previousWeekPeriod_(period);
  const days = Math.max(1, Math.round((dayStart_(period.end).getTime() - dayStart_(period.start).getTime()) / 86400000) + 1);
  const end = new Date(period.start); end.setDate(end.getDate() - 1);
  const start = new Date(end); start.setDate(start.getDate() - days + 1);
  return { start: dayStart_(start), end: dayEnd_(end), mode: 'custom' };
}
function mondayOf_(date) {
  const d = dayStart_(date);
  const day = d.getDay();
  d.setDate(d.getDate() - ((day + 6) % 7));
  return d;
}
function isoWeekNumber_(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.ceil((((d - yearStart) / 86400000) + 1) / 7);
}
function isoWeekYear_(date) {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  return d.getUTCFullYear();
}
function previousMonthPeriod_(period) {
  const start = period.start;
  const prevStart = new Date(start.getFullYear(), start.getMonth() - 1, 1);
  const currentMonthEnd = new Date(start.getFullYear(), start.getMonth() + 1, 0);
  const isPartial = dayStart_(period.end).getTime() < dayStart_(currentMonthEnd).getTime();
  let prevEnd;
  if (isPartial) {
    const elapsed = Math.max(1, period.end.getDate());
    prevEnd = new Date(prevStart.getFullYear(), prevStart.getMonth(), Math.min(elapsed, new Date(prevStart.getFullYear(), prevStart.getMonth() + 1, 0).getDate()));
  } else prevEnd = new Date(prevStart.getFullYear(), prevStart.getMonth() + 1, 0);
  return { start: dayStart_(prevStart), end: dayEnd_(prevEnd), mode: 'month' };
}
function previousWeekPeriod_(period) {
  const start = period.weekStart || mondayOf_(period.start);
  const previousStart = new Date(start); previousStart.setDate(previousStart.getDate() - 7);
  const elapsedDays = Math.max(1, Math.floor((dayStart_(period.end) - dayStart_(start)) / 86400000) + 1);
  const previousEnd = new Date(previousStart); previousEnd.setDate(previousEnd.getDate() + Math.min(6, elapsedDays - 1));
  return { start: dayStart_(previousStart), end: dayEnd_(previousEnd), mode: 'week', weekStart: dayStart_(previousStart) };
}
function monthlyPeriodForFilter_(filters, period, records) {
  filters = filters || {};
  let year, month;
  if (filters.periodMode === 'month' && filters.month) {
    const p = filters.month.split('-'); year = Number(p[0]); month = Number(p[1]);
  } else if (filters.periodMode === 'week' && filters.weekStart) {
    const d = parseDate_(filters.weekStart); year = d.getFullYear(); month = d.getMonth() + 1;
  } else { year = period.end.getFullYear(); month = period.end.getMonth() + 1; }
  const start = new Date(year, month - 1, 1);
  const monthEnd = new Date(year, month, 0);
  const max = maxDate_(records);
  const sameMonth = max.getFullYear() === year && max.getMonth() === month - 1;
  return { start: dayStart_(start), end: dayEnd_(sameMonth ? max : monthEnd), mode: 'month', monthKey: year + '-' + String(month).padStart(2, '0') };
}
function weeklyPeriodForFilter_(filters, period, records) {
  filters = filters || {};
  const anchor = filters.periodMode === 'week' && filters.weekStart ? parseDate_(filters.weekStart) : period.end;
  const start = mondayOf_(anchor);
  const sunday = new Date(start); sunday.setDate(sunday.getDate() + 6);
  const max = maxDate_(records);
  const isLatestWeek = max >= start && max <= dayEnd_(sunday);
  return { start: start, end: dayEnd_(isLatestWeek ? max : sunday), mode: 'week', weekStart: start };
}
function getPeriodOptions_(records) {
  const months = {}, weeks = {};
  records.forEach(function(r) {
    const monthKey = Utilities.formatDate(r.date, APP.TIME_ZONE, 'yyyy-MM');
    months[monthKey] = true;
    const monday = mondayOf_(r.date);
    const key = isoDate_(monday);
    weeks[key] = { start: key, year: isoWeekYear_(monday), week: isoWeekNumber_(monday), label: 'W' + String(isoWeekNumber_(monday)).padStart(2, '0') + ' (' + isoWeekYear_(monday) + ') · ' + Utilities.formatDate(monday, APP.TIME_ZONE, 'dd MMM yyyy') };
  });
  return {
    months: Object.keys(months).sort().reverse().map(function(key) { return { value: key, label: Utilities.formatDate(parseDate_(key + '-01'), APP.TIME_ZONE, 'MMMM yyyy') }; }),
    weeks: Object.keys(weeks).sort().reverse().map(function(key) { return weeks[key]; })
  };
}
function buildMonthlyTarget_(target, actual, period, records) {
  const targetValue = target && target.storeTarget != null ? target.storeTarget : null;
  const daysInMonth = new Date(period.start.getFullYear(), period.start.getMonth() + 1, 0).getDate();
  const max = maxDate_(records);
  const sameMonth = max.getFullYear() === period.start.getFullYear() && max.getMonth() === period.start.getMonth();
  const daysElapsed = sameMonth ? Math.max(1, Math.min(daysInMonth, max.getDate())) : daysInMonth;
  const estimate = actual === null || actual === undefined ? null : (daysElapsed ? actual / daysElapsed * daysInMonth : null);
  return {
    target: targetValue, actual: actual, estimate: estimate,
    achievement: targetValue ? actual / targetValue : null,
    estimateAchievement: targetValue && estimate != null ? estimate / targetValue : null,
    gap: targetValue != null && estimate != null ? estimate - targetValue : null,
    daysElapsed: daysElapsed, daysInMonth: daysInMonth,
    remainingDays: Math.max(0, daysInMonth - daysElapsed),
    monthLabel: Utilities.formatDate(period.start, APP.TIME_ZONE, 'MMMM yyyy'),
    targetAvailable: targetValue != null,
    targetNote: target && target.periodNote ? target.periodNote : 'Target tidak tersedia.'
  };
}

function buildTargetPace_(targetSource, monthTarget, monthPeriod, salesRecords, eventRows, paceSettings) {
  const target = Number(monthTarget.target || 0);
  const actual = Number(monthTarget.actual || 0);
  const daysInMonth = Number(monthTarget.daysInMonth || 0);
  const daysElapsed = Number(monthTarget.daysElapsed || 0);
  const remainingDays = Math.max(0, daysInMonth - daysElapsed);
  const achievement = target > 0 ? actual / target : null;
  const remainingTarget = target > 0 ? Math.max(0, target - actual) : null;
  const averageDailyNow = daysElapsed > 0 ? actual / daysElapsed : null;
  const baselineRequiredDaily = remainingDays > 0 && remainingTarget != null ? remainingTarget / remainingDays : null;
  const settings = paceSettings || { available: false, byDate: {}, byType: {} };
  const allDays = [];
  for (let day = 1; day <= daysInMonth; day++) {
    const date = new Date(monthPeriod.start.getFullYear(), monthPeriod.start.getMonth(), day);
    allDays.push({ date: isoDate_(date), weight: dailyPaceWeight_(date, eventRows || [], settings) });
  }
  const totalMonthWeight = allDays.reduce(function(sum, item) { return sum + item.weight; }, 0);
  const elapsedWeight = allDays.slice(0, daysElapsed).reduce(function(sum, item) { return sum + item.weight; }, 0);
  allDays.forEach(function(item) { item.plannedTarget = totalMonthWeight > 0 && target > 0 ? target * item.weight / totalMonthWeight : null; });
  const futureDates = allDays.slice(daysElapsed).map(function(item) { return { date: item.date, weight: item.weight }; });
  const futureWeight = futureDates.reduce(function(sum, item) { return sum + item.weight; }, 0);
  futureDates.forEach(function(item) { item.requiredTarget = futureWeight > 0 && remainingTarget != null ? remainingTarget * item.weight / futureWeight : null; });
  const requiredByDate = {};
  futureDates.forEach(function(item) { requiredByDate[item.date] = item.requiredTarget; });
  allDays.forEach(function(item) { if (Object.prototype.hasOwnProperty.call(requiredByDate, item.date)) item.requiredTarget = requiredByDate[item.date]; });
  const hasPaydayEvent = (eventRows || []).some(function(event) { return /payday|gajian/i.test(event.type + ' ' + event.title); });
  const weighted = !!(settings.available && (Object.keys(settings.byDate || {}).length || Object.keys(settings.byType || {}).length));
  const expectedPercent = totalMonthWeight > 0 ? elapsedWeight / totalMonthWeight : (daysInMonth ? daysElapsed / daysInMonth : null);
  return {
    available: targetSource && targetSource.storeTarget != null,
    expectedPercent: expectedPercent,
    actualPercent: achievement,
    aheadBehind: achievement != null && expectedPercent != null ? achievement - expectedPercent : null,
    remainingTarget: remainingTarget,
    remainingDays: remainingDays,
    requiredDailyAverage: baselineRequiredDaily,
    weightedDailyAverage: futureWeight > 0 && remainingTarget != null ? remainingTarget / remainingDays : null,
    currentDailyAverage: averageDailyNow,
    weighted: weighted,
    totalMonthWeight: totalMonthWeight,
    dailyPlan: allDays,
    dailyAllocations: futureDates,
    note: weighted ? 'Ekspektasi progres dan target harian mengikuti bobot tanggal yang dikonfigurasi.' : 'Belum ada bobot khusus; target harian dibagi rata ke seluruh hari.'
  };
}

function dailyPaceWeight_(date, events, settings) {
  const dateKey = isoDate_(date);
  if (settings.byDate && Number(settings.byDate[dateKey]) > 0) return Number(settings.byDate[dateKey]);
  const dayType = (date.getDay() === 0 || date.getDay() === 6) ? 'weekend' : 'weekday';
  const isPayday = (events || []).some(function(event) { return event.date === dateKey && /payday|gajian/i.test(event.type + ' ' + event.title); });
  const typeKey = isPayday ? 'payday' : dayType;
  const value = settings.byType && Number(settings.byType[typeKey]);
  return value > 0 ? value : 1;
}

function buildDailyTrendComparison_(currentRows, previousRows, metric, monthPeriod, monthTarget, eventRows, pace) {
  const actualMap = {}, previousMap = {};
  aggregateSalesByDate_(currentRows, metric).forEach(function(item) { actualMap[item.date] = item.value; });
  aggregateSalesByDate_(previousRows, metric).forEach(function(item) { previousMap[item.date.slice(8, 10)] = item.value; });
  const daysInMonth = Number(monthTarget.daysInMonth || 0);
  const daysElapsed = Number(monthTarget.daysElapsed || daysInMonth);
  const targetDaily = monthTarget.target != null && daysInMonth ? Number(monthTarget.target) / daysInMonth : null;
  const plannedByDate = {};
  (pace && pace.dailyPlan || []).forEach(function(item) { plannedByDate[item.date] = { planned: item.plannedTarget, required: item.requiredTarget }; });
  const averageDaily = daysElapsed ? Number(monthTarget.actual || 0) / daysElapsed : null;
  const todayCutoff = dayStart_(monthPeriod.end);
  const eventsByDate = {};
  (eventRows || []).forEach(function(event) { if (!eventsByDate[event.date]) eventsByDate[event.date] = []; eventsByDate[event.date].push(event); });
  const points = [];
  for (let day = 1; day <= daysInMonth; day++) {
    const date = new Date(monthPeriod.start.getFullYear(), monthPeriod.start.getMonth(), day);
    const dateKey = isoDate_(date);
    const included = date.getTime() <= todayCutoff.getTime();
    points.push({
      date: dateKey,
      day: day,
      actual: included ? Number(actualMap[dateKey] || 0) : null,
      previousMonth: previousMap[String(day).padStart(2, '0')] != null ? previousMap[String(day).padStart(2, '0')] : null,
      targetDaily: plannedByDate[dateKey] ? (included || plannedByDate[dateKey].required == null ? plannedByDate[dateKey].planned : plannedByDate[dateKey].required) : targetDaily,
      averageDaily: averageDaily,
      events: eventsByDate[dateKey] || [],
      holiday: (eventsByDate[dateKey] || []).some(function(event) { return /holiday|libur|tanggal merah/i.test(event.type); })
    });
  }
  const anomalyPoints = [];
  points.forEach(function(point, index) {
    if (point.actual == null || index < 3) return;
    const previousValues = points.slice(Math.max(0, index - 7), index).map(function(p) { return p.actual; }).filter(function(v) { return v != null && v > 0; });
    if (previousValues.length < 3) return;
    const baseline = previousValues.reduce(function(sum, value) { return sum + value; }, 0) / previousValues.length;
    if (baseline > 0 && point.actual < baseline * 0.5) {
      point.anomaly = true;
      point.anomalyBaseline = baseline;
      anomalyPoints.push(point.date);
    } else point.anomaly = false;
  });
  return points;
}

function buildFourWeekComparison_(records, metric, weekStart, weekEnd) {
  const currentStart = dayStart_(new Date(weekStart));
  currentStart.setDate(currentStart.getDate() - 21);
  const currentEnd = new Date(weekStart);
  currentEnd.setDate(currentEnd.getDate() + 6);
  const previousEnd = new Date(currentStart);
  previousEnd.setDate(previousEnd.getDate() - 1);
  const previousStart = new Date(previousEnd);
  previousStart.setDate(previousStart.getDate() - 27);
  const currentRows = records.filter(function(r) { return inPeriod_(r.date, dayStart_(currentStart), dayEnd_(currentEnd)); });
  const previousRows = records.filter(function(r) { return inPeriod_(r.date, dayStart_(previousStart), dayEnd_(previousEnd)); });
  const currentTotal = summarizeSales_(currentRows, metric).totalSales;
  const previousTotal = summarizeSales_(previousRows, metric).totalSales;
  const currentRange = periodLabel_(currentStart, currentEnd);
  const previousRange = periodLabel_(previousStart, previousEnd);
  return {
    currentTotal: currentTotal,
    previousTotal: previousTotal,
    currentStart: isoDate_(currentStart),
    currentEnd: isoDate_(currentEnd),
    previousStart: isoDate_(previousStart),
    previousEnd: isoDate_(previousEnd),
    currentRange: currentRange,
    previousRange: previousRange,
    currentLabel: '4 minggu terakhir',
    previousLabel: '4 minggu sebelumnya'
  };
}

function readOptionalRows_(name) {
  try {
    const sheet = getSpreadsheet_().getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 1 || sheet.getLastColumn() < 1) return { available: false, headers: [], rows: [] };
    const values = sheet.getRange(1, 1, sheet.getLastRow(), sheet.getLastColumn()).getValues();
    return { available: true, headers: values[0].map(function(v) { return safeString_(v); }), rows: values.slice(1) };
  } catch (err) {
    console.warn('Optional sheet ' + name + ' tidak dapat dibaca: ' + err.message);
    return { available: false, headers: [], rows: [] };
  }
}

function readCalendarEvents_() {
  const table = readOptionalRows_(APP.OPTIONAL_SHEETS.EVENTS);
  if (!table.available) return [];
  const idx = headerIndex_(table.headers);
  return table.rows.map(function(row) {
    const date = parseDate_(pick_(row, idx, ['Date', 'Tanggal', 'Event Date', 'Tanggal Event']));
    if (!date) return null;
    return {
      date: isoDate_(date),
      title: safeString_(pick_(row, idx, ['Event', 'Title', 'Nama Event', 'Judul'])) || 'Event',
      type: safeString_(pick_(row, idx, ['Type', 'Category', 'Jenis', 'Kategori'])) || 'Event',
      description: safeString_(pick_(row, idx, ['Description', 'Keterangan', 'Catatan']))
    };
  }).filter(Boolean);
}

function readPaceSettings_() {
  const table = readOptionalRows_(APP.OPTIONAL_SHEETS.PACE);
  const result = { available: table.available, byDate: {}, byType: {} };
  if (!table.available) return result;
  const idx = headerIndex_(table.headers);
  table.rows.forEach(function(row) {
    const date = parseDate_(pick_(row, idx, ['Date', 'Tanggal']));
    const type = normalizeHeader_(pick_(row, idx, ['Day Type', 'Type', 'Jenis Hari']));
    const weight = parseAmount_(pick_(row, idx, ['Weight', 'Bobot', 'Multiplier']));
    if (!(weight > 0)) return;
    if (date) result.byDate[isoDate_(date)] = weight;
    else if (['weekday', 'weekend', 'payday'].indexOf(type) !== -1) result.byType[type] = weight;
  });
  return result;
}

function readStockHistory_() {
  const table = readOptionalRows_(APP.OPTIONAL_SHEETS.STOCK_HISTORY);
  if (!table.available) return { available: false, records: [] };
  const idx = headerIndex_(table.headers);
  return {
    available: true,
    records: table.rows.map(function(row) {
      const date = parseDate_(pick_(row, idx, ['Last Movement Date', 'Last Movement', 'Last Sale Date', 'Tanggal Pergerakan Terakhir']));
      const material = safeString_(pick_(row, idx, ['Material', 'SKU']));
      const plant = safeString_(pick_(row, idx, ['Plant']));
      return material && date ? { material: material, plant: plant, lastMovementDate: date } : null;
    }).filter(Boolean)
  };
}

function normalizeProductKey_(value) {
  return safeString_(value).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim().replace(/\s+/g, ' ');
}

function findBreakdownTargetForCategory_(kpis, category) {
  const key = normalizeHeader_(category);
  if (!key) return null;
  return (kpis || []).find(function(item) {
    const itemCategory = normalizeHeader_(item.category);
    const itemFocus = normalizeHeader_(item.focus);
    return (itemCategory && (itemCategory === key || itemCategory.indexOf(key) !== -1 || key.indexOf(itemCategory) !== -1)) || (itemFocus && (itemFocus === key || itemFocus.indexOf(key) !== -1 || key.indexOf(itemFocus) !== -1));
  }) || null;
}

function staffPerformanceStatus_(achievement, vsTeamAverage, sales) {
  if (!(Number(sales) > 0)) return 'Belum ada sales';
  if (achievement != null && Number.isFinite(Number(achievement))) {
    if (achievement >= 1) return 'Target tercapai';
    if (achievement >= 0.8) return 'On track';
    if (vsTeamAverage != null && vsTeamAverage >= 0.1) return 'Di atas rata-rata';
    if (vsTeamAverage != null && vsTeamAverage >= -0.15) return 'Dekat rata-rata';
    if (achievement < 0.5 && (vsTeamAverage == null || vsTeamAverage < -0.2)) return 'Kritis';
    return 'Perlu dorongan';
  }
  if (vsTeamAverage != null && Number.isFinite(Number(vsTeamAverage))) {
    if (vsTeamAverage >= 0.1) return 'Di atas rata-rata';
    if (vsTeamAverage >= -0.15) return 'Dekat rata-rata';
    return 'Di bawah rata-rata';
  }
  return 'Belum ada target';
}

function paymentMethodLabel_(method) {
  const value = normalizeHeader_(method);
  if (/qris|quick response/.test(value)) return 'QRIS';
  if (/cash|tunai|cash payment/.test(value)) return 'Tunai';
  if (/debit/.test(value)) return 'Debit Card';
  if (/credit\s*card|kartu\s*kredit|^cc$/.test(value)) return 'Credit Card';
  if (/financing|finance|leasing|kredit|cicilan|installment/.test(value)) return 'Financing';
  if (/card|kartu/.test(value)) return 'Kartu Lainnya';
  return safeString_(method) || 'Tidak diketahui';
}

function isFinancingMethod_(method) {
  return paymentMethodLabel_(method) === 'Financing';
}

function buildPaymentMixTrend_(rows) {
  const grouped = {};
  (rows || []).forEach(function(row) {
    if (row.amount == null) return;
    const key = isoDate_(row.date);
    if (!grouped[key]) grouped[key] = { date: key, total: 0, credit: 0 };
    grouped[key].total += Number(row.amount || 0);
    if (isFinancingMethod_(row.paymentMethod)) grouped[key].credit += Number(row.amount || 0);
  });
  return Object.keys(grouped).sort().map(function(key) {
    const item = grouped[key];
    return { date: item.date, totalAmount: item.total, creditAmount: item.credit, creditShare: item.total ? item.credit / item.total : 0 };
  });
}

function getFinancingAnalytics_(records, monthPeriod) {
  const previous = previousMonthPeriod_(monthPeriod);
  const currentRows = records.filter(function(r) { return inPeriod_(r.date, monthPeriod.start, monthPeriod.end) && isFinancingMethod_(r.paymentMethod); });
  const previousRows = records.filter(function(r) { return inPeriod_(r.date, previous.start, previous.end) && isFinancingMethod_(r.paymentMethod); });
  const current = {}, last = {};
  currentRows.forEach(function(r) { const key = r.paymentType || 'Tidak diketahui'; current[key] = (current[key] || 0) + (r.amount || 0); });
  previousRows.forEach(function(r) { const key = r.paymentType || 'Tidak diketahui'; last[key] = (last[key] || 0) + (r.amount || 0); });
  const total = Object.keys(current).reduce(function(sum, key) { return sum + current[key]; }, 0);
  const daysInMonth = new Date(monthPeriod.start.getFullYear(), monthPeriod.start.getMonth()+1, 0).getDate();
  const max = maxDate_(records);
  const latestMonth = max.getFullYear() === monthPeriod.start.getFullYear() && max.getMonth() === monthPeriod.start.getMonth();
  const daysElapsed = latestMonth ? Math.max(1, Math.min(daysInMonth, max.getDate())) : daysInMonth;
  const providers = uniqueSorted_(Object.keys(current).concat(Object.keys(last)));
  const items = providers.map(function(name) {
    const mtd = current[name] || 0;
    const lastMonth = last[name] || 0;
    const estimate = latestMonth ? mtd / daysElapsed * daysInMonth : mtd;
    return {
      label: name, mtd: mtd, lastMonth: lastMonth, estimate: estimate,
      gap: null, gapAvailable: false,
      deltaVsLastMonth: lastMonth ? (estimate - lastMonth) : null,
      share: total ? mtd / total : 0
    };
  }).sort(function(a,b) { return b.mtd-a.mtd; });
  const insights = [];
  if (items.length) {
    const top = items[0];
    insights.push('Kontribusi MTD tertinggi berasal dari ' + top.label + ' sebesar ' + formatCurrency_(top.mtd) + '.');
    const positive = items.filter(function(x) { return x.deltaVsLastMonth != null; }).sort(function(a,b) { return b.deltaVsLastMonth-a.deltaVsLastMonth; });
    if (positive.length) insights.push((positive[0].deltaVsLastMonth >= 0 ? 'Estimasi kenaikan terbesar' : 'Penurunan estimasi paling kecil') + ' dibanding bulan lalu: ' + positive[0].label + '.');
    const lowest = items[items.length-1];
    insights.push('Kontribusi MTD terendah saat ini berasal dari ' + lowest.label + ' sebesar ' + formatCurrency_(lowest.mtd) + '.');
  } else insights.push('Belum ada transaksi dengan PAYMENT = FINANCING pada periode ini.');
  return {
    items: items, totalMtd: total,
    totalLastMonth: previousRows.reduce(function(sum,r) { return sum + (r.amount || 0); }, 0),
    totalEstimate: items.reduce(function(sum,x) { return sum + x.estimate; }, 0),
    totalShare: items.reduce(function(sum,x) { return sum + x.share; }, 0),
    targetAvailable: false,
    gapNote: 'GAP target per provider belum dapat dihitung karena sheet Target belum menyediakan target khusus financing. Delta vs Last Month ditampilkan sebagai pembanding alternatif.',
    insights: insights,
    chart: items.map(function(x) { return { label: x.label, mtd: x.mtd, lastMonth: x.lastMonth, estimate: x.estimate }; })
  };
}
function uniqueSorted_(values) {
  const seen = {};
  (values || []).forEach(function(value) { const s = safeString_(value); if (s) seen[s] = true; });
  return Object.keys(seen).sort();
}

function filterSales_(records, period, staff) {
  return records.filter(function(r) { return inPeriod_(r.date, period.start, period.end) && (!staff || normalizePerson_(r.staff) === normalizePerson_(staff)); });
}
function inPeriod_(date, start, end) { return !!date && date.getTime() >= start.getTime() && date.getTime() <= end.getTime(); }
function minDate_(rows) { return rows.reduce(function(v, r) { return !v || r.date < v ? r.date : v; }, null); }
function maxDate_(rows) { return rows.reduce(function(v, r) { return !v || r.date > v ? r.date : v; }, null); }
function percentChange_(current, previous) { if (previous === null || previous === undefined || previous === 0) return null; return (current - previous) / Math.abs(previous) * 100; }

/* ----------------------- Parsing / formatting ----------------------- */
function parseDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return new Date(value.getFullYear(), value.getMonth(), value.getDate());
  if (typeof value === 'number' && Number.isFinite(value)) {
    const d = new Date(1899, 11, 30); d.setDate(d.getDate() + Math.floor(value));
    return new Date(d.getFullYear(), d.getMonth(), d.getDate());
  }
  const s = String(value == null ? '' : value).trim();
  if (!s) return null;
  let m = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})$/);
  if (m) {
    const day = Number(m[1]), month = Number(m[2]); let year = Number(m[3]);
    if (year < 100) year += 2000;
    const d = new Date(year, month - 1, day);
    return d.getFullYear() === year && d.getMonth() === month - 1 && d.getDate() === day ? d : null;
  }
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) {
    const year = Number(m[1]), month = Number(m[2]), day = Number(m[3]);
    const d = new Date(year, month - 1, day);
    return d.getFullYear() === year && d.getMonth() === month - 1 && d.getDate() === day ? d : null;
  }
  return null;
}

/**
 * Currency parser for Indonesian and international numeric formats.
 * 21.249.000 -> 21249000
 * 1.234,56   -> 1234.56
 * 43,20      -> 43.2
 * 500000     -> 500000
 * -500.000   -> -500000
 * 1,234.56   -> 1234.56
 */
function parseAmount_(value) {
  if (value === null || value === undefined || value === '') return null;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  let text = String(value).trim();
  if (!text || text === '-' || text === '—') return null;
  text = text.replace(/[^\d,\.\-]/g, '');
  if (!text) return null;
  const comma = text.lastIndexOf(',');
  const dot = text.lastIndexOf('.');
  if (comma !== -1 && dot !== -1) {
    if (comma > dot) text = text.replace(/\./g, '').replace(',', '.');
    else text = text.replace(/,/g, '');
  } else if (comma !== -1) {
    const parts = text.split(',');
    const decimal = parts[parts.length - 1];
    if (parts.length > 1 && decimal.length === 3 && parts[0].replace('-', '').length > 0) text = parts.join('');
    else text = text.replace(/,/g, '.');
  } else if (dot !== -1) {
    const parts = text.split('.');
    const thousands = parts.length > 1 && parts.slice(1).every(function(p) { return p.length === 3; });
    if (thousands) text = parts.join('');
  }
  const n = Number(text);
  return Number.isFinite(n) ? n : null;
}
function scaleAmount_(value) { return value === null || value === undefined ? null : Number(value) * APP.TARGET_SCALE; }
function parsePercent_(value) {
  if (value === null || value === undefined || value === '') return null;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  const s = String(value).trim();
  if (!s || s === '-') return null;
  if (s.indexOf('%') !== -1) { const n = parseAmount_(s.replace('%', '')); return n === null ? null : n / 100; }
  return parseAmount_(s);
}
function normalizeHeader_(value) { return String(value == null ? '' : value).trim().toLowerCase().replace(/\s+/g, ' '); }
function normalizeStaff_(value) { return safeString_(value).replace(/^\d+\s*-\s*/, ''); }
function normalizePerson_(value) { return safeString_(value).toLowerCase().replace(/^\d+\s*-\s*/, '').replace(/\s+/g, ' '); }
function safeString_(value) { return value === null || value === undefined ? '' : String(value).trim(); }
function dayStart_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
function dayEnd_(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate(), 23, 59, 59, 999); }
function isoDate_(d) { if (!d) return null; return Utilities.formatDate(d, APP.TIME_ZONE, 'yyyy-MM-dd'); }
function periodLabel_(start, end) { return Utilities.formatDate(start, APP.TIME_ZONE, 'dd MMM yyyy') + ' – ' + Utilities.formatDate(end, APP.TIME_ZONE, 'dd MMM yyyy'); }
function clampPageSize_(v) { return Math.max(1, Math.min(APP.MAX_PAGE_SIZE, Number(v) || APP.DEFAULT_PAGE_SIZE)); }
function formatCurrency_(value) { return 'Rp' + Math.round(Number(value) || 0).toLocaleString('id-ID'); }
function errorResponse_(err) {
  console.error(err && err.stack ? err.stack : err);
  return { ok: false, error: err && err.message ? err.message : String(err), timestamp: new Date().toISOString() };
}

/* ----------------------- Daily PDF Reporting ----------------------- */
function generateDailyPdfReport() {
  let temporaryDocId = null;
  try {
    const today = Utilities.formatDate(new Date(), APP.TIME_ZONE, 'yyyy-MM-dd');
    const month = today.slice(0, 7);
    const report = getDashboardData({ periodMode: 'month', month: month, metric: APP.DEFAULT_METRIC });
    if (!report || !report.ok || !report.summary) throw new Error(report && report.error ? report.error : 'Data dashboard kosong; laporan PDF tidak dibuat.');
    const pace = report.monthlyTarget && report.monthlyTarget.pace ? report.monthlyTarget.pace : {};
    const title = 'iBox Daily Business Report - ' + today;
    const doc = DocumentApp.create(title);
    temporaryDocId = doc.getId();
    const body = doc.getBody();
    body.clear();
    body.appendParagraph('iBox Daily Business Report').setHeading(DocumentApp.ParagraphHeading.TITLE);
    body.appendParagraph('Store: ' + APP.STORE_PLANT + ' · Tanggal data: ' + today);
    body.appendParagraph('Periode: ' + report.period.label + ' · Metric: ' + report.metric);
    body.appendHorizontalRule();
    body.appendParagraph('STORE PERFORMANCE').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendTable([
      ['Metric', 'Value'],
      ['Gross / SRP sales', formatCurrency_(report.summary.totalSales)],
      ['Unique POS', String(report.summary.transactionCount)],
      ['Unit', String(report.summary.quantity)],
      ['Store Target', formatCurrency_(report.monthlyTarget.target)],
      ['Achievement', report.monthlyTarget.achievement == null ? 'N/A' : (report.monthlyTarget.achievement * 100).toFixed(1) + '%'],
      ['Estimated Closing', formatCurrency_(report.monthlyTarget.estimate)],
      ['GAP Estimasi vs Target', formatCurrency_(report.monthlyTarget.gap)]
    ]);
    body.appendParagraph('TARGET PACE').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendTable([
      ['Indicator', 'Value'],
      ['Expected progress', pace.expectedPercent == null ? 'N/A' : (pace.expectedPercent * 100).toFixed(1) + '%'],
      ['Actual achievement', pace.actualPercent == null ? 'N/A' : (pace.actualPercent * 100).toFixed(1) + '%'],
      ['Remaining target', formatCurrency_(pace.remainingTarget)],
      ['Remaining days', String(pace.remainingDays == null ? 'N/A' : pace.remainingDays)],
      ['Required average / day', formatCurrency_(pace.requiredDailyAverage)],
      ['Current average / day', formatCurrency_(pace.currentDailyAverage)]
    ]);
    body.appendParagraph('PAYMENT MIX').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendTable([['Method', 'Revenue', 'Share']].concat((report.paymentSummary.byMethod || []).map(function(item) {
      return [item.label, formatCurrency_(item.value), report.paymentSummary.totalAmount ? (item.value / report.paymentSummary.totalAmount * 100).toFixed(1) + '%' : '0%'];
    })));
    body.appendParagraph('TOP STAFF').setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendTable([['Staff', 'Sales', 'POS', 'Unit']].concat((report.charts.staffRanking || []).slice(0, 10).map(function(item) {
      return [item.label, formatCurrency_(item.value), String(item.transactionCount || 0), String(item.quantity || 0)];
    })));
    body.appendParagraph('Generated automatically by iBox Business Intelligence Dashboard.').setItalic(true);
    doc.saveAndClose();
    const pdfBlob = DriveApp.getFileById(temporaryDocId).getAs(MimeType.PDF).setName(title + '.pdf');
    const folder = getDailyReportFolder_();
    const pdfFile = folder.createFile(pdfBlob);
    DriveApp.getFileById(temporaryDocId).setTrashed(true);
    return { ok: true, fileId: pdfFile.getId(), fileUrl: pdfFile.getUrl(), name: pdfFile.getName(), message: 'Laporan PDF harian berhasil dibuat.' };
  } catch (err) {
    if (temporaryDocId) { try { DriveApp.getFileById(temporaryDocId).setTrashed(true); } catch (ignore) {} }
    console.error(err && err.stack ? err.stack : err);
    return { ok: false, error: err && err.message ? err.message : String(err) };
  }
}

function getDailyReportFolder_() {
  const props = PropertiesService.getScriptProperties();
  const key = 'IBOX_DAILY_PDF_FOLDER_ID';
  const savedId = props.getProperty(key);
  if (savedId) { try { return DriveApp.getFolderById(savedId); } catch (err) { console.warn('Folder laporan lama tidak dapat diakses.'); } }
  const folder = DriveApp.createFolder('iBox BI - Daily PDF Reports');
  props.setProperty(key, folder.getId());
  return folder;
}

function setupDailyPdfReportTrigger() {
  const functionName = 'generateDailyPdfReport';
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === functionName) ScriptApp.deleteTrigger(trigger);
  });
  ScriptApp.newTrigger(functionName).timeBased().everyDays(1).atHour(21).nearMinute(30).inTimezone(APP.TIME_ZONE).create();
  return { ok: true, message: 'Trigger laporan PDF harian aktif setiap hari sekitar pukul 21.30 WITA.', timeZone: APP.TIME_ZONE };
}

function removeDailyPdfReportTrigger() {
  let removed = 0;
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    if (trigger.getHandlerFunction() === 'generateDailyPdfReport') { ScriptApp.deleteTrigger(trigger); removed++; }
  });
  return { ok: true, removed: removed };
}

/* ----------------------- Optional smoke test ----------------------- */
function testDashboardConnection() {
  const config = getAppConfig();
  const dashboard = getDashboardData({});
  const payment = getPaymentData({ page: 1, pageSize: 5 });
  const breakdown = getBreakdownData();
  const staff = getStaffData({ periodMode: 'month', metric: APP.DEFAULT_METRIC });
  const stock = getStockData({ plant: APP.STORE_PLANT, page: 1, pageSize: 5 });
  const target = getTargetData();
  const about = getAboutData();
  const checks = {
    dashboard: !!dashboard.ok,
    payment: !!payment.ok,
    breakdown: !!breakdown.ok,
    staff: !!staff.ok,
    stock: !!stock.ok,
    target: !!target.ok,
    about: !!about.ok
  };
  const result = {
    config: config,
    checks: checks,
    allPassed: Object.keys(checks).every(function(key) { return checks[key]; }),
    dashboardRows: dashboard.source ? dashboard.source.salesRowsRead : 0,
    paymentRows: payment.pagination ? payment.pagination.totalRecords : 0,
    staffCount: staff.data ? staff.data.length : 0,
    stockRows: stock.source ? stock.source.rowsRead : 0,
    targetAvailable: target.target ? target.target.available : false,
    aboutPhotoAvailable: !!(about.profile && about.profile.photoUrl)
  };
  Logger.log(JSON.stringify(result, null, 2));
  return result;
}

  /* ---- End verbatim gas/Code.gs ---- */

  // Override photo resolution for browser static mode (uses lh3.googleusercontent.com + localStorage overrides)
  var origDrivePhotoToDataUrl_ = typeof drivePhotoToDataUrl_ === 'function' ? drivePhotoToDataUrl_ : null;
  function browserPhotoUrl_(value, nameOrNik) {
    var local = loadLocalPhotos();
    if (nameOrNik && local[String(nameOrNik).toLowerCase()]) return local[String(nameOrNik).toLowerCase()];
    var s = String(value || '').trim();
    if (!s) return '';
    if (/^data:image\//i.test(s)) return s;
    var m = s.match(/\/file\/d\/([a-zA-Z0-9_-]{20,})/) || s.match(/[?&]id=([a-zA-Z0-9_-]{20,})/);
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
      var dm = v.match(/^Date\((\d+),(\d+),(\d+)/);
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
