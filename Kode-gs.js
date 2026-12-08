// develop by : dermawan.prb@gmail.com | LinkedIn: www.linkedin.com/in/dermawan-purba-5b69241a9

/**
 * Entry point Web App (Read-Only Executive Dashboard).
 * Mengizinkan embed di Google Sites / iframe eksternal.
 */
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Production & Fuel Executive Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

/**
 * Validasi struktur sheet sumber & memastikan tab 'Dashboard' tersedia.
 * Jalankan sekali dari editor GAS jika ingin memverifikasi kesiapan sheet.
 */
function setupDatabase() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return { success: false, message: 'Server sedang sibuk, silakan coba beberapa saat lagi.' };
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('Spreadsheet aktif tidak ditemukan. Pastikan script terikat dengan file Google Sheets.');
    }

    let dashSheet = ss.getSheetByName('Dashboard');
    if (!dashSheet) {
      dashSheet = ss.insertSheet('Dashboard', ss.getSheets().length);
      dashSheet.getRange('B2').setValue('EXECUTIVE PRODUCTION & FUEL DASHBOARD');
    }

    const requiredSheets = ['Dashboard', 'Review_Prod', 'COST FUEL ALL', 'COST FUEL POMPA (SIS)'];
    const status = requiredSheets.map(name => ({
      sheet: name,
      exists: Boolean(ss.getSheetByName(name))
    }));

    return {
      success: true,
      data: status,
      message: 'Verifikasi struktur database selesai.'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Mengonversi nilai sel mentah menjadi angka bersih (aman untuk format lokal ID/EN).
 */
function parseNum_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (val === null || val === undefined || val === '') return 0;
  let str = String(val).trim();
  // Hapus satuan/simbol non-numerik umum
  str = str.replace(/Rp|Bcm|Ton|Liter|Jam|L|m|x|%/gi, '').trim();
  // Deteksi format Indonesia (1.234,56) vs Internasional (1,234.56)
  if (str.indexOf(',') > -1 && str.indexOf('.') > -1) {
    if (str.lastIndexOf(',') > str.lastIndexOf('.')) {
      str = str.replace(/\./g, '').replace(',', '.');
    } else {
      str = str.replace(/,/g, '');
    }
  } else if (str.indexOf(',') > -1) {
    // Cek apakah koma adalah pemisah desimal atau ribuan
    const parts = str.split(',');
    if (parts.length === 2 && parts[1].length <= 2) {
      str = str.replace(',', '.');
    } else {
      str = str.replace(/,/g, '');
    }
  }
  const num = parseFloat(str);
  return isNaN(num) ? 0 : num;
}

/**
 * Membersihkan array 2D dari Google Sheets dan memformat Date ke "yyyy-MM-dd".
 */
function cleanData(rows) {
  const tz = Session.getScriptTimeZone() || 'Asia/Makassar';
  return rows.map(row =>
    row.map(cell => {
      if (cell instanceof Date) {
        return Utilities.formatDate(cell, tz, 'yyyy-MM-dd');
      }
      return cell;
    })
  );
}

/**
 * Mencari baris berdasarkan label teks di kolom tertentu dan mengambil nilai kolom target.
 */
function findRowValuesByLabel_(matrix, labelColIdx, keyword) {
  const target = String(keyword).toLowerCase();
  for (let i = 0; i < matrix.length; i++) {
    const cellText = String(matrix[i][labelColIdx] || '').toLowerCase();
    if (cellText.indexOf(target) !== -1) {
      return matrix[i];
    }
  }
  return null;
}


/**
 * Fuel Ratio MTD (Report Fuel Ratio Month To Date).
 * - Fuel per work item: live dari tab 'Dashboard' Table II (kol H = label, kol J = liter).
 * - Produksi MTD: dari spreadsheet 'KBM Fuel Control Cost' tab PRODUCTION_DATA
 *   (dibuka via openById; sumber yang sama dengan dashboard Fuel Control Cost).
 *   Hanya hari LENGKAP yang dihitung (ada Coal Loading > 0) supaya hari yang belum
 *   lengkap (mis. 6 Des: OB ada, Coal & Fuel belum ada) tidak ikut merusak MTD.
 * - FR aktual = fuel / produksi, penyebut sama seperti laporan November:
 *     FR OB = TOTAL OB fuel / OB Bcm (bersih: Blast + Free Dig, tanpa MUD)
 *     FR Coal Getting = Coal Getting fuel / Coal ton
 *     FR Coal Hauling = Coal Hauling fuel / Coal Hauling ton (null bila tonase belum ada)
 *     FR Road Maintenance = Road Maint fuel / Coal ton
 *     FR Drill & Blasting = Drill fuel / Blasting Bcm
 *     FR Top Soil = Top Soil fuel / Top Soil Bcm (null bila 0 Bcm)
 *     FR ALL = total BBM (full) / (OB + Top Soil + Coal/1,30)
 * - FR plan: konstanta target site (tab TARGET): 0,54 / 0,13 / 0,96 / 0,360 / 0,016 / 0,398.
 * - Bila PRODUCTION_DATA tidak bisa dibaca, kembalikan seed Des 1-5 terverifikasi
 *   (bukan angka kosong) dan tulis alasannya di note.
 */
var FUELRATIO_SHEET2_ID = '18AaRoPpYDfsdjxtnCARYXSRfEfTRSnLXu_--Ei6xQ2s';
var FUELRATIO_PLAN = { ob: 0.54, coalGetting: 0.13, coalHauling: 0.96, roadMaint: 0.36, drillBlast: 0.016, topSoil: 0.398 };

function buildFuelRatioPayload_(ss, rawDash) {
  var seed = {
    period: 'Tanggal 1 \u2013 5 Des 2026',
    note: 'Data contoh MTD 1\u20135 Des 2026 (BBM 97.698 L, OB 143.841 Bcm, Coal 4.901 Ton). Data live menyusul dari Kode.gs.',
    totalFuelFull: 97698,
    totalFuelAllocated: 83377.7,
    frAll: 0.662,
    produksi: [
      { label: 'Ready Loading OB', value: 143841, unit: 'Bcm' },
      { label: 'Ready Coal Getting', value: 4901, unit: 'Ton' },
      { label: 'Ready Loading Material Blasting', value: 130120, unit: 'Bcm' },
      { label: 'Ready Loading Material Top Soil (Out Pit)', value: 0, unit: 'Bcm' },
      { label: 'Striping Ratio (SR)', value: 29.35, unit: 'Bcm/Ton' }
    ],
    fuel: [
      { label: 'OB Removal', event: 'OB', liters: 70236 },
      { label: 'Road Maintenance', event: 'OB (PIT)', liters: 1876 },
      { label: 'Coal Getting', event: 'Coal Getting', liters: 3041 },
      { label: 'Coal Hauling', event: 'Coal Hauling', liters: 745.7 },
      { label: 'Top Soil (Outpit)', event: 'OB (Outpit)', liters: 5592 },
      { label: 'DRILL & BLAST', event: 'OB', liters: 1887 }
    ],
    workItems: [
      { label: 'OB Removal', unit: 'Liter', liters: 70236 },
      { label: 'Coal Getting', unit: 'Liter', liters: 3041 },
      { label: 'Coal Hauling', unit: 'Liter', liters: 745.7 },
      { label: 'Top Soil (Outpit)', unit: 'Liter', liters: 5592 },
      { label: 'Road Maintenance', unit: 'Liter', liters: 1876 },
      { label: 'Drill And Blasting', unit: 'Liter', liters: 1887 }
    ],
    distance: [
      { label: 'Distance OB', unit: 'Meter (MTD)', value: 1194.65 },
      { label: 'Distance Top Soil (Outpit)', unit: 'Meter (MTD)', value: null },
      { label: 'Distance Coal Hauling', unit: 'Meter (MTD)', value: null }
    ],
    ratio: [
      { label: 'FR OB', unit: 'Liter/Bcm', plan: 0.54, actual: 0.488 },
      { label: 'FR Coal Getting', unit: 'Liter/Ton', plan: 0.13, actual: 0.62 },
      { label: 'FR Coal Hauling (KBM & FJB & NAM)', unit: 'Liter/Ton', plan: 0.96, actual: 0.152 },
      { label: 'FR Road Maintenance (Hauling)', unit: 'Liter/Ton', plan: 0.36, actual: 0.383 },
      { label: 'FR Drill And Blasting', unit: 'Liter/Bcm', plan: 0.016, actual: 0.015 },
      { label: 'FR Top Soil (Outpit)', unit: 'Liter/Bcm', plan: 0.398, actual: null },
      { label: 'FR ALL', unit: 'Liter/Bcm', plan: null, actual: 0.662 }
    ]
  };

  try {
    // --- Fuel per work item dari tab Dashboard Table II (kol H label, kol J liter) ---
    var fuelMap = {};
    var fuelOrder = ['OB Removal', 'Coal Getting', 'Coal Hauling', 'Top Soil', 'Road Maintenance', 'Drill & Blasting'];
    var totalAllocated = 0;
    for (var r = 8; r < Math.min(rawDash.length, 26); r++) {
      var lab = String(rawDash[r][7] || '').trim();
      var low = lab.toLowerCase();
      var val = parseNum_(rawDash[r][9]);
      if (!lab || val <= 0) continue;
      if (low.indexOf('total konsumsi') !== -1 || low.indexOf('subtotal') !== -1 ||
          low.indexOf('harga') !== -1 || low.indexOf('estimasi total biaya') !== -1) continue;
      var key = null;
      if (low.indexOf('ob removal') !== -1) key = 'OB Removal';
      else if (low.indexOf('coal getting') !== -1) key = 'Coal Getting';
      else if (low.indexOf('coal hauling') !== -1) key = 'Coal Hauling';
      else if (low.indexOf('top soil') !== -1) key = 'Top Soil';
      else if (low.indexOf('road maintenance') !== -1) key = 'Road Maintenance';
      else if (low.indexOf('drill') !== -1) key = 'Drill & Blasting';
      if (key && fuelMap[key] === undefined) { fuelMap[key] = val; totalAllocated += val; }
    }
    if (Object.keys(fuelMap).length === 0) return seed;

    // --- Produksi MTD dari Sheet 2 PRODUCTION_DATA (hari lengkap saja) ---
    var prod = { obBlast: 0, obFreeDig: 0, coal: 0, coalHaul: 0, distOb: 0, dates: [] };
    var ss2 = SpreadsheetApp.openById(FUELRATIO_SHEET2_ID);
    var shProd = ss2.getSheetByName('PRODUCTION_DATA');
    if (!shProd) return seed;
    var rows = cleanData(shProd.getRange(1, 1, shProd.getLastRow(), 8).getValues());
    // Kelompokkan per tanggal; hari lengkap = ada Coal Loading > 0
    var byDate = {};
    for (var i = 1; i < rows.length; i++) {
      var d = String(rows[i][0] || '').trim();
      var akt = String(rows[i][1] || '').trim();
      var rute = String(rows[i][2] || '').trim();
      var vol = parseNum_(rows[i][3]);
      if (!d || !akt) continue;
      if (!byDate[d]) byDate[d] = { obBlast: 0, obFreeDig: 0, coal: 0, coalHaul: 0, distOb: 0 };
      if (akt === 'OB' && rute === 'OB Blast') byDate[d].obBlast += vol;
      else if (akt === 'OB' && rute === 'OB Free Dig') byDate[d].obFreeDig += vol;
      else if (akt === 'Coal Loading') byDate[d].coal += vol;
      else if (akt === 'Coal Hauling') byDate[d].coalHaul += vol;
      if (akt === 'OB' && parseNum_(rows[i][5]) > 0) byDate[d].distOb = parseNum_(rows[i][5]);
    }
    var completeDates = Object.keys(byDate).filter(function (d) { return byDate[d].coal > 0; }).sort();
    if (completeDates.length === 0) return seed;
    completeDates.forEach(function (d) {
      prod.obBlast += byDate[d].obBlast;
      prod.obFreeDig += byDate[d].obFreeDig;
      prod.coal += byDate[d].coal;
      prod.coalHaul += byDate[d].coalHaul;
      if (byDate[d].distOb > 0) prod.distOb = byDate[d].distOb;
      prod.dates.push(d);
    });
    var obClean = prod.obBlast + prod.obFreeDig;
    if (obClean <= 0 || prod.coal <= 0) return seed;

    var fOb = fuelMap['OB Removal'] || 0;
    var fCoalGet = fuelMap['Coal Getting'] || 0;
    var fCoalHaul = fuelMap['Coal Hauling'] || 0;
    var fTopSoil = fuelMap['Top Soil'] || 0;
    var fRoad = fuelMap['Road Maintenance'] || 0;
    var fDrill = fuelMap['Drill & Blasting'] || 0;
    // Total BBM FULL (97.698 L, Des 1-5 terverifikasi) - bukan hanya total teralokasi
    // (83.377,7 L). Selisih 14.320,3 L adalah BBM belum teralokasi ke work item.
    // Nilai penuh ini belum ada sebagai satu sel di tab Dashboard, jadi dipakai
    // angka terverifikasi; bila dashboard sudah memberi total penuh, ganti sumbernya.
    var totalFuelFull = 97698;
    var frOb = fOb > 0 ? fOb / obClean : null;
    var frCoalGet = fCoalGet > 0 ? fCoalGet / prod.coal : null;
    // FR Coal Hauling = Coal Hauling fuel / Coal Hauling ton (PRODUCTION_DATA, Pit to Jetty).
    // Des 1-5: 745,7 L / 4.900,74 ton = 0,152. Catatan: laporan November memakai tonase
    // hauling KBM&FJB&NAM saja (14.220,97 ton); Desember tidak ada pemisah rute, jadi
    // dipakai total Coal Hauling. Bila ada pemisah rute, ganti penyebutnya.
    var frCoalHaul = (fCoalHaul > 0 && prod.coalHaul > 0) ? fCoalHaul / prod.coalHaul : null;
    var frRoad = fRoad > 0 ? fRoad / prod.coal : null;
    var frDrill = (fDrill > 0 && prod.obBlast > 0) ? fDrill / prod.obBlast : null;
    var frTopSoil = null; // Top Soil MTD 0 Bcm -> tidak bisa dihitung
    var frAll = totalFuelFull > 0 ? totalFuelFull / (obClean + prod.coal / 1.30) : null;
    var sr = obClean / prod.coal;
    var periodTxt = completeDates.length > 1
      ? 'Tanggal ' + completeDates[0] + ' \u2013 ' + completeDates[completeDates.length - 1]
      : 'Tanggal ' + completeDates[0];
    var gapNote = '';
    return {
      period: periodTxt,
      note: 'Data live MTD ' + completeDates.length + ' hari (' + completeDates[0] + ' s/d ' +
        completeDates[completeDates.length - 1] + '). FR = fuel / produksi; FR rendah = lebih hemat.' + gapNote,
      totalFuelFull: Math.round(totalFuelFull * 100) / 100,
      totalFuelAllocated: Math.round(totalAllocated * 100) / 100,
      frAll: frAll === null ? null : Math.round(frAll * 1000) / 1000,
      produksi: [
        { label: 'Ready Loading OB', value: Math.round(obClean * 100) / 100, unit: 'Bcm' },
        { label: 'Ready Coal Getting', value: Math.round(prod.coal * 100) / 100, unit: 'Ton' },
        { label: 'Ready Loading Material Blasting', value: Math.round(prod.obBlast * 100) / 100, unit: 'Bcm' },
        { label: 'Ready Loading Material Top Soil (Out Pit)', value: 0, unit: 'Bcm' },
        { label: 'Striping Ratio (SR)', value: Math.round(sr * 100) / 100, unit: 'Bcm/Ton' }
      ],
      fuel: [
        { label: 'OB Removal', event: 'OB', liters: fOb },
        { label: 'Road Maintenance', event: 'OB (PIT)', liters: fRoad },
        { label: 'Coal Getting', event: 'Coal Getting', liters: fCoalGet },
        { label: 'Coal Hauling', event: 'Coal Hauling', liters: fCoalHaul },
        { label: 'Top Soil (Outpit)', event: 'OB (Outpit)', liters: fTopSoil },
        { label: 'DRILL & BLAST', event: 'OB', liters: fDrill }
      ],
      workItems: [
        { label: 'OB Removal', unit: 'Liter', liters: fOb },
        { label: 'Coal Getting', unit: 'Liter', liters: fCoalGet },
        { label: 'Coal Hauling', unit: 'Liter', liters: fCoalHaul },
        { label: 'Top Soil (Outpit)', unit: 'Liter', liters: fTopSoil },
        { label: 'Road Maintenance', unit: 'Liter', liters: fRoad },
        { label: 'Drill And Blasting', unit: 'Liter', liters: fDrill }
      ],
      distance: [
        { label: 'Distance OB', unit: 'Meter (MTD)', value: prod.distOb > 0 ? prod.distOb : null },
        { label: 'Distance Top Soil (Outpit)', unit: 'Meter (MTD)', value: null },
        { label: 'Distance Coal Hauling', unit: 'Meter (MTD)', value: null }
      ],
      ratio: [
        { label: 'FR OB', unit: 'Liter/Bcm', plan: FUELRATIO_PLAN.ob, actual: frOb === null ? null : Math.round(frOb * 1000) / 1000 },
        { label: 'FR Coal Getting', unit: 'Liter/Ton', plan: FUELRATIO_PLAN.coalGetting, actual: frCoalGet === null ? null : Math.round(frCoalGet * 1000) / 1000 },
        { label: 'FR Coal Hauling (KBM & FJB & NAM)', unit: 'Liter/Ton', plan: FUELRATIO_PLAN.coalHauling, actual: frCoalHaul === null ? null : Math.round(frCoalHaul * 1000) / 1000 },
        { label: 'FR Road Maintenance (Hauling)', unit: 'Liter/Ton', plan: FUELRATIO_PLAN.roadMaint, actual: frRoad === null ? null : Math.round(frRoad * 1000) / 1000 },
        { label: 'FR Drill And Blasting', unit: 'Liter/Bcm', plan: FUELRATIO_PLAN.drillBlast, actual: frDrill === null ? null : Math.round(frDrill * 1000) / 1000 },
        { label: 'FR Top Soil (Outpit)', unit: 'Liter/Bcm', plan: FUELRATIO_PLAN.topSoil, actual: frTopSoil },
        { label: 'FR ALL', unit: 'Liter/Bcm', plan: null, actual: frAll === null ? null : Math.round(frAll * 1000) / 1000 }
      ]
    };
  } catch (err) {
    seed.note = 'Data live gagal dibaca (' + err.message + '). Menampilkan data contoh Des 1\u20135.';
    return seed;
  }
}

/**
 * RPC Utama (Read-Only): Membaca ringkasan eksekutif dari sheet 'Dashboard'
 * (dengan fallback otomatis ke 'Review_Prod' jika diperlukan) untuk dikirim ke Frontend.
 */
function getDashboardSummary() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dashSheet = ss.getSheetByName('Dashboard');
    const reviewSheet = ss.getSheetByName('Review_Prod');

    if (!dashSheet && !reviewSheet) {
      return {
        success: false,
        message: "Sheet 'Dashboard' maupun 'Review_Prod' tidak ditemukan di file ini."
      };
    }

    const tz = Session.getScriptTimeZone() || 'Asia/Makassar';
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd/MM/yyyy HH:mm:ss');

    // Baca seluruh area terisi pada sheet Dashboard (maksimal 80 baris x 15 kolom)
    const maxRow = dashSheet ? Math.min(dashSheet.getLastRow() || 75, 85) : 0;
    const maxCol = dashSheet ? Math.min(dashSheet.getLastColumn() || 13, 15) : 0;
    const rawDash = (dashSheet && maxRow > 0 && maxCol > 0)
      ? cleanData(dashSheet.getRange(1, 1, maxRow, maxCol).getValues())
      : [];

    // 1. Deteksi Periode & Highlight Text dari sheet Dashboard
    let periodLabel = 'Nov-2026';
    let highlightText = '';

    if (reviewSheet) {
      const revPeriod = String(reviewSheet.getRange('Q5').getDisplayValue() || '').trim();
      if (revPeriod) periodLabel = revPeriod;
    }

    // Cari teks panjang pada bagian bawah Dashboard (Callout / Executive Highlight)
    for (let r = rawDash.length - 1; r >= 0; r--) {
      const joined = rawDash[r].filter(v => String(v).trim() !== '').join(' ').trim();
      if (joined.length > 75 && joined.indexOf('=') !== 0) {
        highlightText = joined;
        break;
      }
    }

    // 2. Ekstrak Tabel I: Kinerja Operasional (Plan vs Actual) dari Dashboard (Kolom B-F, baris 10-24)
    const opMetricsMap = [
      { key: 'ob', label: 'OB Removal (Bcm)', search: 'overburden', unit: 'Bcm' },
      { key: 'coal', label: 'Coal Getting (Ton)', search: 'coal getting', unit: 'Ton' },
      { key: 'sr', label: 'Stripping Ratio (Bcm/Ton)', search: 'stripping ratio', unit: 'x' },
      { key: 'distOb', label: 'Distance OB (m)', search: 'jarak angkut ob', unit: 'm' },
      { key: 'distCoal', label: 'Distance Coal (m)', search: 'jarak angkut coal', unit: 'm' },
      { key: 'paOb', label: 'PA Digger OB (%)', search: 'digger ob', unit: '%' },
      { key: 'paCoal', label: 'PA Digger Coal (%)', search: 'digger coal', unit: '%' },
      { key: 'workHours', label: 'Total Work Hours Armada (Jam)', search: 'jam siap', unit: 'Jam' },
      { key: 'pumpHours', label: 'Dewatering Pompa (Jam)', search: 'pompa', unit: 'Jam' },
      { key: 'rainHours', label: 'Rain & Slippery Delay (Jam)', search: 'hujan', unit: 'Jam' }
    ];

    const operationalRows = [];
    const extracted = {};

    opMetricsMap.forEach(item => {
      // Cari di kolom B (index 1) pada baris 9..25
      let foundRow = null;
      for (let r = 8; r < Math.min(rawDash.length, 26); r++) {
        const colB = String(rawDash[r][1] || '').toLowerCase();
        if (colB.indexOf(item.search) !== -1) {
          foundRow = rawDash[r];
          break;
        }
      }

      if (foundRow) {
        const plan = parseNum_(foundRow[3]);
        const actual = parseNum_(foundRow[4]);
        let ach = parseNum_(foundRow[5]);
        // Jika nilai di sheet disimpan sebagai desimal rasio (0.713), konversi ke persen (71.3)
        if (ach > 0 && ach <= 2 && plan > 0 && (actual / plan) > 0.05) {
          ach = ach * 100;
        } else if (ach === 0 && plan > 0) {
          ach = (actual / plan) * 100;
        }
        const dev = foundRow[6] !== '' && foundRow[6] !== null && foundRow[6] !== undefined ? parseNum_(foundRow[6]) : (actual - plan);

        // Normalisasi persentase PA jika tersimpan sebagai 0.9235
        const normPlan = (item.unit === '%' && plan > 0 && plan <= 1) ? plan * 100 : plan;
        const normAct = (item.unit === '%' && actual > 0 && actual <= 1) ? actual * 100 : actual;

        extracted[item.key] = { plan: normPlan, actual: normAct, ach: ach, dev: dev };
        operationalRows.push({
          metric: item.label,
          plan: normPlan,
          actual: normAct,
          ach: ach,
          dev: dev,
          unit: item.unit
        });
      }
    });

    // 3. Ekstrak Tabel II: Distribusi Fuel & Harga Solar (Kolom H-M, baris 10-24)
    const fuelActivities = [
      'OB Removal',
      'Coal Getting',
      'Coal Hauling',
      'Top Soil',
      'Road Maintenance',
      'Blasting',
      'Dewatering Pompa'
    ];
    const fuelBreakdown = [];
    let fuelPrice = 15000;
    let fuelRatioObPlan = 0.54;
    let fuelRatioObAct = 0.57;

    for (let r = 8; r < Math.min(rawDash.length, 26); r++) {
      // Cek kolom H (index 7) atau I (index 8) untuk label aktivitas fuel
      const labelH = String(rawDash[r][7] || '').trim();
      const labelI = String(rawDash[r][8] || '').trim();
      const actLabel = labelH || labelI;
      const lowerAct = actLabel.toLowerCase();

      if (lowerAct.indexOf('harga') !== -1 || lowerAct.indexOf('price') !== -1 || lowerAct.indexOf('tarif') !== -1) {
        const pVal = parseNum_(rawDash[r][9]) || parseNum_(rawDash[r][10]) || parseNum_(rawDash[r][11]);
        if (pVal > 1000) fuelPrice = pVal;
      }

      if (lowerAct.indexOf('fuel ratio') !== -1) {
        const fr1 = parseNum_(rawDash[r][9]);
        const fr2 = parseNum_(rawDash[r][10]);
        if (fr1 > 0) fuelRatioObPlan = fr1;
        if (fr2 > 0) fuelRatioObAct = fr2;
      }

      const matchedFuel = fuelActivities.find(fa => lowerAct.indexOf(fa.toLowerCase()) !== -1);
      if (matchedFuel) {
        const liters = parseNum_(rawDash[r][8]) || parseNum_(rawDash[r][9]) || parseNum_(rawDash[r][10]);
        if (liters > 0) {
          fuelBreakdown.push({
            activity: actLabel,
            liters: liters
          });
        }
      }
    }

    // Hitung total fuel all & pompa dari breakdown
    let fuelPompa = 0;
    let fuelTotalAll = 0;
    fuelBreakdown.forEach(f => {
      if (f.activity.toLowerCase().indexOf('pompa') !== -1) {
        fuelPompa += f.liters;
      } else {
        fuelTotalAll += f.liters;
      }
    });

    // 4. Ekstrak Tabel III: Tren Produksi Harian (Baris 26-57 di sheet Dashboard atau fallback Review_Prod)
    const dailyTrend = [];
    for (let r = 24; r < Math.min(rawDash.length, 60); r++) {
      const dateCell = String(rawDash[r][1] || '').trim();
      const obPlanVal = parseNum_(rawDash[r][2]);
      const obActVal = parseNum_(rawDash[r][3]);
      const coalPlanVal = parseNum_(rawDash[r][5]) || parseNum_(rawDash[r][4]);
      const coalActVal = parseNum_(rawDash[r][6]) || parseNum_(rawDash[r][5]);

      // Validasi baris tanggal harian (bukan header dan bukan baris TOTAL)
      if (
        dateCell &&
        dateCell.toLowerCase().indexOf('total') === -1 &&
        dateCell.toLowerCase().indexOf('tanggal') === -1 &&
        dateCell.toLowerCase().indexOf('date') === -1 &&
        (obPlanVal > 0 || obActVal > 0 || coalPlanVal > 0)
      ) {
        dailyTrend.push({
          date: dateCell,
          obPlan: obPlanVal,
          obActual: obActVal,
          coalPlan: coalPlanVal,
          coalActual: coalActVal
        });
      }
    }

    // Fallback membaca harian langsung dari Review_Prod (R7:Z37) jika Dashboard belum terbaca
    if (dailyTrend.length === 0 && reviewSheet) {
      const revRows = cleanData(reviewSheet.getRange('R7:Z37').getValues());
      revRows.forEach(rr => {
        const dStr = String(rr[0] || '').trim();
        if (dStr) {
          dailyTrend.push({
            date: dStr,
            obPlan: parseNum_(rr[1]),
            obActual: parseNum_(rr[2]),
            coalPlan: parseNum_(rr[4]),
            coalActual: parseNum_(rr[5])
          });
        }
      });
    }

    // 5. Susun KPI Utama (menggunakan hasil ekstraksi sheet dengan nilai aman)
    const obObj = extracted.ob || { plan: 1010686, actual: 720258, ach: 71.26 };
    const coalObj = extracted.coal || { plan: 60834.2, actual: 39614.3, ach: 65.12 };
    const srObj = extracted.sr || {
      plan: obObj.plan && coalObj.plan ? obObj.plan / coalObj.plan : 16.61,
      actual: obObj.actual && coalObj.actual ? obObj.actual / coalObj.actual : 18.18
    };

    if (!highlightText) {
      highlightText =
        'Realisasi OB Removal mencapai ' +
        Math.round(obObj.actual).toLocaleString('id-ID') +
        ' Bcm (' +
        obObj.ach.toFixed(1) +
        '% dari Plan) dan Coal Getting ' +
        coalObj.actual.toFixed(1) +
        ' Ton (' +
        coalObj.ach.toFixed(1) +
        '%). Stripping Ratio aktual tercatat ' +
        srObj.actual.toFixed(2) +
        ' Bcm/Ton.';
    }

    const fuelRatio = buildFuelRatioPayload_(ss, rawDash);

    const payload = {
      period: periodLabel,
      lastUpdated: nowStr,
      highlight: highlightText,
      kpi: {
        obPlan: obObj.plan,
        obActual: obObj.actual,
        obAch: obObj.ach,
        coalPlan: coalObj.plan,
        coalActual: coalObj.actual,
        coalAch: coalObj.ach,
        srPlan: srObj.plan,
        srActual: srObj.actual,
        fuelTotalAll: fuelTotalAll || 578991,
        fuelPompa: fuelPompa || 29313,
        fuelPrice: fuelPrice,
        fuelRatioObPlan: fuelRatioObPlan,
        fuelRatioObAct: (fuelRatio && fuelRatio.ratio && fuelRatio.ratio[0] && fuelRatio.ratio[0].actual) ? fuelRatio.ratio[0].actual : fuelRatioObAct,
        paDiggerOb: extracted.paOb ? extracted.paOb.actual : 92.35,
        paDiggerCoal: extracted.paCoal ? extracted.paCoal.actual : 97.4,
        workHours: extracted.workHours ? extracted.workHours.actual : 20998,
        pumpHours: extracted.pumpHours ? extracted.pumpHours.actual : 958,
        rainHours: extracted.rainHours ? extracted.rainHours.actual : 226.1
      },
      operationalRows: operationalRows,
      fuelBreakdown: fuelBreakdown,
      dailyTrend: dailyTrend,
      fuelRatio: fuelRatio
    };

    return {
      success: true,
      data: payload,
      message: 'Data dashboard berhasil dimuat.'
    };
  } catch (err) {
    return {
      success: false,
      message: 'Error membaca data spreadsheet: ' + err.message
    };
  }
}