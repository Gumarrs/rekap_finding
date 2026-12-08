/**
 * AUTO-FINDING WEB APP - CENTRALIZED
 * Source: Data Analysis root / TAHUN / BULAN / "DATA ANALYSIS - NAMA STORE"
 * Target: Finding root / TAHUN / file Finding bulanan (REGION 1 & REGION 2)
 *
 * Catatan setup:
 * - Jalankan setupCheck() sekali dari editor untuk memeriksa akses folder.
 * - Untuk file XLSX, aktifkan Advanced Google Service: Drive API.
 *
 * Perubahan terbaru (urutan tulis per store):
 * - Baris baru ditulis PER STORE: semua baris store pertama selesai dulu, baru store berikutnya.
 *   Urutan store mengikuti urutan pemindaian (urutan store dipilih di sidebar).
 *   Di dalam tiap store: Variance dulu (urut tanggal), baru Penyusutan (urut tanggal).
 *
 * Perubahan sebelumnya (aturan temuan & urutan tulis):
 * - Penyusutan: temuan jika QTY > 0 (lampu tidak perlu), ATAU |Persentase| > 6 DAN lampu merah.
 *   Pengecualian tidak direkap: lampu merah + |%| = 100. Barang baru datang tetap hanya catatan.
 *   Persentase dibaca dari tampilan sel, jadi "6%" dan angka 6 sama-sama dibaca 6.
 * - Variance: Buah Potong/Frozen |Qty|>2 atau (|Qty|>=1 & merah); Buah Peras |Qty|>0.5 atau
 *   (|Qty|>=0.5 & merah); Cemilan Qty<>0 & merah, kecuali Singkong Qty>=87.5 dan Kentang Goreng
 *   Qty>=200 (tanpa lampu); NPD Kurma/Air Kelapa/Daging Kelapa: ambang ATAU merah.
 * - Mode BOTH: baris Variance ditulis dulu, baru Penyusutan (kini berlaku di dalam tiap store).
 *
 * Perubahan sebelumnya:
 * - Semua file spreadsheet di folder Tahun > Bulan dibaca sebagai file store (tanpa syarat
 *   awalan "DATA ANALYSIS"). Nama store = nama file dikurangi token pembungkus (DATA, ANALYSIS,
 *   tahun, bulan) di awal/akhir nama.
 * - Pencocokan store ke STORE HANDLE kini PERSIS (CIKARANG != MEGA CIKARANG,
 *   KARAWANG != KOSAMBI KARAWANG). Tidak ada lagi pencocokan per-kata.
 * - Status baris baru: NOT CLEAR.
 *
 * Perubahan versi sebelumnya (aturan Penyusutan & Variance - Usage TIDAK diubah):
 * - Daftar store di dropdown kini berasal dari file "DATA ANALYSIS - <STORE>" yang
 *   benar-benar ada di folder Tahun > Bulan, lalu dicocokkan dengan STORE HANDLE untuk region.
 * - Pencocokan folder bulan & file Finding memakai token nama bulan (lebih akurat).
 * - Dropdown bulan menandai bulan yang datanya / file Finding-nya belum ada.
 */
const AUTO_FINDING_CFG = {
  DATA_ANALYSIS_ROOT_ID: '1d6SIwk4rwlt5YeaQO-AVJEeni0y6Z3YB',
  FINDING_ROOT_ID: '1nSNdRVzE58lvDUgxU0iDFVWhW3DaUI-v',
  FILE_PREFIX: 'DATA ANALYSIS - ', // tidak lagi dipakai untuk menyaring file
  DUE_DATE_OFFSET_DAYS: 2,
  TIMEZONE: Session.getScriptTimeZone() || 'Asia/Jakarta'
};

const MONTHS = [
  {value:1, name:'Januari', aliases:['JANUARI','JANUARY','JAN']},
  {value:2, name:'Februari', aliases:['FEBRUARI','FEBRUARY','FEB']},
  {value:3, name:'Maret', aliases:['MARET','MARCH','MAR']},
  {value:4, name:'April', aliases:['APRIL','APR']},
  {value:5, name:'Mei', aliases:['MEI','MAY']},
  {value:6, name:'Juni', aliases:['JUNI','JUNE','JUN']},
  {value:7, name:'Juli', aliases:['JULI','JULY','JUL']},
  {value:8, name:'Agustus', aliases:['AGUSTUS','AUGUST','AGU','AUG']},
  {value:9, name:'September', aliases:['SEPTEMBER','SEP','SEPT']},
  {value:10, name:'Oktober', aliases:['OKTOBER','OCTOBER','OKT','OCT']},
  {value:11, name:'November', aliases:['NOVEMBER','NOV']},
  {value:12, name:'Desember', aliases:['DESEMBER','DECEMBER','DES','DEC']}
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('FindingSidebar')
    .setTitle('Auto-Finding Cost Control')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function setupCheck() {
  const dataRoot = DriveApp.getFolderById(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID);
  const findingRoot = DriveApp.getFolderById(AUTO_FINDING_CFG.FINDING_ROOT_ID);
  Logger.log('Data Analysis root: ' + dataRoot.getName());
  Logger.log('Finding root: ' + findingRoot.getName());
  return {dataAnalysisRoot:dataRoot.getName(), findingRoot:findingRoot.getName()};
}

/**
 * ============================================================================
 * 1. OPSI APLIKASI (TAHUN, BULAN, STORE) UNTUK DROPDOWN
 * ============================================================================
 */
function getAppOptions(year, month) {
  const years = getAvailableYears_();
  const now = new Date();
  let selectedYear = String(year || '');
  if (!selectedYear) {
    selectedYear = years.indexOf(String(now.getFullYear())) > -1
      ? String(now.getFullYear())
      : (years.length ? years[years.length - 1] : String(now.getFullYear()));
  }

  const availability = getMonthAvailability_(selectedYear);
  let selectedMonth = Number(month || 0);
  if (!selectedMonth) {
    selectedMonth = (Number(selectedYear) === now.getFullYear()) ? now.getMonth() + 1 : 12;
    const a = availability[selectedMonth];
    if (!(a && a.data && a.finding)) {
      for (let m = 12; m >= 1; m--) {
        if (availability[m].data && availability[m].finding) { selectedMonth = m; break; }
      }
    }
  }

  const monthsOut = MONTHS.map(function(m) {
    return {value:m.value, name:m.name, hasData:availability[m.value].data, hasFinding:availability[m.value].finding};
  });
  const base = {years:years, months:monthsOut, selectedYear:selectedYear, selectedMonth:selectedMonth,
    stores:[], unmatchedHandle:[], findingFileName:'', findingFileId:'', warning:''};

  let findingInfo = null;
  try {
    findingInfo = findMonthlyFindingFile_(selectedYear, selectedMonth);
  } catch (err) {
    base.warning = err.message;
    return base;
  }
  if (!findingInfo) {
    base.warning = 'File Finding ' + monthLabel_(selectedMonth) + ' ' + selectedYear +
      ' belum ditemukan di folder Finding/' + selectedYear + ' (file harus berformat Google Sheets dan namanya memuat nama bulan).';
    return base;
  }
  base.findingFileName = findingInfo.name;
  base.findingFileId = findingInfo.id;

  const sourceMonthFolders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, selectedYear, selectedMonth);
  if (!sourceMonthFolders.length) {
    base.warning = 'Folder Data Analysis untuk ' + monthLabel_(selectedMonth) + ' ' + selectedYear + ' belum ditemukan (struktur: Tahun > Bulan).';
    return base;
  }

  const findingSs = SpreadsheetApp.openById(findingInfo.id);
  const regionMap = buildStoreRegionMap_(findingSs);
  const built = buildStoreEntries_(sourceMonthFolders, regionMap);
  base.stores = built.entries.map(function(e) {
    return {name:e.name, region:e.region, fileName:e.fileName, matched:e.matched};
  });
  base.unmatchedHandle = built.unmatchedHandle;
  if (!base.stores.length) {
    base.warning = 'Tidak ada file spreadsheet di folder ' + monthLabel_(selectedMonth) + ' ' + selectedYear + '.';
  }
  try {
    const info = describeMonthFolders_(sourceMonthFolders);
    if (info.folderNames.length > 1) {
      base.warning = (base.warning ? base.warning + ' ' : '') + info.folderNames.length +
        ' folder cocok bulan ini dan semuanya dibaca: ' + info.folderNames.join('; ') + '.';
    }
    const skipped = info.skipped;
    if (skipped.length) {
      base.warning = (base.warning ? base.warning + ' ' : '') + skipped.length +
        ' item di folder bulan ini tidak terbaca sebagai file store: ' +
        skipped.slice(0, 8).join('; ') + (skipped.length > 8 ? '; ...' : '') + '.';
    }
  } catch (e) {}
  return base;
}

function runAutoFindingFromSidebar(payload) {
  payload = payload || {};
  const year = String(payload.year || '').trim();
  const month = Number(payload.month);
  const selectedStores = Array.isArray(payload.selectedStores) ? payload.selectedStores : [];
  const startDay = parseInt(payload.startDay, 10);
  const endDay = parseInt(payload.endDay, 10);
  const targetMode = String(payload.targetMode || 'BOTH').toUpperCase();
  const targetSheet = String(payload.targetSheet || 'AUTO').toUpperCase();
  if (!/^20\d{2}$/.test(year)) throw new Error('Tahun tidak valid.');
  if (!(month >= 1 && month <= 12)) throw new Error('Bulan tidak valid.');
  if (!selectedStores.length) throw new Error('Pilih minimal 1 store terlebih dahulu.');
  const daysInMonth = new Date(Number(year), month, 0).getDate();
  if (isNaN(startDay) || isNaN(endDay) || startDay < 1 || endDay > daysInMonth || startDay > endDay) {
    throw new Error('Rentang tanggal tidak valid. Bulan terpilih memiliki ' + daysInMonth + ' hari.');
  }
  if (['BOTH','PENYUSUTAN','VARIANCE'].indexOf(targetMode) < 0) throw new Error('Mode pemeriksaan tidak valid.');
  if (['AUTO','REGION 1','REGION 2'].indexOf(targetSheet) < 0) throw new Error('Sheet tujuan tidak valid.');
  return executeAutoFinding(year, month, startDay, endDay, selectedStores, targetMode, targetSheet);
}

function executeAutoFinding(year, month, startDay, endDay, targetStores, targetMode, targetSheet) {
  const sourceMonthFolders = findMonthFolders_(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID, year, month);
  if (!sourceMonthFolders.length) throw new Error('Folder Data Analysis untuk ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan. Periksa struktur folder Tahun > Bulan.');
  const findingInfo = findMonthlyFindingFile_(year, month);
  if (!findingInfo) throw new Error('File Finding bulanan ' + monthLabel_(month) + ' ' + year + ' tidak ditemukan di folder Finding/' + year + '.');

  const masterSs = SpreadsheetApp.openById(findingInfo.id);
  const fullRegionMap = buildStoreRegionMap_(masterSs);
  const built = buildStoreEntries_(sourceMonthFolders, fullRegionMap);
  const entryByName = {};
  built.entries.forEach(function(e) { entryByName[e.name] = e; });

  const storesToProcess = targetStores.map(function(s){return String(s || '').trim().toUpperCase();})
    .filter(function(s){return !!entryByName[s];});
  if (!storesToProcess.length) throw new Error('Store yang dipilih tidak ditemukan di folder Data Analysis bulan ini. Muat ulang daftar store.');

  const today = new Date();
  const confirmDay = today.getDate();
  const daysInSelectedMonth = new Date(Number(year), Number(month), 0).getDate();
  const dueDay = Math.min(confirmDay + AUTO_FINDING_CFG.DUE_DATE_OFFSET_DAYS, daysInSelectedMonth);
  const sheetR1 = masterSs.getSheetByName('REGION 1');
  const sheetR2 = masterSs.getSheetByName('REGION 2');
  if (!sheetR1 || !sheetR2) throw new Error("File Finding harus memiliki sheet 'REGION 1' dan 'REGION 2'.");

  cleanupOrphanBlankItemRows_(sheetR1);
  cleanupOrphanBlankItemRows_(sheetR2);
  const dropdownLookup = {'REGION 1':getItemDropdownLookup_(sheetR1),'REGION 2':getItemDropdownLookup_(sheetR2)};
  const colLookup = {
    'REGION 1':{E:getItemDropdownLookup_(sheetR1, 5), F:getItemDropdownLookup_(sheetR1, 6), H:getItemDropdownLookup_(sheetR1, 8)},
    'REGION 2':{E:getItemDropdownLookup_(sheetR2, 5), F:getItemDropdownLookup_(sheetR2, 6), H:getItemDropdownLookup_(sheetR2, 8)}
  };
  const existingKeys = {'REGION 1':getExistingFindingKeys_(sheetR1),'REGION 2':getExistingFindingKeys_(sheetR2)};
  const newRows = {'REGION 1':[],'REGION 2':[]};
  const warnings = [];
  const newArrivalNotes = [];
  let scannedCount = 0;

  storesToProcess.forEach(function(storeName) {
    const entry = entryByName[storeName];
    // AUTO mengikuti mapping STORE HANDLE. Pilihan REGION memaksa semua hasil ke sheet tersebut.
    const targetRegion = targetSheet === 'AUTO' ? entry.region : targetSheet;
    if (!targetRegion) { warnings.push(storeName + ' (tidak terdaftar di STORE HANDLE; pilih sheet tujuan manual)'); return; }
    const opened = openStoreSpreadsheet_(entry.info);
    if (!opened || !opened.ss) { warnings.push(storeName + ' (gagal membuka file; XLSX memerlukan Drive API)'); return; }
    try {
      scannedCount++;
      const scanOut = collectStoreFindings_(opened.ss, storeName, startDay, endDay, targetMode);
      scanOut.newArrivals.forEach(function(note){newArrivalNotes.push(note);});
      scanOut.findings.forEach(function(f) {
        const resolvedItem = resolveDropdownItem_(f.rawItem, f.findingSheet, f.category, dropdownLookup[targetRegion]);
        if (!resolvedItem) { warnings.push(storeName + ' Tgl ' + f.dataDate + ': "' + f.rawItem + '" tidak ditemukan di dropdown ITEM ' + targetRegion); return; }
        const uniqueKey = [f.dataDate,storeName,normalizeKey_(f.findingSheet),normalizeKey_(f.klasifikasi),normalizeKey_(resolvedItem)].join('|');
        if (existingKeys[targetRegion][uniqueKey]) return;
        // Samakan tulisan kolom E, F, H dengan dropdown di sheet tujuan (case-sensitive)
        const cl = colLookup[targetRegion];
        const klasOut = resolveColumnValue_(f.klasifikasi, cl.E);
        const sheetOut = resolveColumnValue_(f.findingSheet, cl.F);
        const statusOut = resolveColumnValue_('NOT CLEAR', cl.H);
        if (klasOut === null || sheetOut === null || statusOut === null) {
          warnings.push(storeName + ' Tgl ' + f.dataDate + ': nilai "' + (klasOut === null ? f.klasifikasi : (sheetOut === null ? f.findingSheet : 'NOT CLEAR')) + '" tidak ada di dropdown ' + targetRegion + ' (kolom ' + (klasOut === null ? 'E' : (sheetOut === null ? 'F' : 'H')) + ')');
          return;
        }
        existingKeys[targetRegion][uniqueKey] = true;
        newRows[targetRegion].push([f.dataDate,confirmDay,dueDay,storeName,klasOut,sheetOut,resolvedItem,statusOut,'','']);
      });
    } catch (err) {
      warnings.push(storeName + ' (error: ' + err.message + ')');
    } finally {
      if (opened.tempId) { try { DriveApp.getFileById(opened.tempId).setTrashed(true); } catch (e) {} }
    }
  });

  [['REGION 1', sheetR1], ['REGION 2', sheetR2]].forEach(function(p) {
    try {
      // Tulis per store: store pertama selesai dulu, baru store berikutnya
      appendRowsAfterLastData_(p[1], sortRowsByDate_(newRows[p[0]], storesToProcess));
    } catch (err) {
      warnings.push('Gagal menulis ke ' + p[0] + ': ' + err.message);
      newRows[p[0]] = [];
    }
  });
  SpreadsheetApp.flush();
  return {year:year, month:monthLabel_(month), findingFileName:findingInfo.name, targetSheet:targetSheet,
    processedCount:scannedCount, selectedCount:storesToProcess.length, startDay:startDay, endDay:endDay,
    region1Added:newRows['REGION 1'].length, region2Added:newRows['REGION 2'].length,
    missingFiles:warnings, newArrivalNotes:newArrivalNotes};
}

/**
 * ============================================================================
 * 2. FOLDER, BULAN & FILE (TAHUN > BULAN > FILE STORE)
 * ============================================================================
 */
function getAvailableYears_() {
  const set = {};
  [AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID,AUTO_FINDING_CFG.FINDING_ROOT_ID].forEach(function(id) {
    const it = DriveApp.getFolderById(id).getFolders();
    while (it.hasNext()) { const name = it.next().getName().trim(); if (/^20\d{2}$/.test(name)) set[name] = true; }
  });
  return Object.keys(set).sort();
}

function monthLabel_(month) { return MONTHS[Number(month)-1].name; }
function normalizeFolderName_(name) { return normalizeKey_(name).replace(/\s+/g,''); }

/**
 * Cocokkan teks (nama folder / file) dengan bulan berdasarkan token.
 * Contoh cocok: "06 Juni", "JUNI 2026", "FINDING JUNI 2026", "Juni2026", "6".
 */
function monthTextMatches_(text, month) {
  const m = MONTHS[month-1];
  const tokens = normalizeKey_(text).split(' ').filter(Boolean);
  const aliases = m.aliases.map(normalizeKey_);
  const two = ('0'+month).slice(-2);
  return tokens.some(function(t) {
    if (t === String(month) || t === two) return true;
    return aliases.some(function(a) {
      return t === a || (a.length >= 4 && t.indexOf(a) === 0);
    });
  });
}
function folderMatchesMonth_(folderName, month) { return monthTextMatches_(folderName, month); }

function findChildFolderByName_(parent, name) {
  const it = parent.getFolders(); const target = normalizeFolderName_(name);
  while (it.hasNext()) { const f = it.next(); if (normalizeFolderName_(f.getName()) === target) return f; }
  return null;
}
/**
 * Semua folder bulan yang cocok di dalam folder tahun (bisa lebih dari satu, mis. "Desember"
 * dan "Desember L&D"). Semuanya dibaca, bukan hanya yang pertama ketemu.
 */
function findMonthFolders_(rootId, year, month) {
  const out = [];
  const root = DriveApp.getFolderById(rootId);
  const yearFolder = findChildFolderByName_(root, year);
  if (!yearFolder) return out;
  const it = yearFolder.getFolders();
  while (it.hasNext()) { const f = it.next(); if (folderMatchesMonth_(f.getName(), month)) out.push(f); }
  return out;
}

/**
 * Kumpulkan file dari folder bulan beserta subfolder di dalamnya (maksimal 2 tingkat),
 * tanpa duplikat ID file.
 */
function collectFilesDeep_(folder, depth, files, seen, others, folderNames) {
  const fit = folder.getFiles();
  while (fit.hasNext()) {
    const f = fit.next(); const id = f.getId();
    if (seen[id]) continue; seen[id] = true;
    const mt = f.getMimeType();
    const isSheet = mt===MimeType.GOOGLE_SHEETS || mt===MimeType.MICROSOFT_EXCEL ||
      mt==='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || mt==='application/vnd.ms-excel';
    if (isSheet) files.push(f);
    else others.push(f.getName() + ' [' + mt.replace('application/vnd.google-apps.','gdrive:') + ']');
  }
  if (depth <= 0) return;
  const dit = folder.getFolders();
  while (dit.hasNext()) {
    const sub = dit.next();
    folderNames.push(folder.getName() + '/' + sub.getName());
    collectFilesDeep_(sub, depth - 1, files, seen, others, folderNames);
  }
}

function readMonthFolders_(monthFolders) {
  const files = [], seen = {}, others = [], folderNames = [];
  monthFolders.forEach(function(mf) {
    folderNames.push(mf.getName());
    collectFilesDeep_(mf, 2, files, seen, others, folderNames);
  });
  return {files:files, skipped:others, folderNames:folderNames};
}

function getSpreadsheetFilesInFolder_(folder) {
  const out=[]; const it=folder.getFiles();
  while(it.hasNext()) { const f=it.next(); const mt=f.getMimeType();
    if(mt===MimeType.GOOGLE_SHEETS || mt===MimeType.MICROSOFT_EXCEL || mt==='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' || mt==='application/vnd.ms-excel') out.push(f);
  }
  return out;
}

/** Status ketersediaan tiap bulan pada satu tahun (folder data & file Finding). */
function getMonthAvailability_(year) {
  const out = {};
  MONTHS.forEach(function(m) { out[m.value] = {data:false, finding:false}; });

  const dataYear = findChildFolderByName_(DriveApp.getFolderById(AUTO_FINDING_CFG.DATA_ANALYSIS_ROOT_ID), year);
  if (dataYear) {
    const names = [];
    const it = dataYear.getFolders();
    while (it.hasNext()) names.push(it.next().getName());
    MONTHS.forEach(function(m) {
      out[m.value].data = names.some(function(n){ return folderMatchesMonth_(n, m.value); });
    });
  }

  const findingYear = findChildFolderByName_(DriveApp.getFolderById(AUTO_FINDING_CFG.FINDING_ROOT_ID), year);
  if (findingYear) {
    const fileNames = getSpreadsheetFilesInFolder_(findingYear)
      .filter(function(f){return f.getMimeType()===MimeType.GOOGLE_SHEETS;})
      .map(function(f){return f.getName().replace(/\.xlsx?$/i,'');});
    const folderNames = [];
    const it2 = findingYear.getFolders();
    while (it2.hasNext()) folderNames.push(it2.next().getName());
    MONTHS.forEach(function(m) {
      out[m.value].finding =
        fileNames.some(function(n){ return monthTextMatches_(n, m.value); }) ||
        folderNames.some(function(n){ return folderMatchesMonth_(n, m.value); });
    });
  }
  return out;
}

function findMonthlyFindingFile_(year, month) {
  const root=DriveApp.getFolderById(AUTO_FINDING_CFG.FINDING_ROOT_ID);
  const yearFolder=findChildFolderByName_(root, year);
  if(!yearFolder) return null;

  // Struktur utama: Finding/Tahun/<file yang namanya memuat bulan>
  let candidates=getSpreadsheetFilesInFolder_(yearFolder).filter(function(f){
    return monthTextMatches_(f.getName().replace(/\.xlsx?$/i,''), month);
  });
  // Struktur alternatif: Finding/Tahun/Bulan/<file Finding>
  const monthFolders=yearFolder.getFolders();
  while(monthFolders.hasNext()) {
    const monthFolder=monthFolders.next();
    if(folderMatchesMonth_(monthFolder.getName(),month)) candidates=candidates.concat(getSpreadsheetFilesInFolder_(monthFolder));
  }
  candidates=candidates.filter(function(f){return f.getMimeType()===MimeType.GOOGLE_SHEETS;});
  if(!candidates.length) return null;

  if(candidates.length>1) {
    const named=candidates.filter(function(f){return normalizeKey_(f.getName()).indexOf('FINDING')>-1;});
    if(named.length) candidates=named;
  }
  if(candidates.length>1) {
    throw new Error('Nama file Finding bulan ' + monthLabel_(month) + ' ' + year + ' ambigu. Pastikan hanya ada satu file yang namanya mencantumkan bulan tersebut.');
  }
  const f=candidates[0];
  return {id:f.getId(),name:f.getName(),mimeType:f.getMimeType(),isGoogleSheet:true};
}

/**
 * Ambil nama store dari nama file. Folder bulan sudah menjadi filter periode, jadi nama file
 * TIDAK perlu berawalan "DATA ANALYSIS". Token "pembungkus" yang dibuang dari AWAL/AKHIR nama:
 *   DATA, ANALYSIS, ANALISIS, ANALISA, COPY, OF, SALINAN, DARI, tahun (20xx), nama bulan,
 *   dan gabungan bulan+tahun (mis. DESEMBER2026).
 * Token yang dipakai nama store di STORE HANDLE (protectedTokens) tidak pernah dibuang.
 * Contoh:
 *   "12. DATA ANALYSIS 2026 DESEMBER HARAPAN INDAH"    -> "HARAPAN INDAH"
 *   "DATA ANALYSIS - CIKARANG"                        -> "CIKARANG"
 *   "DATA ANALYSIS - 2026 - DESEMBER - MEGA CIKARANG"  -> "MEGA CIKARANG"
 *   "BALARAJA"                                         -> "BALARAJA"
 *   "Desember 2026 - Kosambi Karawang - Data Analysis" -> "Kosambi Karawang"
 * Mengembalikan null bila setelah dibersihkan tidak ada nama store tersisa.
 */
function extractStoreName_(fileName, protectedTokens) {
  protectedTokens = protectedTokens || {};
  // buang nomor urut di depan nama file, contoh "12. DATA ANALYSIS ..." atau "3) ..."
  const base = String(fileName || '').replace(/\.(xlsx?|xlsm)$/i,'').trim().replace(/^\d{1,3}\s*[.)]\s*/, '');
  const tokens = base.split(/[\s\-\u2013\u2014:_]+/).filter(Boolean);

  const monthTokens = {};
  MONTHS.forEach(function(m) {
    m.aliases.forEach(function(a) { monthTokens[normalizeKey_(a)] = true; });
  });
  const wrapperWords = {DATA:1, ANALYSIS:1, ANALISIS:1, ANALISA:1, COPY:1, OF:1, SALINAN:1, DARI:1};

  const isNoise = function(t) {
    const k = normalizeKey_(t);
    if (!k) return true;
    if (protectedTokens[k]) return false;
    if (/^20\d{2}$/.test(k) || monthTokens[k] || wrapperWords[k]) return true;
    const glued = k.match(/^([A-Z]+)(20\d{2})$/); // contoh: DESEMBER2026
    return !!(glued && monthTokens[glued[1]]);
  };

  while (tokens.length && isNoise(tokens[0])) tokens.shift();
  while (tokens.length && isNoise(tokens[tokens.length - 1])) tokens.pop();
  const name = tokens.join(' ').trim();
  return name || null;
}

/** Kunci tanpa spasi: "JATI ASIH" == "JATIASIH", "PULO GEBANG" == "PULOGEBANG". */
function compactKey_(name) {
  return normalizeKey_(name).replace(/ /g, '');
}

/**
 * Kunci kata terurut: "KOSAMBI KARAWANG" == "KARAWANG KOSAMBI" (kata sama, urutan beda),
 * tetapi "CIKARANG" != "MEGA CIKARANG" (jumlah kata beda).
 */
function storeMatchKey_(name) {
  return normalizeKey_(name).split(' ').filter(Boolean).sort().join(' ');
}

/**
 * Bangun daftar store dari SEMUA file spreadsheet di folder bulan, lalu cocokkan dengan
 * STORE HANDLE untuk mendapatkan region.
 * Pencocokan PERSIS, dengan dua toleransi yang aman: (1) spasi diabaikan, (2) urutan kata
 * diabaikan. Tidak ada pencocokan sebagian, supaya "CIKARANG" tidak tertukar dengan
 * "MEGA CIKARANG" / "DELTAMAS CIKARANG", dan "KARAWANG" tidak tertukar dengan
 * "KARAWANG KOSAMBI". Store yang tidak ada di STORE HANDLE tampil sebagai belum cocok
 * (region kosong) dan butuh sheet tujuan manual.
 */
function buildStoreEntries_(monthFolders, regionMap) {
  const handleByCompact = {}, handleByTokens = {}, protectedTokens = {};
  Object.keys(regionMap).forEach(function(n) {
    const h = {name:n, region:regionMap[n]};
    handleByCompact[compactKey_(n)] = h;
    handleByTokens[storeMatchKey_(n)] = h;
    normalizeKey_(n).split(' ').forEach(function(t) { if (t) protectedTokens[t] = true; });
  });

  const byKey = {};
  readMonthFolders_(monthFolders).files.forEach(function(f) {
    const raw = extractStoreName_(f.getName(), protectedTokens);
    if (!raw) return;
    const compact = compactKey_(raw);
    if (!compact) return;
    const h = handleByCompact[compact] || handleByTokens[storeMatchKey_(raw)] || null;
    const key = h ? 'H:' + h.name : 'F:' + compact;
    const isGs = (f.getMimeType() === MimeType.GOOGLE_SHEETS);
    if (byKey[key] && (byKey[key].info.isGoogleSheet || !isGs)) return; // utamakan Google Sheets
    byKey[key] = {
      h:h, label:raw.toUpperCase(),
      info:{id:f.getId(), name:f.getName(), mimeType:f.getMimeType(), isGoogleSheet:isGs}
    };
  });

  const claimed = {};
  const entries = Object.keys(byKey).map(function(k) {
    const e = byKey[k]; const h = e.h;
    if (h) claimed[h.name] = true;
    return {name: h ? h.name : e.label, region: h ? h.region : '', matched: !!h,
      fileName: e.info.name, info: e.info};
  }).sort(function(a, b) { return a.name < b.name ? -1 : (a.name > b.name ? 1 : 0); });

  const unmatchedHandle = Object.keys(regionMap).filter(function(n) { return !claimed[n]; }).sort();
  return {entries: entries, unmatchedHandle: unmatchedHandle};
}

/**
 * Diagnostik folder bulan: folder/subfolder yang dibaca dan item yang BUKAN spreadsheet
 * yang dikenali (mis. shortcut, PDF), supaya terlihat kenapa suatu store tidak muncul.
 */
function describeMonthFolders_(monthFolders) {
  const r = readMonthFolders_(monthFolders);
  return {folderNames:r.folderNames, skipped:r.skipped};
}

function openStoreSpreadsheet_(fileInfo) {
  if(fileInfo.isGoogleSheet) return {ss:SpreadsheetApp.openById(fileInfo.id),tempId:null};
  if(typeof Drive!=='undefined' && Drive.Files) {
    try { const temp=Drive.Files.copy({title:'[TEMP] '+fileInfo.name,mimeType:MimeType.GOOGLE_SHEETS},fileInfo.id);
      return {ss:SpreadsheetApp.openById(temp.id),tempId:temp.id};
    } catch(e) { return null; }
  }
  return null;
}

/**
 * ============================================================================
 * 3. RULE ENGINE
 * ============================================================================
 */
function collectStoreFindings_(storeSs, storeName, startDay, endDay, targetMode) {
  const findings = [];
  const newArrivals = [];

  const checkPen = (targetMode === "BOTH" || targetMode === "PENYUSUTAN");
  const checkVar = (targetMode === "BOTH" || targetMode === "VARIANCE");

  // --------------------------------------------------------------------------
  // A. SHEET PENYUSUTAN -> KLASIFIKASI: ANOMALI DATA | FINDING SHEET: PENYUSUTAN
  //    Aturan:
  //    1) QTY plus (QTY > 0), lampu tidak perlu, ATAU
  //    2) |Persentase| > 6 DAN indicator lamp merah (🔴)
  //    Pengecualian (tidak direkap): lamp merah + |Persentase| = 100.
  //    Barang baru datang (merah, QTY 0, % 0) hanya jadi catatan.
  //    Item buah ditulis sebagai buah utuh: contoh "Alpukat (Utuh)"
  // --------------------------------------------------------------------------
  if (checkPen) {
    const shPen = findSheetFlexible_(storeSs, "Penyusutan");
    if (shPen && shPen.getLastRow() >= 4) {
      const penRange = shPen.getDataRange();
      const penData = penRange.getValues();
      const penDisplay = penRange.getDisplayValues(); // untuk membaca persentase sesuai tampilan sel
      let penCategory = "BUAH POTONG";

      for (let r = 0; r < penData.length; r++) {
        if (rowHasAdjustByCC_(penData[r])) continue;

        const colA = normalizeKey_(penData[r][0]);
        const rawItem = String(penData[r][1] || "").trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (colA === "SKU" || itemUpper === "BUAH POTONG" || itemUpper === "BUAH PERAS" || itemUpper === "TOTAL") {
          if (itemUpper === "BUAH POTONG" || itemUpper === "BUAH PERAS") {
            penCategory = itemUpper;
          }
          continue;
        }

        for (let d = startDay; d <= endDay; d++) {
          const sysCol  = 4 + (d - 1) * 5;
          const actCol  = 5 + (d - 1) * 5;
          const qtyCol  = 6 + (d - 1) * 5;
          const pctCol  = 7 + (d - 1) * 5;
          const lampCol = 8 + (d - 1) * 5;
          if (lampCol >= penData[r].length) break;

          const sys  = toNumberOrNull_(penData[r][sysCol]);
          const act  = toNumberOrNull_(penData[r][actCol]);
          const qty  = toNumberOrNull_(penData[r][qtyCol]);
          const pct  = toPercentPointsOrNull_(penDisplay[r][pctCol], penData[r][pctCol]);
          const lamp = String(penData[r][lampCol] || "").trim();

          if (qty === null) continue;

          const isLampRed = lamp.indexOf("🔴") > -1;

          // Indikasi barang baru datang (lamp 🔴 tapi qty=0 & pct=0)
          if (isLampRed && qty === 0 && (pct === 0 || pct === null)) {
            if ((sys !== null && sys !== 0) || (act !== null && act !== 0)) {
              newArrivals.push(storeName + " | Tgl " + d + " : " + rawItem + " (Utuh)");
            }
            continue;
          }

          // Pengecualian: merah + 100% tidak direkap
          if (isLampRed && pct !== null && Math.round(Math.abs(pct) * 100) / 100 === 100) continue;

          const isPlusAnomaly   = (qty > 0);
          const isRedPctAnomaly = (isLampRed && pct !== null && Math.abs(pct) > 6);

          if (isPlusAnomaly || isRedPctAnomaly) {
            findings.push({
              dataDate: d,
              klasifikasi: "ANOMALI DATA",
              findingSheet: "PENYUSUTAN",
              rawItem: rawItem,
              category: penCategory
            });
          }
        }
      }
    }
  }

  // --------------------------------------------------------------------------
  // B. SHEET VARIANCE - USAGE -> KLASIFIKASI: DATA VARIANCE ± | FINDING SHEET: ANALYSIS - USAGE
  //    Aturan per kategori: lihat isVarianceAnomaly_
  // --------------------------------------------------------------------------
  if (checkVar) {
    const shVar = findSheetFlexible_(storeSs, "Variance - Usage");
    if (shVar && shVar.getLastRow() >= 4) {
      const varData = shVar.getDataRange().getValues();
      let currentCategory = "";
      const knownCategories = [
        "BUAH POTONG",
        "BUAH FROZEN",
        "BUAH PERAS",
        "CEMILAN",
        "NEW PRODUCT DEVELOPMENT"
      ];

      for (let r = 0; r < varData.length; r++) {
        const sku = normalizeKey_(varData[r][0]);
        const rawItem = String(varData[r][1] || "").trim();
        const itemUpper = normalizeKey_(rawItem);

        if (!rawItem) continue;
        if (sku === "SKU" || knownCategories.indexOf(itemUpper) > -1 || itemUpper === "TOTAL") {
          if (knownCategories.indexOf(itemUpper) > -1) {
            currentCategory = itemUpper;
          }
          continue;
        }
        if (!currentCategory || rowHasAdjustByCC_(varData[r])) continue;

        for (let d = startDay; d <= endDay; d++) {
          const sysCol  = 4 + (d - 1) * 5;
          const qtyCol  = 6 + (d - 1) * 5;
          const lampCol = 8 + (d - 1) * 5;
          if (lampCol >= varData[r].length) break;

          const sys  = toNumberOrNull_(varData[r][sysCol]);
          const qty  = toNumberOrNull_(varData[r][qtyCol]);
          const lamp = String(varData[r][lampCol] || "").trim();

          if (qty === null) continue;
          if (sys === 0) continue; // Aturan Auto Red: System = 0.00 diabaikan

          if (isVarianceAnomaly_(currentCategory, itemUpper, qty, lamp)) {
            findings.push({
              dataDate: d,
              klasifikasi: "DATA VARIANCE ±",
              findingSheet: "ANALYSIS - USAGE",
              rawItem: rawItem,
              category: currentCategory
            });
          }
        }
      }
    }
  }

  return { findings: findings, newArrivals: newArrivals };
}

/**
 * ============================================================================
 * RULE ENGINE VARIANCE - USAGE
 * ============================================================================
 */
function isVarianceAnomaly_(category, itemUpper, qty, lamp) {
  const absQty = Math.abs(qty);
  const isLampRed = lamp.indexOf("🔴") > -1;

  switch (category) {
    case "BUAH POTONG":
    case "BUAH FROZEN":
      if (absQty > 2) return true;
      if (absQty >= 1 && isLampRed) return true;
      return false;

    case "BUAH PERAS":
      if (absQty > 0.5) return true;
      if (absQty >= 0.5 && isLampRed) return true;
      return false;

    case "CEMILAN":
      // Pengecualian: Singkong & Kentang Goreng memakai ambang Qty sendiri (tanpa lampu)
      if (itemUpper === "SINGKONG") return qty >= 87.5;
      if (itemUpper === "KENTANG GORENG") return qty >= 200;
      return (qty !== 0) && isLampRed;

    case "NEW PRODUCT DEVELOPMENT":
      if (itemUpper === "KURMA") return (absQty >= 50) || isLampRed;
      if (itemUpper === "AIR KELAPA") return (absQty >= 200) || isLampRed;
      if (itemUpper === "DAGING KELAPA") return (absQty >= 0.1) || isLampRed;
      if (itemUpper === "BAKMIE" || itemUpper === "BAKSO" || itemUpper === "TAHU WALIK") {
        return (qty !== 0) && isLampRed;
      }
      return false;

    default:
      return false;
  }
}

/**
 * ============================================================================
 * 4. PEMETAAN ITEM SESUAI DATA VALIDATION KOLOM G MASTER FINDING
 * ============================================================================
 */
function getItemDropdownLookup_(sheet, col) {
  col = col || 7; // default kolom G (item)
  const info = { strict: false, exactMap: {}, list: [] };
  if (!sheet) return info;

  const checkRows = [2, 10, Math.max(2, findLastFilledDataRow_(sheet))];
  let rule = null;

  for (let i = 0; i < checkRows.length; i++) {
    if (checkRows[i] <= sheet.getMaxRows()) {
      const r = sheet.getRange(checkRows[i], col).getDataValidation();
      if (r && r.getCriteriaType() === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) {
        rule = r;
        break;
      }
    }
  }

  if (!rule) return info;

  const criteriaVals = rule.getCriteriaValues();
  const allowedList = (criteriaVals && Array.isArray(criteriaVals[0])) ? criteriaVals[0] : [];
  info.strict = !rule.getAllowInvalid();

  allowedList.forEach(function(val) {
    const clean = String(val || "").trim();
    if (!clean) return;
    info.list.push(clean);
    info.exactMap[normalizeKey_(clean)] = clean;
  });

  return info;
}

/**
 * Samakan nilai dengan tulisan persis di dropdown kolom (mis. "PENYUSUTAN" -> "Penyusutan").
 * Validasi dropdown Google Sheets membedakan huruf besar/kecil. Mengembalikan null bila
 * dropdown ketat (Reject Input) dan nilai tidak ada di daftar.
 */
function resolveColumnValue_(value, dropdownInfo) {
  if (!dropdownInfo || !dropdownInfo.list.length) return value;
  const exact = dropdownInfo.exactMap[normalizeKey_(value)];
  if (exact) return exact;
  return dropdownInfo.strict ? null : value;
}

function resolveDropdownItem_(rawItem, findingSheet, category, dropdownInfo) {
  const cleanRaw = String(rawItem || "").trim();
  if (!cleanRaw) return "";

  const candidates = [];

  if (findingSheet === "PENYUSUTAN") {
    // Penyusutan menggunakan buah utuh, contoh: Alpukat (Utuh)
    candidates.push(cleanRaw + " (Utuh)");
    candidates.push(cleanRaw);
    candidates.push(cleanRaw + " (Potong)");
  } else if (findingSheet === "ANALYSIS - USAGE") {
    if (category === "BUAH POTONG" || category === "BUAH FROZEN") {
      candidates.push(cleanRaw + " (Potong)");
      candidates.push(cleanRaw);
    } else if (category === "BUAH PERAS") {
      candidates.push(cleanRaw + " (Air)");
      candidates.push(cleanRaw + " Potong");
      candidates.push(cleanRaw + " (Utuh)");
      candidates.push(cleanRaw);
    } else {
      // CEMILAN / NEW PRODUCT DEVELOPMENT
      candidates.push(cleanRaw);
      candidates.push(cleanRaw + " (Pack)");
      candidates.push(cleanRaw + " (Pcs)");
      candidates.push(cleanRaw + " (Gram)");
      candidates.push(cleanRaw + " (Ml)");
      candidates.push(cleanRaw + " (Kg)");
      candidates.push(cleanRaw + " (Potong)");
    }
  } else {
    candidates.push(cleanRaw);
  }

  // Jika sheet tidak memakai dropdown list di Kolom G, kembalikan kandidat utama
  if (!dropdownInfo || dropdownInfo.list.length === 0) {
    return candidates[0];
  }

  // 1. Cari kecocokan persis di daftar dropdown
  for (let i = 0; i < candidates.length; i++) {
    const key = normalizeKey_(candidates[i]);
    if (dropdownInfo.exactMap[key]) {
      return dropdownInfo.exactMap[key];
    }
  }

  // 2. Fallback pencarian awalan nama item di daftar dropdown
  const baseKey = normalizeKey_(cleanRaw);
  const preferredSuffix = (findingSheet === "PENYUSUTAN") ? "UTUH" : "POTONG";

  const partialMatches = dropdownInfo.list.filter(function(opt) {
    const optKey = normalizeKey_(opt);
    return optKey === baseKey || optKey.indexOf(baseKey + " ") === 0;
  });

  if (partialMatches.length > 0) {
    for (let j = 0; j < partialMatches.length; j++) {
      if (normalizeKey_(partialMatches[j]).indexOf(preferredSuffix) > -1) {
        return partialMatches[j];
      }
    }
    return partialMatches[0];
  }

  // 3. Jika aturan Data Validation ketat (Reject Input) dan tidak ditemukan di daftar, kembalikan kosong agar tidak crash
  return dropdownInfo.strict ? "" : candidates[0];
}

/**
 * ============================================================================
 * 5. HELPER FUNCTIONS (FILE .XLSX & PENULISAN BARIS AKTUAL)
 * ============================================================================
 */
function findSheetFlexible_(spreadsheet, targetName) {
  const sheets = spreadsheet.getSheets();
  const targetNorm = normalizeKey_(targetName);

  for (let i = 0; i < sheets.length; i++) {
    if (normalizeKey_(sheets[i].getName()) === targetNorm) {
      return sheets[i];
    }
  }
  for (let i = 0; i < sheets.length; i++) {
    if (normalizeKey_(sheets[i].getName()).indexOf(targetNorm) > -1) {
      return sheets[i];
    }
  }
  return null;
}

function cleanupOrphanBlankItemRows_(sheet) {
  if (!sheet) return;
  const maxRow = sheet.getLastRow();
  if (maxRow < 2) return;

  const vals = sheet.getRange(1, 1, maxRow, 10).getValues();
  for (let r = vals.length - 1; r >= 1; r--) {
    const hasMeta = String(vals[r][0] || "").trim() !== "" || String(vals[r][3] || "").trim() !== "";
    const hasItem = String(vals[r][6] || "").trim() !== "";
    if (!hasMeta && !hasItem) continue;
    if (hasMeta && !hasItem) {
      sheet.getRange(r + 1, 1, 1, 10).clearContent();
    } else {
      break;
    }
  }
}

function findLastFilledDataRow_(sheet) {
  if (!sheet) return 1;
  const maxRow = sheet.getLastRow();
  if (maxRow < 2) return 1;

  const vals = sheet.getRange(1, 1, maxRow, 7).getValues();
  for (let r = vals.length - 1; r >= 1; r--) {
    const hasItem = String(vals[r][6] || "").trim() !== "";
    if (hasItem) {
      return r + 1;
    }
  }
  return 1;
}

/**
 * Urutkan baris baru PER STORE: semua baris store pertama selesai dulu, baru store berikutnya.
 * Urutan store mengikuti storeOrder (urutan pemindaian = urutan store dipilih di sidebar).
 * Di dalam tiap store: Variance (ANALYSIS - USAGE) lebih dulu, baru Penyusutan.
 * Di dalam tiap kelompok: tanggal data (kolom A) naik, lalu urutan baca di sheet (stabil lewat index).
 */
function sortRowsByDate_(rows, storeOrder) {
  storeOrder = storeOrder || [];
  const rank = {};
  storeOrder.forEach(function(s, i) { rank[String(s)] = i; });
  const storeRank = function(r) {
    const k = String(r[3]);
    return Object.prototype.hasOwnProperty.call(rank, k) ? rank[k] : storeOrder.length;
  };
  const groupRank = function(r) { return normalizeKey_(r[5]) === 'ANALYSIS USAGE' ? 0 : 1; };
  return rows.map(function(r, i) { return {r:r, i:i}; })
    .sort(function(a, b) {
      const ra = storeRank(a.r), rb = storeRank(b.r);
      if (ra !== rb) return ra - rb;
      const sa = String(a.r[3]), sb = String(b.r[3]);
      if (sa !== sb) return sa < sb ? -1 : 1;
      const ga = groupRank(a.r), gb = groupRank(b.r);
      if (ga !== gb) return ga - gb;
      const da = Number(a.r[0]), db = Number(b.r[0]);
      if (da !== db) return da - db;
      return a.i - b.i;
    })
    .map(function(x) { return x.r; });
}

function appendRowsAfterLastData_(sheet, rows) {
  if (!sheet || rows.length === 0) return;
  const validRows = rows.filter(function(r) {
    return String(r[6] || "").trim() !== "";
  });
  if (validRows.length === 0) return;

  const lastDataRow = findLastFilledDataRow_(sheet);
  const startRow = lastDataRow + 1;

  if (startRow + validRows.length - 1 > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), (startRow + validRows.length - 1) - sheet.getMaxRows());
  }

  sheet.getRange(startRow, 1, validRows.length, validRows[0].length).setValues(validRows);
}

function getExistingFindingKeys_(sheet) {
  const keys = {};
  const lastDataRow = findLastFilledDataRow_(sheet);
  if (lastDataRow < 2) return keys;

  const data = sheet.getRange(2, 1, lastDataRow - 1, 7).getValues();
  data.forEach(function(r) {
    const item = String(r[6] || "").trim();
    if (!item) return;
    const dStr = (r[0] instanceof Date && !isNaN(r[0])) ? String(r[0].getDate()) : String(r[0] || "").trim();
    const k = [
      dStr,
      String(r[3] || "").trim().toUpperCase(),
      normalizeKey_(r[5]),
      normalizeKey_(r[4]),
      normalizeKey_(item)
    ].join("|");
    keys[k] = true;
  });
  return keys;
}

function buildStoreRegionMap_(masterSs) {
  const sheet = masterSs.getSheetByName("STORE HANDLE");
  if (!sheet) throw new Error("Sheet 'STORE HANDLE' tidak ditemukan di file Master Finding.");

  const data = sheet.getDataRange().getValues();
  let colR1 = 1;
  let colR2 = 2;

  for (let c = 0; c < Math.min(3, data.length); c++) {
    for (let col = 0; col < data[c].length; col++) {
      const h = String(data[c][col] || "").trim().toUpperCase();
      if (h === "REGION 1") colR1 = col;
      if (h === "REGION 2") colR2 = col;
    }
  }

  const map = {};
  for (let r = 1; r < data.length; r++) {
    const reg1 = String(data[r][colR1] || "").trim().toUpperCase();
    const reg2 = String(data[r][colR2] || "").trim().toUpperCase();
    if (reg1 && reg1 !== "REGION 1") map[reg1] = "REGION 1";
    if (reg2 && reg2 !== "REGION 2") map[reg2] = "REGION 2";
  }
  return map;
}

function rowHasAdjustByCC_(row) {
  return row.join(" ").toUpperCase().indexOf("ADJUST BY CC") > -1;
}

function toNumberOrNull_(val) {
  if (val === "" || val === null || val === undefined) return null;
  if (typeof val === "number") return Number.isFinite(val) ? val : null;
  const cleaned = String(val).replace(/[\u00A0\s]/g, "").replace(",", ".");
  if (!cleaned) return null;
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : null;
}

/**
 * Baca persentase sesuai tampilan sel: "6%" -> 6, "6,5%" -> 6.5, angka biasa 6 -> 6.
 * Dengan begitu sel berformat persen (nilai mentah 0.06) dan sel angka biasa sama-sama benar.
 */
function toPercentPointsOrNull_(display, raw) {
  const s = String(display === undefined || display === null ? "" : display).trim();
  if (s) {
    const n = toNumberOrNull_(s.replace(/%/g, ""));
    if (n !== null) return n;
  }
  return toNumberOrNull_(raw);
}

function normalizeKey_(s) {
  return String(s || "").toUpperCase().replace(/[^A-Z0-9]+/g, " ").trim();
}