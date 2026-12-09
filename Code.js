/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: Code.gs
 * ВЕРСИЯ: v5.6.1 (Unified Core, Chronological Journal & Defect Isolation)
 * РОЛЬ: Серверное ядро WMS: коннектор, версионный кэш (Catalog/BOM/Sets/Contractors),
 *       кэшированный getStockMap (с изоляцией брака), хронологическая вставка в Журнал,
 *       сверхбыстрый бандл FBS (Tail-Window) и триггер onEdit.
 * ============================================================================
 */

const WMS_SPREADSHEET_ID = '1h_03bk54UyOdmCfZUemTOIlN6OE5vFE1VcAMnSHPNPo';

/**
 * Единый коннектор к таблице WMS (работает и внутри Google Sheets, и в Standalone Web App)
 */
function getWmsSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(WMS_SPREADSHEET_ID);
} 

// ----------------------------------------------------------------------------
// 1. МЕНЮ И ИНИЦИАЛИЗАЦИЯ
// ----------------------------------------------------------------------------
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📦 Склад WMS')
    .addItem('📈 Аналитический дашборд (Web-интерфейс)', 'openDashboardDialog')
    .addSeparator()
    .addItem('📁 Каталог номенклатуры', 'openCatalogDialog')
    .addItem('📥 Приемка по накладной (Скан / Фото)', 'openReceiptScannerDialog')
    .addItem('👥 Контрагенты', 'openContractorsDialog')
    .addSeparator()
    .addItem('🔄 Обновить кэш справочников', 'menuResetCache')
    .addItem('⬇️ Отсортировать Журнал движений (новые сверху)', 'menuSortJournalNow')
    .addToUi();
}

function showModal_(fileName, width, height, title) {
  const html = HtmlService.createHtmlOutputFromFile(fileName)
    .setWidth(width)
    .setHeight(height);
  SpreadsheetApp.getUi().showModalDialog(html, title);
}

function openCatalogDialog()          { showModal_('CatalogDialog', 1200, 780, 'Каталог номенклатуры'); }
function openReceiptScannerDialog() { showModal_('ReceiptScannerDialog', 1040, 820, '📥 Приемка по накладной (Скан / Фото)'); }

// ----------------------------------------------------------------------------
// 2. КЭШИРОВАНИЕ СПРАВОЧНИКОВ (CacheService Engine)
// ----------------------------------------------------------------------------
const CACHE_TTL_SECONDS = 21600; // 6 часов
const CACHE_KEYS = {
  CATALOG: 'WMS_CACHE_CATALOG_V6',
  BOM: 'WMS_CACHE_BOM_V5',
  SETS: 'WMS_CACHE_SETS_V5',
  CONTRACTORS: 'WMS_CACHE_CONTRACTORS_V2',
  SUPPLY_PARAMS: 'WMS_CACHE_SUPPLY_PARAMS_V2'
};

/**
 * Возвращает текущую версию данных для сквозного кэширования
 */
function getWmsDataVersion_() {
  try {
    const cache = CacheService.getScriptCache();
    let ver = cache.get('WMS_DATA_VERSION');
    if (!ver) {
      ver = String(Date.now());
      cache.put('WMS_DATA_VERSION', ver, CACHE_TTL_SECONDS);
    }
    return ver;
  } catch (e) {
    return String(Date.now());
  }
}

/**
 * Очистка кэша аналитики, остатков, журнала и планов (через смену версии данных)
 */
function invalidateDashboardCache() {
  try {
    CacheService.getScriptCache().put('WMS_DATA_VERSION', String(Date.now()), CACHE_TTL_SECONDS);
  } catch (e) {
    console.warn('Cache invalidate error: ' + e.message);
  }
}

function invalidateWmsCache() {
  try {
    CacheService.getScriptCache().removeAll([
      CACHE_KEYS.CATALOG,
      CACHE_KEYS.BOM,
      CACHE_KEYS.SETS,
      CACHE_KEYS.CONTRACTORS,
      CACHE_KEYS.SUPPLY_PARAMS
    ]);
    invalidateDashboardCache();
  } catch (e) {}
  return { success: true };
}

/**
 * Кэшированный справочник «Параметры снабжения» (A:K)
 */
function getCachedSupplyParams_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEYS.SUPPLY_PARAMS);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  const ss = getWmsSpreadsheet_();
  const sheet = ss.getSheetByName('Параметры снабжения');
  const map = {};

  if (sheet && sheet.getLastRow() >= 2) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 11).getValues();
    for (let i = 0; i < data.length; i++) {
      const r = data[i];
      const sku = String(r[0] || '').trim();
      if (!sku) continue;
      map[sku] = {
        sku: sku,
        supplier: String(r[1] || '').trim(),
        leadTime: Math.max(0, Number(r[2]) || 0),
        moq: Math.max(0, Number(r[3]) || 0),
        step: Math.max(1, Number(r[4]) || 1),
        safetyStockManual: (r[5] !== '' && r[5] !== null && !isNaN(r[5])) ? Math.max(0, Number(r[5])) : null,
        palletQty: Math.max(0, Number(r[6]) || 0),
        price: Math.max(0, Number(r[7]) || 0),
        prodRatePerDay: Math.max(0, Number(r[8]) || 0),  // I: Скорость наработки, шт./сут
        truckBatchQty: Math.max(0, Number(r[9]) || 0),   // J: Партия вывоза (авто), шт.
        scrapPct: Math.max(0, Number(r[10]) || 0)        // K: Тех. потери, %
      };
    }
  }

  try { cache.put(CACHE_KEYS.SUPPLY_PARAMS, JSON.stringify(map), CACHE_TTL_SECONDS); } catch (e) {}
  return map;
}

function menuResetCache() {
  invalidateWmsCache();
  getWmsSpreadsheet_().toast('Кэш номенклатуры, BOM, наборов и контрагентов сброшен.', '⚡ WMS Кэш', 3);
}

/**
 * Кэшированный справочник «Контрагенты» (A:W)
 */
function getCachedContractors_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEYS.CONTRACTORS);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  const ss = getWmsSpreadsheet_();
  const contrSheet = ss.getSheetByName('Контрагенты');
  const list = [];

  if (contrSheet && contrSheet.getLastRow() >= 2) {
    const contrData = contrSheet.getRange(2, 1, contrSheet.getLastRow() - 1, 23).getValues();
    for (let i = 0; i < contrData.length; i++) {
      const row = contrData[i];
      const name = String(row[3] || '').trim();
      if (!name) continue;
      list.push({
        id: String(row[0] || '').trim(),
        type: String(row[1] || '').trim(),
        role: String(row[2] || '').trim(),
        name: name,
        inn: String(row[4] || '').trim(),
        status: String(row[5] || '').trim(),
        ogrn: String(row[6] || '').trim(),
        kpp: String(row[7] || '').trim(),
        passport: String(row[8] || '').trim(),
        vehicle: String(row[9] || '').trim(),
        phone: String(row[10] || '').trim(),
        email: String(row[11] || '').trim(),
        address: String(row[12] || '').trim(),
        bank: String(row[13] || '').trim(),
        bik: String(row[14] || '').trim(),
        rs: String(row[15] || '').trim(),
        ks: String(row[16] || '').trim(),
        signer: String(row[17] || '').trim(),
        contractNum: String(row[18] || '').trim(),

        contractDate: normalizeDateStr_(row[19], Session.getScriptTimeZone() || 'GMT+3') || String(row[19] || '').trim(),
        companyAffiliation: String(row[20] || '').trim(),
        note: String(row[21] || '').trim(),
        warehouseAddress: String(row[22] || '').trim()
      });
    }
  }

  try { cache.put(CACHE_KEYS.CONTRACTORS, JSON.stringify(list), CACHE_TTL_SECONDS); } catch (e) {}
  return list;
}

/**
 * Преобразование любой ссылки Google Диска в прямую ссылку на CDN-миниатюру
 */
function extractDriveThumbnailUrl_(driveUrl, size = 400) {
  if (!driveUrl) return '';
  const match = driveUrl.match(/\/d\/([a-zA-Z0-9_-]+)/) || driveUrl.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match && match[1]) {
    return `https://lh3.googleusercontent.com/d/${match[1]}=s${size}`;
  }
  return driveUrl;
}

function getCachedCatalog_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEYS.CATALOG);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const ss = getWmsSpreadsheet_();
  const itemsSheet = ss.getSheetByName('ШК и Артикулы');
  const catalog = [];
  if (itemsSheet && itemsSheet.getLastRow() >= 2) {
    const raw = itemsSheet.getRange(2, 1, itemsSheet.getLastRow() - 1, 13).getValues();
    for (let i = 0; i < raw.length; i++) {
      const sku = String(raw[i][0] || '').trim();
      if (!sku) continue;
      const rawImg = String(raw[i][12] || '').trim();
      let imgId = '';
      if (rawImg) {
        const matchId = rawImg.match(/\/d\/([a-zA-Z0-9_-]+)/) || rawImg.match(/[?&]id=([a-zA-Z0-9_-]+)/);
        if (matchId && matchId[1]) imgId = matchId[1];
      }
      catalog.push({
        sku: sku,
        name: String(raw[i][1] || sku).trim(),
        gtin: String(raw[i][2] || '—').trim(),
        barcodeWb: String(raw[i][3] || '—').trim(),
        category: String(raw[i][4] || '').trim(),
        prodType: String(raw[i][4] || '').trim(),
        kind: String(raw[i][5] || '').trim(),
        volume: raw[i][6] ? String(raw[i][6]).trim() : '',
        tara: String(raw[i][7] || '—').trim(),
        cap: String(raw[i][8] || '—').trim(),
        indivPack: String(raw[i][9] || '—').trim(),
        transpPack: String(raw[i][10] || '—').trim(),
        brand: String(raw[i][11] || '').trim(),
        imageUrl: rawImg,
        imgId: imgId,
        thumbnailUrl: extractDriveThumbnailUrl_(rawImg, 400)
      });
    }
  }
  try { cache.put(CACHE_KEYS.CATALOG, JSON.stringify(catalog), CACHE_TTL_SECONDS); } catch (e) {}
  return catalog;
}

function getCachedBomMap_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEYS.BOM);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  const ss = getWmsSpreadsheet_();
  const bomSheet = ss.getSheetByName('Спецификации ГП (BOM)');
  const bomMap = {};

  if (bomSheet && bomSheet.getLastRow() >= 2) {
    const raw = bomSheet.getRange(2, 1, bomSheet.getLastRow() - 1, 16).getValues();
    for (let i = 0; i < raw.length; i++) {
      const sku = String(raw[i][0] || '').trim();
      if (!sku) continue;
      
      const defBox = String(raw[i][13] || '').trim();
      const comps = [
        { name: raw[i][5], norm: Number(raw[i][6]) || 0, type: 'сырье', isIndividualBox: false },
        { name: raw[i][7], norm: Number(raw[i][8]) || 0, type: 'тара', isIndividualBox: false },
        { name: raw[i][9], norm: Number(raw[i][10]) || 0, type: 'комплектующие', isIndividualBox: false },
        { name: raw[i][11], norm: 1, type: 'этикетка (лицо)', isIndividualBox: false },
        { name: raw[i][12], norm: 1, type: 'этикетка (оборот)', isIndividualBox: false },
        { name: defBox, norm: 1, type: 'инд. короб', isIndividualBox: true },
        { name: raw[i][14], norm: Number(raw[i][15]) || 0, type: 'гофротара', isIndividualBox: false }
      ].filter(c => c.name && String(c.name).trim() !== '-' && c.norm > 0);
      
      bomMap[sku] = {
        components: comps,
        defaultBox: (defBox && defBox !== '-') ? defBox : ''
      };
    }
  }

  try { cache.put(CACHE_KEYS.BOM, JSON.stringify(bomMap), CACHE_TTL_SECONDS); } catch (e) {}
  return bomMap;
}

function getCachedSetsMap_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEYS.SETS);
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }

  const ss = getWmsSpreadsheet_();
  const setsSheet = ss.getSheetByName('Комплектация наборов');
  const setsMap = {};

  if (setsSheet && setsSheet.getLastRow() >= 2) {
    const raw = setsSheet.getRange(2, 1, setsSheet.getLastRow() - 1, 5).getValues();
    for (let i = 0; i < raw.length; i++) {
      const setSku = String(raw[i][0] || '').trim();
      const compSku = String(raw[i][2] || '').trim();
      const qty = Number(raw[i][4]) || 0;
      if (!setSku || !compSku || qty <= 0) continue;
      if (!setsMap[setSku]) setsMap[setSku] = [];
      setsMap[setSku].push({ component: compSku, norm: qty });
    }
  }

  try { cache.put(CACHE_KEYS.SETS, JSON.stringify(setsMap), CACHE_TTL_SECONDS); } catch (e) {}
  return setsMap;
}

// ----------------------------------------------------------------------------
// 3. БЕЗОПАСНЫЙ РАСЧЕТ ОСТАТКОВ ПО ЖУРНАЛУ
// ----------------------------------------------------------------------------
function getStockMap() {
  const cache = CacheService.getScriptCache();
  const dataVer = (typeof getWmsDataVersion_ === 'function') ? getWmsDataVersion_() : '1';
  const cacheKey = 'WMS_STOCK_MAP_V' + dataVer;

  try {
    const cachedJson = cache.get(cacheKey);
    if (cachedJson) {
      return JSON.parse(cachedJson);
    }
  } catch (e) {}

  const map = {};
  try {
    const ss = getWmsSpreadsheet_();
    const journal = ss.getSheetByName('Журнал движений');
    if (!journal || journal.getLastRow() < 2) return map;
    const data = journal.getRange(2, 1, journal.getLastRow() - 1, 7).getValues();
    for (let i = 0; i < data.length; i++) {
      const sku = String(data[i][1] || '').trim();
      const opType = String(data[i][2] || '').trim().toLowerCase();
      const qty = Number(data[i][3]) || 0;
      const wh = String(data[i][6] || '').trim().toLowerCase();
      if (!sku || qty === 0) continue;
      if (!map[sku]) {
        map[sku] = { 'Центральный склад': 0, 'Склад FBS': 0, 'Изолятор брака': 0, cs: 0, fbs: 0, defect: 0, total: 0 };
      }
      let sign = 0;
      if (opType.includes('расход') || opType.includes('списание') || opType.includes('отгруз')) {
        sign = -1;
      } else if (opType.includes('приход') || opType === 'комплектация' || opType.includes('возврат')) {
        sign = 1;
      } else {
        sign = -1;
      }
      const amount = sign * qty;
      if (wh.includes('брак') || wh.includes('изолятор')) {
        map[sku]['Изолятор брака'] += amount;
        map[sku].defect += amount;
      } else if (wh.includes('fbs') || wh === 'фбс') {
        map[sku]['Склад FBS'] += amount;
        map[sku].fbs += amount;
        map[sku].total += amount;
      } else {
        map[sku]['Центральный склад'] += amount;
        map[sku].cs += amount;
        map[sku].total += amount;
      }
    }

    try {
      cache.put(cacheKey, JSON.stringify(map), 900);
    } catch (cacheErr) {
      console.warn('getStockMap cache put warning: ' + cacheErr.message);
    }
  } catch (err) {
    console.error('Ошибка в getStockMap: ' + err.stack);
  }
  return map;
}

/**
 * Единый кэшированный расчет динамического прогноза спроса по ГП:
 * - FBS сборка за 30 дней: WMA = 0.6 * avg7 + 0.4 * avg23
 * - Корректировка на тренд из «WB Воронка (Заказы)» (последние 7 дн. к предыдущим 7 дн., 35% влияния)
 * - Стандартное отклонение суточного спроса (sigmaDaily)
 */
function getFgDynamicForecastMap_() {
  const cache = CacheService.getScriptCache();
  const dataVer = (typeof getWmsDataVersion_ === 'function') ? getWmsDataVersion_() : '1';
  const cacheKey = 'WMS_FG_FORECAST_V' + dataVer;

  try {
    const cachedJson = cache.get(cacheKey);
    if (cachedJson) {
      return JSON.parse(cachedJson);
    }
  } catch (e) {}

  const fgForecastMap = {};
  try {
    const ss = getWmsSpreadsheet_();
    if (!ss) return fgForecastMap;
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const now = new Date();
    const todayNoon = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12, 0, 0);
    const todayIso = normalizeDateStr_(todayNoon, tz);

    const cutoff30Iso = normalizeDateStr_(new Date(todayNoon.getTime() - 29 * 86400000), tz);
    const cutoff7Iso = normalizeDateStr_(new Date(todayNoon.getTime() - 6 * 86400000), tz);
    const cutoff14Iso = normalizeDateStr_(new Date(todayNoon.getTime() - 13 * 86400000), tz);

    const fbsSheet = ss.getSheetByName('FBS сборка');
    const fbsDailyBySku = {};

    if (fbsSheet && fbsSheet.getLastRow() >= 5) {
      const fData = fbsSheet.getRange(5, 1, fbsSheet.getLastRow() - 4, 5).getValues();
      for (let i = 0; i < fData.length; i++) {
        const dIso = normalizeDateStr_(fData[i][0], tz);
        const sku = String(fData[i][2] || '').trim();
        const fact = Number(fData[i][4]) || 0;
        if (!dIso || !sku || fact <= 0) continue;
        if (dIso < cutoff30Iso || dIso > todayIso) continue;
        if (!fbsDailyBySku[sku]) fbsDailyBySku[sku] = {};
        fbsDailyBySku[sku][dIso] = (fbsDailyBySku[sku][dIso] || 0) + fact;
      }
    }

    const wbSheet = ss.getSheetByName('WB Воронка (Заказы)');
    const wbTrendRatioBySku = {};
    if (wbSheet && wbSheet.getLastRow() >= 2) {
      const wData = wbSheet.getRange(2, 1, wbSheet.getLastRow() - 1, 3).getValues();
      const wbAgg = {};
      for (let w = 0; w < wData.length; w++) {
        const dIso = normalizeDateStr_(wData[w][0], tz);
        const sku = String(wData[w][1] || '').trim();
        const qty = Number(wData[w][2]) || 0;

        if (!dIso || !sku || qty <= 0 || dIso < cutoff14Iso || dIso > todayIso) continue;
        if (!wbAgg[sku]) wbAgg[sku] = { recent7: 0, prev7: 0 };
        if (dIso >= cutoff7Iso) wbAgg[sku].recent7 += qty;
        else wbAgg[sku].prev7 += qty;
      }
      Object.keys(wbAgg).forEach(function(sku) {
        const a = wbAgg[sku];
        if (a.prev7 > 0 && a.recent7 > 0) {
          wbTrendRatioBySku[sku] = Math.max(0.7, Math.min(1.4, a.recent7 / a.prev7));
        }
      });
    }

    Object.keys(fbsDailyBySku).forEach(function(sku) {
      const dayMap = fbsDailyBySku[sku];
      let sum7 = 0;
      let sum23 = 0;
      const dailySeries = [];

      for (let d = 29; d >= 0; d--) {
        const iso = normalizeDateStr_(new Date(todayNoon.getTime() - d * 86400000), tz);
        const val = dayMap[iso] || 0;
        dailySeries.push(val);
        if (d <= 6) sum7 += val;
        else sum23 += val;
      }

      const avg7 = sum7 / 7;
      const avg23 = sum23 / 23;
      let wma = (avg23 > 0) ? (0.6 * avg7 + 0.4 * avg23) : avg7;

      if (wbTrendRatioBySku[sku]) {
        const trendFactor = 1 + (wbTrendRatioBySku[sku] - 1) * 0.35;
        wma = wma * trendFactor;
      }

      const mean30 = (sum7 + sum23) / 30;
      let variance = 0;
      for (let i = 0; i < dailySeries.length; i++) {
        variance += Math.pow(dailySeries[i] - mean30, 2);
      }
      const sigma = Math.sqrt(variance / 30);

      fgForecastMap[sku] = {
        dailyForecast: Math.round(wma * 100) / 100,
        sigmaDaily: Math.round(sigma * 100) / 100
      };
    });

    try {
      cache.put(cacheKey, JSON.stringify(fgForecastMap), 900);
    } catch (cacheErr) {
      console.warn('getFgDynamicForecastMap_ cache put warning: ' + cacheErr.message);
    }
  } catch (err) {
    console.error('Ошибка в getFgDynamicForecastMap_: ' + err.stack);
  }
  return fgForecastMap;
}

function normalizeDateStr(rawDate, tz) {
  if (!rawDate) return '';
  if (typeof rawDate === 'string') {
    const s = rawDate.trim();
    if (s.length >= 10 && /^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
    if (/^\d{2}\.\d{2}\.\d{4}$/.test(s)) {
      const p = s.split('.');
      return `${p[2]}-${p[1]}-${p[0]}`;
    }
    if (/^\d{2}\.\d{2}\.\d{2}$/.test(s)) {
      const p = s.split('.');
      return `20${p[2]}-${p[1]}-${p[0]}`;
    }
    return s.substring(0, 10);
  }
  if (rawDate instanceof Date && !isNaN(rawDate)) {
    return Utilities.formatDate(rawDate, tz || 'GMT+3', 'yyyy-MM-dd');
  }
  return '';
}

function normalizeDateStr_(rawDate, tz) {
  return normalizeDateStr(rawDate, tz);
}

/**
 * Единое форматирование даты для отображения пользователю: dd.MM.yyyy
 */
function formatDateRu_(rawDate, tz) {
  const iso = normalizeDateStr(rawDate, tz);
  if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return String(rawDate || '');
  const p = iso.split('-');
  return `${p[2]}.${p[1]}.${p[0]}`;
}

// ----------------------------------------------------------------------------
// 4. КОНТРАКТЫ ДАННЫХ ДЛЯ КЛИЕНТСКИХ ДИАЛОГОВ
// ----------------------------------------------------------------------------
function getDialogInitialData() {
  try {
    const rawCatalog = getCachedCatalog_();
    const bomMap = getCachedBomMap_();
    const kitsMap = getCachedSetsMap_();
    const stockMap = getStockMap();

    const items = [];
    const boxes = [];
    rawCatalog.forEach(it => {
      const art = it.sku;
      const pt = it.category || '';
      items.push({
        sku: art,
        name: it.name || art,
        category: pt || 'готовая продукция',
        type: pt || 'готовая продукция',
        imageUrl: it.imageUrl,
        thumbnailUrl: it.thumbnailUrl
      });
      if (pt.toLowerCase().includes('гофротара') || pt.toLowerCase().includes('короб')) {
        boxes.push(art);
      }
    });

    const sm = {};
    for (const art in stockMap) {
      sm[art] = {
        central: stockMap[art]['Центральный склад'] || 0,
        fbs: stockMap[art]['Склад FBS'] || 0,
        cs: stockMap[art]['Центральный склад'] || 0,
        total: stockMap[art].total || 0
      };
    }

    const email = Session.getActiveUser().getEmail();
    const today = Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM-dd');

    return {
      success: true,
      items: items,
      catalog: items,
      boxes: boxes,
      stockMap: sm,
      kitsMap: kitsMap,
      bomMap: bomMap,
      currentUser: email ? email.split('@')[0] : 'Складской терминал',
      today: today
    };
  } catch (err) {
    return { success: false, error: err.message, items: [], boxes: [], stockMap: {}, kitsMap: {}, bomMap: {} };
  }
}

function getCatalogDataset() {
  try {
    const catalog = getCachedCatalog_();
    const stockMap = getStockMap();
    const setsMap = getCachedSetsMap_();

    const tree = {
      'Готовая продукция': {},
      'Тара': {},
      'Крышка': [],
      'Этикетка': [],
      'Гофротара': []
    };

    catalog.forEach(it => {
      const pType = String(it.prodType || '').toLowerCase().trim();
      const brand = it.brand || 'Без бренда';
      const kind = it.kind || 'Прочее';
      const vol = it.volume ? `${it.volume}л` : 'Без объёма';
      
      const st = stockMap[it.sku] || { 'Центральный склад': 0, 'Склад FBS': 0, total: 0 };
      const cStock = st['Центральный склад'] || 0;
      const fStock = st['Склад FBS'] || 0;
      const kitComps = setsMap[it.sku] || null;

      const mappedItem = {
        sku: it.sku,
        name: it.name,
        wbBarcode: it.barcodeWb,
        gtin: it.gtin,
        brand: it.brand,
        volume: it.volume ? `${it.volume}л` : '—',
        tara: it.tara,
        cap: it.cap,
        indivPack: it.indivPack,
        transpPack: it.transpPack,
        centralStock: cStock,
        fbsStock: fStock,
        totalStock: cStock + fStock,
        kitComponents: kitComps,
        imageUrl: it.imageUrl,
        thumbnailUrl: it.thumbnailUrl
      };

      if (pType === 'готовая продукция' || pType === 'гп' || pType.includes('набор')) {
        if (!tree['Готовая продукция'][brand]) tree['Готовая продукция'][brand] = {};
        if (!tree['Готовая продукция'][brand][kind]) tree['Готовая продукция'][brand][kind] = {};
        if (!tree['Готовая продукция'][brand][kind][vol]) tree['Готовая продукция'][brand][kind][vol] = [];
        tree['Готовая продукция'][brand][kind][vol].push(mappedItem);
      } else if (pType === 'тара') {
        if (!tree['Тара'][vol]) tree['Тара'][vol] = [];
        tree['Тара'][vol].push(mappedItem);
      } else if (pType === 'крышка' || pType === 'крышки') {
        tree['Крышка'].push(mappedItem);
      } else if (pType === 'этикетка' || pType === 'этикетки') {
        tree['Этикетка'].push(mappedItem);
      } else if (pType === 'гофротара' || pType.includes('гофро')) {
        tree['Гофротара'].push(mappedItem);
      } else {
        const customTitle = pType ? (pType.charAt(0).toUpperCase() + pType.slice(1)) : 'Прочее';
        if (!tree[customTitle]) tree[customTitle] = [];
        tree[customTitle].push(mappedItem);
      }
    });

    const gpBrands = Object.keys(tree['Готовая продукция']);
    gpBrands.sort((a, b) => {
      const isEasyA = a.toLowerCase().replace(/\s+/g, '') === 'easyclean';
      const isEasyB = b.toLowerCase().replace(/\s+/g, '') === 'easyclean';
      if (isEasyA && !isEasyB) return -1;
      if (!isEasyA && isEasyB) return 1;
      return a.localeCompare(b, 'ru');
    });

    const sortedGp = {};
    gpBrands.forEach(b => {
      sortedGp[b] = tree['Готовая продукция'][b];
    });

    const taraVols = Object.keys(tree['Тара']);
    taraVols.sort((a, b) => parseFloat(b) - parseFloat(a));
    const sortedTara = {};
    taraVols.forEach(v => {
      sortedTara[v] = tree['Тара'][v];
    });

    const orderedTree = {
      'Готовая продукция': sortedGp,
      'Тара': sortedTara
    };
    for (const key in tree) {
      if (key !== 'Готовая продукция' && key !== 'Тара') {
        orderedTree[key] = tree[key];
      }
    }

    return {
      success: true,
      totalCount: catalog.length,
      tree: orderedTree
    };
  } catch (err) {
    console.error('Ошибка в getCatalogDataset:', err);
    return {
      success: false,
      totalCount: 0,
      tree: { 'Готовая продукция': {}, 'Тара': {}, 'Крышка': [], 'Этикетка': [], 'Гофротара': [] },
      error: err.message
    };
  }
}

// ----------------------------------------------------------------------------
// 5. FBS ДИАЛОГИ (Высокопроизводительные бандлы и O(1) хэш-индексы)
// ----------------------------------------------------------------------------

// ============================================================================
// СВЕРХБЫСТРЫЙ БАНДЛ И КЭШИРОВАНИЕ ДЛЯ «FBS ТЕРМИНАЛА»
// ============================================================================

const CACHE_KEY_WRITTEN_OFF_QRS = 'WMS_CACHE_WRITTEN_OFF_QRS';

/**
 * Получение кэшированного списка списанных QR-кодов из «Журнала движений».
 * Сканирует только столбцы E:G (Примечание и Склад) без выгрузки всего журнала.
 */
function getWrittenOffQrsSet_(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(CACHE_KEY_WRITTEN_OFF_QRS);
    if (cached) {
      try {
        return new Set(JSON.parse(cached));
      } catch (e) {}
    }
  }

  const ss = getWmsSpreadsheet_();
  const journal = ss.getSheetByName('Журнал движений');
  const qrsSet = new Set();

  if (journal && journal.getLastRow() >= 2) {
    const lastRow = journal.getLastRow();
    // Считываем только 3 столбца: E (Примечание), F (Категория), G (Склад)
    const jData = journal.getRange(2, 5, lastRow - 1, 3).getValues();
    for (let j = 0; j < jData.length; j++) {
      const wh = String(jData[j][2] || '').toLowerCase();
      if (wh.includes('fbs') || wh.includes('фбс')) {
        const note = String(jData[j][0] || '');
        const matches = note.match(/WB-GI-[\w-]+/gi);
        if (matches) {
          matches.forEach(q => qrsSet.add(q.toUpperCase().trim()));
        }
      }
    }
  }

  try {
    cache.put(CACHE_KEY_WRITTEN_OFF_QRS, JSON.stringify(Array.from(qrsSet)), 3600); // Кэш на 1 час
  } catch (e) {}

  return qrsSet;
}

/**
 * Единый скоростной бандл для FbsTerminalDialog.
 * Читает кэшированный каталог, поставки за дату/диапазон и определяет статусы:
 * - «списана»
 * - «собрана»
 * - «на сборке»
 */
function getFbsTerminalBundle(dStartStr, dEndStr, skipCatalog) {
  try {
    const ss = getWmsSpreadsheet_();
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const now = new Date();
    const pad2 = function(n) { return n < 10 ? '0' + n : '' + n; };
    const todayStr = now.getFullYear() + '-' + pad2(now.getMonth() + 1) + '-' + pad2(now.getDate());
    dStartStr = dStartStr || todayStr;
    dEndStr = dEndStr || dStartStr;

    // Быстрое извлечение ISO-даты и dd.MM.yyyy без тяжелого Utilities.formatDate
    const fastIsoDate = function(val) {
      if (!val) return '';
      if (val instanceof Date && !isNaN(val.getTime())) {
        return val.getFullYear() + '-' + pad2(val.getMonth() + 1) + '-' + pad2(val.getDate());
      }
      const s = String(val).trim();
      if (s.length >= 10 && /^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
      if (/^\d{2}\.\d{2}\.\d{4}$/.test(s)) return s.substring(6, 10) + '-' + s.substring(3, 5) + '-' + s.substring(0, 2);
      if (/^\d{2}\.\d{2}\.\d{2}$/.test(s)) return '20' + s.substring(6, 8) + '-' + s.substring(3, 5) + '-' + s.substring(0, 2);
      return '';
    };
    const isoToRu = function(iso) {
      if (!iso || iso.length < 10) return iso;
      return iso.substring(8, 10) + '.' + iso.substring(5, 7) + '.' + iso.substring(0, 4);
    };

    // 0. Кладовщики из кэшированного справочника «Контрагенты»
    const allContractors = getCachedContractors_();
    const warehouseKeepers = [];
    for (let c = 0; c < allContractors.length; c++) {
      if (allContractors[c].role.toLowerCase() === 'кладовщик') {
        warehouseKeepers.push(allContractors[c].name);
      }
    }

    // 1. Быстрый кэшированный каталог (O(1))
    const catalog = getCachedCatalog_();
    const catalogMap = {};
    for (let i = 0; i < catalog.length; i++) {
      const it = catalog[i];
      catalogMap[it.sku] = {
        name: it.name || it.sku,
        thumb: it.thumbnailUrl || '',
        img: it.imageUrl || '',
        barcode: it.barcodeWb ? String(it.barcodeWb).replace(/\D/g, '') : '',
        brand: it.brand || ''
      };
    }

    // 2. Кэшированный набор списанных QR
    const writtenOffQrs = getWrittenOffQrsSet_(false);

    // 3. Выборка листа «FBS сборка» (Tail-Window Fast-Path + Кэш компактного индекса)
    const fbsSheet = ss.getSheetByName('FBS сборка');
    if (!fbsSheet || fbsSheet.getLastRow() < 5) {
      return {
        success: true,
        today: todayStr,
        currentUser: (Session.getActiveUser().getEmail() || 'Оператор').split('@')[0],
        warehouseKeepers: warehouseKeepers,
        catalogMap: skipCatalog ? null : catalogMap,
        shipments: [],
        totalCount: 0
      };
    }

    const lastRow = fbsSheet.getLastRow();
    const totalRows = lastRow - 4;
    const cache = CacheService.getScriptCache();
    const dataVer = getWmsDataVersion_();
    const rawFbsCacheKey = 'WMS_FBS_RAW_V' + dataVer;

    let rowsToProcess = null; // массив кортежей [rowIdx, isoDate, qr, sku, plan, factOrEmpty]
    const cachedFbsJson = (typeof cacheChunkGet_ === 'function') ? cacheChunkGet_(cache, rawFbsCacheKey) : cache.get(rawFbsCacheKey);
    if (cachedFbsJson) {
      try { rowsToProcess = JSON.parse(cachedFbsJson); } catch (e) {}
    }

    // УРОВЕНЬ 1: Хвостовое окно (400 строк) для свежих дат при холодном кэше
    if (!rowsToProcess && totalRows > 400) {
      const winStartRow = lastRow - 400 + 1;
      const firstInWinDate = fastIsoDate(fbsSheet.getRange(winStartRow, 1).getValue());
      const firstInSheetDate = fastIsoDate(fbsSheet.getRange(5, 1).getValue());
      // Проверяем, что лист отсортирован по возрастанию и начало окна строго раньше запрашиваемой даты
      if (firstInSheetDate && firstInWinDate && firstInSheetDate <= firstInWinDate && firstInWinDate < dStartStr) {
        const winData = fbsSheet.getRange(winStartRow, 1, 400, 5).getValues();
        rowsToProcess = [];
        for (let r = 0; r < winData.length; r++) {
          const iso = fastIsoDate(winData[r][0]);
          if (!iso) continue;
          const rawFact = winData[r][4];
          const hasFact = (rawFact !== '' && rawFact !== null && !isNaN(rawFact));
          rowsToProcess.push([
            winStartRow + r,
            iso,
            String(winData[r][1] || '').trim().toUpperCase(),
            String(winData[r][2] || '').trim(),
            Number(winData[r][3]) || 0,
            hasFact ? Number(rawFact) : ''
          ]);
        }
      }
    }

    // УРОВЕНЬ 2: Полное чтение листа с кэшированием компактного индекса
    if (!rowsToProcess) {
      const fullData = fbsSheet.getRange(5, 1, totalRows, 5).getValues();
      rowsToProcess = [];
      for (let r = 0; r < fullData.length; r++) {
        const iso = fastIsoDate(fullData[r][0]);
        if (!iso) continue;
        const rawFact = fullData[r][4];
        const hasFact = (rawFact !== '' && rawFact !== null && !isNaN(rawFact));
        rowsToProcess.push([
          r + 5,
          iso,
          String(fullData[r][1] || '').trim().toUpperCase(),
          String(fullData[r][2] || '').trim(),
          Number(fullData[r][3]) || 0,
          hasFact ? Number(rawFact) : ''
        ]);
      }
      try {
        const serialized = JSON.stringify(rowsToProcess);
        if (typeof cacheChunkPut_ === 'function') {
          cacheChunkPut_(cache, rawFbsCacheKey, serialized, 900);
        } else {
          cache.put(rawFbsCacheKey, serialized, 900);
        }
      } catch (cacheErr) {}
    }

    const qrsMap = new Map();
    for (let i = 0; i < rowsToProcess.length; i++) {
      const c = rowsToProcess[i];
      const rowDate = c[1];
      if (!rowDate || rowDate < dStartStr || rowDate > dEndStr) continue;

      const qr = c[2];
      const sku = c[3];
      const plan = c[4];
      const rawFact = c[5];
      const hasFact = (rawFact !== '' && rawFact !== null && !isNaN(rawFact));
      const fact = hasFact ? Number(rawFact) : 0;
      if (!qr || !sku) continue;

      if (!qrsMap.has(qr)) {
        qrsMap.set(qr, {
          qrCode: qr,
          dateRaw: rowDate,
          dateFormatted: isoToRu(rowDate),
          totalPlan: 0,
          totalFact: 0,
          isWrittenOff: writtenOffQrs.has(qr),
          allRowsHaveFact: true,
          items: []
        });
      }
      const qObj = qrsMap.get(qr);
      qObj.totalPlan += plan;
      qObj.totalFact += fact;
      if (!hasFact) {
        qObj.allRowsHaveFact = false;
      }
      const meta = catalogMap[sku] || { name: sku, thumb: '', img: '' };
      qObj.items.push({
        rowIdx: c[0],
        sku: sku,
        name: meta.name,
        thumbnailUrl: meta.thumb,
        imageUrl: meta.img,
        plan: plan,
        fact: hasFact ? fact : '',
        isDone: hasFact && fact >= plan
      });
    }

    // 4. Расчет статусов
    const shipments = Array.from(qrsMap.values()).map(q => {
      let status = 'in_progress';
      let statusLabel = 'на сборке';
      if (q.isWrittenOff) {
        status = 'written_off';
        statusLabel = 'списана';
      } else if (q.allRowsHaveFact && q.items.length > 0 && q.totalFact > 0) {
        status = 'assembled';
        statusLabel = 'собрана';
      }
      return {
        qrCode: q.qrCode,
        dateFormatted: q.dateFormatted,
        dateRaw: q.dateRaw,
        totalPlan: q.totalPlan,
        totalFact: q.totalFact,
        skusCount: q.items.length,
        status: status,
        statusLabel: statusLabel,
        items: q.items
      };
    });

    shipments.sort((a, b) => b.dateRaw.localeCompare(a.dateRaw) || b.qrCode.localeCompare(a.qrCode));

    return {
      success: true,
      today: todayStr,
      currentUser: (Session.getActiveUser().getEmail() || 'Станислав').split('@')[0],
      warehouseKeepers: warehouseKeepers,
      catalogMap: skipCatalog ? null : catalogMap,
      shipments: shipments,
      totalCount: shipments.length
    };
  } catch (err) {
    console.error('getFbsTerminalBundle error:', err);
    return { success: false, error: err.message, shipments: [] };
  }
}

/**
 * Пакетная запись новых заказов FBS
 */
function submitFbsOrders(payload) {
  const ss = getWmsSpreadsheet_();
  const s = ss ? ss.getSheetByName('FBS сборка') : null;
  if (!s) return { success: false, error: 'Лист «FBS сборка» не найден' };
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { success: false, error: 'Таблица занята другой операцией' };
  try {
    const items = payload.items || [];
    if (items.length === 0) return { success: false, error: 'Список заказов пуст' };
    const rows = items.map(it => [payload.date, payload.qrCode, it.sku, Number(it.qty) || 0, '']);
    const start = Math.max(s.getLastRow() + 1, 5);
    s.getRange(start, 1, rows.length, 5).setValues(rows);
    s.getRange(start, 1, rows.length, 1).setNumberFormat('yyyy-mm-dd');
    SpreadsheetApp.flush();
    if (typeof invalidateDashboardCache === 'function') invalidateDashboardCache();
    return { success: true, count: rows.length, startRow: start };
  } catch (e) {
    return { success: false, error: e.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Пакетное сохранение факта комплектации (со сверкой QR и Артикула)
 */
function submitFbsCompletion(updates) {
  const ss = getWmsSpreadsheet_();
  const s = ss ? ss.getSheetByName('FBS сборка') : null;
  if (!s) return { success: false, error: 'Лист «FBS сборка» не найден' };
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  try {
    if (!Array.isArray(updates) || updates.length === 0) {
      return { success: false, error: 'Нет данных для сохранения факта сборки' };
    }
    const last = s.getLastRow();
    if (last < 5) return { success: false, error: 'На листе «FBS сборка» нет строк заказов' };

    const data = s.getRange(5, 2, last - 4, 4).getValues();
    let updatedCount = 0;
    let minIdx = data.length;
    let maxIdx = -1;

    for (let k = 0; k < updates.length; k++) {
      const u = updates[k];
      const factVal = Number(u.fact);
      const targetQr = String(u.qrCode || '').trim().toUpperCase();
      const targetSku = String(u.sku || '').trim();
      let targetIdx = -1;

      const r = Number(u.rowIdx);
      if (r >= 5 && r <= last) {
        const idx = r - 5;
        const rowQr = String(data[idx][0] || '').trim().toUpperCase();
        const rowSku = String(data[idx][1] || '').trim();
        if ((!targetQr || rowQr === targetQr) && (!targetSku || rowSku === targetSku)) {
          targetIdx = idx;
        }
      }

      if (targetIdx === -1 && targetQr && targetSku) {
        for (let i = data.length - 1; i >= 0; i--) {
          const rowQr = String(data[i][0] || '').trim().toUpperCase();
          const rowSku = String(data[i][1] || '').trim();
          if (rowQr === targetQr && rowSku === targetSku) {
            targetIdx = i;
            break;
          }
        }
      }

      if (targetIdx !== -1) {
        data[targetIdx][3] = factVal;
        updatedCount++;
        if (targetIdx < minIdx) minIdx = targetIdx;
        if (targetIdx > maxIdx) maxIdx = targetIdx;
      }
    }

    if (updatedCount === 0) {
      return { success: false, error: 'Не удалось найти строки поставки на листе «FBS сборка»' };
    }

    const count = maxIdx - minIdx + 1;
    const factSlice = [];
    for (let i = minIdx; i <= maxIdx; i++) {
      factSlice.push([data[i][3]]);
    }
    s.getRange(minIdx + 5, 5, count, 1).setValues(factSlice);
    SpreadsheetApp.flush();
    if (typeof invalidateDashboardCache === 'function') invalidateDashboardCache();
    return { success: true, updatedCount: updatedCount };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function submitFbsWriteOff(payload) {
  try {
    const items = payload.items || [];
    const qrCodes = payload.qrCodes || [];
    if (items.length === 0) throw new Error('Список позиций для списания пуст');
    if (qrCodes.length === 0) throw new Error('Не выбрано ни одной QR-поставки');

    const email = Session.getActiveUser().getEmail();
    const op = String(payload.operator || (email ? email.split('@')[0] : 'Складской терминал')).trim();
    const qrStr = qrCodes.join(', ');
    const autoTransfer = Boolean(payload.autoTransferConfirmed);

    // 1. Проверяем текущие остатки на складах
    const runningStock = getStockMap();
    const getStockVal = (sku, wh) => (runningStock[sku] && runningStock[sku][wh] !== undefined) ? runningStock[sku][wh] : 0;

    const deficitFbsList = [];
    const totalDeficitList = [];

    items.forEach(it => {
      const sku = String(it.sku).trim();
      const needQty = Number(it.qty) || 0;
      if (needQty <= 0) return;

      const fbsAvail = getStockVal(sku, 'Склад FBS');
      if (fbsAvail < needQty) {
        const shortQty = needQty - fbsAvail;
        const csAvail = getStockVal(sku, 'Центральный склад');
        if (csAvail < shortQty) {
          totalDeficitList.push({
            sku: sku,
            need: needQty,
            fbsAvail: fbsAvail,
            csAvail: csAvail,
            missing: shortQty - csAvail
          });
        } else {
          deficitFbsList.push({
            sku: sku,
            need: needQty,
            fbsAvail: fbsAvail,
            transferQty: shortQty,
            csAvail: csAvail
          });
        }
      }
    });

    // 2. Если товара не хватает даже с учетом Центрального склада — блокируем
    if (totalDeficitList.length > 0) {
      const msgs = totalDeficitList.map(d =>
        `• «${d.sku}»: требуется ${d.need} шт. (на FBS: ${d.fbsAvail} шт., на ЦС: ${d.csAvail} шт., не хватает: ${d.missing} шт.)`
      );
      throw new Error("⛔ Физический дефицит продукции на всех складах:\n\n" + msgs.join("\n"));
    }

    // 3. Если на FBS не хватает, но на ЦС есть, и пользователь еще не подтвердил перемещение — запрашиваем подтверждение
    if (deficitFbsList.length > 0 && !autoTransfer) {
      return {
        success: false,
        needConfirmTransfer: true,
        deficitItems: deficitFbsList,
        message: 'Недостаточно остатков на Складе FBS, но товар есть на Центральном складе.'
      };
    }

    // 4. Формируем единый пакет проводок
    const operationsQueue = [];

    // А) Если требовалось перемещение с ЦС на FBS — сначала добавляем проводки перемещения
    if (deficitFbsList.length > 0 && autoTransfer) {
      deficitFbsList.forEach(tr => {
        operationsQueue.push({
          operationType: 'Перемещение',
          sku: tr.sku,
          quantity: tr.transferQty,
          sourceWh: 'Центральный склад',
          destWh: 'Склад FBS',
          category: 'готовая продукция',
          date: payload.date,
          note: `Автоперемещение под отгрузку FBS [${qrStr}]. Кладовщик: ${op}`,
          operator: op
        });
      });
    }

    // Б) Затем добавляем стандартные проводки списания со Склада FBS
    items.forEach(it => {
      operationsQueue.push({
        operationType: 'Списание',
        sku: it.sku,
        quantity: Number(it.qty),
        sourceWh: 'Склад FBS',
        destWh: 'Склад FBS',
        category: 'готовая продукция',
        date: payload.date,
        note: `Списание отгрузки FBS [QR: ${qrStr}] за ${payload.date}. Кладовщик: ${op}`,
        operator: op
      });
    });

    // 5. Атомарное проведение пакета в Журнал движений
    executeOperationsCore(operationsQueue);

    // Инкрементально дополняем кэш списанных QR (без повторного скана 5 900+ строк журнала)
    try {
      const cache = CacheService.getScriptCache();
      const cached = cache.get(CACHE_KEY_WRITTEN_OFF_QRS);
      if (cached) {
        const arr = JSON.parse(cached);
        const set = new Set(arr);
        qrCodes.forEach(q => set.add(String(q).toUpperCase().trim()));
        cache.put(CACHE_KEY_WRITTEN_OFF_QRS, JSON.stringify(Array.from(set)), 3600);
      }
    } catch (e) {}

    let total = 0;
    items.forEach(i => total += Number(i.qty));

    return {
      success: true,
      count: operationsQueue.length,
      totalQty: total,
      qrCount: qrCodes.length,
      autoTransferredCount: deficitFbsList.length
    };
  } catch (err) {
    console.error('submitFbsWriteOff error:', err);
    return { success: false, error: err.message };
  }
}

// ----------------------------------------------------------------------------
// 6. ТРАНЗАКЦИОННЫЙ ДВИЖОК ОПЕРАЦИЙ (BOM & Append-Only)
// ----------------------------------------------------------------------------
function submitDialogOperation(payload) {
  return { success: true, count: executeOperationsCore([payload]) };
}

function submitDialogBatchOperation(batch) {
  return { success: true, count: executeOperationsCore(batch) };
}

/**
 * Универсальная хронологическая вставка строк в лист «Журнал движений»
 * Автоматически определяет направление сортировки листа и вставляет пакеты операций по дате.
 */
function appendJournalRowsChronologically_(journalSheet, rowsToInsert, tz) {
  if (!journalSheet || !Array.isArray(rowsToInsert) || rowsToInsert.length === 0) return;
  tz = tz || Session.getScriptTimeZone() || 'GMT+3';
  const nowMs = Date.now();

  const parseTimestampMs = function(val) {
    if (val instanceof Date && !isNaN(val.getTime())) return val.getTime();
    if (typeof val === 'string' && val.trim()) {
      const s = val.trim();
      try {
        if (/^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}$/.test(s)) {
          return Utilities.parseDate(s, tz, 'yyyy-MM-dd HH:mm:ss').getTime();
        }
      } catch (e) {}
      const parsed = new Date(s.replace(' ', 'T'));
      if (!isNaN(parsed.getTime())) return parsed.getTime();
    }
    return 0;
  };

  const lastRow = journalSheet.getLastRow();
  let existingTimes = [];
  if (lastRow >= 2) {
    const rawDates = journalSheet.getRange(2, 1, lastRow - 1, 1).getValues();
    existingTimes = rawDates.map(function(r) {
      return parseTimestampMs(r[0]);
    });
  }

  // Определяем порядок сортировки на листе (от старых к новым или от новых к старым)
  const isDescending = (existingTimes.length >= 2 && existingTimes[0] > existingTimes[existingTimes.length - 1]);

  // Группируем смежные строки с одинаковым временем (основная операция + её BOM), чтобы вставлять пакетом
  const rowGroups = [];
  rowsToInsert.forEach(function(row) {
    const ts = parseTimestampMs(row[0]) || nowMs;
    const lastGrp = rowGroups[rowGroups.length - 1];
    if (lastGrp && lastGrp.ts === ts) {
      lastGrp.rows.push(row);
    } else {
      rowGroups.push({ ts: ts, rows: [row] });
    }
  });

  rowGroups.forEach(function(grp) {
    let insertIdx = existingTimes.length; // По умолчанию — в конец листа
    for (let i = 0; i < existingTimes.length; i++) {
      if (isDescending ? (existingTimes[i] < grp.ts) : (existingTimes[i] > grp.ts)) {
        insertIdx = i;
        break;
      }
    }

    const targetRow = insertIdx + 2;
    if (insertIdx < existingTimes.length) {
      journalSheet.insertRowsBefore(targetRow, grp.rows.length);
    }

    journalSheet.getRange(targetRow, 1, grp.rows.length, 8).setValues(grp.rows);
    journalSheet.getRange(targetRow, 1, grp.rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

    // Обновляем список дат в памяти для корректной вставки следующих операций из пакета
    for (let k = 0; k < grp.rows.length; k++) {
      existingTimes.splice(insertIdx + k, 0, grp.ts);
    }
  });

  SpreadsheetApp.flush();
  if (typeof invalidateDashboardCache === 'function') {
    invalidateDashboardCache();
  }
}

function executeOperationsCore(operationsList) {
  if (!operationsList || !Array.isArray(operationsList) || operationsList.length === 0) {
    throw new Error('Очередь операций пуста');
  }
  const ss = getWmsSpreadsheet_();
  const journalSheet = ss.getSheetByName('Журнал движений');
  if (!journalSheet) throw new Error('Лист «Журнал движений» не найден');
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) throw new Error('База данных занята другой операцией');

  try {
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const catalog = getCachedCatalog_();
    const itemTypeMap = {};
    catalog.forEach(c => { itemTypeMap[c.sku] = c.category || 'готовая продукция'; });

    const bomCache = getCachedBomMap_();
    const kitsCache = getCachedSetsMap_();
    const runningStock = getStockMap();
    const getStockVal = (sku, wh) => (runningStock[sku] && runningStock[sku][wh] !== undefined) ? runningStock[sku][wh] : 0;
    const adjustStockVal = (sku, wh, delta) => {
      if (!runningStock[sku]) runningStock[sku] = { 'Центральный склад': 0, 'Склад FBS': 0, total: 0 };
      runningStock[sku][wh] = (runningStock[sku][wh] || 0) + delta;
      runningStock[sku].total = (runningStock[sku].total || 0) + delta;
    };

    const allRowsToInsert = [];
    const deficitErrors = [];
    const now = new Date();

    for (let opIdx = 0; opIdx < operationsList.length; opIdx++) {
      const op = operationsList[opIdx];
      const article = String(op.sku || '').trim();
      const opType = String(op.operationType || op.type || '').trim();
      const quantity = Number(op.quantity || op.qty || 0);

      const productType = String(op.category || op.productType || '').trim() || itemTypeMap[article] || 'готовая продукция';
      const customNote = String(op.note || '').trim();
      const sourceWh = String(op.sourceWh || op.warehouse || 'Центральный склад').trim();
      const destWh = String(op.destWh || op.destinationWh || 'Центральный склад').trim();
      const operator = String(op.operator || 'Складской терминал').trim();
      const boxOverride = String(op.boxOverride || '').trim();
      const isInventory = (op.isInventory === true || customNote.toLowerCase().includes('инвентаризаци') || opType.toLowerCase().includes('инвентаризаци'));

      if (!article) throw new Error(`Строка ${opIdx + 1}: Не указан артикул`);
      if (quantity <= 0) throw new Error(`Артикул «${article}»: Количество должно быть больше 0`);

      let baseDate = now;
      if (op.date instanceof Date && !isNaN(op.date)) {
        baseDate = new Date(op.date.getTime() + (opIdx * 1000));
      } else if (typeof op.date === 'string' && op.date.trim()) {
        const parts = op.date.split('-');
        if (parts.length === 3) {
          baseDate = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), now.getHours(), now.getMinutes(), now.getSeconds() + opIdx);
        }
      }

      const txPrefix = isInventory ? 'INV' : 'TX';
      const txId = `${txPrefix}-${Utilities.formatDate(baseDate, tz, 'yyMMddHHmmss')}-${Math.floor(1000 + Math.random() * 9000)}`;
      const defaultNote = customNote ? `${customNote}. ${operator}` : operator;
      let subIndex = 1;
      const addRow = (d, art, t, q, n, p, w) => {
        allRowsToInsert.push([Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss'), art, t, q, n, p, w, txId]);
      };

      const deductMaterial = (name, qty, spendType, note, cat) => {
        if (!name || name === '-' || qty <= 0) return;
        const bomWh = 'Центральный склад';
        const cur = getStockVal(name, bomWh);
        if (cur < qty) {
          deficitErrors.push(`• «${name}» на «${bomWh}»: требуется ${qty} шт., доступно ${cur} шт.`);
        }
        adjustStockVal(name, bomWh, -qty);
        addRow(new Date(baseDate.getTime() - (subIndex++ * 1000)), name, spendType, qty, note, cat, bomWh);
      };

      if (isInventory) {
        const t = (opType === 'Приход') ? 'Приход' : 'Списание';
        const w = (opType === 'Приход') ? destWh : sourceWh;
        addRow(baseDate, article, t, quantity, defaultNote, productType, w);
        adjustStockVal(article, w, (opType === 'Приход') ? quantity : -quantity);
      } else if (opType === 'Приход' || opType === 'Комплектация') {
        const mainOp = (opType === 'Комплектация') ? 'Комплектация' : 'Приход';
        addRow(baseDate, article, mainOp, quantity, defaultNote, productType, destWh);
        adjustStockVal(article, destWh, quantity);
        const spendType = (opType === 'Комплектация') ? 'Комплектация (расход)' : 'Списание';
        let isKitFound = false;

        if (kitsCache[article]) {
          isKitFound = true;
          kitsCache[article].forEach(k => {
            const compSku = k.component;
            const compTotalQty = k.norm * quantity;
            if (bomCache[compSku] && Array.isArray(bomCache[compSku].components) && bomCache[compSku].components.length > 0) {
              bomCache[compSku].components.forEach(b => {
                if (b.isIndividualBox) return;
                deductMaterial(b.name, b.norm * compTotalQty, spendType, `Расход под комплект ${article} (${compSku}). ${operator}`, b.type);
              });
            } else {
              deductMaterial(compSku, compTotalQty, spendType, `Списание под комплект ${article}. ${operator}`, itemTypeMap[compSku] || 'готовая продукция');
            }
          });
        }

        if (bomCache[article] && bomCache[article].components) {
          bomCache[article].components.forEach(b => {
            const cName = (b.isIndividualBox && boxOverride) ? boxOverride : b.name;
            deductMaterial(cName, b.norm * quantity, spendType, isKitFound ? `Упаковка под комплект ${article}. ${operator}` : `Списание под производство ${article}. ${operator}`, b.type);
          });
        }
      } else if (opType === 'Перемещение') {
        if (sourceWh === destWh) throw new Error(`Артикул «${article}»: Склады списания и назначения совпадают`);
        const cur = getStockVal(article, sourceWh);
        if (cur < quantity) deficitErrors.push(`• Перемещение «${article}»: требуется ${quantity} шт., доступно ${cur} шт.`);
        adjustStockVal(article, sourceWh, -quantity);
        adjustStockVal(article, destWh, quantity);
        addRow(new Date(baseDate.getTime() - 1000), article, 'Перемещение (расход)', quantity, `Перемещение: ${sourceWh} ➔ ${destWh}. ${defaultNote}`, productType, sourceWh);
        addRow(baseDate, article, 'Перемещение (приход)', quantity, `Перемещение: ${sourceWh} ➔ ${destWh}. ${defaultNote}`, productType, destWh);
      } else if (opType === 'Возврат') {
        adjustStockVal(article, destWh, quantity);
        addRow(baseDate, article, 'Возврат', quantity, defaultNote, productType, destWh);
      } else {
        const cur = getStockVal(article, sourceWh);
        if (cur < quantity) deficitErrors.push(`• Списание «${article}»: требуется ${quantity} шт., доступно ${cur} шт.`);
        adjustStockVal(article, sourceWh, -quantity);
        addRow(baseDate, article, opType, quantity, defaultNote, productType, sourceWh);
      }
    }

    if (deficitErrors.length > 0) {
      throw new Error("⛔ Операция отменена! Дефицит остатков:\n\n" + deficitErrors.join("\n"));
    }

    appendJournalRowsChronologically_(journalSheet, allRowsToInsert, tz);
    return operationsList.length;
  } finally {
    lock.releaseLock();
  }
}

// ----------------------------------------------------------------------------
// 7. СЕРВИСНЫЕ МЕТОДЫ И ТРИГГЕРЫ
// ----------------------------------------------------------------------------
function menuSortJournalNow() {
  const ss = getWmsSpreadsheet_();
  const journal = ss.getSheetByName('Журнал движений');
  if (!journal || journal.getLastRow() < 3) return;
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return;
  try {
    journal.getRange(2, 1, journal.getLastRow() - 1, 8).sort({ column: 1, ascending: false });
    ss.toast('Журнал движений отсортирован (свежие сверху).', '📊 Журнал', 3);
  } finally {
    lock.releaseLock();
  }
}

function addNewCatalogItem(payload) {
  const ss = getWmsSpreadsheet_();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) {
    return { success: false, error: 'Таблица занята другой операцией, повторите попытку.' };
  }
  try {
    if (!payload || !payload.sku || !payload.name) {
      return { success: false, error: 'Заполните обязательные поля: Артикул и Наименование.' };
    }
    const newSku = String(payload.sku).trim();
    const newName = String(payload.name).trim();
    const prodType = String(payload.prodType || 'готовая продукция').trim();
    const brand = String(payload.brand || '').trim();
    const kind = String(payload.kind || '').trim();
    const volume = String(payload.volume || '').trim();
    const gtin = String(payload.gtin || '').trim();
    const barcodeWb = String(payload.barcodeWb || '').trim();

    const itemsSheet = ss.getSheetByName('ШК и Артикулы');
    if (!itemsSheet) throw new Error('Лист «ШК и Артикулы» не найден');

    const lastRow = itemsSheet.getLastRow();
    if (lastRow >= 2) {
      const existingSkus = itemsSheet.getRange(2, 1, lastRow - 1, 1).getValues();
      for (let i = 0; i < existingSkus.length; i++) {
        if (String(existingSkus[i][0]).trim().toLowerCase() === newSku.toLowerCase()) {
          return { success: false, error: `Артикул «${newSku}» уже существует в базе!` };
        }
      }
    }

    const newRowData = [
      newSku,
      newName,
      gtin,
      barcodeWb,
      prodType,
      kind,
      volume,
      payload.tara || '',
      payload.cap || '',
      payload.indivPack || '',
      payload.transpPack || '',
      brand,
      payload.imageUrl || ''
    ];
    itemsSheet.appendRow(newRowData);

    let bomUpdatedMsg = '';
    if (payload.isBomComponent && payload.targetFgSku && payload.bomRole) {
      const targetFgSku = String(payload.targetFgSku).trim();
      const bomRole = String(payload.bomRole).trim();
      const norm = Number(payload.bomNorm) || 1;
      const bomSheet = ss.getSheetByName('Спецификации ГП (BOM)');

      if (bomSheet && bomSheet.getLastRow() >= 2) {
        const bomData = bomSheet.getRange(2, 1, bomSheet.getLastRow() - 1, 1).getValues();
        let targetBomRow = -1;
        for (let b = 0; b < bomData.length; b++) {
          if (String(bomData[b][0]).trim().toLowerCase() === targetFgSku.toLowerCase()) {
            targetBomRow = b + 2;
            break;
          }
        }
        if (targetBomRow > 0) {
          if (bomRole === 'raw') {
            bomSheet.getRange(targetBomRow, 6, 1, 2).setValues([[newName, norm]]);
          } else if (bomRole === 'tara') {
            bomSheet.getRange(targetBomRow, 8, 1, 2).setValues([[newName, norm]]);
          } else if (bomRole === 'cap') {
            bomSheet.getRange(targetBomRow, 10, 1, 2).setValues([[newName, norm]]);
          } else if (bomRole === 'label_front') {
            bomSheet.getRange(targetBomRow, 12).setValue(newName);
          } else if (bomRole === 'label_back') {
            bomSheet.getRange(targetBomRow, 13).setValue(newName);
          } else if (bomRole === 'indiv_box') {
            bomSheet.getRange(targetBomRow, 14).setValue(newName);
          } else if (bomRole === 'transp_box') {
            bomSheet.getRange(targetBomRow, 15, 1, 2).setValues([[newName, norm]]);
          }

          const itemsData = itemsSheet.getRange(2, 1, itemsSheet.getLastRow() - 1, 1).getValues();
          for (let itR = 0; itR < itemsData.length; itR++) {
            if (String(itemsData[itR][0]).trim().toLowerCase() === targetFgSku.toLowerCase()) {
              const rowIdx = itR + 2;
              if (bomRole === 'tara') itemsSheet.getRange(rowIdx, 8).setValue(newName);
              if (bomRole === 'cap') itemsSheet.getRange(rowIdx, 9).setValue(newName);
              if (bomRole === 'indiv_box') itemsSheet.getRange(rowIdx, 10).setValue(newName);
              if (bomRole === 'transp_box') itemsSheet.getRange(rowIdx, 11).setValue(newName);
              break;
            }
          }
          bomUpdatedMsg = ` и привязан в BOM под «${targetFgSku}»`;
        }
      }
    }

    // Если при создании товара указано «Кол-во на паллете, шт.» — записываем в «Параметры снабжения»
    if (payload.palletQty && Number(payload.palletQty) > 0) {
      const supSheet = ss.getSheetByName('Параметры снабжения');
      if (supSheet) {
        const supRow = Math.max(supSheet.getLastRow() + 1, 2);
        supSheet.getRange(supRow, 1, 1, 11).setValues([[
          newSku, '', '', '', '', '', Number(payload.palletQty), '', '', '', ''
        ]]);
      }
    }

    invalidateWmsCache();
    return {
      success: true,
      sku: newSku,
      message: `Номенклатура «${newSku}» успешно добавлена в каталог${bomUpdatedMsg}!`
    };
  } catch (err) {
    console.error('addNewCatalogItem error:', err);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Получение полной карточки товара для Web App (ШК и Артикулы + Остатки + BOM/Наборы + Параметры снабжения + Себестоимость)
 * Поддерживает парные комплекты этикеток (Лицо + Оборот) и данные для визуального редактора BOM.
 */
function getSkuCardDetails(sku, isLabelKitMode) {
  try {
    const targetSku = String(sku || '').trim();
    if (!targetSku) return { success: false, error: 'Артикул не указан' };

    const catalog = getCachedCatalog_();
    const catMap = {};
    let item = null;
    for (let i = 0; i < catalog.length; i++) {
      catMap[catalog[i].sku] = catalog[i];
      if (catalog[i].sku === targetSku) item = catalog[i];
    }

    const bomMap = getCachedBomMap_();
    const setsMap = getCachedSetsMap_();
    const supplyParams = getCachedSupplyParams_();
    const stockMap = getStockMap();

    const defaultSp = function(s) {
      return supplyParams[s] || {
        sku: s, supplier: '', leadTime: 0, moq: 0, step: 1,
        safetyStockManual: null, palletQty: 0, price: 0,
        prodRatePerDay: 0, truckBatchQty: 0, scrapPct: 0
      };
    };

    // Если открыт комплект этикетки — ищем обе стороны (Лицо и Оборот)
    let labelPair = null;
    const baseKey = targetSku.replace(/_лицо$|_оборот$|_front$|_back$/gi, '').trim();
    const frontItem = catMap[baseKey + '_лицо'] || catMap[baseKey + '_front'] || null;
    const backItem = catMap[baseKey + '_оборот'] || catMap[baseKey + '_back'] || null;

    if (isLabelKitMode || (!item && (frontItem || backItem))) {
      const buildSide = function(sideItem, sideLabel) {
        if (!sideItem) return null;
        const sSt = stockMap[sideItem.sku] || { cs: 0, fbs: 0, defect: 0, total: 0 };
        return {
          sideLabel: sideLabel,
          sku: sideItem.sku,
          item: sideItem,

          stock: { cs: sSt.cs || 0, fbs: sSt.fbs || 0, defect: sSt.defect || 0 },
          supply: defaultSp(sideItem.sku)
        };
      };
      if (frontItem || backItem) {
        labelPair = {
          baseSku: baseKey,
          front: buildSide(frontItem, 'Лицевая сторона'),
          back: buildSide(backItem, 'Оборотная сторона')
        };
        if (!item) item = frontItem || backItem;
      }
    }

    const st = stockMap[targetSku] || { cs: 0, fbs: 0, defect: 0, total: 0 };
    const sp = defaultSp(targetSku);

    const prodType = item ? String(item.prodType || '').toLowerCase() : '';
    const kind = item ? String(item.kind || '').toLowerCase() : '';
    const isSet = Boolean(setsMap[targetSku] || kind.includes('набор') || targetSku.toLowerCase().startsWith('nabor'));
    const isGp = (prodType === 'готовая продукция' || prodType === 'гп' || isSet);

    // Хелпер извлечения 7 слотов BOM из кэша
    const extractBomSlots = function(fgSku) {
      const slots = {
        rawName: '', rawNorm: 0,
        taraName: '', taraNorm: 0,
        capName: '', capNorm: 0,
        labelFront: '',
        labelBack: '',
        indivBox: '',
        transpBoxName: '', transpBoxNorm: 0
      };
      const b = bomMap[fgSku];
      if (!b || !Array.isArray(b.components)) return slots;
      b.components.forEach(function(c) {
        const cName = String(c.name || '').trim();
        if (c.type === 'сырье') { slots.rawName = cName; slots.rawNorm = c.norm; }
        else if (c.type === 'тара') { slots.taraName = cName; slots.taraNorm = c.norm; }
        else if (c.type === 'комплектующие') { slots.capName = cName; slots.capNorm = c.norm; }
        else if (c.type === 'этикетка (лицо)') { slots.labelFront = cName; }
        else if (c.type === 'этикетка (оборот)') { slots.labelBack = cName; }
        else if (c.type === 'инд. короб') { slots.indivBox = cName; }
        else if (c.type === 'гофротара') { slots.transpBoxName = cName; slots.transpBoxNorm = c.norm; }
      });
      return slots;
    };

    // 1. Состав набора (если это набор)
    const setComponents = [];
    if (setsMap[targetSku]) {
      setsMap[targetSku].forEach(function(sub) {
        const subMeta = catMap[sub.component] || {};
        const subSt = stockMap[sub.component] || { cs: 0 };
        setComponents.push({
          sku: sub.component,
          name: subMeta.name || sub.component,
          norm: sub.norm,
          csStock: subSt.cs || 0
        });
      });
    }

    // 2. Спецификация BOM (для ГП и наборов)
    const bomComponents = [];
    const bomTypeLabels = {
      'сырье': 'Сырье (ПФ)',
      'тара': 'Тара',
      'комплектующие': 'Крышка / дозатор',
      'этикетка (лицо)': 'Этикетка (лицо)',
      'этикетка (оборот)': 'Этикетка (оборот)',
      'инд. короб': isSet ? 'Гофрокороб набора' : 'Гофрокороб (инд.)',
      'гофротара': 'Гофрокороб (трансп.)'
    };
    if (bomMap[targetSku] && Array.isArray(bomMap[targetSku].components)) {
      bomMap[targetSku].components.forEach(function(c) {
        const cSt = stockMap[c.name] || { cs: 0 };
        const cSp = defaultSp(c.name);
        bomComponents.push({
          type: bomTypeLabels[c.type] || c.type,
          rawType: c.type,
          sku: c.name,
          norm: c.norm,
          unit: (c.type === 'сырье') ? 'кг' : 'шт.',
          csStock: cSt.cs || 0,
          scrapPct: Number(cSp.scrapPct) || 0,
          price: Number(cSp.price) || 0
        });
      });
    }

    // Расчет материальной себестоимости 1 ед. ГП / Набора (каскадно, с учетом тех. потерь)
    let materialCost = 0;
    let missingPricesCount = 0;
    const calcSingleBomCost = function(fgSku, mult, excludeIndivBox) {
      const b = bomMap[fgSku];
      if (!b || !Array.isArray(b.components)) return;
      b.components.forEach(function(c) {
        if (excludeIndivBox && c.isIndividualBox) return;
        const cSp = defaultSp(c.name);
        const price = Number(cSp.price) || 0;
        const scrap = Number(cSp.scrapPct) || 0;
        if (price > 0) {
          materialCost += (c.norm * mult) * (1 + scrap / 100) * price;
        } else {
          missingPricesCount++;
        }
      });
    };
    if (isGp) {
      if (setsMap[targetSku]) {
        setsMap[targetSku].forEach(function(sub) {
          if (bomMap[sub.component]) {
            calcSingleBomCost(sub.component, sub.norm, true);
          }
        });
        calcSingleBomCost(targetSku, 1, false);
      } else {
        calcSingleBomCost(targetSku, 1, false);
      }
      materialCost = Math.round(materialCost * 100) / 100;
    }

    // 3. Обратная связь: в какие ГП / Наборы входит данный артикул
    const usedInGp = [];
    const matchTargets = new Set([targetSku]);
    if (item && item.name) matchTargets.add(item.name);
    if (labelPair) {
      if (labelPair.front) {
        matchTargets.add(labelPair.front.sku);
        if (labelPair.front.item.name) matchTargets.add(labelPair.front.item.name);
      }
      if (labelPair.back) {
        matchTargets.add(labelPair.back.sku);
        if (labelPair.back.item.name) matchTargets.add(labelPair.back.item.name);
      }
    }

    Object.keys(bomMap).forEach(function(fgSku) {
      const comps = bomMap[fgSku].components || [];
      comps.forEach(function(c) {
        if (matchTargets.has(c.name)) {
          const fgMeta = catMap[fgSku] || {};
          usedInGp.push({
            sku: fgSku,
            name: fgMeta.name || fgSku,
            role: bomTypeLabels[c.type] || c.type,
            norm: c.norm,
            unit: (c.type === 'сырье') ? 'кг' : 'шт.'
          });
        }
      });
    });
    Object.keys(setsMap).forEach(function(setSku) {
      setsMap[setSku].forEach(function(sub) {
        if (sub.component === targetSku) {
          const setMeta = catMap[setSku] || {};
          usedInGp.push({
            sku: setSku,
            name: setMeta.name || setSku,
            role: 'Компонент набора',
            norm: sub.norm,
            unit: 'шт.'
          });
        }
      });
    });

    const allContractors = getCachedContractors_();
    const suppliers = [];
    allContractors.forEach(function(c) {
      if (c.role === 'Поставщик' && !suppliers.includes(c.name)) suppliers.push(c.name);
    });
    suppliers.sort(function(a, b) { return a.localeCompare(b, 'ru'); });

    // 4. Данные для редактора BOM / Наборов (передаются для ГП)
    let bomEditorData = null;
    if (isGp) {
      const options = { raw: [], tara: [], cap: [], label: [], box: [], gp: [] };
      const matMetaMap = {};
      for (let i = 0; i < catalog.length; i++) {
        const c = catalog[i];
        const pt = String(c.prodType || '').toLowerCase();
        const knd = String(c.kind || '').toLowerCase();
        const cSp = defaultSp(c.sku);
        const optObj = {
          sku: c.sku,
          name: c.name || c.sku,
          scrapPct: Number(cSp.scrapPct) || 0,
          price: Number(cSp.price) || 0
        };
        matMetaMap[c.sku] = { scrapPct: optObj.scrapPct, price: optObj.price };

        if (pt === 'сырье' || pt.includes('пф')) options.raw.push(optObj);
        else if (pt === 'тара') options.tara.push(optObj);
        else if (pt === 'крышка' || pt === 'крышки' || pt.includes('крышк')) options.cap.push(optObj);
        else if (pt === 'этикетка' || pt === 'этикетки' || pt.includes('этикет')) options.label.push(optObj);
        else if (pt === 'гофротара' || pt.includes('гофро')) options.box.push(optObj);
        else if ((pt === 'готовая продукция' || pt === 'гп') && !knd.includes('набор') && !c.sku.toLowerCase().startsWith('nabor')) {
          options.gp.push(optObj);
        }
      }
      // Также добавляем полуфабрикаты из существующих BOM, если их нет в «ШК и Артикулы»
      const rawSetCheck = new Set(options.raw.map(function(x) { return x.sku; }));
      Object.keys(bomMap).forEach(function(fg) {
        (bomMap[fg].components || []).forEach(function(comp) {
          if (comp.type === 'сырье' && comp.name && !rawSetCheck.has(comp.name)) {
            rawSetCheck.add(comp.name);
            const rSp = defaultSp(comp.name);
            options.raw.push({
              sku: comp.name, name: comp.name,
              scrapPct: Number(rSp.scrapPct) || 0, price: Number(rSp.price) || 0
            });
            matMetaMap[comp.name] = { scrapPct: Number(rSp.scrapPct) || 0, price: Number(rSp.price) || 0 };
          }
        });
      });

      const bomTemplates = {};
      Object.keys(bomMap).forEach(function(fgSku) {
        if (fgSku !== targetSku) {
          bomTemplates[fgSku] = extractBomSlots(fgSku);
        }
      });

      bomEditorData = {
        slots: extractBomSlots(targetSku),
        options: options,
        matMetaMap: matMetaMap,
        bomTemplates: bomTemplates
      };
    }

    return {
      success: true,
      sku: labelPair ? labelPair.baseSku : targetSku,
      isGp: isGp,
      isSet: isSet,
      labelPair: labelPair,
      item: item || {
        sku: targetSku, name: targetSku, prodType: '', kind: '', volume: '',
        brand: '', gtin: '', barcodeWb: '', tara: '', cap: '',
        indivPack: '', transpPack: '', imageUrl: '', imgId: ''
      },
      stock: {
        cs: st.cs || 0,
        fbs: st.fbs || 0,
        defect: st.defect || 0,
        total: st.total || 0
      },
      supply: sp,
      materialCost: materialCost,
      missingPricesCount: missingPricesCount,
      setComponents: setComponents,
      bomComponents: bomComponents,
      usedInGp: usedInGp,
      suppliers: suppliers,
      bomEditorData: bomEditorData
    };
  } catch (err) {
    console.error('getSkuCardDetails error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

/**
 * Сохранение отредактированной карточки товара («ШК и Артикулы» + «Параметры снабжения»)
 */
function saveSkuCardDetails(dto) {
  if (!dto || !dto.sku || !dto.name) {
    return { success: false, error: 'Заполните обязательные поля: Артикул и Наименование' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) {
    return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  }

  try {
    const ss = getWmsSpreadsheet_();
    const sku = String(dto.sku).trim();

    // 1. Обновление характеристик на листе «ШК и Артикулы» (A:M)
    const itemsSheet = ss.getSheetByName('ШК и Артикулы');
    if (itemsSheet && itemsSheet.getLastRow() >= 2) {
      const skus = itemsSheet.getRange(2, 1, itemsSheet.getLastRow() - 1, 1).getValues();
      let targetRow = -1;
      for (let i = 0; i < skus.length; i++) {
        if (String(skus[i][0] || '').trim() === sku) {
          targetRow = i + 2;
          break;
        }
      }
      if (targetRow !== -1) {
        const rowVals = [[
          sku,
          String(dto.name || '').trim(),
          String(dto.gtin || '').trim(),
          String(dto.barcodeWb || '').trim(),
          String(dto.prodType || '').trim(),
          String(dto.kind || '').trim(),
          String(dto.volume || '').trim(),
          String(dto.tara || '').trim(),
          String(dto.cap || '').trim(),
          String(dto.indivPack || '').trim(),
          String(dto.transpPack || '').trim(),
          String(dto.brand || '').trim(),
          String(dto.imageUrl || '').trim()
        ]];
        itemsSheet.getRange(targetRow, 3, 1, 2).setNumberFormat('@');
        itemsSheet.getRange(targetRow, 1, 1, 13).setValues(rowVals);
      }
    }

    // 2. Upsert параметров на листе «Параметры снабжения» (A:K)
    const supSheet = ss.getSheetByName('Параметры снабжения');
    if (supSheet) {
      const lastSupRow = supSheet.getLastRow();
      let supTargetRow = -1;
      if (lastSupRow >= 2) {
        const supSkus = supSheet.getRange(2, 1, lastSupRow - 1, 1).getValues();
        for (let j = 0; j < supSkus.length; j++) {
          if (String(supSkus[j][0] || '').trim() === sku) {
            supTargetRow = j + 2;
            break;
          }
        }
      }
      if (supTargetRow === -1) {
        supTargetRow = Math.max(lastSupRow + 1, 2);
      }

      const toNumOrEmpty = function(val) {
        if (val === '' || val === null || val === undefined) return '';
        const n = Number(String(val).replace(',', '.').trim());
        return isNaN(n) ? '' : n;
      };

      const supRowVals = [[
        sku,
        String(dto.supplier || '').trim(),
        toNumOrEmpty(dto.leadTime),
        toNumOrEmpty(dto.moq),
        toNumOrEmpty(dto.step),
        toNumOrEmpty(dto.safetyStockManual),
        toNumOrEmpty(dto.palletQty),
        toNumOrEmpty(dto.price),
        toNumOrEmpty(dto.prodRatePerDay),
        toNumOrEmpty(dto.truckBatchQty),
        toNumOrEmpty(dto.scrapPct)
      ]];

      supSheet.getRange(supTargetRow, 1, 1, 11).setValues(supRowVals);
      if (supTargetRow > 2) {
        supSheet.getRange(supTargetRow - 1, 1, 1, 11).copyTo(
          supSheet.getRange(supTargetRow, 1, 1, 11),
          SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
          false
        );
      }
    }

    SpreadsheetApp.flush();
    invalidateWmsCache();

    return { success: true, sku: sku };
  } catch (err) {
    console.error('saveSkuCardDetails error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Сохранение спецификации BOM, состава набора и % тех. потерь из Визуального редактора Web App
 * Синхронно обновляет «Спецификации ГП (BOM)», «Комплектация наборов», «ШК и Артикулы» (H:K) и «Параметры снабжения» (K)
 */
function saveSkuBomAndSet(dto) {
  if (!dto || !dto.sku) {
    return { success: false, error: 'Не указан артикул ГП' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) {
    return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  }

  try {
    const ss = getWmsSpreadsheet_();
    const sku = String(dto.sku).trim();
    const slots = dto.slots || {};

    // Защита от рекурсии для наборов
    if (Array.isArray(dto.setComponents)) {
      for (let s = 0; s < dto.setComponents.length; s++) {
        if (String(dto.setComponents[s].sku || '').trim() === sku) {
          return { success: false, error: 'Нельзя добавить набор внутрь самого себя!' };
        }
      }
    }

    // 1. Получаем эталонные метаданные ГП из «ШК и Артикулы»
    const itemsSheet = ss.getSheetByName('ШК и Артикулы');
    let itemName = sku;
    let itemBrand = '';
    let itemKind = '';
    let itemVol = '';
    let itemRowIdx = -1;

    if (itemsSheet && itemsSheet.getLastRow() >= 2) {
      const catData = itemsSheet.getRange(2, 1, itemsSheet.getLastRow() - 1, 12).getValues();
      for (let i = 0; i < catData.length; i++) {
        if (String(catData[i][0] || '').trim() === sku) {
          itemRowIdx = i + 2;
          itemName = String(catData[i][1] || sku).trim();
          itemKind = String(catData[i][5] || '').trim();
          itemVol = String(catData[i][6] || '').trim();
          itemBrand = String(catData[i][11] || '').trim();
          break;
        }
      }
    }

    // 2. Upsert строки на листе «Спецификации ГП (BOM)» (A:P)
    const bomSheet = ss.getSheetByName('Спецификации ГП (BOM)');
    if (!bomSheet) throw new Error('Лист «Спецификации ГП (BOM)» не найден');

    const lastBomRow = bomSheet.getLastRow();
    let bomTargetRow = -1;
    if (lastBomRow >= 2) {
      const bomSkus = bomSheet.getRange(2, 1, lastBomRow - 1, 1).getValues();
      for (let b = 0; b < bomSkus.length; b++) {
        if (String(bomSkus[b][0] || '').trim() === sku) {
          bomTargetRow = b + 2;
          break;
        }
      }
    }
    const isNewBomRow = (bomTargetRow === -1);
    if (isNewBomRow) {
      bomTargetRow = Math.max(lastBomRow + 1, 2);
    }

    const numOrZero = function(v) {
      const n = Number(String(v || 0).replace(',', '.').trim());
      return (!isNaN(n) && n > 0) ? n : '';
    };

    const rawName = String(slots.rawName || '').trim();
    const taraName = String(slots.taraName || '').trim();
    const capName = String(slots.capName || '').trim();
    const labelFront = String(slots.labelFront || '').trim();
    const labelBack = String(slots.labelBack || '').trim();
    const indivBox = String(slots.indivBox || '').trim();
    const transpBoxName = String(slots.transpBoxName || '').trim();

    const bomRowValues = [[
      sku,
      itemName,
      itemBrand,
      itemKind,
      itemVol,
      rawName || '-',
      rawName ? numOrZero(slots.rawNorm) : '',
      taraName || '-',
      taraName ? (numOrZero(slots.taraNorm) || 1) : '',
      capName || '-',
      capName ? (numOrZero(slots.capNorm) || 1) : '',
      labelFront || '-',
      labelBack || '-',
      indivBox || '-',
      transpBoxName || '-',
      transpBoxName ? numOrZero(slots.transpBoxNorm) : ''
    ]];

    bomSheet.getRange(bomTargetRow, 1, 1, 16).setValues(bomRowValues);
    if (isNewBomRow && bomTargetRow > 2) {
      bomSheet.getRange(bomTargetRow - 1, 1, 1, 16).copyTo(
        bomSheet.getRange(bomTargetRow, 1, 1, 16),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }

    // 3. Синхронизация «ШК и Артикулы» (столбцы H:K — Тара, Крышка, Инд. упаковка, Трансп. упаковка)
    if (itemRowIdx !== -1 && itemsSheet) {
      itemsSheet.getRange(itemRowIdx, 8, 1, 4).setValues([[
        taraName || '—',
        capName || '—',
        indivBox || '—',
        transpBoxName || '—'
      ]]);
    }

    // 4. Обновление состава набора на листе «Комплектация наборов» (если это набор)
    if (dto.isSet && Array.isArray(dto.setComponents)) {
      const setsSheet = ss.getSheetByName('Комплектация наборов');
      if (setsSheet) {
        const lastSetRow = setsSheet.getLastRow();
        if (lastSetRow >= 2) {
          const setSkus = setsSheet.getRange(2, 1, lastSetRow - 1, 1).getValues();
          const rowsToDelete = [];
          for (let r = 0; r < setSkus.length; r++) {
            if (String(setSkus[r][0] || '').trim() === sku) {
              rowsToDelete.push(r + 2);
            }
          }
          // Удаляем старые строки набора снизу вверх
          for (let d = rowsToDelete.length - 1; d >= 0; d--) {
            setsSheet.deleteRow(rowsToDelete[d]);
          }
        }

        const catMap = {};
        const allCatalog = getCachedCatalog_();
        allCatalog.forEach(function(c) { catMap[c.sku] = c.name || c.sku; });

        const setRowsToInsert = [];
        dto.setComponents.forEach(function(sc) {
          const compSku = String(sc.sku || '').trim();
          const compQty = Number(sc.norm) || 0;
          if (!compSku || compQty <= 0) return;
          setRowsToInsert.push([
            sku,
            itemName,
            compSku,
            catMap[compSku] || compSku,
            compQty,
            'шт.',
            ''
          ]);
        });

        if (setRowsToInsert.length > 0) {
          const insStart = Math.max(setsSheet.getLastRow() + 1, 2);
          setsSheet.getRange(insStart, 1, setRowsToInsert.length, 7).setValues(setRowsToInsert);
          if (insStart > 2) {
            setsSheet.getRange(insStart - 1, 1, 1, 7).copyTo(
              setsSheet.getRange(insStart, 1, setRowsToInsert.length, 7),
              SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
              false
            );
          }
        }
      }
    }

    // 5. Обновление % тех. потерь (столбец K на листе «Параметры снабжения»)
    if (dto.scrapUpdates && typeof dto.scrapUpdates === 'object') {
      const supSheet = ss.getSheetByName('Параметры снабжения');
      if (supSheet) {
        const lastSupRow = supSheet.getLastRow();
        const supRowMap = {};
        if (lastSupRow >= 2) {
          const supSkus = supSheet.getRange(2, 1, lastSupRow - 1, 1).getValues();
          for (let j = 0; j < supSkus.length; j++) {
            const s = String(supSkus[j][0] || '').trim();
            if (s) supRowMap[s] = j + 2;
          }
        }

        Object.keys(dto.scrapUpdates).forEach(function(matSku) {
          if (!matSku || matSku === '-') return;
          const val = Number(String(dto.scrapUpdates[matSku]).replace(',', '.'));
          if (isNaN(val) || val < 0) return;

          if (supRowMap[matSku]) {
            supSheet.getRange(supRowMap[matSku], 11).setValue(val).setNumberFormat('0.0');
          } else {
            const newSupRow = Math.max(supSheet.getLastRow() + 1, 2);
            supSheet.getRange(newSupRow, 1, 1, 11).setValues([[
              matSku, '', '', '', '', '', '', '', '', '', val
            ]]);
            supSheet.getRange(newSupRow, 11).setNumberFormat('0.0');
            supRowMap[matSku] = newSupRow;
          }
        });
      }
    }

    SpreadsheetApp.flush();
    invalidateWmsCache();

    return { success: true, sku: sku };
  } catch (err) {
    console.error('saveSkuBomAndSet error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

function onEdit(e) {
  if (!e || !e.range) return;
  try {
    const sheetName = e.range.getSheet().getName();
    const referenceSheets = ['ШК и Артикулы', 'Спецификации ГП (BOM)', 'Комплектация наборов', 'Контрагенты', 'Параметры снабжения'];
    const operationalSheets = ['Журнал движений', 'FBS сборка', 'Рейсы', 'График прямых отгрузок ', 'График прямых отгрузок', 'WB Воронка (Заказы)', 'Заказы поставщикам'];

    if (referenceSheets.includes(sheetName)) {
      invalidateWmsCache();
    } else if (operationalSheets.includes(sheetName)) {
      invalidateDashboardCache();
      if (sheetName === 'Журнал движений') {
        try { CacheService.getScriptCache().remove(CACHE_KEY_WRITTEN_OFF_QRS); } catch (err) {}
      }
    }
  } catch (err) {}
}