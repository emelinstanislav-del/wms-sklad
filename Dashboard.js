/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: Dashboard.gs
 * ВЕРСИЯ: v4.1.0 (Modular Web App, WB Funnel & Defect Isolator Edition)
 * РОЛЬ: Серверный модуль Web App: дашборд аналитики (включая остатки брака),
 *       каскадный BOM наборов, импорт заказов WB (.xlsx), быстрый журнал движений
 *       (Tail-Window + фильтры дат), исполнитель операций (Приемка / Списание /
 *       Перемещение / Инвентаризация / Разбраковка).
 * ============================================================================
 */

const DASHBOARD_CACHE_PREFIX = 'WMS_CACHE_DASH_V36_';
const DASHBOARD_CACHE_TTL = 900; // 15 минут

/**
 * Универсальный коннектор к таблице WMS (работает и внутри Google Sheets, и по внешней ссылке Web App)
 */

/**
 * Точка входа для внешней веб-ссылки (Standalone Web App)
 */
function doGet(e) {
  const template = HtmlService.createTemplateFromFile('DashboardDialog');
  let metrics = null;
  try {
    metrics = getDashboardMetrics({});
  } catch (err) {
    console.error('doGet metrics error: ' + err.stack);
    metrics = { success: false, error: err.message };
  }
  template.preloadedData = JSON.stringify(metrics || {});
 
  // Прямой HTTPS-URL на эмодзи 📈 в формате .png с надежного CDN
  const EMOJI_FAVICON_PNG = 'https://cdnjs.cloudflare.com/ajax/libs/twemoji/16.0.1/72x72/1f4c8.png';
  return template.evaluate()
    .setTitle('WMS Аналитический дашборд — ООО «Альтернатива»')
    .setFaviconUrl(EMOJI_FAVICON_PNG)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

/**
 * Хелпер для подключения модульных HTML-файлов (стили, скрипты) через <?!= include(...) ?>
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Открытие дашборда внутри Google Таблицы (резервная точка входа)
 */
function openDashboardDialog() {
  const template = HtmlService.createTemplateFromFile('DashboardDialog');
  template.preloadedData = 'null';
  const html = template.evaluate()
    .setWidth(1200)
    .setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, '📈 Аналитический дашборд WMS');
}

/**
 * Сохранение больших данных в CacheService порциями (обход лимита 100 КБ на ключ)
 */
function cacheChunkPut_(cache, baseKey, jsonString, ttl) {
  try {
    const CHUNK_SIZE = 90000;
    if (jsonString.length <= CHUNK_SIZE) {
      cache.put(baseKey, jsonString, ttl);
      cache.put(baseKey + '_chunks', '1', ttl);
      return;
    }
    const totalChunks = Math.ceil(jsonString.length / CHUNK_SIZE);
    const chunkMap = {};
    for (let i = 0; i < totalChunks; i++) {
      chunkMap[baseKey + '_part_' + i] = jsonString.substring(i * CHUNK_SIZE, (i + 1) * CHUNK_SIZE);
    }
    chunkMap[baseKey + '_chunks'] = String(totalChunks);
    cache.putAll(chunkMap, ttl);
  } catch (err) {
    console.warn('cacheChunkPut_ warning: ' + err.message);
  }
}

/**
 * Чтение фрагментированных данных из CacheService
 */
function cacheChunkGet_(cache, baseKey) {
  try {
    const chunksCountStr = cache.get(baseKey + '_chunks');
    if (!chunksCountStr) return null;
    const totalChunks = parseInt(chunksCountStr, 10);
    if (isNaN(totalChunks) || totalChunks <= 0) return null;
    if (totalChunks === 1) {
      return cache.get(baseKey);
    }
    const keys = [];
    for (let i = 0; i < totalChunks; i++) {
      keys.push(baseKey + '_part_' + i);
    }
    const chunkMap = cache.getAll(keys);
    let fullJson = '';
    for (let j = 0; j < totalChunks; j++) {
      const part = chunkMap[baseKey + '_part_' + j];
      if (!part) return null;
      fullJson += part;
    }
    return fullJson;
  } catch (err) {
    console.warn('cacheChunkGet_ warning: ' + err.message);
    return null;
  }
}

/**
 * Удаление фрагментированного кэша
 */
function cacheChunkRemove_(cache, baseKey) {
  try {
    const chunksCountStr = cache.get(baseKey + '_chunks');
    if (!chunksCountStr) return;
    const totalChunks = parseInt(chunksCountStr, 10) || 1;
    const keys = [baseKey, baseKey + '_chunks'];
    for (let i = 0; i < totalChunks; i++) {
      keys.push(baseKey + '_part_' + i);
    }
    cache.removeAll(keys);
  } catch (e) {}
}

/**
 * Расчет аналитических метрик с поддержкой диапазонов дат, долей артикулов, объемов, наборов, BOM и тех. потерь
 */
function getDashboardMetrics(params) {
  params = params || {};
  const tz = Session.getScriptTimeZone() || 'GMT+3';
  const now = new Date();
  let dateStartStr = '';
  let dateEndStr = '';
  let daysPeriod = 14;
  const padZero = function(n) {
    return n < 10 ? '0' + n : '' + n;
  };
  const formatDateYmd = function(d) {
    if (!d || isNaN(d.getTime())) return '';
    return d.getFullYear() + '-' + padZero(d.getMonth() + 1) + '-' + padZero(d.getDate());
  };
  if (typeof params === 'number') {
    daysPeriod = params;
    const dStart = new Date(now.getTime() - (daysPeriod - 1) * 86400000);
    dateStartStr = formatDateYmd(dStart);
    dateEndStr = formatDateYmd(now);
  } else if (params.dateStartStr && params.dateEndStr) {
    dateStartStr = String(params.dateStartStr).trim();
    dateEndStr = String(params.dateEndStr).trim();
    const d1 = new Date(dateStartStr + 'T00:00:00');
    const d2 = new Date(dateEndStr + 'T23:59:59');
    daysPeriod = Math.max(1, Math.round((d2.getTime() - d1.getTime()) / 86400000) + 1);
  } else {
    const firstDay = new Date(now.getFullYear(), now.getMonth(), 1);
    dateStartStr = formatDateYmd(firstDay);
    dateEndStr = formatDateYmd(now);
    daysPeriod = Math.max(1, Math.round((now.getTime() - firstDay.getTime()) / 86400000) + 1);
  }

  const cache = CacheService.getScriptCache();
  const dataVer = getWmsDataVersion_();
  const cacheKey = DASHBOARD_CACHE_PREFIX + 'V' + dataVer + '_' + dateStartStr + '_' + dateEndStr;
  const cachedJson = cacheChunkGet_(cache, cacheKey);
  if (cachedJson) {
    try {
      return JSON.parse(cachedJson);
    } catch (e) {}
  }

  try {
    const ss = getWmsSpreadsheet_();
    if (!ss) throw new Error('Не удалось подключиться к таблице WMS (ID: ' + WMS_SPREADSHEET_ID + ')');

    // 0. Справочник контрагентов (из кэша getCachedContractors_)
    const allContractors = getCachedContractors_();
    const warehouseKeepers = [];
    const suppliersList = [];
    const clientsList = [];
    for (let c = 0; c < allContractors.length; c++) {
      const role = allContractors[c].role.toLowerCase();
      const name = allContractors[c].name;
      if (role === 'кладовщик') warehouseKeepers.push(name);
      else if (role === 'поставщик') suppliersList.push(name);
      else if (role === 'клиент') clientsList.push(name);
    }

    // 1. Справочник номенклатуры (из кэша getCachedCatalog_)
    const rawCatalog = getCachedCatalog_();
    const catalogMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      const item = rawCatalog[i];
      const sku = item.sku;
      const prodType = String(item.prodType || '').trim().toLowerCase();
      const vidGp = String(item.kind || '').trim().toLowerCase();
      const isSet = (vidGp === 'набор' || vidGp.includes('набор') || sku.toLowerCase().startsWith('nabor'));
      let vol = '';
      const rawVolCell = item.volume ? String(item.volume).replace(',', '.').trim() : '';
      const parsedVol = parseFloat(rawVolCell);
      if (!isNaN(parsedVol) && parsedVol > 0) {
        vol = String(parsedVol);
      } else {
        const matchVol = sku.match(/_(\d+(?:[.,]\d+)?)l\b|_(\d+(?:[.,]\d+)?)l_/i)
          || sku.match(/(\d+(?:[.,]\d+)?)\s*(?:л|l)/i);
        if (matchVol) {
          const rawMatch = (matchVol[1] || matchVol[2] || '').replace(',', '.');
          const pMatch = parseFloat(rawMatch);
          if (!isNaN(pMatch) && pMatch > 0) vol = String(pMatch);
        }
      }
      let broadGroup = 'Прочее';
      if (prodType === 'гофротара' || prodType.includes('гофро')) {
        broadGroup = 'Гофротара';
      } else if (prodType === 'этикетка' || prodType.includes('этикет')) {
        broadGroup = 'Этикетка';
      } else if (prodType === 'тара' || prodType === 'крышка' || prodType.includes('крышк')) {
        broadGroup = 'Тара';
      } else if (prodType === 'готовая продукция' || prodType === 'гп' || isSet) {
        broadGroup = 'ГП';
      } else if (prodType === 'сырье' || prodType.includes('пф')) {
        broadGroup = 'Сырье';
      }
      catalogMap[sku] = {
        sku: sku,
        name: item.name || sku,
        prodType: prodType,
        vidGp: vidGp,
        group: broadGroup,
        volume: vol,
        isSet: isSet,
        imgId: item.imgId || '',
        brand: item.brand || 'Без бренда'
      };
    }

    // 2. Расчет сбыта FBS за выбранный диапазон («FBS сборка»)
    const fbsSheet = ss.getSheetByName('FBS сборка');
    const dailySalesMap = {};
    const fbsDailyBreakdown = {};
    const skuPeriodShippedMap = {};
    let totalFbsShippedUnits = 0;
    const uniqueQrs = new Set();
    if (fbsSheet && fbsSheet.getLastRow() >= 5) {
      const fData = fbsSheet.getRange(5, 1, fbsSheet.getLastRow() - 4, 5).getValues();
      for (let j = 0; j < fData.length; j++) {
        const r = fData[j];
        const rawDate = r[0];
        const qr = String(r[1] || '').trim();
        const sku = String(r[2] || '').trim();
        const fact = Number(r[4]) || 0;
        if (!rawDate || fact <= 0 || !sku) continue;
        const rowDateStr = normalizeDateStr_(rawDate, tz);
        if (!rowDateStr) continue;
        if (rowDateStr >= dateStartStr && rowDateStr <= dateEndStr) {
          const parts = rowDateStr.split('-');
          const dateKey = parts[2] + '.' + parts[1];
          dailySalesMap[dateKey] = (dailySalesMap[dateKey] || 0) + fact;
          totalFbsShippedUnits += fact;
          if (qr) uniqueQrs.add(qr);
          skuPeriodShippedMap[sku] = (skuPeriodShippedMap[sku] || 0) + fact;
          if (!fbsDailyBreakdown[rowDateStr]) {
            fbsDailyBreakdown[rowDateStr] = {
              dateStr: rowDateStr,
              dateFormatted: parts[2] + '.' + parts[1] + '.' + parts[0],
              totalQty: 0,
              items: {}
            };
          }
          fbsDailyBreakdown[rowDateStr].totalQty += fact;
          if (!fbsDailyBreakdown[rowDateStr].items[sku]) {
            fbsDailyBreakdown[rowDateStr].items[sku] = {
              sku: sku,
              name: catalogMap[sku] ? catalogMap[sku].name : sku,
              qty: 0
            };
          }
          fbsDailyBreakdown[rowDateStr].items[sku].qty += fact;
        }
      }
    }

    const fbsDaysList = Object.keys(fbsDailyBreakdown).sort().reverse().map(function(dKey) {
      const dObj = fbsDailyBreakdown[dKey];
      const itemsList = Object.values(dObj.items).sort(function(a, b) { return b.qty - a.qty; });
      return {
        dateStr: dObj.dateStr,
        dateFormatted: dObj.dateFormatted,
        totalQty: dObj.totalQty,
        items: itemsList
      };
    });

    const skuShareLabels = [];
    const skuShareValues = [];
    const skuSharePercentages = [];
    const sortedSkuEntries = Object.keys(skuPeriodShippedMap).map(function(sku) {
      return {
        sku: sku,
        name: catalogMap[sku] ? catalogMap[sku].name : sku,
        qty: skuPeriodShippedMap[sku]
      };
    }).sort(function(a, b) { return b.qty - a.qty; });

    let runningOtherSum = 0;
    const MAX_TOP_DONUT_ITEMS = 6;
    sortedSkuEntries.forEach(function(item, idx) {
      if (idx < MAX_TOP_DONUT_ITEMS) {
        skuShareLabels.push(item.sku);
        skuShareValues.push(item.qty);
        const pct = totalFbsShippedUnits > 0 ? Math.round((item.qty / totalFbsShippedUnits) * 1000) / 10 : 0;
        skuSharePercentages.push(pct);
      } else {
        runningOtherSum += item.qty;
      }
    });
    if (runningOtherSum > 0) {
      skuShareLabels.push('Прочие артикулы');
      skuShareValues.push(runningOtherSum);
      const otherPct = totalFbsShippedUnits > 0 ? Math.round((runningOtherSum / totalFbsShippedUnits) * 1000) / 10 : 0;
      skuSharePercentages.push(otherPct);
    }

    // 3. Кэшированные спецификации BOM, наборы, параметры снабжения и прогноз спроса ГП
    const cachedBom = getCachedBomMap_();
    const cachedSets = getCachedSetsMap_();
    const supplyParamsMap = (typeof getCachedSupplyParams_ === 'function') ? getCachedSupplyParams_() : {};
    const fgForecastMap = getFgDynamicForecastMap_();

    const materialUsageMap = {};
    Object.keys(cachedBom).forEach(function(fgSku) {
      const fgVelocity = fgForecastMap[fgSku] ? (fgForecastMap[fgSku].dailyForecast || 0) : 0;
      if (fgVelocity <= 0) return;
      const comps = cachedBom[fgSku].components || [];
      comps.forEach(function(c) {
        if (c.type !== 'сырье' && c.name) {
          materialUsageMap[c.name] = (materialUsageMap[c.name] || 0) + fgVelocity;
        }
      });
    });

    // 4. Анализ текущих остатков («Остатки на складе» + остатки изолятора брака из getStockMap)
    const stockMapFull = (typeof getStockMap === 'function') ? getStockMap() : {};
    const stockSheet = ss.getSheetByName('Остатки на складе');
    const stockItems = [];
    const labelsPairMap = {};
    const csStockMap = {};

    if (stockSheet && stockSheet.getLastRow() >= 2) {
      const sData = stockSheet.getRange(2, 1, stockSheet.getLastRow() - 1, 6).getValues();
      for (let k = 0; k < sData.length; k++) {
        const r = sData[k];
        const sku = String(r[0] || '').trim();
        if (!sku) continue;
        const cs = Number(r[3]) || 0;
        const fbs = Number(r[4]) || 0;
        const total = cs + fbs;
        const defect = (stockMapFull[sku] && stockMapFull[sku].defect) ? stockMapFull[sku].defect : 0;
        csStockMap[sku] = cs;

        const itemMeta = catalogMap[sku] || {
          group: 'Прочее',
          prodType: String(r[2] || '').trim().toLowerCase(),
          vidGp: '',
          brand: 'Без бренда',
          volume: '',
          isSet: false
        };
        const group = itemMeta.group;
        const dailyAvg15 = fgForecastMap[sku] ? Math.round(fgForecastMap[sku].dailyForecast * 10) / 10 : 0;
        const daysCover = (dailyAvg15 > 0) ? Math.round(fbs / dailyAvg15) : (fbs > 0 ? 999 : 0);
        const bomSalesWeight = materialUsageMap[sku] || materialUsageMap[itemMeta.name] || 0;

        if (group === 'Этикетка') {
          const isFront = /_лицо$|лицо|front/i.test(sku);
          const isBack = /_оборот$|оборот|back/i.test(sku);
          const baseKey = sku.replace(/_лицо|_оборот|_front|_back/gi, '').trim();

          stockItems.push({
            sku: sku,
            name: itemMeta.name || sku,
            group: 'Этикетка',
            brand: itemMeta.brand,
            volume: itemMeta.volume || '',
            isSet: false,
            imgId: itemMeta.imgId || '',
            totalStock: total,
            fbsStock: fbs,
            centralStock: cs,
            defectStock: defect,
            dailyAvg15: 0,
            bomSalesWeight: bomSalesWeight,
            isLabelPiece: true,
            daysCover: 0
          });

          if (!labelsPairMap[baseKey]) {
            labelsPairMap[baseKey] = {
              baseSku: baseKey,
              name: itemMeta.name.replace(/_лицо|_оборот|лицо|оборот/gi, '').trim(),
              brand: itemMeta.brand,
              volume: itemMeta.volume || '',
              frontQty: 0,
              backQty: 0,
              defectQty: 0,
              hasFront: false,
              hasBack: false
            };
          }
          labelsPairMap[baseKey].defectQty += defect;
          if (isFront) {
            labelsPairMap[baseKey].frontQty += cs;
            labelsPairMap[baseKey].hasFront = true;
          } else if (isBack) {
            labelsPairMap[baseKey].backQty += cs;
            labelsPairMap[baseKey].hasBack = true;
          } else {
            labelsPairMap[baseKey].frontQty += cs;
            labelsPairMap[baseKey].hasFront = true;
          }
        } else {
          stockItems.push({
            sku: sku,
            name: itemMeta.name || sku,
            group: group,
            brand: itemMeta.brand,
            volume: itemMeta.volume || '',
            isSet: Boolean(itemMeta.isSet),
            imgId: itemMeta.imgId || '',
            totalStock: total,
            fbsStock: fbs,
            centralStock: cs,
            defectStock: defect,
            dailyAvg15: dailyAvg15,
            bomSalesWeight: bomSalesWeight,
            daysCover: daysCover
          });
        }
      }
    }

    Object.values(labelsPairMap).forEach(function(lbl) {
      const kitsCount = (lbl.hasFront && lbl.hasBack)
        ? Math.min(lbl.frontQty, lbl.backQty)
        : (lbl.hasFront ? lbl.frontQty : lbl.backQty);
      stockItems.push({
        sku: lbl.baseSku,
        name: lbl.name,
        group: 'Этикетка',
        brand: lbl.brand,
        volume: lbl.volume || '',
        isSet: false,
        totalStock: kitsCount,
        centralStock: kitsCount,
        fbsStock: 0,
        defectStock: lbl.defectQty || 0,
        frontQty: lbl.frontQty,
        backQty: lbl.backQty,
        isLabelKit: true,
        dailyAvg15: 0,
        daysCover: 0
      });
    });

    // 5. Преобразование кэшированных BOM и Наборов для карточек ГП (с учетом % тех. потерь)
    const bomTypeLabels = {
      'тара': 'Тара',
      'комплектующие': 'Крышка',
      'этикетка (лицо)': 'Этикетка (лицо)',
      'этикетка (оборот)': 'Этикетка (оборот)',
      'инд. короб': 'Гофрокороб (инд.)',
      'гофротара': 'Гофрокороб (трансп.)',
      'готовая продукция': 'ГП (компонент)'
    };

    stockItems.forEach(function(item) {
      if (item.group !== 'ГП') return;
      if (cachedSets[item.sku]) {
        item.isSet = true;
      }

      const prodBomAgg = {};
      const addProdComp = function(compSku, normVal, compType, unit) {
        if (!compSku || compSku === '-' || normVal <= 0) return;
        const key = compSku + '|' + compType;
        const sp = supplyParamsMap[compSku] || {};
        const scrapPct = Number(sp.scrapPct) || 0;
        if (!prodBomAgg[key]) {
          prodBomAgg[key] = {
            sku: compSku,
            name: compSku,
            type: compType,
            unit: unit || 'шт.',
            norm: 0,
            scrapPct: scrapPct
          };
        }
        prodBomAgg[key].norm = Math.round((prodBomAgg[key].norm + normVal) * 1000) / 1000;
      };
      const pushSingleBom = function(targetSku, multiplier, excludeIndivBox) {
        const b = cachedBom[targetSku];
        if (!b || !b.components) return;
        b.components.forEach(function(c) {
          if (excludeIndivBox && c.isIndividualBox) return;
          const unit = (c.type === 'сырье') ? 'кг' : 'шт.';
          addProdComp(c.name, c.norm * multiplier, c.type, unit);
        });
      };

      if (cachedSets[item.sku]) {
        cachedSets[item.sku].forEach(function(sub) {
          if (cachedBom[sub.component]) {
            pushSingleBom(sub.component, sub.norm, true);
          } else {
            addProdComp(sub.component, sub.norm, 'готовая продукция', 'шт.');
          }
        });
        pushSingleBom(item.sku, 1, false);
      } else {
        pushSingleBom(item.sku, 1, false);
      }
      item.productionBom = Object.values(prodBomAgg);

      const components = [];
      let minProducible = Infinity;
      let bottleneck = null;

      item.productionBom.forEach(function(c) {
        if (c.type === 'сырье') return;
        const st = csStockMap[c.name] || 0;
        const typeLabel = (c.type === 'инд. короб' && item.isSet)
          ? 'Гофрокороб'
          : (bomTypeLabels[c.type] || c.type);
        const effNorm = c.norm * (1 + ((Number(c.scrapPct) || 0) / 100));
        components.push({
          type: typeLabel,
          name: c.name,
          sku: c.sku,
          stock: st,
          norm: c.norm,
          scrapPct: Number(c.scrapPct) || 0,
          possible: effNorm > 0 ? Math.floor(st / effNorm) : 0
        });
      });

      if (components.length > 0) {
        components.forEach(function(c) {
          if (c.possible < minProducible) {
            minProducible = c.possible;
            bottleneck = { type: c.type, name: c.name, limit: c.possible };
          }
        });
        components.forEach(function(c) {
          c.isBottleneck = (c.possible === minProducible);
        });
        item.bom = {
          maxProducible: (minProducible === Infinity) ? 0 : minProducible,
          bottleneck: bottleneck,
          components: components
        };
      } else {
        item.bom = null;
      }
    });

    // 6. Логистика («Рейсы») СТРОГО с признаком FBS
    const tripsSheet = ss.getSheetByName('Рейсы');
    let fbsTripsCount = 0;
    let fbsPalletsMoved = 0;
    let fbsTransportCost = 0;
    const fbsTripsDailyBreakdown = {};
    if (tripsSheet && tripsSheet.getLastRow() >= 2) {
      const tData = tripsSheet.getRange(2, 1, tripsSheet.getLastRow() - 1, 10).getValues();
      for (let m = 0; m < tData.length; m++) {
        const r = tData[m];
        const orderNum = r[0];
        const rawDate = r[1];
        const carrier = String(r[2] || '—').trim();
        const driver = String(r[3] || '—').trim();
        const phone = String(r[4] || '').trim();
        const car = String(r[5] || '').trim();
        const pallets = Number(r[6]) || 0;
        const rate = Number(r[7]) || 0;
        const dest = String(r[8] || '').trim().toUpperCase();
        if (dest !== 'FBS') continue;
        const rowDateStr = normalizeDateStr_(rawDate, tz);
        if (!rowDateStr || rowDateStr < dateStartStr || rowDateStr > dateEndStr) continue;
        fbsTripsCount++;
        fbsPalletsMoved += pallets;
        fbsTransportCost += rate;
        const parts = rowDateStr.split('-');
        if (!fbsTripsDailyBreakdown[rowDateStr]) {
          fbsTripsDailyBreakdown[rowDateStr] = {
            dateStr: rowDateStr,
            dateFormatted: parts[2] + '.' + parts[1] + '.' + parts[0],
            totalPallets: 0,
            totalRate: 0,
            trips: []
          };
        }
        fbsTripsDailyBreakdown[rowDateStr].totalPallets += pallets;
        fbsTripsDailyBreakdown[rowDateStr].totalRate += rate;
        fbsTripsDailyBreakdown[rowDateStr].trips.push({
          orderNum: orderNum,
          carrier: carrier,
          driver: driver,
          phone: phone,
          car: car,
          pallets: pallets,
          rate: rate
        });
      }
    }
    const fbsTripsList = Object.keys(fbsTripsDailyBreakdown).sort().reverse().map(function(dKey) {
      return fbsTripsDailyBreakdown[dKey];
    });

    // 7. Общие заказы WB за период («WB Воронка (Заказы)»)
    const wbSheet = ss.getSheetByName('WB Воронка (Заказы)');
    const wbDailyMap = {};      // "yyyy-MM-dd" -> totalQty
    const wbSkuDailyMap = {};   // "SKU" -> { "yyyy-MM-dd": qty }
    if (wbSheet && wbSheet.getLastRow() >= 2) {
      const wbData = wbSheet.getRange(2, 1, wbSheet.getLastRow() - 1, 3).getValues();
      for (let w = 0; w < wbData.length; w++) {
        const rowDateStr = normalizeDateStr_(wbData[w][0], tz);
        const sku = String(wbData[w][1] || '').trim();
        const qty = Number(wbData[w][2]) || 0;
        if (!rowDateStr || !sku || qty <= 0) continue;
        if (rowDateStr < dateStartStr || rowDateStr > dateEndStr) continue;

        wbDailyMap[rowDateStr] = (wbDailyMap[rowDateStr] || 0) + qty;
        if (!wbSkuDailyMap[sku]) wbSkuDailyMap[sku] = {};
        wbSkuDailyMap[sku][rowDateStr] = (wbSkuDailyMap[sku][rowDateStr] || 0) + qty;
      }
    }

    // 8. Обогащение комплектующих (Тара, Этикетка, Гофротара) метриками снабжения (ROP / Дни / В пути)
    if (typeof getSupplyDashboardData === 'function') {
      try {
        const supData = getSupplyDashboardData();
        if (supData && supData.success && Array.isArray(supData.items)) {
          const supMap = {};
          supData.items.forEach(function(m) { supMap[m.sku] = m; });

          stockItems.forEach(function(it) {
            if (it.group === 'ГП') return;
            if (it.isLabelKit) {
              const fMeta = supMap[it.sku + '_лицо'] || supMap[it.sku + '_front'] || null;
              const bMeta = supMap[it.sku + '_оборот'] || supMap[it.sku + '_back'] || null;
              const candidates = [fMeta, bMeta].filter(Boolean);
              if (candidates.length > 0) {
                candidates.sort(function(a, b) { return a.daysCover - b.daysCover; });
                it.daysCover = candidates[0].daysCover;
                it.supplyStatus = candidates[0].status;
                it.inTransit = (fMeta ? fMeta.inTransit : 0) + (bMeta ? bMeta.inTransit : 0);
              }
            } else if (supMap[it.sku]) {
              it.daysCover = supMap[it.sku].daysCover;
              it.supplyStatus = supMap[it.sku].status;
              it.inTransit = supMap[it.sku].inTransit;
              it.dailyRate = supMap[it.sku].dailyRate;
            }
          });
        }
      } catch (supErr) {
        console.warn('Supply enrichment skipped: ' + supErr.message);
      }
    }

    // 9. Плановые прямые отгрузки (без факта) для подсказки при списании клиенту в терминале
    const directSchedSheet = ss.getSheetByName('График прямых отгрузок ') || ss.getSheetByName('График прямых отгрузок');
    const plannedDirectShipments = [];
    if (directSchedSheet && directSchedSheet.getLastRow() >= 2) {
      const dRows = directSchedSheet.getRange(2, 1, directSchedSheet.getLastRow() - 1, 9).getValues();
      for (let d = 0; d < dRows.length; d++) {
        const planIso = normalizeDateStr_(dRows[d][1], tz);
        const wh = String(dRows[d][2] || '').trim();
        const supNum = String(dRows[d][3] || '').trim();
        const sku = String(dRows[d][4] || '').trim();
        const qty = Number(dRows[d][5]) || 0;
        const mult = Number(dRows[d][6]) || 100;
        const pallets = Number(dRows[d][7]) || (mult > 0 ? Math.round((qty / mult) * 100) / 100 : 0);
        const fact = dRows[d][8];
        if (!sku || qty <= 0 || fact) continue;
        plannedDirectShipments.push({
          rowIdx: d + 2,
          planDateIso: planIso,
          planDateRu: planIso ? formatDateRu_(planIso, tz) : '—',
          warehouse: wh || 'Климовск',
          supplyNumber: supNum,
          sku: sku,
          qty: qty,
          pallets: Math.round(pallets * 100) / 100
        });
      }
      plannedDirectShipments.sort(function(a, b) {
        return String(a.planDateIso || '').localeCompare(String(b.planDateIso || ''));
      });
    }

    const payload = {
      success: true,
      periodDays: daysPeriod,
      dateStart: dateStartStr,
      dateEnd: dateEndStr,
      timestamp: Utilities.formatDate(now, tz, 'dd.MM.yyyy HH:mm'),
      warehouseKeepers: warehouseKeepers,
      suppliersList: suppliersList,
      clientsList: clientsList,
      kpi: {
        fbsShippedUnits: totalFbsShippedUnits,
        fbsAvgDaily: Math.round((totalFbsShippedUnits / daysPeriod) * 10) / 10,
        fbsQrsCount: uniqueQrs.size,
        fbsTripsCount: fbsTripsCount,
        fbsPalletsMoved: fbsPalletsMoved,
        fbsTransportCost: fbsTransportCost,
        avgFbsTripRate: fbsTripsCount > 0 ? Math.round(fbsTransportCost / fbsTripsCount) : 0
      },
      fbsDaysList: fbsDaysList,
      fbsTripsList: fbsTripsList,
      stockItems: stockItems,
      plannedDirectShipments: plannedDirectShipments,
      charts: {
        dailySales: { labels: Object.keys(dailySalesMap), values: Object.values(dailySalesMap) },
        wbDailyMap: wbDailyMap,
        wbSkuDailyMap: wbSkuDailyMap,
        skuShares: { labels: skuShareLabels, values: skuShareValues, percentages: skuSharePercentages, totalQty: totalFbsShippedUnits }
      }
    };

    cacheChunkPut_(cache, cacheKey, JSON.stringify(payload), DASHBOARD_CACHE_TTL);
    return payload;
  } catch (err) {
    console.error('getDashboardMetrics error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

/**
 * Высокопроизводительная порционная загрузка операций из «Журнала движений»
 * 1. Tail-Window Fast-Path: при offset === 0 сначала читает только последние 350 строк (мгновенный отклик).
 * 2. Общий компактный кэш сырого журнала (WMS_JRN_RAW_V{dataVer}) для мгновенной работы любых фильтров.
 * 3. Ленивое форматирование (dd.MM.yyyy HH:mm:ss, imgId, badgeType) только для 60 отдаваемых строк.
 */
function getJournalOperationsChunk(params) {
  params = params || {};
  const limit = parseInt(params.limit, 10) || 60;
  const offset = parseInt(params.offset, 10) || 0;
  const whFilter = String(params.warehouse || 'ALL').trim().toLowerCase();
  const typeFilter = String(params.operationType || 'ALL').trim().toLowerCase();
  const categoryFilter = String(params.category || 'ALL').trim().toLowerCase();
  const search = String(params.searchQuery || '').trim().toLowerCase();
  const dateStart = String(params.dateStart || '').trim();
  const dateEnd = String(params.dateEnd || '').trim();

  const targetSkusArr = (Array.isArray(params.skuList) && params.skuList.length > 0)
    ? params.skuList.map(function(s) { return String(s).trim().toLowerCase(); }).sort()
    : null;
  const targetSkusSet = targetSkusArr ? new Set(targetSkusArr) : null;

  try {
    const ss = getWmsSpreadsheet_();
    if (!ss) throw new Error('Не удалось подключиться к таблице WMS');
    const journalSheet = ss.getSheetByName('Журнал движений');
    if (!journalSheet || journalSheet.getLastRow() < 2) {
      return { success: true, items: [], totalMatched: 0, hasMore: false, nextOffset: 0 };
    }

    const lastRow = journalSheet.getLastRow();
    const totalDataRows = lastRow - 1;
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const cache = CacheService.getScriptCache();
    const dataVer = getWmsDataVersion_();

    // Быстрые хелперы без тяжелого Utilities.formatDate
    const pad2 = function(n) { return n < 10 ? '0' + n : '' + n; };
    const toIsoDate = function(val) {
      if (!val) return '';
      if (val instanceof Date && !isNaN(val.getTime())) {
        return val.getFullYear() + '-' + pad2(val.getMonth() + 1) + '-' + pad2(val.getDate());
      }
      const s = String(val).trim();
      if (s.length >= 10 && /^\d{4}-\d{2}-\d{2}/.test(s)) return s.substring(0, 10);
      if (/^\d{2}\.\d{2}\.\d{4}/.test(s)) return s.substring(6, 10) + '-' + s.substring(3, 5) + '-' + s.substring(0, 2);
      return '';
    };
    const toRuDateTime = function(val) {
      if (val instanceof Date && !isNaN(val.getTime())) {
        return pad2(val.getDate()) + '.' + pad2(val.getMonth() + 1) + '.' + val.getFullYear() + ' ' +
               pad2(val.getHours()) + ':' + pad2(val.getMinutes()) + ':' + pad2(val.getSeconds());
      }
      const s = String(val || '').trim();
      const isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})(.*)$/);
      if (isoMatch) return isoMatch[3] + '.' + isoMatch[2] + '.' + isoMatch[1] + isoMatch[4];
      return s;
    };
    const parseDateMs = function(val) {
      if (val instanceof Date && !isNaN(val.getTime())) return val.getTime();
      if (typeof val === 'string' && val.trim()) {
        const s = val.trim();
        const parsed = new Date(s.replace(' ', 'T'));
        if (!isNaN(parsed.getTime())) return parsed.getTime();
      }
      return 0;
    };

    // Эталонный каталог (SSOT) из кэша
    const rawCatalog = getCachedCatalog_();
    const imgMap = {};
    const skuGroupMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      const item = rawCatalog[i];
      const sku = item.sku;
      if (!sku) continue;
      if (item.imgId) imgMap[sku] = item.imgId;
      const skuLowerKey = sku.toLowerCase();
      const prodType = String(item.prodType || '').trim().toLowerCase();
      const vidGp = String(item.kind || '').trim().toLowerCase();
      const isSet = (vidGp === 'набор' || vidGp.includes('набор') || skuLowerKey.startsWith('nabor'));
      let broadGroup = 'прочее';
      if (prodType === 'гофротара' || prodType.includes('гофро')) broadGroup = 'гофротара';
      else if (prodType === 'этикетка' || prodType.includes('этикет')) broadGroup = 'этикетка';
      else if (prodType === 'тара' || prodType === 'крышка' || prodType.includes('крышк')) broadGroup = 'тара';
      else if (prodType === 'готовая продукция' || prodType === 'гп' || isSet) broadGroup = 'гп';
      else if (prodType === 'сырье' || prodType.includes('пф')) broadGroup = 'сырье';
      skuGroupMap[skuLowerKey] = broadGroup;
    }

    let targetCategoryNorm = categoryFilter;
    if (categoryFilter === 'готовая продукция' || categoryFilter === 'гп') {
      targetCategoryNorm = 'гп';
    }

    // Функция проверки одной сырой строки против всех активных фильтров (AND)
    const rowMatches = function(sku, opType, qty, note, prodType, wh, txId, rowDateIso) {
      if (!sku && !opType && qty === 0) return false;
      if (dateStart || dateEnd) {
        if (!rowDateIso) return false;
        if (dateStart && rowDateIso < dateStart) return false;
        if (dateEnd && rowDateIso > dateEnd) return false;
      }
      const skuLower = sku.toLowerCase();
      if (targetSkusSet && !targetSkusSet.has(skuLower)) return false;

      if (categoryFilter !== 'all') {
        const catalogGroup = skuGroupMap[skuLower];
        if (catalogGroup) {
          if (catalogGroup !== targetCategoryNorm) return false;
        } else {
          const prodTypeLower = prodType.toLowerCase();
          if (targetCategoryNorm === 'гп') {
            if (!prodTypeLower.includes('готов') && !prodTypeLower.includes('гп') && !prodTypeLower.includes('набор')) return false;
          } else if (targetCategoryNorm === 'тара') {
            if (!prodTypeLower.includes('тара') && !prodTypeLower.includes('крышк')) return false;
          } else if (targetCategoryNorm === 'этикетка') {
            if (!prodTypeLower.includes('этикет')) return false;
          } else if (targetCategoryNorm === 'гофротара') {
            if (!prodTypeLower.includes('гофро')) return false;
          } else {
            if (!prodTypeLower.includes(targetCategoryNorm)) return false;
          }
        }
      }

      if (whFilter !== 'all') {
        const whLower = wh.toLowerCase();
        if (whFilter === 'fbs' && !whLower.includes('fbs') && !whLower.includes('фбс')) return false;
        if (whFilter === 'cs' && (whLower.includes('fbs') || whLower.includes('фбс'))) return false;
      }

      if (typeFilter !== 'all') {
        const opLower = opType.toLowerCase();
        if (typeFilter === 'income') {
          if (!opLower.includes('приход') && opLower !== 'комплектация') return false;
        } else if (typeFilter === 'expense') {
          if (!opLower.includes('расход') && !opLower.includes('списание') && !opLower.includes('отгруз')) return false;
        } else if (typeFilter === 'transfer') {
          if (!opLower.includes('перемещение')) return false;
        } else {
          if (opLower !== typeFilter) return false;
        }
      }

      if (search) {
        if (
          !skuLower.includes(search) &&
          !note.toLowerCase().includes(search) &&
          !txId.toLowerCase().includes(search) &&
          !wh.toLowerCase().includes(search) &&
          !opType.toLowerCase().includes(search)
        ) return false;
      }
      return true;
    };

    const formatRowObj = function(rowIdx, dateStr, sku, opType, qty, note, prodType, wh, txId) {
      let badgeType = 'income';
      const opLower = opType.toLowerCase();
      if (opLower.includes('расход') || opLower.includes('списание') || opLower.includes('отгруз')) badgeType = 'expense';
      else if (opLower.includes('перемещение')) badgeType = 'transfer';
      return {
        rowIdx: rowIdx,
        dateStr: dateStr,
        sku: sku,
        opType: opType,
        badgeType: badgeType,
        qty: qty,
        note: note,
        prodType: prodType,
        warehouse: wh,
        txId: txId,
        imgId: imgMap[sku] || ''
      };
    };

    // Определяем порядок сортировки листа всего по 2 ячейкам (без чтения всей таблицы)
    const firstDateVal = journalSheet.getRange(2, 1).getValue();
    const lastDateVal = journalSheet.getRange(lastRow, 1).getValue();
    const isSheetDescending = (parseDateMs(firstDateVal) > parseDateMs(lastDateVal));

    // =========================================================================
    // УРОВЕНЬ 1: TAIL-WINDOW FAST-PATH (для первых 60 строк без полного скана)
    // =========================================================================
    const rawCacheKey = 'WMS_JRN_RAW_V' + dataVer;
    const hasRawCache = Boolean(cache.get(rawCacheKey + '_chunks'));

    if (offset === 0 && !hasRawCache && totalDataRows > 350) {
      const windowSize = 350;
      const winStartRow = isSheetDescending ? 2 : (lastRow - windowSize + 1);
      const winData = journalSheet.getRange(winStartRow, 1, windowSize, 8).getValues();
      const fastItems = [];
      const startIdx = isSheetDescending ? 0 : winData.length - 1;
      const endIdx = isSheetDescending ? winData.length : -1;
      const step = isSheetDescending ? 1 : -1;

      for (let r = startIdx; r !== endIdx; r += step) {
        const row = winData[r];
        const sku = String(row[1] || '').trim();
        const opType = String(row[2] || '').trim();
        const qty = Number(row[3]) || 0;
        const note = String(row[4] || '').trim();
        const prodType = String(row[5] || '').trim();
        const wh = String(row[6] || '').trim();
        const txId = String(row[7] || '').trim();
        const rowDateIso = (dateStart || dateEnd) ? toIsoDate(row[0]) : '';

        if (rowMatches(sku, opType, qty, note, prodType, wh, txId, rowDateIso)) {
          fastItems.push(formatRowObj(
            winStartRow + r,
            toRuDateTime(row[0]),
            sku, opType, qty, note, prodType, wh, txId
          ));
          if (fastItems.length >= limit) {
            return {
              success: true,
              items: fastItems,
              totalMatched: totalDataRows,
              hasMore: true,
              nextOffset: limit
            };
          }
        }
      }
    }

    // =========================================================================
    // УРОВЕНЬ 2: КЭШ КОМПАКТНОГО ИНДЕКСА ВСЕГО ЖУРНАЛА + ЛЕНИВОЕ ФОРМАТИРОВАНИЕ
    // =========================================================================
    let compactRows = null;
    const cachedRawJson = cacheChunkGet_(cache, rawCacheKey);
    if (cachedRawJson) {
      try { compactRows = JSON.parse(cachedRawJson); } catch (e) {}
    }

    if (!compactRows) {
      const rawData = journalSheet.getRange(2, 1, totalDataRows, 8).getValues();
      compactRows = [];
      const startIdx = isSheetDescending ? 0 : rawData.length - 1;
      const endIdx = isSheetDescending ? rawData.length : -1;
      const step = isSheetDescending ? 1 : -1;

      for (let r = startIdx; r !== endIdx; r += step) {
        const row = rawData[r];
        const sku = String(row[1] || '').trim();
        const opType = String(row[2] || '').trim();
        const qty = Number(row[3]) || 0;
        if (!sku && !opType && qty === 0) continue;

        const dRu = toRuDateTime(row[0]);
        // Компактный кортеж [rowIdx, dateRu, dateIso, sku, opType, qty, note, prodType, wh, txId]
        compactRows.push([
          r + 2,
          dRu,
          toIsoDate(row[0]),
          sku,
          opType,
          qty,
          String(row[4] || '').trim(),
          String(row[5] || '').trim(),
          String(row[6] || '').trim(),
          String(row[7] || '').trim()
        ]);
      }

      try {
        cacheChunkPut_(cache, rawCacheKey, JSON.stringify(compactRows), 900);
      } catch (cacheErr) {}
    }

    // Фильтрация по компактному индексу в памяти (мгновенно) + форматирование ТОЛЬКО нужных 60 строк
    const pageItems = [];
    let matchedCount = 0;
    const endTarget = offset + limit;
    let hasMore = false;

    for (let i = 0; i < compactRows.length; i++) {
      const c = compactRows[i];
      if (rowMatches(c[3], c[4], c[5], c[6], c[7], c[8], c[9], c[2])) {
        if (matchedCount >= offset && matchedCount < endTarget) {
          pageItems.push(formatRowObj(c[0], c[1], c[3], c[4], c[5], c[6], c[7], c[8], c[9]));
        } else if (matchedCount >= endTarget) {
          hasMore = true;
          break;
        }
        matchedCount++;
      }
    }

    return {
      success: true,
      items: pageItems,
      totalMatched: matchedCount,
      hasMore: hasMore,
      nextOffset: offset + pageItems.length
    };
  } catch (err) {
    console.error('getJournalOperationsChunk error: ' + err.stack);
    return { success: false, error: err.message, items: [], totalMatched: 0, hasMore: false, nextOffset: offset };
  }
}

/**
 * Серверный исполнитель складских операций из терминала дашборда
 */
function executeTerminalOperation(payload) {
  if (!payload) return { success: false, error: 'Пустой запрос' };
  const ss = getWmsSpreadsheet_();
  if (!ss) return { success: false, error: 'Не удалось подключиться к таблице WMS' };
  const journalSheet = ss.getSheetByName('Журнал движений');
  if (!journalSheet) return { success: false, error: 'Лист «Журнал движений» не найден' };

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };

  try {
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const now = new Date();
    const operationsQueue = Array.isArray(payload.batch) ? payload.batch : [payload];
    if (operationsQueue.length === 0) return { success: false, error: 'Очередь операций пуста' };

    const runningStock = (typeof getStockMap === 'function') ? getStockMap() : {};

    const getStockVal = function(sku, wh) {
      if (!runningStock[sku]) return 0;
      if (wh === 'Склад FBS') return runningStock[sku]['Склад FBS'] || 0;
      if (wh === 'Центральный склад') return runningStock[sku]['Центральный склад'] || 0;
      if (wh === 'Изолятор брака') return runningStock[sku]['Изолятор брака'] || 0;
      return runningStock[sku][wh] || 0;
    };

    const adjustStockVal = function(sku, wh, delta) {
      if (!runningStock[sku]) {
        runningStock[sku] = { 'Центральный склад': 0, 'Склад FBS': 0, 'Изолятор брака': 0, cs: 0, fbs: 0, defect: 0, total: 0 };
      }
      runningStock[sku][wh] = (runningStock[sku][wh] || 0) + delta;
      if (wh === 'Изолятор брака') {
        runningStock[sku].defect = (runningStock[sku].defect || 0) + delta;
      } else {
        runningStock[sku].total = (runningStock[sku].total || 0) + delta;
      }
    };

    const resolveOpDate = function(rawDate, offsetIdx) {
      let base = new Date(now.getTime() + (offsetIdx * 1000));
      if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
        base = new Date(rawDate.getTime() + (offsetIdx * 1000));
      } else if (typeof rawDate === 'string' && rawDate.trim()) {
        const parts = rawDate.trim().split('-');
        if (parts.length === 3) {
          base = new Date(
            Number(parts[0]),
            Number(parts[1]) - 1,
            Number(parts[2]),
            now.getHours(),
            now.getMinutes(),
            now.getSeconds() + offsetIdx
          );
        }
      }
      return base;
    };

    const rowsToInsert = [];
    const deficitErrors = [];
    const directClosures = []; // { rowIdx, sku, dateObj }
    const operatorName = String(payload.operator || 'Кладовщик').trim();

    operationsQueue.forEach(function(op, opIdx) {
      const mode = String(op.mode || '').trim();
      const subType = String(op.subType || '').trim();
      const sku = String(op.sku || '').trim();
      const targetWh = String(op.warehouse || 'Центральный склад').trim();
      const customNote = String(op.note || '').trim();
      const entityName = String(op.entity || '').trim();
      const prodType = String(op.prodType || 'готовая продукция').trim();

      if (!sku) return;

      const baseDate = resolveOpDate(op.date, opIdx);
      const dateFormatted = Utilities.formatDate(baseDate, tz, 'yyyy-MM-dd HH:mm:ss');
      const randomSuffix = Math.floor(1000 + Math.random() * 9000) + '-' + (opIdx + 1);
      const txId = 'TX-' + Utilities.formatDate(baseDate, tz, 'yyMMddHHmmss') + '-' + randomSuffix;

      if (mode === 'income') {
        const qty = Number(op.qty !== undefined ? op.qty : op.quantity) || 0;
        if (qty <= 0) return;

        if (subType === 'production') {
          const fullNote = 'Выпуск ГП с производства. Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');
          rowsToInsert.push([dateFormatted, sku, 'Приход', qty, fullNote, prodType, targetWh, txId]);
          adjustStockVal(sku, targetWh, qty);

          if (Array.isArray(op.bomComponents) && op.bomComponents.length > 0) {
            op.bomComponents.forEach(function(comp) {
              const compSku = String(comp.name || comp.sku || '').trim();
              const compQty = Number(comp.qty) || 0;
              const compType = String(comp.type || 'комплектующие').trim();
              if (compSku && compQty > 0) {
                const avail = getStockVal(compSku, 'Центральный склад');
                if (avail < compQty) {
                  deficitErrors.push('• «' + compSku + '» на «Центральный склад»: требуется ' + compQty + ', доступно ' + avail);
                }
                adjustStockVal(compSku, 'Центральный склад', -compQty);
                const compNote = 'Расход под выпуск ' + sku + ' (' + qty + ' шт.). Кладовщик: ' + operatorName;
                rowsToInsert.push([dateFormatted, compSku, 'Списание', compQty, compNote, compType, 'Центральный склад', txId]);
              }
            });
          }
        } else if (subType === 'supplier') {
          const fullNote = 'Поступление от поставщика: ' + (entityName || '—') + '. Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');
          rowsToInsert.push([dateFormatted, sku, 'Приход', qty, fullNote, prodType, targetWh, txId]);
          adjustStockVal(sku, targetWh, qty);
        } else if (subType === 'regrade') {
          const availDefect = getStockVal(sku, 'Изолятор брака');
          if (availDefect < qty) {
            deficitErrors.push('• Разбраковка «' + sku + '» из «Изолятор брака»: требуется ' + qty + ' шт., доступно ' + availDefect + ' шт.');
          }
          const outNote = 'Разбраковка (выбытие из брака). Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');
          const inNote = 'Разбраковка (поступление годного товара). Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');
          rowsToInsert.push([dateFormatted, sku, 'Списание', qty, outNote, prodType, 'Изолятор брака', txId]);
          rowsToInsert.push([dateFormatted, sku, 'Приход', qty, inNote, prodType, targetWh, txId]);
          adjustStockVal(sku, 'Изолятор брака', -qty);
          adjustStockVal(sku, targetWh, qty);
        }
      } else if (mode === 'expense') {
        const qty = Number(op.qty !== undefined ? op.qty : op.quantity) || 0;
        if (qty <= 0) return;

        const avail = getStockVal(sku, targetWh);
        if (avail < qty) {
          deficitErrors.push('• Списание «' + sku + '» со склада «' + targetWh + '»: требуется ' + qty + ' шт., доступно ' + avail + ' шт.');
        }
        adjustStockVal(sku, targetWh, -qty);

        if (subType === 'client') {
          const clientNote = 'Отгрузка клиенту: ' + (entityName || '—') + '. Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');
          rowsToInsert.push([dateFormatted, sku, 'Списание', qty, clientNote, prodType, targetWh, txId]);

          const dsRowIdx = parseInt(op.directShipmentRowIdx, 10);
          if (!isNaN(dsRowIdx) && dsRowIdx >= 2) {
            directClosures.push({
              rowIdx: dsRowIdx,
              sku: sku,
              dateObj: new Date(baseDate.getFullYear(), baseDate.getMonth(), baseDate.getDate(), 12, 0, 0)
            });
          }
        } else if (subType === 'scrap') {
          const scrapOutNote = 'Перевод в брак со склада ' + targetWh + '. Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');
          const scrapInNote = 'Поступление брака со склада ' + targetWh + '. Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');
          rowsToInsert.push([dateFormatted, sku, 'Списание', qty, scrapOutNote, prodType, targetWh, txId]);
          rowsToInsert.push([dateFormatted, sku, 'Приход', qty, scrapInNote, prodType, 'Изолятор брака', txId]);
          adjustStockVal(sku, 'Изолятор брака', qty);
        }
      } else if (mode === 'transfer') {
        const qty = Number(op.qty !== undefined ? op.qty : op.quantity) || 0;
        if (qty <= 0) return;

        const sourceWh = String(op.sourceWh || targetWh || 'Центральный склад').trim();
        const destWh = String(op.destWh || op.destinationWh || 'Склад FBS').trim();

        if (sourceWh === destWh) {
          deficitErrors.push('• Перемещение «' + sku + '»: склад списания и склад назначения совпадают (' + sourceWh + ').');
          return;
        }

        const avail = getStockVal(sku, sourceWh);
        if (avail < qty) {
          deficitErrors.push('• Перемещение «' + sku + '» со склада «' + sourceWh + '»: требуется ' + qty + ' шт., доступно ' + avail + ' шт.');
        }

        adjustStockVal(sku, sourceWh, -qty);
        adjustStockVal(sku, destWh, qty);

        const dateOut = Utilities.formatDate(new Date(baseDate.getTime() - 1000), tz, 'yyyy-MM-dd HH:mm:ss');
        const transferNote = 'Перемещение: ' + sourceWh + ' ➔ ' + destWh + '. Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');

        rowsToInsert.push([dateOut, sku, 'Перемещение (расход)', qty, transferNote, prodType, sourceWh, txId]);
        rowsToInsert.push([dateFormatted, sku, 'Перемещение (приход)', qty, transferNote, prodType, destWh, txId]);
      } else if (mode === 'inventory') {
        const rawFact = (op.factQty !== undefined && op.factQty !== null && op.factQty !== '')
          ? op.factQty
          : (op.qty !== undefined ? op.qty : op.quantity);
        if (rawFact === undefined || rawFact === null || rawFact === '') return;

        const factQty = Number(rawFact);
        if (isNaN(factQty) || factQty < 0) return;

        const bookQty = getStockVal(sku, targetWh);
        const delta = Math.round((factQty - bookQty) * 1000) / 1000;
        if (delta === 0) return;

        const invId = 'INV-' + Utilities.formatDate(baseDate, tz, 'yyMMddHHmmss') + '-' + randomSuffix;
        const invOpType = (delta > 0) ? 'Приход' : 'Списание';
        const absDelta = Math.abs(delta);
        const invNote = 'Инвентаризация: факт ' + factQty + ' шт., в учете ' + bookQty + ' шт.. Кладовщик: ' + operatorName + (customNote ? ' (' + customNote + ')' : '');

        adjustStockVal(sku, targetWh, delta);
        rowsToInsert.push([dateFormatted, sku, invOpType, absDelta, invNote, prodType, targetWh, invId]);
      }
    });

    if (deficitErrors.length > 0) {
      throw new Error('Операция отменена! Дефицит остатков:\n\n' + deficitErrors.join('\n'));
    }

    // Если привязаны прямые отгрузки — проставляем фактическую дату отгрузки в столбце I
    if (directClosures.length > 0) {
      const dsSheet = ss.getSheetByName('График прямых отгрузок ') || ss.getSheetByName('График прямых отгрузок');
      if (dsSheet) {
        const dsLastRow = dsSheet.getLastRow();
        directClosures.forEach(function(cl) {
          if (cl.rowIdx <= dsLastRow) {
            const rowSku = String(dsSheet.getRange(cl.rowIdx, 5).getValue() || '').trim();
            if (rowSku === cl.sku) {
              dsSheet.getRange(cl.rowIdx, 9).setValue(cl.dateObj).setNumberFormat('dd.MM.yyyy');
            }
          }
        });
      }
    }

    appendJournalRowsChronologically_(journalSheet, rowsToInsert, tz);

    return {
      success: true,
      insertedRowsCount: rowsToInsert.length,
      operationsCount: operationsQueue.length,
      closedDirectCount: directClosures.length
    };
  } catch (err) {
    console.error('executeTerminalOperation error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}
/**
 * Пакетный импорт/обновление заказов из отчета WB («Воронка продаж») на лист «WB Воронка (Заказы)»
 * Работает по принципу Upsert (обновление по ключу Дата + Артикул без дублей).
 * Формат отображения даты на листе: dd.MM.yyyy
 */
function importWbFunnelOrders(items) {
  if (!Array.isArray(items) || items.length === 0) {
    return { success: false, error: 'Нет данных для импорта' };
  }

  const ss = getWmsSpreadsheet_();
  if (!ss) return { success: false, error: 'Не удалось подключиться к таблице WMS' };
  const sheet = ss.getSheetByName('WB Воронка (Заказы)');
  if (!sheet) return { success: false, error: 'Лист «WB Воронка (Заказы)» не найден' };

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };

  try {
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const lastRow = sheet.getLastRow();
    const existingMap = {}; // "yyyy-MM-dd|SKU" -> rowIndex (1-based)

    if (lastRow >= 2) {
      const existingData = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
      for (let i = 0; i < existingData.length; i++) {
        const dIso = normalizeDateStr_(existingData[i][0], tz);
        const sku = String(existingData[i][1] || '').trim();
        if (dIso && sku) {
          existingMap[dIso + '|' + sku] = i + 2;
        }
      }
    }

    const rowsToAppend = [];
    let updatedCount = 0;
    let insertedCount = 0;

    // Схлопываем возможные дубли внутри самого входящего пакета
    const incomingAgg = {};
    items.forEach(function(it) {
      const dIso = normalizeDateStr_(it.date, tz);
      const sku = String(it.sku || '').trim();
      const qty = Number(it.qty) || 0;
      if (!dIso || !sku || qty < 0) return;
      const key = dIso + '|' + sku;
      incomingAgg[key] = (incomingAgg[key] || 0) + qty;
    });

    const updatesBatch = [];
    Object.keys(incomingAgg).forEach(function(key) {
      const parts = key.split('|');
      const dIso = parts[0];
      const sku = parts[1];
      const qty = incomingAgg[key];
      const dParts = dIso.split('-');
      const dateObj = new Date(Number(dParts[0]), Number(dParts[1]) - 1, Number(dParts[2]), 12, 0, 0);

      const existingRow = existingMap[key];
      if (existingRow) {
        updatesBatch.push({ row: existingRow, qty: qty });
        updatedCount++;
      } else {
        rowsToAppend.push([dateObj, sku, qty]);
        insertedCount++;
      }
    });

    // Точечное обновление существующих строк
    updatesBatch.forEach(function(u) {
      sheet.getRange(u.row, 3).setValue(u.qty);
    });

    // Пакетная вставка новых строк
    if (rowsToAppend.length > 0) {
      rowsToAppend.sort(function(a, b) { return a[0].getTime() - b[0].getTime(); });
      const startRow = Math.max(sheet.getLastRow() + 1, 2);
      sheet.getRange(startRow, 1, rowsToAppend.length, 3).setValues(rowsToAppend);
      sheet.getRange(startRow, 1, rowsToAppend.length, 1).setNumberFormat('dd.MM.yyyy');
      sheet.getRange(startRow, 3, rowsToAppend.length, 1).setNumberFormat('#,##0');
    }

    SpreadsheetApp.flush();
    invalidateDashboardCache();

    return {
      success: true,
      insertedCount: insertedCount,
      updatedCount: updatedCount,
      totalCount: insertedCount + updatedCount
    };
  } catch (err) {
    console.error('importWbFunnelOrders error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
} 

/**
 * Безопасное бухгалтерское сторнирование транзакций в листе «Журнал движений» (Append-Only)
 * Создает зеркальные компенсирующие проводки с префиксом STR-, не удаляя исходные строки.
 * payload: { txIds: ['TX-...'], reason: 'Причина отмены', operator: 'ФИО' }
 */
function stornoJournalTransaction(payload) {
  if (!payload || !Array.isArray(payload.txIds) || payload.txIds.length === 0) {
    return { success: false, error: 'Не выбрана ни одна транзакция для сторнирования' };
  }

  const ss = getWmsSpreadsheet_();
  if (!ss) return { success: false, error: 'Не удалось подключиться к таблице WMS' };
  const journalSheet = ss.getSheetByName('Журнал движений');
  if (!journalSheet || journalSheet.getLastRow() < 2) {
    return { success: false, error: 'Лист «Журнал движений» пуст или не найден' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) {
    return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  }

  try {
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const now = new Date();
    const operatorName = String(payload.operator || 'Кладовщик').trim();
    const reason = String(payload.reason || '').trim();
    if (!reason) {
      return { success: false, error: 'Укажите причину сторнирования' };
    }

    const targetTxIds = Array.from(new Set(
      payload.txIds.map(function(id) { return String(id || '').trim(); }).filter(Boolean)
    ));

    for (let t = 0; t < targetTxIds.length; t++) {
      if (targetTxIds[t].toUpperCase().startsWith('STR-')) {
        return { success: false, error: 'Нельзя сторнировать уже выполненную операцию сторно (' + targetTxIds[t] + ')' };
      }
    }

    const targetTxSet = new Set(targetTxIds);
    const lastRow = journalSheet.getLastRow();
    const jData = journalSheet.getRange(2, 1, lastRow - 1, 8).getValues();

    const matchedRows = [];
    const alreadyStornedSet = new Set();

    for (let i = 0; i < jData.length; i++) {
      const note = String(jData[i][4] || '').trim();
      const txId = String(jData[i][7] || '').trim();

      // Проверяем, не была ли какая-то из выбранных транзакций уже сторнирована ранее
      if (note.indexOf('Сторно [') !== -1) {
        const stMatch = note.match(/Сторно \[([^\]]+)\]/i);
        if (stMatch && targetTxSet.has(stMatch[1].trim())) {
          alreadyStornedSet.add(stMatch[1].trim());
        }
      }

      if (txId && targetTxSet.has(txId)) {
        matchedRows.push({
          sku: String(jData[i][1] || '').trim(),
          opType: String(jData[i][2] || '').trim(),
          qty: Number(jData[i][3]) || 0,
          note: note,
          prodType: String(jData[i][5] || 'готовая продукция').trim(),
          wh: String(jData[i][6] || 'Центральный склад').trim(),
          txId: txId
        });
      }
    }

    if (alreadyStornedSet.size > 0) {
      return {
        success: false,
        error: 'Транзакция уже была сторнирована ранее: ' + Array.from(alreadyStornedSet).join(', ')
      };
    }

    if (matchedRows.length === 0) {
      return { success: false, error: 'Выбранные транзакции не найдены в «Журнале движений»' };
    }

    const invertOpType = function(op) {
      const lower = String(op || '').trim().toLowerCase();
      if (lower === 'приход') return 'Списание';
      if (lower === 'списание') return 'Приход';
      if (lower === 'комплектация') return 'Комплектация (расход)';
      if (lower === 'комплектация (расход)') return 'Комплектация';
      if (lower === 'перемещение (приход)') return 'Перемещение (расход)';
      if (lower === 'перемещение (расход)') return 'Перемещение (приход)';
      if (lower === 'возврат') return 'Списание';
      if (lower.includes('расход') || lower.includes('списание') || lower.includes('отгруз')) return 'Приход';
      return 'Списание';
    };

    const getOpSign = function(op) {
      const lower = String(op || '').trim().toLowerCase();
      if (lower.includes('расход') || lower.includes('списание') || lower.includes('отгруз')) return -1;
      if (lower.includes('приход') || lower === 'комплектация' || lower.includes('возврат')) return 1;
      return -1;
    };

    // Считаем суммарную дельту по каждой паре (sku | wh) для точной проверки остатков
    const stockMap = (typeof getStockMap === 'function') ? getStockMap() : {};
    const getStockVal = function(sku, wh) {
      if (!stockMap[sku]) return 0;
      if (wh === 'Склад FBS') return stockMap[sku]['Склад FBS'] || 0;
      if (wh === 'Центральный склад') return stockMap[sku]['Центральный склад'] || 0;
      if (wh === 'Изолятор брака') return stockMap[sku]['Изолятор брака'] || 0;
      return stockMap[sku][wh] || 0;
    };

    const netDeltaMap = {}; // "sku|||wh" -> delta
    const rowsToInsert = [];
    let touchesFbsQr = false;

    const strIdMap = {};
    targetTxIds.forEach(function(origId, idx) {
      const d = new Date(now.getTime() + idx * 1000);
      const rand = Math.floor(1000 + Math.random() * 9000);
      strIdMap[origId] = {
        strId: 'STR-' + Utilities.formatDate(d, tz, 'yyMMddHHmmss') + '-' + rand,
        dateFormatted: Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm:ss')
      };
    });

    matchedRows.forEach(function(r) {
      if (!r.sku || r.qty <= 0) return;
      if (/WB-GI-[\w-]+/i.test(r.note)) {
        touchesFbsQr = true;
      }

      const newOpType = invertOpType(r.opType);
      const sign = getOpSign(newOpType);
      const deltaKey = r.sku + '|||' + r.wh;
      netDeltaMap[deltaKey] = (netDeltaMap[deltaKey] || 0) + (sign * r.qty);

      const meta = strIdMap[r.txId];
      const stornoNote = 'Сторно [' + r.txId + ']. Причина: ' + reason + '. Кладовщик: ' + operatorName;

      rowsToInsert.push([
        meta.dateFormatted,
        r.sku,
        newOpType,
        r.qty,
        stornoNote,
        r.prodType,
        r.wh,
        meta.strId
      ]);
    });

    // Проверяем, не уйдёт ли какой-либо склад в минус после проведения сторно
    const deficitErrors = [];
    Object.keys(netDeltaMap).forEach(function(key) {
      const delta = netDeltaMap[key];
      if (delta >= 0) return;
      const parts = key.split('|||');
      const sku = parts[0];
      const wh = parts[1];
      const avail = getStockVal(sku, wh);
      if (avail + delta < 0) {
        deficitErrors.push('• «' + sku + '» на «' + wh + '»: требуется списать ' + Math.abs(delta) + ' шт., доступно ' + avail + ' шт.');
      }
    });

    if (deficitErrors.length > 0) {
      return {
        success: false,
        error: 'Сторно невозможно — недостаточно остатков для отмены прихода:\n\n' + deficitErrors.join('\n')
      };
    }

    appendJournalRowsChronologically_(journalSheet, rowsToInsert, tz);

    if (touchesFbsQr && typeof CACHE_KEY_WRITTEN_OFF_QRS !== 'undefined') {
      try { CacheService.getScriptCache().remove(CACHE_KEY_WRITTEN_OFF_QRS); } catch (e) {}
    }

    return {
      success: true,
      stornedTxCount: targetTxIds.length,
      insertedRowsCount: rowsToInsert.length
    };
  } catch (err) {
    console.error('stornoJournalTransaction error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}