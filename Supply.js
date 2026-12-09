/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: Supply.gs
 * ВЕРСИЯ: v2.0.0 (SCM / MRP II: Production Rate, Truck Batch, Horizon & Lookahead)
 * РОЛЬ: Серверный модуль снабжения (ОМТО):
 *       - Поддержка горизонтов планирования (7 / 14 / 30 дн.) + Окно предвидения
 *       - Динамический прогноз спроса ГП (WMA 7дн/30дн + тренд + WB Воронка + прямые)
 *       - Учет тех. потерь (Scrap %), скорости наработки поставщика и партии вывоза авто
 *       - Дифференцированный уровень сервиса по ABC (A: 98%, B: 95%, C: 90%)
 *       - Расчет дедлайнов «Заказать до...», паллет и количества машин
 * ============================================================================
 */

const SUPPLY_DEFAULTS = {
  LEAD_TIME_DAYS: 7,     // Срок поставки по умолчанию (если не задан в Параметрах снабжения)
  HORIZON_DAYS: 14,      // Горизонт планирования по умолчанию
  Z_BY_ABC: {
    'A': 2.05,           // 98% уровень сервиса (ключевые позиции)
    'B': 1.65,           // 95% уровень сервиса
    'C': 1.28            // 90% уровень сервиса
  }
};

/**
 * Основной метод аналитики снабжения для вкладки «Снабжение» и интеграции с «Склад и аналитика»
 * Поддерживает передачу объекта { dateStartStr, dateEndStr }, числа дней или вызов без параметров (14 дн.)
 */
function getSupplyDashboardData(params) {
  try {
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const now = new Date();
    const todayNoon = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12, 0, 0);
    const todayIso = normalizeDateStr_(todayNoon, tz);

    let H = SUPPLY_DEFAULTS.HORIZON_DAYS;
    let dateStartStr = todayIso;
    let dateEndStr = '';
    let horizonEndIso = '';

    if (params && typeof params === 'object' && params.dateStartStr && params.dateEndStr) {
      dateStartStr = String(params.dateStartStr).trim();
      dateEndStr = String(params.dateEndStr).trim();
      const d1 = new Date(dateStartStr + 'T12:00:00');
      const d2 = new Date(dateEndStr + 'T12:00:00');
      if (!isNaN(d1.getTime()) && !isNaN(d2.getTime()) && d2 >= d1) {
        H = Math.max(1, Math.round((d2.getTime() - d1.getTime()) / 86400000) + 1);
      }
      horizonEndIso = (dateEndStr >= todayIso) ? dateEndStr : todayIso;
    } else {
      if (typeof params === 'number' && params > 0) {
        H = Math.round(params);
      }
      dateEndStr = normalizeDateStr_(new Date(todayNoon.getTime() + (H - 1) * 86400000), tz);
      horizonEndIso = dateEndStr;
    }

    const cache = CacheService.getScriptCache();
    const dataVer = getWmsDataVersion_();
    const cacheKey = 'WMS_SUPPLY_DASH_V' + dataVer + '_' + dateStartStr + '_' + dateEndStr;
    const cachedJson = (typeof cacheChunkGet_ === 'function') ? cacheChunkGet_(cache, cacheKey) : cache.get(cacheKey);
    if (cachedJson) {
      try { return JSON.parse(cachedJson); } catch (e) {}
    }

    const ss = getWmsSpreadsheet_();
    const rawCatalog = getCachedCatalog_();
    const catalogMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      catalogMap[rawCatalog[i].sku] = rawCatalog[i];
    }
    const supplyParamsMap = getCachedSupplyParams_();
    const cachedBom = getCachedBomMap_();
    const cachedSets = getCachedSetsMap_();
    const stockMap = getStockMap();

    // -------------------------------------------------------------------------
    // 1. ЕДИНЫЙ ДИНАМИЧЕСКИЙ ПРОГНОЗ СПРОСА ПО ГП (WMA 7/23 дн. + тренд WB)
    // -------------------------------------------------------------------------
    const fgForecastMap = getFgDynamicForecastMap_();

    // -------------------------------------------------------------------------
    // 2. ПРЯМЫЕ ОТГРУЗКИ: РАЗДЕЛЕНИЕ НА «В ГОРИЗОНТЕ H» И «ПОСЛЕ ГОРИЗОНТА»
    // -------------------------------------------------------------------------
    const directSheet = ss.getSheetByName('График прямых отгрузок ') || ss.getSheetByName('График прямых отгрузок');
    const directInHorizonByFg = {};    // fgSku -> qty inside H
    const directFutureEventsByFg = {}; // fgSku -> [{ dateIso, qty }] (after H)
    const directInAgg = {};
    const directAllEvents = [];

    if (directSheet && directSheet.getLastRow() >= 2) {
      const dRows = directSheet.getRange(2, 1, directSheet.getLastRow() - 1, 9).getValues();
      for (let i = 0; i < dRows.length; i++) {
        const planIso = normalizeDateStr_(dRows[i][1], tz);
        const sku = String(dRows[i][4] || '').trim();
        const qty = Number(dRows[i][5]) || 0;
        const fact = dRows[i][8];
        if (!sku || qty <= 0 || fact) continue;

        if (!planIso || planIso <= horizonEndIso) {
          directInAgg[sku] = (directInAgg[sku] || 0) + qty;
        } else {
          directAllEvents.push({ fgSku: sku, dateIso: planIso, qty: qty });
        }
      }
    }

    // Вычитаем свободный остаток ГП на ЦС сначала из ближайших отгрузок, затем из будущих
    const remainingFgCs = {};
    const allDirectFgs = new Set([...Object.keys(directInAgg), ...directAllEvents.map(function(e) { return e.fgSku; })]);
    allDirectFgs.forEach(function(fgSku) {
      const csFg = (stockMap[fgSku] && stockMap[fgSku].cs) ? Math.max(0, stockMap[fgSku].cs) : 0;
      const inQty = directInAgg[fgSku] || 0;
      if (inQty > 0) {
        const usedFromCs = Math.min(csFg, inQty);
        const shortage = inQty - usedFromCs;
        if (shortage > 0) directInHorizonByFg[fgSku] = shortage;
        remainingFgCs[fgSku] = csFg - usedFromCs;
      } else {
        remainingFgCs[fgSku] = csFg;
      }
    });

    directAllEvents.sort(function(a, b) { return a.dateIso.localeCompare(b.dateIso); });
    directAllEvents.forEach(function(ev) {
      const avail = remainingFgCs[ev.fgSku] || 0;
      const used = Math.min(avail, ev.qty);
      remainingFgCs[ev.fgSku] = avail - used;
      const shortage = ev.qty - used;
      if (shortage > 0) {
        if (!directFutureEventsByFg[ev.fgSku]) directFutureEventsByFg[ev.fgSku] = [];
        directFutureEventsByFg[ev.fgSku].push({ dateIso: ev.dateIso, qty: shortage });
      }
    });

    // -------------------------------------------------------------------------
    // 3. КАСКАДНЫЙ РАЗВОРОТ В МАТЕРИАЛЫ BOM
    // -------------------------------------------------------------------------
    const matDemandMap = {};
    const ensureMat = function(matSku) {
      if (!matDemandMap[matSku]) {
        matDemandMap[matSku] = { dailyRate: 0, varianceSum: 0, directReserve: 0, futureEvents: [], usedInFg: [] };
      }
    };
    const addMaterialFbsAndReserve = function(matSku, norm, fgDaily, fgSigma, fgDirectInH, fgSku) {
      if (!matSku || matSku === '-' || norm <= 0) return;
      ensureMat(matSku);
      matDemandMap[matSku].dailyRate += (fgDaily * norm);
      matDemandMap[matSku].varianceSum += Math.pow(fgSigma * norm, 2);
      matDemandMap[matSku].directReserve += (fgDirectInH * norm);
      if (fgSku && !matDemandMap[matSku].usedInFg.includes(fgSku)) {
        matDemandMap[matSku].usedInFg.push(fgSku);
      }
    };
    const addMaterialFutureEvent = function(matSku, norm, dateIso, fgQty) {

      if (!matSku || matSku === '-' || norm <= 0 || fgQty <= 0) return;
      ensureMat(matSku);
      matDemandMap[matSku].futureEvents.push({ dateIso: dateIso, qty: fgQty * norm });
    };

    const allFgSkus = new Set([
      ...Object.keys(fgForecastMap),
      ...Object.keys(directInHorizonByFg),
      ...Object.keys(directFutureEventsByFg)
    ]);

    allFgSkus.forEach(function(fgSku) {
      const f = fgForecastMap[fgSku] || { dailyForecast: 0, sigmaDaily: 0 };
      const dInH = directInHorizonByFg[fgSku] || 0;
      const fEvents = directFutureEventsByFg[fgSku] || [];

      if (cachedSets[fgSku]) {
        cachedSets[fgSku].forEach(function(sub) {
          const bComp = cachedBom[sub.component];
          if (bComp && bComp.components) {
            bComp.components.forEach(function(c) {
              if (c.isIndividualBox) return;
              const effNorm = c.norm * sub.norm;
              if (f.dailyForecast > 0 || dInH > 0) {
                addMaterialFbsAndReserve(c.name, effNorm, f.dailyForecast, f.sigmaDaily, dInH, fgSku);
              }
              fEvents.forEach(function(ev) { addMaterialFutureEvent(c.name, effNorm, ev.dateIso, ev.qty); });
            });
          }
        });
      }

      if (cachedBom[fgSku] && cachedBom[fgSku].components) {
        cachedBom[fgSku].components.forEach(function(c) {
          if (f.dailyForecast > 0 || dInH > 0) {
            addMaterialFbsAndReserve(c.name, c.norm, f.dailyForecast, f.sigmaDaily, dInH, fgSku);
          }
          fEvents.forEach(function(ev) { addMaterialFutureEvent(c.name, c.norm, ev.dateIso, ev.qty); });
        });
      }
    });

    // -------------------------------------------------------------------------
    // 4. ЧТЕНИЕ ЗАКАЗОВ ПОСТАВЩИКАМ («В пути»)
    // -------------------------------------------------------------------------
    const poSheet = ss.getSheetByName('Заказы поставщикам');
    const inTransitBySku = {};
    const ordersList = [];
    if (poSheet && poSheet.getLastRow() >= 2) {
      const pData = poSheet.getRange(2, 1, poSheet.getLastRow() - 1, 8).getValues();
      for (let i = 0; i < pData.length; i++) {
        const r = pData[i];
        const orderId = String(r[0] || '').trim();
        if (!orderId) continue;
        const orderDateIso = normalizeDateStr_(r[1], tz);
        const supplier = String(r[2] || '').trim();
        const sku = String(r[3] || '').trim();
        const qty = Number(r[4]) || 0;
        const planDateIso = normalizeDateStr_(r[5], tz);
        const status = String(r[6] || 'В пути').trim();
        const note = String(r[7] || '').trim();

        if (status === 'В пути' && sku && qty > 0) {
          inTransitBySku[sku] = (inTransitBySku[sku] || 0) + qty;
        }
        ordersList.push({
          rowIdx: i + 2,
          orderId: orderId,
          orderDateRu: orderDateIso ? formatDateRu_(orderDateIso, tz) : '—',
          orderDateIso: orderDateIso,
          supplier: supplier || '—',
          sku: sku,
          name: catalogMap[sku] ? catalogMap[sku].name : sku,
          qty: qty,
          planDateRu: planDateIso ? formatDateRu_(planDateIso, tz) : '—',
          planDateIso: planDateIso,
          status: status,
          note: note
        });
      }
    }
    ordersList.reverse();

    // -------------------------------------------------------------------------
    // 5. ПЕРВЫЙ ПРОХОД: КЛАССИФИКАЦИЯ ABC / XYZ (ДЛЯ ДИФФЕРЕНЦИАЦИИ СЕРВИСА)
    // -------------------------------------------------------------------------
    const allMatSkus = new Set([...Object.keys(supplyParamsMap), ...Object.keys(matDemandMap)]);
    const rawMats = [];
    let totalMonthlySpend = 0;

    allMatSkus.forEach(function(sku) {
      const catMeta = catalogMap[sku] || {};
      const prodType = String(catMeta.prodType || '').toLowerCase();
      if (prodType === 'готовая продукция' || prodType === 'гп' || prodType.includes('набор')) return;

      const sp = supplyParamsMap[sku] || {
        sku: sku, supplier: '', leadTime: 0, moq: 0, step: 1,
        safetyStockManual: null, palletQty: 0, price: 0,
        prodRatePerDay: 0, truckBatchQty: 0, scrapPct: 0
      };
      const demand = matDemandMap[sku] || { dailyRate: 0, varianceSum: 0, directReserve: 0, futureEvents: [], usedInFg: [] };

      const scrapMult = 1 + (sp.scrapPct / 100);
      const dailyRate = Math.round(demand.dailyRate * scrapMult * 100) / 100;
      const sigmaMat = Math.sqrt(demand.varianceSum) * scrapMult;

      const monthlyValue = dailyRate * 30 * (sp.price > 0 ? sp.price : 1);
      totalMonthlySpend += monthlyValue;

      const cvMat = dailyRate > 0 ? (sigmaMat / dailyRate) : 0;
      let xyzClass = 'Z';
      if (dailyRate <= 0) xyzClass = 'Z';
      else if (cvMat <= 0.25) xyzClass = 'X';
      else if (cvMat <= 0.65) xyzClass = 'Y';

      rawMats.push({
        sku: sku, catMeta: catMeta, sp: sp, demand: demand,
        scrapMult: scrapMult, dailyRate: dailyRate, sigmaMat: sigmaMat,
        monthlyValue: monthlyValue, xyzClass: xyzClass, abcClass: 'C'
      });
    });

    rawMats.sort(function(a, b) { return b.monthlyValue - a.monthlyValue; });
    let cumVal = 0;
    rawMats.forEach(function(m) {
      cumVal += m.monthlyValue;
      const pct = totalMonthlySpend > 0 ? (cumVal / totalMonthlySpend) : 1;
      if (pct <= 0.80) m.abcClass = 'A';
      else if (pct <= 0.95) m.abcClass = 'B';
      else m.abcClass = 'C';
    });

    // -------------------------------------------------------------------------
    // 6. ВТОРОЙ ПРОХОД: ПОЛНЫЙ РАСЧЕТ SCM (SS, ROP, ПРОИЗВ. ЦИКЛ, ОКНО ПРЕДВИДЕНИЯ, АВТО)
    // -------------------------------------------------------------------------
    const materialItems = [];
    const daysBetween = function(iso1, iso2) {
      const d1 = new Date(iso1 + 'T12:00:00');
      const d2 = new Date(iso2 + 'T12:00:00');
      return Math.round((d2.getTime() - d1.getTime()) / 86400000);
    };

    rawMats.forEach(function(m) {
      const sku = m.sku;
      const sp = m.sp;
      const dailyRate = m.dailyRate;
      const sigmaMat = m.sigmaMat;
      const scrapMult = m.scrapMult;

      const baseLt = sp.leadTime > 0 ? sp.leadTime : SUPPLY_DEFAULTS.LEAD_TIME_DAYS;
      const prodRate = sp.prodRatePerDay || 0;
      const truckBatch = sp.truckBatchQty || 0;

      // Оценка первой партии для расчета времени наработки (если задана скорость наработки)
      const refFirstBatch = truckBatch > 0 ? truckBatch : (sp.moq > 0 ? sp.moq : (dailyRate * H));
      const prodDaysFirst = (prodRate > 0 && refFirstBatch > 0) ? Math.ceil(refFirstBatch / prodRate) : 0;
      const effectiveLt = baseLt + prodDaysFirst;

      const csStock = (stockMap[sku] && stockMap[sku].cs !== undefined) ? stockMap[sku].cs : 0;
      const inTransit = inTransitBySku[sku] || 0;
      const directRes = Math.round(m.demand.directReserve * scrapMult);
      const invPosition = csStock + inTransit - directRes;

      // Дифференцированный страховой запас (Z зависит от ABC-класса)
      const zScore = SUPPLY_DEFAULTS.Z_BY_ABC[m.abcClass] || 1.65;
      let safetyStock = 0;
      if (sp.safetyStockManual !== null) {
        safetyStock = Math.round(sp.safetyStockManual);
      } else if (dailyRate > 0) {
        const dynamicSs = zScore * sigmaMat * Math.sqrt(effectiveLt);
        const minDaysSs = dailyRate * (m.abcClass === 'A' ? 4 : 2);
        safetyStock = Math.ceil(Math.max(dynamicSs, minDaysSs));
      }

      // Точка заказа ROP
      const rop = Math.ceil((dailyRate * effectiveLt) + safetyStock);

      // Запас в днях (на текущем ЦС сверх прямого резерва)
      const freeCs = Math.max(0, csStock - directRes);
      const daysCover = (dailyRate > 0) ? Math.round(freeCs / dailyRate) : (freeCs > 0 ? 999 : 0);

      // Расчет «Окна предвидения» для прямых отгрузок, лежащих ЗА горизонтом H
      let lookaheadAlert = null;
      let lookaheadNeed = 0;
      if (m.demand.futureEvents.length > 0) {
        const sortedEvents = m.demand.futureEvents.slice().sort(function(a, b) {
          return a.dateIso.localeCompare(b.dateIso);
        });
        let cumFutureQty = 0;
        for (let eIdx = 0; eIdx < sortedEvents.length; eIdx++) {
          const ev = sortedEvents[eIdx];
          const daysUntilShip = daysBetween(todayIso, ev.dateIso);
          cumFutureQty += Math.round(ev.qty * scrapMult);

          const projFbsSpend = Math.round(dailyRate * daysUntilShip);
          const projFreeAtDate = (csStock + inTransit - directRes) - projFbsSpend;
          const shortageAtDate = Math.max(0, cumFutureQty - Math.max(0, projFreeAtDate));

          if (shortageAtDate > 0) {
            const fullProdDays = (prodRate > 0) ? Math.ceil(shortageAtDate / prodRate) : 0;
            const totalNeedDays = baseLt + fullProdDays + 1;
            const lookaheadWindow = H + totalNeedDays + 14;
            if (daysUntilShip <= lookaheadWindow) {
              const daysLeftToOrder = daysUntilShip - totalNeedDays;
              const orderDeadlineDate = new Date(todayNoon.getTime() + daysLeftToOrder * 86400000);
              const deadlineRu = formatDateRu_(normalizeDateStr_(orderDeadlineDate, tz), tz);

              if (!lookaheadAlert) {
                lookaheadAlert = {
                  shipDateRu: formatDateRu_(ev.dateIso, tz),
                  daysUntilShip: daysUntilShip,
                  qty: Math.round(ev.qty * scrapMult),
                  daysLeftToOrder: daysLeftToOrder,
                  deadlineRu: deadlineRu
                };
              }
              if (daysLeftToOrder <= 3) {
                lookaheadNeed = Math.max(lookaheadNeed, shortageAtDate);
              }
            }
          }
        }
      }

      // Расчет рекомендуемой партии заказа под выбранный Горизонт H
      const targetStock = Math.ceil((dailyRate * (effectiveLt + H)) + safetyStock);
      let rawNeed = Math.max(0, targetStock - invPosition) + lookaheadNeed;
      let recOrderQty = 0;
      const isBelowRop = (invPosition <= rop && (dailyRate > 0 || directRes > csStock + inTransit));
      const isLookaheadUrgent = (lookaheadNeed > 0);

      if (isBelowRop || isLookaheadUrgent) {
        if (rawNeed <= 0) rawNeed = Math.max(1, rop - invPosition);
        const step = sp.step > 0 ? sp.step : 1;
        const moq = sp.moq > 0 ? sp.moq : 0;
        const afterMoq = Math.max(rawNeed, moq);
        recOrderQty = Math.ceil(afterMoq / step) * step;
      }

      const orderProdDays = (prodRate > 0 && recOrderQty > 0) ? Math.ceil(recOrderQty / prodRate) : prodDaysFirst;
      const trucksCount = (truckBatch > 0 && recOrderQty > 0) ? Math.round((recOrderQty / truckBatch) * 10) / 10 : 0;
      const palletsCount = (sp.palletQty > 0 && recOrderQty > 0) ? Math.round((recOrderQty / sp.palletQty) * 10) / 10 : 0;

      let orderByLabel = '—';
      let orderByUrgency = 'ok';
      if (invPosition <= safetyStock && (dailyRate > 0 || directRes > 0)) {
        orderByLabel = 'СРОЧНО';
        orderByUrgency = 'critical';
      } else if (invPosition <= rop && (dailyRate > 0 || directRes > 0)) {
        orderByLabel = 'Сегодня';
        orderByUrgency = 'order';
      } else if (lookaheadAlert && lookaheadAlert.daysLeftToOrder <= 3) {
        orderByLabel = lookaheadAlert.daysLeftToOrder <= 0 ? 'СРОЧНО' : ('до ' + lookaheadAlert.deadlineRu);
        orderByUrgency = lookaheadAlert.daysLeftToOrder <= 0 ? 'critical' : 'order';
      } else if (dailyRate > 0) {
        const daysUntilRop = Math.floor((invPosition - rop) / dailyRate);
        if (daysUntilRop <= 30) {
          const dtRop = new Date(todayNoon.getTime() + daysUntilRop * 86400000);
          orderByLabel = 'до ' + formatDateRu_(normalizeDateStr_(dtRop, tz), tz);
        }
      }

      let status = 'ok';
      let statusLabel = 'В норме';
      if (orderByUrgency === 'critical') {
        status = 'critical';
        statusLabel = 'Критично';
      } else if (orderByUrgency === 'order') {
        status = 'order';
        statusLabel = 'Заказать';
      } else if (dailyRate > 0 && daysCover > 45 && csStock > rop * 2 && !lookaheadAlert) {
        status = 'surplus';
        statusLabel = 'Избыток';
      }

      materialItems.push({
        sku: sku,
        name: m.catMeta.name || sku,
        group: m.catMeta.prodType || 'Комплектующие',
        imgId: m.catMeta.imgId || '',
        supplier: sp.supplier || 'Не задан',
        leadTime: baseLt,
        effectiveLt: effectiveLt,
        orderProdDays: orderProdDays,
        isDefaultLt: sp.leadTime <= 0,
        prodRatePerDay: prodRate,
        truckBatchQty: truckBatch,
        scrapPct: sp.scrapPct,
        moq: sp.moq,
        step: sp.step,
        palletQty: sp.palletQty,
        price: sp.price,
        csStock: csStock,
        inTransit: inTransit,
        directReserve: directRes,
        invPosition: invPosition,
        dailyRate: dailyRate,
        daysCover: daysCover,
        safetyStock: safetyStock,
        rop: rop,
        orderByLabel: orderByLabel,
        lookaheadAlert: lookaheadAlert,
        recOrderQty: recOrderQty,
        recOrderSum: Math.round(recOrderQty * sp.price),
        trucksCount: trucksCount,
        palletsCount: palletsCount,
        status: status,
        statusLabel: statusLabel,
        xyzClass: m.xyzClass,
        abcClass: m.abcClass,
        usedInFg: m.demand.usedInFg
      });
    });

    const statusWeight = { critical: 0, order: 1, ok: 2, surplus: 3 };
    materialItems.sort(function(a, b) {
      const sw = (statusWeight[a.status] || 9) - (statusWeight[b.status] || 9);
      if (sw !== 0) return sw;
      return b.dailyRate - a.dailyRate;
    });

    let criticalCount = 0;
    let toOrderCount = 0;
    let totalOrderBudget = 0;
    let inTransitCount = 0;
    const suppliersSet = new Set();

    materialItems.forEach(function(it) {
      if (it.status === 'critical') criticalCount++;
      if (it.status === 'critical' || it.status === 'order') {
        toOrderCount++;
        totalOrderBudget += it.recOrderSum;
      }
      if (it.inTransit > 0) inTransitCount++;
      if (it.supplier && it.supplier !== 'Не задан') suppliersSet.add(it.supplier);
    });

    const resultPayload = {
      success: true,
      horizonDays: H,
      dateStart: dateStartStr,
      dateEnd: dateEndStr,
      kpi: {
        criticalCount: criticalCount,
        toOrderCount: toOrderCount,
        totalOrderBudget: totalOrderBudget,
        inTransitCount: inTransitCount,
        activeOrdersCount: ordersList.filter(function(o) { return o.status === 'В пути'; }).length
      },
      suppliers: Array.from(suppliersSet).sort(function(a, b) { return a.localeCompare(b, 'ru'); }),
      items: materialItems,
      orders: ordersList
    };

    try {
      const serialized = JSON.stringify(resultPayload);
      if (typeof cacheChunkPut_ === 'function') cacheChunkPut_(cache, cacheKey, serialized, 900);
      else cache.put(cacheKey, serialized, 900);
    } catch (e) {}

    return resultPayload;
  } catch (err) {
    console.error('getSupplyDashboardData error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

/**
 * Создание пакета заказов поставщикам на лист «Заказы поставщикам» (статус «В пути»)
 * Учитывает постоянный Lead Time + время наработки партии у производителя
 */
function createSupplierOrderBatch(payload) {
  if (!payload || !Array.isArray(payload.items) || payload.items.length === 0) {
    return { success: false, error: 'Корзина заказа поставщикам пуста' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) {
    return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  }

  try {
    const ss = getWmsSpreadsheet_();
    const sheet = ss.getSheetByName('Заказы поставщикам');
    if (!sheet) throw new Error('Лист «Заказы поставщикам» не найден');

    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const now = new Date();
    const orderDate = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 12, 0, 0);
    const note = String(payload.note || '').trim();
    const rowsToInsert = [];

    payload.items.forEach(function(it, idx) {
      const sku = String(it.sku || '').trim();
      const qty = Number(it.qty) || 0;
      const supplier = String(it.supplier || 'Не задан').trim();
      const baseLt = Math.max(1, Number(it.leadTime) || SUPPLY_DEFAULTS.LEAD_TIME_DAYS);
      const prodRate = Number(it.prodRatePerDay) || 0;
      const truckBatch = Number(it.truckBatchQty) || 0;
      // Если есть дробный вывоз авто — ориентируемся на готовность первой машины, иначе всей партии
      const firstBatchQty = (truckBatch > 0 && truckBatch < qty) ? truckBatch : qty;
      const prodDays = (prodRate > 0) ? Math.ceil(firstBatchQty / prodRate) : 0;

      if (!sku || qty <= 0) return;

      const planDate = new Date(orderDate.getTime() + (baseLt + prodDays) * 86400000);
      const poId = 'PO-' + Utilities.formatDate(now, tz, 'yyMMddHHmm') + '-' + (idx + 1) + Math.floor(10 + Math.random() * 89);

      rowsToInsert.push([
        poId,
        orderDate,
        supplier,
        sku,
        qty,
        planDate,
        'В пути',
        note
      ]);
    });

    if (rowsToInsert.length === 0) {
      return { success: false, error: 'Нет корректных позиций для заказа' };
    }

    const startRow = Math.max(sheet.getLastRow() + 1, 2);
    sheet.getRange(startRow, 1, rowsToInsert.length, 8).setValues(rowsToInsert);
    sheet.getRange(startRow, 2, rowsToInsert.length, 1).setNumberFormat('dd.MM.yyyy');
    sheet.getRange(startRow, 5, rowsToInsert.length, 1).setNumberFormat('#,##0.##');
    sheet.getRange(startRow, 6, rowsToInsert.length, 1).setNumberFormat('dd.MM.yyyy');

    SpreadsheetApp.flush();
    invalidateDashboardCache();

    return {
      success: true,
      insertedCount: rowsToInsert.length
    };
  } catch (err) {
    console.error('createSupplierOrderBatch error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Обновление статуса заказа поставщику («Принято» / «Отменено»)
 */
function updateSupplierOrderStatus(orderId, newStatus) {
  if (!orderId || !newStatus) return { success: false, error: 'Не указан ID заказа или статус' };

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) {
    return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  }

  try {
    const ss = getWmsSpreadsheet_();
    const sheet = ss.getSheetByName('Заказы поставщикам');
    if (!sheet || sheet.getLastRow() < 2) throw new Error('Заказ не найден');

    const ids = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    let targetRow = -1;
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0] || '').trim() === String(orderId).trim()) {
        targetRow = i + 2;
        break;
      }
    }

    if (targetRow === -1) throw new Error('Заказ ' + orderId + ' не найден');

    sheet.getRange(targetRow, 7).setValue(newStatus);
    SpreadsheetApp.flush();
    invalidateDashboardCache();

    return { success: true };
  } catch (err) {
    console.error('updateSupplierOrderStatus error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}