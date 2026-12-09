/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: ProductionPlanner.gs
 * ВЕРСИЯ: v2.3.0 (Versioned Cache & Unified Core Edition)
 * РОЛЬ: Модуль производственного планирования (MRP): расчет потребности в ГП,
 *       наборах и сырье по BOM через кэшированные справочники и getStockMap().
 *       Генерация 3 видов PDF: Производство, Снабжение (ОМТО), Сводный.
 * ============================================================================
 */

const PLANNER_PDF_STYLE = `
  <style>
    @page { size: A4 portrait; margin: 8mm 10mm 10mm 10mm; }
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; font-size: 8pt; color: #0f172a; line-height: 1.25; margin: 0; padding: 0; }
    .header-box { border-bottom: 2px solid #1e3a8a; padding-bottom: 5px; margin-bottom: 8px; }
    .company-title { font-size: 12pt; font-weight: 800; color: #1e3a8a; text-transform: uppercase; }
    .company-sub { font-size: 7pt; color: #64748b; margin-top: 1px; }
    .doc-title { text-align: center; font-size: 11pt; font-weight: 800; color: #0f172a; margin: 8px 0 3px 0; text-transform: uppercase; }
    .doc-subtitle { text-align: center; font-size: 8pt; color: #475569; margin-bottom: 10px; }
    .sec-title { font-size: 8.5pt; font-weight: 800; color: #1e3a8a; margin: 10px 0 4px 0; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; }
    table { width: 100%; border-collapse: collapse; font-size: 7.5pt; margin-bottom: 8px; }
    th { background: #1e3a8a; color: #ffffff; padding: 4px 6px; text-align: left; border: 1px solid #cbd5e1; font-size: 7.5pt; font-weight: 700; }
    td { padding: 4px 6px; border: 1px solid #e2e8f0; vertical-align: middle; }
    tr:nth-child(even) td { background: #f8fafc; }
    .total-row td { background: #eff6ff !important; font-weight: 800; border-top: 1.5px solid #1e3a8a; }
    .badge-def { color: #b91c1c; font-weight: bold; }
    .sign-box { margin-top: 25px; display: table; width: 100%; }
    .sign-col { display: table-cell; width: 48%; vertical-align: top; font-size: 8pt; }
    .sign-line { border-bottom: 1px solid #475569; margin-top: 25px; width: 85%; }
  </style>
`;

/**
 * Сбор и расчет данных потребности для ProductionPlannerDialog и Dashboard
 */
function getDemandCalculationData(dateStartStr, dateEndStr) {
  try {
    const ss = getWmsSpreadsheet_();
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const dStart = new Date(dateStartStr + 'T00:00:00');
    const dEnd = new Date(dateEndStr + 'T23:59:59');
    const daysCount = Math.max(1, Math.round((dEnd - dStart) / (1000 * 60 * 60 * 24)) + 1);

    const cache = CacheService.getScriptCache();
    const dataVer = (typeof getWmsDataVersion_ === 'function') ? getWmsDataVersion_() : '1';
    const cacheKey = 'WMS_PLANNER_CACHE_V' + dataVer + '_' + dateStartStr + '_' + dateEndStr;
    const cachedJson = cache.get(cacheKey);
    if (cachedJson) {
      try {
        return JSON.parse(cachedJson);
      } catch (e) {}
    }

    const rawCatalog = getCachedCatalog_();
    const catalogMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      const c = rawCatalog[i];
      catalogMap[c.sku] = {
        name: c.name || c.sku,
        category: String(c.category || '').trim().toLowerCase(),
        kind: c.kind || '',
        volume: c.volume || '',
        brand: c.brand || ''
      };
    }

    const rawSets = getCachedSetsMap_();
    const setsMap = {};
    Object.keys(rawSets).forEach(setSku => {
      setsMap[setSku] = rawSets[setSku].map(s => ({ compSku: s.component, norm: s.norm }));
    });

    const rawBom = getCachedBomMap_();
    const bomCategoryLabels = {
      'сырье': 'Сырье (ПФ)',
      'тара': 'Тара',
      'комплектующие': 'Крышки / Дозаторы',
      'этикетка (лицо)': 'Этикетки (лицо)',
      'этикетка (оборот)': 'Этикетки (оборот)',
      'инд. короб': 'Индивидуальный короб',
      'гофротара': 'Транспортный короб'
    };
    const bomMap = {};
    Object.keys(rawBom).forEach(sku => {
      const isKit = !!setsMap[sku];
      const comps = rawBom[sku].components || [];
      bomMap[sku] = comps.map(c => ({
        name: c.name,
        norm: c.norm,
        category: (c.type === 'инд. короб' && isKit) ? 'Транспортный короб' : (bomCategoryLabels[c.type] || c.type),
        unit: (c.type === 'сырье') ? 'кг' : 'шт.',
        isIndivBox: (c.type === 'инд. короб' && !isKit)
      }));
    });

    const supplyParamsMap = (typeof getCachedSupplyParams_ === 'function') ? getCachedSupplyParams_() : {};
    const stockMap = getStockMap();

    const hasOwnBom = function(sku) {
      return Boolean(bomMap[sku] && bomMap[sku].length > 0);
    };
    const isExternalSku = function(sku) {
      const sp = supplyParamsMap[sku];
      const supplierLower = (sp && sp.supplier) ? String(sp.supplier).toLowerCase() : '';
      if (supplierLower.includes('агроконтинент')) {
        return true;
      }
      return !setsMap[sku] && !hasOwnBom(sku);
    };

    const directSheet = ss.getSheetByName('График прямых отгрузок ') || ss.getSheetByName('График прямых отгрузок');
    const directOrdersList = [];
    const directAgg = {};
    if (directSheet && directSheet.getLastRow() >= 2) {
      const dRows = directSheet.getRange(2, 1, directSheet.getLastRow() - 1, 9).getValues();
      dRows.forEach(r => {
        const rawDate = r[1];
        const dest = String(r[2] || '').trim();
        const supplyNum = String(r[3] || '').trim();
        const sku = String(r[4] || '').trim();
        const qty = Number(r[5]) || 0;
        const factDate = r[8];

        if (!sku || qty <= 0 || !rawDate || factDate) return;
        const rowDateStr = normalizeDateStr_(rawDate, tz);
        if (!rowDateStr || rowDateStr < dateStartStr || rowDateStr > dateEndStr) return;
        const dateFormatted = formatDateRu_(rowDateStr, tz);
        const itemName = catalogMap[sku] ? catalogMap[sku].name : sku;
        directOrdersList.push({
          dateStr: dateFormatted,
          sku: sku,
          name: itemName,
          destination: dest,
          supplyNumber: supplyNum,
          qty: qty
        });
        if (!directAgg[sku]) {
          directAgg[sku] = { sku: sku, name: itemName, totalOrder: 0, isKit: !!setsMap[sku] };
        }
        directAgg[sku].totalOrder += qty;
      });
    }

    const directSummary = Object.values(directAgg).map(it => {
      const csStock = (stockMap[it.sku] && stockMap[it.sku].cs) ? Math.max(0, stockMap[it.sku].cs) : 0;
      const diff = Math.max(0, it.totalOrder - csStock);
      return {
        sku: it.sku,
        name: it.name,
        isKit: it.isKit,
        isExternal: isExternalSku(it.sku),
        totalOrder: it.totalOrder,
        stockCentral: csStock,
        diffNeeded: diff
      };
    });

    // Единый динамический прогноз спроса по ГП (WMA 7/23 дн. + тренд WB)
    const fgForecastMap = getFgDynamicForecastMap_();
    const fbsList = [];
    Object.keys(fgForecastMap).forEach(sku => {
      const daily = fgForecastMap[sku] ? (fgForecastMap[sku].dailyForecast || 0) : 0;
      if (daily <= 0) return;
      const need = Math.round(daily * daysCount);
      const stockFbs = (stockMap[sku] && stockMap[sku].fbs) ? Math.max(0, stockMap[sku].fbs) : 0;
      const isKit = !!setsMap[sku];
      const diff = Math.max(0, need - stockFbs);
      const daysCover = (daily > 0) ? Math.round(stockFbs / daily) : (stockFbs > 0 ? 999 : 0);
      let status = 'В норме';
      if (diff > 0) status = 'Дефицит';
      else if (daysCover > 25) status = 'Избыток';

      fbsList.push({
        sku: sku,
        name: catalogMap[sku] ? catalogMap[sku].name : sku,
        isKit: isKit,
        isExternal: isExternalSku(sku),
        dailySales: Math.round(daily * 10) / 10,
        needPeriod: need,
        stockFbs: stockFbs,
        daysCover: daysCover,
        status: status,
        diffNeeded: diff
      });
    });

    const allSkus = new Set([...Object.keys(directAgg), ...fbsList.map(f => f.sku)]);
    let totalDemandSum = 0;
    let totalRoundedSum = 0;
    let totalPalletsSum = 0;

    let externalDemandSum = 0;
    let externalShortageSum = 0;
    let externalRoundedSum = 0;
    let externalPalletsSum = 0;

    const totalSummary = [];
    const externalSummary = [];
    const kitsAssemblyList = [];

    allSkus.forEach(sku => {
      const dItem = directSummary.find(d => d.sku === sku);
      const fItem = fbsList.find(f => f.sku === sku);
      const isKit = !!setsMap[sku];
      const isExternal = isExternalSku(sku);

      const dNeed = dItem ? dItem.diffNeeded : 0;
      const fNeed = fItem ? fItem.diffNeeded : 0;
      const totalDemand = (dItem ? dItem.totalOrder : 0) + (fItem ? fItem.needPeriod : 0);
      const shortage = dNeed + fNeed;

      const spPallet = (supplyParamsMap[sku] && supplyParamsMap[sku].palletQty > 0) ? supplyParamsMap[sku].palletQty : 0;
      const palletCapacity = spPallet > 0 ? spPallet : (isKit ? 50 : 100);
      const pallets = (shortage > 0) ? Math.ceil(shortage / palletCapacity) : 0;
      const roundedUnits = pallets * palletCapacity;

      const itemRow = {
        sku: sku,
        name: catalogMap[sku] ? catalogMap[sku].name : sku,
        isKit: isKit,
        isExternal: isExternal,
        supplier: (supplyParamsMap[sku] && supplyParamsMap[sku].supplier) ? supplyParamsMap[sku].supplier : 'ООО «АГРОКОНТИНЕНТ-52»',
        directTotalNeed: dItem ? dItem.totalOrder : 0,
        fbsTotalNeed: fItem ? fItem.needPeriod : 0,
        totalDemand: totalDemand,
        stockCentral: (stockMap[sku] && stockMap[sku].cs) ? stockMap[sku].cs : 0,
        stockFbs: (stockMap[sku] && stockMap[sku].fbs) ? stockMap[sku].fbs : 0,
        shortage: shortage,
        roundedUnits: roundedUnits,
        pallets: pallets
      };

      if (isExternal) {
        externalDemandSum += totalDemand;
        externalShortageSum += shortage;
        externalRoundedSum += roundedUnits;
        externalPalletsSum += pallets;
        externalSummary.push(itemRow);
      } else {
        totalDemandSum += totalDemand;
        totalRoundedSum += roundedUnits;
        totalPalletsSum += pallets;
        totalSummary.push(itemRow);

        if (isKit && shortage > 0) {
          kitsAssemblyList.push({
            kitSku: sku,
            kitName: itemRow.name,
            directNeed: dNeed,
            fbsNeed: fNeed,
            totalNeed: shortage,
            roundedUnits: roundedUnits,
            pallets: pallets,
            components: setsMap[sku].map(c => ({
              compSku: c.compSku,
              compName: catalogMap[c.compSku] ? catalogMap[c.compSku].name : c.compSku,
              norm: c.norm,
              totalNeeded: c.norm * roundedUnits
            }))
          });
        }
      }
    });

    const bomAgg = {};
    totalSummary.forEach(item => {
      if (item.roundedUnits <= 0) return;
      if (setsMap[item.sku]) {
        setsMap[item.sku].forEach(c => {
          const compUnits = c.norm * item.roundedUnits;
          if (bomMap[c.compSku]) {
            bomMap[c.compSku].forEach(b => {
              if (b.isIndivBox) return;
              const key = b.name;
              if (!bomAgg[key]) {
                bomAgg[key] = { name: b.name, category: b.category, unit: b.unit, needed: 0, breakdown: [] };
              }
              const qtyNeeded = b.norm * compUnits;
              bomAgg[key].needed += qtyNeeded;
              bomAgg[key].breakdown.push({ fgSku: item.sku, qty: qtyNeeded });
            });
          }
        });
      }
      if (bomMap[item.sku]) {
        bomMap[item.sku].forEach(b => {
          const key = b.name;
          if (!bomAgg[key]) {
            bomAgg[key] = { name: b.name, category: b.category, unit: b.unit, needed: 0, breakdown: [] };
          }
          const qtyNeeded = b.norm * item.roundedUnits;
          bomAgg[key].needed += qtyNeeded;
          bomAgg[key].breakdown.push({ fgSku: item.sku, qty: qtyNeeded });
        });
      }
    });

    const categoryGroups = {};
    Object.values(bomAgg).forEach(it => {
      const sp = supplyParamsMap[it.name] || {};
      const scrapPct = Number(sp.scrapPct) || 0;
      const withScrap = it.needed * (1 + scrapPct / 100);
      const finalNeeded = (it.unit === 'кг') ? Math.round(withScrap * 100) / 100 : Math.ceil(withScrap);
      const csStock = (stockMap[it.name] && stockMap[it.name].cs) ? Math.max(0, stockMap[it.name].cs) : 0;
      const rawToOrder = Math.max(0, finalNeeded - csStock);
      const toOrder = (it.unit === 'кг') ? Math.round(rawToOrder * 100) / 100 : Math.ceil(rawToOrder);
      it.scrapPct = scrapPct;
      it.needed = finalNeeded;
      it.stockCentral = csStock;
      it.toOrder = toOrder;
      if (!categoryGroups[it.category]) categoryGroups[it.category] = [];
      categoryGroups[it.category].push(it);
    });

    const groupedBomList = Object.keys(categoryGroups).map(cat => ({
      categoryName: cat,
      items: categoryGroups[cat].sort((a, b) => b.toOrder - a.toOrder)
    }));

    const resultPayload = {
      success: true,
      daysCount: daysCount,
      directOrdersList: directOrdersList,
      directSummary: directSummary.sort((a, b) => b.diffNeeded - a.diffNeeded),
      fbsList: fbsList.sort((a, b) => b.diffNeeded - a.diffNeeded),
      externalSummary: externalSummary.sort((a, b) => b.roundedUnits - a.roundedUnits),
      totalSummary: totalSummary.sort((a, b) => b.roundedUnits - a.roundedUnits),
      kitsAssemblyList: kitsAssemblyList,
      groupedBomList: groupedBomList,
      totals: {
        totalDemandSum: totalDemandSum,
        totalRoundedSum: totalRoundedSum,
        totalPalletsSum: totalPalletsSum,
        externalDemandSum: externalDemandSum,
        externalShortageSum: externalShortageSum,
        externalRoundedSum: externalRoundedSum,
        externalPalletsSum: externalPalletsSum
      }
    };

    try {
      cache.put(cacheKey, JSON.stringify(resultPayload), 900);
    } catch (cacheErr) {
      console.warn('Planner cache put warning: ' + cacheErr.message);
    }
    return resultPayload;
  } catch (err) {
    console.error('getDemandCalculationData error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

/**
 * 1. ПРОИЗВОДСТВЕННОЕ ЗАДАНИЕ (Цех розлива и комплектации)
 */
function generateProductionOnlyReportPdf(params) {
  try {
    const data = getDemandCalculationData(params.dateStartStr, params.dateEndStr);
    if (!data.success) throw new Error(data.error);
    const formatRu = n => (Number(n) || 0).toLocaleString('ru-RU');
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy HH:mm');
    const dStartRu = formatDateRu_(params.dateStartStr, tz);
    const dEndRu = formatDateRu_(params.dateEndStr, tz);
    const rawPfGroup = data.groupedBomList.find(g => g.categoryName.includes('Сырье') || g.categoryName.includes('ПФ'));

    const html = `<!DOCTYPE html><html><head><meta charset="utf-8">${PLANNER_PDF_STYLE}</head><body>
      <div class="header-box">
        <div class="company-title">ООО «Альтернатива»</div>
        <div class="company-sub">WMS «Склад» • Производственное сменное задание • Линии розлива и комплектации • ${nowStr}</div>
      </div>
      <div class="doc-title">СМЕННО-СУТОЧНОЕ ЗАДАНИЕ НА ВЫПУСК ГОТОВОЙ ПРОДУКЦИИ</div>
      <div class="doc-subtitle">Горизонт плана: с <b>${dStartRu}</b> по <b>${dEndRu}</b> (${data.daysCount} дн.)</div>
      <div class="sec-title">1. Готовая продукция и наборы к розливу (кратность паллет)</div>
      <table><thead><tr><th style="width:25px; text-align:center;">№</th><th style="width:130px;">Артикул</th><th>Наименование продукции</th><th style="text-align:right; width:75px;">Спрос</th><th style="text-align:right; width:75px;">Дефицит</th><th style="text-align:right; width:85px;">К выпуску, шт.</th><th style="text-align:right; width:65px;">Паллет</th></tr></thead><tbody>
        ${data.totalSummary.filter(it => it.roundedUnits > 0).map((it, idx) => `<tr><td style="text-align:center;">${idx + 1}</td><td style="font-weight:bold; color:#1e3a8a;">${it.sku}</td><td><b>${it.name}</b> ${it.isKit ? '<small style="color:#0284c7;">(Набор)</small>' : ''}</td><td style="text-align:right;">${formatRu(it.totalDemand)}</td><td style="text-align:right; color:#b91c1c; font-weight:bold;">${formatRu(it.shortage)}</td><td style="text-align:right; font-weight:bold;">${formatRu(it.roundedUnits)}</td><td style="text-align:right; font-weight:bold; color:#1e3a8a;">${it.pallets} палл.</td></tr>`).join('')}
        <tr class="total-row"><td colspan="5" style="text-align:right;">ИТОГО К ВЫПУСКУ:</td><td style="text-align:right;">${formatRu(data.totals.totalRoundedSum)} шт.</td><td style="text-align:right;">${data.totals.totalPalletsSum} палл.</td></tr>
      </tbody></table>
      <div class="sec-title">2. Задание участку комплектации наборов (сборка из канистр 5л)</div>
      <table><thead><tr><th style="width:25px; text-align:center;">№</th><th style="width:130px;">Артикул комплекта</th><th>Наименование набора и состав базовых канистр</th><th style="text-align:right; width:85px;">К сборке</th><th style="text-align:right; width:70px;">Паллет</th></tr></thead><tbody>
        ${data.kitsAssemblyList.length === 0 ? '<tr><td colspan="5" style="text-align:center; padding:10px; color:#15803d;">✓ Все наборы обеспечены остатками</td></tr>' : data.kitsAssemblyList.map((k, idx) => `<tr><td style="text-align:center;">${idx + 1}</td><td style="font-weight:bold;">${k.kitSku}</td><td><b>${k.kitName}</b><br><small style="color:#0284c7;">Состав: ${k.components.map(c => `${c.compName} (<b>${c.norm} шт</b>)`).join(' + ')}</small></td><td style="text-align:right; font-weight:bold; color:#b91c1c;">${formatRu(k.roundedUnits)} наб.</td><td style="text-align:right; font-weight:bold;">${k.pallets} палл.</td></tr>`).join('')}
      </tbody></table>
      <div class="sec-title">3. Потребность в полуфабрикатах (варка гелей цехом)</div>
      <table><thead><tr><th style="width:25px; text-align:center;">№</th><th>Полуфабрикат (ПФ)</th><th style="text-align:right; width:90px;">Расход под план, кг</th><th style="text-align:right; width:90px;">Остаток ЦС, кг</th><th style="text-align:right; width:90px;">Дефицит к варке, кг</th></tr></thead><tbody>
        ${(!rawPfGroup || rawPfGroup.items.length === 0) ? '<tr><td colspan="5" style="text-align:center; padding:10px; color:#15803d;">✓ Полуфабрикаты в наличии</td></tr>' : rawPfGroup.items.map((it, idx) => `<tr><td style="text-align:center;">${idx + 1}</td><td><b>${it.name}</b></td><td style="text-align:right; font-weight:bold;">${formatRu(it.needed)} кг</td><td style="text-align:right;">${formatRu(it.stockCentral)} кг</td><td style="text-align:right; color:${it.toOrder > 0 ? '#b91c1c' : '#15803d'}; font-weight:bold;">${formatRu(it.toOrder)} кг</td></tr>`).join('')}
      </tbody></table>
      <div class="sign-box"><div class="sign-col"><div><b>Начальник производства / Технолог:</b></div><div class="sign-line"></div></div><div class="sign-col" style="padding-left: 20px;"><div><b>Мастер смены / Оператор линии:</b></div><div class="sign-line"></div></div></div>
    </body></html>`;

    const fileName = `Задание_Производство_${dStartRu}_${dEndRu}.pdf`;
    const blob = HtmlService.createHtmlOutput(html).getAs('application/pdf').setName(fileName);
    return { success: true, fileName: fileName, base64Pdf: Utilities.base64Encode(blob.getBytes()) };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * 2. ДЕФИЦИТНАЯ ВЕДОМОСТЬ СНАБЖЕНИЯ (ОМТО)
 */
function generateSupplyReportPdf(params) {
  try {
    const data = getDemandCalculationData(params.dateStartStr, params.dateEndStr);
    if (!data.success) throw new Error(data.error);
    const formatRu = n => (Number(n) || 0).toLocaleString('ru-RU');
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy HH:mm');
    const dStartRu = formatDateRu_(params.dateStartStr, tz);
    const dEndRu = formatDateRu_(params.dateEndStr, tz);

    const extDeficit = (data.externalSummary || []).filter(it => it.shortage > 0);
    const extPdfHtml = extDeficit.length === 0 ? '' : `
      <div class="sec-title">Закупка ГП у стороннего производителя (ООО «АГРОКОНТИНЕНТ-52»)</div>
      <table>
        <thead>
          <tr>
            <th style="width:25px; text-align:center;">№</th>
            <th style="width:130px;">Артикул</th>
            <th>Наименование ГП</th>
            <th style="text-align:right; width:75px;">Спрос</th>
            <th style="text-align:right; width:75px;">Дефицит</th>
            <th style="text-align:right; width:85px;">К заказу, шт.</th>
            <th style="text-align:right; width:65px;">Паллет</th>
          </tr>
        </thead>
        <tbody>
          ${extDeficit.map((it, idx) => `
            <tr>
              <td style="text-align:center;">${idx + 1}</td>
              <td style="font-weight:bold; color:#1e3a8a;">${it.sku}</td>
              <td><b>${it.name}</b></td>
              <td style="text-align:right;">${formatRu(it.totalDemand)}</td>
              <td style="text-align:right; color:#b91c1c; font-weight:bold;">${formatRu(it.shortage)}</td>
              <td style="text-align:right; font-weight:800; color:#b91c1c;">${formatRu(it.roundedUnits)}</td>
              <td style="text-align:right; font-weight:bold;">${it.pallets} палл.</td>
            </tr>
          `).join('')}
          <tr class="total-row">
            <td colspan="5" style="text-align:right;">ИТОГО К ЗАКАЗУ ГП:</td>
            <td style="text-align:right;">${formatRu(data.totals.externalRoundedSum)} шт.</td>
            <td style="text-align:right;">${data.totals.externalPalletsSum} палл.</td>
          </tr>
        </tbody>
      </table>
    `;

    const html = `<!DOCTYPE html><html><head><meta charset="utf-8">${PLANNER_PDF_STYLE}</head><body>
      <div class="header-box">
        <div class="company-title">ООО «Альтернатива»</div>
        <div class="company-sub">WMS «Склад» • Отдел материально-технического обеспечения (ОМТО) • ${nowStr}</div>
      </div>
      <div class="doc-title">ДЕФИЦИТНАЯ ВЕДОМОСТЬ СЫРЬЯ, ТАРЫ И УПАКОВКИ К ЗАКАЗУ</div>
      <div class="doc-subtitle">Расчетная потребность под производственный план: с <b>${dStartRu}</b> по <b>${dEndRu}</b> (${data.daysCount} дн.)</div>
      ${extPdfHtml}
      ${data.groupedBomList.map(grp => `
        <div class="sec-title">Категория: ${grp.categoryName}</div>
        <table>
          <thead>
            <tr>
              <th style="width:25px; text-align:center;">№</th>
              <th>Наименование материала / сырья</th>
              <th style="text-align:right; width:95px;">Потребность</th>
              <th style="text-align:right; width:95px;">Остаток ЦС</th>
              <th style="text-align:center; width:80px;">Статус</th>
              <th style="text-align:right; width:95px;">К заказу</th>
            </tr>
          </thead>
          <tbody>
            ${grp.items.map((it, idx) => `
              <tr>
                <td style="text-align:center;">${idx + 1}</td>
                <td><b>${it.name}</b></td>
                <td style="text-align:right; font-weight:bold;">${formatRu(it.needed)} ${it.unit}</td>
                <td style="text-align:right;">${formatRu(it.stockCentral)} ${it.unit}</td>
                <td style="text-align:center; font-weight:bold; color:${it.toOrder > 0 ? '#b91c1c' : '#15803d'};">${it.toOrder > 0 ? '⚠️ Дефицит' : '✓ В наличии'}</td>
                <td style="text-align:right; color:${it.toOrder > 0 ? '#b91c1c' : '#15803d'}; font-weight:800;">${formatRu(it.toOrder)} ${it.unit}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      `).join('')}
      <div class="sign-box">
        <div class="sign-col"><div><b>Руководитель отдела снабжения (ОМТО):</b></div><div class="sign-line"></div></div>
        <div class="sign-col" style="padding-left: 20px;"><div><b>Финансовый директор / Согласовано:</b></div><div class="sign-line"></div></div>
      </div>
    </body></html>`;

    const fileName = `Ведомость_Снабжения_${dStartRu}_${dEndRu}.pdf`;
    const blob = HtmlService.createHtmlOutput(html).getAs('application/pdf').setName(fileName);
    return { success: true, fileName: fileName, base64Pdf: Utilities.base64Encode(blob.getBytes()) };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * 3. ПОЛНЫЙ СВОДНЫЙ ОТЧЕТ ДИРЕКТОРА (Производство + Снабжение)
 */
function generateDemandReportPdf(params) {
  try {
    const data = getDemandCalculationData(params.dateStartStr, params.dateEndStr);
    if (!data.success) throw new Error(data.error);
    const formatRu = n => (Number(n) || 0).toLocaleString('ru-RU');
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy HH:mm');
    const dStartRu = formatDateRu_(params.dateStartStr, tz);
    const dEndRu = formatDateRu_(params.dateEndStr, tz);

    const extDeficit = (data.externalSummary || []).filter(it => it.shortage > 0);
    const extPdfHtml = extDeficit.length === 0 ? '' : `
      <div class="sec-title">2. Потребность в ГП стороннего производства (ООО «АГРОКОНТИНЕНТ-52»)</div>
      <table>
        <thead>
          <tr>
            <th style="width:25px; text-align:center;">№</th>
            <th style="width:130px;">Артикул</th>
            <th>Наименование</th>
            <th style="text-align:right; width:75px;">Спрос</th>
            <th style="text-align:right; width:75px;">Дефицит</th>
            <th style="text-align:right; width:85px;">К заказу, шт.</th>
            <th style="text-align:right; width:65px;">Паллет</th>
          </tr>
        </thead>
        <tbody>
          ${extDeficit.map((it, idx) => `
            <tr>
              <td style="text-align:center;">${idx + 1}</td>
              <td style="font-weight:bold; color:#1e3a8a;">${it.sku}</td>
              <td><b>${it.name}</b></td>
              <td style="text-align:right;">${formatRu(it.totalDemand)}</td>
              <td style="text-align:right; color:#b91c1c; font-weight:bold;">${formatRu(it.shortage)}</td>
              <td style="text-align:right; font-weight:bold;">${formatRu(it.roundedUnits)}</td>
              <td style="text-align:right; font-weight:bold;">${it.pallets} палл.</td>
            </tr>
          `).join('')}
          <tr class="total-row">
            <td colspan="5" style="text-align:right;">ИТОГО К ЗАКАЗУ:</td>
            <td style="text-align:right;">${formatRu(data.totals.externalRoundedSum)} шт.</td>
            <td style="text-align:right;">${data.totals.externalPalletsSum} палл.</td>
          </tr>
        </tbody>
      </table>
    `;

    const html = `<!DOCTYPE html><html><head><meta charset="utf-8">${PLANNER_PDF_STYLE}</head><body>
      <div class="header-box">
        <div class="company-title">ООО «Альтернатива»</div>
        <div class="company-sub">WMS «Склад» • Сводный расчет производственной потребности и снабжения • ${nowStr}</div>
      </div>
      <div class="doc-title">СВОДНЫЙ ПЛАН ВЫПУСКА ГОТОВОЙ ПРОДУКЦИИ И ПОТРЕБНОСТИ В СЫРЬЕ</div>
      <div class="doc-subtitle">Период: с <b>${dStartRu}</b> по <b>${dEndRu}</b> (${data.daysCount} дн.)</div>

      <div class="sec-title">1. Готовая продукция собственного производства к розливу (паллетное округление)</div>
      <table>
        <thead>
          <tr>
            <th style="width:25px; text-align:center;">№</th>
            <th style="width:130px;">Артикул</th>
            <th>Наименование</th>
            <th style="text-align:right; width:75px;">Спрос</th>
            <th style="text-align:right; width:75px;">Дефицит</th>
            <th style="text-align:right; width:85px;">К выпуску, шт.</th>
            <th style="text-align:right; width:65px;">Паллет</th>
          </tr>
        </thead>
        <tbody>
          ${data.totalSummary.filter(it => it.roundedUnits > 0).map((it, idx) => `
            <tr>
              <td style="text-align:center;">${idx + 1}</td>
              <td style="font-weight:bold; color:#1e3a8a;">${it.sku}</td>
              <td><b>${it.name}</b> ${it.isKit ? '<small style="color:#0284c7;">(Набор)</small>' : ''}</td>
              <td style="text-align:right;">${formatRu(it.totalDemand)}</td>
              <td style="text-align:right; color:#b91c1c; font-weight:bold;">${formatRu(it.shortage)}</td>
              <td style="text-align:right; font-weight:bold;">${formatRu(it.roundedUnits)}</td>
              <td style="text-align:right; font-weight:bold;">${it.pallets} палл.</td>
            </tr>
          `).join('')}
          <tr class="total-row">
            <td colspan="5" style="text-align:right;">ИТОГО:</td>
            <td style="text-align:right;">${formatRu(data.totals.totalRoundedSum)} шт.</td>
            <td style="text-align:right;">${data.totals.totalPalletsSum} палл.</td>
          </tr>
        </tbody>
      </table>

      ${extPdfHtml}

      <div class="sec-title">${extDeficit.length > 0 ? '3' : '2'}. Дефицитная ведомость сырья и упаковки (ОМТО)</div>
      <table>
        <thead>
          <tr>
            <th style="width:25px; text-align:center;">№</th>
            <th style="width:110px;">Категория</th>
            <th>Материал</th>
            <th style="text-align:right; width:90px;">Потребность</th>
            <th style="text-align:right; width:90px;">Остаток ЦС</th>
            <th style="text-align:right; width:90px;">К заказу</th>
          </tr>
        </thead>
        <tbody>
          ${data.groupedBomList.flatMap(grp => grp.items.map((it, idx) => `
            <tr>
              <td style="text-align:center;">${idx + 1}</td>
              <td>${grp.categoryName}</td>
              <td><b>${it.name}</b></td>
              <td style="text-align:right;">${formatRu(it.needed)} ${it.unit}</td>
              <td style="text-align:right;">${formatRu(it.stockCentral)} ${it.unit}</td>
              <td style="text-align:right; color:${it.toOrder > 0 ? '#b91c1c' : '#15803d'}; font-weight:bold;">${formatRu(it.toOrder)} ${it.unit}</td>
            </tr>
          `)).join('')}
        </tbody>
      </table>

      <div class="sign-box">
        <div class="sign-col"><div><b>Директор по производству:</b></div><div class="sign-line"></div></div>
        <div class="sign-col" style="padding-left: 20px;"><div><b>Генеральный директор ООО «Альтернатива»:</b></div><div class="sign-line"></div></div>
      </div>
    </body></html>`;

    const fileName = `Полный_Сводный_План_${dStartRu}_${dEndRu}.pdf`;
    const blob = HtmlService.createHtmlOutput(html).getAs('application/pdf').setName(fileName);
    return { success: true, fileName: fileName, base64Pdf: Utilities.base64Encode(blob.getBytes()) };
  } catch (err) {
    return { success: false, error: err.message };
  }
}