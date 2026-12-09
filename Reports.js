/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: Reports.gs
 * ВЕРСИЯ: v2.8.0 (Web App Integrated & Cached Catalog Edition)
 * РОЛЬ: Сбор данных и печать официальных PDF-актов в формате dd.MM.yyyy:
 *       1. Реестр-Акт отгрузок FBS для бухгалтерии и логистики
 *       2. Акт сдачи-приёмки выпуска ГП
 *       3. Отчет по отгрузкам FBS для Маркетплейс Консалтинг (с фото)
 * ============================================================================
 */

const PDF_DOCUMENT_STYLE = `
  <style>
    @page { size: A4 portrait; margin: 8mm 10mm 10mm 10mm; }
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; font-size: 8pt; color: #0f172a; line-height: 1.25; margin: 0; padding: 0; }
    .header-box { border-bottom: 2px solid #1e3a8a; padding-bottom: 5px; margin-bottom: 8px; }
    .company-title { font-size: 12pt; font-weight: 800; color: #1e3a8a; text-transform: uppercase; }
    .company-sub { font-size: 7pt; color: #64748b; margin-top: 1px; }
    .doc-title { text-align: center; font-size: 11pt; font-weight: 800; color: #0f172a; margin: 8px 0 3px 0; text-transform: uppercase; }
    .doc-subtitle { text-align: center; font-size: 8pt; color: #475569; margin-bottom: 10px; }
    .stats-bar { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 4px; padding: 5px 8px; margin-bottom: 10px; display: table; width: 100%; box-sizing: border-box; }
    .stats-cell { display: table-cell; font-size: 8pt; vertical-align: middle; }
    .sec-title { font-size: 8.5pt; font-weight: 800; color: #1e3a8a; margin: 10px 0 4px 0; border-bottom: 1px solid #cbd5e1; padding-bottom: 2px; }
    table.data-table { width: 100%; border-collapse: collapse; font-size: 7.5pt; margin-bottom: 8px; }
    table.data-table th { background: #1e3a8a; color: #ffffff; padding: 5px 6px; font-weight: 700; text-align: left; border: 1px solid #cbd5e1; font-size: 7.5pt; }
    table.data-table td { padding: 4px 6px; border: 1px solid #e2e8f0; }
    table.data-table tr:nth-child(even) td { background: #f8fafc; }
    .total-row td { background: #eff6ff !important; font-weight: 800; border-top: 1.5px solid #1e3a8a; }
    .sign-box { margin-top: 25px; display: table; width: 100%; }
    .sign-col { display: table-cell; width: 48%; vertical-align: top; font-size: 8pt; }
    .sign-line { border-bottom: 1px solid #475569; margin-top: 25px; width: 85%; }
  </style>
`;

// ----------------------------------------------------------------------------
// 1. БУХГАЛТЕРСКИЙ И АНАЛИТИЧЕСКИЙ ОТЧЕТ FBS (FbsReportDialog)
// ----------------------------------------------------------------------------

function getFbsReportPreview(params) {
  try {
    params = params || {};
    const ss = getWmsSpreadsheet_();
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const dStartStr = params.dateStart || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const dEndStr = params.dateEnd || dStartStr;
    const d1 = new Date(dStartStr + 'T00:00:00');
    const d2 = new Date(dEndStr + 'T00:00:00');
    const daysCount = Math.max(1, Math.round((d2 - d1) / 86400000) + 1);

    const tripsSheet = ss.getSheetByName('Рейсы');
    const tripsByDate = {};
    let totalPalletsPeriod = 0;
    if (tripsSheet && tripsSheet.getLastRow() >= 2) {
      const tData = tripsSheet.getRange(2, 1, tripsSheet.getLastRow() - 1, 10).getValues();
      tData.forEach(r => {
        const dStr = normalizeDateStr_(r[1], tz);
        if (!dStr || dStr < dStartStr || dStr > dEndStr) return;
        const carrier = String(r[2] || '').trim();
        const driver = String(r[3] || '').trim();
        const vehicle = String(r[5] || '').trim();
        const pallets = Number(r[6]) || 0;
        const destination = String(r[8] || '').trim().toUpperCase();
        if (destination !== 'FBS') return;
        totalPalletsPeriod += pallets;
        if (!tripsByDate[dStr]) {
          tripsByDate[dStr] = { pallets: 0, driverNames: [], vehicles: [], carriers: [] };
        }
        tripsByDate[dStr].pallets += pallets;
        if (driver && !tripsByDate[dStr].driverNames.includes(driver)) tripsByDate[dStr].driverNames.push(driver);
        if (vehicle && !tripsByDate[dStr].vehicles.includes(vehicle)) tripsByDate[dStr].vehicles.push(vehicle);
        if (carrier && !tripsByDate[dStr].carriers.includes(carrier)) tripsByDate[dStr].carriers.push(carrier);
      });
    }

    const fbsSheet = ss.getSheetByName('FBS сборка');
    const skuAgg = {};
    const daysMap = {};
    let totalUnits = 0;
    const allQrs = new Set();

    if (fbsSheet && fbsSheet.getLastRow() >= 5) {
      const data = fbsSheet.getRange(5, 1, fbsSheet.getLastRow() - 4, 5).getValues();
      for (let i = 0; i < data.length; i++) {
        const dateStr = normalizeDateStr_(data[i][0], tz);
        const qr = String(data[i][1] || '').trim();
        const sku = String(data[i][2] || '').trim();
        const fact = Number(data[i][4]) || 0;
        if (!sku || fact <= 0 || !dateStr) continue;
        if (dateStr < dStartStr || dateStr > dEndStr) continue;

        totalUnits += fact;
        if (qr) allQrs.add(qr);

        if (!skuAgg[sku]) {
          skuAgg[sku] = { sku: sku, totalQty: 0, qrsSet: new Set() };
        }
        skuAgg[sku].totalQty += fact;
        if (qr) skuAgg[sku].qrsSet.add(qr);

        if (!daysMap[dateStr]) {
          const dFormatted = formatDateRu_(dateStr, tz);
          const tripInfo = tripsByDate[dateStr] || null;
          daysMap[dateStr] = {
            dateStr: dateStr,
            dateFormatted: dFormatted,
            totalQty: 0,
            pallets: tripInfo ? tripInfo.pallets : 0,
            driver: tripInfo && tripInfo.driverNames.length > 0 ? tripInfo.driverNames.join(', ') : 'Рейс FBS не назначен',
            vehicle: tripInfo && tripInfo.vehicles.length > 0 ? tripInfo.vehicles.join(', ') : '',
            itemsMap: {}
          };
        }
        daysMap[dateStr].totalQty += fact;
        if (!daysMap[dateStr].itemsMap[sku]) {
          daysMap[dateStr].itemsMap[sku] = { sku: sku, qty: 0 };
        }
        daysMap[dateStr].itemsMap[sku].qty += fact;
      }
    }

    if (totalUnits === 0) {
      const journal = ss.getSheetByName('Журнал движений');
      if (journal && journal.getLastRow() >= 2) {
        const jData = journal.getRange(2, 1, journal.getLastRow() - 1, 8).getValues();
        for (let j = 0; j < jData.length; j++) {
          const dateStr = normalizeDateStr_(jData[j][0], tz);
          const sku = String(jData[j][1] || '').trim();
          const opType = String(jData[j][2] || '').trim().toLowerCase();
          const qty = Math.abs(Number(jData[j][3]) || 0);
          const wh = String(jData[j][6] || '').trim().toLowerCase();
          if (!sku || qty === 0 || !dateStr) continue;
          if (dateStr < dStartStr || dateStr > dEndStr) continue;

          if ((wh.includes('fbs') || wh.includes('фбс')) && (opType.includes('списание') || opType.includes('расход'))) {
            totalUnits += qty;
            if (!skuAgg[sku]) {
              skuAgg[sku] = { sku: sku, totalQty: 0, qrsSet: new Set() };
            }
            skuAgg[sku].totalQty += qty;

            if (!daysMap[dateStr]) {
              const tripInfo = tripsByDate[dateStr] || null;
              daysMap[dateStr] = {
                dateStr: dateStr,
                dateFormatted: formatDateRu_(dateStr, tz),
                totalQty: 0,
                pallets: tripInfo ? tripInfo.pallets : 0,
                driver: tripInfo && tripInfo.driverNames.length > 0 ? tripInfo.driverNames.join(', ') : 'Рейс FBS не назначен',
                vehicle: tripInfo && tripInfo.vehicles.length > 0 ? tripInfo.vehicles.join(', ') : '',
                itemsMap: {}
              };
            }
            daysMap[dateStr].totalQty += qty;
            if (!daysMap[dateStr].itemsMap[sku]) {
              daysMap[dateStr].itemsMap[sku] = { sku: sku, qty: 0 };
            }
            daysMap[dateStr].itemsMap[sku].qty += qty;
          }
        }
      }
    }

    const skuSummary = Object.values(skuAgg).map(it => {
      const sharePct = totalUnits > 0 ? ((it.totalQty / totalUnits) * 100) : 0;
      const dailyAvg = it.totalQty / daysCount;
      return {
        sku: it.sku,
        totalQty: it.totalQty,
        dailyAvg: Math.round(dailyAvg * 10) / 10,
        sharePct: Math.round(sharePct * 10) / 10,
        qrs: it.qrsSet.size > 0 ? Array.from(it.qrsSet).slice(0, 3).join(', ') + (it.qrsSet.size > 3 ? '...' : '') : '—'
      };
    }).sort((a, b) => b.totalQty - a.totalQty);

    const daysList = Object.keys(daysMap).sort().map(dKey => {
      const dObj = daysMap[dKey];
      const items = Object.values(dObj.itemsMap).sort((a, b) => b.qty - a.qty).map(it => ({
        sku: it.sku,
        qty: it.qty,
        shareInDay: dObj.totalQty > 0 ? Math.round(((it.qty / dObj.totalQty) * 100) * 10) / 10 : 0
      }));
      return {
        dateStr: dObj.dateStr,
        dateFormatted: dObj.dateFormatted,
        totalQty: dObj.totalQty,
        pallets: dObj.pallets,
        driver: dObj.driver,
        vehicle: dObj.vehicle,
        items: items
      };
    });

    return {
      success: true,
      dateStart: formatDateRu_(dStartStr, tz),
      dateEnd: formatDateRu_(dEndStr, tz),
      dateStartIso: dStartStr,
      dateEndIso: dEndStr,
      daysCount: daysCount,
      totalUnits: totalUnits,
      totalPallets: totalPalletsPeriod,
      totalSkusCount: skuSummary.length,
      totalQrsCount: allQrs.size,
      skuSummary: skuSummary,
      daysList: daysList
    };
  } catch (err) {
    console.error('getFbsReportPreview error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

function generateFbsReportPdf(params) {
  try {
    const preview = getFbsReportPreview(params);
    if (!preview.success) throw new Error(preview.error);
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy HH:mm');
    const formatRu = n => (Number(n) || 0).toLocaleString('ru-RU');
    const isDateRange = (preview.dateStartIso !== preview.dateEndIso && preview.daysCount > 1);

    const skuRowsHtml = preview.skuSummary.map((it, idx) => `
      <tr>
        <td style="text-align: center; width: 30px;">${idx + 1}</td>
        <td style="font-weight: bold; color: #1e3a8a;">${escapeXml_(it.sku)}</td>
        <td style="text-align: right; font-weight: bold; width: 110px;">${formatRu(it.totalQty)} шт.</td>
        <td style="text-align: right; color: #0284c7; width: 110px;">${it.dailyAvg} шт./сут</td>
        <td style="text-align: right; font-weight: bold; color: #1e3a8a; width: 90px;">${it.sharePct}%</td>
      </tr>
    `).join('');

    const daysBlocksHtml = preview.daysList.map(day => {
      const itemRows = day.items.map((it, idx) => `
        <tr>
          <td style="text-align: center; width: 30px;">${idx + 1}</td>
          <td style="font-weight: bold;">${escapeXml_(it.sku)}</td>
          <td style="text-align: right; font-weight: bold; width: 110px;">${formatRu(it.qty)} шт.</td>
          <td style="text-align: right; width: 90px; color: #64748b;">${it.shareInDay}%</td>
        </tr>
      `).join('');
      const driverInfo = day.driver + (day.vehicle ? ` (${day.vehicle})` : '');
      return `
        <div style="margin-top: 8px; border: 1px solid #cbd5e1; border-radius: 4px; overflow: hidden; page-break-inside: avoid;">
          <div style="background: #f1f5f9; padding: 4px 8px; display: flex; justify-content: space-between; border-bottom: 1px solid #cbd5e1; font-weight: bold;">
            <span>Дата: ${day.dateFormatted} | Водитель (FBS): <span style="color:#1e3a8a;">${escapeXml_(driverInfo)}</span></span>
            <span style="color:#0284c7;">Паллет: ${day.pallets} палл. | Итого: ${formatRu(day.totalQty)} шт.</span>
          </div>
          <table class="data-table" style="margin-bottom: 0;">
            <thead>
              <tr>
                <th style="width: 30px; text-align: center;">№</th>
                <th>Артикул</th>
                <th style="width: 110px; text-align: right;">Отгрузка</th>
                <th style="width: 90px; text-align: right;">Доля дня</th>
              </tr>
            </thead>
            <tbody>
              ${itemRows}
            </tbody>
          </table>
        </div>
      `;
    }).join('');

    const sectionDaysPdfHtml = isDateRange ? `
      <div class="sec-title" style="margin-top: 14px;">2. Детализация фактических отгрузок по дням (рейсы FBS и водители)</div>
      ${daysBlocksHtml || '<div style="text-align:center; color:#94a3b8; padding:15px;">Отгрузок по дням не зарегистрировано</div>'}
    ` : '';

    const htmlContent = `
      <!DOCTYPE html>
      <html>
      <head>
        <meta charset="utf-8">
        ${PDF_DOCUMENT_STYLE}
      </head>
      <body>
        <div class="header-box">
          <div class="company-title">ООО «Альтернатива»</div>
          <div class="company-sub">WMS «Склад» • Сводный бухгалтерский и логистический реестр FBS • ${nowStr}</div>
        </div>
        <div class="doc-title">РЕЕСТР-АКТ ОТГРУЗКИ ТОВАРОВ FBS ДЛЯ БУХГАЛТЕРИИ И ЛОГИСТИКИ</div>
        <div class="doc-subtitle">Период: с <b>${preview.dateStart}</b> по <b>${preview.dateEnd}</b> (${preview.daysCount} дн.) • Склад: <b>Склад FBS</b></div>
        <div class="stats-bar">
          <div class="stats-cell">Всего отгружено: <b>${formatRu(preview.totalUnits)} шт.</b></div>
          <div class="stats-cell" style="text-align: center;">Отгружено паллет (рейсы FBS): <b style="color:#0284c7;">${formatRu(preview.totalPallets)} палл.</b></div>
          <div class="stats-cell" style="text-align: right;">Артикулов: <b>${preview.totalSkusCount}</b> | Дней: <b>${preview.daysList.length}</b></div>
        </div>
        <div class="sec-title">1. Сводная ведомость отгрузок по артикулам за период</div>
        <table class="data-table">
          <thead>
            <tr>
              <th style="width: 30px; text-align: center;">№</th>
              <th>Артикул</th>
              <th style="width: 110px; text-align: right;">Всего, шт.</th>
              <th style="width: 110px; text-align: right;">Ср./сутки</th>
              <th style="width: 90px; text-align: right;">Доля (%)</th>
            </tr>
          </thead>
          <tbody>
            ${skuRowsHtml || '<tr><td colspan="5" style="text-align:center; padding:15px; color:#94a3b8;">Нет данных</td></tr>'}
            <tr class="total-row">
              <td colspan="2" style="text-align: right; text-transform: uppercase;">ИТОГО ЗА ПЕРИОД:</td>
              <td style="text-align: right; color: #1e3a8a;">${formatRu(preview.totalUnits)} шт.</td>
              <td style="text-align: right; color: #0284c7;">${Math.round((preview.totalUnits / preview.daysCount) * 10) / 10} шт./сут</td>
              <td style="text-align: right;">100%</td>
            </tr>
          </tbody>
        </table>
        ${sectionDaysPdfHtml}
        <div class="sign-box">
          <div class="sign-col">
            <div><b>Отпустил (Склад FBS):</b></div>
            <div class="sign-line"></div>
            <div style="font-size: 7.5pt; color: #64748b; margin-top: 3px;">Подпись / ФИО ответственного кладовщика</div>
          </div>
          <div class="sign-col" style="padding-left: 20px;">
            <div><b>Принял к учету (Бухгалтерия):</b></div>
            <div class="sign-line"></div>
            <div style="font-size: 7.5pt; color: #64748b; margin-top: 3px;">Подпись / ФИО бухгалтера</div>
          </div>
        </div>
      </body>
      </html>
    `;

    const fileName = `Акт_FBS_${preview.dateStart}_${preview.dateEnd}.pdf`;
    const blob = HtmlService.createHtmlOutput(htmlContent).getAs('application/pdf').setName(fileName);
    const base64Data = Utilities.base64Encode(blob.getBytes());
    let driveUrl = '';
    try {
      const file = DriveApp.createFile(blob);
      driveUrl = file.getUrl();
    } catch (e) {}

    return {
      success: true,
      fileName: fileName,
      base64Pdf: base64Data,
      driveUrl: driveUrl,
      totalQty: preview.totalUnits
    };
  } catch (err) {
    console.error('generateFbsReportPdf error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

// ----------------------------------------------------------------------------
// 2. БУХГАЛТЕРСКИЙ АКТ ВЫПУСКА ГП (GpReportDialog)
// ----------------------------------------------------------------------------

function getGpReportPreview(params) {
  try {
    params = params || {};
    const ss = getWmsSpreadsheet_();
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const dStartStr = params.dateStart || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const dEndStr = params.dateEnd || dStartStr;

    const rawCatalog = getCachedCatalog_();
    const catalogMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      const c = rawCatalog[i];
      catalogMap[c.sku] = {
        name: c.name || c.sku,
        barcode: c.barcodeWb || '—',
        category: String(c.category || '').trim().toLowerCase(),
        volume: c.volume || '—',
        brand: c.brand || 'ООО «Альтернатива»'
      };
    }

    const journal = ss.getSheetByName('Журнал движений');
    const agg = {};
    let totalQty = 0;
    const allBatches = new Set();

    if (journal && journal.getLastRow() >= 2) {
      const jData = journal.getRange(2, 1, journal.getLastRow() - 1, 8).getValues();
      for (let j = 0; j < jData.length; j++) {
        const dateStr = normalizeDateStr_(jData[j][0], tz);
        const sku = String(jData[j][1] || '').trim();
        const opType = String(jData[j][2] || '').trim().toLowerCase();
        const qty = Number(jData[j][3]) || 0;
        const note = String(jData[j][4] || '').trim().toLowerCase();
        const category = String(jData[j][5] || '').trim().toLowerCase();
        const txId = String(jData[j][7] || '').trim().toUpperCase();

        if (!sku || qty <= 0 || !dateStr) continue;
        if (dateStr < dStartStr || dateStr > dEndStr) continue;
        if (!txId.startsWith('TX') || txId.startsWith('INV')) continue;

        if (note.includes('инвентар') || note.includes('излишек') || note.includes('недостач') || note.includes('в учете') || note.includes('факт ')) continue;
        if (opType !== 'приход' && opType !== 'комплектация') continue;

        const metaCat = catalogMap[sku] ? catalogMap[sku].category : '';
        const isFinishedGood = category.includes('готовая') || category.includes('набор') ||
                               metaCat.includes('готовая') || metaCat.includes('набор');
        if (!isFinishedGood) continue;

        if (!agg[sku]) {
          const meta = catalogMap[sku] || { name: sku, barcode: '—', volume: '—', brand: 'ООО «Альтернатива»' };
          agg[sku] = {
            sku: sku,
            name: meta.name,
            barcode: meta.barcode,
            volume: meta.volume,
            brand: meta.brand,
            qty: 0
          };
        }
        agg[sku].qty += qty;
        totalQty += qty;
        if (txId) allBatches.add(txId);
      }
    }

    const items = Object.values(agg).sort((a, b) => b.qty - a.qty);

    return {
      success: true,
      dateStart: formatDateRu_(dStartStr, tz),
      dateEnd: formatDateRu_(dEndStr, tz),
      items: items,
      totalQty: totalQty,
      totalBatches: allBatches.size
    };
  } catch (err) {
    console.error('getGpReportPreview error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

function generateGpReportPdf(params) {
  try {
    const preview = getGpReportPreview(params);
    if (!preview.success) throw new Error(preview.error);
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const nowStr = Utilities.formatDate(new Date(), tz, 'dd.MM.yyyy HH:mm');
    const formatRu = n => (Number(n) || 0).toLocaleString('ru-RU');

    const tableRowsHtml = preview.items.map((item, idx) => `
      <tr>
        <td style="text-align: center;">${idx + 1}</td>
        <td style="font-weight: bold; color: #1e3a8a;">${escapeXml_(item.sku)}</td>
        <td><b>${escapeXml_(item.name)}</b></td>
        <td style="text-align: center; color: #475569;">${escapeXml_(item.volume)}</td>
        <td style="text-align: center; font-size: 8pt; color: #475569;">${escapeXml_(item.barcode)}</td>
        <td style="text-align: center; font-size: 8pt;">${escapeXml_(item.brand)}</td>
        <td style="text-align: right; font-weight: bold; font-size: 9pt;">${formatRu(item.qty)} шт.</td>
      </tr>
    `).join('');

    const emptyNoteHtml = preview.items.length === 0
      ? `<tr><td colspan="7" style="text-align: center; padding: 25px; color: #94a3b8;">За указанный период операций выпуска готовой продукции не зарегистрировано.</td></tr>`
      : '';

    const htmlContent = `
      <!DOCTYPE html>
      <html>
      <head>
        <meta charset="utf-8">
        ${PDF_DOCUMENT_STYLE}
      </head>
      <body>
        <div class="header-box">
          <div class="company-title">ООО «Альтернатива»</div>
          <div class="company-sub">WMS «Склад» • Производственно-складской контур • Передача готовой продукции на склад • Сформирован: ${nowStr}</div>
        </div>
        <div class="doc-title">АКТ СДАЧИ-ПРИЁМКИ ВЫПУСКА ГОТОВОЙ ПРОДУКЦИИ (ГП)</div>
        <div class="doc-subtitle">Период выпуска: с <b>${preview.dateStart}</b> по <b>${preview.dateEnd}</b> • Склад оприходования: <b>Центральный склад / Склад FBS</b></div>
        <div class="stats-bar">
          <div class="stats-cell">Позиций номенклатуры: <b>${preview.items.length}</b> | Партий выпуска: <b>${preview.totalBatches}</b></div>
          <div class="stats-cell" style="text-align: right;">Всего выпущено и оприходовано: <b>${formatRu(preview.totalQty)} шт.</b></div>
        </div>
        <table class="data-table">
          <thead>
            <tr>
              <th style="width: 25px; text-align: center;">№</th>
              <th style="width: 105px;">Артикул</th>
              <th>Наименование продукции</th>
              <th style="width: 50px; text-align: center;">Объём</th>
              <th style="width: 100px; text-align: center;">Баркод WB</th>
              <th style="width: 85px; text-align: center;">Бренд</th>
              <th style="width: 90px; text-align: right;">Выпуск, шт.</th>
            </tr>
          </thead>
          <tbody>
            ${tableRowsHtml}
            ${emptyNoteHtml}
            <tr class="total-row">
              <td colspan="6" style="text-align: right; text-transform: uppercase;">ИТОГО ПРИНЯТО НА СКЛАД:</td>
              <td style="text-align: right; color: #1e3a8a; font-size: 9pt;">${formatRu(preview.totalQty)} шт.</td>
            </tr>
          </tbody>
        </table>
        <div class="sign-box">
          <div class="sign-col">
            <div><b>Сдал (Производство / Линия розлива):</b></div>
            <div class="sign-line"></div>
            <div style="font-size: 7.5pt; color: #64748b; margin-top: 3px;">Подпись / ФИО начальника смены / технолога</div>
          </div>
          <div class="sign-col" style="padding-left: 20px;">
            <div><b>Принял (Склад / Бухгалтерия):</b></div>
            <div class="sign-line"></div>
            <div style="font-size: 7.5pt; color: #64748b; margin-top: 3px;">Подпись / ФИО зав. складом / бухгалтера</div>
          </div>
        </div>
      </body>
      </html>
    `;

    const fileName = `Акт_Выпуска_ГП_${preview.dateStart}_${preview.dateEnd}.pdf`;
    const blob = HtmlService.createHtmlOutput(htmlContent).getAs('application/pdf').setName(fileName);
    const base64Data = Utilities.base64Encode(blob.getBytes());
    let driveUrl = '';
    try {
      const file = DriveApp.createFile(blob);
      driveUrl = file.getUrl();
    } catch (e) {}

    return {
      success: true,
      fileName: fileName,
      base64Pdf: base64Data,
      driveUrl: driveUrl,
      totalQty: preview.totalQty
    };
  } catch (err) {
    console.error('generateGpReportPdf error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

// ----------------------------------------------------------------------------
// 3. ОТЧЕТ ДЛЯ МАРКЕТПЛЕЙС КОНСАЛТИНГ (FbsMkReportDialog)
// ----------------------------------------------------------------------------

function getFbsMkReportData(dStart, dEnd) {
  try {
    const ss = getWmsSpreadsheet_();
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const fbsSheet = ss.getSheetByName('FBS сборка');
    const tripsSheet = ss.getSheetByName('Рейсы');

    const rawCatalog = getCachedCatalog_();
    const nameMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      nameMap[rawCatalog[i].sku] = rawCatalog[i].name;
    }

    const tripsByDate = {};
    if (tripsSheet && tripsSheet.getLastRow() >= 2) {
      const tData = tripsSheet.getRange(2, 1, tripsSheet.getLastRow() - 1, 10).getValues();
      tData.forEach(r => {
        const dStr = normalizeDateStr_(r[1], tz);
        if (dStr) {
          tripsByDate[dStr] = {
            orderNum: r[0],
            carrier: r[2],
            driver: r[3],
            phone: r[4],
            car: r[5],
            pallets: r[6]
          };
        }
      });
    }

    const daysMap = {};
    let totalUnits = 0;
    const uniqueSkus = new Set();
    const allQrs = new Set();

    if (fbsSheet && fbsSheet.getLastRow() >= 5) {
      const data = fbsSheet.getRange(5, 1, fbsSheet.getLastRow() - 4, 5).getValues();
      for (let i = 0; i < data.length; i++) {
        const dStr = normalizeDateStr_(data[i][0], tz);
        const qr = String(data[i][1] || '').trim();
        const sku = String(data[i][2] || '').trim();
        const fact = Number(data[i][4]) || 0;
        if (!sku || fact <= 0 || !dStr) continue;
        if (dStr < dStart || dStr > dEnd) continue;

        totalUnits += fact;
        uniqueSkus.add(sku);
        if (qr) allQrs.add(qr);

        if (!daysMap[dStr]) {
          daysMap[dStr] = {
            dateFormatted: formatDateRu_(dStr, tz),
            dateRaw: dStr,
            trip: tripsByDate[dStr] || null,
            qrsMap: {}
          };
        }
        if (!daysMap[dStr].qrsMap[qr]) {
          daysMap[dStr].qrsMap[qr] = { qrCode: qr, totalQrQty: 0, items: [] };
        }
        daysMap[dStr].qrsMap[qr].totalQrQty += fact;
        daysMap[dStr].qrsMap[qr].items.push({
          sku: sku,
          name: nameMap[sku] || sku,
          factQty: fact
        });
      }
    }

    const days = Object.keys(daysMap).sort().map(dKey => {
      const dayObj = daysMap[dKey];
      return {
        dateFormatted: dayObj.dateFormatted,
        trip: dayObj.trip,
        qrs: Object.values(dayObj.qrsMap)
      };
    });

    const totalPallets = Math.ceil(totalUnits / 100);

    return {
      success: true,
      totalUnits: totalUnits,
      totalUniqueSkus: uniqueSkus.size,
      totalPallets: totalPallets,
      totalQrsCount: allQrs.size,
      days: days
    };
  } catch (err) {
    console.error('getFbsMkReportData error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

function processFbsMkReport(payload, sendEmail) {
  try {
    payload = payload || {};
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const dStartIso = payload.dateStart || Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const dEndIso = payload.dateEnd || dStartIso;
    const dStartRu = formatDateRu_(dStartIso, tz);
    const dEndRu = formatDateRu_(dEndIso, tz);
    const photoBase64 = payload.truckPhotoBase64 || '';
    const reportData = getFbsMkReportData(dStartIso, dEndIso);
    const formatRu = n => (Number(n) || 0).toLocaleString('ru-RU');

    let rowsHtml = '';
    let counter = 1;
    if (reportData.days) {
      reportData.days.forEach(day => {
        day.qrs.forEach(qr => {
          qr.items.forEach(it => {
            rowsHtml += `
              <tr>
                <td style="text-align: center;">${counter++}</td>
                <td><b>${escapeXml_(qr.qrCode || '—')}</b></td>
                <td style="font-weight: bold; color: #1e3a8a;">${escapeXml_(it.sku)}</td>
                <td>${escapeXml_(it.name)}</td>
                <td style="text-align: right; font-weight: bold;">${formatRu(it.factQty)} шт.</td>
              </tr>
            `;
          });
        });
      });
    }

    const photoHtml = photoBase64 ? `
      <div style="page-break-before: always; margin-top: 15px; text-align: center;">
        <div class="doc-title" style="font-size: 10.5pt;">ФОТОФИКСАЦИЯ ЗАГРУЗКИ АВТОМОБИЛЯ</div>
        <img src="${photoBase64}" style="max-width: 95%; max-height: 480px; border: 1px solid #cbd5e1; border-radius: 6px; margin-top: 10px;" />
      </div>
    ` : '';

    const htmlContent = `
      <!DOCTYPE html>
      <html>
      <head>
        <meta charset="utf-8">
        ${PDF_DOCUMENT_STYLE}
      </head>
      <body>
        <div class="header-box">
          <div class="company-title">ООО «Альтернатива»</div>
          <div class="company-sub">WMS «Склад» • Контур взаимодействия с Маркетплейс Консалтинг (МК)</div>
        </div>
        <div class="doc-title">ОТЧЕТ ПО ОТГРУЗКАМ FBS ДЛЯ МК</div>
        <div class="doc-subtitle">Период: с <b>${dStartRu}</b> по <b>${dEndRu}</b></div>
        <div class="stats-bar">
          <div class="stats-cell">Позиций к передаче: <b>${counter - 1}</b></div>
          <div class="stats-cell" style="text-align: right;">Всего единиц продукции: <b>${formatRu(reportData.totalUnits)} шт.</b></div>
        </div>
        <table class="data-table">
          <thead>
            <tr>
              <th style="width: 25px; text-align: center;">№</th>
              <th style="width: 140px;">QR-код / Поставка WB</th>
              <th style="width: 110px;">Артикул</th>
              <th>Наименование продукции</th>
              <th style="width: 85px; text-align: right;">Кол-во</th>
            </tr>
          </thead>
          <tbody>
            ${rowsHtml || '<tr><td colspan="5" style="text-align:center; padding:15px; color:#94a3b8;">Нет данных об отгрузках за указанный период</td></tr>'}
            <tr class="total-row">
              <td colspan="4" style="text-align: right; text-transform: uppercase;">ИТОГО ПЕРЕДАНО:</td>
              <td style="text-align: right; color: #1e3a8a;">${formatRu(reportData.totalUnits)} шт.</td>
            </tr>
          </tbody>
        </table>
        ${photoHtml}
        <div class="sign-box">
          <div class="sign-col">
            <div><b>Отгрузил представитель ООО «Альтернатива»:</b></div>
            <div class="sign-line"></div>
            <div style="font-size: 7.5pt; color: #64748b; margin-top: 3px;">Подпись / ФИО оператора WMS</div>
          </div>
          <div class="sign-col" style="padding-left: 20px;">
            <div><b>Принял представитель МК / Водитель:</b></div>
            <div class="sign-line"></div>
            <div style="font-size: 7.5pt; color: #64748b; margin-top: 3px;">Подпись / ФИО перевозчика</div>
          </div>
        </div>
      </body>
      </html>
    `;

    const fileName = `Отчет_МК_FBS_${dStartRu}.pdf`;
    const blob = HtmlService.createHtmlOutput(htmlContent).getAs('application/pdf').setName(fileName);
    const base64Data = Utilities.base64Encode(blob.getBytes());

    if (sendEmail) {
      MailApp.sendEmail({
        to: 'alternativa_otchet@marketplace-consulting.ru',
        subject: `Отчет по отгрузкам FBS за ${dStartRu} — ООО «Альтернатива»`,
        body: `Добрый день!\n\nВо вложении направляем сводный отчет по отгрузкам FBS за ${dStartRu}.\nВсего отгружено: ${reportData.totalUnits} шт.\n\nС уважением,\nWMS «Склад»`,
        attachments: [blob]
      });
    }

    return {
      success: true,
      fileName: fileName,
      base64Pdf: base64Data,
      totalQty: reportData.totalUnits
    };
  } catch (err) {
    console.error('processFbsMkReport error: ' + err.stack);
    return { success: false, error: err.message };
  }
}

function escapeXml_(str) {
  if (!str) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}