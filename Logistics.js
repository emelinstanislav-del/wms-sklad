/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: Logistics.gs
 * ВЕРСИЯ: v3.0.0 (Web App Logistics Suite: Trips, Direct Schedule & Contractors)
 * РОЛЬ: Серверный модуль логистики: заявки на перевозку (с НДС / без НДС) и PDF,
 *       реестр рейсов, график прямых отгрузок и управление справочником контрагентов (A:W).
 * ============================================================================
 */
const LOGISTICS_CONFIG = {
  STAMP_FILE_ID: '1TrZKG2L6OUzQatM5qPRPowKPdbdHbkRv',
  DEFAULT_SIGNER_NAME: 'Емелин С.О.',
  DEFAULT_SIGNER_TITLE: 'Начальник отдела снабжения и логистики',
  COMPANY_NAME: 'ООО "Альтернатива"',
  SHEET_CONTRACTORS: 'Контрагенты',
  SHEET_TRIPS: 'Рейсы',
  SHEET_SCHEDULE: 'График прямых отгрузок '
};



/**
 * Инициализация данных для формы оформления заявки
 */
function getTransportOrderInitialData() {
  try {
    const ss = getWmsSpreadsheet_();
    const tripsSheet = ss.getSheetByName(LOGISTICS_CONFIG.SHEET_TRIPS);
    if (!tripsSheet) throw new Error(`Лист «${LOGISTICS_CONFIG.SHEET_TRIPS}» не найден.`);

    // Определение следующего порядкового номера рейса
    const lastRowTrips = tripsSheet.getLastRow();
    let nextOrderNumber = 1;
    if (lastRowTrips > 1) {
      const numbers = tripsSheet.getRange(2, 1, lastRowTrips - 1, 1).getValues();
      let maxNum = 0;
      numbers.forEach(r => {
        const val = parseInt(r[0], 10);
        if (!isNaN(val) && val > maxNum) maxNum = val;
      });
      nextOrderNumber = maxNum > 0 ? maxNum + 1 : lastRowTrips;
    }

    // Сбор данных из кэшированного справочника «Контрагенты»
    const allContractors = getCachedContractors_();
    let ourCompany = null;
    const carriers = [];
    const drivers = [];
    const suppliers = [];
    const fbsWarehouses = [];

    allContractors.forEach(item => {
      if (item.role === 'Наша компания' || item.name.includes('Альтернатива')) {
        ourCompany = item;
      }
      if (item.role === 'Перевозчик') carriers.push(item);
      if (item.role === 'Водитель') drivers.push(item);
      if (item.role === 'Поставщик') suppliers.push(item);
      if (item.role === 'Склад FBS') fbsWarehouses.push(item);
    });

    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'GMT+3', 'dd.MM.yyyy');

    return {
      success: true,
      nextOrderNumber: nextOrderNumber,
      today: today,
      ourCompany: ourCompany,
      carriers: carriers,
      drivers: drivers,
      suppliers: suppliers,
      fbsWarehouses: fbsWarehouses
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}


/**
 * Регистрация рейса в журнале «Рейсы»
 */
function registerTransportOrder(dto) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) throw new Error('База данных занята другой операцией регистрации рейса');

  try {
    if (!dto) throw new Error('Данные заявки не получены');
    const ss = getWmsSpreadsheet_();
    const sheet = ss.getSheetByName(LOGISTICS_CONFIG.SHEET_TRIPS);
    if (!sheet) throw new Error(`Лист «${LOGISTICS_CONFIG.SHEET_TRIPS}» не найден.`);

    // Атомарный пересчет актуального номера заявки
    const lastRowTrips = sheet.getLastRow();
    let calculatedOrderNum = 1;
    if (lastRowTrips > 1) {
      const numbers = sheet.getRange(2, 1, lastRowTrips - 1, 1).getValues();
      let maxNum = 0;
      numbers.forEach(r => {
        const val = parseInt(r[0], 10);
        if (!isNaN(val) && val > maxNum) maxNum = val;
      });
      calculatedOrderNum = maxNum + 1;
    }

    const orderNum = (!dto.orderNumber || dto.orderNumber < calculatedOrderNum)
      ? calculatedOrderNum
      : parseInt(dto.orderNumber, 10);
    const pallets = parseInt(dto.pallets, 10) || 0;
    const rate = parseFloat(String(dto.rate || 0).replace(/[^\d.,]/g, '').replace(',', '.')) || 0;

    let carrier = String(dto.carrierName || dto.carrier || dto.carrierSelect || '').trim();
    let driver = String(dto.driverName || dto.driver || dto.driverSelect || '').trim();
    let phone = String(dto.driverPhone || dto.phone || '').trim();
    let vehicle = String(dto.driverVehicle || dto.vehicle || '').trim();

    // Автопоиск контактов водителя в кэше «Контрагенты», если не были переданы
    if (driver && (!phone || !vehicle || !carrier)) {
      try {
        const allContractors = getCachedContractors_();
        for (let i = 0; i < allContractors.length; i++) {
          if (allContractors[i].name.toLowerCase() === driver.toLowerCase()) {
            if (!vehicle) vehicle = allContractors[i].vehicle;
            if (!phone) phone = allContractors[i].phone;
            if (!carrier) carrier = allContractors[i].companyAffiliation;
            break;
          }
        }
      } catch (lookupErr) {
        console.warn('Автопоиск контактов водителя пропущен:', lookupErr);
      }
    }

    let dateObj = new Date();
    dateObj.setHours(12, 0, 0, 0);
    if (dto.orderDate) {
      if (dto.orderDate instanceof Date && !isNaN(dto.orderDate)) {
        dateObj = new Date(dto.orderDate.getFullYear(), dto.orderDate.getMonth(), dto.orderDate.getDate(), 12, 0, 0);
      } else if (typeof dto.orderDate === 'string' && dto.orderDate.trim()) {
        const s = dto.orderDate.trim();
        if (/^\d{4}-\d{2}-\d{2}/.test(s)) {
          const p = s.split('-');
          dateObj = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0);
        } else if (/^\d{2}\.\d{2}\.\d{4}$/.test(s)) {
          const p = s.split('.');
          dateObj = new Date(Number(p[2]), Number(p[1]) - 1, Number(p[0]), 12, 0, 0);
        } else if (/^\d{2}\.\d{2}\.\d{2}$/.test(s)) {
          const p = s.split('.');
          dateObj = new Date(2000 + Number(p[2]), Number(p[1]) - 1, Number(p[0]), 12, 0, 0);
        }
      }
    }

    const rowData = [
      orderNum,
      dateObj,
      carrier,
      driver,
      phone,
      vehicle,
      pallets,
      rate,
      dto.destination || 'FBS',
      dto.cargo || 'Бытовая химия'
    ];

    sheet.appendRow(rowData);
    const newRow = sheet.getLastRow();

    if (newRow > 2) {
      sheet.getRange(newRow - 1, 1, 1, 10).copyTo(
        sheet.getRange(newRow, 1, 1, 10),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }

    sheet.getRange(newRow, 2).setNumberFormat('dd.MM.yy');
    const vatText = dto.vatType || 'без НДС';
    sheet.getRange(newRow, 8).setNote(vatText);

    SpreadsheetApp.flush();
    invalidateDashboardCache();

    return {
      success: true,
      nextOrderNumber: orderNum + 1,
      registeredNumber: orderNum
    };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Генерация официального PDF документа заявки на перевозку с факсимиле
 */
function generateTransportOrderPdf(dto) {
  try {
    let stampDataUri = '';
    try {
      const stampFile = DriveApp.getFileById(LOGISTICS_CONFIG.STAMP_FILE_ID);
      const stampBlob = stampFile.getBlob();
      stampDataUri = 'data:' + stampBlob.getContentType() + ';base64,' + Utilities.base64Encode(stampBlob.getBytes());
    } catch (e) {
      Logger.log('Не удалось загрузить печать: ' + e.message);
    }

    const carrierName = String(dto.carrierName || dto.carrier || '').trim();
    if (carrierName && (!dto.carrierDetails || !dto.carrierDetails.signer)) {
      try {
        const allContractors = getCachedContractors_();
        for (let i = 0; i < allContractors.length; i++) {
          const c = allContractors[i];
          if (c.name.toLowerCase() === carrierName.toLowerCase()) {
            if (!dto.carrierDetails) dto.carrierDetails = {};
            if (!dto.carrierDetails.signer) dto.carrierDetails.signer = c.signer;
            if (!dto.carrierDetails.inn) dto.carrierDetails.inn = c.inn;
            if (!dto.carrierDetails.ogrn) dto.carrierDetails.ogrn = c.ogrn;
            if (!dto.carrierDetails.kpp) dto.carrierDetails.kpp = c.kpp;
            if (!dto.carrierDetails.address) dto.carrierDetails.address = c.address;
            if (!dto.carrierDetails.bank) dto.carrierDetails.bank = c.bank;
            if (!dto.carrierDetails.bik) dto.carrierDetails.bik = c.bik;
            if (!dto.carrierDetails.rs) dto.carrierDetails.rs = c.rs;
            if (!dto.carrierDetails.ks) dto.carrierDetails.ks = c.ks;
            break;
          }
        }
      } catch (err) {
        Logger.log('Ошибка поиска реквизитов перевозчика: ' + err.message);
      }
    }

    const htmlContent = buildOrderA4Html(dto, stampDataUri);
    const htmlBlob = Utilities.newBlob(htmlContent, 'text/html', 'document.html');
    const pdfBlob = htmlBlob.getAs('application/pdf');
    const safeCarrier = (dto.carrierName || dto.carrier || 'Перевозчик').replace(/["'\\/]/g, '').trim();
    const safeDriver = (dto.driverName || dto.driver || 'Водитель').replace(/["'\\/]/g, '').trim();
    const fileName = `Заявка № ${dto.orderNumber} от ${dto.orderDate} ${safeCarrier} ${safeDriver}.pdf`;
    pdfBlob.setName(fileName);

    return {
      success: true,
      fileName: fileName,
      base64: Utilities.base64Encode(pdfBlob.getBytes())
    };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Высокоточная печатная форма А4: подпись строго из столбца R листа Контрагенты
 */
function buildOrderA4Html(d, stampUri) {
  const our = d.ourCompany || {
    name: 'ООО "Альтернатива"',
    inn: '5249100620',
    kpp: '524901001',
    ogrn: '1095249001319',
    address: '606000, Нижегородская обл., г. Дзержинск, Речное шоссе, д. 5',
    bank: 'в Волго-Вятском банке ПАО Сбербанк',
    bik: '42202603',
    rs: '40702810342000028776',
    ks: '30101810900000000603',
    signer: 'Директор Касьянов К.Е.'
  };

  const carrier = d.carrierDetails || {
    name: d.carrierName || d.carrier || '',
    inn: '',
    ogrn: '',
    address: '',
    bank: '',
    bik: '',
    rs: '',
    ks: '',
    signer: ''
  };

  const carrierDisplayName = carrier.name || d.carrierName || d.carrier || '—';
  const driverDisplayName = d.driverName || d.driver || '—';
  const driverPhoneVal = d.driverPhone || d.phone || '—';
  const driverVehicleVal = d.driverVehicle || d.vehicle || '—';
  const driverPassportVal = d.driverPassport || d.passport || '—';

  // Подписант Заказчика (ООО «Альтернатива»)
  const ourSignerText = (our.signer && our.signer.trim()) ? our.signer.trim() : LOGISTICS_CONFIG.DEFAULT_SIGNER_NAME;

  // Подписант Перевозчика строго из столбца R Контрагентов без модификаций
  const carrierSignerText = (carrier.signer && carrier.signer.trim())
    ? carrier.signer.trim()
    : (carrierDisplayName !== '—' ? carrierDisplayName : 'Подпись');

  const vatStatus = d.vatType || 'без НДС';

  return `<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  @page {
    size: A4 portrait;
    margin: 8mm 12mm 8mm 12mm;
  }
  * { box-sizing: border-box; }
  body {
    font-family: Arial, Helvetica, sans-serif;
    color: #111827;
    font-size: 8.2pt;
    line-height: 1.25;
    margin: 0;
    padding: 0;
  }
  .header-table {
    width: 100%;
    border-bottom: 2px solid #1e3a8a;
    padding-bottom: 4px;
    margin-bottom: 7px;
  }
  .title {
    font-size: 12.5pt;
    font-weight: bold;
    color: #1e3a8a;
    text-transform: uppercase;
    letter-spacing: 0.5px;
  }
  .subtitle {
    font-size: 8pt;
    color: #4b5563;
    margin-top: 1px;
  }
  .info-table {
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 6px;
  }
  .info-table th, .info-table td {
    border: 1px solid #cbd5e1;
    padding: 3.5px 6px;
    vertical-align: top;
  }
  .info-table th {
    background-color: #f1f5f9;
    color: #1e293b;
    font-weight: bold;
    text-align: left;
    width: 25%;
    font-size: 7.8pt;
  }
  .section-badge {
    background-color: #1e3a8a;
    color: #ffffff;
    font-weight: bold;
    font-size: 7.8pt;
    padding: 2.5px 6px;
    text-transform: uppercase;
    margin-top: 5px;
    margin-bottom: 3px;
    border-radius: 2px;
  }
  .two-col {
    width: 100%;
    border-collapse: collapse;
    margin-bottom: 5px;
  }
  .two-col td {
    width: 50%;
    vertical-align: top;
    padding: 0 4px;
  }
  .req-box {
    border: 1px solid #cbd5e1;
    padding: 5px;
    background-color: #fafafa;
    min-height: 88px;
    font-size: 7.6pt;
    line-height: 1.28;
  }
  .req-title {
    font-weight: bold;
    color: #1e3a8a;
    margin-bottom: 3px;
    border-bottom: 1px solid #e2e8f0;
    padding-bottom: 2px;
  }
  .sign-table {
    width: 100%;
    border-collapse: collapse;
    margin-top: 6px;
  }
  .sign-col {
    width: 50%;
    vertical-align: top;
    padding: 0 8px;
    position: relative;
  }
  .stamp-container {
    position: relative;
    height: 48px;
    margin-top: 8px;
  }
  .stamp-img {
    position: absolute;
    top: -15mm;
    left: 22mm;
    height: 45mm;
    width: auto;
    z-index: 10;
    pointer-events: none;
    opacity: 0.94;
  }
  .signature-line {
    border-bottom: 1px solid #334155;
    height: 34px;
    margin-bottom: 2px;
  }
  .sign-caption {
    font-size: 7pt;
    color: #64748b;
    text-align: center;
  }
  .highlight {
    font-weight: bold;
    color: #0f172a;
  }
</style>
</head>
<body>
  <table class="header-table">
    <tr>
      <td>
        <div class="title">ТРАНСПОРТНАЯ ЗАЯВКА № ${d.orderNumber}</div>
        <div class="subtitle">к Договору-заявке на перевозку грузов автомобильным транспортом</div>
      </td>
      <td style="text-align: right; vertical-align: bottom;">
        <span style="font-size: 9pt; font-weight: bold;">Дата: ${d.orderDate}</span><br>
        <span style="font-size: 7.5pt; color: #475569;">Назначение: <b>${d.destination}</b></span>
      </td>
    </tr>
  </table>

  <div class="section-badge">1. Маршрут и график движения</div>
  <table class="info-table">
    <tr>
      <th>Грузоотправитель</th>
      <td>${d.shipperName || our.name}</td>
      <th>Грузополучатель</th>
      <td>${d.consigneeName || (d.destination === 'FBS' ? 'СЦ Wildberries (Склад FBS)' : our.name)}</td>
    </tr>
    <tr>
      <th>Адрес погрузки</th>
      <td class="highlight">${d.loadingAddress || '—'}</td>
      <th>Адрес выгрузки</th>
      <td class="highlight">${d.unloadingAddress || '—'}</td>
    </tr>
    <tr>
      <th>Дата и время подачи</th>
      <td><b>${d.loadingDate || '—'}</b> к <b>${d.loadingTime || '09:00'}</b></td>
      <th>Дата и время выгрузки</th>
      <td><b>${d.unloadingDate || d.loadingDate || '—'}</b> к <b>${d.unloadingTime || '18:00'}</b></td>
    </tr>
  </table>

  <div class="section-badge">2. Груз и транспортные условия</div>
  <table class="info-table">
    <tr>
      <th>Наименование груза</th>
      <td class="highlight">${d.cargo || 'Бытовая химия'}</td>
      <th>Количество мест</th>
      <td><b>${d.pallets}</b> паллет (евро)</td>
    </tr>
    <tr>
      <th>Общий вес груза</th>
      <td><b>${d.weight}</b> т (расчетный ~${(d.pallets * 0.495).toFixed(2)} т)</td>
      <th>Стоимость перевозки</th>
      <td class="highlight" style="font-size: 9.5pt; color: #1e3a8a;">
        <b>${Number(d.rate).toLocaleString('ru-RU')} руб. (${vatStatus})</b>
      </td>
    </tr>
    <tr>
      <th>Особые условия</th>
      <td colspan="3">${d.specialConditions || 'Штраф за срыв погрузки в размере ставки перевозки'}</td>
    </tr>
  </table>

  <div class="section-badge">3. Автомобиль и водитель</div>
  <table class="info-table">
    <tr>
      <th>Перевозчик</th>
      <td colspan="3"><b>${carrierDisplayName}</b></td>
    </tr>
    <tr>
      <th>Водитель (ФИО)</th>
      <td class="highlight">${driverDisplayName}</td>
      <th>Контактный телефон</th>
      <td><b>${driverPhoneVal}</b></td>
    </tr>
    <tr>
      <th>Автомобиль (Марка/Госномер)</th>
      <td><b>${driverVehicleVal}</b></td>
      <th>Паспортные данные</th>
      <td style="font-size: 7.4pt;">${driverPassportVal}</td>
    </tr>
  </table>

  <div class="section-badge">4. Реквизиты Сторон</div>
  <table class="two-col">
    <tr>
      <td>
        <div class="req-box">
          <div class="req-title">ЗАКАЗЧИК:</div>
          <b>${our.name}</b><br>
          ИНН: ${our.inn || '—'} / КПП: ${our.kpp || '—'} | ОГРН: ${our.ogrn || '—'}<br>
          Адрес: ${our.address || '—'}<br>
          Банк: ${our.bank || '—'}<br>
          БИК: ${our.bik || '—'} | Р/с: ${our.rs || '—'}<br>
          К/с: ${our.ks || '—'}
        </div>
      </td>
      <td>
        <div class="req-box">
          <div class="req-title">ПЕРЕВОЗЧИК:</div>
          <b>${carrier.name || carrierDisplayName}</b><br>
          ИНН: ${carrier.inn || '—'} ${carrier.kpp ? '/ КПП: ' + carrier.kpp : ''} | ОГРНИП: ${carrier.ogrn || '—'}<br>
          Адрес: ${carrier.address || '—'}<br>
          Банк: ${carrier.bank || '—'}<br>
          БИК: ${carrier.bik || '—'} | Р/с: ${carrier.rs || '—'}<br>
          К/с: ${carrier.ks || '—'}
        </div>
      </td>
    </tr>
  </table>

  <table class="sign-table">
    <tr>
      <td class="sign-col">
        <div style="font-weight: bold; color: #1e3a8a; margin-bottom: 1px;">От Заказчика:</div>
        <div>${LOGISTICS_CONFIG.COMPANY_NAME}</div>
        <div style="font-size: 7.3pt; color: #475569;">${LOGISTICS_CONFIG.DEFAULT_SIGNER_TITLE}</div>
        
        <div class="stamp-container">
          <div class="signature-line"></div>
          ${stampUri ? `<img src="${stampUri}" class="stamp-img" alt="Печать и подпись">` : ''}
          <div class="sign-caption">/ ${ourSignerText} / М.П.</div>
        </div>
      </td>
      <td class="sign-col">
        <div style="font-weight: bold; color: #1e3a8a; margin-bottom: 1px;">От Перевозчика:</div>
        <div><b>${carrierDisplayName}</b></div>
        <div style="font-size: 7.3pt; color: #475569;">Представитель по доверенности / Водитель</div>
        
        <div class="stamp-container">
          <div class="signature-line"></div>
          <div class="sign-caption">/ ${carrierSignerText} / М.П.</div>
        </div>
      </td>
    </tr>
  </table>
</body>
</html>`;
}
/**
 * Получение списка зарегистрированных рейсов за период для правой колонки вкладки «Логистика»
 */
function getLogisticsTripsList(dateStartStr, dateEndStr) {
  try {
    const ss = getWmsSpreadsheet_();
    const sheet = ss.getSheetByName(LOGISTICS_CONFIG.SHEET_TRIPS);
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, trips: [], totalRate: 0, totalPallets: 0 };
    }

    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const lastRow = sheet.getLastRow();
    const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    const notes = sheet.getRange(2, 8, lastRow - 1, 1).getNotes();

    const trips = [];
    let totalRate = 0;
    let totalPallets = 0;

    for (let i = 0; i < data.length; i++) {
      const r = data[i];
      const dStr = normalizeDateStr_(r[1], tz);
      if (!dStr) continue;
      if (dateStartStr && dStr < dateStartStr) continue;
      if (dateEndStr && dStr > dateEndStr) continue;

      const pallets = Number(r[6]) || 0;
      const rate = Number(r[7]) || 0;

      totalRate += rate;
      totalPallets += pallets;

      trips.push({
        orderNum: r[0],
        dateStr: dStr,
        dateFormatted: formatDateRu_(dStr, tz),
        carrier: String(r[2] || '—').trim(),
        driver: String(r[3] || '—').trim(),
        phone: String(r[4] || '').trim(),
        vehicle: String(r[5] || '').trim(),
        pallets: pallets,
        rate: rate,
        vatType: String(notes[i][0] || 'без НДС').trim(),
        destination: String(r[8] || 'FBS').trim(),
        cargo: String(r[9] || '').trim()
      });
    }

    trips.reverse();

    return {
      success: true,
      trips: trips,
      totalRate: totalRate,
      totalPallets: totalPallets
    };
  } catch (err) {
    console.error('getLogisticsTripsList error: ' + err.stack);
    return { success: false, error: err.message, trips: [] };
  }
}

/**
 * Получение графика прямых отгрузок с листа «График прямых отгрузок » (A:I)
 */
function getDirectShipmentsSchedule(params) {
  try {
    params = params || {};
    const filterMode = String(params.filterMode || 'planned').trim(); // 'planned' | 'period'
    const dateStartStr = String(params.dateStart || '').trim();
    const dateEndStr = String(params.dateEnd || '').trim();

    const ss = getWmsSpreadsheet_();
    const sheet = ss.getSheetByName(LOGISTICS_CONFIG.SHEET_SCHEDULE) || ss.getSheetByName('График прямых отгрузок');
    if (!sheet || sheet.getLastRow() < 2) {
      return { success: true, items: [], totalUnits: 0, totalPallets: 0 };
    }

    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const rawCatalog = getCachedCatalog_();
    const catMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      catMap[rawCatalog[i].sku] = {
        name: rawCatalog[i].name || rawCatalog[i].sku,
        imgId: rawCatalog[i].imgId || ''
      };
    }

    const lastRow = sheet.getLastRow();
    const data = sheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const items = [];
    let totalUnits = 0;
    let totalPallets = 0;

    for (let r = 0; r < data.length; r++) {
      const row = data[r];
      const weekNum = row[0] || '';
      const planIso = normalizeDateStr_(row[1], tz);
      const warehouse = String(row[2] || '').trim();
      const supplyNumber = String(row[3] || '').trim();
      const sku = String(row[4] || '').trim();
      const qty = Number(row[5]) || 0;
      const palletMult = Number(row[6]) || 100;
      const pallets = Number(row[7]) || (palletMult > 0 ? Math.round((qty / palletMult) * 100) / 100 : 0);
      const factIso = normalizeDateStr_(row[8], tz);

      if (!sku && qty <= 0) continue;

      if (filterMode === 'planned') {
        if (factIso) continue;
      } else {
        if (planIso) {
          if (dateStartStr && planIso < dateStartStr) continue;
          if (dateEndStr && planIso > dateEndStr) continue;
        }
      }

      const meta = catMap[sku] || { name: sku, imgId: '' };
      totalUnits += qty;
      totalPallets += pallets;

      items.push({
        rowIdx: r + 2,
        weekNum: weekNum,
        planDateIso: planIso,
        planDateRu: planIso ? formatDateRu_(planIso, tz) : '—',
        warehouse: warehouse || '—',
        supplyNumber: supplyNumber || '—',
        sku: sku,
        name: meta.name,
        imgId: meta.imgId,
        qty: qty,
        palletMult: palletMult,
        pallets: Math.round(pallets * 100) / 100,
        factDateRu: factIso ? formatDateRu_(factIso, tz) : '',
        isShipped: Boolean(factIso)
      });
    }

    // Сначала неотгруженные (от ближайших по дате), затем отгруженные
    items.sort(function(a, b) {
      if (a.isShipped !== b.isShipped) return a.isShipped ? 1 : -1;
      if (a.planDateIso && b.planDateIso) {
        return a.isShipped
          ? b.planDateIso.localeCompare(a.planDateIso)
          : a.planDateIso.localeCompare(b.planDateIso);
      }
      return 0;
    });

    return {
      success: true,
      items: items,
      totalUnits: totalUnits,
      totalPallets: Math.round(totalPallets * 100) / 100
    };
  } catch (err) {
    console.error('getDirectShipmentsSchedule error: ' + err.stack);
    return { success: false, error: err.message, items: [] };
  }
}

/**
 * Сохранение / редактирование группы прямых отгрузок (создание, обновление, удаление строк)
 * payload: { warehouse, supplyNumber, deletedRowIndices: [...], items: [{ rowIdx, date, sku, qty }] }
 */
function saveDirectShipmentGroup(payload) {
  if (!payload || !Array.isArray(payload.items) || payload.items.length === 0) {
    return { success: false, error: 'Список позиций поставки пуст' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) {
    return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  }

  try {
    const ss = getWmsSpreadsheet_();
    const sheet = ss.getSheetByName(LOGISTICS_CONFIG.SHEET_SCHEDULE) || ss.getSheetByName('График прямых отгрузок');
    if (!sheet) throw new Error(`Лист «${LOGISTICS_CONFIG.SHEET_SCHEDULE}» не найден.`);

    const warehouse = String(payload.warehouse || 'Климовск').trim();
    const supplyNumber = String(payload.supplyNumber || '').trim();
    const rawCatalog = getCachedCatalog_();
    const rawSets = getCachedSetsMap_();
    const supplyParamsMap = (typeof getCachedSupplyParams_ === 'function') ? getCachedSupplyParams_() : {};

    const catalogVolMap = {};
    for (let i = 0; i < rawCatalog.length; i++) {
      catalogVolMap[rawCatalog[i].sku] = {
        volume: String(rawCatalog[i].volume || '').replace(',', '.').trim(),
        kind: String(rawCatalog[i].kind || '').toLowerCase()
      };
    }

    const resolvePalletMult = function(sku) {
      if (supplyParamsMap[sku] && supplyParamsMap[sku].palletQty > 0) {
        return supplyParamsMap[sku].palletQty;
      }
      if (rawSets[sku] || sku.toLowerCase().startsWith('nabor')) return 50;
      if (sku.toLowerCase().includes('10l_pink_blue')) return 50;
      const meta = catalogVolMap[sku];
      if (meta) {
        if (meta.kind.includes('набор')) return 50;
        if (parseFloat(meta.volume) === 2) return 198;
      }
      if (/_2l\b|_2l_/i.test(sku)) return 198;
      return 100;
    };

    const parseIsoToDate = function(dateStr) {
      const p = String(dateStr || '').trim().split('-');
      return (p.length === 3)
        ? new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0)
        : new Date();
    };

    const rowsToUpdate = [];
    const rowsToInsert = [];

    payload.items.forEach(function(it) {
      const sku = String(it.sku || '').trim();
      const qty = Number(it.qty) || 0;
      const dateStr = String(it.date || '').trim();
      if (!sku || qty <= 0 || !dateStr) return;

      const rowIdx = parseInt(it.rowIdx, 10);
      const dateObj = parseIsoToDate(dateStr);
      const mult = resolvePalletMult(sku);

      if (!isNaN(rowIdx) && rowIdx >= 2 && rowIdx <= sheet.getLastRow()) {
        rowsToUpdate.push({
          rowIdx: rowIdx,
          dateObj: dateObj,
          sku: sku,
          qty: qty,
          mult: mult
        });
      } else {
        rowsToInsert.push({
          dateObj: dateObj,
          sku: sku,
          qty: qty,
          mult: mult
        });
      }
    });

    // 1. Обновляем существующие строки
    rowsToUpdate.forEach(function(u) {
      const r = u.rowIdx;
      sheet.getRange(r, 1, 1, 8).setValues([[
        `=WEEKNUM(B${r})`,
        u.dateObj,
        warehouse,
        supplyNumber,
        u.sku,
        u.qty,
        u.mult,
        `=F${r}/G${r}`
      ]]);
      sheet.getRange(r, 2).setNumberFormat('dd.MM.yyyy');
      sheet.getRange(r, 6, 1, 2).setNumberFormat('#,##0');
      sheet.getRange(r, 8).setNumberFormat('0.00');
    });

    // 2. Удаляем строки, убранные пользователем (строго снизу вверх, чтобы не сбить индексы)
    const deletedRows = Array.isArray(payload.deletedRowIndices)
      ? payload.deletedRowIndices.map(function(n) { return parseInt(n, 10); }).filter(function(n) { return !isNaN(n) && n >= 2; })
      : [];
    const uniqueDel = Array.from(new Set(deletedRows)).sort(function(a, b) { return b - a; });
    uniqueDel.forEach(function(rIdx) {
      if (rIdx <= sheet.getLastRow()) {
        sheet.deleteRow(rIdx);
      }
    });

    // 3. Вставляем новые добавленные строки
    if (rowsToInsert.length > 0) {
      const startRow = Math.max(sheet.getLastRow() + 1, 2);
      const vals = rowsToInsert.map(function(ins, idx) {
        const r = startRow + idx;
        return [
          `=WEEKNUM(B${r})`,
          ins.dateObj,
          warehouse,
          supplyNumber,
          ins.sku,
          ins.qty,
          ins.mult,
          `=F${r}/G${r}`,
          ''
        ];
      });
      sheet.getRange(startRow, 1, vals.length, 9).setValues(vals);
      if (startRow > 2) {
        sheet.getRange(startRow - 1, 1, 1, 9).copyTo(
          sheet.getRange(startRow, 1, vals.length, 9),
          SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
          false
        );
      }
      sheet.getRange(startRow, 2, vals.length, 1).setNumberFormat('dd.MM.yyyy');
      sheet.getRange(startRow, 6, vals.length, 2).setNumberFormat('#,##0');
      sheet.getRange(startRow, 8, vals.length, 1).setNumberFormat('0.00');
    }

    SpreadsheetApp.flush();
    invalidateDashboardCache();

    return {
      success: true,
      updatedCount: rowsToUpdate.length,
      insertedCount: rowsToInsert.length,
      deletedCount: uniqueDel.length
    };
  } catch (err) {
    console.error('saveDirectShipmentGroup error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Получение справочника контрагентов для вкладки «Контрагенты» в разделе Логистика
 */
function getContractorsDirectory() {
  try {
    const list = getCachedContractors_();
    const companies = [];
    list.forEach(function(it) {
      if (it.role === 'Перевозчик' || it.role === 'Поставщик' || it.role === 'Наша компания') {
        if (!companies.includes(it.name)) companies.push(it.name);
      }
    });
    companies.sort(function(a, b) { return a.localeCompare(b, 'ru'); });
    return {
      success: true,
      items: list,
      companies: companies
    };
  } catch (err) {
    console.error('getContractorsDirectory error: ' + err.stack);
    return { success: false, error: err.message, items: [], companies: [] };
  }
}

/**
 * Создание или обновление контрагента на листе «Контрагенты» (A:W)
 */
function saveContractorRecord(dto) {
  if (!dto || !dto.name || !dto.role) {
    return { success: false, error: 'Заполните обязательные поля: Роль и Наименование / ФИО' };
  }

  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) {
    return { success: false, error: 'Таблица занята другой операцией, попробуйте снова' };
  }

  try {
    const ss = getWmsSpreadsheet_();
    const sheet = ss.getSheetByName(LOGISTICS_CONFIG.SHEET_CONTRACTORS);
    if (!sheet) throw new Error(`Лист «${LOGISTICS_CONFIG.SHEET_CONTRACTORS}» не найден.`);

    const lastRow = sheet.getLastRow();
    const editId = String(dto.id || '').trim();
    let targetRow = -1;
    let finalId = editId;

    if (lastRow >= 2) {
      const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      if (editId) {
        for (let i = 0; i < ids.length; i++) {
          if (String(ids[i][0] || '').trim() === editId) {
            targetRow = i + 2;
            break;
          }
        }
      }
      if (targetRow === -1) {
        let maxNum = 0;
        for (let i = 0; i < ids.length; i++) {
          const m = String(ids[i][0] || '').match(/CTR-(\d+)/i);
          if (m) {
            const n = parseInt(m[1], 10);
            if (!isNaN(n) && n > maxNum) maxNum = n;
          }
        }
        finalId = 'CTR-' + String(maxNum + 1).padStart(3, '0');
      }
    } else if (!finalId) {
      finalId = 'CTR-001';
    }

    if (targetRow === -1) {
      targetRow = Math.max(lastRow + 1, 2);
    }

    const rowValues = [
      finalId,                                      // A: ID
      String(dto.type || 'Юр. лицо').trim(),        // B: Тип контрагента
      String(dto.role || '').trim(),                // C: Роль / Категория
      String(dto.name || '').trim(),                // D: Наименование / ФИО
      String(dto.inn || '').trim(),                 // E: ИНН
      String(dto.status || 'Активен').trim(),       // F: Статус
      String(dto.ogrn || '').trim(),                // G: ОГРН / ОГРНИП
      String(dto.kpp || '').trim(),                 // H: КПП
      String(dto.passport || '').trim(),            // I: Паспортные данные
      String(dto.vehicle || '').trim(),             // J: Автомобиль
      String(dto.phone || '').trim(),               // K: Телефон
      String(dto.email || '').trim(),               // L: Email
      String(dto.address || '').trim(),             // M: Юридический / Фактический адрес
      String(dto.bank || '').trim(),                // N: Банк
      String(dto.bik || '').trim(),                 // O: БИК
      String(dto.rs || '').trim(),                  // P: р/с
      String(dto.ks || '').trim(),                  // Q: к/с
      String(dto.signer || '').trim(),              // R: Подписант
      String(dto.contractNum || '').trim(),         // S: Номер договора
      String(dto.contractDate || '').trim(),        // T: Дата договора
      String(dto.companyAffiliation || '').trim(),  // U: Принадлежность к Компании
      String(dto.note || '').trim(),                // V: Примечание
      String(dto.warehouseAddress || '').trim()     // W: Адрес склада
    ];

    // Фиксируем текстовый формат для реквизитов, чтобы сохранялись ведущие нули
    sheet.getRange(targetRow, 5).setNumberFormat('@');
    sheet.getRange(targetRow, 7, 1, 2).setNumberFormat('@');
    sheet.getRange(targetRow, 15, 1, 3).setNumberFormat('@');

    sheet.getRange(targetRow, 1, 1, 23).setValues([rowValues]);

    if (targetRow > 2 && !editId) {
      sheet.getRange(targetRow - 1, 1, 1, 23).copyTo(
        sheet.getRange(targetRow, 1, 1, 23),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );
    }

    SpreadsheetApp.flush();
    invalidateWmsCache();

    return {
      success: true,
      id: finalId,
      isNew: !editId
    };
  } catch (err) {
    console.error('saveContractorRecord error: ' + err.stack);
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}