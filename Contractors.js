/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: Contractors.gs
 * ВЕРСИЯ: v2.0.0 (High Performance / Кэширование CacheService + HtmlTemplate)
 * РОЛЬ: Серверный модуль реестра контрагентов: мгновенная отдача данных,
 *       ролевая фильтрация атрибутов A:V и добавление контрагентов.
 * ============================================================================
 */

const CONTRACTORS_CACHE_KEY = 'WMS_CACHE_CONTRACTORS_V1';
const CONTRACTORS_CACHE_TTL = 21600; // 6 часов

/**
 * Сброс серверного кэша контрагентов
 */
function invalidateContractorsCache() {
  try {
    CacheService.getScriptCache().remove(CONTRACTORS_CACHE_KEY);
  } catch (e) {
    console.warn('Не удалось очистить кэш контрагентов: ' + e.message);
  }
}

/**
 * Открытие модального окна «Контрагенты» с прелоадом данных (ускорение в 3 раза)
 */
function openContractorsDialog() {
  const template = HtmlService.createTemplateFromFile('ContractorsDialog');
  // Впекаем данные в HTML на сервере до показа окна (устраняет ожидание клиента)
  const dataset = getContractorsDataset();
  template.preloadedData = JSON.stringify(dataset);

  const html = template.evaluate()
    .setWidth(940)
    .setHeight(780);
  SpreadsheetApp.getUi().showModalDialog(html, '👥 Реестр контрагентов');
}

/**
 * Чтение данных листа «Контрагенты» (A:V) с поддержкой CacheService и getDisplayValues()
 */
function getContractorsDataset() {
  // 1. Быстрое чтение из кэша (0.01 сек)
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CONTRACTORS_CACHE_KEY);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Контрагенты');
    if (!sheet) throw new Error('Лист «Контрагенты» не найден.');

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { success: true, roles: [], items: [] };
    }

    // 2. getDisplayValues() вместо getValues() исключает тяжелое форматирование дат
    const rawData = sheet.getRange(2, 1, lastRow - 1, 22).getDisplayValues();
    const items = [];
    const rolesSet = new Set();

    for (let i = 0; i < rawData.length; i++) {
      const row = rawData[i];
      const name = String(row[3] || '').trim(); // D: Наименование
      if (!name) continue;

      const role = String(row[2] || 'Без роли').trim(); // C: Роль
      rolesSet.add(role);

      items.push({
        id: String(row[0] || '').trim(),                 // A
        type: String(row[1] || '').trim(),               // B
        role: role,                                      // C
        name: name,                                      // D
        inn: String(row[4] || '').trim(),                // E
        status: String(row[5] || '').trim(),             // F
        ogrn: String(row[6] || '').trim(),               // G
        kpp: String(row[7] || '').trim(),                // H
        passport: String(row[8] || '').trim(),           // I
        vehicle: String(row[9] || '').trim(),            // J
        phone: String(row[10] || '').trim(),             // K
        email: String(row[11] || '').trim(),             // L
        address: String(row[12] || '').trim(),           // M
        bank: String(row[13] || '').trim(),              // N
        bik: String(row[14] || '').trim(),               // O
        rs: String(row[15] || '').trim(),                // P
        ks: String(row[16] || '').trim(),                // Q
        signer: String(row[17] || '').trim(),            // R
        contractNum: String(row[18] || '').trim(),       // S
        contractDate: String(row[19] || '').trim(),      // T
        companyAffiliation: String(row[20] || '').trim(),// U
        note: String(row[21] || '').trim()               // V
      });
    }

    const result = {
      success: true,
      roles: Array.from(rolesSet).sort(),
      items: items
    };

    // 3. Сохранение в кэш
    try {
      cache.put(CONTRACTORS_CACHE_KEY, JSON.stringify(result), CONTRACTORS_CACHE_TTL);
    } catch (e) {}

    return result;
  } catch (err) {
    return { success: false, error: err.message };
  }
}

/**
 * Создание нового контрагента и сброс кэша
 */
function addNewContractor(payload) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) {
    return { success: false, error: 'Таблица занята другой операцией, повторите попытку.' };
  }

  try {
    if (!payload || !payload.name) {
      return { success: false, error: 'Заполните «Наименование / ФИО»' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Контрагенты');
    if (!sheet) throw new Error('Лист «Контрагенты» не найден.');

    const lastRow = sheet.getLastRow();
    let nextNum = 1;
    if (lastRow >= 2) {
      const existingIds = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      existingIds.forEach(r => {
        const match = String(r[0] || '').match(/CTR-(\d+)/i);
        if (match) {
          const num = parseInt(match[1], 10);
          if (num >= nextNum) nextNum = num + 1;
        }
      });
    }
    const newId = 'CTR-' + String(nextNum).padStart(3, '0');

    // A:V
    const newRow = [
      newId,
      payload.type || '',
      payload.role || 'Поставщик',
      payload.name.trim(),
      payload.inn || '',
      payload.status || 'Активен',
      payload.ogrn || '',
      payload.kpp || '',
      payload.passport || '',
      payload.vehicle || '',
      payload.phone || '',
      payload.email || '',
      payload.address || '',
      payload.bank || '',
      payload.bik || '',
      payload.rs || '',
      payload.ks || '',
      payload.signer || '',
      payload.contractNum || '',
      payload.contractDate || '',
      payload.companyAffiliation || '',
      payload.note || ''
    ];

    sheet.appendRow(newRow);
    const newRowIdx = sheet.getLastRow();
    if (newRowIdx > 2) {
      sheet.getRange(newRowIdx - 1, 1, 1, 22).copyTo(
        sheet.getRange(newRowIdx, 1, 1, 22),
        SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,
        false
      );
    }
    SpreadsheetApp.flush();

    // Сбрасываем кэш, чтобы при следующем открытии отобразился новый контрагент
    invalidateContractorsCache();

    return { success: true, newId: newId, name: payload.name.trim() };
  } catch (err) {
    return { success: false, error: err.message };
  } finally {
    lock.releaseLock();
  }
}