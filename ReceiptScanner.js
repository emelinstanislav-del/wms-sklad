/**
 * ============================================================================
 * WMS «СКЛАД» — ООО «АЛЬТЕРНАТИВА»
 * ФАЙЛ: ReceiptScanner.gs
 * ВЕРСИЯ: v2.1.0 (Fast Vision & Text Engine / 3-4s Speed)
 * ============================================================================
 */

const RECEIPT_SCANNER_CONFIG = {
  DRIVE_FOLDER_NAME: 'WMS_Приходные_Накладные',
  // Основная рабочая модель с поддержкой мультимодального Vision и Text
  MODEL_NAME: 'gemini-3.8-flash',
  MIN_CONFIDENCE_THRESHOLD: 40
};

function openReceiptScannerDialog() {
  const html = HtmlService.createHtmlOutputFromFile('ReceiptScannerDialog')
    .setWidth(1040)
    .setHeight(820);
  SpreadsheetApp.getUi().showModalDialog(html, '📥 Приемка по накладной (Скан / Фото)');
}

function getReceiptScannerInitialData() {
  try {
    const tz = Session.getScriptTimeZone() || 'GMT+3';
    const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const email = Session.getActiveUser().getEmail();
    const user = email ? email.split('@')[0] : 'Кладовщик';
    const catalog = getCachedCatalog_();

    const items = catalog.map(c => ({
      sku: c.sku,
      name: c.name,
      barcode: c.barcodeWb || c.gtin || '',
      category: c.category || 'сырье',
      brand: c.brand || '',
      volume: c.volume || ''
    }));

    return {
      success: true,
      currentUser: user,
      today: today,
      catalog: items
    };
  } catch (err) {
    return { success: false, error: err.message, catalog: [] };
  }
}

/**
 * Единый турбо-обработчик (для текста и для растровых микро-сканов)
 */
function processFastInvoice(payload) {
  try {
    const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
    if (!apiKey) {
      throw new Error('Не настроен API-ключ Gemini в Script Properties.');
    }

    let parsedInvoice = null;

    if (payload.isText) {
      // 1. Быстрый текстовый парсинг
      parsedInvoice = executeGeminiTextCall_(payload.text, apiKey);
    } else {
      // 2. Быстрый растровый Vision-анализ (изображение уже сжато на клиенте до ~150 КБ)
      const cleanBase64 = payload.base64.replace(/^data:[^;]+;base64,/, '');
      parsedInvoice = executeGeminiVisionCall_(cleanBase64, apiKey);
    }

    // Сопоставление с каталогом
    const matchedItems = matchInvoiceItemsWithCatalog_(parsedInvoice.items || []);

    return {
      success: true,
      docNumber: parsedInvoice.docNumber || '',
      docDate: parsedInvoice.docDate || '',
      supplier: parsedInvoice.supplier || '',
      supplierInn: parsedInvoice.supplierInn || '',
      items: matchedItems
    };
  } catch (err) {
    console.error('processFastInvoice error:', err);
    return { success: false, error: err.message };
  }
}

/**
 * Распознавание растровой накладной через Gemini 3.8 Flash
 */
function executeGeminiVisionCall_(base64Data, apiKey) {
  const prompt = `Ты — эксперт WMS. Извлеки данные из накладной (УПД/ТОРГ-12).
Верни СТРОГО валидный JSON без markdown:
{
  "docNumber": "номер документа",
  "docDate": "YYYY-MM-DD",
  "supplier": "наименование поставщика",
  "supplierInn": "ИНН (только цифры)",
  "items": [
    {
      "name": "точное наименование товара",
      "qty": 100,
      "unit": "шт/кг/л",
      "supplierCode": "код/артикул если есть"
    }
  ]
}`;

  const requestBody = JSON.stringify({
    contents: [{
      parts: [
        { text: prompt },
        { inlineData: { mimeType: 'image/jpeg', data: base64Data } }
      ]
    }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: "application/json"
    }
  });

  return sendGeminiRequest_(requestBody, apiKey);
}

/**
 * Распознавание чистого текста накладной
 */
function executeGeminiTextCall_(rawText, apiKey) {
  const prompt = `Ты — эксперт WMS. Извлеки данные из текста накладной:
${rawText}

Верни СТРОГО валидный JSON без markdown:
{
  "docNumber": "номер",
  "docDate": "YYYY-MM-DD",
  "supplier": "поставщик",
  "supplierInn": "ИНН",
  "items": [{ "name": "товар", "qty": 100, "unit": "шт", "supplierCode": "" }]
}`;

  const requestBody = JSON.stringify({
    contents: [{ parts: [{ text: prompt }] }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: "application/json"
    }
  });

  return sendGeminiRequest_(requestBody, apiKey);
}

function sendGeminiRequest_(requestBody, apiKey) {
  const url = `https://generativelanguage.googleapis.com/v1beta/models/${RECEIPT_SCANNER_CONFIG.MODEL_NAME}:generateContent?key=${apiKey}`;
  
  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: requestBody,
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();
  const content = response.getContentText();

  if (code === 200) {
    const jsonRes = JSON.parse(content);
    if (jsonRes.candidates && jsonRes.candidates[0].content) {
      let text = jsonRes.candidates[0].content.parts[0].text;
      text = text.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();
      return JSON.parse(text);
    }
  }

  throw new Error(`Ошибка AI-анализа (${code}): ${content}`);
}

function matchInvoiceItemsWithCatalog_(invoiceItems) {
  const catalog = getCachedCatalog_();

  return invoiceItems.map((invItem, idx) => {
    const rawName = String(invItem.name || '').trim();
    const rawClean = cleanStringForMatch_(rawName);
    const suppCode = String(invItem.supplierCode || '').trim().toLowerCase();

    let bestSku = '';
    let bestName = '';
    let bestScore = 0;
    let matchType = 'none';

    if (suppCode) {
      const byCode = catalog.find(c => 
        c.sku.toLowerCase() === suppCode || 
        (c.barcodeWb && c.barcodeWb.toLowerCase() === suppCode) ||
        (c.gtin && c.gtin.toLowerCase() === suppCode)
      );
      if (byCode) {
        bestSku = byCode.sku;
        bestName = byCode.name;
        bestScore = 100;
        matchType = 'code_exact';
      }
    }

    if (!bestSku) {
      for (let i = 0; i < catalog.length; i++) {
        const cat = catalog[i];
        const catTarget = cleanStringForMatch_(`${cat.name} ${cat.sku} ${cat.volume || ''} ${cat.brand || ''}`);
        const score = computeTextSimilarity_(rawClean, catTarget);
        if (score > bestScore) {
          bestScore = score;
          bestSku = cat.sku;
          bestName = cat.name;
          matchType = score >= 75 ? 'fuzzy_high' : (score >= RECEIPT_SCANNER_CONFIG.MIN_CONFIDENCE_THRESHOLD ? 'fuzzy_medium' : 'none');
        }
      }
    }

    return {
      lineIndex: idx + 1,
      invoiceName: rawName,
      invoiceQty: Number(invItem.qty) || 0,
      invoiceUnit: invItem.unit || 'шт.',
      supplierCode: invItem.supplierCode || '',
      matchedSku: (bestScore >= RECEIPT_SCANNER_CONFIG.MIN_CONFIDENCE_THRESHOLD) ? bestSku : '',
      matchedName: (bestScore >= RECEIPT_SCANNER_CONFIG.MIN_CONFIDENCE_THRESHOLD) ? bestName : '',
      confidence: Math.round(bestScore),
      matchType: matchType,
      factQty: Number(invItem.qty) || 0
    };
  });
}

function cleanStringForMatch_(str) {
  if (!str) return '';
  return str.toLowerCase().replace(/[^\wа-яА-ЯёЁ\d\s]/g, ' ').replace(/\s+/g, ' ').trim();
}

function computeTextSimilarity_(str1, str2) {
  if (!str1 || !str2) return 0;
  if (str1 === str2 || str2.includes(str1) || str1.includes(str2)) return 95;

  const words1 = new Set(str1.split(' ').filter(w => w.length > 2));
  const words2 = new Set(str2.split(' ').filter(w => w.length > 2));
  if (words1.size === 0 || words2.size === 0) return 0;

  let intersection = 0;
  words1.forEach(w => { if (words2.has(w)) intersection++; });
  const jaccard = intersection / (words1.size + words2.size - intersection);
  return Math.min(100, jaccard * 120);
}

function submitInvoiceReceipt(payload) {
  try {
    if (!payload || !Array.isArray(payload.items) || payload.items.length === 0) {
      throw new Error('Список товаров к приемке пуст.');
    }

    const email = Session.getActiveUser().getEmail();
    const operator = email ? email.split('@')[0] : 'Кладовщик';
    const docNum = payload.docNumber || 'БН';
    const supplier = payload.supplier || 'Поставщик';

    const catalog = getCachedCatalog_();
    const catMap = {};
    catalog.forEach(c => { catMap[c.sku] = c.category || 'сырье'; });

    const operations = [];
    payload.items.forEach(it => {
      const sku = String(it.sku || '').trim();
      const qty = Number(it.qty) || 0;
      if (!sku || qty <= 0) return;

      operations.push({
        operationType: 'Приход',
        sku: sku,
        quantity: qty,
        sourceWh: 'Центральный склад',
        destWh: 'Центральный склад',
        category: catMap[sku] || 'сырье',
        date: payload.docDate || Utilities.formatDate(new Date(), 'GMT+3', 'yyyy-MM-dd'),
        note: `Приемка по накладной №${docNum} от ${supplier}. ${operator}`,
        operator: operator
      });
    });

    if (operations.length === 0) {
      throw new Error('Ни для одной позиции не заполнен корректный артикул и количество.');
    }

    const count = executeOperationsCore(operations);

    return {
      success: true,
      count: count,
      docNumber: docNum
    };
  } catch (err) {
    console.error('submitInvoiceReceipt error:', err);
    return { success: false, error: err.message };
  }
}