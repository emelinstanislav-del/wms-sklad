/**
 * =========================================================================
 * МОДУЛЬ: АВТОНОМНЫЙ БЭКАП HTML-ДИАЛОГОВ ПРОЕКТА WMS_Alternativa НА GOOGLE DRIVE
 * Назначение: Считывает все .html файлы проекта и сохраняет как .html.txt
 * Запуск: кнопка «Выполнить» в редакторе Apps Script (функция backupHtmlDialogs)
 * Организация: ООО «Альтернатива»
 * Автор: Емелин С.О.
 * =========================================================================
 */

// Корневая папка на вашем Google Диске
const BACKUP_ROOT_FOLDER_NAME = 'AppsScript_Backups_HTML';

// Реестр всех диалоговых HTML-файлов проекта WMS_Alternativa
const PROJECT_HTML_FILES = [
  'StockViewerDialog',
  'OperationDialog',
  'InventoryDialog',
  'FbsOrdersDialog',
  'FbsCompleteDialog',
  'FbsWriteOffDialog',
  'FbsMkReportDialog',
  'TransportOrderDialog',
  'FbsReportDialog',
  'GpReportDialog',
  'ProductionPlannerDialog'
];

/**
 * Главная функция: выберите "backupHtmlDialogs" в редакторе и нажмите "Выполнить" (Run)
 */
function backupHtmlDialogs() {
  const startTime = new Date().getTime();
  const tz = Session.getScriptTimeZone() || 'GMT+3';
  const timestampStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd_HH-mm-ss');
  const backupFolderName = `HTML_Backup_${timestampStr}`;

  Logger.log('=================================================================');
  Logger.log('🚀 СТАРТ БЭКАПА .HTML ФАЙЛОВ ПРОЕКТА WMS_Alternativa');
  Logger.log(`Папка назначения: ${backupFolderName}`);
  Logger.log('=================================================================');

  try {
    // 1. Создаем целевую папку ревизии на Google Диске
    const targetFolder = getOrCreateBackupFolder_(backupFolderName);
    Logger.log(`📁 Папка создана на Диске: ${targetFolder.getUrl()}`);
    Logger.log('-----------------------------------------------------------------');

    let savedCount = 0;
    let skippedCount = 0;

    // 2. Считываем каждый .html файл проекта и сохраняем как .txt
    PROJECT_HTML_FILES.forEach((fileName, index) => {
      try {
        // Нативное считывание исходного содержимого HTML-файла из проекта
        const htmlOutput = HtmlService.createHtmlOutputFromFile(fileName);
        const htmlContent = htmlOutput.getContent();

        if (htmlContent && htmlContent.trim().length > 0) {
          // Имя файла на Диске с сохранением исходного расширения: Имя.html.txt
          const outputFileName = `${fileName}.html.txt`;
          targetFolder.createFile(outputFileName, htmlContent, MimeType.PLAIN_TEXT);
          
          savedCount++;
          Logger.log(`[${index + 1}/${PROJECT_HTML_FILES.length}] ✓ Сохранен: ${outputFileName} (${htmlContent.length} симв.)`);
        } else {
          skippedCount++;
          Logger.log(`[${index + 1}/${PROJECT_HTML_FILES.length}] ⚠️ Пропущен '${fileName}': файл пуст.`);
        }
      } catch (fileErr) {
        skippedCount++;
        Logger.log(`[${index + 1}/${PROJECT_HTML_FILES.length}] ✕ Пропущен '${fileName}': не найден в проекте.`);
      }
    });

    const duration = ((new Date().getTime() - startTime) / 1000).toFixed(2);

    Logger.log('=================================================================');
    Logger.log('✅ БЭКАП HTML-ДИАЛОГОВ УСПЕШНО ЗАВЕРШЕН!');
    Logger.log(`⏱ Время выполнения: ${duration} сек.`);
    Logger.log(`📊 Успешно сохранено: ${savedCount} из ${PROJECT_HTML_FILES.length} файлов`);
    if (skippedCount > 0) {
      Logger.log(`⚠️ Пропущено (не найдено в проекте): ${skippedCount}`);
    }
    Logger.log(`📂 Ссылка на папку с бэкапом: ${targetFolder.getUrl()}`);
    Logger.log('=================================================================');

  } catch (err) {
    Logger.log('❌ КРИТИЧЕСКАЯ ОШИБКА: ' + err.toString());
  }
}

/**
 * Создает корневую папку (если нет) и подпапку с меткой даты/времени
 */
function getOrCreateBackupFolder_(subFolderName) {
  let rootFolder;
  const rootIterator = DriveApp.getFoldersByName(BACKUP_ROOT_FOLDER_NAME);

  if (rootIterator.hasNext()) {
    rootFolder = rootIterator.next();
  } else {
    rootFolder = DriveApp.createFolder(BACKUP_ROOT_FOLDER_NAME);
  }

  return rootFolder.createFolder(subFolderName);
}