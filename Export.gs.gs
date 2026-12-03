function saveActiveSheetAsXlsx() {
  const sourceSs =
    SpreadsheetApp.getActiveSpreadsheet();

  const activeSheet =
    sourceSs.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();


  // ==========================================
  // 1. БЕРЁМ НАЗВАНИЕ КОНТРАГЕНТА ИЗ B2
  // ==========================================

  const counterparty = String(
    activeSheet
      .getRange('B2')
      .getDisplayValue()
  ).trim();


  if (!counterparty) {
    ui.alert(
      'Не заполнен контрагент',
      'Введите название контрагента в B2:G3.',
      ui.ButtonSet.OK
    );

    return;
  }


  // ==========================================
  // 2. ДАТА СОХРАНЕНИЯ
  // ==========================================

  const date = Utilities.formatDate(
    new Date(),
    sourceSs.getSpreadsheetTimeZone(),
    'dd.MM.yyyy'
  );


  // ==========================================
  // 3. ИМЯ ФАЙЛА
  // ==========================================

  const safeCounterparty =
    counterparty
      .replace(/[\\/:*?"<>|]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();


  const fileName =
    `${safeCounterparty} — ${date}`;


  // ==========================================
  // 4. СОЗДАЁМ ВРЕМЕННУЮ КОПИЮ
  // ==========================================

  const sourceFile =
    DriveApp.getFileById(
      sourceSs.getId()
    );


  const tempFile =
    sourceFile.makeCopy(
      `TEMP_${fileName}`
    );


  const tempSs =
    SpreadsheetApp.openById(
      tempFile.getId()
    );


  // ==========================================
  // 5. ОСТАВЛЯЕМ ТОЛЬКО АКТИВНЫЙ РАСЧЁТ
  // ==========================================

  const activeSheetName =
    activeSheet.getName();


  const tempActiveSheet =
    tempSs.getSheetByName(
      activeSheetName
    );


  if (!tempActiveSheet) {
    tempFile.setTrashed(true);

    throw new Error(
      'Не удалось найти расчёт во временной копии.'
    );
  }


  tempSs
    .getSheets()
    .forEach(sheet => {

      if (
        sheet.getSheetId() !==
        tempActiveSheet.getSheetId()
      ) {
        tempSs.deleteSheet(sheet);
      }

    });


  // ==========================================
  // 6. НАЗЫВАЕМ ВКЛАДКУ ВНУТРИ XLSX
  // ==========================================

  /*
   * В Excel имя вкладки ограничено 31 символом.
   */
  let excelSheetName =
    `${safeCounterparty} ${date}`;

  excelSheetName =
    excelSheetName
      .replace(/[\\\/?*\[\]:]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim()
      .substring(0, 31);


  tempActiveSheet.setName(
    excelSheetName
  );


  SpreadsheetApp.flush();


  // ==========================================
  // 7. ЭКСПОРТ В XLSX
  // ==========================================

  const exportUrl =
    `https://docs.google.com/spreadsheets/d/${tempSs.getId()}/export` +
    `?format=xlsx`;


  const token =
    ScriptApp.getOAuthToken();


  const responseXlsx =
    UrlFetchApp.fetch(
      exportUrl,
      {
        headers: {
          Authorization:
            `Bearer ${token}`
        }
      }
    );


  const blob =
    responseXlsx
      .getBlob()
      .setName(
        `${fileName}.xlsx`
      );


  // ==========================================
  // 8. СОХРАНЯЕМ РЯДОМ С РАБОЧЕЙ ТАБЛИЦЕЙ
  // ==========================================

  const parents =
    sourceFile.getParents();


  let savedFile;


  if (parents.hasNext()) {

    savedFile =
      parents
        .next()
        .createFile(blob);

  } else {

    savedFile =
      DriveApp.createFile(blob);
  }


  // Временная Google-таблица больше не нужна
  tempFile.setTrashed(true);


  // ==========================================
  // 9. ГОТОВО
  // ==========================================

// ==========================================
// 9. ОКНО СО СКАЧИВАНИЕМ
// ==========================================

const downloadUrl =
  savedFile.getDownloadUrl();

const driveUrl =
  savedFile.getUrl();

const html = HtmlService
  .createHtmlOutput(`
    <div style="
      font-family: Arial, sans-serif;
      padding: 20px;
      text-align: center;
    ">

      <div style="
        font-size: 16px;
        margin-bottom: 8px;
      ">
        Файл сохранён
      </div>

      <div style="
        font-size: 13px;
        margin-bottom: 20px;
        color: #555;
        word-break: break-word;
      ">
        ${savedFile.getName()}
      </div>

      <a
        href="${downloadUrl}"
        target="_blank"
        style="
          display: block;
          padding: 11px 20px;
          margin-bottom: 10px;
          background: #1a73e8;
          color: white;
          text-decoration: none;
          border-radius: 4px;
          font-size: 14px;
          font-weight: bold;
        "
      >
        Скачать XLSX
      </a>

      <a
        href="${driveUrl}"
        target="_blank"
        style="
          display: block;
          padding: 9px 20px;
          color: #1a73e8;
          text-decoration: none;
          font-size: 13px;
        "
      >
        Открыть файл на Google Drive
      </a>

    </div>
  `)
  .setWidth(380)
  .setHeight(210);

ui.showModalDialog(
  html,
  'Готово'
);
}
function normalizeText_(value) {
  return String(value || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}