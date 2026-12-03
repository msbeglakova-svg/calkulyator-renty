/**
 * ============================================================
 * КОММЕРЧЕСКОЕ ПРЕДЛОЖЕНИЕ
 * ============================================================
 */
function createCommercialOffer() {
  createOfferSheet_(
    'КП',
    'КОММЕРЧЕСКОЕ ПРЕДЛОЖЕНИЕ'
  );
}


/**
 * ============================================================
 * ПРЕДЛОЖЕНИЕ ДЛЯ ТЕНДЕРА
 * ============================================================
 */
function createTenderOffer() {
  createOfferSheet_(
    'ТЕНДЕР',
    'ПРЕДЛОЖЕНИЕ ДЛЯ ТЕНДЕРА'
  );
}


/**
 * ============================================================
 * СОЗДАНИЕ ОТДЕЛЬНОГО ЛИСТА
 * ============================================================
 */
function createOfferSheet_(shortType, documentTitle) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sourceSheet =
    ss.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();


  // Работаем только с расчётным листом
  if (!inferSheetType_(sourceSheet)) {
    ui.alert(
      'Сначала открой лист расчёта.'
    );
    return;
  }


  // ==========================================
  // КОНТРАГЕНТ
  // ==========================================

  const counterparty =
    String(
      sourceSheet
        .getRange('B2')
        .getDisplayValue()
    ).trim();


  if (!counterparty) {
    ui.alert(
      'Не заполнено название контрагента в B2:G3.'
    );
    return;
  }


  // ==========================================
  // ДАТА
  // ==========================================

  const date =
    Utilities.formatDate(
      new Date(),
      ss.getSpreadsheetTimeZone(),
      'dd.MM.yyyy'
    );


  // ==========================================
  // ЧИСТОЕ ИМЯ ЛИСТА
  // ==========================================

  const safeCounterparty =
    counterparty
      .replace(/[\\\/?*\[\]:]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();


  const baseName =
    `${shortType} — ${safeCounterparty} — ${date}`;


  let sheetName =
    baseName.substring(0, 95);

  let number = 2;


  while (ss.getSheetByName(sheetName)) {
    sheetName =
      `${baseName} (${number})`
        .substring(0, 99);

    number++;
  }


  // ==========================================
  // СОЗДАЁМ НОВЫЙ ЛИСТ
  // ==========================================

  const offerSheet =
    ss.insertSheet(sheetName);


  // ==========================================
  // ЗАГОЛОВОК
  // ==========================================

  offerSheet
    .getRange('A1:G1')
    .merge();

  offerSheet
    .getRange('A1')
    .setValue(documentTitle)
    .setFontWeight('bold')
    .setFontSize(16)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');


  offerSheet.setRowHeight(
    1,
    32
  );


  // Контрагент
  offerSheet
    .getRange('A2:G2')
    .merge();

  offerSheet
    .getRange('A2')
    .setValue(counterparty)
    .setFontWeight('bold')
    .setFontSize(12)
    .setHorizontalAlignment('center');


  // Дата
  offerSheet
    .getRange('A3:G3')
    .merge();

  offerSheet
    .getRange('A3')
    .setValue(`Дата: ${date}`)
    .setHorizontalAlignment('center');


  // ==========================================
  // ШАПКА ТАБЛИЦЫ
  // ==========================================

  const headerRow = 5;

  const headers = [
    '№',
    'Наименование',
    'Описание',
    'Количество',
    'Цена без НДС',
    'Цена с НДС',
    'Фото'
  ];


  offerSheet
    .getRange(
      headerRow,
      1,
      1,
      headers.length
    )
    .setValues([headers])
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrap(true);


  // ==========================================
  // ЧИТАЕМ ТОВАРЫ ИЗ РАСЧЁТА
  // ==========================================

  const layout =
    getLayout_(sourceSheet);


  const products = [];


  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {

    const productName =
      String(
        sourceSheet
          .getRange(row, 2)
          .getDisplayValue()
      ).trim();


    if (!productName) {
      continue;
    }


    const quantity =
      sourceSheet
        .getRange(row, 3)
        .getValue();


    const priceNoVat =
      sourceSheet
        .getRange(row, 6)
        .getValue();


    const priceVat =
      sourceSheet
        .getRange(row, 7)
        .getValue();


const description =
  getProductDescription_(
    ss,
    productName,
    shortType
  );


    products.push({
      name: productName,
      description: description,
      quantity: quantity,
      priceNoVat: priceNoVat,
      priceVat: priceVat
    });
  }


  if (products.length === 0) {
    ss.deleteSheet(offerSheet);

    ui.alert(
      'В расчёте нет заполненных позиций.'
    );

    return;
  }


  // ==========================================
  // ЗАПОЛНЯЕМ СТРОКИ
  // ==========================================

  const firstDataRow =
    headerRow + 1;


  const values =
    products.map(
      (product, index) => [
        index + 1,
        product.name,
        product.description,
        product.quantity,
        product.priceNoVat,
        product.priceVat,
        '' // Фото всегда оставляем пустым
      ]
    );


  offerSheet
    .getRange(
      firstDataRow,
      1,
      values.length,
      7
    )
    .setValues(values);


  // ==========================================
  // ИТОГ
  // ==========================================

  const lastDataRow =
    firstDataRow +
    products.length -
    1;


  const totalRow =
    lastDataRow + 1;


  offerSheet
    .getRange(
      totalRow,
      1,
      1,
      4
    )
    .merge();


  offerSheet
    .getRange(
      totalRow,
      1
    )
    .setValue('ИТОГО')
    .setFontWeight('bold')
    .setHorizontalAlignment('right');


  /*
   * Итог считаем:
   *
   * количество × цена за единицу
   */

 const totalNoVat = products.reduce(
  (sum, product) => {
    const quantity =
      Number(product.quantity) || 0;

    const price =
      Number(product.priceNoVat) || 0;

    return sum + quantity * price;
  },
  0
);


const totalVat = products.reduce(
  (sum, product) => {
    const quantity =
      Number(product.quantity) || 0;

    const price =
      Number(product.priceVat) || 0;

    return sum + quantity * price;
  },
  0
);


offerSheet
  .getRange(`E${totalRow}`)
  .setValue(totalNoVat);


offerSheet
  .getRange(`F${totalRow}`)
  .setValue(totalVat);


  offerSheet
    .getRange(
      totalRow,
      5,
      1,
      2
    )
    .setFontWeight('bold');


  // ==========================================
  // ПУБЛИЧНЫЕ КОММЕРЧЕСКИЕ УСЛОВИЯ
  //
  // ВАЖНО: фиксируем снимок именно в момент создания документа.
  // Последующие изменения исходного расчёта этот документ не меняют.
  // ==========================================

  const publicTerms =
    buildPublicOrderTerms_(
      sourceSheet
    );

  saveDocumentTermsSnapshot_(
    offerSheet,
    publicTerms
  );

  appendPublicDocumentTermsBlock_(
    offerSheet,
    totalRow + 2,
    publicTerms
  );


  // ==========================================
  // ЧИСЛОВОЕ ОФОРМЛЕНИЕ
  // ==========================================

  offerSheet
    .getRange(
      firstDataRow,
      4,
      products.length,
      1
    )
    .setNumberFormat('0');


  offerSheet
    .getRange(
      firstDataRow,
      5,
      products.length + 1,
      2
    )
    .setNumberFormat('#,##0.00');


  // ==========================================
  // ГРАНИЦЫ
  // ==========================================

  offerSheet
    .getRange(
      headerRow,
      1,
      totalRow - headerRow + 1,
      7
    )
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true
    );


  // ==========================================
  // ВЫРАВНИВАНИЕ
  // ==========================================

  offerSheet
    .getRange(
      firstDataRow,
      1,
      products.length,
      1
    )
    .setHorizontalAlignment('center');


  offerSheet
    .getRange(
      firstDataRow,
      4,
      products.length,
      4
    )
    .setHorizontalAlignment('center');


  offerSheet
    .getRange(
      firstDataRow,
      2,
      products.length,
      2
    )
    .setVerticalAlignment('middle')
    .setWrap(true);


  // ==========================================
  // ШИРИНЫ
  // ==========================================

  offerSheet.setColumnWidth(1, 45);
  offerSheet.setColumnWidth(2, 380);
  offerSheet.setColumnWidth(3, 300);
  offerSheet.setColumnWidth(4, 90);
  offerSheet.setColumnWidth(5, 120);
  offerSheet.setColumnWidth(6, 120);

  // Фото специально широкое
  offerSheet.setColumnWidth(7, 160);


  // Строки под будущие фото
  for (
    let row = firstDataRow;
    row <= lastDataRow;
    row++
  ) {
    offerSheet.setRowHeight(
      row,
      75
    );
  }


  // Закрепляем шапку
  offerSheet.setFrozenRows(
    headerRow
  );


  // Открываем сформированный документ
  ss.setActiveSheet(
    offerSheet
  );


  ui.alert(
    'Готово',
    `${documentTitle}\nсформировано на отдельном листе.`,
    ui.ButtonSet.OK
  );
}


/**
 * ============================================================
 * ОПИСАНИЕ ИЗ ЛИСТА НОМЕНКЛАТУРА
 *
 * Если есть колонка "Описание" — забираем её.
 * Если колонки нет — оставляем пусто.
 * ============================================================
 */
function getProductDescription_(
  ss,
  productName,
  shortType
) {
  const catalog =
    ss.getSheetByName(
      'НОМЕНКЛАТУРА'
    );

  if (!catalog) {
    return '';
  }

  const lastColumn =
    catalog.getLastColumn();

  const headers =
    catalog
      .getRange(
        1,
        1,
        1,
        lastColumn
      )
      .getDisplayValues()[0];

  let nameColumn = -1;
  let descriptionColumn = -1;

  const neededHeader =
    shortType === 'КП'
      ? 'описание для кп'
      : 'описание для тендера';

  for (
    let i = 0;
    i < headers.length;
    i++
  ) {
    const header =
      String(headers[i])
        .trim()
        .toLowerCase();

    if (
      header === 'наименование'
    ) {
      nameColumn = i + 1;
    }

    if (
      header === neededHeader
    ) {
      descriptionColumn = i + 1;
    }
  }

  if (
    nameColumn === -1 ||
    descriptionColumn === -1
  ) {
    return '';
  }

  const lastRow =
    catalog.getLastRow();

  if (lastRow < 2) {
    return '';
  }

  const names =
    catalog
      .getRange(
        2,
        nameColumn,
        lastRow - 1,
        1
      )
      .getDisplayValues();

  const descriptions =
    catalog
      .getRange(
        2,
        descriptionColumn,
        lastRow - 1,
        1
      )
      .getDisplayValues();

  const normalizedTarget =
    normalizeText_(productName);

  for (
    let i = 0;
    i < names.length;
    i++
  ) {
    if (
      normalizeText_(names[i][0]) ===
      normalizedTarget
    ) {
      return descriptions[i][0];
    }
  }

  return '';
}

function downloadActiveOfferAsXlsx() {
  const sourceSs =
    SpreadsheetApp.getActiveSpreadsheet();

  const activeSheet =
    sourceSs.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();

  const sheetName =
    activeSheet.getName();


  // Разрешаем выгружать только сформированные документы
  if (
    !sheetName.startsWith('КП —') &&
    !sheetName.startsWith('ТЕНДЕР —')
  ) {
    ui.alert(
      'Сначала открой сформированное КП или тендерное предложение.'
    );

    return;
  }


  // Безопасное имя файла
  const fileName =
    sheetName
      .replace(/[\\/:*?"<>|]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();


  // ==========================================
  // СОЗДАЁМ ВРЕМЕННУЮ КОПИЮ ТАБЛИЦЫ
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


  const tempSheet =
    tempSs.getSheetByName(
      sheetName
    );


  if (!tempSheet) {
    tempFile.setTrashed(true);

    throw new Error(
      'Не удалось найти сформированный документ во временной копии.'
    );
  }


  // ==========================================
  // ОСТАВЛЯЕМ ТОЛЬКО КП / ТЕНДЕР
  // ==========================================

  tempSs
    .getSheets()
    .forEach(sheet => {

      if (
        sheet.getSheetId() !==
        tempSheet.getSheetId()
      ) {
        tempSs.deleteSheet(sheet);
      }

    });


  SpreadsheetApp.flush();


  // ==========================================
  // ЭКСПОРТ XLSX
  // ==========================================

  const exportUrl =
    `https://docs.google.com/spreadsheets/d/${tempSs.getId()}/export` +
    `?format=xlsx`;


  const token =
    ScriptApp.getOAuthToken();


  const response =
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
    response
      .getBlob()
      .setName(
        `${fileName}.xlsx`
      );


  // ==========================================
  // СОХРАНЯЕМ НА DRIVE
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


  // Временную Google-таблицу удаляем
  tempFile.setTrashed(true);


  // ==========================================
  // СКАЧИВАНИЕ
  // ==========================================

  const downloadUrl =
    savedFile.getDownloadUrl();

  const driveUrl =
    savedFile.getUrl();


  const html =
    HtmlService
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
            Документ готов
          </div>

          <div style="
            font-size: 13px;
            color: #555;
            margin-bottom: 20px;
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
              padding: 8px 20px;
              color: #1a73e8;
              text-decoration: none;
              font-size: 13px;
            "
          >
            Открыть на Google Drive
          </a>

        </div>
      `)
      .setWidth(390)
      .setHeight(220);


  ui.showModalDialog(
    html,
    'Готово'
  );
}