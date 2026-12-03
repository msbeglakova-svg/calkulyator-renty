const CORP_TKP_CFG = {
  TEMPLATE_DOC_ID: '1JP3P7CRf37_-OrWQHJbVUsDVTl7gPtbfcsl4klKXDtk',
  TIME_ZONE: 'Europe/Moscow',

  // В готовом КП/тендере таблица начинается с A5:G
  TABLE_FIRST_ROW: 5,
  TABLE_FIRST_COL: 1,
  TABLE_COLS: 7,
  PHOTO_COL_IN_TABLE: 7,

  TABLE_MARKER: '{{PRODUCT_TABLE}}',

  // Полезная ширина таблицы в Google Docs, в points.
  // Ширины исходных колонок масштабируются пропорционально.
  DOC_TABLE_MAX_WIDTH_PT: 500
};


function createCorporateTkpFromActiveOffer() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  const sheetName = String(sheet.getName()).trim();

  if (
    !sheetName.startsWith('КП —') &&
    !sheetName.startsWith('ТЕНДЕР —')
  ) {
    ui.alert(
      'Открой сформированное КП или тендерное предложение с загруженными фотографиями.'
    );
    return;
  }

  SpreadsheetApp.flush();

  const tableSnapshot =
    readCorporateTkpTableSnapshot_(sheet);

  if (!tableSnapshot || !tableSnapshot.values.length) {
    ui.alert('На активном листе не найдена таблица предложения.');
    return;
  }

  const now = new Date();

  const offerDate = Utilities.formatDate(
    now,
    CORP_TKP_CFG.TIME_ZONE,
    'dd.MM.yyyy'
  );

  // ==========================================
  // ЗАФИКСИРОВАННЫЕ ПУБЛИЧНЫЕ УСЛОВИЯ
  // ==========================================

  const publicTerms =
    getDocumentTermsSnapshot_(
      sheet
    );

  if (!publicTerms) {
    ui.alert(
      'Для этого КП / тендера нет сохранённого снимка коммерческих условий.\n\n' +
      'Сформируйте КП или тендерное предложение заново из исходного расчёта, ' +
      'чтобы официальный бланк не получил неверные условия.'
    );
    return;
  }

  if (!publicTerms.paymentTerms) {
    ui.alert(
      'Не заполнены условия оплаты.\n\n' +
      'Откройте исходный расчёт → Параметры заказа, заполните оплату ' +
      'и сформируйте КП / тендер заново.'
    );
    return;
  }

  if (!publicTerms.deliveryTerms) {
    ui.alert(
      'Не заполнены условия доставки.\n\n' +
      'Откройте исходный расчёт → Параметры доставки и логистики, ' +
      'задайте условия и сформируйте КП / тендер заново.'
    );
    return;
  }

  const validUntil =
    String(publicTerms.validUntil || '').trim();

  const counterparty =
    extractCounterpartyFromOfferSheetName_(sheetName);

  const offerNumber =
    nextCorporateTkpNumber_(now);

  const templateFile =
    DriveApp.getFileById(
      CORP_TKP_CFG.TEMPLATE_DOC_ID
    );

  const parents =
    templateFile.getParents();

  const folder =
    parents.hasNext()
      ? parents.next()
      : DriveApp.getRootFolder();

  const outputName =
    'ТКП — ' +
    counterparty +
    ' — ' +
    offerDate;

  const docCopy =
    templateFile.makeCopy(
      outputName,
      folder
    );

  const doc =
    DocumentApp.openById(
      docCopy.getId()
    );

  const body =
    doc.getBody();


  // ==========================================
  // ШАПКА
  // ==========================================

  body.replaceText(
    '\\{\\{OFFER_NUMBER\\}\\}',
    escapeReplacementText_(offerNumber)
  );

  body.replaceText(
    '\\{\\{OFFER_DATE\\}\\}',
    escapeReplacementText_(offerDate)
  );

  body.replaceText(
    '\\{\\{COUNTERPARTY\\}\\}',
    escapeReplacementText_(counterparty)
  );

  body.replaceText(
    '\\{\\{VALID_UNTIL\\}\\}',
    escapeReplacementText_(validUntil)
  );


  // ==========================================
  // УСЛОВИЯ ОПЛАТЫ / ДОСТАВКИ / ПОСТАВКИ
  //
  // Берём ТОЛЬКО снимок, сохранённый при создании этого КП / тендера.
  // ==========================================

  let paymentTermsPlaced =
    replaceParagraphStartingWith_(
      body,
      'Условия оплаты и отгрузки:',
      'Условия оплаты и отгрузки: ' +
        publicTerms.paymentTerms
    );

  if (!paymentTermsPlaced) {
    paymentTermsPlaced =
      replaceParagraphStartingWith_(
        body,
        'Условия оплаты:',
        'Условия оплаты: ' +
          publicTerms.paymentTerms
      );
  }

  if (!paymentTermsPlaced) {
    upsertCorporateTermParagraph_(
      body,
      'Условия оплаты и отгрузки',
      publicTerms.paymentTerms,
      'Условия доставки:'
    );
  }

  upsertCorporateTermParagraph_(
    body,
    'Условия доставки',
    publicTerms.deliveryTerms,
    'Срок действия предложения:'
  );

  if (publicTerms.deliveryDeadline) {
    upsertCorporateTermParagraph_(
      body,
      'Срок поставки',
      publicTerms.deliveryDeadline,
      'Срок действия предложения:'
    );
  }

  if (validUntil) {
    upsertCorporateTermParagraph_(
      body,
      'Срок действия предложения',
      'до ' +
        validUntil +
        ' г.',
      '{{PRODUCT_TABLE}}'
    );
  } else {
    removeCorporateParagraphStartingWith_(
      body,
      'Срок действия предложения:'
    );
  }


  // ==========================================
  // ТАБЛИЦА
  //
  // ВАЖНО:
  // больше не придумываем таблицу заново.
  // Считываем из готового предложения:
  // - тексты как они отображаются;
  // - ширины колонок;
  // - высоты строк;
  // - фон;
  // - шрифт;
  // - размер;
  // - жирность / курсив;
  // - выравнивание;
  // - фото.
  //
  // И переносим эти параметры в таблицу Google Docs.
  // ==========================================

  insertCorporateTableFromSheetSnapshot_(
    body,
    tableSnapshot
  );


  doc.saveAndClose();


  // ==========================================
  // PDF
  // ==========================================

  Utilities.sleep(1000);

  const pdfBlob =
    DriveApp
      .getFileById(docCopy.getId())
      .getAs(MimeType.PDF)
      .setName(outputName + '.pdf');

  const pdfFile =
    folder.createFile(pdfBlob);


  // ==========================================
  // РЕЗУЛЬТАТ
  // ==========================================

  const html =
    HtmlService
      .createHtmlOutput(
        '<div style="font-family:Arial,sans-serif;padding:18px;line-height:1.45;">' +

        '<div style="font-size:16px;font-weight:700;margin-bottom:10px;">' +
        'ТКП готово' +
        '</div>' +

        '<div style="margin-bottom:5px;">' +
        '<b>№:</b> ' +
        escapeHtml_(offerNumber) +
        '</div>' +

        '<div style="margin-bottom:5px;">' +
        '<b>Контрагент:</b> ' +
        escapeHtml_(counterparty) +
        '</div>' +

        (validUntil
          ? (
              '<div style="margin-bottom:16px;">' +
              '<b>Действует до:</b> ' +
              escapeHtml_(validUntil) +
              '</div>'
            )
          : '<div style="margin-bottom:16px;"></div>') +

        '<a href="' +
        pdfFile.getUrl() +
        '" target="_blank" ' +
        'style="display:inline-block;padding:10px 16px;background:#1a73e8;color:#fff;' +
        'text-decoration:none;border-radius:6px;margin-right:8px;">' +
        'Открыть PDF' +
        '</a>' +

        '<a href="' +
        docCopy.getUrl() +
        '" target="_blank" ' +
        'style="display:inline-block;padding:10px 16px;border:1px solid #dadce0;' +
        'color:#202124;text-decoration:none;border-radius:6px;">' +
        'Открыть ТКП' +
        '</a>' +

        '</div>'
      )
      .setWidth(470)
      .setHeight(230);

  ui.showModalDialog(
    html,
    'Корпоративное ТКП'
  );
}


function removeCorporateParagraphStartingWith_(body, prefix) {
  const target = String(prefix || '').trim();

  if (!body || !target) {
    return false;
  }

  for (let i = body.getNumChildren() - 1; i >= 0; i--) {
    const child = body.getChild(i);

    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      continue;
    }

    const paragraph = child.asParagraph();
    const text = String(paragraph.getText() || '').trim();

    if (text.indexOf(target) === 0) {
      paragraph.removeFromParent();
      return true;
    }
  }

  return false;
}


function readCorporateTkpTableSnapshot_(sheet) {
  const firstRow =
    CORP_TKP_CFG.TABLE_FIRST_ROW;

  const firstCol =
    CORP_TKP_CFG.TABLE_FIRST_COL;

  const cols =
    CORP_TKP_CFG.TABLE_COLS;

  const sheetLastRow =
    sheet.getLastRow();

  if (sheetLastRow < firstRow) {
    return null;
  }


  // Ищем реальный конец таблицы.
  // Если есть строка ИТОГО — включаем её и на ней останавливаемся.
  // Иначе берём последнюю непустую строку A:G.
  const scan =
    sheet
      .getRange(
        firstRow,
        firstCol,
        sheetLastRow - firstRow + 1,
        cols
      )
      .getDisplayValues();

  let tableRowCount = 0;

  for (
    let r = 0;
    r < scan.length;
    r++
  ) {
    const row =
      scan[r];

    const hasAnyValue =
      row.some(
        value =>
          String(value || '').trim() !== ''
      );

    if (hasAnyValue) {
      tableRowCount = r + 1;
    }

    const firstCell =
      String(row[0] || '')
        .trim()
        .toUpperCase();

    const secondCell =
      String(row[1] || '')
        .trim()
        .toUpperCase();

    if (
      firstCell === 'ИТОГО' ||
      secondCell === 'ИТОГО'
    ) {
      tableRowCount = r + 1;
      break;
    }
  }


  if (!tableRowCount) {
    return null;
  }


  const range =
    sheet.getRange(
      firstRow,
      firstCol,
      tableRowCount,
      cols
    );


  const columnWidthsPx = [];

  for (
    let c = 0;
    c < cols;
    c++
  ) {
    columnWidthsPx.push(
      sheet.getColumnWidth(
        firstCol + c
      )
    );
  }


  const rowHeightsPx = [];

  for (
    let r = 0;
    r < tableRowCount;
    r++
  ) {
    rowHeightsPx.push(
      sheet.getRowHeight(
        firstRow + r
      )
    );
  }


  const photoBlobs = [];

  for (
    let r = 0;
    r < tableRowCount;
    r++
  ) {
    photoBlobs.push(
      getOfferCellImageBlob_(
        sheet.getRange(
          firstRow + r,
          firstCol +
            CORP_TKP_CFG.PHOTO_COL_IN_TABLE -
            1
        )
      )
    );
  }


  return {
    values:
      range.getDisplayValues(),

    backgrounds:
      range.getBackgrounds(),

    fontColors:
      range.getFontColors(),

    fontSizes:
      range.getFontSizes(),

    fontWeights:
      range.getFontWeights(),

    fontStyles:
      range.getFontStyles(),

    fontFamilies:
      range.getFontFamilies(),

    horizontalAlignments:
      range.getHorizontalAlignments(),

    verticalAlignments:
      range.getVerticalAlignments(),

    columnWidthsPx:
      columnWidthsPx,

    rowHeightsPx:
      rowHeightsPx,

    photoBlobs:
      photoBlobs
  };
}


function insertCorporateTableFromSheetSnapshot_(
  body,
  snapshot
) {
  const marker =
    body.findText(
      '\\{\\{PRODUCT_TABLE\\}\\}'
    );

  if (!marker) {
    throw new Error(
      'В шаблоне не найден маркер {{PRODUCT_TABLE}}.'
    );
  }


  let markerElement =
    marker.getElement();

  let markerParagraph =
    markerElement;


  while (
    markerParagraph &&
    markerParagraph.getType() !==
      DocumentApp.ElementType.PARAGRAPH
  ) {
    markerParagraph =
      markerParagraph.getParent();
  }


  if (!markerParagraph) {
    throw new Error(
      'Не удалось определить место вставки таблицы.'
    );
  }


  const insertIndex =
    body.getChildIndex(
      markerParagraph
    );

  markerParagraph.removeFromParent();


  const table =
    body.insertTable(
      insertIndex,
      snapshot.values
    );


  // ==========================================
  // ШИРИНЫ КОЛОНОК
  // ==========================================

  const totalSourceWidthPt =
    snapshot.columnWidthsPx
      .reduce(
        (sum, px) =>
          sum + px * 0.75,
        0
      );

  const widthScale =
    totalSourceWidthPt >
      CORP_TKP_CFG.DOC_TABLE_MAX_WIDTH_PT
      ? CORP_TKP_CFG.DOC_TABLE_MAX_WIDTH_PT /
        totalSourceWidthPt
      : 1;


  for (
    let c = 0;
    c < snapshot.columnWidthsPx.length;
    c++
  ) {
    const widthPt =
      Math.max(
        24,
        snapshot.columnWidthsPx[c] *
          0.75 *
          widthScale
      );

    try {
      table.setColumnWidth(
        c,
        widthPt
      );
    } catch (error) {
      try {
        table
          .getRow(0)
          .getCell(c)
          .setWidth(widthPt);
      } catch (innerError) {}
    }
  }


  // Общая рамка таблицы.
  try {
    table.setBorderWidth(0.5);
    table.setBorderColor('#777777');
  } catch (error) {}


  // ==========================================
  // СТРОКИ + ЯЧЕЙКИ
  // ==========================================

  for (
    let r = 0;
    r < snapshot.values.length;
    r++
  ) {
    const docRow =
      table.getRow(r);


    // Sheets использует пиксели, Docs — points.
    // 1 px ≈ 0.75 pt.
    try {
      docRow.setMinimumHeight(
        Math.max(
          12,
          snapshot.rowHeightsPx[r] *
            0.75
        )
      );
    } catch (error) {}


    for (
      let c = 0;
      c < CORP_TKP_CFG.TABLE_COLS;
      c++
    ) {
      const cell =
        docRow.getCell(c);


      // Фон.
      const background =
        snapshot.backgrounds[r][c];

      if (
        background &&
        background !== '#ffffff'
      ) {
        try {
          cell.setBackgroundColor(
            background
          );
        } catch (error) {}
      }


      // Небольшие внутренние поля,
      // чтобы таблица не "распухала".
      try {
        cell
          .setPaddingTop(2)
          .setPaddingBottom(2)
          .setPaddingLeft(3)
          .setPaddingRight(3);
      } catch (error) {}


      // Вертикальное выравнивание.
      try {
        cell.setVerticalAlignment(
          mapSheetVerticalAlignmentToDoc_(
            snapshot.verticalAlignments[r][c]
          )
        );
      } catch (error) {}


      // Горизонтальное выравнивание
      // применяем ко всем параграфам внутри ячейки.
      const paragraphAlignment =
        mapSheetHorizontalAlignmentToDoc_(
          snapshot.horizontalAlignments[r][c]
        );

      for (
        let childIndex = 0;
        childIndex < cell.getNumChildren();
        childIndex++
      ) {
        const child =
          cell.getChild(childIndex);

        if (
          child.getType() ===
            DocumentApp.ElementType.PARAGRAPH
        ) {
          child
            .asParagraph()
            .setAlignment(
              paragraphAlignment
            )
            .setSpacingBefore(0)
            .setSpacingAfter(0)
            .setLineSpacing(1);
        }
      }


      // Текстовое оформление.
      try {
        const text =
          cell.editAsText();

        const fontSize =
          Number(
            snapshot.fontSizes[r][c]
          );

        if (
          Number.isFinite(fontSize) &&
          fontSize > 0
        ) {
          text.setFontSize(
            Math.max(
              6,
              Math.min(
                fontSize,
                11
              )
            )
          );
        }


        const fontFamily =
          snapshot.fontFamilies[r][c];

        if (fontFamily) {
          text.setFontFamily(
            fontFamily
          );
        }


        const fontColor =
          snapshot.fontColors[r][c];

        if (fontColor) {
          text.setForegroundColor(
            fontColor
          );
        }


        text.setBold(
          String(
            snapshot.fontWeights[r][c]
          ).toLowerCase() ===
            'bold'
        );


        text.setItalic(
          String(
            snapshot.fontStyles[r][c]
          ).toLowerCase() ===
            'italic'
        );
      } catch (error) {}
    }


    // ==========================================
    // ФОТО
    // ==========================================

    const photoBlob =
      snapshot.photoBlobs[r];

    if (photoBlob) {
      const photoCell =
        docRow.getCell(
          CORP_TKP_CFG
            .PHOTO_COL_IN_TABLE -
            1
        );

      insertPhotoIntoDocTableCell_(
        photoCell,
        photoBlob,
        snapshot.columnWidthsPx[
          CORP_TKP_CFG
            .PHOTO_COL_IN_TABLE -
            1
        ] *
          0.75 *
          widthScale,
        snapshot.rowHeightsPx[r] *
          0.75
      );
    }
  }


  body.insertParagraph(
    insertIndex + 1,
    ''
  );
}


function insertPhotoIntoDocTableCell_(
  cell,
  blob,
  columnWidthPt,
  rowHeightPt
) {
  cell.clear();

  const paragraph =
    cell.appendParagraph('');

  paragraph
    .setAlignment(
      DocumentApp
        .HorizontalAlignment
        .CENTER
    )
    .setSpacingBefore(0)
    .setSpacingAfter(0);


  try {
    const image =
      paragraph.appendInlineImage(
        blob
      );

    const originalWidth =
      image.getWidth();

    const originalHeight =
      image.getHeight();

    // Фото подгоняем именно по ширине столбца.
    // Высота считается пропорционально, поэтому фото не искажается.
    const targetWidth =
      Math.max(
        20,
        columnWidthPt - 6
      );


    if (
      originalWidth > 0 &&
      originalHeight > 0
    ) {
      const scale =
        targetWidth /
        originalWidth;

      image.setWidth(
        Math.round(
          targetWidth
        )
      );

      image.setHeight(
        Math.round(
          originalHeight * scale
        )
      );
    }
  } catch (error) {
    console.error(
      'Ошибка вставки фото в ТКП',
      error
    );
  }


  try {
    cell.setVerticalAlignment(
      DocumentApp
        .VerticalAlignment
        .CENTER
    );
  } catch (error) {}
}

function mapSheetHorizontalAlignmentToDoc_(
  alignment
) {
  const value =
    String(
      alignment || ''
    ).toLowerCase();

  if (value === 'center') {
    return DocumentApp
      .HorizontalAlignment
      .CENTER;
  }

  if (value === 'right') {
    return DocumentApp
      .HorizontalAlignment
      .RIGHT;
  }

  return DocumentApp
    .HorizontalAlignment
    .LEFT;
}


function mapSheetVerticalAlignmentToDoc_(
  alignment
) {
  const value =
    String(
      alignment || ''
    ).toLowerCase();

  if (
    value === 'middle' ||
    value === 'center'
  ) {
    return DocumentApp
      .VerticalAlignment
      .CENTER;
  }

  if (value === 'bottom') {
    return DocumentApp
      .VerticalAlignment
      .BOTTOM;
  }

  return DocumentApp
    .VerticalAlignment
    .TOP;
}


function getCorporateTkpDeliveryText_(sheet) {
  const config =
    getSheetConfig_(sheet);

  const terms =
    config.deliveryTerms || {};

  const type =
    String(
      terms.type || ''
    ).trim();

  const pickupAddress =
    (
      typeof DELIVERY_TERMS_CFG !== 'undefined' &&
      DELIVERY_TERMS_CFG.PICKUP_ADDRESS
    )
      ? DELIVERY_TERMS_CFG.PICKUP_ADDRESS
      : 'Московская область, г.о. Люберцы, п. Томилино, ул. Гаршина, д. 11.';


  if (
    type === 'PICKUP' ||
    (
      !type &&
      Number(config.deliveryTotal || 0) === 0
    )
  ) {
    return (
      'доставка осуществляется силами и за счёт Заказчика ' +
      'путём самовывоза со склада Поставщика по адресу: ' +
      pickupAddress
    );
  }


  if (type === 'MOSCOW') {
    const address =
      String(
        terms.address || ''
      ).trim();

    return address
      ? (
          'доставка осуществляется силами и за счёт Поставщика ' +
          'по адресу: ' +
          address +
          '.'
        )
      : 'доставка осуществляется силами и за счёт Поставщика.';
  }


  if (type === 'TO_TK') {
    const tkName =
      String(
        terms.tkName || ''
      ).trim();

    const address =
      String(
        terms.address || ''
      ).trim();

    let result =
      'доставка осуществляется силами и за счёт Поставщика ' +
      'до терминала транспортной компании';

    if (tkName) {
      result +=
        ' «' +
        tkName +
        '»';
    }

    if (address) {
      result +=
        ' по адресу: ' +
        address;
    }

    return result + '.';
  }


  if (type === 'BY_TK') {
    const tkName =
      String(
        terms.tkName || ''
      ).trim();

    const destination =
      String(
        terms.destination || ''
      ).trim();

    let result =
      'доставка осуществляется транспортной компанией';

    if (tkName) {
      result +=
        ' «' +
        tkName +
        '»';
    }

    if (destination) {
      result +=
        ' до ' +
        destination;
    }

    return result + '.';
  }


  // Если условия ещё не выбраны — не выдумываем их.
  return 'условия доставки не заданы.';
}


function getOfferCellImageBlob_(cell) {
  try {
    const value =
      cell.getValue();

    if (
      value &&
      value.valueType ===
        SpreadsheetApp.ValueType.IMAGE &&
      typeof value.getContentUrl ===
        'function'
    ) {
      const url =
        value.getContentUrl();

      if (!url) {
        return null;
      }

      const response =
        UrlFetchApp.fetch(
          url,
          {
            method: 'get',
            followRedirects: true,
            muteHttpExceptions: true
          }
        );

      const code =
        response.getResponseCode();

      if (
        code >= 200 &&
        code < 300
      ) {
        return response.getBlob();
      }
    }
  } catch (error) {
    console.error(
      'Не удалось прочитать фото из ' +
      cell.getA1Notation(),
      error
    );
  }

  return null;
}


function replaceParagraphStartingWith_(
  body,
  prefix,
  replacement
) {
  const paragraphs =
    body.getParagraphs();

  for (
    let i = 0;
    i < paragraphs.length;
    i++
  ) {
    const paragraph =
      paragraphs[i];

    const text =
      String(
        paragraph.getText()
      ).trim();

    if (
      text.startsWith(prefix)
    ) {
      paragraph.setText(
        replacement
      );

      return true;
    }
  }

  return false;
}


function extractCounterpartyFromOfferSheetName_(
  sheetName
) {
  let name =
    String(sheetName || '')
      .replace(
        /^(КП|ТЕНДЕР)\s*—\s*/i,
        ''
      )
      .trim();

  name =
    name.replace(
      /\s*—\s*\d{2}\.\d{2}\.\d{4}\s*$/,
      ''
    ).trim();

  return name || 'Контрагент';
}


function nextCorporateTkpNumber_(date) {
  const props =
    PropertiesService
      .getDocumentProperties();

  const current =
    Number(
      props.getProperty(
        'CORP_TKP_SEQUENCE'
      )
    ) || 0;

  const next =
    current + 1;

  props.setProperty(
    'CORP_TKP_SEQUENCE',
    String(next)
  );

  const serial =
    String(next).padStart(
      3,
      '0'
    );

  const datePart =
    Utilities.formatDate(
      date,
      CORP_TKP_CFG.TIME_ZONE,
      'dd.MM.yy'
    );

  return (
    serial +
    '-' +
    datePart +
    '-ПТ'
  );
}


function escapeReplacementText_(
  value
) {
  return String(value || '')
    .replace(/\\/g, '\\\\')
    .replace(/\$/g, '\\$');
}


function escapeHtml_(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
