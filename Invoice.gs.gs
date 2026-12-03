function createInvoiceSheet() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sourceSheet =
    ss.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();


  // Работаем только с расчётом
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


  const safeCounterparty =
    counterparty
      .replace(/[\\\/?*\[\]:]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();


  const baseName =
    `СЧЕТ — ${safeCounterparty} — ${date}`;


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
  // СОЗДАЁМ ОТДЕЛЬНЫЙ ЛИСТ
  // ==========================================

  const invoiceSheet =
    ss.insertSheet(sheetName);


  // ==========================================
  // ЗАГОЛОВОК
  // ==========================================

  invoiceSheet
    .getRange('A1:G1')
    .merge();

  invoiceSheet
    .getRange('A1')
    .setValue('СЧЁТ')
    .setFontWeight('bold')
    .setFontSize(16)
    .setHorizontalAlignment('center');


  invoiceSheet
    .getRange('A2:G2')
    .merge();

  invoiceSheet
    .getRange('A2')
    .setValue(counterparty)
    .setFontWeight('bold')
    .setHorizontalAlignment('center');


  invoiceSheet
    .getRange('A3:G3')
    .merge();

  invoiceSheet
    .getRange('A3')
    .setValue(`Дата: ${date}`)
    .setHorizontalAlignment('center');


  // ==========================================
  // ШАПКА
  // ==========================================

  const headerRow = 5;

  const headers = [
    '№',
    'Наименование',
    'Количество',
    'Цена без НДС',
    'Цена с НДС',
    'Сумма без НДС',
    'Сумма с НДС'
  ];


  invoiceSheet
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
  // ЧИТАЕМ ПОЗИЦИИ ИЗ РАСЧЁТА
  // ==========================================

  const layout =
    getLayout_(sourceSheet);

  const products = [];


  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    const name =
      String(
        sourceSheet
          .getRange(row, 2)
          .getDisplayValue()
      ).trim();


    if (!name) {
      continue;
    }


    const quantity =
      Number(
        sourceSheet
          .getRange(row, 3)
          .getValue()
      ) || 0;


    const priceNoVat =
      Number(
        sourceSheet
          .getRange(row, 6)
          .getValue()
      ) || 0;


    const priceVat =
      Number(
        sourceSheet
          .getRange(row, 7)
          .getValue()
      ) || 0;


    products.push({
      name: name,
      quantity: quantity,
      priceNoVat: priceNoVat,
      priceVat: priceVat
    });
  }


  if (products.length === 0) {
    ss.deleteSheet(invoiceSheet);

    ui.alert(
      'В расчёте нет заполненных позиций.'
    );

    return;
  }


  // ==========================================
  // ЗАПОЛНЯЕМ ТАБЛИЦУ
  // ==========================================

  const firstDataRow =
    headerRow + 1;


  const values =
    products.map(
      (product, index) => [

        index + 1,

        product.name,

        product.quantity,

        product.priceNoVat,

        product.priceVat,

        product.quantity *
          product.priceNoVat,

        product.quantity *
          product.priceVat
      ]
    );


  invoiceSheet
    .getRange(
      firstDataRow,
      1,
      values.length,
      7
    )
    .setValues(values);


  const lastDataRow =
    firstDataRow +
    products.length -
    1;


  // ==========================================
  // СЧИТАЕМ ИТОГИ ЧИСЛАМИ
  // ==========================================

  const goodsNoVat =
    products.reduce(
      (sum, product) =>
        sum +
        product.quantity *
        product.priceNoVat,
      0
    );


  const goodsVat =
    products.reduce(
      (sum, product) =>
        sum +
        product.quantity *
        product.priceVat,
      0
    );


  // ==========================================
  // ДОСТАВКА — ТОЛЬКО СПРАВОЧНО
  // ==========================================

  const config =
    getSheetConfig_(sourceSheet);


  let deliveryVat = 0;


  if (
    config.deliveryMode ===
    RENT_CFG.DELIVERY_TOTAL
  ) {
    deliveryVat =
      Number(config.deliveryTotal) || 0;
  }


  const deliveryNoVat =
    deliveryVat > 0
      ? deliveryVat / (1 + RENT_CFG.VAT)
      : 0;


  // ВАЖНО:
  // доставка уже зашита в цены позиций,
  // поэтому второй раз к ИТОГО не прибавляется.
  const totalNoVat =
    goodsNoVat;


  const totalVat =
    goodsVat;


  // ==========================================
  // БЛОК ИТОГОВ
  // ==========================================

  const summaryStart =
    lastDataRow + 2;


  const summary = [
    [
      'Стоимость товаров без НДС',
      goodsNoVat
    ],
    [
      'Стоимость товаров с НДС',
      goodsVat
    ],
    [
      'Доставка без НДС',
      deliveryNoVat
    ],
    [
      'Доставка с НДС',
      deliveryVat
    ],
    [
      'ИТОГО без НДС',
      totalNoVat
    ],
    [
      'ИТОГО с НДС',
      totalVat
    ]
  ];


  summary.forEach(
    (item, index) => {

      const row =
        summaryStart + index;


      invoiceSheet
        .getRange(
          row,
          5
        )
        .setValue(
          item[0]
        );


      invoiceSheet
        .getRange(
          row,
          6,
          1,
          2
        )
        .merge();


      invoiceSheet
        .getRange(
          row,
          6
        )
        .setValue(
          item[1]
        );
    }
  );


  // Жирным два финальных итога
  invoiceSheet
    .getRange(
      summaryStart + 4,
      5,
      2,
      3
    )
    .setFontWeight('bold');


  // ==========================================
  // ПУБЛИЧНЫЕ КОММЕРЧЕСКИЕ УСЛОВИЯ
  // ==========================================

  const publicTerms =
    buildPublicOrderTerms_(
      sourceSheet
    );

  saveDocumentTermsSnapshot_(
    invoiceSheet,
    publicTerms
  );

  appendPublicDocumentTermsBlock_(
    invoiceSheet,
    summaryStart + summary.length + 1,
    publicTerms
  );


  // ==========================================
  // ОФОРМЛЕНИЕ
  // ==========================================

  invoiceSheet
    .getRange(
      headerRow,
      1,
      lastDataRow - headerRow + 1,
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


  invoiceSheet
    .getRange(
      summaryStart,
      5,
      summary.length,
      3
    )
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true
    );


  invoiceSheet
    .getRange(
      firstDataRow,
      3,
      products.length,
      1
    )
    .setNumberFormat('0');


  invoiceSheet
    .getRange(
      firstDataRow,
      4,
      products.length,
      4
    )
    .setNumberFormat('#,##0.00');


  invoiceSheet
    .getRange(
      summaryStart,
      6,
      summary.length,
      1
    )
    .setNumberFormat('#,##0.00');


  invoiceSheet
    .getRange(
      firstDataRow,
      1,
      products.length,
      1
    )
    .setHorizontalAlignment('center');


  invoiceSheet
    .getRange(
      firstDataRow,
      2,
      products.length,
      1
    )
    .setWrap(true)
    .setVerticalAlignment('middle');


  // ==========================================
  // ШИРИНЫ
  // ==========================================

  invoiceSheet.setColumnWidth(1, 45);
  invoiceSheet.setColumnWidth(2, 420);
  invoiceSheet.setColumnWidth(3, 90);
  invoiceSheet.setColumnWidth(4, 120);
  invoiceSheet.setColumnWidth(5, 120);
  invoiceSheet.setColumnWidth(6, 130);
  invoiceSheet.setColumnWidth(7, 130);


  invoiceSheet.setFrozenRows(
    headerRow
  );


  ss.setActiveSheet(
    invoiceSheet
  );


  ui.alert(
    'Готово',
    'Счёт сформирован на отдельном листе.',
    ui.ButtonSet.OK
  );
}
