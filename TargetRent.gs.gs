function setTargetRent() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  if (!inferSheetType_(sheet)) {
    SpreadsheetApp
      .getUi()
      .alert('Это не лист расчёта.');
    return;
  }

  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    'Целевая рента',
    'Введите ренту в процентах.\nНапример: 25',
    ui.ButtonSet.OK_CANCEL
  );

  if (
    response.getSelectedButton() !==
    ui.Button.OK
  ) {
    return;
  }


  // -------------------------
  // ЧИТАЕМ ПРОЦЕНТ
  // -------------------------

  let text = response
    .getResponseText()
    .trim()
    .replace('%', '')
    .replace(/\s/g, '')
    .replace(',', '.');

  const percent = Number(text);

  if (
    !Number.isFinite(percent) ||
    percent <= 0 ||
    percent >= 100
  ) {
    ui.alert(
      'Введите процент больше 0 и меньше 100.\nНапример: 25'
    );
    return;
  }

  const targetRent =
    percent / 100;


  // -------------------------
  // ТОВАРНЫЕ СТРОКИ
  // -------------------------

  const layout =
    getLayout_(sheet);

  const rows = [];

  const incompleteRows = [];

  let totalCostVat = 0;


  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {

    // B = номенклатура
    const product =
      String(
        sheet
          .getRange(row, 2)
          .getDisplayValue()
      ).trim();


    // C = количество
    const quantity =
      Number(
        sheet
          .getRange(row, 3)
          .getValue()
      );


    // D = себестоимость без НДС
    const costNoVat =
      Number(
        sheet
          .getRange(row, 4)
          .getValue()
      );


    /*
     * Полностью пустые строки просто игнорируем.
     */
    if (
      !product &&
      !quantity &&
      !costNoVat
    ) {
      continue;
    }


    /*
     * Если строка используется,
     * но нет количества или себестоимости —
     * цену корректно рассчитать нельзя.
     */
    if (
      !Number.isFinite(quantity) ||
      quantity <= 0 ||
      !Number.isFinite(costNoVat) ||
      costNoVat <= 0
    ) {
      incompleteRows.push(row);
      continue;
    }


    const costVat =
      costNoVat *
      quantity *
      (1 + RENT_CFG.VAT);


    totalCostVat +=
      costVat;


    rows.push({
      row: row,
      quantity: quantity,
      costNoVat: costNoVat,
      costVat: costVat
    });
  }


  // -------------------------
  // ПРОВЕРКИ
  // -------------------------

  if (incompleteRows.length > 0) {
    ui.alert(
      'Не могу рассчитать целевую ренту.\n\n' +
      'Проверь количество и себестоимость в строках:\n' +
      incompleteRows.join(', ')
    );

    return;
  }


  if (
    rows.length === 0 ||
    totalCostVat <= 0
  ) {
    ui.alert(
      'Нет заполненных позиций для расчёта.'
    );

    return;
  }


  // -------------------------
  // ДОСТАВКА
  // -------------------------

  const map =
    getRentColumnMap_(sheet);

  const config =
    getSheetConfig_(sheet);


  // Доставка уже фиксирована по объёму.
  // Если она включена, убеждаемся, что распределение
  // актуально перед расчётом целевой ренты.
  if (
    config.deliveryMode ===
      RENT_CFG.DELIVERY_TOTAL &&
    typeof applyDeliveryToAllRows_ ===
      'function'
  ) {
    applyDeliveryToAllRows_(
      sheet
    );

    SpreadsheetApp.flush();
  }


  // -------------------------
  // СТАВИМ ЦЕНЫ ПО КАЖДОЙ СТРОКЕ
  // -------------------------

  rows.forEach(item => {
    const lineDelivery =
      map
        ? (
            Number(
              sheet
                .getRange(
                  `${map.transport}${item.row}`
                )
                .getValue()
            ) || 0
          )
        : 0;


    const requiredRevenue =
      (
        item.costVat +
        lineDelivery
      ) /
      (1 - targetRent);


    const finalPriceVat =
      Math.round(
        (
          requiredRevenue /
          item.quantity
        ) *
        100
      ) /
      100;


    const finalPriceNoVat =
      Math.round(
        (
          finalPriceVat /
          (1 + RENT_CFG.VAT)
        ) *
        100
      ) /
      100;


    sheet
      .getRange(
        item.row,
        6
      )
      .setValue(
        finalPriceNoVat
      );


    sheet
      .getRange(
        item.row,
        7
      )
      .setValue(
        finalPriceVat
      );
  });


  SpreadsheetApp.flush();


  SpreadsheetApp.flush();


  ui.alert(
    'Готово',
    `Цены рассчитаны под целевую ренту ${percent}%.\n\nТеперь цены в колонке F можно редактировать вручную — рента будет пересчитываться автоматически.`,
    ui.ButtonSet.OK
  );
}