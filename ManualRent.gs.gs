function handleManualRentEdit_(e) {

  if (!e || !e.range) {
    return false;
  }


  // Работаем только с одной ячейкой
  if (
    e.range.getNumRows() !== 1 ||
    e.range.getNumColumns() !== 1
  ) {
    return false;
  }


  const sheet =
    e.range.getSheet();

  const row =
    e.range.getRow();


  const type =
    inferSheetType_(sheet);


  if (!type) {
    return false;
  }


  const map =
    getRentColumnMap_(sheet);


  if (!map) {
    return false;
  }


  const rentColumn =
    rentColumnNumber_(
      map.rent
    );


  // Редактировали не колонку ренты
  if (
    e.range.getColumn() !==
    rentColumn
  ) {
    return false;
  }


  const layout =
    getLayout_(sheet);


  // Только товарные строки
  if (
    row < layout.firstRow ||
    row > layout.lastProductRow
  ) {
    return false;
  }


  // ==========================================
  // ЧИТАЕМ ЖЕЛАЕМУЮ РЕНТУ
  //
  // Можно:
  // 25%
  // 25
  // 0,25
  // ==========================================

  let targetRent =
    Number(
      e.range.getValue()
    );


  if (!Number.isFinite(targetRent)) {

    restoreRentFormula_(
      sheet,
      row,
      type
    );

    return true;
  }


  // Если ввели 25 → понимаем как 25%
  if (targetRent >= 1) {
    targetRent =
      targetRent / 100;
  }


  if (
    targetRent >= 1
  ) {

    restoreRentFormula_(
      sheet,
      row,
      type
    );


    SpreadsheetApp
      .getActive()
      .toast(
        'Рента должна быть меньше 100%.',
        'РЕНТА',
        4
      );


    return true;
  }


  // ==========================================
  // ДАННЫЕ СТРОКИ
  // ==========================================

  const quantity =
    Number(
      sheet
        .getRange(
          `${map.quantity}${row}`
        )
        .getValue()
    );


  const costLotVat =
    Number(
      sheet
        .getRange(
          `${map.costLotVat}${row}`
        )
        .getValue()
    );


  if (
    !Number.isFinite(quantity) ||
    quantity <= 0 ||
    !Number.isFinite(costLotVat) ||
    costLotVat <= 0
  ) {

    restoreRentFormula_(
      sheet,
      row,
      type
    );


    SpreadsheetApp
      .getActive()
      .toast(
        'Сначала укажите товар, себестоимость и количество.',
        'РЕНТА',
        4
      );


    return true;
  }


  // ==========================================
  // ДОСТАВКА ПО ЭТОЙ ПОЗИЦИИ
  //
  // Доставка уже распределена по физическому
  // объёму и от цены/ренты не зависит.
  // ==========================================

  const lineDelivery =
    Number(
      sheet
        .getRange(
          `${map.transport}${row}`
        )
        .getValue()
    ) || 0;


  // ==========================================
  // РАССЧИТЫВАЕМ НЕОБХОДИМУЮ ВЫРУЧКУ
  // ==========================================

  const denominator =
    1 - targetRent;


  if (denominator <= 0) {
    restoreRentFormula_(
      sheet,
      row,
      type
    );

    return true;
  }


  const requiredRevenue =
    (
      costLotVat +
      lineDelivery
    ) /
    denominator;


  if (
    !Number.isFinite(requiredRevenue) ||
    requiredRevenue <= 0
  ) {
    restoreRentFormula_(
      sheet,
      row,
      type
    );

    SpreadsheetApp
      .getActive()
      .toast(
        'Не удалось рассчитать цену для указанной ренты.',
        'РЕНТА',
        4
      );

    return true;
  }


  // ==========================================
  // ЦЕНА ЗА ЕДИНИЦУ
  // ==========================================

  const priceVat =
    Math.round(
      (
        requiredRevenue /
        quantity
      ) * 100
    ) / 100;


  const priceNoVat =
    Math.round(
      (
        priceVat /
        (1 + RENT_CFG.VAT)
      ) * 100
    ) / 100;


  // F = без НДС
  sheet
    .getRange(
      row,
      6
    )
    .setValue(
      priceNoVat
    );


  // G = с НДС
  sheet
    .getRange(
      row,
      7
    )
    .setValue(
      priceVat
    );




  // ==========================================
  // ВОЗВРАЩАЕМ ФОРМУЛУ РЕНТЫ
  // ==========================================

  restoreRentFormula_(
    sheet,
    row,
    type
  );


  SpreadsheetApp.flush();


  return true;
}



// =====================================================
// ВОЗВРАЩАЕМ ФОРМУЛУ В ЯЧЕЙКУ РЕНТЫ
// =====================================================

function restoreRentFormula_(
  sheet,
  row,
  type
) {

  if (
    type ===
    RENT_CFG.TYPE_NO_NMC
  ) {

    // M = N / K
    sheet
      .getRange(
        `M${row}`
      )
      .setFormula(
        `=N${row}/K${row}`
      );

  }


  if (
    type ===
    RENT_CFG.TYPE_NMC
  ) {

    // P = Q / M
    sheet
      .getRange(
        `P${row}`
      )
      .setFormula(
        `=Q${row}/M${row}`
      );

  }

}



// =====================================================
// A → 1, B → 2 ... P → 16
// =====================================================

function rentColumnNumber_(letter) {

  let result = 0;


  String(letter)
    .toUpperCase()
    .split('')
    .forEach(
      char => {

        result =
          result * 26 +
          char.charCodeAt(0) -
          64;

      }
    );


  return result;
}