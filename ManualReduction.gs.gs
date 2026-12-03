// =====================================================
// РУЧНОЕ ИЗМЕНЕНИЕ СНИЖЕНИЯ ОТНОСИТЕЛЬНО НМЦ
//
// Работает ТОЛЬКО на расчётах "С НМЦ".
// Колонка I = снижение относительно НМЦ.
// Формула в I: =(H5-G5)/H5
//
// Пользователь может ввести:
// 15%
// 15
// 0,15
//
// После ввода:
// - пересчитывается G (цена с НДС)
// - пересчитывается F (цена без НДС)
// - при необходимости перераспределяется доставка
// - в I возвращается формула
// =====================================================

function handleManualReductionEdit_(e) {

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


  // Только расчёты С НМЦ
  if (
    type !==
    RENT_CFG.TYPE_NMC
  ) {
    return false;
  }


  const map =
    getRentColumnMap_(sheet);


  if (!map) {
    return false;
  }


  // В расчёте С НМЦ:
  // I = снижение относительно НМЦ
  const reductionColumn =
    9;


  // Редактировали не колонку I
  if (
    e.range.getColumn() !==
    reductionColumn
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
  // ЕСЛИ ЯЧЕЙКУ ОЧИСТИЛИ
  // ==========================================

  const rawValue =
    e.range.getValue();


  if (
    rawValue === '' ||
    rawValue === null
  ) {

    restoreReductionFormula_(
      sheet,
      row
    );


    return true;
  }


  // ==========================================
  // ЧИТАЕМ ЖЕЛАЕМОЕ СНИЖЕНИЕ
  //
  // Можно:
  // 15%
  // 15
  // 0,15
  // ==========================================

  let targetReduction =
    Number(
      rawValue
    );


  if (
    !Number.isFinite(
      targetReduction
    )
  ) {

    restoreReductionFormula_(
      sheet,
      row
    );


    SpreadsheetApp
      .getActive()
      .toast(
        'Не удалось распознать снижение.',
        'СНИЖЕНИЕ',
        4
      );


    return true;
  }


  // Если ввели 15 → понимаем как 15%
  if (
    targetReduction >= 1
  ) {
    targetReduction =
      targetReduction / 100;
  }


  if (
    targetReduction < 0 ||
    targetReduction >= 1
  ) {

    restoreReductionFormula_(
      sheet,
      row
    );


    SpreadsheetApp
      .getActive()
      .toast(
        'Снижение должно быть от 0% до менее чем 100%.',
        'СНИЖЕНИЕ',
        4
      );


    return true;
  }


  // ==========================================
  // НМЦ ЗА ЕДИНИЦУ С НДС
  //
  // H = НМЦ
  // ==========================================

  const nmcVat =
    Number(
      sheet
        .getRange(
          `H${row}`
        )
        .getValue()
    );


  if (
    !Number.isFinite(nmcVat) ||
    nmcVat <= 0
  ) {

    restoreReductionFormula_(
      sheet,
      row
    );


    SpreadsheetApp
      .getActive()
      .toast(
        'Сначала укажите НМЦ за единицу в колонке H.',
        'СНИЖЕНИЕ',
        4
      );


    return true;
  }


  // ==========================================
  // РАССЧИТЫВАЕМ ЦЕНУ
  //
  // I = (H - G) / H
  //
  // значит:
  // G = H × (1 - I)
  // ==========================================

  const priceVat =
    Math.round(
      (
        nmcVat *
        (
          1 -
          targetReduction
        )
      ) *
      100
    ) /
    100;


  const priceNoVat =
    Math.round(
      (
        priceVat /
        (
          1 +
          RENT_CFG.VAT
        )
      ) *
      100
    ) /
    100;


  // F = цена без НДС
  sheet
    .getRange(
      row,
      6
    )
    .setValue(
      priceNoVat
    );


  // G = цена с НДС
  sheet
    .getRange(
      row,
      7
    )
    .setValue(
      priceVat
    );


  // Цена изменилась, но доставка по объёму остаётся прежней.


  // ==========================================
  // ВОЗВРАЩАЕМ ФОРМУЛУ СНИЖЕНИЯ
  // ==========================================

  restoreReductionFormula_(
    sheet,
    row
  );


  SpreadsheetApp.flush();


  return true;
}



// =====================================================
// ВОЗВРАЩАЕМ ФОРМУЛУ В КОЛОНКУ I
// =====================================================

function restoreReductionFormula_(
  sheet,
  row
) {

  sheet
    .getRange(
      `I${row}`
    )
    .setFormula(
      `=(H${row}-G${row})/H${row}`
    );

}
