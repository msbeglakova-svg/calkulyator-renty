/**
 * ROWS — FAST SAFE V2
 *
 * Исправление предыдущей быстрой версии:
 * - НЕ используем setFormulasR1C1() на всём прямоугольнике строки;
 * - формулы читаются из эталонной строки 5 один раз;
 * - каждая формульная КОЛОНКА заполняется одним вызовом на весь блок;
 * - пустые/ручные колонки не затрагиваются;
 * - оформление, высота и валидации сохраняются;
 * - сценарии, доставка и итоги остаются по прежней логике.
 */


// =====================================================
// ОДНА СТРОКА — совместимость со старым кодом
// =====================================================

function copyTemplateProductRow_(sheet, targetRow) {
  copyTemplateProductRows_(
    sheet,
    targetRow,
    1
  );
}


// =====================================================
// БЫСТРОЕ КОПИРОВАНИЕ БЛОКА ТОВАРНЫХ СТРОК
// =====================================================

function copyTemplateProductRows_(
  sheet,
  startRow,
  count
) {
  const template =
    getTemplateForSheet_(sheet);

  const sourceRow = 5;

  const lastColumn =
    template.getLastColumn();

  const endRow =
    startRow + count - 1;

  const sourceRange =
    template.getRange(
      sourceRow,
      1,
      1,
      lastColumn
    );

  const targetRange =
    sheet.getRange(
      startRow,
      1,
      count,
      lastColumn
    );


  // ==========================================
  // 1. ОФОРМЛЕНИЕ
  // ==========================================

  sourceRange.copyFormatToRange(
    sheet.getSheetId(),
    1,
    lastColumn,
    startRow,
    endRow
  );


  // ==========================================
  // 2. ВЫСОТА СТРОК
  // ==========================================

  sheet.setRowHeights(
    startRow,
    count,
    template.getRowHeight(
      sourceRow
    )
  );


  // ==========================================
  // 3. ВАЛИДАЦИИ
  //
  // ВАЖНО:
  // в шаблоне есть правило вида
  // =Таблица1[Наименование].
  //
  // Google Sheets умеет ХРАНИТЬ такое правило
  // после импорта Excel, но setDataValidations()
  // не умеет заново создавать его из объекта.
  //
  // Поэтому НЕ пересобираем validation rules,
  // а копируем их как есть через PASTE_DATA_VALIDATION.
  // Это сохраняет рабочее правило без ошибки.
  // ==========================================

  for (
    let r = 0;
    r < count;
    r++
  ) {
    sourceRange.copyTo(
      sheet.getRange(
        startRow + r,
        1,
        1,
        lastColumn
      ),
      SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,
      false
    );
  }


  // ==========================================
  // 4. НОВЫЕ СТРОКИ ПУСТЫЕ
  // ==========================================

  targetRange.clearContent();


  // ==========================================
  // 5. ФОРМУЛЫ
  //
  // ВАЖНО:
  // не пишем матрицу на весь диапазон.
  // Берём только реально формульные колонки.
  // На каждую такую колонку — один setFormulasR1C1().
  // ==========================================

  const sourceFormulas =
    sourceRange
      .getFormulasR1C1()[0];


  for (
    let col = 1;
    col <= lastColumn;
    col++
  ) {
    const formulaR1C1 =
      sourceFormulas[
        col - 1
      ];


    if (!formulaR1C1) {
      continue;
    }


    const formulas = [];


    for (
      let r = 0;
      r < count;
      r++
    ) {
      formulas.push([
        formulaR1C1
      ]);
    }


    sheet
      .getRange(
        startRow,
        col,
        count,
        1
      )
      .setFormulasR1C1(
        formulas
      );
  }


  // Один flush на весь блок:
  // формулы гарантированно записаны до применения сценария.
  SpreadsheetApp.flush();
}


// =====================================================
// ПЕРЕНУМЕРАЦИЯ
// =====================================================

function renumberProducts_(sheet) {
  const layout =
    getLayout_(sheet);


  const count =
    layout.lastProductRow -
    layout.firstRow +
    1;


  if (
    count <= 0
  ) {
    return;
  }


  const values = [];


  for (
    let i = 0;
    i < count;
    i++
  ) {
    values.push([
      i + 1
    ]);
  }


  sheet
    .getRange(
      layout.firstRow,
      1,
      count,
      1
    )
    .setValues(
      values
    );
}


// =====================================================
// ДОБАВИТЬ НЕСКОЛЬКО ПОЗИЦИЙ
// =====================================================

function addMultipleProductRows() {
  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getActiveSheet();


  if (
    !inferSheetType_(sheet)
  ) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Это не лист расчёта.'
      );

    return;
  }


  const ui =
    SpreadsheetApp.getUi();


  const response =
    ui.prompt(
      'Добавить несколько позиций',
      'Сколько позиций добавить?',
      ui.ButtonSet.OK_CANCEL
    );


  if (
    response.getSelectedButton() !==
    ui.Button.OK
  ) {
    return;
  }


  const count =
    Number(
      response
        .getResponseText()
        .trim()
    );


  if (
    !Number.isInteger(count) ||
    count < 1
  ) {
    ui.alert(
      'Введите целое число больше 0.'
    );

    return;
  }


  if (
    count > 200
  ) {
    ui.alert(
      'За один раз можно добавить максимум 200 позиций.'
    );

    return;
  }


  const oldLayout =
    getLayout_(sheet);


  const firstNewRow =
    oldLayout.totalRow;


  // Все физические строки вставляем сразу.
  sheet.insertRowsBefore(
    oldLayout.totalRow,
    count
  );


  // Формат + validation + формулы сразу на весь блок.
  copyTemplateProductRows_(
    sheet,
    firstNewRow,
    count
  );


  // Сценарную логику НЕ переписываем.
  for (
    let i = 0;
    i < count;
    i++
  ) {
    applyScenarioToRow_(
      sheet,
      firstNewRow + i
    );
  }


  // Доставка — один раз после всех новых строк.
  const config =
    getSheetConfig_(sheet);


  if (
    config.deliveryMode ===
    RENT_CFG.DELIVERY_TOTAL
  ) {
    applyDeliveryToAllRows_(
      sheet
    );
  }


  renumberProducts_(
    sheet
  );


  refreshCalculationTotals_(
    sheet
  );

  // Только обновление отображения логистики после сдвига товарных строк.
  // Не запускаем повторное распределение доставки и не пересчитываем цены.
  if (typeof updateDeliveryTermsDisplay_ === 'function') {
    try {
      updateDeliveryTermsDisplay_(sheet);
    } catch (error) {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        'Не удалось обновить отображение логистики: ' + error.message,
        'ЛОГИСТИКА', 6
      );
    }
  }


  sheet.setActiveRange(
    sheet.getRange(
      firstNewRow,
      2
    )
  );
}


// =====================================================
// ДОБАВИТЬ ОДНУ ПОЗИЦИЮ
// =====================================================

function addProductRow() {
  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getActiveSheet();


  if (
    !inferSheetType_(sheet)
  ) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Это не лист расчёта.'
      );

    return;
  }


  const oldLayout =
    getLayout_(sheet);


  sheet.insertRowBefore(
    oldLayout.totalRow
  );


  const newRow =
    oldLayout.totalRow;


  copyTemplateProductRows_(
    sheet,
    newRow,
    1
  );


  applyScenarioToRow_(
    sheet,
    newRow
  );


  const config =
    getSheetConfig_(sheet);


  if (
    config.deliveryMode ===
    RENT_CFG.DELIVERY_TOTAL
  ) {
    applyDeliveryToAllRows_(
      sheet
    );
  }


  // В старом файле было два renumberProducts_ подряд.
  // Оставляем один.
  renumberProducts_(
    sheet
  );


  refreshCalculationTotals_(
    sheet
  );

  // Только обновление отображения логистики после сдвига товарных строк.
  // Не запускаем повторное распределение доставки и не пересчитываем цены.
  if (typeof updateDeliveryTermsDisplay_ === 'function') {
    try {
      updateDeliveryTermsDisplay_(sheet);
    } catch (error) {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        'Не удалось обновить отображение логистики: ' + error.message,
        'ЛОГИСТИКА', 6
      );
    }
  }


  sheet.setActiveRange(
    sheet.getRange(
      newRow,
      2
    )
  );
}


// =====================================================
// УДАЛИТЬ ПОЗИЦИЮ
// =====================================================

function deleteProductRow() {
  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getActiveSheet();


  if (
    !inferSheetType_(sheet)
  ) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Это не лист расчёта.'
      );

    return;
  }


  const layout =
    getLayout_(sheet);


  const row =
    sheet
      .getActiveRange()
      .getRow();


  if (
    row < layout.firstRow ||
    row > layout.lastProductRow
  ) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Выдели любую ячейку товарной позиции, которую нужно удалить.'
      );

    return;
  }


  if (
    layout.lastProductRow ===
    layout.firstRow
  ) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Последнюю товарную строку удалить нельзя.'
      );

    return;
  }


  sheet.deleteRow(
    row
  );


  renumberProducts_(
    sheet
  );


  const config =
    getSheetConfig_(sheet);


  if (
    config.deliveryMode ===
    RENT_CFG.DELIVERY_TOTAL
  ) {
    applyDeliveryToAllRows_(
      sheet
    );
  }


  refreshCalculationTotals_(
    sheet
  );

  // Только обновление отображения логистики после сдвига товарных строк.
  // Не запускаем повторное распределение доставки и не пересчитываем цены.
  if (typeof updateDeliveryTermsDisplay_ === 'function') {
    try {
      updateDeliveryTermsDisplay_(sheet);
    } catch (error) {
      SpreadsheetApp.getActiveSpreadsheet().toast(
        'Не удалось обновить отображение логистики: ' + error.message,
        'ЛОГИСТИКА', 6
      );
    }
  }
}
