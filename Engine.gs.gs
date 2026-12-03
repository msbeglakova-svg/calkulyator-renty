function getBaseFormulaColumns_(type) {
  if (type === RENT_CFG.TYPE_NMC) {
    // I, N и O зависят от режима НМЦ/доставки
    return ['E', 'G', 'J', 'K', 'L', 'M', 'P', 'Q', 'R'];
  }

  // L — транспорт, поэтому отдельно
  return ['E', 'G', 'H', 'I', 'J', 'K', 'M', 'N', 'O'];
}


function copyFormulaFromTemplate_(
  template,
  sourceRow,
  column,
  targetSheet,
  targetRow
) {
  const source = template.getRange(`${column}${sourceRow}`);

  if (!source.getFormula()) {
    return;
  }

  source.copyTo(
    targetSheet.getRange(`${column}${targetRow}`),
    SpreadsheetApp.CopyPasteType.PASTE_FORMULA,
    false
  );
}


function restoreBaseFormulasForRow_(sheet, row) {
  const type = inferSheetType_(sheet);
  const template = getTemplateForSheet_(sheet);

  const columns = getBaseFormulaColumns_(type);

  columns.forEach(column => {
    copyFormulaFromTemplate_(
      template,
      5,
      column,
      sheet,
      row
    );
  });
}


function applyScenarioOverridesForRow_(
  sheet,
  row,
  config,
  layout
) {
  const type = inferSheetType_(sheet);

  if (type === RENT_CFG.TYPE_NMC) {

    // НМЦ
    if (config.nmcMode === RENT_CFG.NMC_ITEMS) {
      copyFormulaFromTemplate_(
        getTemplateForSheet_(sheet),
        5,
        'I',
        sheet,
        row
      );

      copyFormulaFromTemplate_(
        getTemplateForSheet_(sheet),
        5,
        'N',
        sheet,
        row
      );

    } else {
      // Общая НМЦ всего лота:
      // строковое снижение и строковая НМЦ не считаются.
      sheet.getRange(`I${row}`).clearContent();
      sheet.getRange(`N${row}`).clearContent();
    }


    // ДОСТАВКА
    if (
      config.deliveryMode ===
      RENT_CFG.DELIVERY_TOTAL
    ) {
      sheet
        .getRange(`O${row}`)
        .setFormula(
          `=IF(M${row}="","",IFERROR(${config.deliveryTotal}*M${row}/$M$${layout.totalRow},0))`
        );
    } else {
      sheet.getRange(`O${row}`).clearContent();
    }

    return;
  }


  // БЕЗ НМЦ — доставка находится в L
  if (
    config.deliveryMode ===
    RENT_CFG.DELIVERY_TOTAL
  ) {
    sheet
      .getRange(`L${row}`)
      .setFormula(
        `=IF(K${row}="","",IFERROR(${config.deliveryTotal}*K${row}/$K$${layout.totalRow},0))`
      );
  } else {
    sheet.getRange(`L${row}`).clearContent();
  }
}


function renumberProducts_(sheet) {
  const layout = getLayout_(sheet);

  let number = 1;

  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    sheet.getRange(row, 1).setValue(number++);
  }

  function updateSummaryOnly_(sheet) {
  const type = inferSheetType_(sheet);
  const config = getSheetConfig_(sheet);
  const layout = getLayout_(sheet);

  const first = layout.firstRow;
  const last = layout.lastProductRow;
  const total = layout.totalRow;
  const avg = layout.avgRow;


  if (type === RENT_CFG.TYPE_NMC) {

    sheet
      .getRange(`J${total}`)
      .setFormula(`=SUM(J${first}:J${last})`);

    sheet
      .getRange(`K${total}`)
      .setFormula(`=SUM(K${first}:K${last})`);

    sheet
      .getRange(`L${total}`)
      .setFormula(`=SUM(L${first}:L${last})`);

    sheet
      .getRange(`M${total}`)
      .setFormula(`=SUM(M${first}:M${last})`);

    if (config.nmcMode === RENT_CFG.NMC_ITEMS) {
      sheet
        .getRange(`N${total}`)
        .setFormula(`=SUM(N${first}:N${last})`);
    } else {
      sheet
        .getRange(`N${total}`)
        .setValue(config.nmcTotal);
    }

    sheet
      .getRange(`O${total}`)
      .setFormula(`=SUM(O${first}:O${last})`);

    sheet
      .getRange(`Q${total}`)
      .setFormula(`=SUM(Q${first}:Q${last})`);


    // Средняя рента — именно как требует руководство
    sheet
      .getRange(`P${avg}`)
      .setFormula(
        `=IFERROR(AVERAGE(P${first}:P${last}),"")`
      );


    // Сравнение всего лота с НМЦ
    sheet
      .getRange('N2')
      .setFormula(
        `=IF(OR(N${total}="",N${total}=0),"",N${total}-M${total})`
      );

    sheet
      .getRange('N3')
      .setFormula(
        `=IFERROR((N${total}-M${total})/N${total},"")`
      );

    return;
  }


  // БЕЗ НМЦ

  sheet
    .getRange(`H${total}`)
    .setFormula(`=SUM(H${first}:H${last})`);

  sheet
    .getRange(`I${total}`)
    .setFormula(`=SUM(I${first}:I${last})`);

  sheet
    .getRange(`J${total}`)
    .setFormula(`=SUM(J${first}:J${last})`);

  sheet
    .getRange(`K${total}`)
    .setFormula(`=SUM(K${first}:K${last})`);

  sheet
    .getRange(`L${total}`)
    .setFormula(`=SUM(L${first}:L${last})`);

  sheet
    .getRange(`N${total}`)
    .setFormula(`=SUM(N${first}:N${last})`);

  sheet
    .getRange(`M${avg}`)
    .setFormula(
      `=IFERROR(AVERAGE(M${first}:M${last}),"")`
    );
}
function copyRowFormat_(
  template,
  sourceRow,
  sheet,
  targetRow,
  lastColumn
) {
  template
    .getRange(sourceRow, 1, 1, lastColumn)
    .copyTo(
      sheet.getRange(targetRow, 1, 1, lastColumn),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );

  sheet.setRowHeight(
    targetRow,
    template.getRowHeight(sourceRow)
  );
}


function restoreFormattingOnly_(sheet) {
  const template = getTemplateForSheet_(sheet);

  const layout = getLayout_(sheet);
  const templateLayout = getLayout_(template);

  const lastColumn = template.getLastColumn();


  // ШИРИНЫ СТОЛБЦОВ
  for (let column = 1; column <= lastColumn; column++) {
    sheet.setColumnWidth(
      column,
      template.getColumnWidth(column)
    );
  }


  // ШАПКА 1–4
  for (let row = 1; row <= 4; row++) {
    copyRowFormat_(
      template,
      row,
      sheet,
      row,
      lastColumn
    );
  }


  // ТОВАРНЫЙ БЛОК
  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    let sourceStyleRow;

    if (row === layout.firstRow) {
      // первая позиция
      sourceStyleRow = 5;

    } else if (row === layout.lastProductRow) {
      // последняя позиция
      sourceStyleRow = 11;

    } else {
      // обычная внутренняя строка
      sourceStyleRow = 6;
    }

    copyRowFormat_(
      template,
      sourceStyleRow,
      sheet,
      row,
      lastColumn
    );
  }


  // ИТОГ
  copyRowFormat_(
    template,
    templateLayout.totalRow,
    sheet,
    layout.totalRow,
    lastColumn
  );


  // СРЕДНЯЯ РЕНТА
  copyRowFormat_(
    template,
    templateLayout.avgRow,
    sheet,
    layout.avgRow,
    lastColumn
  );


  sheet.setFrozenRows(
    template.getFrozenRows()
  );

  sheet.setFrozenColumns(
    template.getFrozenColumns()
  );
}


function restoreActiveFormattingOnly() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  if (!inferSheetType_(sheet)) {
    SpreadsheetApp
      .getUi()
      .alert('Это не лист расчёта.');
    return;
  }

  restoreFormattingOnly_(sheet);

  SpreadsheetApp
    .getUi()
    .alert('Оформление восстановлено.');
}
function restoreActiveFormulasOnly() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  if (!inferSheetType_(sheet)) {
    SpreadsheetApp
      .getUi()
      .alert('Это не лист расчёта.');
    return;
  }

  const layout = getLayout_(sheet);
  const config = getSheetConfig_(sheet);

  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    restoreBaseFormulasForRow_(sheet, row);

    applyScenarioOverridesForRow_(
      sheet,
      row,
      config,
      layout
    );
  }

  updateSummaryOnly_(sheet);

  SpreadsheetApp
    .getUi()
    .alert(
      'Расчётные формулы восстановлены. Вводимые вручную данные не изменены.'
    );
}
function applyScenarioToAllRows_(sheet) {
  const layout = getLayout_(sheet);
  const config = getSheetConfig_(sheet);

  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    applyScenarioOverridesForRow_(
      sheet,
      row,
      config,
      layout
    );
  }
}
function updateSummaryOnly_(sheet) {
  const type = inferSheetType_(sheet);
  const config = getSheetConfig_(sheet);
  const layout = getLayout_(sheet);

  const first = layout.firstRow;
  const last = layout.lastProductRow;
  const total = layout.totalRow;
  const avg = layout.avgRow;


  // =========================
  // С НМЦ
  // =========================
  if (type === RENT_CFG.TYPE_NMC) {

    sheet.getRange(`J${total}`)
      .setFormula(`=SUM(J${first}:J${last})`);

    sheet.getRange(`K${total}`)
      .setFormula(`=SUM(K${first}:K${last})`);

    sheet.getRange(`L${total}`)
      .setFormula(`=SUM(L${first}:L${last})`);

    sheet.getRange(`M${total}`)
      .setFormula(`=SUM(M${first}:M${last})`);


    if (config.nmcMode === RENT_CFG.NMC_ITEMS) {
      sheet.getRange(`N${total}`)
        .setFormula(`=SUM(N${first}:N${last})`);
    } else {
      sheet.getRange(`N${total}`)
        .setValue(config.nmcTotal);
    }


    sheet.getRange(`O${total}`)
      .setFormula(`=SUM(O${first}:O${last})`);

    sheet.getRange(`Q${total}`)
      .setFormula(`=SUM(Q${first}:Q${last})`);


    // Средняя рента — как требует начальство
    sheet.getRange(`P${avg}`)
      .setFormula(
        `=IFERROR(AVERAGE(P${first}:P${last}),"")`
      );


    // Общая сумма отклонения от НМЦ
    sheet.getRange('N2')
      .setFormula(
        `=IF(OR(N${total}="",N${total}=0),"",N${total}-M${total})`
      );

    // Общее снижение от НМЦ
    sheet.getRange('N3')
      .setFormula(
        `=IFERROR((N${total}-M${total})/N${total},"")`
      );

    return;
  }


  // =========================
  // БЕЗ НМЦ
  // =========================

  sheet.getRange(`H${total}`)
    .setFormula(`=SUM(H${first}:H${last})`);

  sheet.getRange(`I${total}`)
    .setFormula(`=SUM(I${first}:I${last})`);

  sheet.getRange(`J${total}`)
    .setFormula(`=SUM(J${first}:J${last})`);

  sheet.getRange(`K${total}`)
    .setFormula(`=SUM(K${first}:K${last})`);

  sheet.getRange(`L${total}`)
    .setFormula(`=SUM(L${first}:L${last})`);

  sheet.getRange(`N${total}`)
    .setFormula(`=SUM(N${first}:N${last})`);

  // Средняя рента
  sheet.getRange(`M${avg}`)
    .setFormula(
      `=IFERROR(AVERAGE(M${first}:M${last}),"")`
    );
}
function copyTemplateRowStyle_(
  sheet,
  templateRow,
  targetRow
) {
  const template = getTemplateForSheet_(sheet);
  const lastColumn = template.getLastColumn();

  template
    .getRange(templateRow, 1, 1, lastColumn)
    .copyTo(
      sheet.getRange(targetRow, 1, 1, lastColumn),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );

  sheet.setRowHeight(
    targetRow,
    template.getRowHeight(templateRow)
  );
}
function restoreActiveFormattingOnly() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  if (!inferSheetType_(sheet)) {
    SpreadsheetApp
      .getUi()
      .alert('Это не лист расчёта.');
    return;
  }

  restoreFormattingOnly_(sheet);

  SpreadsheetApp
    .getUi()
    .alert(
      'Оформление восстановлено. Формулы и данные не изменялись.'
    );
}
function restoreActiveFormulasOnly() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  if (!inferSheetType_(sheet)) {
    SpreadsheetApp
      .getUi()
      .alert('Это не лист расчёта.');
    return;
  }

  const layout =
    getLayout_(sheet);

  const config =
    getSheetConfig_(sheet);


  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    restoreBaseFormulasForRow_(
      sheet,
      row
    );

    applyScenarioOverridesForRow_(
      sheet,
      row,
      config,
      layout
    );
  }


  updateSummaryOnly_(sheet);


  SpreadsheetApp
    .getUi()
    .alert(
      'Формулы восстановлены.'
    );
}
}
