function getLayout_(sheet) {
  const found = sheet
    .createTextFinder('ср рента')
    .matchEntireCell(true)
    .findNext();

  if (!found) {
    throw new Error(
      `На листе "${sheet.getName()}" не найдена строка "ср рента".`
    );
  }

  const avgRow = found.getRow();
  const totalRow = avgRow - 1;

  return {
    firstRow: RENT_CFG.FIRST_PRODUCT_ROW,
    lastProductRow: totalRow - 1,
    totalRow: totalRow,
    avgRow: avgRow
  };
}


function getTemplateForSheet_(sheet) {
  const ss = sheet.getParent();
  const type = inferSheetType_(sheet);

  if (type === RENT_CFG.TYPE_NMC) {
    return ss.getSheetByName(RENT_CFG.TEMPLATE_NMC);
  }

  if (type === RENT_CFG.TYPE_NO_NMC) {
    return ss.getSheetByName(RENT_CFG.TEMPLATE_NO_NMC);
  }

  throw new Error('Не удалось определить тип расчёта.');
}


function restoreFormatting_(sheet) {
  const template = getTemplateForSheet_(sheet);

  if (!template) {
    throw new Error('Не найден эталонный лист.');
  }

  const targetLayout = getLayout_(sheet);
  const templateLayout = getLayout_(template);

  const lastColumn = template.getLastColumn();

  // Ширина столбцов — всегда строго как у оригинала.
  for (let col = 1; col <= lastColumn; col++) {
    sheet.setColumnWidth(
      col,
      template.getColumnWidth(col)
    );
  }

  // Первые 4 строки.
  for (let row = 1; row <= 4; row++) {
    template
      .getRange(row, 1, 1, lastColumn)
      .copyTo(
        sheet.getRange(row, 1, 1, lastColumn),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );

    sheet.setRowHeight(
      row,
      template.getRowHeight(row)
    );
  }

  // Все товарные строки оформляются по эталонной строке 5.
  for (
    let row = targetLayout.firstRow;
    row <= targetLayout.lastProductRow;
    row++
  ) {
    template
      .getRange(
        templateLayout.firstRow,
        1,
        1,
        lastColumn
      )
      .copyTo(
        sheet.getRange(row, 1, 1, lastColumn),
        SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
        false
      );

    template
      .getRange(
        templateLayout.firstRow,
        1,
        1,
        lastColumn
      )
      .copyTo(
        sheet.getRange(row, 1, 1, lastColumn),
        SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION,
        false
      );

    sheet.setRowHeight(
      row,
      template.getRowHeight(
        templateLayout.firstRow
      )
    );
  }

  // Итоговая строка.
  template
    .getRange(
      templateLayout.totalRow,
      1,
      1,
      lastColumn
    )
    .copyTo(
      sheet.getRange(
        targetLayout.totalRow,
        1,
        1,
        lastColumn
      ),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );

  sheet.setRowHeight(
    targetLayout.totalRow,
    template.getRowHeight(
      templateLayout.totalRow
    )
  );

  // Средняя рента.
  template
    .getRange(
      templateLayout.avgRow,
      1,
      1,
      lastColumn
    )
    .copyTo(
      sheet.getRange(
        targetLayout.avgRow,
        1,
        1,
        lastColumn
      ),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );

  sheet.setRowHeight(
    targetLayout.avgRow,
    template.getRowHeight(
      templateLayout.avgRow
    )
  );

  sheet.setFrozenRows(
    template.getFrozenRows()
  );

  sheet.setFrozenColumns(
    template.getFrozenColumns()
  );
}


function repairSheet_(sheet) {
  const type = inferSheetType_(sheet);

  if (!type) return;

  const layout = getLayout_(sheet);
  const config = getSheetConfig_(sheet);

  restoreFormatting_(sheet);

  // Нумерация.
  let number = 1;

  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    sheet.getRange(row, 1).setValue(number++);
  }

  if (type === RENT_CFG.TYPE_NMC) {
    applyNmcFormulas_(sheet, layout, config);
  } else {
    applyNoNmcFormulas_(sheet, layout, config);
  }

  SpreadsheetApp.flush();
}


function applyNoNmcFormulas_(sheet, layout, config) {
  const vatMultiplier = 1 + RENT_CFG.VAT;

  for (
    let r = layout.firstRow;
    r <= layout.lastProductRow;
    r++
  ) {
    // E — с/с с НДС
    sheet
      .getRange(`E${r}`)
      .setFormula(
        `=IF(D${r}="","",D${r}*${vatMultiplier})`
      );

    // G — цена с НДС
    sheet
      .getRange(`G${r}`)
      .setFormula(
        `=IF(F${r}="","",F${r}*${vatMultiplier})`
      );

    // H — общая с/с с НДС
    sheet
      .getRange(`H${r}`)
      .setFormula(
        `=IF(OR(C${r}="",E${r}=""),"",C${r}*E${r})`
      );

    // I — лот без НДС
    sheet
      .getRange(`I${r}`)
      .setFormula(
        `=IF(OR(C${r}="",F${r}=""),"",C${r}*F${r})`
      );

    // K — лот с НДС
    sheet
      .getRange(`K${r}`)
      .setFormula(
        `=IF(OR(C${r}="",G${r}=""),"",C${r}*G${r})`
      );

    // J — сумма НДС
    sheet
      .getRange(`J${r}`)
      .setFormula(
        `=IF(K${r}="","",K${r}-I${r})`
      );

    // L — транспорт
    if (
      config.deliveryMode ===
      RENT_CFG.DELIVERY_TOTAL
    ) {
      sheet
        .getRange(`L${r}`)
        .setFormula(
          `=IF(K${r}="","",IFERROR(${config.deliveryTotal}*K${r}/$K$${layout.totalRow},0))`
        );
    } else {
      sheet.getRange(`L${r}`).clearContent();
    }

    // N — прибыль
    sheet
      .getRange(`N${r}`)
      .setFormula(
        `=IF(K${r}="","",K${r}-H${r}-IF(L${r}="",0,L${r}))`
      );

    // M — рента
    sheet
      .getRange(`M${r}`)
      .setFormula(
        `=IFERROR(N${r}/K${r},"")`
      );

    // O — наценка
    sheet
      .getRange(`O${r}`)
      .setFormula(
        `=IFERROR(N${r}/(H${r}+IF(L${r}="",0,L${r})),"")`
      );
  }

  const first = layout.firstRow;
  const last = layout.lastProductRow;
  const total = layout.totalRow;
  const avg = layout.avgRow;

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

  // Не подменяем среднюю ренту рентой лота.
  sheet.getRange(`M${total}`).clearContent();
  sheet.getRange(`O${total}`).clearContent();

  // То, что требует начальство.
  sheet
    .getRange(`M${avg}`)
    .setFormula(
      `=IFERROR(AVERAGE(M${first}:M${last}),"")`
    );
}


function applyNmcFormulas_(sheet, layout, config) {
  const vatMultiplier = 1 + RENT_CFG.VAT;

  for (
    let r = layout.firstRow;
    r <= layout.lastProductRow;
    r++
  ) {
    // E — с/с с НДС
    sheet
      .getRange(`E${r}`)
      .setFormula(
        `=IF(D${r}="","",D${r}*${vatMultiplier})`
      );

    // G — цена с НДС
    sheet
      .getRange(`G${r}`)
      .setFormula(
        `=IF(F${r}="","",F${r}*${vatMultiplier})`
      );

    if (
      config.nmcMode ===
      RENT_CFG.NMC_ITEMS
    ) {
      // I — снижение относительно НМЦ позиции
      sheet
        .getRange(`I${r}`)
        .setFormula(
          `=IFERROR((H${r}-G${r})/H${r},"")`
        );

      // N — НМЦ позиции всего
      sheet
        .getRange(`N${r}`)
        .setFormula(
          `=IF(OR(C${r}="",H${r}=""),"",C${r}*H${r})`
        );
    } else {
      // При общей НМЦ по лоту строки НМЦ не выдумываем.
      sheet.getRange(`I${r}`).clearContent();
      sheet.getRange(`N${r}`).clearContent();
    }

    // J — общая с/с
    sheet
      .getRange(`J${r}`)
      .setFormula(
        `=IF(OR(C${r}="",E${r}=""),"",C${r}*E${r})`
      );

    // K — лот без НДС
    sheet
      .getRange(`K${r}`)
      .setFormula(
        `=IF(OR(C${r}="",F${r}=""),"",C${r}*F${r})`
      );

    // M — наш лот с НДС
    sheet
      .getRange(`M${r}`)
      .setFormula(
        `=IF(OR(C${r}="",G${r}=""),"",C${r}*G${r})`
      );

    // L — НДС
    sheet
      .getRange(`L${r}`)
      .setFormula(
        `=IF(M${r}="","",M${r}-K${r})`
      );

    // O — транспорт
    if (
      config.deliveryMode ===
      RENT_CFG.DELIVERY_TOTAL
    ) {
      sheet
        .getRange(`O${r}`)
        .setFormula(
          `=IF(M${r}="","",IFERROR(${config.deliveryTotal}*M${r}/$M$${layout.totalRow},0))`
        );
    } else {
      sheet.getRange(`O${r}`).clearContent();
    }

    // Q — прибыль
    sheet
      .getRange(`Q${r}`)
      .setFormula(
        `=IF(M${r}="","",M${r}-J${r}-IF(O${r}="",0,O${r}))`
      );

    // P — рента
    sheet
      .getRange(`P${r}`)
      .setFormula(
        `=IFERROR(Q${r}/M${r},"")`
      );

    // R — наценка
    sheet
      .getRange(`R${r}`)
      .setFormula(
        `=IFERROR(Q${r}/(J${r}+IF(O${r}="",0,O${r})),"")`
      );
  }

  const first = layout.firstRow;
  const last = layout.lastProductRow;
  const total = layout.totalRow;
  const avg = layout.avgRow;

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

  if (
    config.nmcMode ===
    RENT_CFG.NMC_ITEMS
  ) {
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

  sheet.getRange(`I${total}`).clearContent();
  sheet.getRange(`P${total}`).clearContent();
  sheet.getRange(`R${total}`).clearContent();

  // Средняя рента, как требует руководство.
  sheet
    .getRange(`P${avg}`)
    .setFormula(
      `=IFERROR(AVERAGE(P${first}:P${last}),"")`
    );

  // Верхний блок НМЦ.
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

    function restoreColumnWidthsOnly_(targetSheet, templateSheet) {
  const lastColumn = templateSheet.getLastColumn();

  for (let col = 1; col <= lastColumn; col++) {
    targetSheet.setColumnWidth(
      col,
      templateSheet.getColumnWidth(col)
    );
  }

  // При необходимости восстанавливаем высоты строк
  const lastRow = Math.min(
    targetSheet.getMaxRows(),
    templateSheet.getMaxRows()
  );

  for (let row = 1; row <= lastRow; row++) {
    targetSheet.setRowHeight(
      row,
      templateSheet.getRowHeight(row)
    );
  }

  targetSheet.setFrozenRows(
    templateSheet.getFrozenRows()
  );

  targetSheet.setFrozenColumns(
    templateSheet.getFrozenColumns()
  );
}
function restoreColumnWidthsOnly_(targetSheet, templateSheet) {
  const lastColumn = templateSheet.getLastColumn();

  for (let col = 1; col <= lastColumn; col++) {
    targetSheet.setColumnWidth(
      col,
      templateSheet.getColumnWidth(col)
    );
  }

  const lastRow = Math.min(
    targetSheet.getMaxRows(),
    templateSheet.getMaxRows()
  );

  for (let row = 1; row <= lastRow; row++) {
    targetSheet.setRowHeight(
      row,
      templateSheet.getRowHeight(row)
    );
  }

  targetSheet.setFrozenRows(
    templateSheet.getFrozenRows()
  );

  targetSheet.setFrozenColumns(
    templateSheet.getFrozenColumns()
  );
}
}