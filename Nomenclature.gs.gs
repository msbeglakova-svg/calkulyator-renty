function onEdit(e) {

  if (!e || !e.range) {
    return;
  }

  const sheet =
    e.range.getSheet();

  const row =
    e.range.getRow();

  const column =
    e.range.getColumn();

  const sheetName =
    sheet.getName();


  // ==========================================
  // ПЕРЕИМЕНОВАНИЕ ЛИСТА ПО НАЗВАНИЮ В B2:G3
  // ==========================================

  if (
    handleCalculationSheetRename_(e)
  ) {
    return;
  }
try {
  handleQuantityNormalizeEdit_(e);
} catch (error) {
  SpreadsheetApp
    .getActiveSpreadsheet()
    .toast(
      error.message,
      'Ошибка количества',
      5
    );
}

  // ==========================================
  // РУЧНОЙ ВВОД РЕНТЫ
  // ==========================================

  if (
    handleManualRentEdit_(e)
  ) {
    return;
  }
  try {
  handleLogisticsEstimateEdit_(e);
} catch (error) {
  // Логистика не должна ломать основное редактирование.
}
try {
  if (
    handleManualReductionEdit_(e)
  ) {
    return;
  }
} catch (error) {
  SpreadsheetApp
    .getActive()
    .toast(
      error.message,
      'СНИЖЕНИЕ',
      5
    );

  return;
}
    // =====================================================
  // 1. НОМЕНКЛАТУРА → СЕБЕСТОИМОСТЬ
  //
  // Работает как при выборе одного товара,
  // так и при вставке сразу нескольких
  // наименований в колонку B.
  // =====================================================

  const editFirstColumn =
    e.range.getColumn();

  const editLastColumn =
    e.range.getLastColumn();


  // Проверяем, затронула ли вставка колонку B
const touchesNomenclature =
  editFirstColumn === 2 &&
  editLastColumn === 2;

  const isCalculationSheet =
    !!inferSheetType_(sheet) &&
    sheetName !== '_ШАБЛОН_С_НМЦ' &&
    sheetName !== '_ШАБЛОН_БЕЗ_НМЦ';


  if (
    touchesNomenclature &&
    isCalculationSheet
  ) {

    const layout =
      getLayout_(sheet);


    // Обрабатываем только реальные
    // товарные строки.
    const firstEditedRow =
      Math.max(
        e.range.getRow(),
        layout.firstRow
      );


    const lastEditedRow =
      Math.min(
        e.range.getLastRow(),
        layout.lastProductRow
      );


    // Если изменение вообще не попало
    // в товарные строки — идём дальше.
    if (
      firstEditedRow <=
      lastEditedRow
    ) {

      const ss =
        sheet.getParent();


      const catalog =
        ss.getSheetByName(
          'НОМЕНКЛАТУРА'
        );


      if (!catalog) {

        SpreadsheetApp
          .getActive()
          .toast(
            'Не найден лист НОМЕНКЛАТУРА',
            'Ошибка',
            5
          );

        return;
      }


      const catalogLastRow =
        catalog.getLastRow();


      if (
        catalogLastRow < 2
      ) {

        sheet
          .getRange(
            firstEditedRow,
            4,
            lastEditedRow -
              firstEditedRow +
              1,
            1
          )
          .clearContent();

        return;
      }


      // ==========================================
      // Один раз читаем всю номенклатуру
      //
      // A = название
      // B = себестоимость без НДС
      // ==========================================

      const catalogValues =
        catalog
          .getRange(
            2,
            1,
            catalogLastRow - 1,
            2
          )
          .getValues();


      const costMap =
        new Map();


      for (
        let i = 0;
        i < catalogValues.length;
        i++
      ) {

        const catalogName =
          normalizeText_(
            catalogValues[i][0]
          );


        if (!catalogName) {
          continue;
        }


        costMap.set(
          catalogName,
          catalogValues[i][1]
        );
      }


      // ==========================================
      // Читаем все вставленные названия
      // из колонки B
      // ==========================================

      const numberOfRows =
        lastEditedRow -
        firstEditedRow +
        1;


      const productNames =
        sheet
          .getRange(
            firstEditedRow,
            2,
            numberOfRows,
            1
          )
          .getDisplayValues();


      const costsToWrite = [];

      let notFoundCount = 0;
      let emptyCostCount = 0;


      for (
        let i = 0;
        i < productNames.length;
        i++
      ) {

        const selectedName =
          normalizeText_(
            productNames[i][0]
          );


        // Если название очищено —
        // себестоимость тоже очищаем.
        if (!selectedName) {

          costsToWrite.push(
            ['']
          );

          continue;
        }


        // Товар не найден
        if (
          !costMap.has(
            selectedName
          )
        ) {

          costsToWrite.push(
            ['']
          );

          notFoundCount++;

          continue;
        }


        const cost =
          costMap.get(
            selectedName
          );


        // Товар есть,
        // но себестоимость не заполнена
        if (
          cost === '' ||
          cost === null
        ) {

          costsToWrite.push(
            ['']
          );

          emptyCostCount++;

          continue;
        }


        // Всё хорошо
        costsToWrite.push(
          [cost]
        );
      }


      // ==========================================
      // Записываем сразу весь диапазон D
      // одним действием
      // ==========================================

      sheet
        .getRange(
          firstEditedRow,
          4,
          numberOfRows,
          1
        )
        .setValues(
          costsToWrite
        );


      // ==========================================
      // Сообщаем только если были проблемы
      // ==========================================

      if (
        notFoundCount > 0 ||
        emptyCostCount > 0
      ) {

        const messages = [];


        if (
          notFoundCount > 0
        ) {

          messages.push(
            `не найдено товаров: ${notFoundCount}`
          );

        }


        if (
          emptyCostCount > 0
        ) {

          messages.push(
            `без себестоимости: ${emptyCostCount}`
          );

        }


        SpreadsheetApp
          .getActive()
          .toast(
            messages.join(', '),
            'НОМЕНКЛАТУРА',
            5
          );

      }


      return;
    }
  }



  // =====================================================
// 2. ЦЕНЫ БЕЗ НДС / С НДС
//
// F изменили → G = F × 1,2
// G изменили → F = G / 1,2
// =====================================================

if (
  (column === 6 || column === 7) &&
  row >= 5 &&
  (
    sheetName.startsWith('С НМЦ') ||
    sheetName.startsWith('Без НМЦ')
  )
) {

  const enteredValue =
    Number(
      e.range.getValue()
    );


  // ==========================================
  // F = цена без НДС
  // → считаем G
  // ==========================================

  if (column === 6) {

    const priceVatCell =
      sheet.getRange(
        row,
        7
      );


    if (
      Number.isFinite(enteredValue) &&
      enteredValue > 0
    ) {

      const priceVat =
        enteredValue *
        (1 + RENT_CFG.VAT);


      priceVatCell.setValue(
        Math.round(
          priceVat * 100
        ) / 100
      );

    } else if (
      e.range.getValue() === ''
    ) {

      priceVatCell.clearContent();

    }

  }


  // ==========================================
  // G = цена с НДС
  // → считаем F
  // ==========================================

  if (column === 7) {

    const priceNoVatCell =
      sheet.getRange(
        row,
        6
      );


    if (
      Number.isFinite(enteredValue) &&
      enteredValue > 0
    ) {

      const priceNoVat =
        enteredValue /
        (1 + RENT_CFG.VAT);


      priceNoVatCell.setValue(
        Math.round(
          priceNoVat * 100
        ) / 100
      );

    } else if (
      e.range.getValue() === ''
    ) {

      priceNoVatCell.clearContent();

    }

  }


  // Цена меняется — доставка не трогается.
  // Она закреплена за физическим объёмом позиции.
  return;
}


    // Общего перерасчёта доставки на прочих правках нет.
    return;
  }





/**
 * Нормализация названий товаров.
 */
function normalizeText_(value) {

  return String(
    value || ''
  )
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

}