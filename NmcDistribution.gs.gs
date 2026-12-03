// =====================================================
// ОРИЕНТИРОВОЧНОЕ РАСПРЕДЕЛЕНИЕ ОБЩЕЙ НМЦ
//
// Общая НМЦ распределяется пропорционально
// текущей стоимости каждой позиции в лоте.
//
// С НМЦ:
// G = наша цена с НДС за единицу
// H = ориентировочная НМЦ с НДС за единицу
// I = снижение относительно НМЦ
// M = наша стоимость строки с НДС
// N = общая НМЦ лота в итоговой строке
//
// Номенклатуру / себестоимость / транспорт /
// ренту / цены функция НЕ меняет.
// =====================================================


function distributeActiveTotalNmc() {

  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getActiveSheet();


  // ===================================================
  // ТОЛЬКО РАСЧЁТ "С НМЦ"
  // ===================================================

  if (
    inferSheetType_(sheet) !==
    RENT_CFG.TYPE_NMC
  ) {

    SpreadsheetApp
      .getUi()
      .alert(
        'Откройте расчёт "С НМЦ".'
      );

    return;
  }


  const config =
    getSheetConfig_(sheet);


  // ===================================================
  // ТОЛЬКО РЕЖИМ ОБЩЕЙ НМЦ
  // ===================================================

  if (
    config.nmcMode !==
    RENT_CFG.NMC_TOTAL
  ) {

    SpreadsheetApp
      .getUi()
      .alert(
        'Сначала выберите:\n\n' +
        'РЕНТА → НМЦ → Общая НМЦ лота'
      );

    return;
  }


  const layout =
    getLayout_(sheet);


  // ===================================================
  // ПОЛУЧАЕМ ОБЩУЮ НМЦ
  // ===================================================

  let totalNmc =
    Number(
      config.nmcTotal
    );


  // Страховка:
  // если config почему-то пуст,
  // берём общую НМЦ из итоговой N.
  if (
    !Number.isFinite(totalNmc) ||
    totalNmc <= 0
  ) {

    totalNmc =
      Number(
        sheet
          .getRange(
            layout.totalRow,
            14
          )
          .getValue()
      );

  }


  if (
    !Number.isFinite(totalNmc) ||
    totalNmc <= 0
  ) {

    SpreadsheetApp
      .getUi()
      .alert(
        'Не задана общая НМЦ лота.'
      );

    return;
  }


  // ===================================================
  // СОБИРАЕМ ПОЗИЦИИ
  // ===================================================

  const items = [];

  let totalLotVat = 0;


  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {

    const productName =
      String(
        sheet
          .getRange(row, 2)
          .getDisplayValue()
      ).trim();


    // Пустая строка
    if (!productName) {

      // Убираем возможные старые H/I
      sheet
        .getRange(
          row,
          8,
          1,
          2
        )
        .clearContent();

      continue;
    }


    const quantity =
      Number(
        sheet
          .getRange(row, 3)
          .getValue()
      );


    const priceVat =
      Number(
        sheet
          .getRange(row, 7)
          .getValue()
      );


    // M = стоимость строки с НДС
    const lineLotVat =
      Number(
        sheet
          .getRange(row, 13)
          .getValue()
      );


    if (
      !Number.isFinite(quantity) ||
      quantity <= 0
    ) {

      SpreadsheetApp
        .getUi()
        .alert(
          'Не указано количество:\n\n' +
          productName +
          '\n\nСтрока ' +
          row
        );

      return;
    }


    if (
      !Number.isFinite(priceVat) ||
      priceVat <= 0
    ) {

      SpreadsheetApp
        .getUi()
        .alert(
          'Не указана цена с НДС:\n\n' +
          productName +
          '\n\nСтрока ' +
          row
        );

      return;
    }


    if (
      !Number.isFinite(lineLotVat) ||
      lineLotVat <= 0
    ) {

      SpreadsheetApp
        .getUi()
        .alert(
          'Не рассчитана стоимость строки с НДС:\n\n' +
          productName +
          '\n\nСтрока ' +
          row
        );

      return;
    }


    items.push({
      row,
      quantity,
      priceVat,
      lineLotVat
    });


    totalLotVat +=
      lineLotVat;

  }


  if (
    items.length === 0 ||
    totalLotVat <= 0
  ) {

    SpreadsheetApp
      .getUi()
      .alert(
        'Нет заполненных товарных позиций.'
      );

    return;
  }


  // ===================================================
  // КОЭФФИЦИЕНТ
  //
  // Например:
  //
  // НМЦ = 550 000
  // наш лот = 988 445,70
  //
  // coefficient ≈ 0,55643
  // ===================================================

  const coefficient =
    totalNmc /
    totalLotVat;


  // ===================================================
  // РАСПРЕДЕЛЯЕМ
  // ===================================================

  items.forEach(
    item => {

      /*
       * Доля позиции:
       *
       * lineLotVat / totalLotVat
       *
       * НМЦ строки:
       *
       * totalNmc × доля
       */

      const lineNmc =
        totalNmc *
        item.lineLotVat /
        totalLotVat;


      /*
       * H =
       * ориентировочная НМЦ
       * с НДС за единицу
       */

      const unitNmc =
        lineNmc /
        item.quantity;


      sheet
        .getRange(
          item.row,
          8
        )
        .setValue(
          unitNmc
        )
        .setNumberFormat(
          '#,##0.00'
        );


      /*
       * I =
       * снижение относительно
       *
       * Считаем В Apps Script,
       * а не формулой в ячейке,
       * чтобы не ловить проблемы локали.
       */

      const reduction =
        (
          unitNmc -
          item.priceVat
        ) /
        unitNmc;


      sheet
        .getRange(
          item.row,
          9
        )
        .setValue(
          reduction
        )
        .setNumberFormat(
          '0.00%'
        );

    }
  );


  // ===================================================
  // ВЕРХНИЙ БЛОК НМЦ
  // ===================================================

  if (
    typeof updateNmcTopBlock_ ===
    'function'
  ) {

    updateNmcTopBlock_(
      sheet
    );

  }


  SpreadsheetApp.flush();


  // ===================================================
  // СООБЩЕНИЕ
  // ===================================================

  SpreadsheetApp
    .getActive()
    .toast(
      'НМЦ распределена пропорционально стоимости лота.',
      'НМЦ',
      5
    );

}