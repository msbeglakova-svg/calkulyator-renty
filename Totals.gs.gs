// =====================================================
// ОБНОВЛЕНИЕ ИТОГОВОЙ СТРОКИ
//
// Вызывается после добавления / удаления товаров.
//
// Не трогает товарные строки.
// Не трогает цены.
// Не трогает себестоимость.
// Не трогает ручную ренту.
//
// Только обновляет диапазоны итоговой строки.
// =====================================================

function refreshCalculationTotals_(sheet) {

  const type =
    inferSheetType_(sheet);


  if (!type) {
    return;
  }


  const layout =
    getLayout_(sheet);


  const firstRow =
    layout.firstRow;

  const lastRow =
    layout.lastProductRow;

  const totalRow =
    layout.totalRow;


  // ==========================================
  // БЕЗ НМЦ
  // ==========================================

  if (
    type ===
    RENT_CFG.TYPE_NO_NMC
  ) {

    // H = себестоимость с НДС
    sheet
      .getRange(`H${totalRow}`)
      .setFormula(
        `=SUM(H${firstRow}:H${lastRow})`
      );


    // I = ЛОТ без НДС
    sheet
      .getRange(`I${totalRow}`)
      .setFormula(
        `=SUM(I${firstRow}:I${lastRow})`
      );


    // J = НДС
    sheet
      .getRange(`J${totalRow}`)
      .setFormula(
        `=SUM(J${firstRow}:J${lastRow})`
      );


    // K = ЛОТ с НДС
    sheet
      .getRange(`K${totalRow}`)
      .setFormula(
        `=SUM(K${firstRow}:K${lastRow})`
      );


    // L = транспорт
    sheet
      .getRange(`L${totalRow}`)
      .setFormula(
        `=SUM(L${firstRow}:L${lastRow})`
      );


    // N = прибыль
    sheet
      .getRange(`N${totalRow}`)
      .setFormula(
        `=SUM(N${firstRow}:N${lastRow})`
      );


    // M = итоговая рента
    sheet
      .getRange(`M${totalRow}`)
      .setFormula(
        `=N${totalRow}/K${totalRow}`
      );


    // O = итоговая наценка
    sheet
      .getRange(`O${totalRow}`)
      .setFormula(
        `=N${totalRow}/(H${totalRow}+L${totalRow})`
      );


    // Средняя рента строкой ниже
    const averageRow =
      totalRow + 1;


    sheet
      .getRange(`M${averageRow}`)
      .setFormula(
        `=AVERAGE(M${firstRow}:M${lastRow})`
      );


    return;
  }


  // ==========================================
  // С НМЦ
  // ==========================================

  if (
    type ===
    RENT_CFG.TYPE_NMC
  ) {

    const config =
      getSheetConfig_(sheet);


    /*
     * До изменений запоминаем НМЦ,
     * если она уже была введена общей суммой.
     */
    const currentTotalNmc =
      Number(
        sheet
          .getRange(
            totalRow,
            14
          )
          .getValue()
      );


    // I = среднее снижение
    sheet
      .getRange(`I${totalRow}`)
      .setFormula(
        `=AVERAGE(I${firstRow}:I${lastRow})`
      );


    // J = себестоимость с НДС
    sheet
      .getRange(`J${totalRow}`)
      .setFormula(
        `=SUM(J${firstRow}:J${lastRow})`
      );


    // K = ЛОТ без НДС
    sheet
      .getRange(`K${totalRow}`)
      .setFormula(
        `=SUM(K${firstRow}:K${lastRow})`
      );


    // L = НДС
    sheet
      .getRange(`L${totalRow}`)
      .setFormula(
        `=SUM(L${firstRow}:L${lastRow})`
      );


    // M = ЛОТ с НДС
    sheet
      .getRange(`M${totalRow}`)
      .setFormula(
        `=SUM(M${firstRow}:M${lastRow})`
      );


    // ========================================
    // N = НМЦ
    //
    // По позициям:
    // суммируем N строк.
    //
    // Общая НМЦ:
    // сохраняем введённую общую сумму.
    // ========================================

    if (
      config.nmcMode ===
      RENT_CFG.NMC_TOTAL
    ) {

      let totalNmc =
        Number(
          config.nmcTotal
        );


      if (
        !Number.isFinite(totalNmc) ||
        totalNmc <= 0
      ) {

        totalNmc =
          currentTotalNmc;

      }


      if (
        Number.isFinite(totalNmc) &&
        totalNmc > 0
      ) {

        sheet
          .getRange(`N${totalRow}`)
          .setValue(
            totalNmc
          );

      }

    } else {

      sheet
        .getRange(`N${totalRow}`)
        .setFormula(
          `=SUM(N${firstRow}:N${lastRow})`
        );

    }


    // O = транспорт
    sheet
      .getRange(`O${totalRow}`)
      .setFormula(
        `=SUM(O${firstRow}:O${lastRow})`
      );


    // Q = прибыль
    sheet
      .getRange(`Q${totalRow}`)
      .setFormula(
        `=SUM(Q${firstRow}:Q${lastRow})`
      );


    // P = итоговая рента
    sheet
      .getRange(`P${totalRow}`)
      .setFormula(
        `=Q${totalRow}/M${totalRow}`
      );


    // R = итоговая наценка
    sheet
      .getRange(`R${totalRow}`)
      .setFormula(
        `=Q${totalRow}/(J${totalRow}+O${totalRow})`
      );


    /*
     * N2 / N3 зависят от положения
     * итоговой строки.
     *
     * Поэтому после добавления / удаления
     * тоже обновляем их.
     */
    if (
      typeof updateNmcTopBlock_ ===
      'function'
    ) {

      updateNmcTopBlock_(
        sheet
      );

    }

  }

}



// =====================================================
// РУЧНОЕ ОБНОВЛЕНИЕ ТЕКУЩЕГО ЛИСТА
//
// Нужна только для проверки / ремонта
// уже существующего расчёта.
// =====================================================

function refreshActiveCalculationTotals() {

  const sheet =
    SpreadsheetApp
      .getActiveSpreadsheet()
      .getActiveSheet();


  if (!inferSheetType_(sheet)) {

    SpreadsheetApp
      .getUi()
      .alert(
        'Открой лист расчёта.'
      );

    return;

  }


  refreshCalculationTotals_(
    sheet
  );


  SpreadsheetApp.flush();


  SpreadsheetApp
    .getActive()
    .toast(
      'Итоговые диапазоны обновлены.',
      'РЕНТА',
      4
    );

}