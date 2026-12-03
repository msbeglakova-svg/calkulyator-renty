/**
 * ============================================================
 * КАРТА КОЛОНОК ДЛЯ ДВУХ ТИПОВ РАСЧЁТА
 * ============================================================
 */
function getRentColumnMap_(sheet) {
  const type = inferSheetType_(sheet);

  if (type === RENT_CFG.TYPE_NMC) {
    return {
      type: RENT_CFG.TYPE_NMC,

      quantity: 'C',

      priceVat: 'G',

      nmcUnit: 'H',
      reduction: 'I',

      costLotVat: 'J',
      lotNoVat: 'K',
      vat: 'L',
      lotVat: 'M',

      nmcLot: 'N',

      transport: 'O',
      rent: 'P',
      profit: 'Q',
      markup: 'R'
    };
  }


  if (type === RENT_CFG.TYPE_NO_NMC) {
    return {
      type: RENT_CFG.TYPE_NO_NMC,

      quantity: 'C',

      costLotVat: 'H',
      lotNoVat: 'I',
      vat: 'J',
      lotVat: 'K',

      transport: 'L',
      rent: 'M',
      profit: 'N',
      markup: 'O'
    };
  }


  return null;
}


/**
 * ============================================================
 * НМЦ ПО ПОЗИЦИЯМ
 * Только для листа "С НМЦ"
 * ============================================================
 */
function setNmcPerItem() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  const map = getRentColumnMap_(sheet);

  if (
    !map ||
    map.type !== RENT_CFG.TYPE_NMC
  ) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Режим НМЦ доступен только для расчёта "С НМЦ".'
      );

    return;
  }


  const config = getSheetConfig_(sheet);

  config.nmcMode =
    RENT_CFG.NMC_ITEMS;

  config.nmcTotal = 0;

  saveSheetConfig_(
    sheet,
    config
  );


  const layout = getLayout_(sheet);


  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {

    /*
     * H — вводим НМЦ за единицу вручную.
     *
     * I = снижение нашей цены относительно НМЦ
     */
    sheet
      .getRange(`I${row}`)
      .setFormula(
        `=IFERROR((H${row}-G${row})/H${row},"")`
      );


    /*
     * N = НМЦ всей строки
     * количество × НМЦ за единицу
     */
    sheet
      .getRange(`N${row}`)
      .setFormula(
        `=IF(OR(C${row}="",H${row}=""),"",C${row}*H${row})`
      );
  }


  // Общая НМЦ = сумма НМЦ строк
  sheet
    .getRange(`N${layout.totalRow}`)
    .setFormula(
      `=SUM(N${layout.firstRow}:N${layout.lastProductRow})`
    );


  updateNmcTopBlock_(sheet);

  SpreadsheetApp
    .getUi()
    .alert(
      'Режим установлен: НМЦ по позициям.\n\nНМЦ за единицу вводится вручную в колонку H.'
    );
}


/**
 * ============================================================
 * ОБЩАЯ НМЦ ЛОТА
 * ============================================================
 */
function setNmcTotal() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  const map = getRentColumnMap_(sheet);

  if (
    !map ||
    map.type !== RENT_CFG.TYPE_NMC
  ) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Общая НМЦ доступна только для расчёта "С НМЦ".'
      );

    return;
  }


  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    'Общая НМЦ лота',
    'Введите общую НМЦ всего лота с НДС:',
    ui.ButtonSet.OK_CANCEL
  );


  if (
    response.getSelectedButton() !==
    ui.Button.OK
  ) {
    return;
  }


  const value =
    parseNumber_(
      response.getResponseText()
    );


  if (
    !Number.isFinite(value) ||
    value <= 0
  ) {
    ui.alert(
      'Введите корректную сумму НМЦ больше 0.'
    );

    return;
  }


  const confirmation = ui.alert(
    'Общая НМЦ лота',
    'При переходе на общую НМЦ значения НМЦ по отдельным позициям в колонке H будут очищены.\n\nПродолжить?',
    ui.ButtonSet.YES_NO
  );


  if (
    confirmation !== ui.Button.YES
  ) {
    return;
  }


  const config =
    getSheetConfig_(sheet);

  config.nmcMode =
    RENT_CFG.NMC_TOTAL;

  config.nmcTotal =
    value;

  saveSheetConfig_(
    sheet,
    config
  );


  const layout =
    getLayout_(sheet);


  /*
   * При общей НМЦ мы НЕ придумываем
   * НМЦ каждой отдельной позиции.
   */
  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    // НМЦ за единицу
    sheet
      .getRange(`H${row}`)
      .clearContent();

    // Снижение по строке бессмысленно
    sheet
      .getRange(`I${row}`)
      .clearContent();

    // НМЦ строки тоже неизвестна
    sheet
      .getRange(`N${row}`)
      .clearContent();
  }


  /*
   * Общую НМЦ показываем только в ИТОГО.
   */
  sheet
    .getRange(`N${layout.totalRow}`)
    .setValue(value);


  updateNmcTopBlock_(sheet);


  ui.alert(
    'Режим установлен: общая НМЦ лота.'
  );
}


/**
 * ============================================================
 * ОБНОВЛЕНИЕ ВЕРХНЕГО БЛОКА НМЦ
 * ============================================================
 */
function updateNmcTopBlock_(sheet) {
  const layout = getLayout_(sheet);

  const totalRow = layout.totalRow;

  // M итог = наша сумма с НДС
  // N итог = НМЦ с НДС

  // СУММА ОТКЛОНЕНИЯ ОТ НМЦ
  sheet
    .getRange('N2')
    .setFormula(
      `=N${totalRow}-M${totalRow}`
    );

  // СКИДКА ОТ НМЦ
  sheet
    .getRange('N3')
    .setFormula(
      `=(N${totalRow}-M${totalRow})/N${totalRow}`
    );

  // Формат скидки
  sheet
    .getRange('N3')
    .setNumberFormat('0.00%');
}

/**
 * ============================================================
 * БЕЗ ДОСТАВКИ
 * Работает для ОБОИХ шаблонов
 * ============================================================
 */
function setDeliveryNone() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  const map =
    getRentColumnMap_(sheet);

  if (!map) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Это не лист расчёта.'
      );

    return;
  }


  const config =
    getSheetConfig_(sheet);

  config.deliveryMode =
    RENT_CFG.DELIVERY_NONE;

  config.deliveryTotal = 0;

  config.deliveryCalcMode = null;

  saveSheetConfig_(
    sheet,
    config
  );


  const layout =
    getLayout_(sheet);


  for (
    let row = layout.firstRow;
    row <= layout.lastProductRow;
    row++
  ) {
    sheet
      .getRange(
        `${map.transport}${row}`
      )
      .clearContent();
  }


  sheet
    .getRange(
      `${map.transport}${layout.totalRow}`
    )
    .setFormula(
      `=SUM(${map.transport}${layout.firstRow}:${map.transport}${layout.lastProductRow})`
    );


  // Если подключён блок условий доставки —
  // сразу обновляем его наверху расчёта.
  if (
    typeof updateDeliveryTermsDisplay_ ===
    'function'
  ) {
    updateDeliveryTermsDisplay_(
      sheet
    );
  }


  SpreadsheetApp
    .getUi()
    .alert(
      'Доставка отключена.'
    );
}


/**
 * ============================================================
 * ОБЩАЯ СУММА ДОСТАВКИ
 *
 * При вводе можно выбрать:
 * - сохранить текущие цены;
 * - сохранить текущую ренту.
 * ============================================================
 */
function setDeliveryTotal() {
  const sheet = SpreadsheetApp
    .getActiveSpreadsheet()
    .getActiveSheet();

  const map =
    getRentColumnMap_(sheet);

  if (!map) {
    SpreadsheetApp
      .getUi()
      .alert(
        'Это не лист расчёта.'
      );

    return;
  }


  const ui =
    SpreadsheetApp.getUi();


  // ==========================================
  // 1. СУММА ДОСТАВКИ
  // ==========================================

  const response = ui.prompt(
    'Общая сумма доставки',
    'Введите общую стоимость доставки:',
    ui.ButtonSet.OK_CANCEL
  );


  if (
    response.getSelectedButton() !==
    ui.Button.OK
  ) {
    return;
  }


  const value =
    parseNumber_(
      response.getResponseText()
    );


  if (
    !Number.isFinite(value) ||
    value < 0
  ) {
    ui.alert(
      'Введите корректную сумму доставки.'
    );

    return;
  }


  // ==========================================
  // 2. КАК УЧИТЫВАТЬ ДОСТАВКУ
  // ==========================================

  const modeResponse = ui.prompt(
    'Как учитывать доставку?',
    'Введите номер режима:\n\n' +
    '1 — СОХРАНИТЬ ЦЕНЫ\n' +
    'Цена за единицу останется такой, как сейчас. ' +
    'Доставка уменьшит ренту.\n\n' +
    '2 — СОХРАНИТЬ РЕНТУ\n' +
    'Текущая рента по позициям сохранится, ' +
    'а цены будут пересчитаны с учётом доставки.',
    ui.ButtonSet.OK_CANCEL
  );


  if (
    modeResponse.getSelectedButton() !==
    ui.Button.OK
  ) {
    return;
  }


  const modeText =
    String(
      modeResponse.getResponseText()
    )
      .trim()
      .toLowerCase();


  let calcMode = null;


  if (
    modeText === '1' ||
    modeText === 'цена' ||
    modeText === 'цены'
  ) {
    calcMode = 'KEEP_PRICE';
  }


  if (
    modeText === '2' ||
    modeText === 'рента'
  ) {
    calcMode = 'KEEP_RENT';
  }


  if (!calcMode) {
    ui.alert(
      'Введите 1 — сохранить цены, либо 2 — сохранить ренту.'
    );

    return;
  }


  // ==========================================
  // 3. ЕСЛИ СОХРАНЯЕМ РЕНТУ —
  // СНАЧАЛА ЗАПОМИНАЕМ ЕЁ ДО ИЗМЕНЕНИЯ ДОСТАВКИ
  // ==========================================

  let rentTargets = null;


  if (calcMode === 'KEEP_RENT') {

    rentTargets =
      collectCurrentRentTargets_(
        sheet
      );


    if (
      rentTargets.invalidRows.length > 0
    ) {
      ui.alert(
        'Не могу сохранить ренту.\n\n' +
        'Проверь количество, себестоимость, цену и ренту в строках:\n' +
        rentTargets.invalidRows.join(', ')
      );

      return;
    }


    if (
      rentTargets.items.length === 0
    ) {
      ui.alert(
        'Нет заполненных позиций, по которым можно сохранить ренту.'
      );

      return;
    }
  }


  // ==========================================
  // 4. СОХРАНЯЕМ ДОСТАВКУ И ВЫБРАННЫЙ РЕЖИМ
  // ==========================================

  const config =
    getSheetConfig_(sheet);

  config.deliveryMode =
    RENT_CFG.DELIVERY_TOTAL;

  config.deliveryTotal =
    value;

  // Разовый выбор: calcMode действует только в этом запуске.
  // Старое сохранённое состояние режима всегда очищаем.
  config.deliveryCalcMode =
    null;

  saveSheetConfig_(
    sheet,
    config
  );


  // ==========================================
  // 5А. СОХРАНИТЬ ЦЕНЫ
  //
  // F/G НЕ ТРОГАЕМ.
  // Просто распределяем транспорт.
  // ==========================================

  if (
    calcMode === 'KEEP_PRICE'
  ) {

    applyDeliveryToAllRows_(
      sheet
    );

  }


  // ==========================================
  // 5Б. СОХРАНИТЬ РЕНТУ
  //
  // Пересчитываем F/G так, чтобы после
  // распределения доставки рента осталась
  // такой же, как была до ввода транспорта.
  // ==========================================

  if (
    calcMode === 'KEEP_RENT'
  ) {

    recalculatePricesKeepingRent_(
      sheet,
      rentTargets.items,
      value
    );


    SpreadsheetApp.flush();
  }


  SpreadsheetApp.flush();


  // Обновляем видимый блок наверху расчёта.
  if (
    typeof updateDeliveryTermsDisplay_ ===
    'function'
  ) {
    updateDeliveryTermsDisplay_(
      sheet
    );
  }


  const modeLabel =
    calcMode === 'KEEP_PRICE'
      ? 'цены сохранены, рента пересчиталась'
      : 'рента сохранена, цены пересчитаны';


  ui.alert(
    'Готово',
    `Доставка ${value.toLocaleString('ru-RU')} руб. распределена по позициям.\n\nРежим: ${modeLabel}.`,
    ui.ButtonSet.OK
  );
}


/**
 * ============================================================
 * РАСПРЕДЕЛЕНИЕ ДОСТАВКИ ПО ВСЕМ СТРОКАМ
 * ============================================================
 */
function applyDeliveryToAllRows_(sheet) {
  const map =
    getRentColumnMap_(sheet);

  if (!map) {
    return;
  }

  const config =
    getSheetConfig_(sheet);

  const layout =
    getLayout_(sheet);

  const transportColumn =
    map.transport;

  const totalDelivery =
    Number(config.deliveryTotal) || 0;


  // Доставка отключена — чистим строки.
  if (
    config.deliveryMode !==
      RENT_CFG.DELIVERY_TOTAL ||
    totalDelivery <= 0
  ) {
    sheet
      .getRange(
        layout.firstRow,
        rentColumnNumber_(transportColumn),
        layout.lastProductRow - layout.firstRow + 1,
        1
      )
      .clearContent();

    sheet
      .getRange(
        `${transportColumn}${layout.totalRow}`
      )
      .clearContent();

    return;
  }


  if (
    typeof calculateLogisticsEstimate_ !==
    'function'
  ) {
    throw new Error(
      'Модуль логистики недоступен: не могу распределить доставку по объёму.'
    );
  }


  const logistics =
    calculateLogisticsEstimate_(sheet);


  if (
    !logistics ||
    !Array.isArray(
      logistics.positionDetails
    ) ||
    logistics.positionDetails.length === 0
  ) {
    throw new Error(
      'Не удалось определить объём товарных позиций.'
    );
  }


  if (
    Array.isArray(
      logistics.unknownPositions
    ) &&
    logistics.unknownPositions.length > 0
  ) {
    throw new Error(
      'Не могу распределить доставку по объёму. Не определён объём для: ' +
      logistics.unknownPositions.join(', ')
    );
  }


  const details =
    logistics.positionDetails
      .filter(
        item =>
          Number.isFinite(
            Number(item.volumeM3)
          ) &&
          Number(item.volumeM3) > 0
      );


  const totalVolume =
    details.reduce(
      (sum, item) =>
        sum + Number(item.volumeM3),
      0
    );


  if (
    !Number.isFinite(totalVolume) ||
    totalVolume <= 0
  ) {
    throw new Error(
      'Общий объём груза равен нулю — доставку распределить нельзя.'
    );
  }


  const rowCount =
    layout.lastProductRow -
    layout.firstRow +
    1;

  const values =
    Array.from(
      { length: rowCount },
      () => ['']
    );


  // Сначала считаем все строки в копейках.
  let allocatedCents = 0;
  let largestIndex = -1;
  let largestVolume = -1;


  details.forEach(
    item => {
      const index =
        item.row -
        layout.firstRow;

      const volume =
        Number(item.volumeM3);

      const cents =
        Math.round(
          totalDelivery *
          volume /
          totalVolume *
          100
        );

      values[index][0] =
        cents / 100;

      allocatedCents +=
        cents;

      if (volume > largestVolume) {
        largestVolume = volume;
        largestIndex = index;
      }
    }
  );


  // Остаток от округления отдаём самой объёмной позиции,
  // чтобы сумма строк ровно совпадала с общей доставкой.
  const targetCents =
    Math.round(
      totalDelivery * 100
    );

  const residualCents =
    targetCents -
    allocatedCents;


  if (
    residualCents !== 0 &&
    largestIndex >= 0
  ) {
    values[largestIndex][0] =
      Math.round(
        (
          Number(values[largestIndex][0]) +
          residualCents / 100
        ) * 100
      ) / 100;
  }


  sheet
    .getRange(
      layout.firstRow,
      rentColumnNumber_(transportColumn),
      rowCount,
      1
    )
    .setValues(
      values
    );


  sheet
    .getRange(
      `${transportColumn}${layout.totalRow}`
    )
    .setValue(
      totalDelivery
    );
}

/**
 * Собирает текущую ренту по заполненным позициям.
 *
 * Это делается ДО изменения доставки, чтобы режим
 * "сохранить ренту" знал исходные значения.
 */
function collectCurrentRentTargets_(sheet) {
  const map =
    getRentColumnMap_(sheet);

  const layout =
    getLayout_(sheet);

  const items = [];
  const invalidRows = [];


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


    if (!productName) {
      continue;
    }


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


    const rent =
      Number(
        sheet
          .getRange(
            `${map.rent}${row}`
          )
          .getValue()
      );


    const priceVat =
      Number(
        sheet
          .getRange(
            `G${row}`
          )
          .getValue()
      );


    if (
      !Number.isFinite(quantity) ||
      quantity <= 0 ||
      !Number.isFinite(costLotVat) ||
      costLotVat <= 0 ||
      !Number.isFinite(priceVat) ||
      priceVat <= 0 ||
      !Number.isFinite(rent) ||
      rent >= 1
    ) {
      invalidRows.push(row);
      continue;
    }


    items.push({
      row: row,
      quantity: quantity,
      costLotVat: costLotVat,
      targetRent: rent
    });
  }


  return {
    items: items,
    invalidRows: invalidRows
  };
}


/**
 * Пересчитывает цены так, чтобы сохранить
 * ИНДИВИДУАЛЬНУЮ текущую ренту каждой позиции
 * после добавления общей доставки.
 *
 * Доставка предварительно распределяется по
 * физическому объёму каждой позиции.
 */
function recalculatePricesKeepingRent_(
  sheet,
  items,
  deliveryTotal
) {
  const map =
    getRentColumnMap_(sheet);

  if (!map) {
    return;
  }


  // Сначала один раз раскладываем доставку по физическому объёму.
  applyDeliveryToAllRows_(
    sheet
  );

  SpreadsheetApp.flush();


  items.forEach(
    item => {
      const lineDelivery =
        Number(
          sheet
            .getRange(
              `${map.transport}${item.row}`
            )
            .getValue()
        ) || 0;


      const denominator =
        1 - item.targetRent;


      if (
        !Number.isFinite(denominator) ||
        denominator <= 0
      ) {
        throw new Error(
          'Невозможно сохранить ренту в строке ' +
          item.row +
          '.'
        );
      }


      const requiredRevenue =
        (
          item.costLotVat +
          lineDelivery
        ) /
        denominator;


      const priceVat =
        Math.round(
          (
            requiredRevenue /
            item.quantity
          ) *
          100
        ) /
        100;


      const priceNoVat =
        Math.round(
          (
            priceVat /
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
          priceNoVat
        );


      sheet
        .getRange(
          item.row,
          7
        )
        .setValue(
          priceVat
        );
    }
  );
}


/**
 * ============================================================
 * ПРИМЕНИТЬ ТЕКУЩИЙ СЦЕНАРИЙ К ОДНОЙ НОВОЙ СТРОКЕ
 *
 * Это нужно после "Добавить позицию".
 * ============================================================
 */
function applyScenarioToRow_(sheet, row) {

  const map =
    getRentColumnMap_(sheet);

  if (!map) {
    return;
  }


  const config =
    getSheetConfig_(sheet);

  const layout =
    getLayout_(sheet);


  // ==================================
  // НМЦ
  // ==================================

  if (
    map.type === RENT_CFG.TYPE_NMC
  ) {

    if (
      config.nmcMode ===
      RENT_CFG.NMC_TOTAL
    ) {

      /*
       * При общей НМЦ новая строка
       * НЕ должна получать строковую НМЦ.
       */

      sheet
        .getRange(`H${row}`)
        .clearContent();

      sheet
        .getRange(`I${row}`)
        .clearContent();

      sheet
        .getRange(`N${row}`)
        .clearContent();

    }

    /*
     * Если НМЦ по позициям —
     * НИЧЕГО здесь не переписываем.
     *
     * Формулы I и N уже скопированы
     * из строки 5 шаблона функцией
     * copyTemplateProductRow_().
     */
  }


  // ==================================
  // ДОСТАВКА
  // ==================================

  // Для новой пустой строки ничего не распределяем.
  // После выбора товара/количества общий транспорт
  // будет пересчитан по физическому объёму груза.
  sheet
    .getRange(
      `${map.transport}${row}`
    )
    .clearContent();
}