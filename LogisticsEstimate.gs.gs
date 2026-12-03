const LOGISTICS_CFG = {
  // Тара паллеты остаётся из прежней модели.
  // В присланной таблице логистов вес паллеты отдельно не указан.
  PALLET_WEIGHT_KG: 23
};


/**
 * Подключается к УЖЕ СУЩЕСТВУЮЩЕМУ onEdit(e).
 * Второй onEdit создавать нельзя.
 *
 * Обновляет видимый блок логистики при изменении:
 * B = номенклатура
 * C = количество
 */
function handleLogisticsEstimateEdit_(e) {
  if (!e || !e.range) {
    return false;
  }

  const sheet =
    e.range.getSheet();

  if (!inferSheetType_(sheet)) {
    return false;
  }

  const firstColumn =
    e.range.getColumn();

  const lastColumn =
    e.range.getLastColumn();

  const touchesProductOrQuantity =
    firstColumn <= 3 &&
    lastColumn >= 2;

  if (!touchesProductOrQuantity) {
    return false;
  }

  const layout =
    getLayout_(sheet);

  const firstRow =
    e.range.getRow();

  const lastRow =
    e.range.getLastRow();

  const touchesProductRows =
    firstRow <=
      layout.lastProductRow &&
    lastRow >=
      layout.firstRow;

  if (!touchesProductRows) {
    return false;
  }

  // Товар/количество изменились -> физический объём изменился.
  // Только в этот момент пересчитываем распределение доставки.
  try {
    const config =
      getSheetConfig_(sheet);

    if (
      config &&
      config.deliveryMode ===
        RENT_CFG.DELIVERY_TOTAL &&
      typeof applyDeliveryToAllRows_ ===
        'function'
    ) {
      applyDeliveryToAllRows_(
        sheet
      );
    }
  } catch (error) {
    SpreadsheetApp
      .getActive()
      .toast(
        String(
          error && error.message
            ? error.message
            : error
        ),
        'ДОСТАВКА',
        6
      );
  }


  if (
    typeof updateDeliveryTermsDisplay_ ===
    'function'
  ) {
    updateDeliveryTermsDisplay_(
      sheet
    );
  }

  return false;
}


function refreshLogisticsEstimate() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();

  if (!inferSheetType_(sheet)) {
    ui.alert(
      'Сначала открой лист расчёта.'
    );
    return;
  }

  if (
    typeof updateDeliveryTermsDisplay_ ===
    'function'
  ) {
    updateDeliveryTermsDisplay_(
      sheet
    );
  }

  const result =
    calculateLogisticsEstimate_(sheet);

  ui.alert(
    'Логистика заказа',
    buildLogisticsDetailedText_(result),
    ui.ButtonSet.OK
  );
}


function getLogisticsSummaryText_(sheet) {
  const result =
    calculateLogisticsEstimate_(sheet);

  if (
    !result ||
    result.usedPositions === 0
  ) {
    return 'Логистика: нет заполненных позиций.';
  }

  let text =
    'Параметры груза: ' +
    '≈ ' +
    formatLogisticsNumber_(
      result.boxEquivalent,
      2
    ) +
    ' кор. экв.; ' +
    result.palletPlacesIfPalletized +
    ' палл.; ' +
    '≈ ' +
    formatLogisticsNumber_(
      result.volumeM3,
      2
    ) +
    ' м³; ' +
    '≈ ' +
    formatLogisticsNumber_(
      result.knownWeightWithPalletsKg,
      0
    ) +
    ' кг';

  if (
    result.unknownPositions.length > 0
  ) {
    text +=
      ' | не распознано: ' +
      result.unknownPositions.length;
  }

  return text;
}


/**
 * НОВАЯ МОДЕЛЬ ПО ТАБЛИЦЕ ЛОГИСТОВ.
 *
 * Для каждой товарной позиции:
 * коробочный эквивалент = количество / штук в коробке
 * физические коробки = CEILING(коробочного эквивалента)
 * паллето-эквивалент = коробочный эквивалент / коробок на паллете
 * объём = коробочный эквивалент × объём одной коробки
 * вес = коробочный эквивалент × вес одной коробки
 *
 * Паллетоместа всего = CEILING(суммы паллето-эквивалента)
 * Вес с паллетами = вес груза + паллетоместа × 23 кг
 */
function calculateLogisticsEstimate_(sheet) {
  const layout =
    getLayout_(sheet);

  const counterparty =
    getLogisticsCounterparty_(sheet);

  let usedPositions = 0;
  let boxEquivalent = 0;
  let packingBoxes = 0;
  let palletEquivalent = 0;
  let volumeM3 = 0;
  let knownCargoWeightKg = 0;

  const unknownPositions = [];
  const breakdown = {};
  const positionDetails = [];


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
          .getRange(row, 3)
          .getValue()
      );

    if (
      !Number.isFinite(quantity) ||
      quantity <= 0
    ) {
      continue;
    }

    usedPositions++;

    const profile =
      getLogisticsPackProfile_(
        productName,
        {
          counterparty: counterparty
        }
      );

    if (!profile) {
      unknownPositions.push(
        productName
      );
      continue;
    }

    const lineBoxEquivalent =
      quantity /
      profile.unitsPerBox;

    const linePackingBoxes =
      Math.ceil(
        lineBoxEquivalent
      );

    const linePalletEquivalent =
      lineBoxEquivalent /
      profile.boxesPerPallet;

    const lineVolumeM3 =
      lineBoxEquivalent *
      profile.boxVolumeM3;

    const lineKnownWeightKg =
      lineBoxEquivalent *
      profile.boxWeightKg;


    positionDetails.push({
      row: row,
      name: productName,
      quantity: quantity,
      profileLabel: profile.label,
      unitsPerBox: profile.unitsPerBox,
      boxEquivalent: lineBoxEquivalent,
      packingBoxes: linePackingBoxes,
      palletEquivalent: linePalletEquivalent,
      volumeM3: lineVolumeM3,
      weightKg: lineKnownWeightKg
    });


    boxEquivalent +=
      lineBoxEquivalent;

    packingBoxes +=
      linePackingBoxes;

    palletEquivalent +=
      linePalletEquivalent;

    volumeM3 +=
      lineVolumeM3;

    knownCargoWeightKg +=
      lineKnownWeightKg;


    addLogisticsBreakdown_(
      breakdown,
      profile.label,
      quantity,
      lineBoxEquivalent,
      linePalletEquivalent,
      lineVolumeM3,
      lineKnownWeightKg
    );
  }


  const palletPlacesIfPalletized =
    palletEquivalent > 0
      ? Math.ceil(
          palletEquivalent
        )
      : 0;


  const palletTareKg =
    palletPlacesIfPalletized *
    LOGISTICS_CFG
      .PALLET_WEIGHT_KG;


  const knownWeightWithPalletsKg =
    knownCargoWeightKg +
    palletTareKg;


  return {
    usedPositions:
      usedPositions,

    boxEquivalent:
      boxEquivalent,

    packingBoxes:
      packingBoxes,

    palletEquivalent:
      palletEquivalent,

    volumeM3:
      volumeM3,

    knownCargoWeightKg:
      knownCargoWeightKg,

    palletPlacesIfPalletized:
      palletPlacesIfPalletized,

    palletTareKg:
      palletTareKg,

    knownWeightWithPalletsKg:
      knownWeightWithPalletsKg,

    unknownPositions:
      unknownPositions,

    positionDetails:
      positionDetails,

    breakdown:
      breakdown
  };
}


/**
 * ПРОФИЛИ УПАКОВКИ ПО ТАБЛИЦЕ ЛОГИСТОВ.
 *
 * Важные исключения:
 * - 200 мл паста: вес коробки 8 кг; остальные 200 мл из таблицы — 9 кг.
 * - 250 мл шампунь Laboratory: 40 шт./кор.; M SOLO / SOLO 250 мл: 22 шт./кор.
 * - 5000 мл:
 *      для КОМУС — 2 шт./кор., 33 кор./палл., 10 кг, 0,019 м³;
 *      прочие канистры — 1 шт./кор., 92 кор./палл., 5 кг, 0,007 м³.
 * - ПАСТА ГИГАНТ 500 г и 11 кг распознаются по названию, а не по мл.
 */
function getLogisticsPackProfile_(
  productName,
  context
) {
  const text =
    normalizeLogisticsText_(
      productName
    );

  const counterparty =
    normalizeLogisticsText_(
      context &&
      context.counterparty
        ? context.counterparty
        : ''
    );


  // ==========================================
  // ДОЗАТОРЫ
  // 20 шт./кор.; 10 кор./палл.;
  // 14 кг/кор.; 0,103 м³/кор.
  // ==========================================

  if (
    text.includes(
      'дозатор'
    )
  ) {
    return makeLogisticsProfile_(
      'Дозатор',
      20,
      10,
      14,
      0.103
    );
  }


  // ==========================================
  // ПАСТА ГИГАНТ 11 КГ
  // 1 шт./кор.; 22 кор./палл.;
  // 11 кг/кор.; 0,011 м³/кор.
  // ==========================================

  if (
    text.includes(
      'гигант'
    ) &&
    (
      text.includes(
        '11 кг'
      ) ||
      text.includes(
        '11кг'
      )
    )
  ) {
    return makeLogisticsProfile_(
      'Паста ГИГАНТ 11 кг',
      1,
      22,
      11,
      0.011
    );
  }


  // ==========================================
  // ПАСТА ГИГАНТ 500 Г
  // 1 шт./кор.; 500 кор./палл.;
  // 0,5 кг/кор.; 0,001 м³/кор.
  // ==========================================

  if (
    text.includes(
      'гигант'
    ) &&
    (
      /500\s*г\b/.test(text) ||
      /0[.,]5\s*кг\b/.test(text)
    )
  ) {
    return makeLogisticsProfile_(
      'Паста ГИГАНТ 500 г',
      1,
      500,
      0.5,
      0.001
    );
  }


  // ==========================================
  // ТВЁРДОЕ ТУАЛЕТНОЕ МЫЛО 100 / 200 Г
  //
  // Рабочая оценка до получения точной
  // транспортной спецификации конкретного
  // производителя.
  //
  // 100 г:
  // 80 шт./кор.; 125 кор./палл.;
  // 8 кг/кор.; ≈ 0,014 м³/кор.
  //
  // 200 г:
  // 60 шт./кор.; 100 кор./палл.;
  // 12 кг/кор.; ≈ 0,014 м³/кор.
  // ==========================================

  if (
    isSolidSoapLogisticsProduct_(
      text
    )
  ) {
    const soapWeightG =
      extractLogisticsWeightGrams_(
        text
      );


    if (
      soapWeightG === 100
    ) {
      return makeLogisticsProfile_(
        'Мыло твёрдое 100 г',
        80,
        125,
        8,
        0.014
      );
    }


    if (
      soapWeightG === 200
    ) {
      return makeLogisticsProfile_(
        'Мыло твёрдое 200 г',
        60,
        100,
        12,
        0.014
      );
    }
  }


  // ==========================================
  // 5000 МЛ / 5 Л
  // ==========================================

  if (
    isFiveLiterLogisticsProduct_(
      text
    )
  ) {
    const isKomus =
      text.includes(
        'комус'
      ) ||
      text.includes(
        'в коробках'
      ) ||
      counterparty.includes(
        'комус'
      );


    if (isKomus) {
      return makeLogisticsProfile_(
        '5000 мл — КОМУС',
        2,
        33,
        10,
        0.019
      );
    }


    return makeLogisticsProfile_(
      '5000 мл — канистра',
      1,
      92,
      5,
      0.007
    );
  }


  const volumeMl =
    extractLogisticsVolumeMl_(
      text
    );


  if (
    volumeMl === null
  ) {
    return null;
  }


  // ==========================================
  // 100 МЛ
  // 60 шт./кор.; 49 кор./палл.;
  // 8 кг/кор.; 0,024 м³/кор.
  // ==========================================

  if (
    volumeMl === 100
  ) {
    return makeLogisticsProfile_(
      '100 мл',
      60,
      49,
      8,
      0.024
    );
  }


  // ==========================================
  // 200 МЛ
  //
  // Паста MULTEX / ДСИЗ: 8 кг/кор.
  // Бальзам / маска / SOLO: 9 кг/кор.
  // Остальные параметры одинаковы.
  // ==========================================

  if (
    volumeMl === 200
  ) {
    const isPaste =
      text.includes(
        'паста'
      );


    return makeLogisticsProfile_(
      isPaste
        ? '200 мл — паста'
        : '200 мл',
      40,
      49,
      isPaste
        ? 8
        : 9,
      0.024
    );
  }


  // ==========================================
  // СПРЕЙ LABORATORY 250 МЛ
  //
  // Временно считаем по габаритам как 200 мл:
  // 40 шт./кор.; 49 кор./палл.; 0,024 м³/кор.
  //
  // Вес одной штуки принимаем 250 г:
  // 40 × 0,25 кг = 10 кг/кор.
  // ==========================================

  if (
    volumeMl === 250 &&
    text.includes('спрей') &&
    (
      text.includes('laboratory') ||
      text.includes('лаборатори')
    )
  ) {
    return makeLogisticsProfile_(
      '250 мл — спрей Laboratory',
      40,
      49,
      10,
      0.024
    );
  }


  // ==========================================
  // 250 МЛ
  //
  // Шампунь Laboratory:
  // 40 шт./кор.; 49 кор./палл.; 9 кг; 0,024.
  //
  // SOLO / M SOLO:
  // 22 шт./кор.; 54 кор./палл.; 7 кг; 0,017.
  // ==========================================

  if (
    volumeMl === 250
  ) {
    const isSolo =
      text.includes(
        'solo'
      ) ||
      text.includes(
        'соло'
      );


    const isShampoo =
      text.includes(
        'шампун'
      );


    const isPrimaterraShower =
      text.includes(
        'shower'
      ) ||
      text.includes(
        'шауэр'
      );


    // PRIMATERRA SHOWER 250 мл —
    // рабочий стандартный профиль 250 мл:
    // 40 шт./кор.; 49 кор./палл.;
    // 9 кг/кор.; 0,024 м³/кор.
    if (isPrimaterraShower) {
      return makeLogisticsProfile_(
        '250 мл — PRIMATERRA SHOWER',
        40,
        49,
        9,
        0.024
      );
    }


    if (isShampoo) {
      return makeLogisticsProfile_(
        '250 мл — шампунь Laboratory',
        40,
        49,
        9,
        0.024
      );
    }


    if (isSolo) {
      return makeLogisticsProfile_(
        '250 мл — SOLO',
        22,
        54,
        7,
        0.017
      );
    }


    // Если 250 мл не удалось отнести ни к одному
    // из двух профилей таблицы логистов — не угадываем.
    return null;
  }


  // ==========================================
  // 500 МЛ
  // 20 шт./кор.; 25 кор./палл.;
  // 10 кг/кор.; 0,018 м³/кор.
  // ==========================================

  if (
    volumeMl === 500
  ) {
    return makeLogisticsProfile_(
      '500 мл',
      20,
      25,
      10,
      0.018
    );
  }


  // ==========================================
  // 1000 МЛ
  // 11 шт./кор.; 40 кор./палл.;
  // 12 кг/кор.; 0,018 м³/кор.
  // ==========================================

  if (
    volumeMl === 1000
  ) {
    return makeLogisticsProfile_(
      '1000 мл',
      11,
      40,
      12,
      0.018
    );
  }


  // ==========================================
  // 2000 МЛ
  // 6 шт./кор.; 33 кор./палл.;
  // 12 кг/кор.; 0,019 м³/кор.
  // ==========================================

  if (
    volumeMl === 2000
  ) {
    return makeLogisticsProfile_(
      '2000 мл',
      6,
      33,
      12,
      0.019
    );
  }


  return null;
}


function makeLogisticsProfile_(
  label,
  unitsPerBox,
  boxesPerPallet,
  boxWeightKg,
  boxVolumeM3
) {
  return {
    type:
      'BOX',

    label:
      label,

    unitsPerBox:
      unitsPerBox,

    boxesPerPallet:
      boxesPerPallet,

    boxWeightKg:
      boxWeightKg,

    boxVolumeM3:
      boxVolumeM3
  };
}


function getLogisticsCounterparty_(
  sheet
) {
  try {
    return String(
      sheet
        .getRange('B2')
        .getDisplayValue() ||
      ''
    ).trim();

  } catch (error) {
    return '';
  }
}


function isSolidSoapLogisticsProduct_(
  text
) {
  if (
    !text.includes(
      'мыло'
    )
  ) {
    return false;
  }


  // Явно исключаем жидкое и крем-мыло,
  // чтобы они продолжали считаться по мл.
  if (
    text.includes(
      'жидк'
    ) ||
    text.includes(
      'крем-мыло'
    ) ||
    text.includes(
      'крем мыло'
    )
  ) {
    return false;
  }


  return (
    text.includes(
      'туалет'
    ) ||
    text.includes(
      'тверд'
    ) ||
    text.includes(
      'твёрд'
    ) ||
    text.includes(
      'кусков'
    ) ||
    /(?:100|200)\s*(?:гр|г)(?=\s|$|[),.;/])/.test(
      text
    )
  );
}


function extractLogisticsWeightGrams_(
  text
) {
  const match =
    text.match(
      /(\d+(?:[.,]\d+)?)\s*(?:гр|г)(?=\s|$|[),.;/])/i
    );


  if (!match) {
    return null;
  }


  const value =
    Number(
      match[1]
        .replace(
          ',',
          '.'
        )
    );


  return Number.isFinite(
    value
  )
    ? value
    : null;
}


function isFiveLiterLogisticsProduct_(
  text
) {
  return (
    /5000\s*мл\b/.test(
      text
    ) ||
    /5\s*л\b/.test(
      text
    )
  );
}


function extractLogisticsVolumeMl_(
  text
) {
  const match =
    text.match(
      /(\d+(?:[.,]\d+)?)\s*мл(?=\s|$|[),.;/])/i
    );


  if (!match) {
    return null;
  }


  const value =
    Number(
      match[1]
        .replace(
          ',',
          '.'
        )
    );


  return Number.isFinite(
    value
  )
    ? value
    : null;
}


function normalizeLogisticsText_(
  value
) {
  return String(
    value || ''
  )
    .toLowerCase()
    .replace(
      /\u00A0/g,
      ' '
    )
    .replace(
      /\s+/g,
      ' '
    )
    .trim();
}


function addLogisticsBreakdown_(
  breakdown,
  label,
  quantity,
  boxEquivalent,
  palletEquivalent,
  volumeM3,
  weightKg
) {
  if (!breakdown[label]) {
    breakdown[label] = {
      quantity: 0,
      boxEquivalent: 0,
      palletEquivalent: 0,
      volumeM3: 0,
      weightKg: 0
    };
  }


  breakdown[label].quantity +=
    quantity;

  breakdown[label].boxEquivalent +=
    boxEquivalent;

  breakdown[label].palletEquivalent +=
    palletEquivalent;

  breakdown[label].volumeM3 +=
    volumeM3;

  breakdown[label].weightKg +=
    weightKg;
}


function buildLogisticsDetailedText_(
  result
) {
  if (
    !result ||
    result.usedPositions === 0
  ) {
    return (
      'Нет заполненных позиций с количеством.'
    );
  }


  const lines = [];


  lines.push(
    'Коробочный эквивалент: ' +
    formatLogisticsNumber_(
      result.boxEquivalent,
      2
    )
  );


  lines.push(
    'Коробок для упаковки по позициям: ' +
    result.packingBoxes
  );


  lines.push(
    'Паллето-эквивалент: ' +
    formatLogisticsNumber_(
      result.palletEquivalent,
      2
    )
  );


  lines.push(
    'Ориентировочный объём: ' +
    formatLogisticsNumber_(
      result.volumeM3,
      3
    ) +
    ' м³'
  );


  lines.push(
    'Ориентировочный известный вес груза: ' +
    formatLogisticsNumber_(
      result.knownCargoWeightKg,
      1
    ) +
    ' кг'
  );


  if (
    result.palletPlacesIfPalletized > 0
  ) {
    lines.push(
      'Если паллетировать весь груз: ' +
      result.palletPlacesIfPalletized +
      ' палл. мест; тара паллет ≈ ' +
      formatLogisticsNumber_(
        result.palletTareKg,
        1
      ) +
      ' кг'
    );


    lines.push(
      'Известный вес с паллетами ≈ ' +
      formatLogisticsNumber_(
        result.knownWeightWithPalletsKg,
        1
      ) +
      ' кг'
    );
  }


  if (
    result.unknownPositions.length > 0
  ) {
    lines.push('');
    lines.push(
      'Не удалось определить упаковочный профиль:'
    );


    result
      .unknownPositions
      .forEach(
        name => {
          lines.push(
            '— ' +
            name
          );
        }
      );
  }


  return lines.join(
    '\n'
  );
}


function buildLogisticsPositionsTsv_(
  result
) {
  if (
    !result ||
    !Array.isArray(
      result.positionDetails
    ) ||
    result.positionDetails.length === 0
  ) {
    return '';
  }


  const lines = [
    [
      'Наименование',
      'Количество',
      'Коробочный эквивалент',
      'Вес груза, кг',
      'Объём, м³'
    ].join('\t')
  ];


  result.positionDetails.forEach(
    item => {
      lines.push(
        [
          item.name,
          item.quantity,
          formatLogisticsNumber_(
            item.boxEquivalent,
            2
          ),
          formatLogisticsNumber_(
            item.weightKg,
            1
          ),
          formatLogisticsNumber_(
            item.volumeM3,
            3
          )
        ].join('\t')
      );
    }
  );


  lines.push(
    [
      'ИТОГО',
      '',
      formatLogisticsNumber_(
        result.boxEquivalent,
        2
      ),
      formatLogisticsNumber_(
        result.knownCargoWeightKg,
        1
      ),
      formatLogisticsNumber_(
        result.volumeM3,
        3
      )
    ].join('\t')
  );


  return lines.join('\n');
}


function formatLogisticsNumber_(
  value,
  digits
) {
  const number =
    Number(value) || 0;


  return number
    .toLocaleString(
      'ru-RU',
      {
        minimumFractionDigits:
          digits,

        maximumFractionDigits:
          digits
      }
    );
}
