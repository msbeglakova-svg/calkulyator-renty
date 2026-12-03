const RENT_CFG = {
  VAT: 0.22,

  FIRST_PRODUCT_ROW: 5,

  TEMPLATE_NMC:
    '_ШАБЛОН_С_НМЦ',

  TEMPLATE_NO_NMC:
    '_ШАБЛОН_БЕЗ_НМЦ',

  TYPE_NMC:
    'NMC',

  TYPE_NO_NMC:
    'NO_NMC',

  NMC_ITEMS:
    'ITEMS',

  NMC_TOTAL:
    'TOTAL',

  DELIVERY_NONE:
    'NONE',

  DELIVERY_TOTAL:
    'TOTAL'
};


// =====================================================
// КЛЮЧ НАСТРОЕК ДЛЯ КОНКРЕТНОГО ЛИСТА
// =====================================================

function sheetConfigKey_(sheet) {
  return `RENT_CFG_${sheet.getSheetId()}`;
}


// =====================================================
// ОПРЕДЕЛЕНИЕ ТИПА ЛИСТА
// =====================================================

function inferSheetType_(sheet) {
  if (!sheet) {
    return null;
  }

  const name =
    String(sheet.getName()).trim();


  // -----------------------------------------
  // 1. СНАЧАЛА ОПРЕДЕЛЯЕМ ПО НАЗВАНИЮ ЛИСТА
  // -----------------------------------------

  if (
    name === RENT_CFG.TEMPLATE_NMC ||
    name.startsWith('С НМЦ')
  ) {
    return RENT_CFG.TYPE_NMC;
  }


  if (
    name === RENT_CFG.TEMPLATE_NO_NMC ||
    name.startsWith('Без НМЦ')
  ) {
    return RENT_CFG.TYPE_NO_NMC;
  }


  // -----------------------------------------
  // 2. ЗАПАСНАЯ ПРОВЕРКА ПО ШАПКЕ
  //
  // B2 НЕ ИСПОЛЬЗУЕМ,
  // потому что там теперь контрагент.
  // -----------------------------------------

  let h4 = '';
  let o4 = '';

  try {
    h4 =
      String(
        sheet
          .getRange('H4')
          .getDisplayValue()
      )
        .trim()
        .toLowerCase();

    o4 =
      String(
        sheet
          .getRange('O4')
          .getDisplayValue()
      )
        .trim()
        .toLowerCase();

  } catch (error) {
    return null;
  }


  // В расчёте С НМЦ H4 содержит НМЦ
  if (
    h4.includes('нмц')
  ) {
    return RENT_CFG.TYPE_NMC;
  }


  // В расчёте БЕЗ НМЦ
  // H4 = с/с с НДС
  // O4 = наценка / чистая прибыль в %
  if (
    h4.includes('с/с') &&
    (
      o4.includes('нацен') ||
      o4.includes('прибыл')
    )
  ) {
    return RENT_CFG.TYPE_NO_NMC;
  }


  return null;
}


// =====================================================
// ПОЛУЧИТЬ НАСТРОЙКИ ЛИСТА
// =====================================================

function getSheetConfig_(sheet) {
  const props =
    PropertiesService
      .getDocumentProperties();


  const raw =
    props.getProperty(
      sheetConfigKey_(sheet)
    );


  if (raw) {
    try {
      return JSON.parse(raw);
    } catch (error) {
      // Если старое свойство вдруг повреждено,
      // создадим конфигурацию заново ниже.
    }
  }


  const type =
    inferSheetType_(sheet);


  return {
    type: type,

    nmcMode:
      type === RENT_CFG.TYPE_NMC
        ? RENT_CFG.NMC_ITEMS
        : null,

    nmcTotal: 0,

    deliveryMode:
      RENT_CFG.DELIVERY_NONE,

    deliveryTotal: 0
  };
}


// =====================================================
// СОХРАНИТЬ НАСТРОЙКИ ЛИСТА
// =====================================================

function saveSheetConfig_(sheet, config) {
  PropertiesService
    .getDocumentProperties()
    .setProperty(
      sheetConfigKey_(sheet),
      JSON.stringify(config)
    );
}


// =====================================================
// ПРЕОБРАЗОВАНИЕ ВВЕДЁННОГО ТЕКСТА В ЧИСЛО
//
// Поддерживает:
//
// 47 000
// 47000
// 47 000,50
// 47000.50
// 25%
// =====================================================

function parseNumber_(text) {
  const cleaned =
    String(text)
      .trim()
      .replace(/\u00A0/g, '')
      .replace(/\s/g, '')
      .replace('%', '')
      .replace(',', '.');


  const number =
    Number(cleaned);


  if (!Number.isFinite(number)) {
    throw new Error(
      'Не удалось распознать число.'
    );
  }


  return number;
}