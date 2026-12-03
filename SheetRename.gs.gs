// =====================================================
// АВТОМАТИЧЕСКОЕ НАЗВАНИЕ ЛИСТА
//
// При заполнении контрагента в B2:G3:
//
// С НМЦ — ООО Ромашка
// Без НМЦ — ООО Ромашка
//
// Остальную логику калькулятора не затрагивает.
// =====================================================


function handleCalculationSheetRename_(e) {

  if (!e || !e.range) {
    return false;
  }

  const sheet =
    e.range.getSheet();


  // Шаблоны не переименовываем
  const currentName =
    sheet.getName();

  if (
    currentName === RENT_CFG.TEMPLATE_NMC ||
    currentName === RENT_CFG.TEMPLATE_NO_NMC
  ) {
    return false;
  }


  const type =
    inferSheetType_(sheet);

  if (!type) {
    return false;
  }


  // ---------------------------------------------------
  // Реагируем ТОЛЬКО на область контрагента B2:G3
  // ---------------------------------------------------

  const editRow1 =
    e.range.getRow();

  const editRow2 =
    e.range.getLastRow();

  const editCol1 =
    e.range.getColumn();

  const editCol2 =
    e.range.getLastColumn();


  const touchesCounterparty =
    editRow1 <= 3 &&
    editRow2 >= 2 &&
    editCol1 <= 7 &&
    editCol2 >= 2;


  if (!touchesCounterparty) {
    return false;
  }


  // Значение объединённой ячейки находится в B2
  const counterparty =
    String(
      sheet
        .getRange('B2')
        .getDisplayValue()
    )
      .trim();


  // Если название удалили —
  // имя листа не трогаем.
  if (!counterparty) {
    return true;
  }


  const prefix =
    type === RENT_CFG.TYPE_NMC
      ? 'С НМЦ'
      : 'Без НМЦ';


  // ---------------------------------------------------
  // Убираем символы, запрещённые в названии листа
  // ---------------------------------------------------

  let safeName =
    counterparty
      .replace(/[\[\]\:\*\?\/\\]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();


  if (!safeName) {
    return true;
  }


  // Google Sheets: максимум 100 символов
  const maxCounterpartyLength =
    100 - prefix.length - 3;


  safeName =
    safeName.substring(
      0,
      maxCounterpartyLength
    );


  const baseName =
    `${prefix} — ${safeName}`;


  const finalName =
    makeUniqueCalculationSheetName_(
      sheet,
      baseName
    );


  if (
    sheet.getName() !== finalName
  ) {

    sheet.setName(
      finalName
    );

  }


  return true;
}


// =====================================================
// ЕСЛИ ЛИСТ С ТАКИМ ИМЕНЕМ УЖЕ ЕСТЬ
//
// С НМЦ — ООО Ромашка
// С НМЦ — ООО Ромашка (2)
// С НМЦ — ООО Ромашка (3)
// =====================================================

function makeUniqueCalculationSheetName_(
  currentSheet,
  baseName
) {

  const ss =
    currentSheet.getParent();


  const sheets =
    ss.getSheets();


  const occupied =
    new Set();


  sheets.forEach(
    sheet => {

      if (
        sheet.getSheetId() !==
        currentSheet.getSheetId()
      ) {

        occupied.add(
          sheet.getName()
        );

      }

    }
  );


  if (
    !occupied.has(baseName)
  ) {

    return baseName;

  }


  let number = 2;


  while (true) {

    const suffix =
      ` (${number})`;


    const allowedBaseLength =
      100 - suffix.length;


    const candidate =
      baseName
        .substring(
          0,
          allowedBaseLength
        ) +
      suffix;


    if (
      !occupied.has(candidate)
    ) {

      return candidate;

    }


    number++;
  }
}