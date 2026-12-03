// =====================================================
// НОРМАЛИЗАЦИЯ КОЛИЧЕСТВА
//
// Исправляет вставленные значения вида:
// 5 000
// 5 000   (неразрывный пробел)
// 5 000   (узкий неразрывный пробел)
// 5 000,00
//
// Работает только в колонке C на листах расчёта.
// Не создаёт отдельный onEdit — вызывается из существующего.
// =====================================================

function handleQuantityNormalizeEdit_(e) {
  if (
    !e ||
    !e.range
  ) {
    return false;
  }


  const sheet =
    e.range.getSheet();


  if (
    !inferSheetType_(sheet)
  ) {
    return false;
  }


  const qtyColumn = 3;

  const range =
    e.range;

  const firstColumn =
    range.getColumn();

  const lastColumn =
    range.getLastColumn();

  const firstRow =
    range.getRow();

  const lastRow =
    range.getLastRow();


  if (
    qtyColumn < firstColumn ||
    qtyColumn > lastColumn
  ) {
    return false;
  }


  if (
    lastRow <
    RENT_CFG.FIRST_PRODUCT_ROW
  ) {
    return false;
  }


  const startRow =
    Math.max(
      firstRow,
      RENT_CFG.FIRST_PRODUCT_ROW
    );


  const numRows =
    lastRow -
    startRow +
    1;


  const qtyRange =
    sheet.getRange(
      startRow,
      qtyColumn,
      numRows,
      1
    );


  const values =
    qtyRange.getValues();


  const formulas =
    qtyRange.getFormulas();


  let changed = false;


  const normalized =
    values.map(
      (row, index) => {

        const value =
          row[0];


        if (
          formulas[index][0]
        ) {
          return [
            value
          ];
        }


        if (
          typeof value ===
          'number'
        ) {
          return [
            value
          ];
        }


        const text =
          String(
            value ?? ''
          ).trim();


        if (!text) {
          return [
            value
          ];
        }


        const cleaned =
          text
            .replace(
              /[\s\u00A0\u202F]/g,
              ''
            )
            .replace(
              /['’]/g,
              ''
            )
            .replace(
              ',',
              '.'
            );


        const number =
          Number(
            cleaned
          );


        if (
          !Number.isFinite(
            number
          )
        ) {
          return [
            value
          ];
        }


        changed = true;


        return [
          number
        ];
      }
    );


  if (
    changed
  ) {
    qtyRange.setValues(
      normalized
    );
  }


  return changed;
}
