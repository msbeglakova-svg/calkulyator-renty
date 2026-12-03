const LOT_DISCOUNT_CFG = {
  PRICE_NO_VAT_COL: 6,
  PRICE_VAT_COL: 7
};


// =====================================================
// ОТКРЫТЬ ОКНО "СКИДКА НА ТЕКУЩИЙ ЛОТ"
// =====================================================

function openLotDiscountDialog() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();


  if (
    !sheet ||
    !inferSheetType_(sheet)
  ) {
    ui.alert(
      'Сначала открой лист расчёта.'
    );

    return;
  }


  const data =
    getLotDiscountDialogData_(
      sheet
    );


  const dataJson =
    JSON.stringify(data)
      .replace(
        /</g,
        '\\u003c'
      );


  const html =
    HtmlService
      .createHtmlOutput(
        `
<!DOCTYPE html>
<html>
<head>
  <base target="_top">

  <style>
    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      font-family: Arial, sans-serif;
      background: #f6f7f9;
      color: #1f2937;
    }

    .app {
      padding: 18px;
    }

    .title {
      font-size: 19px;
      font-weight: 800;
      margin-bottom: 4px;
    }

    .subtitle {
      font-size: 12px;
      line-height: 1.45;
      color: #64748b;
      margin-bottom: 14px;
    }

    .summary {
      background: #eff6ff;
      border: 1px solid #bfdbfe;
      border-radius: 8px;
      padding: 12px;
      margin-bottom: 12px;
    }

    .summary-label {
      font-size: 11px;
      color: #64748b;
      margin-bottom: 4px;
    }

    .summary-value {
      font-size: 22px;
      font-weight: 800;
      color: #1e3a8a;
    }

    .section {
      background: #ffffff;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
      padding: 13px;
      margin-bottom: 12px;
    }

    .section-title {
      font-size: 12px;
      font-weight: 800;
      text-transform: uppercase;
      color: #475569;
      letter-spacing: .3px;
      margin-bottom: 9px;
    }

    .mode-card {
      display: block;
      border: 1px solid #dbe2ea;
      border-radius: 7px;
      padding: 10px;
      margin-bottom: 8px;
      background: #fff;
      cursor: pointer;
    }

    .mode-card:hover {
      background: #f8fafc;
    }

    .mode-card input {
      width: auto;
      margin-right: 7px;
    }

    .mode-title {
      font-size: 13px;
      font-weight: 700;
    }

    .field {
      margin-top: 10px;
    }

    label.field-label {
      display: block;
      font-size: 11px;
      color: #475569;
      margin-bottom: 4px;
    }

    input[type="text"] {
      width: 100%;
      border: 1px solid #cbd5e1;
      border-radius: 6px;
      background: white;
      padding: 9px;
      font-size: 13px;
    }

    .preview {
      background: #f8fafc;
      border-radius: 7px;
      padding: 11px;
      font-size: 12px;
      line-height: 1.55;
      white-space: pre-line;
    }

    .preview strong {
      font-size: 14px;
    }

    .warn {
      margin-top: 8px;
      color: #b45309;
      font-size: 11px;
      line-height: 1.4;
    }

    .actions {
      display: flex;
      justify-content: flex-end;
      gap: 8px;
      margin-top: 14px;
    }

    button {
      border-radius: 6px;
      padding: 9px 14px;
      cursor: pointer;
      font-weight: 700;
      font-size: 12px;
    }

    .secondary {
      border: 1px solid #cbd5e1;
      background: white;
      color: #334155;
    }

    .primary {
      border: 0;
      background: #1d4ed8;
      color: white;
    }

    .primary:disabled {
      opacity: .55;
      cursor: default;
    }

    .status {
      min-height: 16px;
      margin-top: 8px;
      font-size: 11px;
      color: #64748b;
      white-space: pre-line;
    }
  </style>
</head>

<body>
  <div class="app">

    <div class="title">
      Скидка на текущий лот
    </div>

    <div class="subtitle">
      Скидка применяется один раз к текущим продажным ценам
      всех заполненных позиций. Источник цен не важен:
      прайс или ручной ввод.
    </div>


    <div class="summary">

      <div class="summary-label">
        Текущая сумма товарного лота с НДС
      </div>

      <div
        id="currentTotal"
        class="summary-value"
      ></div>

    </div>


    <div class="section">

      <div class="section-title">
        Что задать
      </div>


      <label class="mode-card">
        <input
          type="radio"
          name="mode"
          value="PERCENT"
          onchange="renderMode()"
          checked
        >

        <span class="mode-title">
          Скидку, %
        </span>
      </label>


      <label class="mode-card">
        <input
          type="radio"
          name="mode"
          value="TARGET_TOTAL"
          onchange="renderMode()"
        >

        <span class="mode-title">
          Итоговую сумму лота с НДС
        </span>
      </label>


      <div
        id="percentBlock"
        class="field"
      >
        <label class="field-label">
          Скидка, %
        </label>

        <input
          id="discountPercent"
          type="text"
          inputmode="decimal"
          placeholder="Например: 5"
          oninput="updatePreview()"
        >
      </div>


      <div
        id="targetBlock"
        class="field"
        style="display:none;"
      >
        <label class="field-label">
          Желаемая сумма лота с НДС, ₽
        </label>

        <input
          id="targetTotal"
          type="text"
          inputmode="decimal"
          placeholder="Например: 1 400 000"
          oninput="updatePreview()"
        >
      </div>

    </div>


    <div class="section">

      <div class="section-title">
        Результат
      </div>

      <div
        id="preview"
        class="preview"
      ></div>

      <div
        id="roundingNote"
        class="warn"
      ></div>

    </div>


    <div class="actions">

      <button
        class="secondary"
        type="button"
        onclick="google.script.host.close()"
      >
        Отмена
      </button>

      <button
        id="applyButton"
        class="primary"
        type="button"
        onclick="applyDiscount()"
      >
        Применить скидку
      </button>

    </div>


    <div
      id="status"
      class="status"
    ></div>

  </div>


  <script>
    const initial =
      ${dataJson};


    function byId(id) {
      return document.getElementById(id);
    }


    function normalizeNumber(value) {
      const cleaned =
        String(value || '')
          .trim()
          .replace(/\\u00A0/g, '')
          .replace(/\\u202F/g, '')
          .replace(/\\s/g, '')
          .replace(',', '.');

      const number =
        Number(cleaned);

      return Number.isFinite(number)
        ? number
        : null;
    }


    function formatMoney(value) {
      const number =
        Number(value);

      if (!Number.isFinite(number)) {
        return '—';
      }

      return number
        .toLocaleString(
          'ru-RU',
          {
            minimumFractionDigits: 2,
            maximumFractionDigits: 2
          }
        ) +
        ' ₽';
    }


    function formatPercent(value) {
      const number =
        Number(value);

      if (!Number.isFinite(number)) {
        return '—';
      }

      return number
        .toLocaleString(
          'ru-RU',
          {
            minimumFractionDigits: 2,
            maximumFractionDigits: 4
          }
        ) +
        ' %';
    }


    function currentMode() {
      const checked =
        document.querySelector(
          'input[name="mode"]:checked'
        );

      return checked
        ? checked.value
        : 'PERCENT';
    }


    function resolvePreview() {
      const current =
        Number(initial.currentTotalVat);

      const mode =
        currentMode();


      if (
        !Number.isFinite(current) ||
        current <= 0
      ) {
        return {
          ok: false,
          message:
            'Нет текущей суммы лота.'
        };
      }


      let percent = null;
      let target = null;


      if (
        mode === 'PERCENT'
      ) {
        percent =
          normalizeNumber(
            byId(
              'discountPercent'
            ).value
          );


        if (
          percent === null ||
          percent < 0 ||
          percent >= 100
        ) {
          return {
            ok: false,
            message:
              'Укажи скидку от 0 до 100 %.'
          };
        }


        target =
          current *
          (
            1 -
            percent / 100
          );

      } else {
        target =
          normalizeNumber(
            byId(
              'targetTotal'
            ).value
          );


        if (
          target === null ||
          target <= 0
        ) {
          return {
            ok: false,
            message:
              'Укажи итоговую сумму больше 0.'
          };
        }


        if (
          target > current
        ) {
          return {
            ok: false,
            message:
              'Итоговая сумма выше текущей. Это уже не скидка.'
          };
        }


        percent =
          (
            1 -
            target / current
          ) *
          100;
      }


      const discountAmount =
        current - target;


      return {
        ok: true,
        percent: percent,
        target: target,
        discountAmount:
          discountAmount
      };
    }


    function renderMode() {
      const mode =
        currentMode();


      byId('percentBlock')
        .style.display =
          mode === 'PERCENT'
            ? 'block'
            : 'none';


      byId('targetBlock')
        .style.display =
          mode === 'TARGET_TOTAL'
            ? 'block'
            : 'none';


      updatePreview();
    }


    function updatePreview() {
      const result =
        resolvePreview();

      const preview =
        byId('preview');

      const note =
        byId('roundingNote');

      const button =
        byId('applyButton');


      if (!result.ok) {
        preview.textContent =
          result.message;

        note.textContent = '';

        button.disabled =
          true;

        return;
      }


      preview.innerHTML =
        '<strong>Скидка: ' +
        formatPercent(
          result.percent
        ) +
        '</strong>\\n' +
        'Сумма скидки: ' +
        formatMoney(
          result.discountAmount
        ) +
        '\\n' +
        'Целевая сумма: ' +
        formatMoney(
          result.target
        );


      note.textContent =
        'Из-за округления единичных цен до копеек фактический итог может отличаться на небольшую сумму. Скрипт дополнительно скорректирует одну позицию, чтобы приблизить итог к цели.';


      button.disabled =
        false;
    }


    function applyDiscount() {
      const result =
        resolvePreview();

      if (!result.ok) {
        updatePreview();
        return;
      }


      const button =
        byId('applyButton');

      const status =
        byId('status');


      button.disabled =
        true;


      status.textContent =
        'Применяем скидку...';


      const payload = {
        sheetId:
          initial.sheetId,

        mode:
          currentMode(),

        discountPercent:
          byId(
            'discountPercent'
          ).value,

        targetTotal:
          byId(
            'targetTotal'
          ).value
      };


      google.script.run
        .withSuccessHandler(
          function(response) {

            status.textContent =
              response &&
              response.message
                ? response.message
                : 'Готово.';


            setTimeout(
              function() {
                google.script.host.close();
              },
              1100
            );
          }
        )
        .withFailureHandler(
          function(error) {

            button.disabled =
              false;


            status.textContent =
              'Ошибка: ' +
              (
                error &&
                error.message
                  ? error.message
                  : String(error)
              );
          }
        )
        .applyLotDiscount(
          payload
        );
    }


    byId('currentTotal')
      .textContent =
        formatMoney(
          initial.currentTotalVat
        );


    if (
      initial.invalidRows &&
      initial.invalidRows.length
    ) {
      byId('preview')
        .textContent =
          'Сначала проверь цены в строках: ' +
          initial.invalidRows.join(', ');

      byId('applyButton')
        .disabled =
          true;
    } else {
      updatePreview();
    }
  </script>

</body>
</html>
        `
      )
      .setWidth(
        620
      )
      .setHeight(
        650
      );


  ui.showModalDialog(
    html,
    'Скидка на текущий лот'
  );
}


// =====================================================
// ДАННЫЕ ДЛЯ ДИАЛОГА
// =====================================================

function getLotDiscountDialogData_(
  sheet
) {
  const state =
    getLotDiscountState_(
      sheet
    );


  return {
    sheetId:
      sheet.getSheetId(),

    currentTotalVat:
      state.currentTotalVat,

    pricedRows:
      state.items.length,

    invalidRows:
      state.invalidRows
  };
}


// =====================================================
// СОБРАТЬ ТЕКУЩИЙ ЛОТ
//
// Скидка работает от ТЕКУЩИХ цен G.
// F пересчитывается из новой G по НДС.
// =====================================================

function getLotDiscountState_(
  sheet
) {
  const layout =
    getLayout_(
      sheet
    );


  const rowCount =
    layout.lastProductRow -
    layout.firstRow +
    1;


  if (
    rowCount <= 0
  ) {
    return {
      items: [],
      invalidRows: [],
      currentTotalVat: 0
    };
  }


  const values =
    sheet
      .getRange(
        layout.firstRow,
        2,
        rowCount,
        6
      )
      .getValues();


  const items = [];
  const invalidRows = [];

  let totalVat = 0;


  for (
    let i = 0;
    i < values.length;
    i++
  ) {
    const sheetRow =
      layout.firstRow +
      i;


    const name =
      String(
        values[i][0] || ''
      )
        .trim();


    const quantity =
      Number(
        values[i][1]
      );


    const priceVat =
      Number(
        values[i][5]
      );


    if (!name) {
      continue;
    }


    if (
      !Number.isFinite(quantity) ||
      quantity <= 0
    ) {
      continue;
    }


    if (
      !Number.isFinite(priceVat) ||
      priceVat <= 0
    ) {
      invalidRows.push(
        sheetRow
      );

      continue;
    }


    const lineTotalVat =
      roundLotDiscountMoney_(
        quantity *
        priceVat
      );


    items.push({
      row:
        sheetRow,

      name:
        name,

      quantity:
        quantity,

      currentPriceVat:
        priceVat,

      currentLineTotalVat:
        lineTotalVat
    });


    totalVat +=
      lineTotalVat;
  }


  return {
    items:
      items,

    invalidRows:
      invalidRows,

    currentTotalVat:
      roundLotDiscountMoney_(
        totalVat
      )
  };
}


// =====================================================
// ПРИМЕНИТЬ СКИДКУ
// =====================================================

function applyLotDiscount(
  payload
) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const sheet =
    findLotDiscountSheetById_(
      ss,
      payload &&
      payload.sheetId
    );


  if (
    !sheet ||
    !inferSheetType_(
      sheet
    )
  ) {
    throw new Error(
      'Расчётный лист не найден.'
    );
  }


  const state =
    getLotDiscountState_(
      sheet
    );


  if (
    state.invalidRows.length > 0
  ) {
    throw new Error(
      'Сначала проверь цену с НДС в строках: ' +
      state.invalidRows.join(
        ', '
      )
    );
  }


  if (
    state.items.length === 0 ||
    state.currentTotalVat <= 0
  ) {
    throw new Error(
      'Нет заполненных позиций с количеством и ценой.'
    );
  }


  const mode =
    String(
      payload &&
      payload.mode
        ? payload.mode
        : ''
    )
      .trim()
      .toUpperCase();


  let targetTotalVat = 0;
  let discountPercent = 0;


  if (
    mode === 'PERCENT'
  ) {
    discountPercent =
      parseLotDiscountNumber_(
        payload.discountPercent
      );


    if (
      !Number.isFinite(
        discountPercent
      ) ||
      discountPercent < 0 ||
      discountPercent >= 100
    ) {
      throw new Error(
        'Укажи скидку от 0 до 100 %.'
      );
    }


    targetTotalVat =
      state.currentTotalVat *
      (
        1 -
        discountPercent / 100
      );

  } else if (
    mode === 'TARGET_TOTAL'
  ) {
    targetTotalVat =
      parseLotDiscountNumber_(
        payload.targetTotal
      );


    if (
      !Number.isFinite(
        targetTotalVat
      ) ||
      targetTotalVat <= 0
    ) {
      throw new Error(
        'Укажи итоговую сумму больше 0.'
      );
    }


    if (
      targetTotalVat >
      state.currentTotalVat
    ) {
      throw new Error(
        'Итоговая сумма выше текущей. Это уже не скидка.'
      );
    }


    discountPercent =
      (
        1 -
        targetTotalVat /
        state.currentTotalVat
      ) *
      100;

  } else {
    throw new Error(
      'Неизвестный режим скидки.'
    );
  }


  targetTotalVat =
    roundLotDiscountMoney_(
      targetTotalVat
    );


  const factor =
    targetTotalVat /
    state.currentTotalVat;


  // ------------------------------------------
  // 1. Пропорционально снижаем текущую G
  // ------------------------------------------

  const adjusted =
    state.items.map(
      item => {

        const newPriceVat =
          roundLotDiscountMoney_(
            item.currentPriceVat *
            factor
          );


        return {
          row:
            item.row,

          name:
            item.name,

          quantity:
            item.quantity,

          priceVat:
            newPriceVat
        };
      }
    );


  // ------------------------------------------
  // 2. Корректируем одну строку,
  //    чтобы максимально приблизить итог
  //    к целевой сумме.
  //
  // Выбираем строку с минимальным количеством:
  // один шаг цены 0,01 ₽ даст минимальное
  // изменение общей суммы.
  // ------------------------------------------

  let actualTotalVat =
    calculateLotDiscountAdjustedTotal_(
      adjusted
    );


  let residual =
    roundLotDiscountMoney_(
      targetTotalVat -
      actualTotalVat
    );


  if (
    Math.abs(residual) >= 0.01 &&
    adjusted.length > 0
  ) {
    const correctionItem =
      adjusted
        .slice()
        .sort(
          (a, b) =>
            a.quantity -
            b.quantity
        )[0];


    const unitDelta =
      residual /
      correctionItem.quantity;


    const correctedPriceVat =
      roundLotDiscountMoney_(
        correctionItem.priceVat +
        unitDelta
      );


    if (
      correctedPriceVat > 0
    ) {
      correctionItem.priceVat =
        correctedPriceVat;
    }


    actualTotalVat =
      calculateLotDiscountAdjustedTotal_(
        adjusted
      );


    residual =
      roundLotDiscountMoney_(
        targetTotalVat -
        actualTotalVat
      );
  }


  // ------------------------------------------
  // 3. Пишем F и G блоком.
  //
  // Пустые / нетоварные строки сохраняем.
  // ------------------------------------------

  const layout =
    getLayout_(
      sheet
    );


  const rowCount =
    layout.lastProductRow -
    layout.firstRow +
    1;


  const currentPrices =
    sheet
      .getRange(
        layout.firstRow,
        LOT_DISCOUNT_CFG
          .PRICE_NO_VAT_COL,
        rowCount,
        2
      )
      .getValues();


  const pricesToWrite =
    currentPrices.map(
      row => [
        row[0],
        row[1]
      ]
    );


  adjusted.forEach(
    item => {

      const index =
        item.row -
        layout.firstRow;


      const priceVat =
        roundLotDiscountMoney_(
          item.priceVat
        );


      const priceNoVat =
        roundLotDiscountMoney_(
          priceVat /
          (
            1 +
            RENT_CFG.VAT
          )
        );


      pricesToWrite[index][0] =
        priceNoVat;


      pricesToWrite[index][1] =
        priceVat;
    }
  );


  sheet
    .getRange(
      layout.firstRow,
      LOT_DISCOUNT_CFG
        .PRICE_NO_VAT_COL,
      rowCount,
      2
    )
    .setValues(
      pricesToWrite
    );


  SpreadsheetApp.flush();


  // Скидка меняет только цены. Доставка закреплена за объёмом.

  SpreadsheetApp.flush();


  const finalState =
    getLotDiscountState_(
      sheet
    );


  const finalTotalVat =
    finalState.currentTotalVat;


  const actualDiscountAmount =
    roundLotDiscountMoney_(
      state.currentTotalVat -
      finalTotalVat
    );


  const actualDiscountPercent =
    state.currentTotalVat > 0
      ? (
          actualDiscountAmount /
          state.currentTotalVat
        ) *
        100
      : 0;


  const differenceFromTarget =
    roundLotDiscountMoney_(
      finalTotalVat -
      targetTotalVat
    );


  const messageParts = [
    'Скидка применена.',
    'Было: ' +
      formatLotDiscountMoney_(
        state.currentTotalVat
      ) +
      ' ₽.',
    'Стало: ' +
      formatLotDiscountMoney_(
        finalTotalVat
      ) +
      ' ₽.',
    'Скидка: ' +
      formatLotDiscountPercent_(
        actualDiscountPercent
      ) +
      ' %.'
  ];


  if (
    Math.abs(
      differenceFromTarget
    ) >= 0.01
  ) {
    messageParts.push(
      'Отклонение от целевой суммы из-за округления единичных цен: ' +
      formatLotDiscountMoney_(
        differenceFromTarget
      ) +
      ' ₽.'
    );
  }


  ss.toast(
    messageParts.join(' '),
    'ЦЕНЫ',
    6
  );


  return {
    success:
      true,

    previousTotalVat:
      state.currentTotalVat,

    targetTotalVat:
      targetTotalVat,

    finalTotalVat:
      finalTotalVat,

    discountAmount:
      actualDiscountAmount,

    discountPercent:
      actualDiscountPercent,

    differenceFromTarget:
      differenceFromTarget,

    message:
      messageParts.join(
        '\n'
      )
  };
}


// =====================================================
// ИТОГ ПО РАССЧИТАННЫМ ЦЕНАМ
// =====================================================

function calculateLotDiscountAdjustedTotal_(
  items
) {
  let total = 0;


  items.forEach(
    item => {

      total +=
        Number(
          item.quantity
        ) *
        Number(
          item.priceVat
        );
    }
  );


  return roundLotDiscountMoney_(
    total
  );
}


// =====================================================
// СЛУЖЕБНЫЕ
// =====================================================

function findLotDiscountSheetById_(
  ss,
  sheetId
) {
  return ss
    .getSheets()
    .find(
      sheet =>
        String(
          sheet.getSheetId()
        ) ===
        String(
          sheetId
        )
    ) ||
    null;
}


function parseLotDiscountNumber_(
  value
) {
  const cleaned =
    String(
      value === null ||
      value === undefined
        ? ''
        : value
    )
      .trim()
      .replace(
        /\u00A0/g,
        ''
      )
      .replace(
        /\u202F/g,
        ''
      )
      .replace(
        /\s/g,
        ''
      )
      .replace(
        '%',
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


  return Number.isFinite(
    number
  )
    ? number
    : NaN;
}


function roundLotDiscountMoney_(
  value
) {
  const number =
    Number(
      value
    );


  if (
    !Number.isFinite(
      number
    )
  ) {
    return 0;
  }


  return Math.round(
    number * 100
  ) / 100;
}


function formatLotDiscountMoney_(
  value
) {
  const number =
    Number(
      value
    ) || 0;


  return number
    .toLocaleString(
      'ru-RU',
      {
        minimumFractionDigits:
          2,

        maximumFractionDigits:
          2
      }
    );
}


function formatLotDiscountPercent_(
  value
) {
  const number =
    Number(
      value
    ) || 0;


  return number
    .toLocaleString(
      'ru-RU',
      {
        minimumFractionDigits:
          2,

        maximumFractionDigits:
          4
      }
    );
}
