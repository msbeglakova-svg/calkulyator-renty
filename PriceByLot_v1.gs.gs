const PRICE_BY_LOT_CFG = {
  CATALOG_SHEET: 'НОМЕНКЛАТУРА',
  FIRST_CATALOG_ROW: 2,

  // В расчёт пишем:
  // F = цена без НДС
  // G = цена с НДС
  CALC_PRICE_NO_VAT_COL: 6,
  CALC_PRICE_VAT_COL: 7,

  BANDS: [
    {
      key: 'C',
      catalogCol: 3,
      label: '0–0,5 млн',
      min: 0,
      max: 500000,
      minInclusive: true,
      maxInclusive: false
    },
    {
      key: 'D',
      catalogCol: 4,
      label: '0,5–1 млн',
      min: 500000,
      max: 1000000,
      minInclusive: true,
      maxInclusive: false
    },
    {
      key: 'E',
      catalogCol: 5,
      label: '1–3 млн',
      min: 1000000,
      max: 3000000,
      minInclusive: true,
      maxInclusive: false
    },
    {
      key: 'F',
      catalogCol: 6,
      label: '3–5 млн',
      min: 3000000,
      max: 5000000,
      minInclusive: true,
      maxInclusive: true
    },
    {
      key: 'G',
      catalogCol: 7,
      label: 'свыше 5 млн',
      min: 5000000,
      max: null,
      minInclusive: false,
      maxInclusive: false
    }
  ]
};


// =====================================================
// ОТКРЫТЬ ОКНО "РАССЧИТАТЬ ПО ПРАЙСУ"
// =====================================================

function openPriceByLotDialog() {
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
    getPriceByLotDialogData_(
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

    .mode-note {
      margin: 5px 0 0 24px;
      color: #64748b;
      font-size: 11px;
      line-height: 1.4;
    }

    select {
      width: 100%;
      border: 1px solid #cbd5e1;
      border-radius: 6px;
      background: white;
      padding: 9px;
      font-size: 12px;
    }

    .manual-block {
      margin-top: 10px;
    }

    .preview {
      background: #f8fafc;
      border-radius: 7px;
      padding: 10px;
      font-size: 12px;
      line-height: 1.5;
      white-space: pre-line;
    }

    .preview.ok {
      background: #f0fdf4;
      border: 1px solid #bbf7d0;
    }

    .preview.warn {
      background: #fff7ed;
      border: 1px solid #fed7aa;
    }

    .band-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 11px;
      margin-top: 8px;
    }

    .band-table th,
    .band-table td {
      border-bottom: 1px solid #e5e7eb;
      padding: 6px 5px;
      text-align: left;
      vertical-align: top;
    }

    .band-table th {
      color: #64748b;
      font-weight: 700;
    }

    .muted {
      color: #94a3b8;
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
      Рассчитать по прайсу
    </div>

    <div class="subtitle">
      Прайс хранит цены без НДС. Для автоматического выбора
      колонка определяется по общей стоимости товарного лота
      с НДС 22%. Доставка в сумму лота не входит.
    </div>


    <div class="section">

      <div class="section-title">
        Режим
      </div>


      <label class="mode-card">
        <input
          type="radio"
          name="mode"
          value="AUTO"
          onchange="renderMode()"
          checked
        >

        <span class="mode-title">
          Автоматически по сумме лота
        </span>

        <div class="mode-note">
          Скрипт проверит каждую ценовую колонку и выберет ту,
          в которой итоговая сумма лота с НДС попадает
          в соответствующий диапазон.
        </div>
      </label>


      <label class="mode-card">
        <input
          type="radio"
          name="mode"
          value="MANUAL"
          onchange="renderMode()"
        >

        <span class="mode-title">
          Выбрать колонку вручную
        </span>

        <div class="mode-note">
          Выбранная ценовая колонка будет применена ко всем
          найденным позициям независимо от суммы заказа.
        </div>
      </label>


      <div
        id="manualBlock"
        class="manual-block"
        style="display:none;"
      >
        <select id="bandKey">
        </select>
      </div>

    </div>


    <div class="section">

      <div class="section-title">
        Проверка прайса по текущему количеству
      </div>

      <div
        id="autoPreview"
        class="preview"
      ></div>

      <table class="band-table">
        <thead>
          <tr>
            <th>Колонка</th>
            <th>Сумма лота с НДС</th>
            <th>Попадает в диапазон</th>
          </tr>
        </thead>

        <tbody id="bandRows">
        </tbody>
      </table>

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
        onclick="applyPrice()"
      >
        Применить цены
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


    function escapeHtml(value) {
      return String(value || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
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


    function currentMode() {
      const checked =
        document.querySelector(
          'input[name="mode"]:checked'
        );

      return checked
        ? checked.value
        : 'AUTO';
    }


    function renderBandSelect() {
      byId('bandKey').innerHTML =
        initial.bands
          .map(
            function(band) {
              return (
                '<option value="' +
                escapeHtml(band.key) +
                '">' +
                escapeHtml(
                  band.key +
                  ' — ' +
                  band.label
                ) +
                '</option>'
              );
            }
          )
          .join('');


      if (initial.autoBandKey) {
        byId('bandKey').value =
          initial.autoBandKey;
      }
    }


    function renderBandRows() {
      byId('bandRows').innerHTML =
        initial.bandPreviews
          .map(
            function(item) {
              const totalText =
                item.available
                  ? formatMoney(item.totalVat)
                  : 'нет полной цены';


              const okText =
                item.available
                  ? (
                      item.matches
                        ? 'Да'
                        : 'Нет'
                    )
                  : '—';


              return (
                '<tr>' +
                  '<td>' +
                    escapeHtml(
                      item.key +
                      ' · ' +
                      item.label
                    ) +
                  '</td>' +
                  '<td>' +
                    escapeHtml(totalText) +
                  '</td>' +
                  '<td>' +
                    escapeHtml(okText) +
                  '</td>' +
                '</tr>'
              );
            }
          )
          .join('');
    }


    function renderAutoPreview() {
      const root =
        byId('autoPreview');


      if (
        initial.autoBandKey
      ) {
        root.className =
          'preview ok';

        root.textContent =
          'Автоматически будет выбрана колонка ' +
          initial.autoBandKey +
          ' — ' +
          initial.autoBandLabel +
          '.\\n' +
          'Расчётная сумма лота с НДС: ' +
          formatMoney(
            initial.autoTotalVat
          );

        return;
      }


      root.className =
        'preview warn';


      const parts = [];


      if (
        initial.autoIssue
      ) {
        parts.push(
          initial.autoIssue
        );
      }


      if (
        initial.missingCatalogNames &&
        initial.missingCatalogNames.length
      ) {
        parts.push(
          'Нет в НОМЕНКЛАТУРЕ: ' +
          initial.missingCatalogNames
            .join('; ')
        );
      }


      root.textContent =
        parts.length
          ? parts.join('\\n')
          : 'Автоматически определить колонку не удалось. Выбери её вручную.';
    }


    function renderMode() {
      const mode =
        currentMode();


      byId('manualBlock')
        .style.display =
          mode === 'MANUAL'
            ? 'block'
            : 'none';


      const button =
        byId('applyButton');


      button.disabled =
        mode === 'AUTO' &&
        !initial.autoBandKey;
    }


    function applyPrice() {
      const button =
        byId('applyButton');

      const status =
        byId('status');

      button.disabled = true;

      status.textContent =
        'Применяем цены...';


      const payload = {
        sheetId:
          initial.sheetId,

        mode:
          currentMode(),

        bandKey:
          byId('bandKey').value
      };


      google.script.run
        .withSuccessHandler(
          function(result) {

            status.textContent =
              result && result.message
                ? result.message
                : 'Готово.';

            setTimeout(
              function() {
                google.script.host.close();
              },
              900
            );
          }
        )
        .withFailureHandler(
          function(error) {

            button.disabled = false;

            status.textContent =
              'Ошибка: ' +
              (
                error && error.message
                  ? error.message
                  : String(error)
              );
          }
        )
        .applyPriceByLot(
          payload
        );
    }


    renderBandSelect();
    renderBandRows();
    renderAutoPreview();
    renderMode();
  </script>

</body>
</html>
        `
      )
      .setWidth(720)
      .setHeight(690);


  ui.showModalDialog(
    html,
    'Рассчитать по прайсу'
  );
}


// =====================================================
// ДАННЫЕ ДЛЯ ДИАЛОГА
// =====================================================

function getPriceByLotDialogData_(
  sheet
) {
  const preview =
    buildPriceByLotPreview_(
      sheet
    );


  return {
    sheetId:
      sheet.getSheetId(),

    bands:
      PRICE_BY_LOT_CFG.BANDS.map(
        band => ({
          key: band.key,
          label: band.label
        })
      ),

    bandPreviews:
      preview.bandPreviews,

    autoBandKey:
      preview.autoBand
        ? preview.autoBand.key
        : '',

    autoBandLabel:
      preview.autoBand
        ? preview.autoBand.label
        : '',

    autoTotalVat:
      preview.autoBandPreview
        ? preview.autoBandPreview.totalVat
        : null,

    autoIssue:
      preview.autoIssue || '',

    missingCatalogNames:
      preview.missingCatalogNames
  };
}


// =====================================================
// ПРЕДПРОСМОТР И АВТОВЫБОР КОЛОНКИ
// =====================================================

function buildPriceByLotPreview_(
  sheet
) {
  const catalogData =
    getPriceByLotCatalog_(
      sheet.getParent()
    );


  const orderRows =
    getPriceByLotOrderRows_(
      sheet
    );


  const positiveRows =
    orderRows.filter(
      item =>
        item.name &&
        Number.isFinite(
          item.quantity
        ) &&
        item.quantity > 0
    );


  if (
    positiveRows.length === 0
  ) {
    return {
      bandPreviews:
        PRICE_BY_LOT_CFG.BANDS.map(
          band => ({
            key: band.key,
            label: band.label,
            available: false,
            matches: false,
            totalVat: null
          })
        ),

      autoBand:
        null,

      autoBandPreview:
        null,

      autoIssue:
        'Нет заполненных позиций с количеством.',

      missingCatalogNames:
        []
    };
  }


  const missingCatalogNames = [];


  positiveRows.forEach(
    item => {

      if (
        !catalogData.map.has(
          item.normalizedName
        )
      ) {
        missingCatalogNames.push(
          item.name
        );
      }

    }
  );


  const uniqueMissing =
    Array.from(
      new Set(
        missingCatalogNames
      )
    );


  const bandPreviews =
    PRICE_BY_LOT_CFG.BANDS.map(
      band => {

        let totalVat = 0;

        let available = true;


        for (
          let i = 0;
          i < positiveRows.length;
          i++
        ) {
          const row =
            positiveRows[i];

          const catalogItem =
            catalogData.map.get(
              row.normalizedName
            );


          if (!catalogItem) {
            available = false;
            break;
          }


          const priceNoVat =
            Number(
              catalogItem.prices[
                band.key
              ]
            );


          if (
            !Number.isFinite(
              priceNoVat
            ) ||
            priceNoVat <= 0
          ) {
            available = false;
            break;
          }


          const priceVat =
            roundPriceByLotMoney_(
              priceNoVat *
              (
                1 +
                RENT_CFG.VAT
              )
            );


          totalVat +=
            row.quantity *
            priceVat;
        }


        totalVat =
          roundPriceByLotMoney_(
            totalVat
          );


        return {
          key: band.key,
          label: band.label,
          available: available,
          totalVat:
            available
              ? totalVat
              : null,
          matches:
            available
              ? isPriceByLotTotalInBand_(
                  totalVat,
                  band
                )
              : false
        };
      }
    );


  const matches =
    bandPreviews.filter(
      item =>
        item.available &&
        item.matches
    );


  let autoBand = null;

  let autoBandPreview = null;

  let autoIssue = '';


  if (
    uniqueMissing.length > 0
  ) {
    autoIssue =
      'Автоматический выбор невозможен: не все позиции найдены в НОМЕНКЛАТУРЕ.';

  } else if (
    matches.length === 1
  ) {
    autoBand =
      PRICE_BY_LOT_CFG.BANDS.find(
        band =>
          band.key ===
          matches[0].key
      ) || null;

    autoBandPreview =
      matches[0];

  } else if (
    matches.length === 0
  ) {
    autoIssue =
      'Ни одна колонка не дала сумму, которая попадает в собственный диапазон. Выбери колонку вручную.';

  } else {
    autoIssue =
      'Получилось несколько подходящих колонок. Выбери колонку вручную.';
  }


  return {
    bandPreviews:
      bandPreviews,

    autoBand:
      autoBand,

    autoBandPreview:
      autoBandPreview,

    autoIssue:
      autoIssue,

    missingCatalogNames:
      uniqueMissing
  };
}


// =====================================================
// ПРИМЕНИТЬ ПРАЙС
// =====================================================

function applyPriceByLot(
  payload
) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const sheet =
    findPriceByLotSheetById_(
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


  const mode =
    String(
      payload &&
      payload.mode
        ? payload.mode
        : ''
    )
      .trim()
      .toUpperCase();


  let band = null;

  let preview = null;


  if (
    mode === 'AUTO'
  ) {
    preview =
      buildPriceByLotPreview_(
        sheet
      );


    if (
      !preview.autoBand
    ) {
      throw new Error(
        preview.autoIssue ||
        'Автоматически определить ценовую колонку не удалось.'
      );
    }


    band =
      preview.autoBand;

  } else if (
    mode === 'MANUAL'
  ) {
    const bandKey =
      String(
        payload &&
        payload.bandKey
          ? payload.bandKey
          : ''
      )
        .trim()
        .toUpperCase();


    band =
      PRICE_BY_LOT_CFG.BANDS.find(
        item =>
          item.key ===
          bandKey
      ) || null;


    if (!band) {
      throw new Error(
        'Выбери ценовую колонку.'
      );
    }

  } else {
    throw new Error(
      'Неизвестный режим расчёта по прайсу.'
    );
  }


  const catalogData =
    getPriceByLotCatalog_(
      ss
    );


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
    throw new Error(
      'В расчёте нет товарных строк.'
    );
  }


  const productNames =
    sheet
      .getRange(
        layout.firstRow,
        2,
        rowCount,
        1
      )
      .getDisplayValues();


  const currentPrices =
    sheet
      .getRange(
        layout.firstRow,
        PRICE_BY_LOT_CFG
          .CALC_PRICE_NO_VAT_COL,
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


  let updatedCount = 0;

  const notFound = [];

  const emptyPrice = [];


  for (
    let i = 0;
    i < rowCount;
    i++
  ) {
    const displayName =
      String(
        productNames[i][0] || ''
      )
        .trim();


    if (!displayName) {
      continue;
    }


    const normalizedName =
      normalizePriceByLotName_(
        displayName
      );


    const catalogItem =
      catalogData.map.get(
        normalizedName
      );


    if (!catalogItem) {
      notFound.push(
        displayName
      );

      continue;
    }


    const priceNoVat =
      Number(
        catalogItem.prices[
          band.key
        ]
      );


    if (
      !Number.isFinite(
        priceNoVat
      ) ||
      priceNoVat <= 0
    ) {
      emptyPrice.push(
        displayName
      );

      continue;
    }


    const priceVat =
      roundPriceByLotMoney_(
        priceNoVat *
        (
          1 +
          RENT_CFG.VAT
        )
      );


    pricesToWrite[i][0] =
      priceNoVat;

    pricesToWrite[i][1] =
      priceVat;

    updatedCount++;
  }


  if (
    updatedCount === 0
  ) {
    throw new Error(
      'Не удалось применить ни одной цены.'
    );
  }


  sheet
    .getRange(
      layout.firstRow,
      PRICE_BY_LOT_CFG
        .CALC_PRICE_NO_VAT_COL,
      rowCount,
      2
    )
    .setValues(
      pricesToWrite
    );


  SpreadsheetApp.flush();


  // Прайс меняет только цены. Доставка закреплена за объёмом.

  SpreadsheetApp.flush();


  const finalTotalVat =
    calculatePriceByLotCurrentTotalVat_(
      sheet
    );


  const messageParts = [
    'Прайс применён.',
    'Колонка ' +
      band.key +
      ' — ' +
      band.label +
      '.',
    'Обновлено позиций: ' +
      updatedCount +
      '.',
    'Сумма товарного лота с НДС: ' +
      formatPriceByLotMoney_(
        finalTotalVat
      ) +
      ' ₽.'
  ];


  if (
    notFound.length > 0
  ) {
    messageParts.push(
      'Не найдено в НОМЕНКЛАТУРЕ: ' +
      Array.from(
        new Set(
          notFound
        )
      ).length +
      '.'
    );
  }


  if (
    emptyPrice.length > 0
  ) {
    messageParts.push(
      'Нет цены в выбранной колонке: ' +
      Array.from(
        new Set(
          emptyPrice
        )
      ).length +
      '.'
    );
  }


  ss.toast(
    messageParts.join(' '),
    'ПРАЙС',
    6
  );


  return {
    success: true,
    bandKey: band.key,
    bandLabel: band.label,
    updatedCount: updatedCount,
    totalVat: finalTotalVat,
    notFoundCount:
      Array.from(
        new Set(
          notFound
        )
      ).length,
    emptyPriceCount:
      Array.from(
        new Set(
          emptyPrice
        )
      ).length,
    message:
      messageParts.join('\n')
  };
}


// =====================================================
// ЧИТАЕМ НОМЕНКЛАТУРУ A:G
// =====================================================

function getPriceByLotCatalog_(
  ss
) {
  const catalog =
    ss.getSheetByName(
      PRICE_BY_LOT_CFG
        .CATALOG_SHEET
    );


  if (!catalog) {
    throw new Error(
      'Не найден лист НОМЕНКЛАТУРА.'
    );
  }


  validatePriceByLotCatalogHeaders_(
    catalog
  );


  const lastRow =
    catalog.getLastRow();


  if (
    lastRow <
    PRICE_BY_LOT_CFG
      .FIRST_CATALOG_ROW
  ) {
    throw new Error(
      'Лист НОМЕНКЛАТУРА пуст.'
    );
  }


  const values =
    catalog
      .getRange(
        PRICE_BY_LOT_CFG
          .FIRST_CATALOG_ROW,
        1,
        lastRow -
          PRICE_BY_LOT_CFG
            .FIRST_CATALOG_ROW +
          1,
        7
      )
      .getValues();


  const map =
    new Map();


  values.forEach(
    row => {
      const name =
        String(
          row[0] || ''
        )
          .trim();


      const normalizedName =
        normalizePriceByLotName_(
          name
        );


      if (!normalizedName) {
        return;
      }


      map.set(
        normalizedName,
        {
          name: name,

          prices: {
            C: row[2],
            D: row[3],
            E: row[4],
            F: row[5],
            G: row[6]
          }
        }
      );
    }
  );


  return {
    sheet: catalog,
    map: map
  };
}


// =====================================================
// ТЕКУЩИЕ ПОЗИЦИИ РАСЧЁТА
// =====================================================

function getPriceByLotOrderRows_(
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
    return [];
  }


  const values =
    sheet
      .getRange(
        layout.firstRow,
        2,
        rowCount,
        2
      )
      .getValues();


  return values.map(
    (row, index) => {

      const name =
        String(
          row[0] || ''
        )
          .trim();


      const quantity =
        Number(
          row[1]
        );


      return {
        row:
          layout.firstRow +
          index,

        name:
          name,

        normalizedName:
          normalizePriceByLotName_(
            name
          ),

        quantity:
          quantity
      };
    }
  );
}


// =====================================================
// ВАЛИДАЦИЯ СТРУКТУРЫ ПРАЙСА
// =====================================================

function validatePriceByLotCatalogHeaders_(
  catalog
) {
  const headers =
    catalog
      .getRange(
        1,
        1,
        1,
        7
      )
      .getDisplayValues()[0]
      .map(
        value =>
          normalizePriceByLotHeader_(
            value
          )
      );


  const checks = [
    {
      index: 0,
      expected: 'наименование',
      label: 'A = Наименование'
    },
    {
      index: 2,
      expected: '0-0,5',
      label: 'C = 0–0,5'
    },
    {
      index: 3,
      expected: '0,5-1',
      label: 'D = 0,5–1'
    },
    {
      index: 4,
      expected: '1-3',
      label: 'E = 1–3'
    },
    {
      index: 5,
      expected: '3-5',
      label: 'F = 3–5'
    }
  ];


  const bad =
    checks.filter(
      check =>
        !headers[
          check.index
        ].includes(
          check.expected
        )
    );


  if (
    bad.length > 0
  ) {
    throw new Error(
      'Структура листа НОМЕНКЛАТУРА изменилась. Ожидаются колонки: ' +
      checks
        .map(
          item => item.label
        )
        .join(', ') +
      ', G = Свыше.'
    );
  }


  if (
    !headers[6].includes(
      'свыше'
    )
  ) {
    throw new Error(
      'В колонке G листа НОМЕНКЛАТУРА ожидается ценовая категория «Свыше».'
    );
  }
}


// =====================================================
// ПОПАДАЕТ ЛИ СУММА В ДИАПАЗОН
// =====================================================

function isPriceByLotTotalInBand_(
  totalVat,
  band
) {
  const total =
    Number(
      totalVat
    );


  if (
    !Number.isFinite(total)
  ) {
    return false;
  }


  const minOk =
    band.min === null ||
    band.min === undefined
      ? true
      : (
          band.minInclusive
            ? total >= band.min
            : total > band.min
        );


  const maxOk =
    band.max === null ||
    band.max === undefined
      ? true
      : (
          band.maxInclusive
            ? total <= band.max
            : total < band.max
        );


  return (
    minOk &&
    maxOk
  );
}


// =====================================================
// ИТОГ ТЕКУЩЕГО РАСЧЁТА ПО G × C
// =====================================================

function calculatePriceByLotCurrentTotalVat_(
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
    return 0;
  }


  const values =
    sheet
      .getRange(
        layout.firstRow,
        3,
        rowCount,
        5
      )
      .getValues();


  let total = 0;


  values.forEach(
    row => {
      const quantity =
        Number(
          row[0]
        );

      const priceVat =
        Number(
          row[4]
        );


      if (
        Number.isFinite(quantity) &&
        quantity > 0 &&
        Number.isFinite(priceVat) &&
        priceVat > 0
      ) {
        total +=
          quantity *
          priceVat;
      }
    }
  );


  return roundPriceByLotMoney_(
    total
  );
}


// =====================================================
// СЛУЖЕБНЫЕ
// =====================================================

function findPriceByLotSheetById_(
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


function normalizePriceByLotName_(
  value
) {
  return String(
    value || ''
  )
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


function normalizePriceByLotHeader_(
  value
) {
  return String(
    value || ''
  )
    .toLowerCase()
    .replace(
      /[–—−]/g,
      '-'
    )
    .replace(
      /\s+/g,
      ''
    )
    .trim();
}


function roundPriceByLotMoney_(
  value
) {
  const number =
    Number(
      value
    );


  if (
    !Number.isFinite(number)
  ) {
    return 0;
  }


  return Math.round(
    number * 100
  ) / 100;
}


function formatPriceByLotMoney_(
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
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
      }
    );
}
