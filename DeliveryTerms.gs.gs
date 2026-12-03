
const DELIVERY_TERMS_CFG = {
  PICKUP_ADDRESS:
    'Московская область, г.о. Люберцы, п. Томилино, ул. Гаршина, д. 11.',

  TYPE_PICKUP: 'PICKUP',
  TYPE_MOSCOW: 'MOSCOW',
  TYPE_TO_TK: 'TO_TK',
  TYPE_BY_TK: 'BY_TK'
};


const DELIVERY_SELECTION_CFG = {
  NONE: 'NONE',
  MIN: 'MIN',
  MAX: 'MAX',
  SELECTED: 'SELECTED',
  MANUAL: 'MANUAL'
};


// =====================================================
// ЕДИНОЕ ОКНО ДОСТАВКИ И ЛОГИСТИКИ
// =====================================================

function openDeliveryTermsDialog() {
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


  const config =
    getSheetConfig_(sheet);


  const terms =
    config.deliveryTerms &&
    typeof config.deliveryTerms ===
      'object'
      ? config.deliveryTerms
      : {};


  const currentType =
    terms.type ||
    (
      Number(
        config.deliveryTotal || 0
      ) === 0
        ? DELIVERY_TERMS_CFG.TYPE_PICKUP
        : DELIVERY_TERMS_CFG.TYPE_MOSCOW
    );


  const options =
    normalizeDeliveryOptions_(
      config.deliveryOptions
    );


  const selection =
    normalizeDeliverySelection_(
      config.deliverySelection,
      config.deliveryTotal,
      options
    );


  if (
    config.deliveryMode ===
    RENT_CFG.DELIVERY_NONE
  ) {
    selection.strategy =
      DELIVERY_SELECTION_CFG.NONE;
  }


  let logisticsSummary =
    'Параметры груза пока недоступны.';


  let logisticsPositionDetails = [];
  let logisticsPositionsTsv = '';


  if (
    typeof calculateLogisticsEstimate_ ===
      'function' &&
    typeof buildLogisticsDetailedText_ ===
      'function'
  ) {
    try {
      const logisticsResult =
        calculateLogisticsEstimate_(
          sheet
        );


      logisticsSummary =
        buildLogisticsDetailedText_(
          logisticsResult
        );



      logisticsPositionDetails =
        Array.isArray(
          logisticsResult.positionDetails
        )
          ? logisticsResult.positionDetails
          : [];


      if (
        typeof buildLogisticsPositionsTsv_ ===
        'function'
      ) {
        logisticsPositionsTsv =
          buildLogisticsPositionsTsv_(
            logisticsResult
          );
      }

    } catch (error) {
      logisticsSummary =
        'Не удалось рассчитать параметры груза.';
    }

  } else if (
    typeof getLogisticsSummaryText_ ===
    'function'
  ) {
    try {
      logisticsSummary =
        getLogisticsSummaryText_(
          sheet
        );
    } catch (error) {
      logisticsSummary =
        'Не удалось рассчитать параметры груза.';
    }
  }


  const initialData = {
    sheetId:
      sheet.getSheetId(),

    type:
      currentType,

    address:
      terms.address || '',

    tkName:
      terms.tkName || '',

    destination:
      terms.destination || '',

    options:
      options,

    selection:
      selection,

    // Разовый выбор только для текущего нажатия «Сохранить и применить».
    calcMode:
      'KEEP_PRICE',

    deliveryTotal:
      Number(
        config.deliveryTotal || 0
      ),

    logisticsSummary:
      logisticsSummary,

    logisticsPositionDetails:
      logisticsPositionDetails,

    logisticsPositionsTsv:
      logisticsPositionsTsv
  };


  const dataJson =
    JSON.stringify(
      initialData
    )
      .replace(
        /</g,
        '\\u003c'
      );


  const pickupAddressJson =
    JSON.stringify(
      DELIVERY_TERMS_CFG.PICKUP_ADDRESS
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
      font-size: 18px;
      font-weight: 800;
      margin-bottom: 4px;
    }

    .subtitle {
      font-size: 12px;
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
      letter-spacing: .35px;
      margin-bottom: 10px;
      color: #475569;
    }

    .grid-2 {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 10px;
    }

    .grid-4 {
      display: grid;
      grid-template-columns:
        minmax(150px, 1.15fr)
        minmax(120px, .75fr)
        minmax(110px, .7fr)
        minmax(150px, 1fr)
        32px;
      gap: 7px;
      align-items: end;
    }

    label {
      display: block;
      font-size: 11px;
      color: #475569;
      margin-bottom: 4px;
    }

    input,
    select,
    textarea {
      width: 100%;
      border: 1px solid #cbd5e1;
      border-radius: 5px;
      padding: 8px;
      font: inherit;
      font-size: 12px;
      background: white;
    }

    textarea {
      resize: vertical;
    }

    .hidden {
      display: none;
    }

    .logistics {
      background: #f8fafc;
      border-radius: 6px;
      padding: 10px;
      font-size: 12px;
      line-height: 1.45;
      white-space: pre-line;
    }


    .logistics-tools {
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
      margin-top: 9px;
    }

    .logistics-details {
      margin-top: 10px;
      border: 1px solid #e2e8f0;
      border-radius: 6px;
      overflow: auto;
      max-height: 280px;
      background: white;
    }

    .logistics-table {
      width: 100%;
      border-collapse: collapse;
      font-size: 11px;
      min-width: 680px;
    }

    .logistics-table th,
    .logistics-table td {
      padding: 7px 8px;
      border-bottom: 1px solid #e5e7eb;
      text-align: right;
      vertical-align: top;
    }

    .logistics-table th {
      position: sticky;
      top: 0;
      background: #f8fafc;
      color: #475569;
      font-weight: 700;
      z-index: 1;
    }

    .logistics-table th:first-child,
    .logistics-table td:first-child {
      text-align: left;
      min-width: 280px;
    }

    .logistics-table tfoot td {
      font-weight: 700;
      background: #f8fafc;
    }

    .copy-status {
      margin-top: 6px;
      min-height: 14px;
      font-size: 11px;
      color: #64748b;
    }

    .quote-head {
      display: grid;
      grid-template-columns:
        minmax(150px, 1.15fr)
        minmax(120px, .75fr)
        minmax(110px, .7fr)
        minmax(150px, 1fr)
        32px;
      gap: 7px;
      font-size: 10px;
      color: #64748b;
      margin-bottom: 5px;
    }

    .quote-row {
      margin-bottom: 7px;
    }

    .remove {
      height: 34px;
      border: 1px solid #fecaca;
      background: #fff;
      color: #b91c1c;
      border-radius: 5px;
      cursor: pointer;
      font-size: 15px;
    }

    .secondary {
      border: 1px solid #cbd5e1;
      background: white;
      color: #334155;
      border-radius: 5px;
      padding: 8px 11px;
      cursor: pointer;
      font-weight: 700;
      font-size: 12px;
    }

    .decision {
      margin-top: 9px;
      background: #eff6ff;
      border: 1px solid #bfdbfe;
      border-radius: 6px;
      padding: 10px;
      font-size: 12px;
      line-height: 1.45;
    }

    .decision strong {
      font-size: 14px;
    }

    .preview {
      margin-top: 9px;
      background: #f8fafc;
      border-radius: 6px;
      padding: 9px;
      font-size: 11px;
      line-height: 1.4;
      color: #475569;
    }

    .radio-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 7px;
    }

    .radio-card {
      border: 1px solid #dbe2ea;
      border-radius: 6px;
      padding: 8px;
      cursor: pointer;
      background: white;
    }

    .radio-card input {
      width: auto;
      margin-right: 6px;
    }

    .actions {
      display: flex;
      justify-content: flex-end;
      gap: 8px;
      margin-top: 14px;
    }

    .primary {
      border: 0;
      background: #1d4ed8;
      color: white;
      border-radius: 5px;
      padding: 9px 15px;
      cursor: pointer;
      font-weight: 700;
    }

    .status {
      min-height: 16px;
      margin-top: 8px;
      font-size: 11px;
      color: #64748b;
    }

    @media (max-width: 760px) {
      .grid-2,
      .radio-grid {
        grid-template-columns: 1fr;
      }

      .grid-4,
      .quote-head {
        grid-template-columns: 1fr;
      }

      .quote-head {
        display: none;
      }
    }
  </style>
</head>

<body>
  <div class="app">

    <div class="title">
      Параметры доставки и логистики
    </div>

    <div class="subtitle">
      Условия для клиента, варианты логистов и сумма,
      которая реально попадёт в расчёт.
    </div>


    <div class="section">

      <div class="section-title">
        1. Условия доставки для клиента
      </div>


      <div class="grid-2">

        <div>
          <label>Тип доставки</label>

          <select
            id="type"
            onchange="renderTermsFields(); renderClientPreview();"
          >
            <option value="PICKUP">
              Самовывоз со склада Поставщика
            </option>

            <option value="MOSCOW">
              Доставка силами Поставщика по адресу
            </option>

            <option value="TO_TK">
              Доставка до терминала транспортной компании
            </option>

            <option value="BY_TK">
              Отправка транспортной компанией
            </option>
          </select>
        </div>

      </div>


      <div
        id="addressBlock"
        style="margin-top:10px;"
      >
        <label>Адрес доставки / терминала</label>

        <textarea
          id="address"
          rows="2"
          placeholder="Адрес"
          oninput="renderClientPreview()"
        ></textarea>
      </div>


      <div
        id="destinationBlock"
        style="margin-top:10px;"
      >
        <label>Пункт / адрес назначения</label>

        <textarea
          id="destination"
          rows="2"
          placeholder="Например: терминал ТК в г. Казань или полный адрес"
          oninput="renderClientPreview()"
        ></textarea>
      </div>


      <div
        id="clientPreview"
        class="preview"
      ></div>

    </div>


    <div class="section">

      <div class="section-title">
        2. Параметры груза
      </div>

      <div
        id="logisticsSummary"
        class="logistics"
      ></div>

      <div class="logistics-tools">

        <button
          id="toggleLogisticsDetailsButton"
          class="secondary"
          type="button"
          onclick="toggleLogisticsDetails()"
        >
          Показать по позициям
        </button>

        <button
          id="copyLogisticsButton"
          class="secondary"
          type="button"
          onclick="copyLogisticsPositions()"
        >
          Скопировать по позициям
        </button>

      </div>

      <div
        id="logisticsDetails"
        class="logistics-details hidden"
      >
        <table class="logistics-table">
          <thead>
            <tr>
              <th>Наименование</th>
              <th>Кол-во</th>
              <th>Короб. экв.</th>
              <th>Вес, кг</th>
              <th>Объём, м³</th>
            </tr>
          </thead>

          <tbody id="logisticsDetailsBody"></tbody>

          <tfoot>
            <tr>
              <td>ИТОГО</td>
              <td></td>
              <td id="logisticsTotalBoxes"></td>
              <td id="logisticsTotalWeight"></td>
              <td id="logisticsTotalVolume"></td>
            </tr>
          </tfoot>
        </table>
      </div>

      <div
        id="copyLogisticsStatus"
        class="copy-status"
      ></div>

    </div>


    <div class="section">

      <div class="section-title">
        3. Варианты логистики
      </div>


      <div class="quote-head">
        <div>ТК / перевозчик</div>
        <div>Стоимость, ₽ с НДС</div>
        <div>Срок</div>
        <div>Комментарий</div>
        <div></div>
      </div>


      <div id="quotes"></div>


      <button
        class="secondary"
        type="button"
        onclick="addQuote()"
      >
        + Добавить вариант
      </button>

    </div>


    <div class="section">

      <div class="section-title">
        4. Стоимость доставки в расчёт
      </div>


      <div class="grid-2">

        <div>
          <label>Правило выбора</label>

          <select
            id="strategy"
            onchange="renderDecisionControls(); updateDecisionPreview();"
          >
            <option value="NONE">
              Без доставки
            </option>

            <option value="MIN">
              Самый дешёвый вариант
            </option>

            <option value="MAX">
              Самый дорогой вариант
            </option>

            <option value="SELECTED">
              Конкретный вариант
            </option>

            <option value="MANUAL">
              Ввести сумму вручную
            </option>
          </select>
        </div>


        <div id="selectedOptionBlock">
          <label>Выбранный вариант</label>

          <select
            id="selectedOptionId"
            onchange="updateDecisionPreview()"
          ></select>
        </div>


        <div id="manualAmountBlock">
          <label>Сумма вручную, ₽ с НДС</label>

          <input
            id="manualAmount"
            type="text"
            inputmode="decimal"
            placeholder="Например: 48 000"
            oninput="updateDecisionPreview()"
          >
        </div>

      </div>


      <div
        id="decisionPreview"
        class="decision"
      ></div>

    </div>


    <div class="section">

      <div class="section-title">
        5. При применении доставки
      </div>


      <div class="radio-grid">

        <label class="radio-card">
          <input
            type="radio"
            name="calcMode"
            value="KEEP_PRICE"
            onchange="updateDecisionPreview()"
          >

          <b>Оставить текущие цены</b><br>

          <span style="font-size:11px;color:#64748b;">
            Цены товара не меняются. Доставка один раз учитывается в расчёте и уменьшает фактическую ренту.
          </span>
        </label>


        <label class="radio-card">
          <input
            type="radio"
            name="calcMode"
            value="KEEP_RENT"
            onchange="updateDecisionPreview()"
          >

          <b>Сохранить текущую ренту</b><br>

          <span style="font-size:11px;color:#64748b;">
            Текущая рента запоминается перед применением доставки, цены пересчитываются один раз.
          </span>
        </label>

      </div>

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
        id="saveButton"
        class="primary"
        type="button"
        onclick="saveAll()"
      >
        Сохранить и применить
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

    const pickupAddress =
      ${pickupAddressJson};

    let quotes =
      Array.isArray(initial.options)
        ? initial.options.map(function(item) {
            return Object.assign({}, item);
          })
        : [];


    function byId(id) {
      return document.getElementById(id);
    }


    function textValue(id) {
      const el = byId(id);

      return el
        ? String(el.value || '').trim()
        : '';
    }


    function escapeHtml(value) {
      return String(value || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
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
            maximumFractionDigits: 2
          }
        ) +
        ' ₽';
    }


    function formatLogisticsUiNumber(
      value,
      digits
    ) {
      const number =
        Number(value);

      if (!Number.isFinite(number)) {
        return '—';
      }

      return number
        .toLocaleString(
          'ru-RU',
          {
            minimumFractionDigits: digits,
            maximumFractionDigits: digits
          }
        );
    }


    function renderLogisticsDetails() {
      const rows =
        Array.isArray(
          initial.logisticsPositionDetails
        )
          ? initial.logisticsPositionDetails
          : [];

      const body =
        byId('logisticsDetailsBody');

      const toggleButton =
        byId(
          'toggleLogisticsDetailsButton'
        );

      const copyButton =
        byId(
          'copyLogisticsButton'
        );


      if (!rows.length) {
        body.innerHTML =
          '<tr><td colspan="5" style="text-align:left;color:#64748b;">' +
          'Нет распознанных позиций для детализации.' +
          '</td></tr>';

        toggleButton.disabled = true;
        copyButton.disabled = true;

        byId('logisticsTotalBoxes')
          .textContent = '—';

        byId('logisticsTotalWeight')
          .textContent = '—';

        byId('logisticsTotalVolume')
          .textContent = '—';

        return;
      }


      let totalBoxes = 0;
      let totalWeight = 0;
      let totalVolume = 0;


      body.innerHTML =
        rows
          .map(
            function(item) {
              totalBoxes +=
                Number(
                  item.boxEquivalent || 0
                );

              totalWeight +=
                Number(
                  item.weightKg || 0
                );

              totalVolume +=
                Number(
                  item.volumeM3 || 0
                );


              return (
                '<tr>' +
                  '<td>' +
                    escapeHtml(
                      item.name || ''
                    ) +
                  '</td>' +
                  '<td>' +
                    escapeHtml(
                      String(
                        item.quantity === undefined
                          ? ''
                          : item.quantity
                      )
                    ) +
                  '</td>' +
                  '<td>' +
                    escapeHtml(
                      formatLogisticsUiNumber(
                        item.boxEquivalent,
                        2
                      )
                    ) +
                  '</td>' +
                  '<td>' +
                    escapeHtml(
                      formatLogisticsUiNumber(
                        item.weightKg,
                        1
                      )
                    ) +
                  '</td>' +
                  '<td>' +
                    escapeHtml(
                      formatLogisticsUiNumber(
                        item.volumeM3,
                        3
                      )
                    ) +
                  '</td>' +
                '</tr>'
              );
            }
          )
          .join('');


      byId('logisticsTotalBoxes')
        .textContent =
          formatLogisticsUiNumber(
            totalBoxes,
            2
          );

      byId('logisticsTotalWeight')
        .textContent =
          formatLogisticsUiNumber(
            totalWeight,
            1
          );

      byId('logisticsTotalVolume')
        .textContent =
          formatLogisticsUiNumber(
            totalVolume,
            3
          );
    }


    function toggleLogisticsDetails() {
      const root =
        byId('logisticsDetails');

      const button =
        byId(
          'toggleLogisticsDetailsButton'
        );

      const isHidden =
        root.classList.contains(
          'hidden'
        );


      if (isHidden) {
        root.classList.remove(
          'hidden'
        );

        button.textContent =
          'Скрыть по позициям';

      } else {
        root.classList.add(
          'hidden'
        );

        button.textContent =
          'Показать по позициям';
      }
    }


    function copyTextFallback(text) {
      const textarea =
        document.createElement(
          'textarea'
        );

      textarea.value = text;
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';

      document.body.appendChild(
        textarea
      );

      textarea.focus();
      textarea.select();

      let ok = false;

      try {
        ok =
          document.execCommand(
            'copy'
          );
      } catch (error) {
        ok = false;
      }

      document.body.removeChild(
        textarea
      );

      return ok;
    }


    function copyLogisticsPositions() {
      const text =
        String(
          initial.logisticsPositionsTsv ||
          ''
        );

      const status =
        byId(
          'copyLogisticsStatus'
        );


      if (!text) {
        status.textContent =
          'Нет данных для копирования.';
        return;
      }


      const success =
        function() {
          status.textContent =
            'Таблица скопирована. Можно вставлять в Excel, Google Sheets или письмо.';
        };


      const failure =
        function() {
          const ok =
            copyTextFallback(text);

          status.textContent =
            ok
              ? 'Таблица скопирована. Можно вставлять в Excel, Google Sheets или письмо.'
              : 'Не удалось скопировать автоматически.';
        };


      if (
        navigator.clipboard &&
        navigator.clipboard.writeText
      ) {
        navigator.clipboard
          .writeText(text)
          .then(success)
          .catch(failure);

      } else {
        failure();
      }
    }


    function renderTermsFields() {
      const type =
        textValue('type');

      byId('addressBlock')
        .style.display =
          (
            type === 'MOSCOW' ||
            type === 'TO_TK'
          )
            ? 'block'
            : 'none';

      byId('destinationBlock')
        .style.display =
          type === 'BY_TK'
            ? 'block'
            : 'none';
    }


    function renderClientPreview() {
      const type =
        textValue('type');

      const address =
        textValue('address');

      const destination =
        textValue('destination');

      let text = '';


      if (type === 'PICKUP') {
        text =
          'Самовывоз со склада Поставщика по адресу: ' +
          pickupAddress;
      }


      if (type === 'MOSCOW') {
        text =
          'Доставка силами Поставщика по адресу: ' +
          (address || '...');
      }


      if (type === 'TO_TK') {
        text =
          'Доставка силами Поставщика до терминала транспортной компании' +
          (address ? ' по адресу: ' + address : '.');
      }


      if (type === 'BY_TK') {
        text =
          'Отправка транспортной компанией до ' +
          (destination || 'пункта / адреса назначения');
      }


      byId('clientPreview')
        .textContent =
          text;
    }


    function quoteId() {
      return (
        'Q_' +
        Date.now() +
        '_' +
        Math.floor(
          Math.random() * 100000
        )
      );
    }


    function addQuote() {
      syncQuotesFromDom();

      quotes.push({
        id: quoteId(),
        tkName: '',
        amount: '',
        term: '',
        comment: ''
      });

      renderQuotes();
    }


    function removeQuote(index) {
      syncQuotesFromDom();

      quotes.splice(
        index,
        1
      );

      renderQuotes();
    }


    function syncQuotesFromDom() {
      document
        .querySelectorAll(
          '.quote-row'
        )
        .forEach(
          function(row) {
            const index =
              Number(
                row.getAttribute(
                  'data-index'
                )
              );

            if (
              !Number.isInteger(index) ||
              !quotes[index]
            ) {
              return;
            }

            quotes[index].tkName =
              row.querySelector(
                '.qCarrier'
              ).value.trim();

            quotes[index].amount =
              row.querySelector(
                '.qAmount'
              ).value.trim();

            quotes[index].term =
              row.querySelector(
                '.qTerm'
              ).value.trim();

            quotes[index].comment =
              row.querySelector(
                '.qComment'
              ).value.trim();
          }
        );
    }


    function renderQuotes() {
      const root =
        byId('quotes');

      if (!quotes.length) {
        root.innerHTML =
          '<div style="font-size:12px;color:#64748b;margin-bottom:8px;">' +
          'Пока нет вариантов. Добавь один или несколько предложений логистов.' +
          '</div>';

        rebuildSelectedOptions();
        updateDecisionPreview();

        return;
      }


      root.innerHTML =
        quotes
          .map(
            function(item, index) {
              return (
                '<div class="quote-row grid-4" data-index="' +
                index +
                '">' +

                  '<div>' +
                    '<input class="qCarrier" type="text" ' +
                    'placeholder="ТК / перевозчик" value="' +
                    escapeHtml(item.tkName || '') +
                    '">' +
                  '</div>' +

                  '<div>' +
                    '<input class="qAmount" type="text" inputmode="decimal" ' +
                    'placeholder="48 000" value="' +
                    escapeHtml(item.amount || '') +
                    '">' +
                  '</div>' +

                  '<div>' +
                    '<input class="qTerm" type="text" ' +
                    'placeholder="4–5 дней" value="' +
                    escapeHtml(item.term || '') +
                    '">' +
                  '</div>' +

                  '<div>' +
                    '<input class="qComment" type="text" ' +
                    'placeholder="Комментарий" value="' +
                    escapeHtml(item.comment || '') +
                    '">' +
                  '</div>' +

                  '<button class="remove" type="button" ' +
                  'onclick="removeQuote(' +
                  index +
                  ')">×</button>' +

                '</div>'
              );
            }
          )
          .join('');


      root
        .querySelectorAll(
          'input'
        )
        .forEach(
          function(input) {
            input.addEventListener(
              'input',
              function() {
                syncQuotesFromDom();
                rebuildSelectedOptions();
                updateDecisionPreview();
              }
            );
          }
        );


      rebuildSelectedOptions();
      updateDecisionPreview();
    }


    function quoteLabel(item) {
      const amount =
        normalizeNumber(
          item.amount
        );

      const parts = [];

      if (item.tkName) {
        parts.push(
          item.tkName
        );
      }

      if (amount !== null) {
        parts.push(
          formatMoney(amount)
        );
      }

      if (item.term) {
        parts.push(
          item.term
        );
      }

      return parts.length
        ? parts.join(' · ')
        : 'Без названия';
    }


    function rebuildSelectedOptions() {
      syncQuotesFromDom();

      const select =
        byId(
          'selectedOptionId'
        );

      const previous =
        select.value ||
        (
          initial.selection &&
          initial.selection.selectedOptionId
            ? initial.selection.selectedOptionId
            : ''
        );

      select.innerHTML =
        quotes
          .map(
            function(item) {
              return (
                '<option value="' +
                escapeHtml(item.id || '') +
                '">' +
                escapeHtml(
                  quoteLabel(item)
                ) +
                '</option>'
              );
            }
          )
          .join('');


      if (
        quotes.some(
          function(item) {
            return String(item.id) ===
              String(previous);
          }
        )
      ) {
        select.value =
          previous;
      }
    }


    function renderDecisionControls() {
      const strategy =
        textValue(
          'strategy'
        );

      byId(
        'selectedOptionBlock'
      )
        .style.display =
          strategy === 'SELECTED'
            ? 'block'
            : 'none';

      byId(
        'manualAmountBlock'
      )
        .style.display =
          strategy === 'MANUAL'
            ? 'block'
            : 'none';
    }


    function resolveClientDecision() {
      syncQuotesFromDom();

      const strategy =
        textValue(
          'strategy'
        );

      const usable =
        quotes
          .map(
            function(item) {
              return {
                item: item,
                amount:
                  normalizeNumber(
                    item.amount
                  )
              };
            }
          )
          .filter(
            function(entry) {
              return (
                entry.amount !== null &&
                entry.amount >= 0
              );
            }
          );


      if (strategy === 'NONE') {
        return {
          amount: 0,
          label: 'Без доставки'
        };
      }


      if (
        strategy === 'MIN' ||
        strategy === 'MAX'
      ) {
        if (!usable.length) {
          return {
            amount: null,
            label:
              'Добавь хотя бы один вариант со стоимостью.'
          };
        }

        usable.sort(
          function(a, b) {
            return strategy === 'MIN'
              ? a.amount - b.amount
              : b.amount - a.amount;
          }
        );

        return {
          amount:
            usable[0].amount,

          label:
            (
              strategy === 'MIN'
                ? 'Минимальный вариант'
                : 'Максимальный вариант'
            ) +
            (
              usable[0].item.tkName
                ? ' · ' +
                  usable[0].item.tkName
                : ''
            )
        };
      }


      if (strategy === 'SELECTED') {
        const selectedId =
          textValue(
            'selectedOptionId'
          );

        const found =
          usable.find(
            function(entry) {
              return String(
                entry.item.id
              ) ===
              String(
                selectedId
              );
            }
          );

        if (!found) {
          return {
            amount: null,
            label:
              'Выбери вариант со стоимостью.'
          };
        }

        return {
          amount:
            found.amount,

          label:
            'Выбранный вариант' +
            (
              found.item.tkName
                ? ' · ' +
                  found.item.tkName
                : ''
            )
        };
      }


      if (strategy === 'MANUAL') {
        const amount =
          normalizeNumber(
            textValue(
              'manualAmount'
            )
          );

        return {
          amount:
            amount,

          label:
            amount === null
              ? 'Укажи сумму вручную.'
              : 'Сумма задана вручную'
        };
      }


      return {
        amount: null,
        label:
          'Не выбран режим.'
      };
    }


    function currentCalcMode() {
      const checked =
        document.querySelector(
          'input[name="calcMode"]:checked'
        );

      return checked
        ? checked.value
        : 'KEEP_PRICE';
    }


    function updateDecisionPreview() {
      const decision =
        resolveClientDecision();

      const mode =
        currentCalcMode();

      byId(
        'decisionPreview'
      )
        .innerHTML =
          '<strong>' +
          (
            decision.amount === null
              ? 'Сумма не определена'
              : 'В расчёт: ' +
                escapeHtml(
                  formatMoney(
                    decision.amount
                  )
                )
          ) +
          (
            decision.amount !== null &&
            decision.label
              ? ' · ' +
                escapeHtml(
                  decision.label
                )
              : ''
          ) +
          '</strong><br>' +
          (
            mode === 'KEEP_RENT'
              ? 'При применении: сохраняем текущую ренту, цены пересчитаются один раз.'
              : 'При применении: текущие цены не меняем, рента изменится из-за доставки.'
          );
    }


    function collectPayload() {
      syncQuotesFromDom();

      return {
        sheetId:
          initial.sheetId,

        type:
          textValue(
            'type'
          ),

        address:
          textValue(
            'address'
          ),

        destination:
          textValue(
            'destination'
          ),

        options:
          quotes,

        selection: {
          strategy:
            textValue(
              'strategy'
            ),

          selectedOptionId:
            textValue(
              'selectedOptionId'
            ),

          manualAmount:
            textValue(
              'manualAmount'
            )
        },

        calcMode:
          currentCalcMode()
      };
    }


    function saveAll() {
      const button =
        byId(
          'saveButton'
        );

      const status =
        byId(
          'status'
        );

      button.disabled =
        true;

      status.textContent =
        'Сохраняем и применяем...';


      google.script.run
        .withSuccessHandler(
          function(result) {
            status.textContent =
              result &&
              result.message
                ? result.message
                : 'Готово';

            google.script.host.close();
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
        .saveDeliveryTermsFromDialog(
          collectPayload()
        );
    }


    byId('type').value =
      initial.type ||
      'PICKUP';

    byId('address').value =
      initial.address || '';

    byId('destination').value =
      initial.destination || '';

    byId('logisticsSummary')
      .textContent =
        initial.logisticsSummary ||
        'Нет данных.';



    renderLogisticsDetails();

    byId('strategy').value =
      initial.selection &&
      initial.selection.strategy
        ? initial.selection.strategy
        : (
            Number(initial.deliveryTotal || 0) > 0
              ? 'MANUAL'
              : 'NONE'
          );

    byId('manualAmount').value =
      initial.selection &&
      initial.selection.manualAmount !==
        undefined
        ? initial.selection.manualAmount
        : (
            initial.deliveryTotal || ''
          );


    document
      .querySelectorAll(
        'input[name="calcMode"]'
      )
      .forEach(
        function(input) {
          input.checked =
            input.value ===
            (
              initial.calcMode ||
              'KEEP_PRICE'
            );
        }
      );


    renderTermsFields();
    renderClientPreview();
    renderQuotes();
    renderDecisionControls();
    updateDecisionPreview();
  </script>

</body>
</html>
        `
      )
      .setWidth(
        900
      )
      .setHeight(
        820
      );


  ui.showModalDialog(
    html,
    'Параметры доставки и логистики'
  );
}


// =====================================================
// СОХРАНЕНИЕ ЕДИНОЙ КАРТОЧКИ ДОСТАВКИ
// =====================================================

function saveDeliveryTermsFromDialog(
  payload
) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const sheet =
    findDeliverySheetById_(
      ss,
      payload &&
      payload.sheetId
    );


  if (
    !sheet ||
    !inferSheetType_(sheet)
  ) {
    throw new Error(
      'Расчётный лист не найден.'
    );
  }


  const type =
    cleanDeliveryText_(
      payload &&
      payload.type
    );


  const allowedTypes = [
    DELIVERY_TERMS_CFG.TYPE_PICKUP,
    DELIVERY_TERMS_CFG.TYPE_MOSCOW,
    DELIVERY_TERMS_CFG.TYPE_TO_TK,
    DELIVERY_TERMS_CFG.TYPE_BY_TK
  ];


  if (
    !allowedTypes.includes(
      type
    )
  ) {
    throw new Error(
      'Неизвестный тип доставки.'
    );
  }


  const terms = {
    type:
      type,

    address:
      cleanDeliveryText_(
        payload.address
      ),

    tkName:
      '',

    destination:
      cleanDeliveryText_(
        payload.destination
      )
  };


  validateDeliveryTerms_(
    terms
  );


  const options =
    normalizeDeliveryOptions_(
      payload.options,
      true
    );


  const selection =
    normalizeDeliverySelection_(
      payload.selection,
      0,
      options
    );


  const resolved =
    resolveDeliverySelection_(
      selection,
      options
    );


  const calcMode =
    cleanDeliveryText_(
      payload.calcMode
    ) ||
    'KEEP_PRICE';


  if (
    ![
      'KEEP_PRICE',
      'KEEP_RENT'
    ].includes(
      calcMode
    )
  ) {
    throw new Error(
      'Неизвестный режим учёта доставки.'
    );
  }


  let rentTargets =
    null;


  if (
    resolved.amount > 0 &&
    calcMode ===
      'KEEP_RENT'
  ) {
    if (
      typeof collectCurrentRentTargets_ !==
      'function'
    ) {
      throw new Error(
        'Функция сохранения ренты недоступна.'
      );
    }


    rentTargets =
      collectCurrentRentTargets_(
        sheet
      );


    if (
      rentTargets.invalidRows.length > 0
    ) {
      throw new Error(
        'Не могу сохранить ренту. Проверь строки: ' +
        rentTargets.invalidRows.join(
          ', '
        )
      );
    }


    if (
      rentTargets.items.length === 0
    ) {
      throw new Error(
        'Нет заполненных позиций, по которым можно сохранить ренту.'
      );
    }
  }


  const config =
    getSheetConfig_(
      sheet
    );


  config.deliveryTerms =
    terms;


  config.deliveryOptions =
    options;


  config.deliverySelection = {
    strategy:
      selection.strategy,

    selectedOptionId:
      selection.selectedOptionId,

    manualAmount:
      selection.manualAmount,

    resolvedOptionId:
      resolved.option
        ? resolved.option.id
        : ''
  };


  config.deliveryTotal =
    resolved.amount;


  config.deliveryMode =
    resolved.amount > 0
      ? RENT_CFG.DELIVERY_TOTAL
      : RENT_CFG.DELIVERY_NONE;


  // Разовый выбор завершён. Никакого постоянного режима после применения нет.
  // Одновременно очищаем возможное старое значение от прошлых версий.
  config.deliveryCalcMode =
    null;


  saveSheetConfig_(
    sheet,
    config
  );


  if (
    resolved.amount <= 0
  ) {
    applyDeliveryNoneSilently_(
      sheet
    );
  }


  if (
    resolved.amount > 0 &&
    calcMode ===
      'KEEP_PRICE'
  ) {
    applyDeliveryToAllRows_(
      sheet
    );
  }


  if (
    resolved.amount > 0 &&
    calcMode ===
      'KEEP_RENT'
  ) {
    recalculatePricesKeepingRent_(
      sheet,
      rentTargets.items,
      resolved.amount
    );


    SpreadsheetApp.flush();
  }


  SpreadsheetApp.flush();


  updateDeliveryTermsDisplay_(
    sheet
  );


  const message =
    resolved.amount > 0
      ? (
          'Доставка ' +
          formatDeliveryTermsMoney_(
            resolved.amount
          ) +
          ' ₽ применена.'
        )
      : 'Доставка в расчёте отключена.';


  ss.toast(
    message,
    'ДОСТАВКА',
    4
  );


  return {
    success: true,
    deliveryTotal:
      resolved.amount,
    message:
      message
  };
}


// =====================================================
// НОРМАЛИЗАЦИЯ ВАРИАНТОВ ЛОГИСТОВ
// =====================================================

function normalizeDeliveryOptions_(
  source,
  strict
) {
  const raw =
    Array.isArray(source)
      ? source
      : [];


  const result = [];


  raw.forEach(
    (item, index) => {
      if (
        !item ||
        typeof item !==
          'object'
      ) {
        return;
      }


      const tkName =
        cleanDeliveryText_(
          item.tkName
        );


      const term =
        cleanDeliveryText_(
          item.term
        );


      const comment =
        cleanDeliveryText_(
          item.comment
        );


      const amountText =
        item.amount ===
          undefined ||
        item.amount ===
          null
          ? ''
          : String(
              item.amount
            ).trim();


      const isEmpty =
        !tkName &&
        !term &&
        !comment &&
        !amountText;


      if (isEmpty) {
        return;
      }


      let amount = null;


      if (amountText) {
        try {
          amount =
            parseNumber_(
              amountText
            );
        } catch (error) {
          if (strict) {
            throw new Error(
              'Не удалось распознать стоимость у варианта ' +
              (
                tkName ||
                '#' +
                (
                  index +
                  1
                )
              ) +
              '.'
            );
          }
        }
      }


      if (
        strict &&
        (
          amount === null ||
          !Number.isFinite(amount) ||
          amount < 0
        )
      ) {
        throw new Error(
          'Укажи корректную стоимость у варианта ' +
          (
            tkName ||
            '#' +
            (
              index +
              1
            )
          ) +
          '.'
        );
      }


      result.push({
        id:
          cleanDeliveryText_(
            item.id
          ) ||
          (
            'Q_' +
            Utilities.getUuid()
          ),

        tkName:
          tkName,

        amount:
          amount === null
            ? ''
            : amount,

        term:
          term,

        comment:
          comment
      });
    }
  );


  return result;
}


// =====================================================
// НОРМАЛИЗАЦИЯ СТРАТЕГИИ ВЫБОРА
// =====================================================

function normalizeDeliverySelection_(
  source,
  legacyDeliveryTotal,
  options
) {
  const current =
    source &&
    typeof source ===
      'object'
      ? source
      : {};


  let strategy =
    cleanDeliveryText_(
      current.strategy
    );


  const allowed = [
    DELIVERY_SELECTION_CFG.NONE,
    DELIVERY_SELECTION_CFG.MIN,
    DELIVERY_SELECTION_CFG.MAX,
    DELIVERY_SELECTION_CFG.SELECTED,
    DELIVERY_SELECTION_CFG.MANUAL
  ];


  if (
    !allowed.includes(
      strategy
    )
  ) {
    strategy =
      Number(
        legacyDeliveryTotal || 0
      ) > 0
        ? DELIVERY_SELECTION_CFG.MANUAL
        : DELIVERY_SELECTION_CFG.NONE;
  }


  let manualAmount =
    current.manualAmount;


  if (
    (
      manualAmount ===
        undefined ||
      manualAmount ===
        null ||
      manualAmount === ''
    ) &&
    strategy ===
      DELIVERY_SELECTION_CFG.MANUAL
  ) {
    manualAmount =
      Number(
        legacyDeliveryTotal || 0
      );
  }


  return {
    strategy:
      strategy,

    selectedOptionId:
      cleanDeliveryText_(
        current.selectedOptionId
      ) ||
      (
        Array.isArray(options) &&
        options.length
          ? options[0].id
          : ''
      ),

    manualAmount:
      manualAmount
  };
}


// =====================================================
// ВЫБИРАЕМ СУММУ, КОТОРАЯ ПОПАДЁТ В РАСЧЁТ
// =====================================================

function resolveDeliverySelection_(
  selection,
  options
) {
  const strategy =
    selection.strategy;


  const usable =
    (
      Array.isArray(options)
        ? options
        : []
    )
      .filter(
        item =>
          Number.isFinite(
            Number(
              item.amount
            )
          ) &&
          Number(
            item.amount
          ) >= 0
      );


  if (
    strategy ===
    DELIVERY_SELECTION_CFG.NONE
  ) {
    return {
      amount: 0,
      option: null
    };
  }


  if (
    strategy ===
    DELIVERY_SELECTION_CFG.MIN ||
    strategy ===
    DELIVERY_SELECTION_CFG.MAX
  ) {
    if (
      usable.length === 0
    ) {
      throw new Error(
        'Для этого режима добавь хотя бы один вариант логистов со стоимостью.'
      );
    }


    const sorted =
      usable.slice();


    sorted.sort(
      (a, b) =>
        strategy ===
        DELIVERY_SELECTION_CFG.MIN
          ? Number(a.amount) -
            Number(b.amount)
          : Number(b.amount) -
            Number(a.amount)
    );


    return {
      amount:
        Number(
          sorted[0].amount
        ),

      option:
        sorted[0]
    };
  }


  if (
    strategy ===
    DELIVERY_SELECTION_CFG.SELECTED
  ) {
    const selected =
      usable.find(
        item =>
          String(
            item.id
          ) ===
          String(
            selection.selectedOptionId
          )
      );


    if (!selected) {
      throw new Error(
        'Выбери конкретный вариант логистов.'
      );
    }


    return {
      amount:
        Number(
          selected.amount
        ),

      option:
        selected
    };
  }


  if (
    strategy ===
    DELIVERY_SELECTION_CFG.MANUAL
  ) {
    const amount =
      parseNumber_(
        selection.manualAmount
      );


    if (
      !Number.isFinite(amount) ||
      amount < 0
    ) {
      throw new Error(
        'Укажи корректную сумму доставки.'
      );
    }


    return {
      amount:
        amount,

      option:
        null
    };
  }


  throw new Error(
    'Неизвестный режим выбора доставки.'
  );
}


// =====================================================
// БЕЗ ДОСТАВКИ — БЕЗ ALERT
// =====================================================

function applyDeliveryNoneSilently_(
  sheet
) {
  const map =
    getRentColumnMap_(
      sheet
    );


  if (!map) {
    return;
  }


  const layout =
    getLayout_(
      sheet
    );


  sheet
    .getRange(
      `${map.transport}${layout.firstRow}:${map.transport}${layout.lastProductRow}`
    )
    .clearContent();


  sheet
    .getRange(
      `${map.transport}${layout.totalRow}`
    )
    .setFormula(
      `=SUM(${map.transport}${layout.firstRow}:${map.transport}${layout.lastProductRow})`
    );
}


// =====================================================
// УСЛОВИЯ ДОСТАВКИ ДЛЯ ДОКУМЕНТОВ
// =====================================================

function getDeliveryTermsText_(
  sheet
) {
  const config =
    getSheetConfig_(
      sheet
    );


  const terms =
    config.deliveryTerms || {};


  const type =
    terms.type ||
    (
      Number(
        config.deliveryTotal || 0
      ) === 0
        ? DELIVERY_TERMS_CFG.TYPE_PICKUP
        : ''
    );


  if (
    type ===
    DELIVERY_TERMS_CFG.TYPE_PICKUP
  ) {
    return (
      'Самовывоз со склада Поставщика по адресу: ' +
      DELIVERY_TERMS_CFG.PICKUP_ADDRESS
    );
  }


  if (
    type ===
    DELIVERY_TERMS_CFG.TYPE_MOSCOW
  ) {
    const address =
      cleanDeliveryText_(
        terms.address
      );


    return address
      ? (
          'Доставка силами Поставщика по адресу: ' +
          address
        )
      : 'Доставка силами Поставщика.';
  }


  if (
    type ===
    DELIVERY_TERMS_CFG.TYPE_TO_TK
  ) {


    const address =
      cleanDeliveryText_(
        terms.address
      );


    let text =
      'Доставка силами Поставщика до терминала транспортной компании';


    if (address) {
      text +=
        ' по адресу: ' +
        address;
    }


    return text + '.';
  }


  if (
    type ===
    DELIVERY_TERMS_CFG.TYPE_BY_TK
  ) {


    const destination =
      cleanDeliveryText_(
        terms.destination
      );


    let text =
      'Отправка транспортной компанией';


    if (destination) {
      text +=
        ' до ' +
        destination;
    }


    return text + '.';
  }


  return 'Условия доставки не заданы.';
}


// =====================================================
// КРАТКОЕ РЕШЕНИЕ ПО ДОСТАВКЕ
// Для верхнего блока и дашбордов.
// =====================================================

function getDeliveryDecisionSummary_(
  config
) {
  const total =
    Number(
      config &&
      config.deliveryTotal
        ? config.deliveryTotal
        : 0
    ) || 0;


  const selection =
    normalizeDeliverySelection_(
      config
        ? config.deliverySelection
        : null,
      total,
      config
        ? config.deliveryOptions
        : []
    );


  const options =
    normalizeDeliveryOptions_(
      config
        ? config.deliveryOptions
        : []
    );


  const strategyLabels = {
    NONE: 'без доставки',
    MIN: 'минимальный вариант',
    MAX: 'максимальный вариант',
    SELECTED: 'выбранный вариант',
    MANUAL: 'вручную'
  };


  if (
    total <= 0
  ) {
    return 'Без доставки';
  }


  const resolvedId =
    config &&
    config.deliverySelection
      ? config.deliverySelection
          .resolvedOptionId
      : '';


  const option =
    options.find(
      item =>
        String(
          item.id
        ) ===
        String(
          resolvedId
        )
    );


  const parts = [
    formatDeliveryTermsMoney_(
      total
    ) +
    ' ₽',

    strategyLabels[
      selection.strategy
    ] ||
    selection.strategy
  ];


  if (
    option &&
    option.tkName
  ) {
    parts.push(
      option.tkName
    );
  }


  return parts
    .filter(Boolean)
    .join(' · ');
}


// =====================================================
// КРАТКАЯ СВОДКА ДЛЯ ГЛАВНОЙ / SIDEBAR
// =====================================================

function getDeliveryDashboardSummary_(
  config
) {
  if (!config) {
    return '';
  }


  const total =
    Number(
      config.deliveryTotal || 0
    ) || 0;


  const terms =
    config.deliveryTerms || {};


  const place =
    cleanDeliveryText_(
      terms.destination ||
      terms.address
    );


  const decision =
    getDeliveryDecisionSummary_(
      config
    );


  const parts = [];


  if (
    total > 0
  ) {
    parts.push(
      decision
    );
  } else if (
    terms.type ===
    DELIVERY_TERMS_CFG.TYPE_PICKUP
  ) {
    parts.push(
      'Самовывоз'
    );
  }


  if (place) {
    parts.push(
      shortenDeliveryText_(
        place,
        55
      )
    );
  }


  return parts
    .filter(Boolean)
    .join(' · ');
}


// =====================================================
// ТЕКСТ ДЛЯ ПОИСКА ПО ДОСТАВКЕ
// =====================================================

function getDeliverySearchText_(
  config
) {
  if (!config) {
    return '';
  }


  const terms =
    config.deliveryTerms || {};


  const options =
    normalizeDeliveryOptions_(
      config.deliveryOptions
    );


  const selection =
    normalizeDeliverySelection_(
      config.deliverySelection,
      config.deliveryTotal,
      options
    );


  const strategyLabels = {
    NONE: 'без доставки',
    MIN: 'минимум минимальный дешёвый дешевый',
    MAX: 'максимум максимальный дорогой',
    SELECTED: 'выбранный конкретный вариант',
    MANUAL: 'вручную ручная сумма'
  };


  const parts = [
    terms.type,
    terms.address,
    terms.tkName,
    terms.destination,
    config.deliveryTotal,
    strategyLabels[
      selection.strategy
    ]
  ];


  options.forEach(
    item => {
      parts.push(
        item.tkName,
        item.amount,
        item.term,
        item.comment
      );
    }
  );


  return parts
    .filter(Boolean)
    .join(' ');
}


// =====================================================
// ВИДИМЫЙ БЛОК НА ЛИСТЕ РАСЧЁТА
// =====================================================

function updateDeliveryTermsDisplay_(
  sheet
) {
  if (
    !sheet ||
    !inferSheetType_(
      sheet
    )
  ) {
    return;
  }


  const config =
    getSheetConfig_(
      sheet
    );


  const deliveryText =
    getDeliveryTermsText_(
      sheet
    );


  const decisionText =
    getDeliveryDecisionSummary_(
      config
    );


  let logisticsText = '';


  if (
    typeof getLogisticsSummaryText_ ===
    'function'
  ) {
    try {
      logisticsText =
        getLogisticsSummaryText_(
          sheet
        );
    } catch (error) {
      logisticsText = '';
    }
  }


  try {
    sheet
      .getRange(
        'H2:K2'
      )
      .breakApart();
  } catch (error) {}


  try {
    sheet
      .getRange(
        'H3:K3'
      )
      .breakApart();
  } catch (error) {}


  sheet
    .getRange(
      'H2:K2'
    )
    .merge();


  sheet
    .getRange(
      'H2'
    )
    .setValue(
      'ДОСТАВКА И ЛОГИСТИКА'
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      9
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    );


  sheet
    .getRange(
      'H3:K3'
    )
    .merge();


  const lines = [
    deliveryText,
    'В расчёт: ' +
      decisionText
  ];


  if (logisticsText) {
    lines.push(
      logisticsText
    );
  }


  sheet
    .getRange(
      'H3'
    )
    .setValue(
      lines.join(
        '\n'
      )
    )
    .setFontSize(
      8
    )
    .setWrap(
      true
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    );


  sheet
    .getRange(
      'H2:K3'
    )
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false
    );


  sheet.setRowHeight(
    2,
    22
  );


  sheet.setRowHeight(
    3,
    106
  );
}


// =====================================================
// ПОКАЗАТЬ ТЕКУЩИЕ УСЛОВИЯ
// =====================================================

function showCurrentDeliveryTerms() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();


  if (
    !inferSheetType_(
      sheet
    )
  ) {
    ui.alert(
      'Сначала открой лист расчёта.'
    );

    return;
  }


  const config =
    getSheetConfig_(
      sheet
    );


  ui.alert(
    'Текущая доставка',
    getDeliveryTermsText_(
      sheet
    ) +
    '\n\nВ расчёт: ' +
    getDeliveryDecisionSummary_(
      config
    ),
    ui.ButtonSet.OK
  );
}


// =====================================================
// РУЧНОЕ ОБНОВЛЕНИЕ БЛОКА
// =====================================================

function refreshDeliveryTermsDisplay() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getActiveSheet();

  const ui =
    SpreadsheetApp.getUi();


  if (
    !inferSheetType_(
      sheet
    )
  ) {
    ui.alert(
      'Сначала открой лист расчёта.'
    );

    return;
  }


  updateDeliveryTermsDisplay_(
    sheet
  );


  ss.toast(
    'Блок доставки и логистики обновлён.',
    'Готово',
    3
  );
}


// =====================================================
// ДОБАВЛЯЕМ УСЛОВИЯ ДОСТАВКИ В ДОКУМЕНТ
// =====================================================

function appendDeliveryTermsBlock_(
  targetSheet,
  startRow,
  sourceSheet
) {
  if (
    !targetSheet ||
    !sourceSheet ||
    !startRow
  ) {
    return;
  }


  const deliveryText =
    getDeliveryTermsText_(
      sourceSheet
    );


  targetSheet
    .getRange(
      startRow,
      1,
      1,
      7
    )
    .merge();


  targetSheet
    .getRange(
      startRow,
      1
    )
    .setValue(
      'Условия доставки:'
    )
    .setFontWeight(
      'bold'
    )
    .setFontSize(
      10
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'middle'
    );


  targetSheet
    .getRange(
      startRow + 1,
      1,
      1,
      7
    )
    .merge();


  targetSheet
    .getRange(
      startRow + 1,
      1
    )
    .setValue(
      deliveryText
    )
    .setFontSize(
      10
    )
    .setWrap(
      true
    )
    .setHorizontalAlignment(
      'left'
    )
    .setVerticalAlignment(
      'top'
    );


  targetSheet.setRowHeight(
    startRow,
    22
  );


  targetSheet.setRowHeight(
    startRow + 1,
    48
  );
}


// =====================================================
// ВАЛИДАЦИЯ КЛИЕНТСКИХ УСЛОВИЙ
// =====================================================

function validateDeliveryTerms_(
  terms
) {
  if (
    terms.type ===
    DELIVERY_TERMS_CFG.TYPE_MOSCOW &&
    !terms.address
  ) {
    throw new Error(
      'Укажи адрес доставки.'
    );
  }


  if (
    terms.type ===
    DELIVERY_TERMS_CFG.TYPE_TO_TK &&
    !terms.address
  ) {
    throw new Error(
      'Укажи адрес терминала транспортной компании.'
    );
  }


  if (
    terms.type ===
    DELIVERY_TERMS_CFG.TYPE_BY_TK &&
    !terms.destination
  ) {
    throw new Error(
      'Укажи пункт или адрес назначения.'
    );
  }
}


// =====================================================
// ПОИСК ЛИСТА ПО ID
// =====================================================

function findDeliverySheetById_(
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


// =====================================================
// СЛУЖЕБНЫЕ ФУНКЦИИ
// =====================================================

function cleanDeliveryText_(
  value
) {
  return String(
    value || ''
  ).trim();
}


function shortenDeliveryText_(
  text,
  maxLength
) {
  const value =
    cleanDeliveryText_(
      text
    );


  if (
    value.length <=
    maxLength
  ) {
    return value;
  }


  return (
    value.slice(
      0,
      Math.max(
        1,
        maxLength - 1
      )
    ) +
    '…'
  );
}


function formatDeliveryTermsMoney_(
  value
) {
  const number =
    Number(
      value
    ) || 0;


  return number
    .toFixed(
      2
    )
    .replace(
      '.',
      ','
    )
    .replace(
      /\B(?=(\d{3})+(?!\d))/g,
      ' '
    );
}
