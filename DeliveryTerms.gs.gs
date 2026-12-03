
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

    city: terms.city || '',
    receiving: terms.receiving || 'FREE_TEXT',
    payer: terms.payer || '',
    carrierChoice: typeof terms.carrierChoice === 'string' ? terms.carrierChoice : (terms.tkName ? 'LEGACY' : 'AUTO'),
    legacyCarrier: terms.tkName || '',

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

    .warning { color:#92400e; background:#fff7ed; }
    .primary:disabled { opacity:.55; cursor:default; }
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
            onchange="onRouteChange()"
          >
            <option value="PICKUP">
              Самовывоз со склада Поставщика
            </option>

            <option value="MOSCOW">
              Доставка нашим курьером по адресу
            </option>

            <option value="TO_TK">
              Бесплатно до терминала ТК отправления
            </option>

            <option value="BY_TK">
              Отправка транспортной компанией (межгород)
            </option>
          </select>
        </div>

      </div>


      <div
        id="addressBlock"
        style="margin-top:10px;"
      >
        <label id="addressLabel">Адрес доставки</label>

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
        <div class="grid-2" style="margin-bottom:10px">
          <div><label>Город назначения (если известен)</label>
            <input id="city" placeholder="Оренбург" oninput="renderClientPreview()"></div>
          <div><label>Место получения</label>
            <select id="receiving" onchange="renderClientPreview()">
              <option value="FREE_TEXT">Пункт / адрес (свободный ввод)</option>
              <option value="TERMINAL">Терминал ТК</option>
              <option value="DOOR">Адрес получателя</option>
            </select></div>
        </div>
        <label>Адрес или пункт назначения (без повторного ввода ТК)</label>

        <textarea
          id="destination"
          rows="2"
          placeholder="Улица, дом или название пункта. Можно оставить пустым, если указан город."
          oninput="renderClientPreview()"
        ></textarea>
      </div>


      <div id="payerBlock" style="margin-top:10px">
        <label>Кто оплачивает перевозку ТК?</label>
        <select id="payer" onchange="onPayerChange()">
          <option value="">Не указано / по согласованию</option>
          <option value="SELLER">Поставщик (мы)</option>
          <option value="BUYER">Покупатель</option>
        </select>
      </div>
      <div id="routeHint" class="preview"></div>

    </div>


    <div class="section">

      <div class="section-title">
        2. Расчёт от отдела логистики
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
      <div id="carrierBlock" style="margin-top:12px">
        <label>ТК для условий доставки в документах</label>
        <select id="carrierChoice" onchange="renderClientPreview()"></select>
        <div class="preview">Название ТК берётся из вариантов выше. Для ручной суммы или расходов 0 ₽ можно отдельно выбрать перевозчика.</div>
      </div>

    </div>


    <div class="section">

      <div class="section-title">
        3. Стоимость доставки в расчёт
      </div>


      <div class="grid-2">

        <div>
          <label>Правило выбора</label>

          <select
            id="strategy"
            onchange="renderDecisionControls(); updateDecisionPreview();"
          >
            <option value="NONE">
              Не включать доставку в расчёт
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
      <div id="costWarning" class="preview hidden"></div>

      <div class="section-title" style="margin-top:16px;">
        При применении доставки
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


    <div class="section">
      <div class="section-title">4. Формулировка для КП и ТКП</div>
      <div id="clientPreview" class="preview" style="margin-top:0"></div>
    </div>

    <div class="section">

      <div class="section-title">
        5. Параметры груза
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

    const buildDeliveryText = ${buildDeliveryTermsV2Text_.toString()};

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
      return String(value == null ? '' : value)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
    }


    function normalizeNumber(value) {
      const cleaned =
        String(value == null ? '' : value)
          .trim()
          .replace(/\\u00A0/g, '')
          .replace(/\\u202F/g, '')
          .replace(/\\s/g, '')
          .replace(',', '.');

      if (!cleaned) return null;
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
      const type = textValue('type');
      const isTk = type === 'TO_TK' || type === 'BY_TK';
      byId('addressBlock').style.display = type === 'MOSCOW' || type === 'TO_TK' ? 'block' : 'none';
      byId('addressLabel').textContent = type === 'TO_TK' ? 'Адрес терминала отправления (необязательно)' : 'Адрес получателя';
      byId('destinationBlock').style.display = type === 'BY_TK' ? 'block' : 'none';
      byId('payerBlock').style.display = type === 'BY_TK' ? 'block' : 'none';
      byId('carrierBlock').style.display = isTk ? 'block' : 'none';
      byId('routeHint').textContent = type === 'PICKUP' ? pickupAddress :
        type === 'TO_TK' || type === 'BY_TK' ? 'Доставка нашим транспортом до ТК отправления — бесплатно.' :
        'Расходы на курьера можно указать вручную или выбрать 0 ₽.';
    }

    function onRouteChange() {
      const type = textValue('type');
      // Only a deliberate change of route selects the zero-cost rule.
      // Opening an old calculation never modifies the saved strategy.
      if (type === 'PICKUP' || type === 'TO_TK' || (type === 'BY_TK' && textValue('payer') === 'BUYER')) {
        byId('strategy').value = 'NONE';
      }
      renderTermsFields();
      renderDecisionControls();
      updateDecisionPreview();
    }

    function onPayerChange() {
      if (textValue('payer') === 'BUYER') byId('strategy').value = 'NONE';
      renderDecisionControls();
      updateDecisionPreview();
    }

    function currentCarrier(decision) {
      const choice = textValue('carrierChoice');
      if (choice === 'AUTO') {
        const named = quotes.filter(q => q.tkName);
        return decision.option ? decision.option.tkName : (named.length === 1 ? named[0].tkName : '');
      }
      if (choice === 'LEGACY') return initial.legacyCarrier || '';
      const item = quotes.find(q => String(q.id) === choice);
      return item ? item.tkName : '';
    }

    function rebuildCarrierOptions() {
      const select = byId('carrierChoice');
      const previous = select.options.length ? select.value : (typeof initial.carrierChoice === 'string' ? initial.carrierChoice : 'AUTO');
      select.innerHTML = '<option value="AUTO">Автоматически (из расчёта или единственная ТК)</option>' +
        '<option value="">Не указывать / пока не выбрана</option>' +
        (initial.legacyCarrier ? '<option value="LEGACY">' + escapeHtml(initial.legacyCarrier) + ' (сохранённая ТК)</option>' : '') +
        quotes.filter(q => q.tkName).map(q => '<option value="' + escapeHtml(q.id) + '">' + escapeHtml(quoteLabel(q)) + '</option>').join('');
      select.value = Array.from(select.options).some(o => o.value === previous) ? previous : '';
    }

    function renderClientPreview(decision) {
      decision = decision || resolveClientDecision();
      const type = textValue('type');
      byId('clientPreview').textContent = buildDeliveryText({
        type: type,
        address: textValue('address'),
        destination: textValue('destination'),
        city: textValue('city'),
        receiving: textValue('receiving'),
        payer: type === 'BY_TK' ? textValue('payer') : '',
        tkName: currentCarrier(decision)
      }, pickupAddress);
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
                    escapeHtml(item.amount === null || item.amount === undefined ? '' : item.amount) +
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
      rebuildCarrierOptions();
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
          label: 'Расходы не включены'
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
          option: usable[0].item,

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
          option: found.item,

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
            amount !== null && amount >= 0 ? amount : null,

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
      const type = textValue('type');
      const free = type === 'PICKUP' || type === 'TO_TK' || (type === 'BY_TK' && textValue('payer') === 'BUYER');
      const warning = byId('costWarning');
      const conflict = free && textValue('strategy') !== 'NONE';
      const pending = type === 'BY_TK' && textValue('payer') === 'SELLER' && textValue('strategy') === 'NONE';
      warning.classList.toggle('hidden', !(conflict || pending));
      warning.classList.toggle('warning', conflict || pending);
      warning.textContent = conflict ? 'Для этого условия выбери «Не включать доставку в расчёт». Старая сумма не изменится, пока ты не нажмёшь «Сохранить и применить».' : pending ? 'Перевозку оплачиваем мы, но транспортные расходы пока не включены в ренту. Проверь перед отправкой предложения.' : '';
      renderClientPreview(decision);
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

        city: textValue('city'),
        receiving: textValue('receiving'),
        payer: textValue('payer'),
        carrierChoice: textValue('carrierChoice'),
        termsVersion: 2,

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

      const decision = resolveClientDecision();
      const type = textValue('type');
      if (decision.amount === null) { status.textContent = 'Укажи корректную сумму или выбери вариант со стоимостью.'; return; }
      if ((type === 'PICKUP' || type === 'TO_TK' || (type === 'BY_TK' && textValue('payer') === 'BUYER')) && textValue('strategy') !== 'NONE') {
        status.textContent = 'Для выбранных условий установи «Не включать доставку в расчёт».';
        return;
      }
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

    byId('city').value = initial.city || '';
    byId('receiving').value = initial.receiving || 'FREE_TEXT';
    byId('payer').value = initial.payer || '';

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


  const newTerms = Number(payload.termsVersion) === 2;
  if (newTerms) {
    terms.version = 2;
    terms.city = cleanDeliveryText_(payload.city);
    terms.receiving = ['TERMINAL', 'DOOR', 'FREE_TEXT'].includes(payload.receiving) ? payload.receiving : 'FREE_TEXT';
    terms.payer = type === 'BY_TK' && ['SELLER', 'BUYER'].includes(payload.payer) ? payload.payer : '';
    terms.carrierChoice = cleanDeliveryText_(payload.carrierChoice);
  }
  validateDeliveryTerms_(terms);


  const options =
    normalizeDeliveryOptions_(
      payload.options,
      true,
      newTerms
    );


  const selection =
    normalizeDeliverySelection_(
      payload.selection,
      0,
      options
    );


  // Existing resolver unchanged. Exclude only quotes with no known price.
  const pricedOptions = newTerms ? options.filter(item => item.amount !== '' && item.amount !== null && item.amount !== undefined) : options;
  if (newTerms && selection.strategy === DELIVERY_SELECTION_CFG.MANUAL && !cleanDeliveryText_(String(payload.selection && payload.selection.manualAmount != null ? payload.selection.manualAmount : ''))) {
    throw new Error('Укажи сумму доставки вручную.');
  }
  const resolved = resolveDeliverySelection_(selection, pricedOptions);
  if (newTerms) {
    const free = type === 'PICKUP' || type === 'TO_TK' || (type === 'BY_TK' && terms.payer === 'BUYER');
    if (free && selection.strategy !== DELIVERY_SELECTION_CFG.NONE) {
      throw new Error('Для выбранных условий установи «Не включать доставку в расчёт».');
    }
    if (type === 'TO_TK' || type === 'BY_TK') {
      const named = options.filter(item => item.tkName);
      const carrier = terms.carrierChoice === 'AUTO' ? (resolved.option || (named.length === 1 ? named[0] : null)) : options.find(item => String(item.id) === terms.carrierChoice);
      if (terms.carrierChoice === 'LEGACY') {
        terms.tkName = cleanDeliveryText_((getSheetConfig_(sheet).deliveryTerms || {}).tkName);
      } else {
        terms.tkName = carrier ? carrier.tkName : '';
      }
    }
  }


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
  strict,
  allowPending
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
        (!allowPending || amountText !== '') &&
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


  if (Number(terms.version) === 2) {
    return buildDeliveryTermsV2Text_(terms, DELIVERY_TERMS_CFG.PICKUP_ADDRESS);
  }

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

// Только отображение. Не меняет config, товарные строки, цены или ренту.
function updateDeliveryTermsDisplay_(sheet, force) {
  if (!sheet || !inferSheetType_(sheet)) return;
  const layout = getLayout_(sheet);
  const map = getRentColumnMap_(sheet);
  if (!map) return;
  const config = getSheetConfig_(sheet);
  // Убираем только прежнюю верхнюю сводку логистики на текущих расчётных листах.
  // Не трогаем чужие заголовки, будущие шаблоны, высоту строк и название клиента.
  const leftTitle = String(sheet.getRange('H2').getDisplayValue()).trim();
  const rightTitle = String(sheet.getRange('J2').getDisplayValue()).trim();
  const oldSummary = leftTitle === 'ДОСТАВКА И ЛОГИСТИКА' ||
    (leftTitle === 'Транспорт, ₽ с НДС' && rightTitle === '% логистики от лота');
  if (oldSummary) {
    const upperBlock = sheet.getRange('H2:K3');
    const hasForeignMerge = upperBlock.getMergedRanges().some(r =>
      r.getRow() < 2 || r.getLastRow() > 3 || r.getColumn() < 8 || r.getLastColumn() > 11);
    if (!hasForeignMerge) upperBlock.breakApart().clearContent().clearFormat();
  }
  try {
    renderDeliveryQuotesDisplay_(sheet, config, layout, map, force);
  } catch (error) {
    // Расчёт уже применён; ошибка оформления не должна выглядеть как ошибка расчёта.
    sheet.getParent().toast('Не удалось обновить таблицу логистов: ' + error.message, 'ЛОГИСТИКА', 8);
  }
}

// Формируем план отображения из сохранённых данных, не выбирая тариф повторно.
function buildDeliveryQuotesDisplayPlan_(config, deliveryText, logisticsText) {
  const options = normalizeDeliveryOptions_(config.deliveryOptions);
  const terms = config.deliveryTerms || {};
  const selection = config.deliverySelection || {};
  const total = config.deliveryMode === RENT_CFG.DELIVERY_TOTAL ?
    (Number(config.deliveryTotal) || 0) : 0;
  const strategy = total > 0 ? (selection.strategy || 'MANUAL') : 'NONE';
  const labels = {NONE:'Не включать доставку в расчёт',MIN:'Самый дешёвый вариант',
    MAX:'Самый дорогой вариант',SELECTED:'Конкретный вариант',MANUAL:'Сумма вручную'};
  const chosen = ['MIN','MAX','SELECTED'].includes(strategy) ? options.find(o =>
    String(o.id) === String(selection.resolvedOptionId || '') && o.amount !== '' &&
    Math.abs(Number(o.amount) - total) < 0.005) : null;
  const rows = [{kind:'title', values:['РАСЧЁТ ОТ ОТДЕЛА ЛОГИСТИКИ']},
    {kind:'header', values:['ТК / перевозчик','Стоимость, ₽ с НДС','Срок','Комментарий']}];
  if (!options.length) rows.push({kind:'full', values:['Варианты логистики не внесены']});
  options.forEach(o => rows.push({kind: 'quote', selected: !!chosen && String(chosen.id) === String(o.id),
    values:[(chosen && String(chosen.id) === String(o.id) ? '✓ ' : '') + (o.tkName || '—'), o.amount === '' ? 'Не рассчитано' : Number(o.amount), o.term || '—', o.comment || '—']}));
  rows.push({kind:'total', values:['Принято в расчёт, ₽', total]});
  const method = chosen ? (labels[strategy] + ' — ' + (chosen.tkName || 'ТК')) :
    (total > 0 ? (strategy === 'MANUAL' ? labels.MANUAL : 'Сумма в расчёте') : labels.NONE);
  rows.push({kind:'full', values:[method]});
  if (terms.tkName) rows.push({kind:'full', values:['ТК для документов: ' + terms.tkName]});
  rows.push({kind:'section', values:['УСЛОВИЯ ДОСТАВКИ']});
  rows.push({kind:'full', values:[deliveryText || 'Условия доставки не заданы.']});
  rows.push({kind:'section', values:['ПАРАМЕТРЫ ГРУЗА']});
  rows.push({kind:'full', values:[logisticsText || 'Параметры груза пока недоступны.']});
  return rows;
}

function renderDeliveryQuotesDisplay_(sheet, config, layout, map, force) {
  const start = layout.avgRow + 2;
  const first = 9; // A:H принадлежат карточке заказа.
  const last = sheet.getRange(map.markup + '1').getColumn();
  const width = last - first + 1;
  if (width < 7) return;
  const groups = width === 7 ? [2,2,1,2] : [3,2,2,width-7];
  const offsets = [0,groups[0],groups[0]+groups[1],groups[0]+groups[1]+groups[2]];
  let logisticsText = '';
  try { if (typeof getLogisticsSummaryText_ === 'function') logisticsText = getLogisticsSummaryText_(sheet); } catch (e) {}
  const rows = buildDeliveryQuotesDisplayPlan_(config, getDeliveryTermsText_(sheet), logisticsText);
  // Узнаём предыдущий размер блока по последней секции. Это работает и после
  // сдвига товарных строк, и если карточка заказа очистила первые 44 строки.
  const oldLast = Math.max(start, sheet.getLastRow());
  const prior = sheet.getRange(start, first, oldLast-start+1, 1).getValues();
  let oldCount = 0;
  for (let i=0; i<prior.length; i++) {
    if (prior[i][0] === 'ПАРАМЕТРЫ ГРУЗА') { oldCount = i+2; break; }
  }
  const needed = start + Math.max(rows.length, oldCount) - 1;
  if (sheet.getMaxRows() < needed) sheet.insertRowsAfter(sheet.getMaxRows(), needed-sheet.getMaxRows());
  // Матрица содержит только данные из config. Строки, начинающиеся с '=' — текст,
  // а не формулы, даже если менеджер вставил такое название или комментарий.
  const matrix = rows.map(r => {
    const v = Array(width).fill('');
    r.values.forEach((value,i) => { v[r.kind==='total' && i===1 ? offsets[2] : offsets[i]] = value; });
    return v;
  });
  const target = sheet.getRange(start, first, rows.length, width);
  // Частые onEdit по товарам не должны каждый раз перерисовывать весь блок.
  // Проверяем содержимое, а не новый постоянный флаг расчётного режима.
  if (!force && oldCount === rows.length &&
      sheet.getRange(start,first).getBackground().toLowerCase() === '#eeece1') {
    const actual = target.getValues();
    const same = matrix.every((line,i) => line.every((value,j) => actual[i][j] === value));
    if (same) return;
    // Если изменились только параметры груза, обновляем одну ячейку.
    const sameExceptCargo = matrix.slice(0,-1).every((line,i) => line.every((value,j) => actual[i][j] === value));
    if (sameExceptCargo) {
      sheet.getRange(start+rows.length-1,first).setValue(deliveryDisplayLiteral_(logisticsText || 'Параметры груза пока недоступны.'));
      adjustDeliveryDisplayRowHeight_(sheet,start+rows.length-1,first,[width],[logisticsText]);
      return;
    }
  }
  const clearCount = Math.max(rows.length,oldCount);
  const block = sheet.getRange(start,first,clearCount,width);
  // Не разрываем старые объединения, заходящие в левую карточку заказа.
  // При миграции такой карточки сначала штатно обновляем параметры заказа.
  if (block.getMergedRanges().some(r=>r.getColumn()<first || r.getLastColumn()>last)) {
    if (typeof updateOrderMetaDisplay_ === 'function' && !force) {
      updateOrderMetaDisplay_(sheet);
      return;
    }
    throw new Error('Обнови параметры заказа, чтобы освободить место для блока логистики.');
  }
  // За пределами прежней служебной области не затираем посторонние записи.
  const protectedFrom = Math.max(44,oldCount);
  if (clearCount > protectedFrom) {
    const extra = sheet.getRange(start+protectedFrom,first,clearCount-protectedFrom,width);
    if (extra.getValues().some(r=>r.some(v=>v!=='')) || extra.getFormulas().some(r=>r.some(Boolean))) {
      throw new Error('Справа ниже параметров заказа заняты ячейки. Освободи место для таблицы логистов.');
    }
  }
  block.breakApart().clearContent().clearFormat();
  target.setNumberFormat('General').setFontFamily('Times New Roman').setFontSize(9)
    .setFontColor('#000000').setFontWeight('normal').setFontStyle('normal')
    .setBackground('#ffffff').setWrap(true).setVerticalAlignment('middle')
    .setHorizontalAlignment('left');
  target.setValues(matrix.map(line=>line.map(deliveryDisplayLiteral_)));
  const quoteRowCount = rows.filter(r=>r.kind==='quote').length;
  const gridRows = 1 + quoteRowCount;
  groups.forEach((g,j)=>{if(g>1)sheet.getRange(start+1,first+offsets[j],gridRows,g).mergeAcross();});
  const colWidths = Array.from({length:width},(_,j)=>sheet.getColumnWidth(first+j));
  rows.forEach((r,i)=>{
    const row = start+i;
    const line = sheet.getRange(row,first,1,width);
    if (r.kind==='header' || r.kind==='quote') {
      if (r.kind==='header') line.setBackground('#eeece1').setFontWeight('bold').setHorizontalAlignment('center');
      else {
        // Палитра тендерного шаблона: красный перевозчик, зелёная сумма.
        sheet.getRange(row,first,1,groups[0]).setFontColor('#ff0000');
        const tariffCell = sheet.getRange(row,first+offsets[1],1,groups[1]);
        tariffCell.setBackground('#92d050');
        if (typeof r.values[1]==='number') tariffCell.setNumberFormat('#,##0.00').setHorizontalAlignment('right');
        if (r.selected) line.setFontWeight('bold');
      }
      adjustDeliveryDisplayRowHeight_(sheet,row,first,groups,r.values,undefined,colWidths);
    } else if (r.kind==='total') {
      const half = offsets[2];
      sheet.getRange(row,first,1,half).merge();
      sheet.getRange(row,first+half,1,width-half).merge().setNumberFormat('#,##0.00').setHorizontalAlignment('right');
      line.setBackground('#f89f56').setFontWeight('bold');
      adjustDeliveryDisplayRowHeight_(sheet,row,first,[half,width-half],r.values,undefined,colWidths);
    } else {
      line.merge();
      if (r.kind==='title') line.setBackground('#eeece1').setFontSize(11).setFontWeight('bold').setHorizontalAlignment('center');
      if (r.kind==='section') line.setBackground('#eeece1').setFontWeight('bold').setHorizontalAlignment('center');
      adjustDeliveryDisplayRowHeight_(sheet,row,first,[width],r.values,r.kind==='title'?26:22,colWidths);
    }
    line.setBorder(true,true,true,true,true,false,'#000000',SpreadsheetApp.BorderStyle.SOLID);
  });
}

function deliveryDisplayLiteral_(v) {
  return typeof v === 'string' && v.startsWith('=') ? "'"+v : v;
}

function adjustDeliveryDisplayRowHeight_(sheet,row,first,groups,values,minimum,colWidths) {
  let col=first;
  let maxLines=1;
  groups.forEach((g,i)=>{
    let pixels=0;
    for (let j=0;j<g;j++) pixels+=(colWidths?colWidths[col+j-first]:sheet.getColumnWidth(col+j));
    col+=g;
    const chars=Math.max(8,Math.floor((pixels-12)/7));
    const lines=String(values[i]==null?'':values[i]).split('\n').reduce((n,s)=>n+Math.max(1,Math.ceil(s.length/chars)),0);
    maxLines=Math.max(maxLines,lines);
  });
  const height=Math.min(400,Math.max(minimum||26,maxLines*15+10));
  // Высоты общие с левой карточкой заказа: никогда не уменьшаем её строки.
  if (sheet.getRowHeight(row)<height) sheet.setRowHeight(row,height);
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
    sheet, true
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
    Number(terms.version) !== 2 &&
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
    !terms.destination &&
    !(Number(terms.version) === 2 && terms.city)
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


// Единый текст для предпросмотра, КП, ТКП и счёта. Не участвует в расчёте ренты.
function buildDeliveryTermsV2Text_(terms, pickupAddress) {
  const clean = v => String(v == null ? '' : v).trim();
  const finish = v => /[.!?]$/.test(v) ? v : v + '.';
  const type = clean(terms.type);
  const address = clean(terms.address);
  const city = clean(terms.city);
  const destination = clean(terms.destination);
  const name = clean(terms.tkName);
  const place = [city, destination].filter(Boolean).join(', ');
  // Existing free-text addresses can already contain the carrier name.
  const hasName = (type === 'TO_TK' ? address : place).toLowerCase().includes(name.toLowerCase());
  const carrier = name && !hasName ? ' «' + name + '»' : '';
  if (type === 'PICKUP') return finish('Самовывоз со склада Поставщика по адресу: ' + pickupAddress);
  if (type === 'MOSCOW') return finish('Доставка силами Поставщика' + (address ? ' по адресу: ' + address : ''));
  if (type === 'TO_TK') return finish('Бесплатная доставка силами Поставщика до терминала транспортной компании' + carrier + (address ? ' по адресу: ' + address : ''));
  if (type === 'BY_TK') {
    let text = 'Отправка транспортной компанией' + carrier;
    if (terms.receiving === 'TERMINAL') text += ' до терминала ТК' + (place ? ': ' + place : '');
    else if (terms.receiving === 'DOOR') text += ' до адреса получателя' + (place ? ': ' + place : '');
    else if (place) text += ' до ' + place;
    text = finish(text);
    if (terms.payer === 'BUYER') text += ' Перевозка за счёт Покупателя.';
    if (terms.payer === 'SELLER') text += ' Перевозка за счёт Поставщика.';
    return text;
  }
  return 'Условия доставки не заданы.';
}
