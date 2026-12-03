const ORDER_META_CFG = {
  PURPOSES: {
    TENDER: 'Тендер',
    DIRECT_ORDER: 'Прямой заказ',
    COMMERCIAL_OFFER: 'Коммерческое предложение',
    PRICE_MONITORING: 'Мониторинг цен',
    DEALER_STOCK: 'Закупка дилера на склад',
    OTHER: 'Другое'
  },

  CLIENT_TYPES: {
    DEALER: 'Дилер',
    END_CUSTOMER: 'Конечный заказчик'
  },

  PROCEDURE_TYPES: {
    AUCTION: 'Аукцион',
    COMPETITION: 'Конкурс',
    QUOTATION: 'Запрос котировок',
    PROPOSAL: 'Запрос предложений',
    COMMERCIAL_TENDER: 'Коммерческий тендер',
    OTHER: 'Другое'
  },

  SOURCES: {
    INCOMING_REQUEST: 'Входящий запрос',
    MANAGER: 'Инициатива менеджера',
    TENDER_PLATFORM: 'Тендерная площадка',
    DEALER: 'Запрос дилера',
    REPEAT_ORDER: 'Повторный заказ',
    OTHER: 'Другое'
  },

  PAYMENT_TYPES: {
    FULL_PREPAYMENT: '100% предоплата',
    PARTIAL_PREPAYMENT: 'Частичная предоплата',
    ON_DELIVERY: 'Оплата по факту поставки',
    DEFERRED: 'Отсрочка платежа',
    GOV_PROCEDURE: 'По условиям закупки / госконтракта',
    INSTALLMENTS: 'Оплата частями / по этапам',
    DEALER_DEFERRED: 'Дилерская отсрочка',
    CONTRACT: 'По договору',
    OTHER: 'Другое'
  },

  PAYMENT_DAY_TYPES: {
    CALENDAR: 'календарных дней',
    WORKING: 'рабочих дней'
  },

  PAYMENT_TRIGGERS: {
    DELIVERY: 'с даты поставки',
    ACCEPTANCE: 'с даты приёмки товара',
    UPD: 'с даты подписания УПД / документов',
    INVOICE: 'с даты выставления счёта',
    CONTRACT: 'по условиям договора / закупочной документации'
  },

  STATUSES: {
    DRAFT: 'Черновик',
    CALCULATED: 'Рассчитан',
    SENT: 'Отправлен',
    PARTICIPATING: 'Участвуем',
    WON: 'Выигран',
    LOST: 'Проигран',
    CANCELLED: 'Отменён'
  }
};


/**
 * Открывает карточку параметров текущего расчёта.
 */
function openOrderParametersDialog() {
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

  const meta =
    ensureOrderMeta_(
      sheet,
      config
    );


  const counterparty =
    String(
      sheet
        .getRange('B2')
        .getDisplayValue()
    ).trim();


  const tenderAnalytics =
    meta.tenderAnalytics &&
    typeof meta.tenderAnalytics === 'object'
      ? meta.tenderAnalytics
      : {};


  const initialData = {
    sheetId: sheet.getSheetId(),
    expectedStatus: String(meta.status || ''),
    counterparty: counterparty,

    purpose:
      meta.purpose || '',

    clientType:
      meta.clientType || '',

    endCustomer:
      meta.endCustomer || '',

    requestNumber:
      meta.requestNumber || '',

    procedureNumber:
      meta.procedureNumber || '',

    procedureType:
      meta.procedureType || '',

    platform:
      meta.platform || '',

    procedureUrl:
      meta.procedureUrl || '',

    submissionDeadline:
      meta.submissionDeadline || '',

    auctionDate:
      meta.auctionDate || '',

    deliveryDeadline:
      meta.deliveryDeadline || '',

    paymentTerms:
      meta.paymentTerms || '',

    paymentType:
      meta.paymentType ||
      (
        meta.paymentTerms
          ? 'OTHER'
          : ''
      ),

    prepaymentPercent:
      meta.prepaymentPercent || '',

    paymentDays:
      meta.paymentDays || '',

    paymentDayType:
      meta.paymentDayType || 'CALENDAR',

    paymentTrigger:
      meta.paymentTrigger || 'DELIVERY',

    paymentBalanceTerms:
      meta.paymentBalanceTerms || '',

    paymentSchedule:
      meta.paymentSchedule || '',

    paymentComment:
      meta.paymentComment ||
      (
        meta.paymentType
          ? ''
          : meta.paymentTerms || ''
      ),

    validUntil:
      meta.validUntil || '',

    manager:
      meta.manager || '',

    source:
      meta.source || '',

    status:
      meta.status || 'DRAFT',

    comment:
      meta.comment || '',

    reductionTerms:
      tenderAnalytics.reductionTerms || '',

    rebiddingCount:
      tenderAnalytics.rebiddingCount || '',

    specBrandStatus:
      tenderAnalytics.specBrandStatus || '',

    deliveryAddress:
      tenderAnalytics.deliveryAddress || '',

    deliveryFrequency:
      tenderAnalytics.deliveryFrequency || '',

    previousParticipation:
      tenderAnalytics.previousParticipation || '',

    shipmentHistory:
      tenderAnalytics.shipmentHistory || '',

    incumbentBrand:
      tenderAnalytics.incumbentBrand || '',

    customerSupport:
      tenderAnalytics.customerSupport || '',

    tenderAdditionalInfo:
      tenderAnalytics.additionalInfo || '',

    createdAt:
      meta.createdAt || '',

    updatedAt:
      meta.updatedAt || ''
  };


  const templateCatalog =
    getOrderParameterTemplates_(
      sheet
    );


  // ensureOrderParameterTemplatesSheet_ may create a new sheet.
  // Keep the calculation sheet active so saveOrderParametersFromDialog()
  // continues to work with the same calculation.
  ss.setActiveSheet(
    sheet
  );


  // Заодно обновляем видимый блок при открытии формы:
  // после установки новой версии старое оформление исчезнет
  // даже до первого повторного сохранения карточки.
  updateOrderMetaDisplay_(
    sheet
  );


  const templateJson =
    JSON.stringify(
      templateCatalog
    )
      .replace(
        /</g,
        '\\u003c'
      );


  const dataJson =
    JSON.stringify(
      initialData
    )
      .replace(
        /</g,
        '\\u003c'
      );


  const purposeOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.PURPOSES
    );

  const clientTypeOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.CLIENT_TYPES
    );

  const procedureTypeOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.PROCEDURE_TYPES
    );

  const sourceOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.SOURCES
    );

  const statusOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.STATUSES
    );

  const paymentTypeOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.PAYMENT_TYPES
    );

  const paymentDayTypeOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.PAYMENT_DAY_TYPES
    );

  const paymentTriggerOptions =
    buildOrderMetaOptionsHtml_(
      ORDER_META_CFG.PAYMENT_TRIGGERS
    );


  const html =
    HtmlService
      .createHtmlOutput(`
        <div style="
          font-family: Arial, sans-serif;
          padding: 18px;
          box-sizing: border-box;
        ">

          <div style="
            font-size: 17px;
            font-weight: 700;
            margin-bottom: 4px;
          ">
            Параметры заказа
          </div>

          <div style="
            font-size: 12px;
            color: #666;
            margin-bottom: 7px;
          ">
            Контрагент:
            <b id="counterpartyLabel"></b>
          </div>


          <div
            id="saveState"
            class="saveState"
          ></div>


          <div class="templatePanel">
            <div class="templatePanelTitle">
              Шаблон заказа
            </div>

            <div class="templateRow">
              <select id="orderTemplateSelect">
                <option value="">— без шаблона —</option>
              </select>

              <button
                type="button"
                class="templateButton"
                onclick="applyTemplateGroup('ORDER_TEMPLATE', 'orderTemplateSelect')"
              >
                Применить
              </button>
            </div>

            <div class="templateHint">
              Шаблон только заполняет поля формы. Ничего не сохраняется, пока вы не нажмёте «Сохранить».
            </div>

            <div
              id="templateWarning"
              class="templateWarning"
              style="display:none;"
            ></div>
          </div>


          <div style="
            display:grid;
            grid-template-columns:1fr 1fr;
            gap:12px;
          ">

            <div>
              <label class="label">
                Назначение расчёта
              </label>

              <select id="purpose" onchange="renderTenderFields()">
                <option value="">
                  — выберите —
                </option>
                ${purposeOptions}
              </select>
            </div>


            <div>
              <label class="label">
                Тип клиента
              </label>

              <select id="clientType">
                <option value="">
                  — выберите —
                </option>
                ${clientTypeOptions}
              </select>
            </div>


            <div>
              <label class="label">
                Источник расчёта
              </label>

              <select id="source">
                <option value="">
                  — выберите —
                </option>
                ${sourceOptions}
              </select>
            </div>


            <div>
              <label class="label">
                Статус
              </label>

              <select id="status">
                ${statusOptions}
              </select>
            </div>

          </div>


          <div class="sectionTitle">
            Заказ / клиент
          </div>


          <div style="
            display:grid;
            grid-template-columns:1fr 1fr;
            gap:12px;
          ">

            <div>
              <label class="label">
                Конечный заказчик
              </label>

              <input
                id="endCustomer"
                type="text"
                placeholder="Если есть"
              >
            </div>


            <div>
              <label class="label">
                № запроса / заявки клиента
              </label>

              <input
                id="requestNumber"
                type="text"
                placeholder="Если есть"
              >
            </div>

          </div>


          <div
            id="tenderBlock"
            style="display:none;"
          >

            <div class="sectionTitle">
              Тендер / процедура
            </div>


            <div style="
              display:grid;
              grid-template-columns:1fr 1fr;
              gap:12px;
            ">

              <div>
                <label class="label">
                  № закупки / процедуры
                </label>

                <input
                  id="procedureNumber"
                  type="text"
                >
              </div>


              <div>
                <label class="label">
                  Тип процедуры
                </label>

                <select id="procedureType">
                  <option value="">
                    — выберите —
                  </option>
                  ${procedureTypeOptions}
                </select>
              </div>


              <div>
                <label class="label">
                  Площадка / ЭТП
                </label>

                <input
                  id="platform"
                  type="text"
                  placeholder="РТС, Сбер А, Росэлторг..."
                >
              </div>


              <div>
                <label class="label">
                  Окончание подачи
                </label>

                <input
                  id="submissionDeadline"
                  type="datetime-local"
                >
              </div>


              <div>
                <label class="label">
                  Дата аукциона / торгов
                </label>

                <input
                  id="auctionDate"
                  type="date"
                >
              </div>


              <div>
                <label class="label">
                  Ссылка на процедуру
                </label>

                <input
                  id="procedureUrl"
                  type="url"
                  placeholder="https://..."
                >
              </div>

            </div>


            <div class="sectionTitle">
              Аналитика закупки
            </div>


            <div class="inlineTemplateBox">
              <label class="label">
                Шаблон тендерной аналитики
              </label>

              <div class="templateRow">
                <select id="tenderTemplateSelect">
                  <option value="">— без шаблона —</option>
                </select>

                <button
                  type="button"
                  class="templateButton"
                  onclick="applyTemplateGroup('TENDER', 'tenderTemplateSelect')"
                >
                  Применить
                </button>
              </div>
            </div>


            <div class="analyticsGrid">

              <div>
                <label class="label">
                  Наличие переторжки и количество
                </label>

                <input
                  id="rebiddingCount"
                  type="text"
                  placeholder="Например: нет / 1 / 2 этапа"
                >
              </div>


              <div>
                <label class="label">
                  ТЗ — пустое / под марку
                </label>

                <input
                  id="specBrandStatus"
                  type="text"
                  placeholder="Например: под Армакон"
                >
              </div>

            </div>


            <div class="analyticsField">
              <label class="label">
                Условия снижения / особенности торгов
              </label>

              <textarea
                id="reductionTerms"
                rows="2"
                placeholder="Например: организатор снижает цены единиц пропорционально общей скидке"
              ></textarea>
            </div>


            <div class="analyticsField">
              <label class="label">
                Адрес поставки / самовывоз
              </label>

              <textarea
                id="deliveryAddress"
                rows="2"
              ></textarea>
            </div>


            <div class="analyticsField">
              <label class="label">
                Периодичность поставки
              </label>

              <input
                id="deliveryFrequency"
                type="text"
                placeholder="Например: разовая поставка / ежемесячно"
              >
            </div>


            <div class="analyticsField">
              <label class="label">
                Опыт участия в данной закупке
              </label>

              <textarea
                id="previousParticipation"
                rows="2"
                placeholder="Например: участвуем каждый год; в 2025 проиграли при ренте 10%"
              ></textarea>
            </div>


            <div class="analyticsField">
              <label class="label">
                Наличие прошлых отгрузок
              </label>

              <textarea
                id="shipmentHistory"
                rows="2"
                placeholder="Например: грузили в 2024 году; цены хранятся в истории"
              ></textarea>
            </div>


            <div class="analyticsGrid">

              <div>
                <label class="label">
                  Что закупают сейчас — марка
                </label>

                <input
                  id="incumbentBrand"
                  type="text"
                >
              </div>


              <div>
                <label class="label">
                  Помощь заказчика (ОТ / МТС)
                </label>

                <input
                  id="customerSupport"
                  type="text"
                  placeholder="Например: ОТ поможет с ТЗ / нет"
                >
              </div>

            </div>


            <div class="analyticsField">
              <label class="label">
                Дополнительная аналитика закупки
              </label>

              <textarea
                id="tenderAdditionalInfo"
                rows="4"
                placeholder="Почему выбрана марка, слабые места конкурента, особенности заказчика, ограничения ТЗ и т.п."
              ></textarea>
            </div>

          </div>


          <div class="sectionTitle">
            Коммерческие условия
          </div>


          <div class="inlineTemplateBox">
            <label class="label">
              Шаблон поставки
            </label>

            <div class="templateRow">
              <select id="deliveryTemplateSelect">
                <option value="">— без шаблона —</option>
              </select>

              <button
                type="button"
                class="templateButton"
                onclick="applyTemplateGroup('DELIVERY', 'deliveryTemplateSelect')"
              >
                Применить
              </button>
            </div>
          </div>


          <div style="
            display:grid;
            grid-template-columns:1fr 1fr;
            gap:12px;
          ">

            <div>
              <label class="label">
                Срок поставки
              </label>

              <input
                id="deliveryDeadline"
                type="text"
                placeholder="Например: 10 рабочих дней"
              >
            </div>


            <div>
              <label class="label">
                Срок действия цены до
              </label>

              <input
                id="validUntil"
                type="date"
              >
            </div>


            <div>
              <label class="label">
                Ответственный менеджер
              </label>

              <input
                id="manager"
                type="text"
              >
            </div>

          </div>


          <div class="subSectionTitle">
            Условия оплаты
          </div>


          <div class="inlineTemplateBox paymentTemplateBox">
            <label class="label">
              Шаблон оплаты
            </label>

            <div class="templateRow">
              <select id="paymentTemplateSelect">
                <option value="">— без шаблона —</option>
              </select>

              <button
                type="button"
                class="templateButton"
                onclick="applyTemplateGroup('PAYMENT', 'paymentTemplateSelect')"
              >
                Применить
              </button>
            </div>
          </div>


          <div>
            <label class="label">
              Схема оплаты
            </label>

            <select
              id="paymentType"
              onchange="renderPaymentFields(); renderPaymentPreview();"
            >
              <option value="">
                — выберите —
              </option>
              ${paymentTypeOptions}
            </select>
          </div>


          <div
            id="partialPaymentBlock"
            class="paymentBlock"
            style="display:none;"
          >
            <div class="paymentGrid">
              <div>
                <label class="label">
                  Предоплата, %
                </label>

                <input
                  id="prepaymentPercent"
                  type="number"
                  min="1"
                  max="99"
                  step="1"
                  placeholder="Например: 30"
                  oninput="renderPaymentPreview()"
                >
              </div>

              <div>
                <label class="label">
                  Оплата остатка
                </label>

                <input
                  id="paymentBalanceTerms"
                  type="text"
                  placeholder="Например: 70% после поставки"
                  oninput="renderPaymentPreview()"
                >
              </div>
            </div>
          </div>


          <div
            id="deferredPaymentBlock"
            class="paymentBlock"
            style="display:none;"
          >
            <div class="paymentGrid paymentGrid3">
              <div>
                <label class="label">
                  Срок оплаты / отсрочки
                </label>

                <input
                  id="paymentDays"
                  type="number"
                  min="0"
                  step="1"
                  placeholder="Например: 30"
                  oninput="renderPaymentPreview()"
                >
              </div>

              <div>
                <label class="label">
                  Дни
                </label>

                <select
                  id="paymentDayType"
                  onchange="renderPaymentPreview()"
                >
                  ${paymentDayTypeOptions}
                </select>
              </div>

              <div>
                <label class="label">
                  Отсчёт срока
                </label>

                <select
                  id="paymentTrigger"
                  onchange="renderPaymentPreview()"
                >
                  ${paymentTriggerOptions}
                </select>
              </div>
            </div>
          </div>


          <div
            id="installmentsPaymentBlock"
            class="paymentBlock"
            style="display:none;"
          >
            <label class="label">
              График / этапы оплаты
            </label>

            <textarea
              id="paymentSchedule"
              rows="2"
              placeholder="Например: 30% аванс, 40% после готовности партии, 30% после поставки"
              oninput="renderPaymentPreview()"
            ></textarea>
          </div>


          <div
            id="paymentCommentBlock"
            class="paymentBlock"
            style="display:none;"
          >
            <label class="label">
              Дополнение / точная формулировка
            </label>

            <textarea
              id="paymentComment"
              rows="2"
              placeholder="Например: согласно условиям контракта, документации или дилерского договора"
              oninput="renderPaymentPreview()"
            ></textarea>
          </div>


          <div
            id="paymentPreview"
            class="paymentPreview"
          ></div>


          <div class="sectionTitle">
            Комментарий
          </div>


          <textarea
            id="comment"
            rows="4"
            placeholder="Любые дополнительные условия..."
          ></textarea>


          <div
            id="datesInfo"
            style="
              font-size:11px;
              color:#777;
              margin-top:10px;
              line-height:1.45;
            "
          ></div>


          <div style="
            display:flex;
            justify-content:flex-end;
            gap:8px;
            margin-top:16px;
          ">

            <button
              class="secondary"
              onclick="google.script.host.close()"
            >
              Отмена
            </button>


            <button
              class="primary"
              onclick="saveMeta()"
            >
              Сохранить
            </button>

          </div>

        </div>


        <style>
          .label {
            display:block;
            font-size:12px;
            margin-bottom:5px;
            color:#444;
          }

          .sectionTitle {
            font-size:12px;
            font-weight:700;
            margin-top:18px;
            margin-bottom:9px;
            color:#333;
            border-top:1px solid #e5e7eb;
            padding-top:12px;
          }

          .subSectionTitle {
            font-size:12px;
            font-weight:700;
            margin-top:16px;
            margin-bottom:9px;
            color:#333;
          }

          .saveState {
            margin-bottom:14px;
            padding:7px 9px;
            border-radius:6px;
            background:#f8fafc;
            border:1px solid #e2e8f0;
            color:#475569;
            font-size:11px;
          }

          .templatePanel {
            margin: 12px 0 16px;
            padding: 12px;
            border: 1px solid #dbe3ee;
            border-radius: 7px;
            background: #f8fafc;
          }

          .templatePanelTitle {
            font-size: 12px;
            font-weight: 700;
            color: #334155;
            margin-bottom: 7px;
          }

          .templateRow {
            display: grid;
            grid-template-columns: 1fr auto;
            gap: 8px;
            align-items: center;
          }

          .templateButton {
            border: 1px solid #cbd5e1;
            background: #ffffff;
            color: #334155;
            padding: 8px 12px;
            white-space: nowrap;
          }

          .templateButton:hover {
            background: #f1f5f9;
          }

          .templateHint {
            margin-top: 7px;
            color: #64748b;
            font-size: 11px;
            line-height: 1.4;
          }

          .templateWarning {
            margin-top: 8px;
            padding: 7px 8px;
            border-radius: 5px;
            background: #fff7ed;
            border: 1px solid #fed7aa;
            color: #9a3412;
            font-size: 11px;
            line-height: 1.4;
          }

          .inlineTemplateBox {
            margin: 0 0 11px;
            padding: 9px;
            border: 1px solid #e2e8f0;
            border-radius: 6px;
            background: #fafafa;
          }

          .paymentTemplateBox {
            margin-bottom: 10px;
          }

          .analyticsGrid {
            display:grid;
            grid-template-columns:1fr 1fr;
            gap:10px;
            margin-top:10px;
          }

          .analyticsField {
            margin-top:10px;
          }

          .paymentBlock {
            margin-top:10px;
          }

          .paymentGrid {
            display:grid;
            grid-template-columns:1fr 1fr;
            gap:10px;
          }

          .paymentGrid3 {
            grid-template-columns:.65fr .9fr 1.45fr;
          }

          .paymentPreview {
            margin-top:10px;
            padding:9px 10px;
            background:#f8fafc;
            border:1px solid #e2e8f0;
            border-radius:6px;
            font-size:11px;
            line-height:1.45;
            color:#475569;
            min-height:34px;
          }

          input,
          select,
          textarea {
            width:100%;
            box-sizing:border-box;
            border:1px solid #cbd5e1;
            border-radius:5px;
            padding:8px;
            font-size:13px;
            font-family:Arial, sans-serif;
          }

          textarea {
            resize:vertical;
          }

          button {
            border-radius:5px;
            padding:8px 16px;
            cursor:pointer;
            font-size:13px;
          }

          .primary {
            border:0;
            background:#1a73e8;
            color:white;
          }

          .secondary {
            border:1px solid #cbd5e1;
            background:white;
            color:#222;
          }
        </style>


        <script>
          const initial =
            ${dataJson};

          const templates =
            ${templateJson};


          function setValue(id, value) {
            const el =
              document.getElementById(id);

            if (el) {
              el.value =
                value || '';
            }
          }


          function getValue(id) {
            const el =
              document.getElementById(id);

            return el
              ? String(el.value || '').trim()
              : '';
          }


          function fillTemplateSelect(selectId, groupName) {
            const select =
              document.getElementById(selectId);

            if (!select) {
              return;
            }

            const items =
              templates &&
              templates.groups &&
              Array.isArray(templates.groups[groupName])
                ? templates.groups[groupName]
                : [];

            items.forEach(
              function(item) {
                const option =
                  document.createElement('option');

                option.value =
                  item.code || '';

                option.textContent =
                  item.name || item.code || '';

                select.appendChild(option);
              }
            );
          }


          function findTemplate(groupName, code) {
            const items =
              templates &&
              templates.groups &&
              Array.isArray(templates.groups[groupName])
                ? templates.groups[groupName]
                : [];

            return items.find(
              function(item) {
                return item.code === code;
              }
            ) || null;
          }


          function applyTemplateGroup(groupName, selectId) {
            const code =
              getValue(selectId);

            if (!code) {
              return;
            }

            const item =
              findTemplate(
                groupName,
                code
              );

            if (
              !item ||
              !item.data ||
              typeof item.data !== 'object'
            ) {
              alert('Не удалось прочитать выбранный шаблон.');
              return;
            }

            Object.keys(item.data)
              .forEach(
                function(fieldId) {
                  const element =
                    document.getElementById(fieldId);

                  if (!element) {
                    return;
                  }

                  const value =
                    item.data[fieldId];

                  element.value =
                    value === null ||
                    value === undefined
                      ? ''
                      : String(value);
                }
              );

            renderTenderFields();
            renderPaymentFields();
            renderPaymentPreview();
          }


          function renderTemplateWarnings() {
            const box =
              document.getElementById('templateWarning');

            if (!box) {
              return;
            }

            const warnings =
              templates &&
              Array.isArray(templates.warnings)
                ? templates.warnings
                : [];

            if (warnings.length === 0) {
              box.style.display = 'none';
              box.textContent = '';
              return;
            }

            box.style.display = 'block';
            box.textContent =
              'Справочник шаблонов: ' +
              warnings.join(' · ');
          }


          function renderTenderFields() {
            const purpose =
              getValue('purpose');

            document
              .getElementById('tenderBlock')
              .style.display =
                purpose === 'TENDER'
                  ? 'block'
                  : 'none';
          }


          function paymentTypeLabel(type) {
            const labels = {
              FULL_PREPAYMENT: '100% предоплата',
              PARTIAL_PREPAYMENT: 'Частичная предоплата',
              ON_DELIVERY: 'Оплата по факту поставки',
              DEFERRED: 'Отсрочка платежа',
              GOV_PROCEDURE: 'По условиям закупки / госконтракта',
              INSTALLMENTS: 'Оплата частями / по этапам',
              DEALER_DEFERRED: 'Дилерская отсрочка',
              CONTRACT: 'По договору',
              OTHER: 'Другое'
            };

            return labels[type] || '';
          }


          function paymentDayTypeLabel(type) {
            return type === 'WORKING'
              ? 'рабочих дней'
              : 'календарных дней';
          }


          function paymentTriggerLabel(trigger) {
            const labels = {
              DELIVERY: 'с даты поставки',
              ACCEPTANCE: 'с даты приёмки товара',
              UPD: 'с даты подписания УПД / документов',
              INVOICE: 'с даты выставления счёта',
              CONTRACT: 'по условиям договора / закупочной документации'
            };

            return labels[trigger] || '';
          }


          function renderPaymentFields() {
            const type =
              getValue('paymentType');

            document
              .getElementById('partialPaymentBlock')
              .style.display =
                type === 'PARTIAL_PREPAYMENT'
                  ? 'block'
                  : 'none';

            document
              .getElementById('deferredPaymentBlock')
              .style.display =
                [
                  'DEFERRED',
                  'GOV_PROCEDURE',
                  'DEALER_DEFERRED'
                ].includes(type)
                  ? 'block'
                  : 'none';

            document
              .getElementById('installmentsPaymentBlock')
              .style.display =
                type === 'INSTALLMENTS'
                  ? 'block'
                  : 'none';

            document
              .getElementById('paymentCommentBlock')
              .style.display =
                [
                  'GOV_PROCEDURE',
                  'CONTRACT',
                  'OTHER'
                ].includes(type)
                  ? 'block'
                  : 'none';
          }


          function buildPaymentPreviewText() {
            const type =
              getValue('paymentType');

            if (!type) {
              return 'Условия оплаты не выбраны.';
            }

            if (type === 'FULL_PREPAYMENT') {
              return '100% предоплата.';
            }

            if (type === 'ON_DELIVERY') {
              return 'Оплата по факту поставки.';
            }

            if (type === 'PARTIAL_PREPAYMENT') {
              const percent =
                getValue('prepaymentPercent');

              const balance =
                getValue('paymentBalanceTerms');

              let text =
                (percent ? percent + '% предоплата' : 'Частичная предоплата');

              if (balance) {
                text += '; остаток — ' + balance;
              }

              return text + '.';
            }

            if (
              type === 'DEFERRED' ||
              type === 'DEALER_DEFERRED' ||
              type === 'GOV_PROCEDURE'
            ) {
              const days =
                getValue('paymentDays');

              const dayType =
                paymentDayTypeLabel(
                  getValue('paymentDayType')
                );

              const trigger =
                paymentTriggerLabel(
                  getValue('paymentTrigger')
                );

              let text =
                paymentTypeLabel(type);

              if (days) {
                text +=
                  ': оплата в течение ' +
                  days + ' ' +
                  dayType + ' ' +
                  trigger;
              } else if (trigger) {
                text += ': ' + trigger;
              }

              const comment =
                getValue('paymentComment');

              if (comment) {
                text += '; ' + comment;
              }

              return text + '.';
            }

            if (type === 'INSTALLMENTS') {
              const schedule =
                getValue('paymentSchedule');

              return schedule
                ? 'Оплата частями / по этапам: ' + schedule + '.'
                : 'Оплата частями / по этапам.';
            }

            if (type === 'CONTRACT') {
              const comment =
                getValue('paymentComment');

              return comment
                ? 'Оплата по договору: ' + comment + '.'
                : 'Оплата по договору.';
            }

            if (type === 'OTHER') {
              const comment =
                getValue('paymentComment');

              return comment || 'Другое условие оплаты.';
            }

            return paymentTypeLabel(type);
          }


          function renderPaymentPreview() {
            document
              .getElementById('paymentPreview')
              .textContent =
                buildPaymentPreviewText();
          }


          function saveMeta() {
            const payload = {
              sheetId: initial.sheetId,
              expectedStatus: initial.expectedStatus,
              purpose:
                getValue('purpose'),

              clientType:
                getValue('clientType'),

              endCustomer:
                getValue('endCustomer'),

              requestNumber:
                getValue('requestNumber'),

              procedureNumber:
                getValue('procedureNumber'),

              procedureType:
                getValue('procedureType'),

              platform:
                getValue('platform'),

              procedureUrl:
                getValue('procedureUrl'),

              submissionDeadline:
                getValue('submissionDeadline'),

              auctionDate:
                getValue('auctionDate'),

              deliveryDeadline:
                getValue('deliveryDeadline'),

              paymentType:
                getValue('paymentType'),

              prepaymentPercent:
                getValue('prepaymentPercent'),

              paymentDays:
                getValue('paymentDays'),

              paymentDayType:
                getValue('paymentDayType'),

              paymentTrigger:
                getValue('paymentTrigger'),

              paymentBalanceTerms:
                getValue('paymentBalanceTerms'),

              paymentSchedule:
                getValue('paymentSchedule'),

              paymentComment:
                getValue('paymentComment'),

              validUntil:
                getValue('validUntil'),

              manager:
                getValue('manager'),

              source:
                getValue('source'),

              status:
                getValue('status'),

              comment:
                getValue('comment'),

              reductionTerms:
                getValue('reductionTerms'),

              rebiddingCount:
                getValue('rebiddingCount'),

              specBrandStatus:
                getValue('specBrandStatus'),

              deliveryAddress:
                getValue('deliveryAddress'),

              deliveryFrequency:
                getValue('deliveryFrequency'),

              previousParticipation:
                getValue('previousParticipation'),

              shipmentHistory:
                getValue('shipmentHistory'),

              incumbentBrand:
                getValue('incumbentBrand'),

              customerSupport:
                getValue('customerSupport'),

              tenderAdditionalInfo:
                getValue('tenderAdditionalInfo')
            };


            google.script.run
              .withSuccessHandler(
                function(result) {
                  if (result && result.warning) alert(result.warning);
                  google.script.host.close();
                }
              )
              .withFailureHandler(
                function(error) {
                  alert(
                    error && error.message
                      ? error.message
                      : String(error)
                  );
                }
              )
              .saveOrderParametersFromDialog(
                payload
              );
          }


          document
            .getElementById('counterpartyLabel')
            .textContent =
              initial.counterparty ||
              'не указан';


          document
            .getElementById('saveState')
            .textContent =
              initial.updatedAt
                ? (
                    'Сохранено · последнее изменение: ' +
                    initial.updatedAt
                  )
                : 'Параметры ещё не сохранены.';


          [
            'purpose',
            'clientType',
            'endCustomer',
            'requestNumber',
            'procedureNumber',
            'procedureType',
            'platform',
            'procedureUrl',
            'submissionDeadline',
            'auctionDate',
            'deliveryDeadline',
            'paymentType',
            'prepaymentPercent',
            'paymentDays',
            'paymentDayType',
            'paymentTrigger',
            'paymentBalanceTerms',
            'paymentSchedule',
            'paymentComment',
            'validUntil',
            'manager',
            'source',
            'status',
            'comment',
            'reductionTerms',
            'rebiddingCount',
            'specBrandStatus',
            'deliveryAddress',
            'deliveryFrequency',
            'previousParticipation',
            'shipmentHistory',
            'incumbentBrand',
            'customerSupport',
            'tenderAdditionalInfo'
          ].forEach(
            function(id) {
              setValue(
                id,
                initial[id]
              );
            }
          );


          const info = [];

          if (initial.createdAt) {
            info.push(
              'Создано: ' +
              initial.createdAt
            );
          }

          if (initial.updatedAt) {
            info.push(
              'Последнее изменение: ' +
              initial.updatedAt
            );
          }

          document
            .getElementById('datesInfo')
            .textContent =
              info.join(' · ');


          fillTemplateSelect(
            'orderTemplateSelect',
            'ORDER_TEMPLATE'
          );

          fillTemplateSelect(
            'paymentTemplateSelect',
            'PAYMENT'
          );

          fillTemplateSelect(
            'deliveryTemplateSelect',
            'DELIVERY'
          );

          fillTemplateSelect(
            'tenderTemplateSelect',
            'TENDER'
          );

          renderTemplateWarnings();
          renderTenderFields();
          renderPaymentFields();
          renderPaymentPreview();
        </script>
      `)
      .setWidth(780)
      .setHeight(860);


  ui.showModalDialog(
    html,
    'Параметры заказа'
  );
}


/**
 * Сохраняет параметры расчёта.
 */
function saveOrderParametersFromDialog(payload) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('Другой запрос обрабатывается. Повторите попытку.');
  try { return saveOrderParametersLocked_(payload); }
  finally { lock.releaseLock(); }
}

function saveOrderParametersLocked_(
  payload
) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ss.getActiveSheet();


  if (!inferSheetType_(sheet)) {
    throw new Error(
      'Активный лист больше не является расчётом.'
    );
  }


  if (!payload || String(sheet.getSheetId()) !== String(payload.sheetId) || typeof payload.expectedStatus !== 'string') {
    throw new Error('Расчёт изменился или форма устарела. Откройте параметры заказа заново.');
  }
  const props = PropertiesService.getDocumentProperties();
  const raw = props.getProperty(sheetConfigKey_(sheet));
  const config = raw ? JSON.parse(raw) : getSheetConfig_(sheet);
  if (!config || typeof config !== 'object' || Array.isArray(config) || (config.orderMeta != null && (typeof config.orderMeta !== 'object' || Array.isArray(config.orderMeta)))) throw new Error('Повреждены настройки расчёта.');
  if (String(config.orderMeta?.status || '') !== payload.expectedStatus) throw new Error('Статус уже изменён. Откройте параметры заказа заново.');
  const nextStatus = cleanOrderMetaText_(payload.status) || 'DRAFT';
  if (!Object.prototype.hasOwnProperty.call(ORDER_META_CFG.STATUSES,nextStatus)) throw new Error('Неизвестный статус.');

  const current =
    ensureOrderMeta_(
      sheet,
      config
    );


  const previousStatus = String(current.status || '');
  const journal = previousStatus !== nextStatus ? homeEnsureStatusJournal_(ss) : null;

  const now =
    Utilities.formatDate(
      new Date(),
      ss.getSpreadsheetTimeZone(),
      'dd.MM.yyyy HH:mm'
    );


  const paymentData = {
    paymentType:
      cleanOrderMetaText_(
        payload.paymentType
      ),

    prepaymentPercent:
      cleanOrderMetaText_(
        payload.prepaymentPercent
      ),

    paymentDays:
      cleanOrderMetaText_(
        payload.paymentDays
      ),

    paymentDayType:
      cleanOrderMetaText_(
        payload.paymentDayType
      ) || 'CALENDAR',

    paymentTrigger:
      cleanOrderMetaText_(
        payload.paymentTrigger
      ) || 'DELIVERY',

    paymentBalanceTerms:
      cleanOrderMetaText_(
        payload.paymentBalanceTerms
      ),

    paymentSchedule:
      cleanOrderMetaText_(
        payload.paymentSchedule
      ),

    paymentComment:
      cleanOrderMetaText_(
        payload.paymentComment
      )
  };


  const paymentTerms =
    buildOrderPaymentTerms_(
      paymentData
    );


  config.orderMeta = {
    purpose:
      cleanOrderMetaText_(
        payload.purpose
      ),

    clientType:
      cleanOrderMetaText_(
        payload.clientType
      ),

    endCustomer:
      cleanOrderMetaText_(
        payload.endCustomer
      ),

    requestNumber:
      cleanOrderMetaText_(
        payload.requestNumber
      ),

    procedureNumber:
      cleanOrderMetaText_(
        payload.procedureNumber
      ),

    procedureType:
      cleanOrderMetaText_(
        payload.procedureType
      ),

    platform:
      cleanOrderMetaText_(
        payload.platform
      ),

    procedureUrl:
      cleanOrderMetaText_(
        payload.procedureUrl
      ),

    submissionDeadline:
      cleanOrderMetaText_(
        payload.submissionDeadline
      ),

    auctionDate:
      cleanOrderMetaText_(
        payload.auctionDate
      ),

    deliveryDeadline:
      cleanOrderMetaText_(
        payload.deliveryDeadline
      ),

    paymentTerms:
      paymentTerms,

    paymentType:
      paymentData.paymentType,

    prepaymentPercent:
      paymentData.prepaymentPercent,

    paymentDays:
      paymentData.paymentDays,

    paymentDayType:
      paymentData.paymentDayType,

    paymentTrigger:
      paymentData.paymentTrigger,

    paymentBalanceTerms:
      paymentData.paymentBalanceTerms,

    paymentSchedule:
      paymentData.paymentSchedule,

    paymentComment:
      paymentData.paymentComment,

    validUntil:
      cleanOrderMetaText_(
        payload.validUntil
      ),

    manager:
      cleanOrderMetaText_(
        payload.manager
      ),

    source:
      cleanOrderMetaText_(
        payload.source
      ),

    status: nextStatus,

    comment:
      cleanOrderMetaText_(
        payload.comment
      ),

    tenderAnalytics: {
      reductionTerms:
        cleanOrderMetaText_(
          payload.reductionTerms
        ),

      rebiddingCount:
        cleanOrderMetaText_(
          payload.rebiddingCount
        ),

      specBrandStatus:
        cleanOrderMetaText_(
          payload.specBrandStatus
        ),

      deliveryAddress:
        cleanOrderMetaText_(
          payload.deliveryAddress
        ),

      deliveryFrequency:
        cleanOrderMetaText_(
          payload.deliveryFrequency
        ),

      previousParticipation:
        cleanOrderMetaText_(
          payload.previousParticipation
        ),

      shipmentHistory:
        cleanOrderMetaText_(
          payload.shipmentHistory
        ),

      incumbentBrand:
        cleanOrderMetaText_(
          payload.incumbentBrand
        ),

      customerSupport:
        cleanOrderMetaText_(
          payload.customerSupport
        ),

      additionalInfo:
        cleanOrderMetaText_(
          payload.tenderAdditionalInfo
        )
    },

    createdAt:
      current.createdAt ||
      now,

    updatedAt:
      now
  };


  saveSheetConfig_(
    sheet,
    config
  );


  let warning = journal ? homeRecordStatusChange_(journal, sheet, previousStatus, nextStatus, 'Параметры заказа', props) : '';
  try { updateOrderMetaDisplay_(sheet); }
  catch (e) { warning = [warning, 'Параметры сохранены, но блок на листе не обновился: '+e.message].filter(Boolean).join('; '); }


  ss.toast(
    'Параметры заказа сохранены.',
    'ПАРАМЕТРЫ',
    4
  );
  return {warning:warning};
}


/**
 * Инициализирует orderMeta, если его ещё нет.
 */
function ensureOrderMeta_(
  sheet,
  config
) {
  const ss =
    sheet.getParent();


  if (
    config.orderMeta &&
    typeof config.orderMeta ===
    'object'
  ) {
    return config.orderMeta;
  }


  const now =
    Utilities.formatDate(
      new Date(),
      ss.getSpreadsheetTimeZone(),
      'dd.MM.yyyy HH:mm'
    );


  config.orderMeta = {
    purpose: '',
    clientType: '',
    endCustomer: '',
    requestNumber: '',
    procedureNumber: '',
    procedureType: '',
    platform: '',
    procedureUrl: '',
    submissionDeadline: '',
    auctionDate: '',
    deliveryDeadline: '',
    paymentTerms: '',
    paymentType: '',
    prepaymentPercent: '',
    paymentDays: '',
    paymentDayType: 'CALENDAR',
    paymentTrigger: 'DELIVERY',
    paymentBalanceTerms: '',
    paymentSchedule: '',
    paymentComment: '',
    validUntil: '',
    manager: '',
    source: '',
    status: 'DRAFT',
    comment: '',
    tenderAnalytics: {
      reductionTerms: '',
      rebiddingCount: '',
      specBrandStatus: '',
      deliveryAddress: '',
      deliveryFrequency: '',
      previousParticipation: '',
      shipmentHistory: '',
      incumbentBrand: '',
      customerSupport: '',
      additionalInfo: ''
    },
    createdAt: now,
    updatedAt: ''
  };


  saveSheetConfig_(
    sheet,
    config
  );


  return config.orderMeta;
}


/**
 * Видимый блок параметров заказа под расчётом.
 *
 * Визуальная логика повторяет тендерный шаблон:
 * - компактный блок слева;
 * - жёлтый заголовок раздела;
 * - подпись слева, значение справа;
 * - тонкая чёрная сетка;
 * - светло-жёлтый фон значений;
 * - без растягивания на всю ширину расчёта.
 */
function updateOrderMetaDisplay_(
  sheet
) {
  if (
    !sheet ||
    !inferSheetType_(sheet)
  ) {
    return;
  }


  const config =
    getSheetConfig_(sheet);

  const meta =
    config.orderMeta || {};

  const analytics =
    meta.tenderAnalytics &&
    typeof meta.tenderAnalytics === 'object'
      ? meta.tenderAnalytics
      : {};

  const layout =
    getLayout_(sheet);

  const map =
    getRentColumnMap_(sheet);

  const calcLastColumn =
    map && map.markup
      ? sheet
          .getRange(
            map.markup + '1'
          )
          .getColumn()
      : sheet.getLastColumn();

  /*
   * Как в тендерном шаблоне: блок не растягиваем
   * на всю таблицу. Для текущих расчётов A:H достаточно.
   */
  const displayLastColumn =
    Math.min(
      8,
      calcLastColumn
    );

  const startRow =
    layout.avgRow + 2;

  const reservedRows =
    44;

  const neededLastRow =
    startRow +
    reservedRows -
    1;


  if (
    sheet.getMaxRows() <
    neededLastRow
  ) {
    sheet.insertRowsAfter(
      sheet.getMaxRows(),
      neededLastRow -
      sheet.getMaxRows()
    );
  }


  /*
   * Сначала чистим старый широкий блок полностью,
   * чтобы после v4/v5 не оставались синие полосы
   * или форматирование справа.
   */
  const cleanupBlock =
    sheet.getRange(
      startRow,
      1,
      reservedRows,
      calcLastColumn
    );


  try {
    cleanupBlock.breakApart();
  } catch (error) {}


  cleanupBlock
    .clearContent()
    .clearFormat();


  clearLegacyOrderMetaHeader_(
    sheet
  );


  /*
   * Пока карточку не сохраняли — никакой большой анкеты.
   * Только одна компактная строка.
   */
  if (
    !meta ||
    !meta.purpose
  ) {
    renderOrderMetaEmptyLine_(
      sheet,
      startRow,
      displayLastColumn,
      meta.status
    );

    // Карточка очищает всю служебную область: восстановить правую часть.
    if (typeof updateDeliveryTermsDisplay_ === 'function') {
      updateDeliveryTermsDisplay_(sheet, true);
    }
    return;
  }


  let row =
    startRow;


  row =
    renderOrderMetaTenderTitle_(
      sheet,
      row,
      displayLastColumn,
      'ПАРАМЕТРЫ ЗАКАЗА'
    );


  // ==================================================
  // ОСНОВНЫЕ ДАННЫЕ
  // ==================================================

  row =
    renderOrderMetaTenderSection_(
      sheet,
      row,
      displayLastColumn,
      'ОСНОВНЫЕ ДАННЫЕ'
    );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Назначение',
    getOrderMetaLabel_(
      ORDER_META_CFG.PURPOSES,
      meta.purpose
    ) || '—'
  );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Статус',
    getOrderMetaLabel_(
      ORDER_META_CFG.STATUSES,
      meta.status || 'DRAFT'
    ) || '—'
  );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Тип клиента',
    getOrderMetaLabel_(
      ORDER_META_CFG.CLIENT_TYPES,
      meta.clientType
    ) || '—'
  );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Конечный заказчик',
    meta.endCustomer || '—'
  );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    '№ запроса / заявки клиента',
    meta.requestNumber || '—'
  );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Источник расчёта',
    getOrderMetaLabel_(
      ORDER_META_CFG.SOURCES,
      meta.source
    ) || '—'
  );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Ответственный менеджер',
    meta.manager || '—'
  );


  // ==================================================
  // ТЕНДЕР / ПРОЦЕДУРА
  // ==================================================

  if (
    meta.purpose === 'TENDER'
  ) {
    row =
      renderOrderMetaTenderSection_(
        sheet,
        row,
        displayLastColumn,
        'ТЕНДЕР / ПРОЦЕДУРА'
      );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      '№ закупки / процедуры',
      meta.procedureNumber || '—'
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Тип процедуры',
      getOrderMetaLabel_(
        ORDER_META_CFG.PROCEDURE_TYPES,
        meta.procedureType
      ) || '—'
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Площадка / ЭТП',
      meta.platform || '—'
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Ссылка на процедуру',
      meta.procedureUrl || '—',
      42
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Окончание подачи',
      formatOrderMetaDateTime_(
        meta.submissionDeadline
      ) || '—'
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Дата аукциона / торгов',
      formatOrderMetaDateTime_(
        meta.auctionDate
      ) || '—'
    );
  }


  // ==================================================
  // КОММЕРЧЕСКИЕ УСЛОВИЯ
  // ==================================================

  row =
    renderOrderMetaTenderSection_(
      sheet,
      row,
      displayLastColumn,
      'КОММЕРЧЕСКИЕ УСЛОВИЯ'
    );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Срок поставки',
    meta.deliveryDeadline || '—'
  );


  if (
    meta.purpose === 'TENDER'
  ) {
    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Адрес поставки / самовывоз',
      analytics.deliveryAddress || '—',
      42
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Периодичность поставки',
      analytics.deliveryFrequency || '—',
      36
    );
  }


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Условия оплаты',
    meta.paymentTerms || '—',
    48
  );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Цена действует до',
    formatOrderMetaDateTime_(
      meta.validUntil
    ) || '—'
  );


  // ==================================================
  // АНАЛИТИКА ЗАКУПКИ
  // ==================================================

  if (
    meta.purpose === 'TENDER'
  ) {
    row =
      renderOrderMetaTenderSection_(
        sheet,
        row,
        displayLastColumn,
        'АНАЛИТИКА ЗАКУПКИ'
      );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Наличие переторжки / количество',
      analytics.rebiddingCount || '—'
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'ТЗ — пустое / под марку',
      analytics.specBrandStatus || '—'
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Условия снижения / особенности торгов',
      analytics.reductionTerms || '—',
      54
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Опыт участия в закупке',
      analytics.previousParticipation || '—',
      48
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Прошлые отгрузки',
      analytics.shipmentHistory || '—',
      48
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Что закупают сейчас / марка',
      analytics.incumbentBrand || '—',
      36
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Возможна ли помощь заказчика',
      analytics.customerSupport || '—',
      48
    );


    row = renderOrderMetaTenderField_(
      sheet,
      row,
      displayLastColumn,
      'Дополнительная информация',
      analytics.additionalInfo || '—',
      64
    );
  }


  // ==================================================
  // КОММЕНТАРИЙ
  // ==================================================

  row =
    renderOrderMetaTenderSection_(
      sheet,
      row,
      displayLastColumn,
      'КОММЕНТАРИЙ'
    );


  row = renderOrderMetaTenderField_(
    sheet,
    row,
    displayLastColumn,
    'Комментарий к заказу',
    meta.comment || '—',
    64
  );


  const dates = [];

  if (meta.createdAt) {
    dates.push(
      'создано ' +
      meta.createdAt
    );
  }

  if (meta.updatedAt) {
    dates.push(
      'обновлено ' +
      meta.updatedAt
    );
  }


  renderOrderMetaTenderFooter_(
    sheet,
    row,
    displayLastColumn,
    dates.join(' · ')
  );

  // После обновления левой карточки заново выводим сохранённую логистику.
  if (typeof updateDeliveryTermsDisplay_ === 'function') {
    updateDeliveryTermsDisplay_(sheet, true);
  }
}


function clearLegacyOrderMetaHeader_(
  sheet
) {
  const legacyText =
    String(
      sheet
        .getRange('H1')
        .getDisplayValue()
    ).trim();


  if (
    !legacyText ||
    !/^ПАРАМЕТРЫ\s+(РАСЧЁТА|ЗАКАЗА)/i.test(
      legacyText
    )
  ) {
    return;
  }


  try {
    sheet
      .getRange('H1:K1')
      .breakApart();
  } catch (error) {}


  sheet
    .getRange('H1:K1')
    .clearContent()
    .clearFormat();
}


function renderOrderMetaEmptyLine_(
  sheet,
  row,
  lastColumn,
  status
) {
  const range =
    sheet.getRange(
      row,
      1,
      1,
      lastColumn
    );


  range.merge();

  range
    .setValue(
      'ПАРАМЕТРЫ ЗАКАЗА — не заполнены' +
      (status ? ' · Статус: ' + getOrderMetaLabel_(ORDER_META_CFG.STATUSES, status) : '')
    )
    .setBackground('#ffffd1')
    .setFontColor('#595959')
    .setFontFamily('Times New Roman')
    .setFontWeight('bold')
    .setFontSize(9)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#000000',
      SpreadsheetApp.BorderStyle.SOLID
    );


  sheet.setRowHeight(
    row,
    22
  );
}


function renderOrderMetaTenderTitle_(
  sheet,
  row,
  lastColumn,
  text
) {
  const range =
    sheet.getRange(
      row,
      1,
      1,
      lastColumn
    );


  range.merge();

  range
    .setValue(text)
    .setBackground('#ffc000')
    .setFontColor('#000000')
    .setFontFamily('Times New Roman')
    .setFontWeight('bold')
    .setFontSize(11)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#000000',
      SpreadsheetApp.BorderStyle.SOLID
    );


  sheet.setRowHeight(
    row,
    26
  );


  return row + 1;
}


function renderOrderMetaTenderSection_(
  sheet,
  row,
  lastColumn,
  text
) {
  const range =
    sheet.getRange(
      row,
      1,
      1,
      lastColumn
    );


  range.merge();

  range
    .setValue(text)
    .setBackground('#eeece1')
    .setFontColor('#000000')
    .setFontFamily('Times New Roman')
    .setFontWeight('bold')
    .setFontSize(9)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#000000',
      SpreadsheetApp.BorderStyle.SOLID
    );


  sheet.setRowHeight(
    row,
    22
  );


  return row + 1;
}


function renderOrderMetaTenderField_(
  sheet,
  row,
  lastColumn,
  label,
  value,
  height
) {
  const labelColumns =
    Math.max(
      2,
      Math.min(
        3,
        lastColumn - 2
      )
    );


  const labelRange =
    sheet.getRange(
      row,
      1,
      1,
      labelColumns
    );

  const valueRange =
    sheet.getRange(
      row,
      labelColumns + 1,
      1,
      lastColumn - labelColumns
    );


  labelRange.merge();
  valueRange.merge();


  labelRange
    .setValue(label)
    .setBackground('#ffffff')
    .setFontColor('#000000')
    .setFontFamily('Times New Roman')
    .setFontWeight('bold')
    .setFontSize(9)
    .setWrap(true)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#000000',
      SpreadsheetApp.BorderStyle.SOLID
    );


  valueRange
    .setValue(
      value || '—'
    )
    .setBackground('#ffffd1')
    .setFontColor('#c00000')
    .setFontFamily('Times New Roman')
    .setFontStyle('italic')
    .setFontWeight('normal')
    .setFontSize(9)
    .setWrap(true)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle')
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#000000',
      SpreadsheetApp.BorderStyle.SOLID
    );


  sheet.setRowHeight(
    row,
    height || 28
  );


  return row + 1;
}


function renderOrderMetaTenderFooter_(
  sheet,
  row,
  lastColumn,
  text
) {
  const range =
    sheet.getRange(
      row,
      1,
      1,
      lastColumn
    );


  range.merge();

  range
    .setValue(
      text || ''
    )
    .setFontColor('#7f7f7f')
    .setFontFamily('Times New Roman')
    .setFontSize(8)
    .setHorizontalAlignment('right')
    .setVerticalAlignment('middle');


  sheet.setRowHeight(
    row,
    18
  );


  return row + 1;
}


/**
 * Короткая текстовая сводка оставлена для совместимости
 * с другими модулями, если они её используют.
 */
function buildOrderMetaSummary_(
  meta
) {
  if (
    !meta ||
    !meta.purpose
  ) {
    return 'ПАРАМЕТРЫ ЗАКАЗА: не заполнены';
  }


  const parts = [];

  parts.push(
    getOrderMetaLabel_(
      ORDER_META_CFG.PURPOSES,
      meta.purpose
    )
  );


  if (meta.procedureNumber) {
    parts.push(
      '№ ' +
      meta.procedureNumber
    );
  }


  if (meta.endCustomer) {
    parts.push(
      meta.endCustomer
    );
  }


  if (meta.status) {
    parts.push(
      getOrderMetaLabel_(
        ORDER_META_CFG.STATUSES,
        meta.status
      )
    );
  }


  return parts
    .filter(Boolean)
    .join(' · ');
}


/**
 * Ручное обновление видимой сводки.
 */
function refreshOrderMetaDisplay() {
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


  updateOrderMetaDisplay_(
    sheet
  );


  ss.toast(
    'Карточка параметров обновлена.',
    'Готово',
    3
  );
}


function buildOrderPaymentTerms_(
  data
) {
  const type =
    cleanOrderMetaText_(
      data &&
      data.paymentType
    );


  if (!type) {
    return '';
  }


  if (
    type ===
    'FULL_PREPAYMENT'
  ) {
    return '100% предоплата.';
  }


  if (
    type ===
    'ON_DELIVERY'
  ) {
    return 'Оплата по факту поставки.';
  }


  if (
    type ===
    'PARTIAL_PREPAYMENT'
  ) {
    const percent =
      cleanOrderMetaText_(
        data.prepaymentPercent
      );

    const balance =
      cleanOrderMetaText_(
        data.paymentBalanceTerms
      );


    let text =
      percent
        ? percent +
          '% предоплата'
        : 'Частичная предоплата';


    if (balance) {
      text +=
        '; остаток — ' +
        balance;
    }


    return text + '.';
  }


  if (
    type === 'DEFERRED' ||
    type === 'DEALER_DEFERRED' ||
    type === 'GOV_PROCEDURE'
  ) {
    const days =
      cleanOrderMetaText_(
        data.paymentDays
      );

    const dayType =
      getOrderMetaLabel_(
        ORDER_META_CFG
          .PAYMENT_DAY_TYPES,
        data.paymentDayType ||
        'CALENDAR'
      );

    const trigger =
      getOrderMetaLabel_(
        ORDER_META_CFG
          .PAYMENT_TRIGGERS,
        data.paymentTrigger ||
        'DELIVERY'
      );

    const comment =
      cleanOrderMetaText_(
        data.paymentComment
      );


    let text =
      getOrderMetaLabel_(
        ORDER_META_CFG
          .PAYMENT_TYPES,
        type
      );


    if (days) {
      text +=
        ': оплата в течение ' +
        days +
        ' ' +
        dayType +
        ' ' +
        trigger;

    } else if (trigger) {
      text +=
        ': ' +
        trigger;
    }


    if (comment) {
      text +=
        '; ' +
        comment;
    }


    return text + '.';
  }


  if (
    type ===
    'INSTALLMENTS'
  ) {
    const schedule =
      cleanOrderMetaText_(
        data.paymentSchedule
      );


    return schedule
      ? (
          'Оплата частями / по этапам: ' +
          schedule +
          '.'
        )
      : 'Оплата частями / по этапам.';
  }


  if (
    type ===
    'CONTRACT'
  ) {
    const comment =
      cleanOrderMetaText_(
        data.paymentComment
      );


    return comment
      ? (
          'Оплата по договору: ' +
          comment +
          '.'
        )
      : 'Оплата по договору.';
  }


  if (
    type ===
    'OTHER'
  ) {
    return cleanOrderMetaText_(
      data.paymentComment
    ) ||
    'Другое условие оплаты.';
  }


  return getOrderMetaLabel_(
    ORDER_META_CFG.PAYMENT_TYPES,
    type
  );
}



// =====================================================
// СПРАВОЧНИК ШАБЛОНОВ ПАРАМЕТРОВ ЗАКАЗА
// =====================================================

const ORDER_PARAMETER_TEMPLATES_SHEET =
  'СПРАВОЧНИК_ПАРАМЕТРОВ';


const ORDER_PARAMETER_TEMPLATE_SECTIONS = {
  ORDER_TEMPLATE: {
    title: 'ШАБЛОНЫ ЗАКАЗА',
    headers: [
      'Шаблон',
      'Назначение',
      'Тип клиента',
      'Источник',
      'Статус',
      'Схема оплаты',
      'Характер ТЗ',
      'Переторжка'
    ]
  },

  PAYMENT: {
    title: 'ШАБЛОНЫ ОПЛАТЫ',
    headers: [
      'Шаблон',
      'Схема оплаты',
      'Предоплата, %',
      'Срок, дней',
      'Тип дней',
      'Отсчёт срока',
      'Остаток оплаты',
      'График / этапы',
      'Комментарий'
    ]
  },

  DELIVERY: {
    title: 'ШАБЛОНЫ ПОСТАВКИ',
    headers: [
      'Шаблон',
      'Адрес / самовывоз',
      'Периодичность поставки'
    ]
  },

  TENDER: {
    title: 'ШАБЛОНЫ ТЕНДЕРНОЙ АНАЛИТИКИ',
    headers: [
      'Шаблон',
      'Характер ТЗ',
      'Переторжка',
      'Условия снижения / особенности торгов'
    ]
  }
};


function getDefaultOrderParameterTemplates_() {
  return {
    ORDER_TEMPLATE: [
      {
        code: 'TENDER_STD',
        name: 'Тендер — стандартный',
        data: {
          purpose: 'TENDER',
          clientType: 'END_CUSTOMER',
          source: 'TENDER_PLATFORM',
          status: 'DRAFT',
          paymentType: 'GOV_PROCEDURE',
          specBrandStatus: 'не определено',
          rebiddingCount: 'не определено'
        }
      },
      {
        code: 'DIRECT_ORDER',
        name: 'Прямой заказ',
        data: {
          purpose: 'DIRECT_ORDER',
          source: 'INCOMING_REQUEST',
          status: 'DRAFT'
        }
      },
      {
        code: 'DEALER_STOCK',
        name: 'Дилер — склад',
        data: {
          purpose: 'DEALER_STOCK',
          clientType: 'DEALER',
          source: 'DEALER',
          status: 'DRAFT'
        }
      },
      {
        code: 'COMMERCIAL_OFFER',
        name: 'Коммерческое предложение',
        data: {
          purpose: 'COMMERCIAL_OFFER',
          status: 'DRAFT'
        }
      },
      {
        code: 'PRICE_MONITORING',
        name: 'Мониторинг цен',
        data: {
          purpose: 'PRICE_MONITORING',
          status: 'DRAFT'
        }
      }
    ],

    PAYMENT: [
      {
        code: 'PREPAY_100',
        name: '100% предоплата',
        data: {
          paymentType: 'FULL_PREPAYMENT'
        }
      },
      {
        code: 'PREPAY_30_70',
        name: '30 / 70',
        data: {
          paymentType: 'PARTIAL_PREPAYMENT',
          prepaymentPercent: '30',
          paymentBalanceTerms: '70% после поставки'
        }
      },
      {
        code: 'DEFER_30',
        name: 'Отсрочка 30 календарных дней',
        data: {
          paymentType: 'DEFERRED',
          paymentDays: '30',
          paymentDayType: 'CALENDAR',
          paymentTrigger: 'DELIVERY'
        }
      },
      {
        code: 'DEFER_60',
        name: 'Отсрочка 60 календарных дней',
        data: {
          paymentType: 'DEFERRED',
          paymentDays: '60',
          paymentDayType: 'CALENDAR',
          paymentTrigger: 'DELIVERY'
        }
      },
      {
        code: 'DEALER_DEFERRED',
        name: 'Дилерская отсрочка',
        data: {
          paymentType: 'DEALER_DEFERRED'
        }
      }
    ],

    DELIVERY: [
      {
        code: 'PICKUP',
        name: 'Самовывоз',
        data: {
          deliveryAddress: 'Самовывоз'
        }
      },
      {
        code: 'ONE_BATCH',
        name: 'Доставка одной партией',
        data: {
          deliveryFrequency: 'Разовая поставка / одной партией'
        }
      },
      {
        code: 'PERIODIC',
        name: 'Периодические поставки',
        data: {
          deliveryFrequency: 'Периодические поставки'
        }
      },
      {
        code: 'ON_REQUEST',
        name: 'По заявкам заказчика',
        data: {
          deliveryFrequency: 'По заявкам заказчика'
        }
      }
    ],

    TENDER: [
      {
        code: 'SPEC_NEUTRAL',
        name: 'ТЗ нейтральное',
        data: {
          specBrandStatus: 'ТЗ нейтральное'
        }
      },
      {
        code: 'SPEC_COMPETITOR',
        name: 'ТЗ под марку конкурента',
        data: {
          specBrandStatus: 'ТЗ под марку конкурента'
        }
      },
      {
        code: 'NO_REBID',
        name: 'Переторжка отсутствует',
        data: {
          rebiddingCount: 'Нет'
        }
      },
      {
        code: 'ONE_REBID',
        name: 'Одна переторжка',
        data: {
          rebiddingCount: '1'
        }
      },
      {
        code: 'MULTI_REBID',
        name: 'Несколько этапов снижения',
        data: {
          rebiddingCount: 'Несколько этапов'
        }
      }
    ]
  };
}


function ensureOrderParameterTemplatesSheet_(
  sourceSheet
) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  let sheet =
    ss.getSheetByName(
      ORDER_PARAMETER_TEMPLATES_SHEET
    );

  const originalSheet =
    sourceSheet ||
    ss.getActiveSheet();


  if (!sheet) {
    sheet =
      ss.insertSheet(
        ORDER_PARAMETER_TEMPLATES_SHEET
      );

    buildHumanOrderParameterTemplatesSheet_(
      sheet,
      getDefaultOrderParameterTemplates_()
    );

  } else if (
    isLegacyOrderParameterTemplateSheet_(
      sheet
    )
  ) {
    const migrated =
      readLegacyOrderParameterTemplates_(
        sheet
      );

    buildHumanOrderParameterTemplatesSheet_(
      sheet,
      migrated
    );

  } else if (
    sheet.getLastRow() < 1
  ) {
    buildHumanOrderParameterTemplatesSheet_(
      sheet,
      getDefaultOrderParameterTemplates_()
    );
  }


  if (
    originalSheet &&
    originalSheet.getSheetId() !==
      sheet.getSheetId()
  ) {
    ss.setActiveSheet(
      originalSheet
    );
  }


  return sheet;
}


function isLegacyOrderParameterTemplateSheet_(
  sheet
) {
  const a1 =
    String(
      sheet
        .getRange('A1')
        .getDisplayValue()
    ).trim();

  const d1 =
    String(
      sheet
        .getRange('D1')
        .getDisplayValue()
    ).trim();


  return (
    a1 === 'Тип' &&
    /JSON/i.test(d1)
  );
}


function readLegacyOrderParameterTemplates_(
  sheet
) {
  const groups =
    getDefaultOrderParameterTemplates_();

  groups.ORDER_TEMPLATE = [];
  groups.PAYMENT = [];
  groups.DELIVERY = [];
  groups.TENDER = [];


  const lastRow =
    sheet.getLastRow();


  if (lastRow < 2) {
    return getDefaultOrderParameterTemplates_();
  }


  const values =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        4
      )
      .getDisplayValues();


  values.forEach(
    function(row, index) {
      const type =
        cleanOrderMetaText_(
          row[0]
        ).toUpperCase();

      const code =
        cleanOrderMetaText_(
          row[1]
        ) ||
        type + '_' +
        (index + 2);

      const name =
        cleanOrderMetaText_(
          row[2]
        );

      const jsonText =
        cleanOrderMetaText_(
          row[3]
        );


      if (
        !groups[type] ||
        !name ||
        !jsonText
      ) {
        return;
      }


      try {
        const data =
          JSON.parse(
            jsonText
          );

        if (
          data &&
          !Array.isArray(data) &&
          typeof data === 'object'
        ) {
          groups[type].push({
            code: code,
            name: name,
            data: data
          });
        }
      } catch (error) {}
    }
  );


  const hasAny =
    Object
      .keys(groups)
      .some(
        key =>
          groups[key].length > 0
      );


  return hasAny
    ? groups
    : getDefaultOrderParameterTemplates_();
}


function buildHumanOrderParameterTemplatesSheet_(
  sheet,
  groups
) {
  const data =
    groups ||
    getDefaultOrderParameterTemplates_();


  try {
    sheet
      .getDataRange()
      .breakApart();
  } catch (error) {}


  sheet.clear();
  sheet.setHiddenGridlines(false);


  let row = 1;

  row = writeOrderTemplateSection_(
    sheet,
    row,
    'ORDER_TEMPLATE',
    data.ORDER_TEMPLATE || []
  );

  row += 2;

  row = writeOrderTemplateSection_(
    sheet,
    row,
    'PAYMENT',
    data.PAYMENT || []
  );

  row += 2;

  row = writeOrderTemplateSection_(
    sheet,
    row,
    'DELIVERY',
    data.DELIVERY || []
  );

  row += 2;

  writeOrderTemplateSection_(
    sheet,
    row,
    'TENDER',
    data.TENDER || []
  );


  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidths(2, 8, 170);
  sheet.setColumnWidth(9, 240);

  sheet
    .getRange(
      1,
      1,
      sheet.getMaxRows(),
      Math.min(
        9,
        sheet.getMaxColumns()
      )
    )
    .setFontFamily(
      'Times New Roman'
    )
    .setVerticalAlignment(
      'middle'
    );


  applyOrderTemplateValidations_(
    sheet
  );
}


function writeOrderTemplateSection_(
  sheet,
  startRow,
  groupName,
  items
) {
  const section =
    ORDER_PARAMETER_TEMPLATE_SECTIONS[
      groupName
    ];

  const width =
    section.headers.length;

  const titleRange =
    sheet.getRange(
      startRow,
      1,
      1,
      width
    );


  titleRange.merge();

  titleRange
    .setValue(
      section.title
    )
    .setBackground('#ffc000')
    .setFontColor('#000000')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBorder(
      true,
      true,
      true,
      true,
      false,
      false,
      '#000000',
      SpreadsheetApp.BorderStyle.SOLID
    );

  sheet.setRowHeight(
    startRow,
    26
  );


  const headerRow =
    startRow + 1;

  const headerRange =
    sheet.getRange(
      headerRow,
      1,
      1,
      width
    );


  headerRange
    .setValues([
      section.headers
    ])
    .setBackground('#e7e6d5')
    .setFontWeight('bold')
    .setWrap(true)
    .setHorizontalAlignment('center')
    .setBorder(
      true,
      true,
      true,
      true,
      true,
      true,
      '#000000',
      SpreadsheetApp.BorderStyle.SOLID
    );

  sheet.setRowHeight(
    headerRow,
    36
  );


  const rows = [];

  items.forEach(
    function(item) {
      rows.push(
        orderTemplateItemToHumanRow_(
          groupName,
          item
        )
      );
    }
  );

  /*
   * Несколько пустых строк оставляем специально,
   * чтобы можно было просто вписать новый шаблон
   * без вставки строк и без работы с JSON.
   */
  const minEditableRows =
    Math.max(
      rows.length + 3,
      8
    );


  while (
    rows.length <
    minEditableRows
  ) {
    rows.push(
      new Array(width).fill('')
    );
  }


  if (rows.length > 0) {
    const bodyRange =
      sheet.getRange(
        headerRow + 1,
        1,
        rows.length,
        width
      );


    bodyRange
      .setValues(
        rows
      )
      .setBackground('#fffac7')
      .setWrap(true)
      .setBorder(
        true,
        true,
        true,
        true,
        true,
        true,
        '#000000',
        SpreadsheetApp.BorderStyle.SOLID
      );


    sheet.setRowHeights(
      headerRow + 1,
      rows.length,
      30
    );
  }


  return (
    headerRow +
    rows.length
  );
}


function orderTemplateItemToHumanRow_(
  groupName,
  item
) {
  const data =
    item &&
    item.data &&
    typeof item.data === 'object'
      ? item.data
      : {};

  const name =
    item && item.name
      ? item.name
      : '';


  if (
    groupName ===
    'ORDER_TEMPLATE'
  ) {
    return [
      name,
      getOrderMetaLabel_(
        ORDER_META_CFG.PURPOSES,
        data.purpose
      ),
      getOrderMetaLabel_(
        ORDER_META_CFG.CLIENT_TYPES,
        data.clientType
      ),
      getOrderMetaLabel_(
        ORDER_META_CFG.SOURCES,
        data.source
      ),
      getOrderMetaLabel_(
        ORDER_META_CFG.STATUSES,
        data.status
      ),
      getOrderMetaLabel_(
        ORDER_META_CFG.PAYMENT_TYPES,
        data.paymentType
      ),
      data.specBrandStatus || '',
      data.rebiddingCount || ''
    ];
  }


  if (
    groupName ===
    'PAYMENT'
  ) {
    return [
      name,
      getOrderMetaLabel_(
        ORDER_META_CFG.PAYMENT_TYPES,
        data.paymentType
      ),
      data.prepaymentPercent || '',
      data.paymentDays || '',
      getOrderMetaLabel_(
        ORDER_META_CFG.PAYMENT_DAY_TYPES,
        data.paymentDayType
      ),
      getOrderMetaLabel_(
        ORDER_META_CFG.PAYMENT_TRIGGERS,
        data.paymentTrigger
      ),
      data.paymentBalanceTerms || '',
      data.paymentSchedule || '',
      data.paymentComment || ''
    ];
  }


  if (
    groupName ===
    'DELIVERY'
  ) {
    return [
      name,
      data.deliveryAddress || '',
      data.deliveryFrequency || ''
    ];
  }


  return [
    name,
    data.specBrandStatus || '',
    data.rebiddingCount || '',
    data.reductionTerms || ''
  ];
}


function applyOrderTemplateValidations_(
  sheet
) {
  const values =
    sheet
      .getDataRange()
      .getDisplayValues();

  const sectionRows = {};


  values.forEach(
    function(row, index) {
      const text =
        cleanOrderMetaText_(
          row[0]
        );

      Object
        .keys(
          ORDER_PARAMETER_TEMPLATE_SECTIONS
        )
        .forEach(
          function(groupName) {
            if (
              text ===
              ORDER_PARAMETER_TEMPLATE_SECTIONS[
                groupName
              ].title
            ) {
              sectionRows[groupName] =
                index + 1;
            }
          }
        );
    }
  );


  function listRule(object) {
    return SpreadsheetApp
      .newDataValidation()
      .requireValueInList(
        Object.keys(object).map(
          key => object[key]
        ),
        true
      )
      .setAllowInvalid(true)
      .build();
  }


  const purposeRule =
    listRule(
      ORDER_META_CFG.PURPOSES
    );

  const clientRule =
    listRule(
      ORDER_META_CFG.CLIENT_TYPES
    );

  const sourceRule =
    listRule(
      ORDER_META_CFG.SOURCES
    );

  const statusRule =
    listRule(
      ORDER_META_CFG.STATUSES
    );

  const paymentRule =
    listRule(
      ORDER_META_CFG.PAYMENT_TYPES
    );

  const dayTypeRule =
    listRule(
      ORDER_META_CFG.PAYMENT_DAY_TYPES
    );

  const triggerRule =
    listRule(
      ORDER_META_CFG.PAYMENT_TRIGGERS
    );


  if (sectionRows.ORDER_TEMPLATE) {
    const first =
      sectionRows.ORDER_TEMPLATE + 2;

    const count =
      orderTemplateSectionBodyCount_(
        sheet,
        sectionRows.ORDER_TEMPLATE,
        'ORDER_TEMPLATE'
      );

    if (count > 0) {
      sheet.getRange(first, 2, count, 1).setDataValidation(purposeRule);
      sheet.getRange(first, 3, count, 1).setDataValidation(clientRule);
      sheet.getRange(first, 4, count, 1).setDataValidation(sourceRule);
      sheet.getRange(first, 5, count, 1).setDataValidation(statusRule);
      sheet.getRange(first, 6, count, 1).setDataValidation(paymentRule);
    }
  }


  if (sectionRows.PAYMENT) {
    const first =
      sectionRows.PAYMENT + 2;

    const count =
      orderTemplateSectionBodyCount_(
        sheet,
        sectionRows.PAYMENT,
        'PAYMENT'
      );

    if (count > 0) {
      sheet.getRange(first, 2, count, 1).setDataValidation(paymentRule);
      sheet.getRange(first, 5, count, 1).setDataValidation(dayTypeRule);
      sheet.getRange(first, 6, count, 1).setDataValidation(triggerRule);
    }
  }
}


function orderTemplateSectionBodyCount_(
  sheet,
  titleRow,
  groupName
) {
  const values =
    sheet
      .getDataRange()
      .getDisplayValues();

  let nextTitleRow =
    values.length + 1;


  for (
    let r = titleRow + 1;
    r <= values.length;
    r++
  ) {
    const firstCell =
      cleanOrderMetaText_(
        values[r - 1][0]
      );

    const isSection =
      Object
        .keys(
          ORDER_PARAMETER_TEMPLATE_SECTIONS
        )
        .some(
          key =>
            firstCell ===
            ORDER_PARAMETER_TEMPLATE_SECTIONS[
              key
            ].title
        );


    if (isSection) {
      nextTitleRow = r;
      break;
    }
  }


  return Math.max(
    0,
    nextTitleRow -
    (titleRow + 2)
  );
}


function getOrderParameterTemplates_(
  sourceSheet
) {
  const sheet =
    ensureOrderParameterTemplatesSheet_(
      sourceSheet
    );

  const groups = {
    ORDER_TEMPLATE: [],
    PAYMENT: [],
    DELIVERY: [],
    TENDER: []
  };

  const warnings = [];

  const values =
    sheet
      .getDataRange()
      .getDisplayValues();

  let currentGroup =
    '';

  let skipHeader =
    false;


  values.forEach(
    function(row, index) {
      const first =
        cleanOrderMetaText_(
          row[0]
        );

      const matchingGroup =
        Object
          .keys(
            ORDER_PARAMETER_TEMPLATE_SECTIONS
          )
          .find(
            function(groupName) {
              return (
                first ===
                ORDER_PARAMETER_TEMPLATE_SECTIONS[
                  groupName
                ].title
              );
            }
          );


      if (matchingGroup) {
        currentGroup =
          matchingGroup;
        skipHeader =
          true;
        return;
      }


      if (!currentGroup) {
        return;
      }


      if (skipHeader) {
        skipHeader =
          false;
        return;
      }


      const name =
        first;


      if (!name) {
        return;
      }


      const parsed =
        parseHumanOrderTemplateRow_(
          currentGroup,
          row,
          index + 1,
          warnings
        );


      if (!parsed) {
        return;
      }


      groups[currentGroup].push({
        code:
          currentGroup +
          '_' +
          String(index + 1),
        name: name,
        data: parsed
      });
    }
  );


  return {
    groups: groups,
    warnings: warnings
  };
}


function parseHumanOrderTemplateRow_(
  groupName,
  row,
  rowNumber,
  warnings
) {
  const data = {};


  if (
    groupName ===
    'ORDER_TEMPLATE'
  ) {
    setTemplateEnumField_(
      data,
      'purpose',
      row[1],
      ORDER_META_CFG.PURPOSES,
      rowNumber,
      warnings
    );

    setTemplateEnumField_(
      data,
      'clientType',
      row[2],
      ORDER_META_CFG.CLIENT_TYPES,
      rowNumber,
      warnings
    );

    setTemplateEnumField_(
      data,
      'source',
      row[3],
      ORDER_META_CFG.SOURCES,
      rowNumber,
      warnings
    );

    setTemplateEnumField_(
      data,
      'status',
      row[4],
      ORDER_META_CFG.STATUSES,
      rowNumber,
      warnings
    );

    setTemplateEnumField_(
      data,
      'paymentType',
      row[5],
      ORDER_META_CFG.PAYMENT_TYPES,
      rowNumber,
      warnings
    );

    if (cleanOrderMetaText_(row[6])) {
      data.specBrandStatus =
        cleanOrderMetaText_(
          row[6]
        );
    }

    if (cleanOrderMetaText_(row[7])) {
      data.rebiddingCount =
        cleanOrderMetaText_(
          row[7]
        );
    }

    return data;
  }


  if (
    groupName ===
    'PAYMENT'
  ) {
    setTemplateEnumField_(
      data,
      'paymentType',
      row[1],
      ORDER_META_CFG.PAYMENT_TYPES,
      rowNumber,
      warnings
    );

    if (cleanOrderMetaText_(row[2])) {
      data.prepaymentPercent =
        cleanOrderMetaText_(
          row[2]
        );
    }

    if (cleanOrderMetaText_(row[3])) {
      data.paymentDays =
        cleanOrderMetaText_(
          row[3]
        );
    }

    setTemplateEnumField_(
      data,
      'paymentDayType',
      row[4],
      ORDER_META_CFG.PAYMENT_DAY_TYPES,
      rowNumber,
      warnings
    );

    setTemplateEnumField_(
      data,
      'paymentTrigger',
      row[5],
      ORDER_META_CFG.PAYMENT_TRIGGERS,
      rowNumber,
      warnings
    );

    if (cleanOrderMetaText_(row[6])) {
      data.paymentBalanceTerms =
        cleanOrderMetaText_(
          row[6]
        );
    }

    if (cleanOrderMetaText_(row[7])) {
      data.paymentSchedule =
        cleanOrderMetaText_(
          row[7]
        );
    }

    if (cleanOrderMetaText_(row[8])) {
      data.paymentComment =
        cleanOrderMetaText_(
          row[8]
        );
    }

    return data;
  }


  if (
    groupName ===
    'DELIVERY'
  ) {
    if (cleanOrderMetaText_(row[1])) {
      data.deliveryAddress =
        cleanOrderMetaText_(
          row[1]
        );
    }

    if (cleanOrderMetaText_(row[2])) {
      data.deliveryFrequency =
        cleanOrderMetaText_(
          row[2]
        );
    }

    return data;
  }


  if (cleanOrderMetaText_(row[1])) {
    data.specBrandStatus =
      cleanOrderMetaText_(
        row[1]
      );
  }

  if (cleanOrderMetaText_(row[2])) {
    data.rebiddingCount =
      cleanOrderMetaText_(
        row[2]
      );
  }

  if (cleanOrderMetaText_(row[3])) {
    data.reductionTerms =
      cleanOrderMetaText_(
        row[3]
      );
  }


  return data;
}


function setTemplateEnumField_(
  target,
  field,
  value,
  dictionary,
  rowNumber,
  warnings
) {
  const text =
    cleanOrderMetaText_(
      value
    );


  if (!text) {
    return;
  }


  const key =
    getOrderMetaKeyByLabel_(
      dictionary,
      text
    );


  if (!key) {
    warnings.push(
      'строка ' +
      rowNumber +
      ': значение «' +
      text +
      '» не распознано'
    );
    return;
  }


  target[field] =
    key;
}


function getOrderMetaKeyByLabel_(
  dictionary,
  value
) {
  const text =
    cleanOrderMetaText_(
      value
    );


  if (!text) {
    return '';
  }


  if (
    Object.prototype.hasOwnProperty.call(
      dictionary,
      text
    )
  ) {
    return text;
  }


  const normalized =
    text.toLowerCase();


  const key =
    Object
      .keys(dictionary)
      .find(
        candidate =>
          String(
            dictionary[candidate]
          )
            .trim()
            .toLowerCase() ===
          normalized
      );


  return key || '';
}


function openOrderParameterTemplatesSheet() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();

  const sheet =
    ensureOrderParameterTemplatesSheet_(
      ss.getActiveSheet()
    );

  ss.setActiveSheet(
    sheet
  );
}


function buildOrderMetaOptionsHtml_(
  object
) {
  return Object
    .keys(object)
    .map(
      key =>
        '<option value="' +
        escapeOrderMetaHtml_(key) +
        '">' +
        escapeOrderMetaHtml_(
          object[key]
        ) +
        '</option>'
    )
    .join('');
}


function getOrderMetaLabel_(
  object,
  key
) {
  return (
    object[key] ||
    key ||
    ''
  );
}


function formatOrderMetaDateTime_(
  value
) {
  const text =
    String(
      value || ''
    ).trim();


  if (!text) {
    return '';
  }


  const match =
    text.match(
      /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}))?/
    );


  if (!match) {
    return text;
  }


  let result =
    match[3] +
    '.' +
    match[2] +
    '.' +
    match[1];


  if (
    match[4] &&
    match[5]
  ) {
    result +=
      ' ' +
      match[4] +
      ':' +
      match[5];
  }


  return result;
}


function cleanOrderMetaText_(
  value
) {
  return String(
    value || ''
  ).trim();
}


function escapeOrderMetaHtml_(
  value
) {
  return String(
    value || ''
  )
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#039;');
}


// Быстрая синхронизация одного статуса из реестра. Не перерисовываем
// логистику и не трогаем формулы, если карточка уже на месте.
function updateOrderMetaStatusDisplay_(sheet, meta) {
  const start = getLayout_(sheet).avgRow + 2;
  if (sheet.getMaxRows() < start + 43) { updateOrderMetaDisplay_(sheet); return; }
  const labels = sheet.getRange(start, 1, 44, 1).getDisplayValues().map(r => r[0]);
  const statusText = getOrderMetaLabel_(ORDER_META_CFG.STATUSES, meta.status);
  if (!meta.purpose && String(labels[0]).startsWith('ПАРАМЕТРЫ ЗАКАЗА — не заполнены')) {
    sheet.getRange(start, 1).setValue('ПАРАМЕТРЫ ЗАКАЗА — не заполнены' + (statusText ? ' · Статус: ' + statusText : ''));
    return;
  }
  const comment = labels.indexOf('Комментарий к заказу');
  if (meta.purpose && labels[0] === 'ПАРАМЕТРЫ ЗАКАЗА' && labels[3] === 'Статус' && comment >= 0 && comment < 43) {
    const value = sheet.getRange(start + 3, 4);
    const footer = sheet.getRange(start + comment + 1, 1);
    const vm = value.getMergedRanges(), fm = footer.getMergedRanges();
    if (vm.length === 1 && vm[0].getColumn() === 4 && vm[0].getRow() === start + 3 && vm[0].getLastColumn() === 8 && vm[0].getNumRows() === 1 && fm.length === 1 && fm[0].getColumn() === 1 && fm[0].getRow() === start + comment + 1 && fm[0].getLastColumn() === 8 && fm[0].getNumRows() === 1) {
      value.setValue(statusText || '—');
      footer.setValue([meta.createdAt ? 'создано ' + meta.createdAt : '', meta.updatedAt ? 'обновлено ' + meta.updatedAt : ''].filter(Boolean).join(' · '));
      return;
    }
  }
  // Старый или ещё не созданный блок — штатное оформление карточки.
  updateOrderMetaDisplay_(sheet);
}
