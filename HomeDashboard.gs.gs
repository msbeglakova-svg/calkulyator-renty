// =====================================================
// HTML-ГЛАВНАЯ — БЫСТРАЯ И ИЗОЛИРОВАННАЯ ВЕРСИЯ
// =====================================================

function showHomeDashboard() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  // Старую листовую "ГЛАВНУЮ" не удаляем.
  // Просто скрываем, если она ещё видима.
  const legacyHome =
    ss.getSheetByName(
      RENT_HOME_SHEET
    );


  if (
    legacyHome &&
    !legacyHome.isSheetHidden()
  ) {
    const visibleSheets =
      ss
        .getSheets()
        .filter(
          sheet =>
            !sheet.isSheetHidden()
        );


    if (
      visibleSheets.length > 1
    ) {
      legacyHome.hideSheet();
    }
  }


  const html =
    HtmlService
      .createHtmlOutputFromFile(
        'HomeDashboard'
      )
      .setWidth(1180)
      .setHeight(760);


  SpreadsheetApp
    .getUi()
    .showModelessDialog(
      html,
      'ГЛАВНАЯ · РЕНТА'
    );
}


/**
 * Это имя вызывает Menu.gs.
 * Других openHomeSheet() в проекте быть не должно.
 */
function openHomeSheet() {
  showHomeDashboard();
}


/**
 * БЫСТРАЯ ПЕРВАЯ ЗАГРУЗКА.
 *
 * Здесь специально НЕ читаем ячейки каждого расчёта.
 * Берём:
 * - имя листа;
 * - sheetId;
 * - DocumentProperties.
 *
 * Сумма / рента / прибыль догружаются отдельно,
 * уже после появления интерфейса.
 */
function getHomeDashboardData() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const properties =
    PropertiesService
      .getDocumentProperties()
      .getProperties();


  const calculations = [];
  const documents = [];


  ss
    .getSheets()
    .forEach(
      sheet => {

        const name =
          String(
            sheet.getName()
          ).trim();


        if (
          name === RENT_HOME_SHEET ||
          name.startsWith(
            '_ШАБЛОН_'
          )
        ) {
          return;
        }


        // Для ГЛАВНОЙ определяем расчёт по имени.
        // Это намного быстрее, чем inferSheetType_()
        // на каждом листе.
        let type = null;


        if (
          name.startsWith(
            'С НМЦ'
          )
        ) {
          type =
            RENT_CFG.TYPE_NMC;
        }


        if (
          name.startsWith(
            'Без НМЦ'
          )
        ) {
          type =
            RENT_CFG.TYPE_NO_NMC;
        }


        // ==========================================
        // РАСЧЁТ
        // ==========================================

        if (type) {
          const key =
            `RENT_CFG_${sheet.getSheetId()}`;


          let config = {};


          if (
            properties[key]
          ) {
            try {
              config =
                JSON.parse(
                  properties[key]
                );
            } catch (error) {
              config = {};
            }
          }


          const meta =
            config &&
            config.orderMeta
              ? config.orderMeta
              : {};


          const counterparty =
            extractHomeCounterpartyFromName_(
              name,
              type
            );


          const purposeLabel =
            getHomeMetaLabel_(
              typeof ORDER_META_CFG !==
                'undefined'
                ? ORDER_META_CFG.PURPOSES
                : null,
              meta.purpose
            );


          const statusLabel =
            getHomeMetaLabel_(
              typeof ORDER_META_CFG !==
                'undefined'
                ? ORDER_META_CFG.STATUSES
                : null,
              meta.status
            );


          const deliverySummary =
            typeof getDeliveryDashboardSummary_ ===
              'function'
              ? getDeliveryDashboardSummary_(
                  config
                )
              : '';


          const deliverySearchText =
            typeof getDeliverySearchText_ ===
              'function'
              ? getDeliverySearchText_(
                  config
                )
              : '';


          calculations.push({
            id:
              sheet.getSheetId(),

            name:
              name,

            type:
              type,

            typeLabel:
              type ===
                RENT_CFG.TYPE_NMC
                ? 'С НМЦ'
                : 'Без НМЦ',

            counterparty:
              counterparty,

            purpose:
              meta.purpose || '',

            purposeLabel:
              purposeLabel,

            status:
              meta.status || '',

            statusLabel:
              statusLabel,

            procedureNumber:
              meta.procedureNumber || '',

            endCustomer:
              meta.endCustomer || '',

            submissionDeadline:
              formatHomeDateTime_(
                meta.submissionDeadline
              ),

            manager:
              meta.manager || '',

            updatedAt:
              meta.updatedAt || '',

            createdAt:
              meta.createdAt || '',

            deliverySummary:
              deliverySummary,

            // Догружаются позже.
            totalVat: null,
            totalProfit: null,
            averageRent: null,

            searchText:
              [
                name,
                counterparty,
                meta.procedureNumber,
                meta.endCustomer,
                meta.requestNumber,
                meta.platform,
                meta.manager,
                meta.comment,
                purposeLabel,
                statusLabel,
                deliverySummary,
                deliverySearchText
              ]
                .filter(Boolean)
                .join(' ')
          });


          return;
        }


        // ==========================================
        // ДОКУМЕНТ
        // ==========================================

        const kind =
          getHomeDocumentKind_(
            name
          );


        if (kind) {
          documents.push({
            id:
              sheet.getSheetId(),

            name:
              name,

            kind:
              kind,

            kindLabel:
              kind === 'KP'
                ? 'КП'
                : (
                    kind === 'TENDER'
                      ? 'Тендер'
                      : 'Счёт'
                  ),

            searchText:
              name
          });
        }
      }
    );


  return {
    calculations:
      calculations,

    documents:
      documents,

    counts: {
      calculations:
        calculations.length,

      nmc:
        calculations.filter(
          item =>
            item.type ===
            RENT_CFG.TYPE_NMC
        ).length,

      noNmc:
        calculations.filter(
          item =>
            item.type ===
            RENT_CFG.TYPE_NO_NMC
        ).length,

      documents:
        documents.length,

      tenders:
        documents.filter(
          item =>
            item.kind ===
            'TENDER'
        ).length,

      invoices:
        documents.filter(
          item =>
            item.kind ===
            'INVOICE'
        ).length
    }
  };
}


/**
 * Фоновая догрузка суммы / ренты / прибыли.
 *
 * HTML вызывает эту функцию небольшими пачками,
 * поэтому ГЛАВНАЯ уже доступна пользователю,
 * пока цифры подгружаются.
 */
function getHomeDashboardMetrics(
  sheetIds
) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const wanted =
    new Set(
      (sheetIds || [])
        .map(
          id =>
            String(id)
        )
    );


  const result = [];


  ss
    .getSheets()
    .forEach(
      sheet => {

        const id =
          String(
            sheet.getSheetId()
          );


        if (
          !wanted.has(id)
        ) {
          return;
        }


        const name =
          String(
            sheet.getName()
          ).trim();


        let type = null;


        if (
          name.startsWith(
            'С НМЦ'
          )
        ) {
          type =
            RENT_CFG.TYPE_NMC;
        }


        if (
          name.startsWith(
            'Без НМЦ'
          )
        ) {
          type =
            RENT_CFG.TYPE_NO_NMC;
        }


        if (!type) {
          return;
        }


        try {
          const layout =
            getLayout_(
              sheet
            );


          const totalRow =
            layout.totalRow;


          const lastColumn =
            type ===
              RENT_CFG.TYPE_NMC
                ? 18
                : 15;


          const rowValues =
            sheet
              .getRange(
                totalRow,
                1,
                1,
                lastColumn
              )
              .getValues()[0];


          let totalVat = null;
          let totalProfit = null;
          let averageRent = null;


          if (
            type ===
            RENT_CFG.TYPE_NMC
          ) {
            // M = 13, P = 16, Q = 17
            totalVat =
              homeFiniteNumber_(
                rowValues[12]
              );

            averageRent =
              homeFiniteNumber_(
                rowValues[15]
              );

            totalProfit =
              homeFiniteNumber_(
                rowValues[16]
              );
          }


          if (
            type ===
            RENT_CFG.TYPE_NO_NMC
          ) {
            // K = 11, M = 13, N = 14
            totalVat =
              homeFiniteNumber_(
                rowValues[10]
              );

            averageRent =
              homeFiniteNumber_(
                rowValues[12]
              );

            totalProfit =
              homeFiniteNumber_(
                rowValues[13]
              );
          }


          result.push({
            id:
              sheet.getSheetId(),

            totalVat:
              totalVat,

            totalProfit:
              totalProfit,

            averageRent:
              averageRent
          });

        } catch (error) {

          result.push({
            id:
              sheet.getSheetId(),

            totalVat: null,
            totalProfit: null,
            averageRent: null
          });
        }
      }
    );


  return result;
}


/**
 * Переход на нужный лист.
 * Возвращаем true, чтобы HTML мог закрыться
 * только после успешного переключения.
 */
function homeDashboardOpenSheet(
  sheetId
) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const target =
    ss
      .getSheets()
      .find(
        sheet =>
          String(
            sheet.getSheetId()
          ) ===
          String(
            sheetId
          )
      );


  if (!target) {
    throw new Error(
      'Лист не найден.'
    );
  }


  ss.setActiveSheet(
    target
  );


  SpreadsheetApp.flush();


  return true;
}


/**
 * Быстрые действия из HTML-главной.
 */
function homeDashboardAction(
  action
) {
  switch (action) {

    case 'newNmc':
      return {
        openSheetId:
          createNmcCalculation()
      };


    case 'newNoNmc':
      return {
        openSheetId:
          createNoNmcCalculation()
      };


    default:
      throw new Error(
        'Неизвестная команда HTML-главной.'
      );
  }
}


function extractHomeCounterpartyFromName_(
  name,
  type
) {
  const prefix =
    type === RENT_CFG.TYPE_NMC
      ? 'С НМЦ — '
      : 'Без НМЦ — ';


  if (
    name.startsWith(
      prefix
    )
  ) {
    return name
      .slice(
        prefix.length
      )
      .trim();
  }


  return name;
}


function homeFiniteNumber_(
  value
) {
  const number =
    Number(value);


  return Number.isFinite(
    number
  )
    ? number
    : null;
}


function getHomeDocumentKind_(
  name
) {
  if (
    name.startsWith(
      'КП —'
    )
  ) {
    return 'KP';
  }


  if (
    name.startsWith(
      'ТЕНДЕР —'
    )
  ) {
    return 'TENDER';
  }


  if (
    name.startsWith(
      'СЧЕТ —'
    ) ||
    name.startsWith(
      'СЧЁТ —'
    )
  ) {
    return 'INVOICE';
  }


  return null;
}


function getHomeMetaLabel_(
  dictionary,
  key
) {
  if (!key) {
    return '';
  }


  if (
    dictionary &&
    dictionary[key]
  ) {
    return dictionary[key];
  }


  return key;
}


function formatHomeDateTime_(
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
