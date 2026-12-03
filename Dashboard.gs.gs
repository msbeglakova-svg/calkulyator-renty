const RENT_HOME_SHEET = 'ГЛАВНАЯ';


// =====================================================
// HTML-ПАНЕЛЬ
// =====================================================

function showRentDashboard() {
  const html =
    HtmlService
      .createHtmlOutputFromFile(
        'Dashboard'
      )
      .setTitle(
        'РЕНТА'
      );


  SpreadsheetApp
    .getUi()
    .showSidebar(
      html
    );
}


// =====================================================
// НАВИГАЦИЯ ДЛЯ HTML
//
// ВАЖНО:
// здесь больше нет старой листовой архитектуры ГЛАВНОЙ.
// ГЛАВНАЯ открывается функцией openHomeSheet()
// из HomeDashboard.gs.
// =====================================================

function getDashboardNavigation() {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const properties =
    PropertiesService
      .getDocumentProperties()
      .getProperties();


  const items =
    ss
      .getSheets()
      .filter(
        sheet => {
          const name =
            String(
              sheet.getName()
            ).trim();


          return (
            name !==
              RENT_HOME_SHEET &&
            !name.startsWith(
              '_ШАБЛОН_'
            )
          );
        }
      )
      .map(
        sheet => {
          const name =
            String(
              sheet.getName()
            ).trim();


          const searchParts = [
            name
          ];


          let category =
            'ДРУГОЕ';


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


          let subtitle = '';


          if (type) {
            category =
              'РАСЧЁТ';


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
              dashboardCounterpartyFromName_(
                name,
                type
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


            [
              counterparty,
              meta.procedureNumber,
              meta.endCustomer,
              meta.requestNumber,
              meta.platform,
              meta.manager,
              meta.comment,
              meta.purpose,
              meta.status,
              deliverySummary,
              deliverySearchText
            ]
              .forEach(
                value => {
                  const text =
                    String(
                      value || ''
                    ).trim();


                  if (text) {
                    searchParts.push(
                      text
                    );
                  }
                }
              );


            const subtitleParts = [];


            if (counterparty) {
              subtitleParts.push(
                counterparty
              );
            }


            if (
              meta.procedureNumber
            ) {
              subtitleParts.push(
                '№ ' +
                meta.procedureNumber
              );
            }


            if (
              meta.endCustomer
            ) {
              subtitleParts.push(
                meta.endCustomer
              );
            }


            if (
              deliverySummary
            ) {
              subtitleParts.push(
                deliverySummary
              );
            }


            subtitle =
              subtitleParts
                .slice(
                  0,
                  4
                )
                .join(
                  ' · '
                );
          }


          if (
            name.startsWith(
              'КП —'
            ) ||
            name.startsWith(
              'ТЕНДЕР —'
            ) ||
            name.startsWith(
              'СЧЕТ —'
            ) ||
            name.startsWith(
              'СЧЁТ —'
            )
          ) {
            category =
              'ДОКУМЕНТ';
          }


          return {
            id:
              sheet.getSheetId(),

            name:
              name,

            category:
              category,

            subtitle:
              subtitle,

            searchText:
              searchParts
                .join(
                  ' '
                )
                .toLowerCase()
          };
        }
      );


  const order = {
    'РАСЧЁТ': 1,
    'ДОКУМЕНТ': 2,
    'ДРУГОЕ': 3
  };


  items.sort(
    (a, b) => {
      const categoryDiff =
        (
          order[
            a.category
          ] ??
          99
        ) -
        (
          order[
            b.category
          ] ??
          99
        );


      if (
        categoryDiff !== 0
      ) {
        return categoryDiff;
      }


      return a.name
        .localeCompare(
          b.name,
          'ru'
        );
    }
  );


  return items;
}


// =====================================================
// ОТКРЫТИЕ ЛИСТА
// =====================================================

function dashboardOpenSheet(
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
    target,
    true
  );


  SpreadsheetApp.flush();


  return true;
}


// =====================================================
// КНОПКИ HTML
// =====================================================

function dashboardAction(
  action
) {
  switch (action) {

    // ==========================================
    // НОВЫЙ РАСЧЁТ
    // ==========================================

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


    // ==========================================
    // ПОЗИЦИИ
    // ==========================================

    case 'add':
      addProductRow();
      break;


    case 'addMultiple':
      addMultipleProductRows();
      break;


    case 'delete':
      deleteProductRow();
      break;


    // ==========================================
    // РЕНТА / НМЦ
    // ==========================================

    case 'rent':
      setTargetRent();
      break;


    case 'orderParameters':
      openOrderParametersDialog();
      break;


    case 'nmcItems':
      setNmcPerItem();
      break;


    case 'nmcTotal':
      setNmcTotal();
      break;


    case 'nmcDistribute':
      distributeActiveTotalNmc();
      break;


    // ==========================================
    // ДОСТАВКА И ЛОГИСТИКА
    // ==========================================

    case 'deliveryManager':
      openDeliveryTermsDialog();
      break;


    case 'noDelivery':
      setDeliveryNone();
      break;


    // Старые action оставлены для совместимости.
    case 'delivery':
      setDeliveryTotal();
      break;


    case 'deliveryTerms':
      openDeliveryTermsDialog();
      break;


    case 'logistics':
      refreshLogisticsEstimate();
      break;


    // ==========================================
    // ДОКУМЕНТЫ
    // ==========================================

    case 'kp':
      createCommercialOffer();
      break;


    case 'tender':
      createTenderOffer();
      break;


    case 'invoice':
      createInvoiceSheet();
      break;


    case 'photos':
      loadPhotosToActiveOffer();
      break;


    case 'corporateTkp':
      createCorporateTkpFromActiveOffer();
      break;


    // ==========================================
    // ЭКСПОРТ
    // ==========================================

    case 'exportCalc':
      saveActiveSheetAsXlsx();
      break;


    case 'exportDocument':
      downloadActiveOfferAsXlsx();
      break;


    case 'exportPdf':
      downloadActiveOfferAsPdf();
      break;


    // ==========================================
    // ПОМОЩЬ
    // ==========================================

    case 'instruction':
      buildInstructionSheet();
      break;


    default:
      throw new Error(
        'Неизвестная команда панели.'
      );
  }


  return {
    success: true
  };
}


// =====================================================
// КОНТРАГЕНТ ИЗ ИМЕНИ ЛИСТА
// =====================================================

function dashboardCounterpartyFromName_(
  name,
  type
) {
  const prefix =
    type ===
    RENT_CFG.TYPE_NMC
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
