function onOpen() {
  const ui = SpreadsheetApp.getUi();

  // Навигация и поиск
  ui.createMenu('ПОИСК')
    .addItem('Найти расчёт или документ', 'showRentDashboard')
    .addItem('Открыть ГЛАВНУЮ', 'openHomeSheet')
    .addSeparator()
    .addItem('Инструкция', 'buildInstructionSheet')
    .addToUi();

  // Создание расчёта и товарные позиции
  ui.createMenu('РАСЧЁТ')
    .addItem('Новый расчёт с НМЦ', 'createNmcCalculation')
    .addItem('Новый расчёт без НМЦ', 'createNoNmcCalculation')
    .addSeparator()
    .addItem('Добавить позицию', 'addProductRow')
    .addItem('Добавить несколько позиций', 'addMultipleProductRows')
    .addItem('Удалить позицию', 'deleteProductRow')
    .addToUi();

  // Параметры заказа и логистика
  ui.createMenu('ЗАКАЗ')
    .addItem('Параметры заказа', 'openOrderParametersDialog')
    .addItem('Параметры доставки и логистики', 'openDeliveryTermsDialog')
    .addItem('Отключить доставку', 'setDeliveryNone')
    .addSeparator()
    .addItem('Справочник шаблонов заказа', 'openOrderParameterTemplatesSheet')
    .addToUi();

  // Ценообразование и НМЦ
  ui.createMenu('РЕНТА')
    .addItem('Задать целевую ренту', 'setTargetRent')
    .addItem('Рассчитать по прайсу', 'openPriceByLotDialog')
    .addItem('Скидка на текущий лот', 'openLotDiscountDialog')
    .addSeparator()
    .addItem('НМЦ по позициям', 'setNmcPerItem')
    .addItem('Задать общую НМЦ лота', 'setNmcTotal')
    .addItem('Распределить общую НМЦ по товарам', 'distributeActiveTotalNmc')
    .addToUi();

  // Документы для клиента
  ui.createMenu('ДОКУМЕНТЫ')
    .addItem('Сформировать КП', 'createCommercialOffer')
    .addItem('Сформировать предложение для тендера', 'createTenderOffer')
    .addItem('Сформировать счёт', 'createInvoiceSheet')
    .addSeparator()
    .addItem('Подгрузить фото в КП / тендер', 'loadPhotosToActiveOffer')
    .addItem('ТКП на фирменном бланке (А / Б)', 'createCorporateTkpFromActiveOffer')
    .addSeparator()
    .addItem('Выгрузить КП / тендер в XLSX', 'downloadActiveOfferAsXlsx')
    .addItem('Выгрузить КП / тендер в PDF', 'downloadActiveOfferAsPdf')
    .addToUi();

  // Экспорт самого расчёта (сохраняем прежнюю проверку наличия функции)
  if (typeof saveActiveSheetAsXlsx === 'function') {
    ui.createMenu('ЭКСПОРТ')
      .addItem('Сохранить расчёт в XLSX', 'saveActiveSheetAsXlsx')
      .addToUi();
  }
}


// =====================================================
// НОВЫЙ РАСЧЁТ С НМЦ
// =====================================================

function createNmcCalculation() {
  return createCalculation_(
    RENT_CFG.TEMPLATE_NMC,
    RENT_CFG.TYPE_NMC
  );
}



// =====================================================
// НОВЫЙ РАСЧЁТ БЕЗ НМЦ
// =====================================================

function createNoNmcCalculation() {
  return createCalculation_(
    RENT_CFG.TEMPLATE_NO_NMC,
    RENT_CFG.TYPE_NO_NMC
  );
}



// =====================================================
// СОЗДАНИЕ РАСЧЁТА
// =====================================================

function createCalculation_(templateName, type) {
  const ss =
    SpreadsheetApp.getActiveSpreadsheet();


  const template =
    ss.getSheetByName(
      templateName
    );


  if (!template) {
    SpreadsheetApp
      .getUi()
      .alert(
        `Не найден лист-шаблон:\n${templateName}`
      );

    return null;
  }


  // =========================
  // ИМЯ НОВОГО ЛИСТА
  // =========================

  const now =
    new Date();


  const date =
    Utilities.formatDate(
      now,
      ss.getSpreadsheetTimeZone(),
      'dd.MM.yyyy HH-mm'
    );


  const baseName =
    type === RENT_CFG.TYPE_NMC
      ? `С НМЦ — ${date}`
      : `Без НМЦ — ${date}`;


  let name =
    baseName;

  let counter =
    2;


  while (
    ss.getSheetByName(
      name
    )
  ) {
    name =
      `${baseName} (${counter})`;

    counter++;
  }


  // =========================
  // ПОЛНАЯ КОПИЯ ШАБЛОНА
  // =========================

  /*
   * ВАЖНО:
   * template.copyTo(ss) уже копирует лист целиком:
   * оформление, размеры строк/столбцов,
   * формулы, объединения и закрепления.
   *
   * Поэтому здесь БОЛЬШЕ НЕТ повторных циклов
   * setColumnWidth() / setRowHeight().
   * Именно они тормозили создание и не давали
   * функции дойти до переключения на новый лист.
   */

  const sheet =
    template.copyTo(
      ss
    );


  sheet.setName(
    name
  );


  sheet.showSheet();


  // =========================
  // КОНФИГУРАЦИЯ РАСЧЁТА
  // =========================

  const config = {
    type: type,

    nmcMode:
      type === RENT_CFG.TYPE_NMC
        ? RENT_CFG.NMC_ITEMS
        : null,

    nmcTotal: 0,

    deliveryMode:
      RENT_CFG.DELIVERY_NONE,

    deliveryTotal: 0,

    orderMeta: {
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
      validUntil: '',
      manager: '',
      source: '',
      status: 'DRAFT',
      comment: '',

      createdAt:
        Utilities.formatDate(
          now,
          ss.getSpreadsheetTimeZone(),
          'dd.MM.yyyy HH:mm'
        ),

      updatedAt: ''
    }
  };


  saveSheetConfig_(
    sheet,
    config
  );


  // =========================
  // ОБНОВЛЯЕМ СЛУЖЕБНЫЕ БЛОКИ
  // =========================

  if (
    typeof updateOrderMetaDisplay_ ===
    'function'
  ) {
    updateOrderMetaDisplay_(
      sheet
    );
  }


  if (
    typeof updateDeliveryTermsDisplay_ ===
    'function'
  ) {
    updateDeliveryTermsDisplay_(
      sheet
    );
  }


  // =========================
  // ПЕРЕХОДИМ НА НОВЫЙ РАСЧЁТ
  // =========================

  // Делаем новый лист активным.
  ss.setActiveSheet(
    sheet,
    true
  );


  // Переносим его первой вкладкой.
  ss.moveActiveSheet(
    1
  );


  // И явно ставим курсор внутрь нового расчёта.
  sheet
    .getRange(
      'B2'
    )
    .activate();


  SpreadsheetApp.flush();


  return sheet.getSheetId();
}
