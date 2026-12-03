function onOpen() {
  const ui =
    SpreadsheetApp.getUi();


  // ==========================================
  // НОВЫЙ РАСЧЁТ
  // ==========================================

  const newCalculationMenu =
    ui
      .createMenu(
        'Новый расчёт'
      )

      .addItem(
        'С НМЦ',
        'createNmcCalculation'
      )

      .addItem(
        'Без НМЦ',
        'createNoNmcCalculation'
      );


  // ==========================================
  // ПОЗИЦИИ
  // ==========================================

  const positionsMenu =
    ui
      .createMenu(
        'Позиции'
      )

      .addItem(
        '＋ Добавить позицию',
        'addProductRow'
      )

      .addItem(
        '＋ Добавить несколько позиций',
        'addMultipleProductRows'
      )

      .addSeparator()

      .addItem(
        '− Удалить позицию',
        'deleteProductRow'
      );


  // ==========================================
  // НМЦ
  // ==========================================

  const nmcMenu =
    ui
      .createMenu(
        'НМЦ'
      )

      .addItem(
        'НМЦ по позициям',
        'setNmcPerItem'
      )

      .addItem(
        'Задать общую НМЦ лота',
        'setNmcTotal'
      )

      .addItem(
        'Распределить общую НМЦ по товарам',
        'distributeActiveTotalNmc'
      );


  // ==========================================
  // ДОСТАВКА И ЛОГИСТИКА
  // ==========================================

  const deliveryMenu =
    ui
      .createMenu(
        'Доставка и логистика'
      )

      .addItem(
        'Параметры доставки и логистики',
        'openDeliveryTermsDialog'
      )

      .addSeparator()

      .addItem(
        'Отключить доставку',
        'setDeliveryNone'
      );


  // ==========================================
  // ЦЕНЫ
  // ==========================================

  const pricesMenu =
    ui
      .createMenu(
        'Цены'
      )

      .addItem(
        'Рассчитать по прайсу',
        'openPriceByLotDialog'
      )

      .addItem(
        'Скидка на текущий лот',
        'openLotDiscountDialog'
      );


  // ==========================================
  // ДОКУМЕНТЫ
  // ==========================================

  const documentsMenu =
    ui
      .createMenu(
        'Документы'
      )

      .addItem(
        'Сформировать КП',
        'createCommercialOffer'
      )

      .addItem(
        'Сформировать предложение для тендера',
        'createTenderOffer'
      )

      .addItem(
        'Сформировать счёт',
        'createInvoiceSheet'
      )

      .addSeparator()

      .addItem(
        'Подгрузить фото в КП / тендер',
        'loadPhotosToActiveOffer'
      )

      .addSeparator()

      .addItem(
        'Выгрузить КП / тендер в XLSX',
        'downloadActiveOfferAsXlsx'
      )

      .addItem(
        'Выгрузить КП / тендер в PDF',
        'downloadActiveOfferAsPdf'
      )

      .addItem(
        'Сформировать ТКП на фирменном бланке',
        'createCorporateTkpFromActiveOffer'
      );


  // ==========================================
  // ГЛАВНОЕ МЕНЮ РЕНТА
  // ==========================================

  const menu =
    ui
      .createMenu(
        'РЕНТА'
      )

      .addSubMenu(
        newCalculationMenu
      )

      .addSubMenu(
        positionsMenu
      )

      .addSeparator()

      .addItem(
        'Задать целевую ренту',
        'setTargetRent'
      )

      .addItem(
        'Параметры заказа',
        'openOrderParametersDialog'
      )

      .addItem(
        'Справочник шаблонов заказа',
        'openOrderParameterTemplatesSheet'
      )

      .addSubMenu(
        pricesMenu
      )

      .addSubMenu(
        nmcMenu
      )

      .addSubMenu(
        deliveryMenu
      )

      .addSeparator()

      .addSubMenu(
        documentsMenu
      );


  // ==========================================
  // СОХРАНЕНИЕ САМОГО РАСЧЁТА
  // ==========================================

  if (
    typeof saveActiveSheetAsXlsx ===
    'function'
  ) {

    menu
      .addSeparator()

      .addItem(
        'Сохранить расчёт в XLSX',
        'saveActiveSheetAsXlsx'
      );
  }


  // ==========================================
  // МЕНЮ / НАВИГАЦИЯ
  // ==========================================

  ui
    .createMenu(
      'МЕНЮ'
    )

    .addItem(
      '☰ Открыть боковую панель',
      'showRentDashboard'
    )

    .addItem(
      '⌂ Открыть ГЛАВНУЮ',
      'openHomeSheet'
    )

    .addSeparator()

    .addItem(
      'Инструкция',
      'buildInstructionSheet'
    )

    .addToUi();


  // РЕНТА идёт сразу после МЕНЮ.
  menu.addToUi();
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
