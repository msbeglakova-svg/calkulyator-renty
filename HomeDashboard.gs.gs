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

            manager: meta.manager || '',
            clientType: meta.clientType || '',
            clientTypeLabel: getHomeMetaLabel_(ORDER_META_CFG.CLIENT_TYPES, meta.clientType),
            source: meta.source || '',
            sourceLabel: getHomeMetaLabel_(ORDER_META_CFG.SOURCES, meta.source),
            requestNumber: meta.requestNumber || '',
            platform: meta.platform || '',
            deadlineKey: homeDateKey_(meta.submissionDeadline),
            createdKey: homeDateKey_(meta.createdAt),
            updatedKey: homeDateKey_(meta.updatedAt),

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
                meta.clientType,
                getHomeMetaLabel_(ORDER_META_CFG.CLIENT_TYPES, meta.clientType),
                getHomeMetaLabel_(ORDER_META_CFG.SOURCES, meta.source),
                meta.tenderAnalytics && meta.tenderAnalytics.deliveryAddress,
                purposeLabel,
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
              ({KP:'КП', TKP:'ТКП', TENDER:'Тендер', INVOICE:'Счёт'})[kind],
            dateKey: homeDocumentDateKey_(name),

            searchText:
              name
          });
        }
      }
    );


  homeAttachDocumentLinks_(calculations, documents, properties);
  const cases = homeAttachCases_(calculations, properties);

  return {
    today: Utilities.formatDate(new Date(), 'Europe/Moscow', 'yyyy-MM-dd'),
    dictionaries: {
      purposes: ORDER_META_CFG.PURPOSES,
      statuses: ORDER_META_CFG.STATUSES,
      clientTypes: ORDER_META_CFG.CLIENT_TYPES,
      sources: ORDER_META_CFG.SOURCES
    },
    cases: cases,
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


          const totalCost = homeFiniteNumber_(rowValues[type === RENT_CFG.TYPE_NMC ? 9 : 7]);
          const totalDelivery = homeFiniteNumber_(rowValues[type === RENT_CFG.TYPE_NMC ? 14 : 11]);
          const totalNmc = type === RENT_CFG.TYPE_NMC ? homeFiniteNumber_(rowValues[13]) : null;
          const totalNet = homeFiniteNumber_(rowValues[type === RENT_CFG.TYPE_NMC ? 10 : 8]);
          if (totalVat === null || totalVat === 0) averageRent = null;
          result.push({
            id: sheet.getSheetId(),
            totalCost, totalDelivery, totalNmc, totalNet,
            metricState: totalVat === null || totalProfit === null || (totalVat !== 0 && averageRent === null) ? 'partial' : 'ready',
            totalVat: totalVat,

            totalProfit:
              totalProfit,

            averageRent:
              averageRent
          });

        } catch (error) {

          result.push({
            id:
              sheet.getSheetId(),

            metricState: 'error',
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


function homeFiniteNumber_(value) {
  // Blank cells and formula errors must not become zero.
  return typeof value === 'number' && Number.isFinite(value) ? value : null;
}

// Parse existing local display dates without inventing timestamps for old sheets.
function homeDateKey_(value) {
  const t = String(value || '').trim();
  let m = t.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2}))?/);
  let y, mo, d, h, min;
  if (m) { [,y,mo,d,h,min] = m; }
  else {
    m = t.match(/^(\d{2})\.(\d{2})\.(\d{4})(?:[ T](\d{2}):(\d{2}))?/);
    if (!m) return '';
    [,d,mo,y,h,min] = m;
  }
  const check = new Date(Date.UTC(+y,+mo-1,+d));
  if (check.getUTCFullYear() !== +y || check.getUTCMonth() !== +mo-1 || check.getUTCDate() !== +d) return '';
  return y+'-'+mo+'-'+d+(h && min ? 'T'+h+':'+min : '');
}
function homeDocumentDateKey_(name) {
  const m = String(name).match(/(\d{2}\.\d{2}\.\d{4})(?:\s*\(\d+\))?$/);
  return m ? homeDateKey_(m[1]) : '';
}

function getHomeDocumentKind_(
  name
) {
  if (name.startsWith('ТКП —')) return 'TKP';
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

// =====================================================
// РЕЕСТР: СТАТУСЫ И ЭКСПОРТ (v3)
// =====================================================
function homeRegistrySheets_(ss, ids, limit) {
  if (!Array.isArray(ids) || !ids.length || ids.length > limit) {
    throw new Error('Выберите от 1 до ' + limit + ' расчётов.');
  }
  const keys = ids.map(String);
  if (new Set(keys).size !== keys.length || keys.some(k => !/^\d+$/.test(k))) {
    throw new Error('Некорректный список расчётов.');
  }
  const map = new Map(ss.getSheets().map(s => [String(s.getSheetId()), s]));
  return keys.map(k => {
    const s = map.get(k);
    if (!s || !/^(?:Без НМЦ|С НМЦ)(?:\s|$)/.test(s.getName()) || !inferSheetType_(s)) {
      throw new Error('Расчёт не найден или недоступен: ' + k + '. Обновите реестр.');
    }
    return s;
  });
}

// Меняем только orderMeta.status и дату изменения; не вызываем расчётные функции.
// Сверяем статус из открытого реестра с текущим, чтобы не затереть чужую правку.
function homeRegistryChangeStatus(items, nextStatus) {
  if (!Object.prototype.hasOwnProperty.call(ORDER_META_CFG.STATUSES, nextStatus)) {
    throw new Error('Неизвестный статус.');
  }
  if (!Array.isArray(items) || items.some(x => !x || typeof x.expected !== 'string')) {
    throw new Error('Некорректный запрос изменения статуса.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('Другой запрос обрабатывается. Повторите попытку.');
  const result = [];
  try {
    const sheets = homeRegistrySheets_(ss, items.map(x => x.id), 25);
    const props = PropertiesService.getDocumentProperties();
    const now = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'dd.MM.yyyy HH:mm');
    sheets.forEach((sheet, i) => {
      const id = sheet.getSheetId();
      try {
        const raw = props.getProperty(sheetConfigKey_(sheet));
        // Повреждённую конфигурацию нельзя заменять значениями по умолчанию.
        const cfg = raw ? JSON.parse(raw) : getSheetConfig_(sheet);
        if (!cfg || typeof cfg !== 'object' || Array.isArray(cfg)) throw new Error('Повреждены настройки расчёта.');
        if (cfg.orderMeta != null && (typeof cfg.orderMeta !== 'object' || Array.isArray(cfg.orderMeta))) throw new Error('Повреждены параметры заказа.');
        const meta = cfg.orderMeta || {};
        const previous = String(meta.status || '');
        if (previous !== items[i].expected) {
          result.push({id, ok:false, conflict:true, status:previous, statusLabel:getHomeMetaLabel_(ORDER_META_CFG.STATUSES, previous), updatedAt:meta.updatedAt||'', updatedKey:homeDateKey_(meta.updatedAt), error:'Статус уже изменён. Проверьте и повторите.'});
          return;
        }
        let journalWarning = '';
        if (previous !== nextStatus) {
          const journal = homeEnsureStatusJournal_(ss);
          cfg.orderMeta = Object.assign({}, meta, {status:nextStatus, updatedAt:now});
          // Не создаём задним числом дату создания старого расчёта.
          saveSheetConfig_(sheet, cfg);
          journalWarning = homeRecordStatusChange_(journal, sheet, previous, nextStatus, 'Реестр', props);
        }
        let warning = journalWarning;
        try { updateOrderMetaStatusDisplay_(sheet, cfg.orderMeta || meta); }
        catch (e) { warning = [warning, 'Статус сохранён, но блок на листе не обновился: ' + e.message].filter(Boolean).join('; '); }
        const updatedAt = previous === nextStatus ? (meta.updatedAt || '') : now;
        result.push({id, ok:true, status:nextStatus, statusLabel:ORDER_META_CFG.STATUSES[nextStatus], updatedAt, updatedKey:homeDateKey_(updatedAt), warning});
      } catch (e) { result.push({id, ok:false, error:String(e.message || e)}); }
    });
    SpreadsheetApp.flush();
    return result;
  } finally { lock.releaseLock(); }
}

function homeRegistrySafeCell_(v) {
  if (v === null || v === undefined) return '';
  // Текст из названий, комментариев и полей не должен стать формулой.
  return typeof v === 'string' && /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
}

function homeRegistryExcelName_(name, used) {
  const base = String(name).replace(/[\\/?*\[\]:]/g, ' ').replace(/^'+|'+$/g, '').trim() || 'Расчёт';
  let candidate = base.slice(0,31).replace(/'+$/g, '') || 'Расчёт', n = 2;
  while (used.has(candidate.toLowerCase())) {
    const tail = ' (' + n++ + ')';
    candidate = base.slice(0,31-tail.length)+tail;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function homeRegistryWriteXlsx_(source, title, populate) {
  let temp = null;
  try {
    temp = SpreadsheetApp.create('TEMP_' + title + '_' + Utilities.getUuid());
    temp.setSpreadsheetLocale(source.getSpreadsheetLocale());
    temp.setSpreadsheetTimeZone(source.getSpreadsheetTimeZone());
    populate(temp);
    SpreadsheetApp.flush();
    const response = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + temp.getId() + '/export?format=xlsx', {
      headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()}, muteHttpExceptions:true
    });
    if (response.getResponseCode() !== 200) throw new Error('Экспорт Excel не выполнен (HTTP '+response.getResponseCode()+').');
    const blob = response.getBlob();
    const bytes = blob.getBytes();
    if (bytes.length < 4 || bytes[0] !== 80 || bytes[1] !== 75) throw new Error('Google не вернул файл XLSX.');
    blob.setName(title+'.xlsx');
    const parents = DriveApp.getFileById(source.getId()).getParents();
    const file = parents.hasNext() ? parents.next().createFile(blob) : DriveApp.createFile(blob);
    return {name:file.getName(), url:file.getUrl(), downloadUrl:file.getDownloadUrl()};
  } finally {
    if (temp) { try { DriveApp.getFileById(temp.getId()).setTrashed(true); } catch (e) { console.warn('Не удалена временная таблица: '+temp.getId()); } }
  }
}

function homeRegistryExportCalculations(ids) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = homeRegistrySheets_(ss, ids, 20);
  // В текущих шаблонах формулы локальные. Не экспортируем молча сломанные внешние ссылки.
  sheets.forEach(sheet => {
    const formulas = sheet.getDataRange().getFormulas();
    if (formulas.some(row => row.some(f => f && (/!/.test(f.replace(/"(?:[^"]|"")*"/g,'')) || /\b(?:INDIRECT|IMPORTRANGE)\s*\(/i.test(f))))) {
      throw new Error('В расчёте «'+sheet.getName()+'» есть формулы с явными ссылками на листы или внешние данные. Проверьте формулы: массовый экспорт остановлен, чтобы не потерять зависимости.');
    }
  });
  const stamp = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH-mm-ss');
  return homeRegistryWriteXlsx_(ss, 'Расчёты ренты — '+stamp, temp => {
    const placeholder = temp.getSheets()[0];
    const used = new Set([placeholder.getName().toLowerCase()]);
    sheets.forEach(source => {
      const copy = source.copyTo(temp);
      copy.setName(homeRegistryExcelName_(source.getName(), used));
      copy.showSheet();
      // Выпадающие списки исходной номенклатуры не переносятся в отдельную книгу.
      // Значения, формулы, размеры, объединения и оформление остаются.
      copy.getDataRange().clearDataValidations();
    });
    temp.deleteSheet(placeholder);
  });
}

function homeRegistryExportList(ids) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = homeRegistrySheets_(ss, ids, 250);
  const keys = sheets.map(s=>s.getSheetId());
  const meta = new Map(getHomeDashboardData().calculations.map(r=>[String(r.id),r]));
  // Финансовые показатели читаем с исходных листов при выгрузке, не из кэша браузера.
  const metrics = new Map(getHomeDashboardMetrics(keys).map(r=>[String(r.id),r]));
  const stamp = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH-mm-ss');
  const fields = [
    ['id','ID расчёта'],['counterparty','Контрагент'],['name','Лист расчёта'],['typeLabel','Тип расчёта'],['createdAt','Дата создания'],['updatedAt','Изменение параметров'],['purposeLabel','Назначение'],['statusLabel','Статус'],['manager','Менеджер'],['clientTypeLabel','Тип клиента'],['endCustomer','Конечный заказчик'],['procedureNumber','№ закупки'],['requestNumber','№ заявки'],['platform','ЭТП'],['sourceLabel','Источник'],['submissionDeadline','Окончание подачи'],['totalNet','Лот без НДС, ₽'],['totalVat','Лот с НДС, ₽'],['totalCost','Себестоимость с НДС, ₽'],['totalDelivery','Транспорт, ₽'],['totalProfit','Расчётная прибыль, ₽'],['averageRent','Рента'],['deliveryRatio','Логистика / лот'],['totalNmc','НМЦ с НДС, ₽'],['deliverySummary','Условия доставки'],['metricLabel','Качество данных'],['link','Ссылка на расчёт'],['caseId','ID закупки / сделки'],['caseName','Закупка / сделка'],['caseRole','Роль варианта']
  ];
  const values = keys.map(id => {
    const r = Object.assign({}, meta.get(String(id)), metrics.get(String(id)));
    if (!r.name) throw new Error('Расчёт изменился. Обновите реестр.');
    r.deliveryRatio = typeof r.totalDelivery==='number' && typeof r.totalVat==='number' && r.totalVat!==0 ? r.totalDelivery/r.totalVat : null;
    r.metricLabel = ({ready:'Загружено',partial:'Неполные данные',error:'Ошибка чтения'})[r.metricState] || 'Нет данных';
    r.link = ss.getUrl().split('#')[0]+'#gid='+id;
    return fields.map(([k])=>homeRegistrySafeCell_(r[k]));
  });
  return homeRegistryWriteXlsx_(ss, 'Реестр расчётов — '+stamp, temp => {
    const sh = temp.getSheets()[0]; sh.setName('Реестр расчётов');
    if (sh.getMaxColumns()<fields.length) sh.insertColumnsAfter(sh.getMaxColumns(), fields.length-sh.getMaxColumns());
    sh.getRange(1,1,1,fields.length).setValues([fields.map(f=>f[1])]).setFontWeight('bold').setBackground('#244a73').setFontColor('#ffffff').setWrap(true);
    sh.getRange(2,1,values.length,fields.length).setValues(values).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('top');
    sh.getRange(2,17,values.length,5).setNumberFormat('#,##0.00');
    sh.getRange(2,22,values.length,2).setNumberFormat('0.00%');
    sh.getRange(2,24,values.length,1).setNumberFormat('#,##0.00');
    sh.setFrozenRows(1); sh.setRowHeight(1,42);
    sh.setColumnWidths(1,fields.length,140); sh.setColumnWidth(2,260); sh.setColumnWidth(3,330); sh.setColumnWidth(25,380); sh.setColumnWidth(27,340); sh.setColumnWidth(28,260); sh.setColumnWidth(29,280); sh.setColumnWidth(30,180);
    sh.getRange(1,1,values.length+1,fields.length).createFilter();
  });
}

// Связи хранятся во внутренних свойствах книги, не в клиентских файлах.
// Для исторических документов допускается только явная привязка пользователем.
function homeLinkJson_(properties, key) {
  try { const x=JSON.parse(properties[key] || 'null'); return x && typeof x==='object' && !Array.isArray(x)?x:null; }
  catch(e) { return null; }
}
function homeLinkSheetId_(v) {
  return v != null && /^\d+$/.test(String(v)) && Number.isSafeInteger(Number(v)) ? String(Number(v)) : '';
}
function homeLinkFileId_(v) { return typeof v==='string' && /^[A-Za-z0-9_-]{10,}$/.test(v); }
function homeDocumentSource_(properties, sheetId) {
  const manual=homeLinkJson_(properties,'HOME_DOC_LINK_'+sheetId);
  const terms=homeLinkJson_(properties,'DOC_PUBLIC_TERMS_'+sheetId);
  const auto=homeLinkSheetId_(terms && terms.sourceCalculationId);
  const assigned=homeLinkSheetId_(manual && manual.calculationId);
  return {id:assigned||auto, method:assigned?'manual':auto?'auto':''};
}
function homeRegisterCorporateTkp_(offerSheet, docId, pdfId, name, number, mode, now) {
  if (!homeLinkFileId_(docId)||!homeLinkFileId_(pdfId)) throw new Error('Некорректный ID файла ТКП.');
  const props=PropertiesService.getDocumentProperties();
  const offerId=String(offerSheet.getSheetId());
  const source=homeDocumentSource_(props.getProperties(),offerId);
  const record={offerId,calculationId:source.id,docId,pdfId,name:String(name),number:String(number),format:mode,dateKey:Utilities.formatDate(now,'Europe/Moscow','yyyy-MM-dd')};
  props.setProperty('HOME_TKP_FILE_'+docId,JSON.stringify(record));
}
function homeAttachDocumentLinks_(calculations, documents, properties) {
  const calcs=new Map(calculations.map(r=>[String(r.id),r]));
  const sheets=new Map(documents.map(r=>[String(r.id),r]));
  for(const key of Object.keys(properties)) {
    if(!key.startsWith('HOME_TKP_FILE_')) continue;
    const r=homeLinkJson_(properties,key);
    if(!r||!homeLinkFileId_(r.docId)||!homeLinkFileId_(r.pdfId)||key!=='HOME_TKP_FILE_'+r.docId)continue;
    documents.push({id:'tkp:'+r.docId,name:String(r.name||'ТКП'),kind:'TKP',kindLabel:'ТКП',dateKey:String(r.dateKey||''),searchText:String(r.name||''),external:true,offerId:homeLinkSheetId_(r.offerId),storedCalculationId:homeLinkSheetId_(r.calculationId),number:String(r.number||''),format:r.format==='A'?'А':r.format==='B'?'Б':'',docUrl:'https://docs.google.com/document/d/'+r.docId+'/edit',pdfUrl:'https://drive.google.com/file/d/'+r.pdfId+'/view'});
  }
  calculations.forEach(r=>r.documentCount=0);
  for(const d of documents){
    const src=d.external?homeDocumentSource_(properties,d.offerId):homeDocumentSource_(properties,String(d.id));
    const id=src.id||d.storedCalculationId||'';
    const calc=calcs.get(id);
    d.calculationId=id;
    d.linkState=calc?'linked':id?'missing':'unlinked';
    d.sourceLabel=calc?calc.name:id?'Расчёт недоступен':'Не привязан';
    d.linkMethod=src.method|| (id?'auto':'');
    // ТКП наследует связь КП. Не допускаем независимой противоречивой привязки.
    d.canLink=!id && (!d.external || sheets.has(d.offerId));
    d.linkTargetId=d.external?d.offerId:String(d.id);
    d.offerName=d.external&&sheets.has(d.offerId)?sheets.get(d.offerId).name:'';
    d.searchText=[d.searchText,d.number,d.format,d.sourceLabel,d.offerName,calc&&calc.procedureNumber,calc&&calc.requestNumber,calc&&calc.endCustomer].filter(Boolean).join(' ');
    if(calc)calc.documentCount++;
  }
}
function homeRegistryLinkDocument(documentId, calculationId) {
  const docKey=homeLinkSheetId_(documentId),calcKey=homeLinkSheetId_(calculationId);
  if(!docKey||!calcKey)throw new Error('Некорректная связь.');
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const lock=LockService.getDocumentLock();
  if(!lock.tryLock(10000))throw new Error('Другой запрос обрабатывается. Повторите попытку.');
  try {
    const calc=homeRegistrySheets_(ss,[calcKey],1)[0];
    const doc=ss.getSheets().find(s=>String(s.getSheetId())===docKey);
    if(!doc||!getHomeDocumentKind_(doc.getName()))throw new Error('Лист документа не найден.');
    const props=PropertiesService.getDocumentProperties();
    const existing=homeDocumentSource_(props.getProperties(),docKey);
    if(existing.id && existing.id!==calcKey)throw new Error('Документ уже привязан. Обновите реестр.');
    if(!existing.id)props.setProperty('HOME_DOC_LINK_'+docKey,JSON.stringify({calculationId:String(calc.getSheetId()),linkedAt:new Date().toISOString()}));
    return true;
  } finally {lock.releaseLock();}
}


// Группы вариантов: отдельные записи, независимые от конфигурации ренты.
// Один расчёт может относиться только к одной группе. Никаких автосвязей по названию.
const HOME_CASE_PREFIX = 'HOME_CASE_';
const HOME_STATUS_JOURNAL = '_ЖУРНАЛ_СТАТУСОВ';
const HOME_STATUS_HEADERS = ['Дата и время (МСК)', 'ID события', 'ID расчёта', 'Расчёт на момент изменения', 'Предыдущий статус', 'Новый статус', 'Источник', 'Пользователь', 'ID закупки / сделки', 'Закупка / сделка'];

function homeReadCases_(properties, strict) {
  const cases = [], membership = new Map();
  for (const key of Object.keys(properties).filter(k => k.startsWith(HOME_CASE_PREFIX)).sort()) {
    const r = homeLinkJson_(properties, key);
    const valid = r && r.id === key.slice(HOME_CASE_PREFIX.length) && /^[a-zA-Z0-9-]+$/.test(r.id) && typeof r.name === 'string' && r.name.trim() && Array.isArray(r.members) && r.members.length > 0 && r.members.length <= 100 && r.members.every(x => typeof x === 'string' && homeLinkSheetId_(x) === x) && new Set(r.members).size === r.members.length && (!r.primaryId || r.members.includes(r.primaryId));
    if (!valid || r.members.some(id => membership.has(id))) {
      if (strict) throw new Error('Обнаружена некорректная запись группы. Изменения не сохранены.');
      continue;
    }
    cases.push(r);
    r.members.forEach(id => membership.set(id, r));
  }
  return {cases, membership};
}

function homeAttachCases_(calculations, properties) {
  const index = homeReadCases_(properties, false);
  const available = new Set(calculations.map(r => String(r.id)));
  for (const r of calculations) {
    const group = index.membership.get(String(r.id));
    r.caseId = group ? group.id : '';
    r.caseName = group ? group.name : '';
    r.caseRole = !group ? 'Не объединён' : group.primaryId === String(r.id) ? 'Основной' : available.has(group.primaryId) ? 'Альтернативный' : 'Основной не выбран';
    if (group) r.searchText = [r.searchText, group.name, group.id].join(' ');
  }
  return index.cases.map(g => ({id:g.id,name:g.name,primaryId:available.has(g.primaryId)?g.primaryId:'',memberIds:g.members.filter(id=>available.has(id)),missingCount:g.members.filter(id=>!available.has(id)).length,revision:g.revision||''}));
}

function homeRegistryUpdateCase(request) {
  if (!request || !['create','attach','detach','primary','rename'].includes(request.action)) throw new Error('Неизвестное действие.');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) throw new Error('Другой запрос обрабатывается. Повторите попытку.');
  try {
    const props = PropertiesService.getDocumentProperties();
    const index = homeReadCases_(props.getProperties(), true);
    const action = request.action;
    const ids = homeRegistrySheets_(ss, request.ids, 100).map(s => String(s.getSheetId()));
    const name = String(request.name || '').trim();
    if (['create','rename'].includes(action) && (!name || name.length > 120 || /[\r\n]/.test(name))) throw new Error('Укажите название закупки или сделки (до 120 символов, одна строка).');
    if (!request.expected || ids.some(id => !Object.prototype.hasOwnProperty.call(request.expected,id) || request.expected[id] !== (index.membership.get(id)?.id || ''))) throw new Error('Связь уже изменилась. Обновите реестр.');
    let group;
    if (action === 'create') {
      if (ids.some(id => index.membership.has(id))) throw new Error('Выберите только расчёты без группы.');
      const primaryId = String(request.primaryId || '');
      if (primaryId && !ids.includes(primaryId)) throw new Error('Основной вариант должен входить в группу.');
      group = {id:Utilities.getUuid(), name, members:ids, primaryId};
    } else {
      group = index.cases.find(g => g.id === request.caseId);
      if (!group || (group.revision||'') !== request.revision) throw new Error('Группа уже изменилась. Обновите реестр.');
      if (action === 'attach') {
        if (ids.some(id => index.membership.has(id))) throw new Error('Добавлять можно только расчёты без группы.');
        if (group.members.length + ids.length > 100) throw new Error('В группе может быть до 100 вариантов.');
        group.members = [...group.members, ...ids];
      } else {
        if (ids.some(id => index.membership.get(id)?.id !== group.id)) throw new Error('Выбранные расчёты должны относиться к одной группе.');
        if (action === 'detach') {
          group.members = group.members.filter(id => !ids.includes(id));
          if (ids.includes(group.primaryId)) group.primaryId = '';
        } else if (action === 'primary') {
          if (ids.length !== 1) throw new Error('Выберите один основной расчёт.');
          group.primaryId = ids[0];
        } else group.name = name;
      }
    }
    // Один атомарный ключ на группу: нет нескольких независимых записей для её участников.
    if (!group.members.length) props.deleteProperty(HOME_CASE_PREFIX + group.id);
    else {
      group.revision = Utilities.getUuid();
      group.updatedAt = new Date().toISOString();
      props.setProperty(HOME_CASE_PREFIX + group.id, JSON.stringify(group));
    }
    return {ok:true,caseId:group.id};
  } finally { lock.releaseLock(); }
}

// Журнал создаётся только при первом изменении статуса. Не включается в реестр.
function homeEnsureStatusJournal_(ss) {
  let sh = ss.getSheetByName(HOME_STATUS_JOURNAL);
  if (!sh) {
    const active = ss.getActiveSheet();
    sh = ss.insertSheet(HOME_STATUS_JOURNAL);
    sh.getRange(1,1,1,HOME_STATUS_HEADERS.length).setValues([HOME_STATUS_HEADERS]).setFontWeight('bold').setBackground('#244a73').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    if (active) ss.setActiveSheet(active);
    sh.hideSheet();
  } else {
    const header = sh.getRange(1,1,1,HOME_STATUS_HEADERS.length).getValues()[0];
    if (HOME_STATUS_HEADERS.some((h,i) => h !== header[i])) throw new Error('Структура журнала статусов изменена. Статус не сохранён.');
  }
  return sh;
}

// Вызывается после успешного сохранения конфигурации, под блокировкой документа.
// При сбое журнала не выдаём уже сохранённое изменение за несохранённое.
function homeRecordStatusChange_(journal, sheet, previous, next, source, props) {
  if (previous === next) return '';
  try {
    let actor = '';
    try { actor = Session.getActiveUser().getEmail() || ''; } catch (e) {}
    const group = homeReadCases_(props.getProperties(), false).membership.get(String(sheet.getSheetId()));
    const row = [Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH:mm:ss'), Utilities.getUuid(), String(sheet.getSheetId()), sheet.getName(), previous, next, source, actor, group ? group.id : '', group ? group.name : ''];
    const target = journal.getLastRow()+1;
    if (target > journal.getMaxRows()) journal.insertRowsAfter(journal.getMaxRows(),100);
    journal.getRange(target,1,1,row.length).setNumberFormat('@').setValues([row.map(homeRegistrySafeCell_)]);
    SpreadsheetApp.flush();
    return '';
  } catch (e) {
    console.warn('Статус сохранён, журнал не обновлён: '+ e.message);
    return 'Статус сохранён, но запись в журнале не создана: ' + e.message;
  }
}

function homeRegistryStatusHistory(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = homeRegistrySheets_(ss,[id],1)[0];
  const sh = ss.getSheetByName(HOME_STATUS_JOURNAL);
  if (!sh || sh.getLastRow() < 2) return {entries:[],total:0};
  const values = sh.getRange(2,1,sh.getLastRow()-1,HOME_STATUS_HEADERS.length).getDisplayValues();
  const rows = values.filter(r => String(r[2]) === String(sheet.getSheetId())).reverse();
  const label = v => ORDER_META_CFG.STATUSES[v] || v || 'Не указан';
  return {total:rows.length,entries:rows.slice(0,100).map(r=>({time:r[0],previous:label(r[4]),next:label(r[5]),source:r[6],actor:r[7],caseName:r[9]}))};
}
// Аналитика v6: одинаковая модель в браузере и на сервере.
function homeAnalyticsNumber_(x) { return typeof x === 'number' && Number.isFinite(x); }
function homeAnalyticsText_(x) { return String(x == null ? '' : x).trim(); }
function homeAnalyticsNorm_(x) { return homeAnalyticsText_(x).toLowerCase().replace(/ё/g,'е').replace(/[«»"']/g,'').replace(/\s+/g,' '); }
function homeAnalyticsCriteria_(input) {
  const c = input || {}, out = {};
  for (const k of ['q','from','to','purpose','status','manager','clientType','typeLabel','source']) out[k] = homeAnalyticsText_(c[k]);
  out.scope = c.scope === 'all' ? 'all' : 'primary';
  out.dateMode = c.dateMode === 'missing' ? 'missing' : 'range';
  for (const k of ['min','max','rentMin','rentMax']) {
    out[k] = c[k] === null || c[k] === undefined || c[k] === '' ? null : c[k];
    if (out[k] !== null && !homeAnalyticsNumber_(out[k])) throw new Error('Проверьте числовые границы.');
  }
  for (const k of ['from','to']) if (out[k] && !/^\d{4}-\d{2}-\d{2}$/.test(out[k])) throw new Error('Некорректная дата.');
  if ((out.from && out.to && out.from > out.to) || (out.min !== null && out.max !== null && out.min > out.max) || (out.rentMin !== null && out.rentMax !== null && out.rentMin > out.rentMax)) throw new Error('Граница «от» больше границы «до».');
  return out;
}
function homeAnalyticsMetaMatch_(r,c) {
  if (!homeAnalyticsNorm_(c.q).split(' ').filter(Boolean).every(t=>homeAnalyticsNorm_([r.searchText,r.counterparty,r.name,r.procedureNumber,r.caseName].join(' ')).includes(t))) return false;
  for (const k of ['purpose','status','manager','clientType','typeLabel','source']) if (c[k] && (c[k] === '__EMPTY__' ? homeAnalyticsText_(r[k]) !== '' : homeAnalyticsText_(r[k]) !== c[k])) return false;
  const d = homeAnalyticsText_(r.createdKey).slice(0,10);
  if (c.dateMode === 'missing') return !d;
  return !(c.from && (!d || d < c.from) || c.to && (!d || d > c.to));
}
function homeAnalyticsRole_(r) {
  if (!r.caseId) return 'standalone';
  if (r.caseRole === 'Основной') return 'primary';
  if (r.caseRole === 'Альтернативный') return 'alternative';
  return 'unresolved';
}
function homeAnalyticsFinancialMatch_(r,c) {
  const inside = (v,min,max)=> (min===null && max===null) || (homeAnalyticsNumber_(v) && (min===null || v>=min) && (max===null || v<=max));
  return inside(r.totalVat,c.min,c.max) && inside(homeAnalyticsNumber_(r.averageRent)?Number((r.averageRent*100).toFixed(2)):null,c.rentMin,c.rentMax);
}
function homeAnalyticsPrepare_(records, criteria) {
  const c = homeAnalyticsCriteria_(criteria), rows=[], excluded=[];
  const financialFilter = [c.min,c.max,c.rentMin,c.rentMax].some(x=>x!==null);
  let pending=0, matched=0, unknownFinancial=0;
  for (const r of records) {
    if (!homeAnalyticsMetaMatch_(r,c)) continue;
    matched++;
    const role=homeAnalyticsRole_(r);
    if (c.scope==='primary' && (role==='alternative'||role==='unresolved')) {excluded.push({row:r,reason:role==='alternative'?'Альтернативный вариант':'Основной вариант не выбран'});continue;}
    if (['pending','loading'].includes(r.metricState)) pending++;
    if (!homeAnalyticsFinancialMatch_(r,c)) {
      if (financialFilter && ((c.min!==null||c.max!==null)&&!homeAnalyticsNumber_(r.totalVat)||(c.rentMin!==null||c.rentMax!==null)&&!homeAnalyticsNumber_(r.averageRent))) unknownFinancial++;
      excluded.push({row:r,reason:'Финансовый фильтр'});continue;
    }
    rows.push(r);
  }
  return {criteria:c,rows,excluded,matched,pending,unknownFinancial};
}
function homeAnalyticsStats_(rows) {
  const s={count:rows.length,standalone:0,primary:0,alternative:0,unresolved:0,lot:0,lotCount:0,net:0,netCount:0,profit:0,profitCount:0,pairedLot:0,pairedProfit:0,pairedCount:0,cost:0,costCount:0,delivery:0,deliveryCount:0,deliveryLot:0,deliveryPaired:0,deliveryPairCount:0,nmc:0,nmcLot:0,nmcCount:0,lossCount:0,won:0,lost:0,cancelled:0,tenders:0,tenderOpen:0,tenderUnknown:0,active:0,unknownDate:0,unknownStatus:0,unknownManager:0,unknownPurpose:0,errors:0,partial:0,zeroLot:0};
  const n=homeAnalyticsNumber_;
  for(const r of rows) {
    s[homeAnalyticsRole_(r)]++;
    if (!r.createdKey) s.unknownDate++;
    if (!r.manager) s.unknownManager++;
    if (!r.purpose) s.unknownPurpose++;
    if (!r.status) s.unknownStatus++;
    if (r.metricState==='error') s.errors++;
    if (r.metricState==='partial') s.partial++;
    if (n(r.totalVat) && r.totalVat===0) s.zeroLot++;
    for (const [field,key] of [['totalVat','lot'],['totalNet','net'],['totalProfit','profit'],['totalCost','cost'],['totalDelivery','delivery']]) if(n(r[field])) {s[key]+=r[field];s[key+'Count']++;}
    if(n(r.totalVat)&&r.totalVat>0&&n(r.totalProfit)) {s.pairedLot+=r.totalVat;s.pairedProfit+=r.totalProfit;s.pairedCount++;if(r.totalProfit<0)s.lossCount++;}
    if(n(r.totalVat)&&r.totalVat>0&&n(r.totalDelivery)){s.deliveryLot+=r.totalVat;s.deliveryPaired+=r.totalDelivery;s.deliveryPairCount++;}
    if(n(r.totalNmc)&&r.totalNmc>0&&n(r.totalVat)&&r.totalVat>0){s.nmc+=r.totalNmc;s.nmcLot+=r.totalVat;s.nmcCount++;}
    if(['DRAFT','CALCULATED','SENT','PARTICIPATING'].includes(r.status))s.active++;
    if(r.purpose==='TENDER') {s.tenders++;if(r.status==='WON')s.won++;else if(r.status==='LOST')s.lost++;else if(r.status==='CANCELLED')s.cancelled++;else if(['DRAFT','CALCULATED','SENT','PARTICIPATING'].includes(r.status))s.tenderOpen++;else s.tenderUnknown++;}
  }
  for (const k of ['lot','net','profit','cost','delivery']) if(!s[k+'Count'])s[k]=null;
  s.rent=s.pairedCount?s.pairedProfit/s.pairedLot:null;
  s.deliveryRatio=s.deliveryPairCount?s.deliveryPaired/s.deliveryLot:null;
  s.nmcRatio=s.nmcCount?1-s.nmcLot/s.nmc:null;
  s.winRate=s.won+s.lost?s.won/(s.won+s.lost):null;
  return s;
}
function homeAnalyticsDimensions_() {
  return [['month','Месяц создания'],['counterparty','Контрагент'],['manager','Менеджер'],['purposeLabel','Назначение'],['statusLabel','Статус'],['clientTypeLabel','Тип клиента'],['sourceLabel','Источник'],['typeLabel','Тип расчёта'],['platform','ЭТП']];
}
function homeAnalyticsBreakdown_(rows,key) {
  const buckets=new Map();
  for(const r of rows){const label=homeAnalyticsText_(key==='month'?homeAnalyticsText_(r.createdKey).slice(0,7):r[key])||'Не указано';const normalized=label.toLowerCase();if(!buckets.has(normalized))buckets.set(normalized,{label,rows:[]});buckets.get(normalized).rows.push(r);}
  const result=[...buckets.values()].map(g=>({label:g.label,...homeAnalyticsStats_(g.rows)}));
  return result.sort(key==='month'?(a,b)=>a.label==='Не указано'?1:b.label==='Не указано'?-1:a.label.localeCompare(b.label):(a,b)=>(b.lot??-Infinity)-(a.lot??-Infinity)||b.count-a.count||a.label.localeCompare(b.label,'ru'));
}

// Экспорт аналитики использует актуальные данные и ту же модель, что HTML.
function homeAnalyticsExport(criteria, expectedIds) {
  const c=homeAnalyticsCriteria_(criteria);
  if(!Array.isArray(expectedIds)||expectedIds.length>250||new Set(expectedIds.map(String)).size!==expectedIds.length)throw new Error('Некорректный список аналитики.');
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  // При повреждённых группах не выпускаем отчёт с двойным учётом.
  homeReadCases_(PropertiesService.getDocumentProperties().getProperties(),true);
  const d=getHomeDashboardData();
  const candidates=d.calculations.filter(r=>homeAnalyticsMetaMatch_(r,c));
  if(candidates.length>250)throw new Error('Для выгрузки сузьте период или другие фильтры: до 250 исходных расчётов.');
  const metricIds=candidates.filter(r=>c.scope==='all'||!['alternative','unresolved'].includes(homeAnalyticsRole_(r))).map(r=>r.id);
  const m=new Map(getHomeDashboardMetrics(metricIds).map(r=>[String(r.id),r]));
  const records=candidates.map(r=>Object.assign({},r,m.get(String(r.id))||{metricState:'error'}));
  const report=homeAnalyticsPrepare_(records,c);
  const actual=report.rows.map(r=>String(r.id)).sort().join(',');
  if(actual!==expectedIds.map(String).sort().join(','))throw new Error('Состав выборки изменился. Обновите главную и повторите выгрузку.');
  const s=homeAnalyticsStats_(report.rows), stamp=Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH-mm-ss');
  const summary=[['Показатель','Значение','Основание / комментарий'],['Расчётов в выборке',s.count,'Не количество продаж'],['Лот с НДС, ₽',s.lot,s.lotCount+' из '+s.count+' с числовым значением'],['Лот без НДС, ₽',s.net,s.netCount+' из '+s.count],['Расчётная прибыль, ₽',s.profit,s.profitCount+' из '+s.count],['Взвешенная рента',s.rent,s.pairedCount+' расчётов с положительным лотом и известной прибылью'],['Себестоимость с НДС, ₽',s.cost,s.costCount+' из '+s.count],['Транспорт, ₽',s.delivery,s.deliveryCount+' из '+s.count],['Логистика / лот',s.deliveryRatio,s.deliveryPairCount+' расчётов с известным транспортом и положительным лотом'],['Снижение от НМЦ',s.nmcRatio,s.nmcCount+' расчётов с положительной НМЦ и лотом'],['Убыточные расчёты',s.lossCount,'Прибыль < 0 при положительном лоте'],['Тендерные расчёты',s.tenders,'Назначение «Тендер»'],['Выигран',s.won,'Текущий статус'],['Проигран',s.lost,'Текущий статус'],['Отменён',s.cancelled,'Не входит в процент побед'],['В работе',s.tenderOpen,'Черновик, рассчитан, отправлен, участвуем'],['Неизвестный статус тендера',s.tenderUnknown,''],['Доля побед',s.winRate,'Выигран / (Выигран + Проигран)'],['Основные варианты',s.primary,''],['Не объединены',s.standalone,'Могут относиться к одной закупке'],['Альтернативные в выборке',s.alternative,''],['Без основного в выборке',s.unresolved,''],['Исключено альтернативных',report.excluded.filter(x=>x.reason==='Альтернативный вариант').length,''],['Исключено без основного',report.excluded.filter(x=>x.reason==='Основной вариант не выбран').length,''],['Без даты создания',s.unknownDate,''],['Без менеджера',s.unknownManager,''],['Без назначения',s.unknownPurpose,''],['Без статуса',s.unknownStatus,''],['Неполные финансовые данные',s.partial,''],['Ошибки чтения',s.errors,''],['Нулевой лот',s.zeroLot,'Не участвует во взвешенной ренте'],['Неизвестно для финансового фильтра',report.unknownFinancial,'Исключено'],['Режим учёта',c.scope==='primary'?'Основные + не объединённые':'Все варианты','Все варианты могут дублировать закупки'],['Дата выгрузки (МСК)',stamp,'Финансовые показатели перечитаны'],['Период создания',c.dateMode==='missing'?'Дата неизвестна':(c.from||'без начала')+' — '+(c.to||'без конца'),'При ограничении периода неизвестные даты исключены']];
  for(const [k,label] of [['q','Поиск'],['purpose','Назначение'],['status','Статус'],['manager','Менеджер'],['clientType','Тип клиента'],['typeLabel','Тип расчёта'],['source','Источник'],['min','Лот от'],['max','Лот до'],['rentMin','Рента от, %'],['rentMax','Рента до, %']]){const dict={purpose:d.dictionaries.purposes,status:d.dictionaries.statuses,clientType:d.dictionaries.clientTypes,source:d.dictionaries.sources}[k];const v=c[k];summary.push([label,v==='__EMPTY__'?'Не указано':((dict&&dict[v])||(v??'')),'']);}
  const fields=[['id','ID'],['counterparty','Контрагент'],['name','Лист расчёта'],['createdKey','Дата создания'],['purposeLabel','Назначение'],['statusLabel','Статус'],['manager','Менеджер'],['clientTypeLabel','Тип клиента'],['sourceLabel','Источник'],['typeLabel','Тип расчёта'],['endCustomer','Конечный заказчик'],['procedureNumber','№ закупки'],['platform','ЭТП'],['caseId','ID группы'],['caseName','Группа'],['caseRole','Роль'],['totalNet','Лот без НДС, ₽'],['totalVat','Лот с НДС, ₽'],['totalCost','Себестоимость с НДС, ₽'],['totalDelivery','Транспорт, ₽'],['totalProfit','Прибыль, ₽'],['averageRent','Рента'],['totalNmc','НМЦ с НДС, ₽'],['metricState','Качество данных'],['link','Ссылка']];
  const details=report.rows.map(r=>fields.map(([k])=>k==='link'?ss.getUrl().split('#')[0]+'#gid='+r.id:k==='metricState'?({ready:'Загружено',partial:'Неполные данные',error:'Ошибка чтения'}[r[k]]||'Нет данных'):r[k]));
  const breakdownFields=['label','count','lot','lotCount','profit','profitCount','rent','pairedCount','delivery','deliveryRatio','nmcRatio','tenders','won','lost','cancelled','tenderOpen','winRate'];
  const breakdownHeaders=['Группа','Расчётов','Лот с НДС, ₽','Лот: записей','Прибыль, ₽','Прибыль: записей','Взвешенная рента','Рента: записей','Транспорт, ₽','Логистика / лот','Снижение от НМЦ','Тендеров','Выигран','Проигран','Отменён','В работе','Доля побед'];
  return homeRegistryWriteXlsx_(ss,'Аналитика расчётов — '+stamp,temp=>{
    const sh=temp.getSheets()[0];sh.setName('Сводка');homeAnalyticsWriteTable_(sh,summary[0],summary.slice(1),[],[],false);
    sh.setColumnWidth(1,270);sh.setColumnWidth(2,220);sh.setColumnWidth(3,440);
    for(const [i,row] of summary.entries()) if(i>0&&typeof row[1]==='number')sh.getRange(i+1,2).setNumberFormat(['Взвешенная рента','Логистика / лот','Снижение от НМЦ','Доля побед'].includes(row[0])?'0.00%':row[0].includes('₽')?'#,##0.00':'0');
    for(const [key,label] of homeAnalyticsDimensions_()){
      const g=temp.insertSheet(label);const rows=homeAnalyticsBreakdown_(report.rows,key).map(x=>breakdownFields.map(k=>x[k]));homeAnalyticsWriteTable_(g,breakdownHeaders,rows,[3,5,9],[7,10,11,17],true);
    }
    homeAnalyticsWriteTable_(temp.insertSheet('Исходные расчёты'),fields.map(f=>f[1]),details,[17,18,19,20,21,23],[22],true);
    const excluded=report.excluded.map(x=>[x.row.id,x.row.name,x.row.caseName,x.row.caseRole,x.reason]);homeAnalyticsWriteTable_(temp.insertSheet('Исключённые'),['ID','Расчёт','Группа','Роль','Причина'],excluded,[],[],true);
  });
}
function homeAnalyticsWriteTable_(sh,headers,rows,amountCols,pctCols,filter) {
  if(sh.getMaxColumns()<headers.length)sh.insertColumnsAfter(sh.getMaxColumns(),headers.length-sh.getMaxColumns());
  if(sh.getMaxRows()<rows.length+1)sh.insertRowsAfter(sh.getMaxRows(),rows.length+1-sh.getMaxRows());
  sh.getRange(1,1,1,headers.length).setValues([headers]).setFontFamily('Arial').setFontSize(10).setFontWeight('bold').setBackground('#244a73').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);sh.setRowHeight(1,42);sh.setColumnWidths(1,headers.length,145);sh.setColumnWidth(1,230);
  if(rows.length){sh.getRange(2,1,rows.length,headers.length).setValues(rows.map(row=>row.map(homeRegistrySafeCell_))).setFontFamily('Arial').setFontSize(10).setVerticalAlignment('top');for(const i of amountCols)sh.getRange(2,i,rows.length,1).setNumberFormat('#,##0.00');for(const i of pctCols)sh.getRange(2,i,rows.length,1).setNumberFormat('0.00%');if(filter)sh.getRange(1,1,rows.length+1,headers.length).createFilter();}
}
// Товарная аналитика: общая чистая модель для сервера и HTML.
function homeProductKey_(value) { return homeAnalyticsText_(value).replace(/\s+/g,' ').replace(/\s*,\s*/g,', ').toLowerCase(); }
function homeProductClass_(name) {
  const text=homeAnalyticsText_(name).replace(/\s+/g,' '), key=homeProductKey_(text);
  const line=/^PRIMATERRA(?:\s|,|$)/i.test(text)?'PRIMATERRA':/^M\s+SOLO(?:\s|,|$)/i.test(text)?'M SOLO':/^ДСИЗ(?:\s|,|$)/i.test(text)?'ДСИЗ':'Прочие';
  let family=text, pack='Не определена', packaging='Не указана';
  // Комплекты и дозаторы не переводим в мл: указанный объём может относиться к вложению или совместимости.
  if(/(?:^|[\s,])комплект(?:\s|,|$)/i.test(text))return {key,name:text,line,family,pack:'Комплект / не определена',packaging:'Комплект'};
  if(/^дозатор(?:\s|,|$)/i.test(text))return {key,name:text,line,family,pack:'Не применимо',packaging:'Дозатор'};
  const wrap=text.match(/,\s*(\d+(?:[.,]\d+)?)\s*(кг|г)\s*,\s*(в\s+[^,]+об[её]ртк[еаи]|без\s+[^,]+об[её]ртк[еаи])\s*$/i);
  const tail=text.match(/(?:^|[,\s])(\d+(?:[.,]\d+)?)\s*(мл|л|кг|г)\s*\.?$/i);
  const m=wrap||tail;
  if(m){
    const value=Number(m[1].replace(',','.')),unit=m[2].toLowerCase();
    if(value>0&&Number.isFinite(value)){
      const amount=Number((value*(unit==='л'||unit==='кг'?1000:1)).toFixed(6));
      pack=String(amount).replace('.',',')+' '+(unit==='л'||unit==='мл'?'мл':'г');
      let prefix=text.slice(0,m.index).replace(/[\s,]+$/,'');
      if(wrap){packaging=wrap[3];family=prefix;}
      else{
        const p=prefix.match(/(?:^|,\s*)(матовый флакон|флакон с пенообразующей насадкой|флакон с распылителем|флакон с помпой|флакон|картридж|туба|канистра|бутылка|банка|ведро|пакет)\s*$/i);
        if(p){packaging=p[1].toLowerCase();family=prefix.slice(0,p.index).replace(/[\s,]+$/,'')||prefix;}
        else family=prefix||text;
      }
    }
  }
  return {key,name:text,line,family,pack,packaging};
}
function homeProductCriteria_(input){const c=input||{},out={};for(const k of ['q','line','pack','packaging'])out[k]=homeAnalyticsText_(c[k]).slice(0,1000);return out;}
function homeProductMatch_(r,c){return ['line','pack','packaging'].every(k=>!c[k]||r[k]===c[k])&&homeAnalyticsNorm_(c.q).split(' ').filter(Boolean).every(t=>homeAnalyticsNorm_([r.name,r.family,r.pack,r.packaging,r.line].join(' ')).includes(t));}
function homeProductStats_(rows){
  const s={lines:rows.length,sku:0,calculations:0,tenders:0,quantity:0,quantityCount:0,zeroQty:0,unknownQty:0,lot:0,lotCount:0,profit:0,profitCount:0,cost:0,costCount:0,delivery:0,deliveryCount:0,pairedLot:0,pairedProfit:0,pairedCount:0,priceLot:0,priceQty:0,priceCount:0,unclassified:0,missingFinance:0};
  const sku=new Set(),ids=new Set(),tenders=new Set(),n=homeAnalyticsNumber_;
  for(const r of rows){sku.add(r.key);ids.add(String(r.id));if(r.purpose==='TENDER')tenders.add(String(r.id));if(r.pack==='Не определена'||r.pack==='Комплект / не определена')s.unclassified++;
    if(n(r.qty)&&r.qty>=0){s.quantity+=r.qty;s.quantityCount++;if(r.qty===0)s.zeroQty++;}else s.unknownQty++;
    if(!n(r.qty)||r.qty<=0)continue;
    for(const k of ['lot','profit','cost','delivery'])if(n(r[k])){s[k]+=r[k];s[k+'Count']++;}
    if(!n(r.lot)||!n(r.profit)||!n(r.cost)||!n(r.delivery))s.missingFinance++;
    if(n(r.lot)&&r.lot>0&&n(r.profit)){s.pairedLot+=r.lot;s.pairedProfit+=r.profit;s.pairedCount++;}
    if(n(r.lot)&&r.lot>0){s.priceLot+=r.lot;s.priceQty+=r.qty;s.priceCount++;}
  }
  s.sku=sku.size;s.calculations=ids.size;s.tenders=tenders.size;
  for(const k of ['quantity','lot','profit','cost','delivery'])if(!s[k+'Count'])s[k]=null;
  s.rent=s.pairedCount?s.pairedProfit/s.pairedLot:null;s.avgPrice=s.sku===1&&s.priceQty>0?s.priceLot/s.priceQty:null;return s;
}
function homeProductDimensions_(){return [['sku','SKU (полное наименование)'],['family','Продукт без фасовки'],['line','Линейка'],['pack','Фасовка'],['packaging','Упаковка']];}
function homeProductGroupKey_(r,dimension){return dimension==='sku'?r.key:dimension==='family'?homeProductKey_(r.family):r[dimension];}
function homeProductBreakdown_(rows,dimension){
  if(!homeProductDimensions_().some(d=>d[0]===dimension))throw new Error('Неизвестный разрез товаров.');
  const map=new Map();for(const r of rows){const key=homeProductGroupKey_(r,dimension);if(!map.has(key))map.set(key,{key,label:dimension==='sku'?r.name:r[dimension],rows:[]});map.get(key).rows.push(r);}
  return [...map.values()].map(g=>({key:g.key,label:g.label,...homeProductStats_(g.rows)})).sort((a,b)=>b.calculations-a.calculations||(b.quantity??-Infinity)-(a.quantity??-Infinity)||a.label.localeCompare(b.label,'ru'));
}

// Товарные строки только из расчётов, без итогов и служебных блоков.
function homeProductReadSheet_(sheet){
  const id=sheet.getSheetId(),name=sheet.getName(),type=inferSheetType_(sheet),nmc=type===RENT_CFG.TYPE_NMC;
  if(!type||! /^(?:Без НМЦ|С НМЦ)(?:\s|$)/.test(name))throw new Error('Лист не является расчётом.');
  const layout=getLayout_(sheet),count=layout.lastProductRow-layout.firstRow+1,rows=[],issues=[];
  if(count>5000)throw new Error('Больше 5000 товарных строк на листе; сузьте выборку или разделите расчёт.');
  const values=count>0?sheet.getRange(layout.firstRow,1,count,nmc?18:15).getValues():[];
  for(let i=0;i<values.length;i++){
    const v=values[i],row=layout.firstRow+i,title=homeAnalyticsText_(v[1]),qty=homeFiniteNumber_(v[2]);
    if(!title){if(qty!==null&&qty!==0)issues.push({id,name,row,reason:'Количество без наименования'});continue;}
    rows.push({id,row,...homeProductClass_(title),qty:qty!==null&&qty>=0?qty:null,lot:homeFiniteNumber_(v[nmc?12:10]),profit:homeFiniteNumber_(v[nmc?16:13]),cost:homeFiniteNumber_(v[nmc?9:7]),delivery:homeFiniteNumber_(v[nmc?14:11]),unitPrice:homeFiniteNumber_(v[6])});
  }
  if(!rows.length)issues.push({id,name,row:null,reason:'Нет именованных товарных позиций'});
  return {rows,issues};
}
function homeProductReadSheets_(sheets){const rows=[],issues=[];for(const sheet of sheets){try{const r=homeProductReadSheet_(sheet);rows.push(...r.rows);issues.push(...r.issues);}catch(e){issues.push({id:sheet.getSheetId(),name:sheet.getName(),row:null,reason:'Ошибка чтения: '+String(e.message||e)});}if(rows.length>15000)throw new Error('Больше 15 000 товарных строк. Сузьте выборку.');}return {rows,issues};}
function homeProductReadBatch(ids){const ss=SpreadsheetApp.getActiveSpreadsheet();return homeProductReadSheets_(homeRegistrySheets_(ss,ids,8));}
function homeProductReportSelection_(criteria,expectedIds){
  const c=homeAnalyticsCriteria_(criteria);if(!Array.isArray(expectedIds)||!expectedIds.length||expectedIds.length>250||new Set(expectedIds.map(String)).size!==expectedIds.length)throw new Error('Выберите от 1 до 250 исходных расчётов.');
  homeReadCases_(PropertiesService.getDocumentProperties().getProperties(),true);
  const d=getHomeDashboardData(),candidates=d.calculations.filter(r=>homeAnalyticsMetaMatch_(r,c));
  if(candidates.length>250)throw new Error('Сузьте выборку: до 250 исходных расчётов.');
  let records=candidates;
  if([c.min,c.max,c.rentMin,c.rentMax].some(x=>x!==null)){
    const ids=candidates.filter(r=>c.scope==='all'||!['alternative','unresolved'].includes(homeAnalyticsRole_(r))).map(r=>r.id);
    const m=new Map(getHomeDashboardMetrics(ids).map(r=>[String(r.id),r]));records=candidates.map(r=>Object.assign({},r,m.get(String(r.id))||{metricState:'error'}));
  }
  const report=homeAnalyticsPrepare_(records,c);
  if(report.rows.map(r=>String(r.id)).sort().join(',')!==expectedIds.map(String).sort().join(','))throw new Error('Состав выборки изменился. Обновите главную и повторите загрузку.');
  return report;
}
function homeProductExport(criteria,productCriteria,expectedIds){
  const ss=SpreadsheetApp.getActiveSpreadsheet(),report=homeProductReportSelection_(criteria,expectedIds),c=homeProductCriteria_(productCriteria);
  const read=homeProductReadSheets_(homeRegistrySheets_(ss,report.rows.map(r=>r.id),250));
  if(read.rows.length>15000)throw new Error('Больше 15 000 товарных строк. Сузьте выборку.');
  const meta=new Map(report.rows.map(r=>[String(r.id),r])),rows=read.rows.filter(r=>homeProductMatch_(r,c)).map(r=>Object.assign({},r,{purpose:meta.get(String(r.id)).purpose}));
  const s=homeProductStats_(rows),stamp=Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH-mm-ss');
  const summary=[['Дата выгрузки (МСК)',stamp,'Строки перечитаны из исходных расчётов'],['Расчётов в исходной выборке',report.rows.length,'До товарных фильтров'],['Расчётов с найденными позициями',s.calculations,'Уникальные ID листов; не количество сделок'],['Тендерных расчётов',s.tenders,'Уникальные ID с назначением Тендер'],['SKU',s.sku,'Полное наименование; регистр и пробелы нормализованы'],['Товарных строк',s.lines,'Именованные строки, включая черновики'],['Количество, ед. по расчётам',s.quantity,s.quantityCount+' строк с известным неотрицательным количеством; не объём в литрах'],['Лот с НДС, ₽',s.lot,s.lotCount+' строк с положительным количеством и известной суммой'],['Прибыль расчётная, ₽',s.profit,s.profitCount+' строк с положительным количеством'],['Себестоимость с НДС, ₽',s.cost,s.costCount+' строк с положительным количеством'],['Транспорт, ₽',s.delivery,s.deliveryCount+' строк с положительным количеством'],['Взвешенная рента',s.rent,s.pairedCount+' сопоставимых строк: прибыль / положительный лот'],['Без количества / отрицательное',s.unknownQty,'Не включено в суммы'],['Нулевое количество',s.zeroQty,'Не включено в финансовые суммы'],['Неполные финансовые строки',s.missingFinance,'С положительным количеством'],['Не определена фасовка / комплект',s.unclassified,'Не угадываем объём комплекта'],['Замечания чтения',read.issues.length,'См. лист Замечания; при ошибках данные неполные'],['Режим вариантов',report.criteria.scope,'Не объединённые расчёты могут дублировать закупки'],['Фильтры расчётов',JSON.stringify(report.criteria),'Критерии коммерческой аналитики'],['Фильтры товаров',JSON.stringify(c),'Поиск / линейка / фасовка / упаковка'],['Методика','Расчётный спрос, не продажи','Варианты СГР, комплекты и разные полные наименования не сливаются; семейство определяется удалением только распознанного суффикса фасовки.']];
  const headers=['Группа','SKU','Расчётов','Тендерных расчётов','Строк','Количество, ед.','Лот с НДС, ₽','Прибыль, ₽','Рента','Себестоимость, ₽ с НДС','Транспорт, ₽','Ср. цена с НДС, ₽ (только один SKU)','Строк с количеством','Без количества','Нулевое количество','Неполные финансы','Строк для ренты'];
  const fields=['label','sku','calculations','tenders','lines','quantity','lot','profit','rent','cost','delivery','avgPrice','quantityCount','unknownQty','zeroQty','missingFinance','pairedCount'];
  return homeRegistryWriteXlsx_(ss,'Товарная аналитика — '+stamp,temp=>{
    const sh=temp.getSheets()[0];sh.setName('Сводка');homeAnalyticsWriteTable_(sh,['Показатель','Значение','Комментарий'],summary,[],[],false);sh.setColumnWidth(1,270);sh.setColumnWidth(2,240);sh.setColumnWidth(3,460);
    summary.forEach((r,i)=>{if(typeof r[1]==='number')sh.getRange(i+2,2).setNumberFormat(r[0]==='Взвешенная рента'?'0.00%':r[0].includes('₽')?'#,##0.00':'#,##0.##');});
    const names={sku:'SKU',family:'Продукты',line:'Линейки',pack:'Фасовки',packaging:'Упаковка'};
    for(const [k] of homeProductDimensions_()){const tab=temp.insertSheet(names[k]);homeAnalyticsWriteTable_(tab,headers,homeProductBreakdown_(rows,k).map(g=>fields.map(f=>g[f])),[7,8,10,11,12],[9],true);tab.setColumnWidth(1,420);}
    const details=rows.map(r=>{const m=meta.get(String(r.id));return [r.id,r.row,m.name,m.counterparty,m.createdKey,m.purposeLabel,m.statusLabel,m.caseName,m.caseRole,r.name,r.family,r.line,r.pack,r.packaging,r.qty,r.unitPrice,r.lot,r.profit,r.cost,r.delivery,ss.getUrl().split('#')[0]+'#gid='+r.id+'&range=B'+r.row];});
    const detail=temp.insertSheet('Исходные позиции');homeAnalyticsWriteTable_(detail,['ID расчёта','Строка','Расчёт','Контрагент','Дата создания','Назначение','Статус','Закупка','Роль','Наименование','Продукт','Линейка','Фасовка','Упаковка','Количество','Цена с НДС','Лот с НДС','Прибыль','Себестоимость с НДС','Транспорт','Ссылка'],details,[16,17,18,19,20],[],true);detail.setColumnWidth(10,480);detail.setColumnWidth(11,420);
    homeAnalyticsWriteTable_(temp.insertSheet('Замечания'),['ID','Расчёт','Строка','Замечание'],read.issues.map(r=>[r.id,r.name,r.row,r.reason]),[],[],true);
  });
}
