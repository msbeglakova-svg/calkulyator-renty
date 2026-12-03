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


  return {
    today: Utilities.formatDate(new Date(), 'Europe/Moscow', 'yyyy-MM-dd'),
    dictionaries: {
      purposes: ORDER_META_CFG.PURPOSES,
      statuses: ORDER_META_CFG.STATUSES,
      clientTypes: ORDER_META_CFG.CLIENT_TYPES,
      sources: ORDER_META_CFG.SOURCES
    },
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
        if (previous !== nextStatus) {
          cfg.orderMeta = Object.assign({}, meta, {status:nextStatus, updatedAt:now});
          // Не создаём задним числом дату создания старого расчёта.
          saveSheetConfig_(sheet, cfg);
        }
        let warning = '';
        try { updateOrderMetaStatusDisplay_(sheet, cfg.orderMeta || meta); }
        catch (e) { warning = 'Статус сохранён, но блок на листе не обновился: ' + e.message; }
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
    ['id','ID расчёта'],['counterparty','Контрагент'],['name','Лист расчёта'],['typeLabel','Тип расчёта'],['createdAt','Дата создания'],['updatedAt','Изменение параметров'],['purposeLabel','Назначение'],['statusLabel','Статус'],['manager','Менеджер'],['clientTypeLabel','Тип клиента'],['endCustomer','Конечный заказчик'],['procedureNumber','№ закупки'],['requestNumber','№ заявки'],['platform','ЭТП'],['sourceLabel','Источник'],['submissionDeadline','Окончание подачи'],['totalNet','Лот без НДС, ₽'],['totalVat','Лот с НДС, ₽'],['totalCost','Себестоимость с НДС, ₽'],['totalDelivery','Транспорт, ₽'],['totalProfit','Расчётная прибыль, ₽'],['averageRent','Рента'],['deliveryRatio','Логистика / лот'],['totalNmc','НМЦ с НДС, ₽'],['deliverySummary','Условия доставки'],['metricLabel','Качество данных'],['link','Ссылка на расчёт']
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
    sh.setColumnWidths(1,fields.length,140); sh.setColumnWidth(2,260); sh.setColumnWidth(3,330); sh.setColumnWidth(25,380); sh.setColumnWidth(27,340);
    sh.getRange(1,1,values.length+1,fields.length).createFilter();
  });
}
