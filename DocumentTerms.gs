const DOCUMENT_TERMS_CFG = {
  VERSION: 2,
  PROPERTY_PREFIX: 'DOC_PUBLIC_TERMS_'
};


/**
 * Собирает ТОЛЬКО разрешённые к раскрытию коммерческие условия.
 * Никакая внутренняя аналитика, рента, себестоимость, стоимость логистики,
 * тендерные заметки и т.п. сюда не попадают.
 */
function buildPublicOrderTerms_(sourceSheet) {
  if (!sourceSheet || !inferSheetType_(sourceSheet)) {
    throw new Error(
      'Публичные условия можно собрать только с листа расчёта.'
    );
  }

  const ss = sourceSheet.getParent();
  const config = getSheetConfig_(sourceSheet);
  const meta = config.orderMeta || {};

  let deliveryTerms = '';

  if (typeof getDeliveryTermsText_ === 'function') {
    deliveryTerms = cleanDocumentTermsText_(
      getDeliveryTermsText_(sourceSheet)
    );
  }

  const paymentTerms = buildPublicPaymentTermsText_(meta);

  const deliveryDeadline = cleanDocumentTermsText_(
    meta.deliveryDeadline
  );

  // Срок действия предложения — НЕОБЯЗАТЕЛЬНЫЙ.
  // Если менеджер его не указал, ничего не придумываем и не ругаемся.
  const validUntil = formatDocumentTermsDate_(
    meta.validUntil
  );

  const validUntilAuto = false;

  return {
    version: DOCUMENT_TERMS_CFG.VERSION,
    sourceCalculationId: sourceSheet.getSheetId(),
    paymentTerms: paymentTerms,
    deliveryTerms: deliveryTerms,
    deliveryDeadline: deliveryDeadline,
    validUntil: validUntil,
    validUntilAuto: validUntilAuto,
    capturedAt: Utilities.formatDate(
      new Date(),
      ss.getSpreadsheetTimeZone(),
      'dd.MM.yyyy HH:mm'
    )
  };
}


/**
 * Публичная формулировка условий оплаты для клиентских документов.
 * Для 100% предоплаты используем проверенную формулировку старого ТКП.
 */
function buildPublicPaymentTermsText_(meta) {
  const value = meta || {};
  const type = cleanDocumentTermsText_(value.paymentType);
  const raw = cleanDocumentTermsText_(value.paymentTerms);

  if (
    type === 'FULL_PREPAYMENT' ||
    /^100%\s*предоплата/i.test(raw)
  ) {
    return (
      '100% предоплата. ' +
      'Отгрузка продукции осуществляется после поступления денежных средств ' +
      'на расчётный счёт ООО «ПРИМАТЕРРА».'
    );
  }

  return raw;
}


/**
 * Фиксирует условия на конкретном сформированном листе документа.
 */
function saveDocumentTermsSnapshot_(documentSheet, terms) {
  if (!documentSheet) {
    throw new Error(
      'Не указан лист документа для сохранения условий.'
    );
  }

  const cleanTerms = normalizeDocumentTermsSnapshot_(terms);

  PropertiesService
    .getDocumentProperties()
    .setProperty(
      getDocumentTermsPropertyKey_(documentSheet),
      JSON.stringify(Object.assign({}, cleanTerms, {
        sourceCalculationId: terms && terms.sourceCalculationId != null
          ? Number(terms.sourceCalculationId) : null
      }))
    );

  return cleanTerms;
}


/**
 * Читает зафиксированные условия конкретного КП / тендера / счёта.
 */
function getDocumentTermsSnapshot_(documentSheet) {
  if (!documentSheet) {
    return null;
  }

  const raw = PropertiesService
    .getDocumentProperties()
    .getProperty(
      getDocumentTermsPropertyKey_(documentSheet)
    );

  if (!raw) {
    return null;
  }

  try {
    return normalizeDocumentTermsSnapshot_(
      JSON.parse(raw)
    );
  } catch (error) {
    return null;
  }
}


function getDocumentTermsPropertyKey_(sheet) {
  return (
    DOCUMENT_TERMS_CFG.PROPERTY_PREFIX +
    String(sheet.getSheetId())
  );
}


function normalizeDocumentTermsSnapshot_(terms) {
  const value = terms || {};

  return {
    version: Number(value.version) || DOCUMENT_TERMS_CFG.VERSION,
    paymentTerms: cleanDocumentTermsText_(value.paymentTerms),
    deliveryTerms: cleanDocumentTermsText_(value.deliveryTerms),
    deliveryDeadline: cleanDocumentTermsText_(value.deliveryDeadline),
    validUntil: cleanDocumentTermsText_(value.validUntil),
    validUntilAuto: Boolean(value.validUntilAuto),
    capturedAt: cleanDocumentTermsText_(value.capturedAt)
  };
}


/**
 * Добавляет на сформированный лист документа компактный внешний блок условий.
 */
function appendPublicDocumentTermsBlock_(
  targetSheet,
  startRow,
  terms
) {
  if (!targetSheet || !startRow) {
    return 0;
  }

  const cleanTerms = normalizeDocumentTermsSnapshot_(terms);
  const rows = getPublicDocumentTermsRows_(cleanTerms);

  if (!rows.length) {
    return 0;
  }

  const totalColumns = 7;
  let row = Number(startRow);

  targetSheet
    .getRange(row, 1, 1, totalColumns)
    .merge()
    .setValue('КОММЕРЧЕСКИЕ УСЛОВИЯ')
    .setFontWeight('bold')
    .setFontSize(10)
    .setHorizontalAlignment('left')
    .setVerticalAlignment('middle');

  targetSheet.setRowHeight(row, 22);
  row++;

  rows.forEach(item => {
    targetSheet
      .getRange(row, 1, 1, 2)
      .merge()
      .setValue(item[0])
      .setFontWeight('bold')
      .setFontSize(10)
      .setVerticalAlignment('top')
      .setWrap(true);

    targetSheet
      .getRange(row, 3, 1, 5)
      .merge()
      .setValue(item[1])
      .setFontSize(10)
      .setVerticalAlignment('top')
      .setWrap(true);

    targetSheet
      .getRange(row, 1, 1, totalColumns)
      .setBorder(
        true,
        true,
        true,
        true,
        true,
        true
      );

    targetSheet.setRowHeight(
      row,
      Math.max(
        24,
        Math.min(
          72,
          22 + Math.floor(String(item[1]).length / 80) * 14
        )
      )
    );

    row++;
  });

  targetSheet
    .getRange(
      startRow,
      1,
      row - startRow,
      totalColumns
    )
    .setFontFamily('Arial');

  return row - startRow;
}


function getPublicDocumentTermsRows_(terms) {
  const rows = [];

  if (terms.paymentTerms) {
    rows.push([
      'Условия оплаты и отгрузки',
      terms.paymentTerms
    ]);
  }

  if (terms.deliveryTerms) {
    rows.push([
      'Условия доставки',
      terms.deliveryTerms
    ]);
  }

  if (terms.deliveryDeadline) {
    rows.push([
      'Срок поставки',
      terms.deliveryDeadline
    ]);
  }

  if (terms.validUntil) {
    rows.push([
      'Срок действия предложения',
      'до ' + terms.validUntil + ' г.'
    ]);
  }

  return rows;
}


/**
 * Для официального Google Docs:
 * заменяет строку по подписи; если строки нет — вставляет перед anchorLabel.
 */
function upsertCorporateTermParagraph_(
  body,
  label,
  value,
  anchorLabel
) {
  const cleanValue = cleanDocumentTermsText_(value);

  if (!cleanValue) {
    return false;
  }

  const fullText = label + ': ' + cleanValue;

  if (
    typeof replaceParagraphStartingWith_ === 'function' &&
    replaceParagraphStartingWith_(
      body,
      label + ':',
      fullText
    )
  ) {
    return true;
  }

  const anchor = findBodyParagraphStartingWith_(
    body,
    anchorLabel
  );

  if (!anchor) {
    body.appendParagraph(fullText);
    return true;
  }

  const index = body.getChildIndex(anchor);
  const paragraph = body.insertParagraph(
    index,
    fullText
  );

  try {
    paragraph.setAttributes(
      anchor.getAttributes()
    );
  } catch (error) {}

  return true;
}


function findBodyParagraphStartingWith_(
  body,
  prefix
) {
  const target = cleanDocumentTermsText_(prefix);

  if (!target) {
    return null;
  }

  for (
    let i = 0;
    i < body.getNumChildren();
    i++
  ) {
    const child = body.getChild(i);

    if (
      child.getType() !==
      DocumentApp.ElementType.PARAGRAPH
    ) {
      continue;
    }

    const paragraph = child.asParagraph();
    const text = cleanDocumentTermsText_(
      paragraph.getText()
    );

    if (text.indexOf(target) === 0) {
      return paragraph;
    }
  }

  return null;
}


function formatDocumentTermsDate_(value) {
  const text = cleanDocumentTermsText_(value);

  if (!text) {
    return '';
  }

  const match = text.match(
    /^(\d{4})-(\d{2})-(\d{2})/
  );

  if (!match) {
    return text;
  }

  return (
    match[3] +
    '.' +
    match[2] +
    '.' +
    match[1]
  );
}


function cleanDocumentTermsText_(value) {
  return String(value || '').trim();
}
