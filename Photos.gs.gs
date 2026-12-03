const RENT_PHOTO_SOURCE = {
  XLSX_FILE_ID: '1rHqZ6nD4iS8wN3dXSpWGWFE3YFc4iTVh',
  NAMES_SPREADSHEET_ID: '1jOAoY1xiDghlHWRxtkxnKl3f3D9-r3Ixoe0JOr-nOEY',
  SHEETS: ['PRIMATERRA', 'M SOLO', 'ДСИЗ'],
  NAME_ROW: 1,
  PHOTO_ROW: 2
};

function loadPhotosToActiveOffer() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  const sheetName = String(sheet.getName());

  if (!sheetName.startsWith('КП —') && !sheetName.startsWith('ТЕНДЕР —')) {
    ui.alert('Открой сформированное КП или тендерное предложение.');
    return;
  }

  let externalPhotoMap = new Map();
  let externalWarnings = [];
  let externalSourceError = '';

  try {
    const result = buildExternalCellPhotoMap_();
    externalPhotoMap = result.map;
    externalWarnings = result.warnings;
  } catch (error) {
    console.error('Ошибка внешнего источника фото:', error);
    externalSourceError = error && error.message ? error.message : String(error);
  }

  const fallbackPhotoMap = buildLocalPhotoLinkMap_(ss);
  const firstProductRow = 6;
  const lastRow = sheet.getLastRow();

  removeOldOfferPhotos_(sheet);

  // Очищаем старые изображения, которые уже были вставлены внутрь G.
  // Колонка G в КП/тендере предназначена только для фото.
  if (lastRow >= firstProductRow) {
    sheet
      .getRange(firstProductRow, 7, lastRow - firstProductRow + 1, 1)
      .clearContent();
  }

  let inserted = 0;
  let insertedExternal = 0;
  let insertedFallback = 0;
  let missing = 0;
  let errors = 0;

  for (let row = firstProductRow; row <= lastRow; row++) {
    const productName = String(sheet.getRange(row, 2).getDisplayValue()).trim();

    if (!productName || productName.toUpperCase() === 'ИТОГО') {
      continue;
    }

    const normalizedName = normalizePhotoProductName_(productName);

    // Сначала пробуем фото из НОМЕНКЛАТУРЫ вставить именно ВНУТРЬ ячейки.
    // Если Google не примет URL как CellImage, ниже сработает старый
    // стабильный blob-механизм и фото всё равно загрузится поверх сетки.
    const fallbackLink = fallbackPhotoMap.get(normalizedName);

    if (fallbackLink) {
      try {
        insertPhotoUrlIntoCell_(sheet, row, fallbackLink);
        inserted++;
        insertedFallback++;
        continue;
      } catch (error) {
        console.warn(
          'Не удалось вставить фото внутрь ячейки, используем старый способ: ' +
          productName,
          error
        );
      }
    }

    let blob = null;
    let usedSource = '';
    let hadLoadingError = false;

    const externalPhoto = externalPhotoMap.get(normalizedName);

    if (externalPhoto) {
      try {
        blob = getCellImageBlob_(externalPhoto.image);
        if (blob) usedSource = 'external';
      } catch (error) {
        console.error('Ошибка фото из XLSX: ' + productName, error);
        hadLoadingError = true;
      }
    }

    if (!blob) {
      if (fallbackLink) {
        try {
          blob = getUniversalPhotoBlob_(fallbackLink);
          if (blob) usedSource = 'fallback';
        } catch (error) {
          console.error('Ошибка резервного фото: ' + productName, error);
          hadLoadingError = true;
        }
      }
    }

    if (!blob) {
      if (hadLoadingError) errors++;
      else missing++;
      continue;
    }

    try {
      insertPhotoIntoOffer_(sheet, row, blob);
      inserted++;
      if (usedSource === 'external') insertedExternal++;
      if (usedSource === 'fallback') insertedFallback++;
    } catch (error) {
      console.error('Ошибка вставки фото: ' + productName, error);
      errors++;
    }
  }

  let message =
    'Добавлено: ' + inserted +
    '\nИз таблицы с тех. характеристиками: ' + insertedExternal +
    '\nИз старых ссылок: ' + insertedFallback +
    '\nБез фото: ' + missing +
    '\nОшибок загрузки: ' + errors;

  if (externalSourceError) {
    message += '\n\n⚠ Не удалось прочитать внешний XLSX.\n' + externalSourceError;
  }

  if (externalWarnings.length) {
    message += '\n\nПредупреждения:\n' + externalWarnings.join('\n');
  }

  ui.alert('Фото обработаны', message, ui.ButtonSet.OK);
}

function testExternalPhotoSource() {
  const ui = SpreadsheetApp.getUi();

  try {
    const result = buildExternalCellPhotoMap_();

    let message = 'Найдено фотографий: ' + result.map.size;

    if (result.stats.length) {
      message += '\n\n' + result.stats.join('\n');
    }

    if (result.warnings.length) {
      message += '\n\nПредупреждения:\n' + result.warnings.join('\n');
    }

    ui.alert('Проверка источника фото', message, ui.ButtonSet.OK);
  } catch (error) {
    ui.alert(
      'Ошибка источника фото',
      error && error.message ? error.message : String(error),
      ui.ButtonSet.OK
    );
  }
}

function buildExternalCellPhotoMap_() {
  const namesSs = SpreadsheetApp.openById(RENT_PHOTO_SOURCE.NAMES_SPREADSHEET_ID);
  const xlsxFile = DriveApp.getFileById(RENT_PHOTO_SOURCE.XLSX_FILE_ID);
  const xlsxBlob = xlsxFile.getBlob().setContentType('application/zip');
  const parts = Utilities.unzip(xlsxBlob);
  const partMap = new Map();

  parts.forEach(blob => {
    partMap.set(normalizeXlsxPath_(blob.getName()), blob);
  });

  const worksheetPaths = getXlsxWorksheetPaths_(partMap);
  const photoMap = new Map();
  const warnings = [];
  const stats = [];

  RENT_PHOTO_SOURCE.SHEETS.forEach(sheetName => {
    const namesSheet = namesSs.getSheetByName(sheetName);

    if (!namesSheet) {
      warnings.push('Не найден лист «' + sheetName + '» в Google-копии.');
      return;
    }

    const worksheetPath = worksheetPaths[sheetName];

    if (!worksheetPath) {
      warnings.push('Не найден лист «' + sheetName + '» внутри XLSX.');
      return;
    }

    const drawingPath = getXlsxDrawingPath_(partMap, worksheetPath);

    if (!drawingPath) {
      stats.push(sheetName + ': нет блока изображений');
      return;
    }

    const imagesByColumn = getXlsxDrawingImages_(
      partMap,
      drawingPath,
      RENT_PHOTO_SOURCE.PHOTO_ROW
    );

    const lastColumn = namesSheet.getLastColumn();
    const names = namesSheet
      .getRange(RENT_PHOTO_SOURCE.NAME_ROW, 1, 1, lastColumn)
      .getDisplayValues()[0];

    let photosFound = 0;

    imagesByColumn.forEach((imageBlob, column) => {
      const sourceName = names[column - 1];
      const normalizedName = normalizePhotoProductName_(sourceName);

      if (!normalizedName) return;

      photosFound++;

      if (!photoMap.has(normalizedName)) {
        photoMap.set(normalizedName, {
          image: imageBlob.copyBlob(),
          sourceSheet: sheetName,
          sourceColumn: column
        });
      }
    });

    stats.push(sheetName + ': найдено ' + photosFound + ' фото');
  });

  return { map: photoMap, warnings: warnings, stats: stats };
}

function getCellImageBlob_(value) {
  if (value && typeof value.getBytes === 'function') {
    return validatePhotoBlob_(value.copyBlob());
  }

  if (
    value &&
    value.valueType === SpreadsheetApp.ValueType.IMAGE &&
    typeof value.getContentUrl === 'function'
  ) {
    const url = value.getContentUrl();

    if (!url) {
      throw new Error('Google не вернул URL изображения.');
    }

    return fetchDirectImage_(url);
  }

  throw new Error('Не удалось получить изображение.');
}

function buildLocalPhotoLinkMap_(ss) {
  const result = new Map();
  const catalog = ss.getSheetByName('НОМЕНКЛАТУРА');

  if (!catalog) return result;

  const catalogLastColumn = catalog.getLastColumn();
  if (catalogLastColumn < 1) return result;

  const headers = catalog
    .getRange(1, 1, 1, catalogLastColumn)
    .getDisplayValues()[0];

  let nameColumn = -1;
  let photoColumn = -1;

  for (let i = 0; i < headers.length; i++) {
    const header = String(headers[i]).trim().toLowerCase();
    if (header === 'наименование') nameColumn = i + 1;
    if (header === 'фото') photoColumn = i + 1;
  }

  if (nameColumn === -1 || photoColumn === -1) return result;

  const catalogLastRow = catalog.getLastRow();
  if (catalogLastRow < 2) return result;

  const names = catalog
    .getRange(2, nameColumn, catalogLastRow - 1, 1)
    .getDisplayValues();

  for (let i = 0; i < names.length; i++) {
    const name = normalizePhotoProductName_(names[i][0]);
    if (!name) continue;

    const cell = catalog.getRange(i + 2, photoColumn);
    const link = getPhotoLinkFromCell_(cell);

    if (link) result.set(name, link);
  }

  return result;
}

function getPhotoLinkFromCell_(cell) {
  // 1. Изображение, вставленное ВНУТРЬ ячейки НОМЕНКЛАТУРЫ.
  // Возвращаем временный Google URL и дальше обрабатываем его
  // тем же стабильным blob-механизмом, что и обычные ссылки.
  try {
    const value = cell.getValue();

    if (
      value &&
      value.valueType === SpreadsheetApp.ValueType.IMAGE &&
      typeof value.getContentUrl === 'function'
    ) {
      const imageUrl = value.getContentUrl();
      if (imageUrl) return String(imageUrl).trim();
    }
  } catch (error) {
    console.error(
      'Не удалось прочитать изображение из ячейки ' + cell.getA1Notation(),
      error
    );
  }

  // 2. Гиперссылка в ячейке.
  const richText = cell.getRichTextValue();

  if (richText) {
    const directLink = richText.getLinkUrl();
    if (directLink) return String(directLink).trim();

    const runs = richText.getRuns();
    for (let i = 0; i < runs.length; i++) {
      const runLink = runs[i].getLinkUrl();
      if (runLink) return String(runLink).trim();
    }
  }

  // 3. Обычный URL текстом.
  return String(cell.getDisplayValue() || '').trim();
}

function getUniversalPhotoBlob_(link) {
  const url = String(link || '').trim();
  if (!url) return null;

  if (/downloader\.disk\.yandex\./i.test(url)) {
    return fetchDirectImage_(url);
  }

  if (/disk\.yandex\./i.test(url) || /yadi\.sk/i.test(url)) {
    return getYandexPublicPhoto_(url);
  }

  const driveId = extractPhotoDriveId_(url);

  if (driveId) {
    return validatePhotoBlob_(DriveApp.getFileById(driveId).getBlob());
  }

  if (/^https?:\/\//i.test(url)) {
    return fetchDirectImage_(url);
  }

  throw new Error('Не удалось определить тип ссылки.');
}

function getYandexPublicPhoto_(publicLink) {
  const apiUrl =
    'https://cloud-api.yandex.net/v1/disk/public/resources/download?public_key=' +
    encodeURIComponent(publicLink);

  const response = UrlFetchApp.fetch(apiUrl, {
    method: 'get',
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();

  if (code !== 200) {
    throw new Error('Яндекс.Диск вернул код ' + code);
  }

  const json = JSON.parse(response.getContentText());

  if (!json.href) {
    throw new Error('Яндекс.Диск не вернул ссылку скачивания.');
  }

  return fetchDirectImage_(json.href);
}

function fetchDirectImage_(url) {
  const response = UrlFetchApp.fetch(url, {
    method: 'get',
    followRedirects: true,
    muteHttpExceptions: true
  });

  const code = response.getResponseCode();

  if (code < 200 || code >= 300) {
    throw new Error('Не удалось скачать изображение. HTTP ' + code);
  }

  return validatePhotoBlob_(response.getBlob());
}

function extractPhotoDriveId_(value) {
  const text = String(value || '').trim();
  if (!text) return null;

  if (/^[a-zA-Z0-9_-]{20,}$/.test(text)) return text;

  let match = text.match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  match = text.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (match) return match[1];

  return null;
}

function validatePhotoBlob_(blob) {
  if (!blob) {
    throw new Error('Пустой файл изображения.');
  }

  const bytes = blob.getBytes();
  const maxBytes = 2 * 1024 * 1024;

  if (bytes.length > maxBytes) {
    throw new Error('Изображение больше 2 МБ.');
  }

  const type = String(blob.getContentType() || '').toLowerCase();

  if (type.startsWith('image/')) return blob;

  if (
    bytes.length >= 3 &&
    (bytes[0] & 255) === 255 &&
    (bytes[1] & 255) === 216 &&
    (bytes[2] & 255) === 255
  ) {
    blob.setContentType('image/jpeg');
    return blob;
  }

  if (
    bytes.length >= 4 &&
    (bytes[0] & 255) === 137 &&
    (bytes[1] & 255) === 80 &&
    (bytes[2] & 255) === 78 &&
    (bytes[3] & 255) === 71
  ) {
    blob.setContentType('image/png');
    return blob;
  }

  throw new Error('Файл не распознан как JPG/PNG.');
}

function insertPhotoUrlIntoCell_(sheet, row, sourceUrl) {
  const url = String(sourceUrl || '').trim();

  if (!url) {
    throw new Error('Пустой URL изображения.');
  }

  const cellImage = SpreadsheetApp
    .newCellImage()
    .setSourceUrl(url)
    .build();

  sheet.getRange(row, 7).setValue(cellImage);
  sheet.setRowHeight(row, 90);
  sheet.setColumnWidth(7, 140);
}

function insertPhotoIntoOffer_(sheet, row, blob) {
  // Стабильный рабочий вариант: фото остаётся объектом поверх сетки,
  // но сохраняет естественные пропорции и аккуратно центрируется
  // в пределах колонки G / своей товарной строки.
  const cellWidth = 130;
  const cellHeight = 80;
  const maxWidth = 110;
  const maxHeight = 70;

  const image = sheet.insertImage(blob, 7, row);

  const originalWidth = image.getWidth();
  const originalHeight = image.getHeight();

  if (originalWidth > 0 && originalHeight > 0) {
    const scale = Math.min(
      maxWidth / originalWidth,
      maxHeight / originalHeight
    );

    const newWidth = Math.max(1, Math.round(originalWidth * scale));
    const newHeight = Math.max(1, Math.round(originalHeight * scale));

    image.setWidth(newWidth);
    image.setHeight(newHeight);

    const xOffset = Math.max(0, Math.round((cellWidth - newWidth) / 2));
    const yOffset = Math.max(0, Math.round((cellHeight - newHeight) / 2));

    try {
      image.setAnchorCellXOffset(xOffset);
      image.setAnchorCellYOffset(yOffset);
    } catch (error) {}
  }

  sheet.setRowHeight(row, cellHeight);
  sheet.setColumnWidth(7, cellWidth);
}

function removeOldOfferPhotos_(sheet) {
  const images = sheet.getImages();

  images.forEach(image => {
    try {
      const anchor = image.getAnchorCell();

      if (anchor && anchor.getColumn() === 7 && anchor.getRow() >= 6) {
        image.remove();
      }
    } catch (error) {
      console.error(error);
    }
  });
}

function normalizePhotoProductName_(value) {
  return String(value || '')
    .replace(/\u00A0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function normalizeXlsxPath_(path) {
  return String(path || '')
    .replace(/\\/g, '/')
    .replace(/^\/+/, '');
}

function getXlsxXml_(partMap, path) {
  const normalized = normalizeXlsxPath_(path);
  const blob = partMap.get(normalized);

  if (!blob) {
    throw new Error('В XLSX не найден файл: ' + normalized);
  }

  return blob.getDataAsString('UTF-8');
}

function resolveXlsxPath_(baseFile, target) {
  target = String(target || '').replace(/\\/g, '/');

  if (target.startsWith('/')) {
    return normalizeXlsxPath_(target);
  }

  const base = normalizeXlsxPath_(baseFile).split('/');
  base.pop();

  target.split('/').forEach(part => {
    if (!part || part === '.') return;
    if (part === '..') {
      base.pop();
      return;
    }
    base.push(part);
  });

  return base.join('/');
}

function parseXlsxRelationships_(xml) {
  const document = XmlService.parse(xml);
  const root = document.getRootElement();
  const namespace = XmlService.getNamespace(
    'http://schemas.openxmlformats.org/package/2006/relationships'
  );
  const result = {};

  root.getChildren('Relationship', namespace).forEach(relation => {
    const id = relation.getAttribute('Id').getValue();
    const target = relation.getAttribute('Target').getValue();
    result[id] = target;
  });

  return result;
}

function getXlsxWorksheetPaths_(partMap) {
  const workbookXml = getXlsxXml_(partMap, 'xl/workbook.xml');
  const workbookRels = parseXlsxRelationships_(
    getXlsxXml_(partMap, 'xl/_rels/workbook.xml.rels')
  );

  const document = XmlService.parse(workbookXml);
  const root = document.getRootElement();
  const mainNs = XmlService.getNamespace(
    'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  );
  const relationshipNs = XmlService.getNamespace(
    'r',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  );

  const sheetsElement = root.getChild('sheets', mainNs);
  const result = {};

  sheetsElement.getChildren('sheet', mainNs).forEach(sheet => {
    const name = sheet.getAttribute('name').getValue();
    const relationId = sheet.getAttribute('id', relationshipNs).getValue();
    const target = workbookRels[relationId];

    if (target) {
      result[name] = resolveXlsxPath_('xl/workbook.xml', target);
    }
  });

  return result;
}

function getXlsxDrawingPath_(partMap, worksheetPath) {
  const worksheetXml = getXlsxXml_(partMap, worksheetPath);
  const document = XmlService.parse(worksheetXml);
  const root = document.getRootElement();
  const mainNs = XmlService.getNamespace(
    'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  );
  const relationshipNs = XmlService.getNamespace(
    'r',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  );

  const drawing = root.getChild('drawing', mainNs);
  if (!drawing) return null;

  const relationId = drawing.getAttribute('id', relationshipNs).getValue();
  const slash = worksheetPath.lastIndexOf('/');
  const directory = worksheetPath.substring(0, slash);
  const filename = worksheetPath.substring(slash + 1);
  const relsPath = directory + '/_rels/' + filename + '.rels';

  const relationships = parseXlsxRelationships_(getXlsxXml_(partMap, relsPath));
  const target = relationships[relationId];

  if (!target) return null;

  return resolveXlsxPath_(worksheetPath, target);
}

function getXlsxDrawingImages_(partMap, drawingPath, photoRow) {
  const drawingXml = getXlsxXml_(partMap, drawingPath);
  const document = XmlService.parse(drawingXml);
  const root = document.getRootElement();

  const xdrNs = XmlService.getNamespace(
    'xdr',
    'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
  );
  const drawingNs = XmlService.getNamespace(
    'a',
    'http://schemas.openxmlformats.org/drawingml/2006/main'
  );
  const relationshipNs = XmlService.getNamespace(
    'r',
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  );

  const slash = drawingPath.lastIndexOf('/');
  const directory = drawingPath.substring(0, slash);
  const filename = drawingPath.substring(slash + 1);
  const relsPath = directory + '/_rels/' + filename + '.rels';

  const relationships = parseXlsxRelationships_(getXlsxXml_(partMap, relsPath));
  const result = new Map();

  root.getChildren().forEach(anchor => {
    const from = anchor.getChild('from', xdrNs);
    const picture = anchor.getChild('pic', xdrNs);

    if (!from || !picture) return;

    const columnElement = from.getChild('col', xdrNs);
    const rowElement = from.getChild('row', xdrNs);

    if (!columnElement || !rowElement) return;

    const column = Number(columnElement.getText()) + 1;
    const row = Number(rowElement.getText()) + 1;

    if (row !== photoRow) return;

    const blipFill = picture.getChild('blipFill', xdrNs);
    if (!blipFill) return;

    const blip = blipFill.getChild('blip', drawingNs);
    if (!blip) return;

    const embedAttribute = blip.getAttribute('embed', relationshipNs);
    if (!embedAttribute) return;

    const relationId = embedAttribute.getValue();
    const target = relationships[relationId];
    if (!target) return;

    const imagePath = resolveXlsxPath_(drawingPath, target);
    const imageBlob = partMap.get(imagePath);
    if (!imageBlob) return;

    result.set(column, imageBlob.copyBlob());
  });

  return result;
}
