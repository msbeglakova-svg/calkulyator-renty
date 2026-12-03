function downloadActiveOfferAsPdf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  const sheetName = String(sheet.getName()).trim();

  if (
    !sheetName.startsWith('КП —') &&
    !sheetName.startsWith('ТЕНДЕР —')
  ) {
    ui.alert('Открой сформированное КП или тендерное предложение.');
    return;
  }

  SpreadsheetApp.flush();

  // Даём Google Sheets дорисовать изображения перед PDF-экспортом.
  Utilities.sleep(1200);

  const lastRow = Math.max(sheet.getLastRow(), 1);

  // КП/тендер сейчас занимает A:G.
  // c1/c2 и r1/r2 ограничивают область печати,
  // чтобы в PDF не попадали лишние пустые столбцы/строки.
  const params = [
    'format=pdf',
    'size=A4',
    'portrait=true',
    'fitw=true',
    'sheetnames=false',
    'printtitle=false',
    'pagenumbers=false',
    'gridlines=false',
    'fzr=false',
    'top_margin=0.35',
    'bottom_margin=0.35',
    'left_margin=0.30',
    'right_margin=0.30',
    'attachment=true',
    'gid=' + sheet.getSheetId(),
    'r1=0',
    'c1=0',
    'r2=' + lastRow,
    'c2=7'
  ];

  const exportUrl =
    'https://docs.google.com/spreadsheets/d/' +
    ss.getId() +
    '/export?' +
    params.join('&');

  const response = UrlFetchApp.fetch(exportUrl, {
    method: 'get',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken()
    },
    muteHttpExceptions: true
  });

  const responseCode = response.getResponseCode();

  if (responseCode < 200 || responseCode >= 300) {
    throw new Error(
      'Не удалось сформировать PDF. HTTP ' +
      responseCode +
      '\n' +
      response.getContentText().slice(0, 500)
    );
  }

  const safeName = sheetName
    .replace(/[\\/:*?"<>|]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  const pdfBlob = response
    .getBlob()
    .setName(safeName + '.pdf');

  // Сохраняем PDF в ту же папку Drive, где лежит калькулятор.
  const sourceFile = DriveApp.getFileById(ss.getId());
  const parents = sourceFile.getParents();

  const folder = parents.hasNext()
    ? parents.next()
    : DriveApp.getRootFolder();

  const savedFile = folder.createFile(pdfBlob);

  const fileNameHtml = rentPdfEscapeHtml_(savedFile.getName());
  const openUrl = savedFile.getUrl();
  const downloadUrl = savedFile.getDownloadUrl();

  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;padding:18px;line-height:1.45;">' +
      '<div style="font-size:16px;font-weight:700;margin-bottom:10px;">PDF готов</div>' +
      '<div style="margin-bottom:16px;">' + fileNameHtml + '</div>' +
      '<a href="' + downloadUrl + '" target="_blank" ' +
        'style="display:inline-block;padding:10px 16px;background:#1a73e8;color:#fff;' +
        'text-decoration:none;border-radius:6px;margin-right:8px;">Скачать PDF</a>' +
      '<a href="' + openUrl + '" target="_blank" ' +
        'style="display:inline-block;padding:10px 16px;border:1px solid #dadce0;' +
        'color:#202124;text-decoration:none;border-radius:6px;">Открыть на Диске</a>' +
    '</div>'
  )
    .setWidth(430)
    .setHeight(170);

  ui.showModalDialog(html, 'Экспорт PDF');
}


function rentPdfEscapeHtml_(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
