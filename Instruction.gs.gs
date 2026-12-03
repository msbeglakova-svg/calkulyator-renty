/** Руководство пользователя. Старое имя сохранено для Menu.gs. */
function buildInstructionSheet() {
  const html = HtmlService.createHtmlOutputFromFile('Instruction')
    .setWidth(1180)
    .setHeight(760);
  SpreadsheetApp.getUi().showModelessDialog(html, 'ИНСТРУКЦИЯ · PRIMATERRA');
}
