/** Корпоративное ТКП: A — спецификация + приложение; Б — товарные блоки.
 * Требуется расширенный сервис Google Docs API (идентификатор Docs, v1).
 * Исходный лист, расчёты и шаблон не изменяются.
 */
const CORP_TKP_CFG = {
  TEMPLATE_DOC_ID: '1JP3P7CRf37_-OrWQHJbVUsDVTl7gPtbfcsl4klKXDtk',
  TIME_ZONE: 'Europe/Moscow',
  TABLE_FIRST_ROW: 5,
  TABLE_FIRST_COL: 1,
  TABLE_COLS: 7,
  PHOTO_COL_IN_TABLE: 7,
  TABLE_MARKER: '{{PRODUCT_TABLE}}',
  FONT: 'Arial',
  TEXT: '#222222',
  SHADE: '#e9edf1',
  BORDER: '#a9b2bd',
  MARGIN_LR: 63.8,
  MARGIN_TOP: 108,
  MARGIN_BOTTOM: 58
};

// Существующий пункт меню остаётся без изменений.
function createCorporateTkpFromActiveOffer() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const ui = SpreadsheetApp.getUi();
  if (!corpTkpIsOffer_(sheet)) {
    ui.alert('Открой сформированное КП или тендерное предложение.');
    return;
  }
  const html = HtmlService.createHtmlOutput(`<!DOCTYPE html><html><head><base target="_blank"><style>
    body{font:14px Arial,sans-serif;color:#202124;padding:18px;margin:0} h2{font-size:17px;margin:0 0 8px}
    .source{color:#5f6368;font-size:12px;margin:0 0 14px;overflow-wrap:anywhere}
    label{display:flex;gap:10px;align-items:flex-start;border:1px solid #dadce0;border-radius:8px;padding:12px;margin:9px 0;cursor:pointer}
    label:has(input:checked){border-color:#42658e;background:#f4f7fa} input{margin:3px 0 0;accent-color:#42658e}
    b{display:block;margin:0 0 5px} small{line-height:1.45;color:#5f6368} button,a.link{font:14px Arial;padding:10px 14px;border:0;border-radius:6px;background:#1a73e8;color:white;cursor:pointer;text-decoration:none;display:inline-block}
    button:disabled{opacity:.5;cursor:default} .secondary{background:white!important;color:#202124!important;border:1px solid #dadce0!important}
    #status{margin-top:12px;white-space:pre-wrap;overflow-wrap:anywhere;font-size:13px} #links{display:flex;gap:8px;flex-wrap:wrap;margin-top:12px}
    </style></head><body><h2>Формат ТКП на фирменном бланке</h2><p class="source">Источник: ${escapeHtml_(sheet.getName())}</p>
    <div id="options"><label><input type="radio" name="format" value="A" checked><span><b>А — Коммерческая спецификация + приложение</b><small>Сводная таблица цен, итоги, условия и техническое приложение (при наличии описаний или фото).</small></span></label>
    <label><input type="radio" name="format" value="B"><span><b>Б — Развёрнутое ТКП</b><small>Цена, фото и описание в отдельных товарных блоках. Итоги и условия в конце.</small></span></label>
    <button id="go" onclick="generate(false)">Сформировать ТКП</button> <button class="secondary" onclick="google.script.host.close()">Закрыть</button></div>
    <div id="status" role="status"></div><div id="links"></div>
    <script>
    const sheetId=${Number(sheet.getSheetId())}; let chosen='A';
    function generate(confirmTotals){
      const button=document.getElementById('go'), status=document.getElementById('status');
      chosen=document.querySelector('input[name=format]:checked').value;
      button.disabled=true;document.querySelectorAll('input').forEach(x=>x.disabled=true);status.textContent='Формирование документа…';document.getElementById('links').replaceChildren();
      google.script.run.withSuccessHandler(function(result){
        if(result.needsConfirmation){
          status.textContent=result.message; button.disabled=false;document.querySelectorAll('input').forEach(x=>x.disabled=false);
          const confirm=document.createElement('button');confirm.textContent='Использовать сумму по текущим строкам';confirm.onclick=()=>generate(true);document.getElementById('links').appendChild(confirm);return;
        }
        document.getElementById('options').style.display='none';status.textContent='ТКП готово\\n№ '+result.number+'\\nКонтрагент: '+result.counterparty+'\\nФормат: '+result.format+(result.validUntil?'\\nДействует до: '+result.validUntil:'')+(result.registryWarning?'\\n'+result.registryWarning:'');
        [['Открыть PDF',result.pdfUrl],['Открыть ТКП',result.docUrl]].forEach(function(item){const a=document.createElement('a');a.textContent=item[0];a.href=item[1];a.className='link';a.target='_blank';document.getElementById('links').appendChild(a)});
      }).withFailureHandler(function(err){status.textContent='Ошибка: '+(err.message||err);button.disabled=false;document.querySelectorAll('input').forEach(x=>x.disabled=false);}).generateCorporateTkpForSheet(sheetId,chosen,confirmTotals);
    }
    </script></body></html>`).setWidth(520).setHeight(440);
  ui.showModalDialog(html, 'Корпоративное ТКП');
}

function corpTkpIsOffer_(sheet) {
  return !!sheet && /^(КП|ТЕНДЕР)\s*—/.test(String(sheet.getName()).trim());
}

// Вызывается из диалога. ID фиксируется при его открытии, поэтому смена активного листа не подменит источник.
function generateCorporateTkpForSheet(sheetId, mode, confirmTotals) {
  if (mode !== 'A' && mode !== 'B') throw new Error('Неизвестный формат ТКП.');
  if (typeof Docs === 'undefined' || !Docs.Documents) {
    throw new Error('Подключите расширенный сервис Google Docs API (Docs, v1) в редакторе Apps Script → Сервисы.');
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheets().find(s => s.getSheetId() === Number(sheetId));
  if (!corpTkpIsOffer_(sheet)) throw new Error('Исходное КП / тендер не найдено. Откройте его заново.');
  SpreadsheetApp.flush();
  const terms = getDocumentTermsSnapshot_(sheet);
  if (!terms) throw new Error('Нет сохранённого снимка коммерческих условий. Сформируйте КП / тендер заново из расчёта.');
  // Коммерческие условия необязательны: выводим только заполненные поля.
  const snapshot = readCorporateTkpTableSnapshot_(sheet);
  const data = corpTkpBuildData_(snapshot);
  if (data.mismatch && confirmTotals !== true) {
    return {needsConfirmation:true,message:'Сохранённая строка ИТОГО отличается от суммы по текущим видимым ценам и количеству.\nВ листе: '+corpTkpMoney_(data.storedNet)+' / '+corpTkpMoney_(data.storedGross)+' руб.\nПо строкам: '+corpTkpMoney_(data.net)+' / '+corpTkpMoney_(data.gross)+' руб. (без НДС / с НДС).\nИспользовать текущие строки только для этого ТКП? Лист не изменится.'};
  }
  // Фотографии читаем только после проверки данных и подтверждения суммы.
  for (const product of data.products) {
    const cell = sheet.getRange(CORP_TKP_CFG.TABLE_FIRST_ROW + product.sourceIndex, CORP_TKP_CFG.PHOTO_COL_IN_TABLE);
    product.photo = getOfferCellImageBlob_(cell);
    const raw = snapshot.rawValues[product.sourceIndex][6];
    if (!product.photo && raw && raw.valueType === SpreadsheetApp.ValueType.IMAGE) {
      throw new Error('Не удалось загрузить фото позиции '+product.number+' ('+cell.getA1Notation()+'). Повторите попытку.');
    }
  }
  const now = new Date();
  const date = Utilities.formatDate(now, CORP_TKP_CFG.TIME_ZONE, 'dd.MM.yyyy');
  const counterparty = extractCounterpartyFromOfferSheetName_(sheet.getName());
  const validUntil = String(terms.validUntil || '').trim();
  const templateFile = DriveApp.getFileById(CORP_TKP_CFG.TEMPLATE_DOC_ID);
  // Проверка доступа к Docs API до выделения номера и создания копии.
  Docs.Documents.get(templateFile.getId(), {fields:'documentId'});
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  let number;
  try { number = nextCorporateTkpNumber_(now); } finally { lock.releaseLock(); }
  const parents = templateFile.getParents();
  const folder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const format = mode === 'A' ? 'А' : 'Б';
  const outputName = 'ТКП — '+counterparty+' — '+date+' — '+format;
  let copy = null, pdf = null;
  try {
    copy = templateFile.makeCopy(outputName, folder);
    const doc = DocumentApp.openById(copy.getId());
    const body = doc.getBody();
    const assets = corpTkpReadTemplate_(body);
    const context = {number,date,counterparty,validUntil,format,terms};
    corpTkpRender_(doc, body, assets, data, context, mode);
    doc.saveAndClose();
    // Не выдаём PDF, пока не установлены ограничения на переносы.
    corpTkpApplyPagination_(copy.getId(), mode, data, context);
    Utilities.sleep(700);
    pdf = folder.createFile(DriveApp.getFileById(copy.getId()).getAs(MimeType.PDF).setName(outputName+'.pdf'));
    // Индексация не должна отменять уже успешно выпущенный документ.
    let registryWarning = '';
    try {
      homeRegisterCorporateTkp_(sheet, copy.getId(), pdf.getId(), outputName, number, mode, now);
    } catch (indexError) {
      registryWarning = 'ТКП создано, но не внесено в реестр: ' + (indexError.message || indexError);
      console.error(registryWarning);
    }
    return {number,counterparty,validUntil,format,docUrl:copy.getUrl(),pdfUrl:pdf.getUrl(),registryWarning};
  } catch (error) {
    // Не оставляем незавершённое официальное предложение в рабочей папке.
    if (pdf) try { pdf.setTrashed(true); } catch (e) { console.error(e); }
    if (copy) try { copy.setTrashed(true); } catch (e) { console.error(e); }
    throw new Error('ТКП не сформировано. '+(error.message || error));
  }
}

function readCorporateTkpTableSnapshot_(sheet) {
  const first = CORP_TKP_CFG.TABLE_FIRST_ROW;
  const last = sheet.getLastRow();
  if (last < first+2) throw new Error('В КП нет товарных строк.');
  const range = sheet.getRange(first, 1, last-first+1, 7);
  const values = range.getDisplayValues();
  const rawValues = range.getValues();
  const total = values.findIndex((r,i) => i>0 && [r[0],r[1]].some(v => String(v).trim().toUpperCase()==='ИТОГО'));
  if (total < 0) throw new Error('Не найдена строка ИТОГО в таблице КП.');
  return {values:values.slice(0,total+1),rawValues:rawValues.slice(0,total+1),totalIndex:total};
}

function corpTkpRound_(n) { return Math.round((n+Number.EPSILON)*100)/100; }
function corpTkpMoney_(n) {
  if (!Number.isFinite(n)) return 'не указано';
  const p = corpTkpRound_(n).toFixed(2).split('.');
  return p[0].replace(/\B(?=(\d{3})+(?!\d))/g,'\u00a0')+','+p[1];
}
// Не интерпретируем неоднозначный текстовый формат чисел. КП хранит числа как Number.
function corpTkpNumeric_(value, label) {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < 0) throw new Error('Некорректное числовое значение: '+label+'. В ячейке должно быть число.');
  return value;
}
function corpTkpBuildData_(snapshot) {
  const products=[];
  let net=0,gross=0;
  for(let i=1;i<snapshot.totalIndex;i++) {
    const row=snapshot.values[i], raw=snapshot.rawValues[i];
    const name=String(row[1]||'').trim();
    if(!name) {
      if(row.slice(0,6).some(v=>String(v||'').trim())||(raw[6]&&typeof raw[6]==='object')) throw new Error('В строке '+(CORP_TKP_CFG.TABLE_FIRST_ROW+i)+' не указано наименование.');
      continue;
    }
    const number=String(row[0]||'').trim() || String(products.length+1);
    const qty=corpTkpNumeric_(raw[3], 'количество, позиция '+number);
    // Не округляем количество скрыто: если оно дробное, показываем его полностью.
    const qtyText=String(qty).replace('.',',');
    const priceNet=corpTkpRound_(corpTkpNumeric_(raw[4], 'цена без НДС, позиция '+number));
    const priceGross=corpTkpRound_(corpTkpNumeric_(raw[5], 'цена с НДС, позиция '+number));
    // Сохраняем произвольные описания; убираем только полное точное дублирование названия на первой строке.
    let description=String(row[2]||'').replace(/\r\n?/g,'\n');
    const lines=description.split('\n');
    if(lines[0].trim()===name) description=lines.slice(1).join('\n');
    description=description.trim();
    products.push({number,name,description,qty,qtyText,priceNet,priceGross,sourceIndex:i,photo:null});
    net+=corpTkpRound_(qty*priceNet); gross+=corpTkpRound_(qty*priceGross);
  }
  if(!products.length) throw new Error('Нет товарных позиций.');
  net=corpTkpRound_(net);gross=corpTkpRound_(gross);
  const total=snapshot.rawValues[snapshot.totalIndex];
  const storedNet=typeof total[4]==='number'?corpTkpRound_(total[4]):NaN;
  const storedGross=typeof total[5]==='number'?corpTkpRound_(total[5]):NaN;
  const mismatch=!Number.isFinite(storedNet)||!Number.isFinite(storedGross)||Math.abs(storedNet-net)>0.005||Math.abs(storedGross-gross)>0.005;
  if(gross<net) throw new Error('Итог с НДС меньше итога без НДС. Проверьте цены.');
  return {products,net,gross,vat:corpTkpRound_(gross-net),storedNet,storedGross,mismatch};
}

// Оригинальные реквизиты/изображение подписи берём из текущей копии шаблона, не из тестового Word.
function corpTkpReadTemplate_(body) {
  if(!body.findText('\\{\\{PRODUCT_TABLE\\}\\}')) throw new Error('В шаблоне отсутствует маркер {{PRODUCT_TABLE}}.');
  const paragraphs=body.getParagraphs();
  const texts=paragraphs.map(p=>String(p.getText()||'').trim());
  const intro=texts.find(t=>t.startsWith('ООО «ПРИМАТЕРРА»'));
  const evidence=texts.find(t=>t.startsWith('Продукция проходит'));
  const title=texts.find(t=>t==='Технико-коммерческое предложение');
  const signatureIndex=texts.findIndex(t=>t.startsWith('С уважением,'));
  if(!intro||!evidence||!title||signatureIndex<0) throw new Error('Структура фирменного шаблона изменилась: не найдено вступление, заголовок или подпись.');
  const signatureText=texts.slice(signatureIndex+1).find(t=>t.startsWith('Генеральный директор'));
  if(!signatureText) throw new Error('В шаблоне не найдена должность и ФИО подписанта.');
  const anchor=paragraphs[signatureIndex];
  const images=anchor.getPositionedImages()||[];
  const signatures=[];
  for(const image of images) signatures.push({blob:image.getBlob(),width:image.getWidth(),height:image.getHeight()});
  for(let i=0;i<anchor.getNumChildren();i++) {
    const child=anchor.getChild(i);
    if(child.getType()===DocumentApp.ElementType.INLINE_IMAGE) {
      const img=child.asInlineImage();signatures.push({blob:img.getBlob(),width:img.getWidth(),height:img.getHeight()});
    }
  }
  if(signatures.length!==1) throw new Error('Ожидалось одно оригинальное изображение печати и подписи в абзаце «С уважением,». Найдено: '+signatures.length+'.');
  return {intro,evidence:evidence.split(/(?<=\.)\s+При разработке/)[0],title,signatureText:signatureText.replace(/[\t ]+/g,' '),signature:signatures[0]};
}

function corpTkpAlign_(name) { return DocumentApp.HorizontalAlignment[name]; }
function corpTkpFormatParagraph_(p, opt) {
  opt=opt||{};
  p.setAlignment(corpTkpAlign_(opt.align||'LEFT')).setIndentStart(0).setIndentEnd(0).setIndentFirstLine(0)
    .setSpacingBefore(opt.before||0).setSpacingAfter(opt.after===undefined?3:opt.after).setLineSpacing(opt.line||1.05);
  const t=p.editAsText();
  if(t.getText().length) t.setFontFamily(CORP_TKP_CFG.FONT).setFontSize(opt.size||10).setForegroundColor(CORP_TKP_CFG.TEXT).setBold(!!opt.bold).setItalic(false);
  return p;
}
function corpTkpParagraph_(parent,text,opt) { return corpTkpFormatParagraph_(parent.appendParagraph(String(text||'')),opt); }
function corpTkpCellParagraph_(cell,text,opt) {
  const p=cell.getChild(0).asParagraph();p.setText(String(text||''));return corpTkpFormatParagraph_(p,opt);
}
function corpTkpTable_(parent, rows, widths, border) {
  const t=parent.appendTable(rows);
  t.setBorderWidth(border?0.5:0).setBorderColor(CORP_TKP_CFG.BORDER);
  widths.forEach((width,i)=>t.setColumnWidth(i,width));
  for(let r=0;r<t.getNumRows();r++) {
    const row=t.getRow(r);
    for(let c=0;c<row.getNumCells();c++) {
      const cell=row.getCell(c);
      cell.setPaddingTop(3).setPaddingBottom(3).setPaddingLeft(5).setPaddingRight(5).setVerticalAlignment(DocumentApp.VerticalAlignment.CENTER);
      corpTkpFormatCell_(cell,{size:10,after:0});
    }
  }
  return t;
}
function corpTkpFormatCell_(cell,opt) {
  for(let i=0;i<cell.getNumChildren();i++) {
    const e=cell.getChild(i);
    if(e.getType()===DocumentApp.ElementType.PARAGRAPH)corpTkpFormatParagraph_(e.asParagraph(),opt);
  }
}
function corpTkpCompactEmptyParagraphs_(container) {
  for(let i=0;i<container.getNumChildren();i++) {
    const e=container.getChild(i);
    if(e.getType()===DocumentApp.ElementType.PARAGRAPH) {
      const p=e.asParagraph();
      // Не заменяем параграфы с картинками, разрывами или другими нетекстовыми элементами.
      let textOnly=true;
      for(let j=0;j<p.getNumChildren();j++)if(p.getChild(j).getType()!==DocumentApp.ElementType.TEXT)textOnly=false;
      if(textOnly&&!p.getText().trim()&&!(p.getPositionedImages()||[]).length){
        if(!p.getText())p.setText(' ');
        corpTkpFormatParagraph_(p,{size:3,after:0});
      }
    } else if(e.getType()===DocumentApp.ElementType.TABLE) {
      const table=e.asTable();
      for(let r=0;r<table.getNumRows();r++)for(let c=0;c<table.getRow(r).getNumCells();c++)corpTkpCompactEmptyParagraphs_(table.getRow(r).getCell(c));
    }
  }
}
function corpTkpSetRow_(row, opts) {
  for(let i=0;i<row.getNumCells();i++) {
    const c=row.getCell(i);
    if(opts.shade)c.setBackgroundColor(CORP_TKP_CFG.SHADE);
    corpTkpFormatCell_(c,{size:opts.size||10,bold:!!opts.bold,after:0,align:(opts.aligns||[])[i]||'LEFT'});
  }
}
function corpTkpWidths_(width, parts) { const sum=parts.reduce((a,b)=>a+b,0);return parts.map(x=>width*x/sum); }
function corpTkpFitImage_(paragraph,blob,maxW,maxH,sourceW,sourceH) {
  const image=paragraph.appendInlineImage(blob);
  // DocumentApp uses pixels for images; table widths and page margins are points.
  const w=sourceW||image.getWidth(),h=sourceH||image.getHeight();
  if(!(w>0&&h>0))throw new Error('Изображение имеет некорректный размер.');
  const scale=Math.min(maxW*4/3/w,maxH*4/3/h);
  image.setWidth(Math.max(1,Math.floor(w*scale))).setHeight(Math.max(1,Math.floor(h*scale)));
  return image;
}
function corpTkpRender_(doc,body,assets,data,context,mode) {
  const cfg=CORP_TKP_CFG;
  body.clear(); // Только копия документа. Фирменные header/footer не затрагиваем.
  body.setMarginLeft(cfg.MARGIN_LR).setMarginRight(cfg.MARGIN_LR).setMarginTop(cfg.MARGIN_TOP).setMarginBottom(cfg.MARGIN_BOTTOM);
  const width=body.getPageWidth()-body.getMarginLeft()-body.getMarginRight();
  if(!(width>400))throw new Error('Ширина страницы шаблона недостаточна для ТКП.');
  // Docs может оставлять начальный/завершающий пустой параграф. Минимизируем его высоту.
  if(body.getNumChildren()&&body.getChild(0).getType()===DocumentApp.ElementType.PARAGRAPH) {
    corpTkpFormatParagraph_(body.getChild(0).asParagraph(),{size:2,after:0});
  }
  const meta=corpTkpTable_(body, [['№ '+context.number+'\nОт '+context.date,context.counterparty]],corpTkpWidths_(width,[1,1]),false);
  corpTkpSetRow_(meta.getRow(0),{bold:true,aligns:['LEFT','RIGHT']});
  corpTkpParagraph_(body,assets.title,{size:14,bold:true,align:'CENTER',before:5,after:7});
  corpTkpParagraph_(body,assets.intro,{after:4});
  corpTkpParagraph_(body,assets.evidence,{after:4});
  corpTkpParagraph_(body,'Предлагаем к поставке:',{bold:true,after:4});
  const appendix=mode==='A'&&data.products.some(p=>p.description||p.photo);
  if(mode==='A') {
    corpTkpParagraph_(body,'Коммерческая спецификация',{size:11,bold:true,before:3,after:4});
    corpTkpCommercialTable_(body,data.products,width);
    corpTkpFinish_(body,assets,data,context,width,appendix);
    if(appendix) {
      corpTkpParagraph_(body,'Приложение № 1 к ТКП № '+context.number+' от '+context.date,{bold:true,align:'RIGHT',after:4});
      corpTkpParagraph_(body,'Технические характеристики продукции',{size:13,bold:true,align:'CENTER',after:8});
      data.products.filter(p=>p.description||p.photo).forEach(p=>corpTkpProductBlock_(body,p,width,false));
    }
  } else {
    data.products.forEach(p=>corpTkpProductBlock_(body,p,width,true));
    corpTkpFinish_(body,assets,data,context,width,false);
  }
  corpTkpCompactEmptyParagraphs_(body);
  // Нижний колонтитул с номером. Если в шаблон вручную добавлены поля страниц, они сохраняются.
  const footer=doc.getFooter()||doc.addFooter();
  let fp=footer.getParagraphs()[0];if(!fp)fp=footer.appendParagraph('');
  const tag=fp.appendText((fp.getText().trim()?'  |  ':'')+'ТКП № '+context.number+' от '+context.date);
  tag.setFontFamily(cfg.FONT).setFontSize(8).setForegroundColor('#646b73').setBold(false);
  fp.setAlignment(corpTkpAlign_('CENTER')).setSpacingBefore(0).setSpacingAfter(0);
}
function corpTkpCommercialTable_(body,products,width) {
  const rows=[['№','Наименование','Кол-во,\nшт.','Цена за ед.\nбез НДС, руб.','Цена за ед.\nс НДС, руб.']];
  products.forEach(p=>rows.push([p.number,p.name,p.qtyText,corpTkpMoney_(p.priceNet),corpTkpMoney_(p.priceGross)]));
  const t=corpTkpTable_(body,rows,corpTkpWidths_(width,[0.8,9.3,1.5,2.5,2.5]),true);
  for(let i=0;i<t.getNumRows();i++)corpTkpSetRow_(t.getRow(i),{bold:i===0,shade:i===0,size:i===0?9:10,aligns:['CENTER','LEFT','CENTER',i===0?'CENTER':'RIGHT',i===0?'CENTER':'RIGHT']});
}
function corpTkpProductBlock_(body,p,width,withPrice) {
  const title=p.number+'. '+p.name;
  const widths=p.photo?corpTkpWidths_(width,[13.7,2.9]):[width];
  const row=p.photo?[title,'']:[title];
  const table=corpTkpTable_(body,[row],widths,false);
  corpTkpSetRow_(table.getRow(0),{bold:true,shade:true,size:11});
  const nameCell=table.getRow(0).getCell(0);
  if(withPrice) {
    const priceText='Количество: '+p.qtyText+' шт.   |   Без НДС: '+corpTkpMoney_(p.priceNet)+' руб./ед.   |   С НДС: '+corpTkpMoney_(p.priceGross)+' руб./ед.';
    const pp=corpTkpParagraph_(nameCell,priceText,{size:10,before:4,after:0});
    const t=pp.editAsText();['Количество:','Без НДС:','С НДС:'].forEach(label=>{const start=priceText.indexOf(label);if(start>=0)t.setBold(start,start+label.length-1,true);});
  }
  if(p.photo) {
    const photo=table.getRow(0).getCell(1).getChild(0).asParagraph();
    corpTkpFormatParagraph_(photo,{align:'CENTER',after:0});
    corpTkpFitImage_(photo,p.photo,widths[1]-10,76);
  }
  if(p.description) {
    // Не анализируем и не переписываем технические требования. Каждая строка — самостоятельный абзац.
    const lines=p.description.split('\n');
    lines.forEach((line,i)=>{
      if(!line.trim()){corpTkpParagraph_(body,' ',{size:3,after:0});return;}
      // Только визуальное выделение известных коротких заголовков, не обязательное для генерации.
      const heading=/^(?:[•\s]*)(Отличительные свойства|Рабочие компоненты|Ухаживающие компоненты|Ухаживающие компонеты|Область применения)\s*:?$/i.test(line.trim());
      corpTkpParagraph_(body,line,{bold:heading,before:i===0?4:0,after:2});
    });
  }
  corpTkpParagraph_(body,' ',{size:3,after:4});
}
function corpTkpTermLines_(context) {
  const t=context.terms || {};
  const lines=[];
  const add=(label,value)=>{
    const text=String(value == null ? '' : value).trim();
    if(text)lines.push([label,text]);
  };
  add('Условия доставки',t.deliveryTerms);
  add('Условия оплаты',t.paymentTerms);
  add('Срок поставки',t.deliveryDeadline);
  const validUntil=String(context.validUntil || '').trim();
  if(validUntil)add('Срок действия предложения','до '+validUntil+' г.');
  return lines;
}
function corpTkpTerm_(parent,label,value) {
  const p=corpTkpParagraph_(parent,label+': '+String(value),{before:2,after:2});
  p.editAsText().setBold(0,label.length,true);
}
function corpTkpFinish_(body,assets,data,context,width,appendix) {
  const terms=corpTkpTermLines_(context);
  // Не допускаем, чтобы сверхдлинные условия сделали неделимый блок больше страницы.
  // Обычные условия внутри блока; объёмные — непосредственно перед ним, целиком.
  const longTerms=terms.reduce((s,t)=>s+String(t[1]).length,0)>850 || terms.some(t=>String(t[1]).split('\n').length>6);
  if(longTerms) terms.forEach(t=>corpTkpTerm_(body,t[0],t[1]));
  const outer=corpTkpTable_(body,[['Общая стоимость предложения']],[width],false);
  const cell=outer.getRow(0).getCell(0);
  cell.setPaddingTop(4).setPaddingBottom(3).setPaddingLeft(0).setPaddingRight(0);
  corpTkpCellParagraph_(cell,'Общая стоимость предложения',{size:11,bold:true,after:3});
  const vatRate=typeof RENT_CFG!=='undefined'&&Number.isFinite(RENT_CFG.VAT)?Math.round(RENT_CFG.VAT*10000)/100:null;
  // Сумма НДС — разность фактических итогов, а не новый расчёт по ставке.
  const vatLabel='НДС'+(vatRate===null||Math.abs(data.vat-data.net*vatRate/100)>data.products.reduce((n,p)=>n+p.qty*0.012,0)+0.01?'':' '+vatRate+'%')+' (в составе итоговой стоимости)';
  const totals=corpTkpTable_(cell,[['Стоимость без НДС',corpTkpMoney_(data.net)+' руб.'],[vatLabel,corpTkpMoney_(data.vat)+' руб.'],['Итого с НДС',corpTkpMoney_(data.gross)+' руб.']],corpTkpWidths_(width-2,[0.64,0.36]),true);
  for(let i=0;i<3;i++)corpTkpSetRow_(totals.getRow(i),{bold:i===2,shade:i===2,size:i===2?11:10,aligns:['LEFT','RIGHT']});
  if(!longTerms)terms.forEach(t=>corpTkpTerm_(cell,t[0],t[1]));
  if(appendix)corpTkpParagraph_(cell,'Приложение № 1 — технические характеристики продукции.',{size:9,after:2});
  corpTkpParagraph_(cell,'ТКП № '+context.number+' от '+context.date+' · '+context.counterparty,{size:9,bold:true,before:3,after:3});
  // Inline, а не плавающий объект: картинка участвует в расчёте высоты строки.
  corpTkpParagraph_(cell,'С уважением,',{after:2});
  corpTkpParagraph_(cell,assets.signatureText,{bold:true,after:0});
  const p=corpTkpParagraph_(cell,'',{align:'CENTER',after:0});
  corpTkpFitImage_(p,assets.signature.blob,200,125,assets.signature.width,assets.signature.height);
}

// Docs API: закрепляем шапку, запрещаем разрыв компактных строк и завершающего блока.
// Длинные технические описания остаются обычными параграфами и могут переноситься.
function corpTkpApiText_(content) {
  return (content||[]).map(e=>e.paragraph?(e.paragraph.elements||[]).map(x=>x.textRun?x.textRun.content:'').join(''):e.table?e.table.tableRows.map(r=>r.tableCells.map(c=>corpTkpApiText_(c.content)).join(' ')).join('\n'):'').join('');
}
function corpTkpPaginationRequests_(resource,mode,data,context) {
  const requests=[];let finishCount=0,commercialCount=0;
  const body=(resource.body&&resource.body.content)||[];
  const titles=new Map(data.products.map(p=>[p.number+'. '+p.name,p]));
  const keep=(e,style)=>{if(e.startIndex!==undefined&&e.endIndex>e.startIndex)requests.push({updateParagraphStyle:{range:{startIndex:e.startIndex,endIndex:e.endIndex},paragraphStyle:style,fields:Object.keys(style).join(',')}});};
  for(const e of body) {
    if(e.table) {
      const rows=e.table.tableRows||[];if(!rows.length)continue;
      const first=corpTkpApiText_(rows[0].tableCells[0].content).trim();
      const firstLine=first.split('\n')[0].trim();
      const isFinish=firstLine==='Общая стоимость предложения';
      const isCommercial=mode==='A'&&first==='№'&&rows[0].tableCells.length===5;
      // Товарный заголовок может содержать перевод строки в исходном наименовании.
      const matchedProduct=Array.from(titles).find(([t])=>first===t||first.startsWith(t+'\n'));
      const isProduct=!!matchedProduct;
      const isMeta=firstLine==='№ '+context.number;
      if(isFinish||isCommercial||isProduct||isMeta) {
        requests.push({updateTableRowStyle:{tableStartLocation:{index:e.startIndex},tableRowStyle:{preventOverflow:true},fields:'preventOverflow'}});
        if(isFinish)finishCount++;
        if(isCommercial){commercialCount++;requests.push({pinTableHeaderRows:{tableStartLocation:{index:e.startIndex},pinnedHeaderRowsCount:1}});}
      }
      if(isProduct) {
        // Внутри таблицы связываем строки заголовка; описания не склеиваем в одну гигантскую страницу.
        for(const c of rows[0].tableCells) for(const child of c.content||[]) if(child.paragraph)keep(child,{keepLinesTogether:true,keepWithNext:!!matchedProduct[1].description});
      }
    } else if(e.paragraph) {
      const text=corpTkpApiText_([e]).trim();
      if(text==='Технико-коммерческое предложение'||text==='Предлагаем к поставке:'||text==='Коммерческая спецификация'||text==='Технические характеристики продукции')keep(e,{keepWithNext:true,keepLinesTogether:true});
      else if(text==='Приложение № 1 к ТКП № '+context.number+' от '+context.date)keep(e,{pageBreakBefore:true,keepWithNext:true,keepLinesTogether:true});
      else if(/^(?:[•\s]*)(Отличительные свойства|Рабочие компоненты|Ухаживающие компоненты|Ухаживающие компонеты|Область применения)\s*:?$/i.test(text))keep(e,{keepWithNext:true,keepLinesTogether:true});
      else if(text)keep(e,{avoidWidowAndOrphan:true});
    }
  }
  if(finishCount!==1||(mode==='A'&&commercialCount!==1))throw new Error('Не найден завершающий блок или коммерческая таблица для настройки переносов.');
  return requests;
}
function corpTkpApplyPagination_(id,mode,data,context) {
  const resource=Docs.Documents.get(id,{fields:'body(content),revisionId'});
  const requests=corpTkpPaginationRequests_(resource,mode,data,context);
  const batch={requests};if(resource.revisionId)batch.writeControl={requiredRevisionId:resource.revisionId};
  Docs.Documents.batchUpdate(batch,id);
  // Проверяем, что запрет разрыва завершающего блока реально записался до экспорта PDF.
  const verified=Docs.Documents.get(id,{fields:'body(content)'});
  const finish=(verified.body.content||[]).find(e=>e.table&&corpTkpApiText_(e.table.tableRows[0].tableCells[0].content).trim().startsWith('Общая стоимость предложения'));
  if(!finish||!finish.table.tableRows[0].tableRowStyle||finish.table.tableRows[0].tableRowStyle.preventOverflow!==true)throw new Error('Google Docs не подтвердил запрет разрыва блока итогов и подписи. PDF не создан.');
}


function removeCorporateParagraphStartingWith_(body, prefix) {
  const target = String(prefix || '').trim();

  if (!body || !target) {
    return false;
  }

  for (let i = body.getNumChildren() - 1; i >= 0; i--) {
    const child = body.getChild(i);

    if (child.getType() !== DocumentApp.ElementType.PARAGRAPH) {
      continue;
    }

    const paragraph = child.asParagraph();
    const text = String(paragraph.getText() || '').trim();

    if (text.indexOf(target) === 0) {
      paragraph.removeFromParent();
      return true;
    }
  }

  return false;
}



function getCorporateTkpDeliveryText_(sheet) {
  const config =
    getSheetConfig_(sheet);

  const terms =
    config.deliveryTerms || {};

  const type =
    String(
      terms.type || ''
    ).trim();

  const pickupAddress =
    (
      typeof DELIVERY_TERMS_CFG !== 'undefined' &&
      DELIVERY_TERMS_CFG.PICKUP_ADDRESS
    )
      ? DELIVERY_TERMS_CFG.PICKUP_ADDRESS
      : 'Московская область, г.о. Люберцы, п. Томилино, ул. Гаршина, д. 11.';


  if (
    type === 'PICKUP' ||
    (
      !type &&
      Number(config.deliveryTotal || 0) === 0
    )
  ) {
    return (
      'доставка осуществляется силами и за счёт Заказчика ' +
      'путём самовывоза со склада Поставщика по адресу: ' +
      pickupAddress
    );
  }


  if (type === 'MOSCOW') {
    const address =
      String(
        terms.address || ''
      ).trim();

    return address
      ? (
          'доставка осуществляется силами и за счёт Поставщика ' +
          'по адресу: ' +
          address +
          '.'
        )
      : 'доставка осуществляется силами и за счёт Поставщика.';
  }


  if (type === 'TO_TK') {
    const tkName =
      String(
        terms.tkName || ''
      ).trim();

    const address =
      String(
        terms.address || ''
      ).trim();

    let result =
      'доставка осуществляется силами и за счёт Поставщика ' +
      'до терминала транспортной компании';

    if (tkName) {
      result +=
        ' «' +
        tkName +
        '»';
    }

    if (address) {
      result +=
        ' по адресу: ' +
        address;
    }

    return result + '.';
  }


  if (type === 'BY_TK') {
    const tkName =
      String(
        terms.tkName || ''
      ).trim();

    const destination =
      String(
        terms.destination || ''
      ).trim();

    let result =
      'доставка осуществляется транспортной компанией';

    if (tkName) {
      result +=
        ' «' +
        tkName +
        '»';
    }

    if (destination) {
      result +=
        ' до ' +
        destination;
    }

    return result + '.';
  }


  // Если условия ещё не выбраны — не выдумываем их.
  return 'условия доставки не заданы.';
}


function getOfferCellImageBlob_(cell) {
  try {
    const value =
      cell.getValue();

    if (
      value &&
      value.valueType ===
        SpreadsheetApp.ValueType.IMAGE &&
      typeof value.getContentUrl ===
        'function'
    ) {
      const url =
        value.getContentUrl();

      if (!url) {
        return null;
      }

      const response =
        UrlFetchApp.fetch(
          url,
          {
            method: 'get',
            followRedirects: true,
            muteHttpExceptions: true
          }
        );

      const code =
        response.getResponseCode();

      if (
        code >= 200 &&
        code < 300
      ) {
        return response.getBlob();
      }
    }
  } catch (error) {
    console.error(
      'Не удалось прочитать фото из ' +
      cell.getA1Notation(),
      error
    );
  }

  return null;
}


function replaceParagraphStartingWith_(
  body,
  prefix,
  replacement
) {
  const paragraphs =
    body.getParagraphs();

  for (
    let i = 0;
    i < paragraphs.length;
    i++
  ) {
    const paragraph =
      paragraphs[i];

    const text =
      String(
        paragraph.getText()
      ).trim();

    if (
      text.startsWith(prefix)
    ) {
      paragraph.setText(
        replacement
      );

      return true;
    }
  }

  return false;
}


function extractCounterpartyFromOfferSheetName_(
  sheetName
) {
  let name =
    String(sheetName || '')
      .replace(
        /^(КП|ТЕНДЕР)\s*—\s*/i,
        ''
      )
      .trim();

  name =
    name.replace(
      /\s*—\s*\d{2}\.\d{2}\.\d{4}\s*$/,
      ''
    ).trim();

  return name || 'Контрагент';
}


function nextCorporateTkpNumber_(date) {
  const props =
    PropertiesService
      .getDocumentProperties();

  const current =
    Number(
      props.getProperty(
        'CORP_TKP_SEQUENCE'
      )
    ) || 0;

  const next =
    current + 1;

  props.setProperty(
    'CORP_TKP_SEQUENCE',
    String(next)
  );

  const serial =
    String(next).padStart(
      3,
      '0'
    );

  const datePart =
    Utilities.formatDate(
      date,
      CORP_TKP_CFG.TIME_ZONE,
      'dd.MM.yy'
    );

  return (
    serial +
    '-' +
    datePart +
    '-ПТ'
  );
}


function escapeReplacementText_(
  value
) {
  return String(value || '')
    .replace(/\\/g, '\\\\')
    .replace(/\$/g, '\\$');
}


function escapeHtml_(value) {
  return String(value || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
