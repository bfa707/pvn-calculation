/**
 * Invoice Master — v2025-12-10-Final-CleanG (PATCHED)
 * ИСПРАВЛЕНИЯ:
 * 1. STATUS: Исправлена ошибка scriptProps is not defined.
 * 2. STATUS: В B8 (Настройки) можно вставлять полную ссылку на таблицу.
 * 3. Логика восстановления сумм и очистки ошибок сохранена.
 * 4. STATUS: Исправлен дубляж сумм в статусе оплаты (дедупликация по amount+date).
 */

const IM_CONST = {
  QUEUE_SHEET: '_IM_Queue',
  LOG_SHEET: '_IM_Log',
  PROP_TOTAL_FILES_ALL: 'IM_TOTAL_FILES_ALL',
  NAME_REGEX: /R(\d+)[-\s_ ]?(\d{1,})([A-Za-zА-Яа-я0-9\/\-]*)/i,
  REFUND_MARKERS: ['atmaks','atgriez','atgriezt','otmen','otmena','otkaz','отмен','отмена','отказ'],
  
  OUT_START_ROW: 3, 
  PDF_MIME: 'application/pdf',
  MAX_EXEC_TIME: 1000 * 60 * 4, 

  COLOR_BG_RED:   '#ffdede',
  COLOR_BG_BLUE:  '#d9f2ff',
  COLOR_BG_GREEN: '#d9f2d9',
  
  // Цвета шрифта
  TEXT_RED: '#cc0000',      // Красный
  TEXT_BURGUNDY: '#800020', // Бордовый
  TEXT_GREEN: '#008000',    // Зеленый
  
  PROP_SYNC_STOP: 'SYNC_STOP_FLAG',
  PROP_SYNC_LAST_ROW: 'SYNC_LAST_ROW'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Инвойсы')
    .addItem('▶️ Старт импорта (Сканирование)', 'IM_start')
    .addItem('⏯️ Продолжить импорт', 'IM_continue')
    .addSeparator()
    .addItem('💰 Проставить статусы оплат', 'STATUS_run')
    .addSeparator()
    .addSubMenu(SpreadsheetApp.getUi().createMenu('🔧 Инструменты')
        .addItem('Синхронизация дат (A -> B3)', 'SYNC_start')
        .addItem('⏯️ Продолжить синхронизацию дат', 'SYNC_continue')
        .addItem('Очистить лог', 'IM_clearLog'))
    .addToUi();
}

// ==========================================
// ЧАСТЬ 1: ПРОСТАВЛЕНИЕ СТАТУСОВ (ИСПРАВЛЕНО)
// ==========================================

function STATUS_run() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();
  const settings = ss.getSheetByName('Настройки');
  if (!settings) { ui.alert('Нет листа "Настройки"'); return; }
  
  // Получаем ссылку или ID из B8
  const sourceUrlOrId = String(settings.getRange('B8').getValue() || '').trim();
  if (!sourceUrlOrId) { ui.alert('В ячейке B8 (Настройки) нет ссылки на таблицу с оплатами.'); return; }
  
  // Извлекаем ID, если это ссылка
  const sourceId = extractIdFromLink_(sourceUrlOrId) || sourceUrlOrId;
  
  try {
    ss.toast('🚀 Открываю файл оплат...', 'Статусы', 60);
    
    // Проверка доступа к файлу
    try {
      SpreadsheetApp.openById(sourceId);
    } catch (e) {
      ui.alert('Не удалось открыть файл оплат.\nПроверьте ссылку в B8 и доступ к файлу.\nID: ' + sourceId);
      return;
    }

    const paymentMap = buildPaymentMapMultiRow_(sourceId);
    
    if (Object.keys(paymentMap).length === 0) {
      ss.toast('⚠️ В файле оплат не найдено подходящих записей.', 'Статусы');
      return;
    }
    
    ss.toast(`✅ Найдено записей: ${Object.keys(paymentMap).length}. Сверка...`, 'Статусы', 60);
    
    const out = ss.getSheets()[0];
    const lastRow = out.getLastRow();
    if (lastRow < IM_CONST.OUT_START_ROW) {
      ss.toast('Таблица инвойсов пуста.', 'Статусы');
      return;
    }
    
    // Читаем диапазон: B(Inv), C(Sum), D(Vat), E(Net), F(Stat), G(ErrorText)
    // Индексы: 0=B, 1=C, 2=D, 3=E, 4=F(skip), 5=G
    const rangeData = out.getRange(IM_CONST.OUT_START_ROW, 2, lastRow - IM_CONST.OUT_START_ROW + 1, 6);
    const dataValues = rangeData.getValues();
    
    // Статусы (F) для записи RichText
    const rangeStat = out.getRange(IM_CONST.OUT_START_ROW, 6, lastRow - IM_CONST.OUT_START_ROW + 1, 1);
    const currentRich = rangeStat.getRichTextValues(); 

    const richTextUpdates = [];
    const notesUpdates = [];
    const cdeUpdates = []; // Суммы (C, D, E)
    const gUpdates = [];   // Ошибки (G) - для очистки
    
    let updatedCount = 0;
    let sumFixedCount = 0;

    for (let i = 0; i < dataValues.length; i++) {
      const rawNum = String(dataValues[i][0]).trim(); // Col B
      let rawInvSum = dataValues[i][1];               // Col C
      let rawVat = dataValues[i][2];                  // Col D
      let rawNet = dataValues[i][3];                  // Col E
      const colG_Text = String(dataValues[i][5] || ''); // Col G
      
      if (!rawNum) {
        richTextUpdates.push([currentRich[i][0]]);
        notesUpdates.push([null]);
        cdeUpdates.push([rawInvSum, rawVat, rawNet]); 
        gUpdates.push([colG_Text]); 
        continue;
      }
      
      const key = normalizeInvoiceKey_(rawNum);
      
      if (paymentMap[key]) {
        const records = paymentMap[key];
        
        // --- ЛОГИКА ВОССТАНОВЛЕНИЯ СУММЫ И ОЧИСТКИ G ---
        let isFixed = false;
        
        if (colG_Text.toLowerCase().indexOf('пропущен') !== -1) {
             const sourceSum = records[0].invoiceSumFromSource;
             
             if (typeof sourceSum === 'number' && sourceSum > 0) {
               // 1. Обновляем локальные переменные для расчетов
               rawInvSum = sourceSum;
               const newNet = Math.round((sourceSum / 1.21) * 100) / 100;
               const newVat = Math.round((sourceSum - newNet) * 100) / 100;
               rawNet = newNet;
               rawVat = newVat;
               
               // Записываем новые суммы
               cdeUpdates.push([rawInvSum, rawVat, rawNet]);
               // ОЧИЩАЕМ колонку G (удаляем ошибку)
               gUpdates.push(['']); 
               
               sumFixedCount++;
               isFixed = true;
             } else {
               // Суммы нет в источнике - оставляем как было
               cdeUpdates.push([dataValues[i][1], dataValues[i][2], dataValues[i][3]]);
               gUpdates.push([colG_Text]);
             }
        } else {
           // Не ошибка "пропущен" - оставляем как было
           cdeUpdates.push([dataValues[i][1], dataValues[i][2], dataValues[i][3]]);
           gUpdates.push([colG_Text]);
        }
        
        let statusText = '';
        let textColor = IM_CONST.TEXT_GREEN;
        let isError = false;
        let noteText = null;

        // --- 1. ТЕКСТ СТАТУСА (F) ---
        const errorRecord = records.find(r => r.isError);
        
        if (errorRecord) {
          statusText = errorRecord.rawStatus;
          isError = true;
          if (statusText.toLowerCase().indexOf('больше') !== -1) {
            textColor = IM_CONST.TEXT_BURGUNDY;
          } else {
            textColor = IM_CONST.TEXT_RED;
          }
        } else {
          // --- ИСПРАВЛЕНИЕ: дедупликация по ключу amount+date ---
          const seen = new Set();
          const uniqueRecords = records.filter(p => {
            const dedupKey = `${p.amount}_${p.date}`;
            if (seen.has(dedupKey)) return false;
            seen.add(dedupKey);
            return true;
          });

          if (uniqueRecords.length === 1) {
            statusText = uniqueRecords[0].amount
              ? `✓ оплачен ${uniqueRecords[0].amount}(${uniqueRecords[0].date})`
              : `✓ оплачен (${uniqueRecords[0].date})`;
          } else {
            const parts = uniqueRecords.map(p => p.amount ? `${p.amount}(${p.date})` : `${p.date}`);
            statusText = `✓ оплачен (${parts.join(' + ')})`;
          }
        }
        
        // --- 2. RICHTEXT (F) ---
        const builder = SpreadsheetApp.newRichTextValue().setText(statusText);
        if (isError) {
          builder.setTextStyle(0, statusText.length, SpreadsheetApp.newTextStyle().setForegroundColor(textColor).build());
        } else {
          builder.setTextStyle(0, statusText.length, SpreadsheetApp.newTextStyle().setForegroundColor(IM_CONST.TEXT_GREEN).build());
          const negativeRegex = /-\d+([.,]\d+)?/g;
          let match;
          while ((match = negativeRegex.exec(statusText)) !== null) {
            const start = match.index;
            const end = start + match[0].length;
            builder.setTextStyle(start, end, SpreadsheetApp.newTextStyle().setForegroundColor(IM_CONST.TEXT_RED).build());
          }
        }
        
        richTextUpdates.push([builder.build()]);

        // --- 3. ПРИМЕЧАНИЕ (NOTE) ---
        if (isError) {
          let invSumVal = 0;
          if (typeof rawInvSum === 'number') {
            invSumVal = rawInvSum;
          } else {
            const parsed = parseFloat(String(rawInvSum).replace(',','.'));
            if (!isNaN(parsed)) invSumVal = parsed;
          }
          
          let totalPaid = 0;
          const paymentLines = [];
          
          records.forEach(p => {
            let amt = 0;
            if (p.amount) amt = p.amount;
            totalPaid += amt;
            paymentLines.push(`- ${p.date} ${amt} EUR;`);
          });

          const diff = totalPaid - invSumVal;
          const diffAbs = Math.abs(diff).toFixed(2);
          const totalPaidStr = totalPaid.toFixed(2);
          const invSumStr = invSumVal.toFixed(2);
          
          const compareWord = (totalPaid > invSumVal) ? 'больше' : 'меньше';

          noteText = `Сумма в инвойсе ${rawNum}: ${invSumStr} EUR\n\n` +
                     `По этому номеру инвойса клиент сделал платежи:\n` +
                     `${paymentLines.join('\n')}\n\n` +
                     `Итого заплатил ${totalPaidStr} Eur, что ${compareWord} суммы инвойса на: ${diffAbs} Eur.\n\n` +
                     `Возможно, неправильно указал номер инвойса!`;
        }
        
        notesUpdates.push([noteText]);
        updatedCount++;

      } else {
        // Нет в оплатах
        richTextUpdates.push([currentRich[i][0]]);
        notesUpdates.push([null]);
        cdeUpdates.push([dataValues[i][1], dataValues[i][2], dataValues[i][3]]);
        gUpdates.push([colG_Text]);
      }
    }
    
    ss.toast('💾 Записываю данные...', 'Статусы');
    
    // 1. Суммы (C, D, E)
    if (sumFixedCount > 0) {
      out.getRange(IM_CONST.OUT_START_ROW, 3, cdeUpdates.length, 3).setValues(cdeUpdates);
      out.getRange(IM_CONST.OUT_START_ROW, 3, cdeUpdates.length, 3).setNumberFormat('#,##0.00');
    }
    
    // 2. Колонка G (Очистка ошибок)
    if (gUpdates.length > 0) {
      out.getRange(IM_CONST.OUT_START_ROW, 7, gUpdates.length, 1).setValues(gUpdates);
    }

    // 3. Статусы и примечания (F)
    rangeStat.setRichTextValues(richTextUpdates);
    rangeStat.setNotes(notesUpdates);

    ss.toast(`🎉 Готово! Обновлено статусов: ${updatedCount}. Восстановлено инвойсов: ${sumFixedCount}.`, 'Успех', 10);
    
  } catch (e) {
    ss.toast('Ошибка: ' + e.message, 'Error', 10);
    console.error(e);
  }
}

function buildPaymentMapMultiRow_(sourceId) {
  const sourceSS = SpreadsheetApp.openById(sourceId);
  const sheets = sourceSS.getSheets();
  const map = {};
  
  const regexOk = /^✓\s*Ok/i;
  const regexError = /^✗\s*перевела/i; 
  
  sheets.forEach(sheet => {
    const range = sheet.getDataRange();
    const data = range.getValues();
    let currentDate = '';
    
    for (let r = 0; r < data.length; r++) {
      const row = data[r];
      const valA = row[0]; // Date OR Amount
      const valC = String(row[2] || '').trim(); // Invoice Num
      const valD = row[3]; // Invoice Sum (Source Col D)
      const valE = String(row[4] || '').trim(); // Status
      
      const hasInvoice = (valC.length >= 3); 
      
      if (!hasInvoice) {
        const dateInA = parseAnyDate_(valA);
        if (dateInA) {
          currentDate = Utilities.formatDate(dateInA, Session.getScriptTimeZone(), 'dd.MM');
        }
        continue;
      }
      
      const isOk = regexOk.test(valE);
      const isErr = regexError.test(valE);
    
      if (isOk || isErr) {
        const key = normalizeInvoiceKey_(valC);
        if (!key) continue;
        if (!map[key]) map[key] = [];
        
        let amount = 0;
        if (typeof valA === 'number') {
          amount = valA;
        } else {
          const num = parseFloat(String(valA).replace(',','.'));
          if (!isNaN(num)) amount = num;
        }

        let invSumSource = 0;
        const dNum = parseFloat(String(valD).replace(',','.').replace(/\s/g,''));
        if (!isNaN(dNum)) invSumSource = dNum;

        map[key].push({
          date: currentDate || '??.??',
          amount: amount,
          invoiceSumFromSource: invSumSource,
          rawStatus: valE,
          isError: isErr
        });
      }
    }
  });
  
  return map;
}

function normalizeInvoiceKey_(str) {
  const digits = str.replace(/\D/g, '');
  if (!digits) return null;
  if (digits.length > 5) return digits.substring(digits.length - 5);
  return digits;
}


// ==========================================
// ЧАСТЬ 2: СКАНЕР ИНВОЙСОВ (IM)
// ==========================================

function IM_start() {
  const t0 = Date.now();
  const ss = SpreadsheetApp.getActive();
  ss.toast('🚀 Начинаю сканирование папки...', 'Старт', 10);

  const settings = ss.getSheetByName('Настройки');
  if (!settings) throw new Error('Не найден лист "Настройки".');
  const folderId = String(settings.getRange('B7').getValue() || '').trim();
  if (!folderId) throw new Error('В B7 должен быть ID папки с инвойсами.');

  ensureLogSheet_();
  log_('start', 'IM_start', { folderId });
  
  const queue = ensureQueueSheet_();
  queue.clearContents();
  queue.getRange(1,1,1,8).setValues([[ 'id','name','mime','status','error','ts','prefix','seqRaw' ]]);

  const root = DriveApp.getFolderById(folderId);
  const files = getAllFilesRecursive_(root);
  
  ss.toast(`📂 Найдено файлов: ${files.length}. Формирую очередь...`, 'Сканирование', 5);

  let totalFilesAll = 0;
  const batch = [];
  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm:ss');
  
  for (var i=0;i<files.length;i++){
    const f = files[i];
    const mime = f.getMimeType();
    if (mime === 'application/vnd.google-apps.shortcut' || mime === MimeType.GOOGLE_APPS_FOLDER) continue;
    
    totalFilesAll++;
    const name = f.getName();
    const id = f.getId();
    
    const m = String(name).match(IM_CONST.NAME_REGEX);
    const prefix = m ? m[1] : '';
    const seqRaw = m ? m[2] : '';
    
    batch.push([id, name, mime, '', '', nowStr, prefix, seqRaw]);
    if (batch.length === 500) { appendRows_(queue, batch); batch.length = 0; }
  }
  if (batch.length) appendRows_(queue, batch);
  PropertiesService.getDocumentProperties().setProperty(IM_CONST.PROP_TOTAL_FILES_ALL, String(totalFilesAll));
  const out = ss.getSheets()[0]; 
  const last = Math.max(out.getLastRow(), IM_CONST.OUT_START_ROW);
  if (last >= IM_CONST.OUT_START_ROW) {
    const rowsToClear = last - IM_CONST.OUT_START_ROW + 1;
    out.getRange(IM_CONST.OUT_START_ROW, 1, rowsToClear, 8).clearContent().setBackground(null);
    out.getRange(IM_CONST.OUT_START_ROW, 1, rowsToClear, 8).clearNote();
  }
  out.getRange('I8').clearContent().clearNote();

  ss.toast('✅ Очередь создана. Начинаю обработку...', 'Старт', 5);
  log_('finish', 'IM_start', { totalFilesAll }, Date.now()-t0);
  
  IM_buildAndWrite();
}

function IM_continue() {
  SpreadsheetApp.getActive().toast('🔄 Возобновляю работу сканера...', 'Продолжить', 5);
  return IM_buildAndWrite();
}

function IM_buildAndWrite() {
  const t0 = Date.now();
  ensureLogSheet_();
  log_('start', 'IM_buildAndWrite');

  const ss = SpreadsheetApp.getActive();
  const queue = ensureQueueSheet_();
  const out = ss.getSheets()[0];

  const lastRow = queue.getLastRow();
  if (lastRow < 2) { 
    ss.toast('⚠️ Очередь пуста или обработана.', 'Финиш');
    return; 
  }
  
  const data = queue.getRange(2,1,lastRow-1,8).getValues(); 
  
  const candidates = [];
  let alreadyDoneCount = 0;
  for (var i=0;i<data.length;i++){
    const id = data[i][0], name = data[i][1], mime = data[i][2], status = data[i][3];
    const m = String(name).match(IM_CONST.NAME_REGEX);
    if (!m) continue; 
    
    if (!(mime === MimeType.GOOGLE_SHEETS || mime === IM_CONST.PDF_MIME)) continue;
    
    const seqRaw = m[2];
    const seqNum = parseInt(seqRaw,10);
    if (!isFinite(seqNum)) continue;

    if (status === 'done') alreadyDoneCount++;
    candidates.push({
      row: i+2, 
      id: String(id), 
      name: String(name), 
      mime: String(mime), 
      prefix: m[1], 
      seqRaw: seqRaw, 
      suffix: (m[3]||''), 
      seqNum: seqNum,
      status: status
    });
  }

  candidates.sort(function(a,b){
    if (a.prefix !== b.prefix) return Number(a.prefix) - Number(b.prefix);
    return a.seqNum - b.seqNum;
  });
  const seenBase = {}; 
  
  let outRow = Math.max(out.getLastRow()+1, IM_CONST.OUT_START_ROW);
  if (outRow === IM_CONST.OUT_START_ROW && out.getRange(IM_CONST.OUT_START_ROW,1,1,7).isBlank() === false) {
      outRow = out.getLastRow()+1;
  } else if (out.getLastRow() < IM_CONST.OUT_START_ROW) {
      outRow = IM_CONST.OUT_START_ROW;
  }

  let processedInThisRun = 0;
  const totalToProcess = candidates.length - alreadyDoneCount;
  let lastPrefix = null;
  let lastSeqNum = null;
  for (var k=0; k<candidates.length; k++){
    
    if (Date.now() - t0 > IM_CONST.MAX_EXEC_TIME) {
      const msg = `⏳ ПАУЗА!\nВремя вышло. Обработано: ${processedInThisRun}. Нажмите 'Продолжить импорт'.`;
      ss.toast(msg, 'Тайм-аут', -1);
      log_('timeout', 'IM_buildAndWrite', { processedInThisRun });
      return;
    }

    const c = candidates[k];
    const currentPrefix = c.prefix;
    const currentSeqNum = c.seqNum;
    // --- Заполнение пропусков ---
    if (lastPrefix === currentPrefix && lastSeqNum !== null) {
      if (currentSeqNum > lastSeqNum + 1) {
        if (c.status !== 'done') {
          const diff = currentSeqNum - lastSeqNum;
          for (let m = 1; m < diff; m++) {
            const missingNum = lastSeqNum + m;
            const missingName = 'R' + currentPrefix + '-' + String(missingNum).padStart(3, '0');
            out.getRange(outRow, 1, 1, 7).setValues([[ '', missingName, '', '', '', '', '✗ номер инвойса пропущен' ]]);
            out.getRange(outRow, 7).setFontColor(IM_CONST.TEXT_RED).setFontWeight('bold');
            out.getRange(outRow, 1, 1, 7).setHorizontalAlignment('center').setVerticalAlignment('middle');
            outRow++;
          }
        }
      }
    }
    lastPrefix = currentPrefix;
    lastSeqNum = currentSeqNum;

    if (c.status === 'done') continue; 

    const baseKey = 'R' + c.prefix + '-' + String(c.seqRaw).padStart(3,'0') + c.suffix;
    const isDup = !!seenBase[baseKey]; 
    seenBase[baseKey] = true;

    try {
      const link = (c.mime === MimeType.GOOGLE_SHEETS) ?
                   SpreadsheetApp.openById(c.id).getUrl() : 
                   ('https://docs.google.com/file/d/' + c.id + '/view');
      const invoiceNumberDisplay = 'R' + c.prefix + '-' + String(c.seqRaw).padStart(3,'0') + c.suffix;
      const lower = c.name.toLowerCase();
      const isRefund = IM_CONST.REFUND_MARKERS.some(function(x){ return lower.indexOf(x)!==-1; });
      const isPdf = (c.mime === IM_CONST.PDF_MIME);
      
      let dateStr = '';
      let sumValue = '';

      if (c.mime === MimeType.GOOGLE_SHEETS) {
        const invSS = SpreadsheetApp.openById(c.id);
        const invSh = invSS.getSheets()[0];
        const date = extractDateFromRange_(invSh, 'B3:J3');
        if (date) dateStr = Utilities.formatDate(date, Session.getScriptTimeZone(), 'dd.MM.yyyy');
        const sum = extractMaxFromTW_(invSh);
        if (sum != null) sumValue = sum;
      } else if (isPdf) {
        const dateFromName = parseAnyDateFromString_(c.name);
        if (dateFromName) dateStr = Utilities.formatDate(dateFromName, Session.getScriptTimeZone(), 'dd.MM.yyyy');
      }

      let vat = '';
      let net = '';
      if (!isRefund && typeof sumValue === 'number' && isFinite(sumValue)) {
        const netVal = sumValue / 1.21;
        const vatVal = sumValue - netVal;
        net = Math.round(netVal * 100) / 100;
        vat = Math.round(vatVal * 100) / 100;
      }

      // === ЗАПИСЬ СТРОКИ ===
      out.getRange(outRow, 1, 1, 7).setValues([[ dateStr, invoiceNumberDisplay, sumValue, vat, net, '', '' ]]);
      const rich = SpreadsheetApp.newRichTextValue().setText(invoiceNumberDisplay).setLinkUrl(link).build();
      out.getRange(outRow, 2).setRichTextValue(rich);

      if (isRefund) {
        out.getRange(outRow, 1, 1, 7).setBackground(IM_CONST.COLOR_BG_RED);
        out.getRange(outRow, 7).setValue('отказ/возврат');
        out.getRange(outRow, 4, 1, 2).clearContent(); 
      } else if (isDup) {
        out.getRange(outRow, 1, 1, 7).setBackground(IM_CONST.COLOR_BG_BLUE);
        out.getRange(outRow, 7).setValue('дубликат номера');
      } else if (isPdf) {
        out.getRange(outRow, 1, 1, 7).setBackground(IM_CONST.COLOR_BG_GREEN);
        out.getRange(outRow, 7).setValue('PDF-файл');
      }

      out.getRange(outRow,1).setNumberFormat('dd.MM.yyyy');
      out.getRange(outRow,3).setNumberFormat('#,##0.00');
      out.getRange(outRow,4).setNumberFormat('#,##0.00');
      out.getRange(outRow,5).setNumberFormat('#,##0.00');
      out.getRange(outRow,1,1,7).setHorizontalAlignment('center').setVerticalAlignment('middle');

      queue.getRange(c.row, 4).setValue('done');
      
      outRow++;
      processedInThisRun++;
      if (processedInThisRun % 10 === 0) {
        ss.toast(`Импорт: ${processedInThisRun}. Осталось ~${totalToProcess - processedInThisRun}`, 'Сканер', 3);
      }
      
    } catch(e) {
      queue.getRange(c.row, 4).setValue('error_open');
      queue.getRange(c.row, 5).setValue(String(e));
      log_('error','IM_buildAndWrite_item',{ id:c.id, name:c.name, err:String(e) });
    }
  }

  if (outRow > IM_CONST.OUT_START_ROW) {
    const lr = outRow - 1;
    const sumRow = lr + 1;
    out.getRange(sumRow, 3).setFormula(`=SUM(C${IM_CONST.OUT_START_ROW}:C${lr})`).setFontWeight('bold');
    out.getRange(sumRow, 4).setFormula(`=SUM(D${IM_CONST.OUT_START_ROW}:D${lr})`).setFontWeight('bold');
    out.getRange(sumRow, 5).setFormula(`=SUM(E${IM_CONST.OUT_START_ROW}:E${lr})`).setFontWeight('bold');
    out.getRange(sumRow, 3, 1, 3).setNumberFormat('#,##0.00');
    out.getRange(sumRow, 3, 1, 3).setHorizontalAlignment('center').setVerticalAlignment('middle');
  }

  ss.toast('🎉 Сканирование и импорт завершены!', 'Готово', 10);
  log_('finish', 'IM_buildAndWrite', null, Date.now()-t0);
}

// ==========================================
// ЧАСТЬ 3: СИНХРОНИЗАЦИЯ ДАТ (SYNC)
// ==========================================

function SYNC_start() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.alert('Старт записи дат', 'Записать дату из Col A в B3 файла-инвойса (ссылка из Col B)?\nСтатус пишется в Col H.', ui.ButtonSet.YES_NO);
  if (response !== ui.Button.YES) return;

  PropertiesService.getScriptProperties().deleteProperty(IM_CONST.PROP_SYNC_STOP);
  PropertiesService.getScriptProperties().deleteProperty(IM_CONST.PROP_SYNC_LAST_ROW);
  
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheets()[0];
  const lastRow = sh.getLastRow();
  if (lastRow >= IM_CONST.OUT_START_ROW) {
    sh.getRange(IM_CONST.OUT_START_ROW, 8, lastRow - IM_CONST.OUT_START_ROW + 1, 1).clearContent();
  }
  
  ss.toast('Начинаю запись...', 'Синхронизация');
  SYNC_processLoop();
}

function SYNC_continue() {
  const ss = SpreadsheetApp.getActive();
  const lastRowStr = PropertiesService.getScriptProperties().getProperty(IM_CONST.PROP_SYNC_LAST_ROW);
  const lastRowNum = lastRowStr ? Number(lastRowStr) : null;

  if (lastRowNum && isFinite(lastRowNum)) {
    ss.toast(`⏯️ Продолжаю синхронизацию с строки ${lastRowNum}...`, 'Синхронизация', 10);
  } else {
    ss.toast('⏯️ Продолжаю синхронизацию с начала (точка остановки не найдена)...', 'Синхронизация', 10);
  }

  SYNC_processLoop();
}

function SYNC_processLoop() {
  const t0 = Date.now();
  const scriptProps = PropertiesService.getScriptProperties();
  const resumeRowStr = scriptProps.getProperty(IM_CONST.PROP_SYNC_LAST_ROW);
  const resumeRowNum = resumeRowStr ? Number(resumeRowStr) : null;
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheets()[0];
  const lastRow = sh.getLastRow();
  if (lastRow < IM_CONST.OUT_START_ROW) return;
  const range = sh.getRange(IM_CONST.OUT_START_ROW, 1, lastRow - IM_CONST.OUT_START_ROW + 1, 8);
  const values = range.getValues(); 
  const richTextValues = range.getRichTextValues();
  let updatedCount = 0;
  let skippedCount = 0;
  let errorCount = 0;

  let startIndex = 0;
  if (resumeRowNum && isFinite(resumeRowNum) && resumeRowNum >= IM_CONST.OUT_START_ROW) {
    startIndex = Math.max(0, resumeRowNum - IM_CONST.OUT_START_ROW);
  }

  ss.toast(`🔎 SYNC: всего строк ${values.length}. Старт с #${IM_CONST.OUT_START_ROW + startIndex}`, 'SYNC', 5);

  for (let i = startIndex; i < values.length; i++) {
    if (Date.now() - t0 > IM_CONST.MAX_EXEC_TIME) {
      const nextRow = IM_CONST.OUT_START_ROW + i;
      scriptProps.setProperty(IM_CONST.PROP_SYNC_LAST_ROW, String(nextRow));
      SpreadsheetApp.flush();
      ss.toast(`⏳ Тайм-аут! Обновлено: ${updatedCount}, пропущено: ${skippedCount}, ошибок: ${errorCount}.\nПродолжить можно через меню: ⏯️ Продолжить синхронизацию дат.\nСледующая строка: ${nextRow}`, 'SYNC Пауза', -1);
      return;
    }
    if (i % 10 === 0 && scriptProps.getProperty(IM_CONST.PROP_SYNC_STOP) === 'true') {
      const nextRow = IM_CONST.OUT_START_ROW + i;
      scriptProps.setProperty(IM_CONST.PROP_SYNC_LAST_ROW, String(nextRow));
      SpreadsheetApp.flush();
      ss.toast(`⛔ Остановлено пользователем. Следующая строка: ${nextRow}`, 'SYNC Стоп', -1);
      return;
    }

    const row = values[i];
    const dateVal = row[0]; // Col A
    const statusVal = row[7]; // Col H
    
    const richCell = richTextValues[i][1]; 
    const linkUrl = richCell ? richCell.getLinkUrl() : null;

    const currentRowNum = IM_CONST.OUT_START_ROW + i;
    if (statusVal === 'OK' || String(statusVal).indexOf('Error') !== -1) {
      skippedCount++;
      continue;
    }
    if (!linkUrl) {
      skippedCount++;
      continue;
    }
    
    if (linkUrl.indexOf('/spreadsheets/') === -1) {
      sh.getRange(currentRowNum, 8).setValue('SKIP');
      // НЕ flush — накопим и сбросим пачкой
      continue;
    }

    try {
      if (updatedCount % 10 === 0) {
        ss.toast(`⚙️ SYNC: строка ${currentRowNum}/${IM_CONST.OUT_START_ROW + values.length - 1}...`, 'SYNC', 3);
      }

      const fileId = extractIdFromLink_(linkUrl);
      if (!fileId) throw new Error('Bad Link ID');
      const targetSS = SpreadsheetApp.openById(fileId);
      const targetSheet = targetSS.getSheets()[0];
      if (dateVal && dateVal !== '') {
        targetSheet.getRange('B3').setValue(dateVal).setHorizontalAlignment('left').setNumberFormat('dd.MM.yyyy');
        sh.getRange(currentRowNum, 8).setValue('OK').setFontColor(IM_CONST.TEXT_GREEN);
        updatedCount++;
        // flush + checkpoint каждые 10 успешных записей
        if (updatedCount % 10 === 0) {
          SpreadsheetApp.flush();
          scriptProps.setProperty(IM_CONST.PROP_SYNC_LAST_ROW, String(currentRowNum + 1));
        }
      }
    } catch (e) {
      errorCount++;
      sh.getRange(currentRowNum, 8).setValue('Error: ' + e.message).setFontColor(IM_CONST.TEXT_RED);
    }
  }
  // Финальный flush для остатка
  SpreadsheetApp.flush();
  scriptProps.deleteProperty(IM_CONST.PROP_SYNC_LAST_ROW);
  ss.toast(`🎉 SYNC завершено! Обновлено: ${updatedCount}, пропущено: ${skippedCount}, ошибок: ${errorCount}`, 'SYNC Успех', 8);
}

// ==== ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ ====

function IM_clearLog() {
  const sh = ensureLogSheet_();
  sh.clearContents();
  sh.getRange(1,1,1,4).setValues([[ 'ts','level','phase','message/json' ]]);
  SpreadsheetApp.getActive().toast('Лог очищен', 'Инфо');
}

function ensureLogSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(IM_CONST.LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(IM_CONST.LOG_SHEET);
    try { sh.hideSheet(); } catch(e) { try { ss.hideSheet(sh);
    } catch(e2) {} }
  } else {
    try { sh.hideSheet(); } catch(e) { try { ss.hideSheet(sh);
    } catch(e2) {} }
  }
  if (sh.getLastRow() === 0) sh.getRange(1,1,1,4).setValues([[ 'ts','level','phase','message/json' ]]);
  return sh;
}

function log_(level, phase, json, ms) {
  try {
    const sh = ensureLogSheet_();
    const ts = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm:ss');
    const msg = (json ? JSON.stringify(json) : '') + (ms!=null ? ` | ${ms}ms` : '');
    sh.appendRow([ts, String(level||''), String(phase||''), msg]);
  } catch(e) {}
}

function ensureQueueSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(IM_CONST.QUEUE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(IM_CONST.QUEUE_SHEET);
    try { sh.hideSheet(); } catch(e) { try { ss.hideSheet(sh);
    } catch(e2) {} }
  } else {
    try { sh.hideSheet(); } catch(e) { try { ss.hideSheet(sh);
    } catch(e2) {} }
  }
  return sh;
}

function appendRows_(sh, rows) {
  const lr = sh.getLastRow();
  sh.getRange(lr+1, 1, rows.length, rows[0].length).setValues(rows);
}

function getAllFilesRecursive_(folder) {
  var arr = [];
  var it = folder.getFiles();
  while (it.hasNext()) arr.push(it.next());
  var subIt = folder.getFolders();
  while (subIt.hasNext()) {
    var sub = subIt.next();
    arr = arr.concat(getAllFilesRecursive_(sub));
  }
  return arr;
}

function extractDateFromRange_(sh, a1) {
  const rng = sh.getRange(a1);
  const vals = rng.getValues();
  for (var r=0; r<vals.length; r++) {
    for (var c=0; c<vals[0].length; c++) {
      const v = vals[r][c];
      const d = parseAnyDate_(v);
      if (d) return d;
    }
  }
  return null;
}

function parseAnyDate_(v) {
  if (!v && v !== 0) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (!isNaN(v.getTime())) return v;
  }
  const s = String(v).trim();
  if (!s) return null;

  var m = s.match(/(\d{1,2})[.\-/](\d{1,2})[.\-/](\d{4})/);
  if (m) {
    const d = Number(m[1]), mo = Number(m[2]) - 1, y = Number(m[3]);
    const dt = new Date(y, mo, d);
    if (!isNaN(dt.getTime())) return dt;
  }
  m = s.match(/(\d{4})[.\-/](\d{1,2})[.\-/](\d{1,2})/);
  if (m) {
    const y = Number(m[1]), mo = Number(m[2]) - 1, d = Number(m[3]);
    const dt = new Date(y, mo, d);
    if (!isNaN(dt.getTime())) return dt;
  }
  const months = {
    'janvaris':1,'janvāris':1,'janvara':1,'janvāra':1,'jan':1,
    'februaris':2,'februāris':2,'februara':2,'februāra':2,'feb':2,
    'marts':3,'marta':3,'mar':3,
    'aprīlis':4,'aprīļa':4,'aprilis':4,'aprila':4,'apr':4,
    'maijs':5,'maija':5,'mai':5,
    'jūnijs':6,'jūnija':6,'junijs':6,'junija':6,'jūn':6,'jun':6,
    'jūlijs':7,'jūlija':7,'julijs':7,'julija':7,'jūl':7,'jul':7,
    'augusts':8,'augusta':8,'aug':8,
    'septembris':9,'septembra':9,'sep':9,'sept':9,
    'oktobris':10,'oktobra':10,'okt':10,
    'novembris':11,'novembra':11,'nov':11,
    'decembris':12,'decembra':12,'dec':12
  };
  const sClean = s.replace(/[,]/g,' ').replace(/\s+/g,' ').trim().toLowerCase();

  var m2 = sClean.match(/(\d{1,2})\s*[.\- ]\s*([a-zāčēģīķļņōŗšūž]+)\s*[.\- ]\s*(\d{4})/i);
  if (m2) {
    const d2 = Number(m2[1]), mon = months[m2[2]], y2 = Number(m2[3]);
    if (mon) { const dt2 = new Date(y2, mon-1, d2); if (!isNaN(dt2.getTime())) return dt2;
    }
  }
  var m3 = sClean.match(/(\d{4}).*?(\d{1,2}).*?([a-zāčēģīķļņōŗšūž]+)/i);
  if (m3) {
    const y3 = Number(m3[1]), d3 = Number(m3[2]), mon2 = months[m3[3]];
    if (mon2) { const dt3 = new Date(y3, mon2-1, d3); if (!isNaN(dt3.getTime())) return dt3; }
  }
  return null;
}

function parseAnyDateFromString_(name) {
  if (!name) return null;
  return parseAnyDate_(String(name));
}

function extractMaxFromTW_(sh) {
  const dr = sh.getDataRange();
  const vals = dr.getValues();
  var max = null;
  for (var r=0; r<vals.length; r++) {
    for (var c = 19; c <= 22; c++) { 
      const v = vals[r][c];
      const num = toNumber_(v);
      if (num != null) { if (max == null || num > max) max = num;
      }
    }
  }
  return max;
}

function toNumber_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  const s = String(v || '').trim();
  if (!s) return null;
  var t = s.replace(/\s/g, '');
  const lastComma = t.lastIndexOf(',');
  const lastDot = t.lastIndexOf('.');
  if (lastComma > -1 && lastDot > -1) {
    if (lastComma > lastDot) { t = t.replace(/\./g, '');
    t = t.replace(/,/g, '.'); }
    else { t = t.replace(/,/g, '');
    }
  } else if (lastComma > -1) t = t.replace(/,/g, '.');
  const n = Number(t);
  return isFinite(n) ?
  n : null;
}

function extractIdFromLink_(url) {
  if (!url) return null;
  const str = String(url);
  const m = str.match(/\/d\/([a-zA-Z0-9-_]+)/);
  return m ? m[1] : null;
}