/**
 * Atelier Body & SPA — Google Apps Script Backend
 * Инструкция:
 * 1. Откройте Google Таблицу -> Расширения -> Apps Script.
 * 2. Вставьте этот код вместо стандартного и сохраните (Ctrl+S).
 * 3. Нажмите "Развернуть" -> "Новое развертывание" -> Тип: "Веб-приложение".
 *    - Выполнять от имени: "Меня" (Me)
 *    - У кого есть доступ: "Все" (Anyone)
 * 4. Скопируйте URL веб-приложения и вставьте в CONFIG.API_URL в index.html и admin.html.
 */

const SHEET_NAME = 'Сертификаты';
const ADMIN_PIN = '1234'; // Должен совпадать с ADMIN_PIN в admin.html

const HEADERS = [
  'Код',
  'Статус',
  'Для кого',
  'Услуга',
  'Сумма',
  'Валюта',
  'Формат',
  'Детали',
  'Пожелание',
  'Создан',
  'Оплачен',
  'Использован',
  'Аннулирован',
  'Комментарий'
];

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange.setFontWeight('bold');
    headerRange.setBackground('#6B1420');
    headerRange.setFontColor('#F6F2EB');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function formatNow() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || 'Europe/Madrid', 'dd.MM.yyyy HH:mm');
}

function generateUniqueCode(sheet) {
  const lastRow = sheet.getLastRow();
  const existing = new Set();
  if (lastRow > 1) {
    const codes = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    codes.forEach(r => existing.add(String(r[0]).replace('#', '').trim()));
  }
  let code;
  let attempts = 0;
  do {
    code = String(Math.floor(1000 + Math.random() * 9000));
    attempts++;
  } while (existing.has(code) && attempts < 500);
  return code;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  return jsonResponse({ ok: true, service: 'Atelier Body & SPA Voucher API' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.tryLock(10000);

  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const action = data.action;
    const sheet = getOrCreateSheet();

    // 1. Создание заказа клиентом с витрины
    if (action === 'createOrder') {
      const code = generateUniqueCode(sheet);
      const now = formatNow();
      const formatLabel = data.format === 'envelope' ? 'В конверте' : 'Электронный';
      const detailLabel = data.format === 'envelope'
        ? (data.handwriteMode === 'blank' ? 'Пустой бланк (подпишет клиент)' : 'Подписать от руки мастером')
        : (data.theme === 'light' ? 'Светлый макет' : 'Тёмный макет');

      const row = [
        '#' + code,
        'PENDING',
        String(data.recipientName || '').trim(),
        String(data.packageName || '').trim(),
        Number(data.amount) || 0,
        String(data.currency || '€'),
        formatLabel,
        detailLabel,
        String(data.giftNote || '').trim(),
        now,
        '',
        '',
        '',
        ''
      ];
      sheet.appendRow(row);

      return jsonResponse({
        ok: true,
        order: {
          code: code,
          status: 'PENDING',
          recipientName: row[2],
          packageName: row[3],
          amount: row[4],
          currency: row[5],
          format: data.format || 'digital',
          formatLabel: formatLabel,
          detailLabel: detailLabel,
          giftNote: row[8],
          createdAt: now,
          paidAt: '',
          usedAt: '',
          cancelledAt: '',
          note: ''
        }
      });
    }

    // Проверка ПИН-кода для всех админ-действий
    if (String(data.pin || '') !== ADMIN_PIN) {
      return jsonResponse({ ok: false, error: 'Неверный ПИН-код' });
    }

    // 2. Получение списка заказов
    if (action === 'getOrders') {
      const lastRow = sheet.getLastRow();
      if (lastRow <= 1) {
        return jsonResponse({ ok: true, orders: [] });
      }
      const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
      const orders = values
        .filter(r => r[0])
        .map(r => {
          const fmtStr = String(r[6] || '');
          const detStr = String(r[7] || '');
          return {
            code: String(r[0]).replace('#', '').trim(),
            status: String(r[1] || 'PENDING').trim(),
            recipientName: String(r[2] || ''),
            packageName: String(r[3] || ''),
            amount: Number(r[4]) || 0,
            currency: String(r[5] || '€'),
            format: fmtStr.indexOf('конверт') !== -1 ? 'envelope' : 'digital',
            formatLabel: fmtStr,
            detailLabel: detStr,
            theme: detStr.indexOf('Светл') !== -1 ? 'light' : 'dark',
            handwriteMode: detStr.indexOf('Пустой') !== -1 ? 'blank' : 'master',
            giftNote: String(r[8] || ''),
            createdAt: String(r[9] || ''),
            paidAt: String(r[10] || ''),
            usedAt: String(r[11] || ''),
            cancelledAt: String(r[12] || ''),
            note: String(r[13] || '')
          };
        })
        .reverse();

      return jsonResponse({ ok: true, orders: orders });
    }

    // 3. Ручное создание заказа в админке (по умолчанию PENDING или PAID)
    if (action === 'manualCreate') {
      const code = generateUniqueCode(sheet);
      const now = formatNow();
      const initialStatus = data.status === 'PAID' ? 'PAID' : 'PENDING';
      const formatLabel = data.format === 'envelope' ? 'В конверте' : 'Электронный';
      const detailLabel = data.format === 'envelope'
        ? (data.handwriteMode === 'blank' ? 'Пустой бланк (подпишет клиент)' : 'Подписать от руки мастером')
        : (data.theme === 'light' ? 'Светлый макет' : 'Тёмный макет');
      const note = String(data.note || '').trim();

      const row = [
        '#' + code,
        initialStatus,
        String(data.recipientName || '').trim(),
        String(data.packageName || '').trim(),
        Number(data.amount) || 0,
        String(data.currency || '€'),
        formatLabel,
        detailLabel,
        String(data.giftNote || '').trim(),
        now,
        initialStatus === 'PAID' ? now : '',
        '',
        '',
        note
      ];
      sheet.appendRow(row);

      return jsonResponse({
        ok: true,
        order: {
          code: code,
          status: initialStatus,
          recipientName: row[2],
          packageName: row[3],
          amount: row[4],
          currency: row[5],
          format: data.format || 'digital',
          formatLabel: formatLabel,
          detailLabel: detailLabel,
          theme: data.theme || 'dark',
          handwriteMode: data.handwriteMode || 'master',
          giftNote: row[8],
          createdAt: now,
          paidAt: row[10],
          usedAt: '',
          cancelledAt: '',
          note: note
        }
      });
    }

    // 4. Обновление статуса (PAID, USED, CANCELLED)
    if (action === 'updateStatus') {
      const targetCode = '#' + String(data.code || '').replace('#', '').trim();
      const newStatus = String(data.status || '').trim();
      const reason = String(data.reason || '').trim();
      const lastRow = sheet.getLastRow();

      for (let i = 2; i <= lastRow; i++) {
        const cellCode = String(sheet.getRange(i, 1).getValue()).trim();
        if (cellCode === targetCode) {
          const now = formatNow();
          sheet.getRange(i, 2).setValue(newStatus);
          if (newStatus === 'PAID') {
            sheet.getRange(i, 11).setValue(now);
          } else if (newStatus === 'USED') {
            sheet.getRange(i, 12).setValue(now);
          } else if (newStatus === 'CANCELLED') {
            sheet.getRange(i, 13).setValue(now);
            if (reason) {
              const prevNote = String(sheet.getRange(i, 14).getValue() || '').trim();
              const updatedNote = prevNote ? prevNote + ' | Аннулирован: ' + reason : 'Аннулирован: ' + reason;
              sheet.getRange(i, 14).setValue(updatedNote);
            }
          }
          return jsonResponse({ ok: true });
        }
      }
      return jsonResponse({ ok: false, error: 'Заказ не найден' });
    }

    // 5. Обновление комментария админа
    if (action === 'updateNote') {
      const targetCode = '#' + String(data.code || '').replace('#', '').trim();
      const note = String(data.note || '').trim();
      const lastRow = sheet.getLastRow();

      for (let i = 2; i <= lastRow; i++) {
        const cellCode = String(sheet.getRange(i, 1).getValue()).trim();
        if (cellCode === targetCode) {
          sheet.getRange(i, 14).setValue(note);
          return jsonResponse({ ok: true });
        }
      }
      return jsonResponse({ ok: false, error: 'Заказ не найден' });
    }

    return jsonResponse({ ok: false, error: 'Неизвестное действие' });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
