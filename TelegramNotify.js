// TelegramNotify.gs
// Модуль для работы с Telegram и консолидированной отчетности

/**
 * Отправляет сообщение в Telegram бот
 */
/**
 * Отправляет сообщение в Telegram бот
 */
function sendTelegram(message) {
  if (GLOBALS.TG_TOKEN === 'ВАШ_ТОКЕН_БОТА' || !GLOBALS.TG_TOKEN) {
    Logger.log('Telegram Token не настроен.');
    return { ok: false, error: 'Token missing' };
  }

  // Защита от пустого текста
  if (!message || String(message).trim() === "") {
    Logger.log("Telegram: Попытка отправить пустое сообщение отменена.");
    return { ok: false, error: "Empty text" };
  }
  
  const url = `https://api.telegram.org/bot${GLOBALS.TG_TOKEN}/sendMessage`;
  const payload = {
    chat_id: GLOBALS.TG_CHAT_ID,
    text: message,
    parse_mode: 'HTML'
  };
  
  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  
  try {
    const response = UrlFetchApp.fetch(url, options);
    const resText = response.getContentText();
    Logger.log('TG Response: ' + resText);
    return JSON.parse(resText);
  } catch (e) {
    Logger.log('TG Error: ' + e.message);
    return { ok: false, error: e.message };
  }
}

/**
 * Экранирует спецсимволы HTML для Telegram
 */
function escapeHTML(str) {
  if (!str) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

/**
 * Утренний отчет: Статистика, Ответы и Отписки
 * Теперь вызывается автоматически при отправке первого письма дня.
 */
function sendMorningTGReport() {
  try {
    const myEmail = Session.getActiveUser().getEmail() || "Unknown Account";
    let message = `🚀 <b>Рассылка запущена!</b>\n`;
    message += `Аккаунт: <code>${escapeHTML(myEmail)}</code>\n`;
    message += `Первое письмо успешно отправлено.\n\n`;

    // 1. Получаем ответы первыми, чтобы узнать их количество
    const replies = checkNewReplies() || [];
    
    // 2. Статистика
    const stats = getReportingStats() || { sentYesterday: 0, bouncesYesterday: 0, totalSent: 0 };
    const periodLabel = (new Date().getDay() === 1) ? 'за пятницу и выходные' : 'за вчера';
    message += `<b>📊 Статистика (${periodLabel}):</b>\n`;
    message += `✅ Отправлено: ${stats.sentYesterday}\n`;
    message += `❌ Ошибки/Отписки: ${stats.bouncesYesterday}\n`;
    message += `💬 Получено ответов: ${replies.length}\n`;
    message += `📑 Отправлено всего: ${stats.totalSent}\n\n`;

    // 3. Отписки (новые)
    const unsubscribed = getRecentUnsubscribes() || [];
    if (unsubscribed.length > 0) {
      message += `<b>🚫 Отписались (${periodLabel}):</b>\n`;
      message += unsubscribed.map(e => `• ${escapeHTML(e)}`).join('\n') + '\n\n';
    }

    // 4. Подробный список ответов
    if (replies.length > 0) {
      message += `<b>💬 Получены новые ответы (${replies.length}):</b>\n`;
      message += replies.map(email => `• ${escapeHTML(email)}`).join('\n') + '\n\n';
    } else {
      message += `<b>💬 Новых ответов пока нет.</b>\n\n`;
    }

    return sendTelegram(message);
  } catch (e) {
    Logger.log("sendMorningTGReport error: " + e.message);
    return sendTelegram("⚠️ Ошибка формирования отчета на аккаунте " + (Session.getActiveUser().getEmail() || "Unknown"));
  }
}

/**
 * Уведомление о полном завершении рассылки (когда нет целей)
 */
function sendCampaignFinishedReport() {
  try {
    const myEmail = Session.getActiveUser().getEmail() || "Unknown Account";
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sendLog = ss.getSheetByName("SendLog");
    const totalSent = sendLog ? sendLog.getLastRow() - 1 : 0;

    let message = `🏁 <b>РАССЫЛКА ЗАВЕРШЕНА!</b>\n`;
    message += `Аккаунт: <code>${escapeHTML(myEmail)}</code>\n\n`;
    message += `Все доступные письма отправлены всем адресатам.\n`;
    message += `Всего за всё время отправлено: <b>${totalSent}</b> шт.\n\n`;
    message += `<i>Новые сообщения будут отправлены, если вы добавите Email в список или создадите новые Prompts.</i>`;

    return sendTelegram(message);
  } catch (e) {
    Logger.log("sendCampaignFinishedReport error: " + e.message);
  }
}

/**
 * Ручной запуск теста уведомления о завершении
 */
function testSendFinishedReport() {
  PropertiesService.getScriptProperties().deleteProperty('FINISHED_NOTIFIED');
  sendCampaignFinishedReport();
}

/**
 * Собирает статистику для отчета
 */
function getReportingStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sendLog = ss.getSheetByName("SendLog");
  
  const now = new Date();
  const daysToLookBack = (now.getDay() === 1) ? 3 : 1; // Если понедельник — смотрим 3 дня (пт, сб, вс)
  
  let targetDates = [];
  for (let d = 1; d <= daysToLookBack; d++) {
    let date = new Date();
    date.setDate(now.getDate() - d);
    targetDates.push(Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
  }
  
  let sentYesterday = 0;
  let bouncesYesterday = 0;
  let totalSent = 0;
  
  if (sendLog) {
    const data = sendLog.getDataRange().getValues();
    totalSent = data.length - 1;
    for (let i = 1; i < data.length; i++) {
       const ts = data[i][0];
       const status = String(data[i][3] || '');
       if (ts instanceof Date) {
         const dStr = Utilities.formatDate(ts, Session.getScriptTimeZone(), 'yyyy-MM-dd');
         if (targetDates.includes(dStr)) {
           if (status === 'Sent') sentYesterday++;
           if (status.indexOf('Error') !== -1 || status.indexOf('Removed') !== -1) bouncesYesterday++;
         }
       }
    }
  }

  return {
    sentYesterday: sentYesterday,
    bouncesYesterday: bouncesYesterday,
    totalSent: totalSent
  };
}

/**
 * Ищет новые ответы в почте, которые еще не помечены Processed-Reply
 * Исключает автоответчики, системные уведомления Google и баунсы.
 */
function checkNewReplies() {
  const labelName = 'Processed-Reply';
  let label = GmailApp.getUserLabelByName(labelName) || GmailApp.createLabel(labelName);
  
  const bounceLabel = 'Processed-Bounce';
  const unsubLabel = 'Processed-Unsubscribe';
  
  // Ищем письма в инбоксе, не помеченные нашими ярлыками и не от нас самих
  const query = `in:inbox -label:${labelName} -label:${bounceLabel} -label:${unsubLabel} -from:me`;
  const threads = GmailApp.search(query, 0, 30);
  const foundReplies = [];
  
  const skipKeywords = [
    'автоответчик', 'auto-reply', 'out of office', 'delivery status', 
    'failure', 'non-delivery', 'отпуск', 'за пределами', 'vacation',
    're: delivery', 'undeliverable', 'automatic reply', 'not valid email',
    'оповещение системы безопасности', 'security alert', 'new device signed in'
  ];

  const skipEmails = [
    'no-reply@accounts.google.com',
    'mailer-daemon@googlemail.com',
    'googlecommunityteam-noreply@google.com'
  ];

  threads.forEach(thread => {
    try {
      const messages = thread.getMessages();
      const lastMsg = messages[messages.length - 1];
      const fromRaw = lastMsg.getFrom();
      const fromLower = fromRaw.toLowerCase();
      const subject = lastMsg.getSubject().toLowerCase();
      
      const isSystemEmail = skipEmails.some(email => fromLower.indexOf(email) !== -1);
      const isAutoReply = skipKeywords.some(word => subject.indexOf(word) !== -1);
      
      if (!isAutoReply && !isSystemEmail) {
        const emailMatch = fromRaw.match(/([^< ]+@[^> ]+)/);
        const email = emailMatch ? emailMatch[1] : fromRaw;
        if (!foundReplies.includes(email)) {
          foundReplies.push(email);
        }
      }
      
      thread.addLabel(label);
    } catch (e) {
      Logger.log('Error processing thread for replies: ' + e.message);
    }
  });
  
  return foundReplies;
}

function testTGConnection() {
  sendTelegram('🚀 Тестовое сообщение от скрипта рассылки. Связь с Telegram установлена!');
}

/**
 * Получает список тех, кто отписался или чьи письма баунснулись за вчера
 */
function getRecentUnsubscribes() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const bouncedSheet = ss.getSheetByName("Bounced");
  if (!bouncedSheet) return [];
  
  const data = bouncedSheet.getDataRange().getValues();
  const now = new Date();
  const daysToLookBack = (now.getDay() === 1) ? 3 : 1;
  
  let targetTimeStrings = [];
  for (let d = 1; d <= daysToLookBack; d++) {
    let date = new Date();
    date.setDate(now.getDate() - d);
    targetTimeStrings.push(date.toDateString());
  }
  
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const ts = data[i][0];
    if (ts instanceof Date && targetTimeStrings.includes(ts.toDateString())) {
      list.push(data[i][1]);
    }
  }
  return list;
}
