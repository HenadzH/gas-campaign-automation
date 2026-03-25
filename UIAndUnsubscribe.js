// UiCore.gs
const SCRIPT_NAME = 'Email Campaign Manager';
const SCRIPT_VERSION = '1.1.0';
const SCRIPT_AUTHOR = 'github.com/Max-Makhrov';

/* --- Глобальные переменные объявлены в 00_Globals.gs --- */
/* Здесь ничего не объявляем, только используем GLOBALS внутри функций */

/**
 * Создаёт меню с названием UIAndUnsubscribe и автоматически открывает Sidebar.
 * Меню: UIAndUnsubscribe -> Открыть панель управления
 */
function onOpen(e) {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('Рассылка')
    .addItem('Открыть панель управления', 'showSidebar')
    .addToUi();

  // Автооткрытие панели при открытии таблицы
  try {
    showSidebar();
  } catch (err) {
    Logger.log('onOpen: showSidebar error: ' + (err && err.message ? err.message : err));
  }
}

/**
 * Открывает Sidebar (файл Sidebar.html) и ставит заголовок
 */
function showSidebar() {
  var t = HtmlService.createTemplateFromFile('Sidebar');
  var html = t.evaluate().setTitle('Управление рассылкой');
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Получение статуса для Sidebar
 * @returns {{version: string, triggersActive: boolean, triggerCount: number}}
 */
function getSidebarStatus() {
  try {
    const triggers = ScriptApp.getProjectTriggers() || [];
    return {
      version: SCRIPT_VERSION,
      triggersActive: triggers.length > 0,
      triggerCount: triggers.length
    };
  } catch (err) {
    Logger.log(`${SCRIPT_NAME} getSidebarStatus: error: ${err && err.message ? err.message : err}`);
    return {
      version: SCRIPT_VERSION,
      triggersActive: false,
      triggerCount: 0
    };
  }
}

/**
 * UI для отправки тестового письма
 */
function sendTestPromptUI() {
  const ui = SpreadsheetApp.getUi();

  try {
    const promptResult = ui.prompt('Тестовая отправка', 'Введите PromptID:', ui.ButtonSet.OK_CANCEL);
    if (promptResult.getSelectedButton() !== ui.Button.OK) return;
    const promptId = promptResult.getResponseText().trim();
    if (!promptId) {
      ui.alert('Ошибка', 'PromptID не может быть пустым', ui.ButtonSet.OK);
      return;
    }

    const emailResult = ui.prompt('Тестовая отправка', 'Введите email получателя:', ui.ButtonSet.OK_CANCEL);
    if (emailResult.getSelectedButton() !== ui.Button.OK) return;
    const toEmail = emailResult.getResponseText().trim();
    if (!toEmail) {
      ui.alert('Ошибка', 'Email не может быть пустым', ui.ButtonSet.OK);
      return;
    }

    const result = sendEmailForPromptId(toEmail, promptId);
    if (result && result.ok) {
      ui.alert('Успешно', `Тестовое письмо для PromptID "${promptId}" отправлено на ${toEmail}`, ui.ButtonSet.OK);
    } else {
      throw new Error((result && result.error) ? result.error : 'Неизвестная ошибка отправки');
    }
  } catch (e) {
    Logger.log(`${SCRIPT_NAME} sendTestPromptUI error: ${e && e.message ? e.message : e}\n${e && e.stack ? e.stack : ''}`);
    ui.alert('Ошибка', `Не удалось отправить письмо: ${e && e.message ? e.message : 'ошибка'}`, ui.ButtonSet.OK);
  }
}

/**
 * Обертка для запуска из Sidebar
 * @returns {{ok: boolean, error?: string}}
 */
function runOnceFromSidebar() {
  try {
    runOnce();
    return { ok: true };
  } catch (e) {
    Logger.log(`${SCRIPT_NAME} runOnceFromSidebar error: ${e && e.message ? e.message : e}`);
    return { ok: false, error: e && e.message ? e.message : String(e) };
  }
}

/**
 * Обертка для приостановки из Sidebar
 * @returns {{ok: boolean, error?: string}}
 */
function pauseAllTriggersFromSidebar() {
  try {
    pauseAllTriggers();
    return { ok: true };
  } catch (e) {
    Logger.log(`${SCRIPT_NAME} pauseAllTriggersFromSidebar error: ${e && e.message ? e.message : e}`);
    return { ok: false, error: e && e.message ? e.message : String(e) };
  }
}

/**
 * Ищет в почте письма с просьбой об отписке.
 * Ищет ключевые слова "unsubscribe", "отписаться", "отписка".
 * @returns {string[]} Список email-адресов для отписки.
 */
function getManualUnsubscribedEmails() {
  const labelName = 'Processed-Unsubscribe';
  let label = GmailApp.getUserLabelByName(labelName);
  if (!label) label = GmailApp.createLabel(labelName);

  // Ищем только в цепочках, которые еще не помечены ярлыком
  const query = `(subject:unsubscribe OR "unsubscribe" OR "отписаться" OR "отписка") -label:${labelName}`;
  const threads = GmailApp.search(query, 0, 50); 
  if (!threads || threads.length === 0) return [];

  const emails = [];
  const emailRegex = /([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/;
  const myEmail = Session.getActiveUser().getEmail().toLowerCase();

  threads.forEach(thread => {
    const messages = thread.getMessages();
    const lastMsg = messages[messages.length - 1]; // Берем самое новое сообщение
    const fromRaw = lastMsg.getFrom().toLowerCase();
    
    // Проверяем: письмо пришло НЕ ОТ МЕНЯ
    if (fromRaw.indexOf(myEmail) === -1) {
      const subject = lastMsg.getSubject().toLowerCase();
      const body = lastMsg.getPlainBody().toLowerCase();
      
      // Самое важное: отрезаем цитирование, чтобы не найти "отписку" в футере предыдущего письма
      // Отрезаем всё после "> " или "-- " (стандартные маркеры цитат)
      // Также нужно отрезать цитаты, которые начинаются с дат или имен и заканчиваются на "написал(а):"
      let bodyClean = body.split('\n>')[0].split('\n--')[0].split('wrote:')[0].split('написал(а):')[0].trim();
      // Отрезаем подпись самого пользователя (часто после "С уважением" или "Best regards")
      // Но с этим нужно быть осторожным, пока оставим базовые отсечения
      
      const keywords = ["unsubscribe", "отписаться", "отписка"];
      // Уменьшаем false positives: проверяем, что ключевое слово не является частью длинного текста-цитаты
      // Если кто-то просто переслал письмо или ответил с сохранением истории
      const hasKeywordInBody = keywords.some(k => bodyClean.indexOf(k) !== -1);
      const hasUnsubInSubject = subject.indexOf("unsubscribe") !== -1;

      // Если в чистом тексте есть ключевое слово ИЛИ тема специфическая
      if (hasKeywordInBody || hasUnsubInSubject) {
        const match = fromRaw.match(emailRegex);
        if (match && match[1]) {
          const email = match[1].trim();
          // Добавляем адрес, если это не наш адрес
          if (email !== myEmail && !emails.includes(email)) {
            emails.push(email);
          }
        }
      }
    }
    
    // В любом случае помечаем цепочку как обработанную, чтобы не сканировать её вечно
    label.addToThread(thread); 
  });

  return emails;
}

/**
 * Получает текущие настройки расписания.
 */
function getScheduleSettings() {
  const props = PropertiesService.getScriptProperties();
  return {
    startHour: parseInt(props.getProperty('START_HOUR') || '8'),
    endHour: parseInt(props.getProperty('END_HOUR') || '19'),
    workDays: JSON.parse(props.getProperty('WORK_DAYS') || '[1,2,3,4,5]') // Пн-Пт по умолчанию
  };
}

/**
 * Сохраняет настройки расписания и обновляет триггер.
 */
function saveScheduleSettings(settings) {
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('START_HOUR', settings.startHour.toString());
    props.setProperty('END_HOUR', settings.endHour.toString());
    props.setProperty('WORK_DAYS', JSON.stringify(settings.workDays));
    
    // После сохранения настроек — обновляем триггер на "сейчас", 
    // чтобы он сразу применил новые правила времени
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName("Log") || ss.insertSheet("Log");
    logSheet.appendRow([new Date(), "Настройки расписания обновлены. Перепланирование..."]);
    
    // Перезапуск триггера на ближайшее возможное время по новым правилам
    scheduleNextTrigger(logSheet, "Обновление расписания");
    
    return { ok: true };
  } catch (e) {
    return { ok: false, error: e.message };
  }
}



