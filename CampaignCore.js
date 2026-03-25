// CampaignCore.gs
// Основная логика отправки, триггеры, lock и планирование

const DAILY_LIMIT = 90;
const LOCK_TIMEOUT_MS = 10 * 1000;
const CAMPAIGN_HANDLER = "emailCampaignManager";

function acquireLock(timeoutMs) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(timeoutMs || LOCK_TIMEOUT_MS);
    return lock;
  } catch (e) {
    return null;
  }
}

function clearOldTriggers(existingTriggers) {
  const triggers = existingTriggers || ScriptApp.getProjectTriggers();
  for (const trigger of triggers) {
    try {
      if (trigger.getHandlerFunction && trigger.getHandlerFunction() === CAMPAIGN_HANDLER) {
        ScriptApp.deleteTrigger(trigger);
      }
    } catch (e) { Logger.log("clearOldTriggers error: " + e); }
  }
}

function nextBusinessDayAt(hourPreferred) {
  const props = PropertiesService.getScriptProperties();
  const startHour = parseInt(props.getProperty('START_HOUR') || '8');
  const workDays = JSON.parse(props.getProperty('WORK_DAYS') || '[1,2,3,4,5]');

  const now = new Date();
  let d = new Date(now.getTime());
  d.setHours(hourPreferred || startHour, 0, 0, 0);

  if (d <= now) d.setDate(d.getDate() + 1);

  // Ищем ближайший разрешенный день
  let safeCount = 0;
  while (!workDays.includes(d.getDay()) && safeCount < 14) {
    d.setDate(d.getDate() + 1);
    safeCount++;
  }
  return d;
}

function scheduleNextTrigger(logSheet, reason, nextDate, existingTriggers) {
  clearOldTriggers(existingTriggers);
  const props = PropertiesService.getScriptProperties();
  const startHour = parseInt(props.getProperty('START_HOUR') || '8');
  let nextTriggerTime = nextDate || nextBusinessDayAt(startHour);

  // Проверяем, что время не в прошлом
  const now = new Date();
  if (nextTriggerTime <= now) {
    Logger.log(`Внимание: запланированное время (${nextTriggerTime}) уже прошло!`);
    nextTriggerTime = new Date(now.getTime() + 5 * 60 * 1000); // Через 5 минут
  }

  const tz = Session.getScriptTimeZone();
  const formattedTime = Utilities.formatDate(nextTriggerTime, tz, 'yyyy-MM-dd HH:mm:ss');

  let createdTriggers = [];

  try {
    // Пытаемся создать основной триггер
    const mainTrigger = ScriptApp.newTrigger(CAMPAIGN_HANDLER)
      .timeBased()
      .at(nextTriggerTime)
      .create();

    createdTriggers.push(mainTrigger);
    if (existingTriggers) {
      existingTriggers.push(mainTrigger);
    }

    if (logSheet) {
      logSheet.appendRow([new Date(), `${reason} Основной триггер создан на ${formattedTime}`]);
    }
    return createdTriggers;
  } catch (e) {
    Logger.log(`Ошибка создания основного триггера: ${e.message || e}`);
    if (logSheet) {
      logSheet.appendRow([new Date(), `ERROR creating main trigger: ${e.message || e}`]);
    }
  }

  // Если основной триггер не создан, создаем резервный
  try {
    const fallbackTime = new Date(Date.now() + 5 * 60 * 1000);
    const fallbackTrigger = ScriptApp.newTrigger(CAMPAIGN_HANDLER)
      .timeBased()
      .at(fallbackTime)
      .create();

    createdTriggers.push(fallbackTrigger);
    if (existingTriggers) {
      existingTriggers.push(fallbackTrigger);
    }

    if (logSheet) {
      logSheet.appendRow([
        new Date(),
        `Создан резервный триггер на ${Utilities.formatDate(fallbackTime, tz, 'yyyy-MM-dd HH:mm:ss')}`
      ]);
    }
    return createdTriggers;
  } catch (err) {
    Logger.log(`Ошибка создания резервного триггера: ${err.message || err}`);
    if (logSheet) {
      logSheet.appendRow([new Date(), `ERROR creating fallback trigger: ${err.message || err}`]);
    }
  }
  return createdTriggers;
}


// Вспомогательная функция: безопасное чтение листа Email
function readEmailListFromSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const emailSheet = ss.getSheetByName("Email");
  if (!emailSheet) return [];
  const last = emailSheet.getLastRow();
  if (last < 2) return [];
  const values = emailSheet.getRange(2, 1, last - 1, 1).getValues();
  return values.map(r => String(r[0] || '').trim()).filter(Boolean);
}

// Подсчёт отправок за сегодня по SendLog (без ScriptProperties)
function getTodaySentCount() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sendLogSheet = ss.getSheetByName("SendLog");
  if (!sendLogSheet) return 0;

  const data = sendLogSheet.getDataRange().getValues();
  if (data.length <= 1) return 0;

  const tz = Session.getScriptTimeZone();
  const todayString = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');

  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const ts = row[0];
    const status = String(row[3] || '');
    if (ts instanceof Date) {
      const d = Utilities.formatDate(ts, tz, 'yyyy-MM-dd');
      if (d === todayString && status === 'Sent') count++;
    }
  }
  return count;
}

/**
 * Ищет следующую цель для отправки (email + promptID).
 * Возвращает {email, promptID} или null, если ничего не осталось.
 */
function findNextTarget() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const emailSheet = ss.getSheetByName("Email");
  const promptSheet = ss.getSheetByName("Prompts");
  if (!emailSheet || !promptSheet) return null;

  const emailList = readEmailListFromSheet();
  if (emailList.length === 0) return null;

  // --- Чтение Prompts ---
  const promptData = promptSheet.getDataRange().getValues();
  if (promptData.length <= 1) return null;

  const promptHeaderRaw = promptData[0] || [];
  const headerMap = promptHeaderRaw.map(h => String(h || '').trim());

  function colIndex(name) {
    const idx = headerMap.findIndex(h => h.toLowerCase() === name.toLowerCase());
    return idx >= 0 ? idx : -1;
  }
  const idxPromptID = colIndex('PromptID') !== -1 ? colIndex('PromptID') : colIndex('promptid');
  const idxSequence = colIndex('Sequence') !== -1 ? colIndex('Sequence') : (colIndex('Order') !== -1 ? colIndex('Order') : -1);
  const idxEnabled = colIndex('Enabled') !== -1 ? colIndex('Enabled') : -1;

  const promptsList = [];
  for (let i = 1; i < promptData.length; i++) {
    const row = promptData[i];
    const pid = (idxPromptID !== -1) ? String(row[idxPromptID] || '').trim() : '';
    if (!pid) continue;
    const seqRaw = (idxSequence !== -1) ? row[idxSequence] : '';
    const seq = (seqRaw === '' || seqRaw === null || typeof seqRaw === 'undefined') ? 0 : Number(seqRaw) || 0;
    let enabled = true;
    if (idxEnabled !== -1) {
      const e = row[idxEnabled];
      const s = String(typeof e === 'boolean' ? e : (e || '')).trim().toLowerCase();
      if (s === 'false' || s === '0' || s === '') enabled = false;
    }
    const promptObj = { __rowIndex: i + 1, PromptID: pid, Sequence: seq, Enabled: enabled };
    promptsList.push(promptObj);
  }

  const activePrompts = promptsList
    .filter(p => p.Enabled !== false)
    .sort((a, b) => (a.Sequence !== b.Sequence) ? a.Sequence - b.Sequence : a.__rowIndex - b.__rowIndex);

  if (activePrompts.length === 0) return null;
  const promptOrder = activePrompts.map(p => p.PromptID);

  const sendLogSheet = ss.getSheetByName("SendLog");
  const sentLogData = (sendLogSheet && sendLogSheet.getLastRow() > 1) ? sendLogSheet.getDataRange().getValues().slice(1) : [];
  // Кэшируем пары email||promptID
  const sentPairs = new Set(sentLogData.map(row => `${String(row[1] || '').toLowerCase()}||${String(row[2] || '')}`));

  for (const promptID of promptOrder) {
    for (const email of emailList) {
      if (!sentPairs.has(`${email.toLowerCase()}||${promptID}`)) {
        return { email: email, promptID: promptID };
      }
    }
  }
  return null;
}

// Основная функция-менеджер рассылки (prompt-major, 1 отправка за запуск)
// Основная функция-менеджер рассылки (prompt-major, 1 отправка за запуск)
function emailCampaignManager() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let logSheet = ss.getSheetByName("Log") || ss.insertSheet("Log");

  // ПОЛУЧАЕМ ТРИГГЕРЫ ОДИН РАЗ ЗА ВЕСЬ ЗАПУСК (ЛИМИТЫ!)
  const allTriggers = ScriptApp.getProjectTriggers();

  // --- 1. ОПЕРЕЖАЮЩЕЕ ПЛАНИРОВАНИЕ (Early Scheduling) ---
  // Сразу создаем резервный триггер на случай, если скрипт упадет в процессе.
  // Если всё пройдет штатно, мы в конце перезапишем его на более точное время.
  let earlyTriggers = [];
  try {
    earlyTriggers = scheduleNextTrigger(null, "Early Fallback", new Date(Date.now() + 20 * 60 * 1000), allTriggers) || [];
  } catch (e) {
    Logger.log("Early schedule failed: " + e);
  }

  // Обновляем метку последней активности для сторожа
  PropertiesService.getScriptProperties().setProperty('LAST_ACTIVITY_MS', Date.now().toString());

  // Убедимся, что системные триггеры существуют
  try {
    ensureBounceTriggerExists(allTriggers);
    ensureSystemWatchdogTrigger(allTriggers);
    // Проверяем отписки и СРАЗУ удаляем их из таблицы, если нашли
    const manualUnsubs = getManualUnsubscribedEmails();
    if (manualUnsubs && manualUnsubs.length > 0) {
      removeEmailsFromSheet(manualUnsubs, "Manual Unsubscribe");
    }
  } catch (e) {
    Logger.log('Maintenance error: ' + (e.message || e));
  }

  const lock = acquireLock(5000);
  if (!lock) {
    logSheet.appendRow([new Date(), "Locked: another instance is running. Fallback is cleaned up."]);
    // Удаляем earlyFallback триггеры, так как другая инстанция жива и она сама запланирует следующий запуск
    earlyTriggers.forEach(t => {
      try {
        ScriptApp.deleteTrigger(t);
      } catch (err) { }
    });
    return;
  }

  // Флаг, был ли запланирован следующий запуск
  let nextTriggerScheduled = false;

  try {
    const props = PropertiesService.getScriptProperties();
    const startHour = parseInt(props.getProperty('START_HOUR') || '8');
    const endHour = parseInt(props.getProperty('END_HOUR') || '19');
    const workDays = JSON.parse(props.getProperty('WORK_DAYS') || '[1,2,3,4,5]');

    const now = new Date();
    const hour = now.getHours();
    const day = now.getDay();

    // Проверка рабочих часов и рабочих дней по настройкам
    if (!workDays.includes(day) || hour < startHour || hour >= endHour) {
      scheduleNextTrigger(logSheet, "Вне времени отправки по настройкам.", null, allTriggers);
      nextTriggerScheduled = true;
      return;
    }

    // Сбрасываем флаг ручной остановки, так как мы либо запущены вручную, либо триггером (который мы разрешили)
    props.deleteProperty('USER_STOPPED');

    let dailyCount = getTodaySentCount();
    if (dailyCount >= DAILY_LIMIT) {
      scheduleNextTrigger(logSheet, "Дневной лимит достигнут.", null, allTriggers);
      nextTriggerScheduled = true;
      return;
    }

    const emailSheet = ss.getSheetByName("Email");
    const promptSheet = ss.getSheetByName("Prompts");
    let sendLogSheet = ss.getSheetByName("SendLog");
    if (!emailSheet || !promptSheet) {
      logSheet.appendRow([new Date(), "ОШИБКА: Один из листов 'Email' или 'Prompts' не найден."]);
      return;
    }
    if (!sendLogSheet) {
      sendLogSheet = ss.insertSheet("SendLog");
      sendLogSheet.appendRow(["Timestamp", "Email", "PromptID", "Status"]);
    }
    // Читаем список Email и ищем цель через вспомогательную функцию
    const target = findNextTarget();

    if (!target) {
      logSheet.appendRow([new Date(), "КАМПАНИЯ ЗАВЕРШЕНА: Все письма отправлены."]);

      // Отправляем уведомление в Telegram (один раз)
      if (props.getProperty('FINISHED_NOTIFIED') !== 'true') {
        if (typeof sendCampaignFinishedReport === "function") {
          sendCampaignFinishedReport();
          props.setProperty('FINISHED_NOTIFIED', 'true');
        }
      }

      clearOldTriggers(allTriggers);
      nextTriggerScheduled = true;
      return;
    }
    const targetEmail = target.email;
    const targetPromptID = target.promptID;

    try {
      const result = sendPromptToEmail(targetPromptID, targetEmail);
      if (result && result.ok) {
        ss.getSheetByName("SendLog").appendRow([new Date(), targetEmail, targetPromptID, "Sent"]);
        dailyCount++;

        // Уведомление о начале рассылки и утренний отчет (на первом письме за сегодня)
        if (dailyCount === 1) {
          sendMorningTGReport();
        }

        logSheet.appendRow([new Date(), `Отправлено ${targetPromptID} на ${targetEmail}`, dailyCount]);

        // Сбрасываем флаг завершения, так как мы только что успешно что-то отправили
        props.deleteProperty('FINISHED_NOTIFIED');
      } else {
        const errMsg = result && result.error ? result.error : 'unknown';
        ss.getSheetByName("SendLog").appendRow([new Date(), targetEmail, targetPromptID, `Error: ${errMsg}`]);
        logSheet.appendRow([new Date(), `ОШИБКА отправки на ${targetEmail}: ${errMsg}`, dailyCount]);
        if (result && result.quotaExceeded) {
          scheduleNextTrigger(logSheet, "Лимит превышен. Ждем 9:00.", nextBusinessDayAt(9), allTriggers);
          nextTriggerScheduled = true;
          return;
        }
      }
    } catch (e) {
      logSheet.appendRow([new Date(), `CRITICAL ERROR in send: ${e.message}\n${e.stack}`, dailyCount]);
    }

    // Планируем следующий шаг, если еще не превышен лимит
    if (dailyCount < DAILY_LIMIT) {
      const delay = Math.floor(Math.random() * 5) + 6; // 6-10 мин
      scheduleNextTrigger(logSheet, "Пауза", new Date(Date.now() + delay * 60 * 1000), allTriggers);
      nextTriggerScheduled = true;
    } else {
      scheduleNextTrigger(logSheet, "Дневной лимит достигнут.", null, allTriggers);
      nextTriggerScheduled = true;
    }

  } catch (globalError) {
    logSheet.appendRow([new Date(), `GLOBAL SCRIPT ERROR: ${globalError.message}\n${globalError.stack}`]);
  } finally {
    // Обновляем метку последней активности перед выходом
    PropertiesService.getScriptProperties().setProperty('LAST_ACTIVITY_MS', Date.now().toString());

    // ЕСЛИ ПО КАКОЙ-ТО ПРИЧИНЕ ТРИГГЕР НЕ БЫЛ СОЗДАН — СОЗДАЕМ АВАРИЙНЫЙ ЧЕРЕЗ 15 МИНУТ
    if (!nextTriggerScheduled) {
      try {
        scheduleNextTrigger(logSheet, "Аварийное восстановление (триггер не был создан в цикле)", new Date(Date.now() + 15 * 60 * 1000), allTriggers);
      } catch (err) {
        Logger.log("Failed to schedule emergency trigger: " + err);
      }
    }

    // Очищаем старые логи, чтобы таблица не разрасталась бесконечно
    try {
      trimLogSheet();
    } catch (e) {
      Logger.log("Error trimming log sheet: " + e);
    }

    if (lock) lock.releaseLock();
  }
}

/**
 * Системный "сторожевой" триггер.
 * Создает ежечасное задание, которое проверяет, не "заснула" ли рассылка.
 */
function ensureSystemWatchdogTrigger(existingTriggers) {
  const handler = 'systemWatchdog';
  const triggers = existingTriggers || ScriptApp.getProjectTriggers();
  const props = PropertiesService.getScriptProperties();

  // Принудительно очищаем старый ежедневный триггер при переходе на новую версию
  if (props.getProperty('WATCHDOG_VERSION') !== 'hourly_v1') {
    for (let t of triggers) {
      if (t.getHandlerFunction() === handler) ScriptApp.deleteTrigger(t);
    }
    ScriptApp.newTrigger(handler).timeBased().everyHours(1).create();
    props.setProperty('WATCHDOG_VERSION', 'hourly_v1');
    return;
  }

  // Обычная проверка
  for (let t of triggers) {
    if (t.getHandlerFunction() === handler) return;
  }
  // Создаем проверку каждый час
  ScriptApp.newTrigger(handler).timeBased().everyHours(1).create();
}

/**
 * Функция-сторож: вызывается каждый час.
 * Проверяет наличие триггеров и при их отсутствии перезапускает цикл.
 */
function systemWatchdog() {
  // ПОЛУЧАЕМ ТРИГГЕРЫ ОДИН РАЗ (ЛИМИТЫ!)
  const allTriggers = ScriptApp.getProjectTriggers();
  const hasCampaignTrigger = allTriggers.some(t => t.getHandlerFunction() === CAMPAIGN_HANDLER);
  const props = PropertiesService.getScriptProperties();
  
  if (props.getProperty('USER_STOPPED') === 'true') return;

  const nowMs = Date.now();
  const lastActivityMs = parseInt(props.getProperty('LAST_ACTIVITY_MS') || '0');
  const minutesSinceActivity = (nowMs - lastActivityMs) / (1000 * 60);

  // Условия для принудительного перезапуска:
  // 1. Либо триггер вообще пропал.
  // 2. Либо триггер есть, но последняя активность была более 45 минут назад (завис).
  const isRunningTime = () => {
    const now = new Date();
    const startHour = parseInt(props.getProperty('START_HOUR') || '8');
    const endHour = parseInt(props.getProperty('END_HOUR') || '19');
    const workDays = JSON.parse(props.getProperty('WORK_DAYS') || '[1,2,3,4,5]');
    return workDays.includes(now.getDay()) && now.getHours() >= startHour && now.getHours() < endHour;
  };

  // Исправление "Blind spot": если скрипт завис в конце рабочего дня,
  // isRunningTime() может стать false к моменту проверки watchdog,
  // и зависший триггер останется висеть до следующего утра.
  // Если прошло больше 45 минут, триггер завис независимо от того, рабочее ли сейчас время.
  const needsRecovery = !hasCampaignTrigger || minutesSinceActivity > 45;

  if (needsRecovery) {
    // Проверка, есть ли еще работа
    const nextTarget = findNextTarget();
    if (!nextTarget) return;

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const logSheet = ss.getSheetByName("Log") || ss.insertSheet("Log");
    const reason = !hasCampaignTrigger ? "Триггер потерян" : `Зависание (нет активности ${Math.round(minutesSinceActivity)} мин)`;

    logSheet.appendRow([new Date(), `WATCHDOG RECOVERY: ${reason}. Перезапуск...`]);
    // Передаем allTriggers!
    scheduleNextTrigger(logSheet, "Watchdog Auto-Recovery", new Date(Date.now() + 2 * 60 * 1000), allTriggers);

    try {
      const myEmail = Session.getActiveUser().getEmail();
      const msg = `⚠️ <b>Watchdog Recovery</b>\nАккаунт: <code>${myEmail}</code>\nПричина: ${reason}.\nРассылка возобновлена автоматически.`;
      if (typeof sendTelegram === "function") sendTelegram(msg);
    } catch (e) { }
  }
}


// Возвращает статус кампании: dailyCount, nextRunISO (если есть)
function getCampaignStatus() {
  const dailyCount = getTodaySentCount();
  // В этой версии мы не храним nextRunISO в ScriptProperties, поэтому возвращаем null
  return { dailyCount: dailyCount, nextRunISO: null };
}

/**
 * Очищает старые записи в листе Log, оставляя только последние 1000 строк.
 * Это предотвращает разрастание таблицы при долгой работе скрипта.
 */
function trimLogSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("Log");
  if (!logSheet) return;

  const maxRows = 1000;
  const numRows = logSheet.getLastRow();

  // Если строк больше, чем maxRows + буфер (например, 200), удаляем лишние сверху (кроме заголовка, если есть)
  if (numRows > maxRows + 200) {
    const rowsToDelete = numRows - maxRows;
    // Оставляем первую строку, если это заголовок
    // Проверим, есть ли заголовок
    const firstRowVal = logSheet.getRange(1, 1).getValue();
    const startRow = (String(firstRowVal).toLowerCase().indexOf('time') !== -1) ? 2 : 1;

    logSheet.deleteRows(startRow, rowsToDelete);
    logSheet.appendRow([new Date(), `System: trimmed ${rowsToDelete} old log entries.`]);
  }
}
/**
 * Остановка кампании (удаление триггеров).
 */
function stopCampaign() {
  clearOldTriggers();
  PropertiesService.getScriptProperties().setProperty('USER_STOPPED', 'true');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName("Log") || ss.insertSheet("Log");
  logSheet.appendRow([new Date(), "Кампания остановлена пользователем."]);
}

/* ----------------- Bounce handling: checkDeliveryFailures ----------------- */

/**
 * Проверяет почту на сообщения о недоставке (по эвристике),
 * собирает permanent bounce адреса, удаляет их из листа Email,
 * добавляет записи в Bounced, Suppression, SendLog и Log,
 * помечает треды меткой Processed-Bounce.
 */
function checkDeliveryFailures() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var emailSheet = ss.getSheetByName("Email");
  var bouncedSheet = ss.getSheetByName("Bounced") || ss.insertSheet("Bounced");
  var sendLog = ss.getSheetByName("SendLog") || ss.insertSheet("SendLog");
  var logSheet = ss.getSheetByName("Log") || ss.insertSheet("Log");

  // Инициализация заголовков, если листы только что созданы
  if (bouncedSheet.getLastRow() === 0) bouncedSheet.appendRow(['Timestamp', 'Email']);
  if (sendLog.getLastRow() === 0) sendLog.appendRow(['Timestamp', 'Email', 'PromptID', 'Status']);
  if (logSheet.getLastRow() === 0) logSheet.appendRow(['Timestamp', 'Message']);

  // Поиск тредов с bounce-письмами (эвристика)
  const threadLabelName = 'Processed-Bounce';
  const threadLabel = GmailApp.getUserLabelByName(threadLabelName) || GmailApp.createLabel(threadLabelName);

  // ОПТИМИЗИРОВАННЫЙ ПОИСК: Игнорируем уже обработанные ( -label:Processed-Bounce )
  var query = 'from:(mailer-daemon@googlemail.com OR "Mail Delivery Subsystem") -label:' + threadLabelName;
  var threads = [];
  var allFoundThreads = [];
  var searchIndex = 0;

  // Цикл для обработки большого объема баунсов (до 300 за раз)
  try {
    do {
      threads = GmailApp.search(query, searchIndex, 50);
      if (threads.length > 0) {
        allFoundThreads = allFoundThreads.concat(threads);
        searchIndex += 50;
      }
    } while (threads.length === 50 && searchIndex < 300);
  } catch (e) {
    Logger.log('checkDeliveryFailures: Gmail search error: ' + (e.message || e));
    logSheet.appendRow([new Date(), 'checkDeliveryFailures: Gmail search error: ' + (e.message || e)]);
    // Продолжаем работу с тем, что успели найти
  }

  Logger.log("Найдено НОВЫХ писем об ошибках: " + allFoundThreads.length);

  var permanentEmails = [];
  

  // Регулярка для извлечения email
  var emailRegex = /([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/g;

  // 1. Собираем баунсы из системных сообщений
  allFoundThreads.forEach(function (thread) {
    try {
      var messages = thread.getMessages();
      var threadHasBounce = false;
      messages.forEach(function (msg) {
        try {
          var body = msg.getBody ? String(msg.getBody()) : String(msg.getPlainBody ? msg.getPlainBody() : '');
          var subject = String(msg.getSubject() || '');

          var isPermanent =
            (body && body.indexOf("550 Disabled") !== -1) ||
            (body && body.indexOf("Адрес не найден") !== -1) ||
            (body && body.indexOf("mailbox unavailable") !== -1) ||
            (body && body.indexOf("не принимает входящие письма") !== -1) ||
            (body && body.indexOf("550 Mailbox full") !== -1) ||
            (body && body.indexOf("временная ошибка") !== -1) ||
            (body && body.indexOf("Почтовый ящик получателя заполнен") !== -1) ||
            (body && body.indexOf("inbox is out of storage space") !== -1) ||
            (body && body.indexOf("DNS type 'mx' lookup") !== -1) ||
            (body && body.indexOf("DNS Error: Domain name not found") !== -1) ||
            (body && body.indexOf("The email account that you tried to reach does not exist") !== -1) ||
            (subject && (subject.indexOf("Address not found") !== -1 || subject.indexOf("Delivery Status Notification (Failure)") !== -1));

          if (isPermanent) {
            threadHasBounce = true;
            var matches = body.match(emailRegex);
            if (matches && matches.length) {
              matches.forEach(function (m) {
                var norm = String(m).trim().toLowerCase();
                if (norm && permanentEmails.indexOf(norm) === -1) permanentEmails.push(norm);
              });
            }
          }
        } catch (msgErr) { /* ignore */ }
      });
      if (threadHasBounce) thread.addLabel(threadLabel);
    } catch (thrErr) { /* ignore */ }
  });

  // 2. Добавляем тех, кто отписался вручную через getManualUnsubscribedEmails() (из UIAndUnsubscribe.gs)
  try {
    var manualUnsubs = getManualUnsubscribedEmails();
    if (manualUnsubs && manualUnsubs.length > 0) {
      manualUnsubs.forEach(function (m) {
        if (permanentEmails.indexOf(m) === -1) permanentEmails.push(m);
      });
    }
  } catch (errUnsub) {
    Logger.log('Error getting manual unsubscribes: ' + errUnsub);
  }

  // Уникализируем список адресов
  permanentEmails = permanentEmails.filter(function (v, i, a) { return a.indexOf(v) === i; });

  if (permanentEmails.length === 0) {
    logSheet.appendRow([new Date(), 'checkDeliveryFailures: no bounces or unsubscribes found']);
    return;
  }

  // Вызываем универсальную функцию удаления
  removeEmailsFromSheet(permanentEmails, "Bounce/Unsub");

  logSheet.appendRow([new Date(), 'checkDeliveryFailures: finished processing']);
}

/**
 * Универсальная функция удаления адресов из листа Email и записи в Bounced/Log.
 * @param {string[]} emailsToRemove Список адресов для удаления.
 * @param {string} logReason Причина для записи в лог.
 */
function removeEmailsFromSheet(emailsToRemove, logReason) {
  if (!emailsToRemove || emailsToRemove.length === 0) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const emailSheet = ss.getSheetByName("Email");
  const bouncedSheet = ss.getSheetByName("Bounced") || ss.insertSheet("Bounced");
  const sendLog = ss.getSheetByName("SendLog") || ss.insertSheet("SendLog");
  const logSheet = ss.getSheetByName("Log") || ss.insertSheet("Log");

  const emailsLower = emailsToRemove.map(e => e.toLowerCase().trim());
  let removedCount = 0;

  if (emailSheet) {
    const data = emailSheet.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      const email = String(data[i][0] || '').toLowerCase().trim();
      if (email && emailsLower.indexOf(email) !== -1) {
        emailSheet.deleteRow(i + 1);
        removedCount++;
        // Записываем только те, что реально удалили (чтобы не дублировать в Bounced)
        bouncedSheet.appendRow([new Date(), email]);
        sendLog.appendRow([new Date(), email, 'AUTO', 'Removed: ' + logReason]);
      }
    }
  }

  logSheet.appendRow([new Date(), `Удалено адресов (${logReason}): ${removedCount}. Список: ${emailsLower.join(', ')}`]);
}


/**
 * Создаёт ежедневный триггер для checkDeliveryFailures, если его нет.
 */
function ensureBounceTriggerExists(existingTriggers) {
  var handler = 'checkDeliveryFailures';
  var hour = 9;
  try {
    var triggers = existingTriggers || ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      var t = triggers[i];
      try {
        if (t.getHandlerFunction && t.getHandlerFunction() === handler) return;
      } catch (e) { /* ignore */ }
    }
    ScriptApp.newTrigger(handler).timeBased().everyDays(1).atHour(hour).create();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const log = ss.getSheetByName('Log') || ss.insertSheet('Log');
    log.appendRow([new Date(), 'Создан ежедневный триггер для ' + handler + ' в ' + hour + ':00']);
  } catch (e) {
    Logger.log('ensureBounceTriggerExists error: ' + (e.message || e));
  }
}
