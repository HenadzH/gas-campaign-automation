// StatsReporting.gs
// Модуль для отправки ежедневной статистики в центральную таблицу

// Вставьте сюда ID вашей общей таблицы (из адресной строки: .../d/ВОТ_ЭТОТ_ID/edit...)
var MASTER_SHEET_ID = 'ВСТАВЬТЕ_СЮДА_ID_ВАШЕЙ_ОБЩЕЙ_ТАБЛИЦЫ'; 

/**
 * Эта функция собирает статистику за сегодня и отправляет её в общую таблицу.
 * Её нужно поставить на триггер (например, на 23:00).
 */
function reportDailyStatsToMaster() {
  if (MASTER_SHEET_ID === 'ВСТАВЬТЕ_СЮДА_ID_ВАШЕЙ_ОБЩЕЙ_ТАБЛИЦЫ') {
    Logger.log('Не указан MASTER_SHEET_ID в файле StatsReporting.gs');
    return;
  }

  try {
    // 1. Открываем общую таблицу
    var masterSS = SpreadsheetApp.openById(MASTER_SHEET_ID);
    var statsSheet = masterSS.getSheetByName('GlobalStats');
    
    // Если листа нет — создаем и пишем заголовки
    if (!statsSheet) {
      statsSheet = masterSS.insertSheet('GlobalStats');
      statsSheet.appendRow(['Дата', 'Аккаунт', 'Отправлено', 'Лимит', 'Ошибки/Баунсы']);
    }
    
    // 2. Собираем данные текущего аккаунта
    var myEmail = Session.getActiveUser().getEmail();
    var sentCount = getTodaySentCount(); // Из CampaignCore.gs
    var bounces = getTodayBounceCount(); // Новая функция ниже
    
    // 3. Лимит (берем из настроек или константу)
    const props = PropertiesService.getScriptProperties();
    // Попытаемся определить лимит динамически, если он считается, иначе берем константу
    // В CampaignCore.gs используется const DAILY_LIMIT = 90; 
    // Мы не можем её прочитать напрямую из другого файла если она не глобальная, но можем продублировать или просто записать факт
    
    // 4. Записываем строку
    var todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    
    statsSheet.appendRow([
      todayStr, 
      myEmail, 
      sentCount, 
      90, // Ваш лимит
      bounces
    ]);
    
    Logger.log('Статистика успешно отправлена в общую таблицу.');
    
  } catch (e) {
    Logger.log('Ошибка отправки статистики: ' + e.message);
    // Можно записать ошибку в локальный лог
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var log = ss.getSheetByName('Log');
    if (log) log.appendRow([new Date(), 'Ошибка StatsReporting: ' + e.message]);
  }
}

/**
 * Подсчитывает количество баунсов (отказов) за сегодня по листу Bounced
 */
function getTodayBounceCount() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Bounced');
  if (!sheet) return 0;
  
  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return 0;
  
  var today = new Date();
  var todayStr = today.toDateString(); // "Mon Feb 16 2026"
  
  var count = 0;
  // Пропускаем заголовок
  for (var i = 1; i < data.length; i++) {
    var ts = data[i][0]; // Timestamp
    // Проверяем, является ли ts датой и совпадает ли день
    if (ts instanceof Date && ts.toDateString() === todayStr) {
      count++;
    }
  }
  return count;
}

/**
 * Устанавливает триггер на отправку отчета каждый день в 23:30
 */
function setupStatsTrigger() {
  // Удаляем старые триггеры этой функции, чтобы не дублировать
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'reportDailyStatsToMaster') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  
  ScriptApp.newTrigger('reportDailyStatsToMaster')
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .nearMinute(30)
    .create();
    
  Logger.log('Триггер статистики установлен на 23:30.');
}
