// MailUtils.gs
// Утилиты и отправка писем через MailApp
// НЕТ WebApp-отписок, НЕТ ScriptProperties, только mailto-отписка и List-Unsubscribe.

/* --- GLOBALS --- */
GLOBALS.UNSUBSCRIBE_EMAIL = GLOBALS.UNSUBSCRIBE_EMAIL || 'rebusvet.by@gmail.com';


/* --- Конфигурация отправки --- */
var MAX_SEND_RETRIES = typeof MAX_SEND_RETRIES !== 'undefined' ? MAX_SEND_RETRIES : 2;
var BASE_BACKOFF_MS = typeof BASE_BACKOFF_MS !== 'undefined' ? BASE_BACKOFF_MS : 5000;
var HTML_SIZE_WARNING_BYTES = typeof HTML_SIZE_WARNING_BYTES !== 'undefined' ? HTML_SIZE_WARNING_BYTES : 200 * 1024;

/* --- Шаблон письма --- */
var SIGNATURE_TEMPLATE = SIGNATURE_TEMPLATE || `
<div style="margin:0;padding:0;background:#f4f8fc;font-family:'Segoe UI',sans-serif;color:#333;">
  <div style="max-width:720px;margin:auto;background:#fff;border-radius:12px;overflow:hidden;box-shadow:0 0 20px rgba(0,0,0,0.08);">
    
    <!-- HEADER: Скрывается если title пуст -->
    <div id="headerBlock" style="background:#cce6ff;padding:30px;text-align:center; display: <?= titleDisplay ?>;">
      <h1 style="margin:0;font-size:26px;color:#003366;"><?= title ?></h1>
    </div>

    <!-- IMAGE: Скрывается если imageURL пуст -->
    <div id="imageBlock" style="text-align:center;padding:20px;background:#f0f4f8; display: <?= imageDisplay ?>;">
       <img src="<?= imageURL ?>" alt="<?= title ?>" style="max-width:90%;border-radius:10px;box-shadow:0 4px 12px rgba(0,0,0,0.1);margin-bottom:10px;">
      <p style="font-size:12px;color:#555;"><?= imageDescription ?></p>
    </div>

    <div style="padding:30px;">
      <div style="font-size:16px; line-height:1.6; color:#444;">
        <?! bodyHtml ?>
      </div>
      
      <p style="margin-top:30px;font-size:16px;"><strong>Напишите нам</strong> — мы подскажем подходящее решение и актуальные цены.</p>
      <div style="text-align:center;margin-top:20px;">
        <div style="margin-bottom:15px;">
          <a href="https://mindrayanimal.by" style="background:#4da6ff;color:#fff;padding:12px 24px;text-decoration:none;border-radius:6px;font-weight:bold;box-shadow:0 2px 6px rgba(0,0,0,0.2);display:inline-block;">Связаться с нами</a>
        </div>
        <p style="margin-top:5px;font-size:13px;color:#555;">или перейдите по ссылке: <a href="https://mindrayanimal.by" style="color:#4da6ff;">mindrayanimal.by</a></p>
      </div>
      <p style="margin-top:30px;text-align:center;font-size:14px;">
        +375 29 129 00 28 &nbsp; | &nbsp; ✉️ info@mindrayanimal.by<br>
        ООО «Ребус Хэлс» — официальный дилер Mindray в Республике Беларусь
      </p>
      <div style="text-align:center;margin-top:30px;">
        <img src="https://mindrayanimal.by/wp-content/uploads/2025/05/Rebus-logo-6.png" alt="Rebus Vet Logo" style="max-width:120px;opacity:0.9;">
      </div>
      <p style="margin-top:20px;text-align:center;font-size:12px;color:#777;">
        Вы получили это письмо, так как оставили свои контактные данные для связи с Mindray Vet.<br>
        Если вы не хотите получать такие письма, нажмите 
        <a href="__UNSUBSCRIBE_URL_PLACEHOLDER__" style="color:#4da6ff;">Отписаться от рассылки</a>.
      </p>
    </div>
  </div>
</div>
`;

/* ----------------- Утилиты ----------------- */

function unescapeBackslashes(str) {
  if (!str) return '';
  return String(str)
    .replace(/\\r\\n/g, '\r\n')
    .replace(/\\n/g, '\n')
    .replace(/\\"/g, '"')
    .replace(/\\'/g, "'")
    .replace(/\\\\/g, '\\');
}

function decodeHtmlEntities(str) {
  if (!str) return '';
  return String(str)
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&amp;/g, '&');
}

function sanitizeHtmlFromSheet(raw) {
  if (!raw) return '';
  var s = String(raw);
  // Убираем лишние кавычки, если ячейка их добавила
  if (s.length >= 2 && ((s[0] === '"' && s[s.length - 1] === '"') || (s[0] === "'" && s[s.length - 1] === "'"))) {
    s = s.slice(1, -1);
  }
  s = unescapeBackslashes(s);
  s = decodeHtmlEntities(s);

  // УЛУЧШЕНИЕ: Если в тексте нет HTML-тегов, заменяем переносы строк на <br>
  // Это позволит писать обычный текст в таблицу без знания HTML
  if (!/<[a-z][\s\S]*>/i.test(s)) {
    s = s.replace(/\r\n/g, '<br>').replace(/\n/g, '<br>');
  }
  
  return s;
}

function stripDangerousHtml(html) {
  if (!html) return '';
  var s = String(html);
  s = s.replace(/<script[\s\S]*?>[\s\S]*?<\/script>/gi, '');
  s = s.replace(/<iframe[\s\S]*?>[\s\S]*?<\/iframe>/gi, '');
  s = s.replace(/<form[\s\S]*?>[\s\S]*?<\/form>/gi, '');
  s = s.replace(/<object[\s\S]*?>[\s\S]*?<\/object>/gi, '');
  s = s.replace(/<embed[\s\S]*?>[\s\S]*?<\/embed>/gi, '');
  s = s.replace(/\son\w+\s*=\s*(['"])[\s\S]*?\1/gi, '');
  s = s.replace(/href\s*=\s*(['"])\s*javascript:[\s\S]*?\1/gi, 'href="#"');
  return s;
}

function renderTemplate(template, vars) {
  if (!template) return '';
  var out = String(template);
  out = out.split('<?= title ?>').join(vars.title || '');
  out = out.split('<?= imageURL ?>').join(vars.imageURL || '');
  out = out.split('<?= imageDescription ?>').join(vars.imageDescription || '');
  out = out.split('<?! bodyHtml ?>').join(vars.bodyHtml || '');
  
  // Управление видимостью блоков
  out = out.split('<?= titleDisplay ?>').join(vars.title ? 'block' : 'none');
  out = out.split('<?= imageDisplay ?>').join(vars.imageURL ? 'block' : 'none');
  
  return out;
}

function htmlToPlainText(html) {
  if (!html) return '';
  return String(html)
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/p>/gi, '\n\n')
    .replace(/<li>/gi, ' - ')
    .replace(/<\/?[^>]+(>|$)/g, '')
    .replace(/\s+\n/g, '\n')
    .trim();
}

function byteLengthUtf8(str) {
  if (!str) return 0;
  return Utilities.newBlob(str).getBytes().length;
}

function normalizeEmail(e) {
  if (!e) return '';
  return String(e).trim().toLowerCase();
}

function isValidEmail(e) {
  if (!e) return false;
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(e).trim());
}

/* ----------------- Отправка через MailApp ----------------- */

function sendEmailWithMailApp(to, subject, htmlBody) {
  if (!isValidEmail(to)) {
    return { ok: false, permanent: true, error: 'Invalid email format' };
  }

  var unsubscribeLink = 'mailto:' + GLOBALS.UNSUBSCRIBE_EMAIL + '?subject=unsubscribe';
  var finalHtmlBody = (htmlBody || '').replace('__UNSUBSCRIBE_URL_PLACEHOLDER__', unsubscribeLink);
  var plainText = htmlToPlainText(finalHtmlBody) || subject;

  for (var attempt = 1; attempt <= MAX_SEND_RETRIES; attempt++) {
    try {
      MailApp.sendEmail({
        to: to,
        subject: subject,
        htmlBody: finalHtmlBody,
        body: plainText,
        name: "Mindray Vet",
        headers: { "List-Unsubscribe": '<' + unsubscribeLink + '>' }
      });
      return { ok: true };
    } catch (e) {
      var msg = e && e.message ? e.message : String(e);
      Logger.log('sendEmailWithMailApp attempt ' + attempt + ' failed: ' + msg);
      if (/Invalid email|Invalid recipient|Address.*invalid|Bad recipient|recipient address rejected/i.test(msg)) {
        return { ok: false, permanent: true, error: msg };
      }
      if (/Daily user sending quota exceeded|Service invoked too many times|User rate limit exceeded|quota/i.test(msg)) {
        return { ok: false, quotaExceeded: true, error: msg };
      }
      var wait = BASE_BACKOFF_MS * Math.pow(2, attempt - 1);
      Utilities.sleep(Math.min(wait, 20 * 60 * 1000));
    }
  }
  return { ok: false, error: 'Max retries reached' };
}

function sendPromptToEmail(promptID, email) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var promptSheet = ss.getSheetByName("Prompts");
  if (!promptSheet) return { ok: false, error: 'Prompts sheet missing', permanent: true };

  var promptData = promptSheet.getDataRange().getValues();
  var promptHeaderRaw = promptData[0] || [];
  var headerMap = promptHeaderRaw.map(function(h){ return String(h || '').trim(); });
  var prompts = {};
  for (var i = 1; i < promptData.length; i++) {
    var row = promptData[i];
    var prompt = {};
    headerMap.forEach(function(key, j) { prompt[key] = row[j]; });
    var pid = prompt['PromptID'] || prompt['promptid'] || prompt['promptId'];
    if (pid) prompts[pid] = prompt;
  }

  var promptDetails = prompts[promptID];
  if (!promptDetails) return { ok: false, error: 'Invalid PromptID', permanent: true };

  var rawBody = promptDetails['BodyHTML'] || promptDetails['bodyhtml'] || '';
  var bodyContent = sanitizeHtmlFromSheet(rawBody);
  bodyContent = stripDangerousHtml(bodyContent);

  var vars = {
    title: String(promptDetails['Title'] || promptDetails['title'] || '').trim(),
    imageURL: String(promptDetails['ImageURL'] || promptDetails['imageurl'] || '').trim(),
    imageDescription: String(promptDetails['ImageDescription'] || promptDetails['imagedescription'] || '').trim(),
    bodyHtml: bodyContent,
    websiteURL: 'https://mindrayanimal.by',
    websiteName: 'mindrayanimal.by',
    websiteButtonText: 'Напишите нам — мы подскажем подходящее решение и актуальные цены.',
    footerContacts: '+375 29 129 00 28 | info@mindrayanimal.by',
    footerText: 'ООО «Ребус Хэлс» — официальный дилер Mindray в Республике Беларусь',
    footerLogoURL: 'https://mindrayanimal.by/wp-content/uploads/2025/05/Rebus-logo-6.png'
  };

  var finalHtml = renderTemplate(SIGNATURE_TEMPLATE, vars);
  var subject = promptDetails['Subject'] || promptDetails['subject'] || "Mindray Vet Lab";

  return sendEmailWithMailApp(email, subject, finalHtml);
}


/* ----------------- Хелпер для Sidebar ----------------- */

function sendTestEmailFromSidebar(promptId, email) {
  var res = sendPromptToEmail(promptId, email);
  if (res.ok) return 'Тестовое письмо отправлено на ' + email;
  throw new Error(res.error || 'Ошибка отправки теста');
}
