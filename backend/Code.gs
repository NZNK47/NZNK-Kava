/**
 * NZNK KAVA — бекенд форми відгуків (Google Apps Script).
 *
 * Що робить:
 *  - doPost: приймає відгук із сайту, записує його в першу вкладку таблиці й надсилає лист на пошту.
 *  - doGet:  віддає сайту лише відгуки зі статусом «Опубліковано» або «Виправлено» (без контактів гостей).
 *
 * Джерело переходу (UTM) записується в 9-ту колонку «Джерело (UTM)».
 *
 * Модерація: позитивні відгуки (4–5★) отримують статус «На модерації» і з'являються на сайті,
 * лише коли ви вручну виберете в таблиці статус «Опубліковано». Негативні (1–3★) мають статус
 * «Потребує уваги»; після вирішення проблеми змініть його на «Виправлено» — тоді відгук теж потрапить на сайт.
 */

const RECIPIENT_EMAIL = "fopnyzhnyka@gmail.com";
const TIMEZONE = "Europe/Kyiv";
const DATE_FORMAT = "dd.MM.yyyy HH:mm";

const STATUS = {
  PENDING: "На модерації",
  ATTENTION: "Потребує уваги",
  PUBLISHED: "Опубліковано",
  FIXED: "Виправлено",
  REJECTED: "Відхилено"
};
const PUBLIC_STATUSES = [STATUS.PUBLISHED, STATUS.FIXED]; // їх бачить сайт
const PUBLIC_REVIEWS_LIMIT = 10;                           // скільки відгуків віддавати сайту

const LIMITS = { message: 600, name: 60, contact: 40, tag: 40, tags: 6 };
const MAX_PER_HOUR = 40; // загальний ліміт нових відгуків на годину (захист від спаму й лавини листів)

const HEADERS = ["Дата", "Оцінка", "Настрій", "Теги", "Коментар", "Ім'я", "Контакт", "Статус (для сайту)", "Джерело (UTM)"];

/* ---------- Допоміжні функції ---------- */

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function escapeHtml(text) {
  if (!text) return "";
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// Прибирає керівні символи, обрізає по довжині
function clean_(value, max) {
  return String(value == null ? "" : value)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, "")
    .trim()
    .slice(0, max);
}

function getSheet_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
}

function formatDate_(value) {
  if (value instanceof Date) return Utilities.formatDate(value, TIMEZONE, DATE_FORMAT);
  return String(value || "");
}

// Шапка таблиці, випадаючий список статусів, закріплений перший рядок
function setupSheet_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
  sheet.setFrozenRows(1);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(Object.keys(STATUS).map(function (k) { return STATUS[k]; }), true)
    .setAllowInvalid(true)
    .build();
  sheet.getRange(2, 8, 1000, 1).setDataValidation(rule);
}

// Загальний ліміт нових відгуків на годину
function rateLimited_() {
  const cache = CacheService.getScriptCache();
  const key = "cnt_" + Math.floor(Date.now() / 3600000);
  const count = Number(cache.get(key) || 0);
  if (count >= MAX_PER_HOUR) return true;
  cache.put(key, String(count + 1), 3700);
  return false;
}

// Той самий відгук протягом 10 хвилин вважаємо дублем (подвійне натискання, повтор запиту)
function isDuplicate_(parts) {
  const cache = CacheService.getScriptCache();
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, parts.join("|"));
  const key = "dup_" + Utilities.base64EncodeWebSafe(digest);
  if (cache.get(key)) return true;
  cache.put(key, "1", 600);
  return false;
}

/* ---------- Прийом відгуку ---------- */

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return json_({ ok: false, error: "busy" });
  }

  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");

    // Захист від ботів: honeypot-поле «website» має бути порожнім
    if (data.website) return json_({ ok: true });

    const rating = Math.round(Number(data.rating));
    if (!(rating >= 1 && rating <= 5)) throw new Error("Некоректна оцінка");

    // Сайт надсилає message та authorName (comment і name — їхні дублі)
    const message = clean_(data.message !== undefined ? data.message : data.comment, LIMITS.message);
    const authorName = clean_(data.authorName !== undefined ? data.authorName : data.name, LIMITS.name) || "Анонім";
    const contact = clean_(data.contact, LIMITS.contact) || "—";
    const rawTags = Array.isArray(data.tags) ? data.tags : String(data.tags || "").split(",");
    const tags = rawTags
      .map(function (t) { return clean_(t, LIMITS.tag); })
      .filter(Boolean)
      .slice(0, LIMITS.tags)
      .join(", ");

    const isNegative = rating <= 3;
    if (isNegative && !message && !tags) throw new Error("Негативний відгук без причини");

    if (isDuplicate_([rating, message, tags, authorName, contact])) return json_({ ok: true, duplicate: true });
    if (rateLimited_()) return json_({ ok: false, error: "rate_limit" });

    const trafficSource = clean_(data.trafficSource, 80) || "direct"; // utm_source / utm_medium / utm_campaign із сайту
    const sentiment = isNegative ? "Негативний / Увага" : "Позитивний";
    const status = isNegative ? STATUS.ATTENTION : STATUS.PENDING;

    // 1. Запис у таблицю. Колонки з текстом гостя пишемо як «звичайний текст»,
    //    щоб значення на кшталт «=ФОРМУЛА()» не виконувались як формули.
    const sheet = getSheet_();
    if (sheet.getLastRow() === 0) setupSheet_(sheet);
    const row = sheet.getLastRow() + 1;
    sheet.getRange(row, 4, 1, 4).setNumberFormat("@");
    sheet.getRange(row, 1, 1, HEADERS.length).setValues([[new Date(), rating, sentiment, tags, message, authorName, contact, status, trafficSource]]);
    sheet.getRange(row, 1).setNumberFormat(DATE_FORMAT);

    // 2. Лист на пошту (якщо ліміт листів вичерпано, відгук усе одно лишається в таблиці)
    try {
      const now = Utilities.formatDate(new Date(), TIMEZONE, DATE_FORMAT);
      const stars = "★".repeat(rating) + "☆".repeat(5 - rating);
      const subject = isNegative
        ? "🚨 [УВАГА] Оцінка " + rating + "★ — NZNK KAVA (БЦ Респект)"
        : "☕ Новий відгук " + rating + "★ — NZNK KAVA";

      const htmlBody =
        '<div style="font-family: Arial, sans-serif; max-width: 520px; padding: 20px; border: 1px solid #e5e0d8; border-radius: 12px;">' +
        '<h2 style="margin-top: 0; color: ' + (isNegative ? "#b91c1c" : "#562B12") + ';">' +
        (isNegative ? "Потрібна перевірка в БЦ Респект" : "Новий відгук про каву") + "</h2>" +
        '<p style="font-size: 20px; letter-spacing: 2px; margin: 8px 0;">' + stars + " (" + rating + "/5)</p>" +
        "<p><strong>Дата:</strong> " + escapeHtml(now) + "</p>" +
        "<p><strong>Теги:</strong> " + escapeHtml(tags || "Не обрано") + "</p>" +
        "<p><strong>Коментар:</strong><br>" + escapeHtml(message || "Без тексту").replace(/\n/g, "<br>") + "</p>" +
        '<hr style="border: none; border-top: 1px solid #eee; margin: 16px 0;">' +
        "<p><strong>Ім'я:</strong> " + escapeHtml(authorName) + "</p>" +
        "<p><strong>Контакт для зв'язку:</strong> " + escapeHtml(contact) + "</p>" +
        (isNegative ? "" : "<p style=\"color:#777;font-size:13px;\">Щоб показати відгук на сайті, змініть статус у таблиці на «Опубліковано».</p>") +
        "</div>";

      MailApp.sendEmail({ to: RECIPIENT_EMAIL, subject: subject, htmlBody: htmlBody });
    } catch (mailErr) {
      console.error("Не вдалося надіслати лист: " + mailErr.message);
    }

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Віддача схвалених відгуків сайту ---------- */

function doGet() {
  const sheet = getSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return json_([]);

  const rows = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues();
  const reviews = [];
  for (let i = rows.length - 1; i >= 0 && reviews.length < PUBLIC_REVIEWS_LIMIT; i--) {
    const r = rows[i];
    const status = String(r[7]).trim();
    if (PUBLIC_STATUSES.indexOf(status) === -1) continue;
    reviews.push({
      date: formatDate_(r[0]),
      rating: Number(r[1]),
      tags: String(r[3] || ""),
      message: String(r[4] || ""),
      authorName: String(r[5] || "Анонім"),
      status: status
      // Контакт гостя (r[6]) на сайт навмисно НЕ віддається
    });
  }
  return json_(reviews);
}

/* ---------- Службові функції (запускаються вручну в редакторі) ---------- */

// Запусти один раз: видасть дозволи на пошту й покаже квоту
function testPermissions() {
  Logger.log("Таблиця доступна: " + SpreadsheetApp.getActiveSpreadsheet().getName());
  Logger.log("Залишок квоти листів на сьогодні: " + MailApp.getRemainingDailyQuota());
}

// Запусти один раз на вже наявній таблиці: оновить шапку й додасть випадаючий список статусів
function setupSheet() {
  setupSheet_(getSheet_());
}
