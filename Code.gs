/**
 * Журнал · sasha.hairstyle — серверная часть.
 * Хранит записи и расходы в отдельной Google-таблице, отдаёт их приложению
 * и каждый вечер присылает в Telegram итог дня и записи на завтра.
 *
 * Первый запуск: setup() → «Развернуть» как веб-приложение → в «Свойствах скрипта»
 * добавить BOT_TOKEN → connectTelegram().
 */

const TZ = 'Asia/Ho_Chi_Minh';
const APP_PAGE = 'https://liliyaeva5259.github.io/sasha-hair-journal/';   // адрес приложения на GitHub Pages
const APP_NAME = 'Журнал · sasha.hairstyle';
const SUMMARY_HOUR = 21;                          // во сколько слать итог дня

const P = PropertiesService.getScriptProperties();

const SHEETS = {
  records:  { name: 'Записи',    cols: ['id', 'date', 'time', 'duration', 'client', 'phone', 'services', 'price', 'status', 'note', 'created', 'updated', 'tg'],
              titles: ['id', 'Дата', 'Время', 'Минут', 'Клиентка', 'Телефон', 'Услуги', 'Цена', 'Статус', 'Заметка', 'Создано', 'Изменено', 'Telegram'] },
  expenses: { name: 'Расходы',   cols: ['id', 'date', 'name', 'category', 'amount', 'created'],
              titles: ['id', 'Дата', 'Что', 'Категория', 'Сумма', 'Создано'] },
  services: { name: 'Прайс',     cols: ['group', 'name', 'price', 'duration'],
              titles: ['Раздел', 'Услуга', 'Цена', 'Минут'] },
  settings: { name: 'Настройки', cols: ['key', 'value', 'about'],
              titles: ['Ключ', 'Значение', 'Что это'] },
};
const STATUS_RU = { wait: 'Ждём', done: 'Пришла', cancel: 'Отмена', noshow: 'Не пришла' };
const STATUS_KEY = { 'Ждём': 'wait', 'Пришла': 'done', 'Отмена': 'cancel', 'Не пришла': 'noshow' };

const PRICE = [
  ['Окрашивание', 'Однотонное окрашивание', 1800000, 150],
  ['Окрашивание', 'Сложное окрашивание', 3600000, 300],
  ['Окрашивание', 'Осветление корней + тонирование', 3500000, 240],
  ['Стрижки', 'Стрижка', 700000, 60],
];

/* ================= настройка ================= */

/** 1. Запустить один раз: создаёт отдельную таблицу и ключ доступа. */
function setup() {
  let ss = getSS_(true);
  if (!ss) {
    ss = SpreadsheetApp.create(APP_NAME);
    ss.setSpreadsheetTimeZone(TZ);
    P.setProperty('SHEET_ID', ss.getId());
  }
  Object.keys(SHEETS).forEach(function (k) { ensureSheet_(ss, k); });
  const first = ss.getSheets()[0];
  if (first.getName() === 'Sheet1' || first.getName() === 'Лист1') ss.deleteSheet(first);

  const price = ss.getSheetByName(SHEETS.services.name);
  if (price.getLastRow() < 2) {
    price.getRange(2, 1, PRICE.length, 4).setValues(PRICE);
    price.getRange(2, 3, PRICE.length, 1).setNumberFormat('#,##0');
  }
  const st = ss.getSheetByName(SHEETS.settings.name);
  if (st.getLastRow() < 2) {
    st.getRange(2, 1, 2, 3).setValues([
      ['work_start', '09:00', 'Начало рабочего дня (для свободных окон)'],
      ['work_end', '19:00', 'Конец рабочего дня'],
    ]);
  }
  if (!P.getProperty('APP_KEY')) P.setProperty('APP_KEY', Utilities.getUuid().replace(/-/g, ''));
  if (!P.getProperty('START_CODE')) P.setProperty('START_CODE', Utilities.getUuid().replace(/-/g, '').slice(0, 16));
  Logger.log('Таблица: ' + ss.getUrl());
  Logger.log('Готово. Дальше: «Развернуть» → «Новое развертывание» → Веб-приложение.');
}

/** 2. После развертывания и добавления BOT_TOKEN: подключает бота. */
function connectTelegram() {
  const token = P.getProperty('BOT_TOKEN');
  if (!token) throw new Error('Добавьте BOT_TOKEN в «Настройки проекта» → «Свойства скрипта».');
  const me = tg_('getMe', {});
  P.setProperty('BOT_USERNAME', me.result.username);
  tg_('deleteWebhook', {});
  tg_('setMyCommands', { commands: [
    { command: 'today', description: 'Итог дня и записи на завтра' },
    { command: 'stop', description: 'Не присылать итоги' },
  ] });
  tg_('setChatMenuButton', { menu_button: { type: 'commands' } });
  chats_().forEach(function (id) { tg_('setChatMenuButton', { chat_id: id, menu_button: { type: 'web_app', text: 'Журнал', web_app: { url: appUrl_() } } }); });
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['dailySummary', 'pollBot'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailySummary').timeBased().atHour(SUMMARY_HOUR).nearMinute(0).everyDays(1).inTimezone(TZ).create();
  ScriptApp.newTrigger('pollBot').timeBased().everyMinutes(5).create();
  Logger.log('Личная ссылка на бота для мастера (откроет бота и подключит итоги): ' + startLink());
  Logger.log('Ссылка на приложение: ' + appUrl_());
}

/** Личная ссылка на бота: кто откроет её и нажмёт «Старт», будет получать итоги. */
function startLink() {
  return 'https://t.me/' + P.getProperty('BOT_USERNAME') + '?start=' + P.getProperty('START_CODE');
}

/** Отправить итог прямо сейчас (для проверки). */
function sendTestSummary() { pollBot(); dailySummary(); }

/* ================= API для приложения ================= */

function doGet() {
  return ContentService.createTextOutput('ok');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    if (!req.k || req.k !== P.getProperty('APP_KEY')) throw new Error('auth');
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { out = handle_(req.action, req.data || {}); } finally { lock.releaseLock(); }
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handle_(action, d) {
  switch (action) {
    case 'load':
      return { records: readAll_('records'), expenses: readAll_('expenses'), services: readAll_('services'), settings: readSettings_() };
    case 'upsertRecord': upsert_('records', d); return {};
    case 'deleteRecord': del_('records', d.id); return {};
    case 'upsertExpense': upsert_('expenses', d); return {};
    case 'deleteExpense': del_('expenses', d.id); return {};
    case 'upsertService': upsertService_(d); return { services: readAll_('services') };
    case 'deleteService': deleteService_(d.name); return { services: readAll_('services') };
    case 'saveSettings': saveSettings_(d); return { settings: readSettings_() };
    default: throw new Error('unknown action');
  }
}

/* ================= таблица ================= */

function getSS_(quiet) {
  const id = P.getProperty('SHEET_ID');
  if (!id) { if (quiet) return null; throw new Error('Сначала запустите setup()'); }
  return SpreadsheetApp.openById(id);
}

function ensureSheet_(ss, key) {
  const def = SHEETS[key];
  let sh = ss.getSheetByName(def.name);
  if (!sh) sh = ss.insertSheet(def.name);
  sh.getRange(1, 1, 1, def.titles.length).setValues([def.titles]).setFontWeight('bold').setBackground('#FFC2E1').setFontColor('#8E0F52');
  sh.setFrozenRows(1);
  if (key === 'records') {
    sh.getRange('A:C').setNumberFormat('@');
    sh.getRange('F:G').setNumberFormat('@');
    sh.getRange('H:H').setNumberFormat('#,##0');
    sh.getRange('K:L').setNumberFormat('@');
    sh.hideColumns(1);
    sh.setColumnWidth(5, 140); sh.setColumnWidth(7, 280); sh.setColumnWidth(10, 220);
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(Object.keys(STATUS_KEY), true).build();
    sh.getRange('I2:I').setDataValidation(rule);
  }
  if (key === 'expenses') {
    sh.getRange('A:B').setNumberFormat('@');
    sh.getRange('E:E').setNumberFormat('#,##0');
    sh.getRange('F:F').setNumberFormat('@');
    sh.hideColumns(1);
    sh.setColumnWidth(3, 220);
  }
  if (key === 'services') sh.setColumnWidth(2, 260);
  if (key === 'settings') { sh.getRange('B:B').setNumberFormat('@'); sh.setColumnWidth(3, 320); }
  return sh;
}

function sheet_(key) {
  const ss = getSS_();
  return ss.getSheetByName(SHEETS[key].name) || ensureSheet_(ss, key);
}

function cell_(v, col) {
  if (v instanceof Date) {
    if (col === 'time') return Utilities.formatDate(v, TZ, 'HH:mm');
    if (col === 'date') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
    return Utilities.formatDate(v, TZ, "yyyy-MM-dd'T'HH:mm:ss");
  }
  if (col === 'date' && typeof v === 'string' && /^\d{1,2}\.\d{1,2}\.\d{4}$/.test(v)) {
    const p = v.split('.'); return p[2] + '-' + ('0' + p[1]).slice(-2) + '-' + ('0' + p[0]).slice(-2);
  }
  if (col === 'time' && typeof v === 'string' && /^\d:\d\d$/.test(v)) return '0' + v;
  if (['price', 'duration', 'amount'].indexOf(col) >= 0) return Number(String(v).replace(/[^\d]/g, '')) || 0;
  if (col === 'status') return STATUS_KEY[v] || v || 'wait';
  return v === null || v === undefined ? '' : String(v);
}

function readAll_(key) {
  const sh = sheet_(key), cols = SHEETS[key].cols, n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, cols.length).getValues()
    .filter(function (r) { return key === 'services' ? r[1] : r[0]; })
    .map(function (r) { const o = {}; cols.forEach(function (c, i) { o[c] = cell_(r[i], c); }); return o; });
}

function readSettings_() {
  const o = {};
  readAll_('settings').forEach(function (r) { if (r.key) o[r.key] = cell_(r.value, 'time'); });
  return o;
}

function toRow_(key, d) {
  return SHEETS[key].cols.map(function (c) {
    if (c === 'status') return STATUS_RU[d.status] || 'Ждём';
    const v = d[c];
    if (['price', 'duration', 'amount'].indexOf(c) >= 0) return Number(v) || 0;
    return v === undefined || v === null ? '' : String(v);
  });
}

function findRow_(sh, id) {
  const n = sh.getLastRow() - 1;
  if (n < 1 || !id) return -1;
  const ids = sh.getRange(2, 1, n, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

function upsert_(key, d) {
  if (!d.id) throw new Error('no id');
  const sh = sheet_(key), row = toRow_(key, d), at = findRow_(sh, d.id);
  const lastTitle = SHEETS[key].titles.length;
  if (sh.getRange(1, lastTitle).getValue() === '') sh.getRange(1, lastTitle).setValue(SHEETS[key].titles[lastTitle - 1]).setFontWeight('bold');
  if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, row.length).setValues([row]);
  if (key === 'records' && at < 0) sortRecords_(sh);
}

function sortRecords_(sh) {
  const n = sh.getLastRow() - 1;
  if (n > 1) sh.getRange(2, 1, n, SHEETS.records.cols.length).sort([{ column: 2, ascending: true }, { column: 3, ascending: true }]);
}

function serviceRow_(name) {
  const sh = sheet_('services'), n = sh.getLastRow() - 1;
  if (n < 1 || !name) return -1;
  const names = sh.getRange(2, 2, n, 1).getValues();
  for (let i = 0; i < names.length; i++) if (String(names[i][0]).trim() === String(name).trim()) return i + 2;
  return -1;
}

function upsertService_(d) {
  const name = String(d.name || '').trim();
  if (!name) throw new Error('no name');
  const sh = sheet_('services');
  const row = [String(d.group || 'Другое').trim(), name, Number(d.price) || 0, Number(d.duration) || 0];
  const at = serviceRow_(d.oldName || name);
  if (at > 0) { sh.getRange(at, 1, 1, 4).setValues([row]); return; }
  // новая услуга — ставим в конец своего раздела
  const n = sh.getLastRow() - 1;
  let insertAt = sh.getLastRow() + 1;
  if (n > 0) {
    const groups = sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); });
    const last = groups.lastIndexOf(row[0]);
    if (last >= 0 && last < n - 1) { sh.insertRowAfter(last + 2); insertAt = last + 3; }
  }
  sh.getRange(insertAt, 1, 1, 4).setValues([row]);
  sh.getRange(insertAt, 3).setNumberFormat('#,##0');
}

function deleteService_(name) {
  const at = serviceRow_(name);
  if (at > 0) sheet_('services').deleteRow(at);
}

function saveSettings_(d) {
  const sh = sheet_('settings');
  Object.keys(d).forEach(function (k) {
    if (['work_start', 'work_end'].indexOf(k) < 0) return;
    const v = String(d[k]);
    if (!/^\d\d:\d\d$/.test(v)) throw new Error('bad time');
    const n = sh.getLastRow() - 1;
    const keys = n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const i = keys.indexOf(k);
    if (i >= 0) sh.getRange(i + 2, 2).setValue(v);
    else sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([[k, v, '']]);
  });
}

function del_(key, id) {
  const sh = sheet_(key), at = findRow_(sh, id);
  if (at > 0) sh.deleteRow(at);
}

/* ================= Telegram ================= */

function appUrl_() {
  const exec = P.getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl();
  return APP_PAGE + '#api=' + encodeURIComponent(exec) + '&k=' + P.getProperty('APP_KEY');
}

function tg_(method, payload) {
  const token = P.getProperty('BOT_TOKEN');
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true,
  });
  const j = JSON.parse(res.getContentText());
  if (!j.ok) throw new Error('Telegram ' + method + ': ' + j.description);
  return j;
}

function chats_() { return JSON.parse(P.getProperty('CHAT_IDS') || '[]'); }
function setChats_(a) { P.setProperty('CHAT_IDS', JSON.stringify(a)); }

function openButton_() {
  return { inline_keyboard: [[{ text: 'Открыть журнал', web_app: { url: appUrl_() } }]] };
}

function send_(chatId, html, withButton) {
  const p = { chat_id: chatId, text: html, parse_mode: 'HTML', disable_web_page_preview: true };
  if (withButton) p.reply_markup = openButton_();
  return tg_('sendMessage', p);
}

/** Каждые 5 минут: принимает «Старт» по личной ссылке, /today и /stop. */
function pollBot() {
  if (!P.getProperty('BOT_TOKEN')) return;
  const offset = Number(P.getProperty('TG_OFFSET') || 0);
  const upd = tg_('getUpdates', { offset: offset, timeout: 0, allowed_updates: ['message'] }).result;
  upd.forEach(function (u) {
    P.setProperty('TG_OFFSET', String(u.update_id + 1));
    const m = u.message;
    if (!m || !m.text || m.chat.type !== 'private') return;
    const id = m.chat.id, text = m.text.trim(), list = chats_(), known = list.indexOf(id) >= 0;
    if (text === '/start ' + P.getProperty('START_CODE')) {
      if (!known) { list.push(id); setChats_(list); }
      tg_('setChatMenuButton', { chat_id: id, menu_button: { type: 'web_app', text: 'Журнал', web_app: { url: appUrl_() } } });
      send_(id, '<b>Журнал подключён</b>\n\nКаждый вечер около ' + SUMMARY_HOUR + ':00 буду присылать итог дня и записи на завтра.\n\n' +
        'Журнал открывается кнопкой ниже или кнопкой «Журнал» слева от поля ввода. ' +
        'Чтобы он был иконкой на телефоне, откройте его, нажмите ⋯ вверху и выберите «Добавить на главный экран».', true);
    } else if (!known) {
      send_(id, 'Это личный бот журнала. Чтобы подключиться, откройте ссылку, которую вам прислали.', false);
    } else if (text === '/today') {
      send_(id, summaryText_(), true);
    } else if (text === '/stop') {
      setChats_(list.filter(function (x) { return x !== id; }));
      send_(id, 'Больше не присылаю итоги. Чтобы вернуть, откройте личную ссылку ещё раз.', false);
    }
  });
}

function dailySummary() {
  const list = chats_();
  if (!list.length) return;
  const text = summaryText_();
  list.forEach(function (id) { try { send_(id, text, true); } catch (e) { Logger.log(e); } });
}

function summaryText_() {
  const now = new Date();
  const d0 = Utilities.formatDate(now, TZ, 'yyyy-MM-dd');
  const d1 = Utilities.formatDate(new Date(now.getTime() + 864e5), TZ, 'yyyy-MM-dd');
  const recs = readAll_('records'), exps = readAll_('expenses');
  const act = function (r) { return r.status !== 'cancel' && r.status !== 'noshow'; };
  const sum = function (a, f) { return a.reduce(function (s, x) { return s + (Number(f(x)) || 0); }, 0); };
  const byTime = function (a, b) { return a.time < b.time ? -1 : 1; };

  const today = recs.filter(function (r) { return r.date === d0; });
  const todayAct = today.filter(act);
  const rev = sum(todayAct, function (r) { return r.price; });
  const exp = sum(exps.filter(function (e) { return e.date === d0; }), function (e) { return e.amount; });
  const lost = today.length - todayAct.length;
  const month = d0.slice(0, 7);
  const monthRev = sum(recs.filter(function (r) { return r.date.slice(0, 7) === month && r.date <= d0 && act(r); }), function (r) { return r.price; });
  const monthExp = sum(exps.filter(function (e) { return e.date.slice(0, 7) === month && e.date <= d0; }), function (e) { return e.amount; });

  let t = '<b>Итог дня · ' + dayRu_(d0) + '</b>\n';
  if (!today.length) t += 'Сегодня записей не было.\n';
  else {
    t += 'Клиенток: ' + todayAct.length + (lost ? ' (отмен и неявок: ' + lost + ')' : '') + '\n';
    t += 'Выручка: <b>' + money_(rev) + ' ₫</b>\n';
    if (exp) t += 'Расходы: −' + money_(exp) + ' ₫\n';
    t += 'Чистыми: <b>' + money_(rev - exp) + ' ₫</b>\n';
  }
  t += '\nС начала месяца: ' + money_(monthRev) + ' ₫' + (monthExp ? ', чистыми ' + money_(monthRev - monthExp) + ' ₫' : '') + '\n';

  const tom = recs.filter(function (r) { return r.date === d1 && act(r); }).sort(byTime);
  t += '\n<b>Завтра · ' + dayRu_(d1) + '</b>\n';
  if (!tom.length) t += 'Записей нет — свободный день.';
  else {
    tom.forEach(function (r) {
      t += esc_(r.time) + '  ' + esc_(r.client) + ' — ' + esc_(String(r.services).split('; ').join(' + ') || 'без услуги') + '\n';
    });
    t += 'Ожидаемо: ' + money_(sum(tom, function (r) { return r.price; })) + ' ₫';
  }
  return t;
}

function dayRu_(s) {
  const wd = ['вс', 'пн', 'вт', 'ср', 'чт', 'пт', 'сб'];
  const mg = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'];
  const p = s.split('-').map(Number), d = new Date(p[0], p[1] - 1, p[2]);
  return wd[d.getDay()] + ', ' + p[2] + ' ' + mg[p[1] - 1];
}
function money_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function esc_(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
