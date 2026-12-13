/**
 * Журнал помилок «Меблевої Хати» — бекенд на Google Apps Script.
 *
 * Що робить:
 *  - приймає запити від мінідодатка Telegram і перевіряє підпис Telegram;
 *  - записує помилки в Google Таблицю, фото — на Google Диск;
 *  - надсилає сповіщення в Telegram: адміністраторам про нові помилки,
 *    працівникам — пояснення, що робити;
 *  - щопонеділка надсилає звіт, щомісяця робить копію таблиці.
 *
 * Властивості скрипта (Налаштування проєкту → Властивості скрипта):
 *  BOT_TOKEN  — токен бота від @BotFather (нікому не пересилайте);
 *  WEBAPP_URL — адреса сторінки мінідодатка (app/index.html);
 *  API_URL    — адреса розгортання цього скрипта (веб-застосунок, /exec).
 * Решту (SHEET_ID, папки) функція setup() заповнить сама.
 */

/** Версія коду сервера. Мінідодаток показує попередження, якщо вона застаріла. */
const VERSION = '0.9';

const SHEETS = {
  E: { name: 'Помилки', head: ['ID', 'Дата', 'Замовлення', 'Етап', 'Що не так', 'Ділянка', 'Автор', 'Автор ID', 'Опис', 'Фото', 'Статус', 'Вартість, грн', 'Причина', 'Рішення ID', 'Оновлено', 'Види втрат (Lean)', 'Хто виготовляв', 'Зараховано', 'Чому не зараховано', 'Виявлено до клієнта'] },
  S: { name: 'Рішення', head: ['ID', 'Назва', 'Етап', 'Що не так', 'Ділянка', 'Чому стається', 'Як уникнути', 'Що робити, якщо сталося', 'Автор ID', 'Автор', 'Додано', 'Спрацювало'] },
  U: { name: 'Люди', head: ['Telegram ID', "Ім'я", 'Username', 'Роль', 'Статус', 'Додано'] },
  M: { name: 'Виробники', head: ['Назва', 'Активний'] }
};
const STAGES = ['Замір', 'Дизайн-проєкт', 'Конструювання', 'Виробництво', 'Розкрій', 'Крайкування', 'Збірка', 'Доставка', 'Монтаж'];
const CATS = ['Розміри', 'Матеріал / колір', 'Фурнітура', 'Присадка', 'Кромка', 'Комунікації', 'Узгодження з клієнтом', 'Доставка і занос', 'Пошкодження'];
const ROLES = ['Дизайнер', 'Конструктор', 'Складальник', 'Водій', 'Монтажник'];
/** Ділянки помилки: ролі команди + сторонній виробник (помилка не наша, основа для претензії). */
const OUTSIDE = 'Сторонній виробник';
const AREAS = ROLES.concat(OUTSIDE);
const OWN = 'Власний цех';
const MAKERS0 = ['Віяр', 'Фурні', 'Неском'];
/** Винагороди, грн. Змінити можна у властивостях скрипта: RATE_RECORD, RATE_EARLY, RATE_SOL, RATE_WORKED, RECORD_LIMIT. */
function rates() {
  const g = (k, d) => { const v = Number(P().getProperty(k)); return isFinite(v) && P().getProperty(k) !== null && P().getProperty(k) !== '' ? v : d; };
  return { record: g('RATE_RECORD', 50), early: g('RATE_EARLY', 50), sol: g('RATE_SOL', 200), worked: g('RATE_WORKED', 300), limit: g('RECORD_LIMIT', 10) };
}
const ymd = d => d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(d || '').slice(0, 10);
function makers() {
  return rows('M').filter(x => String(x[0]).trim() !== '').map(x => ({ n: String(x[0]).trim(), on: x[1] !== false && String(x[1]).toLowerCase() !== 'ні' && String(x[1]).toLowerCase() !== 'false' }));
}
function maker(v, keep) {
  const n = String(v || '').trim();
  if (!n || n === OWN) return OWN;
  if (makers().some(m => m.n === n)) return n;
  return keep !== undefined ? keep : OWN;
}
const ADMIN = 'Адмін';
/** Ролі людини: одна або кілька через кому, напр. «Дизайнер, Конструктор». */
const rolesOf = v => (Array.isArray(v) ? v : String(v || '').split(',')).map(x => String(x).trim()).filter(x => ROLES.concat(ADMIN).indexOf(x) >= 0).filter((x, i, a) => a.indexOf(x) === i);
const hasRole = (v, r) => rolesOf(v).indexOf(r) >= 0;
const STATUSES = ['Нова', 'На розборі', 'Розібрано'];
const LOSSES = ['Брак і переробки', 'Перевиробництво', 'Очікування', 'Зайве транспортування', 'Надлишкові запаси', 'Зайві рухи', 'Зайва обробка', 'Невикористані знання людей'];
const losses = v => (Array.isArray(v) ? v : String(v || '').split(',')).map(x => String(x).trim()).filter(x => LOSSES.indexOf(x) >= 0).filter((x, i, a) => a.indexOf(x) === i);
const USER_ST = ['Активний', 'Очікує', 'Заблокований'];

const P = () => PropertiesService.getScriptProperties();
const book = () => SpreadsheetApp.openById(P().getProperty('SHEET_ID'));
const sh = k => book().getSheetByName(SHEETS[k].name);
function rows(k) {
  const s = sh(k), n = s.getLastRow();
  return n < 2 ? [] : s.getRange(2, 1, n - 1, SHEETS[k].head.length).getValues();
}
const lines = v => String(v || '').split('\n').map(s => s.trim()).filter(Boolean);
const h = s => String(s == null ? '' : s).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
function clean(v, n) {
  let s = String(v == null ? '' : v).trim().slice(0, n);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // щоб текст не став формулою в таблиці
  return s;
}

/* ---------- Вхід від мінідодатка ---------- */

function doGet() {
  return ContentService.createTextOutput('Журнал помилок: API працює.');
}

function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
    const b = JSON.parse(e.postData.contents);
    const me = member(verify(b.initData));
    out = route(b, me);
  } catch (err) {
    out = { error: String(err && err.message || err) };
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Перевірка, що запит справді прийшов із Telegram від цього бота. */
function verify(initData) {
  if (!initData) throw new Error('Відкрийте журнал через Telegram-бота.');
  const f = {};
  String(initData).split('&').forEach(p => {
    const i = p.indexOf('=');
    if (i > 0) f[decodeURIComponent(p.slice(0, i))] = decodeURIComponent(p.slice(i + 1).replace(/\+/g, ' '));
  });
  const hash = f.hash;
  delete f.hash;
  const dcs = Object.keys(f).sort().map(k => k + '=' + f[k]).join('\n');
  const bytes = s => Utilities.newBlob(s).getBytes();
  const secret = Utilities.computeHmacSha256Signature(bytes(P().getProperty('BOT_TOKEN')), bytes('WebAppData'));
  const hex = Utilities.computeHmacSha256Signature(bytes(dcs), secret).map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
  if (hex !== hash) throw new Error('Підпис Telegram не збігся. Відкрийте журнал через бота.');
  if (Date.now() / 1000 - Number(f.auth_date) > 2 * 86400) throw new Error('Сесія застаріла: закрийте журнал і відкрийте знову.');
  return JSON.parse(f.user);
}

/** Знаходить працівника. Перший, хто відкрив журнал, стає адміністратором. */
function member(u) {
  const r = rows('U');
  const i = r.findIndex(x => String(x[0]) === String(u.id));
  const name = [u.first_name, u.last_name].filter(Boolean).join(' ') || u.username || 'Без імені';
  if (i >= 0) return { id: String(u.id), name: String(r[i][1] || name), role: r[i][3], status: r[i][4] };
  const first = !r.some(x => x[0] !== '');
  const rec = [String(u.id), clean(name, 80), clean(u.username || '', 64), first ? ADMIN : '', first ? 'Активний' : 'Очікує', new Date()];
  sh('U').appendRow(rec);
  if (!first) notifyAdmins('👤 <b>' + h(name) + '</b>' + (u.username ? ' (@' + h(u.username) + ')' : '') + ' просить доступ до журналу помилок.\nПризначте роль у вкладці «Люди».');
  return { id: String(u.id), name: name, role: rec[3], status: rec[4] };
}

function route(b, me) {
  const pub = { id: me.id, name: me.name, role: me.role, status: me.status };
  if (me.status !== 'Активний') return { me: pub };
  const adm = hasRole(me.role, ADMIN);
  const need = () => { if (!adm) throw new Error('Доступно лише адміністратору.'); };
  switch (b.action) {
    case 'init': return { me: pub, errors: errors(adm), sols: sols(), users: adm ? users() : [], makers: makers().filter(m => adm || m.on), rates: rates(), version: VERSION };
    case 'add': return add(b, me);
    case 'edit': return editErr(b, me, adm);
    case 'update': need(); return update(b);
    case 'addSol': need(); return addSol(b);
    case 'setUser': need(); return setUser(b, me);
    case 'setMaker': need(); return setMaker(b);
    case 'updSol': need(); return updSol(b);
  }
  throw new Error('Невідома дія.');
}

/* ---------- Дані ---------- */

function errors(adm) {
  const tz = Session.getScriptTimeZone();
  return rows('E').filter(x => x[0] !== '').map(x => ({
    id: +x[0],
    d: x[1] instanceof Date ? Utilities.formatDate(x[1], tz, 'yyyy-MM-dd') : String(x[1]).slice(0, 10),
    o: String(x[2]), st: String(x[3]), c: String(x[4]), r: String(x[5]),
    by: String(x[6]), byId: String(x[7]), tx: String(x[8]),
    ph: String(x[9]).split(',').filter(Boolean),
    s: String(x[10] || 'Нова'),
    cost: adm && x[11] !== '' ? Number(x[11]) : null,
    cause: String(x[12]), sol: x[13] === '' ? null : +x[13], ls: losses(x[15]), mk: String(x[16] || '') || OWN,
    cr: String(x[17] || ''), crWhy: String(x[18] || ''), early: String(x[19]) === 'так'
  }));
}

function sols() {
  return rows('S').filter(x => x[0] !== '').map(x => ({ id: +x[0], t: String(x[1]), st: String(x[2]), c: String(x[3]), r: String(x[4]), why: String(x[5]), pre: lines(x[6]), fix: lines(x[7]), auId: String(x[8] || ''), au: String(x[9] || ''), added: ymd(x[10]), worked: ymd(x[11]) }));
}

function users() {
  return rows('U').filter(x => x[0] !== '').map(x => ({ id: String(x[0]), name: String(x[1]), username: String(x[2]), role: String(x[3]), status: String(x[4]) }));
}

function nextId(k) {
  return rows(k).reduce((m, x) => Math.max(m, Number(x[0]) || 0), 0) + 1;
}

function add(b, me) {
  const o = clean(b.o, 120), tx = clean(b.tx, 2000);
  if (!o || !tx || STAGES.indexOf(b.st) < 0 || CATS.indexOf(b.c) < 0 || AREAS.indexOf(b.r) < 0) throw new Error('Заповніть замовлення, етап, що не так, ділянку й опис.');
  const ph = (b.photos || []).slice(0, 6).map(savePhoto);
  const id = nextId('E');
  sh('E').appendRow([id, new Date(), o, b.st, b.c, b.r, clean(me.name, 80), me.id, tx, ph.join(','), 'Нова', '', '', '', new Date(), losses(b.ls).join(', '), maker(b.mk)]);
  notifyAdmins('🔴 <b>Нова помилка № ' + id + '</b>\n' + h(String(b.o).trim()) + '\n' + h(b.st) + ' · ' + h(b.c) + ' · ' + h(b.r) + (maker(b.mk) !== OWN ? '\nВиготовляв: ' + h(maker(b.mk)) : '') + (losses(b.ls).length ? '\nВтрати: ' + h(losses(b.ls).join(', ')) : '') + '\n\n' + h(String(b.tx).trim().slice(0, 2000)) + '\n\nЗаписав(-ла): ' + h(me.name), ph[0]);
  return { id: id };
}

/** Автор може виправити свій запис, поки адміністратор його не взяв у роботу (статус «Нова», не зараховано). Адмін — будь-коли. */
function editErr(b, me, adm) {
  const r = rows('E');
  const i = r.findIndex(x => +x[0] === +b.id);
  if (i < 0) throw new Error('Помилку не знайдено.');
  const old = r[i];
  if (!adm && String(old[7]) !== me.id) throw new Error('Редагувати можна лише власні записи.');
  if (!adm && (String(old[10] || 'Нова') !== 'Нова' || String(old[17] || '') !== '')) throw new Error('Запис уже взято в роботу — редагувати може лише адміністратор.');
  const o = clean(b.o, 120), tx = clean(b.tx, 2000);
  if (!o || !tx || STAGES.indexOf(b.st) < 0 || CATS.indexOf(b.c) < 0 || AREAS.indexOf(b.r) < 0) throw new Error('Заповніть замовлення, етап, що не так, ділянку й опис.');
  const had = String(old[9]).split(',').filter(Boolean);
  const list = (b.photos || []).slice(0, 6);
  const ph = list.map((p, k) => /^data:/.test(String(p)) ? savePhoto(p, k) : (had.indexOf(String(p)) >= 0 ? String(p) : null)).filter(Boolean);
  sh('E').getRange(i + 2, 3, 1, 8).setValues([[o, b.st, b.c, b.r, old[6], old[7], tx, ph.join(',')]]);
  sh('E').getRange(i + 2, 15, 1, 3).setValues([[new Date(), losses(b.ls).join(', '), maker(b.mk)]]);
  if (!adm) notifyAdmins('✏️ Запис № ' + old[0] + ' (' + h(String(b.o).trim()) + ') відредаговано автором: ' + h(me.name));
  return { ok: true, id: +old[0] };
}

function savePhoto(d, i) {
  const m = /^data:(image\/(?:jpeg|png|webp));base64,(.+)$/.exec(String(d || ''));
  if (!m) throw new Error('Не вдалося прочитати фото.');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'pomylka-' + Date.now() + '-' + i + '.jpg');
  const f = DriveApp.getFolderById(P().getProperty('PHOTO_FOLDER_ID')).createFile(blob);
  try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
  return f.getId();
}

function update(b) {
  const r = rows('E');
  const i = r.findIndex(x => +x[0] === +b.id);
  if (i < 0) throw new Error('Помилку не знайдено.');
  const old = r[i];
  const cost = b.cost === '' || b.cost == null ? '' : Math.max(0, Math.round(Number(b.cost) || 0));
  const st = STATUSES.indexOf(b.s) >= 0 ? b.s : old[10];
  const sol = b.sol ? +b.sol : '';
  sh('E').getRange(i + 2, 11, 1, 7).setValues([[st, cost, clean(b.cause, 500), sol, new Date(), b.ls ? losses(b.ls).join(', ') : old[15], b.mk !== undefined ? maker(b.mk, old[16] || OWN) : (old[16] || OWN)]]);
  const cr = b.cr === 'так' || b.cr === 'ні' || b.cr === '' ? b.cr : String(old[17] || '');
  const early = b.early === undefined ? String(old[19] || '') : (b.early ? 'так' : '');
  sh('E').getRange(i + 2, 18, 1, 3).setValues([[cr, cr === 'ні' ? clean(b.crWhy, 300) : '', early]]);
  if (cr === 'так' && String(old[17]) !== 'так') {
    const R = rates(), sum = R.record + (early ? R.early : 0);
    send(old[7], '👍 Ваш запис № ' + old[0] + ' (' + h(old[2]) + ') зараховано: <b>+' + sum + ' грн</b>. Дякуємо, що не мовчите!');
  }
  let sent = 0;
  if (sol && String(sol) !== String(old[13])) sent = lesson(old, sol);
  return { ok: true, sent: sent };
}

function addSol(b) {
  const t = clean(b.t, 200);
  const pre = (b.pre || []).map(s => clean(s, 300)).filter(Boolean);
  const fix = (b.fix || []).map(s => clean(s, 300)).filter(Boolean);
  if (!t || !pre.length || !fix.length || STAGES.indexOf(b.st) < 0 || CATS.indexOf(b.c) < 0 || AREAS.indexOf(b.r) < 0) throw new Error('Заповніть назву, етап, категорію, ділянку і хоча б по одному пункту.');
  const id = nextId('S');
  const au = b.auId ? users().find(u => u.id === String(b.auId)) : null;
  sh('S').appendRow([id, t, b.st, b.c, b.r, clean(b.why, 500), pre.join('\n'), fix.join('\n'), au ? au.id : '', au ? clean(au.name, 80) : '', new Date(), '']);
  if (au) send(au.id, '💡 Ваше рішення «' + h(t) + '» додано в базу: <b>+' + rates().sol + ' грн</b>. Якщо помилка не повториться 3 місяці — ще +' + rates().worked + ' грн.');
  return { id: id };
}

/** Автор рішення і позначка «Спрацювало» (помилка не повторилась 3 місяці). */
function updSol(b) {
  const r = rows('S');
  const i = r.findIndex(x => +x[0] === +b.id);
  if (i < 0) throw new Error('Рішення не знайдено.');
  const old = r[i];
  let auId = old[8], au = old[9];
  if (b.auId !== undefined) {
    const u = b.auId ? users().find(x => x.id === String(b.auId)) : null;
    auId = u ? u.id : ''; au = u ? clean(u.name, 80) : '';
  }
  const worked = b.worked === undefined ? old[11] : (b.worked ? (old[11] || new Date()) : '');
  sh('S').getRange(i + 2, 9, 1, 4).setValues([[auId, au, old[10] || new Date(), worked]]);
  if (b.worked && !old[11] && auId) send(auId, '🏆 Ваше рішення «' + h(old[1]) + '» спрацювало — помилка не повторюється: <b>+' + rates().worked + ' грн</b>.');
  return { ok: true };
}

/** Додати виробника або змінити, чи показувати його у формі. Перейменування — прямо в таблиці. */
function setMaker(b) {
  const n = clean(b.n, 60).replace(/^'/, '');
  if (!n || n === OWN) throw new Error('Вкажіть назву виробника.');
  const r = rows('M');
  const i = r.findIndex(x => String(x[0]).trim().toLowerCase() === n.toLowerCase());
  const on = b.on !== false;
  if (i >= 0) sh('M').getRange(i + 2, 2).setValues([[on ? 'так' : 'ні']]);
  else sh('M').appendRow([n, on ? 'так' : 'ні']);
  return { ok: true };
}

function setUser(b, me) {
  const r = rows('U');
  const i = r.findIndex(x => String(x[0]) === String(b.id));
  if (i < 0) throw new Error('Працівника не знайдено.');
  const role = rolesOf(b.role).sort((x, y) => ROLES.concat(ADMIN).indexOf(x) - ROLES.concat(ADMIN).indexOf(y)).join(', ');
  const st = USER_ST.indexOf(b.status) >= 0 ? b.status : r[i][4];
  if (String(b.id) === me.id && (!hasRole(role, ADMIN) || st !== 'Активний')) throw new Error('Не можна забрати права адміністратора в самого себе.');
  if (st === 'Активний' && !role) throw new Error('Спершу оберіть роль.');
  sh('U').getRange(i + 2, 4, 1, 2).setValues([[role, st]]);
  if (st === 'Активний' && r[i][4] !== 'Активний') {
    send(b.id, '✅ Доступ до журналу помилок відкрито. ' + (role.indexOf(',') > 0 ? 'Ваші ролі' : 'Ваша роль') + ': <b>' + h(role) + '</b>.\nКнопка «Журнал» — внизу чату.');
  }
  return { ok: true };
}

/* ---------- Telegram ---------- */

function appUrl() {
  return P().getProperty('WEBAPP_URL') + '?api=' + encodeURIComponent(P().getProperty('API_URL'));
}

function tg(method, payload, multipart) {
  const opt = { method: 'post', muteHttpExceptions: true };
  if (multipart) opt.payload = payload;
  else { opt.contentType = 'application/json'; opt.payload = JSON.stringify(payload); }
  try {
    return JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + P().getProperty('BOT_TOKEN') + '/' + method, opt).getContentText());
  } catch (e) { return { ok: false, description: String(e) }; }
}

const button = () => ({ inline_keyboard: [[{ text: 'Відкрити журнал', web_app: { url: appUrl() } }]] });

function send(chatId, text, photoId) {
  if (photoId) {
    let blob = null;
    try { blob = DriveApp.getFileById(photoId).getBlob(); } catch (e) {}
    if (blob && text.length <= 1000) {
      const r = tg('sendPhoto', { chat_id: String(chatId), photo: blob, caption: text, parse_mode: 'HTML', reply_markup: JSON.stringify(button()) }, true);
      if (r && r.ok) return true;
    }
  }
  const r = tg('sendMessage', { chat_id: String(chatId), text: text.slice(0, 4000), parse_mode: 'HTML', reply_markup: button() });
  return !!(r && r.ok);
}

function notifyAdmins(text, photoId) {
  rows('U').filter(x => hasRole(x[3], ADMIN) && x[4] === 'Активний').forEach(x => send(x[0], text, photoId));
}

/** Пояснення автору помилки і всім людям цієї ділянки. */
function lesson(err, solId) {
  const s = sols().find(x => x.id === +solId);
  if (!s) return 0;
  const text = '📘 <b>Розбір помилки № ' + err[0] + '</b> (' + h(err[2]) + ')\n\n<b>' + h(s.t) + '</b>\n' +
    (s.why ? '\nЧому стається: ' + h(s.why) + '\n' : '') +
    '\n<b>Як уникнути:</b>\n' + s.pre.map(x => '• ' + h(x)).join('\n') +
    '\n\n<b>Якщо вже сталося:</b>\n' + s.fix.map((x, i) => (i + 1) + '. ' + h(x)).join('\n');
  const to = {};
  to[String(err[7])] = 1;
  rows('U').filter(x => hasRole(x[3], err[5]) && x[4] === 'Активний').forEach(x => { to[String(x[0])] = 1; });
  return Object.keys(to).filter(id => send(id, text)).length;
}

/* ---------- Розклад ---------- */

function weeklyReport() {
  const since = Date.now() - 7 * 86400000;
  const all = rows('E');
  const w = all.filter(x => x[1] instanceof Date && x[1].getTime() >= since);
  const cost = w.reduce((a, x) => a + (Number(x[11]) || 0), 0);
  const by = {};
  const bl = {}, bm = {};
  w.forEach(x => {
    by[x[3]] = (by[x[3]] || 0) + 1;
    losses(x[15]).forEach(l => { bl[l] = (bl[l] || 0) + 1; });
    if (x[16] && x[16] !== OWN) bm[x[16]] = (bm[x[16]] || 0) + 1;
  });
  const wait = all.filter(x => x[10] !== 'Розібрано').length;
  const text = '📊 <b>Помилки за тиждень</b>\n\nЗаписано: <b>' + w.length + '</b>\nВтрати (заповнені): <b>' + cost.toLocaleString('uk-UA') + ' грн</b>\nЧекають розбору: <b>' + wait + '</b>' +
    (w.length ? '\n\nЗа етапами:\n' + Object.keys(by).sort((a, b) => by[b] - by[a]).map(k => '• ' + h(k) + ': ' + by[k]).join('\n') : '') +
    (Object.keys(bl).length ? '\n\nЗа видами втрат:\n' + Object.keys(bl).sort((a, b) => bl[b] - bl[a]).map(k => '• ' + h(k) + ': ' + bl[k]).join('\n') : '') +
    (Object.keys(bm).length ? '\n\nСторонні виробники:\n' + Object.keys(bm).sort((a, b) => bm[b] - bm[a]).map(k => '• ' + h(k) + ': ' + bm[k]).join('\n') : '');
  notifyAdmins(text);
}

function backup() {
  const tz = Session.getScriptTimeZone();
  DriveApp.getFileById(P().getProperty('SHEET_ID'))
    .makeCopy('Журнал помилок — копія ' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'), DriveApp.getFolderById(P().getProperty('BACKUP_FOLDER_ID')));
}

/* ---------- Встановлення: запустити один раз із редактора ---------- */

function setup() {
  const p = P();
  ['BOT_TOKEN', 'WEBAPP_URL', 'API_URL'].forEach(k => { if (!p.getProperty(k)) throw new Error('Додайте властивість скрипта ' + k); });
  const ss = SpreadsheetApp.getActive();
  p.setProperty('SHEET_ID', ss.getId());

  heads(ss);
  sh('U').getRange('A:A').setNumberFormat('@');
  if (!rows('S').some(x => x[0] !== '')) {
    SEED.forEach((s, i) => sh('S').appendRow([i + 1, s.t, s.st, s.c, s.r, s.why, s.pre.join('\n'), s.fix.join('\n')]));
  }
  seedMakers();

  const folder = (key, name) => {
    let id = p.getProperty(key);
    try { if (id) DriveApp.getFolderById(id); } catch (e) { id = null; }
    if (!id) { id = DriveApp.createFolder(name).getId(); p.setProperty(key, id); }
  };
  folder('PHOTO_FOLDER_ID', 'Журнал помилок — фото');
  folder('BACKUP_FOLDER_ID', 'Журнал помилок — копії');

  const menu = tg('setChatMenuButton', { menu_button: { type: 'web_app', text: 'Журнал', web_app: { url: appUrl() } } });
  tg('setMyDescription', { description: 'Журнал помилок «Меблевої Хати». Натисніть «Журнал» унизу, щоб записати помилку або знайти рішення.' });

  ScriptApp.getProjectTriggers().forEach(t => { if (['weeklyReport', 'backup'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('weeklyReport').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(9).create();
  ScriptApp.newTrigger('backup').timeBased().onMonthDay(1).atHour(6).create();

  Logger.log('Готово. Кнопка меню в боті: ' + (menu && menu.ok ? 'встановлена' : 'ПОМИЛКА — перевірте BOT_TOKEN і WEBAPP_URL: ' + JSON.stringify(menu)));
}

/* ---------- Оновлення: запустити один раз після вставки нового коду ---------- */

/** Створює аркуші й заголовки; дописує нові стовпці в наявні аркуші, даних не чіпає. */
function heads(ss) {
  Object.keys(SHEETS).forEach(k => {
    const d = SHEETS[k];
    const s = ss.getSheetByName(d.name) || ss.insertSheet(d.name);
    if (s.getLastRow() === 0) { s.appendRow(d.head); s.setFrozenRows(1); }
    s.getRange(1, 1, 1, d.head.length).setValues([d.head]).setFontWeight('bold').setBackground('#4a3326').setFontColor('#ffffff');
  });
}

/** Стартовий список виробників, лише якщо аркуш порожній. */
function seedMakers() {
  if (!makers().length) MAKERS0.forEach(n => sh('M').appendRow([n, 'так']));
}

/** Додає в базу рішень стартові рішення, яких там ще немає (за назвою). Нічого не видаляє. */
function onovyty() {
  heads(book());
  seedMakers();
  const have = sols().map(x => x.t);
  let n = nextId('S'), added = 0;
  SEED.forEach(s => {
    if (have.indexOf(s.t) >= 0) return;
    sh('S').appendRow([n++, s.t, s.st, s.c, s.r, s.why, s.pre.join('\n'), s.fix.join('\n')]);
    added++;
  });
  Logger.log('Готово. Стовпці й аркуш «Виробники» оновлено. Додано нових рішень: ' + added);
}

/* ---------- Стартова база рішень ---------- */

const SEED = [
  { t: 'Не врахований плінтус або завал стіни при замірі', st: 'Замір', c: 'Розміри', r: 'Дизайнер', why: 'Міряють на одній висоті й не фотографують низ стіни.', pre: ['Міряти ширину на трьох висотах: 10 см, 100 см, під стелею', 'Фотографувати плінтус і кути, записувати його висоту', 'Перевіряти кути косинцем або лазером'], fix: ['Не різати новий корпус: спершу спитати конструктора', 'Закрити щілину добірною планкою або фальшпанеллю в колір', 'Записати розміри планки в замовлення, щоб врахувати її в рахунку'] },
  { t: 'Кромка не з того боку деталі', st: 'Конструювання', c: 'Кромка', r: 'Конструктор', why: 'У Базисі не перевірена карта кромкування перед відправкою на розкрій.', pre: ['Перед відправкою відкривати карту кромкування в Базисі і звіряти видимі торці', 'На деталях з однаковими розмірами ставити стрілку «лице»'], fix: ['Якщо потрібний торець чистий, докромкувати на R-18', 'Якщо кромка стоїть на торці, що має бути в стіні, залишити як є', 'Якщо деталь видима і псує вигляд, перерізати й записати витрату матеріалу'] },
  { t: 'Присадка під петлю з неправильним відступом', st: 'Конструювання', c: 'Присадка', r: 'Конструктор', why: 'У проєкті стоїть інший тип петлі або накладки, ніж той, що є на складі.', pre: ['Тип петлі й накладку вибирати з бази фурнітури, а не вручну', 'Перед відправкою звіряти присадку з фурнітурою на складі'], fix: ['Перенести отвори за шаблоном', 'Старі отвори закрити заглушками в колір', 'Якщо отвір на видимому боці, переробити фасад'] },
  { t: 'Сколи ДСП на краю після розкрою', st: 'Розкрій', c: 'Пошкодження', r: 'Складальник', why: 'Тупа пила або збитий підрізний диск.', pre: ['Перевіряти підрізну пилу на початку зміни на обрізку', 'Вести журнал заточки дисків'], fix: ['Скол до 1 мм під кромкою можна залишити', 'Скол на видимому краю без кромки: перерізати деталь'] },
  { t: 'Кромка відклеюється на торці', st: 'Крайкування', c: 'Кромка', r: 'Складальник', why: 'Холодні деталі, пил на торці або низька температура клею.', pre: ['Деталі з холодного складу витримати в цеху 2–3 години', 'Чистити торець від пилу перед подачею', 'Перевіряти температуру клею на початку зміни'], fix: ['Зняти кромку повністю й переклеїти', 'Не підклеювати «моментом»: через місяць відійде знову'] },
  { t: 'Колір фасадів не той, що погоджений', st: 'Дизайн-проєкт', c: 'Матеріал / колір', r: 'Дизайнер', why: 'Колір погоджували за фото на екрані, у бланку не записано код декору.', pre: ['Показувати клієнту фізичний зразок', 'Записувати код декору й постачальника в бланк замовлення', 'Брати підпис клієнта під кольорами'], fix: ['Звірити бланк із тим, що замовлено', 'Якщо помилились ми, переробити за наш рахунок і повідомити клієнта першими', 'Якщо клієнт змінив думку, переробити за окремим рахунком'] },
  { t: 'Розетка або труба опинилась за корпусом', st: 'Замір', c: 'Комунікації', r: 'Дизайнер', why: 'Комунікації не нанесені на креслення заміру.', pre: ['На замірі фотографувати кожну стіну і відмічати розетки, труби, вентиляцію', 'Ставити розміри від підлоги та кута'], fix: ['Вирізати отвір у задній стінці коронкою на місці', 'Захистити край отвору заглушкою або кромкою', 'Якщо треба переносити розетку, повідомити клієнта й записати в замовлення'] },
  { t: 'Фасади перекошені після монтажу', st: 'Монтаж', c: 'Фурнітура', r: 'Монтажник', why: 'Корпуси виставлені не в рівень, петлі не відрегульовані.', pre: ['Виставляти корпуси за рівнем до навішування фасадів', 'Регулювати петлі по трьох осях до здачі'], fix: ['Перевірити рівень корпусу ніжками', 'Відрегулювати петлі', 'Сфотографувати рівні зазори для звіту'] },
  { t: 'Клієнт змінив побажання усно, а в роботу пішла стара версія', st: 'Дизайн-проєкт', c: 'Узгодження з клієнтом', r: 'Дизайнер', why: 'Зміни не зафіксовані письмово.', pre: ['Будь-яку зміну підтверджувати повідомленням клієнту з новою версією', 'Номер версії проєкту писати в назві файлу'], fix: ['Знайти останнє письмове погодження', 'Узгодити з клієнтом, хто платить за переробку'] },
  { t: 'Зібраний виріб не пройшов у приміщення', st: 'Замір', c: 'Доставка і занос', r: 'Дизайнер', why: 'На замірі міряють лише стіни приміщення, а шлях заносу не перевіряють.', pre: ['На замірі міряти шлях заносу: ширину й висоту дверей, коридору, сходового прольоту, ліфта', 'Фотографувати повороти сходів і вузькі місця', 'Правило: якщо діагональ виробу більша за найвужчий прохід — везти в розібраному вигляді', 'У бланку замовлення ставити позначку «збирати в цеху / на місці» з підписом дизайнера'], fix: ['Не заносити силою, щоб не пошкодити виріб і стіни клієнта', 'Розібрати акуратно, кріплення скласти в пакет із підписом', 'Зібрати на місці, перевірити рівень і зазори фасадів', 'Записати витрачений час монтажників у вартість помилки'] }
];
