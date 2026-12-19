/**
 * MASSA Bot — отдельный сервер Telegram-бота для приложения MASSA.
 * Работает рядом с основным сервером MASSA: проверяет вход пользователей и ИИ через его API.
 * Токен бота хранится в свойствах скрипта (TG_TOKEN), его никто не видит.
 */
var MASSA_API = 'https://script.google.com/macros/s/AKfycbxIpI9jVxDl0c4J_-iRWx8LYoYLsE7H-7ZyYPIgpMsfhBtoW6sD94Cu_455Eawcng/exec';
var TG_APP_URL = 'https://danilkokryuk-debug.github.io/massa/';

function setup() { ss_(); TGLINKS_(); TGINBOX_(); TGGEO_(); HSKEYS_(); return 'ok'; }
function ss_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var s = SpreadsheetApp.create('MASSA Bot — данные'); p.setProperty('SHEET_ID', s.getId()); return s;
}
function sheet_(name, header) {
  var s = ss_(), sh = s.getSheetByName(name);
  if (!sh) { sh = s.insertSheet(name); sh.appendRow(header); sh.setFrozenRows(1); sh.getRange('A:Z').setNumberFormat('@'); var d = s.getSheetByName('Лист1') || s.getSheetByName('Sheet1'); if (d && s.getSheets().length > 1) try { s.deleteSheet(d); } catch (e) {} }
  return sh;
}
function withLock_(fn) { var l = LockService.getScriptLock(); l.waitLock(20000); try { return fn(); } finally { l.releaseLock(); } }
function findRow_(sh, col, val) { var last = sh.getLastRow(); if (last < 2) return 0; var f = sh.getRange(2, col, last - 1, 1).createTextFinder(String(val)).matchEntireCell(true).findNext(); return f ? f.getRow() : 0; }
function api_(fn, args) {
  var r = UrlFetchApp.fetch(MASSA_API, { method: 'post', contentType: 'text/plain;charset=utf-8', payload: JSON.stringify({ fn: fn, a: args || [] }), muteHttpExceptions: true, followRedirects: true });
  var j = JSON.parse(r.getContentText()); if (!j.ok) throw new Error(j.e || 'massa'); return j.r;
}
function auth_(token) {
  token = String(token || ''); if (token.length < 10) throw new Error('auth');
  var c = CacheService.getScriptCache(), k = 'au_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, token)).slice(0, 40), v = c.get(k);
  if (v) return v;
  var uid = String(api_('me', [token]).uid); c.put(k, uid, 21600); return uid;
}
function doGet() { return ContentService.createTextOutput('MASSA bot ok'); }
var TG_FNS_ = { meDelete: meDelete, report: report, aiOn: aiOn, aiRaw: aiRaw, tgHeal: tgHeal, slPush: slPush, tgCron: tgCron, wgGet: wgGet, tgFile: tgFile, tgSetKey: tgSetKey, tgSetup: tgSetup, tgStatus: tgStatus, tgLink: tgLink, tgUnlink: tgUnlink, tgPull: tgPull, tgSum: tgSum, tgGeo: tgGeo, hsInfo: hsInfo, hsSetLink: hsSetLink, hsPush: hsPush };

/* Приём запросов: и от приложения, и от Telegram (вебхук с секретом в адресе). */
function doPost(e) {
  if (e && e.parameter && e.parameter.tgs) {
    try { if (e.parameter.tgs === tgProp_('TG_SECRET')) tgHandle_(JSON.parse(e.postData.contents)); } catch (err) { console.error(err); }
    return ContentService.createTextOutput('ok');
  }
  var out;
  try {
    var req = JSON.parse(e.postData.contents), f = TG_FNS_[req.fn];
    if (!f) throw new Error('bad-fn');
    out = { ok: true, r: f.apply(null, Array.isArray(req.a) ? req.a : []) };
  } catch (err) { out = { ok: false, e: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function tgProp_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function TGLINKS_() { return sheet_('TgLinks', ['chat', 'uid', 'at', 'sum', 'tok', 'sent']); }
function SUMS_() { return sheet_('Sums', ['uid', 'json', 'at']); }
function TGINBOX_() { return sheet_('TgInbox', ['id', 'uid', 'json', 'at']); }
function tgApi_(m, p, tok) {
  tok = tok || tgProp_('TG_TOKEN'); if (!tok) throw new Error('tg-off');
  var r = UrlFetchApp.fetch('https://api.telegram.org/bot' + tok + '/' + m, { method: 'post', contentType: 'application/json', payload: JSON.stringify(p || {}), muteHttpExceptions: true });
  var j = JSON.parse(r.getContentText()); if (!j.ok) throw new Error('tg: ' + j.description); return j.result;
}
function tgSend_(chat, text, extra) {
  var p = { chat_id: chat, text: String(text).slice(0, 4000), disable_web_page_preview: true };
  for (var k in (extra || {})) p[k] = extra[k];
  try { return tgApi_('sendMessage', p); } catch (e) { console.error(e); }
}
var TG_PROMO = 'https://danilkokryuk-debug.github.io/massa/promo.mp4';
function tgPromo_(chat, caption, extra) {
  var p = { chat_id: chat, video: TG_PROMO, caption: String(caption).slice(0, 1000), supports_streaming: true, width: 720, height: 1280, duration: 30 };
  for (var k in (extra || {})) p[k] = extra[k];
  try { return tgApi_('sendVideo', p); } catch (e) { console.error(e); return tgSend_(chat, caption, extra); }
}
function tgAppBtn_(label) { return { reply_markup: { inline_keyboard: [[{ text: label || '📱 Открыть MASSA', web_app: { url: TG_APP_URL } }]] } }; }

/* ---------- настройка (делает владелец один раз из приложения) ---------- */
function tgSetup(token, botToken, apiUrl) {
  apiUrl = String(apiUrl || '');
  if (!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(apiUrl)) throw new Error('bad-url');
  var uid = auth_(token), owner = tgProp_('TG_OWNER');
  if (owner && owner !== uid) throw new Error('not-owner');
  botToken = String(botToken || '').trim();
  var me = tgApi_('getMe', {}, botToken);
  var secret = tgProp_('TG_SECRET') || Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperties({ TG_TOKEN: botToken, TG_BOT: me.username, TG_OWNER: uid, TG_SECRET: secret });
  TGLINKS_(); TGINBOX_();
  tgApi_('setWebhook', { url: apiUrl + '?tgs=' + secret, allowed_updates: ['message', 'edited_message'], drop_pending_updates: true });
  tgDecorate_();
  return { bot: me.username };
}
function tgDecorate_() {
  var ru = '💪 MASSA — твой тренер по набору массы прямо в Telegram.\n\n' +
    '• Пиши как другу: «съел гречку с курицей», «жим 70 на 6», «вес 76,4» — всё запишется в приложение\n' +
    '• 📸 Фото еды — посчитаю калории и белок\n' +
    '• 💪 Фото себя — сохраню как фото прогресса\n' +
        '• /today — итоги дня: калории, белок, вода, шаги\n' +
    '• Кнопка «MASSA» внизу открывает всё приложение: тренировки, прогресс, рейтинг\n\n' +
    'Нажми «Старт» 👇';
  var uk = '💪 MASSA — твій тренер з набору маси прямо в Telegram.\n\n' +
    '• Пиши як другові: «з\'їв гречку з куркою», «жим 70 на 6», «вага 76,4» — усе запишеться в застосунок\n' +
    '• 📸 Фото їжі — порахую калорії й білок\n' +
    '• 💪 Фото себе — збережу як фото прогресу\n' +
        '• /today — підсумки дня: калорії, білок, вода, кроки\n' +
    '• Кнопка «MASSA» внизу відкриває весь застосунок: тренування, прогрес, рейтинг\n\n' +
    'Натисни «Старт» 👇';
  var calls = [
    ['setMyDescription', { description: ru }], ['setMyDescription', { description: uk, language_code: 'uk' }],
    ['setMyShortDescription', { short_description: 'Трекер набора массы: еда, тренировки, вес и прогресс. Пиши боту — он запишет в приложение.' }],
    ['setMyShortDescription', { short_description: 'Трекер набору маси: їжа, тренування, вага й прогрес. Пиши боту — він запише в застосунок.', language_code: 'uk' }],
    ['setMyCommands', { commands: [{ command: 'menu', description: 'Меню' }, { command: 'today', description: 'Итоги дня' }, { command: 'route', description: 'Маршрут и шаги за день' }, { command: 'quiet', description: 'Не писать первым' }, { command: 'notify', description: 'Писать первым (утро, день, вечер)' }, { command: 'app', description: 'Открыть приложение' }, { command: 'help', description: 'Что я умею' }] }],
    ['setMyCommands', { commands: [{ command: 'menu', description: 'Меню' }, { command: 'today', description: 'Підсумки дня' }, { command: 'route', description: 'Маршрут і кроки за день' }, { command: 'quiet', description: 'Не писати першим' }, { command: 'notify', description: 'Писати першим (ранок, день, вечір)' }, { command: 'app', description: 'Відкрити застосунок' }, { command: 'help', description: 'Що я вмію' }], language_code: 'uk' }],
    ['setChatMenuButton', { menu_button: { type: 'web_app', text: 'MASSA', web_app: { url: TG_APP_URL } } }]
  ];
  calls.forEach(function (c) { try { tgApi_(c[0], c[1]); } catch (e) { console.error(c[0], e); } });
}

/* ---------- привязка аккаунта ---------- */
function tgStatus(token) {
  var uid = auth_(token), bot = tgProp_('TG_BOT'), row = findRow_(TGLINKS_(), 2, uid);
  return { bot: bot || null, linked: !!row, owner: !tgProp_('TG_OWNER') || tgProp_('TG_OWNER') === uid, ai: !!tgProp_('GEMINI_KEY') };
}
function tgLink(token) {
  var uid = auth_(token); if (!tgProp_('TG_BOT')) throw new Error('tg-off');
  var code = String(Math.floor(100000 + Math.random() * 899999));
  CacheService.getScriptCache().put('tgc_' + code, JSON.stringify([uid, String(token)]), 1800);
  return { bot: tgProp_('TG_BOT'), code: code };
}
function tgUnlink(token) {
  var uid = auth_(token);
  return withLock_(function () { var sh = TGLINKS_(), row = findRow_(sh, 2, uid); if (row) { var chat = sh.getRange(row, 1).getValue(); sh.deleteRow(row); tgSend_(chat, '👋 Аккаунт MASSA отключён от бота.'); } return true; });
}
/* приложение присылает итоги дня и список упражнений — бот отвечает на /today мгновенно */
function tgSum(token, json) {
  var uid = auth_(token), s = String(json).slice(0, 6000); JSON.parse(s);
  return withLock_(function () { var ss = SUMS_(), r0 = findRow_(ss, 1, uid); if (r0) ss.getRange(r0, 2, 1, 2).setValues([[s, new Date().toISOString()]]); else ss.appendRow([uid, s, new Date().toISOString()]); var sh = TGLINKS_(), row = findRow_(sh, 2, uid); if (row) sh.getRange(row, 4, 1, 2).setValues([[s, String(token)]]); return !!row; });
}
/* приложение забирает записи из бота */
function tgPull(token) {
  var uid = auth_(token);
  return withLock_(function () {
    var sh = TGINBOX_(), last = sh.getLastRow(); if (last < 2) return [];
    var vals = sh.getRange(2, 1, last - 1, 3).getValues(), out = [], del = [];
    vals.forEach(function (r, i) { if (String(r[1]) === uid) { out.push(String(r[2])); del.push(i + 2); try { var o = JSON.parse(r[2]); if (o.fid) CacheService.getScriptCache().put('tgf_' + o.fid, uid, 21600); } catch (e) {} } });
    for (var i = del.length - 1; i >= 0; i--) sh.deleteRow(del[i]);
    return out;
  });
}

/* ---------- обработка сообщений ---------- */
function tgSeen_(id) { var c = CacheService.getScriptCache(), k = 'tgu_' + id; if (c.get(k)) return true; c.put(k, '1', 21600); return false; }
function tgUserC_(chat) { var c = CacheService.getScriptCache(), k = 'tgus_' + chat, v = c.get(k); if (v) { try { return JSON.parse(v); } catch (e) {} } var u = tgUser_(chat); if (u) c.put(k, JSON.stringify(u), 600); return u; }
function tgUser_(chat) { var sh = TGLINKS_(), row = findRow_(sh, 1, String(chat)); if (!row) return null; var v = sh.getRange(row, 1, 1, 5).getValues()[0]; var sum = {}; try { sum = JSON.parse(v[3] || '{}'); } catch (e) {} return { uid: String(v[1]), sum: sum, tok: String(v[4] || '') }; }
function tgDayKey_(unix, tzMin) { var d = new Date(unix * 1000 + (tzMin || 120) * 60000); return Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd'); }
var TG_HELP = 'Пиши как другу — я разберу и запишу в MASSA:\n• «съел гречку с курицей 300 г»\n• «жим 70 на 6, 3 подхода»\n• «вес 76,4»\n• «выпил 2 стакана воды»\n• «8500 шагов»\n• «выпил гейнер»\n📸 Фото еды — посчитаю калории\n💪 Фото себя — сохраню как фото прогресса\n😴 «спал 7 часов», 📏 «талия 78»\n\n/today — итоги дня\nКнопка «MASSA» внизу — открыть приложение';

function tgHandle_(u) {
  try { tgHandle0_(u); } catch (e) {
    console.error(e); var m = u && u.message; if (m && m.chat && m.chat.type === 'private') tgSend_(m.chat.id, '😕 Не успел обработать — пришли ещё раз, пожалуйста.');
  }
}
function tgHandle0_(u) {
  if (!u || tgSeen_(u.update_id)) return;
  var m = u.message || u.edited_message; if (!m || !m.chat || m.chat.type !== 'private') return;
  var chat = m.chat.id, txt = String(m.text || m.caption || '').trim();
  if (m.location) { tgLocation_(m, !!u.edited_message); return; }
  if (!u.message) return;
  var st = txt.match(/^\/start(?:\s+(\d{6}))?/);
  if (st && st[1]) {
    var c = CacheService.getScriptCache(), lk = c.get('tgc_' + st[1]), uid = lk ? JSON.parse(lk)[0] : '', utok = lk ? JSON.parse(lk)[1] : '';
    if (!uid) { var al = tgUser_(chat); tgSend_(chat, al ? '✅ Ты уже подключён — всё работает. Выбирай в меню внизу или просто пиши мне.' : '⏳ Ссылка устарела. Открой MASSA (кнопка ниже) и нажми «✈️ Перейти в Telegram» ещё раз.', al ? TG_KB : tgAppBtn_()); return; }
    c.remove('tgc_' + st[1]);
    withLock_(function () { var sh = TGLINKS_(); var r1 = findRow_(sh, 2, uid); if (r1) sh.deleteRow(r1); var r2 = findRow_(sh, 1, String(chat)); if (r2) sh.deleteRow(r2); sh.appendRow([String(chat), uid, new Date().toISOString(), '{}', utok]); });
    tgPromo_(chat, '✅ Аккаунт MASSA подключён! Привет' + (m.from && m.from.first_name ? ', ' + m.from.first_name : '') + ' 👋\n\n' + TG_HELP, tgAppBtn_());
    tgSend_(chat, 'Меню всегда внизу 👇', TG_KB);
    return;
  }
  var me = tgUser_(chat);
  if (/^(старт|start|меню|menu|начать)$/i.test(txt)) txt = '/start';
  if (/^(поддержка|support|\/support)/i.test(txt)) {
    var q = txt.replace(/^(поддержка|support|\/support)[:,\s]*/i, '').slice(0, 1500);
    if (!q) { tgSend_(chat, '🛟 Напиши одним сообщением: «поддержка» и свой вопрос — я передам команде MASSA.'); return; }
    try { var ow = tgProp_('TG_OWNER'), orow = ow ? findRow_(TGLINKS_(), 2, ow) : 0; if (orow) tgSend_(TGLINKS_().getRange(orow, 1).getValue(), '🛟 Поддержка от ' + ((m.from && (m.from.username ? '@' + m.from.username : m.from.first_name)) || chat) + ' (chat ' + chat + '):\n' + q); } catch (e) {}
    tgSend_(chat, '✅ Передал команде MASSA. Ответим здесь, обычно в течение суток.'); return;
  }
  if (/^\/(start|help)/.test(txt) || !me) {
    if (me) { tgSend_(chat, '👋 Привет! Выбирай в меню внизу или просто пиши мне.\n\n' + TG_HELP, TG_KB); return; }
    tgPromo_(chat, '👋 Привет! Я бот MASSA — трекера набора массы.\n\nЧтобы я записывал еду, тренировки и вес в твой аккаунт:\n1. Открой MASSA (кнопка ниже) и войди\n2. Нажми «✈️ Перейти в Telegram» (на главной или в Настройках)\n\nПосле этого просто пиши мне «съел 3 яйца» или «жим 70 на 6».', tgAppBtn_());
    return;
  }
  if (!m.photo && txt.length < 80 && /(геолок|геопоз|локац|трансляц|маршрут|шаг|крок|км\b|прош[её]л|пройшов)/i.test(txt) && !/\d{3,}/.test(txt)) { var gs = tgGeoStatus_(me), rt = tgRouteText_(me); if (/^✅/.test(gs) && /маршрута нет/.test(rt)) rt = '🗺 Точки приходят — километры и шаги посчитаю, как только начнёшь двигаться.'; var ss = +(me.sum.steps || 0) && me.sum.date === tgDayKey_(Date.now() / 1000, me.sum.tz) ? '👣 В MASSA сегодня: ' + Math.round(me.sum.steps) + ' шагов\n' : ''; tgSend_(chat, ss + gs + '\n\n' + rt, tgAppBtn_('🗺 Маршрут в MASSA')); return; }
  if (tgMenuReply_(chat, txt, me)) return;
  if (/^\/route/.test(txt)) { tgSend_(chat, tgRouteText_(me), tgAppBtn_('🗺 Маршрут в MASSA')); return; }
  if (/^\/(quiet|stop)/.test(txt)) { tgFlag_(chat, true); tgSend_(chat, '🔕 Больше не пишу первым. Включить снова — /notify'); return; }
  if (/^\/notify/.test(txt)) { tgFlag_(chat, false); tgSend_(chat, '🔔 Буду писать утром, днём и вечером. Выключить — /quiet'); return; }
  if (/^\/app/.test(txt)) { tgSend_(chat, 'Открывай 👇', tgAppBtn_()); return; }
  if (/^\/today/.test(txt)) {
    var pend = tgPending_(me.uid);
    tgSend_(chat, (me.sum.today || 'Открой MASSA один раз — и я буду знать твои итоги дня.') + (pend ? '\n\n⏳ Ещё ' + pend + ' запис. из бота попадут в приложение при открытии.' : ''), tgAppBtn_('📱 Подробнее в MASSA'));
    return;
  }
  var k = tgDayKey_(m.date, me.sum.tz), res;
  try {
    var img = m.photo && m.photo.length ? m.photo[m.photo.length - 1] : (m.document && /^image\//.test(m.document.mime_type || '') ? m.document : null);
    if (img) res = tgParsePhoto_(img.file_id, txt, me);
    else if (m.voice || m.audio || m.video_note) res = tgParseVoice_(m.voice || m.audio || m.video_note, me);
    else if (txt) res = tgParseText_(txt, me);
    else return;
  } catch (e) { console.error(e); var em = String(e && e.message || e); tgSend_(chat, /rate_limited/.test(em) ? 'На сегодня лимит ИИ исчерпан — запиши в приложении 🙏' : /need-key/.test(em) ? '🎤 Голосовые не разбираю — нажми микрофон на клавиатуре Telegram и надиктуй текстом, я всё запишу.' : /too-long/.test(em) ? 'Голосовое длиннее 3 минут — запиши покороче 🙏' : /too-big/.test(em) ? 'Файл слишком большой — пришли фото обычным сжатым способом.' : /auth/.test(em) ? '🔑 Вход в MASSA устарел. Открой приложение — и я снова смогу записывать.' : 'Не получилось разобрать 😕 Попробуй ещё раз или запиши в приложении.', tgAppBtn_()); return; }
  if (res && res.kind === 'body') {
    var pi = { id: 'tg' + u.update_id, k: k, t: Date.now(), kind: 'photo', fid: res.fid, text: txt.slice(0, 200), actions: [] };
    withLock_(function () { TGINBOX_().appendRow([pi.id, me.uid, JSON.stringify(pi), new Date().toISOString()]); });
    tgSend_(chat, '💪 Фото прогресса принял! Появится в MASSA → Прогресс → Фото, рядом с прошлыми — можно будет сравнить «до/после».' + (res.reply ? '\n\n' + String(res.reply).slice(0, 400) : ''));
    return;
  }
  var acts = (res && Array.isArray(res.actions) ? res.actions : []).slice(0, 12);
  if (!acts.length) { tgSend_(chat, String((res && res.reply) || '🤔 Не понял. Например: «съел 3 яйца» или «присед 80 на 5».').slice(0, 1500)); return; }
  var item = { id: 'tg' + u.update_id, k: k, t: Date.now(), text: (res.heard || txt).slice(0, 300), actions: acts };
  withLock_(function () { TGINBOX_().appendRow([item.id, me.uid, JSON.stringify(item), new Date().toISOString()]); });
  tgSend_(chat, '✅ Записал' + (res.heard ? ' («' + String(res.heard).slice(0, 120) + '»)' : '') + ':\n' + tgDescribe_(acts) + (res.reply ? '\n\n' + String(res.reply).slice(0, 300) : '') + '\n\n📱 Появится в MASSA, как только откроешь приложение');
}
function tgPending_(uid) { var sh = TGINBOX_(), last = sh.getLastRow(); if (last < 2) return 0; return sh.getRange(2, 2, last - 1, 1).getValues().filter(function (r) { return String(r[0]) === uid; }).length; }
function tgDescribe_(acts) {
  return acts.map(function (a) {
    if (a.type === 'food') return '🍽 ' + String(a.name || 'Еда').slice(0, 40) + ' — ' + Math.round(+a.kcal || 0) + ' ккал, ' + Math.round(+a.protein || 0) + ' г белка';
    if (a.type === 'set') return '🏋 ' + String(a.ex || '').slice(0, 30) + ': ' + (Math.round(+a.n || 1)) + '× ' + String(+a.w || 0).replace('.', ',') + ' кг × ' + Math.round(+a.r || 0);
    if (a.type === 'water') return '💧 +' + Math.round(+a.n || 1) + ' стак. воды';
    if (a.type === 'weight') return '⚖ вес ' + String(+a.kg).replace('.', ',') + ' кг';
    if (a.type === 'steps') return '👣 ' + Math.round(+a.n || 0) + ' шагов';
    if (a.type === 'supp') return '💊 ' + ({ gainer: 'гейнер', protein: 'протеин', creatine: 'креатин' }[a.what] || a.what);
    if (a.type === 'training') return '🏋 отмечена тренировка';
    if (a.type === 'check') return '🫀 самочувствие ' + ['energy', 'mood', 'stress', 'hunger', 'sleepq'].filter(function (k) { return a[k]; }).map(function (k) { return { energy: '⚡', mood: '🙂', stress: '😤', hunger: '🍽', sleepq: '😴' }[k] + a[k]; }).join(' ');
    if (a.type === 'sleep') return '😴 сон ' + String(+a.h).replace('.', ',') + ' ч';
    if (a.type === 'measure') return '📏 ' + ({ chest: 'грудь', waist: 'талия', arm: 'бицепс', hips: 'бёдра', thigh: 'бедро', calf: 'икра', neck: 'шея' }[a.part] || a.part) + ' ' + String(+a.cm).replace('.', ',') + ' см';
    return '';
  }).filter(String).join('\n');
}
function tgSchema_(sum) {
  return 'Упражнения пользователя: ' + (Array.isArray(sum.ex) ? sum.ex.slice(0, 80).join('; ') : 'стандартные') + '.\n' +
    'Верни только JSON: {"actions":[...],"reply":"","heard":""}.\nВиды действий:\n' +
    '{"type":"food","name":"название","kcal":число,"protein":число} — еда (оцени калории и белок по порции),\n' +
    '{"type":"set","ex":"название упражнения из списка","w":вес_кг,"r":повторы,"n":подходов},\n' +
    '{"type":"water","n":стаканов},{"type":"steps","n":шагов},{"type":"weight","kg":вес_тела},\n' +
    '{"type":"supp","what":"gainer|protein|creatine"},{"type":"training"} — была тренировка,\n' +
    '{"type":"sleep","h":часов_сна},{"type":"check","energy":1-5,"mood":1-5,"stress":1-5,"hunger":1-5,"sleepq":1-5} — самочувствие (только названные пункты),\n' +
    '{"type":"measure","part":"chest|waist|arm|hips|thigh|calf|neck","cm":число} — замер тела в см (грудь, талия, бицепс, бёдра, бедро, икра, шея).\n' +
    'Если это вопрос о питании или тренировках — actions пустой, а в reply короткий полезный ответ (до 3 предложений). Если непонятно — actions пустой и reply переспрашивает.\n' +
    'Пиши reply на языке пользователя (русский или украинский).';
}
function ai_(me, parts) {
  var key = tgProp_('GEMINI_KEY');
  if (key) {
    var c = CacheService.getScriptCache(), lk = 'bai_' + me.uid + '_' + Utilities.formatDate(new Date(), 'UTC', 'yyyyMMdd'), n = +(c.get(lk) || 0);
    if (n >= 80) throw new Error('rate_limited'); c.put(lk, String(n + 1), 21600);
    var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/gemini-flash-latest:generateContent', { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify({ contents: [{ role: 'user', parts: parts }], generationConfig: { temperature: 0.4, maxOutputTokens: 4096, responseMimeType: 'application/json' } }), muteHttpExceptions: true });
    if (r.getResponseCode() === 429) throw new Error('rate_limited');
    if (r.getResponseCode() >= 300) throw new Error('ai-error ' + r.getResponseCode());
    var j = JSON.parse(r.getContentText()); return tgJson_(((j.candidates || [])[0].content.parts || []).map(function (x) { return x.text || ''; }).join(''));
  }
  var media = parts.filter(function (x) { return x.inline_data; })[0], text = parts.filter(function (x) { return x.text; }).map(function (x) { return x.text; }).join('\n');
  if (!media) return tgJson_(api_('aiJson', [me.tok, text]));
  if (/^image\//.test(media.inline_data.mime_type)) return tgJson_(api_('aiImage', [me.tok, media.inline_data.data, text]));
  throw new Error('need-key');
}
function tgDownload_(fileId, max) {
  var f = tgApi_('getFile', { file_id: fileId });
  if ((+f.file_size || 0) > (max || 2000000)) throw new Error('too-big');
  return UrlFetchApp.fetch('https://api.telegram.org/file/bot' + tgProp_('TG_TOKEN') + '/' + f.file_path).getBlob();
}
function tgParseText_(txt, me) {
  return ai_(me, [{ text: 'Ты бот фитнес-приложения MASSA. Разбери сообщение пользователя.\n' + tgSchema_(me.sum) + '\nСообщение: ' + JSON.stringify(txt.slice(0, 1500)) }]);
}
function tgParsePhoto_(fileId, caption, me) {
  var b64 = Utilities.base64Encode(tgDownload_(fileId, 3000000).getBytes());
  var p = 'Определи, что на фото.\n1) Если это человек/тело (селфи в зеркале, фото формы, мышц, пресса) — это фото прогресса: верни {"kind":"body","actions":[],"reply":"короткий доброжелательный комментарий о форме, 1 предложение"}.\n' +
    '2) Если это еда или напиток — верни {"kind":"food","actions":[...food...],"reply":""}: каждое блюдо отдельным действием food, оцени граммы, калории и белок.\n' +
    '3) Если это этикетка/таблица КБЖУ — посчитай на всю упаковку или на указанную в подписи порцию как food.\n4) Иначе {"kind":"other","actions":[],"reply":"что не так"}.\n' +
    (caption ? 'Подпись пользователя: «' + caption.slice(0, 200) + '» — доверяй ей больше, чем фото (например «прогресс», «форма» = фото прогресса).\n' : '') + tgSchema_(me.sum);
  if (caption && /(прогресс|форм[аы]|до\s*\/?\s*после|тело|мышц|пресс|селфи|progress)/i.test(caption)) return { kind: 'body', fid: fileId, actions: [], reply: '' };
  var r = ai_(me, [{ inline_data: { mime_type: 'image/jpeg', data: b64 } }, { text: p }]);
  if (r && r.kind === 'body') r.fid = fileId;
  return r;
}
function tgParseVoice_(v, me) {
  if (!tgProp_('GEMINI_KEY')) throw new Error('need-key');
  if ((+v.duration || 0) > 180) throw new Error('too-long');
  var b64 = Utilities.base64Encode(tgDownload_(v.file_id, 8000000).getBytes()), mime = String(v.mime_type || 'audio/ogg').replace('audio/oga', 'audio/ogg');
  if (/video/.test(mime)) mime = 'video/mp4';
  return ai_(me, [{ inline_data: { mime_type: mime, data: b64 } }, { text: 'Это голосовое сообщение пользователя фитнес-приложения (русский или украинский). Дословно расшифруй его в поле heard и разбери как команду. Если в нём несколько вещей (еда, подходы, вес, сон, вода) — верни все действия.\n' + tgSchema_(me.sum) }]);
}
/* приложение скачивает фото прогресса из бота */
function tgFile(token, fid) {
  var uid = auth_(token); fid = String(fid || '');
  var c = CacheService.getScriptCache(); if (c.get('tgf_' + fid) !== uid) { var ok = false; var sh = TGINBOX_(), last = sh.getLastRow(); if (last >= 2) sh.getRange(2, 2, last - 1, 2).getValues().forEach(function (r) { if (String(r[0]) === uid && String(r[1]).indexOf(fid) >= 0) ok = true; }); if (!ok) throw new Error('no-file'); }
  return Utilities.base64Encode(tgDownload_(fid, 6000000).getBytes());
}
/* ---------- ИИ для всех пользователей: один серверный ключ, дневные лимиты на человека ---------- */
var AI_MODELS = ['gemini-flash-latest', 'gemini-flash-lite-latest', 'gemini-2.5-flash-image', 'gemini-3.1-flash-image', 'gemini-3.1-flash-lite-image'];
var AI_LIM = { txt: 80, img: 30, gen: 5 };
function aiOn(token) { auth_(token); return { on: !!tgProp_('GEMINI_KEY'), lim: AI_LIM }; }
function aiRaw(token, model, bodyJson) {
  var uid = auth_(token), key = tgProp_('GEMINI_KEY'); if (!key) throw new Error('ai-off');
  model = String(model || ''); if (AI_MODELS.indexOf(model) < 0) throw new Error('bad-model');
  var body = JSON.parse(String(bodyJson || '{}')); if (String(bodyJson).length > 8000000) throw new Error('image too large');
  var gc = body.generationConfig || {}, parts = [].concat.apply([], (body.contents || []).map(function (c) { return c.parts || []; }));
  var kind = (gc.responseModalities || []).indexOf('IMAGE') >= 0 ? 'gen' : parts.some(function (x) { return x.inlineData || x.inline_data; }) ? 'img' : 'txt';
  var c = CacheService.getScriptCache(), lk = 'air_' + kind + '_' + uid + '_' + Utilities.formatDate(new Date(), 'UTC', 'yyyyMMdd'), n = +(c.get(lk) || 0);
  if (n >= AI_LIM[kind]) throw new Error('rate_limited');
  var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify({ contents: body.contents, generationConfig: gc }), muteHttpExceptions: true });
  var code = r.getResponseCode(); if (code < 300) c.put(lk, String(n + 1), 21600);
  return { s: code, b: r.getContentText() };
}
function tgSetKey(token, key) {
  var uid = auth_(token), owner = tgProp_('TG_OWNER'); if (owner && owner !== uid) throw new Error('not-owner');
  key = String(key || '').trim().replace(/\s+/g, ''); if (!/^(AIza[\w-]{30,}|AQ\.[\w.-]{20,})$/.test(key)) throw new Error('bad-key');
  var r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (r.getResponseCode() >= 300) throw new Error('bad-key');
  PropertiesService.getScriptProperties().setProperty('GEMINI_KEY', key); return true;
}
function tgJson_(s) { return JSON.parse(String(s).replace(/^```(json)?|```$/g, '').trim()); }

/* ---------- маршрут: трансляция геопозиции в Telegram ---------- */
function TGGEO_() { return sheet_('TgGeo', ['key', 'uid', 'day', 'json', 'updated']); }
function tgDist_(a, b) { var R = 6371000, r = Math.PI / 180, x = (b[1] - a[1]) / 1e5 * r * Math.cos((a[0] + b[0]) / 2e5 * r), y = (b[0] - a[0]) / 1e5 * r; return Math.sqrt(x * x + y * y) * R; }
function tgLocation_(m, edited) {
  var chat = m.chat.id, cc = CacheService.getScriptCache(), tk = 'tglt_' + chat, tl = +(cc.get(tk) || 0), tnow = +(m.edit_date || m.date);
  if (edited && tl && tnow - tl < 45) return;            // не чаще раза в 45 с — чтобы трансляция не забивала очередь
  cc.put(tk, String(tnow), 21600);
  var me = tgUserC_(chat);
  if (!me) { if (!edited) tgSend_(chat, 'Сначала подключи аккаунт: открой MASSA (кнопка ниже) → «✈️ Перейти в Telegram».', tgAppBtn_()); return; }
  var L = m.location, live = !!(L.live_period || edited);
  if (!live) { tgSend_(chat, '📍 Это разовая точка. Чтобы записывать маршрут весь день:\n📎 → Геопозиция → «Транслировать геопозицию» → на 8 часов (или «пока не выключу»).'); return; }
  var t = +(m.edit_date || m.date), pt = [Math.round(L.latitude * 1e5), Math.round(L.longitude * 1e5), t];
  if ((+L.horizontal_accuracy || 0) > 120) return;
  var day = tgDayKey_(t, me.sum.tz), key = me.uid + '|' + day, c = CacheService.getScriptCache(), lk = 'tgl_' + me.uid, last = c.get(lk);
  if (last) { last = JSON.parse(last); if (tgDist_(last, pt) < 20 && t - last[2] < 600) return; }
  c.put(lk, JSON.stringify(pt), 21600);
  var gl = LockService.getScriptLock(); if (!gl.tryLock(4000)) return;
  try { (function () {
    var sh = TGGEO_(), row = findRow_(sh, 1, key), arr = [];
    if (row) { try { arr = JSON.parse(sh.getRange(row, 4).getValue() || '[]'); } catch (e) {} }
    arr.push(pt); if (arr.length > 2400) arr = arr.filter(function (x, i) { return i % 2 === 0 || i === arr.length - 1; });
    var j = JSON.stringify(arr), now = new Date().toISOString();
    if (row) sh.getRange(row, 4, 1, 2).setValues([[j, now]]); else sh.appendRow([key, me.uid, day, j, now]);
  })(); } finally { gl.releaseLock(); }
  if (!edited) tgSend_(chat, '📍 Записываю маршрут! Держи трансляцию включённой — шаги, километры и анализ появятся в MASSA.\n/route — итоги за сегодня');
}
function tgGeoStatus_(me) {
  var last = CacheService.getScriptCache().get('tgl_' + me.uid), t = 0; if (last) { try { t = JSON.parse(last)[2]; } catch (e) {} }
  if (!t) { var arr = tgRouteRow_(me.uid, tgDayKey_(Date.now() / 1000, me.sum.tz)); if (arr.length) t = arr[arr.length - 1][2]; }
  if (!t) return '📍 Геолокация пока не приходит. Включи: 📎 → Геопозиция → «Транслировать геопозицию».';
  var mn = Math.round((Date.now() / 1000 - t) / 60);
  return mn <= 30 ? '✅ Геолокация работает — последняя точка ' + (mn < 1 ? 'только что' : mn + ' мин назад') + '.' : '⚠️ Последняя точка была ' + (mn < 120 ? mn + ' мин' : Math.round(mn / 60) + ' ч') + ' назад. Если трансляция включена — просто пройдись, точки придут при движении.';
}
function tgRouteRow_(uid, day) { var sh = TGGEO_(), row = findRow_(sh, 1, uid + '|' + day); if (!row) return []; try { return JSON.parse(sh.getRange(row, 4).getValue() || '[]'); } catch (e) { return []; } }
function tgRouteStats_(arr) { var km = 0, mv = 0; for (var i = 1; i < arr.length; i++) { var d = tgDist_(arr[i - 1], arr[i]), dt = arr[i][2] - arr[i - 1][2], v = dt > 0 ? d / dt : 0; if (v > 0.4 && v < 8) { km += d / 1000; mv += dt; } } return { km: km, min: Math.round(mv / 60) }; }
function tgRouteText_(me) {
  var day = tgDayKey_(Date.now() / 1000, me.sum.tz), arr = tgRouteRow_(me.uid, day);
  if (arr.length < 2) return '🗺 За сегодня маршрута нет.\n\nЧтобы он записывался сам: 📎 → Геопозиция → «Транслировать геопозицию» → на 8 часов. Утром включил — вечером смотришь итоги.';
  var s = tgRouteStats_(arr), h = +(me.sum.h || 175), steps = Math.round(s.km * 1000 / (h * 0.00415));
  return '🗺 Маршрут за сегодня\n🚶 ' + s.km.toFixed(2).replace('.', ',') + ' км пешком · ' + s.min + ' мин в движении\n👣 ≈' + steps + ' шагов\n🔥 ≈' + Math.round(s.km * (+(me.sum.w || 75)) * 0.75) + ' ккал\n\nКарта и анализ — в MASSA 👇';
}
function tgGeo(token, days) {
  var uid = auth_(token), sh = TGGEO_(), last = sh.getLastRow(), out = {};
  days = Math.max(1, Math.min(31, +days || 14));
  var lim = Utilities.formatDate(new Date(Date.now() - days * 864e5), 'UTC', 'yyyy-MM-dd');
  if (last < 2) return out;
  sh.getRange(2, 2, last - 1, 3).getValues().forEach(function (r) { if (String(r[0]) === uid && String(r[1]) >= lim) out[String(r[1])] = String(r[2]); });
  return out;
}

/* ---------- шаги из «Быстрых команд» iPhone (без открытия приложения) ---------- */
function HSKEYS_() { return sheet_('HsKeys', ['key', 'uid', 'at']); }
function hsInfo(token) {
  var uid = auth_(token);
  var key = withLock_(function () { var sh = HSKEYS_(), row = findRow_(sh, 2, uid); if (row) return String(sh.getRange(row, 1).getValue()); var k = 'hs' + Utilities.getUuid().replace(/-/g, '').slice(0, 20); sh.appendRow([k, uid, new Date().toISOString()]); return k; });
  return { key: key, link: tgProp_('HS_LINK') || null, owner: tgProp_('TG_OWNER') === uid || !tgProp_('TG_OWNER') };
}
function hsSetLink(token, url) {
  var uid = auth_(token), owner = tgProp_('TG_OWNER');
  if (owner && owner !== uid) throw new Error('not-owner');
  url = String(url || '').trim(); if (url && !/^https:\/\/www\.icloud\.com\/shortcuts\/[\w]+/.test(url)) throw new Error('bad-url');
  PropertiesService.getScriptProperties().setProperty('HS_LINK', url); return true;
}
function hsPush(key, steps, km, day) {
  key = String(key || ''); if (!/^hs[0-9a-f]{20}$/.test(key)) throw new Error('bad-key');
  var row = findRow_(HSKEYS_(), 1, key); if (!row) throw new Error('bad-key');
  var uid = String(HSKEYS_().getRange(row, 2).getValue());
  var n = Math.max(0, Math.min(100000, Math.round(+String(steps).replace(/[^\d.,]/g, '').replace(',', '.') || 0)));
  var d = Math.max(0, Math.min(150, +String(km || 0).replace(/[^\d.,]/g, '').replace(',', '.') || 0));
  var lr = findRow_(TGLINKS_(), 2, uid), tz = 120; if (lr) { try { tz = +JSON.parse(TGLINKS_().getRange(lr, 4).getValue() || '{}').tz || 120; } catch (e) {} }
  day = /^\d{4}-\d\d-\d\d$/.test(String(day || '')) ? String(day) : tgDayKey_(Date.now() / 1000, tz);
  var item = { id: 'hs' + Date.now(), k: day, t: Date.now(), text: 'Шаги из «Здоровья»', src: 'health', actions: [{ type: 'steps', n: n, km: Math.round(d * 100) / 100 }] };
  withLock_(function () {
    var sh = TGINBOX_(), last = sh.getLastRow();
    if (last >= 2) { var v = sh.getRange(2, 2, last - 1, 2).getValues(); for (var i = v.length - 1; i >= 0; i--) { if (String(v[i][0]) === uid) { try { var o = JSON.parse(v[i][1]); if (o.src === 'health' && o.k === day) sh.deleteRow(i + 2); } catch (e) {} } } }
    sh.appendRow([item.id, uid, JSON.stringify(item), new Date().toISOString()]);
  });
  return 'MASSA: ' + n + ' шагов записано ✅';
}

/* ---------- бот пишет первым (вызывается раз в час планировщиком) ---------- */
/* если очередь вебхука забилась (например, трансляцией геопозиции) — сбрасываем её, чтобы бот снова отвечал сразу */
/* удаление всех данных пользователя в боте (вместе с удалением аккаунта) */
function meDelete(token) {
  var uid = auth_(token), p = PropertiesService.getScriptProperties();
  return withLock_(function () {
    var n = 0, wipe = function (sh, col) { var last = sh.getLastRow(); if (last < 2) return; var v = sh.getRange(2, col, last - 1, 1).getValues(); for (var i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === uid) { sh.deleteRow(i + 2); n++; } };
    var tl = TGLINKS_(), last = tl.getLastRow();
    if (last >= 2) { var v = tl.getRange(2, 1, last - 1, 2).getValues(); for (var i = v.length - 1; i >= 0; i--) if (String(v[i][1]) === uid) { try { tgSend_(v[i][0], '👋 Аккаунт MASSA удалён. Все твои данные в боте стёрты.'); } catch (e) {} tl.deleteRow(i + 2); n++; } }
    wipe(TGINBOX_(), 2); wipe(TGGEO_(), 2); wipe(HSKEYS_(), 2); wipe(SUMS_(), 1);
    ['slb_', 'slp_'].forEach(function (k) { p.deleteProperty(k + uid); });
    return n;
  });
}
/* жалобы на контент других пользователей (требование App Store 1.2): сохраняются и приходят владельцу в Telegram */
function REPORTS_() { return sheet_('Reports', ['at', 'from', 'target', 'item', 'reason', 'text']); }
function report(token, json) {
  var uid = auth_(token), o = JSON.parse(String(json || '{}'));
  var row = [new Date().toISOString(), uid, String(o.target || '').slice(0, 60), String(o.item || '').slice(0, 80), String(o.reason || '').slice(0, 40), String(o.text || '').slice(0, 300)];
  withLock_(function () { REPORTS_().appendRow(row); });
  try { var owner = tgProp_('TG_OWNER'), r = owner ? findRow_(TGLINKS_(), 2, owner) : 0; if (r) tgSend_(TGLINKS_().getRange(r, 1).getValue(), '🚩 Жалоба в MASSA\nПричина: ' + row[4] + '\nНа: ' + row[2] + '\nТекст: ' + row[5] + '\n\nПроверь в течение 24 часов и при необходимости удали контент.'); } catch (e) {}
  return true;
}
function tgHookHeal_(force) {
  var w = tgApi_('getWebhookInfo', {}); if (!w || !w.url) return 'no-hook';
  var stuck = (w.pending_update_count || 0) > 20 || ((w.pending_update_count || 0) > 3 && w.last_error_date && (Date.now() / 1000 - w.last_error_date) < 1800);
  if (force || stuck) { tgApi_('setWebhook', { url: w.url, allowed_updates: ['message', 'edited_message'], drop_pending_updates: true, max_connections: 40 }); return 'healed ' + (w.pending_update_count || 0); }
  return 'ok ' + (w.pending_update_count || 0);
}
function tgHeal() { return tgHookHeal_(true); }
/* меню-клавиатура для пользователя */
var TG_KB = { reply_markup: { keyboard: [
  [{ text: '📊 Итоги дня' }, { text: '🗺 Шаги и маршрут' }],
  [{ text: '🍽 Записать еду' }, { text: '🏋 Записать подход' }],
  [{ text: '⚖️ Записать вес' }, { text: '😴 Сон и самочувствие' }],
  [{ text: '📱 Открыть MASSA', web_app: { url: TG_APP_URL } }, { text: '❓ Помощь' }]
], resize_keyboard: true, is_persistent: true, input_field_placeholder: 'Напиши, что съел или сделал…' } };
function tgMenuReply_(chat, txt, me) {
  var t = String(txt || '').replace(/[\uFE0F]/g, '');
  if (/^📊|^\/today/.test(t)) { var pend = tgPending_(me.uid); tgSend_(chat, (me.sum.today || 'Открой MASSA один раз — и я буду знать твои итоги дня.') + (pend ? '\n\n⏳ Ещё ' + pend + ' запис. из бота попадут в приложение при открытии.' : ''), TG_KB); return true; }
  if (/^🗺/.test(t)) { var gs = tgGeoStatus_(me), rt = tgRouteText_(me); if (/^✅/.test(gs) && /маршрута нет/.test(rt)) rt = '🗺 Точки приходят — километры и шаги посчитаю, как только начнёшь двигаться.'; var ss = +(me.sum.steps || 0) ? '👣 В MASSA сегодня: ' + Math.round(me.sum.steps) + ' шагов\n' : ''; tgSend_(chat, ss + gs + '\n\n' + rt, TG_KB); return true; }
  if (/^🍽/.test(t)) { tgSend_(chat, '🍽 Напиши, что съел — например «гречка с курицей 300 г» или «3 яйца и банан». Или пришли фото еды 📸 — посчитаю калории и белок.', { reply_markup: { force_reply: true, input_field_placeholder: 'гречка с курицей 300 г' } }); return true; }
  if (/^🏋/.test(t)) { tgSend_(chat, '🏋 Напиши подход — например «жим 80 на 8, 3 подхода» или «присед 100 на 5».', { reply_markup: { force_reply: true, input_field_placeholder: 'жим 80 на 8' } }); return true; }
  if (/^⚖/.test(t)) { tgSend_(chat, '⚖️ Напиши вес — например «вес 76,4».', { reply_markup: { force_reply: true, input_field_placeholder: 'вес 76,4' } }); return true; }
  if (/^😴/.test(t)) { tgSend_(chat, '😴 Напиши, как спал и как себя чувствуешь — например «спал 7 ч, энергия 4, настроение 5».', { reply_markup: { force_reply: true, input_field_placeholder: 'спал 7 ч, энергия 4' } }); return true; }
  if (/^❓|^\/(help|menu)/.test(t)) { tgSend_(chat, TG_HELP + '\n\nМеню всегда внизу 👇', TG_KB); return true; }
  return false;
}
function tgFlag_(chat, mute) { withLock_(function () { var sh = TGLINKS_(), r = findRow_(sh, 1, String(chat)); if (!r) return; var o = {}; try { o = JSON.parse(sh.getRange(r, 6).getValue() || '{}'); } catch (e) {} o.mute = !!mute; sh.getRange(r, 6).setValue(JSON.stringify(o)); }); }
function tgFmt_(n) { return String(Math.round(+n || 0)).replace(/\B(?=(\d{3})+(?!\d))/g, ' '); }
function tgCron() {
  if (!tgProp_('TG_TOKEN')) return 'off';
  try { tgHookHeal_(); } catch (e) { console.error(e); }
  var sh = TGLINKS_(), last = sh.getLastRow(); if (last < 2) return 0;
  var rows = sh.getRange(2, 1, last - 1, 6).getValues(), now = Date.now(), sent = 0;
  rows.forEach(function (r, i) {
    var chat = r[0], sum = {}, st = {}; try { sum = JSON.parse(r[3] || '{}'); } catch (e) {} try { st = JSON.parse(r[5] || '{}'); } catch (e) {}
    if (st.mute) return;
    var tz = +sum.tz || 120, loc = new Date(now + tz * 60000), h = loc.getUTCHours(), day = Utilities.formatDate(loc, 'UTC', 'yyyy-MM-dd'), dow = loc.getUTCDay();
    if (st.d !== day) st = { d: day, s: [], mute: false };
    var slot = h >= 8 && h < 11 ? 'm' : h >= 14 && h < 16 ? 'n' : h >= 20 && h < 23 ? 'e' : '';
    if (!slot || st.s.indexOf(slot) >= 0) return;
    var fresh = sum.date === day, msg = '';
    try {
      if (slot === 'm') msg = tgMorning_(sum);
      else if (slot === 'n') msg = fresh && sum.prot < (sum.protGoal || 1) * 0.45 ? '🥩 Белок пока ' + Math.round(sum.prot) + ' из ' + Math.round(sum.protGoal) + ' г. Самое время перекусить: творог, яйца, курица или порция гейнера.\nНапиши, что съешь, — запишу.' : (!fresh ? '👋 Сегодня ещё ничего не записано. Что ел на завтрак и обед? Просто напиши мне — запишу в MASSA.' : '');
      else if (slot === 'e') msg = tgEvening_(sum, fresh) + (dow === 0 && sum.week ? '\n\n' + tgWeekly_(sum) : '');
    } catch (e) { console.error(e); }
    st.s.push(slot); sh.getRange(i + 2, 6).setValue(JSON.stringify(st));
    if (msg) { tgSend_(chat, msg, slot === 'e' || slot === 'm' ? tgAppBtn_('📱 Открыть MASSA') : null); sent++; }
  });
  return sent;
}
function tgMorning_(s) {
  var name = s.nick ? ', ' + s.nick : '';
  var t = '☀️ Доброе утро' + name + '!\n\nПлан на сегодня:\n🍽 ' + tgFmt_(s.kGoal) + ' ккал · 🥩 ' + Math.round(s.protGoal || 0) + ' г белка\n💧 ' + (s.waterGoal || 8) + ' стаканов воды';
  if (s.woNext) t += '\n🏋 Тренировка: ' + s.woNext;
  if (s.cyc) t += ' (' + s.cyc + ')';
  if (s.streak) t += '\n🔥 Серия: ' + s.streak + ' дн. — не прерывай!';
  if (s.w && s.goalW) t += '\n⚖ ' + String(s.w).replace('.', ',') + ' → ' + String(s.goalW).replace('.', ',') + ' кг';
  return t + '\n\nУтром можешь прислать: вес, как спал и самочувствие («спал 7 ч, энергия 4»).';
}
function tgEvening_(s, fresh) {
  if (!fresh) return '🌙 Как прошёл день? В MASSA сегодня пусто. Напиши мне, что ел и тренировался ли, — запишу.';
  var pk = s.kGoal ? s.kcal / s.kGoal : 0, pp = s.protGoal ? s.prot / s.protGoal : 0, sc = Math.round(Math.min(10, (Math.min(1, pk) * 4 + Math.min(1, pp) * 3 + (s.sets ? 2 : 0) + ((s.water || 0) >= (s.waterGoal || 8) ? 1 : 0))));
  var t = '🌙 Итоги дня · ' + sc + '/10\n🍽 ' + tgFmt_(s.kcal) + ' / ' + tgFmt_(s.kGoal) + ' ккал\n🥩 ' + Math.round(s.prot) + ' / ' + Math.round(s.protGoal) + ' г белка\n💧 ' + (s.water || 0) + ' / ' + (s.waterGoal || 8) + '\n👣 ' + tgFmt_(s.steps) + ' шагов' + (s.sets ? '\n🏋 ' + s.sets + ' подходов' : '');
  var tip = pk < 0.9 ? '\n\n⚠ До цели ' + tgFmt_(s.kGoal - s.kcal) + ' ккал — успей перед сном (гейнер, орехи, молоко).' : pp < 0.9 ? '\n\n⚠ Не хватает ' + Math.round(s.protGoal - s.prot) + ' г белка.' : '\n\n💪 Отличный день — так и растут!';
  return t + tip + (s.ck ? '' : '\n\nКак самочувствие? Ответь, например: «энергия 4, настроение 5, стресс 2».');
}
function tgWeekly_(s) {
  var w = s.week || {}; return '📅 Неделя: ' + (w.wo || 0) + ' тренировок, ' + (w.days || 0) + ' дней в норме калорий' + (w.dw != null ? ', вес ' + (w.dw >= 0 ? '+' : '') + String(Math.round(w.dw * 10) / 10).replace('.', ',') + ' кг' : '') + '.';
}

/* ---------- виджет для iPhone (Scriptable) ---------- */
function wgGet(key) {
  key = String(key || ''); if (!/^hs[0-9a-f]{20}$/.test(key)) throw new Error('bad-key');
  var r = findRow_(HSKEYS_(), 1, key); if (!r) throw new Error('bad-key');
  var uid = String(HSKEYS_().getRange(r, 2).getValue()), sr = findRow_(SUMS_(), 1, uid);
  if (!sr) return { empty: true };
  var v = SUMS_().getRange(sr, 2, 1, 2).getValues()[0], o = JSON.parse(v[0] || '{}'); o.at = v[1]; delete o.ex; return o;
}

/* ---------- сон из «Быстрых команд»: «Отбой начинается» и «Пробуждение» ---------- */
function slPush(key, kind, ts) {
  key = String(key || ''); if (!/^hs[0-9a-f]{20}$/.test(key)) throw new Error('bad-key');
  var row = findRow_(HSKEYS_(), 1, key); if (!row) throw new Error('bad-key');
  var uid = String(HSKEYS_().getRange(row, 2).getValue()), now = +ts > 1e12 ? +ts : Date.now(), p = PropertiesService.getScriptProperties(), pk = 'slb_' + uid;
  var tz = 120, sr = findRow_(SUMS_(), 1, uid); if (sr) { try { tz = +JSON.parse(SUMS_().getRange(sr, 2).getValue() || '{}').tz || 120; } catch (e) {} }
  var hm = function (t) { var d = new Date(t + tz * 60000); return ('0' + d.getUTCHours()).slice(-2) + ':' + ('0' + d.getUTCMinutes()).slice(-2); };
  if (String(kind) === 'ping') {
    var lp = +p.getProperty('slp_' + uid) || 0; p.setProperty('slp_' + uid, String(now));
    var gh = lp ? (now - lp) / 36e5 : 0, lh = function (t) { return new Date(t + tz * 60000).getUTCHours(); }, wh = lh(now), bh = lh(lp);
    if (!(gh >= 3 && gh <= 16 && wh >= 3 && wh < 15 && (bh >= 18 || bh < 7))) return 'ok';
    var a2 = { type: 'sleepT', bed: hm(lp), wake: hm(now), h: Math.round(gh * 10) / 10, src: 'phone' }, d2 = tgDayKey_(now / 1000, tz);
    var it = { id: 'sp' + now, k: d2, t: now, text: 'Сон по телефону', src: 'sleep', actions: [a2] };
    withLock_(function () { TGINBOX_().appendRow([it.id, uid, JSON.stringify(it), new Date().toISOString()]); });
    return 'MASSA: доброе утро ☀️ сон ' + a2.h + ' ч';
  }
  if (String(kind) === 'bed') { p.setProperty(pk, String(now)); return 'MASSA: спокойной ночи 🌙 записал ' + hm(now); }
  var bed = +p.getProperty(pk) || 0, h = bed ? (now - bed) / 36e5 : 0, day = tgDayKey_(now / 1000, tz);
  if (!(h >= 1.5 && h <= 16)) { bed = 0; h = 0; }
  var act = { type: 'sleepT', wake: hm(now), src: 'auto' }; if (bed) { act.bed = hm(bed); act.h = Math.round(h * 10) / 10; }
  var item = { id: 'sl' + now, k: day, t: now, text: 'Сон из «Режима сна»', src: 'sleep', actions: [act] };
  withLock_(function () { TGINBOX_().appendRow([item.id, uid, JSON.stringify(item), new Date().toISOString()]); });
  p.deleteProperty(pk);
  return 'MASSA: доброе утро ☀️ ' + (bed ? 'сон ' + act.h + ' ч' : 'подъём ' + act.wake);
}
