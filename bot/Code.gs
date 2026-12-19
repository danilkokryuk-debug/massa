/**
 * MASSA — сервер на Google Таблицах.
 * Таблица — скрытая база: пользователи видят только приложение,
 * прямого доступа к таблице у них нет (она остаётся приватной у владельца).
 *
 * Листы создаются сами при первом запуске:
 *   Users    — аккаунты (почта, соль, хэш пароля — сам пароль не хранится)
 *   Sessions — входы (токен, пользователь, срок)
 *   Data     — прогресс: профиль, дни, вес, тренировки, фото
 *   Board    — строки рейтинга (только у тех, кто включил показ)
 *   Groups   — группы по коду
 */

const SESSION_DAYS = 365;          // вход запоминается на год
const CELL_LIMIT   = 49000;        // лимит Google Таблиц — 50 000 символов в ячейке

/* ---------- API для внешней страницы (GitHub Pages) ---------- */
const API_FNS_ = { register: register, login: login, me: me, logout: logout, load: load, setDoc: setDoc, delDoc: delDoc,
  boardSet: boardSet, boardDel: boardDel, boardGet: boardGet, groupGet: groupGet, groupCreate: groupCreate, kvSet: kvSet, kvGet: kvGet, duelSet: duelSet,
  aiOn: aiOn, aiText: aiText, aiJson: aiJson, aiImage: aiImage, deleteAccount: deleteAccount };

/* ---------- ИИ (Google Gemini). Ключ хранится в свойствах скрипта: GEMINI_KEY ---------- */
const AI_MODEL = 'gemini-flash-latest';
const AI_DAY_LIMIT = 60;   // запросов к ИИ на одного пользователя в день
function aiKey_() { return PropertiesService.getScriptProperties().getProperty('GEMINI_KEY') || ''; }
function aiOn(token) { auth_(token); return !!aiKey_(); }
function aiLimit_(uid) {
  const c = CacheService.getScriptCache(), k = 'ai_' + uid + '_' + Utilities.formatDate(new Date(), 'UTC', 'yyyyMMdd');
  const n = +(c.get(k) || 0); if (n >= AI_DAY_LIMIT) throw new Error('rate_limited'); c.put(k, String(n + 1), 21600);
}
function aiCall_(contents, json) {
  const key = aiKey_(); if (!key) throw new Error('ai-off');
  const body = { contents: contents, generationConfig: { temperature: 0.6, maxOutputTokens: 4096 } };
  if (json) body.generationConfig.responseMimeType = 'application/json';
  const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + AI_MODEL + ':generateContent',
    { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
  const code = r.getResponseCode();
  if (code === 429) throw new Error('rate_limited');
  if (code >= 300) throw new Error('ai-error ' + code);
  const j = JSON.parse(r.getContentText()), parts = (((j.candidates || [])[0] || {}).content || {}).parts || [];
  return parts.map(function (p) { return p.text || ''; }).join('');
}
function aiText(token, msgsJson) {
  const uid = auth_(token); aiLimit_(uid);
  const m = (JSON.parse(msgsJson) || []).slice(-20);
  return aiCall_(m.map(function (x) { return { role: x.role === 'assistant' ? 'model' : 'user', parts: [{ text: String(x.content || '').slice(0, 8000) }] }; }), false);
}
function aiJson(token, prompt) {
  const uid = auth_(token); aiLimit_(uid);
  return aiCall_([{ role: 'user', parts: [{ text: String(prompt).slice(0, 12000) }] }], true);
}
function aiImage(token, b64, prompt) {
  const uid = auth_(token); aiLimit_(uid);
  if (!b64 || String(b64).length > 3000000) throw new Error('image too large');
  return aiCall_([{ role: 'user', parts: [{ inline_data: { mime_type: 'image/jpeg', data: String(b64) } }, { text: String(prompt).slice(0, 4000) }] }], true);
}
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const f = API_FNS_[req.fn];
    if (!f) throw new Error('bad-fn');
    out = { ok: true, r: f.apply(null, Array.isArray(req.a) ? req.a : []) };
  } catch (err) { out = { ok: false, e: String((err && err.message) || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('MASSA — трекер формы')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setFaviconUrl('https://www.gstatic.com/images/icons/material/system/2x/fitness_center_black_48dp.png');
}

/* ---------- листы ---------- */
function ss_() { return SpreadsheetApp.getActive(); }
function sheet_(name, headers) {
  let s = ss_().getSheetByName(name);
  if (!s) {
    s = ss_().insertSheet(name);
    s.appendRow(headers);
    s.setFrozenRows(1);
    s.getRange('A:Z').setNumberFormat('@');   // всё как текст — без формул и автоформатов
  }
  return s;
}
const USERS    = () => sheet_('Users',    ['id', 'email', 'salt', 'hash', 'created']);
const SESSIONS = () => sheet_('Sessions', ['token', 'uid', 'expires']);
const DATA     = () => sheet_('Data',     ['key', 'uid', 'kind', 'id', 'json', 'updated']);
const BOARD    = () => sheet_('Board',    ['uid', 'json', 'updated']);
const GROUPS   = () => sheet_('Groups',   ['code', 'json']);

function findRow_(sh, col, value) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const r = sh.getRange(2, col, last - 1, 1).createTextFinder(String(value)).matchEntireCell(true).findNext();
  return r ? r.getRow() : 0;
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function hash_(salt, pw) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(bytes);
}

/* ---------- аккаунты ---------- */
function register(email, pw) {
  email = String(email || '').trim().toLowerCase();
  pw = String(pw || '');
  if (!/^[a-z0-9._%+\-]+@[a-z0-9.\-]+\.[a-z]{2,}$/.test(email)) throw new Error('bad-email');
  if (pw.length < 6) throw new Error('weak-password');
  return withLock_(() => {
    if (findRow_(USERS(), 2, email)) throw new Error('email-in-use');
    const id = 'u' + Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    const salt = Utilities.getUuid();
    USERS().appendRow([id, email, salt, hash_(salt, pw), new Date().toISOString()]);
    return newSession_(id, email);
  });
}
function login(email, pw) {
  email = String(email || '').trim().toLowerCase();
  const row = findRow_(USERS(), 2, email);
  if (!row) throw new Error('no-user');
  const [id, , salt, h] = USERS().getRange(row, 1, 1, 4).getValues()[0];
  if (hash_(salt, String(pw || '')) !== h) { Utilities.sleep(700); throw new Error('wrong-password'); }
  return newSession_(id, email);
}
function newSession_(uid, email) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  SESSIONS().appendRow([token, uid, String(Date.now() + SESSION_DAYS * 864e5)]);
  return { token, uid, email };
}
function auth_(token) {
  if (!token) throw new Error('auth');
  const sh = SESSIONS(), row = findRow_(sh, 1, token);
  if (!row) throw new Error('auth');
  const [, uid, exp] = sh.getRange(row, 1, 1, 3).getValues()[0];
  if (+exp < Date.now()) throw new Error('auth');
  return String(uid);
}
function me(token) {
  const uid = auth_(token), row = findRow_(USERS(), 1, uid);
  return { uid, email: row ? USERS().getRange(row, 2).getValue() : '' };
}
function logout(token) {
  const row = findRow_(SESSIONS(), 1, token);
  if (row) SESSIONS().deleteRow(row);
  return true;
}

/* ---------- удаление аккаунта (требование App Store 5.1.1(v)): стирает вход, сессии и все данные ---------- */
function deleteAccount(token) {
  const uid = auth_(token);
  return withLock_(() => {
    const wipe = (sh, col) => { const last = sh.getLastRow(); if (last < 2) return 0; const v = sh.getRange(2, col, last - 1, 1).getValues(); let n = 0;
      for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === uid) { sh.deleteRow(i + 2); n++; } return n; };
    const r = { data: wipe(DATA(), 2), board: wipe(BOARD(), 1), sessions: wipe(SESSIONS(), 2) };
    ['Feed', 'Likes', 'Comments'].forEach(n => { r[n] = wipe(kvSheet_(n), 1); });
    const sh = USERS(), row = findRow_(sh, 1, uid); if (row) sh.deleteRow(row);
    return r;
  });
}

/* ---------- данные пользователя ---------- */
const KINDS = ['profile', 'day', 'weight', 'workout', 'photo', 'measure'];
function load(token) {
  const uid = auth_(token);
  const out = { P: null, D: {}, W: [], G: {}, PH: [], MS: [] };
  const sh = DATA(), last = sh.getLastRow();
  if (last >= 2) {
    sh.getRange(2, 2, last - 1, 4).getValues().forEach(([u, kind, id, json]) => {
      if (String(u) !== uid || !json) return;
      let v; try { v = JSON.parse(json); } catch (e) { return; }
      if (kind === 'profile') out.P = v;
      else if (kind === 'day') out.D[id] = v;
      else if (kind === 'weight') out.W.push(v);
      else if (kind === 'workout') out.G[id] = v;
      else if (kind === 'photo') out.PH.push(v);
      else if (kind === 'measure') out.MS.push(v);
    });
  }
  return JSON.stringify(out);
}
function setDoc(token, kind, id, json) {
  const uid = auth_(token);
  if (KINDS.indexOf(kind) < 0) throw new Error('bad-kind');
  id = String(id).slice(0, 60);
  json = String(json);
  if (json.length > CELL_LIMIT) throw new Error('too-large');
  JSON.parse(json);
  const key = uid + '|' + kind + '|' + id;
  return withLock_(() => {
    const sh = DATA(), row = findRow_(sh, 1, key), now = new Date().toISOString();
    if (row) sh.getRange(row, 5, 1, 2).setValues([[json, now]]);
    else sh.appendRow([key, uid, kind, id, json, now]);
    return true;
  });
}
function delDoc(token, kind, id) {
  const uid = auth_(token), key = uid + '|' + kind + '|' + String(id);
  return withLock_(() => { const row = findRow_(DATA(), 1, key); if (row) DATA().deleteRow(row); return true; });
}

/* ---------- рейтинг ---------- */
function pvClean_(p) {
  if (!p || typeof p !== 'object') return {};
  const n = (v, lo, hi) => { v = +v; return isFinite(v) ? Math.max(lo, Math.min(hi, Math.round(v * 10) / 10)) : 0; }, out = {};
  if (p.c && typeof p.c === 'object') { const c = p.c, m = c.ms || {};
    out.c = { h: n(c.h, 0, 250), w: n(c.w, 0, 300), sw: n(c.sw, 0, 300), tw: n(c.tw, 0, 300), age: n(c.age, 0, 99), sex: c.sex === 'f' ? 'f' : 'm',
      ms: { chest: n(m.chest, 0, 250), arm: n(m.arm, 0, 100), waist: n(m.waist, 0, 250), thigh: n(m.thigh, 0, 150) } }; }
  if (p.s && typeof p.s === 'object') { out.s = { wd: n(p.s.wd, 0, 10000),
    ex: (Array.isArray(p.s.ex) ? p.s.ex : []).slice(0, 8).map(x => ({ e: String((x || {}).e || '').slice(0, 30), w: n((x || {}).w, 0, 1000), r: n((x || {}).r, 0, 100), m: n((x || {}).m, 0, 1500) })) }; }
  return out;
}
function boardSet(token, json) {
  const uid = auth_(token), o = JSON.parse(json);
  const clean = {
    id: uid,
    nick: String(o.nick || 'Игрок').slice(0, 20),
    goal: String(o.goal || '').slice(0, 10),
    xp: Math.max(0, Math.min(1e6, Math.round(+o.xp || 0))),
    lvl: Math.max(0, Math.min(20, Math.round(+o.lvl || 0))),
    streak: Math.max(0, Math.min(5000, Math.round(+o.streak || 0))),
    prog: Math.max(0, Math.min(100, Math.round(+o.prog || 0))),
    ton: Math.max(0, Math.min(1e8, Math.round(+o.ton || 0))),
    wton: Math.max(0, Math.min(1e7, Math.round(+o.wton || 0))),
    wok: Math.max(0, Math.min(7, Math.round(+o.wok || 0))),
    mxp: Math.max(0, Math.min(1e6, Math.round(+o.mxp || 0))),
    okt: Math.max(0, Math.min(5000, Math.round(+o.okt || 0))),
    aw: Math.max(0, Math.min(200, Math.round(+o.aw || 0))),
    lifts: { b: Math.max(0, Math.min(1000, Math.round(+(o.lifts || {}).b || 0))), s: Math.max(0, Math.min(1000, Math.round(+(o.lifts || {}).s || 0))), d: Math.max(0, Math.min(1000, Math.round(+(o.lifts || {}).d || 0))) },
    avc: (o.avc && typeof o.avc === 'object') ? { s: Math.max(0, Math.min(9, o.avc.s | 0)), hc: Math.max(0, Math.min(9, o.avc.hc | 0)), c: Math.max(0, Math.min(9, o.avc.c | 0)), h: Math.max(0, Math.min(9, o.avc.h | 0)), a: Math.max(0, Math.min(9, o.avc.a | 0)) } : null,
    avb: Math.max(0, Math.min(5, o.avb | 0)),
    awl: (Array.isArray(o.awl) ? o.awl : []).slice(0, 200).map(x => Math.round(+x)).filter(x => x >= 0 && x < 500),
    fr: /^f_[a-z]{2,8}$/.test(String(o.fr)) ? String(o.fr) : '',
    bd: /^b_[a-z]{2,8}$/.test(String(o.bd)) ? String(o.bd) : '',
    rec: (Array.isArray(o.rec) ? o.rec : []).slice(0, 3).map(x => ({ e: String(x.e || '').slice(0, 30), w: +x.w || 0, r: +x.r || 0 })),
    pv: pvClean_(o.pv),
    mo: /^\d{4}-\d{2}$/.test(String(o.mo)) ? String(o.mo) : '',
    groups: (Array.isArray(o.groups) ? o.groups : []).filter(c => /^[A-Z0-9]{6}$/.test(c)).slice(0, 10),
    at: Date.now()
  };
  return withLock_(() => {
    const sh = BOARD(), row = findRow_(sh, 1, uid), now = new Date().toISOString();
    if (row) sh.getRange(row, 2, 1, 2).setValues([[JSON.stringify(clean), now]]);
    else sh.appendRow([uid, JSON.stringify(clean), now]);
    return true;
  });
}
function boardDel(token) {
  const uid = auth_(token);
  return withLock_(() => { const row = findRow_(BOARD(), 1, uid); if (row) BOARD().deleteRow(row); return true; });
}
function boardGet(token) {
  auth_(token);
  const sh = BOARD(), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 2, last - 1, 1).getValues().map(r => String(r[0])).filter(Boolean);
}

/* ---------- группы ---------- */
function groupGet(token, code) {
  auth_(token);
  code = String(code || '').toUpperCase();
  if (!/^[A-Z0-9]{6}$/.test(code)) return null;
  const row = findRow_(GROUPS(), 1, code);
  return row ? String(GROUPS().getRange(row, 2).getValue()) : null;
}
function groupCreate(token, code, json) {
  const uid = auth_(token), o = JSON.parse(json);
  code = String(code || '').toUpperCase();
  if (!/^[A-Z0-9]{6}$/.test(code)) throw new Error('bad-code');
  return withLock_(() => {
    if (findRow_(GROUPS(), 1, code)) throw new Error('code-taken');
    GROUPS().appendRow([code, JSON.stringify({ name: String(o.name || 'Группа').slice(0, 24), owner: uid, at: Date.now() })]);
    return true;
  });
}

/* ---------- лента и огоньки: одна строка на пользователя ---------- */
function kvSheet_(name) { if (name !== 'Feed' && name !== 'Likes' && name !== 'Duels' && name !== 'Comments') throw new Error('bad-sheet'); return sheet_(name, ['uid', 'json', 'updated']); }
function kvSet(token, name, json) {
  const uid = auth_(token), sh = kvSheet_(name), o = JSON.parse(json);
  o.uid = uid;
  if (name === 'Feed') { o.nick = String(o.nick || 'Игрок').slice(0, 20); o.ev = (Array.isArray(o.ev) ? o.ev : []).slice(0, 15).map(e => ({ id: String(e.id).slice(0, 60), t: +e.t || Date.now(), type: String(e.type).slice(0, 10), txt: String(e.txt).slice(0, 120) })); o.groups = (Array.isArray(o.groups) ? o.groups : []).slice(0, 10); }
  else if (name === 'Comments') { o.nick = String(o.nick || 'Игрок').slice(0, 20); o.items = (Array.isArray(o.items) ? o.items : []).slice(-40).map(x => ({ to: String(x.to || '').slice(0, 60), x: String(x.x || '').slice(0, 140), t: +x.t || Date.now() })); }
  else { const ids = {}; Object.keys(o.ids || {}).slice(-200).forEach(k => ids[String(k).slice(0, 60)] = true); o.ids = ids; }
  const s = JSON.stringify(o); if (s.length > CELL_LIMIT) throw new Error('too-large');
  return withLock_(() => { const row = findRow_(sh, 1, uid), now = new Date().toISOString();
    if (row) sh.getRange(row, 2, 1, 2).setValues([[s, now]]); else sh.appendRow([uid, s, now]); return true; });
}
function kvGet(token, name) {
  auth_(token); const sh = kvSheet_(name), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 2, last - 1, 1).getValues().map(r => String(r[0])).filter(Boolean);
}

/* ---------- дуэли: создаёт только вызывающий ---------- */
function duelSet(token, json) {
  const uid = auth_(token), o = JSON.parse(json), sh = kvSheet_('Duels');
  if (o.a !== uid) throw new Error('not-yours');
  const d = { id: String(o.id).slice(0, 60), a: uid, an: String(o.an || '').slice(0, 20), b: String(o.b).slice(0, 40), bn: String(o.bn || '').slice(0, 20),
    t: ['ton', 'okt', 'xp'].indexOf(o.t) >= 0 ? o.t : 'ton', a0: +o.a0 || 0, b0: +o.b0 || 0, start: String(o.start).slice(0, 10), end: String(o.end).slice(0, 10), at: Date.now() };
  return withLock_(() => { sh.appendRow([d.id, JSON.stringify(d), new Date().toISOString()]); return true; });
}

/* Запусти один раз вручную (кнопка ▶ «Выполнить» с выбранной setup), чтобы создать листы и выдать разрешения. */
function setup() { USERS(); SESSIONS(); DATA(); BOARD(); GROUPS(); kvSheet_('Feed'); kvSheet_('Likes'); kvSheet_('Duels'); kvSheet_('Comments'); return 'ok'; }
