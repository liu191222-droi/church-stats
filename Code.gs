/**
 * 永靖教會 2027 聚會統計：網頁與 Google 試算表之間的橋樑。
 * 貼到 https://script.google.com 的「新專案」（不要從試算表的「擴充功能」開，
 * 否則能編輯試算表的人都看得到密碼）。
 * 「專案設定 → 指令碼屬性」要新增：
 *   PASSWORD  同工共用密碼（至少 8 個字）
 *   SHEET_ID  試算表網址中 /d/ 與 /edit 之間那一段
 */
const TAB = '2027';
const PAST_TAB = '2026';
const YEARS_TAB = '歷年聚會人數(和會用)';
const COLS = 19;             // C 到 U 欄
const OLD_COLS = 16;         // 舊版網頁只送 C 到 R 欄
const TEXTS = [14, 15, 16];  // 備註、獻詩歌名、其它聚會名稱；其餘只能是數字、「-」或空白
const EVENTS = ['員林小區聯合禮拜'];  // 其它聚會常用名稱的預設值；改過後存在指令碼屬性 EVENTS
const MAX_FAILS = 20;

function doGet() {
  return out_({ ok: true });
}

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    const p = PropertiesService.getScriptProperties();
    const password = p.getProperty('PASSWORD') || '';
    const id = p.getProperty('SHEET_ID');
    if (password.length < 8 || !id) return out_({ ok: false, code: 'not_configured' });

    const cache = CacheService.getScriptCache();
    const fails = Number(cache.get('fails') || 0);
    if (fails >= MAX_FAILS) return out_({ ok: false, code: 'locked' });
    if (q.password !== password) {
      cache.put('fails', String(fails + 1), 600);
      return out_({ ok: false, code: 'bad_password' });
    }

    const sheet = SpreadsheetApp.openById(id).getSheetByName(TAB);
    if (!sheet) return out_({ ok: false, code: 'no_tab' });
    if (q.action === 'read') return out_(read_(sheet, id));
    if (q.action === 'history') return out_(history_(sheet.getParent()));
    if (q.action === 'write') return out_(write_(sheet, q));
    if (q.action === 'events') return out_(events_(q));
    return out_({ ok: false, code: 'bad_input' });
  } catch (err) {
    console.error(err);
    return out_({ ok: false, code: 'server' });
  }
}

function read_(sheet, id) {
  return {
    ok: true,
    values: sheet.getRange('A2:U80').getDisplayValues(),
    events: names_(),
    url: 'https://docs.google.com/spreadsheets/d/' + id + '/edit#gid=' + sheet.getSheetId()
  };
}

function names_() {
  const saved = PropertiesService.getScriptProperties().getProperty('EVENTS');
  return saved ? JSON.parse(saved) : EVENTS;
}

// 新增、修改、刪除其它聚會的常用名稱；不會動到已存檔的紀錄
function events_(q) {
  const ok = x => typeof x === 'string' && x.trim() === x && x.length > 0 && x.length <= 50;
  if (!ok(q.name) || (q.op === 'rename' && !ok(q.to))) return { ok: false, code: 'bad_input' };
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, code: 'busy' };
  try {
    const list = names_().slice(), at = list.indexOf(q.name);
    if (q.op === 'add') {
      if (at >= 0) return { ok: false, code: 'dup' };
      if (list.length >= 30) return { ok: false, code: 'too_many' };
      list.push(q.name);
    } else if (q.op === 'rename' || q.op === 'delete') {
      if (at < 0) return { ok: false, code: 'gone' };
      if (q.op === 'delete') list.splice(at, 1);
      else if (list.includes(q.to)) return { ok: false, code: 'dup' };
      else list[at] = q.to;
    } else {
      return { ok: false, code: 'bad_input' };
    }
    PropertiesService.getScriptProperties().setProperty('EVENTS', JSON.stringify(list));
    return { ok: true, events: list };
  } finally {
    lock.releaseLock();
  }
}

// 過去的資料，只讀
function history_(book) {
  const weeks = book.getSheetByName(PAST_TAB), years = book.getSheetByName(YEARS_TAB);
  if (!weeks || !years) return { ok: false, code: 'no_past' };
  return {
    ok: true,
    weeks: weeks.getRange('A2:R80').getDisplayValues(),
    years: years.getRange('A1:N80').getDisplayValues()
  };
}

function write_(sheet, q) {
  const v = q.values, row = q.row;
  const valid = Number.isInteger(row) && row >= 3 && row <= 80 &&
    /^\d{1,2}\/\d{1,2}$/.test(q.k) &&
    Array.isArray(v) && (v.length === COLS || v.length === OLD_COLS) &&
    v.every((x, i) => typeof x === 'string' && (TEXTS.includes(i) ? x.length <= 2000 : /^(\d{1,12}|-|)$/.test(x)));
  if (!valid) return { ok: false, code: 'bad_input' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: false, code: 'busy' };
  try {
    if (sheet.getRange(row, 1).getDisplayValue().trim() !== q.k) return { ok: false, code: 'row_changed' };
    // 文字前加 ' ，試算表才不會把「12/5」變成日期，也不會把 = 開頭的字當公式
    const cells = v.map((x, i) => x === '' ? '' : TEXTS.includes(i) ? "'" + x : x === '-' ? '-' : Number(x));
    sheet.getRange(row, 3, 1, v.length).setValues([cells]);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
