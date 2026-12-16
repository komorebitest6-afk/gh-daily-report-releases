/**
 * こもれび シフト管理 v1.1 — Google Apps Script (V8 / Asia/Tokyo)
 *
 * データは「Records」シート1枚に ID / JSON の2列で保存します。
 * 1回のAPI呼び出しにつき、読み込みは1回、書き込みは変更のあった行だけ、を守っています。
 */

/* ============================================================
 * 定数
 * ========================================================== */
const HISTORY_SHEET = 'History';   // 更新履歴は別シートに追記します（件数は無制限）
const HISTORY_PAGE = 300;          // 1レコードにつき画面へ返す履歴の件数（新しいものから）
const CELL_LIMIT = 45000;          // 1セルに保存できるJSONの上限（スプレッドシートの上限は50000文字）
const SESSION_SECONDS = 6 * 3600;  // ログインの有効時間
const LOGIN_LOCK_COUNT = 10;       // 連続失敗を止める回数
const LOGIN_LOCK_SECONDS = 900;
const SHIFT_BULK_LIMIT = 200;      // 一度に登録・削除できるシフトのセル数
const BREAK_LIMIT = 20;

const LABELS = ['日勤', '早番', '遅番', '宿直', '宿直のみ', '休み', '有休', '半休', '欠勤'];
const HALF_LEAVE = '半休'; // 半日だけ有休。残りの半日は勤務するので時間を入れます。有休の残りが0.5日減ります。
const OFF_LABELS = ['休み', '有休', '代休', '欠勤']; // 代休は以前のデータの表示用（新しくは選べません）
const DUTY_ONLY = '宿直のみ';        // 勤務のない宿直。時間は持たず、宿直手当だけを付けます。
/** 時間帯を持たない勤務区分（休み・有休・代休・宿直のみ）。 */
function timeless_(label) {
  return OFF_LABELS.indexOf(label) >= 0 || label === DUTY_ONLY;
}
const REQUEST_KINDS = ['勤務希望', '休み希望', '有休希望'];
const WEEK_LABELS = ['日', '月', '火', '水', '木', '金', '土'];
const PUNCH_KINDS = ['in', 'out', 'breakIn', 'breakOut'];
const UNITS = [1, 5, 15];
const PAY_FIELDS = ['overtime', 'nightPremium', 'holidayPremium', 'otherPay', 'travel',
  'health', 'pension', 'employment', 'incomeTax', 'residentTax', 'otherDeduction'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('こもれび シフト管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // Googleサイトなど、ほかのページに埋め込んで開けるようにします。
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============================================================
 * 初期設定（エディタの実行ボタンから一度だけ呼び出します）
 * ========================================================== */
function setup() {
  return locked_(function () {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('DB_ID')) throw Error('初期設定済みです。再実行は不要です。');

    const book = SpreadsheetApp.create('こもれび シフト管理 データ');
    book.setSpreadsheetTimeZone('Asia/Tokyo');
    book.getSheets()[0].setName('Records').appendRow(['ID', 'JSON']);
    props.setProperty('DB_ID', book.getId());
    historySheet_(true);

    const key = secret_();
    const store = openStore_();
    store.put({
      id: 'user-admin', type: 'user', name: '管理者', login: 'admin', role: 'admin', active: true,
      keyHash: hash_(key), authVersion: 1, payType: 'monthly',
      rate: 0, monthly: 0, nightAllowance: 0, travel: 0, unit: 1, version: 1
    });
    store.put({
      id: 'settings', type: 'settings', company: '一般社団法人 Walk the Walk',
      facility: 'グループホームこもれび', unit: 1, version: 1
    });
    store.flush();

    props.setProperty('INITIAL_ADMIN_KEY', key);
    console.log([
      '初期設定が完了しました。',
      'ログインID: admin',
      'ログインキー: スクリプトプロパティ INITIAL_ADMIN_KEY を確認してください。',
      'データ: ' + book.getUrl()
    ].join('\n'));
    return 'OK';
  });
}

/* ============================================================
 * 保存層
 * ========================================================== */
function locked_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw Error('ほかの操作を処理中です。少し待ってからやり直してください。');
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function book_() {
  const id = PropertiesService.getScriptProperties().getProperty('DB_ID');
  if (!id) throw Error('管理者による初期設定が必要です。');
  return SpreadsheetApp.openById(id);
}

function sheet_() {
  const sheet = book_().getSheetByName('Records');
  if (!sheet) throw Error('データシートが見つかりません。管理者に連絡してください。');
  return sheet;
}

/** 更新履歴シート。なければ（create=true のとき）作ります。 */
function historySheet_(create) {
  const book = book_();
  let sheet = book.getSheetByName(HISTORY_SHEET);
  if (!sheet && create) {
    sheet = book.insertSheet(HISTORY_SHEET);
    sheet.appendRow(['日時', 'レコードID', '種類', '担当', '操作', '理由', '変更前']);
  }
  return sheet || null;
}

/**
 * 1レコード分の更新履歴を新しい順に取り出します。
 * まず「レコードID」列だけを読んで該当行を絞り込み、その行だけを取りに行くので、
 * 履歴が何万件たまっても読み込みは軽いままです。
 */
function historyFor_(recordId, limit) {
  const sheet = historySheet_(false);
  if (!sheet) return [];
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const ids = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  const hits = [];
  for (let i = ids.length - 1; i >= 0 && hits.length < limit; i--) {
    if (String(ids[i][0]) === recordId) hits.push(i + 2);
  }
  if (!hits.length) return [];
  hits.sort(function (a, b) { return a - b; });

  const entries = [];
  let i = 0;
  while (i < hits.length) {
    let j = i;
    while (j + 1 < hits.length && hits[j + 1] === hits[j] + 1) j++;
    sheet.getRange(hits[i], 1, j - i + 1, 7).getValues().forEach(function (row) {
      let before = null;
      try { before = row[6] ? JSON.parse(row[6]) : null; } catch (e) { before = null; }
      entries.push({
        at: row[0] instanceof Date ? row[0].getTime() : Number(row[0]),
        id: String(row[1]), type: String(row[2]), actor: String(row[3]),
        action: String(row[4]), reason: String(row[5]), before: before
      });
    });
    i = j + 1;
  }
  // History は追記専用なので、行の並びがそのまま時系列です（同じミリ秒の更新も取り違えません）。
  return entries.reverse();
}

/**
 * Records シートをまとめて読み込み、変更された行だけを連続ブロック単位で書き戻します。
 * 1件ずつ setValues していた旧実装に比べ、シフトの一括登録が桁違いに速くなります。
 */
function openStore_() {
  const sheet = sheet_();
  const lastRow = sheet.getLastRow();
  const raw = lastRow < 2 ? [] : sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const rows = [];
  const rowIndex = new Map();   // id -> rows の添字
  const changed = new Set();    // 変更された id
  const logged = [];            // History シートへ追記する行

  raw.forEach(function (cells) {
    const id = String(cells[0]);
    let record;
    try {
      record = JSON.parse(cells[1]);
    } catch (e) {
      throw Error('保存データが壊れています（ID: ' + id + '）。管理者に連絡してください。');
    }
    rowIndex.set(id, rows.length);
    rows.push(record);
  });

  function serialize_(record) {
    const json = JSON.stringify(record);
    if (json.length > CELL_LIMIT) throw Error('記録が大きすぎて保存できません。管理者に連絡してください。');
    return json;
  }

  return {
    rows: rows,
    find: function (id) {
      const i = rowIndex.get(String(id));
      return i === undefined ? null : rows[i];
    },
    put: function (record) {
      const key = String(record.id);
      const i = rowIndex.get(key);
      if (i === undefined) {
        rowIndex.set(key, rows.length);
        rows.push(record);
      } else {
        rows[i] = record;
      }
      changed.add(key);
    },
    /** 更新履歴を1件ためます（書き出しは flush でまとめて1回）。 */
    log: function (entry) {
      logged.push([
        new Date(entry.at), String(entry.id), String(entry.type || ''), String(entry.actor || ''),
        String(entry.action || ''), String(entry.reason || ''),
        entry.before ? JSON.stringify(entry.before) : ''
      ]);
    },
    flush: function () {
      if (logged.length) {
        const history = historySheet_(true);
        history.getRange(history.getLastRow() + 1, 1, logged.length, 7).setValues(logged);
        logged.length = 0;
      }
      if (!changed.size) return;
      const targets = Array.from(changed)
        .map(function (id) { return rowIndex.get(id); })
        .sort(function (a, b) { return a - b; });
      let i = 0;
      while (i < targets.length) {
        let j = i;
        while (j + 1 < targets.length && targets[j + 1] === targets[j] + 1) j++;
        const block = targets.slice(i, j + 1).map(function (k) { return [rows[k].id, serialize_(rows[k])]; });
        sheet.getRange(2 + targets[i], 1, block.length, 2).setValues(block);
        i = j + 1;
      }
      changed.clear();
      SpreadsheetApp.flush();
    }
  };
}

/* ============================================================
 * 小さな道具
 * ========================================================== */
function secret_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}
function hash_(value) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value)));
}
function uuid_(prefix) {
  return prefix + '-' + Utilities.getUuid();
}
function jst_(ms, format) {
  return Utilities.formatDate(new Date(ms), 'Asia/Tokyo', format || 'yyyy-MM-dd');
}
function nextDay_(day) {
  return jst_(Date.parse(day + 'T00:00:00+09:00') + 86400000);
}

function text_(value, max) {
  if (typeof value !== 'string') throw Error('入力内容を確認してください。');
  const trimmed = value.trim();
  if (trimmed.length > (max || 500)) throw Error('入力が長すぎます。');
  return trimmed;
}
function number_(value, min, max) {
  const n = Number(value);
  if (value === '' || value === null || value === undefined || !Number.isFinite(n) || n < min || n > max) {
    throw Error('数値が範囲外です。');
  }
  return n;
}
function day_(value) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(value) ||
      new Date(value + 'T00:00:00Z').toISOString().slice(0, 10) !== value) {
    throw Error('日付が不正です。');
  }
  return value;
}
function month_(value) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(value)) throw Error('対象月を選択してください。');
  return value;
}
function time_(value) {
  if (!/^(?:[01]\d|2[0-3]):[0-5]\d$/.test(value)) throw Error('時刻を確認してください。');
  return value;
}
/** 'YYYY-MM-DDTHH:MM'（JST）をミリ秒に変換します。 */
function stamp_(value) {
  if (!/^\d{4}-\d{2}-\d{2}T([01]\d|2[0-3]):[0-5]\d$/.test(value)) throw Error('日時を指定してください。');
  day_(value.slice(0, 10));
  return Date.parse(value + ':00+09:00');
}

function cleanUser_(user) {
  const copy = Object.assign({}, user);
  delete copy.keyHash;
  delete copy.history;
  return copy;
}
function withoutHistory_(record) {
  const copy = Object.assign({}, record);
  delete copy.history;
  return copy;
}

/* ============================================================
 * 認証
 * ========================================================== */
function auth_(token, rows) {
  if (typeof token !== 'string' || token.length !== 64) throw Error('ログインしてください。');
  let cached = CacheService.getScriptCache().get('session:' + hash_(token));
  if (!cached) {
    // 「ログインしたままにする」にした端末は、60日まで続けて使えます。
    const kept = PropertiesService.getScriptProperties().getProperty('remember:' + hash_(token));
    if (kept) {
      const k = JSON.parse(kept);
      if (k.expires > Date.now()) {
        cached = JSON.stringify({ id: k.id, version: k.version, expires: Math.min(k.expires, Date.now() + SESSION_SECONDS * 1000) });
        CacheService.getScriptCache().put('session:' + hash_(token), cached, SESSION_SECONDS);
      } else {
        PropertiesService.getScriptProperties().deleteProperty('remember:' + hash_(token));
      }
    }
  }
  if (!cached) throw Error('ログインの有効期限が切れました。もう一度ログインしてください。');
  const session = JSON.parse(cached);
  const user = rows.find(function (x) { return x.id === session.id && x.type === 'user'; });
  if (!user || !user.active || user.authVersion !== session.version || session.expires < Date.now()) {
    throw Error('ログインしてください。');
  }
  return user;
}

const REMEMBER_DAYS = 60;   // 「ログインしたままにする」の長さ
function login(loginId, key, month, remember) {
  loginId = loginNorm_(text_(loginId, 80));
  key = text_(key, 128);

  const cache = CacheService.getScriptCache();
  const bucket = 'attempt:' + hash_(loginId);
  const tries = Number(cache.get(bucket) || 0);
  if (tries >= LOGIN_LOCK_COUNT) throw Error('ログイン失敗が続いています。15分ほど待ってからやり直してください。');
  cache.put(bucket, String(tries + 1), LOGIN_LOCK_SECONDS);

  const keyHash = hash_(key);
  const rows = openStore_().rows;   // 一覧はこのあとの画面表示にも使い回します
  const user = rows.find(function (x) {
    return x.type === 'user' && loginNorm_(x.login) === loginId && x.active && x.keyHash === keyHash;
  });
  if (!user) throw Error('ログインIDまたはパスワードが違います。');

  cache.remove(bucket);
  const token = secret_();
  cache.put('session:' + hash_(token), JSON.stringify({
    id: user.id, version: user.authVersion, expires: Date.now() + SESSION_SECONDS * 1000
  }), SESSION_SECONDS);
  if (remember === true || remember === 'on' || remember === 'yes') {
    PropertiesService.getScriptProperties().setProperty('remember:' + hash_(token), JSON.stringify({
      id: user.id, version: user.authVersion, expires: Date.now() + REMEMBER_DAYS * 86400000
    }));
  }
  // 画面表示に必要な一覧もここで返します。ログイン直後にもう一度読み込まずに済みます。
  var data = null;
  try { data = loadPayload_(rows, user, month_(month)); } catch (e) { data = null; }
  return { token: token, user: { id: user.id, name: user.name, role: user.role }, data: data };
}

function logout(token) {
  if (typeof token === 'string' && token) {
    CacheService.getScriptCache().remove('session:' + hash_(token));
    try { PropertiesService.getScriptProperties().deleteProperty('remember:' + hash_(token)); } catch (e) {}
  }
  return true;
}

/**
 * ログイン画面に並べる名前の一覧。認証前に呼ばれるので、氏名とログインIDだけを返します。
 * パスワードやその他の情報は一切含めません。
 */
function staffList() {
  // ログインはID（苗字）とパスワードの入力式にしたので、ログイン前に名前の一覧は渡しません。
  return [];
}
function staffListOld_() {
  return openStore_().rows
    .filter(function (x) { return x.type === 'user' && x.active; })
    .map(function (x) { return { login: x.login, name: x.name }; })
    .sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ja'); });
}

/* ============================================================
 * 更新履歴
 * ========================================================== */
function snapshot_(record) {
  const copy = Object.assign({}, record);
  ['history', 'keyHash', 'events', 'source'].forEach(function (key) { delete copy[key]; });
  return copy;
}

/**
 * レコードを保存し、変更前の内容を History シートへ1行追記します。
 * 履歴をレコード本体に持たせていた頃と違い、何度更新しても本体は太りません。
 */
function auditPut_(store, actor, action, record, before, reason) {
  record.version = ((before && before.version) || 0) + 1;
  delete record.history;                 // 旧形式のレコードから引き継がれた分を捨てる
  store.put(record);
  store.log({
    at: Date.now(), id: record.id, type: record.type, actor: actor.id,
    action: action, reason: reason || '', before: before ? snapshot_(before) : null
  });
}

/**
 * 旧形式（レコードの中に history 配列を持つ）のデータを History シートへ移します。
 * エディタから一度だけ実行してください。二度目以降は移すものが無いので何も起きません。
 */
function repairAttendance() {
  return locked_(function () {
    const store = openStore_();
    let fixed = 0;
    store.rows.slice().forEach(function (record) {
      if (record.type !== 'attendance' || record.active === false) return;
      // end キーが欠けている記録は「退勤済み・0分」と誤認されます。null を入れて未打刻として扱えるようにします。
      const needs = !('end' in record) || record.end === undefined ||
        !Array.isArray(record.breaks) || !Array.isArray(record.events);
      if (!needs) return;
      record.end = record.end === undefined ? null : record.end;
      record.breaks = Array.isArray(record.breaks) ? record.breaks : [];
      record.events = Array.isArray(record.events) ? record.events : [];
      store.put(record);
      fixed++;
    });
    store.flush();
    console.log(fixed + ' 件の勤怠を修復しました。');
    return fixed;
  });
}

function migrateHistory() {
  return locked_(function () {
    const store = openStore_();
    let moved = 0;
    store.rows.slice().forEach(function (record) {
      if (!Array.isArray(record.history) || !record.history.length) return;
      record.history.forEach(function (entry) {
        store.log({
          at: entry.at || Date.now(), id: record.id, type: record.type, actor: entry.actor,
          action: entry.action, reason: entry.reason, before: entry.before || null
        });
        moved++;
      });
      delete record.history;
      store.put(record);
    });
    store.flush();
    console.log(moved + ' 件の更新履歴を History シートへ移しました。');
    return moved;
  });
}

function expect_(current, version) {
  if (current && (current.version || 0) !== Number(version || 0)) {
    throw Error('ほかの操作で更新されています。再読み込みしてからやり直してください。');
  }
}

/* ============================================================
 * 勤務時間の計算
 * ========================================================== */
function floorTime_(ms, unit) {
  const step = (unit || 1) * 60000;
  return Math.floor(ms / step) * step;
}
function ceilTime_(ms, unit) {
  const step = (unit || 1) * 60000;
  return Math.ceil(ms / step) * step;
}

/*
 * 打刻の数え方（こもれびの決まり）
 *  ・出勤：予定の開始より前に押したら、予定の開始から数えます。遅れたら押した時刻のまま（分まで）。
 *  ・退勤：15分単位で切り上げます（17:01→17:15、17:00→17:00）。
 *  ・休憩：休憩ボタンを押した日は押した分だけ引きます。押さなかった日は、勤務が6時間を超えたら60分を引きます。
 *    （「予定どおり」で入れた日は、予定の休憩分を引きます）
 */
const OUT_UNIT = 15;
const AUTO_BREAK_OVER = 360;   // 6時間を超えたら
const AUTO_BREAK_MIN = 60;     // 60分を引く

/** 打刻の計算に使う出勤・退勤（ミリ秒）。planStart はその日の予定の開始（無ければ null）。 */
function countedSpan_(record, planStart) {
  let start = floorTime_(record.start, 1);
  if (Number.isFinite(planStart) && start < planStart) start = planStart;
  const end = record.end == null ? null : ceilTime_(floorTime_(record.end, 1), OUT_UNIT);
  return { start: start, end: end };
}

/** 押した休憩（勤務時間の中にあるぶん）を [開始,終了] の配列で返します。 */
function pressedBreaks_(record, span) {
  const list = [];
  (record.breaks || []).forEach(function (b) {
    if (!Number.isFinite(b.start) || !Number.isFinite(b.end)) return;
    const from = Math.max(floorTime_(b.start, 1), span.start);
    const to = Math.min(floorTime_(b.end, 1), span.end);
    if (to > from) list.push([from, to]);
  });
  return list;
}

/** 勤務セグメント（休憩で区切ったもの）。 */
function segments_(record, unit, planStart) {
  const span = countedSpan_(record, planStart);
  const list = [];
  let edge = span.start;
  pressedBreaks_(record, span).forEach(function (b) {
    list.push([edge, b[0]]);
    edge = Math.max(edge, b[1]);
  });
  list.push([edge, span.end]);
  return list;
}

/** 区間[from,to)のうち22時〜翌5時にあたる分数。 */
function nightMinutesIn_(from, to) {
  let night = 0;
  for (let t = from; t < to;) {
    const hour = new Date(t + 9 * 3600000).getUTCHours();          // JSTの「時」
    const next = Math.min(to, (Math.floor(t / 3600000) + 1) * 3600000);
    if (hour >= 22 || hour < 5) night += next - t;
    t = next;
  }
  return night;
}

function metrics_(record, unit, planStart) {
  if (record.end == null) return { minutes: 0, nightMinutes: 0, breakMinutes: 0 };
  const span = countedSpan_(record, planStart);
  if (!(span.end > span.start)) return { minutes: 0, nightMinutes: 0, breakMinutes: 0 };
  let total = 0;
  let night = 0;
  segments_(record, unit, planStart).forEach(function (pair) {
    if (pair[1] <= pair[0]) return;
    total += pair[1] - pair[0];
    night += nightMinutesIn_(pair[0], pair[1]);
  });
  let minutes = total / 60000;
  let breakMinutes = (span.end - span.start) / 60000 - minutes;
  if (breakMinutes <= 0) {
    // 休憩を押していない日
    const planned = Number(record.planBreak);
    const auto = Number.isFinite(planned) && planned >= 0 ? planned
      : (minutes > AUTO_BREAK_OVER ? AUTO_BREAK_MIN : 0);
    breakMinutes = Math.min(auto, minutes);
    minutes -= breakMinutes;
  }
  return { minutes: minutes, nightMinutes: Math.min(night / 60000, minutes), breakMinutes: breakMinutes };
}

/* ---------- 予定シフト（曜日別の基本シフトと、手動指定） ---------- */

/** その月の日付を 'YYYY-MM-DD' の配列で返します。 */
function monthDays_(month) {
  const parts = month.split('-');
  const count = new Date(Date.UTC(Number(parts[0]), Number(parts[1]), 0)).getUTCDate();
  const list = [];
  for (let d = 1; d <= count; d++) list.push(month + '-' + String(d).padStart(2, '0'));
  return list;
}

function dayOfWeek_(day) {
  return new Date(day + 'T00:00:00Z').getUTCDay();   // 0=日曜
}

/**
 * その日に有効な基本シフト一式。設定は「適用開始日」を持ち、
 * その日以降だけ反映されるので、あとから変えても過去の集計は動きません。
 */
function weeklyPlanFor_(user, day) {
  if (!user) return null;
  const plans = Array.isArray(user.weeklyPlans) ? user.weeklyPlans : null;
  if (plans && plans.length) {
    let chosen = null;
    plans.forEach(function (plan) {
      if (plan && plan.from && plan.from <= day && (!chosen || plan.from > chosen.from)) chosen = plan;
    });
    return chosen ? chosen.week : null;
  }
  return Array.isArray(user.weekly) ? user.weekly : null;   // 旧形式（適用開始日なし）
}

/** その職員のその曜日の基本シフト。設定が無ければ null。 */
function weeklyFor_(user, day) {
  const week = weeklyPlanFor_(user, day);
  if (!week) return null;
  const w = week[dayOfWeek_(day)];
  if (!w) return null;
  if (w.duty === DUTY_ONLY) return w;
  return (w.start && w.end) ? w : null;
}

/** 開始・終了・休憩分から勤務時間と深夜時間を出します。 */
function spanMetrics_(start, end, breakMinutes) {
  if (!Number.isFinite(start) || !Number.isFinite(end) || end <= start) {
    return { minutes: 0, nightMinutes: 0 };
  }
  return {
    minutes: Math.max(0, (end - start) / 60000 - (breakMinutes || 0)),
    nightMinutes: nightMinutesIn_(start, end) / 60000
  };
}

/**
 * その日の予定。手動で入れたシフトがあればそちら、無ければ曜日別の基本シフト。
 * source は 'manual'（手動）/ 'weekly'（基本シフト）/ 'none'（予定なし）。
 */
function planFor_(rows, user, day) {
  const none = { minutes: 0, nightMinutes: 0, nightShift: false, source: 'none', label: '' };
  if (!user) return none;
  const shift = findShift_(rows, user.id, day);
  if (shift) {
    if (timeless_(shift.label)) {
      // 「宿直のみ」は勤務時間0のまま、宿直回数だけ数えます（手当の対象）。
      return {
        minutes: 0, nightMinutes: 0, nightShift: shift.label === DUTY_ONLY || !!shift.nightDuty,
        source: 'manual', label: shift.label
      };
    }
    const m = spanMetrics_(shift.start, shift.end, shift.breakMinutes);
    return {
      minutes: m.minutes, nightMinutes: m.nightMinutes,
      nightShift: shift.label === '宿直' || !!shift.nightDuty, source: 'manual', label: shift.label
    };
  }
  const w = weeklyFor_(user, day);
  if (!w) return none;
  if (w.duty === DUTY_ONLY) {
    return { minutes: 0, nightMinutes: 0, nightShift: true, source: 'weekly', label: DUTY_ONLY };
  }
  const start = Date.parse(day + 'T' + w.start + ':00+09:00');
  const end = Date.parse((w.overnight ? nextDay_(day) : day) + 'T' + w.end + ':00+09:00');
  const m = spanMetrics_(start, end, w.breakMinutes);
  return {
    minutes: m.minutes, nightMinutes: m.nightMinutes,
    nightShift: w.duty === '宿直' || !!w.nightDuty, source: 'weekly', label: w.duty === '宿直' ? '宿直' : '基本'
  };
}

/** その日の予定の時刻（開始・終了・休憩）。時刻のある予定が無ければ null。 */
function planSpan_(rows, user, day) {
  if (!user) return null;
  const shift = findShift_(rows, user.id, day);
  if (shift) {
    if (timeless_(shift.label) || !Number.isFinite(shift.start) || !(shift.end > shift.start)) return null;
    return { start: shift.start, end: shift.end, breakMinutes: Number(shift.breakMinutes) || 0,
      duty: (shift.label === '宿直' || shift.nightDuty) ? '宿直' : '通常' };
  }
  const w = weeklyFor_(user, day);
  if (!w || w.duty === DUTY_ONLY) return null;
  const start = Date.parse(day + 'T' + w.start + ':00+09:00');
  const end = Date.parse((w.overnight ? nextDay_(day) : day) + 'T' + w.end + ':00+09:00');
  if (!(end > start)) return null;
  return { start: start, end: end, breakMinutes: Number(w.breakMinutes) || 0,
    duty: (w.duty === '宿直' || w.nightDuty) ? '宿直' : '通常' };
}
function planStart_(rows, user, day) {
  const sp = planSpan_(rows, user, day);
  return sp ? sp.start : null;
}

function validAttendance_(record) {
  if (!Number.isFinite(record.start)) throw Error('出勤時刻が不正です。');
  if (record.end != null && (!Number.isFinite(record.end) || record.end <= record.start)) {
    throw Error('退勤は出勤より後の時刻にしてください。');
  }
  if ((record.end || Date.now()) - record.start > 48 * 3600000) {
    throw Error('48時間を超える勤務です。日時を確認してください。');
  }
  let edge = record.start;
  const breaks = record.breaks || [];
  breaks.forEach(function (b, i) {
    if (!Number.isFinite(b.start) || b.start < edge || b.start > (record.end == null ? Infinity : record.end)) {
      throw Error('休憩が勤務時間の外にあるか、重複しています。');
    }
    if (b.end == null) {
      if (record.end != null || i !== breaks.length - 1) throw Error('休憩終了の時刻が必要です。');
      edge = Infinity;
    } else {
      // 休憩開始と終了が同時刻（連打）は0分の休憩として受け入れます。
      if (!Number.isFinite(b.end) || b.end < b.start || b.end > (record.end == null ? Infinity : record.end)) {
        throw Error('休憩の時刻が不正です。');
      }
      edge = b.end;
    }
  });
}

function attendanceOverlap_(rows, record) {
  const conflict = rows.some(function (x) {
    return x.type === 'attendance' && x.active !== false && x.id !== record.id && x.userId === record.userId &&
      x.start < (record.end == null ? Infinity : record.end) &&
      (x.end == null ? Infinity : x.end) > record.start;
  });
  if (conflict) throw Error('同じ職員の勤務時間が重複しています。');
}

function unitFor_(rows, userId) {
  const user = rows.find(function (x) { return x.type === 'user' && x.id === userId; });
  const settings = rows.find(function (x) { return x.id === 'settings'; });
  return (user && user.unit) || (settings && settings.unit) || 1;
}

/**
 * その月の集計。日ごとに「打刻があれば打刻、無ければ予定」で数えます。
 * 未来の予定は入れないので、集計は今日までです（過ぎた月は月末まで）。
 */
function summary_(rows, userId, month) {
  const unit = unitFor_(rows, userId);
  const user = rows.find(function (x) { return x.type === 'user' && x.id === userId; });
  const records = rows.filter(function (x) {
    return x.type === 'attendance' && x.active !== false && x.userId === userId && x.day.startsWith(month);
  });
  const open = records.filter(function (x) { return x.end == null; }).length;

  const punched = {};
  records.forEach(function (r) {
    if (r.end == null) return;
    (punched[r.day] = punched[r.day] || []).push(r);
  });

  const all = monthDays_(month);
  const today = jst_(Date.now());
  const until = all[all.length - 1] <= today ? all[all.length - 1] : today;

  let minutes = 0, night = 0, days = 0, nightShifts = 0, punchedMinutes = 0, plannedMinutes = 0, punchedDays = 0;
  let travelDays = 0;   // 交通費を数える日（勤務した日＋宿直だけの日）
  all.forEach(function (day) {
    if (day > until) return;
    const list = punched[day];
    if (list && list.length) {
      let dayMinutes = 0, dayNight = 0, duty = false;
      list.forEach(function (r) {
        const m = metrics_(r, unit, planStart_(rows, user, day));
        dayMinutes += m.minutes;
        dayNight += m.nightMinutes;
        if (r.duty === '宿直') duty = true;
      });
      minutes += dayMinutes;
      night += dayNight;
      punchedMinutes += dayMinutes;
      if (dayMinutes > 0) { days++; punchedDays++; }
      if (dayMinutes > 0 || duty) travelDays++;
      if (duty) nightShifts++;
      return;
    }
    const plan = planFor_(rows, user, day);
    minutes += plan.minutes;
    night += plan.nightMinutes;
    plannedMinutes += plan.minutes;
    if (plan.minutes > 0) days++;
    if (plan.minutes > 0 || plan.nightShift) travelDays++;
    if (plan.nightShift) nightShifts++;
  });

  return {
    minutes: minutes, nightMinutes: night, unit: unit, days: days, open: open,
    nightShifts: nightShifts, punchedMinutes: punchedMinutes, plannedMinutes: plannedMinutes,
    punchedDays: punchedDays, travelDays: travelDays, until: until
  };
}

function closed_(rows, userId, day) {
  return rows.some(function (r) {
    return r.type === 'payroll' && r.userId === userId && r.month === day.slice(0, 7) && r.status === 'final';
  });
}
function ensureOpen_(rows, userId, day) {
  if (closed_(rows, userId, day)) {
    throw Error('給与確定済みの月です。給与を下書きに戻してから変更してください。');
  }
}

/* ============================================================
 * 唯一の業務API（権限と対象はすべてサーバーで検証します）
 * ========================================================== */
function api(token, action, payload) {
  const p = payload || {};

  if (action === 'load') {
    const store = openStore_();
    return loadPayload_(store.rows, auth_(token, store.rows), month_(p.month));
  }

  if (action === 'history') {
    const store = openStore_();
    const user = auth_(token, store.rows);
    const record = store.find(text_(p.id, 100));
    if (!record) throw Error('記録が見つかりません。');
    if (user.role !== 'admin' && record.userId !== user.id) throw Error('閲覧できません。');
    return { entries: historyFor_(record.id, HISTORY_PAGE), limit: HISTORY_PAGE };
  }

  // 税額表（月額表）。画面の所得税の自動計算で使います。
  if (action === 'taxTable') {
    const store = openStore_();
    auth_(token, store.rows);
    return { rows: payTaxRows_() };
  }

  // 勤怠管理表・給与計算のブックを作ってドライブへ保存します（時間がかかるので鍵の外で動かします）。
  if (action === 'payrollBooks') {
    const store = openStore_();
    const user = auth_(token, store.rows);
    if (user.role !== 'admin') throw Error('管理者のみ操作できます。');
    return createPayrollBooks(String(p.ym || p.month || '').slice(0, 7));
  }

  // 給与・分析の画面に出す金額（ドライブへ保存する給与計算と同じ計算）。
  if (action === 'payrollPreview') {
    const store = openStore_();
    const user = auth_(token, store.rows);
    if (user.role !== 'admin') throw Error('管理者のみ操作できます。');
    return payrollPreview_(String(p.ym || p.month || '').slice(0, 7), p.sums);
  }

  // 有給休暇申請書（Word）を作ります。読むだけなので鍵の外で動かします。
  if (action === 'leaveDoc') {
    const store = openStore_();
    const user = auth_(token, store.rows);
    return leaveDoc_(store, user, p);
  }

  // 勤務形態一覧表（Excel）の配分設定と作成（管理者のみ）
  if (action === 'kinmuConfig') {
    const store = openStore_();
    const user = auth_(token, store.rows);
    if (user.role !== 'admin') throw Error('管理者のみ操作できます。');
    const r = store.find('kinmuConfig');
    const u = store.find('kinmuUsage');
    return { staff: (r && r.staff) || {}, usage: (u && u.years) || {} };
  }
  if (action === 'kinmuConfigSave') {
    return locked_(function () {
      const store = openStore_();
      const user = auth_(token, store.rows);
      if (user.role !== 'admin') throw Error('管理者のみ操作できます。');
      kinmuConfigSave_(store, user, p);
      store.flush();
      return { ok: true };
    });
  }
  // 前年度の利用者数：GHAIから数える／保存する（管理者のみ）
  if (action === 'kinmuUsage') {
    const store = openStore_();
    const user = auth_(token, store.rows);
    if (user.role !== 'admin') throw Error('管理者のみ操作できます。');
    return kinmuUsageCalc_(p.fy);
  }
  if (action === 'kinmuUsageSave') {
    return locked_(function () {
      const store = openStore_();
      const user = auth_(token, store.rows);
      if (user.role !== 'admin') throw Error('管理者のみ操作できます。');
      kinmuUsageSave_(store, user, p);
      store.flush();
      return { ok: true };
    });
  }
  if (action === 'kinmuBook') {
    const store = openStore_();
    const user = auth_(token, store.rows);
    if (user.role !== 'admin') throw Error('管理者のみ操作できます。');
    return kinmuBook_(p);
  }

  const handler = HANDLERS_[action];
  if (!handler) throw Error('操作が見つかりません。');

  return locked_(function () {
    const store = openStore_();
    const user = auth_(token, store.rows);
    if (handler.adminOnly && user.role !== 'admin') throw Error('管理者のみ操作できます。');

    const result = handler.run(store, user, p) || {};
    store.flush();
    result.ok = true;
    // 保存のたびにクライアントが読み直さずに済むよう、更新後の一覧をそのまま返します。
    if (p.month && !result.skipReload) result.data = loadPayload_(store.rows, user, month_(p.month));
    return result;
  });
}

/** その月の前後6日（月の外）かどうか。週ごとの集計で月をまたぐ週に使います。 */
function edgeDay_(month, day) {
  if (!day || String(day).slice(0, 7) === month) return false;
  const y = Number(month.slice(0, 4)), m = Number(month.slice(5, 7));
  const from = Utilities.formatDate(new Date(Date.UTC(y, m - 1, 1) - 6 * 86400000), 'UTC', 'yyyy-MM-dd');
  const to = Utilities.formatDate(new Date(Date.UTC(y, m, 0) + 6 * 86400000), 'UTC', 'yyyy-MM-dd');
  return day >= from && day <= to;
}

function loadPayload_(rows, user, month) {
  const admin = user.role === 'admin';
  const settings = rows.find(function (x) { return x.id === 'settings'; }) || {};
  const me = rows.find(function (x) { return x.type === 'user' && x.id === user.id; }) || user;
  const mine = function (x) { return x.userId === me.id; };

  // 職員には「シフト表に出す職員」だけを見せます（自分は非表示設定でも必ず入れます）。
  const visible = {};
  rows.forEach(function (x) {
    if (x.type !== 'user') return;
    if (x.id === me.id || (x.active !== false && !x.hidden)) visible[x.id] = true;
  });

  return {
    month: month,
    now: Date.now(),
    user: { id: me.id, name: me.name, role: me.role, email: me.email || '' },
    // 職員には事業所名と計算単位だけを渡します（設定の更新履歴は管理者のみ）。
    settings: admin
      ? withoutHistory_(settings)
      : { company: settings.company, facility: settings.facility, unit: settings.unit },
    unit: me.unit || settings.unit || 1,
    // 職員へは氏名と勤務予定だけを渡します（給与・ログインIDなどは含めません）。
    users: admin
      ? rows.filter(function (x) { return x.type === 'user'; }).map(cleanUser_)
      : rows.filter(function (x) { return x.type === 'user' && visible[x.id]; }).map(function (x) {
          return {
            id: x.id, name: x.name, active: x.active !== false,
            unit: x.id === me.id ? me.unit : 0,
            weekly: x.weekly || null, weeklyPlans: x.weeklyPlans || null
          };
        }),
    templates: admin
      ? rows.filter(function (x) { return x.type === 'shiftTemplate' && x.active !== false; }).map(withoutHistory_)
      : [],
    attendance: rows
      .filter(function (x) {
        return x.type === 'attendance' && x.active !== false && (admin || mine(x)) &&
          (x.day.startsWith(month) || x.end == null);
      })
      .map(function (x) {
        const copy = withoutHistory_(x);    // 更新履歴は history アクションで個別に取得します
        delete copy.events;                 // 打刻の生ログは画面で使わないので送りません
        return copy;
      }),
    shifts: rows
      .filter(function (x) {
        return x.type === 'shift' && x.active !== false && x.day.startsWith(month) &&
          (admin || (x.confirmed && visible[x.userId]));
      })
      .map(withoutHistory_),
    // 管理者だけ：分析の「週ごとの時間」で、月をまたぐ週の前後6日ぶんも数えられるように渡します。
    edgeShifts: admin ? rows.filter(function (x) {
        return x.type === 'shift' && x.active !== false && edgeDay_(month, x.day);
      }).map(withoutHistory_) : [],
    edgeAttendance: admin ? rows.filter(function (x) {
        return x.type === 'attendance' && x.active !== false && x.end != null && edgeDay_(month, x.day);
      }).map(function (x) { const c = withoutHistory_(x); delete c.events; return c; }) : [],
    requests: rows
      .filter(function (x) { return x.type === 'request' && x.day.startsWith(month) && (admin || mine(x)); })
      .map(withoutHistory_),
    // 管理者だけ：月に関係なく「申請中」のものを全部渡します（有給申請の確認画面で使います）
    // 申請中のものは月に関係なく渡します（管理者は全員ぶん、職員は自分のぶん）
    pendingRequests: rows
      .filter(function (x) { return x.type === 'request' && x.status === '申請中' && (admin || mine(x)); })
      .map(withoutHistory_),
    // 承認済みの有休（3か月前から先のぶん）。承認したあとも申請書を出せるように渡します
    approvedLeave: (function () {
      const from = Utilities.formatDate(new Date(Date.now() - 92 * 864e5), 'Asia/Tokyo', 'yyyy-MM-dd');
      const out = rows.filter(function (x) {
        return x.type === 'request' && x.status === '承認' && x.kind === '有休希望' && String(x.day) >= from && (admin || mine(x));
      }).map(withoutHistory_);
      // シフト表に直接入れた有休（申請のないもの）も出します。理由はあとから入力できます
      const has = {};
      out.forEach(function (r) { has[r.userId + '|' + r.day] = true; });
      rows.forEach(function (x) {
        if (!x || x.type !== 'shift' || x.active === false || (x.label !== '有休' && x.label !== HALF_LEAVE)) return;
        if (String(x.day) < from || !(admin || mine(x)) || has[x.userId + '|' + x.day]) return;
        const half = x.label === HALF_LEAVE || Number(x.leaveDays) === 0.5;
        out.push({ id: 'shift:' + x.id, manual: true, type: 'request', userId: x.userId, day: String(x.day),
          kind: LEAVE_KIND_, status: '承認', days: half ? 0.5 : 1, half: half ? (x.leaveHalf || '') : '', reason: '', note: '' });
      });
      return out;
    })(),
    // 有給申請の締切。24日までは翌月ぶん、25日からは翌々月ぶんを申請できます。
    leaveOpen: (function () {
      const t = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
      return { today: t, month: leaveOpenMonth_(t), lastMonth: leaveLastMonth_(t), deadlineDay: LEAVE_DEADLINE_DAY_ };
    })(),
    payroll: admin
      ? rows.filter(function (x) { return x.type === 'payroll' && x.month === month; }).map(withoutHistory_)
      : [],
    // 有休・代休の残日数。職員には自分の分だけ渡します。
    leave: (function () {
      const asOf = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
      const all = leaveSummary_(rows, asOf);
      if (admin) return all;
      const only = {};
      if (all[me.id]) only[me.id] = all[me.id];
      return only;
    })()
  };
}

/* ============================================================
 * 各操作
 * ========================================================== */
const HANDLERS_ = {
  punch:               { run: punch_ },
  myEmailSave:         { run: myEmailSave_ },
  request:             { run: requestSave_ },
  cancelRequest:       { run: requestCancel_ },
  changeOwnKey:        { run: changeOwnKey_ },
  userSave:            { run: userSave_,           adminOnly: true },
  shiftTemplateSave:   { run: shiftTemplateSave_,  adminOnly: true },
  shiftTemplateDelete: { run: shiftTemplateDelete_, adminOnly: true },
  shiftApply:          { run: shiftApply_,         adminOnly: true },
  shiftDelete:         { run: shiftDelete_,        adminOnly: true },
  shiftSave:           { run: shiftSave_,          adminOnly: true },
  settings:            { run: settingsSave_,       adminOnly: true },
  weeklySave:          { run: weeklySave_,         adminOnly: true },
  attendanceSave:      { run: attendanceSave_,     adminOnly: true },
  attendanceDelete:    { run: attendanceDelete_,   adminOnly: true },
  attendanceAsPlan:    { run: attendanceAsPlan_,   adminOnly: true },
  attendanceAsPlanMany:{ run: attendanceAsPlanMany_, adminOnly: true },
  reviewRequest:       { run: reviewRequest_,      adminOnly: true },
  leaveReasonSave:     { run: leaveReasonSave_,    adminOnly: true },
  resetKey:            { run: resetUserKey_,       adminOnly: true },
  loginIdSave:         { run: loginIdSave_,        adminOnly: true },
  payrollSave:         { run: payrollSave_,        adminOnly: true },
  payrollReopen:       { run: payrollReopen_,      adminOnly: true }
};

/* ---------- 打刻 ---------- */
function punch_(store, user, p) {
  const rows = store.rows;
  if (PUNCH_KINDS.indexOf(p.kind) < 0) throw Error('打刻種別が不正です。');
  const requestId = text_(p.requestId, 100);
  if (!requestId) throw Error('操作IDが必要です。');

  // 通信のやり直しで二重に打刻されないようにします。
  const duplicated = rows.some(function (x) {
    return x.type === 'attendance' && x.active !== false && x.userId === user.id &&
      (x.events || []).some(function (e) { return e.requestId === requestId; });
  });
  if (duplicated) return {};

  const now = Date.now();
  const before = rows.find(function (x) {
    return x.type === 'attendance' && x.active !== false && x.userId === user.id && x.end == null;
  });
  let record = before ? JSON.parse(JSON.stringify(before)) : null;

  if (p.kind === 'in') {
    if (record) throw Error('すでに出勤しています。');
    record = {
      id: uuid_('att'), type: 'attendance', userId: user.id, day: jst_(now),
      start: now, end: null, breaks: [], events: [], duty: '通常'
    };
  } else {
    if (!record) throw Error('先に出勤を打刻してください。');
    record.breaks = (record.breaks || []).map(function (b) {
      return { start: b.start, end: b.end == null ? null : b.end };
    });
    record.events = record.events || [];
    const last = record.breaks[record.breaks.length - 1];
    const onBreak = !!last && last.end == null;
    if (p.kind === 'breakIn') {
      if (onBreak) throw Error('すでに休憩中です。');
      record.breaks.push({ start: now, end: null });
    }
    if (p.kind === 'breakOut') {
      if (!onBreak) throw Error('休憩開始の打刻がありません。');
      last.end = now;
    }
    if (p.kind === 'out') {
      if (onBreak) throw Error('先に休憩終了を打刻してください。');
      record.end = now;
    }
  }

  ensureOpen_(rows, user.id, record.day);
  validAttendance_(record);
  attendanceOverlap_(rows, record);
  record.events.push({ kind: p.kind, at: now, requestId: requestId });
  auditPut_(store, user, '打刻', record, before || null);
  return {};
}

/* ---------- 自分のメールアドレス（打刻忘れのお知らせの送り先） ---------- */
function myEmailSave_(store, user, p) {
  const email = String(p.email || '').trim();
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) throw Error('メールアドレスの形が正しくありません。');
  if (email.length > 200) throw Error('メールアドレスが長すぎます。');
  const before = store.rows.find(function (x) { return x.type === 'user' && x.id === user.id; });
  if (!before) throw Error('職員が見つかりません。');
  auditPut_(store, user, 'メール登録', Object.assign({}, before, { email: email }), before);
  return {};
}

/* ---------- シフト申請 ---------- */
/**
 * 有給申請。毎月24日までなら翌月ぶんを申請できます（25日からは翌々月ぶん）。
 * 半休は 0.5 日、1日は 1 として数えます。
 */
function requestSave_(store, user, p) {
  const rows = store.rows;
  const day = day_(p.day);
  const picked = leaveParseDays_(p.days);
  const days = picked.days;
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const open = leaveOpenMonth_(today);

  if (p.id) throw Error('申請した内容は直せません。取り消してから申請しなおしてください。');
  const lastOpen = leaveLastMonth_(today);
  if (day.slice(0, 7) < open || day.slice(0, 7) > lastOpen) {
    throw Error('いま申請できるのは ' + open.slice(0, 4) + '年' + Number(open.slice(5, 7)) + '月〜' +
      lastOpen.slice(0, 4) + '年' + Number(lastOpen.slice(5, 7)) + '月ぶんです。' +
      '（翌月ぶんは毎月' + LEAVE_DEADLINE_DAY_ + '日が締切です）');
  }

  const duplicated = rows.some(function (x) {
    return x.type === 'request' && x.userId === user.id && x.day === day && x.status === '申請中';
  });
  if (duplicated) throw Error('同じ日の申請があります。取り消してから申請しなおしてください。');

  const booked = rows.some(function (x) {
    return x.type === 'shift' && x.active !== false && x.userId === user.id && x.day === day;
  });
  if (booked) throw Error('その日はすでにシフトが入っています。管理者に相談してください。');

  const mine = leaveSummary_(rows, today)[user.id] || { selectable: 0, hireDate: '' };
  if (!mine.hireDate) throw Error('入社日が未登録のため申請できません。管理者に連絡してください。');
  if (days > mine.selectable) {
    throw Error('申請できる有休の残りは ' + mine.selectable + ' 日です（申請中のぶんを除いた日数）。');
  }

  const reason = String(p.reason || '');
  if (reason && LEAVE_REASONS_.indexOf(reason) < 0) throw Error('理由の選び方が不正です。');
  if (reason === 'その他' && !String(p.reasonOther || '').trim()) throw Error('「その他」の理由を書いてください。');

  auditPut_(store, user, '有給申請', {
    id: uuid_('req'), type: 'request', userId: user.id,
    day: day, kind: LEAVE_KIND_, days: days, half: picked.half, start: null, end: null,
    note: text_(p.note || ''), status: '申請中',
    // 有給休暇申請書に書く内容
    reason: reason, reasonOther: reason === 'その他' ? text_(p.reasonOther || '', 100) : '',
    contact: text_(p.contact || '', 100), handover: text_(p.handover || '', 100),
    appliedOn: today
  }, null);
  leaveNotify_(rows, user, { day: day, days: days, half: picked.half, reason: reason,
    reasonOther: p.reasonOther || '', note: p.note || '' });
  return {};
}

/** 取り消しも毎月24日までです（管理者はいつでも取り消せます）。 */
/** 有休のシフトを消した・別の区分や別の日に変えたときは、その日の承認済みの有給申請も「取消」にします（有休の残りが戻ります）。 */
function leaveCancelApprovedFor_(store, user, userId, day) {
  store.rows.filter(function (x) {
    return x && x.type === 'request' && x.kind === LEAVE_KIND_ && x.status === '承認' && x.active !== false &&
      String(x.userId) === String(userId) && String(x.day) === String(day);
  }).forEach(function (r) {
    auditPut_(store, user, '申請取消（シフト表の有休を変更）',
      Object.assign({}, r, { status: '取消', reply: (r.reply ? r.reply + ' ／ ' : '') + 'シフト表の有休を消したため取消' }), r);
  });
}

function requestCancel_(store, user, p) {
  const admin = user.role === 'admin';
  const before = store.rows.find(function (x) {
    return x.id === p.id && x.type === 'request' && (admin || x.userId === user.id);
  });
  if (!before || !(before.status === '申請中' || (admin && before.status === '承認' && before.kind === LEAVE_KIND_))) throw Error('取り消せません。');
  expect_(before, p.version);
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  if (!admin && String(before.day).slice(0, 7) < leaveOpenMonth_(today)) {
    throw Error('取り消しの期限（毎月' + LEAVE_DEADLINE_DAY_ + '日）を過ぎています。管理者に相談してください。');
  }
  auditPut_(store, user, '申請取消', Object.assign({}, before, { status: '取消' }), before);
  // 承認済みの有休を取り消したときは、承認で入れたシフト表の有休も消します（有休の残りが戻ります）。
  if (before.status === '承認') {
    store.rows.filter(function (x) {
      return x.type === 'shift' && x.active !== false && x.label === '有休' &&
        String(x.userId) === String(before.userId) && String(x.day) === String(before.day);
    }).forEach(function (s) {
      auditPut_(store, user, 'シフト削除（有給申請の取消）', Object.assign({}, s, { active: false }), s);
    });
  }
  return {};
}

/** 承認・却下。承認のときは、そのままシフト表に有休を入れることもできます。 */
/** 承認済みの有休に理由を入れます。シフト表に直接入れた有休（id が shift:〜）は、承認済みの申請として記録します。 */
function leaveReasonSave_(store, user, p) {
  const rows = store.rows;
  const reason = String(p.reason || '');
  if (LEAVE_REASONS_.indexOf(reason) < 0) throw Error('理由を選んでください。');
  const other = reason === 'その他' ? text_(p.reasonOther || '', 100) : '';
  if (reason === 'その他' && !String(other).trim()) throw Error('「その他」の理由を書いてください。');
  const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const id = String(p.id || '');
  if (id.indexOf('shift:') === 0) {
    const sh = rows.find(function (x) { return x.type === 'shift' && x.active !== false && x.id === id.slice(6); });
    if (!sh || (sh.label !== '有休' && sh.label !== HALF_LEAVE)) throw Error('シフト表の有休が見つかりません。画面を更新してください。');
    const ex = rows.find(function (x) {
      return x.type === 'request' && x.kind === LEAVE_KIND_ && x.status === '承認' && x.active !== false && x.userId === sh.userId && x.day === sh.day;
    });
    if (ex) {
      auditPut_(store, user, '有休の理由登録', Object.assign({}, ex, { reason: reason, reasonOther: other }), ex);
      return {};
    }
    const half = sh.label === HALF_LEAVE || Number(sh.leaveDays) === 0.5;
    auditPut_(store, user, '有休の理由登録', {
      id: uuid_('req'), type: 'request', userId: sh.userId, day: sh.day, kind: LEAVE_KIND_,
      days: half ? 0.5 : 1, half: half ? (sh.leaveHalf || '') : '', start: null, end: null,
      note: '', status: '承認', reason: reason, reasonOther: other, contact: '', handover: '',
      appliedOn: today, reviewedOn: today, fromShift: true
    }, null);
    return {};
  }
  const before = rows.find(function (x) { return x.type === 'request' && x.id === id; });
  if (!before || before.status !== '承認') throw Error('承認済みの申請が見つかりません。画面を更新してください。');
  auditPut_(store, user, '有休の理由登録', Object.assign({}, before, { reason: reason, reasonOther: other }), before);
  return {};
}

function reviewRequest_(store, user, p) {
  const rows = store.rows;
  const before = rows.find(function (x) { return x.type === 'request' && x.id === p.id; });
  if (!before || before.status !== '申請中') throw Error('申請は処理済みです。');
  expect_(before, p.version);
  if (['承認', '却下'].indexOf(p.status) < 0) throw Error('状態が不正です。');

  let note = '';
  if (p.status === '承認' && before.kind === LEAVE_KIND_ && p.addShift) {
    const booked = rows.some(function (x) {
      return x.type === 'shift' && x.active !== false &&
        x.userId === before.userId && x.day === before.day;
    });
    if (booked) {
      note = 'その日はすでにシフトがあるので、有休は入れていません。シフト表で直してください。';
    } else {
      auditPut_(store, user, 'シフト更新', {
        id: uuid_('shift'), type: 'shift', userId: before.userId, day: before.day,
        start: null, end: null, breakMinutes: 0, label: '有休',
        leaveDays: (Number(before.days) === 0.5) ? 0.5 : 1,
        leaveHalf: before.half || '',
        nightDuty: false, substitute: false, confirmed: true, active: true,
        note: '有給申請の承認'
      }, null);
      note = 'シフト表に有休を入れました。';
    }
  }

  auditPut_(store, user, '申請審査',
    Object.assign({}, before, { status: p.status, reply: text_(p.reply || ''),
      reviewedOn: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd') }), before);
  return { note: note };
}

/* ---------- ログインキー ---------- */
function changeOwnKey_(store, user, p) {
  const currentKey = text_(p.currentKey, 128);
  const newKey = text_(p.newKey, 128);
  if (user.keyHash !== hash_(currentKey)) throw Error('現在のパスワードが違います。');
  if (newKey.length < 4) throw Error('新しいパスワードは4文字以上で入力してください。');
  if (newKey === currentKey) throw Error('現在とは異なるパスワードを指定してください。');

  auditPut_(store, user, 'パスワード変更',
    Object.assign({}, user, { keyHash: hash_(newKey), authVersion: (user.authVersion || 0) + 1 }), user);
  if (user.id === 'user-admin') PropertiesService.getScriptProperties().deleteProperty('INITIAL_ADMIN_KEY');
  return { skipReload: true };   // このあとクライアントは再ログインします
}

/* ---------- 職員・アカウント ---------- */

/**
 * 管理者が職員のパスワードを付け直します。
 * いまのパスワードは元に戻せない形（ハッシュ）で保存しているため、見ることはできません。
 * 忘れた職員には、ここで新しいパスワードを決めて伝えてください。
 */
function resetUserKey_(store, user, p) {
  const before = store.rows.find(function (x) { return x.id === p.id && x.type === 'user'; });
  if (!before) throw Error('職員が見つかりません。');
  expect_(before, p.version);

  const typed = (typeof p.password === 'string') ? p.password.trim() : '';
  if (typed && typed.length < 4) throw Error('パスワードは4文字以上で入力してください。');
  const key = typed || easyKey_();

  auditPut_(store, user, 'パスワード再設定',
    Object.assign({}, before, {
      keyHash: hash_(key), authVersion: (before.authVersion || 0) + 1
    }), before);
  return { login: before.login, name: before.name, key: key };
}

/** 口で伝えやすい10文字のパスワードを作ります（見まちがえやすい文字は使いません）。 */
function easyKey_() {
  const chars = 'abcdefghijkmnpqrstuvwxyz23456789';
  const raw = secret_();
  let s = '';
  for (let i = 0; i < 10; i++) s += chars.charAt(parseInt(raw.substr(i * 2, 2), 16) % chars.length);
  return s;
}

function userSave_(store, user, p) {
  const rows = store.rows;
  const before = p.id ? rows.find(function (x) { return x.id === p.id && x.type === 'user'; }) : null;
  if (p.id && !before) throw Error('職員が見つかりません。');
  expect_(before, p.version);

  const loginId = loginCheck_(rows, p.login, p.id);
  const name = text_(p.name, 80);
  if (!name) throw Error('氏名を入力してください。');
  if (['staff', 'admin'].indexOf(p.role) < 0 || ['hourly', 'monthly', 'executive'].indexOf(p.payType) < 0) {
    throw Error('権限または給与形態の設定が不正です。');
  }
  if (before && before.id === user.id && (p.role !== 'admin' || !p.active)) {
    throw Error('自分の管理者権限は解除できません。');
  }
  if ([0, 1, 5, 15].indexOf(Number(p.unit)) < 0) throw Error('打刻単位が不正です。');

  // パスワードは管理者だけが設定・変更できます。
  const password = typeof p.password === 'string' ? p.password.trim() : '';
  // 管理者が配る初期パスワードは短くても通します（本人が変えるときは8文字以上）。
  if (password && password.length < 4) throw Error('パスワードは4文字以上で入力してください。');
  const generated = (!password && (!before || p.resetKey)) ? secret_() : null;
  const key = password || generated;
  const authChanged = !!key || (before && (before.active !== !!p.active || before.role !== p.role));
  const record = {
    id: before ? before.id : uuid_('user'), type: 'user', name: name, login: loginId,
    role: p.role, active: !!p.active, payType: p.payType,
    rate: number_(p.rate, 0, 100000),
    monthly: number_(p.monthly, 0, 100000000),
    nightAllowance: number_(p.nightAllowance, 0, 1000000),
    travel: number_(p.travel, 0, 100000),
    travelUnit: p.travelUnit === 'daily' ? 'daily' : 'monthly',
    travelCap: number_(p.travelCap, 0, 1000000),
    taxTable: ['ko', 'otsu', 'none'].indexOf(p.taxTable) >= 0 ? p.taxTable : 'ko',
    dependents: number_(p.dependents, 0, 20),
    standardMonthly: number_(p.standardMonthly, 0, 2000000),
    residentTaxJune: number_(p.residentTaxJune, 0, 1000000),
    residentTaxMonthly: number_(p.residentTaxMonthly, 0, 1000000),
    birthday: /^\d{4}-\d{2}-\d{2}$/.test(String(p.birthday || '')) ? String(p.birthday) : '',
    careInsured: !!p.careInsured,
    hireDate: /^\d{4}-\d{2}-\d{2}$/.test(String(p.hireDate || '')) ? String(p.hireDate) : '',
    leaveAdjust: number_(p.leaveAdjust === undefined || p.leaveAdjust === '' ? 0 : p.leaveAdjust, -999, 999),
    compOffAdjust: number_(p.compOffAdjust === undefined || p.compOffAdjust === '' ? 0 : p.compOffAdjust, -999, 999),
    jobTitle: text_(p.jobTitle || '', 20),
    license: text_(p.license || '', 30),
    employmentType: p.employmentType === 'part' ? 'part' : 'regular',
    socialOverride: ['auto', 'yes', 'no'].indexOf(p.socialOverride) >= 0 ? p.socialOverride : 'auto',
    employmentOverride: ['auto', 'yes', 'no'].indexOf(p.employmentOverride) >= 0 ? p.employmentOverride : 'auto',
    employmentInsured: p.employmentInsured !== false,
    unit: Number(p.unit),
    hidden: !!p.hidden,                       // シフト表に出さない職員（管理者は切り替えて見られます）
    weekly: before ? (before.weekly || null) : null,          // 旧形式（読み取り用に残します）
    weeklyPlans: before ? (before.weeklyPlans || null) : null, // 基本シフトは専用の画面から変更します
    email: p.email !== undefined ? (function (e) {
      e = String(e || '').trim();
      if (e && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) throw Error('メールアドレスの形が正しくありません。');
      return e;
    })(p.email) : (before ? (before.email || '') : ''),     // 打刻忘れのお知らせの送り先（本人が登録・管理者も直せます）
    authVersion: (before ? before.authVersion : 0) + (authChanged ? 1 : 0),
    keyHash: key ? hash_(key) : before.keyHash
  };
  auditPut_(store, user, '職員設定', record, before);
  return { login: loginId, key: generated };
}

/* ---------- 曜日別の基本シフト ---------- */
function weeklySave_(store, user, p) {
  const before = store.rows.find(function (x) { return x.id === p.userId && x.type === 'user'; });
  if (!before) throw Error('職員が見つかりません。');
  expect_(before, p.version);
  if (!Array.isArray(p.weekly) || p.weekly.length !== 7) throw Error('曜日の設定が不正です。');

  const weekly = p.weekly.map(function (w, dow) {
    if (!w || !w.on) return null;
    // 「宿直のみ」は時間を持ちません（勤務0時間・宿直手当だけ）。
    if (w.duty === DUTY_ONLY) {
      return { start: null, end: null, overnight: false, breakMinutes: 0, duty: DUTY_ONLY };
    }
    const startTime = time_(w.start);
    const endTime = time_(w.end);
    const overnight = !!w.overnight;
    const breakMinutes = number_(w.breakMinutes, 0, 1440);
    const start = Date.parse('2000-01-01T' + startTime + ':00+09:00');
    const end = Date.parse((overnight ? '2000-01-02' : '2000-01-01') + 'T' + endTime + ':00+09:00');
    const span = (end - start) / 60000;
    if (span <= 0) throw Error(WEEK_LABELS[dow] + '曜日：終了が開始以前です。翌日にまたぐ場合は「翌日終了」を選んでください。');
    if (span > 2880) throw Error(WEEK_LABELS[dow] + '曜日：勤務が長すぎます。');
    if (breakMinutes >= span) throw Error(WEEK_LABELS[dow] + '曜日：休憩が勤務時間以上になっています。');
    return {
      start: startTime, end: endTime, overnight: overnight,
      breakMinutes: breakMinutes, duty: w.duty === '宿直' ? '宿直' : '通常'
    };
  });

  // 適用開始日。既定は設定した当日です。過ぎた日を選べないようにして、
  // 一度作ったシフト表と給与が後から変わらないようにしています。
  // 今月の1日までさかのぼれます（給与を確定した月は変えられません）。
  const todayJst = jst_(Date.now());
  const from = day_(p.from || todayJst);
  const monthStart = todayJst.slice(0, 8) + '01';
  if (from < monthStart) {
    throw Error('適用開始日は今月1日以降にしてください。先月以前のシフト表と給与は変えられません。');
  }
  if (from < todayJst && closed_(store.rows, p.userId, from)) {
    throw Error('この月の給与は確定済みです。給与を下書きに戻してから変更してください。');
  }
  const previous = Array.isArray(before.weeklyPlans) ? before.weeklyPlans.slice()
    : (Array.isArray(before.weekly) ? [{ from: '2000-01-01', week: before.weekly }] : []);
  const plans = previous
    .filter(function (x) { return x && x.from && x.from !== from; })
    .concat([{ from: from, week: weekly }])
    .sort(function (a, b) { return a.from < b.from ? -1 : 1; });

  const record = Object.assign({}, before, { weeklyPlans: plans });
  delete record.weekly;                     // 旧形式は weeklyPlans へ移しました
  auditPut_(store, user, '基本シフト設定', record, before);
  return { from: from };
}

/* ---------- 事業所設定 ---------- */
/** 有給申請の通知先（設定画面で入力）。カンマ・読点・改行区切りで5件まで。形がおかしいものがあれば止めます。 */
function notifyEmails_(value) {
  const list = String(value || '').split(/[,、，;\s]+/).map(function (x) { return x.trim(); }).filter(function (x) { return x; });
  if (list.length > 5) throw Error('通知先メールは5件までにしてください。');
  list.forEach(function (x) {
    if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x)) throw Error('通知先メールの形が正しくありません：' + x);
  });
  return list.join(',');
}

function settingsSave_(store, user, p) {
  const before = store.rows.find(function (x) { return x.id === 'settings'; });
  expect_(before, p.version);
  if (UNITS.indexOf(Number(p.unit)) < 0) throw Error('計算単位が不正です。');
  const tpl = {};
  ['regular', 'part'].forEach(function (t) {
    tpl[t + 'Social'] = p[t + 'Social'] === 'no' ? 'no' : 'yes';
    tpl[t + 'Employment'] = p[t + 'Employment'] === 'no' ? 'no' : 'yes';
    tpl[t + 'PayType'] = ['hourly', 'monthly', 'executive'].indexOf(p[t + 'PayType']) >= 0 ? p[t + 'PayType'] : 'hourly';
    tpl[t + 'Rate'] = number_(p[t + 'Rate'], 0, 100000);
    tpl[t + 'Monthly'] = number_(p[t + 'Monthly'], 0, 100000000);
    tpl[t + 'NightAllowance'] = number_(p[t + 'NightAllowance'], 0, 1000000);
    tpl[t + 'Travel'] = number_(p[t + 'Travel'], 0, 100000);
  });
  auditPut_(store, user, '設定更新', Object.assign({
    id: 'settings', type: 'settings',
    company: text_(p.company, 100), facility: text_(p.facility, 100), unit: Number(p.unit),
    notifyEmail: notifyEmails_(p.notifyEmail),
    remindOn: p.remindOn === 'no' ? 'no' : 'yes',
    remindInMin: Math.round(number_(p.remindInMin == null || p.remindInMin === '' ? 15 : p.remindInMin, 5, 240)),
    remindAdminMin: Math.round(number_(p.remindAdminMin == null || p.remindAdminMin === '' ? 30 : p.remindAdminMin, 5, 480)),
    remindOutMin: Math.round(number_(p.remindOutMin == null || p.remindOutMin === '' ? 30 : p.remindOutMin, 5, 480)),
    healthRate: number_(p.healthRate, 0, 30) || 10.55,
    careRate: number_(p.careRate, 0, 10) || 1.62,
    pensionRate: number_(p.pensionRate, 0, 30) || 18.3,
    employmentRate: number_(p.employmentRate, 0, 5) || 0.5,
    pensionCap: number_(p.pensionCap, 0, 5000000) || 650000,
    ratesCheckedYm: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM')
  }, tpl), before);
  return {};
}

/* ---------- 勤務テンプレート ---------- */
function shiftTemplateSave_(store, user, p) {
  const before = p.id
    ? store.rows.find(function (x) { return x.id === p.id && x.type === 'shiftTemplate'; })
    : null;
  if (p.id && !before) throw Error('勤務テンプレートが見つかりません。');
  expect_(before, p.version);

  const name = text_(p.name, 40);
  const label = text_(p.label, 20);
  const code = text_(p.code || '', 2);
  if (!name || LABELS.indexOf(label) < 0) throw Error('テンプレート名と勤務区分を確認してください。');

  const off = timeless_(label);
  const startTime = off ? null : time_(p.startTime);
  const endTime = off ? null : time_(p.endTime);
  const overnight = off ? false : !!p.overnight;
  const breakMinutes = off ? 0 : number_(p.breakMinutes, 0, 1440);
  if (!off && !overnight && endTime <= startTime) {
    throw Error('終了が開始以前の場合は「終了は翌日」を選んでください。');
  }
  if (!off) {
    const duration = (Date.parse('2000-01-' + (overnight ? '02' : '01') + 'T' + endTime + ':00+09:00')
      - Date.parse('2000-01-01T' + startTime + ':00+09:00')) / 60000;
    if (duration <= 0 || duration > 2880 || breakMinutes >= duration) {
      throw Error('勤務時間または休憩時間を確認してください。');
    }
  }

  auditPut_(store, user, '勤務テンプレート設定', {
    id: before ? before.id : uuid_('tpl'), type: 'shiftTemplate', name: name, label: label, code: code,
    startTime: startTime, endTime: endTime, overnight: overnight, breakMinutes: breakMinutes,
    confirmed: !!p.confirmed, nightDuty: !!p.nightDuty, color: text_(p.color || '', 20), active: true
  }, before);
  return {};
}

function shiftTemplateDelete_(store, user, p) {
  const before = store.rows.find(function (x) {
    return x.id === p.id && x.type === 'shiftTemplate' && x.active !== false;
  });
  if (!before) throw Error('勤務テンプレートが見つかりません。');
  expect_(before, p.version);
  auditPut_(store, user, '勤務テンプレート削除', Object.assign({}, before, { active: false }), before);
  return {};
}

/* ---------- シフト ---------- */
function overlap_(a, b) {
  return a.start != null && b.start != null && a.start < b.end && a.end > b.start;
}
function findShift_(rows, userId, day) {
  return rows.find(function (x) {
    return x.type === 'shift' && x.active !== false && x.userId === userId && x.day === day;
  });
}

function shiftApply_(store, user, p) {
  const rows = store.rows;
  let template;
  if (p.copyFrom) {
    // 登録済みのシフトを複製します（時間・区分・休憩・宿直・確定・半休の前後をそのまま写します）。
    const src = store.find(p.copyFrom);
    if (!src || src.type !== 'shift' || src.active === false) throw Error('複製元のシフトが見つかりません。');
    const srcOff = timeless_(src.label) || !(Number(src.start) > 0) || !(Number(src.end) > Number(src.start));
    template = {
      copy: true, name: 'コピー（' + src.day + '）', label: src.label,
      startTime: srcOff ? '' : jst_(src.start, 'HH:mm'),
      endTime: srcOff ? '' : jst_(src.end, 'HH:mm'),
      overnight: srcOff ? false : jst_(src.end) !== jst_(src.start),
      breakMinutes: srcOff ? 0 : (Number(src.breakMinutes) || 0),
      nightDuty: !!src.nightDuty, confirmed: !!src.confirmed,
      leaveDays: src.leaveDays, leaveHalf: src.leaveHalf || ''
    };
    if (!srcOff && timeless_(src.label) === false && !template.startTime) throw Error('複製元の時間が読めません。');
  } else if (p.copyPlan) {
    // 曜日別の基本シフト（手で登録していない日）を複製します。
    const cp = p.copyPlan || {};
    const label = String(cp.label || '');
    if (LABELS.indexOf(label) < 0) throw Error('複製する勤務区分が不正です。');
    const timed = !timeless_(label);
    const hm = /^\d{2}:\d{2}$/;
    if (timed && (!hm.test(String(cp.startTime)) || !hm.test(String(cp.endTime)))) throw Error('複製する時間が読めません。');
    template = {
      copy: true, name: 'コピー（基本シフト）', label: label,
      startTime: timed ? String(cp.startTime) : '', endTime: timed ? String(cp.endTime) : '',
      overnight: timed && !!cp.overnight, breakMinutes: timed ? number_(cp.breakMinutes, 0, 1440) : 0,
      nightDuty: !!cp.nightDuty, confirmed: true, leaveDays: 1, leaveHalf: ''
    };
  } else {
    template = store.find(p.templateId);
    if (!template || template.type !== 'shiftTemplate' || template.active === false) {
      throw Error('勤務テンプレートが見つかりません。');
    }
  }
  const cells = Array.isArray(p.cells) ? p.cells : [];
  if (!cells.length) throw Error('登録するセルがありません。');
  if (cells.length > SHIFT_BULK_LIMIT) throw Error('一度に登録できるシフトは' + SHIFT_BULK_LIMIT + '件までです。');

  const off = timeless_(template.label) || (template.copy && !template.startTime);
  const seen = new Set();
  const planned = cells.map(function (cell) {
    const userId = text_(cell.userId, 100);
    const day = day_(cell.day);
    const key = userId + '|' + day;
    if (seen.has(key)) throw Error('同じセルが重複しています。');
    seen.add(key);
    if (!rows.some(function (x) { return x.type === 'user' && x.id === userId && x.active !== false; })) {
      throw Error('利用中の職員が見つかりません。');
    }
    const before = findShift_(rows, userId, day);
    return {
      before: before || null,
      record: {
        id: before ? before.id : uuid_('shift'), type: 'shift', userId: userId, day: day,
        start: off ? null : stamp_(day + 'T' + template.startTime),
        end: off ? null : stamp_((template.overnight ? nextDay_(day) : day) + 'T' + template.endTime),
        breakMinutes: off ? 0 : template.breakMinutes, label: template.label,
        leaveDays: (template.label === HALF_LEAVE || (template.label === '有休' && Number(template.leaveDays) === 0.5)) ? 0.5 : 1,
        leaveHalf: template.copy ? (template.leaveHalf || '') : (template.label === HALF_LEAVE ? 'am' : ''),
        nightDuty: !!template.nightDuty,
        confirmed: !!template.confirmed, active: true, note: template.copy ? template.name : 'テンプレート：' + template.name
      }
    };
  });

  const replacing = new Set(planned.filter(function (x) { return x.before; }).map(function (x) { return x.before.id; }));
  const others = rows.filter(function (x) {
    return x.type === 'shift' && x.active !== false && !replacing.has(x.id);
  });
  planned.forEach(function (item) {
    const r = item.record;
    const conflict = others.some(function (s) {
      return s.userId === r.userId && (s.day === r.day || overlap_(s, r));
    });
    if (conflict) throw Error(r.day + ' のシフトが重複します。');
    others.push(r);
  });

  planned.forEach(function (item) {
    if (item.before && item.before.label === '有休' && item.record.label !== '有休') leaveCancelApprovedFor_(store, user, item.record.userId, item.record.day);
    auditPut_(store, user, template.copy ? 'シフトを複製' : 'テンプレートでシフト登録', item.record, item.before);
  });
  return { count: planned.length };
}

function shiftDelete_(store, user, p) {
  const rows = store.rows;
  const cells = Array.isArray(p.cells) ? p.cells : [];
  if (!cells.length) throw Error('削除するセルがありません。');
  if (cells.length > SHIFT_BULK_LIMIT) throw Error('一度に削除できるシフトは' + SHIFT_BULK_LIMIT + '件までです。');

  // 打刻も一緒に消すときだけ理由を必須にします（消しゴムでうっかり消さないため）。
  const withPunch = !!p.withPunch;
  const reason = text_(p.reason || '');
  if (withPunch && !reason) throw Error('打刻を削除するときは理由を入力してください。');

  let count = 0;
  let offCount = 0;
  let punchCount = 0;
  cells.forEach(function (cell) {
    const userId = text_(cell.userId, 100);
    const day = day_(cell.day);
    const before = findShift_(rows, userId, day);
    const person = rows.find(function (x) { return x.type === 'user' && x.id === userId; });
    const base = weeklyFor_(person, day);

    if (base) {
      // 曜日の基本シフトがある日は、消すだけだと予定が残ります。
      // 「休み」を1日ぶん入れて、その日だけ基本シフトを打ち消します。
      if (!before || OFF_LABELS.indexOf(before.label) < 0) {
        const record = {
          id: before ? before.id : uuid_('shift'), type: 'shift', userId: userId, day: day,
          start: null, end: null, breakMinutes: 0, label: '休み',
          confirmed: true, active: true, note: before ? (before.note || '') : ''
        };
        auditPut_(store, user, '休みに変更（基本シフトを打ち消し）', record, before || null);
        offCount++;
      }
    } else if (before) {
      if (before.label === '有休') leaveCancelApprovedFor_(store, user, userId, day);
      auditPut_(store, user, 'シフト削除', Object.assign({}, before, { active: false }), before);
      count++;
    }

    if (!withPunch) return;
    rows.filter(function (x) {
      return x.type === 'attendance' && x.active !== false && x.userId === userId && x.day === day;
    }).forEach(function (record) {
      ensureOpen_(rows, userId, day);
      auditPut_(store, user, '打刻削除', Object.assign({}, record, { active: false }), record, reason);
      punchCount++;
    });
  });
  return { count: count, offCount: offCount, punchCount: punchCount };
}

function shiftSave_(store, user, p) {
  const rows = store.rows;
  const before = p.id ? rows.find(function (x) { return x.id === p.id && x.type === 'shift'; }) : null;
  if (p.id && !before) throw Error('シフトが見つかりません。');
  expect_(before, p.version);

  if (p.delete) {
    if (!before) throw Error('削除するシフトがありません。');
    if (before.label === '有休') leaveCancelApprovedFor_(store, user, before.userId, before.day);
    auditPut_(store, user, 'シフト削除', Object.assign({}, before, { active: false }), before);
    return { count: 1 };
  }

  const day = day_(p.day);
  if (!rows.some(function (x) { return x.type === 'user' && x.id === p.userId; })) throw Error('職員が見つかりません。');
  if (LABELS.indexOf(p.label) < 0) throw Error('勤務区分が不正です。');
  if (before && before.label === '有休' && (p.label !== '有休' || day !== before.day)) leaveCancelApprovedFor_(store, user, before.userId, before.day);

  const off = timeless_(p.label);
  const start = off ? null : stamp_(p.start);
  const end = off ? null : stamp_(p.end);
  const breakMinutes = off ? 0 : number_(p.breakMinutes, 0, 1440);
  if (!off && (jst_(start) !== day || end <= start || end - start > 48 * 3600000 ||
      breakMinutes * 60000 >= end - start)) {
    throw Error('勤務時間を確認してください。開始日は勤務日と同じにしてください。');
  }

  const record = {
    id: before ? before.id : uuid_('shift'), type: 'shift', userId: p.userId, day: day,
    start: start, end: end, breakMinutes: breakMinutes, label: p.label,
    leaveDays: (p.label === '有休') ? leaveParseDays_(p.leaveDays).days : (p.label === HALF_LEAVE ? 0.5 : 1),
    leaveHalf: (p.label === '有休') ? leaveParseDays_(p.leaveDays).half
      : (p.label === HALF_LEAVE ? (leaveParseDays_(p.leaveDays).half || 'am') : ''),
    nightDuty: !!p.nightDuty,
    substitute: false, // 振替出勤・代休はやめました
    confirmed: !!p.confirmed, active: true, note: text_(p.note || '')
  };
  const conflict = rows.some(function (x) {
    return x.type === 'shift' && x.active !== false && x.id !== record.id && x.userId === record.userId &&
      (x.day === record.day || overlap_(x, record));
  });
  if (conflict) throw Error('同じ日、または時間が重なるシフトがあります。既存のシフトを編集してください。');

  auditPut_(store, user, 'シフト更新', record, before);
  return {};
}

/* ---------- 勤怠 ---------- */
function attendanceSave_(store, user, p) {
  const rows = store.rows;
  const before = p.id
    ? rows.find(function (x) { return x.type === 'attendance' && x.active !== false && x.id === p.id; })
    : null;
  if (p.id && !before) throw Error('勤怠が見つかりません。');
  expect_(before, p.version);

  const reason = text_(p.reason || '');
  if (!reason) throw Error('修正理由を入力してください。');

  const userId = before ? before.userId : p.userId;
  if (!rows.some(function (x) { return x.type === 'user' && x.id === userId; })) throw Error('職員が見つかりません。');
  if (!Array.isArray(p.breaks) || p.breaks.length > BREAK_LIMIT) {
    throw Error('休憩は' + BREAK_LIMIT + '回以内で指定してください。');
  }

  const start = stamp_(p.start);
  const record = Object.assign({}, before || {}, {
    id: before ? before.id : uuid_('att'), type: 'attendance', userId: userId,
    day: jst_(start), start: start, end: p.end ? stamp_(p.end) : null,
    breaks: p.breaks.map(function (b) { return { start: stamp_(b.start), end: b.end ? stamp_(b.end) : null }; }),
    duty: p.duty === '宿直' ? '宿直' : '通常',
    events: before ? (before.events || []) : []
  });

  ensureOpen_(rows, userId, record.day);
  if (before) ensureOpen_(rows, userId, before.day);
  validAttendance_(record);
  attendanceOverlap_(rows, record);
  auditPut_(store, user, '勤怠修正', record, before, reason);
  return {};
}

/**
 * 「予定どおり」：打刻忘れの日を、その日の予定の時刻で埋めます（管理者だけ）。
 *  ・打刻が何も無い日 → 予定の開始〜終了で勤怠を作ります（休憩は予定の休憩分）。
 *  ・出勤だけあって退勤が無い日 → 退勤を予定の終了時刻で入れます。
 */
function attendanceAsPlan_(store, user, p) {
  const rows = store.rows;
  const day = day_(p.day);
  const person = rows.find(function (x) { return x.type === 'user' && x.id === p.userId; });
  if (!person) throw Error('職員が見つかりません。');
  const sp = planSpan_(rows, person, day);
  if (!sp) throw Error(day + ' は時刻の入った予定がありません。「＋ 勤怠を追加」から時刻を入れてください。');
  ensureOpen_(rows, person.id, day);

  const same = rows.filter(function (x) {
    return x.type === 'attendance' && x.active !== false && x.userId === person.id && x.day === day;
  });
  const open = same.find(function (x) { return x.end == null; });
  let before = null, record;
  if (open) {
    before = open;
    expect_(before, p.version);
    const last = (open.breaks || [])[(open.breaks || []).length - 1];
    if (!(sp.end > open.start)) throw Error('予定の終了時刻が出勤より前です。「修正」から時刻を入れてください。');
    record = Object.assign({}, open, {
      end: sp.end,
      breaks: (open.breaks || []).map(function (b) {
        return { start: b.start, end: b.end == null ? Math.min(sp.end, Math.max(b.start, sp.end)) : b.end };
      }),
      events: open.events || []
    });
    if (last && last.end == null) record.breaks[record.breaks.length - 1].end = last.start;   // 休憩終了の押し忘れは0分扱い
  } else {
    if (same.length) throw Error('この日はもう打刻があります。直すときは「修正」を使ってください。');
    record = {
      id: uuid_('att'), type: 'attendance', userId: person.id, day: day,
      start: sp.start, end: sp.end, breaks: [], events: [], duty: sp.duty,
      planBreak: sp.breakMinutes, asPlan: true
    };
  }
  validAttendance_(record);
  attendanceOverlap_(rows, record);
  auditPut_(store, user, '勤怠修正', record, before,
    open ? '退勤の打刻忘れ（予定どおりで入力）' : '打刻忘れ（予定どおりで入力）');
  return {};
}

/** 「予定どおり」をまとめて（管理者だけ）。p.items = [{userId, day, version}]。できなかった日は理由を返します。 */
function attendanceAsPlanMany_(store, user, p) {
  const items = Array.isArray(p.items) ? p.items.slice(0, 200) : [];
  if (!items.length) throw Error('日が選ばれていません。');
  let done = 0;
  const failed = [];
  items.forEach(function (it) {
    try {
      attendanceAsPlan_(store, user, { userId: it.userId, day: it.day, version: it.version });
      done++;
    } catch (e) {
      failed.push({ userId: it.userId, day: it.day, message: e.message });
    }
  });
  return { done: done, failed: failed };
}

/**
 * 打刻の削除。管理者だけが行えます。記録は消さずに active:false にするので、
 * 更新履歴からいつ・誰が・なぜ消したのかを後から確認できます。
 */
function attendanceDelete_(store, user, p) {
  const rows = store.rows;
  const before = rows.find(function (x) { return x.type === 'attendance' && x.id === p.id; });
  if (!before) throw Error('打刻が見つかりません。');
  if (before.active === false) throw Error('この打刻はすでに削除されています。');
  expect_(before, p.version);
  const reason = text_(p.reason || '');
  if (!reason) throw Error('削除理由を入力してください。');
  ensureOpen_(rows, before.userId, before.day);
  auditPut_(store, user, '打刻削除', Object.assign({}, before, { active: false }), before, reason);
  return { count: 1 };
}

/* ---------- 給与 ---------- */
function payrollSave_(store, user, p) {
  const rows = store.rows;
  const month = month_(p.month);
  const person = rows.find(function (x) { return x.type === 'user' && x.id === p.userId; });
  if (!person) throw Error('職員が見つかりません。');

  const id = 'pay-' + p.userId + '-' + month;
  const before = rows.find(function (x) { return x.id === id; });
  expect_(before, p.version);
  if (before && before.status === 'final') throw Error('確定済みです。先に下書きへ戻してください。');

  const sum = summary_(rows, p.userId, month);
  if (sum.open) throw Error('退勤が未打刻の勤務があります。先に勤怠を修正してください。');

  const adjustments = {};
  PAY_FIELDS.forEach(function (key) { adjustments[key] = number_(p[key], 0, 100000000); });

  const basic = person.payType === 'hourly' ? Math.round(sum.minutes / 60 * person.rate) : person.monthly;
  const nightAllowance = sum.nightShifts * person.nightAllowance;
  const gross = basic + nightAllowance + adjustments.overtime + adjustments.nightPremium +
    adjustments.holidayPremium + adjustments.otherPay + adjustments.travel;
  const deductions = adjustments.health + adjustments.pension + adjustments.employment +
    adjustments.incomeTax + adjustments.residentTax + adjustments.otherDeduction;
  // 所得税の根拠：課税対象の支給（交通費を除く）から社会保険料を引いた金額を残します。
  const taxablePay = basic + nightAllowance + adjustments.overtime + adjustments.nightPremium +
    adjustments.holidayPremium + adjustments.otherPay;
  const taxBase = Math.max(0, taxablePay - adjustments.health - adjustments.pension - adjustments.employment);

  if (p.final && !p.reviewed) throw Error('割増賃金・控除の確認にチェックを入れてください。');
  if (deductions > gross) throw Error('控除が総支給額を超えています。');

  const settings = rows.find(function (x) { return x.id === 'settings'; }) || {};
  const record = Object.assign({
    id: id, type: 'payroll', userId: person.id, name: person.name,
    company: settings.company, facility: settings.facility, month: month,
    summary: sum, calculationUnit: sum.unit, payType: person.payType,
    rate: person.rate, monthly: person.monthly, basic: basic, nightAllowance: nightAllowance,
    taxTable: person.taxTable || 'ko', dependents: person.dependents || 0, taxBase: taxBase,
    employmentType: person.employmentType || 'regular',
    socialInsured: String(p.socialOn) === '1', employmentOn: String(p.employmentOn) === '1'
  }, adjustments, {
    gross: gross, deductions: deductions, net: gross - deductions,
    note: text_(p.note || ''), status: p.final ? 'final' : 'draft',
    source: {
      attendance: rows.filter(function (x) {
        return x.type === 'attendance' && x.active !== false && x.userId === person.id && x.day.startsWith(month);
      }).map(function (x) { return { id: x.id, version: x.version }; }),
      shifts: rows.filter(function (x) {
        return x.type === 'shift' && x.active !== false && x.userId === person.id && x.day.startsWith(month);
      }).map(function (x) { return { id: x.id, version: x.version }; }),
      userVersion: person.version || 0,
      until: sum.until
    },
    savedAt: Date.now()
  });

  auditPut_(store, user, '給与保存', record, before);
  return {};
}

function payrollReopen_(store, user, p) {
  const before = store.rows.find(function (x) { return x.type === 'payroll' && x.id === p.id; });
  if (!before) throw Error('給与明細が見つかりません。');
  expect_(before, p.version);
  const reason = text_(p.reason || '');
  if (!reason) throw Error('解除理由を入力してください。');
  auditPut_(store, user, '給与確定解除', Object.assign({}, before, { status: 'draft' }), before, reason);
  return {};
}

/* ===== 給与明細（勤怠管理表＋給与計算）=====================================
   ・シフト管理アプリの「シフト（手入力）＋曜日の基本シフト」から勤務時間を出します
   ・給与の出し方（基本額・宿直手当・社会保険・所得税・交通費）はシフト管理アプリと同じです
   ・勤怠管理表は 勤怠管理\<年>年\ へ、給与計算は 給与\ へ保存します           */

var PAY_SHIFT_DB_ID_ = '1aHapBbwqMULSkxtDbWIlkXHP-DtU6ZeSP0Jyc4R_B4I';
var PAY_TPL_ATT_ = '_ひな型_勤怠管理表.xlsx';
var PAY_TPL_SAL_ = '_ひな型_給与計算.xlsx';
var PAY_WEEK_ = ['日', '月', '火', '水', '木', '金', '土'];
var PAY_DUTY_ONLY_ = '宿直のみ';

/* ---------- シフト管理アプリのデータ ---------- */

function payRows_() {
  var sheet = SpreadsheetApp.openById(PAY_SHIFT_DB_ID_).getSheetByName('Records');
  if (!sheet) throw new Error('シフト管理アプリの Records シートが見つかりません。');
  var rows = [];
  sheet.getDataRange().getValues().forEach(function (row) {
    for (var i = 0; i < row.length; i++) {
      var text = String(row[i] == null ? '' : row[i]).trim();
      if (text.charAt(0) === '{' && text.indexOf('"type"') >= 0) {
        try { rows.push(JSON.parse(text)); } catch (e) {}
        break;
      }
    }
  });
  return rows;
}

function payStaff_(rows) {
  return rows.filter(function (r) { return r && r.type === 'user' && r.active !== false; });
}

function paySettings_(rows) {
  return rows.find(function (r) { return r && r.id === 'settings'; }) || {};
}

/* ---------- 日付まわり ---------- */

function payMonthDays_(ym) {
  var parts = String(ym).split('-');
  var count = new Date(Date.UTC(Number(parts[0]), Number(parts[1]), 0)).getUTCDate();
  var list = [];
  for (var d = 1; d <= count; d++) list.push(ym + '-' + String(d).padStart(2, '0'));
  return list;
}

function payDow_(day) { return new Date(day + 'T00:00:00Z').getUTCDay(); }

function payNextDay_(day) {
  var t = Date.parse(day + 'T00:00:00Z') + 86400000;
  return new Date(t).toISOString().slice(0, 10);
}

/** 1899-12-30 からの日数（Excelの日付シリアル値） */
function payDateSerial_(day) {
  return Math.round((Date.parse(day + 'T00:00:00Z') - Date.parse('1899-12-30T00:00:00Z')) / 86400000);
}

function payTimeText_(ms) {
  return Utilities.formatDate(new Date(ms), 'Asia/Tokyo', 'HH:mm');
}

/** 1日を1とした時刻（Excelの時刻） */
function payTimeFraction_(text) {
  var m = String(text || '').match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return null;
  return (Number(m[1]) * 60 + Number(m[2])) / 1440;
}

/** 22時〜翌5時にあたる分数 */
function payNightMinutes_(start, end) {
  if (!(end > start)) return 0;
  var dayMs = 86400000, jst = 9 * 3600000, minutes = 0;
  var base = Math.floor((start + jst) / dayMs) * dayMs - jst;
  for (var d = base - dayMs; d <= end + dayMs; d += dayMs) {
    var lo = Math.max(start, d + 22 * 3600000);
    var hi = Math.min(end, d + 29 * 3600000);
    if (hi > lo) minutes += (hi - lo) / 60000;
  }
  return minutes;
}

/* ---------- その日の予定（手入力シフト → 曜日の基本シフト） ---------- */

function payWeekFor_(user, day) {
  var week = null;
  var plans = Array.isArray(user.weeklyPlans) ? user.weeklyPlans : null;
  if (plans && plans.length) {
    var chosen = null;
    plans.forEach(function (p) {
      if (p && p.from && String(p.from) <= day && (!chosen || String(p.from) > String(chosen.from))) chosen = p;
    });
    week = chosen ? chosen.week : null;
  } else if (Array.isArray(user.weekly)) {
    week = user.weekly;
  }
  if (!week) return null;
  var w = week[payDow_(day)];
  if (!w) return null;
  if (w.duty === PAY_DUTY_ONLY_) return w;
  return (w.start && w.end) ? w : null;
}

function payPlanFor_(rows, user, day) {
  var none = { start: '', end: '', breakMinutes: 0, minutes: 0, nightMinutes: 0, nightShift: false, label: '', off: true };

  var shifts = rows.filter(function (s) {
    return s && s.type === 'shift' && s.active !== false
      && String(s.userId) === String(user.id) && String(s.day) === day;
  });
  if (shifts.length) {
    var s = shifts[shifts.length - 1];
    var label = String(s.label || '');
    if (label === PAY_DUTY_ONLY_ || label === '休み' || label === '有休' || label === '代休' || label === '欠勤') {
      return { start: '', end: '', breakMinutes: 0, minutes: 0, nightMinutes: 0,
        nightShift: label === PAY_DUTY_ONLY_ || !!s.nightDuty, label: label, off: true,
        leave: label === '有休' ? ((Number(s.leaveDays) === 0.5) ? 0.5 : 1) : 0 };
    }
    if (!(Number(s.start) > 0) || !(Number(s.end) > Number(s.start))) {
      return { start: '', end: '', breakMinutes: 0, minutes: 0, nightMinutes: 0, nightShift: !!s.nightDuty, label: label, off: true,
        leave: label === HALF_LEAVE ? 0.5 : 0 };
    }
    var br = Number(s.breakMinutes) || 0;
    return {
      start: payTimeText_(s.start), end: payTimeText_(s.end), breakMinutes: br,
      minutes: Math.max(0, (s.end - s.start) / 60000 - br),
      nightMinutes: payNightMinutes_(s.start, s.end),
      nightShift: label === '宿直' || !!s.nightDuty, label: label || 'シフト', off: false,
      leave: label === HALF_LEAVE ? 0.5 : 0
    };
  }

  var w = payWeekFor_(user, day);
  if (!w) return none;
  if (w.duty === PAY_DUTY_ONLY_) {
    return { start: '', end: '', breakMinutes: 0, minutes: 0, nightMinutes: 0, nightShift: true, label: PAY_DUTY_ONLY_, off: true };
  }
  var st = Date.parse(day + 'T' + w.start + ':00+09:00');
  var en = Date.parse((w.overnight ? payNextDay_(day) : day) + 'T' + w.end + ':00+09:00');
  if (!(en > st)) return none;
  var bm = Number(w.breakMinutes) || 0;
  return {
    start: w.start, end: w.end, breakMinutes: bm,
    minutes: Math.max(0, (en - st) / 60000 - bm),
    nightMinutes: payNightMinutes_(st, en),
    nightShift: w.duty === '宿直' || !!w.nightDuty,
    label: w.duty === '宿直' ? '宿直' : '基本シフト', off: false
  };
}

/** その月ぶんの集計 */
function payMonthSummary_(rows, user, ym) {
  var out = { days: [], minutes: 0, nightMinutes: 0, overtime: 0, workDays: 0, travelDays: 0,
    nightShifts: 0, holidayMinutes: 0, holidayNight: 0, holidayDays: 0, paidLeave: 0, compOff: 0,
    absent: 0, scheduledDays: 0 };
  payMonthDays_(ym).forEach(function (day) {
    var p = payPlanFor_(rows, user, day);
    p.day = day;
    p.dow = payDow_(day);
    p.hours = p.minutes / 60;
    p.overtime = Math.max(0, p.hours - 8);
    out.days.push(p);
    out.minutes += p.minutes;
    out.nightMinutes += p.nightMinutes;
    out.overtime += p.overtime;
    if (p.minutes > 0) out.workDays++;
    if (p.minutes > 0 || p.nightShift) out.travelDays++;   // 交通費を数える日（宿直だけの日も含む）
    if (p.nightShift) out.nightShifts++;
    if (p.leave) out.paidLeave += p.leave; // 有休は1日、半休・有休の半日は0.5日
    if (p.label === '欠勤') out.absent++;
    // 所定日数＝曜日別の基本シフトで出勤予定の日（欠勤の日割りに使います）
    var bw = payWeekFor_(user, day);
    if (bw && bw.duty !== PAY_DUTY_ONLY_) out.scheduledDays++;
    if (p.dow === 0 || p.dow === 6) {
      out.holidayMinutes += p.minutes;
      out.holidayNight += p.nightMinutes;
      if (p.minutes > 0) out.holidayDays++;
    }
  });
  return out;
}

/* ---------- 保険料・税 ---------- */

function payRates_(settings) {
  var val = function (key, fallback) {
    var v = Number(settings[key]);
    return (isFinite(v) && v > 0) ? v : fallback;
  };
  return {
    health: val('healthRate', 10.55), care: val('careRate', 1.62),
    pension: val('pensionRate', 18.3), employment: val('employmentRate', 0.5),
    cap: val('pensionCap', 650000)
  };
}

function payYen_(value) {
  var v = Number(value) || 0;
  var f = v - Math.floor(v);
  return f <= 0.5 ? Math.floor(v) : Math.ceil(v);
}
function payHalfYen_(total) { return payYen_((Number(total) || 0) / 2); }

function payMonthIndex_(y, m) { return y * 12 + (m - 1); }

/** 年齢 n に達する月（誕生日の前日に達するものとして扱います） */
function payReachMonth_(birthday, n) {
  var b = String(birthday || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!b) return null;
  var d = new Date(Date.UTC(Number(b[1]) + n, Number(b[2]) - 1, Number(b[3])));
  d = new Date(d.getTime() - 86400000);
  return payMonthIndex_(d.getUTCFullYear(), d.getUTCMonth() + 1);
}

function payInsured_(user, kind, settings) {
  var over = kind === 'social' ? user.socialOverride : user.employmentOverride;
  if (over === 'yes') return true;
  if (over === 'no') return false;
  if (!over && kind === 'employment' && user.employmentInsured === false) return false;
  var type = (user && user.employmentType === 'part') ? 'part' : 'regular';
  var key = type + (kind === 'social' ? 'Social' : 'Employment');
  var value = settings[key];
  if (value === undefined || value === '') value = (kind === 'social') ? (type === 'regular' ? 'yes' : 'no') : 'yes';
  return value !== 'no';
}

function payTaxSalaryDeduction_(a) {
  if (a <= 158333) return 54167;
  if (a <= 299999) return Math.ceil(a * 0.3 + 6667);
  if (a <= 549999) return Math.ceil(a * 0.2 + 36667);
  if (a <= 708330) return Math.ceil(a * 0.1 + 91667);
  return 162500;
}
function payTaxBasicDeduction_(a) {
  if (a <= 2120833) return 48334;
  if (a <= 2162499) return 40000;
  if (a <= 2204166) return 26667;
  if (a <= 2245833) return 13334;
  return 0;
}
function payTaxFromTaxable_(b) {
  if (b <= 162500) return b * 0.05105;
  if (b <= 275000) return b * 0.1021 - 8296;
  if (b <= 579166) return b * 0.2042 - 36374;
  if (b <= 750000) return b * 0.23483 - 54113;
  if (b <= 1500000) return b * 0.33693 - 130688;
  if (b <= 3333333) return b * 0.4084 - 237893;
  return b * 0.45945 - 408061;
}
function payIncomeTaxFormula_(a, table, dependents) {
  var A = Math.max(0, Math.floor(Number(a) || 0));
  var n = Math.max(0, Math.min(20, Math.floor(Number(dependents) || 0)));
  if (table === 'none') return { tax: 0, note: '自動計算しない設定です。金額は手で入れてください。' };
  if (table === 'otsu') {
    if (A < 105000) return { tax: Math.floor(A * 0.03063), note: '乙欄・3.063％' };
    return { tax: 0, note: '乙欄で105,000円以上のため自動計算できません。手で入れてください。' };
  }
  var b = A - payTaxSalaryDeduction_(A) - 31667 * n - payTaxBasicDeduction_(A);
  if (b <= 0) return { tax: 0, note: '甲欄・扶養' + n + '人' };
  var raw = payTaxFromTaxable_(b);
  return { tax: raw <= 0 ? 0 : Math.round(raw / 10) * 10, note: '甲欄・扶養' + n + '人' };
}

/** その月の給与の内訳 */
function payMoney_(user, sum, settings, ym, taxRows) {
  var rates = payRates_(settings);
  var hourly = user.payType === 'hourly';
  var basic = hourly ? Math.round(sum.minutes / 60 * (Number(user.rate) || 0)) : (Number(user.monthly) || 0);
  var nightAllowance = sum.nightShifts * (Number(user.nightAllowance) || 0);
  var gross = basic + nightAllowance;
  // 出勤が1日も無い月は交通費を付けません（月額固定の人も0円）
  // 交通費：勤務した日と宿直だけの日を「出勤日」として数えます。1出勤日あたりの人は月の上限（travelCap）まで。
  var travelDays = (sum.travelDays !== undefined) ? Math.max(sum.travelDays, sum.workDays || 0) : (sum.workDays || 0);
  var travel = 0;
  if (travelDays > 0) {
    if (user.travelUnit === 'daily') {
      travel = (Number(user.travel) || 0) * travelDays;
      var travelCap = Number(user.travelCap) || 0;
      if (travelCap > 0) travel = Math.min(travel, travelCap);
    } else {
      travel = Number(user.travel) || 0;
    }
  }

  var social = 0, notes = [];
  // 欠勤：月給の人だけ「月給 ÷ その月の所定日数 × 欠勤日数」を引きます（時給は勤務時間で自然に減ります。役員報酬は減らしません）。
  var absentCut = 0;
  if (!hourly && user.payType !== 'executive' && (sum.absent || 0) > 0) {
    var sched = (sum.scheduledDays || 0) > 0 ? sum.scheduledDays : ((sum.workDays || 0) + sum.absent);
    if (sched > 0) absentCut = Math.min(basic, Math.round(basic / sched * sum.absent));
    basic -= absentCut;
    gross -= absentCut;
    notes.push('欠勤' + sum.absent + '日：月給 ÷ 所定' + sched + '日 × ' + sum.absent + '日 ＝ ' + absentCut + '円を差し引き');
  }
  if (payInsured_(user, 'social', settings)) {
    var std = Math.max(0, Number(user.standardMonthly) || 0);
    if (std > 0) {
      var ym1 = String(ym).split('-');
      var cur = payMonthIndex_(Number(ym1[0]), Number(ym1[1]));
      var care40 = payReachMonth_(user.birthday, 40), care65 = payReachMonth_(user.birthday, 65);
      var careOn = (care40 === null) ? !!user.careInsured : (cur >= care40 && cur < care65);
      var pen70 = payReachMonth_(user.birthday, 70);
      var inPension = (pen70 === null) ? true : cur < pen70;
      var bd = String(user.birthday || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
      var inHealth = bd ? (cur < payMonthIndex_(Number(bd[1]) + 75, Number(bd[2]))) : true;
      if (inHealth) social += payHalfYen_(std * (rates.health + (careOn ? rates.care : 0)) / 100);
      if (inPension) social += payHalfYen_(Math.min(std, rates.cap) * rates.pension / 100);
    } else {
      notes.push('標準報酬月額が未登録のため健康保険・厚生年金は0円');
    }
  }
  if (payInsured_(user, 'employment', settings)) {
    social += payYen_((gross + travel) * rates.employment / 100);
  }

  var other = Number(user.residentTaxMonthly) || 0;
  var tax = payIncomeTax_(gross - social, user.taxTable || 'ko', user.dependents || 0, taxRows);
  if (tax.note) notes.push('所得税：' + tax.note);

  return {
    basic: basic, allowance: nightAllowance, gross: gross, travel: travel,
    absent: sum.absent || 0, absentCut: absentCut,
    social: social, tax: tax.tax, other: other,
    net: gross + travel - social - tax.tax - other,
    hourly: hourly, rate: Number(user.rate) || 0,
    payTypeLabel: hourly ? '時給制' : (user.payType === 'executive' ? '役員報酬' : '月給制'),
    note: notes.join(' ／ ')
  };
}

/* ---------- xlsx を組み立てる ---------- */

function payTemplate_(name) {
  var files = DriveApp.getFilesByName(name);
  if (!files.hasNext()) throw new Error('ひな型が見つかりません：' + name);
  return files.next();
}

function payUnzip_(file) {
  var blob = file.getBlob().setContentType('application/zip');
  var map = {};
  Utilities.unzip(blob).forEach(function (b) { map[b.getName()] = b.getDataAsString('UTF-8'); });
  return map;
}

function payZip_(map, fileName) {
  var blobs = Object.keys(map).map(function (path) {
    return Utilities.newBlob(map[path], 'application/xml', path);
  });
  return Utilities.zip(blobs, fileName)
    .setContentType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
}

function payEsc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/** シート名に使えない文字を置き換えます（31文字まで） */
function paySheetName_(name, used) {
  var base = String(name || '名無し').replace(/[\\\/\?\*\[\]:]/g, '･').slice(0, 28) || '名無し';
  var out = base, i = 2;
  while (used[out]) { out = base + i; i++; }
  used[out] = true;
  return out;
}

/** セルに値を入れます。isStr が true なら文字、false なら数値。空なら空欄。 */
function paySet_(xml, ref, value, isStr) {
  var re = new RegExp('<c r="' + ref + '"((?:\\s+[a-zA-Z:]+="[^"]*")*)\\s*(/>|>[\\s\\S]*?</c>)');
  var m = re.exec(xml);
  if (!m) return xml;
  var attrs = m[1].replace(/\s+t="[^"]*"/g, '');
  var body;
  if (value === null || value === undefined || value === '') {
    body = '<c r="' + ref + '"' + attrs + '/>';
  } else if (isStr) {
    body = '<c r="' + ref + '"' + attrs + ' t="inlineStr"><is><t xml:space="preserve">' + payEsc_(value) + '</t></is></c>';
  } else {
    body = '<c r="' + ref + '"' + attrs + '><v>' + value + '</v></c>';
  }
  return xml.slice(0, m.index) + body + xml.slice(m.index + m[0].length);
}

function payRound_(v, digits) {
  var p = Math.pow(10, digits || 2);
  return Math.round((Number(v) || 0) * p) / p;
}

/* ---------- 勤怠管理表 ---------- */

function payBuildAttendance_(people, ym) {
  var tpl = payUnzip_(payTemplate_(PAY_TPL_ATT_));
  var model = tpl['xl/worksheets/sheet1.xml'];
  var days = payMonthDays_(ym);
  var sheets = [], rels = [], cts = [], parts = {}, used = {};

  people.forEach(function (p, index) {
    var x = model;
    var s = p.sum;
    x = paySet_(x, 'A1', payDateSerial_(days[0]), false);
    x = paySet_(x, 'C3', p.user.login || '', true);
    x = paySet_(x, 'C4', p.user.name || '', true);
    x = paySet_(x, 'K3', s.workDays, false);
    x = paySet_(x, 'M3', s.workDays, false);
    x = paySet_(x, 'O3', 0, false);
    x = paySet_(x, 'Q3', 0, false);
    x = paySet_(x, 'S3', 0, false);
    x = paySet_(x, 'U3', s.holidayDays, false);
    x = paySet_(x, 'W3', s.paidLeave, false);
    x = paySet_(x, 'K5', payRound_(s.minutes / 60, 2), false);
    x = paySet_(x, 'M5', payRound_(s.overtime, 2), false);
    x = paySet_(x, 'O5', payRound_(s.nightMinutes / 60, 2), false);
    x = paySet_(x, 'Q5', payRound_(s.holidayMinutes / 60, 2), false);
    x = paySet_(x, 'S5', payRound_(s.holidayNight / 60, 2), false);

    for (var i = 0; i < 31; i++) {
      var row = 8 + i;
      var d = s.days[i];
      if (!d) {
        ['A', 'B', 'C', 'D', 'F', 'H', 'J', 'L', 'N', 'P', 'R', 'T'].forEach(function (col) {
          x = paySet_(x, col + row, '', false);
        });
        continue;
      }
      var holiday = (d.dow === 0 || d.dow === 6);
      x = paySet_(x, 'A' + row, Number(d.day.slice(5, 7)), false);
      x = paySet_(x, 'B' + row, Number(d.day.slice(8, 10)), false);
      x = paySet_(x, 'C' + row, PAY_WEEK_[d.dow], true);
      var stf = payTimeFraction_(d.start), enf = payTimeFraction_(d.end);
      x = paySet_(x, 'D' + row, stf === null ? '' : payRound_(stf, 8), false);
      x = paySet_(x, 'F' + row, enf === null ? '' : payRound_(enf, 8), false);
      x = paySet_(x, 'H' + row, d.breakMinutes ? payRound_(d.breakMinutes / 1440, 8) : '', false);
      x = paySet_(x, 'J' + row, d.minutes ? payRound_(d.minutes / 1440, 8) : '', false);
      x = paySet_(x, 'L' + row, (!holiday && d.overtime) ? payRound_(d.overtime, 2) : '', false);
      x = paySet_(x, 'N' + row, (!holiday && d.nightMinutes) ? payRound_(d.nightMinutes / 60, 2) : '', false);
      x = paySet_(x, 'P' + row, (holiday && d.minutes) ? payRound_(d.hours, 2) : '', false);
      x = paySet_(x, 'R' + row, (holiday && d.nightMinutes) ? payRound_(d.nightMinutes / 60, 2) : '', false);
      x = paySet_(x, 'T' + row, d.label || '', true);
    }

    var n = index + 1;
    var path = 'xl/worksheets/sheetP' + n + '.xml';
    parts[path] = x;
    sheets.push('<sheet name="' + payEsc_(paySheetName_(p.user.name, used)) + '" sheetId="' + n + '" r:id="rIdP' + n + '"/>');
    rels.push('<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/' + path + '" Id="rIdP' + n + '"/>');
    cts.push('<Override PartName="/' + path + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
  });

  return payFinish_(tpl, parts, sheets, rels, cts, [], ym + '_勤怠管理表.xlsx');
}

/** ひな型の L〜N 列（非表示）にある見本から、平日・土曜・日曜の書式番号を読みます（L＝平日・M＝土曜・N＝日曜）。 */
function paySalaryLooks_(xml) {
  function styleOf(ref) {
    var m = new RegExp('<c r="' + ref + '"[^>]*?\\ss="(\\d+)"').exec(xml);
    return m ? m[1] : null;
  }
  return {
    A: [styleOf('L6'), styleOf('M6'), styleOf('N6')],
    B: [styleOf('L7'), styleOf('M7'), styleOf('N7')],
    J: [styleOf('L8'), styleOf('M8'), styleOf('N8')]
  };
}

/** セルの書式番号（s="…"）だけを差し替えます。見本が無いときは何もしません。 */
function payStyle_(xml, ref, style) {
  if (style === null || style === undefined) return xml;
  var re = new RegExp('<c r="' + ref + '"((?:\\s+[a-zA-Z:]+="[^"]*")*)\\s*(/?>)');
  var m = re.exec(xml);
  if (!m) return xml;
  var attrs = m[1].replace(/\s+s="[^"]*"/, '') + ' s="' + style + '"';
  return xml.slice(0, m.index) + '<c r="' + ref + '"' + attrs + m[2] + xml.slice(m.index + m[0].length);
}

/** その日の曜日に合わせて、日付・曜日・区分の列を色分けします（土曜＝青・日曜＝赤）。 */
function payDayLook_(xml, row, looks, d) {
  var k = !d ? 0 : (d.dow === 6 ? 1 : (d.dow === 0 ? 2 : 0));
  ['A', 'B', 'J'].forEach(function (col) { xml = payStyle_(xml, col + row, looks[col][k]); });
  return xml;
}

/** 区分の列に出す文字（有休・半休・欠勤・宿直） */
function payDayMark_(d) {
  if (!d) return '';
  var marks = [];
  if (d.label === '有休') marks.push(Number(d.leave) === 0.5 ? '有休（0.5日）' : '有休');
  else if (d.label === HALF_LEAVE) marks.push('半休（有休0.5日）');
  else if (d.label === '欠勤') marks.push('欠勤');
  if (d.nightShift) marks.push(d.label === PAY_DUTY_ONLY_ ? '宿直のみ' : '宿直');
  return marks.join('・');
}

/* ---------- 給与計算 ---------- */

function payBuildSalary_(people, ym) {
  var tpl = payUnzip_(payTemplate_(PAY_TPL_SAL_));
  var model = tpl['xl/worksheets/sheet1.xml'];
  var days = payMonthDays_(ym);
  var year = Number(ym.slice(0, 4)), month = Number(ym.slice(5, 7));
  var title = year + '年' + month + '月';
  var looks = paySalaryLooks_(model);   // 土日の色分けの見本（ひな型の非表示の列）
  var sheets = [], rels = [], cts = [], parts = {}, used = {};

  people.forEach(function (p, index) {
    var x = model, s = p.sum, m = p.money;
    x = paySet_(x, 'A1', title + ' 給与・勤務集計表', true);
    x = paySet_(x, 'B2', p.user.name || '', true);
    x = paySet_(x, 'D2', title, true);
    x = paySet_(x, 'F2', m.payTypeLabel, true);
    x = paySet_(x, 'G2', m.hourly ? '時給' : (p.user.payType === 'executive' ? '役員報酬' : '月給'), true);
    x = paySet_(x, 'H2', m.hourly ? m.rate : (Number(p.user.monthly) || 0), false);
    x = paySet_(x, 'B3', 'シフト管理アプリの予定シフトから自動作成', true);

    for (var i = 0; i < 31; i++) {
      var row = 6 + i;
      var d = s.days[i];
      x = payDayLook_(x, row, looks, d);
      if (!m.hourly) x = paySet_(x, 'I' + row, '', false);   // 月給・役員報酬の人は日額を出しません
      if (!d) {
        ['A', 'B', 'C', 'D', 'E', 'J'].forEach(function (col) { x = paySet_(x, col + row, '', false); });
        continue;
      }
      x = paySet_(x, 'J' + row, payDayMark_(d), true);   // 区分（有休・半休・欠勤・宿直）
      x = paySet_(x, 'A' + row, payDateSerial_(d.day), false);
      x = paySet_(x, 'B' + row, PAY_WEEK_[d.dow], true);
      var st = payTimeFraction_(d.start), en = payTimeFraction_(d.end);
      x = paySet_(x, 'C' + row, st === null ? '' : payRound_(st, 8), false);
      x = paySet_(x, 'D' + row, en === null ? '' : payRound_(en, 8), false);
      x = paySet_(x, 'E' + row, (st === null) ? '' : payRound_(d.breakMinutes / 60, 2), false);
    }

    x = paySet_(x, 'B39', s.workDays, false);
    x = paySet_(x, 'D39', payRound_(s.minutes / 60, 2), false);
    x = paySet_(x, 'F39', payRound_(s.overtime, 2), false);
    x = paySet_(x, 'H39', s.nightShifts, false);
    x = paySet_(x, 'B40', m.basic, false);
    x = paySet_(x, 'D40', m.allowance, false);
    x = paySet_(x, 'F40', m.gross, false);
    x = paySet_(x, 'H40', m.travel, false);
    x = paySet_(x, 'B41', m.social, false);
    x = paySet_(x, 'D41', m.tax, false);
    x = paySet_(x, 'F41', m.other, false);
    x = paySet_(x, 'H41', m.net, false);
    x = paySet_(x, 'B42', m.note || '', true);

    var n = index + 1;
    var path = 'xl/worksheets/sheetP' + n + '.xml';
    parts[path] = x;
    sheets.push('<sheet name="' + payEsc_(paySheetName_(p.user.name, used)) + '" sheetId="' + n + '" r:id="rIdP' + n + '"/>');
    rels.push('<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/' + path + '" Id="rIdP' + n + '"/>');
    cts.push('<Override PartName="/' + path + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
  });

  // ひな型にある固定シート（税額表・所得税・README）をそのまま後ろに付けます
  var fixed = [['税額表', 'xl/worksheets/sheetX2.xml'], ['所得税', 'xl/worksheets/sheetX3.xml'], ['README', 'xl/worksheets/sheetX4.xml']];
  var keep = [];
  fixed.forEach(function (pair, i) {
    if (!tpl[pair[1]]) return;
    var n = people.length + i + 1;
    keep.push(pair[1]);
    sheets.push('<sheet name="' + payEsc_(paySheetName_(pair[0], used)) + '" sheetId="' + n + '" r:id="rIdF' + n + '"/>');
    rels.push('<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/' + pair[1] + '" Id="rIdF' + n + '"/>');
    cts.push('<Override PartName="/' + pair[1] + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
  });

  return payFinish_(tpl, parts, sheets, rels, cts, keep, ym + '_給与計算.xlsx');
}

/** 共通：workbook.xml・rels・Content_Types を組み直して zip にします */
function payFinish_(tpl, parts, sheets, rels, cts, keep, fileName) {
  var wb = tpl['xl/workbook.xml'];
  wb = wb.replace(/<sheets>[\s\S]*?<\/sheets>/,
    '<sheets xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + sheets.join('') + '</sheets>');
  wb = wb.replace(/\s*activeTab="\d+"/g, '');

  var relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="/xl/styles.xml" Id="rIdStyles"/>'
    + '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="/xl/theme/theme1.xml" Id="rIdTheme"/>'
    + '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="/xl/sharedStrings.xml" Id="rIdSst"/>'
    + rels.join('') + '</Relationships>';

  // 属性の中に「/」があるので [^>]* で探します（[^/]* だと消えずに残り、Excel で開けなくなります）
  var ct = tpl['[Content_Types].xml'].replace(/<Override PartName="\/xl\/worksheets\/[^"]*"[^>]*\/>/g, '');
  ct = ct.replace('</Types>', cts.join('') + '</Types>');

  var map = {
    '[Content_Types].xml': ct,
    '_rels/.rels': tpl['_rels/.rels'],
    'xl/workbook.xml': wb,
    'xl/_rels/workbook.xml.rels': relsXml,
    'xl/styles.xml': tpl['xl/styles.xml'],
    'xl/theme/theme1.xml': tpl['xl/theme/theme1.xml'],
    'xl/sharedStrings.xml': tpl['xl/sharedStrings.xml']
  };
  keep.forEach(function (path) { map[path] = tpl[path]; });
  Object.keys(parts).forEach(function (path) { map[path] = parts[path]; });
  ['docProps/core.xml', 'docProps/app.xml'].forEach(function (p) { if (tpl[p] && !(p in map)) map[p] = tpl[p]; });
  // 中身の無い部品の登録や、同じ部品の二重登録を外します（1つでもあると Excel で開けません）
  var seen = {};
  map['[Content_Types].xml'] = map['[Content_Types].xml'].replace(/<Override PartName="([^"]+)"[^>]*\/>/g, function (all, p) {
    var key = p.replace(/^\//, '');
    if (seen[key] || !(key in map)) return '';
    seen[key] = true;
    return all;
  });
  // 入っていない部品（docProps など）への関連付けも外します
  if (map['_rels/.rels']) {
    map['_rels/.rels'] = String(map['_rels/.rels']).replace(/<Relationship\b[^>]*Target="([^"]+)"[^>]*\/>/g, function (all, t) {
      return (t.replace(/^\//, '') in map) ? all : '';
    });
  }
  return payZip_(map, fileName);
}

/* ---------- 保存先 ---------- */

function payFolderOf_(templateName) {
  var parents = payTemplate_(templateName).getParents();
  if (!parents.hasNext()) throw new Error('ひな型の入っているフォルダが分かりません：' + templateName);
  return parents.next();
}

function payYearFolder_(folder, year) {
  var name = year + '年';
  var it = folder.getFoldersByName(name);
  return it.hasNext() ? it.next() : folder.createFolder(name);
}

/** 同じ名前のファイルがあれば _旧… に付け替えてから保存します */
function paySave_(folder, blob) {
  var name = blob.getName();
  var it = folder.getFilesByName(name);
  if (it.hasNext()) {
    // 同じ名前のファイルがあれば、中身だけ差し替えます。ファイル自体は同じものなので
    // 前の内容はドライブの「版の管理」から戻せます（_旧… は作りません）。
    var file = it.next();
    var res = UrlFetchApp.fetch(
      'https://www.googleapis.com/upload/drive/v3/files/' + file.getId() + '?uploadType=media&supportsAllDrives=true',
      {
        method: 'patch',
        contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        payload: blob.getBytes(),
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
    if (res.getResponseCode() >= 300) {
      throw new Error('ファイルの差し替えに失敗しました（' + res.getResponseCode() + '）：' +
        res.getContentText().slice(0, 200));
    }
    return { name: file.getName(), url: file.getUrl(), renamed: [], updated: true };
  }
  var created = folder.createFile(blob);
  return { name: created.getName(), url: created.getUrl(), renamed: [], updated: false };
}

/* ---------- 画面から呼ぶ入口 ---------- */

/** その月の職員ごとの額面（総支給＋交通費）と手取り。在籍スタッフ全員（非表示の職員も含む）。 */
function payrollPreview_(month, given) {
  // 画面と同じ勤務時間（打刻があれば打刻、無ければ予定シフト・今日まで）で計算します。
  var byUser = {};
  (Array.isArray(given) ? given : []).forEach(function (g) {
    if (!g || !g.userId) return;
    byUser[String(g.userId)] = {
      minutes: Math.max(0, Number(g.minutes) || 0),
      nightShifts: Math.max(0, Math.floor(Number(g.nightShifts) || 0)),
      workDays: Math.max(0, Math.floor(Number(g.workDays) || 0))
    };
  });
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('対象月を選んでください。');
  var rows = payRows_();
  var settings = paySettings_(rows);
  var taxRows = payTaxRows_();
  var people = payStaff_(rows).map(function (user) {
    var sum = payMonthSummary_(rows, user, month);
    var g = byUser[String(user.id)];
    if (g) { sum.minutes = g.minutes; sum.nightShifts = g.nightShifts; sum.workDays = g.workDays; }
    var m = payMoney_(user, sum, settings, month, taxRows);
    return { userId: user.id, name: user.name, gross: m.gross + m.travel, net: m.net, travel: m.travel, fromScreen: !!g };
  });
  var total = people.reduce(function (a, x) { return { gross: a.gross + x.gross, net: a.net + x.net }; }, { gross: 0, net: 0 });
  return { ym: month, people: people, total: total };
}

function createPayrollBooks(ym) {
  var month = String(ym || '').slice(0, 7);
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('対象月を選んでください。');

  var rows = payRows_();
  var settings = paySettings_(rows);
  var staff = payStaff_(rows);
  if (!staff.length) throw new Error('シフト管理アプリに在籍スタッフが登録されていません。');

  var taxRows = payTaxRows_();
  var people = staff.map(function (user) {
    var sum = payMonthSummary_(rows, user, month);
    return { user: user, sum: sum, money: payMoney_(user, sum, settings, month, taxRows) };
  });

  var attBlob = payBuildAttendance_(people, month);
  var salBlob = payBuildSalary_(people, month);

  var attFolder = payYearFolder_(payFolderOf_(PAY_TPL_ATT_), month.slice(0, 4));
  var salFolder = payFolderOf_(PAY_TPL_SAL_);

  var att = paySave_(attFolder, attBlob);
  var sal = paySave_(salFolder, salBlob);
  var slip = paySlipSave_(people, month, settings);   // 給与支払明細書も同じ回で作ります

  return {
    ym: month,
    count: people.length,
    names: people.map(function (p) { return p.user.name; }),
    attendance: att,
    salary: sal,
    payslip: slip
  };
}


/* ===== 所得税を「税額表（月額表）」から引きます =============================
   給与計算のひな型に入っている「税額表」シートをそのまま読みます。
   表を直せば計算も変わるので、年が変わったらシートを差し替えてください。 */

var payTaxRowsCache_ = null;

/** 共有文字列（xlsxの文字セル） */
function paySst_(xml) {
  var list = [];
  if (!xml) return list;
  var re = /<si>([\s\S]*?)<\/si>/g, m;
  while ((m = re.exec(xml))) {
    var text = '', t = /<t[^>]*>([\s\S]*?)<\/t>/g, x;
    while ((x = t.exec(m[1]))) text += x[1];
    list.push(text);
  }
  return list;
}

/** シートXMLを { A1: 値 } の形にします */
function payCells_(xml, sst) {
  var out = {};
  if (!xml) return out;
  var re = /<c r="([A-Z]+\d+)"((?:\s+[a-zA-Z:]+="[^"]*")*)\s*(?:\/>|>([\s\S]*?)<\/c>)/g, m;
  while ((m = re.exec(xml))) {
    var ref = m[1], attrs = m[2] || '', body = m[3] || '';
    var v = /<v>([\s\S]*?)<\/v>/.exec(body);
    if (/t="s"/.test(attrs)) {
      out[ref] = v ? (sst[Number(v[1])] || '') : '';
    } else if (/t="inlineStr"/.test(attrs)) {
      var t = /<t[^>]*>([\s\S]*?)<\/t>/.exec(body);
      out[ref] = t ? t[1] : '';
    } else if (v) {
      var n = Number(v[1]);
      out[ref] = isNaN(n) ? v[1] : n;
    }
  }
  return out;
}

/** 税額表（A下限・B上限・C〜J甲0〜甲7・K乙） */
function payTaxRows_() {
  if (payTaxRowsCache_) return payTaxRowsCache_;
  var rows = [];
  try {
    var tpl = payUnzip_(payTemplate_(PAY_TPL_SAL_));
    var cells = payCells_(tpl['xl/worksheets/sheetX2.xml'], paySst_(tpl['xl/sharedStrings.xml']));
    for (var r = 1; r <= 500; r++) {
      var lo = cells['A' + r], hi = cells['B' + r];
      if (typeof lo !== 'number' || typeof hi !== 'number') continue;
      var ko = [];
      for (var i = 0; i < 8; i++) {
        var v = cells[String.fromCharCode(67 + i) + r];
        ko.push(typeof v === 'number' ? v : null);
      }
      var otsu = cells['K' + r];
      rows.push({ lo: lo, hi: hi, ko: ko, otsu: (typeof otsu === 'number') ? otsu : null });
    }
  } catch (e) {
    rows = [];
  }
  payTaxRowsCache_ = rows;
  return rows;
}

/** 税額表から引きます。表に無い金額は電算機計算の特例で出します。 */
function payIncomeTax_(a, table, dependents, rows) {
  var A = Math.max(0, Math.floor(Number(a) || 0));
  var want = Math.max(0, Math.floor(Number(dependents) || 0));
  if (table === 'none') return { tax: 0, note: '自動計算しない設定です。金額は手で入れてください。' };

  var hit = null;
  (rows || []).forEach(function (row) { if (!hit && row.lo <= A && A < row.hi) hit = row; });
  if (!hit) return payIncomeTaxFormula_(A, table, want);

  if (table === 'otsu') {
    if (hit.otsu === null) return { tax: Math.floor(A * 0.03063), note: '乙欄・3.063％' };
    return { tax: hit.otsu, note: '乙欄（税額表）' };
  }
  var v = hit.ko[Math.min(7, want)];
  if (v === null) return payIncomeTaxFormula_(A, table, want);
  return {
    tax: v,
    note: '甲欄・扶養' + want + '人（税額表）' + (want > 7 ? '　※扶養8人以上は手で調整してください' : '')
  };
}

/* ============================================================
 * 年次有給休暇・代休の残日数
 *   有休は入社日を起点に、法律どおり（6か月後に初回、以後1年ごと）付与します。
 *   週の所定労働日数と所定労働時間は、曜日別の基本シフトから自動で出します。
 *   時効は2年。古い付与から順に使っていきます。
 * 出勤率8割：付与日ごとに、その前の期間（初回は入社から6か月、以後は前回の付与日から）の所定の勤務日のうち、
 *   「欠勤」でない日が8割未満なら、その回は付与しません（勤続年数は進みます）。有休・半休の日は出勤として数えます。
 * 代休・振替出勤はやめました（以前の「代休」のシフトは休みと同じ扱いで残っています）。
 * ========================================================== */
const LEAVE_FULL_ = [10, 11, 12, 14, 16, 18, 20];
const LEAVE_PART_ = {
  1: [1, 2, 2, 2, 3, 3, 3],
  2: [3, 4, 4, 5, 6, 6, 7],
  3: [5, 6, 6, 8, 9, 10, 11],
  4: [7, 8, 9, 10, 12, 13, 15]
};

/* 有給申請のきまり */
const LEAVE_KIND_ = '有休希望';      // 申請できるのは有休だけです
const LEAVE_DEADLINE_DAY_ = 24;      // 毎月24日が「翌月ぶん」の締切（取り消しも同じ日まで）

function leaveAddMonths_(day, months) {
  const p = String(day).split('-');
  const d = new Date(Date.UTC(Number(p[0]), Number(p[1]) - 1 + months, Number(p[2])));
  return d.toISOString().slice(0, 10);
}

/** 0.5日単位にそろえます（小数の誤差を残さないため）。 */
function leaveHalf_(n) {
  return Math.round((Number(n) || 0) * 2) / 2;
}

/** その日が入っている年度（4月はじまり）の4月1日。 */
function leaveFyStart_(day) {
  const y = Number(String(day).slice(0, 4));
  const m = Number(String(day).slice(5, 7));
  return ((m >= 4) ? y : y - 1) + '-04-01';
}

/** いま申請できる月（YYYY-MM）。24日までは翌月ぶん、25日からは翌々月ぶんです。 */
function leaveOpenMonth_(today) {
  const y = Number(String(today).slice(0, 4));
  const m = Number(String(today).slice(5, 7));
  const d = Number(String(today).slice(8, 10));
  let yy = y, mm = m + ((d <= LEAVE_DEADLINE_DAY_) ? 1 : 2);
  while (mm > 12) { mm -= 12; yy++; }
  return yy + '-' + ('0' + mm).slice(-2);
}

/** 申請できるいちばん先の月（今日の月から3か月先まで）。 */
function leaveLastMonth_(today) {
  let yy = Number(String(today).slice(0, 4)), mm = Number(String(today).slice(5, 7)) + 3;
  while (mm > 12) { mm -= 12; yy++; }
  return yy + '-' + ('0' + mm).slice(-2);
}

/** いちばん新しい曜日別の基本シフトから、週の勤務日数と所定時間を出します。 */
function leaveWeekPlan_(user) {
  const plans = (user.weeklyPlans || []).slice().sort(function (a, b) {
    return String(a.from || '').localeCompare(String(b.from || ''));
  });
  const week = plans.length ? (plans[plans.length - 1].week || []) : (user.weekly || []);
  let days = 0, minutes = 0;
  for (let i = 0; i < 7; i++) {
    const w = week[i];
    if (!w || !w.start || !w.end) continue;
    if (OFF_LABELS.indexOf(w.duty) >= 0) continue;
    days++;
    const st = Date.parse('2000-01-01T' + w.start + ':00Z');
    const en = Date.parse((w.overnight ? '2000-01-02' : '2000-01-01') + 'T' + w.end + ':00Z');
    if (en > st) minutes += (en - st) / 60000 - (Number(w.breakMinutes) || 0);
  }
  return { days: days, hours: minutes / 60 };
}

function leaveGrantDays_(user, nth) {
  const plan = leaveWeekPlan_(user);
  const i = Math.min(6, Math.max(0, nth));
  if (!plan.days || plan.days >= 5 || plan.hours >= 30) return LEAVE_FULL_[i];
  return LEAVE_PART_[Math.min(4, plan.days)][i];
}

/**
 * 付与の一覧。初回は法律どおり「入社から6か月後」。2回目からは毎年4月1日にそろえます
 * （年度基準＝斉一的取扱い）。法律の付与日より早くなるので、職員に不利にはなりません。
 */
/** 勤務の予定を「職員|日付」で引けるようにします（出勤率の計算用・同じ rows では作り直しません）。 */
const LEAVE_IDX_ = new WeakMap();
function leaveShiftIdx_(rows) {
  let idx = LEAVE_IDX_.get(rows);
  if (idx) return idx;
  idx = {};
  rows.forEach(function (x) {
    if (x && x.type === 'shift' && x.active !== false) idx[String(x.userId) + '|' + String(x.day)] = x;
  });
  LEAVE_IDX_.set(rows, idx);
  return idx;
}

/** from 〜 to の前日までの出勤率。所定の勤務日＝手入力のシフト（休み・宿直のみを除く）か、曜日別の基本シフトのある日。 */
function leaveAttendRate_(rows, user, from, to) {
  const idx = leaveShiftIdx_(rows);
  let sched = 0, absent = 0, guard = 0;
  for (let d = from; d < to && guard < 800; d = payNextDay_(d), guard++) {
    const s = idx[String(user.id) + '|' + d];
    if (s) {
      const lb = String(s.label || '');
      if (lb === '休み' || lb === '代休' || lb === DUTY_ONLY) continue;
      sched++;
      if (lb === '欠勤') absent++;
    } else {
      const w = payWeekFor_(user, d);
      if (!w || w.duty === DUTY_ONLY) continue;
      sched++;
    }
  }
  return { sched: sched, absent: absent, rate: sched ? (sched - absent) / sched : 1 };
}

function leaveGrants_(user, asOf, rows) {
  const hire = String(user.hireDate || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(hire)) return [];
  const first = leaveAddMonths_(hire, 6);
  if (first > asOf) return [];
  const out = [{ date: first, days: leaveGrantDays_(user, 0) }];
  // 8割の判定（rows を渡したときだけ）
  const judge = function (g, from) {
    if (!rows) return;
    const r = leaveAttendRate_(rows, user, from, g.date);
    g.rate = r.rate; g.absent = r.absent; g.sched = r.sched;
    if (r.rate < 0.8) { g.short = true; g.fullDays = g.days; g.days = 0; }
  };
  judge(out[0], hire);
  let y = Number(leaveFyStart_(first).slice(0, 4)) + 1;
  for (let n = 1; n < 60; n++, y++) {
    const date = y + '-04-01';
    if (date > asOf) break;
    const g = { date: date, days: leaveGrantDays_(user, n) };
    judge(g, out[out.length - 1].date);
    out.push(g);
  }
  return out;
}

/** 次に付与される日と日数。 */
function leaveNextGrant_(user, asOf) {
  const hire = String(user.hireDate || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(hire)) return { date: '', days: 0 };
  const grants = leaveGrants_(user, asOf);
  if (!grants.length) return { date: leaveAddMonths_(hire, 6), days: leaveGrantDays_(user, 0) };
  const y = Number(leaveFyStart_(grants[grants.length - 1].date).slice(0, 4)) + 1;
  return { date: y + '-04-01', days: leaveGrantDays_(user, grants.length) };
}

/** 使った有休の一覧 [{day, days}]。半休は 0.5 日で数えます。 */
function leaveDaysOf_(rows, userId, label) {
  return rows.filter(function (x) {
    return x.type === 'shift' && x.active !== false &&
      String(x.userId) === String(userId) &&
      (x.label === label || (label === '有休' && x.label === HALF_LEAVE));
  }).map(function (x) {
    return { day: String(x.day), days: (x.label === HALF_LEAVE || Number(x.leaveDays) === 0.5) ? 0.5 : 1 };
  }).sort(function (a, b) { return a.day < b.day ? -1 : (a.day > b.day ? 1 : 0); });
}

/** 古い付与から順に消していき、2年たった残りは時効で消します。半休は0.5日ぶん減ります。 */
function leaveBalance_(grants, taken, asOf) {
  const events = [];
  grants.forEach(function (g) { events.push({ day: g.date, grant: g.days, use: 0 }); });
  // 承認済みでこれから取るぶん（先の日付）も、残日数からは引いておきます。
  taken.forEach(function (t) { events.push({ day: t.day, grant: 0, use: t.days }); });
  events.sort(function (a, b) {
    if (a.day !== b.day) return a.day < b.day ? -1 : 1;
    return (b.grant || 0) - (a.grant || 0);
  });
  let pool = [], lost = 0, used = 0, booked = 0, short = 0;
  const expire = function (day) {
    pool = pool.filter(function (p) {
      if (leaveAddMonths_(p.date, 24) <= day) { lost += p.left; return false; }
      return true;
    });
  };
  events.forEach(function (e) {
    expire(e.day < asOf ? e.day : asOf);   // 先の予定の日付で時効にしないように
    if (e.grant) { pool.push({ date: e.day, left: e.grant }); return; }
    used += e.use;
    if (e.day > asOf) booked += e.use;   // まだ先の予定ぶん
    let need = e.use;
    for (let i = 0; i < pool.length && need > 0; i++) {
      const take = Math.min(pool[i].left, need);
      pool[i].left -= take;
      need -= take;
    }
    short += need;
    pool = pool.filter(function (p) { return p.left > 0; });
  });
  expire(asOf);
  let left = 0;
  pool.forEach(function (p) { left += p.left; });
  return {
    balance: leaveHalf_(left - short), used: leaveHalf_(used), booked: leaveHalf_(booked),
    lost: leaveHalf_(lost), short: leaveHalf_(short)
  };
}

/**
 * 代休：0 から始まります。シフトに「振替出勤」のチェックを入れた日で1日たまり、
 * 「代休」のシフトを入れたぶんだけ減ります（使った分が多ければマイナス表示）。
 * 過去にさかのぼって持たせたい日数があるときは、職員の設定の「代休の調整」欄に入れてください。
 */
function compOffStatus_(rows, user, asOf) {
  let earned = 0, used = 0;
  rows.forEach(function (x) {
    if (!x || x.type !== 'shift' || x.active === false) return;
    if (String(x.userId) !== String(user.id)) return;
    if (String(x.day) > asOf) return;
    if (x.label === '代休') { used++; return; }
    if (x.substitute) earned++;
  });
  return { earned: earned, used: used };
}

/** 「1」「0.5am」「0.5pm」を {days, half} に直します。 */
function leaveParseDays_(value) {
  const v = String(value == null ? '' : value);
  if (v.indexOf('0.5') !== 0) return { days: 1, half: '' };
  return { days: 0.5, half: (v.indexOf('pm') >= 0) ? 'pm' : 'am' };
}

/** 申請中の有休の合計日数（職員ID → 日数）。 */
function leavePendingDays_(rows) {
  const out = {};
  rows.forEach(function (x) {
    if (!x || x.type !== 'request' || x.status !== '申請中' || x.active === false) return;
    if (x.kind !== LEAVE_KIND_) return;
    out[x.userId] = leaveHalf_((out[x.userId] || 0) + ((Number(x.days) === 0.5) ? 0.5 : 1));
  });
  return out;
}

/**
 * 承認した有給申請のうち、まだシフト表に有休が入っていない日。
 * 承認した時点で残日数から引けるよう、シフト表のぶんと合わせて数えます。
 */
function leaveApprovedDays_(rows, userId) {
  const booked = {};
  rows.forEach(function (x) {
    if (!x || x.type !== 'shift' || x.active === false) return;
    if (String(x.userId) !== String(userId) || (x.label !== '有休' && x.label !== HALF_LEAVE)) return;
    booked[String(x.day)] = true;
  });
  const out = [];
  rows.forEach(function (x) {
    if (!x || x.type !== 'request' || x.kind !== LEAVE_KIND_ || x.status !== '承認' || x.active === false) return;
    if (String(x.userId) !== String(userId)) return;
    if (booked[String(x.day)]) return;
    out.push({ day: String(x.day), days: (Number(x.days) === 0.5) ? 0.5 : 1 });
  });
  return out;
}

/** 画面に出すための一覧（職員ID をキーにした表） */
function leaveSummary_(rows, asOf) {
  const out = {};
  const pending = leavePendingDays_(rows);
  const fy = leaveFyStart_(asOf);
  const fyNext = (Number(fy.slice(0, 4)) + 1) + '-04-01';

  rows.forEach(function (u) {
    if (!u || u.type !== 'user') return;
    const grants = leaveGrants_(u, asOf, rows);

    // シフト表に入っている有休＋承認済みの申請（まだシフト表に無いぶん）。
    // 承認した時点で残日数が減るように、両方を合わせて数えます。
    const all = leaveDaysOf_(rows, u.id, '有休')
      .concat(leaveApprovedDays_(rows, u.id))
      .sort(function (a, b) { return a.day < b.day ? -1 : (a.day > b.day ? 1 : 0); });

    const b = leaveBalance_(grants, all, asOf);
    const adj = Number(u.leaveAdjust) || 0;
    const cadj = Number(u.compOffAdjust) || 0;
    const plan = leaveWeekPlan_(u);
    const c = compOffStatus_(rows, u, asOf);
    const last = grants.length ? grants[grants.length - 1] : null;
    const next = leaveNextGrant_(u, asOf);

    const balance = leaveHalf_(b.balance + adj);          // これから取る予定も引いた残り
    const hold = pending[u.id] || 0;                       // まだ返事をしていない申請
    const available = leaveHalf_(Math.max(0, balance - hold));

    // 今年度ぶん（年5日の義務を見るため）。これから取る予定も入れて数えます。
    const from = last ? (last.date > fy ? last.date : fy) : '';
    let year = 0;
    if (from) all.forEach(function (t) {
      if (t.day >= from && t.day < fyNext) year = leaveHalf_(year + t.days);
    });

    out[u.id] = {
      hireDate: String(u.hireDate || ''),
      shortGrants: grants.filter(function (g) { return g.short; }).map(function (g) { return { date: g.date, rate: Math.round(g.rate * 1000) / 10, absent: g.absent, sched: g.sched, fullDays: g.fullDays }; }),
      weekDays: plan.days,
      weekHours: Math.round(plan.hours * 10) / 10,
      lastDate: last ? last.date : '',
      lastDays: last ? last.days : 0,
      nextDate: next.date,
      nextDays: next.days,
      taken: b.used,
      takenThisYear: year,
      lost: b.lost,
      adjust: adj,
      balance: balance,
      booked: b.booked,
      scheduled: b.booked,
      pending: hold,
      available: available,
      selectable: available,
      compEarned: c.earned,
      compUsed: c.used,
      compAdjust: cadj,
      compBalance: c.earned - c.used + cadj
    };
  });
  return out;
}

/* ---------- 【確認用・あとで消してよい】年度基準に切り替える前後の比較 ---------- */
function leaveGrantsHire_(user, asOf) {
  const hire = String(user.hireDate || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(hire)) return [];
  const out = [];
  for (let n = 0; n < 60; n++) {
    const date = leaveAddMonths_(hire, 6 + n * 12);
    if (date > asOf) break;
    out.push({ date: date, days: leaveGrantDays_(user, n) });
  }
  return out;
}

function leaveCompare() {
  const rows = openStore_().rows;
  const asOf = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  const lines = ['基準日 ' + asOf,
    ['職員名', '入社日', '週日数', '旧:入社日基準', '新:年度基準', '差', '旧:次回付与', '新:次回付与'].join('\t')];
  rows.forEach(function (u) {
    if (!u || u.type !== 'user' || u.active === false) return;
    const taken = leaveDaysOf_(rows, u.id, '有休');
    const adj = Number(u.leaveAdjust) || 0;
    const og = leaveGrantsHire_(u, asOf), ng = leaveGrants_(u, asOf);
    const ob = leaveHalf_(leaveBalance_(og, taken, asOf).balance + adj);
    const nb = leaveHalf_(leaveBalance_(ng, taken, asOf).balance + adj);
    const hire = String(u.hireDate || '');
    const onext = /^\d{4}-\d{2}-\d{2}$/.test(hire) ? leaveAddMonths_(hire, 6 + og.length * 12) : '—';
    lines.push([u.name, hire || '未登録', leaveWeekPlan_(u).days,
      ob, nb, leaveHalf_(nb - ob), onext, leaveNextGrant_(u, asOf).date || '—'].join('\t'));
  });
  const text = lines.join('\n');
  Logger.log(text);
  return text;
}

/* ===== 給与支払明細書 ====================================================
   ひな型「_支払明細書.xlsx」に、給与計算と同じ数字で月ごとのシートを足します。
   ・1シート＝1か月。1枚の用紙に12人ぶん（縦4段 × 横3列）並びます。
   ・同じ年度のあいだは同じファイルにシートを足していきます（新しい月が先頭）。
   ・年度が変わったら、それまでのファイルを「R◯年度_支払明細書.xlsx」へ名前を
     変えて残し、「_支払明細書.xlsx」は新年度ぶんとして作り直します。
   ・13人以上いる月は、その月のシートを (2) (3) … と分けます。              */

var PAY_TPL_SLIP_ = '_支払明細書.xlsx';

/* 明細1枚の左上。[ラベル列, 値列, 事業所名の列] */
var PAY_SLIP_ROWS_ = [1, 31, 59, 89];
var PAY_SLIP_COLS_ = [['A', 'E', 'C'], ['J', 'N', 'L'], ['S', 'W', 'U']];

/** 用紙1枚ぶん＝12個の枠を返します。 */
function paySlipBlocks_() {
  var out = [];
  PAY_SLIP_ROWS_.forEach(function (row) {
    PAY_SLIP_COLS_.forEach(function (c) {
      out.push({ row: row, label: c[0], value: c[1], office: c[2] });
    });
  });
  return out;
}

/** 年度（4月はじまり）を返します。2026年9月なら 2026。 */
function paySlipFy_(year, month) {
  return (month >= 4) ? year : (year - 1);
}

/** シート名「26.9」から {year, month} を読み取ります。読めなければ null。 */
function paySlipParseName_(name) {
  var m = String(name || '').match(/^(\d{2})\.(\d{1,2})/);
  if (!m) return null;
  var mo = Number(m[2]);
  if (!(mo >= 1 && mo <= 12)) return null;
  return { year: 2000 + Number(m[1]), month: mo };
}

function payUnesc_(s) {
  return String(s == null ? '' : s)
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}

/** 作り直したファイルに持ち込めない参照（プリンタ設定など）を外します。 */
function paySlipClean_(xml) {
  return String(xml || '')
    .replace(/(<pageSetup\b[^>]*?)\s+r:id="[^"]*"/g, '$1')
    .replace(/<legacyDrawing[^>]*\/>/g, '')
    .replace(/<drawing[^>]*\/>/g, '');
}

/** ブックの中のシート（名前と xml の場所）を並び順どおりに返します。 */
function paySlipSheetsOf_(tpl) {
  var wb = tpl['xl/workbook.xml'] || '';
  var relsXml = tpl['xl/_rels/workbook.xml.rels'] || '';
  var rel = {};
  var re = /<Relationship\b[^>]*\/>/g, m;
  while ((m = re.exec(relsXml))) {
    var tag = m[0];
    var id = (/Id="([^"]*)"/.exec(tag) || [])[1];
    var target = (/Target="([^"]*)"/.exec(tag) || [])[1];
    if (id && target) rel[id] = target;
  }
  var out = [];
  var sre = /<sheet\b[^>]*\/>/g, sm;
  while ((sm = sre.exec(wb))) {
    var t = sm[0];
    var name = (/name="([^"]*)"/.exec(t) || [])[1] || '';
    var rid = (/r:id="([^"]*)"/.exec(t) || [])[1] || '';
    var target2 = rel[rid] || '';
    if (!target2) continue;
    var path = (target2.charAt(0) === '/') ? target2.slice(1) : ('xl/' + target2.replace(/^\.\//, ''));
    out.push({ name: payUnesc_(name), path: path });
  }
  return out;
}

/**
 * 数式セルの「計算結果の控え」だけを入れ替えます。数式そのものは残します。
 * （支給額のセルは =E10+E11+… という式なので、値だけ合わせます）
 */
function paySetCached_(xml, ref, value) {
  var re = new RegExp('(<c r="' + ref + '"(?:\\s+[a-zA-Z:]+="[^"]*")*>)([\\s\\S]*?)(<\\/c>)');
  var m = re.exec(xml);
  if (!m) return xml;
  var body = m[2].replace(/<v>[\s\S]*?<\/v>/, '') + '<v>' + value + '</v>';
  return xml.slice(0, m.index) + m[1] + body + m[3] + xml.slice(m.index + m[0].length);
}

/** 使わない枠を空にします。 */
function paySlipClearBlock_(xml, b) {
  for (var d = 0; d <= 22; d++) {
    xml = paySet_(xml, b.label + (b.row + d), '', true);
    if (d !== 19) xml = paySet_(xml, b.value + (b.row + d), '', true);
  }
  xml = paySet_(xml, b.office + (b.row + 22), '', true);
  xml = paySetCached_(xml, b.label + (b.row + 19), 0);
  return xml;
}

/** 1人ぶんを書き込みます。 */
function paySlipFill_(xml, b, person, monthSerial, officeName) {
  var s = person.sum, m = person.money;
  var L = b.label, V = b.value, R = b.row;

  xml = paySet_(xml, L + R, '給与支払明細書', true);
  xml = paySet_(xml, L + (R + 2), '対象月', true);
  xml = paySet_(xml, V + (R + 2), monthSerial, false);
  xml = paySet_(xml, L + (R + 3), '従業員名', true);
  xml = paySet_(xml, V + (R + 3), person.user.name || '', true);
  xml = paySet_(xml, L + (R + 4), '出勤日数', true);
  xml = paySet_(xml, V + (R + 4), s.workDays, false);
  xml = paySet_(xml, L + (R + 5), '労働時間', true);
  xml = paySet_(xml, V + (R + 5), payRound_(s.minutes / 1440, 10), false);
  xml = paySet_(xml, L + (R + 6), '残業時間', true);
  xml = paySet_(xml, V + (R + 6), payRound_(s.overtime / 24, 10), false);

  xml = paySet_(xml, L + (R + 8), '支給項目', true);
  // 役員報酬の人は「基本給（通常）」ではなく「役員報酬」と表示します（定期同額給与を分かりやすく）
  var basicLabel = (person.user.payType === 'executive') ? '役員報酬' : '基本給（通常）';
  xml = paySet_(xml, L + (R + 9), basicLabel, true);
  xml = paySet_(xml, V + (R + 9), m.basic, false);
  xml = paySet_(xml, L + (R + 10), '残業手当', true);
  xml = paySet_(xml, V + (R + 10), 0, false);
  xml = paySet_(xml, L + (R + 11), '課税手当 等', true);
  xml = paySet_(xml, V + (R + 11), m.allowance, false);   // 宿直手当
  xml = paySet_(xml, L + (R + 12), '交通費', true);
  xml = paySet_(xml, V + (R + 12), m.travel, false);

  xml = paySet_(xml, L + (R + 13), '控除項目', true);
  xml = paySet_(xml, L + (R + 14), '社会保険料等', true);
  xml = paySet_(xml, V + (R + 14), m.social, false);
  xml = paySet_(xml, L + (R + 15), '所得税', true);
  xml = paySet_(xml, V + (R + 15), m.tax, false);
  xml = paySet_(xml, L + (R + 16), 'その他控除', true);
  xml = paySet_(xml, V + (R + 16), m.other, false);

  xml = paySet_(xml, L + (R + 18), '差引支給額', true);
  xml = paySetCached_(xml, L + (R + 19), m.net);

  xml = paySet_(xml, L + (R + 22), '事業所', true);
  xml = paySet_(xml, b.office + (R + 22), officeName, true);
  return xml;
}

/**
 * 支払明細書を作って保存します。
 * 戻り値 {name, url, sheet, renamed, carried}
 */
function paySlipSave_(people, ym, settings) {
  var year = Number(ym.slice(0, 4)), month = Number(ym.slice(5, 7));
  var fy = paySlipFy_(year, month);
  var monthSerial = payDateSerial_(ym + '-01');
  // 事業所名：設定の「法人名」（company）を使います。未設定なら今までどおりの名前
  var officeName = [settings && settings.companyName, settings && settings.company]
    .map(function (v) { return String(v || '').trim(); })
    .filter(function (v) { return v && !/設定してください/.test(v); })[0] || '一般社団法人\nWalk the Walk';

  var file = payTemplate_(PAY_TPL_SLIP_);
  var folder = payFolderOf_(PAY_TPL_SLIP_);
  var tpl = payUnzip_(file);
  var existing = paySlipSheetsOf_(tpl);
  if (!existing.length) throw new Error('「' + PAY_TPL_SLIP_ + '」にシートがありません。');

  // いまのファイルが何年度ぶんかを、入っているシート名から判断します
  var fys = [];
  existing.forEach(function (s) {
    var p = paySlipParseName_(s.name);
    if (p) fys.push(paySlipFy_(p.year, p.month));
  });
  var fileFy = fys.length ? Math.max.apply(null, fys) : fy;

  var model = paySlipClean_(tpl[existing[0].path]);
  var carried = '';
  var keepSheets = existing;

  if (fileFy !== fy) {
    // 年度が変わった：これまでのぶんは年度名で残し、新しい年度は1か月目から
    carried = 'R' + (fileFy - 2018) + '年度_支払明細書.xlsx';
    var it = folder.getFilesByName(carried);
    while (it.hasNext()) {
      it.next().setName(carried.replace(/\.xlsx$/, '') + '_旧' +
        Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmmss') + '.xlsx');
    }
    file.setName(carried);
    keepSheets = [];
  }

  // 新しい月のシートを組み立てます（13人以上なら複数枚）
  var blocks = paySlipBlocks_();
  var pages = [];
  for (var i = 0; i < people.length; i += blocks.length) pages.push(people.slice(i, i + blocks.length));
  if (!pages.length) pages.push([]);

  var baseName = (year % 100) + '.' + month;
  var newNames = {};
  var sheets = [], rels = [], cts = [], parts = {}, used = {};

  pages.forEach(function (group, pageIndex) {
    var x = model;
    blocks.forEach(function (b, k) {
      x = group[k] ? paySlipFill_(x, b, group[k], monthSerial, officeName) : paySlipClearBlock_(x, b);
    });
    var nm = baseName + (pages.length > 1 ? '(' + (pageIndex + 1) + ')' : '');
    newNames[nm] = true;
    var path = 'xl/worksheets/sheetNew' + (pageIndex + 1) + '.xml';
    parts[path] = x;
    sheets.push('<sheet name="' + payEsc_(paySheetName_(nm, used)) + '" sheetId="' + (pageIndex + 1) + '" r:id="rIdN' + (pageIndex + 1) + '"/>');
    rels.push('<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/' + path + '" Id="rIdN' + (pageIndex + 1) + '"/>');
    cts.push('<Override PartName="/' + path + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
  });

  // 同じ年度の古いシートは、同じ月のものを除いてそのまま後ろに残します
  var kept = 0;
  keepSheets.forEach(function (s) {
    if (newNames[s.name]) return;             // 同じ月は作り直したものに置き換え
    if (!tpl[s.path]) return;
    kept++;
    var path2 = 'xl/worksheets/sheetOld' + kept + '.xml';
    parts[path2] = paySlipClean_(tpl[s.path]);
    sheets.push('<sheet name="' + payEsc_(paySheetName_(s.name, used)) + '" sheetId="' + (pages.length + kept) + '" r:id="rIdO' + kept + '"/>');
    rels.push('<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/' + path2 + '" Id="rIdO' + kept + '"/>');
    cts.push('<Override PartName="/' + path2 + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
  });

  var blob = payFinish_(tpl, parts, sheets, rels, cts, [], PAY_TPL_SLIP_);
  var saved = paySave_(folder, blob);
  return {
    name: saved.name, url: saved.url, renamed: saved.renamed,
    sheet: Object.keys(newNames).join('・'), carried: carried, sheets: pages.length + kept
  };
}


/* ===== 有給休暇申請書（Word）=====
   有給申請の内容から、事業所の様式（有給休暇申請書）に書き込んだ Word ファイルを作ります。
   管理者はすべての申請、職員は自分の申請だけ出力できます。 */
var LEAVE_DOC_TPL_ = 'UEsDBBQAAAAIAP1TXV3/xyGXJwEAAJ8DAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbK2TzU7DMBCEX8XyFSUOHBBCTXvg5wg9lAcw9qax8J+8TmnfnnVbckCQgujR3pn5xpY9W2ydZRtIaIJv+WXdcAZeBW38uuUvq8fqhjPM0mtpg4eW7wD5Yj5b7SIgI6/Hlvc5x1shUPXgJNYhgqdJF5KTmZZpLaJUb3IN4qpproUKPoPPVS4ZfD67h04ONrOHLW0feiSwyNndQVhYLZcxWqNkprnYeP2FUh0JNTn3GuxNxAsScPEtoUx+Bhx9z3QxyWhgS5nyk3SkEjqoZQoR6RgJ6umYiZ7FXUUKgpQNjE0niRT9d2DoOqOAMgZHlhrKFWjQv2S/h6TFaP4vvKQRVwEivS9n63HipPEne2DeWcDztzjknsT7wb1CIsv5G4zRnyXE/oPNPwBQSwMEFAAAAAgA/VNdXZFBupDhAAAATAIAAAsAAABfcmVscy8ucmVsc62Sy0pDQQxAf2XIvje3FUSk025E6K5I/YAwk/vAOw9mUm3/3ggqVmrpwmVeJ4eQ5foQJvPKpY4pWpg3LRiOLvkx9haed4+zOzBVKHqaUmQLR66wXi2feCLRkTqMuRplxGphEMn3iNUNHKg2KXPUSpdKINGw9JjJvVDPuGjbWyw/GXDKNBtvoWz8HMzumPkaduq60fFDcvvAUc6s+NWhZCo9i4W3VDz6z3SjWMDzNov/tOGDcPTsZ7nofJFRL/utpDZbTVeknC8Z3Vxv9PftMbCQJyF0qfBln4+OLyE8+YLVO1BLAwQUAAAACAD9U11dl+gUsjEBAADMAQAAEQAAAGRvY1Byb3BzL2NvcmUueG1sbZHPSsNAEIdfZdl7sklLawlJKiieFAQVvK6z03Qx2V12t019AhFPgif17MWjCB58HGl9DJMgsYLHH/PNx/xJp6uqJEu0TmqV0TiMKEEFWkhVZPTs9CCYUOI8V4KXWmFGr9DRaZ6CSUBbPLbaoPUSHWk8yiVgMjr33iSMOZhjxV3YEKopzrStuG+iLZjhcMkLZIMoGrMKPRfcc9YKA9Mb6Y9SQK80C1t2AgEMS6xQecfiMGa/rEdbuX8bukpPrpzsqbquw3rYcc1EMTs/Ojzphg+kancHpHkqIPHSl5ivn242b8+fH3frh+vN/evXy+368T1lfb0lBTqw0vjmqPleyRcCyb4GR5QWyMazwXg4uoAgmk3i3RERGlZBvdMpthvbI1tcyvY1+Shl27FLfz+QfwNQSwMEFAAAAAgA/VNdXTmfCE+mAAAA5wAAABAAAABkb2NQcm9wcy9hcHAueG1sTY7LDsIgEEV/hbBvwS6MMUBjNK5dqHsC05akHQhQU/9e1PiY3cy5c3NEu0wjuUFMzqOkq5pTAmi8ddhLejkfqw0lKWu0evQIkt4h0VaJU/QBYnaQSCnAJOmQc9gylswAk051wVhI5+Okc1ljz3zXOQMHb+YJMLOG8zWDJQNasFX4FlIldiGMzuhcnNR+1LMFUt6SYP/gmbq+xVVT8zIv/jkJ9nNUD1BLAwQUAAAACAADVF1dm3iZNF4FAACiLAAAEQAAAHdvcmQvZG9jdW1lbnQueG1s7Vrrb9pWFP9XkL+vBkIoQaWVF0iDlpAIaKt8mgxcHpuxLduEpBESpEuWh9JkW9s0S9QtmjJFW4pabd1oErV/jLEhn/ov9NrXvFSHEAOR8xAS9n34nPM7j3vu6869mTRlmQYcn2JoD2a7ZcUsgI4ysRSd8GAPwiNfuTALL5B0jKQYGniwWcBj9+7eybpjTDSTBrRggQRo3p31YElBYN04zkeTIE3ytxgW0LAtznBpUoBFLoFnGS7GckwU8Dykn6Zwu9XqxNNkisY0MlwnZJh4PBUFXk0ARIQDFClADHwyxfI1alm2E3Ixjsw2idMqpBc11iiSBgg242NTUQMU4FdChgOYovcIE5tVnqz6N8mpj5AwSwFL1j1NUh5sFJCK+WwYrrR9F63VR6GyAKfU4vUv1T/Vhm6eJaPQwCwHeMBNQ2byznLl3Z/l45/kX3+sPPun+veqvF1SvhVUChyi0ypLZ5Tn5kaIYf+YPzyVy4n5fKW4W9lYrOYXLHLx4xkMsio1CA+iigCoM0jYCZ026ybjEB10YVjqGGK5tFrdfykWimJhXyysiPMr0vt/5YPdZuji/M8IvVjYFAsfxMKWmJ/XlVKIUNoDcYYvLYYJkxEK3OdSMWQZ2PwINsHIGXI5nQoEYZaF4sVmyHqHYUBR4ySixrCot8Oq05cCcQE126x67RFGEJh0GwJcKpFsQwH/QpwINUbOMhmh3jOemgENaGMM830NuNVBqBTjKY4XgozCQilSpFZqNA4zVCZNazVKe0sFzYx+DYeieukhKtkaAtYVr6hZeU3AJ6SBgA3aHE4kYEu1fQD5zCnVeAtBAXHg6pyUcAOc1q9WHUX/tdKjJv5fqp5PxuoxSgGSU7pEGYqB3kxmBAYph4KtI3blhz6aJqhUgtaN7Rrf84alFuSbezrejTdA6UJTlWVeaPLOQfnwUFp7c/WglUsr0nqpLTS84bYtzsuNAi3qVXFg3KtAk8EMBVmQwhiAEYh149p9wDs3R0xOjk196yXCvlyud/Y8l6jd5NVPx0vQWp+Ol6+m7Jqz4fV8eOZMxd45fzRESYsLUvH9TQ6+jDnY7rTqJdvbdqezt8lWZWTeYfvk94XKdtHAEKBqyry44HxaWtiTD37oOh0NGs9Gp9i+HxOLN+vSxlrvzNiXhBkgxtumyitlkOW89PaV+OSoWvi/st/DAOuLZby+yfB1sQxaTss7v528+MXkZpn0Bf0T3utiGLjik58bWRldaKQQU6FcDora1nuuklm07adCEQ5j0pKRRflF2ucbf+DaBExlY7Hy7K3JDRL0EaGJwHUxCQqWcuk1jJeT/B+Vd7vSwpLJLTQ8EQgTw9cm/8t7r6XVLWgf6fi5WFir/Affn5rfSqNEwDvx0BfswExo8drKpvs9j/LhKtQbnNe2W1plb3Y+TL/z4XDqnj6ct9rV430Sh6n3E8pHL8ulp4anqCZHJ62/kD5syqUlsfDxqmIsH61I268QUmPoXCZGJxdXzzLcBSRxfQ/oSz68HyQCYXUl1jtX7YugD0I+72WQMzzqD3Uhp15w9GlBMU74A2dI2nYm1Li6oV3W0E4CNOfmH9ckttWmR1yzgDcznUsy0xmw6p7x2G/rVjtsvT76GbCa+uhHXv5Y/cvImYGqQBPj2tyDszUDuFQPMC8uaX6rmn/SdX4fMp7fT3Hoft2uCML1rrGrFfoO2k85jd8DOcXr+nMCN9FeyItImzyICpr8idBjLQXZhqyqEpLKzUnXgAtRZhMw+1jUXOjBXIOqTdXEpSQtu1pEia7equTFRmNSHauhiu2DapQyjNBUTGSEBgy8IRheu92KN64X3/0MUEsDBBQAAAAIAP1TXV2R052kxwMAAHYTAAAPAAAAd29yZC9zdHlsZXMueG1szVfZUtswFP0Vj9/BjrOUYTAMpEOh01IKoe+KrSQqsuRKCgE+os99aP+DL+I7eiUvcbxASNJMxw+J7qZ7zr3aDo7uI2rdYSEJZ77d2nVtC7OAh4SNfftmcLqzZ1tSIRYiyhn27Qcs7aPDg9m+VA8USwvcmdyf+fZEqXjfcWQwwRGSuzzGDHQjLiKkYCjGzoyLMBY8wFJC9Ig6nuv2nAgRZuuAIQ/e4xGaUiX1UFyKdJiOzM8pZ0pas30kA0J8+/np6fnXz+fff2yQTY6ZLMswkupYElQSB9K3BySC/C/wzLriEWK2Y1A9gvYOUd/2WpmkL8syitg4k2G2c3O9ONV3tPPxUls6aeJOGU5cHpmZYhQQExiNFBa+7eqwlGjavU4+uJpSEKCp4ukUcTpFMahT4dPUC0KohxjcYyTQWKB4oqOGiRmUX4+M4Xno2xe6dtTUhqEIZ4BTsSHix6mpb5KHcXxlqjz4GUa6x1qV8JNEYaVUD5HE4RdWNznD9+rlpHJqbzGOL8DcWeR5iKE/cUp0Srpm2pjxqdJ0f7qj2SRukfC8J4elxml7pdKvwovXyIu3RV7SrkuZ2WskprUUMV57A8S0G4lp/4fEeMsR09kAMZ1GYjr/jJgq4PZygDexRLqNgLtbBNzZHuBeI+DeFgF3awGTjQIeEEVxBW0i3SDSyoGbLeQAbhkQZorodWJSB3kOtttbB+zXKVdVsIn0NbA1oAgL9UUBj+A8f+eZbUqQ8SQdJZYnoTHVRllUfSUDdnVij7Che+YfgIe098yNiVMODB27+stawMRp6AXjkK8SV3/rsNTnYZUkI3yNI+jf26JDf4KE/WIbLHPvqm8SCDYJs8kCimGmOXfGFYYjQkF72tVf7WIq33L7nElOkSxccoui+cWzKNVX3HxcXp1LliIAqlAAnFRKYUisK4c1p7dMfCLdLsZVC7JSj34iUl3mmjI7WmvN1RtY2q/uVW+t7BnohC5bJfm5pljEhTXudnvtfnprn5a2lbUWfhRhpgaAsZIVYowrpODpamkO3rgV5HFf2BGWfH3VHAp5/xXfj2uuO5PxFR5hAW/06nZYoEPkRk5tdq1eNbvWkseYQsPkpGh4Nw60/sXHo2VMkgzUkCbJwZ9z0+CzdAdOZgvvUW7Yx5R+Rok1j5tN04MNtC13r0Y/5ErxqNnfHJjNAZzFZJwcxBKcLbL0QZCwes/RGsuo6hq6SG+FwRMuQizknKGaw71TONvd8nZY5G8l35zblbwz5ldyJnBshPhsPfdvq7k7i/TX9UT2Tx7+BVBLAwQUAAAACAD9U11ddqah89EBAAC8DQAAEgAAAHdvcmQvbnVtYmVyaW5nLnhtbM2X306DMBTGX4U08dIVGGO4iN6ZaNQYMx+gg+NG0j+k7Ya78yl8AC99LJ/EgmNxZhGLIl6R9nyn/bX5mi8cnz4w6qxAqkzwGHkDFznAE5FmfB6ju+nZYYQcpQlPCRUcYrQGhU5PjosJX7IZSCNzzApcTYoYLbTOJxirZAGMqIHIgZvavZCMaDOUc1wImeZSJKCU6WQU+64bYkYyjso1yUxpSRJ9vWTOzug8jZFbSdiS6uwSVkCn6xyMakWo2Xk9k1l6VdZoWUO41NIVNYLMfOpucxKp6ybvXWUOcsa2k7MlpaC3/VN42JZeH5+38xdJPUvhfiPPb2T5yXhqauV0jMa+uc9isiB8Xl3oMHRLLd6IcbXWZ1Tv56jCFtQLghak/i9c6tOLLavvhS1Yh70YwI+iFqxBDw4wYC1IR704IBi2eVdhLw4YuW1e1rgHB4zGbd5V1IsDwuB77wrvxEhjxnh/kjEpJBkjdO9dHHiDfxUyVBQgL0FrkPt5fWvebrOmAr4VjPD9vENr3m7z5kszBPawnQZOoxtG1sDd5k6TG0Jr3m6z50s3jK1huw2fRjdE9sCdZlCTG46sedvnEK/yh3/MnZ0wqrevl+NlG/7w33XyBlBLAwQUAAAACAD9U11d4T5GEb4AAACfAQAAHAAAAHdvcmQvX3JlbHMvZG9jdW1lbnQueG1sLnJlbHOtkM0KwjAQhF8l7N2m9iAijV5E8Cr1AWK6/cFmE7JR7NsbEH8KHjx4nF3mm2HKzc0O4oqBe0cK5lkOAsm4uqdWwbHazZYgOGqq9eAIFYzIsFmXBxx0TBbues8iMYgVdDH6lZRsOrSaM+eR0qdxweqYZGil1+asW5RFni9k+GTAlCn2tYKwr+cgqtHjL2zXNL3BrTMXixS/REiO45Dqi0qHFqOCh84SB+T3+OKf8XSxJwxp2HeD1+lZQk6GXd8BUEsBAh4DFAAAAAgA/VNdXf/HIZcnAQAAnwMAABMAAAAAAAAAAQAAAICBAAAAAFtDb250ZW50X1R5cGVzXS54bWxQSwECHgMUAAAACAD9U11dkUG6kOEAAABMAgAACwAAAAAAAAABAAAAgIFYAQAAX3JlbHMvLnJlbHNQSwECHgMUAAAACAD9U11dl+gUsjEBAADMAQAAEQAAAAAAAAABAAAAgIFiAgAAZG9jUHJvcHMvY29yZS54bWxQSwECHgMUAAAACAD9U11dOZ8IT6YAAADnAAAAEAAAAAAAAAABAAAAgIHCAwAAZG9jUHJvcHMvYXBwLnhtbFBLAQIeAxQAAAAIAANUXV2beJk0XgUAAKIsAAARAAAAAAAAAAEAAACAgZYEAAB3b3JkL2RvY3VtZW50LnhtbFBLAQIeAxQAAAAIAP1TXV2R052kxwMAAHYTAAAPAAAAAAAAAAEAAACAgSMKAAB3b3JkL3N0eWxlcy54bWxQSwECHgMUAAAACAD9U11ddqah89EBAAC8DQAAEgAAAAAAAAABAAAAgIEXDgAAd29yZC9udW1iZXJpbmcueG1sUEsBAh4DFAAAAAgA/VNdXeE+RhG+AAAAnwEAABwAAAAAAAAAAQAAAICBGBAAAHdvcmQvX3JlbHMvZG9jdW1lbnQueG1sLnJlbHNQSwUGAAAAAAgACAD9AQAAEBEAAAAA';
var LEAVE_REASONS_ = ['私用', '通院', '家族の用事', 'その他'];
function leaveDocDate_(day) {
  if (!day) return '　　年　　月　　日';
  var p = String(day).split('-');
  return Number(p[0]) + '年' + Number(p[1]) + '月' + Number(p[2]) + '日';
}
function leaveDocXml_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}
function leaveDoc_(store, user, p) {
  var rows = store.rows;
  var r = rows.find(function (x) { return x.type === 'request' && x.id === String(p.id || ''); });
  if (!r) throw Error('申請が見つかりません。');
  if (user.role !== 'admin' && r.userId !== user.id) throw Error('閲覧できません。');
  var who = rows.find(function (x) { return x.type === 'user' && x.id === r.userId; }) || {};
  var st = rows.find(function (x) { return x.id === 'settings'; }) || {};
  var today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd');
  var L = leaveSummary_(rows, today)[r.userId] || {};
  var d = Number(r.days) === 0.5 ? 0.5 : 1;
  var approved = r.status === '承認';
  var taken = Number(L.takenThisYear || 0), bal = Number(L.balance || 0);
  var used = approved ? leaveHalf_(Math.max(0, taken - d)) : taken;   // 今回より前のぶん（今年度）
  var remain = approved ? bal : leaveHalf_(bal - d);                  // 今回を引いた残り
  var box = function (on, t) { return (on ? '■ ' : '□ ') + t; };
  var kind = [box(d === 1, '全日'), box(d === 0.5 && r.half !== 'pm', '午前半休'),
    box(d === 0.5 && r.half === 'pm', '午後半休'), '□ 時間単位（　　時　　分〜　　時　　分）'].join('　');
  var reason = String(r.reason || '');
  var reasonTxt = ['私用', '通院', '家族の用事'].map(function (x) { return box(reason === x, x); }).join('　')
    + '　' + box(reason === 'その他', 'その他（' + (reason === 'その他' && r.reasonOther ? r.reasonOther : '　　　　　　　') + '）');
  var wd = ['日', '月', '火', '水', '木', '金', '土'][new Date(r.day + 'T12:00:00+09:00').getDay()];
  var one = leaveDocDate_(r.day) + '（' + wd + '）';
  var map = {
    FACILITY: st.facility || '',
    APPLY_DATE: leaveDocDate_(r.appliedOn || ''),
    NAME: who.name || '',
    DEPT: [st.facility || '', who.jobTitle || ''].filter(function (x) { return x; }).join('　'),
    PERIOD: one + '〜' + one,
    DAYS: String(d),
    KIND: kind,
    REASON: reasonTxt,
    CONTACT: r.contact || '',
    HANDOVER: r.handover || '',
    GRANT: (L.lastDays == null ? '' : String(L.lastDays)),
    USED: String(used),
    THIS: String(d),
    REMAIN: String(remain),
    APPROVE: box(approved, '承認') + '　□ 時季変更',
    APPROVE_DATE: approved ? leaveDocDate_(r.reviewedOn || '') : '　　年　　月　　日',
    NOTE: r.reply || ''
  };
  var blobs = Utilities.unzip(Utilities.newBlob(Utilities.base64Decode(LEAVE_DOC_TPL_), 'application/zip', 'tpl.zip'));
  var out = blobs.map(function (b) {
    if (b.getName() !== 'word/document.xml') return b;
    var xml = b.getDataAsString('UTF-8').replace(/\{\{([A-Z_]+)\}\}/g, function (m, k) { return leaveDocXml_(map[k]); });
    return Utilities.newBlob(xml, 'application/xml', 'word/document.xml');
  });
  var name = '有給休暇申請書_' + (who.name || '') + '_' + r.day + '.docx';
  var zip = Utilities.zip(out, name);
  return { name: name, b64: Utilities.base64Encode(zip.getBytes()) };
}



/* ===== 有給申請の通知メール =====
   職員が有給を申請したら、管理者へメールで知らせます。
   送り先は設定画面の「有給申請の通知先メール」（カンマ区切りで複数可）。空ならスクリプト プロパティ NOTIFY_EMAIL、それも無ければアプリの持ち主のアドレスです。
   メールが送れなくても申請そのものは通ります。 */
/** 通知の送り先。設定画面の「有給申請の通知先メール」→ スクリプト プロパティ NOTIFY_EMAIL → アプリの持ち主 の順に使います。 */
function leaveNotifyTo_(rows) {
  let st = null;
  try { st = (rows || openStore_().rows).find(function (x) { return x.id === 'settings'; }); } catch (e) {}
  const fromApp = String((st && st.notifyEmail) || '').trim();
  if (fromApp) return fromApp;
  const set = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  return String(set || Session.getEffectiveUser().getEmail() || '').trim();
}
function leaveNotify_(rows, user, r) {
  try {
    const to = leaveNotifyTo_(rows);
    if (!to) return;
    const st = rows.find(function (x) { return x.id === 'settings'; }) || {};
    const wd = ['日', '月', '火', '水', '木', '金', '土'][new Date(r.day + 'T12:00:00+09:00').getDay()];
    const len = Number(r.days) === 0.5 ? (r.half === 'pm' ? '半休・後半（午後）' : '半休・前半（午前）') : '1日';
    const reason = r.reason === 'その他' ? 'その他（' + r.reasonOther + '）' : (r.reason || '—');
    let url = '';
    try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
    const body = [
      (user.name || '') + ' さんから有給の申請がありました。',
      '',
      '日付：' + r.day + '（' + wd + '）',
      '日数：' + len,
      '理由：' + reason,
      r.note ? 'ひとこと：' + r.note : '',
      '',
      'シフト管理アプリの「有給申請の確認」から承認・却下してください。',
      url
    ].filter(function (x, i, a) { return x !== '' || (i > 0 && a[i - 1] !== ''); }).join('\n');
    MailApp.sendEmail({
      to: to,
      subject: '【' + (st.facility || 'シフト管理') + '】有給申請：' + (user.name || '') + ' ' + r.day,
      body: body,
      name: 'シフト管理'
    });
  } catch (e) {
    console.warn('有給申請の通知メールを送れませんでした: ' + (e && e.message));
  }
}

/** 通知メールの確認用。エディタから一度実行すると、メール送信の許可を求められます。 */
function leaveNotifyTest() {
  MailApp.sendEmail(leaveNotifyTo_(), '【シフト管理】有給申請の通知テスト',
    '有給申請があったときに、このアドレスへお知らせが届きます。');
  Logger.log('送信先: ' + leaveNotifyTo_() + ' ／ 今日あと送れる通数: ' + MailApp.getRemainingDailyQuota());
}


/* ===== ログインID（苗字） =====
   ログインIDは苗字などの日本語も使えます。全角・半角や前後の空白の違いは同じものとして扱います。 */
function loginNorm_(v) {
  return String(v == null ? '' : v).normalize('NFKC').replace(/\s+/g, '').toLowerCase();
}
function loginCheck_(rows, value, selfId) {
  const id = String(value == null ? '' : value).normalize('NFKC').replace(/\s+/g, '');
  if (!id || id.length > 20) throw Error('ログインIDは1〜20文字で入力してください（空白は使えません）。');
  if (/[<>"'&\\]/.test(id)) throw Error('ログインIDに使えない記号が入っています。');
  const key = loginNorm_(id);
  if (rows.some(function (x) { return x.type === 'user' && x.id !== selfId && loginNorm_(x.login) === key; })) {
    throw Error('そのログインIDはほかの職員が使っています。同じ苗字の方は「野口2」のように区別してください。');
  }
  return id;
}
/** 管理者がログインIDだけを変更します。 */
function loginIdSave_(store, user, p) {
  const before = store.rows.find(function (x) { return x.type === 'user' && x.id === String(p.id || ''); });
  if (!before) throw Error('職員が見つかりません。');
  expect_(before, p.version);
  const login = loginCheck_(store.rows, p.login, before.id);
  if (login === before.login) return {};
  auditPut_(store, user, 'ログインID変更', Object.assign({}, before, { login: login }), before);
  return { login: login };
}
/** 【一度だけ実行】職員のログインIDを苗字（氏名の空白より前）にそろえます。
   氏名に空白がない人・苗字が重なる人は変えずに残し、ログに出します（管理画面から個別に設定してください）。 */
function setLoginIdsToSurname() {
  return locked_(function () {
    const store = openStore_();
    const actor = store.rows.find(function (x) { return x.type === 'user' && x.role === 'admin'; }) || { id: 'system' };
    const users = store.rows.filter(function (x) { return x.type === 'user'; });
    const count = {};
    users.forEach(function (u) {
      const sur = String(u.name || '').trim().split(/[\s　]+/)[0];
      if (String(u.name || '').trim().split(/[\s　]+/).length > 1) count[loginNorm_(sur)] = (count[loginNorm_(sur)] || 0) + 1;
    });
    const log = [];
    users.forEach(function (u) {
      const parts = String(u.name || '').trim().split(/[\s　]+/);
      if (parts.length < 2) { log.push('そのまま（氏名に空白なし）: ' + u.name + ' → ' + u.login); return; }
      const sur = parts[0].normalize('NFKC');
      if (count[loginNorm_(sur)] > 1) { log.push('そのまま（苗字が重複）: ' + u.name + ' → ' + u.login); return; }
      const clash = store.rows.some(function (x) { return x.type === 'user' && x.id !== u.id && loginNorm_(x.login) === loginNorm_(sur); });
      if (clash) { log.push('そのまま（同じIDの人がいる）: ' + u.name + ' → ' + u.login); return; }
      if (u.login === sur) { log.push('変更なし: ' + u.name + ' → ' + sur); return; }
      auditPut_(store, actor, 'ログインIDを苗字に変更', Object.assign({}, u, { login: sur }), u);
      log.push('変更: ' + u.name + ' ' + u.login + ' → ' + sur);
    });
    store.flush();
    Logger.log(log.join('\n'));
    return log;
  });
}


/* ============================================================
 * 勤務形態一覧表（Excel）
 *   ひな型 _ひな型_勤務形態一覧表.xlsx に、画面で計算した職種ごとの1日〜28日の時間を入れます。
 *   できたファイルは、ひな型のフォルダの「年」フォルダに保存し、画面にもそのまま返します。
 * ========================================================== */
var KINMU_TPL_ = '_ひな型_勤務形態一覧表.xlsx';
// 前年度の利用者数を数えるときに読むGHAIのデータ（スプレッドシート）
var KINMU_GHAI_ID_ = '1S_tly9wm7Tq0M9fJz1Ri_wjoo-x_JMoh1V8jni402tM';
var KINMU_COLS_ = (function () {
  var a = [];
  for (var i = 0; i < 28; i++) {
    var n = 5 + i;
    a.push(n <= 26 ? String.fromCharCode(64 + n) : 'A' + String.fromCharCode(64 + n - 26));
  }
  return a;
})();
var KINMU_SLOTS_ = {
  '管理者': [11], 'サービス管理責任者': [12, 13], '生活支援員': [14, 15, 16, 17],
  '世話人': [19, 20, 21, 22, 23, 24, 25, 26, 27], '夜間勤務': [29, 30, 31, 32, 33, 34], '看護職員': [35, 36]
};

function kinmuConfigSave_(store, user, p) {
  var before = store.find('kinmuConfig');
  var staff = {};
  Object.keys(p.staff || {}).slice(0, 100).forEach(function (id) {
    var s = p.staff[id] || {};
    staff[text_(id, 100)] = {
      kubun: ['A', 'B', 'C', 'D'].indexOf(s.kubun) >= 0 ? s.kubun : '',
      experience: text_(s.experience || '', 20),
      kenmu: text_(s.kenmu || '', 40),
      night: s.night === 'no' ? 'no' : 'auto',
      skip: !!s.skip,
      allocs: (Array.isArray(s.allocs) ? s.allocs : []).slice(0, 3).map(function (a) {
        return {
          job: Object.keys(KINMU_SLOTS_).indexOf(a.job) >= 0 && a.job !== '夜間勤務' ? a.job : '世話人',
          hours: (a.hours === '' || a.hours == null) ? '' : number_(a.hours, 0, 24),
          days: ['all', 'full', 'weekday', 'weekend', 'alwaysWeekday', 'always'].indexOf(a.days) >= 0 ? a.days : 'all',
          kenmu: text_(String(a.kenmu || ''), 40)
        };
      })
    };
  });
  auditPut_(store, user, '勤務形態一覧表の設定', { id: 'kinmuConfig', type: 'kinmuConfig', staff: staff }, before);
  return {};
}

// 式の答えを前もって計算して書き込みます（プレビューや保護ビューでも数字が出るように）
function kinmuCalc_(x) {
  var vals = {}, forms = {}, m;
  var re = /<c r="([A-Z]+\d+)"([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g;
  while ((m = re.exec(x))) {
    var body = m[4] || '';
    var f = /<f>([^<]*)<\/f>/.exec(body);
    if (f) { forms[m[1]] = f[1].replace(/&amp;/g, '&'); continue; }
    if (/t="(s|inlineStr|str)"/.test(m[2])) continue;
    var v = /<v>([^<]*)<\/v>/.exec(body);
    if (v && v[1] !== '' && isFinite(Number(v[1]))) vals[m[1]] = Number(v[1]);
  }
  var memo = {}, busy = {};
  function colN(s) { var n = 0; for (var i = 0; i < s.length; i++) n = n * 26 + s.charCodeAt(i) - 64; return n; }
  function colS(n) { var s = ''; while (n > 0) { var r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; }
  function V(r) { r = r.replace(/\$/g, ''); return (r in forms) ? calc(r) : (vals[r] || 0); }
  function R(a, b) {
    var ma = /([A-Z]+)(\d+)/.exec(a.replace(/\$/g, '')), mb = /([A-Z]+)(\d+)/.exec(b.replace(/\$/g, '')), out = [];
    for (var c = colN(ma[1]); c <= colN(mb[1]); c++) for (var rr = +ma[2]; rr <= +mb[2]; rr++) out.push(V(colS(c) + rr));
    return out;
  }
  function flat(a) { var o = []; for (var i = 0; i < a.length; i++) o = o.concat(a[i]); return o; }
  function rnd(v, d, mode) {
    var k = Math.pow(10, d || 0), a = Math.abs(v) * k;
    a = mode === 'up' ? Math.ceil(a - 1e-9) : mode === 'down' ? Math.floor(a + 1e-9) : Math.round(a + 1e-9);
    return (v < 0 ? -a : a) / k;
  }
  var F = {
    SUM: function () { return flat(arguments).reduce(function (s, n) { return s + (Number(n) || 0); }, 0); },
    ROUND: function (v, d) { return rnd(v, d, ''); },
    ROUNDUP: function (v, d) { return rnd(v, d, 'up'); },
    ROUNDDOWN: function (v, d) { return rnd(v, d, 'down'); }
  };
  function calc(r) {
    if (r in memo) return memo[r];
    if (busy[r]) return 0;
    busy[r] = 1;
    var js = forms[r]
      .replace(/(\$?[A-Z]+\$?\d+):(\$?[A-Z]+\$?\d+)/g, 'R("$1","$2")')
      .replace(/(^|[^"A-Z$])(\$?[A-Z]{1,3}\$?\d+)(?![\d"(])/g, '$1V("$2")')
      .replace(/\b(SUM|ROUNDUP|ROUNDDOWN|ROUND)\(/g, 'F.$1(');
    var val = 0;
    try { val = Number(new Function('V', 'R', 'F', 'return (' + js + ');')(V, R, F)); } catch (e) { val = 0; }
    if (!isFinite(val)) val = 0;
    memo[r] = Math.round(val * 1e9) / 1e9;
    return memo[r];
  }
  return x.replace(/<c r="([A-Z]+\d+)"([^>]*)>(<f>[^<]*<\/f>)(?:<v>[^<]*<\/v>|<v\/>)?/g, function (all, r, a, f) {
    return '<c r="' + r + '"' + a.replace(/\s+t="[^"]*"/g, '') + '>' + f + '<v>' + calc(r) + '</v>';
  });
}

/* ---------- 前年度の利用者数（GHAIの入居者・記録から数えます） ---------- */
var KINMU_LEVELS_ = ['区分6', '区分5', '区分4', '区分3', '区分2', 'その他'];
function kinmuGhaiDb_() {
  var id = PropertiesService.getScriptProperties().getProperty('GHAI_DB_ID') || KINMU_GHAI_ID_;
  var sh = SpreadsheetApp.openById(id).getSheetByName('_GH_AI_DATA');
  if (!sh) throw new Error('GHAIのデータが見つかりません。');
  var last = sh.getLastRow();
  if (last < 2) return {};
  var rows = sh.getRange(2, 1, last - 1, 2).getValues()
    .filter(function (r) { return r[1] !== ''; })
    .sort(function (a, b) { return Number(a[0]) - Number(b[0]); });
  return rows.length ? JSON.parse(rows.map(function (r) { return String(r[1]); }).join('')) : {};
}
function kinmuAddDay_(s, n) {
  var d = new Date(s + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
/**
 * fy年度（fy年4月〜翌年3月）の住居ごと・月ごとの延べ人数と実人数を数えます。
 * 入居日は数え、退居日は数えません。外泊・入院が2日以上続いたときは、
 * 前の日も外泊・入院だった日（＝一日中ホームに居なかった日）だけを外します。
 */
function kinmuUsageCalc_(fy) {
  fy = Number(fy);
  if (!(fy >= 2000 && fy <= 2100)) throw new Error('年度が不正です。');
  var db = kinmuGhaiDb_();
  var from = fy + '-04-01', to = (fy + 1) + '-03-31';
  var rec = db.records || {};
  function away(day, rid) {
    var r = rec[day + '_' + rid];
    var it = (r && r.items) || {};
    return it['外泊'] === '外泊' || it['入院'] === '入院';
  }
  var houses = {}, order = [];
  (db.buildings || []).forEach(function (b) {
    houses[b.id] = { name: String(b.name || ''), nobe: [0,0,0,0,0,0,0,0,0,0,0,0], seen: {} };
    order.push(b.id);
  });
  var none = { name: '住居未設定', nobe: [0,0,0,0,0,0,0,0,0,0,0,0], seen: {} };
  var levels = {}; KINMU_LEVELS_.forEach(function (k) { levels[k] = 0; });
  var excluded = 0;
  (db.residents || []).forEach(function (r) {
    var s = String(r.serviceStartDate || ''), e = String(r.serviceEndDate || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(s) || s > to) return;
    var h = houses[r.buildingId] || none;
    var m = /区分([2-6])/.exec(String(r.supportLevel || ''));
    var lv = m ? '区分' + m[1] : 'その他';
    for (var d = s < from ? from : s; d <= to; d = kinmuAddDay_(d, 1)) {
      if (e && d >= e) break;
      if (away(kinmuAddDay_(d, -1), r.id) && away(d, r.id)) { excluded++; continue; }
      var mi = (Number(d.slice(5, 7)) + 8) % 12;
      h.nobe[mi]++; levels[lv]++;
      h.seen[mi + '|' + r.id] = 1; h.seen['y|' + r.id] = 1;
    }
  });
  function pack(h) {
    var real = [0,0,0,0,0,0,0,0,0,0,0,0], year = 0;
    Object.keys(h.seen).forEach(function (k) {
      var p = k.split('|')[0];
      if (p === 'y') year++; else real[Number(p)]++;
    });
    return { name: h.name, nobe: h.nobe, real: real, realYear: year };
  }
  var list = order.map(function (id) { return pack(houses[id]); });
  if (none.nobe.some(function (v) { return v; })) list.push(pack(none));
  var keys = Object.keys(rec).sort();
  return { fy: fy, houses: list, levels: levels, excluded: excluded,
    firstRecord: keys.length ? keys[0].slice(0, 10) : '',
    days: Math.round((Date.UTC(fy + 1, 3, 1) - Date.UTC(fy, 3, 1)) / 864e5) };
}
function kinmuNum_(v, max) {
  var n = Number(v);
  return isFinite(n) && n >= 0 ? Math.min(n, max) : 0;
}
function kinmuUsageClean_(u) {
  u = u || {};
  var lv = {};
  KINMU_LEVELS_.forEach(function (k) { lv[k] = Math.round(kinmuNum_((u.levels || {})[k], 999) * 100000) / 100000; });
  return {
    capacity: kinmuNum_(u.capacity, 999),
    openDays: kinmuNum_(u.openDays, 366),
    levels: lv,
    houses: (Array.isArray(u.houses) ? u.houses : []).slice(0, 6).map(function (h) {
      var arr = function (a) { return [0,1,2,3,4,5,6,7,8,9,10,11].map(function (i) { return Math.round(kinmuNum_((a || [])[i], 99999)); }); };
      return { name: text_(String(h.name || ''), 60), cap: kinmuNum_(h.cap, 99), days: kinmuNum_(h.days, 366),
        nobe: arr(h.nobe), real: arr(h.real), realYear: Math.round(kinmuNum_(h.realYear, 9999)) };
    })
  };
}
function kinmuUsageSave_(store, user, p) {
  var fy = String(Number(p.fy));
  if (!/^\d{4}$/.test(fy)) throw new Error('年度が不正です。');
  var before = store.find('kinmuUsage');
  var all = Object.assign({}, (before && before.years) || {});
  all[fy] = kinmuUsageClean_(p.usage);
  auditPut_(store, user, '前年度の利用者数', { id: 'kinmuUsage', type: 'kinmuUsage', years: all }, before);
  return {};
}
function kinmuRoundUp1_(v) { return Math.ceil(Math.round(v * 1e9) / 1e8 - 1e-9) / 10; }
/** 一覧表（1枚目）と前年度利用者数のシートに書き込みます */
function kinmuFillUsage_(tpl, p, ym) {
  if (!p.usage) return;
  var u = kinmuUsageClean_(p.usage);
  var fy = (Number(ym.slice(5, 7)) >= 4 ? Number(ym.slice(0, 4)) : Number(ym.slice(0, 4)) - 1) - 1;
  var total = 0;
  u.houses.forEach(function (h) { h.nobe.forEach(function (v) { total += v; }); });
  var avg = u.openDays ? kinmuRoundUp1_(total / u.openDays) : 0;
  var path = 'xl/worksheets/sheet1.xml', x = tpl[path];
  if (u.capacity) { x = paySet_(x, 'F6', u.capacity, false); x = paySet_(x, 'AJ50', u.capacity, false); x = paySet_(x, 'AJ51', u.capacity, false); }
  x = paySet_(x, 'T6', avg, false);
  x = paySet_(x, 'AI6', kinmuRoundUp1_(avg / 6), false);
  KINMU_LEVELS_.forEach(function (k, i) { x = paySet_(x, 'F' + (50 + i), u.levels[k] || '', false); });
  tpl[path] = x;
  var wb = tpl['xl/workbook.xml'];
  var cols = 'BCDEFGHIJKLM';
  for (var i = 0; i < 3; i++) {
    var sp = 'xl/worksheets/sheet' + (i + 2) + '.xml', s = tpl[sp];
    if (!s) continue;
    var h = u.houses[i];
    var tab = '前年度利用者数' + (i + 1);
    if (!h) { wb = wb.replace(new RegExp('(<sheet [^>]*name="' + tab + '"[^>]*?)state="visible"'), '$1state="hidden"'); continue; }
    s = paySet_(s, 'A2', '【共同生活援助】（住居別）　令和' + (fy - 2018) + '年度  利用者の状況', true);
    s = paySet_(s, 'B8', '令和' + (fy - 2018) + '年', true);
    s = paySet_(s, 'K8', '令和' + (fy - 2017) + '年', true);
    s = paySet_(s, 'B17', '令和' + (fy - 2018) + '年', true);
    s = paySet_(s, 'K17', '令和' + (fy - 2017) + '年', true);
    if (p.facility) s = paySet_(s, 'K3', String(p.facility).slice(0, 100), true);
    s = paySet_(s, 'K4', h.name, true);
    s = paySet_(s, 'M5', h.cap || '', false);
    for (var m = 0; m < 12; m++) {
      s = paySet_(s, cols[m] + '10', h.real[m] || '', false);
      s = paySet_(s, cols[m] + '19', h.nobe[m] || '', false);
    }
    s = paySet_(s, 'N10', h.realYear || '', false);
    s = paySet_(s, 'B29', h.days || u.openDays || '', false);
    tpl[sp] = kinmuCalc_(s);
    var nm = ('前年度利用者数(' + h.name + ')').replace(/[\\\/\?\*\[\]:'"<>&]/g, '').slice(0, 31);
    wb = wb.split("'" + tab + "'").join("'" + nm + "'").split('name="' + tab + '"').join('name="' + nm + '"');
  }
  tpl['xl/workbook.xml'] = wb;
}

/* ---------- 訪問看護の日（GHAIで「訪問看護の対象」にチェックした利用者のぶんだけ） ---------- */
function kinmuWeekStart_(s) {
  var d = new Date(s + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() - d.getUTCDay());
  return d.getTime();
}
/** 1日〜28日のうち、訪問看護があった（ある）日を true にして返します。記録が「有」の日、記録が無い日は他施設の利用に登録した曜日で判断します。 */
function kinmuNurseDays_(ym) {
  var db;
  try { db = kinmuGhaiDb_(); } catch (e) { return []; }
  var rec = db.records || {}, ex = db.externalServiceExceptions || {};
  // 他施設利用の登録で「勤務形態一覧表に〇を付ける」にチェックした予定だけを使います。
  // チェックの欄が無い前の登録は、利用者の「訪問看護の対象」が付いていれば、訪問看護の予定を使います。
  var flagged = function (r, sv) {
    if (!sv) return false;
    if (typeof sv.kinmuNurse === 'boolean') return sv.kinmuNurse;
    return !!r.visitNurse && String(sv.type || '') === '訪問看護';
  };
  var targets = (db.residents || []).filter(function (r) {
    var svs = r.externalServices || [];
    return svs.some(function (sv) { return flagged(r, sv); }) || (!!r.visitNurse && !svs.some(function (sv) { return String(sv.type || '') === '訪問看護'; }));
  });
  var out = [];
  for (var i = 0; i < 28; i++) {
    var d = ym + '-' + ('0' + (i + 1)).slice(-2);
    var wd = new Date(d + 'T00:00:00Z').getUTCDay();
    out[i] = targets.some(function (r) {
      var s = String(r.serviceStartDate || ''), e = String(r.serviceEndDate || '');
      if (s && d < s) return false;
      if (e && d >= e) return false;
      var v = (((rec[d + '_' + r.id] || {}).items) || {})['訪問看護'];
      if (v === '有') return true;
      if (v === '無' || v === '休') return false;
      return (r.externalServices || []).some(function (sv) {
        if (!flagged(r, sv)) return false;
        if ((sv.weekdays || []).map(Number).indexOf(wd) < 0) return false;
        if (ex[r.id + '|' + sv.id + '|' + d]) return false;
        var f = sv.frequency || 'weekly';
        if (f === 'biweekly') {
          var w = Math.floor((kinmuWeekStart_(d) - kinmuWeekStart_(sv.anchorDate || d)) / (7 * 864e5));
          return w >= 0 && w % 2 === 0;
        }
        if (f === 'monthly') {
          var mw = Number(sv.monthWeek || 1);
          if (mw === -1) return kinmuAddDay_(d, 7).slice(5, 7) !== d.slice(5, 7);
          return Math.ceil(Number(d.slice(8, 10)) / 7) === mw;
        }
        return true;
      });
    });
  }
  return out;
}
function kinmuBook_(p) {
  var ym = String(p.ym || '').slice(0, 7);
  if (!/^\d{4}-\d{2}$/.test(ym)) throw new Error('対象月を選んでください。');
  var tpl = payUnzip_(payTemplate_(KINMU_TPL_));
  var path = 'xl/worksheets/sheet1.xml';
  var x = tpl[path];
  if (!x) throw new Error('ひな型のシートが読めませんでした。');
  var y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7));
  x = paySet_(x, 'J4', '（　R' + (y - 2018) + '年 ' + m + '月分）', true);
  if (p.facility) x = paySet_(x, 'AJ3', String(p.facility).slice(0, 100), true);
  for (var i = 0; i < 28; i++) {
    var dow = new Date(Date.UTC(y, m - 1, i + 1)).getUTCDay();
    x = paySet_(x, KINMU_COLS_[i] + '10', PAY_WEEK_[dow], true);
  }
  var used = {}, over = [];
  (Array.isArray(p.rows) ? p.rows : []).slice(0, 60).forEach(function (r) {
    var job = String(r.job || '');
    var slots = KINMU_SLOTS_[job];
    used[job] = used[job] || 0;
    var row = slots ? slots[used[job]] : null;
    if (!row) { over.push(String(r.name || '') + '（' + job + '）'); return; }
    used[job]++;
    x = paySet_(x, 'B' + row, String(r.kubun || '').slice(0, 2), true);
    x = paySet_(x, 'C' + row, String(r.name || '').slice(0, 40), true);
    x = paySet_(x, 'D' + row, String(r.place || '').slice(0, 60), true);
    for (var i = 0; i < 28; i++) {
      var v = (r.days || [])[i];
      if (v === '' || v == null || v === 0) x = paySet_(x, KINMU_COLS_[i] + row, '', false);
      else if (typeof v === 'number' && isFinite(v)) x = paySet_(x, KINMU_COLS_[i] + row, Math.round(v * 10) / 10, false);
      else x = paySet_(x, KINMU_COLS_[i] + row, String(v).slice(0, 4), true);
    }
    x = paySet_(x, 'AJ' + row, String(r.license || '').slice(0, 30), true);
    x = paySet_(x, 'AK' + row, String(r.experience || '').slice(0, 20), true);
    x = paySet_(x, 'AL' + row, String(r.kenmu || '').slice(0, 40), true);
  });
  // 看護職員の行：訪問看護の日に〇（GHAIで「訪問看護の対象」にチェックした利用者の訪問看護の日）
  var nd = kinmuNurseDays_(ym);
  if (nd.some(Boolean)) {
    var nrow = (KINMU_SLOTS_['看護職員'] || [])[used['看護職員'] || 0];
    if (nrow) {
      x = paySet_(x, 'C' + nrow, '訪問看護', true);
      for (var ni = 0; ni < 28; ni++) x = paySet_(x, KINMU_COLS_[ni] + nrow, nd[ni] ? '〇' : '', !!nd[ni]);
    }
  }
  if (over.length) {
    throw new Error('ひな型の行が足りません：' + over.join('、') + '。配分を見直すか、ひな型の行を増やしてください。');
  }
  // 前年度の利用者数（定員・平均利用者数・区分ごとの人数・住居ごとのシート）
  tpl[path] = x;
  kinmuFillUsage_(tpl, p, ym);
  x = tpl[path];
  // 式の答えも書き込みます（開いてすぐ数字が出るように）
  x = kinmuCalc_(x);
  tpl[path] = x;
  var name = ym + '_勤務形態一覧表.xlsx';
  var blob = payZip_(tpl, name);
  var folder = payYearFolder_(payFolderOf_(KINMU_TPL_), ym.slice(0, 4));
  var saved = paySave_(folder, blob);
  return { name: name, url: saved && saved.url };
}

/* ============================================================
 * 打刻忘れのお知らせ（メール）
 *  ・15分ごとに動きます（punchReminderInstall を一度実行すると時間トリガーが入ります）。
 *  ・出勤：予定の開始から「本人へ○分」たっても出勤が無ければ本人へ、「管理者へ○分」で管理者へ。
 *  ・退勤：予定の終了から○分たっても退勤が無ければ本人へ、さらに30分たっても無ければ管理者へ。
 *  ・休みの日（時刻のある予定が無い日）は送りません。宿直は翌朝の終了時刻で見ます。
 *  ・同じお知らせは1回だけ送ります。
 * ========================================================== */
function punchReminder() {
  const rows = openStore_().rows;
  const st = rows.find(function (x) { return x.id === 'settings'; }) || {};
  if (st.remindOn === 'no') return [];
  const inMin = Number(st.remindInMin) || 15;
  const adminMin = Number(st.remindAdminMin) || 30;
  const outMin = Number(st.remindOutMin) || 30;
  const now = Date.now();
  const today = jst_(now);
  const days = [prevDay_(today), today];
  const sent = [];
  const props = PropertiesService.getScriptProperties();
  const once = function (key) {
    const k = 'reminded:' + key;
    if (props.getProperty(k)) return false;
    props.setProperty(k, String(now));
    return true;
  };
  let url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  const facility = st.facility || 'シフト管理';
  const hm = function (ms) { return Utilities.formatDate(new Date(ms), 'Asia/Tokyo', 'M/d HH:mm'); };
  const send = function (to, subject, lines) {
    if (!to) return;
    try {
      MailApp.sendEmail({ to: to, subject: '【' + facility + '】' + subject, body: lines.concat(['', url]).join('\n'), name: 'シフト管理' });
      sent.push(to + ' ' + subject);
    } catch (e) { console.warn('打刻忘れのお知らせを送れませんでした: ' + (e && e.message)); }
  };
  const adminTo = leaveNotifyTo_(rows);

  rows.filter(function (x) { return x.type === 'user' && x.active !== false; }).forEach(function (u) {
    days.forEach(function (day) {
      let sp = null;
      try { sp = planSpan_(rows, u, day); } catch (e) { sp = null; }
      if (!sp) return;
      const recs = rows.filter(function (x) { return x.type === 'attendance' && x.active !== false && x.userId === u.id && x.day === day; });
      const window3h = 3 * 3600000;
      if (!recs.length) {
        if (now >= sp.start + inMin * 60000 && now < sp.start + inMin * 60000 + window3h && u.email && once('in:' + u.id + ':' + day)) {
          send(u.email, '出勤の打刻がまだです', [u.name + ' さん', '', day + ' の予定（' + hm(sp.start) + '〜' + hm(sp.end) + '）の出勤の打刻がまだありません。',
            '出勤しているときは、シフト管理アプリで「出勤」を押してください。', '休みに変わっているときは、管理者に伝えてください。']);
        }
        if (now >= sp.start + adminMin * 60000 && now < sp.start + adminMin * 60000 + window3h && once('inA:' + u.id + ':' + day)) {
          send(adminTo, '出勤の打刻がありません：' + u.name, [u.name + ' さんの ' + day + ' の予定（' + hm(sp.start) + '〜' + hm(sp.end) + '）の出勤の打刻がまだありません。',
            '予定どおり働いていた場合は、勤怠管理の「打刻忘れ」から「予定どおり」で入れられます。']);
        }
        return;
      }
      const open = recs.find(function (x) { return x.end == null; });
      if (!open) return;
      if (now >= sp.end + outMin * 60000 && now < sp.end + outMin * 60000 + window3h && u.email && once('out:' + u.id + ':' + day)) {
        send(u.email, '退勤の打刻がまだです', [u.name + ' さん', '', day + ' の予定（' + hm(sp.start) + '〜' + hm(sp.end) + '）の退勤の打刻がまだありません。',
          'もう仕事を終えているときは、シフト管理アプリで「退勤」を押してください。']);
      }
      if (now >= sp.end + (outMin + 30) * 60000 && now < sp.end + (outMin + 30) * 60000 + window3h && once('outA:' + u.id + ':' + day)) {
        send(adminTo, '退勤の打刻がありません：' + u.name, [u.name + ' さんの ' + day + ' の予定（' + hm(sp.start) + '〜' + hm(sp.end) + '）の退勤の打刻がまだありません。',
          '予定どおりに終わっていた場合は、勤怠管理の「打刻忘れ」から「予定どおり」で退勤を入れられます。']);
      }
    });
  });

  // 3日より前のお知らせ済みの印と、期限の切れた「ログインしたまま」を片づけます。
  try {
    const all = props.getProperties();
    Object.keys(all).forEach(function (k) {
      if (k.indexOf('reminded:') === 0 && Number(all[k]) < now - 3 * 86400000) props.deleteProperty(k);
      if (k.indexOf('remember:') === 0) {
        try { if (JSON.parse(all[k]).expires < now) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
      }
    });
  } catch (e) {}
  return sent;
}
function prevDay_(day) {
  const d = new Date(Date.parse(day + 'T12:00:00+09:00') - 86400000);
  return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
}

/** 打刻忘れのお知らせを始めます。エディタからこの関数を一度だけ実行してください（Googleの許可を求められます）。 */
function punchReminderInstall() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'punchReminder') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('punchReminder').timeBased().everyMinutes(15).create();
  Logger.log('打刻忘れのお知らせを15分ごとに確かめるようにしました。今日あと送れるメール：' + MailApp.getRemainingDailyQuota() + '通');
}
