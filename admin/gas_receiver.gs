/**
 * 旅の会話ロールプレイ — 学習ログ受信スクリプト（Google Apps Script）
 *
 * アプリ（index.html）の flushEvents() / beaconEvents() が送る JSON を受け取り、
 * スプレッドシートの「events」シートに 1 イベント = 1 行で追記する。
 *
 * 使い方
 *  1. 新しい Google スプレッドシートを作る → 拡張機能 → Apps Script
 *  2. このファイルの中身を Code.gs に貼り付けて保存
 *  3. testPost を一度実行して権限を承認し、events シートに 2 行入ることを確認
 *  4. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」
 *       実行ユーザー: 自分 / アクセスできるユーザー: 全員
 *  5. 発行された .../exec の URL を index.html の EV_ENDPOINT に入れる
 *     （同意画面を実装するまでは state.consent が false なので送信されない）
 *
 * 受信形式
 *  { app: "hanaseru-roleplay", code: "T26A-014", client: "8w86wdnfcafz",
 *    events: [ { seq, v, ts, d, type, ... }, ... ] }
 *
 * 重複防止: 端末（client）ごとに受け取った最大 seq を記録し、それ以下は捨てる。
 * 応答の maxSeq をアプリが evSent として保存するので、再送しても二重にならない。
 */

var SHEET_NAME = 'events';

/* 記録先スプレッドシートの ID（URL の /d/ と /edit の間）。
   スプレッドシートの「拡張機能 → Apps Script」から作った場合は空のままでよい。
   Apps Script を単独で作った場合は ID を入れる。 */
var SPREADSHEET_ID = '';

/* 学習者コードの形式。授業で配るコードに合わせて変える（空にすると検査しない） */
var CODE_PATTERN = /^[A-Za-z0-9\-]{3,30}$/;

/* 1 回の送信で受け付ける最大件数（アプリ側は 300 件ずつ送る） */
var MAX_EVENTS = 500;

var COLS = [
  'received_at', 'code', 'client', 'seq', 'v', 'time_jst', 'd', 'type', 'sid',
  'n', 'mode', 'idx',
  'first_ok', 'picked', 'tries', 'skipped', 'rt_ms', 'sf_ms', 'hint', 'rec', 'replays',
  'said', 'ms', 'fast', 'norec',
  'level', 'prev',
  'score', 'ok', 'total', 'elapsed_s', 'active_s', 'reveals', 'fast5', 'review_n',
  'pos', 'len', 'why',
  'on', 'cver', 'ptype',
  'sf', 'ear', 'jp', 'spd', 'ts'
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.app !== 'hanaseru-roleplay') return reply_({ ok: false, error: 'app' });
    var code = String(body.code || '').trim();
    var client = String(body.client || '').trim();
    if (!client || (CODE_PATTERN && !CODE_PATTERN.test(code))) return reply_({ ok: false, error: 'code' });
    var events = Array.isArray(body.events) ? body.events.slice(0, MAX_EVENTS) : [];

    var props = PropertiesService.getScriptProperties();
    var key = 'max_' + client;
    var maxSeq = Number(props.getProperty(key) || 0);

    var now = new Date();
    var rows = [];
    events
      .filter(function (ev) { return ev && typeof ev.seq === 'number' && ev.seq > maxSeq; })
      .sort(function (a, b) { return a.seq - b.seq; })
      .forEach(function (ev) {
        var row = COLS.map(function (c) {
          if (c === 'received_at') return now;
          if (c === 'code') return code;
          if (c === 'client') return client;
          if (c === 'time_jst') return ev.ts ? Utilities.formatDate(new Date(ev.ts), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss') : '';
          var v = ev[c];
          if (v === undefined || v === null) return '';
          if (typeof v === 'object') return JSON.stringify(v);
          return v;
        });
        rows.push(row);
        if (ev.seq > maxSeq) maxSeq = ev.seq;
      });

    if (rows.length) {
      var sh = sheet_();
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, COLS.length).setValues(rows);
      props.setProperty(key, String(maxSeq));
    }
    return reply_({ ok: true, added: rows.length, maxSeq: maxSeq });
  } catch (err) {
    return reply_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* 動作確認用（ブラウザで /exec を開くと表示される） */
function doGet() {
  return reply_({ ok: true, app: 'hanaseru-roleplay', sheet: SHEET_NAME });
}

function sheet_() {
  var ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function reply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* エディタから実行して、受信〜追記〜重複防止を確かめる */
function testPost() {
  var ev = [
    { seq: 1, v: 1, ts: Date.now(), d: '2026-11-28', type: 'run_start', sid: 'test1', n: 2, mode: 'full', sf: true, ear: false, jp: true, spd: 1 },
    { seq: 2, v: 1, ts: Date.now(), d: '2026-11-28', type: 'choice', sid: 'test1', n: 2, mode: 'full', idx: 1, first_ok: false,
      picked: '서울에 가으려고 해요.', tries: 2, skipped: false, rt_ms: 4200, sf_ms: 3100, hint: true, rec: false, replays: 1,
      sf: true, ear: false, jp: true, spd: 1 }
  ];
  var payload = { app: 'hanaseru-roleplay', code: 'TEST-000', client: 'testclient', events: ev };
  var r1 = doPost({ postData: { contents: JSON.stringify(payload) } }).getContent();
  var r2 = doPost({ postData: { contents: JSON.stringify(payload) } }).getContent();
  Logger.log('1回目: ' + r1);   // added: 2
  Logger.log('2回目: ' + r2);   // added: 0（重複防止）
  PropertiesService.getScriptProperties().deleteProperty('max_testclient');
}
