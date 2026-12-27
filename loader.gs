/**
 * としょまち 読み込み役
 * Apps Script に貼るのはこれだけです。アプリ本体は GitHub から読み込みます。
 * キーや登録した本は、あなたの Google の中だけに保存されます。
 */
var SOURCE = 'https://raw.githubusercontent.com/hirom0606-boop/toshomachi/main/app.gs';

function doGet() { refresh_(); return app_().doGet(); }
function dailyCheck() { refresh_(); return app_().dailyCheck(); }
function api(name, args) { return app_().api(name, args); }

/** 最新の本体を取りに行く。取れない・壊れているときは、前回の版をそのまま使う */
function refresh_() {
  try {
    var res = UrlFetchApp.fetch(SOURCE, { muteHttpExceptions: true });
    var code = res.getContentText();
    if (res.getResponseCode() !== 200 || !/\/\/ END toshomachi\s*$/.test(code)) return;
    var props = PropertiesService.getScriptProperties();
    if (code === saved_(props)) return;
    build_(code); // 書き間違いがあれば、ここで止まり保存しない
    var parts = {}, n = 0;
    for (var i = 0; i < code.length; i += 2500) parts['APP_' + n++] = code.slice(i, i + 2500);
    parts.APP_COUNT = String(n);
    parts.APP_LENGTH = String(code.length);
    props.setProperties(parts);
  } catch (e) { console.error('更新できませんでした: ' + e); }
}

function saved_(props) {
  var p = props.getProperties(), out = '';
  for (var i = 0; i < Number(p.APP_COUNT || 0); i++) out += p['APP_' + i] || '';
  return out && out.length === Number(p.APP_LENGTH) ? out : '';
}

function build_(code) {
  return new Function(code + '\nreturn { doGet: doGet, dailyCheck: dailyCheck, api: api };')();
}

function app_() {
  var code = saved_(PropertiesService.getScriptProperties());
  if (!code) throw new Error('アプリ本体を読み込めませんでした。少し待って開き直してください');
  return build_(code);
}

/** 実行はしません。本体が使う許可を、最初の承認でまとめて求めるために書いています */
function permissions_() {
  SpreadsheetApp.create('');
  SpreadsheetApp.openById('');
  MailApp.sendEmail('', '', '');
  Session.getEffectiveUser().getEmail();
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).create();
  ScriptApp.getProjectTriggers();
  LockService.getScriptLock();
}
