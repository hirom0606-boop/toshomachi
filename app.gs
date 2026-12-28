/**
 * としょまち（宇部市の図書館 入荷通知・作家の新刊見はり）
 * アプリの本体。loader.gs（Apps Script に貼ったもの）がここから読み込みます。
 * 最後の行の「END」の印は、読み込みが途中で切れていないかの確認に使うので消さないこと。
 * 必要なのはカーリルのキーだけ。公開後のアプリの「設定」画面で入力します。
 */
var VERSION = '2026-12-28.8';
var CITY = { pref: '山口県', city: '宇部市' };
var GOOGLE_URL = 'https://www.googleapis.com/books/v1/volumes';
var RAKUTEN_URL = 'https://openapi.rakuten.co.jp/services/api/BooksBook/Search/20170404';
var HEAD = {
  '本': ['ISBN', '書名', '著者', 'URL', '発売日', '登録日', '状態', '通知済み', '最終確認', '予約URL', '自分', '自分の日付', 'ジャンル'],
  '作家': ['作家名', '登録日'],
  '新刊': ['ISBN', '作家', '書名', '発売日', 'URL', '見つけた日', '通知済み', '著者'],
  '好み': ['ISBN', '書名', '評価', 'ジャンル', '著者', '日付'],
  '表紙': ['ISBN', 'URL', '日付'],
  '候補': ['分野', '内容', '日付', '手がかり']
};
// 実用書として探すジャンル（楽天ブックス）
var PRACTICAL = ['001006', '001010', '001008', '001009', '001012', '001005'];

/* ---------- 画面 ---------- */
function doGet() {
  // 最初の内容を画面に埋め込み、開いてからの読み込みを1回減らす
  var first = 'null';
  try { first = JSON.stringify(state()).replace(/</g, '\\u003c').replace(/\u2028|\u2029/g, ' '); } catch (e) { console.error(e); }
  return HtmlService.createHtmlOutput(page_().replace('/*STATE*/null', function () { return first; }))
    .setTitle('としょまち')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 画面から呼べる機能の一覧 */
function api(name, args) {
  var list = { state: state, saveSettings: saveSettings, testSettings: testSettings, setDaily: setDaily,
    sendTestMail: sendTestMail, checkNow: checkNow, searchBooks: searchBooks, addBook: addBook, removeBook: removeBook,
    setMine: setMine, findAuthors: findAuthors, addAuthor: addAuthor, removeAuthor: removeAuthor,
    inspectAuthors: inspectAuthors, recommend: recommend, awardList: awardList, addWork: addWork, aboutWork: aboutWork, removeField: removeField, refill: refill, shelfNow: shelfNow, rate: rate, unrate: unrate, addMany: addMany, checkBook: checkBook, fillCovers: fillCovers };
  if (!Object.prototype.hasOwnProperty.call(list, name)) throw new Error('この操作はできません');
  return list[name].apply(null, args || []);
}

/* ---------- 保存場所 ---------- */
function props_() { return PropertiesService.getScriptProperties(); }

// 1回の処理の中では、開いたシートを使い回す（毎回開くと遅い）
var OPEN_ = { sheets: {} };
function book_() { return OPEN_.book || (OPEN_.book = openBook_()); }

function openBook_() {
  var id = props_().getProperty('NDL_SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    id = props_().getProperty('NDL_SHEET_ID');
    if (id) return SpreadsheetApp.openById(id);
    var ss = SpreadsheetApp.create('としょまちデータ');
    props_().setProperty('NDL_SHEET_ID', ss.getId());
    return ss;
  } finally { lock.releaseLock(); }
}

function sheet_(name) {
  if (OPEN_.sheets[name]) return OPEN_.sheets[name];
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    // ISBNや日付が勝手に変換されないよう、すべて文字列で保存する
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]);
    sh.setFrozenRows(1);
  }
  return (OPEN_.sheets[name] = sh);
}

function rows_(name) {
  var sh = sheet_(name), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEAD[name].length).getValues().map(function (v, i) {
    var o = { _row: i + 2 };
    HEAD[name].forEach(function (h, j) { o[h] = String(v[j]); });
    return o;
  });
}

function add_(name, list) {
  if (!list.length) return;
  var sh = sheet_(name), start = sh.getLastRow() + 1, w = HEAD[name].length;
  var need = start + list.length - 1 - sh.getMaxRows();
  if (need > 0) sh.insertRowsAfter(sh.getMaxRows(), need + 50);
  sh.getRange(start, 1, list.length, w).setNumberFormat('@').setValues(list.map(function (o) {
    return HEAD[name].map(function (h) {
      var s = o[h] == null ? '' : String(o[h]);
      return /^[=+]/.test(s) ? ' ' + s : s;
    });
  }));
}

function set_(name, row, key, value) {
  sheet_(name).getRange(row, HEAD[name].indexOf(key) + 1).setNumberFormat('@').setValue(String(value));
}

function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { SpreadsheetApp.flush(); lock.releaseLock(); }
}

function today_() { return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd'); }
function dayFromNow_(n) {
  return Utilities.formatDate(new Date(Date.now() + n * 86400000), 'Asia/Tokyo', 'yyyy-MM-dd');
}

/* ---------- 設定 ---------- */
function saveSettings(s) {
  var p = props_();
  [['calilKey', 'CALIL_KEY'], ['rakutenId', 'RAKUTEN_ID'], ['rakutenKey', 'RAKUTEN_KEY'], ['googleKey', 'GOOGLE_KEY']].forEach(function (k) {
    var v = String(s[k[0]] || '').trim();
    if (v) p.setProperty(k[1], v);
  });
  return state();
}

/** 設定が正しいかを、実際に1回ずつ問い合わせて確かめる */
function testSettings() {
  var out = [];
  // 楽天のキーが断られたら外す。残すと、検索と新刊さがしが楽天を優先したまま止まってしまう
  if (useRakuten_() && props_().getProperty('GOOGLE_KEY')) {
    try { rakuten_({ isbn: '9784101010014' }); }
    catch (e) {
      if (/（40[013]）/.test(e.message)) {
        props_().deleteProperty('RAKUTEN_ID'); props_().deleteProperty('RAKUTEN_KEY');
        out.push({ ok: false, text: e.message + '　→ 楽天のキーを外し、Google ブックスに戻しました' });
      }
    }
  }
  try {
    var one = useRakuten_() ? rakuten_({ isbn: '9784101010014' }) : google_({ q: '夏目漱石', maxResults: 5 });
    if (!one.length) throw new Error(sourceName_() + '：検索結果を読み取れませんでした');
    out.push({ ok: true, text: sourceName_() + '：つながりました' });
  }
  catch (e) { out.push({ ok: false, text: e.message }); }
  try {
    props_().deleteProperty('SYSTEM_IDS');
    systemIds_();
    out.push({ ok: true, text: 'カーリル：' + CITY.city + 'の図書館が見つかりました（' + props_().getProperty('SYSTEM_NAMES') + '）' });
  } catch (e) { out.push({ ok: false, text: e.message }); }
  return out;
}

function setDaily(on) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyCheck') ScriptApp.deleteTrigger(t);
  });
  props_().setProperties({ DAILY: on ? '1' : '0', LAST_DAY: today_() });
  if (on) ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(7).inTimezone('Asia/Tokyo').create();
  return state();
}

function sendTestMail() {
  var to = mail_('【としょまち】テストメール', ['このメールが届けば、通知の準備は完了です。']);
  return to + ' に送りました';
}

/** 自動確認が入っているか。毎回調べると遅いので、結果を覚えておく */
function daily_(all) {
  if (all.DAILY) return all.DAILY === '1';
  var on = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyCheck'; });
  props_().setProperties({ DAILY: on ? '1' : '0', LAST_DAY: today_() });
  return on;
}

function state() {
  var all = props_().getProperties(), p = { getProperty: function (k) { return all[k] || null; } };
  return {
    version: VERSION,
    hasSource: useRakuten_() || !!p.getProperty('GOOGLE_KEY'),
    source: sourceName_(),
    hasGoogle: !!p.getProperty('GOOGLE_KEY'),
    hasCalil: !!p.getProperty('CALIL_KEY'),
    daily: daily_(all),
    stale: all.DAILY === '1' && !!all.LAST_DAY && all.LAST_DAY < dayFromNow_(-2),
    lastRun: p.getProperty('LAST_RUN') || '',
    lastError: p.getProperty('LAST_ERROR') || '',
    sheetUrl: book_().getUrl(),
    books: rows_('本').reverse(),
    authors: rows_('作家'),
    fields: FIELDS.map(function (f) { return f.name; }),
    myFields: myFields_(),
    awards: Object.keys(AWARDS),
    covers: covers_(),
    coverless: coverless_().length,
    likes: rows_('好み').filter(function (r) { return r['評価'] === '好き'; }).reverse(),
    news: rows_('新刊').filter(function (r) { return r['書名']; }).reverse().slice(0, 40)
  };
}

/* ---------- 楽天ブックス（任意。キーがあれば Google ブックスより優先する） ---------- */
function useRakuten_() { return !!(props_().getProperty('RAKUTEN_ID') && props_().getProperty('RAKUTEN_KEY')); }
function sourceName_() { return useRakuten_() ? '楽天ブックス' : 'Google ブックス'; }

function rakuten_(q) {
  var param = { applicationId: props_().getProperty('RAKUTEN_ID'), accessKey: props_().getProperty('RAKUTEN_KEY'),
    format: 'json', formatVersion: 2, hits: 30, outOfStockFlag: 1 };
  Object.keys(q).forEach(function (k) { param[k] = q[k]; });
  var url = RAKUTEN_URL + '?' + Object.keys(param).map(function (k) { return k + '=' + encodeURIComponent(param[k]); }).join('&');
  // 楽天に「許可されたWebサイト」として登録した script.google.com を名乗る
  var opt = { muteHttpExceptions: true, headers: { Referer: 'https://script.google.com/', Origin: 'https://script.google.com' } };
  var code = 0, text = '';
  for (var i = 0; i < 3; i++) {
    Utilities.sleep(i ? 3000 * i : 1100);
    try { var res = UrlFetchApp.fetch(url, opt); code = res.getResponseCode(); text = res.getContentText(); }
    catch (e) { code = 0; }
    if (code && code !== 429 && code < 500) break;
  }
  if (code === 404) return [];
  if (code === 403) throw new Error('楽天ブックス：断られました（403）。楽天のアプリ設定で、種類が「Webアプリケーション」、許可されたWebサイトが script.google.com か確認してください' + hint_(text));
  if (code === 400 || code === 401) throw new Error('楽天ブックス：IDかキーを確認してください（' + code + '）' + hint_(text));
  if (code !== 200) throw new Error('楽天ブックス：つながりませんでした（' + (code || '時間切れ') + '）。少し待ってからお試しください' + hint_(text));
  return (JSON.parse(text).Items || []).map(function (it) {
    var b = it.Item || it;
    return { isbn: isbn13_(b.isbn), title: b.title + (b.subTitle ? ' ' + b.subTitle : ''), author: b.author || '',
      url: b.itemUrl || '', date: b.salesDate || '', publisher: [b.publisherName, b.size].filter(Boolean).join('・'),
      image: /noimage/.test(b.largeImageUrl) ? '' : cover_(b.largeImageUrl), genre: b.booksGenreId || '', rating: Number(b.reviewAverage) || 0, reviews: Number(b.reviewCount) || 0 };
  }).filter(function (b) { return b.isbn && b.title; });
}

/* ---------- Google ブックス（本の検索・新刊さがし） ---------- */
function google_(q) { return tidy_(googleRaw_(q)); }

/** ISBNのない本を除き、同じ本が紙と電子で出たら、図書館に入る紙のほうだけ残す */
function tidy_(list) {
  var paper = {}, seen = {};
  list = list.filter(function (b) { return b.isbn && b.title; });
  list.forEach(function (b) { if (!b.ebook) paper[norm_(b.title)] = 1; });
  return list.filter(function (b) {
    if (seen[b.isbn] || (b.ebook && paper[norm_(b.title)])) return false;
    return (seen[b.isbn] = true);
  });
}
/** 日本で出た本だけ（ISBNが9784で始まる）。中国語版などの翻訳を除く */
function japan_(list) { return list.filter(function (b) { return b.isbn.indexOf('9784') === 0; }); }

function googleUrl_(q) {
  var key = props_().getProperty('GOOGLE_KEY');
  if (!key) throw new Error('Google ブックス：設定画面でAPIキーを入れてください');
  var param = { key: key, country: 'JP', printType: 'books', maxResults: 40 };
  Object.keys(q).forEach(function (k) { param[k] = q[k]; });
  return GOOGLE_URL + '?' + Object.keys(param).map(function (k) { return k + '=' + encodeURIComponent(param[k]); }).join('&');
}

function googleRaw_(q) {
  var url = googleUrl_(q), code = 0, text = '', why = '';
  for (var i = 0; i < 3; i++) {
    Utilities.sleep(i ? 3000 * i : 400);
    try { var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true }); code = res.getResponseCode(); text = res.getContentText(); }
    catch (e) { code = 0; }
    if (code && code !== 429 && code < 500) break;
  }
  if (code !== 200) {
    try { why = '［' + String(JSON.parse(text).error.message).slice(0, 160) + '］'; } catch (e) { why = ''; }
    if (code === 400) throw new Error('Google ブックス：キーが違うようです（400）' + why);
    if (code === 403) throw new Error('Google ブックス：キーで使えません（403）。Books API が有効か、キーの制限を確認してください' + why);
    if (code === 429) throw new Error('Google ブックス：今日の上限に達したか、混み合っています（429）' + why);
    throw new Error('Google ブックス：つながりませんでした（' + (code || '時間切れ') + '）。少し待ってからお試しください' + why);
  }
  return googleBooks_(text);
}

/** 何通りもの探し方を同時に問い合わせる。一部が失敗しても、取れた分を返す */
function googleMany_(list, about) {
  var out = [], ok = 0;
  UrlFetchApp.fetchAll(list.map(function (q) { return { url: googleUrl_(q), muteHttpExceptions: true }; })).forEach(function (res, n) {
    if (res.getResponseCode() !== 200) return;
    ok++;
    googleBooks_(res.getContentText(), about).forEach(function (b, i) { b.pos = (list[n].startIndex || 0) + i; out.push(b); });
  });
  return ok ? out : googleRaw_(list[0]); // 全部だめなら、1つだけ聞き直して理由を出す
}

function googleBooks_(text, about) {
  return (JSON.parse(text).items || []).map(function (it) {
    var v = it.volumeInfo || {}, ids = v.industryIdentifiers || [], ebook = !!(it.saleInfo && it.saleInfo.isEbook);
    var isbn = ids.map(function (d) { return isbn13_(d.identifier); }).filter(Boolean)[0] || '';
    var b = { isbn: isbn, title: (v.title || '') + (v.subtitle ? ' ' + v.subtitle : ''), author: (v.authors || []).map(cleanName_).filter(Boolean).join('/'),
      url: String(v.infoLink || '').replace(/^http:/, 'https:'), date: v.publishedDate || '', image: cover_((v.imageLinks || {}).thumbnail),
      publisher: [v.publisher, ebook ? '電子書籍の情報' : ''].filter(Boolean).join('・'), ebook: ebook, cat: (v.categories || []).join('/') };
    if (about) b.about = v.description || '';
    return b;
  });
}

/** 日本語の名前は空白なしのほうが見つかりやすい */
function person_(name) {
  name = String(name).replace(/"/g, '').trim();
  return /[\u3040-\u30ff\u4e00-\u9fff]/.test(name) ? name.replace(/[\s　]/g, '') : name;
}
function cleanName_(s) { return String(s || '').replace(/\//g, ' ').replace(/[\s　]*(ほか|\[ほか\])$/, '').trim(); }

/** 相手の返事の冒頭を添える（原因を調べる手がかり） */
function hint_(text) {
  var t = String(text || '').replace(/<(style|script)[\s\S]*?<\/\1>/gi, ' ').replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 80);
  return t ? '［' + t + '］' : '';
}

/** ISBNを13桁にそろえる */
function isbn13_(s) {
  s = String(s).replace(/[^\dXx]/g, '');
  if (/^97[89]\d{10}$/.test(s)) return s;
  if (!/^\d{9}[\dXx]$/.test(s)) return '';
  var t = '978' + s.slice(0, 9), sum = 0;
  for (var i = 0; i < 12; i++) sum += Number(t[i]) * (i % 2 ? 3 : 1);
  return t + (10 - sum % 10) % 10;
}

function searchBooks(word) {
  word = String(word || '').trim();
  if (!word) return [];
  var isbn = /^[\d\-\sXx]+$/.test(word) ? isbn13_(word) : '';
  if (isbn) return useRakuten_() ? rakuten_({ isbn: isbn }) : google_({ q: 'isbn:' + isbn });
  // 書名と著者の両方で探す。著者名そのものなら、その人の本を新しい順で先に出す
  var byName, byTitle;
  if (useRakuten_()) { byName = rakuten_({ author: word, sort: '-releaseDate' }); byTitle = rakuten_({ title: word }); }
  else {
    byName = googleRaw_({ q: 'inauthor:"' + person_(word) + '"', langRestrict: 'ja' });
    byTitle = googleRaw_({ q: 'intitle:' + word, langRestrict: 'ja' });
  }
  var exact = byName.filter(function (b) { return wrote_(b, word); }).sort(newer_);
  var list = japan_(tidy_(exact.concat(byTitle, byName)));
  if (!list.length && !useRakuten_()) list = japan_(google_({ q: word, langRestrict: 'ja' }));
  return list.slice(0, 40);
}

function wrote_(b, name) { return authors_(b.author).some(function (a) { return norm_(a) === norm_(name); }); }
function newer_(a, b) { var x = parseDate_(a.date), y = parseDate_(b.date); return x === y ? 0 : x < y ? 1 : -1; }

function norm_(s) { return String(s || '').replace(/[\s　・･,，.．]/g, '').toLowerCase(); }
function authors_(s) { return String(s || '').split('/').map(function (a) { return a.trim(); }).filter(String); }

/* ---------- 本の登録 ---------- */
function addBook(b, later) {
  locked_(function () {
    if (rows_('本').some(function (r) { return r['ISBN'] === b.isbn; })) return;
    add_('本', [{ 'ISBN': b.isbn, '書名': b.title, '著者': b.author, 'URL': b.url, '発売日': b.date, '登録日': today_(), '状態': '未確認', 'ジャンル': b.genre || '' }]);
  });
  if (b.image) saveCovers_([[b.isbn, cover_(b.image)]]);
  return later ? null : checkBook(b.isbn); // 画面からは、登録と図書館の確認を分けて呼ぶ
}

/** 登録した時点ですでに図書館にある本は、画面に出すだけでメールはしない */
function checkBook(isbn) {
  var note = '';
  try {
    var got = calil_([isbn])[isbn];
    if (got && got.known) applyStatus_(isbn, got, true);
  } catch (e) { note = e.message; }
  return { state: state(), note: note };
}

/** 「ISBN 書名／著者／発売日」を1行1冊で受け取り、まとめて入荷待ちに入れる。情報元にない本でも登録できる */
function addMany(text) {
  var list = [], bad = [], seen = {};
  String(text || '').split(/\r?\n/).slice(0, 60).forEach(function (line) {
    if (!line.trim()) return;
    var m = line.match(/97[89][\d\-‐－ ]{10,16}/), isbn = m ? isbn13_(m[0].replace(/\D/g, '').slice(0, 13)) : '';
    if (!isbn || !goodIsbn_(isbn)) { bad.push(line.trim().slice(0, 20)); return; }
    if (seen[isbn]) return;
    seen[isbn] = 1;
    var rest = line.replace(m[0], ' ').replace(/^[\s　・\-*]+|ISBN[:：]?/gi, ' ').trim().split(/\s*[／|\t]\s*/);
    list.push({ isbn: isbn, title: rest[0] || 'ISBN ' + isbn, author: rest[1] || '', date: rest[2] || '', url: '' });
  });
  var have = {};
  rows_('本').forEach(function (r) { have[r['ISBN']] = 1; });
  var fresh = list.filter(function (b) { return !have[b.isbn]; }), note = '', held = 0;
  locked_(function () { watch_(fresh); });
  if (fresh.length) {
    try {
      var got = calil_(fresh.map(function (b) { return b.isbn; }));
      fresh.forEach(function (b) {
        var g = got[b.isbn];
        if (g && g.known) { applyStatus_(b.isbn, g, true); if (g.held) held++; }
      });
    } catch (e) { note = '　' + e.message; }
  }
  return { state: state(), message: fresh.length + '冊を登録しました' + (held ? '（うち' + held + '冊は図書館にあります）' : '') +
    (list.length - fresh.length ? '　登録済み' + (list.length - fresh.length) + '冊' : '') +
    (bad.length ? '　番号を読めなかった行：' + bad.slice(0, 3).join('、') : '') + note };
}
/** 打ち間違いを防ぐ、ISBNの検査 */
function goodIsbn_(s) {
  var sum = 0;
  for (var i = 0; i < 13; i++) sum += Number(s[i]) * (i % 2 ? 3 : 1);
  return sum % 10 === 0;
}

/** 自分の記録を付ける。mark: '予約中' | '借りた' | ''（取り消し） */
function setMine(isbn, mark) {
  if (['予約中', '借りた', ''].indexOf(mark) < 0) throw new Error('記録できませんでした');
  locked_(function () {
    rows_('本').forEach(function (r) {
      if (r['ISBN'] !== isbn) return;
      set_('本', r._row, '自分', mark);
      set_('本', r._row, '自分の日付', mark ? today_() : '');
    });
  });
  return state();
}

function removeBook(isbn) {
  locked_(function () { drop_('本', 'ISBN', isbn); });
  return state();
}

function drop_(name, key, value) {
  rows_(name).filter(function (r) { return r[key] === value; }).reverse()
    .forEach(function (r) { sheet_(name).deleteRow(r._row); });
}

function applyStatus_(isbn, got, quiet) {
  locked_(function () {
    rows_('本').forEach(function (r) {
      if (r['ISBN'] !== isbn) return;
      if (got.held || !r['通知済み']) set_('本', r._row, '状態', got.text);
      if (got.reserve) set_('本', r._row, '予約URL', got.reserve);
      set_('本', r._row, '最終確認', today_());
      if (quiet && got.held) set_('本', r._row, '通知済み', '登録時に所蔵');
    });
  });
}

/* ---------- カーリル（図書館の蔵書） ---------- */
function calilGet_(path, q) {
  var key = props_().getProperty('CALIL_KEY');
  if (!key) throw new Error('カーリル：設定画面でキーを入れてください');
  q.appkey = key; q.format = 'json';
  var url = 'https://api.calil.jp/' + path + '?' + Object.keys(q).map(function (k) {
    return k + '=' + encodeURIComponent(q[k]);
  }).join('&');
  var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) throw new Error('カーリル：つながりませんでした（' + res.getResponseCode() + '）。キーを確認してください');
  var text = res.getContentText().trim().replace(/^[\w.]*\(([\s\S]*)\);?$/, '$1');
  try { return JSON.parse(text); }
  catch (e) { throw new Error('カーリル：返事を読み取れませんでした。キーを確認してください'); }
}

function systemIds_() {
  var saved = props_().getProperty('SYSTEM_IDS');
  if (saved) return saved;
  var libs = calilGet_('library', { pref: CITY.pref, city: CITY.city, callback: '' })
    .filter(function (l) { return l.category !== 'UNIV' && l.category !== 'SPECIAL'; });
  var ids = {}, names = {};
  libs.forEach(function (l) { ids[l.systemid] = 1; names[l.systemname] = 1; });
  if (!Object.keys(ids).length) throw new Error('カーリル：' + CITY.city + 'の図書館が見つかりませんでした');
  props_().setProperties({ SYSTEM_IDS: Object.keys(ids).join(','), SYSTEM_NAMES: Object.keys(names).join('、') });
  return Object.keys(ids).join(',');
}

/** 戻り値 { isbn: {known:確認できたか, held:所蔵あり, text:表示用} } */
function calil_(isbns, enough) {
  var out = {}, sys = systemIds_(), size = Math.max(1, Math.floor(90 / sys.split(',').length));
  for (var i = 0; i < isbns.length; i += size) {
    var data = calilGet_('check', { isbn: isbns.slice(i, i + size).join(','), systemid: sys, callback: 'no' });
    for (var n = 0; n < 26; n++) {
      Object.keys(data.books || {}).forEach(function (isbn) { out[isbn] = judge_(data.books[isbn]); });
      if (enough && Object.keys(out).filter(function (k) { return out[k].held; }).length >= enough) return out;
      if (data['continue'] != 1) break;
      Utilities.sleep(2100);
      data = calilGet_('check', { session: data.session, callback: 'no' });
    }
  }
  return out;
}

function judge_(systems) {
  var known = true, held = false, parts = [], reserve = '';
  Object.keys(systems).forEach(function (id) {
    var s = systems[id];
    if (s.status !== 'OK' && s.status !== 'Cache') { known = false; return; }
    Object.keys(s.libkey || {}).forEach(function (lib) {
      if (s.libkey[lib] === '蔵書なし') return;
      held = true;
      reserve = reserve || s.reserveurl || '';
      parts.push(lib + '：' + s.libkey[lib]);
    });
  });
  // 1つでも所蔵が見えれば「ある」。見えず、かつ通信エラーがあれば「不明」
  return { known: known || held, held: held, text: held ? parts.join('、') : '未所蔵', reserve: reserve };
}

/* ---------- 作家と新刊 ---------- */
/** 名前の候補を、登録元の表記で返す（表記ゆれ防止） */
function findAuthors(word) {
  var w = norm_(word), count = {}, label = {};
  if (!w) return [];
  searchRaw_(String(word).trim()).forEach(function (b) {
    authors_(b.author).forEach(function (a) {
      if (norm_(a).indexOf(w) < 0) return;
      count[norm_(a)] = (count[norm_(a)] || 0) + 1; label[norm_(a)] = a;
    });
  });
  return Object.keys(count).sort(function (a, b) { return count[b] - count[a]; }).slice(0, 8).map(function (k) { return label[k]; });
}

function searchRaw_(name) {
  if (useRakuten_()) return rakuten_({ author: name, sort: 'sales' });
  return japan_(google_({ q: 'inauthor:' + person_(name), langRestrict: 'ja' }));
}

function latestBy_(name) {
  if (useRakuten_()) return rakuten_({ author: name, sort: '-releaseDate' }).filter(function (b) { return wrote_(b, name); });
  return japan_(tidy_(gather_(name)));
}

/** 1つの探し方では新しい本が漏れるので、何通りかで集める */
function gather_(name) {
  var p = person_(name), all = [];
  [{ q: 'inauthor:"' + p + '"', orderBy: 'newest' }, { q: 'inauthor:"' + p + '"', orderBy: 'newest', startIndex: 40 },
    { q: 'inauthor:"' + p + '"' }, { q: '"' + p + '"', orderBy: 'newest' }].forEach(function (q) {
    q.langRestrict = 'ja';
    all = all.concat(googleRaw_(q));
  });
  all = all.filter(function (b) { return b.title && wrote_(b, name); });
  // 新しいのにISBNがない本は、書名で探し直して番号を補う
  var known = {}, tries = 0;
  all.forEach(function (b) { if (b.isbn) known[norm_(b.title)] = 1; });
  all.slice().sort(newer_).forEach(function (b) {
    var t = norm_(b.title);
    if (b.isbn || known[t] || !b.date || !recent_(b.date, -200) || tries >= 5) return;
    tries++; known[t] = 1;
    all = all.concat(googleRaw_({ q: 'intitle:"' + b.title.replace(/"/g, '') + '" ' + p }).filter(function (x) {
      return x.isbn && wrote_(x, name) && norm_(x.title).indexOf(t) === 0;
    }));
  });
  return all;
}

/** 新刊さがしで何が返ってきているかを見る（見落としの原因調べ用） */
function inspectAuthors() {
  return rows_('作家').slice(0, 5).map(function (r) {
    var name = r['作家名'], all = (useRakuten_() ? latestBy_(name) : gather_(name)).sort(newer_), seen = {}, lines = [];
    all.forEach(function (b) {
      var k = b.isbn || norm_(b.title);
      if (seen[k] || lines.length >= 8) return;
      seen[k] = 1;
      lines.push((b.date || '日付なし') + '　' + b.title.slice(0, 40) + '　' + (b.isbn || '番号なし') + (b.ebook ? '　電子' : ''));
    });
    return { name: name, total: all.length, noIsbn: all.filter(function (b) { return !b.isbn; }).length, lines: lines };
  });
}

function addAuthor(name) {
  name = String(name || '').trim();
  if (!name) return state();
  if (rows_('作家').some(function (r) { return norm_(r['作家名']) === norm_(name); })) return state();
  var list = latestBy_(name);
  locked_(function () {
    if (rows_('作家').some(function (r) { return norm_(r['作家名']) === norm_(name); })) return;
    add_('作家', [{ '作家名': name, '登録日': today_() }]);
    // 今ある本は「知っている本」として記録。直近3か月と発売予定だけ入荷待ちに入れる
    add_('新刊', list.map(function (b) {
      return newsRow_(name, b, isRecent_(b), '登録時');
    }));
    watch_(list.filter(function (b) { return isRecent_(b); }));
  });
  return state();
}

/** 作家の新刊を、自動で「入荷待ち」に加える */
function watch_(list) {
  var have = {};
  rows_('本').forEach(function (r) { have[r['ISBN']] = 1; });
  add_('本', list.filter(function (b) { return !have[b.isbn]; }).map(function (b) {
    return { 'ISBN': b.isbn, '書名': b.title, '著者': b.author, 'URL': b.url, '発売日': b.date, '登録日': today_(), '状態': '未確認', 'ジャンル': b.genre || '' };
  }));
}

function newsRow_(name, b, show, done) {
  return { 'ISBN': b.isbn, '作家': name, '書名': show ? b.title : '', '発売日': b.date, 'URL': b.url,
    '見つけた日': today_(), '通知済み': done, '著者': b.author };
}

function removeAuthor(name) {
  locked_(function () { drop_('作家', '作家名', name); drop_('新刊', '作家', name); });
  return state();
}

/** 「2026.12」「2026-12-25」「2026」などを yyyy-MM-dd に */
function parseDate_(s) {
  var m = String(s || '').match(/(\d{4})(?:[.\-\/年]\s*(\d{1,2}))?(?:[.\-\/月]\s*(\d{1,2}))?/);
  if (!m) return '';
  return m[1] + '-' + ('0' + (m[2] || 12)).slice(-2) + '-' + ('0' + (m[3] || 28)).slice(-2);
}
function isRecent_(b) { return !!b.date && recent_(b.date, -90); }
function recent_(s, days) { var d = parseDate_(s); return !d || d >= dayFromNow_(days); }

/* ---------- 毎日のチェックとメール ---------- */
function dailyCheck() {
  var start = Date.now();
  check_();
  try { prepare_(start); } catch (e) { console.error('おすすめの下調べ: ' + e.message); }
}

function check_() {
  var errors = [], start = Date.now(), broken = [];

  // 1) 作家の新刊を探して記録（メールは後でまとめて。途中で失敗しても翌日送れる）
  try {
    var ng = 0, authors = rows_('作家'), from = Number(props_().getProperty('AUTHOR_POS') || 0) || 0;
    for (var i = 0; i < authors.length; i++) {
      if (Date.now() - start > 150000) break; // 実行時間の上限対策。続きは翌日
      var name = authors[(from + i) % authors.length]['作家名'];
      try {
        var found = latestBy_(name);
        locked_(function () {
          var seen = {};
          rows_('新刊').forEach(function (r) { seen[r['ISBN']] = 1; });
          // 日付のない本は記録せず、日付が付いてから判断する
          var mine = {};
          rows_('本').forEach(function (r) { mine[r['ISBN']] = 1; });
          var fresh = found.filter(function (b) { return !seen[b.isbn] && b.date; });
          watch_(fresh.filter(function (b) { return recent_(b.date, -200); }));
          add_('新刊', fresh.map(function (b) {
            if (mine[b.isbn]) return newsRow_(name, b, true, '登録済み');
            var show = recent_(b.date, -200); // 古い本は対象外（掲載が遅れることがあるので長めに見る）
            return newsRow_(name, b, show, show ? '' : '対象外');
          }));
        });
      } catch (e) { ng++; errors.push(name + '：' + e.message); }
    }
    if (i && ng === i) broken.push('作家の新刊さがし');
    if (authors.length) props_().setProperty('AUTHOR_POS', String((from + i) % authors.length));
  } catch (e) { errors.push(e.message); }

  // 2) 借りた本以外を図書館で確認（入荷ずみの本も、貸出状況を新しくする）
  var arrived = [];
  try {
    var wait = rows_('本').filter(function (r) { return r['自分'] !== '借りた'; });
    if (wait.length) {
      var got = calil_(wait.map(function (r) { return r['ISBN']; })), miss = 0;
      wait.forEach(function (r) {
        var g = got[r['ISBN']];
        if (!g || !g.known) { miss++; return; }
        applyStatus_(r['ISBN'], g, false);
        if (g.held && !r['通知済み']) arrived.push({ isbn: r['ISBN'], title: r['書名'], author: r['著者'], text: g.text, reserve: g.reserve });
      });
      if (miss === wait.length) broken.push('図書館の確認');
      if (miss) errors.push('図書館の確認ができなかった本が' + miss + '冊あります（次回また確認します）');
    }
  } catch (e) { broken.push('図書館の確認'); errors.push(e.message); }

  // 失敗が3日続いたら知らせる（その後は1週間ごと）
  try { watchdog_(broken, errors); } catch (e) { errors.push('メール：' + e.message); }

  // 3) まとめて1通で知らせる。送れたものだけ「通知済み」にする
  try {
    var news = rows_('新刊').filter(function (r) { return r['書名'] && !r['通知済み']; });
    if (arrived.length || news.length) {
      var lines = [];
      if (arrived.length) {
        lines.push('■ 図書館に入りました');
        arrived.forEach(function (b) {
          lines.push('', '『' + b.title + '』' + b.author, b.text);
          if (b.reserve) lines.push('予約：' + b.reserve);
          lines.push('図書館の状況（カーリル）：https://calil.jp/book/' + isbn10_(b.isbn));
        });
        lines.push('');
      }
      if (news.length) {
        lines.push('■ お気に入り作家の新刊（入荷待ちに自動で加えました）');
        news.forEach(function (b) { lines.push('', '『' + b['書名'] + '』' + b['作家'], '発売日：' + (b['発売日'] || '未定'), 'あらすじ：https://www.books.or.jp/book-details/' + b['ISBN']); });
      }
      var parts = [];
      if (arrived.length) parts.push('入荷' + arrived.length + '冊');
      if (news.length) parts.push('新刊' + news.length + '冊');
      mail_('【としょまち】' + parts.join('・'), lines);
      locked_(function () {
        var hit = {}, fresh = {};
        arrived.forEach(function (b) { hit[b.isbn] = 1; });
        news.forEach(function (b) { fresh[b['ISBN'] + b['作家']] = 1; });
        rows_('本').forEach(function (r) { if (hit[r['ISBN']]) set_('本', r._row, '通知済み', today_()); });
        rows_('新刊').forEach(function (r) { if (fresh[r['ISBN'] + r['作家']]) set_('新刊', r._row, '通知済み', today_()); });
      });
    }
  } catch (e) { errors.push('メール：' + e.message); }

  props_().setProperties({
    LAST_DAY: today_(),
    LAST_RUN: Utilities.formatDate(new Date(), 'Asia/Tokyo', 'M月d日 HH:mm'),
    LAST_ERROR: errors.slice(0, 3).join(' / ').slice(0, 500)
  });
}

function watchdog_(broken, errors) {
  var p = props_();
  if (!broken.length) { p.setProperties({ FAIL_DAYS: '0', FAIL_DATE: '' }); return; }
  if (p.getProperty('FAIL_DATE') === today_()) return; // 同じ日に何度失敗しても1日と数える
  var days = (Number(p.getProperty('FAIL_DAYS')) || 0) + 1;
  if (days >= 3 && (days - 3) % 7 === 0) {
    mail_('【としょまち】確認が' + days + '日続けて失敗しています', [
      'うまくいっていないこと：' + broken.join('、'), '',
      '直るまで、入荷や新刊に気づけないことがあります。',
      'アプリの設定画面で「保存して接続テスト」を押して、出た文を確認してください。', '',
      '詳しい内容：', errors.slice(0, 3).join('\n')
    ]);
  }
  p.setProperties({ FAIL_DAYS: String(days), FAIL_DATE: today_() });
}

function checkNow() { check_(); return state(); }

function mail_(subject, lines) {
  var to = Session.getEffectiveUser().getEmail();
  MailApp.sendEmail(to, subject, lines.join('\n'), { name: 'としょまち' });
  return to;
}

function isbn10_(isbn) {
  if (isbn.slice(0, 3) !== '978') return isbn;
  var s = isbn.slice(3, 12), sum = 0;
  for (var i = 0; i < 9; i++) sum += Number(s[i]) * (10 - i);
  var c = (11 - sum % 11) % 11;
  return s + (c === 10 ? 'X' : c);
}

/* ---------- おすすめ ---------- */
function isNovel_(g) { return String(g).split('/').some(function (x) { return x.indexOf('001004') === 0; }); }
function isPractical_(g) {
  return !isNovel_(g) && String(g).split('/').some(function (x) { return PRACTICAL.indexOf(x.slice(0, 6)) >= 0; });
}
function pick_(list) { return list[Math.floor(Math.random() * list.length)]; }

// 実用書の分野。検索語が分野名と違うものだけ words に書く。years は「何年前までの本を出すか」
var FIELDS = [
  { name: 'AI', words: ['生成AI', 'ChatGPT', '人工知能'], years: 6 },
  { name: 'プロジェクトマネジメント', words: ['プロジェクトマネジメント', 'プロジェクト', 'マネジメント'] },
  { name: '仕事術', words: ['仕事術', '時間術', '段取り'] },
  { name: 'マーケティング', words: ['マーケティング', '売れる'] },
  { name: '起業・副業', words: ['起業', '副業', '個人事業主'], years: 10 },
  { name: 'お金', words: ['資産形成', '家計', 'お金'], years: 10 },
  { name: '文章術', words: ['文章術', '書き方', '伝え方'] },
  { name: '心理学' },
  { name: '哲学' },
  { name: '歴史', words: ['日本史', '世界史', '歴史'] },
  { name: '健康', words: ['健康', '睡眠', '食事術'], years: 10 },
  { name: '片づけ', words: ['片づけ', '整理収納', '暮らし'] },
  { name: '料理', words: ['レシピ', '料理'] },
  { name: '英語', words: ['英語', '英会話'] }
];
function myFields_() { return String(props_().getProperty('MY_FIELDS') || '').split('\n').filter(String); }
function saveField_(name) {
  if (FIELDS.some(function (f) { return norm_(f.name) === norm_(name); })) return;
  props_().setProperty('MY_FIELDS', [name].concat(myFields_().filter(function (x) { return norm_(x) !== norm_(name); })).slice(0, 6).join('\n'));
}
function removeField(name) {
  props_().setProperty('MY_FIELDS', myFields_().filter(function (x) { return x !== name; }).join('\n'));
  return state();
}

/* 選び方: Google で広く集め、点数の高い順に図書館で確かめ、「候補」シートにためる。
   押されたら、ためた中から10冊ずつ出す。古くなった候補は、画面の裏と毎朝の自動確認で作り直す */
var PAGE = 10, STOCK_DAYS = 7;

function stockKey_(kind, field) { return kind === 'novel' ? '小説' : '実用:' + norm_(field); }
function clue_(kind) {
  return kind === 'novel' ? String(fans_().map(function (f) { return f.name; }).sort().join('/').split('').reduce(function (n, c) { return (n * 31 + c.charCodeAt(0)) % 1000000007; }, 7)) : '';
}
function readStock_(key) {
  var r = rows_('候補').filter(function (x) { return x['分野'] === key; })[0];
  if (!r) return null;
  try { return { items: JSON.parse(r['内容']), date: r['日付'], clue: r['手がかり'] }; } catch (e) { return null; }
}

/** kind: 'novel' か 'practical'。seen は、もう見せた本のISBN */
function recommend(kind, field, seen) {
  field = String(field || '').replace(/[\n"]/g, ' ').trim().slice(0, 30);
  if (kind !== 'novel' && !field) throw new Error('分野を選んでください');
  var stock = readStock_(stockKey_(kind, field)), fresh = !stock || !stock.items.length;
  var items = fresh ? stockUp_(kind, field, PAGE) : stock.items;
  var have = known_(), shown = {};
  (seen || []).forEach(function (i) { shown[i] = 1; });
  var rest = items.filter(function (b) { return !shown[b.isbn] && !have(b); }), page = [], n = {};
  // 図書館にある本が先。同じ著者は10冊の中で2冊まで（足りなければ補う）
  rest.forEach(function (b) { var a = norm_(authors_(b.author)[0] || b.isbn); n[a] = (n[a] || 0) + 1; b.extra = n[a] > 2; });
  [true, false].forEach(function (held) {
    [false, true].forEach(function (extra) {
      rest.forEach(function (b) { if (page.length < PAGE && !!b.held === held && b.extra === extra) page.push(b); });
    });
  });
  page = page.filter(function (b) { return b.held; }).concat(page.filter(function (b) { return !b.held; }));
  var old = fresh || !stock.date || stock.date < dayFromNow_(-STOCK_DAYS) || stock.clue !== clue_(kind) || rest.length < PAGE * 2;
  return { books: page, more: rest.length - page.length, stocked: !fresh, refill: old && !(stock && stock.date === today_() && stock.clue === clue_(kind)) };
}

/** 画面の裏で、候補を作り直す。残りの冊数を知らせる */
function refill(kind, field) {
  var have = known_();
  return stockUp_(kind, String(field || '')).filter(function (b) { return !have(b); }).length;
}

/** 今の貸出状況だけを確かめる */
function shelfNow(isbns) {
  var got = calil_((isbns || []).slice(0, 20)), out = {};
  Object.keys(got).forEach(function (i) { if (got[i].known) out[i] = { held: got[i].held, text: got[i].text }; });
  return out;
}

/** 候補を集めて図書館で確かめ、ためる。enough 冊見つかったら切り上げる（急ぐとき） */
function stockUp_(kind, field, enough) {
  var pool = (kind === 'novel' ? novels_() : practical_(field)).sort(function (a, b) { return b.score - a.score; }).slice(0, 170);
  if (!pool.length) return [];
  var got = {}, failed = false, titles = {}, items = [];
  try { got = calil_(pool.map(function (b) { return b.isbn; }), enough); } catch (e) { failed = true; }
  pool.forEach(function (b) {
    var g = got[b.isbn];
    b.held = !!(g && g.held); b.known = !!(g && g.known); b.text = b.held ? g.text : '';
    b.score += /貸出可/.test(b.text) ? 0.6 : 0;
  });
  function take(list, max) {
    list.sort(function (a, b) { return b.score - a.score; }).forEach(function (b) {
      var t = baseTitle_(b.title);
      if (max < 1 || titles[t]) return;
      titles[t] = 1; max--;
      items.push({ isbn: b.isbn, title: b.title.slice(0, 90), author: authors_(b.author).slice(0, 4).join('/').slice(0, 60), date: b.date, publisher: b.publisher,
        url: b.url, image: b.image, genre: kind === 'novel' ? '' : '実用:' + field, why: b.why || '', held: b.held, known: b.known, text: b.text });
    });
  }
  take(pool.filter(function (b) { return b.held; }), 60);
  take(pool.filter(function (b) { return !b.held && !b.ebook && (failed || b.known || enough); }), 20);
  if (failed) return items; // 図書館に聞けなかった結果は、ためない
  var text = JSON.stringify(items), kept = items.slice();
  while (text.length > 45000) { kept.pop(); text = JSON.stringify(kept); }
  locked_(function () {
    drop_('候補', '分野', stockKey_(kind, field));
    add_('候補', [{ '分野': stockKey_(kind, field), '内容': text, '日付': enough ? '' : today_(), '手がかり': clue_(kind) }]);
  });
  if (kind !== 'novel') saveField_(field);
  return items;
}

/** 毎朝の確認のあと、時間が余っていれば、いちばん古い候補から作り直す */
function prepare_(start) {
  if (!props_().getProperty('CALIL_KEY') || !(useRakuten_() || props_().getProperty('GOOGLE_KEY'))) return;
  var dates = {};
  rows_('候補').forEach(function (r) { dates[r['分野']] = r['日付']; });
  var jobs = (fans_().length ? [['novel', '']] : []).concat(FIELDS.map(function (f) { return ['practical', f.name]; }), myFields_().map(function (f) { return ['practical', f]; }));
  jobs = jobs.map(function (j) { return [dates[stockKey_(j[0], j[1])] || '', j]; }).filter(function (x) { return x[0] < dayFromNow_(-STOCK_DAYS + 1); })
    .sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0; });
  for (var i = 0; i < jobs.length && i < 4 && Date.now() - start < 170000; i++) {
    try { stockUp_(jobs[i][1][0], jobs[i][1][1]); } catch (e) { console.error('下調べ: ' + e.message); }
  }
}

/** 新しいほど1に近い */
function newness_(date, years) {
  var d = parseDate_(date);
  if (!d) return 0;
  return Math.max(0, 1 - (Date.now() - new Date(d + 'T00:00:00+09:00').getTime()) / (years * 365 * 86400000));
}

// 賞の結果（2026-12-28 に確認）。新しい結果が出たら足す。「書名/著者」を順位の順に並べる。直木賞・芥川賞は受賞作だけ
var AWARDS = {
  '本屋大賞': {
    '2026年本屋大賞': 'イン・ザ・メガチャーチ/朝井リョウ|熟柿/佐藤正午|PRIZE―プライズ―/村山由佳|エピクロスの処方箋/夏川草介|暁星/湊かなえ|殺し屋の営業術/野宮有|ありか/瀬尾まいこ|探偵小石は恋しない/森バジル|失われた貌/櫻田智也|さよならジャバウォック/伊坂幸太郎',
    '2025年本屋大賞': 'カフネ/阿部暁子|アルプス席の母/早見和真|小説/野﨑まど|禁忌の子/山口未桜|人魚が逃げた/青山美智子|spring/恩田陸|恋とか愛とかやさしさなら/一穂ミチ|生殖記/朝井リョウ|死んだ山田と教室/金子玲介|成瀬は信じた道をいく/宮島未奈',
    '2024年本屋大賞': '成瀬は天下を取りにいく/宮島未奈|水車小屋のネネ/津村記久子|存在のすべてを/塩田武士|スピノザの診察室/夏川草介|レーエンデ国物語/多崎礼|黄色い家/川上未映子|リカバリー・カバヒコ/青山美智子|星を編む/凪良ゆう|放課後ミステリクラブ/知念実希人|君が手にするはずだった黄金について/小川哲',
    '2023年本屋大賞': '汝、星のごとく/凪良ゆう|ラブカは静かに弓を持つ/安壇美緒|光のとこにいてね/一穂ミチ|爆弾/呉勝浩|月の立つ林で/青山美智子|君のクイズ/小川哲|方舟/夕木春央|宙ごはん/町田そのこ|川のほとりに立つ者は/寺地はるな|#真相をお話しします/結城真一郎',
    '2022年本屋大賞': '同志少女よ、敵を撃て/逢坂冬馬|赤と青とエスキース/青山美智子|スモールワールズ/一穂ミチ|正欲/朝井リョウ|六人の嘘つきな大学生/浅倉秋成|夜が明ける/西加奈子|残月記/小田雅久仁|硝子の塔の殺人/知念実希人|黒牢城/米澤穂信|星を掬う/町田そのこ'
  },
  'このミス': {
    'このミス2027年版 国内': '『石球城』殺人事件/北山猛邦|永遠の記憶/東野圭吾|ファイア・ドーム/辻村深月|月下の盤/睦月準也|機龍警察 漆黒社会/月村了衛|残火/辻堂ゆめ|盾と矛/方丈貴恵|楽園/夕木春央|ぼくらが夕闇を埋めた場所/松樹凛|造反有理 文革楼の殺人/稲羽白菟',
    'このミス2026年版 国内': '失われた貌/櫻田智也|夜と霧の誘拐/笠井潔|禁忌の子/山口未桜|百年の時効/伏尾美紀|まぐさ桶の犬/若竹七海|ブレイクショットの軌跡/逢坂冬馬|神の光/北山猛邦|エレガンス/石川智健|目には目を/新川帆立|抹殺ゴスゴッズ/飛鳥部勝則',
    'このミス2025年版 国内': '地雷グリコ/青崎有吾|冬期限定ボンボンショコラ事件/米澤穂信|檜垣澤家の炎上/永嶋恵美|少女には向かない完全犯罪/方丈貴恵|伯爵と三つの棺/潮谷験|日本扇の謎/有栖川有栖|法廷占拠 爆弾2/呉勝浩|バーニング・ダンサー/阿津川辰海|ぼくは化け物きみは怪物/白井智之|六色の蛹/櫻田智也',
    'このミス2024年版 国内': '可燃物/米澤穂信|鵼の碑/京極夏彦|あなたが誰かを殺した/東野圭吾|エレファントヘッド/白井智之|アリアドネの声/井上真偽|木挽町のあだ討ち/永井紗耶子|君のクイズ/小川哲|世界でいちばん透きとおった物語/杉井光|鈍色幻視行/恩田陸|ちぎれた鎖と光の切れ端/荒木あかね'
  },
  '直木賞': {
    '第175回直木賞': 'けんぐゎい/朝倉かすみ', '第174回直木賞': 'カフェーの帰り道/嶋津輝', '第172回直木賞': '藍を継ぐ海/伊与原新', '第171回直木賞': 'ツミデミック/一穂ミチ',
    '第170回直木賞': 'ともぐい/河﨑秋子|八月の御所グラウンド/万城目学', '第169回直木賞': '極楽征夷大将軍/垣根涼介|木挽町のあだ討ち/永井紗耶子', '第168回直木賞': '地図と拳/小川哲|しろがねの葉/千早茜',
    '第167回直木賞': '夜に星を放つ/窪美澄', '第166回直木賞': '黒牢城/米澤穂信|塞王の楯/今村翔吾', '第165回直木賞': 'テスカトリポカ/佐藤究|星落ちて、なお/澤田瞳子'
  },
  '芥川賞': {
    '第175回芥川賞': 'ゾンビ回収婦/小砂川チト', '第174回芥川賞': '時の家/鳥山まこと|叫び/畠山丑雄', '第172回芥川賞': 'DTOPIA/安堂ホセ|ゲーテはすべてを言った/鈴木結生', '第171回芥川賞': 'サンショウウオの四十九日/朝比奈秋|バリ山行/松永K三蔵',
    '第170回芥川賞': '東京都同情塔/九段理江', '第169回芥川賞': 'ハンチバック/市川沙央', '第168回芥川賞': 'この世の喜びよ/井戸川射子|荒地の家族/佐藤厚志', '第167回芥川賞': 'おいしいごはんが食べられますように/高瀬隼子',
    '第166回芥川賞': 'ブラックボックス/砂川文次', '第165回芥川賞': '貝に続く場所にて/石沢麻依|彼岸花が咲く島/李琴峰'
  }
};

// Google にまだ載っていない新しい本のために、単行本の番号を持っておく（2026-12-28 に確認）。10桁でも13桁でもよい
var WORK_ISBN = {
  '『石球城』殺人事件': '4065438675', '永遠の記憶': '416392132X', 'ファイア・ドーム': '4093867690', '月下の盤': '4152105488', '機龍警察 漆黒社会': '4152105399',
  '残火': '4488029531', '盾と矛': '404116334X', '楽園': '4065403154', 'ぼくらが夕闇を埋めた場所': '4575249203', '造反有理 文革楼の殺人': '4909735224',
  '失われた貌': '4103564113', '夜と霧の誘拐': '4065309050', '禁忌の子': '4488025692', '百年の時効': '4344044797', 'まぐさ桶の犬': '4167923416',
  'ブレイクショットの軌跡': '4152104112', '神の光': '4488029337', 'エレガンス': '430903974X', '目には目を': '4041133807', '抹殺ゴスゴッズ': '415210452X',
  'けんぐゎい': '9784334109523', 'ゾンビ回収婦': '9784065441121', 'カフェーの帰り道': '9784488029364', '時の家': '9784065412275', '叫び': '9784103567516'
};

/** 記号と空白を除いた書名。賞の一覧と検索結果を突き合わせるのに使う */
function key_(t) { return String(t || '').replace(/[（(【〈][^）)】〉]*[）)】〉]/g, '').toLowerCase().replace(/[^0-9a-zぁ-んァ-ヶー一-龠々]/g, ''); }
function sameTitle_(found, want) {
  var a = key_(found), b = key_(want);
  return a === b || (a.indexOf(b) === 0 && (b.length >= 4 || /^[上中下0-9]$/.test(a.slice(b.length))));
}
/** 﨑と崎のような字体の違いがあっても同じ人とみなす */
function foldName_(s) {
  var same = { '﨑': '崎', '髙': '高', '櫻': '桜', '澤': '沢', '嶋': '島', '濱': '浜', '濵': '浜', '惠': '恵', '德': '徳', '眞': '真', '邊': '辺', '邉': '辺', '齋': '斎', '齊': '斉', '廣': '広', '國': '国', '瀨': '瀬', '龍': '竜' };
  return norm_(s).split('').map(function (c) { return same[c] || c; }).join('');
}
function samePerson_(found, want) {
  return authors_(found).some(function (a) { return foldName_(a) === foldName_(want); });
}
/** 賞の一覧を、新しい年から順に返す */
function awardList() {
  var out = {};
  Object.keys(AWARDS).forEach(function (name) {
    var ranked = !/直木賞|芥川賞/.test(name);
    out[name] = Object.keys(AWARDS[name]).map(function (when) {
      var no = Number((when.match(/第(\d+)回/) || [])[1] || 0), label = when;
      if (no) label += '（' + (2026 - Math.floor((175 - no) / 2 + 0.5)) + '年' + (no % 2 ? '上半期' : '下半期') + '）';
      return { when: label, works: AWARDS[name][when].split('|').map(function (x, i) {
        var n = x.lastIndexOf('/');
        return { rank: ranked ? i + 1 : 0, title: x.slice(0, n), author: x.slice(n + 1) };
      }) };
    });
  });
  return out;
}

/** 賞の作品をいくつかの探し方で集める。about=true なら、あらすじも付ける（電子版も含める） */
function editions_(title, author, about, known) {
  var words = title.split(/[^0-9A-Za-zぁ-んァ-ヶー一-龠々]+/).filter(String), isbn = known || isbn13_(WORK_ISBN[title] || ''), list;
  if (useRakuten_() && !about) list = rakuten_({ title: words.join(' '), author: author });
  else {
    var t = words.map(function (x) { return 'intitle:"' + x + '"'; }).join(' ');
    var asks = [{ q: t + ' inauthor:"' + author + '"' }, { q: t + ' ' + author, langRestrict: 'ja' }, { q: words.join(' ') + ' ' + author }];
    if (isbn) asks.unshift({ q: 'isbn:' + isbn });
    list = googleMany_(asks, about);
  }
  list = list.filter(function (b) { return b.isbn === isbn && isbn || (sameTitle_(b.title, title) && samePerson_(b.author, author)); });
  return { isbn: isbn, list: list };
}

/** 押された作品を「本」に登録する。図書館にある版があればその版、なければ単行本 */
function addWork(title, author) {
  title = String(title); author = String(author);
  var found = { isbn: isbn13_(WORK_ISBN[title] || ''), list: [] }, got = {};
  try { found = editions_(title, author); } catch (e) { if (!found.isbn) throw e; }
  var alts = japan_(tidy_(found.list)).filter(function (b) { return !b.ebook; }).sort(function (a, b) { return newer_(b, a); }).slice(0, 6);
  if (found.isbn && !alts.some(function (b) { return b.isbn === found.isbn; })) alts.unshift({ isbn: found.isbn, title: title, author: author, url: '', date: '' });
  if (!alts.length) throw new Error('『' + title + '』の番号が見つかりませんでした。「本」で書名を検索してみてください');
  try { got = calil_(alts.map(function (b) { return b.isbn; })); } catch (e) { /* 図書館の確認は翌朝また行う */ }
  var b = alts.filter(function (x) { return got[x.isbn] && got[x.isbn].held; })[0] || alts[0];
  addBook(b, true);
  if (got[b.isbn] && got[b.isbn].known) applyStatus_(b.isbn, got[b.isbn], true);
  return { state: state(), held: !!(got[b.isbn] && got[b.isbn].held) };
}

/** あらすじ。いちばん長い説明を選ぶ */
function aboutWork(title, author, isbn) {
  isbn = isbn || isbn13_(WORK_ISBN[title] || '');
  var found = { isbn: isbn, list: [] };
  if (props_().getProperty('GOOGLE_KEY')) {
    try { found = editions_(String(title), String(author), true, isbn); } catch (e) { console.error('あらすじ: ' + e.message); }
  }
  var paper = found.list.filter(function (b) { return b.isbn && !b.ebook; })[0];
  var text = found.list.map(function (b) { return b.about || ''; }).sort(function (a, b) { return b.length - a.length; })[0] || '';
  text = text.replace(/<br\s*\/?>|<\/p>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&').trim();
  return { text: text, isbn: found.isbn || (paper ? paper.isbn : '') };
}

function baseTitle_(t) { return norm_(String(t || '').replace(/[（(【〈][^）)】〉]*[）)】〉]/g, '')) || norm_(t); }
/** 登録済み・好き・違う と答えた本 */
function known_() {
  var isbn = {}, title = {};
  ['本', '好み'].forEach(function (n) { rows_(n).forEach(function (r) { isbn[r['ISBN']] = 1; title[baseTitle_(r['書名'])] = 1; }); });
  return function (b) { return !!(isbn[b.isbn] || title[baseTitle_(b.title)]); };
}
/** 小説の手がかりになる作家。登録した作家、好きな本の著者、登録した本の著者 */
function fans_() {
  var out = [], seen = {};
  function put(name, why, w) { var k = norm_(name); if (k && !seen[k]) { seen[k] = 1; out.push({ name: name, why: why, w: w }); } }
  function from(r, w) {
    var g = String(r['ジャンル'] || '');
    if (g.indexOf('実用:') === 0 || isPractical_(g)) return;
    authors_(r['著者']).slice(0, 3).forEach(function (a) { put(a, '『' + r['書名'].slice(0, 24) + '』の著者', w); });
  }
  rows_('作家').forEach(function (a) { put(a['作家名'], 'お気に入り作家', 3); });
  rows_('好み').forEach(function (r) { if (r['評価'] === '好き') from(r, 3); });
  rows_('本').forEach(function (r) { from(r, 1); });
  return out;
}
function shuffle_(list) {
  return list.map(function (x) { return [Math.random(), x]; }).sort(function (a, b) { return a[0] - b[0]; }).map(function (x) { return x[1]; });
}
/** 重みの大きい人ほど選ばれやすいくじで、n人選ぶ */
function draw_(list, n) {
  return list.map(function (x) { return [Math.pow(Math.random(), 1 / x.w), x]; }).sort(function (a, b) { return b[0] - a[0]; }).slice(0, n).map(function (x) { return x[1]; });
}
/** 発売前か。年や月までしかわからない日付は、その範囲で比べる */
function unreleased_(s) {
  var m = String(s || '').match(/\d+/g) || [];
  var d = m.slice(0, 3).map(function (x) { return x.length < 2 ? '0' + x : x; }).join('-');
  return !!d && d > today_().slice(0, d.length);
}
/** 小説の候補。手がかりの作家ごとに、いろいろな並びで集める */
function novels_() {
  var fans = fans_();
  if (!fans.length) throw new Error('先に、好きな作家か本を登録してください。それを手がかりに選びます');
  if (useRakuten_()) return novelRakuten_().map(function (b, i) { b.score = 2 - i / 60; return b; });
  var picked = draw_(fans, 10), asks = [], seen = {}, have = known_(), out = [];
  picked.forEach(function (f) {
    var q = 'inauthor:"' + person_(f.name) + '"';
    asks.push({ q: q, langRestrict: 'ja' }, { q: q, langRestrict: 'ja', startIndex: 40 }, { q: q, langRestrict: 'ja', orderBy: 'newest' });
  });
  var all = japan_(googleMany_(asks));
  picked.forEach(function (f) {
    all.filter(function (b) {
      return b.title && !seen[b.isbn] && !have(b) && !unreleased_(b.date) && wrote_(b, f.name) &&
        !/Comics|コミック|漫画|まんが/i.test(b.cat + ' ' + b.title + ' ' + b.publisher) && !/[（(]\d+[）)]$/.test(b.title);
    }).map(function (b) {
      b.score = f.w / 3 * 0.5 + newness_(b.date, 15) * 0.6 + (1 - Math.min(b.pos, 80) / 80) * 0.5; b.why = f.why;
      return b;
    }).sort(function (a, b) { return b.score - a.score; }).slice(0, 20).forEach(function (b) { seen[b.isbn] = 1; out.push(b); });
  });
  return out;
}

function practical_(field) {
  var f = FIELDS.filter(function (x) { return norm_(x.name) === norm_(field); })[0] || { name: field };
  var words = f.words || [f.name], all = [];
  if (useRakuten_()) {
    words.forEach(function (w) {
      ['reviewCount', '-releaseDate'].forEach(function (o) {
        all = all.concat(rakuten_({ title: w, sort: o }).filter(function (b) { return isPractical_(b.genre); }));
      });
    });
  } else {
    var asks = [];
    words.forEach(function (w) {
      var q = w.split(/[\s　]+/).map(function (x) { return 'intitle:"' + x + '"'; }).join(' ');
      // 言葉が1つの分野は、そのぶん深く探す
      (words.length > 1 ? [0, 40] : [0, 40, 80, 120]).forEach(function (n) { asks.push({ q: q, langRestrict: 'ja', startIndex: n }); });
      [q + ' 入門', q + ' 本', q + ' 文庫', q + ' 新書'].slice(0, words.length > 1 ? 2 : 4).forEach(function (x) { asks.push({ q: x, langRestrict: 'ja' }); });
      asks.push({ q: q, langRestrict: 'ja', orderBy: 'newest' });
    });
    all = googleMany_(asks);
  }
  var oldest = dayFromNow_(-365 * (f.years || 20)), have = known_(), seen = {};
  // 電子版の番号でも、図書館にあるかは確かめる（紙と同じ番号で載っている本があるため）
  var pool = japan_(all).filter(function (b) {
    var d = parseDate_(b.date);
    if (!b.title || seen[b.isbn] || have(b) || (d && d < oldest) || unreleased_(b.date)) return false;
    if (/Comics|^Fiction|Juvenile/i.test(b.cat) || /コミック|小説/.test(b.title + b.publisher)) return false;
    return (seen[b.isbn] = true);
  });
  // 点数: 検索での関連の強さ＋新しさ＋入門・基本の本を少し優先（貸出可の本は、あとで加点）
  return pool.map(function (b, i) {
    b.score = (1 - Math.min(b.pos == null ? i : b.pos, 160) / 160) * 0.8 + newness_(b.date, f.years || 20) * 0.6 + (/入門|基本|教科書|図解|はじめて|超訳|図鑑/.test(b.title) ? 0.2 : 0);
    return b;
  });
}

/** 楽天のキーがあるとき: ジャンルと評価も使って小説を選ぶ */
function novelRakuten_() {
  fillGenres_();
  var fits = isNovel_, roots = ['001004'];
  var mine = rows_('本'), rated = rows_('好み'), favs = {}, skip = {}, titles = {}, weight = {}, because = {};
  var fans = fans_();
  fans.forEach(function (f) { favs[norm_(f.name)] = f.why; });

  function learn(genres, w, title) {
    if (!fits(genres)) return;
    String(genres).split('/').forEach(function (g) {
      if (roots.indexOf(g.slice(0, 6)) < 0) return;
      var k = g.slice(0, 9);
      weight[k] = (weight[k] || 0) + w;
      if (w > 0) because[k] = title;
    });
  }
  mine.forEach(function (r) { skip[r['ISBN']] = 1; titles[norm_(r['書名'])] = 1; learn(r['ジャンル'], r['自分'] === '借りた' ? 3 : 2, r['書名']); });
  rated.forEach(function (r) {
    skip[r['ISBN']] = 1; titles[norm_(r['書名'])] = 1;
    learn(r['ジャンル'], r['評価'] === '好き' ? 3 : -1, r['書名']);
  });

  // 好きなジャンルを重みに応じて選ぶ。手がかりがなければ全体から
  var liked = Object.keys(weight).filter(function (k) { return weight[k] > 0; }), bag = [], genres = [];
  liked.forEach(function (k) { for (var i = 0; i < Math.min(weight[k], 12); i++) bag.push(k); });
  for (var t = 0; t < 12 && genres.length < 2 && bag.length; t++) {
    var g = pick_(bag); if (genres.indexOf(g) < 0) genres.push(g);
  }
  // 毎回1枠は少し広めに探して、偏りすぎを防ぐ
  genres.push(pick_(roots));

  var pool = {}, firstError = null;
  genres.forEach(function (g) {
    try {
      rakuten_({ booksGenreId: g, sort: pick_(['sales', 'reviewCount', 'reviewCount']), page: 1 + Math.floor(Math.random() * 4) })
        .forEach(function (b) { if (!pool[b.isbn]) { b.from = g; pool[b.isbn] = b; } });
    } catch (e) { firstError = firstError || e; }
  });

  // お気に入り作家の、まだ登録していない本も候補に入れる
  draw_(fans, 3).forEach(function (f) {
    try { rakuten_({ author: f.name, sort: 'reviewCount' }).forEach(function (b) { pool[b.isbn] = pool[b.isbn] || b; }); }
    catch (e) { firstError = firstError || e; }
  });

  var list = Object.keys(pool).map(function (k) { return pool[k]; }).filter(function (b) {
    return !skip[b.isbn] && !titles[norm_(b.title)] && fits(b.genre);
  });
  if (!list.length && firstError) throw firstError;

  list.forEach(function (b) {
    var score = (b.rating * b.reviews + 3.6 * 8) / (b.reviews + 8), hit = '';
    b.genre.split('/').forEach(function (g) {
      var w = weight[g.slice(0, 9)] || 0;
      score += Math.max(-1.5, Math.min(w, 6) * 0.15);
      if (w > 0 && !hit) hit = because[g.slice(0, 9)];
    });
    var fav = authors_(b.author).filter(function (a) { return favs[norm_(a)]; })[0];
    if (fav) score += 0.8;
    b.score = score + Math.random() * 0.9;
    b.why = fav ? favs[norm_(fav)] : hit ? '『' + hit.slice(0, 24) + (hit.length > 24 ? '…' : '') + '』と近いジャンル' : 'よく読まれている本';
  });
  list.sort(function (a, b) { return b.score - a.score; });
  var used = {}, out = [];
  list.forEach(function (b) {
    var a = norm_(authors_(b.author)[0] || b.isbn);
    used[a] = (used[a] || 0) + 1;
    if (out.length < 60 && used[a] <= 6) out.push(b);
  });
  return out;
}

/** ジャンルがまだわからない登録済みの本を、少しずつ楽天で調べて覚える */
function fillGenres_() {
  var todo = [];
  ['好み', '本'].forEach(function (name) {
    rows_(name).filter(function (x) { return !x['ジャンル']; }).reverse().forEach(function (x) { todo.push([name, x['ISBN']]); });
  });
  todo.slice(0, 6).forEach(function (t) {
    var hit;
    try { hit = rakuten_({ isbn: t[1] })[0]; } catch (e) { return; }
    locked_(function () {
      rows_(t[0]).forEach(function (r) { if (r['ISBN'] === t[1]) set_(t[0], r._row, 'ジャンル', (hit && hit.genre) || '不明'); });
    });
  });
}

function unrate(isbn) {
  locked_(function () { drop_('好み', 'ISBN', isbn); });
  return state();
}

function rate(b, liked) {
  locked_(function () {
    drop_('好み', 'ISBN', b.isbn);
    add_('好み', [{ 'ISBN': b.isbn, '書名': b.title, '評価': liked ? '好き' : '違う', 'ジャンル': b.genre, '著者': b.author, '日付': today_() }]);
  });
  if (liked && b.image) saveCovers_([[b.isbn, cover_(b.image)]]);
  return state();
}

/* ---------- 表紙 ---------- */
function cover_(url) {
  url = String(url || '').replace(/^http:/, 'https:').replace(/&edge=curl/, '');
  return /^https:\/\//.test(url) ? url : '';
}
function saveCovers_(list) {
  locked_(function () {
    var have = {};
    rows_('表紙').forEach(function (r) { have[r['ISBN']] = r; });
    var add = [];
    list.forEach(function (x) {
      var r = have[x[0]];
      if (!r) add.push({ 'ISBN': x[0], 'URL': x[1] || '-', '日付': today_() });
      else if (x[1] || r['URL'] === '-') { set_('表紙', r._row, 'URL', x[1] || '-'); set_('表紙', r._row, '日付', today_()); }
    });
    add_('表紙', add);
  });
}

/** まだ調べていない本。見つからなかった本は、30日たったら調べ直す */
function coverless_() {
  var known = {}, old = dayFromNow_(-30), out = [], seen = {};
  rows_('表紙').forEach(function (r) { if (r['URL'] !== '-' || r['日付'] > old) known[r['ISBN']] = 1; });
  ['本', '好み', '新刊'].forEach(function (name) {
    rows_(name).forEach(function (r) {
      if (!r['書名'] || r['評価'] === '違う' || known[r['ISBN']] || seen[r['ISBN']]) return;
      seen[r['ISBN']] = 1;
      out.push(r);
    });
  });
  return out;
}

/** 表紙を少しずつ集める（画面の裏で呼ぶ）。紙の本になければ、同じ書名の電子版の表紙を借りる */
function fillCovers() {
  var todo = coverless_(), found = [];
  if (!todo.length || !props_().getProperty('GOOGLE_KEY')) return { covers: covers_(), left: 0 };
  todo.slice(0, 6).forEach(function (r) {
    try {
      var hit = googleRaw_({ q: 'isbn:' + r['ISBN'] }).filter(function (b) { return b.image && b.isbn === r['ISBN']; })[0];
      var title = r['書名'].replace(/[（(][^）)]*[）)]\s*$/, '').trim(), who = authors_(r['著者'] || r['作家'])[0] || '';
      if (!hit && title.indexOf('ISBN') !== 0) {
        hit = googleRaw_({ q: 'intitle:"' + title.replace(/"/g, '') + '" ' + person_(who), langRestrict: 'ja' }).filter(function (b) {
          return b.image && norm_(b.title) === norm_(title) && (!who || wrote_(b, who));
        })[0];
      }
      found.push([r['ISBN'], hit ? hit.image : '']);
    } catch (e) { console.error('表紙: ' + e.message); }
  });
  saveCovers_(found);
  return { covers: covers_(), left: found.length ? todo.length - found.length : 0 };
}
function covers_() {
  var out = {};
  rows_('表紙').forEach(function (r) { if (r['URL'] !== '-') out[r['ISBN']] = r['URL']; });
  return out;
}

/* ---------- 画面のHTML ---------- */
function page_() {
  return String.raw`<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><base target="_blank"><style>
:root{color-scheme:light;--ink:#17212b;--sub:#5a6673;--line:#e3e7ec;--main:#0b4f8a;--deep:#083a66;--soft:#e8f1f9;--sun:#ffd84a;--round:"Hiragino Maru Gothic ProN","Hiragino Sans","Noto Sans JP",sans-serif}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:#fff;color:var(--ink);font:16px/1.55 "Hiragino Sans","Noto Sans JP",sans-serif;padding-bottom:96px;-webkit-tap-highlight-color:transparent}
header{background:var(--main);color:#fff;padding:16px 16px 0;overflow:hidden}
header>div{max-width:680px;margin:auto}.top{display:flex;justify-content:space-between;align-items:center;gap:12px}
h1{font:700 26px/1.2 var(--round);margin:0}#sum{display:flex;gap:16px;margin:0;font-size:13px;text-align:center}#sum b{display:block;font:700 24px/1.1 var(--round)}#sum .hot b{color:var(--sun)}
#spines{display:flex;align-items:flex-end;gap:3px;height:58px;margin-top:10px}#spines i{flex:1 1 0;max-width:22px;border-radius:3px 3px 0 0;box-shadow:inset 0 9px 0 -6px rgba(255,255,255,.55),inset 0 16px 0 -14px rgba(255,255,255,.55)}
main{padding:18px 16px;max-width:712px;margin:auto}h2{font:700 20px/1.35 var(--round);margin:30px 0 10px}section>h2:first-child{margin-top:0}
h3{font:700 17px/1.4 var(--round);margin:26px 0 10px}h4{font:700 15px/1.4 var(--round);margin:22px 0 4px;padding-bottom:6px;border-bottom:2px solid var(--main)}.rw{display:grid;grid-template-columns:22px 58px minmax(0,1fr);gap:10px;align-items:start;padding:14px 0;border-bottom:1px solid var(--line);scroll-margin-top:10px}.rw>i{font:700 17px/1.4 var(--round);color:var(--main);text-align:center}.rw strong{display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;overflow:hidden;line-height:1.45}.rw .sub{display:block}.rw .cov b{font-size:9px;line-height:1.3}.rw .cov i{font-size:8px}.rw .act{gap:6px;margin-top:10px}.rw .act button{padding:6px 14px;font-size:14px}.rw .act .quiet{padding:6px 8px}
.seg{display:grid;grid-template-columns:repeat(3,1fr);background:var(--soft);border-radius:14px;padding:4px;gap:4px;margin:14px 0}.seg button{border:0;border-radius:11px;background:none;color:var(--sub);min-height:44px;padding:6px}.seg button[aria-pressed=true]{background:#fff;color:var(--main);box-shadow:0 1px 4px rgba(23,33,43,.18)}
.chips{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px}.chips button{padding:6px 14px;font-size:14px}
.plot p{white-space:pre-wrap;line-height:1.8}#out-novel,#out-practical{scroll-margin-top:4px}h3 small{font-size:14px;color:var(--sub);margin-left:6px}
section[hidden]{display:none}p{margin:6px 0}.sub{color:var(--sub);font-size:14px}a{color:var(--main)}
textarea,input{font:inherit;font-size:16px;width:100%;border:1.5px solid #b4bec9;border-radius:12px;padding:10px 14px;background:#fff;color:var(--ink)}input{min-height:48px}
button,a.btn{font:600 15px/1.3 "Hiragino Sans","Noto Sans JP",sans-serif;min-height:44px;border-radius:22px;border:1.5px solid var(--main);background:#fff;color:var(--main);padding:8px 16px}
button:active,a.btn:active{transform:scale(.97)}button.go,a.btn{background:var(--main);color:#fff}a.btn{display:inline-flex;align-items:center;text-decoration:none}button:disabled{opacity:.45}
button.quiet{border-color:transparent;background:none;color:var(--sub);font-weight:400;padding:8px 10px}
:focus-visible{outline:3px solid #f2a900;outline-offset:2px}
form{display:flex;gap:8px;flex-wrap:wrap}form input{flex:1 1 180px}
.cov{position:relative;aspect-ratio:2/3;border-radius:3px 7px 7px 3px;overflow:hidden;color:#fff;padding:12% 9% 8% 15%;display:flex;flex-direction:column;justify-content:space-between;box-shadow:0 1px 2px rgba(23,33,43,.25),0 5px 12px rgba(23,33,43,.16)}
.cov::after{content:"";position:absolute;inset:0 auto 0 0;width:7%;background:rgba(0,0,0,.16)}
.cov b{font:700 12px/1.35 var(--round);display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:5;overflow:hidden;overflow-wrap:anywhere}.cov i{font-style:normal;font-size:10px;white-space:nowrap;overflow:hidden}
.cov img{position:absolute;inset:0;width:100%;height:100%;object-fit:cover;background:#fff;opacity:0}.cov.ok img{opacity:1}
.b{display:grid;grid-template-columns:84px minmax(0,1fr);gap:14px;padding:16px 0;border-bottom:1px solid var(--line);align-items:start}
.b strong{display:block;font-size:17px;line-height:1.4;overflow-wrap:anywhere}.lk{display:flex;flex-wrap:wrap;gap:2px 14px;font-size:14px;margin:6px 0 0}.lk a{padding:6px 0}
.act{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px}
.hall{background:var(--sun);margin:20px -16px 0;padding:18px 16px 6px}.hall h3{margin:0;font-size:20px}.hall .b{border-color:rgba(23,33,43,.18)}.hall .b:last-child{border:0}.hall .sub,.hall h3 small{color:#4b4320}.hall button.quiet{color:#4b4320}
.shelf{display:grid;grid-template-columns:repeat(auto-fill,minmax(94px,1fr));gap:18px 14px}
.shelf button{all:unset;display:block;cursor:pointer;box-sizing:border-box}.shelf button:active{transform:scale(.97)}.shelf button:focus-visible{outline:3px solid #f2a900;outline-offset:3px}
.shelf span{display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:2;overflow:hidden;font-size:13px;line-height:1.4;margin-top:8px}.shelf em{display:block;font-style:normal;font-size:12px;color:var(--sub)}
.st{display:inline-block;font-size:13px;font-weight:600;margin-top:6px;padding:3px 10px;border-radius:12px;background:#eceff2}
.st.in{background:var(--ink);color:#fff}.st.mine{background:var(--main);color:#fff}.st.on{background:#17683a;color:#fff}.st.off{background:#5d6875;color:#fff}
.row{display:flex;gap:12px;align-items:center;border-bottom:1px solid var(--line);padding:8px 0}.row>span{flex:1;overflow-wrap:anywhere}.row>i{flex:none;width:38px;height:38px;border-radius:50%;color:#fff;display:grid;place-items:center;font:700 16px var(--round)}
label{display:block;margin:14px 0 4px;font-weight:600}.warn{background:#fff3c4;padding:12px 14px;border-radius:12px}
summary{min-height:44px;padding:10px 0;font-weight:700;margin-top:18px}.wide{width:100%;min-height:56px;margin-top:8px}#f-field{margin-top:12px}
dialog{border:0;padding:0;width:100%;max-width:560px;margin:auto auto 0;border-radius:22px 22px 0 0;color:var(--ink);max-height:88vh}dialog::backdrop{background:rgba(8,30,52,.55)}
.dlg{padding:20px 18px calc(24px + env(safe-area-inset-bottom))}.dlg .b{grid-template-columns:112px minmax(0,1fr);border:0;padding:0 0 12px}.x{float:right}
#msg{position:fixed;left:12px;right:12px;bottom:92px;background:var(--ink);color:#fff;padding:13px 16px;border-radius:14px;max-width:640px;margin:auto;z-index:5}#msg[hidden]{display:none}
#msg.busy::before{content:"";display:inline-block;width:14px;height:14px;border:2px solid #fff;border-right-color:transparent;border-radius:50%;margin-right:10px;vertical-align:-2px;animation:t .8s linear infinite}@keyframes t{to{transform:rotate(1turn)}}
nav{position:fixed;bottom:0;left:0;right:0;display:flex;background:#fff;border-top:1px solid var(--line);z-index:4}
nav button{flex:1;border:0;border-radius:0;min-height:64px;padding:7px 2px;color:var(--sub);font-size:12px;display:grid;justify-items:center;gap:2px;background:none}
nav svg{width:26px;height:26px;fill:none;stroke:currentColor;stroke-width:1.8;stroke-linecap:round;stroke-linejoin:round}nav button[aria-current=page]{color:var(--main)}nav button[aria-current=page] svg{fill:var(--sun)}
@media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}}
</style></head><body>
<header><div class="top"><h1>としょまち</h1><p id="sum"></p></div><div id="spines" aria-hidden="true"></div></header>
<main>
<section id="t-books">
<form id="f-book"><input id="q" aria-label="書名・著者名・ISBN" placeholder="書名・著者名・ISBNでさがす"><button class="go">さがす</button></form>
<div id="found"></div><div id="books"></div>
<details><summary>ISBNでまとめて登録</summary><p class="sub">1行に1冊、「ISBN 書名／著者／発売日」の形で貼ってください。ISBNだけでも登録できます。</p><form id="f-many"><textarea id="many" rows="5" aria-label="ISBNの一覧"></textarea><button class="go">まとめて登録</button></form></details></section>
<section id="t-authors" hidden><h2>お気に入りの作家</h2>
<form id="f-author"><input id="qa" aria-label="作家名" placeholder="作家名"><button class="go">さがす</button></form>
<div id="cands" class="act"></div><div id="authors"></div><h2>新刊・発売予定</h2><p class="sub">自動で入荷待ちに入ります。図書館に入ったらメールします。</p><div id="news"></div></section>
<section id="t-rec" hidden><h2>おすすめ</h2><p class="warn" id="rec-off">「設定」で Google ブックスのAPIキーを入れると使えます。</p>
<div class="seg" id="seg"><button data-k="novel">小説</button><button data-k="award">賞</button><button data-k="practical">実用書</button></div>
<div id="p-novel"><p class="sub">登録した作家と、登録した本・好きな本の著者の作品から選びます。</p><button class="go wide" id="r-novel">小説をさがす</button><div id="out-novel"></div>
<details><summary id="like-n">好きな本</summary><p class="sub">「好き」を押した本です。小説選びの手がかりになります。</p><div id="likes"></div></details></div>
<div id="p-award" hidden><p class="sub">新しい年から順に並びます。</p><div class="chips" id="awards"></div><div id="out-award"></div></div>
<div id="p-practical" hidden><p class="sub">分野を選ぶと、図書館にある本を先に出します。</p><div class="chips" id="fields"></div>
<form id="f-field"><input id="qf" aria-label="ほかの分野" placeholder="ほかの分野（例：園芸）" maxlength="30"><button class="go">さがす</button></form><div id="out-practical"></div>
<p class="sub"><a href="https://seek.city.ube.yamaguchi.jp/WebOpac/webopac/index.do" target="_blank" rel="noopener">宇部市立図書館の検索ページで探す</a></p></div></section>
<section id="t-set" hidden><h2>設定</h2><div id="status"></div>
<h2>通知</h2><p id="now"></p><div class="act"><button id="b-daily"></button><button id="b-mail">テストメール</button><button id="b-now">今すぐチェック</button></div>
<p class="sub">毎朝7時台に確認し、入荷か新刊があった日だけメールします。</p>
<h2>キー</h2><form id="f-set" style="display:block" autocomplete="off">
<label for="s4">Google ブックス APIキー</label><input id="s4" autocomplete="off" autocapitalize="off" autocorrect="off">
<label for="s3">カーリル アプリケーションキー</label><input id="s3" type="password" autocomplete="off">
<details><summary>楽天ブックスを使う（任意）</summary><label for="s1">楽天 アプリケーションID</label><input id="s1" autocomplete="off" autocapitalize="off" autocorrect="off">
<label for="s2">楽天 アクセスキー</label><input id="s2" autocomplete="off" autocapitalize="off" autocorrect="off"></details>
<p class="sub">変えたい欄だけ入れてください。保存後は表示されません。</p>
<button class="go">保存して接続テスト</button></form><div id="test"></div>
<details><summary>新刊さがしの中身を見る</summary><p class="sub">登録した作家について、情報元から返ってきた本を新しい順に出します。</p><button id="b-look">調べる</button><div id="look"></div></details>
<p><a id="sheet" href="#">保存データ（スプレッドシート）を開く</a></p>
<p class="sub">蔵書情報：<a href="https://calil.jp/">カーリル</a>　書籍情報：<a id="src" href="https://books.google.co.jp/"></a><br>表紙：<a href="https://books.google.co.jp/">Google ブックス</a></p><p class="sub" id="ver"></p></section>
</main><dialog id="dlg"><div class="dlg" id="dlg-in"></div></dialog><div id="msg" role="status" hidden></div>
<nav><button data-t="books"><svg viewBox="0 0 24 24"><path d="M12 6.5C10 5 7 4.500 3.500 4.500v13C7 17.500 10 18 12 19.500c2-1.500 5-2 8.500-2v-13C17 4.500 14 5 12 6.500zM12 6.500v13"/></svg>本</button><button data-t="authors"><svg viewBox="0 0 24 24"><path d="M4 20l1-4.500L16.500 4a2 2 0 0 1 3 3L8 18.500zM14.500 6l3 3"/></svg>作家</button><button data-t="rec"><svg viewBox="0 0 24 24"><path d="M12 3.500l2.600 5.400 5.900.8-4.300 4.100 1 5.900L12 16.900l-5.200 2.800 1-5.900L3.500 9.700l5.900-.8z"/></svg>おすすめ</button><button data-t="set"><svg viewBox="0 0 24 24"><path d="M4 7h9M17 7h3M4 17h3M11 17h9"/><circle cx="15" cy="7" r="2"/><circle cx="9" cy="17" r="2"/></svg>設定</button></nav>
<script>{
const FIRST=/*STATE*/null;
const $=i=>document.getElementById(i);let S=null,timer,field='',award='',AW=null;
const call=(fn,...a)=>new Promise((ok,ng)=>google.script.run.withSuccessHandler(ok).withFailureHandler(ng).api(fn,a));
const say=(t,busy)=>{clearTimeout(timer);$('msg').textContent=t;$('msg').hidden=!t;$('msg').className=busy?'busy':'';if(t&&!busy)timer=setTimeout(()=>$('msg').hidden=true,4000)};
const why=e=>String(e.message||e).replace(/^.*?Error: /,'');
const run=async(btn,wait,job)=>{if(btn)btn.disabled=true;say(wait,true);try{const r=await job();say(typeof r==='string'?r:'')}catch(e){say(why(e))}finally{if(btn)btn.disabled=false}};
const el=(t,p={},...c)=>{const e=Object.assign(document.createElement(t),p);e.append(...c.filter(x=>x!=null));return e};
const safe=u=>/^https:\/\//.test(u||'')?u:'';
const sig=s=>JSON.stringify([s.books,s.authors,s.news,s.likes.map(r=>r.ISBN)].map(l=>l.map(r=>typeof r==='string'?r:{...r,_row:0})));
/* 画面を先に変え、保存は裏で順番に行う。失敗したら保存済みの内容に戻す */
let line=Promise.resolve(),left=0;
const later=(fn,...a)=>{left++;line=line.then(()=>call(fn,...a)).then(r=>{if(--left===0&&r){const s=r.state||r;if(s.books&&sig(s)!==sig(S))draw(s)}return r},async e=>{left--;say('保存できませんでした。'+why(e));try{draw(await call('state'))}catch(_){}});return line};
const TINT=['#0b4f8a','#c2412d','#17683a','#7a3e9d','#b86a00','#0f7173','#a3245c','#3d4a5c'];
const tint=k=>TINT[[...String(k)].reduce((n,c,i)=>n+c.charCodeAt(0)*(i+3),0)%TINT.length];
const i10=s=>{if(!s.startsWith('978'))return s;const d=s.slice(3,12);let n=0;for(let i=0;i<9;i++)n+=d[i]*(10-i);const c=(11-n%11)%11;return d+(c===10?'X':c)};
const names=s=>String(s||'').split('/').map(x=>x.trim()).filter(Boolean);
const pic={};
const cov=b=>{const u=safe(b.image||S.covers[b.isbn]),c=el('div',{className:'cov'+(u&&pic[u]===1?' ok':'')},el('b',{textContent:b.title}),el('i',{textContent:names(b.author)[0]||''}));c.style.background=tint(b.isbn);
 if(u&&pic[u]!==0){const m=el('img',{alt:'',loading:'lazy',decoding:'async',referrerPolicy:'no-referrer'}),no=()=>{pic[u]=0;c.classList.remove('ok');m.remove()};m.onload=()=>{if(m.naturalWidth<40)return no();pic[u]=1;c.classList.add('ok')};m.onerror=no;m.src=u;c.append(m)}return c};
const few=a=>{const n=names(a);return n.length>3?n.slice(0,3).join('・')+' ほか':n.join('・')};
const card=(b,acts,extra)=>el('div',{className:'b'},cov(b),el('div',{},el('strong',{textContent:b.title}),el('span',{className:'sub',textContent:[few(b.author),b.publisher,b.date].filter(Boolean).join('　')}),extra,
 el('p',{className:'lk'},el('a',{href:'https://www.books.or.jp/book-details/'+b.isbn,textContent:'あらすじを見る'}),el('a',{href:'https://calil.jp/book/'+i10(b.isbn),textContent:'図書館の状況を見る（カーリル）'})),el('div',{className:'act'},...acts)));
const btn=(t,c,f)=>{const b=el('button',{type:'button',textContent:t,className:c});b.onclick=()=>f(b);return b};
const shut=()=>{if($('dlg').open)$('dlg').close()};
const open=(b,acts,extra)=>{$('dlg-in').replaceChildren(btn('閉じる','quiet x',shut),el('div',{style:'clear:both'}),card(b,acts,extra));$('dlg').showModal()};
$('dlg').onclick=e=>{if(e.target===$('dlg'))shut()};
const shelf=(l,acts,note)=>el('div',{className:'shelf'},...l.map(r=>{const b=from(r),x=el('button',{type:'button'},cov(b),el('span',{textContent:b.title}),el('em',{textContent:note(r)}));x.onclick=()=>open(b,acts(r),st(note(r)));return x}));
const has=i=>S.books.find(b=>b.ISBN===i);
const row=b=>({ISBN:b.isbn,'書名':b.title,'著者':b.author,URL:b.url||'','発売日':b.date||'','状態':'未確認','通知済み':'','予約URL':'','自分':'','自分の日付':''});
const regBtn=(b,label)=>{const h=has(b.isbn),x=btn(h?(h['自分']==='借りた'?'借りた本':'登録済み'):label||'入荷を待つ','go',()=>{x.disabled=true;x.textContent='登録済み';S.books.unshift(row(b));if(b.image)S.covers[b.isbn]=b.image;draw(S);say('登録しました。図書館を確認しています…',true);later('addBook',b,true);later('checkBook',b.isbn).then(r=>{if(!r)return;const g=r.state.books.find(k=>k.ISBN===b.isbn);say(r.note||(g&&held(g)?'図書館にあります！':'入荷待ちに入れました'))})});x.disabled=!!h;return x};
const likeBtn=b=>S.likes.some(r=>r.ISBN===b.isbn)?[]:[btn('読んで好きだった','',y=>{y.remove();like(b)})];
const like=b=>{S.likes=S.likes.filter(r=>r.ISBN!==b.isbn);S.likes.unshift(row(b));if(b.image)S.covers[b.isbn]=b.image;draw(S);later('rate',b,true);say('好きな本に加えました')};
const authBtn=b=>names(b.author).slice(0,1).filter(n=>!S.authors.some(a=>a['作家名']===n)).map(n=>btn(n+' の新刊も通知','',y=>run(y,'作家を登録中…',async()=>{draw(await call('addAuthor',n));setTimeout(()=>y.remove());return n+' を登録しました'})));
const from=r=>({isbn:r.ISBN,title:r['書名'],author:r['著者'],url:r['URL'],date:r['発売日']});
const st=(t,on)=>el('div',{},el('span',{className:'st'+(on?' in':''),textContent:t}));
const empty=t=>el('p',{className:'sub',textContent:t});
const held=r=>r['状態']!=='未所蔵'&&r['状態']!=='未確認',day=r=>String(r['自分の日付']||'').slice(5).replace('-','/').replace(/\b0/g,'');
const mark=(t,c,r,m,done)=>btn(t,c,()=>{shut();r['自分']=m;r['自分の日付']=m?new Date().toLocaleDateString('sv-SE'):'';draw(S);later('setMine',r.ISBN,m);say(done)});
const del=r=>btn('削除','quiet',y=>{if(!y.dataset.sure){y.dataset.sure=1;y.textContent='もう一度押すと削除';return}shut();S.books=S.books.filter(b=>b.ISBN!==r.ISBN);draw(S);later('removeBook',r.ISBN);say('削除しました')});
const head=(t,n)=>el('h3',{},t,el('small',{textContent:n+'冊'}));
const person=(t,b)=>{const i=el('i',{textContent:t[0]||''});i.style.background=tint(t);return el('div',{className:'row'},i,el('span',{textContent:t}),b)};
function draw(s){S=s;const ro=s.source==='楽天ブックス',B=s.books,here=B.filter(r=>!r['自分']&&held(r)),mine=B.filter(r=>r['自分']==='予約中'),wait=B.filter(r=>!r['自分']&&!held(r)),old=B.filter(r=>r['自分']==='借りた').sort((a,b)=>a['自分の日付']<b['自分の日付']?1:-1);
 $('sum').replaceChildren(...[['図書館に',here.length,here.length?'hot':''],['予約中',mine.length,''],['入荷待ち',wait.length,'']].map(([t,n,c])=>el('span',{className:c},el('b',{textContent:n}),t)));
 $('spines').replaceChildren(...Array.from({length:26},(_,i)=>{const r=[...here,...mine,...wait,...old][i],x=el('i'),k=r?r.ISBN:'';x.style.height=(r?34+[...k].reduce((n,c)=>n+ +c,0)*7%22:24+i*11%16)+'px';x.style.background=r?(tint(k)==='#0b4f8a'?'#ffd84a':tint(k)):'rgba(255,255,255,.14)';return x}));
 const out=[];
 if(here.length)out.push(el('div',{className:'hall'},head('図書館にあります',here.length),...here.map(r=>card(from(r),[/^https?:\/\//.test(r['予約URL'])?el('a',{className:'btn',href:r['予約URL'],textContent:'予約ページを開く'}):null,mark('予約した','',r,'予約中','予約中にしました'),mark('借りた','',r,'借りた','借りた本に移しました'),del(r)].filter(Boolean),st(r['状態'],true)))));
 if(mine.length)out.push(head('予約中',mine.length),...mine.map(r=>card(from(r),[mark('借りた','go',r,'借りた','借りた本に移しました'),mark('予約をやめた','quiet',r,'','予約中を外しました')],el('div',{},el('span',{className:'st mine',textContent:'予約中（'+day(r)+'に記録）'}),el('p',{className:'sub',textContent:'図書館：'+r['状態']})))));
 if(wait.length)out.push(head('入荷待ち',wait.length),shelf(wait,r=>[del(r)],r=>r['状態']==='未確認'?'これから確認':r['発売日']?r['発売日']+' 発売':'入荷待ち'));
 if(!out.length)out.push(empty('待っている本はありません。上でさがして「入荷を待つ」を押してください。'));
 if(old.length)out.push(el('details',{open:!!($('old')&&$('old').open),id:'old'},el('summary',{textContent:'借りた本（'+old.length+'冊）'}),shelf(old,r=>[...likeBtn(from(r)),mark('一覧に戻す','quiet',r,'','一覧に戻しました'),del(r)],r=>day(r)+'に記録')));
 $('books').replaceChildren(...out);
 $('like-n').textContent='好きな本（'+s.likes.length+'冊）';$('likes').replaceChildren(shelf(s.likes,r=>[btn('好きな本から外す','quiet',()=>{shut();S.likes=S.likes.filter(x=>x.ISBN!==r.ISBN);draw(S);later('unrate',r.ISBN);say('外しました')})],r=>names(r['著者'])[0]||''));
 $('authors').replaceChildren(...s.authors.map(a=>person(a['作家名'],btn('解除','quiet',()=>{const n=a['作家名'];S.authors=S.authors.filter(x=>x!==a);S.news=S.news.filter(x=>x['作家']!==n);draw(S);later('removeAuthor',n);say(n+' を解除しました')}))));
 $('news').replaceChildren(s.news.length?shelf(s.news.map(r=>({...r,'著者':r['著者']||r['作家']})),r=>[regBtn(from(r))],r=>r['発売日']||'発売日未定'):empty(s.authors.length?'今のところ、3か月以内の新刊は見つかっていません。':'作家を登録すると、ここに新刊が並びます。'));
 const L=[];if(!s.hasCalil)L.push('はじめに、下にカーリルのキーを入れてください。');else if(!s.hasSource)L.push('本と作家の検索に、Google ブックスのAPIキーを入れてください。');
 if(s.hasCalil&&!s.daily)L.push('毎日の通知がオフです。下の「オンに切り替える」を押してください。');if(s.stale)L.push('毎朝の自動確認が2日以上動いていません。通知を一度オフにして、オンに戻してください。');
 if(s.lastError)L.push('前回の問題：'+s.lastError);
 $('status').replaceChildren(...L.map(t=>el('p',{className:'warn',textContent:t})),...(s.lastRun?[empty('前回の確認：'+s.lastRun)]:[]));
 $('rec-off').hidden=s.hasSource;$('r-novel').disabled=!s.hasSource;
 $('awards').replaceChildren(...s.awards.map(f=>{const x=btn(f,f===award?'go':'',y=>openAward(f,y));x.disabled=!s.hasSource;return x}));
 $('fields').replaceChildren(...s.fields.concat(s.myFields).map(f=>{const x=btn(f,f===field?'go':'',y=>pickField(f,y));x.disabled=!s.hasSource;return x}),...(s.myFields.includes(field)?[btn('「'+field+'」を一覧から消す','quiet',()=>{const f=field;field='';S.myFields=S.myFields.filter(x=>x!==f);draw(S);later('removeField',f)})]:[]));
 $('s1').placeholder=$('s2').placeholder=ro?'保存済み':'未設定';$('s4').placeholder=s.hasGoogle?'保存済み':'未設定';$('s3').placeholder=s.hasCalil?'保存済み':'未設定';
 $('now').replaceChildren('毎日の通知は今 ',el('span',{className:'st '+(s.daily?'on':'off'),textContent:s.daily?'オン':'オフ'}));$('b-daily').textContent=s.daily?'オフに切り替える':'オンに切り替える';$('b-daily').className=s.daily?'':'go';
 $('src').textContent=ro?'Supported by Rakuten Developers':'Google ブックス';$('src').href=ro?'https://developers.rakuten.com/':'https://books.google.co.jp/';
 $('ver').textContent='版：'+(s.version||'');$('sheet').href=safe(s.sheetUrl)||'#'}
const show=t=>{document.querySelectorAll('main>section').forEach(x=>x.hidden=x.id!=='t-'+t);document.querySelectorAll('nav button').forEach(b=>b.dataset.t===t?b.setAttribute('aria-current','page'):b.removeAttribute('aria-current'));scrollTo(0,0)};
document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>show(b.dataset.t));
$('f-book').onsubmit=e=>{e.preventDefault();if(!$('q').value.trim())return;document.activeElement.blur();run(e.submitter,'さがしています…',async()=>{const r=await call('searchBooks',$('q').value);$('found').replaceChildren(el('div',{className:'row',style:'margin-top:14px'},el('span',{textContent:r.length+'件見つかりました'}),btn('結果を閉じる','quiet',()=>{$('found').replaceChildren();$('q').value=''})),...(r.length?r.map(b=>card(b,[regBtn(b),...likeBtn(b),...authBtn(b)])):[empty('言葉を短くしてみてください。')]))})};
$('f-many').onsubmit=e=>{e.preventDefault();document.activeElement.blur();run(e.submitter,'登録して図書館を確認中…（30秒ほど）',async()=>{const r=await call('addMany',$('many').value);draw(r.state);$('many').value='';return r.message})};
$('f-author').onsubmit=e=>{e.preventDefault();if(!$('qa').value.trim())return;run(e.submitter,'さがしています…',async()=>{const r=await call('findAuthors',$('qa').value);$('cands').replaceChildren(...(r.length?r.map(n=>btn('＋ '+n,'',y=>run(y,'新刊を調べて登録中…',async()=>{draw(await call('addAuthor',n));setTimeout(()=>y.remove());return n+' を登録しました'}))):[empty('見つかりませんでした。')]))})};
/* おすすめ: 小説・賞・実用書とも、同じ形の行で出す */
const seg=k=>{document.querySelectorAll('#seg button').forEach(b=>b.setAttribute('aria-pressed',b.dataset.k===k));['novel','award','practical'].forEach(x=>$('p-'+x).hidden=x!==k)};
document.querySelectorAll('#seg button').forEach(b=>b.onclick=()=>seg(b.dataset.k));seg('novel');
const line1=(b,n,pills,acts)=>el('div',{className:'rw'},el('i',{textContent:n||''}),cov(b),el('div',{},el('strong',{textContent:b.title}),el('span',{className:'sub',textContent:[few(b.author),String(b.date||'').slice(0,4)].filter(Boolean).join('　')}),...pills,el('div',{className:'act'},...acts)));
const views={};
const status=b=>b.held?'図書館にあります　'+b.text:b.known?'図書館にはまだありません':'図書館は未確認';
const recRow=(b,n)=>{const p=el('span',{className:'st'+(b.held?' in':''),textContent:status(b)});b.pill=p;let c;
 c=line1(b,n,[...(b.why?[el('span',{className:'sub why',textContent:b.why})]:[]),el('div',{},p)],[regBtn(b,'登録'),btn('あらすじ','',()=>plot(b)),btn('好き','quiet',y=>{y.disabled=true;like(b)}),btn('違う','quiet',()=>{c.remove();later('rate',b,false);say('今後は出しません')})]);return c};
const showRec=v=>{const o=$('out-'+v.k),held=v.books.filter(b=>b.held).length;let cutAt=false;
 o.replaceChildren(el('h3',{textContent:v.f||'小説'},el('small',{textContent:v.books.length+'冊（図書館にある本 '+held+'冊）'})),
  ...v.books.flatMap((b,i)=>{const h=!b.held&&b.known&&!cutAt?(cutAt=true,[el('h4',{textContent:'図書館にまだない本'})]):b.held?(cutAt=false,[]):[];return[...h,recRow(b,i+1)]}),
  ...(v.more>0?[btn('次の10冊を見る','wide',y=>rec(v.k,v.f,y,true))]:[]),el('p',{className:'sub'},'蔵書情報：',el('a',{href:'https://calil.jp/',textContent:'カーリル'})))};
const rec=(k,f,b,next)=>run(b,(f?'「'+f+'」の本':'小説')+'をさがしています…（初めてのときは20秒ほど）',async()=>{
 let v=next&&views[k];if(!v){v=views[k]={k,f,books:[],more:0};$('out-'+k).replaceChildren()}
 const r=await call('recommend',k,f||'',v.books.map(x=>x.isbn));if(views[k]!==v)return;
 if(k==='practical'&&r.books.length&&!S.fields.concat(S.myFields).includes(f)){S.myFields=[f,...S.myFields].slice(0,6);draw(S)}
 if(!r.books.length&&!v.books.length){$('out-'+k).replaceChildren(empty(k==='practical'?'見つかりませんでした。言葉を短くするか、下の図書館の検索ページでお試しください。':'見つかりませんでした。作家や好きな本を増やすと、出やすくなります。'));return}
 const at=v.books.length;v.books.push(...r.books);v.more=r.more;showRec(v);
 const rows=$('out-'+k).querySelectorAll('.rw');(at?rows[at]:$('out-'+k))?.scrollIntoView({behavior:'smooth',block:'start'});
 /* ためた結果を出したときは、貸出状況だけ裏で新しくする */
 if(r.stocked)call('shelfNow',r.books.filter(x=>x.held).map(x=>x.isbn)).then(g=>r.books.forEach(x=>{if(g[x.isbn]&&g[x.isbn].held){x.text=g[x.isbn].text;x.pill.textContent=status(x)}})).catch(()=>{});
 if(r.refill&&!v.filling){v.filling=true;call('refill',k,f||'').then(n=>{if(views[k]===v&&!v.more&&n>v.books.length){v.more=n-v.books.length;showRec(v)}}).catch(()=>{})}
});
$('r-novel').onclick=e=>rec('novel','',e.target);
const pickField=(f,b)=>{field=f;draw(S);rec('practical',f,[...$('fields').children].find(x=>x.textContent===f)||b)};
/* 賞の一覧 */
const plain=t=>String(t||'').replace(/[（(【〈].*?[）)】〉]/g,'').replace(/[^0-9A-Za-zぁ-んァ-ヶー一-龠々]/g,'').toLowerCase();
const mineHas=t=>{const k=plain(t);return S.books.some(b=>{const m=plain(b['書名']);return m===k||(k.length>3&&m.startsWith(k))})};
const openAward=async(f,y)=>{award=f;draw(S);if(!AW)await run(y,'一覧を開いています…',async()=>{AW=await call('awardList')});if(AW)listAward()};
const regWork=w=>{const h=mineHas(w.title),x=btn(h?'登録済み':'登録','go',()=>run(x,'『'+w.title+'』を登録中…（10秒ほど）',async()=>{const r=await call('addWork',w.title,w.author);x.textContent='登録済み';setTimeout(()=>{x.disabled=true;draw(r.state);if(award&&AW)listAward()});return r.held?'登録しました。図書館にあります！':'登録しました。入荷待ちに入れました'}));x.disabled=h;return x};
const listAward=()=>$('out-award').replaceChildren(...AW[award].flatMap(g=>[el('h3',{textContent:g.when}),...g.works.map(w=>line1({...w,isbn:w.title},w.rank,[],[regWork(w),btn('あらすじ','',()=>plot(w))]))]));
const plots={};
const plot=async w=>{const box=el('div',{className:'plot'},el('p',{className:'sub',textContent:'あらすじを読み込んでいます…'})),web=(u,t)=>el('p',{},el('a',{href:u,target:'_blank',rel:'noopener',textContent:t})),key=w.isbn||w.title,who=names(w.author)[0]||'';
 $('dlg-in').replaceChildren(btn('閉じる','quiet x',()=>shut()),el('div',{style:'clear:both'}),el('h3',{style:'margin-top:0',textContent:w.title}),el('p',{className:'sub',textContent:few(w.author)}),box,el('div',{className:'act'},w.isbn?regBtn(w,'登録'):regWork(w)));$('dlg').showModal();
 let r=plots[key];if(!r){try{r=plots[key]=await call('aboutWork',w.title,who,w.isbn||'')}catch(e){r={text:'',isbn:w.isbn||''}}}
 box.replaceChildren(...(r.text?[el('p',{textContent:r.text}),el('p',{className:'sub',textContent:'出典：Google ブックス'})]:[el('p',{textContent:'アプリの中では、あらすじを取れませんでした。下のリンクからご覧ください。'})]),
  ...(r.isbn?[web('https://www.books.or.jp/book-details/'+r.isbn,'本の紹介ページを開く'),web('https://calil.jp/book/'+i10(r.isbn),'図書館の状況を見る（カーリル）')]:[]),web('https://www.google.com/search?q='+encodeURIComponent(w.title+' '+who+' あらすじ'),'Webであらすじを探す'))};
$('f-field').onsubmit=e=>{e.preventDefault();const f=$('qf').value.trim();if(!f)return;document.activeElement.blur();$('qf').value='';field=f;draw(S);rec('practical',f,e.submitter)};
$('f-set').onsubmit=e=>{e.preventDefault();run(e.submitter,'保存してつないでいます…',async()=>{draw(await call('saveSettings',{googleKey:$('s4').value,rakutenId:$('s1').value,rakutenKey:$('s2').value,calilKey:$('s3').value}));e.target.reset();const r=await call('testSettings');$('test').replaceChildren(...r.map(x=>el('p',{className:x.ok?'':'warn',textContent:(x.ok?'OK　':'要確認　')+x.text})))})};
$('b-daily').onclick=e=>run(e.target,'切り替え中…',async()=>{draw(await call('setDaily',!S.daily));return S.daily?'毎朝7時台に確認します':'通知をオフにしました'});
$('b-mail').onclick=e=>run(e.target,'送信中…',()=>call('sendTestMail'));
$('b-look').onclick=e=>run(e.target,'調べています…（1分ほどかかることがあります）',async()=>{const r=await call('inspectAuthors');$('look').replaceChildren(...(r.length?r.flatMap(a=>[el('h3',{textContent:a.name+'（'+a.total+'件・番号なし'+a.noIsbn+'件）'}),...(a.lines.length?a.lines.map(t=>el('p',{className:'sub',textContent:t})):[empty('何も返ってきませんでした。')])]):[empty('先に作家を登録してください。')]))});
$('b-now').onclick=e=>run(e.target,'確認中…（1〜3分かかることがあります）',async()=>{draw(await call('checkNow'));return S.lastError?'一部確認できませんでした':'確認しました'});
/* 表紙は、画面を出したあとに裏で少しずつ集める */
const paint=async n=>{try{const r=await call('fillCovers');if(JSON.stringify(r.covers)!==JSON.stringify(S.covers)){S.covers={...S.covers,...r.covers};draw(S)}if(r.left>0&&n>1)paint(n-1)}catch(_){}};
const begin=s=>{draw(s);if(s.coverless&&s.hasGoogle)paint(6);if(!s.hasCalil||!s.hasSource)show('set')};
show('books');if(FIRST)begin(FIRST);else run(null,'読み込み中…',async()=>begin(await call('state')));
}</script></body></html>`;
}
// END toshomachi
