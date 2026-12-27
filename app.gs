/**
 * としょまち（宇部市の図書館 入荷通知・作家の新刊見はり）
 * アプリの本体。loader.gs（Apps Script に貼ったもの）がここから読み込みます。
 * 最後の行の「END」の印は、読み込みが途中で切れていないかの確認に使うので消さないこと。
 * 必要なのはカーリルのキーだけ。公開後のアプリの「設定」画面で入力します。
 */
var VERSION = '2026-12-27.9';
var CITY = { pref: '山口県', city: '宇部市' };
var GOOGLE_URL = 'https://www.googleapis.com/books/v1/volumes';
var RAKUTEN_URL = 'https://openapi.rakuten.co.jp/services/api/BooksBook/Search/20170404';
var HEAD = {
  '本': ['ISBN', '書名', '著者', 'URL', '発売日', '登録日', '状態', '通知済み', '最終確認', '予約URL', '自分', '自分の日付', 'ジャンル'],
  '作家': ['作家名', '登録日'],
  '新刊': ['ISBN', '作家', '書名', '発売日', 'URL', '見つけた日', '通知済み', '著者'],
  '好み': ['ISBN', '書名', '評価', 'ジャンル', '著者', '日付']
};
// 実用書として探すジャンル（楽天ブックス）
var PRACTICAL = ['001006', '001010', '001008', '001009', '001012', '001005'];

/* ---------- 画面 ---------- */
function doGet() {
  return HtmlService.createHtmlOutput(page_())
    .setTitle('としょまち')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 画面から呼べる機能の一覧 */
function api(name, args) {
  var list = { state: state, saveSettings: saveSettings, testSettings: testSettings, setDaily: setDaily,
    sendTestMail: sendTestMail, checkNow: checkNow, searchBooks: searchBooks, addBook: addBook, removeBook: removeBook,
    setMine: setMine, findAuthors: findAuthors, addAuthor: addAuthor, removeAuthor: removeAuthor,
    inspectAuthors: inspectAuthors, recommend: recommend, rate: rate, unrate: unrate, addMany: addMany };
  if (!Object.prototype.hasOwnProperty.call(list, name)) throw new Error('この操作はできません');
  return list[name].apply(null, args || []);
}

/* ---------- 保存場所 ---------- */
function props_() { return PropertiesService.getScriptProperties(); }

function book_() {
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
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    // ISBNや日付が勝手に変換されないよう、すべて文字列で保存する
    sh.getRange(1, 1, sh.getMaxRows(), HEAD[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]);
    sh.setFrozenRows(1);
  }
  return sh;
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
  if (on) ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(7).inTimezone('Asia/Tokyo').create();
  return state();
}

function sendTestMail() {
  var to = mail_('【としょまち】テストメール', ['このメールが届けば、通知の準備は完了です。']);
  return to + ' に送りました';
}

function state() {
  var p = props_();
  return {
    version: VERSION,
    hasSource: useRakuten_() || !!p.getProperty('GOOGLE_KEY'),
    source: sourceName_(),
    hasGoogle: !!p.getProperty('GOOGLE_KEY'),
    hasCalil: !!p.getProperty('CALIL_KEY'),
    daily: ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'dailyCheck'; }),
    lastRun: p.getProperty('LAST_RUN') || '',
    lastError: p.getProperty('LAST_ERROR') || '',
    sheetUrl: book_().getUrl(),
    books: rows_('本').reverse(),
    authors: rows_('作家'),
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
      genre: b.booksGenreId || '', rating: Number(b.reviewAverage) || 0, reviews: Number(b.reviewCount) || 0 };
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

function googleRaw_(q) {
  var key = props_().getProperty('GOOGLE_KEY');
  if (!key) throw new Error('Google ブックス：設定画面でAPIキーを入れてください');
  var param = { key: key, country: 'JP', printType: 'books', maxResults: 40 };
  Object.keys(q).forEach(function (k) { param[k] = q[k]; });
  var url = GOOGLE_URL + '?' + Object.keys(param).map(function (k) { return k + '=' + encodeURIComponent(param[k]); }).join('&');
  var code = 0, text = '', why = '';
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
  return (JSON.parse(text).items || []).map(function (it) {
    var v = it.volumeInfo || {}, ids = v.industryIdentifiers || [], ebook = !!(it.saleInfo && it.saleInfo.isEbook);
    var isbn = ids.map(function (d) { return isbn13_(d.identifier); }).filter(Boolean)[0] || '';
    return { isbn: isbn, title: (v.title || '') + (v.subtitle ? ' ' + v.subtitle : ''), author: (v.authors || []).map(cleanName_).filter(Boolean).join('/'),
      url: String(v.infoLink || '').replace(/^http:/, 'https:'), date: v.publishedDate || '',
      publisher: [v.publisher, ebook ? '電子書籍の情報' : ''].filter(Boolean).join('・'), ebook: ebook };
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
function addBook(b) {
  locked_(function () {
    if (rows_('本').some(function (r) { return r['ISBN'] === b.isbn; })) return;
    add_('本', [{ 'ISBN': b.isbn, '書名': b.title, '著者': b.author, 'URL': b.url, '発売日': b.date, '登録日': today_(), '状態': '未確認', 'ジャンル': b.genre || '' }]);
  });
  // 登録した時点ですでに図書館にある本は、画面に出すだけでメールはしない
  var note = '';
  try {
    var got = calil_([b.isbn])[b.isbn];
    if (got && got.known) applyStatus_(b.isbn, got, true);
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
function calil_(isbns) {
  var out = {}, sys = systemIds_(), size = Math.max(1, Math.floor(90 / sys.split(',').length));
  for (var i = 0; i < isbns.length; i += size) {
    var data = calilGet_('check', { isbn: isbns.slice(i, i + size).join(','), systemid: sys, callback: 'no' });
    for (var n = 0; data['continue'] == 1 && n < 25; n++) {
      Utilities.sleep(2100);
      data = calilGet_('check', { session: data.session, callback: 'no' });
    }
    Object.keys(data.books || {}).forEach(function (isbn) { out[isbn] = judge_(data.books[isbn]); });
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

function checkNow() { dailyCheck(); return state(); }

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

/** kind: 'novel' | 'practical' */
function recommend(kind) {
  if (!useRakuten_()) throw new Error('おすすめは、楽天ブックスのキーを入れると使えます');
  fillGenres_();
  var fits = kind === 'novel' ? isNovel_ : isPractical_;
  var roots = kind === 'novel' ? ['001004'] : PRACTICAL;
  var mine = rows_('本'), rated = rows_('好み'), favs = {}, skip = {}, titles = {}, weight = {}, because = {};
  rows_('作家').forEach(function (a) { favs[norm_(a['作家名'])] = 'お気に入り作家'; });
  var fans = rows_('作家').map(function (a) { return a['作家名']; });
  rated.forEach(function (r) {
    if (r['評価'] !== '好き') return;
    authors_(r['著者']).slice(0, 1).forEach(function (a) {
      if (!favs[norm_(a)]) { favs[norm_(a)] = '『' + r['書名'].slice(0, 24) + '』と同じ作家'; fans.push(a); }
    });
  });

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
  if (fans.length) {
    try { rakuten_({ author: pick_(fans), sort: 'reviewCount' }).forEach(function (b) { pool[b.isbn] = pool[b.isbn] || b; }); }
    catch (e) { firstError = firstError || e; }
  }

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
    if (out.length < 12 && !used[a]) { used[a] = 1; out.push(b); }
  });
  // 上位12冊を図書館で確かめ、今ある本を先に出す
  var got = {};
  try { got = calil_(out.map(function (b) { return b.isbn; })); } catch (e) { /* 確認できなくても、おすすめは出す */ }
  out.forEach(function (b) {
    var g = got[b.isbn];
    b.held = !!(g && g.held);
    b.library = !g || !g.known ? '図書館は確認できませんでした' : g.held ? '図書館にあります　' + g.text : '図書館にはまだありません';
  });
  return out.filter(function (b) { return b.held; }).concat(out.filter(function (b) { return !b.held; })).slice(0, 5);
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
  return state();
}

/* ---------- 画面のHTML ---------- */
function page_() {
  return String.raw`<!DOCTYPE html><html lang="ja"><head><meta charset="utf-8"><base target="_blank"><style>
:root{color-scheme:light;--bg:#fff;--ink:#1b2430;--sub:#5d6875;--line:#dfe4ea;--main:#0b4f8a;--soft:#e8f1f9;--hit:#b3261e}
*{box-sizing:border-box;min-width:0}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.55 "Hiragino Sans","Noto Sans JP",sans-serif;padding-bottom:84px}
header{background:var(--main);color:#fff;padding:14px 16px}h1{font-size:19px;margin:0}
main{padding:16px;max-width:680px;margin:auto}h2{font-size:18px;margin:24px 0 8px}h2:first-child{margin-top:0}
section[hidden]{display:none}p{margin:6px 0}.sub{color:var(--sub);font-size:14px}
textarea{font:inherit;font-size:16px;width:100%;border:1px solid #9aa6b2;border-radius:8px;padding:8px 12px;background:#fff;color:var(--ink)}
button,input{font:inherit;min-height:44px;border-radius:8px}
button{border:1px solid var(--main);background:#fff;color:var(--main);padding:8px 14px;font-weight:600}
button.go{background:var(--main);color:#fff}button:disabled{opacity:.5}
button.quiet{border-color:transparent;color:var(--sub);font-weight:400;padding:8px}
input{width:100%;border:1px solid #9aa6b2;padding:8px 12px;font-size:16px;background:#fff;color:var(--ink)}
:focus-visible{outline:3px solid #f2a900;outline-offset:1px}
form{display:flex;gap:8px;flex-wrap:wrap}form input{flex:1 1 180px}
.b{padding:14px 0;border-bottom:1px solid var(--line)}
.b strong{display:block;line-height:1.4;overflow-wrap:anywhere}
.act{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px}a{color:var(--main)}
a.btn{display:inline-flex;align-items:center;min-height:44px;border-radius:8px;background:var(--main);color:#fff;padding:8px 14px;font-weight:600;text-decoration:none}
h3{font-size:16px;margin:20px 0 0}summary{min-height:44px;padding:10px 0;font-weight:700;margin-top:16px}
.st{display:inline-block;font-size:14px;margin-top:4px;padding:2px 8px;border-radius:4px;background:#eef0f2}
.st.mine{background:var(--main);color:#fff;font-weight:600}
.st.on{background:#17683a;color:#fff;font-weight:700}.st.off{background:#5d6875;color:#fff;font-weight:700}
.st.in{background:var(--hit);color:#fff;font-weight:600}
.row{display:flex;justify-content:space-between;align-items:center;border-bottom:1px solid var(--line);padding:4px 0}
label{display:block;margin:12px 0 4px;font-weight:600}
#msg{position:fixed;left:12px;right:12px;bottom:84px;background:#1b2430;color:#fff;padding:12px 14px;border-radius:8px;max-width:640px;margin:auto}
#msg[hidden]{display:none}.warn{background:#fff4d6;padding:10px 12px;border-radius:8px}
.two{display:grid;grid-template-columns:1fr 1fr;gap:10px}.two button{min-height:64px;font-size:17px}
nav{position:fixed;bottom:0;left:0;right:0;display:flex;background:#fff;border-top:1px solid var(--line)}
nav button{flex:1;border:0;border-radius:0;min-height:60px;padding:4px;color:var(--sub);font-size:14px}
nav button[aria-current=page]{color:var(--main);box-shadow:inset 0 3px var(--main);background:var(--soft)}
</style></head><body>
<header><h1>としょまち</h1></header>
<main>
<section id="t-books"><h2>本をさがして登録</h2>
<form id="f-book"><input id="q" aria-label="書名・著者名・ISBN" placeholder="書名・著者名・ISBN"><button class="go">さがす</button></form>
<div id="found"></div>
<details><summary>ISBNでまとめて登録</summary><p class="sub">1行に1冊、「ISBN 書名／著者／発売日」の形で貼ってください。ISBNだけでも登録できます。</p><form id="f-many"><textarea id="many" rows="5" aria-label="ISBNの一覧"></textarea><button class="go">まとめて登録</button></form></details>
<h2>登録した本</h2><div id="books"></div></section>
<section id="t-authors" hidden><h2>お気に入りの作家</h2>
<form id="f-author"><input id="qa" aria-label="作家名" placeholder="作家名"><button class="go">さがす</button></form>
<div id="cands" class="act"></div><div id="authors"></div><h2>新刊・発売予定</h2><p class="sub">自動で入荷待ちに入ります。図書館に入ったらメールします。</p><div id="news"></div></section>
<section id="t-rec" hidden><h2>おすすめ</h2><p class="warn" id="rec-off">楽天ブックスのキーを入れると使えます。設定の「楽天ブックスを使う」から入れてください。</p>
<div class="two"><button class="go" id="r-novel">小説</button><button class="go" id="r-practical">実用書</button></div>
<p class="sub">登録した本・作家と「好き」から選び、図書館に今ある本を先に出します。</p><div id="recs"></div><details><summary id="like-n">好きな本</summary><p class="sub">「本」の検索結果で「読んで好きだった」を押すと、ここに入ります。</p><div id="likes"></div></details></section>
<section id="t-set" hidden><h2>設定</h2><div id="status"></div>
<form id="f-set" style="display:block" autocomplete="off">
<label for="s4">Google ブックス APIキー</label><input id="s4" autocomplete="off" autocapitalize="off" autocorrect="off">
<label for="s3">カーリル アプリケーションキー</label><input id="s3" type="password" autocomplete="off">
<details><summary>楽天ブックスを使う（任意）</summary><label for="s1">楽天 アプリケーションID</label><input id="s1" autocomplete="off" autocapitalize="off" autocorrect="off">
<label for="s2">楽天 アクセスキー</label><input id="s2" autocomplete="off" autocapitalize="off" autocorrect="off"></details>
<p class="sub">変えたい欄だけ入れてください。保存後は表示されません。</p>
<button class="go">保存して接続テスト</button></form><div id="test"></div>
<h2>通知</h2><p id="now"></p><div class="act"><button id="b-daily"></button><button id="b-mail">テストメール</button><button id="b-now">今すぐチェック</button></div>
<p class="sub">毎朝7時台に確認し、入荷か新刊があった日だけメールします。</p>
<details><summary>新刊さがしの中身を見る</summary><p class="sub">登録した作家について、情報元から返ってきた本を新しい順に出します。</p><button id="b-look">調べる</button><div id="look"></div></details>
<p><a id="sheet" href="#">保存データ（スプレッドシート）を開く</a></p>
<p class="sub">蔵書情報：<a href="https://calil.jp/">カーリル</a>　書籍情報：<a id="src" href="https://developers.rakuten.com/"></a></p><p class="sub" id="ver"></p></section>
</main><div id="msg" role="status" hidden></div>
<nav><button data-t="books">本</button><button data-t="authors">作家</button><button data-t="rec">おすすめ</button><button data-t="set">設定</button></nav>
<script>{
const $=i=>document.getElementById(i);let S=null,timer;
const call=(fn,...a)=>new Promise((ok,ng)=>google.script.run.withSuccessHandler(ok).withFailureHandler(ng).api(fn,a));
const say=(t,keep)=>{clearTimeout(timer);$('msg').textContent=t;$('msg').hidden=!t;if(t&&!keep)timer=setTimeout(()=>$('msg').hidden=true,5000)};
const run=async(btn,wait,job)=>{if(btn)btn.disabled=true;say(wait,true);try{const r=await job();say(typeof r==='string'?r:'')}catch(e){say(String(e.message||e).replace(/^.*?Error: /,''),false)}finally{if(btn)btn.disabled=false}};
const el=(t,p={},...c)=>{const e=Object.assign(document.createElement(t),p);e.append(...c.filter(x=>x!=null));return e};
const safe=u=>/^https:\/\//.test(u||'')?u:'';
const i10=s=>{if(!s.startsWith('978'))return s;const d=s.slice(3,12);let n=0;for(let i=0;i<9;i++)n+=d[i]*(10-i);const c=(11-n%11)%11;return d+(c===10?'X':c)};
const card=(b,acts,extra)=>{ const links=el('p',{className:'sub'});links.append(el('a',{href:'https://www.books.or.jp/book-details/'+b.isbn,textContent:'あらすじを見る'}),'　');links.append(el('a',{href:'https://calil.jp/book/'+i10(b.isbn),textContent:'図書館の状況を見る（カーリル）'}));
 return el('div',{className:'b'},el('div',{},el('strong',{textContent:b.title}),el('span',{className:'sub',textContent:[b.author,b.publisher,b.date].filter(Boolean).join('・')}),extra,links,el('div',{className:'act'},...acts)))};
const btn=(t,c,f)=>{const b=el('button',{type:'button',textContent:t,className:c});b.onclick=()=>f(b);return b};
const has=i=>S&&S.books.some(b=>b.ISBN===i);
const regBtn=(b,label)=>{const x=btn(has(b.isbn)?(S.books.find(r=>r.ISBN===b.isbn)['自分']==='借りた'?'借りた本':'登録済み'):label||'入荷を待つ','go',y=>run(y,'登録して図書館を確認中…',async()=>{const r=await call('addBook',b);draw(r.state);x.textContent='登録済み';setTimeout(()=>x.disabled=true);return r.note?'登録しました。'+r.note:'登録しました'}));x.disabled=has(b.isbn);return x};
const likeBtn=b=>S.likes.some(r=>r.ISBN===b.isbn)?[]:[btn('読んで好きだった','',y=>run(y,'覚えています…',async()=>{draw(await call('rate',b,true));setTimeout(()=>y.remove());return '好きな本に加えました'}))];
const names=s=>String(s||'').split('/').map(x=>x.trim()).filter(Boolean);
const authBtn=b=>names(b.author).slice(0,1).filter(n=>!S.authors.some(a=>a['作家名']===n)).map(n=>btn(n+' の新刊も通知','',y=>run(y,'作家を登録中…',async()=>{draw(await call('addAuthor',n));setTimeout(()=>y.remove());return n+' を登録しました'})));
const from=r=>({isbn:r.ISBN,title:r['書名'],author:r['著者'],url:r['URL'],date:r['発売日']});
const st=(t,on)=>el('div',{},el('span',{className:'st'+(on?' in':''),textContent:t}));
const empty=t=>el('p',{className:'sub',textContent:t});
function draw(s){S=s;const ro=s.source==='楽天ブックス';$('rec-off').hidden=ro;$('r-novel').disabled=$('r-practical').disabled=!ro;
 const mark=(t,c,r,m,done)=>btn(t,c,y=>run(y,'記録中…',async()=>{draw(await call('setMine',r.ISBN,m));return done}));
 const del=r=>btn('削除','quiet',y=>{if(y.dataset.sure)return run(y,'削除中…',async()=>{draw(await call('removeBook',r.ISBN));return '削除しました'});y.dataset.sure=1;y.textContent='もう一度押すと削除'});
 const held=r=>r['状態']!=='未所蔵'&&r['状態']!=='未確認',day=r=>String(r['自分の日付']||'').slice(5).replace('-','/').replace(/\b0/g,'');
 const G=[['図書館にあります',r=>!r['自分']&&held(r),r=>card(from(r),[/^https?:\/\//.test(r['予約URL'])?el('a',{className:'btn',href:r['予約URL'],textContent:'予約ページを開く'}):null,mark('予約した','',r,'予約中','予約中にしました'),mark('借りた','',r,'借りた','借りた本に移しました'),del(r)].filter(Boolean),st(r['状態'],true))],
  ['予約中',r=>r['自分']==='予約中',r=>card(from(r),[mark('借りた','go',r,'借りた','借りた本に移しました'),mark('予約をやめた','quiet',r,'','予約中を外しました')],el('div',{},el('span',{className:'st mine',textContent:'予約中（'+day(r)+'に記録）'}),el('p',{className:'sub',textContent:'図書館：'+r['状態']})))],
  ['入荷待ち',r=>!r['自分']&&!held(r),r=>card(from(r),[del(r)],st(r['状態']==='未確認'?'未確認':'入荷待ち'))]];
 const out=[];G.forEach(([t,f,c])=>{const l=s.books.filter(f);if(l.length)out.push(el('h3',{textContent:t+'（'+l.length+'冊）'}),...l.map(c))});
 const old=s.books.filter(r=>r['自分']==='借りた').sort((a,b)=>a['自分の日付']<b['自分の日付']?1:-1);
 if(!out.length)out.push(empty('待っている本はありません。上でさがして「入荷を待つ」を押してください。'));
 if(old.length){const d=el('details',{open:!!($('old')&&$('old').open),id:'old'},el('summary',{textContent:'借りた本（'+old.length+'冊）'}),...old.map(r=>card(from(r),[mark('一覧に戻す','quiet',r,'','一覧に戻しました'),del(r)],st(day(r)+'に記録'))));out.push(d)}
 $('books').replaceChildren(...out);
 $('like-n').textContent='好きな本（'+s.likes.length+'冊）';$('likes').replaceChildren(...s.likes.map(r=>el('div',{className:'row'},el('span',{textContent:r['書名']+(r['著者']?'　'+r['著者']:'')}),btn('外す','quiet',y=>run(y,'外しています…',async()=>{draw(await call('unrate',r.ISBN));return '外しました'})))));
 $('authors').replaceChildren(...s.authors.map(a=>el('div',{className:'row'},el('span',{textContent:a['作家名']}),btn('解除','quiet',y=>run(y,'解除中…',async()=>{draw(await call('removeAuthor',a['作家名']));return '解除しました'})))));
 $('news').replaceChildren(...(s.news.length?s.news.map(r=>{const b=from(r);b.author=b.author||r['作家'];return card(b,[regBtn(b)])}):[empty(s.authors.length?'今のところ、3か月以内の新刊は見つかっていません。':'作家を登録すると、ここに新刊が並びます。')]));
 const lines=[];if(!s.hasCalil)lines.push('はじめに、下にカーリルのキーを入れてください。');else if(!s.hasSource)lines.push('本と作家の検索に、Google ブックスのAPIキーを入れてください。');
 if(s.hasCalil&&!s.daily)lines.push('毎日の通知がオフです。下の「オンに切り替える」を押してください。');
 if(s.lastRun)lines.push('前回の確認：'+s.lastRun);if(s.lastError)lines.push('前回の問題：'+s.lastError);
 $('status').replaceChildren(...lines.map(t=>el('p',{className:'warn',textContent:t})));
 const rk=s.source==='楽天ブックス';$('s1').placeholder=$('s2').placeholder=rk?'保存済み':'未設定';$('s4').placeholder=s.hasGoogle?'保存済み':'未設定';$('s3').placeholder=s.hasCalil?'保存済み':'未設定';
 $('now').replaceChildren('毎日の通知は今 ',el('span',{className:'st '+(s.daily?'on':'off'),textContent:s.daily?'オン':'オフ'}));$('b-daily').textContent=s.daily?'オフに切り替える':'オンに切り替える';$('b-daily').className=s.daily?'':'go';
 $('src').textContent=rk?'Supported by Rakuten Developers':'Google ブックス';$('src').href=rk?'https://developers.rakuten.com/':'https://books.google.co.jp/';
 $('ver').textContent='版：'+(s.version||'');
 $('sheet').href=safe(s.sheetUrl)||'#'}
const show=t=>{document.querySelectorAll('main>section').forEach(x=>x.hidden=x.id!=='t-'+t);document.querySelectorAll('nav button').forEach(b=>b.dataset.t===t?b.setAttribute('aria-current','page'):b.removeAttribute('aria-current'));scrollTo(0,0)};
document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>show(b.dataset.t));
$('f-book').onsubmit=e=>{e.preventDefault();document.activeElement.blur();run(e.submitter,'さがしています…',async()=>{const r=await call('searchBooks',$('q').value);$('found').replaceChildren(...(r.length?r.map(b=>card(b,[regBtn(b),...likeBtn(b),...authBtn(b)])):[empty('見つかりませんでした。言葉を短くしてみてください。')]))})};
$('f-many').onsubmit=e=>{e.preventDefault();document.activeElement.blur();run(e.submitter,'登録して図書館を確認中…（30秒ほど）',async()=>{const r=await call('addMany',$('many').value);draw(r.state);$('many').value='';return r.message})};
$('f-author').onsubmit=e=>{e.preventDefault();run(e.submitter,'さがしています…',async()=>{const r=await call('findAuthors',$('qa').value);$('cands').replaceChildren(...(r.length?r.map(n=>btn('＋ '+n,'',y=>run(y,'登録中…',async()=>{draw(await call('addAuthor',n));setTimeout(()=>y.remove());return n+' を登録しました'}))):[empty('見つかりませんでした。')]))})};
const rec=k=>run($('r-'+k),'選んで、図書館も確認しています…（30秒ほど）',async()=>{const r=await call('recommend',k);
 $('recs').replaceChildren(...(r.length?r.map(b=>{let c;c=card(b,[regBtn(b,b.held?'借りたい本に登録':''),btn('好き','',y=>run(y,'覚えています…',async()=>{draw(await call('rate',b,true));setTimeout(()=>y.disabled=true);return '好みに加えました'})),btn('違う','quiet',y=>run(y,'覚えています…',async()=>{await call('rate',b,false);c.remove();return '今後は出しません'}))],el('div',{},el('p',{className:'sub',textContent:b.why+(b.reviews?'・評価'+b.rating+'（'+b.reviews+'件）':'')}),st(b.library,b.held)));return c}):[empty('今回は見つかりませんでした。もう一度押してください。')]))});
$('r-novel').onclick=()=>rec('novel');$('r-practical').onclick=()=>rec('practical');
$('f-set').onsubmit=e=>{e.preventDefault();run(e.submitter,'保存してつないでいます…',async()=>{draw(await call('saveSettings',{googleKey:$('s4').value,rakutenId:$('s1').value,rakutenKey:$('s2').value,calilKey:$('s3').value}));e.target.reset();const r=await call('testSettings');$('test').replaceChildren(...r.map(x=>el('p',{className:x.ok?'':'warn',textContent:(x.ok?'OK　':'要確認　')+x.text})))})};
$('b-daily').onclick=e=>run(e.target,'切り替え中…',async()=>{draw(await call('setDaily',!S.daily));return S.daily?'毎朝7時台に確認します':'通知をオフにしました'});
$('b-mail').onclick=e=>run(e.target,'送信中…',()=>call('sendTestMail'));
$('b-look').onclick=e=>run(e.target,'調べています…（1分ほどかかることがあります）',async()=>{const r=await call('inspectAuthors');$('look').replaceChildren(...(r.length?r.flatMap(a=>[el('h3',{textContent:a.name+'（'+a.total+'件・番号なし'+a.noIsbn+'件）'}),...(a.lines.length?a.lines.map(t=>el('p',{className:'sub',textContent:t})):[empty('何も返ってきませんでした。')])]):[empty('先に作家を登録してください。')]))});
$('b-now').onclick=e=>run(e.target,'確認中…（1〜3分かかることがあります）',async()=>{draw(await call('checkNow'));return S.lastError?'一部確認できませんでした':'確認しました'});
show('books');run(null,'読み込み中…',async()=>{draw(await call('state'));if(!S.hasCalil||!S.hasSource)show('set')});
}</script></body></html>`;
}
// END toshomachi
