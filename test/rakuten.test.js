// 楽天を使うときの試験
const A=require('assert');const {c,W,P}=require('./mock.js')();
c.saveSettings({calilKey:'c'});A.equal(c.state().hasSource,false);c.saveSettings({rakutenId:'i',rakutenKey:'k'});
A(c.testSettings().every(x=>x.ok));A(!W.reqs.some(u=>u.includes('www.googleapis')));
const b=c.searchBooks('x','title')[0];A.equal(b.title,'楽本10');A.equal(c.addBook(b).state.books.length,1);
A.equal(JSON.stringify(c.findAuthors('東野圭吾')),'["東野 圭吾","東野 圭吾郎"]');
let s=c.addAuthor('東野 圭吾');A.equal(s.news.length,1);A.equal(s.books.length,2);c.dailyCheck();A.equal(W.mails.length,0);
W.rx=[50];c.dailyCheck();A(/新刊1冊/.test(W.mails[0].s));W.held['9784100000050']=1;c.dailyCheck();A(/入荷1冊/.test(W.mails[1].s));c.dailyCheck();A.equal(W.mails.length,2);
W.rk=403;A.throws(()=>c.searchBooks('x'),/script\.google\.com.*REFERRER/);console.log('RAKUTEN OK');

{const A=require('assert');const {c,W,P}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g',rakutenId:'i',rakutenKey:'k'});
const f=c.rakuten_;c.rakuten_=()=>{throw new Error('楽天ブックス：断られました（403）。')};const o=c.testSettings();c.rakuten_=f;
A(!P.RAKUTEN_ID&&!P.RAKUTEN_KEY);A(o.some?o.some(x=>/戻しました/.test(x.text)):/戻しました/.test(JSON.stringify(o)));A(c.searchBooks('x').length);
c.saveSettings({rakutenId:'i',rakutenKey:'k'});c.testSettings();A(P.RAKUTEN_ID,'使えるキーは残す');
c.rakuten_=()=>{throw new Error('楽天ブックス：つながりませんでした（503）。')};c.testSettings();c.rakuten_=f;A(P.RAKUTEN_ID,'一時的な失敗では外さない');console.log('RAKUTEN FALLBACK OK')}
