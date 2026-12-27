// 表紙の試験
const A=require('assert');const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
const b=c.searchBooks('x')[0];A(/^https:/.test(b.image)&&!/curl/.test(b.image));let s=c.addBook(b).state;A.equal(s.covers[b.isbn],b.image);A.equal(s.coverless,0);
W.img=false;c.addMany('9784140057629 火と話す男／中山七里／2026-11-25');A.equal(c.state().coverless,1);
let r=c.fillCovers();A.equal(r.left,0);A(!r.covers['9784140057629']);A.equal(c.state().coverless,0);
const t=c.dayFromNow_;c.dayFromNow_=n=>t(n+31);A.equal(c.state().coverless,1);c.dayFromNow_=t;
W.rk=429;c.addMany('9784065459997 心めくり／朝井リョウ／2026-12-15');r=c.fillCovers();A.equal(r.left,0);A.equal(c.state().coverless,1,'失敗は記録しない');
A.equal(c.cover_('javascript:1'),'');console.log('COVER OK');
{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});c.addAuthor('東野圭吾');W.noPaper=true;const r=c.fillCovers();A(/id=2&/.test(r.covers['9784000000002']),'電子版の表紙を借りる');console.log('COVER FALLBACK OK')}
