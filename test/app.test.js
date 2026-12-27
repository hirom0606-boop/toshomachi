const A=require('assert');const {c,W,P}=require('./mock.js')();
A.throws(()=>c.addBook&&c.calil_(['9784000000001']),/キー/);
c.saveSettings({calilKey:'c'});const ts=c.testSettings();A(ts.every(x=>x.ok),JSON.stringify(ts));
const L=c.searchBooks('x');A.equal(L.length,2);const [b2,b1]=L;A.equal(b1.author,'山田花子');A(b1.date&&b1.publisher);W.held[b2.isbn]=1;
c.addBook(b1);c.addBook(b1);A.equal(c.addBook(b2).state.books.length,2);
c.dailyCheck();A.equal(W.mails.length,0);W.err=true;c.dailyCheck();A.equal(W.mails.length,0);A(/2冊/.test(P.LAST_ERROR));W.err=false;
W.held[b1.isbn]=1;W.mailFail=true;c.dailyCheck();A(/quota/.test(P.LAST_ERROR));W.mailFail=false;
c.dailyCheck();A.equal(W.mails.length,1);c.dailyCheck();A.equal(W.mails.length,1);
console.log(JSON.stringify(c.findAuthors('東野圭吾')));
let s=c.addAuthor('東野圭吾');A.equal(s.news.length,1);A.equal(s.books.length,3);c.dailyCheck();A.equal(W.mails.length,1);
const H='東野, 圭吾, 1958-';W.extra=[W.bk(77,[H],40),W.bk(78,[H],-500),W.bk(79,[H],null)];
c.dailyCheck();A.equal(W.mails.length,2);A(/新刊2冊/.test(W.mails[1].s));A(!W.mails[1].b.includes('本78'));c.dailyCheck();A.equal(W.mails.length,2);
W.held[W.extra[0].isbn]=1;c.dailyCheck();A.equal(W.mails.length,3);A(/入荷1冊/.test(W.mails[2].s));c.dailyCheck();A.equal(W.mails.length,3);
for(const [i,o] of [['東野, 圭吾, 1958-','東野 圭吾'],['東野圭吾 著','東野圭吾'],['Rowling, J. K., 1965-','Rowling J. K.'],['山田正文','山田正文'],['夏目, 漱石, 1867-1916','夏目 漱石']])A.equal(c.cleanName_(i),o);
A.equal(c.isbn13_('4-10-101001-3'),'9784101010014');A.equal(c.isbn10_('9784101010014'),'4101010013');
A.equal(c.parseDate_('2026.2'),'2026-02-28');A.equal(c.parseDate_('2026-12-05'),'2026-12-05');A.equal(c.parseDate_('2026'),'2026-12-28');
{const n=W.mails.length,i=b1.isbn,row=()=>c.rows_('本').find(r=>r.ISBN===i);A.equal(row()['予約URL'],'https://lib.example/r');
c.setMine(i,'予約中');A.equal(row()['自分'],'予約中');delete W.held[i];c.dailyCheck();A(/貸出可/.test(row()['状態']));A.equal(row()['自分'],'予約中');
c.setMine(i,'借りた');c.dailyCheck();A(!W.last.includes(i));c.setMine(i,'');A.equal(row()['自分'],'');A.throws(()=>c.setMine(i,'x'));A.equal(W.mails.length,n);
const real=c.today_;W.err=true;for(let d=1;d<=10;d++){c.today_=()=>'2027-02-'+String(d).padStart(2,'0');c.dailyCheck();c.dailyCheck();A.equal(W.mails.length-n,d<3?0:d<10?1:2,'day'+d)}
A(/3日続けて/.test(W.mails[n].s));W.err=false;c.dailyCheck();A.equal(P.FAIL_DAYS,'0');c.today_=real;}
c.setDaily(true);c.setDaily(true);A.equal(W.trig.length,1);W.rk=429;A.throws(()=>c.searchBooks('x'),/429/);W.rk=200;
A.equal(c.removeAuthor('東野圭吾').news.length,0);console.log('ALL OK\n'+W.mails.map(m=>m.s+'\n'+m.b).join('\n---\n'));
