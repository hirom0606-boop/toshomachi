// おすすめの試験
const A=require('assert');const {c,W,P}=require('./mock.js')();
c.saveSettings({calilKey:'c',googleKey:'g'});A.throws(()=>c.recommend('novel'),/先に、好きな作家/);
const g=c.searchBooks('x')[0];c.addBook(g);A.equal(c.rows_('本')[0]['ジャンル'],'');
const f=c.searchBooks('x')[1];A.equal(c.rate(f,true).likes.length,1);c.rate(f,true);A.equal(c.state().likes.length,1);
c.saveSettings({rakutenId:'i',rakutenKey:'k'});c.addAuthor('東野 圭吾');
let l=c.recommend('novel');A.equal(l.length,5);A(c.rows_('本').every(r=>r['ジャンル']));A(c.rows_('好み').every(r=>r['ジャンル']));
A(l.every(b=>/001004/.test(b.genre)&&b.library));A(l.some(b=>/近いジャンル|お気に入り|よく読まれ/.test(b.why)));
for(let i=0;i<40;i++){const p=c.recommend('practical','AI');A.equal(p.length,5);A(p.every(b=>!/001004/.test(b.genre)));const mine=c.rows_('本').map(r=>r.ISBN);A(c.recommend('novel').every(b=>!mine.includes(b.isbn)))}
for(let i=0;i<30;i++)W.held['978'+String(4200000000+i+4000)]=i%4===0?1:0;
for(let i=0;i<20;i++){const q=c.recommend('novel').map(b=>b.held);A(q.join().indexOf('false,true')<0,'図書館にある本が先')}
l=c.recommend('novel')[0];c.rate(l,false);for(let i=0;i<30;i++)A(!c.recommend('novel').some(b=>b.isbn===l.isbn));
c.rate(c.recommend('novel')[0],true);A.equal(c.rows_('好み').length,3);A.equal(c.unrate(f.isbn).likes.length,1);
W.err=true;A.equal(c.recommend('novel').length,5);console.log('RECOMMEND OK');

{const {c,W,P}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});c.addAuthor('東野圭吾');
A.throws(()=>c.recommend('practical',''),/分野を選んで/);
// 作家の旧作（未登録）が出る。発売前・登録済み・電子だけの本・別人は出ない
const mine=()=>c.rows_('本').map(r=>r.ISBN);
for(let i=0;i<20;i++){const l=c.recommend('novel');A(l.length>=1);A(l.every(b=>b.why==='お気に入り作家'&&/東野圭吾(\/|$)/.test(b.author)&&!b.ebook&&!mine().includes(b.isbn)&&/^9784/.test(b.isbn)))}
W.held['9784000000001']=1;A(c.recommend('novel')[0].held);
// 登録した本・好きな本の著者も手がかりになる。実用書の著者は小説に混ぜない
c.rate({isbn:'9784111111111',title:'好本',author:'甲/乙/丙/丁'},true);c.addBook({isbn:'9784222222222',title:'登録本',author:'戊',genre:''},true);c.addBook({isbn:'9784333333333',title:'実用本',author:'己',genre:'実用:AI'},true);
A.equal(c.fans_().map(f=>f.name).join(),'東野圭吾,甲,乙,丙,戊');
// 実用書
W.reqs.length=0;let p=c.recommend('practical','プロジェクトマネジメント');A(p.length&&p.every(b=>b.genre==='実用:プロジェクトマネジメント'&&/分野：/.test(b.why)));A(W.reqs.some(u=>/intitle/.test(decodeURIComponent(u))));A.equal(c.state().myFields.length,0);
c.recommend('practical','料理');A.equal(c.state().myFields.join(),'料理');c.recommend('practical','料理');A.equal(c.state().myFields.length,1);A.equal(c.removeField('料理').myFields.length,0);
c.rate(p[0],false);for(let i=0;i<20;i++)A(!c.recommend('practical','AI').some(b=>b.isbn===p[0].isbn));
W.err=true;A(c.recommend('practical','AI').length);W.err=false;W.rk=403;A.throws(()=>c.recommend('novel'),/403/);A.throws(()=>c.recommend('practical','AI'),/403/);console.log('RECOMMEND GOOGLE OK')}

{const {c}=require('./mock.js')();const y=c.today_();A(!c.unreleased_(y)&&!c.unreleased_(y.slice(0,7))&&!c.unreleased_(y.slice(0,4))&&!c.unreleased_('')&&!c.unreleased_('2020年1月'));A(c.unreleased_('2099年01月05日頃')&&c.unreleased_(c.dayFromNow_(1)));console.log('DATE OK')}
