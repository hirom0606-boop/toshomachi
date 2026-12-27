// おすすめの試験
const A=require('assert');const {c,W,P}=require('./mock.js')();
c.saveSettings({calilKey:'c',googleKey:'g'});A.throws(()=>c.recommend('novel'),/楽天ブックスのキー/);
const g=c.searchBooks('x')[0];c.addBook(g);A.equal(c.rows_('本')[0]['ジャンル'],'');
const f=c.searchBooks('x')[1];A.equal(c.rate(f,true).likes.length,1);c.rate(f,true);A.equal(c.state().likes.length,1);
c.saveSettings({rakutenId:'i',rakutenKey:'k'});c.addAuthor('東野 圭吾');
let l=c.recommend('novel');A.equal(l.length,5);A(c.rows_('本').every(r=>r['ジャンル']));A(c.rows_('好み').every(r=>r['ジャンル']));
A(l.every(b=>/001004/.test(b.genre)&&b.library));A(l.some(b=>/近いジャンル|お気に入り|よく読まれ/.test(b.why)));
for(let i=0;i<40;i++){const p=c.recommend('practical');A.equal(p.length,5);A(p.every(b=>!/001004/.test(b.genre)));const mine=c.rows_('本').map(r=>r.ISBN);A(c.recommend('novel').every(b=>!mine.includes(b.isbn)))}
for(let i=0;i<30;i++)W.held['978'+String(4200000000+i+4000)]=i%4===0?1:0;
for(let i=0;i<20;i++){const q=c.recommend('novel').map(b=>b.held);A(q.join().indexOf('false,true')<0,'図書館にある本が先')}
l=c.recommend('novel')[0];c.rate(l,false);for(let i=0;i<30;i++)A(!c.recommend('novel').some(b=>b.isbn===l.isbn));
c.rate(c.recommend('novel')[0],true);A.equal(c.rows_('好み').length,3);A.equal(c.unrate(f.isbn).likes.length,1);
W.err=true;A.equal(c.recommend('novel').length,5);console.log('RECOMMEND OK');
