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

{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
A.throws(()=>c.recommend('award','ノーベル賞'),/賞を選んで/);
// 一覧の形
let n=0;for(const a of Object.keys(c.AWARDS))for(const y of Object.keys(c.AWARDS[a])){const l=c.AWARDS[a][y].split('|');n+=l.length;if(/本屋|このミス/.test(a))A.equal(l.length,10,y);l.forEach(x=>A(/^[^/]+\/[^/]+$/.test(x),x))}A.equal(n,50+40+15+15);
A.equal(c.works_('直木賞').find(w=>w.title==='黒牢城').why.join('・'),'2022年本屋大賞 9位・第166回直木賞');
A(c.sameTitle_('ファイア・ドーム　上','ファイア・ドーム')&&c.sameTitle_('『石球城』殺人事件','「石球城」殺人事件')&&c.sameTitle_('楽園 上','楽園')&&!c.sameTitle_('楽園のカンヴァス','楽園')&&!c.sameTitle_('小説の書き方','小説'));
A(c.samePerson_('河崎秋子','河﨑秋子')&&!c.samePerson_('朝井まかて','朝井リョウ')&&!c.samePerson_('小川糸','小川哲'));
const all=[].concat(...Object.values(c.AWARDS).map(a=>Object.values(a).join('|').split('|')));let id=0;const ids={};
W.books=q=>{const x=all.find(x=>x.endsWith('/'+/inauthor:"(.+?)"/.exec(q)[1])&&c.key_(x.split('/')[0])===c.key_(q.split(' inauthor')[0].replace(/intitle:/g,'')));if(!x)return[];const [t,a]=x.split('/');ids[t]=ids[t]||++id;
 const v=(k,tt,e)=>({volumeInfo:{title:tt,authors:[a],publishedDate:'2024-01',industryIdentifiers:[{type:'ISBN_13',identifier:'97845'+String(k*1000+ids[t]).padStart(8,'0')}]},saleInfo:{isEbook:e}});return[v(1,t),v(2,t+' (文庫)'),v(3,'別の本の話')]};
for(const a of Object.keys(c.AWARDS))for(let i=0;i<8;i++){const l=c.recommend('award',a);A.equal(l.length,5,a);A(l.every(b=>b.why.includes(a.replace('賞',''))&&!/別の本/.test(b.title)&&!b.alts))}
W.books=(f=>q=>{const r=f(q);r.forEach(v=>{const i=v.volumeInfo.industryIdentifiers[0].identifier;if(/文庫/.test(v.volumeInfo.title))W.held[i]=1});return r})(W.books);
A(c.recommend('award','このミス').every(b=>b.held&&/文庫/.test(b.title)),'図書館にある版を出す');
for(const w of c.works_('芥川賞').slice(2))c.rate({isbn:'97849999'+w.title.length+w.author.length+Math.random(),title:w.title,author:w.author},false);
A.equal(c.recommend('award','芥川賞').length,2,'違うと答えた作品は出ない');console.log('AWARD OK')}
