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
c.recommend('practical','園芸');A.equal(c.state().myFields.join(),'園芸');c.recommend('practical','園芸');A.equal(c.state().myFields.length,1);A.equal(c.removeField('園芸').myFields.length,0);
c.rate(p[0],false);for(let i=0;i<20;i++)A(!c.recommend('practical','AI').some(b=>b.isbn===p[0].isbn));
W.err=true;A(c.recommend('practical','AI').length);W.err=false;W.rk=403;A.throws(()=>c.recommend('novel'),/403/);A.throws(()=>c.recommend('practical','AI'),/403/);console.log('RECOMMEND GOOGLE OK')}

{const {c}=require('./mock.js')();const y=c.today_();A(!c.unreleased_(y)&&!c.unreleased_(y.slice(0,7))&&!c.unreleased_(y.slice(0,4))&&!c.unreleased_('')&&!c.unreleased_('2020年1月'));A(c.unreleased_('2099年01月05日頃')&&c.unreleased_(c.dayFromNow_(1)));console.log('DATE OK')}

{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
let n=0;for(const a of Object.keys(c.AWARDS))for(const y of Object.keys(c.AWARDS[a])){const l=c.AWARDS[a][y].split('|');n+=l.length;if(/本屋|このミス/.test(a))A.equal(l.length,10,y);l.forEach(x=>A(/^[^/]+\/[^/]+$/.test(x),x))}A.equal(n,50+40+15+15);
const L=c.awardList();A.equal(L['本屋大賞'].map(g=>g.when.slice(0,4)).join(),'2026,2025,2024,2023,2022');A.equal(L['本屋大賞'][0].works[1].rank,2);
A.equal(L['直木賞'].map(g=>g.when).slice(0,3).join(),'第175回直木賞（2026年上半期）,第174回直木賞（2025年下半期）,第172回直木賞（2024年下半期）');A(/第165回.*2021年上半期/.test(L['芥川賞'].at(-1).when));
A(c.sameTitle_('ファイア・ドーム　上','ファイア・ドーム')&&c.sameTitle_('『石球城』殺人事件','『石球城』殺人事件')&&c.sameTitle_('楽園 上','楽園')&&!c.sameTitle_('楽園のカンヴァス','楽園')&&!c.sameTitle_('小説の書き方','小説'));
A(c.samePerson_('河崎秋子','河﨑秋子')&&!c.samePerson_('朝井まかて','朝井リョウ')&&!c.samePerson_('小川糸','小川哲'));
const v=(i,t,a,d,e)=>({volumeInfo:{title:t,authors:[a],publishedDate:d,industryIdentifiers:[{type:'ISBN_13',identifier:i}]},saleInfo:{isEbook:!!e}});
W.books=()=>[v('9784500000003','黒牢城 (角川文庫)','米澤穂信','2024-06'),v('9784500000001','黒牢城','米澤穂信','2021-06'),v('9784500000002','黒牢城の歩き方','別人','2022-01')];
let r=c.addWork('黒牢城','米澤穂信');A.equal(r.state.books[0].ISBN,'9784500000001','なければ単行本');A.equal(r.state.books[0]['状態'],'未所蔵');
c.removeBook('9784500000001');W.held['9784500000003']=1;r=c.addWork('黒牢城','米澤穂信');A(r.held);A.equal(r.state.books[0].ISBN,'9784500000003','図書館にある版');
A.throws(()=>c.addWork('小説','野﨑まど'),/見つかりませんでした/);W.err=true;c.removeBook('9784500000003');A.equal(c.addWork('黒牢城','米澤穂信').state.books.length,1,'図書館に聞けなくても登録');console.log('AWARD OK')}

{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
W.many=q=>{const s=/startIndex=(\d+)/.exec(q);const o=+(s?s[1]:0);return Array.from({length:40},(_,i)=>{const k=o+i;return{volumeInfo:{title:'哲学'+k,authors:['著'+k],publishedDate:String(1990+k%36),industryIdentifiers:[{type:'ISBN_13',identifier:'97846'+String(k).padStart(8,'0')}]},saleInfo:{isEbook:k%5===0}}})};
for(let k=0;k<160;k++)if(k%4===0)W.held['97846'+String(k).padStart(8,'0')]=1;
const l=c.recommend('practical','哲学');A.equal(l.length,15);A(l.every(b=>b.held));A.equal(new Set(l.map(b=>b.title)).size,15);A(l.every(b=>+b.date>=+c.today_().slice(0,4)-20));
W.held={};const m=c.recommend('practical','哲学');A.equal(m.length,5);A(m.every(b=>!b.held&&!b.ebook));
console.log('FIELD OK')}

{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
const all=[].concat(...Object.values(c.AWARDS).map(a=>Object.values(a).join('|').split('|').map(x=>x.slice(0,x.lastIndexOf('/')))));
for(const [t,i] of Object.entries(c.WORK_ISBN)){A(all.includes(t),t);const x=c.isbn13_(i);A(/^9784\d{9}$/.test(x),t);A.equal([...x].reduce((s,d,k)=>s+d*(k%2?3:1),0)%10,0,t);if(i.length===10)A.equal(c.isbn10_(x),i,t+' の検査数字')}
W.books=()=>[];let r=c.addWork('『石球城』殺人事件','北山猛邦');A.equal(r.state.books[0].ISBN,'9784065438671','Googleになくても登録できる');A.equal(r.state.books[0]['書名'],'『石球城』殺人事件');
W.rk=429;A.equal(c.addWork('残火','辻堂ゆめ').state.books.length,2,'Googleが止まっていても登録できる');A.deepEqual({...c.aboutWork('残火','辻堂ゆめ')},{text:'',isbn:'9784488029531'});W.rk=200;
const v=(i,t,a,d,e)=>({volumeInfo:{title:t,authors:[a],description:d,industryIdentifiers:[{type:'ISBN_13',identifier:i}]},saleInfo:{isEbook:!!e}});
W.books=()=>[v('9784500000001','カフネ','阿部暁子','短い'),v('9784500000009','カフネ','阿部暁子','長い<br>あらすじ &amp; 続き',1),v('9784500000002','カフネの本','別人','ちがう本のとても長い説明です。ちがう本のとても長い説明です。')];
A.deepEqual({...c.aboutWork('カフネ','阿部暁子')},{text:'長い\nあらすじ & 続き',isbn:'9784500000001'});A(c.searchBooks('x').every(b=>!('about' in b)));console.log('PLOT OK')}
