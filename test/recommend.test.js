// おすすめの試験
const A=require('assert');
// 楽天のキーがあるとき
{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});A.throws(()=>c.recommend('novel'),/先に、好きな作家/);
c.addBook(c.searchBooks('x')[0]);c.rate(c.searchBooks('x')[1],true);c.rate(c.searchBooks('x')[1],true);A.equal(c.state().likes.length,1);
c.saveSettings({rakutenId:'i',rakutenKey:'k'});c.addAuthor('東野 圭吾');let r=c.recommend('novel');A.equal(r.books.length,10);A(c.rows_('本').every(x=>x['ジャンル']));
r=c.recommend('practical','AI');A.equal(r.books.length,10);A(r.books.every(b=>/^AI本/.test(b.title)));console.log('RECOMMEND OK')}

// 小説: 登録した作家、登録した本・好きな本の著者
{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});c.addAuthor('東野圭吾');
A.throws(()=>c.recommend('practical',''),/分野を選んで/);const mine=c.rows_('本').map(r=>r.ISBN);W.held['9784000000001']=1;
let r=c.recommend('novel');A(r.books.length>=1&&r.books[0].held&&!r.stocked);A(r.books.every(b=>b.why==='お気に入り作家'&&/東野圭吾(\/|$)/.test(b.author)&&!mine.includes(b.isbn)&&/^9784/.test(b.isbn)));
c.rate({isbn:'9784111111111',title:'好本',author:'甲/乙/丙/丁'},true);c.addBook({isbn:'9784222222222',title:'登録本',author:'戊',genre:''},true);c.addBook({isbn:'9784333333333',title:'実用本',author:'己',genre:'実用:AI'},true);
A.equal(c.fans_().map(f=>f.name).join(),'東野圭吾,甲,乙,丙,戊');A(c.recommend('novel').refill,'手がかりが変わったら作り直す');
c.refill('novel');A(!c.recommend('novel').refill);c.rate(r.books[0],false);A(!c.recommend('novel').books.some(b=>b.isbn===r.books[0].isbn));
const g=require('./mock.js')();g.c.saveSettings({calilKey:'c',googleKey:'g'});g.c.addAuthor('東野圭吾');g.W.rk=403;A.throws(()=>g.c.recommend('novel'),/403/);A.throws(()=>g.c.recommend('practical','AI'),/403/);console.log('NOVEL OK')}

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

// 実用書: ためて、10冊ずつ出す
{const {c,W,P}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
const id=k=>'97846'+String(k).padStart(8,'0');
W.many=q=>{const s=/startIndex=(\d+)/.exec(q);const o=+(s?s[1]:0);return Array.from({length:40},(_,i)=>{const k=o+i;return{volumeInfo:{title:'哲学'+k,authors:['著'+(k%40)],publishedDate:String(1990+k%36),industryIdentifiers:[{type:'ISBN_13',identifier:id(k)}]},saleInfo:{isEbook:k%5===0}}})};
for(let k=0;k<160;k++)if(k%4===0)W.held[id(k)]=1;
let r=c.recommend('practical','哲学');A.equal(r.books.length,10);A(!r.stocked&&r.refill);A(r.books.every(b=>b.held&&+b.date>=+c.today_().slice(0,4)-20));
const n=c.refill('practical','哲学');W.reqs.length=0;r=c.recommend('practical','哲学');A.equal(W.reqs.length,0,'ためた結果は、外に聞かずに出す');A(r.stocked&&!r.refill);A.equal(r.more,n-10);
const cnt={};r.books.forEach(b=>cnt[b.author]=(cnt[b.author]||0)+1);A(Object.values(cnt).every(x=>x<=2));
const again=c.recommend('practical','哲学');A.equal(again.books.map(b=>b.isbn).join(),r.books.map(b=>b.isbn).join(),'同じ順番');
let seen=[],left=1,all=[];while(left){const p=c.recommend('practical','哲学',seen);all=all.concat(p.books);seen=all.map(b=>b.isbn);left=p.more}A.equal(new Set(seen).size,n);
const cut=all.findIndex(b=>!b.held);A(cut>0&&all.slice(cut).every(b=>!b.held&&b.known),'図書館にない本は後ろ');
const now=c.shelfNow([id(0),id(1)]);A(now[id(0)].held&&!now[id(1)].held);
// 古くなったら作り直す
c.set_('候補',c.rows_('候補')[0]._row,'日付','2020-01-01');A(c.recommend('practical','哲学').refill);
// 新しい分野は覚え、消せる
c.recommend('practical','園芸');A.equal(c.state().myFields.join(),'園芸');A.equal(c.removeField('園芸').myFields.length,0);
// 図書館に聞けないときは、出すだけで、ためない
W.err=true;const u=c.recommend('practical','歴史');A(u.books.length>0&&u.books.every(b=>!b.held));W.err=false;
// 毎朝の下調べは、古いものから。今すぐチェックでは動かさない
c.setDaily(true);const before=c.rows_('候補').length;c.checkNow();A.equal(c.rows_('候補').length,before);c.dailyCheck();A(c.rows_('候補').length>before);
A(c.rows_('候補').every(x=>x['内容'].length<50000));console.log('STOCK OK')}

{const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
const all=[].concat(...Object.values(c.AWARDS).map(a=>Object.values(a).join('|').split('|').map(x=>x.slice(0,x.lastIndexOf('/')))));
for(const [t,i] of Object.entries(c.WORK_ISBN)){A(all.includes(t),t);const x=c.isbn13_(i);A(/^9784\d{9}$/.test(x),t);A.equal([...x].reduce((s,d,k)=>s+d*(k%2?3:1),0)%10,0,t);if(i.length===10)A.equal(c.isbn10_(x),i,t+' の検査数字')}
W.books=()=>[];let r=c.addWork('『石球城』殺人事件','北山猛邦');A.equal(r.state.books[0].ISBN,'9784065438671','Googleになくても登録できる');A.equal(r.state.books[0]['書名'],'『石球城』殺人事件');
W.rk=429;A.equal(c.addWork('残火','辻堂ゆめ').state.books.length,2,'Googleが止まっていても登録できる');A.deepEqual({...c.aboutWork('残火','辻堂ゆめ')},{text:'',isbn:'9784488029531'});W.rk=200;
const v=(i,t,a,d,e)=>({volumeInfo:{title:t,authors:[a],description:d,industryIdentifiers:[{type:'ISBN_13',identifier:i}]},saleInfo:{isEbook:!!e}});
W.books=()=>[v('9784500000001','カフネ','阿部暁子','短い'),v('9784500000009','カフネ','阿部暁子','長い<br>あらすじ &amp; 続き',1),v('9784500000002','カフネの本','別人','ちがう本のとても長い説明です。ちがう本のとても長い説明です。')];
A.deepEqual({...c.aboutWork('カフネ','阿部暁子')},{text:'長い\nあらすじ & 続き',isbn:'9784500000001'});A(c.searchBooks('x').every(b=>!('about' in b)));console.log('PLOT OK')}
