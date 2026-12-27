const fs=require('fs'),vm=require('vm');
module.exports=(file='app.gs')=>{
const W={mails:[],trig:[],held:{},err:false,mailFail:false,extra:[],rk:200,polls:0,reqs:[]},P={},sheets={};
const mk=n=>{const d=[];const sh={d,getMaxRows:()=>1000,getLastRow:()=>d.length,setFrozenRows(){},insertRowsAfter(){},deleteRow:r=>d.splice(r-1,1),
getRange:(r,c,h=1,w=1)=>({setNumberFormat(){return this},setValues(v){v.forEach((x,i)=>{d[r-1+i]=d[r-1+i]||[];x.forEach((y,j)=>d[r-1+i][c-1+j]=y)});return this},setValue(v){d[r-1][c-1]=v},getValues:()=>d.slice(r-1,r-1+h).map(x=>Array.from({length:w},(_,j)=>x[c-1+j]??''))})};return sheets[n]=sh};
const ss={getId:()=>'x',getUrl:()=>'https://docs.google.com/x',getSheetByName:n=>sheets[n]||null,insertSheet:mk};
const f=(d,z,p)=>{const s=new Date(+d+9*36e5).toISOString();return p==='yyyy-MM-dd'?s.slice(0,10):s.slice(5,16)};
const jd=n=>{const s=new Date(Date.now()+n*864e5);return s.getFullYear()+'.'+(s.getMonth()+1)};
const bk=(i,a,n)=>({i,isbn:'978'+String(4000000000+i),a,d:n==null?'':jd(n)});W.bk=bk;
const xml=(b,k)=>k===1?`<item><title>本${b.i} &lt;b&gt;</title><link>https://ndlsearch.ndl.go.jp/books/J${b.i}</link><author>${b.a.join(',')},${b.a[0]} 著・文・その他</author><category>図書</category><pubDate>Fri, 25 Oct 2024 21:21:36 +0900</pubDate><dc:title>本${b.i} &lt;b&gt;テスト</dc:title>${b.a.map(x=>`<dc:creator>${x.replace(/[ ,]|\d{4}-/g,'')}</dc:creator>`).join('')}<rdfs:seeAlso rdf:resource="https://www.books.or.jp/book-details/8322"/><rdfs:seeAlso rdf:resource="https://www.books.or.jp/book-details/${b.isbn}"/></item>`
:`<item><title>本${b.i}</title><link>https://ndlsearch.ndl.go.jp/books/N${b.i}</link><description><![CDATA[<p>x</p>]]></description><dc:title>本${b.i} &lt;b&gt;テスト</dc:title><dcndl:volume>上</dcndl:volume>${b.a.map(x=>`<dc:creator>${x}</dc:creator>`).join('')}<dc:publisher>出版社</dc:publisher>${b.d?`<dc:date xsi:type="dcterms:W3CDTF">${b.d.slice(0,4)}</dc:date><dcterms:issued>${b.d}</dcterms:issued>`:''}<dc:identifier xsi:type="dcndl:JPNO">12345678</dc:identifier><dc:identifier xsi:type="dcndl:ISBN">${b.isbn.replace(/^(...)(.)(....)/,'$1-$2-$3-')}</dc:identifier></item>`;
const R=(c,t)=>({getResponseCode:()=>c,getContentText:()=>typeof t==='string'?t:JSON.stringify(t)});
const ctx={HtmlService:{createHtmlOutput:h=>({h,setTitle(){return this},addMetaTag(){return this}})},console,PropertiesService:{getScriptProperties:()=>({getProperties:()=>({...P}),getProperty:k=>P[k]??null,setProperty:(k,v)=>P[k]=v,setProperties:o=>Object.assign(P,o),deleteProperty:k=>delete P[k]})},
SpreadsheetApp:{create:()=>ss,openById:()=>ss,flush(){}},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
Utilities:{formatDate:f,sleep(){}},Session:{getEffectiveUser:()=>({getEmail:()=>'me@example.com'})},
MailApp:{sendEmail:(t,s,b)=>{if(W.mailFail)throw Error('quota');W.mails.push({t,s,b})}},
ScriptApp:{getProjectTriggers:()=>W.trig,deleteTrigger:t=>W.trig.splice(W.trig.indexOf(t),1),newTrigger:n=>{const o={timeBased:()=>o,everyDays:()=>o,atHour:()=>o,inTimezone:()=>o,create:()=>W.trig.push({getHandlerFunction:()=>n})};return o}},
UrlFetchApp:{fetch:u=>{const q=new URL(u),g=k=>q.searchParams.get(k);W.reqs.push(u);if(q.host.includes('githubusercontent'))return R(W.gh||200,W.src);
 if(q.host.includes('rakuten')){if(W.rk!==200)return R(W.rk,'{"errors":{"errorMessage":"REFERRER"}}');const au=g('author');
 const J=(i,a,d)=>({title:'楽本'+i,subTitle:'',author:a,isbn:'978'+String(4100000000+i),itemUrl:'https://books.rakuten.co.jp/'+i,salesDate:d,publisherName:'社',size:'文庫'});const y=new Date(Date.now()+9*36e5+20*864e5).toISOString();
 const D=y.slice(0,4)+'年'+y.slice(5,7)+'月'+y.slice(8,10)+'日頃';return R(200,{Items:au?[...(W.rx||[]).map(i=>J(i,'東野 圭吾',D)),J(1,'東野 圭吾/他 人',D),J(2,'東野 圭吾','2001年05月'),J(3,'東野 圭吾郎',D)]:[J(10,'山田 花子','2026年01月')]})}
 if(q.host.includes('ndlsearch')){if(W.rk!==200)return R(W.rk,'x');const a=g('creator');const H='東野, 圭吾, 1958-';
 const L=a?[...W.extra,bk(1,[H,'他, 人'],-900),bk(2,[H],20),bk(3,['東野, 圭吾郎'],5),bk(4,[H],null)]:[bk(10,['山田, 花子'],-400),bk(11,['佐藤, 次郎'],-10)];
 return R(200,'<?xml version="1.0"?><rss><channel><title>t</title>'+L.map(b=>xml(b,1)+xml(b,0)).join('')+'<item><title>雑誌記事</title></item></channel></rss>')}
 if(q.pathname==='/library')return R(200,'callback([{"systemid":"S_A","systemname":"宇部市","category":"MEDIUM"},{"systemid":"U_X","systemname":"大学","category":"UNIV"}]);');
 if(!g('session')){W.last=g('isbn').split(',');W.polls=0;return R(200,{session:'s',continue:1,books:{}})}
 W.polls++;const books={};W.last.forEach(i=>books[i]={S_A:W.err?{status:'Error'}:{status:'OK',reserveurl:'https://lib.example/r',libkey:W.held[i]?{中央:'貸出可'}:{}}});return R(200,{session:'s',continue:W.polls<2?1:0,books})}}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(__dirname+'/../'+file,'utf8'),ctx);return{c:ctx,W,P,sheets}};
