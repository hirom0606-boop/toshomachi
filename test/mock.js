const fs=require('fs'),vm=require('vm');
module.exports=(file='app.gs')=>{
const W={mails:[],trig:[],held:{},err:false,mailFail:false,extra:[],rk:200,polls:0,reqs:[]},P={},sheets={};
const mk=n=>{const d=[];const sh={d,getMaxRows:()=>1000,getLastRow:()=>d.length,setFrozenRows(){},insertRowsAfter(){},deleteRow:r=>d.splice(r-1,1),
getRange:(r,c,h=1,w=1)=>({setNumberFormat(){return this},setValues(v){v.forEach((x,i)=>{d[r-1+i]=d[r-1+i]||[];x.forEach((y,j)=>d[r-1+i][c-1+j]=y)});return this},setValue(v){d[r-1][c-1]=v},getValues:()=>d.slice(r-1,r-1+h).map(x=>Array.from({length:w},(_,j)=>x[c-1+j]??''))})};return sheets[n]=sh};
const ss={getId:()=>'x',getUrl:()=>'https://docs.google.com/x',getSheetByName:n=>sheets[n]||null,insertSheet:mk};
const f=(d,z,p)=>{const s=new Date(+d+9*36e5).toISOString();return p==='yyyy-MM-dd'?s.slice(0,10):s.slice(5,16)};
const jd=n=>{const s=new Date(Date.now()+n*864e5);return s.getFullYear()+'-'+('0'+(s.getMonth()+1)).slice(-2)};
const bk=(i,a,n)=>({i,isbn:'978'+String(4000000000+i),a,d:n==null?'':jd(n)});W.bk=bk;
const vol=(b,e)=>({volumeInfo:{title:'本'+b.i+' <b>テスト',authors:b.a,publisher:'出版社',publishedDate:b.d||undefined,infoLink:'http://books.google.co.jp/books?id='+b.i,imageLinks:W.img===false?undefined:{thumbnail:'http://books.google.com/books/content?id='+b.i+'&img=1&zoom=1&edge=curl'},industryIdentifiers:e?[{type:'ISBN_13',identifier:'978499'+String(1000000+b.i)}]:[{type:'ISBN_10',identifier:'x'},{type:'ISBN_13',identifier:b.isbn}]},saleInfo:{isEbook:!!e}});
const R=(c,t)=>({getResponseCode:()=>c,getContentText:()=>typeof t==='string'?t:JSON.stringify(t)});
const ctx={HtmlService:{createHtmlOutput:h=>({h,setTitle(){return this},addMetaTag(){return this}})},console,PropertiesService:{getScriptProperties:()=>({getProperties:()=>({...P}),getProperty:k=>P[k]??null,setProperty:(k,v)=>P[k]=v,setProperties:o=>Object.assign(P,o),deleteProperty:k=>delete P[k]})},
SpreadsheetApp:{create:()=>ss,openById:()=>ss,flush(){}},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
Utilities:{formatDate:f,sleep(){}},Session:{getEffectiveUser:()=>({getEmail:()=>'me@example.com'})},
MailApp:{sendEmail:(t,s,b)=>{if(W.mailFail)throw Error('quota');W.mails.push({t,s,b})}},
ScriptApp:{getProjectTriggers:()=>W.trig,deleteTrigger:t=>W.trig.splice(W.trig.indexOf(t),1),newTrigger:n=>{const o={timeBased:()=>o,everyDays:()=>o,atHour:()=>o,inTimezone:()=>o,create:()=>W.trig.push({getHandlerFunction:()=>n})};return o}},
UrlFetchApp:{fetchAll:l=>l.map(x=>ctx.UrlFetchApp.fetch(x.url)),fetch:u=>{const q=new URL(u),g=k=>q.searchParams.get(k);W.reqs.push(u);if(q.host.includes('githubusercontent'))return R(W.gh||200,W.src);
 if(q.host.includes('rakuten')){if(W.rk!==200)return R(W.rk,'{"errors":{"errorMessage":"REFERRER"}}');const au=g('author');const gen=g('booksGenreId');if(/AI|GPT/.test(g('title')||''))return R(200,{Items:Array.from({length:12},(_,i)=>({title:'AI本'+i,author:'技'+i,isbn:'978'+String(4300000000+i),salesDate:jd(-100).replace('-','年')+'月',size:'単行本',booksGenreId:i>9?'001004001':'001005001'}))});if(gen)return R(200,{Items:Array.from({length:30},(_,i)=>({title:'推'+gen+'-'+i,subTitle:'',author:'著者'+i,isbn:'978'+String(4200000000+i+(+gen.slice(3,6))*1000),salesDate:'2020年01月',publisherName:'社',size:'文庫',booksGenreId:gen.length>6?gen:gen+'001',reviewAverage:'4.2',reviewCount:20}))});if(g('isbn'))return R(200,{Items:[{title:'楽本10',author:'山田 花子',isbn:g('isbn'),salesDate:'2026年01月',booksGenreId:'001004008/001019001'}]});
 const J=(i,a,d)=>({title:'楽本'+i,subTitle:'',author:a,isbn:'978'+String(4100000000+i),itemUrl:'https://books.rakuten.co.jp/'+i,salesDate:d,publisherName:'社',size:'文庫'});const y=new Date(Date.now()+9*36e5+20*864e5).toISOString();
 const D=y.slice(0,4)+'年'+y.slice(5,7)+'月'+y.slice(8,10)+'日頃';return R(200,{Items:au?[...(W.rx||[]).map(i=>J(i,'東野 圭吾',D)),J(1,'東野 圭吾/他 人',D),J(2,'東野 圭吾','2001年05月'),J(3,'東野 圭吾郎',D)]:[J(10,'山田 花子','2026年01月')]})}
 if(q.host.includes('www.googleapis')){if(W.rk!==200)return R(W.rk,{error:{message:'quota'}});if(!g('key'))return R(429,{});const a=/inauthor/.test(g('q')),H='東野圭吾';
 if(W.noIsbn&&/intitle/.test(g('q'))&&/番号待ち/.test(g('q')))return R(200,{items:[{volumeInfo:{title:'番号待ち 上',authors:[H],publishedDate:jd(5),industryIdentifiers:[{type:'ISBN_13',identifier:'9784888888888'}]}}]});
 if(W.many)return R(200,{items:W.many(u)});
 if(+g('startIndex')>0)return R(200,{totalItems:0});
 if(W.books){W.aw=(W.aw||0)+1;return R(200,{items:W.books(g('q'))})}
 const one=/^isbn:(97840000000(\d\d))$/.exec(g('q'));if(one&&+one[2]<10)return R(200,{items:W.noPaper?[]:[vol(bk(+one[2],[H],20))]});
 const ti=/^intitle:"本(\d) <b>テスト"/.exec(g('q'));if(ti)return R(200,{items:[vol(bk(+ti[1],[H],20),1)]});
 const L=a?[...W.extra,bk(1,[H,'他人'],-900),bk(2,[H],20),bk(3,['東野圭吾郎'],5),bk(4,[H],null)]:[bk(10,['山田花子'],-400),bk(11,['佐藤次郎'],-10)];
 return R(200,{items:L.flatMap(b=>[vol(b,1),vol(b)]).concat(W.noIsbn&&a?[{volumeInfo:{title:'番号待ち',authors:[H],publishedDate:jd(5),industryIdentifiers:[{type:'OTHER',identifier:'PKEY:1'}]}}]:[],{volumeInfo:{title:'中文版',authors:[H],publishedDate:jd(3),industryIdentifiers:[{type:'ISBN_13',identifier:'9789571368917'}]}},{volumeInfo:{title:'番号なし',industryIdentifiers:[{type:'OTHER',identifier:'KEIO:1'}]}})})}
 if(q.pathname==='/library')return R(200,'callback([{"systemid":"S_A","systemname":"宇部市","category":"MEDIUM"},{"systemid":"U_X","systemname":"大学","category":"UNIV"}]);');
 if(!g('session')){W.last=g('isbn').split(',');W.polls=0;return R(200,{session:'s',continue:1,books:{}})}
 W.polls++;const books={};W.last.forEach(i=>books[i]={S_A:W.err?{status:'Error'}:{status:'OK',reserveurl:'https://lib.example/r',libkey:W.held[i]?{中央:'貸出可'}:{}}});return R(200,{session:'s',continue:W.polls<2?1:0,books})}}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(__dirname+'/../'+file,'utf8'),ctx);return{c:ctx,W,P,sheets}};
