// 読み込み役の試験：更新・壊れたコード・GitHub停止でも動くこと
const A=require('assert'),fs=require('fs'),app=fs.readFileSync(__dirname+'/../app.gs','utf8');
const {c,W,P}=require('./mock.js')('loader.gs');c.console={error(){}};
W.gh=500;W.src='x';A.throws(()=>c.doGet(),/読み込めません/);
W.gh=200;W.src=app;A(/としょまち/.test(c.doGet().h));A(Object.keys(P).filter(k=>/^APP_\d/.test(k)).every(k=>Buffer.byteLength(P[k])<9000));
c.api('saveSettings',[{calilKey:'c',googleKey:'g'}]);const L=c.api('searchBooks',['x','title']);W.held[L[0].isbn]=1;
A.equal(c.api('addBook',[L[1]]).state.books.length,1);c.api('setDaily',[true]);A.equal(W.trig[0].getHandlerFunction(),'dailyCheck');A.equal(typeof c.dailyCheck,'function');
W.held[L[1].isbn]=1;c.dailyCheck();A.equal(W.mails.length,1);
A.throws(()=>c.api('props_',[]),/できません/);A.throws(()=>c.api('constructor',[]),/できません/);
const v=()=>c.api('state',[]).version,v1=v();
W.src=app.replace(/VERSION = '[^']+'/,"VERSION = 'new'");c.doGet();A.equal(v(),'new');A.equal(c.api('state',[]).books.length,1);
W.src='function ( {\n// END toshomachi\n';c.doGet();A.equal(v(),'new');
W.src=app.slice(0,9000);c.doGet();A.equal(v(),'new');W.gh=404;c.doGet();A.equal(v(),'new');
W.gh=200;W.src=app;c.doGet();A.equal(v(),v1);console.log('LOADER OK');
