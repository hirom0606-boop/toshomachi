// まとめて登録の試験
const A=require('assert');const {c,W}=require('./mock.js')();c.saveSettings({calilKey:'c',googleKey:'g'});
W.held['9784140057629']=1;
let r=c.addMany('9784140057629 火と話す男／中山七里／2026-11-25\n・978-4-396-35218-9　ヒポクラテスの悲嘆（文庫）／中山七里／2026-10-09\n9784065459997\n9784065459998 まちがい\n\nただの文');
A(/^3冊を登録しました（うち1冊/.test(r.message),r.message);A(/読めなかった行/.test(r.message));
const b=c.rows_('本');A.equal(b.length,3);A.deepEqual([b[1]['ISBN'],b[1]['書名'],b[1]['著者'],b[1]['発売日']],['9784396352189','ヒポクラテスの悲嘆（文庫）','中山七里','2026-10-09']);A.equal(b[2]['書名'],'ISBN 9784065459997');
A(/^0冊.*登録済み1冊/.test(c.addMany('9784140057629').message));c.dailyCheck();A.equal(W.mails.length,0);
W.held['9784065459997']=1;c.dailyCheck();A.equal(W.mails.length,1);A.equal(c.addMany('').message,'0冊を登録しました');console.log('MANY OK');
