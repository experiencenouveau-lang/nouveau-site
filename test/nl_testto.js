// Review 25 test-copy fix. Run from a copy of nouveau-app scripts/hardening-test (needs its gasmock.js):
//   STRICT=1 node nl_testto.js PATH_TO/google-apps-script.gs
const assert=require('assert'); const m=require('./gasmock.js'); const {ctx,book,mails,PROPS}=m;
ctx.PropertiesService.getScriptProperties=()=>({getProperty:k=>PROPS[k]||null,setProperty:(k,v)=>{PROPS[k]=v;},deleteProperty:k=>{delete PROPS[k];}});
ctx.ScriptApp={getService:()=>({getUrl:()=>'https://script.example/exec'})};
ctx.Session={getEffectiveUser:()=>({getEmail:()=>'club@x.com'})};
const run=s=>require('vm').runInContext(s,ctx);
const st=book.insertSheet('Settings');
st.d=[['Setting','Value'],['Next book title','The Lion Women of Tehran'],['Next book author','Marjan Kamali'],['Newsletter issue','No. 1 · January 2027'],['Newsletter send','Off'],
 ['Session date','Session','Time'],['Sun 10 Jan 2099','Silent reading','8:15 PM WAT']];
const sh=run('sheet_()'); const now=new Date();
sh.d.push([now,'Sekeenat','first@x.com','Ilorin','No','','','','','aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa'],[now,'Tobi Owner','Tobi@Personal.com','Abuja','Yes','','','','','bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb']);
book.insertSheet('Sync').d=[['Key','Updated','Rev','Size','Data 1']];
// 1. property set and matches: owner's address, owner's row, no flag
PROPS.NEWSLETTER_TEST_TO='tobi@personal.com'; mails.length=0; run('testNewsletter()');
assert.equal(mails.length,1); let x=mails[0][0];
assert.equal(x.to,'tobi@personal.com'); assert(x.subject.startsWith('[TEST] La sélection')); assert(x.htmlBody.includes('Hi Tobi')); assert(!x.htmlBody.includes('Sekeenat'));
assert(x.htmlBody.includes('action=nlstop')); assert(!/no test row/.test(x.subject));
// 2. property missing: old behaviour (script account, row 1), flagged
delete PROPS.NEWSLETTER_TEST_TO; mails.length=0; run('testNewsletter()'); x=mails[0][0];
assert.equal(x.to,'club@x.com'); assert(x.subject.startsWith('[TEST] [no test row] ')); assert(x.htmlBody.includes('Hi Sekeenat'));
// 3. property set, no matching row: fallback, flagged
PROPS.NEWSLETTER_TEST_TO='nobody@x.com'; mails.length=0; run('testNewsletter()'); x=mails[0][0];
assert.equal(x.to,'club@x.com'); assert(x.subject.includes('[no test row]'));
// 4. Test mode in the daily run uses the same target, once per issue
PROPS.NEWSLETTER_TEST_TO='tobi@personal.com'; st.d[4][1]='Test'; mails.length=0;
assert.equal(run('newsletterDaily_()'),1); assert.equal(mails[0][0].to,'tobi@personal.com'); assert(mails[0][0].htmlBody.includes('Hi Tobi'));
assert.equal(run('newsletterDaily_()'),0);
// 5. Members send unchanged: no flag, real addresses
st.d[4][1]='Members'; mails.length=0; assert.equal(run('newsletterDaily_()'),2);
assert(mails.every(y=>!/\[TEST\]|no test row/.test(y[0].subject)));
console.log('NL TEST-TO OK (5 cases)');
