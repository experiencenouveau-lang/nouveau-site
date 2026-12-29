const { ctx, sheets, get } = require('./gas-mock.js');
let p=0,f=0; const ok=(n,c,x)=>{c?p++:f++;console.log(c?'PASS':'FAIL',n,x===undefined?'':JSON.stringify(x).slice(0,200));};
const S = sheets.Settings;
const fmt = d => d.toLocaleDateString('en-GB',{weekday:'short',day:'numeric',month:'short',timeZone:'Africa/Lagos'}).replace(',','');
const now = new Date();
const y = new Date(now.getTime() - 26*3600000);  // yesterday-ish
S.appendRow(['Session date','Session','Time','Link']);
S.appendRow([fmt(new Date(now.getTime()-10*86400000)),'Silent reading','8:15 PM WAT','']);
S.appendRow([fmt(y),'Read-aloud','8:15 PM WAT','']);
S.appendRow([fmt(new Date(now.getTime()+5*86400000)),'Discussion','8:15 PM WAT','']);
const r1 = get({action:'late'});
ok('tick within 48h counts', r1.ok === true, r1);
get({action:'late'});
const t = sheets['Session stats'];
ok('Session stats tab made', !!t);
const rows = t ? t.data : [];
ok('one row, read-aloud, 2 views', rows.length===2 && rows[1][0]==='Read-aloud' && rows[1][2]===2, rows);
ok('no names or devices stored', rows[0].join()==='Session,Date,Late views,Last tick', rows[0]);
// cap
t.getRange(2,3).setValue(500);
ok('cap at 500', get({action:'late'}).ok===false && t.getRange(2,3).getValue()===500);
// outside window
ok('outside 48h refused', ctx.lateTick_(new Date(now.getTime()+4*86400000)).ok===false);
ok('content feed has no chosenBy', !JSON.stringify(get({action:'content'})).includes('chosenBy'));
console.log(`\n${p} passed, ${f} failed`);
