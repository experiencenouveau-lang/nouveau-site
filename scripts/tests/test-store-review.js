// One-tap bookstore claim review: node test-store-review.js ../../google-apps-script.gs
const { ctx, sheets, mail, get, post } = require('./gas-mock.js');
let p=0,f=0; const ok=(n,c,x)=>{c?p++:f++;console.log(c?'PASS':'FAIL',n,x===undefined?'':JSON.stringify(x).slice(0,220));};
const vm = require('vm'), STORE_HEAD = vm.runInContext('STORE_HEAD', ctx), S = vm.runInContext('ST', ctx), SC = vm.runInContext('SC', ctx);
const files = {}; let fid = 0;
const file = (id) => ({ getId: () => id, getBlob: () => ({ getContentType: () => 'image/jpeg', getBytes: () => [1,2,3] }), setTrashed(v) { files[id].trashed = v; } });
ctx.DriveApp = { getFoldersByName: () => ({ hasNext: () => false }), createFolder: () => ({ createFile: () => { const id = 'F' + (++fid); files[id] = {}; return file(id); } }),
  getFileById: (id) => file(id) };
ctx.Utilities.base64Decode = (s) => Buffer.from(s, 'base64'); ctx.Utilities.base64Encode = (b) => Buffer.from(b).toString('base64');
ctx.Utilities.newBlob = () => ({});
const realFmt = ctx.Utilities.formatDate; ctx.Utilities.formatDate = (d, tz, f) => /MMM/.test(f) ? d.toISOString() : realFmt(d, tz, f);
const B = ctx.tab_('Bookstores', STORE_HEAD);
const row = STORE_HEAD.map(() => ''); 
row[S.id]='OSM1'; row[S.source]='osm'; row[S.name]='Glendora'; row[S.city]='Lagos'; row[S.country]='Nigeria'; row[S.status]='unverified'; row[S.address]='Ikeja City Mall';
B.appendRow(row);
const photo = 'data:image/jpeg;base64,' + Buffer.from('jpegbytes').toString('base64');
const dev = () => require('crypto').randomBytes(16).toString('hex');
const base = { type:'storeClaim', phone:'+234 803 000 0000', ownerName:'Ada Obi', ownerEmail:'ada@example.com', photo };
// 1. claim existing
let r = post({ ...base, id:'OSM1', name:'Glendora Books', address:'Shop 12, Ikeja City Mall', hours:'9 to 7', device: dev() });
ok('claim accepted', r.ok && r.kind==='claim', r);
const claims = sheets['Store claims'];
ok('claims header has token and decided_at', claims.data[0].slice(-2).join()==='token,decided_at', claims.data[0].slice(-3));
const tok1 = claims.data[1][SC.token];
ok('token is 40 hex', /^[a-f0-9]{40}$/.test(tok1), tok1);
const m = mail[mail.length-1];
ok('email has the review link', m.body.includes('/store-review.html#t='+tok1) && m.htmlBody.includes('/store-review.html#t='+tok1));
ok('email has no owner email', !m.htmlBody.includes('ada@example.com'));
ok('listing pending after claim', B.data[1][S.status]==='pending');
let v = get({ action:'storereview', t: tok1 });
ok('review shows claim and listing now', v.ok && v.status==='new' && v.claim.name==='Glendora Books' && v.listing.name==='Glendora' && v.photo.startsWith('data:image/jpeg'), v);
ok('bad token refused', get({ action:'storereview', t:'x' }).ok===false && get({ action:'storereview', t:'a'.repeat(40) }).ok===false);
ok('bad choice refused', post({ type:'storedecide', t: tok1, d:'approve' }).ok===false);
v = post({ type:'storedecide', t: tok1, d:'verify' });
ok('verify works', v.ok && v.status==='verified', v);
ok('listing verified with claimed details', B.data[1][S.status]==='verified' && B.data[1][S.name]==='Glendora Books' && String(B.data[1][S.phone_public]).replace(/^'/,'')==='+234 803 000 0000' && B.data[1][S.owner_email]==='ada@example.com' && B.data[1][S.verified_by]==='Owner, one-tap review' && B.data[1][S.verified_at] instanceof Date);
ok('claim row marked verified with time', claims.data[1][SC.status]==='verified' && claims.data[1][SC.decided_at] instanceof Date);
v = post({ type:'storedecide', t: tok1, d:'reject' });
ok('repeat does not change a decided claim', v.ok && v.already && v.status==='verified' && B.data[1][S.status]==='verified', v);
ok('public card now verified with phone', get({ action:'store', id:'OSM1' }).store.verified===true);
ok('review after decision hides the photo', get({ action:'storereview', t: tok1 }).photo==='');
// 2. new store, rejected
r = post({ ...base, name:'Fake Books', city:'Abuja', address:'1 Street', device: dev() });
const tok2 = claims.data[2][SC.token];
ok('new store pending and not public', r.ok && get({ action:'stores', city:'Abuja' }).stores.length===0);
v = post({ type:'storedecide', t: tok2, d:'reject' });
const newRow = B.data.find(x => x[S.name]==='Fake Books');
ok('reject: new store removed', v.ok && v.status==='rejected' && newRow[S.status]==='removed', v);
// 3. new store verified → public
r = post({ ...base, name:'Real Books', city:'Kaduna', address:'2 Road', device: dev() });
const tok3 = claims.data[3][SC.token];
post({ type:'storedecide', t: tok3, d:'verify' });
const k = get({ action:'stores', city:'Kaduna' });
ok('verify: new store public with badge', k.stores.length===1 && k.stores[0].verified===true, k.stores);
// 4. claim on an unverified listing, rejected → unverified, photo trashed
const row2 = STORE_HEAD.map(() => ''); row2[S.id]='OSM2'; row2[S.source]='osm'; row2[S.name]='Booksellers'; row2[S.city]='Ibadan'; row2[S.status]='unverified'; row2[S.address]='Jericho';
B.appendRow(row2);
post({ ...base, id:'OSM2', name:'Booksellers Ltd', address:'Jericho Rd', device: dev() });
const tok4 = claims.data[4][SC.token], ph4 = claims.data[4][SC.photo_file_id];
post({ type:'storedecide', t: tok4, d:'reject' });
const r2 = B.data.find(x => x[S.id]==='OSM2');
ok('reject claim: listing back to unverified, name unchanged', r2[S.status]==='unverified' && r2[S.name]==='Booksellers');
ok('reject claim: claim photo trashed', files[ph4] && files[ph4].trashed===true);
// 5. old header tab (21 columns) gets the new header
console.log(`\n${p} passed, ${f} failed`);
