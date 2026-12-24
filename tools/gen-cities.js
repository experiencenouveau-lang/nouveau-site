// Builds /data/countries.json and /data/cities/<CC>.json from GeoNames (all-the-cities = cities1000).
const path = require('path'), fs = require('fs');
// npm install all-the-cities i18n-iso-countries, then: node tools/gen-cities.js data <path to node_modules/>
const base = (process.argv[3] || './node_modules').replace(/\/?$/, '/');
const cities = require(base + 'all-the-cities');
const iso = require(base + 'i18n-iso-countries');
iso.registerLocale(require(base + 'i18n-iso-countries/langs/en.json'));
const out = process.argv[2];
fs.mkdirSync(path.join(out, 'cities'), { recursive: true });
const must = { NG: ['Lagos', 'Abuja', 'Kaduna', 'Ilorin', 'Yenagoa', 'Dutse', 'Damaturu', 'Yola', 'Lokoja'], GB: ['London', 'Birmingham'], CA: ['Toronto', 'Ottawa'], DE: ['Berlin'], US: ['Philadelphia', 'Miami'] };
const byCC = {};
for (const c of cities) (byCC[c.country] = byCC[c.country] || []).push(c);
const names = iso.getNames('en', { select: 'official' });
const common = { US: 'United States', GB: 'United Kingdom', RU: 'Russia', KR: 'South Korea', KP: 'North Korea', IR: 'Iran', SY: 'Syria', VE: 'Venezuela', BO: 'Bolivia', TZ: 'Tanzania', VN: 'Vietnam', LA: 'Laos', MD: 'Moldova', CD: 'DR Congo', CG: 'Congo', TW: 'Taiwan', FM: 'Micronesia', PS: 'Palestine', CZ: 'Czechia', MK: 'North Macedonia', BN: 'Brunei', CV: 'Cape Verde', CI: "Côte d'Ivoire", SZ: 'Eswatini', VA: 'Vatican City', KN: 'Saint Kitts and Nevis', LC: 'Saint Lucia', VC: 'Saint Vincent and the Grenadines' };
const list = [];
let total = 0;
for (const cc of Object.keys(names)) {
  const name = common[cc] || iso.getName(cc, 'en', { select: 'alias' }) || names[cc];
  const min = cc === 'NG' ? 50000 : 100000;
  let all = byCC[cc] || [];
  let pick = all.filter(c => c.population >= min);
  if (pick.length < 5) pick = all.slice().sort((a, b) => b.population - a.population).slice(0, 20);
  for (const m of must[cc] || []) if (!pick.some(c => c.name === m)) { const f = all.filter(c => c.name === m).sort((a, b) => b.population - a.population)[0]; if (f) pick.push(f); else console.error('MISSING', cc, m); }
  const seen = new Set(), outNames = [];
  for (const c of pick.sort((a, b) => b.population - a.population)) { const k = c.name.toLowerCase(); if (!seen.has(k)) { seen.add(k); outNames.push(c.name); } }
  outNames.sort((a, b) => a.localeCompare(b));
  fs.writeFileSync(path.join(out, 'cities', cc + '.json'), JSON.stringify(outNames));
  total += outNames.length;
  list.push([cc, name]);
}
const first = ['NG', 'GB', 'CA', 'DE', 'US'];
list.sort((a, b) => a[1].localeCompare(b[1]));
const ordered = first.map(cc => list.find(x => x[0] === cc)).concat(list.filter(x => !first.includes(x[0])));
fs.writeFileSync(path.join(out, 'countries.json'), JSON.stringify(ordered));
// Nigeria lists its 36 states and the FCT instead of cities (owner, 24 Dec 2026)
fs.writeFileSync(path.join(out, 'cities', 'NG.json'), JSON.stringify(["Abia", "Adamawa", "Akwa Ibom", "Anambra", "Bauchi", "Bayelsa", "Benue", "Borno", "Cross River", "Delta", "Ebonyi", "Edo", "Ekiti", "Enugu", "FCT (Abuja)", "Gombe", "Imo", "Jigawa", "Kaduna", "Kano", "Katsina", "Kebbi", "Kogi", "Kwara", "Lagos", "Nasarawa", "Niger", "Ogun", "Ondo", "Osun", "Oyo", "Plateau", "Rivers", "Sokoto", "Taraba", "Yobe", "Zamfara"]));
console.log('countries', ordered.length, 'cities', total);
