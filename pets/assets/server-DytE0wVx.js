const __vite__mapDeps=(i,m=__vite__mapDeps,d=(m.f||(m.f=["./fixtures-FSqEQVeG.js","./xlsx-BwuFDIvQ.js"])))=>i.map(i=>d[i]);
import{F as e,P as t,f as n}from"./PetView-m0Lzsv9M.js";import{a as r,c as i,t as a}from"./types-Ctqn9W78.js";var o=108e5,s=(e,t=2)=>String(e).padStart(t,`0`);function c(e,t,n){let r=new Date(e.getTime()+o);return n.replace(/'([^']*)'|yyyy|MM|dd|HH|mm|ss/g,(e,t)=>t===void 0?{yyyy:()=>s(r.getUTCFullYear(),4),MM:()=>s(r.getUTCMonth()+1),dd:()=>s(r.getUTCDate()),HH:()=>s(r.getUTCHours()),mm:()=>s(r.getUTCMinutes()),ss:()=>s(r.getUTCSeconds())}[e]():t)}var l=class{constructor(e=[]){this.rows=e,this.maxRows=1e3,this.maxColumns=26}getLastRow(){for(let e=this.rows.length-1;e>=0;e--)if((this.rows[e]??[]).some(e=>e!==``&&e!=null))return e+1;return 0}getMaxRows(){return Math.max(this.maxRows,this.rows.length)}getMaxColumns(){return this.maxColumns}insertRowsAfter(e,t){this.maxRows+=t}insertColumnsAfter(e,t){this.maxColumns+=t}setFrozenRows(){}appendRow(e){this.getRange(this.getLastRow()+1,1,1,e.length).setValues([e])}getRange(e,t,n=1,r=1){let i=(e,t,n)=>{for(;this.rows.length<e;)this.rows.push([]);this.rows[e-1][t-1]=n==null?``:String(n)},a={getValues:()=>Array.from({length:n},(n,i)=>Array.from({length:r},(n,r)=>this.rows[e-1+i]?.[t-1+r]??``)),setValue:n=>i(e,t,n),setValues:n=>n.forEach((n,r)=>n.forEach((n,a)=>i(e+r,t+a,n))),clearContent:()=>{for(let i=0;i<n;i++)for(let n=0;n<r;n++)this.rows[e-1+i]&&(this.rows[e-1+i][t-1+n]=``)},setNumberFormat:()=>a,setFontWeight:()=>a};return a}};function u(e){let t=[],n=[],r=e=>(e-Math.floor(e))*4294967296|0;for(let e=2;t.length<64;e++){let i=!0;for(let t=2;t*t<=e;t++)if(e%t===0){i=!1;break}i&&(n.length<8&&n.push(r(Math.sqrt(e))),t.push(r(Math.cbrt(e))))}let i=new TextEncoder().encode(e),a=((i.length+8>>6)+1)*64,o=new Uint8Array(a);o.set(i),o[i.length]=128;let s=new DataView(o.buffer);s.setUint32(a-4,i.length*8);let c=(e,t)=>e>>>t|e<<32-t,l=new Int32Array(64);for(let e=0;e<a;e+=64){for(let t=0;t<64;t++)if(t<16)l[t]=s.getInt32(e+t*4);else{let e=l[t-15],n=l[t-2];l[t]=l[t-16]+(c(e,7)^c(e,18)^e>>>3)+l[t-7]+(c(n,17)^c(n,19)^n>>>10)|0}let[r,i,a,o,u,d,f,p]=n;for(let e=0;e<64;e++){let n=p+(c(u,6)^c(u,11)^c(u,25))+(u&d^~u&f)+t[e]+l[e]|0,s=(c(r,2)^c(r,13)^c(r,22))+(r&i^r&a^i&a)|0;p=f,f=d,d=u,u=o+n|0,o=a,a=i,i=r,r=n+s|0}[r,i,a,o,u,d,f,p].forEach((e,t)=>{n[t]=n[t]+e|0})}return n.flatMap(e=>[e>>>24,e>>>16&255,e>>>8&255,e&255])}var d=new Map,f=e=>(d.has(e)||d.set(e,u(e)),d.get(e));function p({code:e,storage:t,key:n,firstDay:r,seed:i}){let a,o,s,u,d=()=>Date.parse(`${s}T10:00:00+03:00`)+Date.now()%36e5;class p extends Date{constructor(...e){e.length?super(...e):super(d())}static now(){return d()}}let m=new Map,h={SpreadsheetApp:{flush(){},openById:()=>({getSheetByName:e=>a[e]??null,insertSheet:e=>a[e]=new l,getSpreadsheetTimeZone:()=>`Europe/Moscow`})},PropertiesService:{getScriptProperties:()=>({getProperty:e=>o[e]??null,setProperty:(e,t)=>{o[e]=String(t)},deleteProperty:e=>{delete o[e]}})},CacheService:{getScriptCache:()=>({get:e=>m.get(e)??null,put:(e,t)=>{m.set(e,String(t))},remove:e=>{m.delete(e)}})},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},ContentService:{MimeType:{JSON:`json`},createTextOutput:e=>({setMimeType(){return this},getContent:()=>e})},Utilities:{DigestAlgorithm:{SHA_256:1},Charset:{UTF_8:1},formatDate:c,computeDigest:(e,t)=>f(String(t)).map(e=>e>127?e-256:e),getUuid:()=>`xxxxxxxx-xxxx-4xxx-8xxx-xxxxxxxxxxxx`.replace(/x/g,()=>Math.floor(Math.random()*16).toString(16))},Logger:{log(){}},Date:p},g=Function(...Object.keys(h),`${e}\nreturn { doGet: doGet, doPost: doPost, storePin: storePin_ };`)(...Object.values(h)),_={get:(e={})=>JSON.parse(g.doGet({parameter:e}).getContent()),post:e=>JSON.parse(g.doPost({postData:{contents:JSON.stringify(e)}}).getContent()),storePin:g.storePin,day:()=>s,setDay:e=>{s=e}},v=()=>t.setItem(n,JSON.stringify({day:s,props:o,extra:u,sheets:Object.fromEntries(Object.entries(a).map(([e,t])=>[e,t.rows]))}));function y(){s=r,o={SPREADSHEET_ID:`demo`},a={Settings:new l([[`key`,`value`],[`version`,String(Math.floor(Date.now()/1e3))]])},u=i(_),v()}function b(){let e=null;try{e=JSON.parse(t.getItem(n))}catch{}if(!e||!e.sheets)return y();({day:s,props:o,extra:u}=e),a=Object.fromEntries(Object.entries(e.sheets).map(([e,t])=>[e,new l(t)]))}return{get(e){return b(),_.get(e)},post(e){b();let t=_.post(e);return v(),t},batch(e){b();let t=e(_);return v(),t},extra:()=>(b(),u),setExtra(e){b(),u={...u,...e},v()},reset(){t.removeItem(n),m.clear(),y()}}}var m=`
const GROUPS = ['Группа 1', 'Группа 2', 'Группа 3', 'Группа 4', 'Группа 5', 'Группа 6'];
const LEVELS = ['experienced', 'rookie1', 'rookie2'];
const ABSENCE_KINDS = ['vacation', 'sick', 'other'];
const TIME_ZONE = 'Europe/Moscow';
const MAX_PIN_FAILURES = 5;
const PIN_BLOCK_SEC = 600;
const MAX_IMPORT_DAYS = 62;
const MAX_COUNT = 10000;
const PIN_FORMAT = /^\\d{4,12}$/;
const HIDDEN_REASON_MAX = 200;
const CONFIG_RANGES = {
maxPiles: [1, 20],
boredomBelow: [0, 100],
sickDaysNoPay: [1, 30],
sickPilesAbove: [0, 20],
deathDaysNoPay: [1, 30],
};
const CONFIG_CHANGES_MAX = 30;
const NORM_FIELDS = ['quality', 'long', 'payments'];
const NORM_MAX = 50;
const STAGE_COUNT = 4;
const STAGE_THRESHOLD_MAX = 1000;
const OVERRIDE_KINDS = ['piles', 'medkits', 'toys'];
const OVERRIDE_DELTA_MAX = 20;
const ITEM_KINDS = { medkit: 'useMedkit', toy: 'useToy' };
const MAX_USES_PER_DAY = 20;
const REF_MAX = 64;
const SHOP_MAX_CODE = 25;
const MAX_BUYS_PER_DAY = 30;
const MAX_VACATIONS_PER_DAY = 10;
const GAME_START = '2026-11-02';
const GAME_END = '2026-11-30';
const NON_WORKING_MAX = 29;
const CORRECTION_KINDS = ['quality', 'long', 'payments'];
const CORRECTION_DELTA_MAX = 50;
const CORRECTION_ITEMS_MAX = 3;
const CORRECTIONS_MAX = 2000;
const SHEETS = {
Payments: ['date', 'group', 'author', 'invoice'],
Provisional: ['date', 'group', 'count'],
Funnel: ['employeeId', 'date', 'quality', 'long'],
Staff: ['id', 'name', 'shortName', 'group', 'hireDate', 'fireDate', 'baseLevel', 'hiddenFromRating', 'transfers', 'hiddenReason', 'paymentPlan'],
Absences: ['employeeId', 'kind', 'from', 'to'],
Overrides: ['id', 'date', 'group', 'kind', 'delta', 'ref'],
Corrections: ['id', 'date', 'employeeId', 'kind', 'delta', 'base', 'ref'],
Settings: ['key', 'value'],
};
function jsonResponse_(obj) {
return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function withLock_(fn) {
const lock = LockService.getScriptLock();
lock.waitLock(10000);
try {
return fn();
} finally {
lock.releaseLock();
}
}
function fail_() {
const err = new Error('bad_request');
err.badRequest = true;
throw err;
}
function compare_(a, b) {
return a < b ? -1 : a > b ? 1 : 0;
}
function isDate_(v) {
if (typeof v !== 'string' || !/^\\d{4}-\\d{2}-\\d{2}$/.test(v)) return false;
const t = Date.parse(v + 'T00:00:00Z');
return !isNaN(t) && new Date(t).toISOString().slice(0, 10) === v;
}
function isGroup_(v) {
return typeof v === 'string' && GROUPS.indexOf(v) >= 0;
}
function isCount_(v) {
return typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= MAX_COUNT;
}
function isIntIn_(v, min, max) {
return typeof v === 'number' && Number.isInteger(v) && v >= min && v <= max;
}
function isNorm_(v) {
return typeof v === 'number' && v >= 0 && v <= NORM_MAX && Math.round(v * 100) / 100 === v;
}
function isPlainObject_(v) {
return v !== null && typeof v === 'object' && !Array.isArray(v);
}
function normalizeName_(s) {
return s.trim().replace(/\\s+/g, ' ').toLowerCase().replace(/ё/g, 'е');
}
function today_() {
return Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd');
}
function daysInclusive_(from, to) {
return Math.round((Date.parse(to + 'T00:00:00Z') - Date.parse(from + 'T00:00:00Z')) / 86400000) + 1;
}
let spreadsheetMemo_ = null;
function spreadsheet_() {
if (spreadsheetMemo_) return spreadsheetMemo_;
const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
spreadsheetMemo_ = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
return spreadsheetMemo_;
}
function sheetFor_(name) {
const ss = spreadsheet_();
let sheet = ss.getSheetByName(name);
if (!sheet) {
sheet = ss.insertSheet(name);
sheet.getRange(1, 1, 1, SHEETS[name].length).setNumberFormat('@').setValues([SHEETS[name]]);
sheet.setFrozenRows(1);
} else {
const width = SHEETS[name].length;
if (sheet.getMaxColumns() < width) sheet.insertColumnsAfter(sheet.getMaxColumns(), width - sheet.getMaxColumns());
if (sheet.getRange(1, width).getValues()[0][0] === '') sheet.getRange(1, 1, 1, width).setNumberFormat('@').setValues([SHEETS[name]]);
}
return sheet;
}
function cellText_(v, tz) {
if (v === null || v === undefined) return '';
if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
return String(v);
}
function readRows_(name) {
const sheet = spreadsheet_().getSheetByName(name);
if (!sheet) return [];
const last = sheet.getLastRow();
if (last < 2) return [];
const tz = spreadsheet_().getSpreadsheetTimeZone();
const width = SHEETS[name].length;
return sheet
.getRange(2, 1, last - 1, Math.min(width, sheet.getMaxColumns()))
.getValues()
.map(function (row) {
const out = row.map(function (v) {
return cellText_(v, tz);
});
while (out.length < width) out.push('');
return out;
})
.filter(function (row) {
return row.some(function (v) {
return v !== '';
});
});
}
function writeRows_(name, rows) {
const sheet = sheetFor_(name);
const width = SHEETS[name].length;
const oldLast = sheet.getLastRow();
if (rows.length > 0) {
const needed = rows.length + 1;
if (needed > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), needed - sheet.getMaxRows());
const range = sheet.getRange(2, 1, rows.length, width);
range.setNumberFormat('@');
range.setValues(
rows.map(function (row) {
return row.map(function (v) {
return v === null || v === undefined ? '' : String(v);
});
})
);
}
if (oldLast > rows.length + 1) sheet.getRange(rows.length + 2, 1, oldLast - rows.length - 1, width).clearContent();
}
function readSettings_() {
const out = Object.create(null);
readRows_('Settings').forEach(function (r) {
out[r[0]] = r[1];
});
return out;
}
function currentVersion_() {
return Number(readSettings_().version) || 0;
}
function bump_(patch) {
const settings = readSettings_();
const version = (Number(settings.version) || 0) + 1;
settings.version = String(version);
Object.keys(patch).forEach(function (k) {
settings[k] = patch[k];
});
writeRows_(
'Settings',
Object.keys(settings).map(function (k) {
return [k, settings[k]];
})
);
return version;
}
function readStaff_() {
return readRows_('Staff').map(function (r) {
let transfers = [];
try {
const parsed = JSON.parse(r[8] || '[]');
if (Array.isArray(parsed)) transfers = parsed;
} catch (err) {
transfers = [];
}
return {
id: r[0],
name: r[1],
shortName: r[2],
group: r[3],
hireDate: r[4] || null,
fireDate: r[5] || null,
baseLevel: r[6],
hiddenFromRating: r[7].toLowerCase() === 'true',
transfers: transfers,
hiddenReason: r[9] || '',
paymentPlan: planCell_(r[10]),
};
});
}
function planCell_(text) {
if (!/^\\d+(\\.\\d+)?$/.test(String(text).trim())) return null;
const v = Number(text);
return isNorm_(v) ? v : null;
}
function publicStaff_(e) {
return { id: e.id, name: e.name, shortName: e.shortName, group: e.group, hireDate: e.hireDate, fireDate: e.fireDate, baseLevel: e.baseLevel, hiddenFromRating: e.hiddenFromRating, transfers: e.transfers, paymentPlan: e.paymentPlan };
}
function writeStaff_(staff) {
writeRows_(
'Staff',
staff.map(function (e) {
return [e.id, e.name, e.shortName, e.group, e.hireDate || '', e.fireDate || '', e.baseLevel, e.hiddenFromRating ? 'true' : 'false', JSON.stringify(e.transfers), e.hiddenReason, e.paymentPlan === null ? '' : String(e.paymentPlan)];
})
);
}
function parseConfig_(text) {
try {
const parsed = JSON.parse(text || '{}');
return isPlainObject_(parsed) ? parsed : {};
} catch (err) {
return {};
}
}
function parseConfigChanges_(text) {
let parsed;
try {
parsed = JSON.parse(text || '[]');
} catch (err) {
return [];
}
if (!Array.isArray(parsed)) return [];
return parsed
.filter(function (e) {
return isPlainObject_(e) && isDate_(e.from) && isPlainObject_(e.config);
})
.sort(function (a, b) {
return compare_(a.from, b.from);
});
}
function readAbsences_() {
return readRows_('Absences').map(function (r) {
return { employeeId: r[0], kind: r[1], from: r[2], to: r[3] || null };
});
}
function readOverrides_() {
return readRows_('Overrides')
.map(function (r) {
return { id: Number(r[0]) || 0, date: r[1], group: r[2], kind: r[3], delta: Number(r[4]), ref: r[5] };
})
.sort(function (a, b) {
return a.id - b.id;
});
}
function readCorrections_() {
return readRows_('Corrections')
.map(function (r) {
return { id: Number(r[0]) || 0, date: r[1], employeeId: r[2], kind: r[3], delta: Number(r[4]), base: Number(r[5]), ref: r[6] };
})
.sort(function (a, b) {
return a.id - b.id;
});
}
function appendOverride_(rows, date, group, kind, delta, ref) {
const id =
rows.reduce(function (max, r) {
return Math.max(max, Number(r[0]) || 0);
}, 0) + 1;
rows.push([String(id), date, group, kind, String(delta), ref]);
writeRows_('Overrides', rows);
return id;
}
function sha256Hex_(text) {
return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8)
.map(function (b) {
return ((b < 0 ? b + 256 : b) + 0x100).toString(16).slice(1);
})
.join('');
}
function hashPin_(pin, salt) {
return salt + '$' + sha256Hex_(salt + ':' + pin);
}
function sameText_(a, b) {
if (a.length !== b.length) return false;
let diff = 0;
for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
return diff === 0;
}
function matchesHash_(pin, stored) {
if (typeof stored !== 'string') return false;
const i = stored.indexOf('$');
return i > 0 && sameText_(hashPin_(pin, stored.slice(0, i)), stored);
}
function storePin_(pin) {
PropertiesService.getScriptProperties().setProperty('ADMIN_PIN_HASH', hashPin_(pin, Utilities.getUuid()));
}
function matchesAdminPin_(pin) {
return matchesHash_(pin, PropertiesService.getScriptProperties().getProperty('ADMIN_PIN_HASH'));
}
function readGroupHashes_() {
try {
const parsed = JSON.parse(PropertiesService.getScriptProperties().getProperty('GROUP_PINS') || '{}');
return parsed && typeof parsed === 'object' ? parsed : {};
} catch (err) {
return {};
}
}
function groupOfPin_(pin) {
const hashes = readGroupHashes_();
let found = null;
GROUPS.forEach(function (g) {
if (matchesHash_(pin, hashes[g])) found = g;
});
return found;
}
function lockRemainingSec_(prefix) {
const until = Number(CacheService.getScriptCache().get(prefix + '_lock_until'));
if (!until) return 0;
const left = Math.ceil((until - Date.now()) / 1000);
return left > 0 ? left : 0;
}
function recordPinFailure_(prefix) {
const cache = CacheService.getScriptCache();
const fails = (Number(cache.get(prefix + '_fails')) || 0) + 1;
if (fails < MAX_PIN_FAILURES) {
cache.put(prefix + '_fails', String(fails), PIN_BLOCK_SEC);
return 0;
}
cache.put(prefix + '_lock_until', String(Date.now() + PIN_BLOCK_SEC * 1000), PIN_BLOCK_SEC);
cache.remove(prefix + '_fails');
return PIN_BLOCK_SEC;
}
function authorize_(who, body) {
if (who === 'group' && !isGroup_(body.group)) return { denied: { ok: false, error: 'bad_request' } };
const prefix = who === 'admin' ? 'pin' : 'group_pin_' + body.group;
const waitSec = lockRemainingSec_(prefix);
if (waitSec > 0) return { denied: { ok: false, error: 'locked', retryAfterSec: waitSec } };
const given = body[who === 'admin' ? 'pin' : 'groupPin'];
if (typeof given !== 'string') return { denied: { ok: false, error: 'invalid_pin' } };
const group = who === 'admin' ? null : body.group;
const verified = who === 'admin' ? matchesAdminPin_(given) : matchesHash_(given, readGroupHashes_()[group]);
if (!verified) {
const blockSec = recordPinFailure_(prefix);
return { denied: blockSec > 0 ? { ok: false, error: 'locked', retryAfterSec: blockSec } : { ok: false, error: 'invalid_pin' } };
}
CacheService.getScriptCache().remove(prefix + '_fails');
return { group: group };
}
function randomPin_() {
let digits = '';
while (digits.length < 6) {
const hex = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
for (let i = 0; i + 1 < hex.length && digits.length < 6; i += 2) {
const byte = parseInt(hex.substr(i, 2), 16);
if (byte < 250) digits += String(byte % 10);
}
}
return digits;
}
function loginAction_() {
return { ok: true };
}
function changePinAction_(body) {
const pin = body.newPin;
if (typeof pin !== 'string' || !PIN_FORMAT.test(pin) || groupOfPin_(pin) !== null) fail_();
storePin_(pin);
return { ok: true };
}
function setGroupPinsAction_() {
const groupPins = {};
const hashes = {};
const used = [];
GROUPS.forEach(function (g) {
let pin;
do {
pin = randomPin_();
} while (used.indexOf(pin) >= 0 || matchesAdminPin_(pin));
used.push(pin);
groupPins[g] = pin;
hashes[g] = hashPin_(pin, Utilities.getUuid());
});
PropertiesService.getScriptProperties().setProperty('GROUP_PINS', JSON.stringify(hashes));
return { ok: true, groupPins: groupPins };
}
function groupLoginAction_(body, auth) {
return { ok: true, group: auth.group };
}
function setProvisionalAction_(body) {
const date = body.date;
const group = body.group;
if (!isDate_(date) || date > today_() || !isGroup_(group) || !isCount_(body.count)) fail_();
const through = readSettings_().paymentsImportedThrough;
if (through && date <= through) fail_();
const rows = readRows_('Provisional');
const row = rows.filter(function (r) {
return r[0] === date && r[1] === group;
})[0];
if (row) row[2] = String(body.count);
else rows.push([date, group, String(body.count)]);
rows.sort(function (a, b) {
return compare_(a[0], b[0]) || compare_(a[1], b[1]);
});
writeRows_('Provisional', rows);
return { ok: true, version: bump_({}) };
}
function importPaymentsAction_(body) {
const from = body.from;
const to = body.to;
if (!isDate_(from) || !isDate_(to) || from > to || to >= today_() || daysInclusive_(from, to) > MAX_IMPORT_DAYS) fail_();
if (!Array.isArray(body.rows)) fail_();
const valid = body.rows.map(function (r) {
const ok =
r && typeof r === 'object' && isDate_(r.date) && isGroup_(r.group) &&
typeof r.author === 'string' && typeof r.invoice === 'string' && r.invoice.trim() !== '';
if (!ok) fail_();
return [r.date, r.group, r.author.trim(), r.invoice.trim()];
});
const added = valid.filter(function (r) {
return r[0] >= from && r[0] <= to;
});
const inPeriod = function (r) {
return r[0] >= from && r[0] <= to;
};
const old = readRows_('Payments');
const kept = old.filter(function (r) {
return !inPeriod(r);
});
const provisional = readRows_('Provisional');
const provisionalKept = provisional.filter(function (r) {
return !inPeriod(r);
});
const removedProvisional = provisional.filter(inPeriod).reduce(function (sum, r) {
return sum + Number(r[2]);
}, 0);
const summary = {
added: added.length,
ignored: valid.length - added.length,
removed: old.length - kept.length,
removedProvisional: removedProvisional,
};
if (body.dryRun === true) return Object.assign({ ok: true, dryRun: true }, summary);
const payments = kept.concat(added).sort(function (a, b) {
return compare_(a[0], b[0]) || compare_(a[3], b[3]) || compare_(a[1], b[1]) || compare_(a[2], b[2]);
});
writeRows_('Payments', payments);
if (provisionalKept.length !== provisional.length) writeRows_('Provisional', provisionalKept);
const previous = readSettings_().paymentsImportedThrough;
const version = bump_({ paymentsImportedThrough: previous && previous > to ? previous : to });
return Object.assign({ ok: true, version: version }, summary);
}
function importFunnelAction_(body) {
const through = body.through;
if (!isDate_(through) || through >= today_() || !Array.isArray(body.rows)) fail_();
const staff = readStaff_();
const byName = Object.create(null);
staff.forEach(function (e) {
byName[normalizeName_(e.name)] = e.id;
});
const rank = Object.create(null);
staff.forEach(function (e, i) {
rank[e.id] = i;
});
const valid = body.rows.map(function (r) {
const employeeId = r && typeof r === 'object' && typeof r.name === 'string' ? byName[normalizeName_(r.name)] : undefined;
if (!employeeId || !isDate_(r.date) || !isCount_(r.quality) || !isCount_(r.long)) fail_();
return [employeeId, r.date, String(r.quality), String(r.long)];
});
const incoming = valid.filter(function (r) {
return r[1] <= through;
});
const merged = Object.create(null);
readRows_('Funnel').concat(incoming).forEach(function (r) {
merged[r[0] + '|' + r[1]] = r;
});
const rows = Object.keys(merged)
.map(function (k) {
return merged[k];
})
.sort(function (a, b) {
const ra = a[0] in rank ? rank[a[0]] : 1e9;
const rb = b[0] in rank ? rank[b[0]] : 1e9;
return compare_(a[1], b[1]) || ra - rb || compare_(a[0], b[0]);
});
writeRows_('Funnel', rows);
return { ok: true, version: bump_({ funnelThrough: through }), added: incoming.length, ignored: valid.length - incoming.length };
}
function defaultShortName_(name) {
const parts = name.split(' ');
return parts.length > 1 ? parts[0] + ' ' + parts[1].charAt(0).toUpperCase() + '.' : name;
}
function optionalDate_(v) {
if (v !== null && !isDate_(v)) fail_();
return v;
}
function validTransfers_(v) {
if (!Array.isArray(v)) fail_();
return v
.map(function (t) {
if (!t || typeof t !== 'object' || !isDate_(t.date) || !isGroup_(t.group)) fail_();
return { date: t.date, group: t.group };
})
.sort(function (a, b) {
return compare_(a.date, b.date);
});
}
function setStaffAction_(body) {
if (!Array.isArray(body.staff)) fail_();
const staff = readStaff_();
const byKey = Object.create(null);
let maxId = 0;
staff.forEach(function (e) {
byKey[normalizeName_(e.name)] = e;
const n = /^e(\\d+)$/.exec(e.id);
if (n) maxId = Math.max(maxId, Number(n[1]));
});
const seen = Object.create(null);
let added = 0;
let updated = 0;
body.staff.forEach(function (item) {
if (!item || typeof item !== 'object' || typeof item.name !== 'string') fail_();
const name = item.name.trim().replace(/\\s+/g, ' ');
const key = normalizeName_(name);
if (name === '' || seen[key]) fail_();
seen[key] = true;
let e = byKey[key];
if (e) {
updated++;
} else {
if (!isGroup_(item.group)) fail_();
e = { id: 'e' + ++maxId, name: name, shortName: defaultShortName_(name), group: item.group, hireDate: null, fireDate: null, baseLevel: 'experienced', hiddenFromRating: false, transfers: [], hiddenReason: '', paymentPlan: null };
byKey[key] = e;
staff.push(e);
added++;
}
if (item.group !== undefined) {
if (!isGroup_(item.group)) fail_();
e.group = item.group;
}
if (item.shortName !== undefined) {
if (typeof item.shortName !== 'string' || item.shortName.trim() === '') fail_();
e.shortName = item.shortName.trim();
}
if (item.hireDate !== undefined) e.hireDate = optionalDate_(item.hireDate);
if (item.fireDate !== undefined) e.fireDate = optionalDate_(item.fireDate);
if (item.baseLevel !== undefined) {
if (LEVELS.indexOf(item.baseLevel) < 0) fail_();
e.baseLevel = item.baseLevel;
}
if (item.hiddenFromRating !== undefined) {
if (typeof item.hiddenFromRating !== 'boolean') fail_();
e.hiddenFromRating = item.hiddenFromRating;
}
if (item.hiddenReason !== undefined) {
if (typeof item.hiddenReason !== 'string') fail_();
e.hiddenReason = item.hiddenReason.trim();
if (e.hiddenReason.length > HIDDEN_REASON_MAX) fail_();
}
if (item.hiddenFromRating !== undefined || item.hiddenReason !== undefined) {
if (!e.hiddenFromRating) e.hiddenReason = '';
else if (e.hiddenReason === '') fail_();
}
if (item.transfers !== undefined) e.transfers = validTransfers_(item.transfers);
if (item.paymentPlan !== undefined) {
if (item.paymentPlan !== null && !isNorm_(item.paymentPlan)) fail_();
e.paymentPlan = item.paymentPlan;
}
});
if (added + updated === 0) return { ok: true, version: currentVersion_(), added: 0, updated: 0 };
writeStaff_(staff);
return { ok: true, version: bump_({}), added: added, updated: updated };
}
function getPrivateAction_() {
const hiddenReasons = {};
readStaff_().forEach(function (e) {
if (e.hiddenFromRating && e.hiddenReason !== '') hiddenReasons[e.id] = e.hiddenReason;
});
return { ok: true, hiddenReasons: hiddenReasons };
}
function validThresholds_(v) {
if (!Array.isArray(v) || v.length !== STAGE_COUNT) return false;
for (let i = 0; i < v.length; i++) {
if (!isIntIn_(v[i], 1, STAGE_THRESHOLD_MAX) || (i > 0 && v[i] <= v[i - 1])) return false;
}
return true;
}
function mergeNorms_(base, patch) {
if (!isPlainObject_(patch) || Object.keys(patch).length === 0) fail_();
const out = isPlainObject_(base) ? base : {};
Object.keys(patch).forEach(function (level) {
const fields = isPlainObject_(patch[level]) ? Object.keys(patch[level]) : [];
if (LEVELS.indexOf(level) < 0 || fields.length === 0) fail_();
const norm = isPlainObject_(out[level]) ? out[level] : {};
fields.forEach(function (f) {
const v = patch[level][f];
if (NORM_FIELDS.indexOf(f) < 0 || !isNorm_(v)) fail_();
norm[f] = patch[level][f];
});
out[level] = norm;
});
return out;
}
function applyConfigPatch_(target, patch, allowThresholds) {
Object.keys(patch).forEach(function (k) {
const v = patch[k];
if (Object.prototype.hasOwnProperty.call(CONFIG_RANGES, k)) {
if (!isIntIn_(v, CONFIG_RANGES[k][0], CONFIG_RANGES[k][1])) fail_();
target[k] = v;
} else if (k === 'norms') {
target.norms = mergeNorms_(target.norms, v);
} else if (k === 'stageThresholds' && allowThresholds) {
if (!validThresholds_(v)) fail_();
target.stageThresholds = v;
} else {
fail_();
}
});
}
function stripConfigFields_(changes, patch) {
changes.forEach(function (e) {
Object.keys(patch).forEach(function (k) {
if (k === 'norms') {
Object.keys(patch.norms).forEach(function (level) {
if (!isPlainObject_(e.config.norms) || !isPlainObject_(e.config.norms[level])) return;
Object.keys(patch.norms[level]).forEach(function (f) {
delete e.config.norms[level][f];
});
if (Object.keys(e.config.norms[level]).length === 0) delete e.config.norms[level];
});
if (isPlainObject_(e.config.norms) && Object.keys(e.config.norms).length === 0) delete e.config.norms;
} else if (k !== 'stageThresholds') {
delete e.config[k];
}
});
});
return changes.filter(function (e) {
return Object.keys(e.config).length > 0;
});
}
function setConfigAction_(body) {
const patch = body.config;
if (!isPlainObject_(patch) || Object.keys(patch).length === 0) fail_();
const settings = readSettings_();
const config = parseConfig_(settings.config);
let changes = parseConfigChanges_(settings.configChanges);
if (body.from === undefined || body.from === null) {
applyConfigPatch_(config, patch, true);
changes = stripConfigFields_(changes, patch);
} else {
if (!isDate_(body.from)) fail_();
let entry = null;
changes.forEach(function (e) {
if (entry === null && e.from === body.from) entry = e;
});
if (entry === null) {
if (changes.length >= CONFIG_CHANGES_MAX) fail_();
entry = { from: body.from, config: {} };
changes.push(entry);
changes.sort(function (a, b) {
return compare_(a.from, b.from);
});
}
applyConfigPatch_(entry.config, patch, false);
}
return {
ok: true,
version: bump_({ config: JSON.stringify(config), configChanges: JSON.stringify(changes) }),
config: config,
configChanges: changes,
};
}
function removeConfigChangeAction_(body) {
if (!isDate_(body.from)) fail_();
const changes = parseConfigChanges_(readSettings_().configChanges);
const kept = changes.filter(function (e) {
return e.from !== body.from;
});
if (kept.length === changes.length) fail_();
return { ok: true, version: bump_({ configChanges: JSON.stringify(kept) }), configChanges: kept };
}
function setOverrideAction_(body) {
if (!isDate_(body.date) || body.date > today_() || !isGroup_(body.group)) fail_();
if (OVERRIDE_KINDS.indexOf(body.kind) < 0 || body.delta === 0 || !isIntIn_(body.delta, -OVERRIDE_DELTA_MAX, OVERRIDE_DELTA_MAX)) fail_();
const rows = readRows_('Overrides');
const id = appendOverride_(rows, body.date, body.group, body.kind, body.delta, '');
return { ok: true, version: bump_({}), id: id };
}
function useItemAction_(body, auth) {
const item = body.item;
const ref = body.ref;
if (typeof item !== 'string' || !Object.prototype.hasOwnProperty.call(ITEM_KINDS, item)) fail_();
if (typeof ref !== 'string' || ref === '' || ref.length > REF_MAX) fail_();
const group = auth.group;
const kind = ITEM_KINDS[item];
const rows = readRows_('Overrides');
const same = rows.filter(function (r) {
return r[2] === group && r[5] === ref;
})[0];
if (same) return { ok: true, version: currentVersion_(), id: Number(same[0]), duplicate: true };
const date = today_();
const usedToday = rows.filter(function (r) {
return r[1] === date && r[2] === group && (r[3] === 'useMedkit' || r[3] === 'useToy');
}).length;
if (usedToday >= MAX_USES_PER_DAY) fail_();
const id = appendOverride_(rows, date, group, kind, 1, ref);
return { ok: true, version: bump_({}), id: id };
}
function appendShopRow_(auth, kind, delta, ref, maxPerDay) {
if (typeof ref !== 'string' || ref === '' || ref.length > REF_MAX) fail_();
const group = auth.group;
const rows = readRows_('Overrides');
const same = rows.filter(function (r) {
return r[2] === group && r[5] === ref;
})[0];
if (same) return { ok: true, version: currentVersion_(), id: Number(same[0]), duplicate: true };
const date = today_();
const today = rows.filter(function (r) {
return r[1] === date && r[2] === group && r[3] === kind;
}).length;
if (today >= maxPerDay) fail_();
const id = appendOverride_(rows, date, group, kind, delta, ref);
return { ok: true, version: bump_({}), id: id };
}
function buyAction_(body, auth) {
const item = body.item;
if (typeof item !== 'number' || item % 1 !== 0 || item < 1 || item > SHOP_MAX_CODE) fail_();
return appendShopRow_(auth, 'buy', item, body.ref, MAX_BUYS_PER_DAY);
}
function vacationAction_(body, auth) {
if (typeof body.on !== 'boolean') fail_();
return appendShopRow_(auth, 'vacation', body.on ? 1 : 0, body.ref, MAX_VACATIONS_PER_DAY);
}
function setAbsenceAction_(body) {
const employeeId = body.employeeId;
const known = typeof employeeId === 'string' && readStaff_().some(function (e) {
return e.id === employeeId;
});
if (!known || ABSENCE_KINDS.indexOf(body.kind) < 0 || !isDate_(body.from)) fail_();
const to = body.to === undefined ? null : body.to;
if (to !== null && (!isDate_(to) || to < body.from)) fail_();
const rows = readRows_('Absences');
const row = rows.filter(function (r) {
return r[0] === employeeId && r[2] === body.from;
})[0];
if (row) {
row[1] = body.kind;
row[3] = to || '';
} else {
rows.push([employeeId, body.kind, body.from, to || '']);
}
writeRows_('Absences', rows);
return { ok: true, version: bump_({}) };
}
function removeAbsenceAction_(body) {
if (typeof body.employeeId !== 'string' || !isDate_(body.from)) fail_();
const rows = readRows_('Absences');
const kept = rows.filter(function (r) {
return !(r[0] === body.employeeId && r[2] === body.from);
});
const removed = rows.length - kept.length;
if (removed === 0) return { ok: true, version: currentVersion_(), removed: 0 };
writeRows_('Absences', kept);
return { ok: true, version: bump_({}), removed: removed };
}
function setNonWorkingAction_(body) {
const list = body.nonWorking;
if (!Array.isArray(list) || list.length > NON_WORKING_MAX) fail_();
const seen = Object.create(null);
list.forEach(function (d) {
if (!isDate_(d) || d < GAME_START || d > GAME_END || seen[d]) fail_();
seen[d] = true;
});
const nonWorking = list.slice().sort(compare_);
const config = parseConfig_(readSettings_().config);
config.nonWorking = nonWorking;
return { ok: true, version: bump_({ config: JSON.stringify(config) }), nonWorking: nonWorking };
}
function addCorrectionsAction_(body) {
const items = body.items;
const ref = body.ref;
if (typeof ref !== 'string' || ref === '' || ref.length > REF_MAX) fail_();
if (!Array.isArray(items) || items.length < 1 || items.length > CORRECTION_ITEMS_MAX) fail_();
const known = Object.create(null);
readStaff_().forEach(function (e) {
known[e.id] = true;
});
const today = today_();
items.forEach(function (item) {
const ok =
isPlainObject_(item) && isDate_(item.date) && item.date >= GAME_START && item.date <= GAME_END && item.date < today &&
typeof item.employeeId === 'string' && known[item.employeeId] === true &&
CORRECTION_KINDS.indexOf(item.kind) >= 0 &&
isIntIn_(item.delta, -CORRECTION_DELTA_MAX, CORRECTION_DELTA_MAX) && item.delta !== 0 &&
isCount_(item.base);
if (!ok) fail_();
});
const rows = readRows_('Corrections');
const same = rows.filter(function (r) {
return r[6] === ref;
});
if (same.length > 0) {
return {
ok: true,
version: currentVersion_(),
ids: same.map(function (r) {
return Number(r[0]);
}),
duplicate: true,
};
}
if (rows.length + items.length > CORRECTIONS_MAX) fail_();
let id = rows.reduce(function (max, r) {
return Math.max(max, Number(r[0]) || 0);
}, Number(readSettings_().correctionsLastId) || 0);
const ids = [];
items.forEach(function (item) {
id++;
ids.push(id);
rows.push([String(id), item.date, item.employeeId, item.kind, String(item.delta), String(item.base), ref]);
});
writeRows_('Corrections', rows);
return { ok: true, version: bump_({ correctionsLastId: String(id) }), ids: ids };
}
function removeCorrectionAction_(body) {
if (!isIntIn_(body.id, 1, Number.MAX_SAFE_INTEGER)) fail_();
const rows = readRows_('Corrections');
const kept = rows.filter(function (r) {
return Number(r[0]) !== body.id;
});
const removed = rows.length - kept.length;
if (removed === 0) return { ok: true, version: currentVersion_(), removed: 0 };
writeRows_('Corrections', kept);
return { ok: true, version: bump_({}), removed: removed };
}
const ACTIONS_ = {
login: { who: 'admin', run: loginAction_ },
changePin: { who: 'admin', run: changePinAction_ },
setGroupPins: { who: 'admin', run: setGroupPinsAction_ },
groupLogin: { who: 'group', run: groupLoginAction_ },
setProvisional: { who: 'admin', run: setProvisionalAction_ },
importPayments: { who: 'admin', run: importPaymentsAction_ },
importFunnel: { who: 'admin', run: importFunnelAction_ },
setStaff: { who: 'admin', run: setStaffAction_ },
getPrivate: { who: 'admin', run: getPrivateAction_ },
setConfig: { who: 'admin', run: setConfigAction_ },
removeConfigChange: { who: 'admin', run: removeConfigChangeAction_ },
setOverride: { who: 'admin', run: setOverrideAction_ },
useItem: { who: 'group', run: useItemAction_ },
buy: { who: 'group', run: buyAction_ },
vacation: { who: 'group', run: vacationAction_ },
setAbsence: { who: 'admin', run: setAbsenceAction_ },
removeAbsence: { who: 'admin', run: removeAbsenceAction_ },
setNonWorking: { who: 'admin', run: setNonWorkingAction_ },
addCorrections: { who: 'admin', run: addCorrectionsAction_ },
removeCorrection: { who: 'admin', run: removeCorrectionAction_ },
};
function handlePost_(e) {
let body;
try {
body = JSON.parse(e && e.postData ? e.postData.contents : undefined);
} catch (err) {
return { ok: false, error: 'bad_request' };
}
if (!body || typeof body !== 'object' || Array.isArray(body)) return { ok: false, error: 'bad_request' };
const action = body.action;
if (typeof action !== 'string' || !Object.prototype.hasOwnProperty.call(ACTIONS_, action)) return { ok: false, error: 'bad_request' };
const def = ACTIONS_[action];
return withLock_(function () {
const auth = authorize_(def.who, body);
if (auth.denied) return auth.denied;
try {
return def.run(body, auth);
} catch (err) {
if (err && err.badRequest) return { ok: false, error: 'bad_request' };
throw err;
}
});
}
function doPost(e) {
spreadsheetMemo_ = null;
try {
return jsonResponse_(handlePost_(e));
} catch (err) {
console.error(String((err && err.stack) || err));
return jsonResponse_({ ok: false, error: 'server_error' });
}
}
function doGet(e) {
spreadsheetMemo_ = null;
try {
const settings = readSettings_();
const version = Number(settings.version) || 0;
const since = e && e.parameter ? e.parameter.since : undefined;
const serverNow = Utilities.formatDate(new Date(), TIME_ZONE, "yyyy-MM-dd'T'HH:mm:ss'+03:00'");
if (typeof since === 'string' && /^\\d+$/.test(since) && Number(since) === version) return jsonResponse_({ ok: true, unchanged: true, version: version, serverNow: serverNow });
return jsonResponse_({
ok: true,
version: version,
serverNow: serverNow,
funnelThrough: settings.funnelThrough || null,
paymentsImportedThrough: settings.paymentsImportedThrough || null,
config: parseConfig_(settings.config),
configChanges: parseConfigChanges_(settings.configChanges),
staff: readStaff_().map(publicStaff_),
absences: readAbsences_(),
payments: readRows_('Payments').map(function (r) {
return { date: r[0], group: r[1], author: r[2], invoice: r[3] };
}),
provisional: readRows_('Provisional').map(function (r) {
return { date: r[0], group: r[1], count: Number(r[2]) };
}),
funnel: readRows_('Funnel').map(function (r) {
return { employeeId: r[0], date: r[1], quality: Number(r[2]), long: Number(r[3]) };
}),
overrides: readOverrides_().map(function (o) {
return { id: o.id, date: o.date, group: o.group, kind: o.kind, delta: o.delta };
}),
corrections: readCorrections_().map(function (c) {
return { id: c.id, date: c.date, employeeId: c.employeeId, kind: c.kind, delta: c.delta, base: c.base };
}),
});
} catch (err) {
console.error(String((err && err.stack) || err));
return jsonResponse_({ ok: false, error: 'server_error' });
}
}
function setupSpreadsheet() {
Object.keys(SHEETS).forEach(sheetFor_);
}
function initAdminPin() {
const props = PropertiesService.getScriptProperties();
const pin = props.getProperty('INITIAL_PIN');
props.deleteProperty('INITIAL_PIN');
if (props.getProperty('ADMIN_PIN_HASH')) throw new Error('Админ-PIN уже задан; его меняет действие changePin.');
if (!pin || !PIN_FORMAT.test(pin)) throw new Error('Положите в свойство INITIAL_PIN от 4 до 12 цифр и запустите функцию снова.');
storePin_(pin);
}
function bumpVersion() {
return withLock_(function () {
return bump_({});
});
}
`,h=`1234`,g=`2026-11-12`,[_,v,y,b,x,S]=a,C={[_]:[`Ветрова Алина`,`Кленов Антон`,`Озерова Вера`,`Рябинин Глеб`,`Ясенева Диана`,`Скалов Игорь`],[v]:[`Берегова Инна`,`Туманов Марк`,`Рощина Лидия`,`Каменев Павел`],[y]:[`Тополев Тимур`,`Светлова Нина`,`Полянский Лев`,`Лугова Рита`,`Дубравин Антон`],[b]:[`Северова Вера`,`Заречный Глеб`,`Быстрова Алина`,`Ветров Марк`],[x]:[`Кленова Диана`,`Озеров Павел`,`Рябинина Инна`,`Ясенев Тимур`],[S]:[`Скалова Лидия`,`Берегов Лев`,`Туманова Нина`]},w={[_]:[4,5,4,6,5,4,5,1],[v]:[1,2,1,2,2,2,3,1],[y]:[3,4,3,4,3,4,4,2],[b]:[4,3,4,3,4,3,0,0],[x]:[2,3,2,2,1,2,1,1],[S]:[0,1,0,1,1,0,1,0]},T={[_]:[1,1,1,1,1,1,1],[v]:[1,0,1,1,1,1,1],[y]:[1,1,1,0,1,1,1],[b]:[1,1,1,1,1,0,1],[x]:[1,0,0,0,0,0,0],[S]:[0,1,1,0,1,1,1]},E={[_]:[1,1,1,0,1,1,1],[v]:[0,1,0,1,0,1,1],[y]:[1,1,0,1,1,0,1],[b]:[0,1,0,0,1,0,0],[x]:[0,1,0,0,0,0,0],[S]:[0,0,1,0,0,1,0]},D={[_]:[3,6,8,9,12,16,21,23,24],[v]:[2,5,11,19],[y]:[1,4,7,10,13,17,20,25],[b]:[2,4,9,14,18],[x]:[1,15,22]};function O(e){let t=[...e].reduce((e,t)=>Math.imul(e^t.charCodeAt(0),16777619),2166136261)>>>0;return()=>{t=t+1831565813>>>0;let e=Math.imul(t^t>>>15,t|1);return e^=e+Math.imul(e^e>>>7,e|61),((e^e>>>14)>>>0)/4294967296}}var k=e=>{if(!e.ok)throw Error(`демо: ${JSON.stringify(e)}`);return e},A=(e,t,n={})=>k(e.post({pin:h,action:t,...n}));function j(e,t,r,i){let a=O(`${e}|${t}`),o=(t,n)=>{let r=C[e].map(()=>Math.max(0,t+Math.round((a()-.5)*3))),i=t*r.length,o=()=>r.reduce((e,t)=>e+t,0);for(let e=0;n?o()<i:o()>=i;e=(e+1)%r.length)r[e]=Math.max(0,r[e]+(n?1:-1));return r},s=o(n.norms.experienced.quality,i),c=o(n.norms.experienced.long,r);return C[e].map((e,n)=>({name:e,date:t,quality:s[n],long:c[n]}))}var M=(e,t,n)=>Array.from({length:n},(n,r)=>({date:t,group:e,author:C[e][Math.floor(O(`${e}|${t}|${r}`)()*C[e].length)],invoice:`Д-${t.slice(5).replace(`-`,``)}-${a.indexOf(e)+1}${String(r+1).padStart(2,`0`)}`}));function N(t){t.storePin(h),A(t,`setStaff`,{staff:a.flatMap(e=>C[e].map(t=>({name:t,group:e,baseLevel:`experienced`})))}),A(t,`setAbsence`,{employeeId:t.get().staff.find(e=>e.name===C[_][5]).id,kind:`vacation`,from:`2026-11-11`,to:`2026-11-13`});let r=i(n.startDate,g,n).slice(0,-1),o=r.at(-1);A(t,`importFunnel`,{through:o,rows:a.flatMap(e=>r.flatMap((t,n)=>j(e,t,T[e][n]===1,E[e][n]===1)))}),A(t,`importPayments`,{from:n.startDate,to:o,rows:a.flatMap(e=>r.flatMap((t,n)=>M(e,t,w[e][n])))});for(let e of a)A(t,`setProvisional`,{date:g,group:e,count:w[e].at(-1)});let s=A(t,`setGroupPins`).groupPins;for(let e of a)for(let n of D[e]??[])k(t.post({action:`buy`,group:e,groupPin:s[e],item:n,ref:`start-${e}-${n}`}));return e.setItem(`tv-day-shown`,o),{pins:s}}var P=p({code:m,storage:e,key:`server`,firstDay:g,seed:N}),F=e=>e.serverNow.slice(0,10),I=(e,t,n)=>e.provisional.find(e=>e.group===t&&e.date===n)?.count??0,L=(e,t)=>e.payments.filter(e=>e.group===t).length+e.provisional.filter(e=>e.group===t).reduce((e,t)=>e+t.count,0);function R(){return P.batch(e=>{let t=e.get(),n=F(t),r=a.find(e=>L(t,e)<5),i=L(t,_)<36?_:void 0,o=r??(Math.random()<.4&&i?i:a[Math.floor(Math.random()*a.length)]);return A(e,`setProvisional`,{date:n,group:o,count:I(t,o,n)+1}),o})}function z(e){return P.batch(t=>{let i=t.get(),o=F(i),s=r(o,n);if(s===null)return!1;if(t.setDay(s),e){let e=O(o),n=B(i,o);A(t,`importFunnel`,{through:o,rows:n.funnel}),A(t,`importPayments`,{from:o,to:o,rows:n.payments});for(let n of a)A(t,`setProvisional`,{date:s,group:n,count:+(e()<.4)})}return!0})}function B(e,t){let n=O(`files|${t}`);return{funnel:a.flatMap(e=>j(e,t,n()<(e===x?.5:.8),n()<.6)),payments:a.flatMap(r=>M(r,t,Math.max(I(e,r,t),Math.floor(n()*3))))}}async function V(e){let{funnelXlsx:r,paymentsXlsx:o}=await t(async()=>{let{funnelXlsx:e,paymentsXlsx:t}=await import(`./fixtures-FSqEQVeG.js`);return{funnelXlsx:e,paymentsXlsx:t}},__vite__mapDeps([0,1]),import.meta.url),s=P.get(),c=i(n.startDate,F(s),n).at(-2),l=B(s,c),u=e===`funnel`?r([c],a.map(e=>({group:e,people:l.funnel.filter(t=>C[e].includes(t.name)).map(({name:e,quality:t,long:n})=>({name:e,quality:t,long:n}))}))):o([...s.payments.filter(e=>e.date<c),...l.payments]),d=document.createElement(`a`);d.href=URL.createObjectURL(new Blob([u],{type:`application/vnd.openxmlformats-officedocument.spreadsheetml.sheet`})),d.download=e===`funnel`?`demo-voronka.xlsx`:`demo-oplaty.xlsx`,d.click(),setTimeout(()=>URL.revokeObjectURL(d.href),5e3)}function H(){P.reset(),e.setItem(`epoch`,String(Date.now()))}function U(e){if(e.action===`changePin`)return{ok:!0};if(`groupPin`in e)return P.post({...e,groupPin:P.extra().pins[String(e.group)]});let t=P.post({...e,pin:h});return e.action===`setGroupPins`&&t.ok&&P.setExtra({pins:t.groupPins}),t}async function W(e,t){let n=/[?&]since=(\d+)/.exec(e)?.[1],r=t.method===`POST`?U(JSON.parse(String(t.body))):P.get(n?{since:n}:{});return await new Promise(e=>setTimeout(e,t.method===`POST`?150:0)),new Response(JSON.stringify(r),{headers:{"content-type":`application/json`}})}export{W as demoFetch,z as nextDay,R as pay,H as reset,V as sampleFile};